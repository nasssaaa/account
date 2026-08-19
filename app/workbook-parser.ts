import type { CellData, ParsedSheet, ParsedWorkbook } from "./domain";

const MAX_FILE_SIZE = 30 * 1024 * 1024;

function makeId(prefix: string): string {
  return `${prefix}-${crypto.randomUUID()}`;
}

function displayValue(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return value.toLocaleDateString("zh-CN");
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

export async function parseExcelFile(file: File): Promise<ParsedWorkbook> {
  if (file.size > MAX_FILE_SIZE) throw new Error("当前版本建议导入 30 MB 以内的工作簿");
  if (!/\.(xlsx|xls)$/i.test(file.name)) throw new Error("请选择 .xlsx 或 .xls 文件");

  const XLSX = await import("xlsx");
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data, {
    type: "array",
    cellDates: true,
    cellFormula: true,
    cellNF: true,
    cellStyles: true,
  });

  const sheets: ParsedSheet[] = workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name];
    const range = worksheet["!ref"]
      ? XLSX.utils.decode_range(worksheet["!ref"])
      : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const rowCount = Math.max(1, range.e.r + 1);
    const colCount = Math.max(1, range.e.c + 1);
    const cells: CellData[][] = Array.from({ length: rowCount }, () =>
      Array.from({ length: colCount }, () => ({ value: null, display: "" })),
    );

    for (let row = 0; row < rowCount; row += 1) {
      for (let column = 0; column < colCount; column += 1) {
        const address = XLSX.utils.encode_cell({ r: row, c: column });
        const source = worksheet[address];
        if (!source) continue;
        const rawValue = source.v instanceof Date
          ? source.v
          : typeof source.v === "string" || typeof source.v === "number" || typeof source.v === "boolean"
            ? source.v
            : null;
        cells[row][column] = {
          value: rawValue,
          display: source.w ?? displayValue(rawValue),
          formula: source.f,
          error: source.t === "e" ? source.w ?? "Excel 单元格错误" : undefined,
        };
      }
    }

    return {
      id: makeId("sheet"),
      name,
      rowCount,
      colCount,
      cells,
    };
  });

  if (sheets.length === 0) throw new Error("工作簿中没有可读取的工作表");
  return { id: makeId("workbook"), name: file.name, sheets };
}
