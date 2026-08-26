import type { CellPrimitive, FieldDefinition, ParsedSheet } from "./domain";
import type { FieldComparison } from "./field-comparison";

export interface ComparisonExportInput {
  currentWorkbookName: string;
  currentSheetName: string;
  currentSheet: ParsedSheet;
  currentFieldSetName: string;
  comparisonWorkbookName: string;
  comparisonSheetName: string;
  comparisonSheet: ParsedSheet;
  comparisonFieldSetName: string;
  listDecimalPlaces: number;
  listTolerance: number;
  numberDecimalPlaces?: number;
  fields: readonly FieldDefinition[];
  comparisons: ReadonlyMap<string, FieldComparison>;
  generatedAt?: Date;
}

export interface ComparisonExportData {
  overviewRows: Array<[string, string | number]>;
  fieldRows: Array<Record<string, string | number>>;
  listSheets: Array<{
    fieldId: string;
    fieldName: string;
    sheetName: string;
    headers: string[];
    rows: Array<Record<string, string | number>>;
  }>;
}

const baseListHeaders = [
  "状态",
  "本表值",
  "对方表值",
  "本表单元格",
  "对方表单元格",
  "来源文件",
  "来源工作表",
  "来源行号",
  "错误信息",
];
const fieldHeaders = [
  "字段名称",
  "备注",
  "类型",
  "状态",
  "本表结果",
  "对方表结果",
  "数值差",
  "仅本表数量",
  "仅对方表数量",
  "错误信息",
];
const reservedSheetNames = new Set(["对比概览", "字段结果"]);

function statusText(comparison: FieldComparison | undefined): string {
  if (!comparison || comparison.status === "error") return "无法比较";
  return comparison.status === "equal" ? "一致" : "不同";
}

function exportCellValue(value: CellPrimitive | undefined): string | number {
  if (value === undefined || value === null) return "";
  if (value instanceof Date) return value.toISOString();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return value;
}

function excelColumnName(index: number): string {
  let value = index + 1;
  let result = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}

function rowHeaders(columnCount: number): string[] {
  return Array.from({ length: columnCount }, (_, index) => `差异所在整行-${excelColumnName(index)}列`);
}

function emptyRowColumns(headers: readonly string[]): Record<string, string> {
  return Object.fromEntries(headers.map((header) => [header, ""]));
}

function exportedSourceRow(sheet: ParsedSheet, address: string, headers: readonly string[]): Record<string, string | number> {
  const match = address.match(/^[A-Z]+(\d+)$/i);
  if (!match) return emptyRowColumns(headers);
  const row = sheet.cells[Number(match[1]) - 1] ?? [];
  return Object.fromEntries(headers.map((header, index) => [header, exportCellValue(row[index]?.value)]));
}

function sourceRowNumber(address: string): string | number {
  const match = address.match(/^[A-Z]+(\d+)$/i);
  return match ? Number(match[1]) : "";
}

function resultValue(
  comparison: FieldComparison | undefined,
  side: "primary" | "comparison",
  decimalPlaces?: number,
): string | number {
  const result = side === "primary" ? comparison?.primaryResult : comparison?.comparisonResult;
  if (result?.value?.kind === "list") return result.value.values.length;
  if (result?.value?.kind === "number") {
    if (result.value.value === null) return "";
    if (decimalPlaces === undefined) return result.value.value;
    const normalizedPlaces = Math.max(0, Math.min(8, Math.trunc(decimalPlaces)));
    const factor = 10 ** normalizedPlaces;
    const scaled = Math.abs(result.value.value) * factor;
    const rounded = Math.sign(result.value.value) * Math.round(scaled + Number.EPSILON * Math.max(1, scaled)) / factor;
    return Object.is(rounded, -0) ? 0 : rounded;
  }
  return "";
}

function oneSidedStatus(input: ComparisonExportInput, side: "primary" | "comparison"): string {
  const fieldSetName = (side === "primary" ? input.currentFieldSetName : input.comparisonFieldSetName).trim() || "未命名字段集";
  const otherFieldSetName = (side === "primary" ? input.comparisonFieldSetName : input.currentFieldSetName).trim() || "未命名字段集";
  if (fieldSetName !== otherFieldSetName) return `仅 ${fieldSetName}`;
  const workbookName = side === "primary" ? input.currentWorkbookName : input.comparisonWorkbookName;
  return `仅 ${fieldSetName}（${workbookName}）`;
}

function listMatchStatus(method: "exact" | "rounded" | "tolerance", tolerance: number): string {
  if (method === "exact") return "精确匹配";
  if (method === "rounded") return "四舍五入匹配";
  return `容许误差匹配（±${tolerance}）`;
}

function uniqueListSheetName(fieldName: string, usedNames: Set<string>): string {
  const base = fieldName.replace(/[\\/?*[\]:]/g, "_").trim() || "List字段";
  let suffix = "";
  let index = 1;
  while (true) {
    const maximumBaseLength = 31 - suffix.length;
    const candidate = `${base.slice(0, maximumBaseLength)}${suffix}`;
    const normalized = candidate.toLocaleLowerCase();
    if (!usedNames.has(normalized)) {
      usedNames.add(normalized);
      return candidate;
    }
    index += 1;
    suffix = ` (${index})`;
  }
}

export function buildComparisonExportData(input: ComparisonExportInput): ComparisonExportData {
  const generatedAt = input.generatedAt ?? new Date();
  let equal = 0;
  let different = 0;
  let error = 0;
  for (const comparison of input.comparisons.values()) {
    if (comparison.status === "equal") equal += 1;
    else if (comparison.status === "different") different += 1;
    else error += 1;
  }

  const overviewRows: ComparisonExportData["overviewRows"] = [
    ["导出时间", generatedAt.toLocaleString("zh-CN")],
    ["本表文件", input.currentWorkbookName],
    ["本表工作表", input.currentSheetName],
    ["本表使用的字段集", input.currentFieldSetName],
    ["对方文件", input.comparisonWorkbookName],
    ["对方工作表", input.comparisonSheetName],
    ["对方使用的字段集", input.comparisonFieldSetName],
    ["列表数字保留位数", input.listDecimalPlaces === 0 ? "整数" : `${input.listDecimalPlaces} 位小数`],
    ["数值字段保留位数", input.numberDecimalPlaces === undefined ? "原始精度" : input.numberDecimalPlaces === 0 ? "整数" : `${input.numberDecimalPlaces} 位小数`],
    ["允许相差", `±${input.listTolerance}`],
    ["字段总数", input.comparisons.size],
    ["一致字段", equal],
    ["不同字段", different],
    ["无法比较字段", error],
  ];

  const fieldRows = input.fields.map((field) => {
    const comparison = input.comparisons.get(field.id);
    return {
      字段名称: field.name,
      备注: field.remark ?? "",
      类型: field.type === "list" ? "列表" : "数值",
      状态: statusText(comparison),
      本表结果: resultValue(comparison, "primary", input.numberDecimalPlaces),
      对方表结果: resultValue(comparison, "comparison", input.numberDecimalPlaces),
      数值差: comparison?.fieldType === "number" && comparison.numberDelta !== undefined
        ? comparison.numberDelta ?? ""
        : "",
      仅本表数量: comparison?.primaryOnly.length ?? 0,
      仅对方表数量: comparison?.comparisonOnly.length ?? 0,
      错误信息: comparison?.error ?? "",
    };
  });

  const usedSheetNames = new Set(Array.from(reservedSheetNames, (name) => name.toLocaleLowerCase()));
  const listSheets: ComparisonExportData["listSheets"] = [];
  const primaryOnlyStatus = oneSidedStatus(input, "primary");
  const comparisonOnlyStatus = oneSidedStatus(input, "comparison");
  const sourceRowHeaders = rowHeaders(Math.max(input.currentSheet.colCount, input.comparisonSheet.colCount));
  const rowColumnDefaults = emptyRowColumns(sourceRowHeaders);
  for (const field of input.fields) {
    const comparison = input.comparisons.get(field.id);
    if (field.type !== "list") continue;
    const rows: Array<Record<string, string | number>> = [];
    if (!comparison || comparison.fieldType !== "list" || comparison.status === "error") {
      rows.push({
        状态: "无法比较",
        本表值: "",
        对方表值: "",
        本表单元格: "",
        对方表单元格: "",
        来源文件: "",
        来源工作表: "",
        来源行号: "",
        错误信息: comparison?.error ?? "缺少对比结果",
        ...rowColumnDefaults,
      });
    } else {
      // One-sided differences are intentionally exported first so reconciliation starts at the top.
      for (const item of comparison.primaryOnly) {
        rows.push({
          状态: primaryOnlyStatus,
          本表值: exportCellValue(item.value),
          对方表值: "",
          本表单元格: item.address,
          对方表单元格: "",
          来源文件: input.currentWorkbookName,
          来源工作表: input.currentSheetName,
          来源行号: sourceRowNumber(item.address),
          错误信息: "",
          ...rowColumnDefaults,
          ...exportedSourceRow(input.currentSheet, item.address, sourceRowHeaders),
        });
      }
      for (const item of comparison.comparisonOnly) {
        rows.push({
          状态: comparisonOnlyStatus,
          本表值: "",
          对方表值: exportCellValue(item.value),
          本表单元格: "",
          对方表单元格: item.address,
          来源文件: input.comparisonWorkbookName,
          来源工作表: input.comparisonSheetName,
          来源行号: sourceRowNumber(item.address),
          错误信息: "",
          ...rowColumnDefaults,
          ...exportedSourceRow(input.comparisonSheet, item.address, sourceRowHeaders),
        });
      }
      for (const match of comparison.listMatches) {
        rows.push({
          状态: listMatchStatus(match.method, input.listTolerance),
          本表值: exportCellValue(match.primary.value),
          对方表值: exportCellValue(match.comparison.value),
          本表单元格: match.primary.address,
          对方表单元格: match.comparison.address,
          来源文件: "",
          来源工作表: "",
          来源行号: "",
          错误信息: "",
          ...rowColumnDefaults,
        });
      }
    }
    listSheets.push({
      fieldId: field.id,
      fieldName: field.name,
      sheetName: uniqueListSheetName(field.name, usedSheetNames),
      headers: [...baseListHeaders, ...sourceRowHeaders],
      rows,
    });
  }
  return { overviewRows, fieldRows, listSheets };
}

function safeFilenamePart(value: string): string {
  const withoutControlCharacters = Array.from(value, (character) => character.charCodeAt(0) < 32 ? "_" : character).join("");
  return withoutControlCharacters.replace(/[<>:"/\\|?*]/g, "_").replace(/\s+/g, " ").trim();
}

function timestampForFilename(date: Date): string {
  const part = (value: number) => String(value).padStart(2, "0");
  return `${date.getFullYear()}${part(date.getMonth() + 1)}${part(date.getDate())}-${part(date.getHours())}${part(date.getMinutes())}${part(date.getSeconds())}`;
}

export async function downloadComparisonExcel(input: ComparisonExportInput): Promise<string> {
  const XLSX = await import("xlsx");
  const generatedAt = input.generatedAt ?? new Date();
  const data = buildComparisonExportData({ ...input, generatedAt });
  const workbook = XLSX.utils.book_new();
  const overviewSheet = XLSX.utils.aoa_to_sheet([["项目", "内容"], ...data.overviewRows]);
  const fieldSheet = XLSX.utils.aoa_to_sheet([
    ["字段信息", "", "", "对比结果", "", "", "", "列表差异", "", "异常"],
    fieldHeaders,
    ...data.fieldRows.map((row) => fieldHeaders.map((header) => row[header] ?? "")),
  ]);
  overviewSheet["!cols"] = [{ wch: 18 }, { wch: 42 }];
  fieldSheet["!cols"] = [
    { wch: 22 }, { wch: 22 }, { wch: 10 }, { wch: 12 }, { wch: 16 }, { wch: 16 },
    { wch: 16 }, { wch: 14 }, { wch: 14 }, { wch: 40 },
  ];
  fieldSheet["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 2 } },
    { s: { r: 0, c: 3 }, e: { r: 0, c: 6 } },
    { s: { r: 0, c: 7 }, e: { r: 0, c: 8 } },
  ];
  if (data.fieldRows.length > 0) fieldSheet["!autofilter"] = { ref: `A2:J${data.fieldRows.length + 2}` };
  XLSX.utils.book_append_sheet(workbook, overviewSheet, "对比概览");
  XLSX.utils.book_append_sheet(workbook, fieldSheet, "字段结果");
  for (const listData of data.listSheets) {
    const groupHeaders = Array.from({ length: listData.headers.length }, () => "");
    groupHeaders[0] = "对比结果";
    groupHeaders[3] = "单元格位置";
    groupHeaders[5] = "差异来源";
    groupHeaders[8] = "异常";
    if (listData.headers.length > baseListHeaders.length) groupHeaders[baseListHeaders.length] = "差异所在原始整行";
    const listSheet = XLSX.utils.aoa_to_sheet([
      groupHeaders,
      listData.headers,
      ...listData.rows.map((row) => listData.headers.map((header) => row[header] ?? "")),
    ]);
    listSheet["!cols"] = [
      { wch: 24 }, { wch: 18 }, { wch: 18 }, { wch: 14 }, { wch: 14 },
      { wch: 28 }, { wch: 20 }, { wch: 10 }, { wch: 32 },
      ...listData.headers.slice(baseListHeaders.length).map(() => ({ wch: 16 })),
    ];
    listSheet["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 2 } },
      { s: { r: 0, c: 3 }, e: { r: 0, c: 4 } },
      { s: { r: 0, c: 5 }, e: { r: 0, c: 7 } },
      ...(listData.headers.length > baseListHeaders.length
        ? [{ s: { r: 0, c: baseListHeaders.length }, e: { r: 0, c: listData.headers.length - 1 } }]
        : []),
    ];
    if (listData.rows.length > 0) {
      const lastColumn = excelColumnName(listData.headers.length - 1);
      listSheet["!autofilter"] = { ref: `A2:${lastColumn}${listData.rows.length + 2}` };
    }
    XLSX.utils.book_append_sheet(workbook, listSheet, listData.sheetName);
  }
  const currentName = safeFilenamePart(input.currentWorkbookName.replace(/\.xlsx?$/i, ""));
  const comparisonName = safeFilenamePart(input.comparisonWorkbookName.replace(/\.xlsx?$/i, ""));
  const filename = `${currentName}-对比-${comparisonName}-${timestampForFilename(generatedAt)}.xlsx`;
  XLSX.writeFile(workbook, filename, { compression: true });
  return filename;
}
