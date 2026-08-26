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
  "对比结果",
  "通俗说明",
  "数据来自文件",
  "数据来自工作表",
  "原始行号",
  "本表单元格",
  "本表值",
  "对方表单元格",
  "对方表值",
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

function resultValue(comparison: FieldComparison | undefined, side: "primary" | "comparison"): string | number {
  const result = side === "primary" ? comparison?.primaryResult : comparison?.comparisonResult;
  if (result?.value?.kind === "list") return result.value.values.length;
  if (result?.value?.kind === "number") return result.value.value ?? "";
  return "";
}

function oneSidedStatus(input: ComparisonExportInput, side: "primary" | "comparison"): string {
  const fieldSetName = (side === "primary" ? input.currentFieldSetName : input.comparisonFieldSetName).trim() || "未命名字段集";
  const otherFieldSetName = (side === "primary" ? input.comparisonFieldSetName : input.currentFieldSetName).trim() || "未命名字段集";
  if (fieldSetName !== otherFieldSetName) return `仅 ${fieldSetName}`;
  const workbookName = side === "primary" ? input.currentWorkbookName : input.comparisonWorkbookName;
  return `仅 ${fieldSetName}（${workbookName}）`;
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
    ["阅读方法", "先看“字段结果”了解哪些字段不同，再打开对应字段名称的工作表查看具体差异。"],
    ["列表明细说明", "没有匹配到的数据排在上面，已匹配的数据排在下面。"],
    ["整行数据说明", "有差异的数据会带出它在原工作表中的整行内容，并注明来自哪个文件和第几行。"],
    ["导出时间", generatedAt.toLocaleString("zh-CN")],
    ["本表文件", input.currentWorkbookName],
    ["本表工作表", input.currentSheetName],
    ["本表使用的字段集", input.currentFieldSetName],
    ["对方文件", input.comparisonWorkbookName],
    ["对方工作表", input.comparisonSheetName],
    ["对方使用的字段集", input.comparisonFieldSetName],
    ["列表数字保留位数", input.listDecimalPlaces === 0 ? "整数" : `${input.listDecimalPlaces} 位小数`],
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
      "备注（中文名）": field.remark ?? "",
      字段类型: field.type === "list" ? "列表" : "数值",
      对比结果: statusText(comparison),
      "本表结果（数值或条数）": resultValue(comparison, "primary"),
      "对方表结果（数值或条数）": resultValue(comparison, "comparison"),
      相差多少: comparison?.fieldType === "number" && comparison.numberDelta !== undefined
        ? comparison.numberDelta ?? ""
        : "",
      只在本表出现的数量: comparison?.primaryOnly.length ?? 0,
      只在对方表出现的数量: comparison?.comparisonOnly.length ?? 0,
      无法对比的原因: comparison?.error ?? "",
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
        对比结果: "无法比较",
        通俗说明: comparison?.error ?? "没有得到对比结果，请检查字段公式。",
        数据来自文件: "",
        数据来自工作表: "",
        原始行号: "",
        本表单元格: "",
        本表值: "",
        对方表单元格: "",
        对方表值: "",
        ...rowColumnDefaults,
      });
    } else {
      // One-sided differences are intentionally exported first so reconciliation starts at the top.
      for (const item of comparison.primaryOnly) {
        rows.push({
          对比结果: primaryOnlyStatus,
          通俗说明: "这个值在本表中存在，但在对方表中没有找到可匹配的值，请核对这一行。",
          数据来自文件: input.currentWorkbookName,
          数据来自工作表: input.currentSheetName,
          原始行号: sourceRowNumber(item.address),
          本表单元格: item.address,
          本表值: exportCellValue(item.value),
          对方表单元格: "",
          对方表值: "",
          ...rowColumnDefaults,
          ...exportedSourceRow(input.currentSheet, item.address, sourceRowHeaders),
        });
      }
      for (const item of comparison.comparisonOnly) {
        rows.push({
          对比结果: comparisonOnlyStatus,
          通俗说明: "这个值在对方表中存在，但在本表中没有找到可匹配的值，请核对这一行。",
          数据来自文件: input.comparisonWorkbookName,
          数据来自工作表: input.comparisonSheetName,
          原始行号: sourceRowNumber(item.address),
          本表单元格: "",
          本表值: "",
          对方表单元格: item.address,
          对方表值: exportCellValue(item.value),
          ...rowColumnDefaults,
          ...exportedSourceRow(input.comparisonSheet, item.address, sourceRowHeaders),
        });
      }
      for (const match of comparison.listMatches) {
        rows.push({
          对比结果: "两边都有（匹配成功）",
          通俗说明: "本表和对方表都找到了这个值，不需要处理。",
          数据来自文件: "",
          数据来自工作表: "",
          原始行号: "",
          本表单元格: match.primary.address,
          本表值: exportCellValue(match.primary.value),
          对方表单元格: match.comparison.address,
          对方表值: exportCellValue(match.comparison.value),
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
  const fieldSheet = XLSX.utils.json_to_sheet(data.fieldRows);
  overviewSheet["!cols"] = [{ wch: 18 }, { wch: 42 }];
  fieldSheet["!cols"] = [
    { wch: 22 }, { wch: 22 }, { wch: 10 }, { wch: 12 }, { wch: 16 }, { wch: 16 },
    { wch: 16 }, { wch: 14 }, { wch: 14 }, { wch: 40 },
  ];
  XLSX.utils.book_append_sheet(workbook, overviewSheet, "对比概览");
  XLSX.utils.book_append_sheet(workbook, fieldSheet, "字段结果");
  for (const listData of data.listSheets) {
    const listSheet = XLSX.utils.json_to_sheet(listData.rows, { header: listData.headers });
    listSheet["!cols"] = [
      { wch: 24 }, { wch: 48 }, { wch: 28 }, { wch: 20 }, { wch: 10 },
      { wch: 14 }, { wch: 18 }, { wch: 14 }, { wch: 18 },
      ...listData.headers.slice(baseListHeaders.length).map(() => ({ wch: 16 })),
    ];
    if (listData.rows.length > 0) {
      const lastColumn = excelColumnName(listData.headers.length - 1);
      listSheet["!autofilter"] = { ref: `A1:${lastColumn}${listData.rows.length + 1}` };
    }
    XLSX.utils.book_append_sheet(workbook, listSheet, listData.sheetName);
  }
  const currentName = safeFilenamePart(input.currentWorkbookName.replace(/\.xlsx?$/i, ""));
  const comparisonName = safeFilenamePart(input.comparisonWorkbookName.replace(/\.xlsx?$/i, ""));
  const filename = `${currentName}-对比-${comparisonName}-${timestampForFilename(generatedAt)}.xlsx`;
  XLSX.writeFile(workbook, filename, { compression: true });
  return filename;
}
