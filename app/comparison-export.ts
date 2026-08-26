import type { CellPrimitive, FieldDefinition } from "./domain";
import type { FieldComparison } from "./field-comparison";

export interface ComparisonExportInput {
  currentWorkbookName: string;
  currentSheetName: string;
  currentFieldSetName: string;
  comparisonWorkbookName: string;
  comparisonSheetName: string;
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
    rows: Array<Record<string, string | number>>;
  }>;
}

const listHeaders = ["匹配状态", "当前单元格", "当前值", "对比单元格", "对比值"];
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
    ["导出时间", generatedAt.toLocaleString("zh-CN")],
    ["当前工作簿", input.currentWorkbookName],
    ["当前工作表", input.currentSheetName],
    ["当前字段集", input.currentFieldSetName],
    ["对比工作簿", input.comparisonWorkbookName],
    ["对比工作表", input.comparisonSheetName],
    ["对比字段集", input.comparisonFieldSetName],
    ["List 匹配精度", input.listDecimalPlaces === 0 ? "整数" : `${input.listDecimalPlaces} 位小数`],
    ["List 容许误差", `±${input.listTolerance}`],
    ["字段总数", input.comparisons.size],
    ["一致字段", equal],
    ["不同字段", different],
    ["无法比较字段", error],
  ];

  const fieldRows = input.fields.map((field) => {
    const comparison = input.comparisons.get(field.id);
    return {
      字段名: field.name,
      备注名: field.remark ?? "",
      类型: field.type === "list" ? "List" : "Number",
      状态: statusText(comparison),
      "当前值/数量": resultValue(comparison, "primary"),
      "对比值/数量": resultValue(comparison, "comparison"),
      差值: comparison?.fieldType === "number" && comparison.numberDelta !== undefined
        ? comparison.numberDelta ?? ""
        : "",
      当前表独有: comparison?.primaryOnly.length ?? 0,
      对比表独有: comparison?.comparisonOnly.length ?? 0,
      错误信息: comparison?.error ?? "",
    };
  });

  const usedSheetNames = new Set(Array.from(reservedSheetNames, (name) => name.toLocaleLowerCase()));
  const listSheets: ComparisonExportData["listSheets"] = [];
  const primaryOnlyStatus = oneSidedStatus(input, "primary");
  const comparisonOnlyStatus = oneSidedStatus(input, "comparison");
  for (const field of input.fields) {
    const comparison = input.comparisons.get(field.id);
    if (field.type !== "list") continue;
    const rows: Array<Record<string, string | number>> = [];
    if (!comparison || comparison.fieldType !== "list" || comparison.status === "error") {
      rows.push({
        匹配状态: "无法比较",
        当前单元格: "",
        当前值: comparison?.error ?? "缺少对比结果",
        对比单元格: "",
        对比值: "",
      });
    } else {
      // One-sided differences are intentionally exported first so reconciliation starts at the top.
      for (const item of comparison.primaryOnly) {
        rows.push({
          匹配状态: primaryOnlyStatus,
          当前单元格: item.address,
          当前值: exportCellValue(item.value),
          对比单元格: "",
          对比值: "",
        });
      }
      for (const item of comparison.comparisonOnly) {
        rows.push({
          匹配状态: comparisonOnlyStatus,
          当前单元格: "",
          当前值: "",
          对比单元格: item.address,
          对比值: exportCellValue(item.value),
        });
      }
      for (const match of comparison.listMatches) {
        rows.push({
          匹配状态: "两字段集匹配",
          当前单元格: match.primary.address,
          当前值: exportCellValue(match.primary.value),
          对比单元格: match.comparison.address,
          对比值: exportCellValue(match.comparison.value),
        });
      }
    }
    listSheets.push({
      fieldId: field.id,
      fieldName: field.name,
      sheetName: uniqueListSheetName(field.name, usedSheetNames),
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
    const listSheet = XLSX.utils.json_to_sheet(listData.rows, { header: listHeaders });
    listSheet["!cols"] = [
      { wch: 14 }, { wch: 14 }, { wch: 18 }, { wch: 14 }, { wch: 18 },
    ];
    if (listData.rows.length > 0) listSheet["!autofilter"] = { ref: `A1:E${listData.rows.length + 1}` };
    XLSX.utils.book_append_sheet(workbook, listSheet, listData.sheetName);
  }
  const currentName = safeFilenamePart(input.currentWorkbookName.replace(/\.xlsx?$/i, ""));
  const comparisonName = safeFilenamePart(input.comparisonWorkbookName.replace(/\.xlsx?$/i, ""));
  const filename = `${currentName}-对比-${comparisonName}-${timestampForFilename(generatedAt)}.xlsx`;
  XLSX.writeFile(workbook, filename, { compression: true });
  return filename;
}
