import type { FieldSet, ParsedSheet, ParsedWorkbook } from "./domain";

export interface FieldSetNameMatch {
  fieldSet: FieldSet;
  sheet: ParsedSheet;
  source: "workbook" | "sheet";
  matchedName: string;
  score: number;
}

function normalizeName(value: string, isFieldSet = false): string {
  let normalized = value
    .normalize("NFKC")
    .toLocaleLowerCase("zh-CN")
    .replace(/\.(xlsx?|xls)$/i, "")
    .replace(/[\s·•_—–.。()（）[\]【】{}-]+/g, "");
  if (isFieldSet) normalized = normalized.replace(/(?:字段集|模板|规则|导入|副本)+$/g, "");
  return normalized;
}

function nameScore(fieldSetName: string, targetName: string): number {
  const field = normalizeName(fieldSetName, true);
  const target = normalizeName(targetName);
  if (!field || !target) return -1;
  if (field === target) return 10_000 + field.length * 20;
  if (field.length < 2 || target.length < 2) return -1;
  if (target.startsWith(field)) return 8_000 + field.length * 20 - (target.length - field.length);
  if (target.includes(field)) return 7_000 + field.length * 20 - (target.length - field.length);
  return -1;
}

export function matchFieldSetByTableName(workbook: ParsedWorkbook, fieldSets: readonly FieldSet[]): FieldSetNameMatch | null {
  if (workbook.sheets.length === 0 || fieldSets.length === 0) return null;
  const candidates: FieldSetNameMatch[] = [];

  for (const fieldSet of fieldSets) {
    const workbookScore = nameScore(fieldSet.name, workbook.name);
    if (workbookScore >= 0) {
      candidates.push({
        fieldSet,
        sheet: workbook.sheets[0],
        source: "workbook",
        matchedName: workbook.name,
        score: workbookScore,
      });
    }
    for (const sheet of workbook.sheets) {
      const sheetScore = nameScore(fieldSet.name, sheet.name);
      if (sheetScore < 0) continue;
      candidates.push({
        fieldSet,
        sheet,
        source: "sheet",
        matchedName: sheet.name,
        score: sheetScore + 50,
      });
    }
  }

  candidates.sort((left, right) => (
    right.score - left.score
    || normalizeName(right.fieldSet.name, true).length - normalizeName(left.fieldSet.name, true).length
    || right.fieldSet.updatedAt - left.fieldSet.updatedAt
  ));
  return candidates[0] ?? null;
}
