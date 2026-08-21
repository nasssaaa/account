import assert from "node:assert/strict";
import test from "node:test";
import type { FieldSet, ParsedWorkbook } from "../app/domain";
import { collapseFieldSetVersions, toSavedWorkbookSummary } from "../app/fieldset-storage";

function fieldSet(id: string, name: string, version: number, updatedAt: number): FieldSet {
  return { id, name, version, fields: [], createdAt: 1, updatedAt };
}

test("collapses saved field-set versions to one current record per name", () => {
  const collapsed = collapseFieldSetVersions([
    fieldSet("sales-v1", "销售", 1, 10),
    fieldSet("sales-v3", "销售", 3, 30),
    fieldSet("sales-v2", "销售", 2, 40),
    fieldSet("cost", "成本", 1, 20),
  ]);

  assert.deepEqual(collapsed.fieldSets.map((item) => item.id), ["sales-v3", "cost"]);
  assert.deepEqual(collapsed.fieldSets.map((item) => item.version), [1, 1]);
  assert.deepEqual(new Set(collapsed.obsoleteIds), new Set(["sales-v1", "sales-v2"]));
});

test("converts legacy full workbook records to lightweight summaries", () => {
  const workbook: ParsedWorkbook = {
    id: "workbook-old",
    name: "旧格式.xlsx",
    sheets: [
      { id: "sheet-1", name: "一月", rowCount: 0, colCount: 0, cells: [] },
      { id: "sheet-2", name: "二月", rowCount: 0, colCount: 0, cells: [] },
    ],
  };

  assert.deepEqual(toSavedWorkbookSummary({ id: workbook.id, workbook, updatedAt: 42 }), {
    id: "workbook-old",
    name: "旧格式.xlsx",
    sheetCount: 2,
    updatedAt: 42,
  });
});
