import assert from "node:assert/strict";
import test from "node:test";
import type { FieldSet, ParsedSheet, ParsedWorkbook } from "../app/domain";
import { matchFieldSetByTableName } from "../app/field-set-matching";

function fieldSet(id: string, name: string, updatedAt = 1): FieldSet {
  return { id, name, version: 1, fields: [], createdAt: 1, updatedAt };
}

function sheet(id: string, name: string): ParsedSheet {
  return { id, name, rowCount: 1, colCount: 1, cells: [[{ value: null, display: "" }]] };
}

function workbook(name: string, sheets: ParsedSheet[]): ParsedWorkbook {
  return { id: "book", name, sheets };
}

test("matches a newly imported workbook by its filename", () => {
  const match = matchFieldSetByTableName(
    workbook("宝树6.1.xlsx", [sheet("sheet-1", "客户对账单")]),
    [fieldSet("baoshu", "宝树"), fieldSet("hongfu", "洪福")],
  );
  assert.equal(match?.fieldSet.id, "baoshu");
  assert.equal(match?.source, "workbook");
  assert.equal(match?.sheet.id, "sheet-1");
});

test("matches by worksheet name and selects the matched worksheet", () => {
  const match = matchFieldSetByTableName(
    workbook("8月对账.xlsx", [sheet("summary", "汇总"), sheet("detail", "恒达福黄金对账单")]),
    [fieldSet("gold", "恒达福黄金"), fieldSet("other", "宝树")],
  );
  assert.equal(match?.fieldSet.id, "gold");
  assert.equal(match?.source, "sheet");
  assert.equal(match?.sheet.id, "detail");
});

test("prefers the longest specific field-set name when multiple names are contained", () => {
  const match = matchFieldSetByTableName(
    workbook("恒达福黄金2026.08.xlsx", [sheet("sheet-1", "明细")]),
    [fieldSet("short", "恒达福"), fieldSet("specific", "恒达福黄金")],
  );
  assert.equal(match?.fieldSet.id, "specific");
});

test("ignores unrelated names and strips common field-set suffixes", () => {
  const suffixed = matchFieldSetByTableName(
    workbook("鑫韵6.4.xls", [sheet("sheet-1", "对账单")]),
    [fieldSet("xinyun", "鑫韵字段集")],
  );
  assert.equal(suffixed?.fieldSet.id, "xinyun");
  assert.equal(matchFieldSetByTableName(workbook("未知客户.xlsx", [sheet("sheet-1", "明细")]), [fieldSet("xinyun", "鑫韵")]), null);
  assert.equal(matchFieldSetByTableName(workbook("黄金.xlsx", [sheet("sheet-1", "明细")]), [fieldSet("gold", "恒达福黄金")]), null);
});
