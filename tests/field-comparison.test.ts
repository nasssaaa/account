import assert from "node:assert/strict";
import test from "node:test";
import type { FieldDefinition, FieldResult } from "../app/domain";
import { buildComparisonExportData } from "../app/comparison-export";
import { compareFieldResults } from "../app/field-comparison";

const listField: FieldDefinition = { id: "list", name: "明细", type: "list", formula: "A1:A3" };
const numberField: FieldDefinition = { id: "number", name: "合计", type: "number", formula: "sum(明细)" };

function list(fieldId: string, addresses: string[], values: Array<string | number | null>): FieldResult {
  return { fieldId, value: { kind: "list", addresses, values } };
}

function number(value: number | null): FieldResult {
  return { fieldId: "number", value: { kind: "number", value } };
}

test("List comparison ignores addresses and element order", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2", "A3"], [100, "借", 200])]]),
    new Map([["list", list("list", ["F9", "F7", "F8"], ["借", 200, 100])]]),
  ).get("list");
  assert.equal(result?.status, "equal");
  assert.deepEqual(result?.primaryMatched.map((item) => item.address), ["A1", "A2", "A3"]);
  assert.deepEqual(result?.listMatches.map((item) => [item.primary.address, item.comparison.address]), [
    ["A1", "F8"],
    ["A2", "F9"],
    ["A3", "F7"],
  ]);
  assert.deepEqual(result?.primaryOnly, []);
});

test("List comparison rounds numeric elements to two decimal places before matching", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2", "A3"], [1.234, 1.235, -1.235])]]),
    new Map([["list", list("list", ["C1", "C2", "C3"], [1.23, 1.24, -1.24])]]),
  ).get("list");
  assert.equal(result?.status, "equal");
});

test("List comparison still reports values that round to different amounts", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1"], [1.234])]]),
    new Map([["list", list("list", ["C1"], [1.235])]]),
    { listTolerance: 0 },
  ).get("list");
  assert.equal(result?.status, "different");
  assert.deepEqual(result?.primaryOnly, [{ address: "A1", value: 1.234 }]);
  assert.deepEqual(result?.comparisonOnly, [{ address: "C1", value: 1.235 }]);
});

test("List comparison supports a caller-selected rounding precision", () => {
  const primary = new Map([["list", list("list", ["A1"], [1.234])]]);
  const comparison = new Map([["list", list("list", ["C1"], [1.232])]]);
  assert.equal(compareFieldResults([listField], primary, comparison, { listTolerance: 0 }).get("list")?.status, "equal");
  assert.equal(compareFieldResults([listField], primary, comparison, { listDecimalPlaces: 3, listTolerance: 0 }).get("list")?.status, "different");
});

test("List comparison accepts integer precision and clamps unsupported precision", () => {
  const primary = new Map([["list", list("list", ["A1"], [1.49])]]);
  const comparison = new Map([["list", list("list", ["C1"], [1.4])]]);
  assert.equal(compareFieldResults([listField], primary, comparison, { listDecimalPlaces: 0, listTolerance: 0 }).get("list")?.status, "equal");
  assert.equal(compareFieldResults([listField], primary, comparison, { listDecimalPlaces: 99, listTolerance: 0 }).get("list")?.status, "different");
});

test("List comparison allows a default numeric tolerance of plus or minus one after rounding", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2"], [88.04, 100])]]),
    new Map([["list", list("list", ["C1", "C2"], [89.04, 101])]]),
  ).get("list");
  assert.equal(result?.status, "equal");
  assert.equal(result?.listMatches.length, 2);
});

test("List comparison supports a custom tolerance and rejects values outside it", () => {
  const primary = new Map([["list", list("list", ["A1"], [10])]]);
  assert.equal(compareFieldResults(
    [listField],
    primary,
    new Map([["list", list("list", ["C1"], [10.05])]]),
    { listTolerance: 0.05 },
  ).get("list")?.status, "equal");
  assert.equal(compareFieldResults(
    [listField],
    primary,
    new Map([["list", list("list", ["C1"], [10.06])]]),
    { listTolerance: 0.05 },
  ).get("list")?.status, "different");
});

test("List tolerance matching pairs sorted numeric values one-to-one", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2"], [2.1, 1.1])]]),
    new Map([["list", list("list", ["C1", "C2"], [0.2, 1.2])]]),
    { listTolerance: 1 },
  ).get("list");
  assert.equal(result?.status, "equal");
  assert.equal(result?.listMatches.length, 2);
});

test("List comparison preserves exact matches before rounded and tolerance matches", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2"], [1.004, 1.001])]]),
    new Map([["list", list("list", ["C1", "C2"], [1.004, 1.006])]]),
    { listDecimalPlaces: 2, listTolerance: 0.01 },
  ).get("list");
  assert.deepEqual(result?.listMatches.map((item) => [item.primary.address, item.comparison.address]), [
    ["A1", "C1"],
    ["A2", "C2"],
  ]);
});

test("List comparison preserves rounded matches before considering tolerance", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2"], [0.994, 1.001])]]),
    new Map([["list", list("list", ["C1", "C2"], [0.999, 1.006])]]),
    { listDecimalPlaces: 2, listTolerance: 0.01 },
  ).get("list");
  assert.deepEqual(result?.listMatches.map((item) => [item.primary.address, item.comparison.address]), [["A2", "C1"]]);
  assert.deepEqual(result?.primaryOnly, [{ address: "A1", value: 0.994 }]);
  assert.deepEqual(result?.comparisonOnly, [{ address: "C2", value: 1.006 }]);
});

test("comparison evaluates corresponding fields from a different field set by normalized name and type", () => {
  const comparisonField: FieldDefinition = { id: "other-gold", name: "ＧＯＬＤ", type: "list", formula: "H1:H2" };
  const primaryField: FieldDefinition = { id: "gold", name: "gold", type: "list", formula: "F1:F2" };
  const result = compareFieldResults(
    [primaryField],
    new Map([["gold", list("gold", ["F2"], [88.04])]]),
    new Map([["other-gold", list("other-gold", ["H9"], [88.04])]]),
    { listDecimalPlaces: 0, comparisonFields: [comparisonField] },
  ).get("gold");
  assert.equal(result?.status, "equal");
  assert.deepEqual(result?.primaryMatched, [{ address: "F2", value: 88.04 }]);
});

test("comparison reports a missing same-name field instead of evaluating the wrong formula", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1"], [88.04])]]),
    new Map([["other", list("other", ["H9"], [88.04])]]),
    { comparisonFields: [{ id: "other", name: "其他", type: "list", formula: "H9" }] },
  ).get("list");
  assert.equal(result?.status, "error");
  assert.match(result?.error ?? "", /缺少同名 List 字段/);
});

test("List comparison reports unmatched duplicate values and their source cells", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2", "A3"], [100, 100, 200])]]),
    new Map([["list", list("list", ["C1", "C2", "C3"], [100, 300, 200])]]),
  ).get("list");
  assert.equal(result?.status, "different");
  assert.deepEqual(result?.primaryMatched.map((item) => item.address), ["A1", "A3"]);
  assert.deepEqual(result?.primaryOnly, [{ address: "A2", value: 100 }]);
  assert.deepEqual(result?.comparisonOnly, [{ address: "C2", value: 300 }]);
});

test("Number comparison reports the two results and their delta", () => {
  const result = compareFieldResults(
    [numberField],
    new Map([["number", number(125.5)]]),
    new Map([["number", number(120)]]),
  ).get("number");
  assert.equal(result?.status, "different");
  assert.equal(result?.numberDelta, 5.5);
});

test("Number comparison tolerates ordinary floating-point noise", () => {
  const result = compareFieldResults(
    [numberField],
    new Map([["number", number(0.1 + 0.2)]]),
    new Map([["number", number(0.3)]]),
  ).get("number");
  assert.equal(result?.status, "equal");
});

test("calculation errors are shown as unavailable comparisons", () => {
  const result = compareFieldResults(
    [numberField],
    new Map([["number", { fieldId: "number", error: "公式错误" }]]),
    new Map([["number", number(0)]]),
  ).get("number");
  assert.equal(result?.status, "error");
  assert.equal(result?.error, "公式错误");
});

test("comparison export contains matched and one-sided List details", () => {
  const comparisons = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2"], [88.04, 100])]]),
    new Map([["list", list("list", ["H9", "H10"], [88.04, 200])]]),
    { listDecimalPlaces: 2 },
  );
  const exported = buildComparisonExportData({
    currentWorkbookName: "当前.xlsx",
    currentSheetName: "Sheet1",
    currentFieldSetName: "当前字段集",
    comparisonWorkbookName: "对比.xlsx",
    comparisonSheetName: "明细",
    comparisonFieldSetName: "对比字段集",
    listDecimalPlaces: 2,
    listTolerance: 1,
    fields: [listField],
    comparisons,
    generatedAt: new Date("2026-08-26T08:00:00Z"),
  });
  assert.equal(exported.listSheets.length, 1);
  assert.equal(exported.listSheets[0].fieldName, "明细");
  assert.equal(exported.listSheets[0].sheetName, "明细");
  assert.deepEqual(exported.listSheets[0].rows, [
    { 匹配状态: "仅 当前字段集", 当前单元格: "A2", 当前值: 100, 对比单元格: "", 对比值: "" },
    { 匹配状态: "仅 对比字段集", 当前单元格: "", 当前值: "", 对比单元格: "H10", 对比值: 200 },
    { 匹配状态: "两字段集匹配", 当前单元格: "A1", 当前值: 88.04, 对比单元格: "H9", 对比值: 88.04 },
  ]);
  assert.equal(exported.fieldRows[0].当前表独有, 1);
  assert.equal(exported.fieldRows[0].对比表独有, 1);
  assert.ok(exported.overviewRows.some(([label, value]) => label === "List 容许误差" && value === "±1"));
});

test("comparison export disambiguates one-sided rows when both field sets share a name", () => {
  const comparisons = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1"], [100])]]),
    new Map([["list", list("list", ["B1"], [200])]]),
    { listTolerance: 0 },
  );
  const exported = buildComparisonExportData({
    currentWorkbookName: "甲.xlsx",
    currentSheetName: "Sheet1",
    currentFieldSetName: "共用字段集",
    comparisonWorkbookName: "乙.xlsx",
    comparisonSheetName: "Sheet1",
    comparisonFieldSetName: "共用字段集",
    listDecimalPlaces: 2,
    listTolerance: 0,
    fields: [listField],
    comparisons,
  });
  assert.deepEqual(exported.listSheets[0].rows.map((row) => row.匹配状态), [
    "仅 共用字段集（甲.xlsx）",
    "仅 共用字段集（乙.xlsx）",
  ]);
});

test("comparison export gives each List field a unique Excel-safe worksheet", () => {
  const longName = "这是一个长度超过三十一字符的List字段名称用于测试工作表截断";
  const fields: FieldDefinition[] = [
    { id: "first", name: longName, type: "list", formula: "A1" },
    { id: "second", name: `${longName}二`, type: "list", formula: "B1" },
    numberField,
  ];
  const comparisons = compareFieldResults(
    fields,
    new Map([
      ["first", list("first", ["A1"], [1])],
      ["second", list("second", ["B1"], [2])],
      ["number", number(3)],
    ]),
    new Map([
      ["first", list("first", ["C1"], [1])],
      ["second", list("second", ["D1"], [2])],
      ["number", number(3)],
    ]),
  );
  const exported = buildComparisonExportData({
    currentWorkbookName: "当前.xlsx",
    currentSheetName: "Sheet1",
    currentFieldSetName: "当前字段集",
    comparisonWorkbookName: "对比.xlsx",
    comparisonSheetName: "Sheet1",
    comparisonFieldSetName: "对比字段集",
    listDecimalPlaces: 2,
    listTolerance: 1,
    fields,
    comparisons,
  });
  assert.equal(exported.listSheets.length, 2);
  assert.ok(exported.listSheets.every((sheet) => sheet.sheetName.length <= 31));
  assert.notEqual(exported.listSheets[0].sheetName, exported.listSheets[1].sheetName);
});
