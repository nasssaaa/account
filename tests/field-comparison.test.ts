import assert from "node:assert/strict";
import test from "node:test";
import type { CellPrimitive, FieldDefinition, FieldResult, ParsedSheet } from "../app/domain";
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

function exportSheet(name: string, rowCount: number, colCount: number, rows: Record<number, CellPrimitive[]> = {}): ParsedSheet {
  const cells: ParsedSheet["cells"] = Array.from({ length: rowCount }, () => (
    Array.from({ length: colCount }, () => ({ value: null, display: "" }))
  ));
  for (const [rowNumber, values] of Object.entries(rows)) {
    const row = Number(rowNumber) - 1;
    values.forEach((value, column) => {
      cells[row][column] = { value, display: value === null ? "" : String(value) };
    });
  }
  return { id: `sheet-${name}`, name, rowCount, colCount, cells };
}

test("List comparison ignores addresses and element order", () => {
  const result = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2", "A3"], [100, "借", 200])]]),
    new Map([["list", list("list", ["F9", "F7", "F8"], ["借", 200, 100])]]),
  ).get("list");
  assert.equal(result?.status, "equal");
  assert.deepEqual(result?.primaryMatched.map((item) => item.address), ["A1", "A2", "A3"]);
  assert.deepEqual(result?.listMatches.map((item) => [item.primary.address, item.comparison.address, item.method]), [
    ["A1", "F8", "exact"],
    ["A2", "F9", "exact"],
    ["A3", "F7", "exact"],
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
  assert.deepEqual(result?.listMatches.map((item) => item.method), ["rounded", "rounded", "rounded"]);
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
  assert.deepEqual(result?.listMatches.map((item) => item.method), ["tolerance", "tolerance"]);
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

test("Number comparison uses the selected rounding precision for status and delta", () => {
  const result = compareFieldResults(
    [numberField],
    new Map([["number", number(45.1600004)]]),
    new Map([["number", number(45.1599996)]]),
    { numberDecimalPlaces: 2 },
  ).get("number");
  assert.equal(result?.status, "equal");
  assert.equal(result?.numberDelta, 0);
});

test("Number comparison remains different when rounded values differ", () => {
  const result = compareFieldResults(
    [numberField],
    new Map([["number", number(45.14)]]),
    new Map([["number", number(45.16)]]),
    { numberDecimalPlaces: 2 },
  ).get("number");
  assert.equal(result?.status, "different");
  assert.equal(result?.numberDelta, -0.02);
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
  const currentSheet = exportSheet("Sheet1", 2, 3, {
    1: [88.04, "当前匹配", "M-001"],
    2: [100, "当前差异", "M-002"],
  });
  const comparisonSheet = exportSheet("明细", 10, 8, {
    9: ["对比匹配", "D-009", null, null, null, null, null, 88.04],
    10: ["对比差异", "D-010", null, null, null, null, null, 200],
  });
  const comparisons = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2"], [88.04, 100])]]),
    new Map([["list", list("list", ["H9", "H10"], [88.04, 200])]]),
    { listDecimalPlaces: 2 },
  );
  const exported = buildComparisonExportData({
    currentWorkbookName: "当前.xlsx",
    currentSheetName: "Sheet1",
    currentSheet,
    currentFieldSetName: "当前字段集",
    comparisonWorkbookName: "对比.xlsx",
    comparisonSheetName: "明细",
    comparisonSheet,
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
  assert.deepEqual(exported.listSheets[0].rows.map((row) => ({
    状态: row.状态,
    本表单元格: row.本表单元格,
    本表值: row.本表值,
    对方表单元格: row.对方表单元格,
    对方表值: row.对方表值,
  })), [
    { 状态: "仅 当前字段集", 本表单元格: "A2", 本表值: 100, 对方表单元格: "", 对方表值: "" },
    { 状态: "仅 对比字段集", 本表单元格: "", 本表值: "", 对方表单元格: "H10", 对方表值: 200 },
    { 状态: "精确匹配", 本表单元格: "A1", 本表值: 88.04, 对方表单元格: "H9", 对方表值: 88.04 },
  ]);
  assert.deepEqual(exported.listSheets[0].headers, [
    "状态", "本表值", "对方表值", "本表单元格", "对方表单元格",
    "来源文件", "来源工作表", "来源行号", "错误信息",
    "差异所在整行-A列", "差异所在整行-B列", "差异所在整行-C列", "差异所在整行-D列",
    "差异所在整行-E列", "差异所在整行-F列", "差异所在整行-G列", "差异所在整行-H列",
  ]);
  assert.equal(exported.listSheets[0].rows[0]["来源文件"], "当前.xlsx");
  assert.equal(exported.listSheets[0].rows[0]["来源行号"], 2);
  assert.equal(exported.listSheets[0].rows[0]["差异所在整行-A列"], 100);
  assert.equal(exported.listSheets[0].rows[0]["差异所在整行-B列"], "当前差异");
  assert.equal(exported.listSheets[0].rows[0]["差异所在整行-C列"], "M-002");
  assert.equal(exported.listSheets[0].rows[1]["来源文件"], "对比.xlsx");
  assert.equal(exported.listSheets[0].rows[1]["来源行号"], 10);
  assert.equal(exported.listSheets[0].rows[1]["差异所在整行-A列"], "对比差异");
  assert.equal(exported.listSheets[0].rows[1]["差异所在整行-B列"], "D-010");
  assert.equal(exported.listSheets[0].rows[1]["差异所在整行-H列"], 200);
  assert.equal(exported.listSheets[0].rows[2]["差异所在整行-A列"], "");
  assert.equal(exported.fieldRows[0].仅本表数量, 1);
  assert.equal(exported.fieldRows[0].仅对方表数量, 1);
  assert.ok(exported.overviewRows.some(([label, value]) => label === "允许相差" && value === "±1"));
});

test("comparison export labels every successful List matching method and tolerance", () => {
  const currentSheet = exportSheet("本表", 3, 1, { 1: [100], 2: [1.234], 3: [10] });
  const comparisonSheet = exportSheet("对方表", 3, 1, { 1: [100], 2: [1.232], 3: [10.5] });
  const comparisons = compareFieldResults(
    [listField],
    new Map([["list", list("list", ["A1", "A2", "A3"], [100, 1.234, 10])]]),
    new Map([["list", list("list", ["A1", "A2", "A3"], [100, 1.232, 10.5])]]),
    { listDecimalPlaces: 2, listTolerance: 1 },
  );
  const exported = buildComparisonExportData({
    currentWorkbookName: "本表.xlsx",
    currentSheetName: "本表",
    currentSheet,
    currentFieldSetName: "字段集",
    comparisonWorkbookName: "对方表.xlsx",
    comparisonSheetName: "对方表",
    comparisonSheet,
    comparisonFieldSetName: "字段集",
    listDecimalPlaces: 2,
    listTolerance: 1,
    fields: [listField],
    comparisons,
  });
  assert.deepEqual(exported.listSheets[0].rows.map((row) => row.状态), [
    "精确匹配",
    "四舍五入匹配",
    "容许误差匹配（±1）",
  ]);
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
    currentSheet: exportSheet("甲", 1, 2, { 1: [100, "甲行"] }),
    currentFieldSetName: "共用字段集",
    comparisonWorkbookName: "乙.xlsx",
    comparisonSheetName: "Sheet1",
    comparisonSheet: exportSheet("乙", 1, 2, { 1: ["乙行", 200] }),
    comparisonFieldSetName: "共用字段集",
    listDecimalPlaces: 2,
    listTolerance: 0,
    fields: [listField],
    comparisons,
  });
  assert.deepEqual(exported.listSheets[0].rows.map((row) => row.状态), [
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
    currentSheet: exportSheet("当前", 1, 4),
    currentFieldSetName: "当前字段集",
    comparisonWorkbookName: "对比.xlsx",
    comparisonSheetName: "Sheet1",
    comparisonSheet: exportSheet("对比", 1, 4),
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
