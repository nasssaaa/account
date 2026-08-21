import assert from "node:assert/strict";
import test from "node:test";
import type { FieldDefinition } from "../app/domain";
import { evaluateFieldSet, resolveList } from "../app/formula-engine";
import { sampleWorkbook, starterFieldSet } from "../app/sample-data";

const salesSheet = sampleWorkbook.sheets[0];

test("resolves a dynamic numeric list without the header", () => {
  const list = resolveList("start(C, value is number):end(C, value is number)", salesSheet);
  assert.deepEqual(list.addresses, ["C2", "C3", "C4", "C5", "C6", "C7", "C8"]);
  assert.equal(list.values.length, 7);
});

test("evaluates dependent list and number fields", () => {
  const results = evaluateFieldSet(starterFieldSet.fields, salesSheet);
  const profit = results.get("field-profit");
  assert.equal(profit?.error, undefined);
  assert.deepEqual(profit?.value, { kind: "number", value: 243100 });
});

test("detects circular number dependencies", () => {
  const fields: FieldDefinition[] = [
    { id: "a", name: "a", type: "number", formula: "b + 1" },
    { id: "b", name: "b", type: "number", formula: "a + 1" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("a")?.error ?? "", /循环引用/);
  assert.match(results.get("b")?.error ?? "", /循环引用/);
});

test("accepts the original legacy non-null condition wording", () => {
  const list = resolveList("start(A, if(object is not null)):end(A, if(object is not null))", salesSheet);
  assert.equal(list.addresses[0], "A1");
  assert.equal(list.addresses.at(-1), "A8");
});

test("start and end support multiple conditions joined by and", () => {
  const list = resolveList(
    "start(C, value is number and value >= 150000):end(C, value is number and value < 150000)",
    salesSheet,
  );
  assert.deepEqual(list.addresses, ["C4", "C5", "C6", "C7"]);
});

test("filter supports or, not, grouping, and logical precedence", () => {
  const alternatives = resolveList('filter(A:A, value == "华东区" or value == "西南区")', salesSheet);
  assert.deepEqual(alternatives.addresses, ["A2", "A5", "A6"]);

  const negatedGroup = resolveList('filter(A:A, not (value == "区域" or value == "华东区"))', salesSheet);
  assert.deepEqual(negatedGroup.addresses, ["A3", "A4", "A5", "A7", "A8"]);

  const precedence = resolveList("filter(C:C, value < 100000 or value > 200000 and value is number)", salesSheet);
  assert.deepEqual(precedence.addresses, ["C3", "C5", "C8"]);
});

test("filter supports row lambdas and returns cells from the target column", () => {
  const list = resolveList('filter(C, row => row.A == "华东区")', salesSheet);
  assert.deepEqual(list.addresses, ["C2", "C6"]);
  assert.deepEqual(list.values, [128400, 172300]);
});

test("filter row lambdas combine same-row columns and compound conditions", () => {
  const regional = resolveList('filter(C, row => row.A == "华东区" and row.C > 150000)', salesSheet);
  assert.deepEqual(regional.addresses, ["C6"]);

  const compared = resolveList("filter(C, row => row.C is number and row.C > row.D)", salesSheet);
  assert.deepEqual(compared.addresses, ["C2", "C3", "C4", "C5", "C6", "C7", "C8"]);
});

test("filter accepts custom and parenthesized lambda parameter names", () => {
  const custom = resolveList('filter(C, r => r.A == "西南区")', salesSheet);
  assert.deepEqual(custom.addresses, ["C5"]);

  const parenthesized = resolveList('filter(C, (item) => item.A == "华北区")', salesSheet);
  assert.deepEqual(parenthesized.addresses, ["C4", "C8"]);
});

test("filter validates lambda row references and target columns", () => {
  assert.throws(
    () => resolveList('filter(C, row => other.A == "华东区")', salesSheet),
    /未知的行参数：other/,
  );
  assert.throws(
    () => resolveList("filter(C, row => row.Z is number)", salesSheet),
    /工作表中不存在 Z 列/,
  );
  assert.throws(
    () => resolveList("filter(C:D, row => row.C is number)", salesSheet),
    /第一个参数必须是单列/,
  );
  assert.throws(
    () => resolveList("filter(C, row => )", salesSheet),
    /Lambda 条件不能为空/,
  );
});

test("logical conditions validate every branch and report incomplete expressions", () => {
  assert.throws(
    () => resolveList("start(C, value is number or unsupported):end(C, value is number)", salesSheet),
    /暂不支持的条件：unsupported/,
  );
  assert.throws(
    () => resolveList("start(C, value is number and):end(C, value is number)", salesSheet),
    /and 右侧缺少条件/,
  );
});

test("treats start and end as cell endpoints in mixed ranges", () => {
  const list = resolveList("F2:end(C, value is number)", salesSheet);
  assert.equal(list.addresses[0], "C2");
  assert.equal(list.addresses.at(-1), "F8");
  assert.equal(list.addresses.length, 28);

  const reverse = resolveList("start(C, value is number):F8", salesSheet);
  assert.deepEqual(reverse.addresses, list.addresses);
});

test("start and end support forward and reverse match ordinals", () => {
  const list = resolveList("start(C, value is number, 3):end(C, value is number, 2)", salesSheet);
  assert.deepEqual(list.addresses, ["C4", "C5", "C6", "C7"]);
});

test("start and end keep the first match as the default ordinal", () => {
  const implicit = resolveList("start(C, value is number):end(C, value is number)", salesSheet);
  const explicit = resolveList("start(C, value is number, 1):end(C, value is number, 1)", salesSheet);
  assert.deepEqual(explicit, implicit);
});

test("start and end reject invalid or unavailable ordinals", () => {
  assert.throws(
    () => resolveList("start(C, value is number, 0):end(C, value is number)", salesSheet),
    /第三个参数必须是大于 0 的整数/,
  );
  assert.throws(
    () => resolveList("start(C, value is number, 8):end(C, value is number)", salesSheet),
    /第 8 个/,
  );
});
