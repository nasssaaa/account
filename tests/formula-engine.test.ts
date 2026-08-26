import assert from "node:assert/strict";
import test from "node:test";
import type { FieldDefinition, ParsedSheet } from "../app/domain";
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

test("number if returns the selected Number branch", () => {
  const fields: FieldDefinition[] = [
    { id: "base", name: "base", type: "number", formula: "10" },
    { id: "larger", name: "larger", type: "number", formula: "if(base > 5, base * 2, 0)" },
    { id: "fallback", name: "fallback", type: "number", formula: "if(base < 5, 1, base + 5)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("larger")?.value, { kind: "number", value: 20 });
  assert.deepEqual(results.get("fallback")?.value, { kind: "number", value: 15 });
});

test("number if supports cell type checks and safely falls back for non-numeric cells", () => {
  const typedSheet: ParsedSheet = {
    id: "typed",
    name: "类型判断",
    rowCount: 5,
    colCount: 9,
    cells: Array.from({ length: 5 }, () => Array.from({ length: 9 }, () => ({ value: null, display: "" }))),
  };
  typedSheet.cells[4][8] = { value: 15, display: "15" };
  typedSheet.cells[3][8] = { value: "小计", display: "小计" };

  const fields: FieldDefinition[] = [
    { id: "numeric-cell", name: "numericCell", type: "number", formula: "if(I5 is number, I5, 0)" },
    { id: "text-fallback", name: "textFallback", type: "number", formula: "if(I4 is number, I4, 0)" },
    { id: "not-number", name: "notNumber", type: "number", formula: "if(I4 is not number, 1, 0)" },
  ];
  const results = evaluateFieldSet(fields, typedSheet);
  assert.deepEqual(results.get("numeric-cell")?.value, { kind: "number", value: 15 });
  assert.deepEqual(results.get("text-fallback")?.value, { kind: "number", value: 0 });
  assert.deepEqual(results.get("not-number")?.value, { kind: "number", value: 1 });
});

test("Number formulas treat direct blank cell references as zero", () => {
  const blankSheet: ParsedSheet = {
    id: "blank-number-cells",
    name: "空白数值",
    rowCount: 4,
    colCount: 9,
    cells: Array.from({ length: 4 }, () => Array.from({ length: 9 }, () => ({ value: null, display: "" }))),
  };
  blankSheet.cells[3][7] = { value: "", display: "" };
  blankSheet.cells[3][6] = { value: "合计", display: "合计" };

  const fields: FieldDefinition[] = [
    { id: "blank-null", name: "blankNull", type: "number", formula: "I4" },
    { id: "blank-text", name: "blankText", type: "number", formula: "H4 + 5" },
    { id: "blank-condition", name: "blankCondition", type: "number", formula: "if(I4 == 0, 1, 0)" },
    { id: "real-text", name: "realText", type: "number", formula: "G4" },
    { id: "outside", name: "outside", type: "number", formula: "J4" },
  ];
  const results = evaluateFieldSet(fields, blankSheet);
  assert.deepEqual(results.get("blank-null")?.value, { kind: "number", value: 0 });
  assert.deepEqual(results.get("blank-text")?.value, { kind: "number", value: 5 });
  assert.deepEqual(results.get("blank-condition")?.value, { kind: "number", value: 1 });
  assert.match(results.get("real-text")?.error ?? "", /G4 不是数值单元格/);
  assert.match(results.get("outside")?.error ?? "", /工作表中不存在 J4 单元格/);
});

test("Number formulas coerce a single-element List to Number", () => {
  const fields: FieldDefinition[] = [
    { id: "single", name: "single", type: "list", formula: "C2:C2" },
    { id: "direct", name: "direct", type: "number", formula: "single" },
    { id: "literal", name: "literal", type: "number", formula: "[C3] + 200" },
    { id: "condition", name: "condition", type: "number", formula: "if(single > 100000, single, 0)" },
    { id: "type-check", name: "typeCheck", type: "number", formula: "if(single is number, 1, 0)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("direct")?.value, { kind: "number", value: 128400 });
  assert.deepEqual(results.get("literal")?.value, { kind: "number", value: 97000 });
  assert.deepEqual(results.get("condition")?.value, { kind: "number", value: 128400 });
  assert.deepEqual(results.get("type-check")?.value, { kind: "number", value: 1 });
});

test("single-element List Number coercion accepts numeric text and blanks", () => {
  const conversionSheet: ParsedSheet = {
    id: "list-number-coercion",
    name: "列表数值转换",
    rowCount: 3,
    colCount: 1,
    cells: [
      [{ value: " 12.5 ", display: "12.5" }],
      [{ value: "", display: "" }],
      [{ value: null, display: "" }],
    ],
  };
  const fields: FieldDefinition[] = [
    { id: "numeric-text", name: "numericText", type: "number", formula: "[A1]" },
    { id: "empty-text", name: "emptyText", type: "number", formula: "[A2]" },
    { id: "blank", name: "blank", type: "number", formula: "[A3]" },
  ];
  const results = evaluateFieldSet(fields, conversionSheet);
  assert.deepEqual(results.get("numeric-text")?.value, { kind: "number", value: 12.5 });
  assert.deepEqual(results.get("empty-text")?.value, { kind: "number", value: 0 });
  assert.deepEqual(results.get("blank")?.value, { kind: "number", value: 0 });
});

test("Number formulas reject empty, multi-element, and non-convertible Lists", () => {
  const fields: FieldDefinition[] = [
    { id: "empty", name: "empty", type: "list", formula: "[]" },
    { id: "many", name: "many", type: "list", formula: "C2:C3" },
    { id: "text", name: "text", type: "list", formula: "A2:A2" },
    { id: "empty-number", name: "emptyNumber", type: "number", formula: "empty" },
    { id: "many-number", name: "manyNumber", type: "number", formula: "many + 1" },
    { id: "text-number", name: "textNumber", type: "number", formula: "text" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("empty-number")?.error ?? "", /当前包含 0 个元素/);
  assert.match(results.get("many-number")?.error ?? "", /当前包含 2 个元素/);
  assert.match(results.get("text-number")?.error ?? "", /唯一元素 A2 不能转换为 Number/);
});

test("Number formulas finish List method chains before single-element conversion", () => {
  const chainSheet: ParsedSheet = {
    id: "number-list-chain",
    name: "客户对账单",
    rowCount: 7,
    colCount: 10,
    cells: Array.from({ length: 7 }, () => Array.from({ length: 10 }, () => ({ value: null, display: "" }))),
  };
  chainSheet.cells[4][9] = { value: "期末", display: "期末" };
  chainSheet.cells[5][9] = { value: 245.5, display: "245.5" };
  const fields: FieldDefinition[] = [
    { id: "start-offset", name: "moneyStart", type: "number", formula: 'start(J, row => row.J == "期末", 1).offset(1)' },
  ];
  const results = evaluateFieldSet(fields, chainSheet);
  assert.deepEqual(results.get("start-offset")?.value, { kind: "number", value: 245.5 });
});

test("Number formulas accept single results from filter and chained List fields", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "filter(C, row => row.C is number)" },
    { id: "last", name: "last", type: "number", formula: "income.dropFirst(6)" },
    { id: "filtered", name: "filtered", type: "number", formula: "filter(C, row => row.C > 200000)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("last")?.value, { kind: "number", value: 201500 });
  assert.deepEqual(results.get("filtered")?.value, { kind: "number", value: 201500 });
});

test("number if supports logical conditions, grouping, aggregates, and nesting", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "start(C, value is number):end(C, value is number)" },
    { id: "base", name: "base", type: "number", formula: "10" },
    { id: "logical", name: "logical", type: "number", formula: "if(base > 5 and (base < 20 or base == 0), 1, 0)" },
    { id: "negated", name: "negated", type: "number", formula: "if(not (base == 10), 1, 2)" },
    { id: "aggregate", name: "aggregate", type: "number", formula: "if(sum(income) > 0, sum(income), 0)" },
    { id: "nested", name: "nested", type: "number", formula: "if(base > 0, if(base == 10, 100, 50), 0)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("logical")?.value, { kind: "number", value: 1 });
  assert.deepEqual(results.get("negated")?.value, { kind: "number", value: 2 });
  assert.deepEqual(results.get("aggregate")?.value, { kind: "number", value: 958700 });
  assert.deepEqual(results.get("nested")?.value, { kind: "number", value: 100 });
});

test("number if only evaluates the selected branch", () => {
  const fields: FieldDefinition[] = [
    { id: "base", name: "base", type: "number", formula: "10" },
    { id: "true-branch", name: "trueBranch", type: "number", formula: "if(base > 0, 10, 1 / 0)" },
    { id: "false-branch", name: "falseBranch", type: "number", formula: "if(base < 0, 1 / 0, 20)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("true-branch")?.value, { kind: "number", value: 10 });
  assert.deepEqual(results.get("false-branch")?.value, { kind: "number", value: 20 });
});

test("number if rejects List conditions and selected List return values", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "start(C, value is number):end(C, value is number)" },
    { id: "list-condition", name: "listCondition", type: "number", formula: "if(income > 0, 1, 0)" },
    { id: "list-result", name: "listResult", type: "number", formula: "if(1 > 0, income, 0)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("list-condition")?.error ?? "", /List 不能直接参与四则运算/);
  assert.match(results.get("list-result")?.error ?? "", /符合条件的返回值必须是 Number.*List 不能直接参与四则运算/);
});

test("number if validates its condition and argument count", () => {
  const fields: FieldDefinition[] = [
    { id: "base", name: "base", type: "number", formula: "10" },
    { id: "no-comparison", name: "noComparison", type: "number", formula: "if(base, 1, 0)" },
    { id: "missing-branch", name: "missingBranch", type: "number", formula: "if(base > 0, 1)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("no-comparison")?.error ?? "", /条件需要使用/);
  assert.match(results.get("missing-branch")?.error ?? "", /需要条件、符合时返回值、不符合时返回值三个参数/);
});

test("list if returns the selected List field and supports Number field conditions", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "filter(C, row => row.C is number)" },
    { id: "cost", name: "cost", type: "list", formula: "filter(D, row => row.D is number)" },
    { id: "mode", name: "mode", type: "number", formula: "1" },
    { id: "selected", name: "selected", type: "list", formula: "if(mode > 0, income, cost)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("selected")?.value, results.get("income")?.value);
});

test("list if supports direct formulas, aggregates, nesting, and lazy branches", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "filter(C, row => row.C is number)" },
    { id: "cost", name: "cost", type: "list", formula: "filter(D, row => row.D is number)" },
    { id: "direct", name: "direct", type: "list", formula: "if(C2 > 0, A2:A3, B2:B3)" },
    { id: "aggregate", name: "aggregate", type: "list", formula: "if(sum(income) > sum(cost), income, cost)" },
    { id: "nested", name: "nested", type: "list", formula: "if(C2 > 0, if(C3 > 0, income, cost), missingList)" },
    { id: "lazy-number", name: "lazyNumber", type: "list", formula: "if(C2 > 0, income, 123)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual((results.get("direct")?.value as { addresses?: string[] })?.addresses, ["A2", "A3"]);
  assert.deepEqual(results.get("aggregate")?.value, results.get("income")?.value);
  assert.deepEqual(results.get("nested")?.value, results.get("income")?.value);
  assert.deepEqual(results.get("lazy-number")?.value, results.get("income")?.value);
});

test("list if rejects a selected Number return value", () => {
  const fields: FieldDefinition[] = [
    { id: "amount", name: "amount", type: "number", formula: "10" },
    { id: "invalid", name: "invalid", type: "list", formula: "if(amount > 0, amount, A1:A2)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("invalid")?.error ?? "", /符合条件的返回值必须是 List.*amount 是 Number 字段/);
});

test("list literals support empty lists, cells, ranges, nesting, and list formulas", () => {
  assert.deepEqual(resolveList("[]", salesSheet), { kind: "list", addresses: [], values: [] });

  const literal = resolveList("[A2:A3, [C2, C3], filter(D, row => row.D > 100000)]", salesSheet);
  assert.deepEqual(literal.addresses, ["A2", "A3", "C2", "C3", "D4", "D6", "D8"]);
  assert.deepEqual(literal.values, ["华东区", "华南区", 128400, 96800, 110900, 129800, 158700]);

  const mapped = resolveList("map([C2, C3], row => row.C - row.D)", salesSheet);
  assert.deepEqual(mapped.addresses, ["C2", "C3"]);
  assert.deepEqual(mapped.values, [34200, 24300]);
});

test("list literals combine List fields and can be aggregated by Number formulas", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "filter(C, row => row.C is number)" },
    { id: "cost", name: "cost", type: "list", formula: "filter(D, row => row.D is number)" },
    { id: "combined", name: "combined", type: "list", formula: "[income, cost]" },
    { id: "total", name: "total", type: "number", formula: "sum([income, cost])" },
    { id: "empty-total", name: "emptyTotal", type: "number", formula: "sum([])" },
    { id: "conditional", name: "conditional", type: "list", formula: "if(C2 > 0, [A2, A3], [B2, B3])" },
    { id: "empty", name: "empty", type: "list", formula: "if(C2 < 0, income, [])" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  const combined = results.get("combined")?.value;
  assert.equal(combined?.kind, "list");
  assert.equal(combined?.kind === "list" ? combined.addresses.length : -1, 14);
  assert.deepEqual(results.get("total")?.value, { kind: "number", value: 1674300 });
  assert.deepEqual(results.get("empty-total")?.value, { kind: "number", value: 0 });
  assert.deepEqual(results.get("conditional")?.value, { kind: "list", addresses: ["A2", "A3"], values: ["华东区", "华南区"] });
  assert.deepEqual(results.get("empty")?.value, { kind: "list", addresses: [], values: [] });
});

test("List addition concatenates Lists in order and preserves source addresses", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "C2:C3" },
    { id: "cost", name: "cost", type: "list", formula: "D2:D4" },
    { id: "combined", name: "combined", type: "list", formula: "income + cost" },
    { id: "total", name: "total", type: "number", formula: "sum(income + cost)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("combined")?.value, {
    kind: "list",
    addresses: ["C2", "C3", "D2", "D3", "D4"],
    values: [128400, 96800, 94200, 72500, 110900],
  });
  assert.deepEqual(results.get("total")?.value, { kind: "number", value: 502800 });
});

test("List addition respects method precedence and parenthesized chaining", () => {
  assert.deepEqual(resolveList("[A2, A3] + [C2, C3].dropFirst(1)", salesSheet).addresses, ["A2", "A3", "C3"]);
  assert.deepEqual(resolveList("([A2, A3] + [C2, C3]).dropFirst(1)", salesSheet).addresses, ["A3", "C2", "C3"]);
  assert.deepEqual(resolveList("[] + [A2] + []", salesSheet).addresses, ["A2"]);
});

test("List subtraction negates the right List and then concatenates in order", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "C2:C3" },
    { id: "cost", name: "cost", type: "list", formula: "D2:D4" },
    { id: "difference", name: "difference", type: "list", formula: "income - cost" },
    { id: "total", name: "total", type: "number", formula: "sum(income - cost)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("difference")?.value, {
    kind: "list",
    addresses: ["C2", "C3", "D2", "D3", "D4"],
    values: [128400, 96800, -94200, -72500, -110900],
  });
  assert.deepEqual(results.get("total")?.value, { kind: "number", value: -52400 });
});

test("List addition and subtraction run left to right with chain and grouping precedence", () => {
  assert.deepEqual(resolveList("[C2] - [D2] + [C3]", salesSheet), {
    kind: "list",
    addresses: ["C2", "D2", "C3"],
    values: [128400, -94200, 96800],
  });
  assert.deepEqual(resolveList("[C2] - [D2, D3].dropFirst(1)", salesSheet).values, [128400, -72500]);
  assert.deepEqual(resolveList("([C2] - [D2, D3]).dropFirst(1)", salesSheet).values, [-94200, -72500]);
  assert.deepEqual(resolveList("-[C2, C3]", salesSheet).values, [-128400, -96800]);
});

test("List addition and subtraction reject missing, non-List, and non-numeric negative operands", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "C2:C3" },
    { id: "base", name: "base", type: "number", formula: "10" },
    { id: "invalid", name: "invalid", type: "list", formula: "income + base" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("invalid")?.error ?? "", /第 2 项必须返回 List/);
  assert.throws(() => resolveList("[A2] +", salesSheet), /每一侧都需要 List/);
  assert.throws(() => resolveList("[C2] - [A2]", salesSheet), /A2 不能转换为 Number/);
});

test("dropFirst and dropLast trim Lists and support chaining", () => {
  const source = "filter(C, row => row.C is number)";
  assert.deepEqual(resolveList(`${source}.dropFirst()`, salesSheet).addresses, ["C3", "C4", "C5", "C6", "C7", "C8"]);
  assert.deepEqual(resolveList(`${source}.dropLast()`, salesSheet).addresses, ["C2", "C3", "C4", "C5", "C6", "C7"]);
  assert.deepEqual(resolveList(`${source}.dropFirst(2).dropLast(3)`, salesSheet).addresses, ["C4", "C5"]);
  assert.deepEqual(resolveList("[A2:A4].dropFirst().dropLast()", salesSheet).addresses, ["A3"]);
  assert.deepEqual(resolveList(`${source}.DROPFirst(0)`, salesSheet).addresses, resolveList(source, salesSheet).addresses);
  assert.deepEqual(resolveList(`${source}.dropLast(99)`, salesSheet), { kind: "list", addresses: [], values: [] });
});

test("offset moves every List cell reference by signed row counts and reloads values", () => {
  assert.deepEqual(resolveList("A2:A5.offset(1)", salesSheet), {
    kind: "list",
    addresses: ["A3", "A4", "A5", "A6"],
    values: ["华南区", "华北区", "西南区", "华东区"],
  });
  assert.deepEqual(resolveList("A2:A5.offset(-1)", salesSheet), {
    kind: "list",
    addresses: ["A1", "A2", "A3", "A4"],
    values: ["区域", "华东区", "华南区", "华北区"],
  });
  assert.deepEqual(resolveList("[A2, C3].offset(+2).dropLast()", salesSheet), {
    kind: "list",
    addresses: ["A4"],
    values: ["华北区"],
  });
});

test("offset works on List fields and inside Number aggregates", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "C2:C4" },
    { id: "next", name: "next", type: "list", formula: "income.offset(1)" },
    { id: "next-total", name: "nextTotal", type: "number", formula: "sum(income.offset(1))" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("next")?.value, {
    kind: "list",
    addresses: ["C3", "C4", "C5"],
    values: [96800, 153600, 87200],
  });
  assert.deepEqual(results.get("next-total")?.value, { kind: "number", value: 337600 });
});

test("offset validates its required integer and Excel row bounds", () => {
  assert.throws(() => resolveList("A1:A3.offset()", salesSheet), /需要一个行偏移整数/);
  assert.throws(() => resolveList("A1:A3.offset(1.5)", salesSheet), /参数必须是整数/);
  assert.throws(() => resolveList("A1:A3.offset(1, 2)", salesSheet), /需要一个行偏移整数/);
  assert.throws(() => resolveList("A1:A3.offset(-1)", salesSheet), /超出 Excel 有效行号/);
});

test("signedBy applies debit-positive and credit-negative signs from the same row", () => {
  const directionSheet: ParsedSheet = {
    id: "signed-list",
    name: "借贷方向",
    rowCount: 4,
    colCount: 10,
    cells: Array.from({ length: 4 }, () => Array.from({ length: 10 }, () => ({ value: null, display: "" }))),
  };
  directionSheet.cells[0][9] = { value: "期末", display: "期末" };
  directionSheet.cells[1][8] = { value: "借", display: "借" };
  directionSheet.cells[1][9] = { value: -5418, display: "5418" };
  directionSheet.cells[2][8] = { value: "贷", display: "贷" };
  directionSheet.cells[2][9] = { value: 320, display: "320" };

  assert.deepEqual(resolveList("J2:J3.signedBy(I)", directionSheet), {
    kind: "list",
    addresses: ["J2", "J3"],
    values: [5418, -320],
  });
  const fields: FieldDefinition[] = [
    { id: "opening", name: "opening", type: "number", formula: 'start(J, row => row.J == "期末").offset(1).signedBy(I)' },
  ];
  assert.deepEqual(evaluateFieldSet(fields, directionSheet).get("opening")?.value, { kind: "number", value: 5418 });
});

test("signedBy supports custom direction text", () => {
  const directionSheet: ParsedSheet = {
    id: "custom-signed-list",
    name: "自定义方向",
    rowCount: 2,
    colCount: 2,
    cells: [
      [{ value: "借方", display: "借方" }, { value: -10, display: "10" }],
      [{ value: "贷方", display: "贷方" }, { value: 20, display: "20" }],
    ],
  };
  assert.deepEqual(resolveList('B1:B2.signedBy(A, "借方", "贷方")', directionSheet).values, [10, -20]);
});

test("signedBy validates arguments, values, and unknown directions", () => {
  const directionSheet: ParsedSheet = {
    id: "invalid-signed-list",
    name: "无效方向",
    rowCount: 2,
    colCount: 2,
    cells: [
      [{ value: "平", display: "平" }, { value: 10, display: "10" }],
      [{ value: "借", display: "借" }, { value: "金额", display: "金额" }],
    ],
  };
  assert.throws(() => resolveList("B1:B1.signedBy(A)", directionSheet), /方向为“平”/);
  assert.throws(() => resolveList("B2:B2.signedBy(A)", directionSheet), /B2 不能转换为 Number/);
  assert.throws(() => resolveList("B1:B1.signedBy()", directionSheet), /需要方向列/);
  assert.throws(() => resolveList('B1:B1.signedBy(A, "借")', directionSheet), /需要方向列/);
  assert.throws(() => resolveList("B1:B1.signedBy(C)", directionSheet), /工作表中不存在 C 列/);
  assert.throws(() => resolveList('B1:B1.signedBy(A, "借", "借")', directionSheet), /不能相同/);
});

test("chained List methods work on List fields and inside Number aggregates", () => {
  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "filter(C, row => row.C is number)" },
    { id: "middle", name: "middle", type: "list", formula: "income.dropFirst().dropLast()" },
    { id: "middle-total", name: "middleTotal", type: "number", formula: "sum(income.dropFirst().dropLast())" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("middle")?.value, {
    kind: "list",
    addresses: ["C3", "C4", "C5", "C6", "C7"],
    values: [96800, 153600, 87200, 172300, 118900],
  });
  assert.deepEqual(results.get("middle-total")?.value, { kind: "number", value: 628800 });
});

test("dropFirst and dropLast validate their optional count", () => {
  assert.throws(() => resolveList("A1:A3.dropFirst(-1)", salesSheet), /数量必须是大于等于 0 的整数/);
  assert.throws(() => resolveList("A1:A3.dropLast(1.5)", salesSheet), /数量必须是大于等于 0 的整数/);
  assert.throws(() => resolveList("A1:A3.dropFirst(1, 2)", salesSheet), /只接受一个可选的舍弃数量/);
});

test("list literals reject empty items and non-cell scalar values", () => {
  assert.throws(() => resolveList("[A1,,B1]", salesSheet), /第 2 项不能为空/);
  assert.throws(() => resolveList("[123]", salesSheet), /第 1 项必须是单元格或 List/);
});

test("standalone start and end return one-cell Lists in List formulas", () => {
  const first = resolveList("start(C, row => row.C is number)", salesSheet);
  assert.deepEqual(first, { kind: "list", addresses: ["C2"], values: [128400] });

  const secondLast = resolveList("end(C, value is number, 2)", salesSheet);
  assert.deepEqual(secondLast, { kind: "list", addresses: ["C7"], values: [118900] });

  const combined = resolveList("[start(C, value is number), end(C, value is number)]", salesSheet);
  assert.deepEqual(combined, { kind: "list", addresses: ["C2", "C8"], values: [128400, 201500] });
});

test("start and end act as one-cell Lists inside List-taking Number functions", () => {
  const fields: FieldDefinition[] = [
    { id: "first-sum", name: "firstSum", type: "number", formula: "sum(start(C, value is number))" },
    { id: "last-count", name: "lastCount", type: "number", formula: "count(end(C, value is number))" },
    { id: "conditional-sum", name: "conditionalSum", type: "number", formula: "sum(if(C2 > 0, start(C, value is number), []))" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("first-sum")?.value, { kind: "number", value: 128400 });
  assert.deepEqual(results.get("last-count")?.value, { kind: "number", value: 1 });
  assert.deepEqual(results.get("conditional-sum")?.value, { kind: "number", value: 128400 });
});

test("start and end return matched cell values in Number formulas", () => {
  const fields: FieldDefinition[] = [
    { id: "first", name: "first", type: "number", formula: "start(C, row => row.C is number)" },
    { id: "last", name: "last", type: "number", formula: "end(C, row => row.C is number)" },
    { id: "second", name: "second", type: "number", formula: "start(C, value is number, 2)" },
    { id: "second-last", name: "secondLast", type: "number", formula: "end(C, value is number, 2)" },
    { id: "difference", name: "difference", type: "number", formula: "end(C, value is number) - start(C, value is number)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("first")?.value, { kind: "number", value: 128400 });
  assert.deepEqual(results.get("last")?.value, { kind: "number", value: 201500 });
  assert.deepEqual(results.get("second")?.value, { kind: "number", value: 96800 });
  assert.deepEqual(results.get("second-last")?.value, { kind: "number", value: 118900 });
  assert.deepEqual(results.get("difference")?.value, { kind: "number", value: 73100 });
});

test("start and end require a numeric matched cell in Number formulas", () => {
  const fields: FieldDefinition[] = [
    { id: "text", name: "text", type: "number", formula: "start(A, value is text)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.match(results.get("text")?.error ?? "", /start\(\) 找到的 A1 不是数值单元格/);
});

test("unmatched start and end return null in Number formulas", () => {
  const fields: FieldDefinition[] = [
    { id: "missing-start", name: "missingStart", type: "number", formula: "start(C, value > 999999)" },
    { id: "missing-end", name: "missingEnd", type: "number", formula: "end(C, value is number, 8)" },
    { id: "null-check", name: "nullCheck", type: "number", formula: "if(missingStart is null, 1, 0)" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("missing-start")?.value, { kind: "number", value: null });
  assert.deepEqual(results.get("missing-end")?.value, { kind: "number", value: null });
  assert.deepEqual(results.get("null-check")?.value, { kind: "number", value: 1 });
});

test("ranges with a null start or end return an empty List", () => {
  assert.deepEqual(
    resolveList("start(C, value > 999999):end(C, value is number)", salesSheet),
    { kind: "list", addresses: [], values: [] },
  );
  assert.deepEqual(
    resolveList("C2:end(C, value is number, 8)", salesSheet),
    { kind: "list", addresses: [], values: [] },
  );
  assert.deepEqual(
    resolveList("start(C, value is number, 8)", salesSheet),
    { kind: "list", addresses: [], values: [] },
  );
});

test("ranges return an empty List when the left endpoint is after the right endpoint", () => {
  assert.deepEqual(resolveList("C8:C2", salesSheet), { kind: "list", addresses: [], values: [] });
  assert.deepEqual(
    resolveList("end(C, value is number):start(C, value is number)", salesSheet),
    { kind: "list", addresses: [], values: [] },
  );
  assert.deepEqual(resolveList("C2:A2", salesSheet), { kind: "list", addresses: [], values: [] });
  assert.deepEqual(resolveList("C2:C2", salesSheet).addresses, ["C2"]);
});

test("a fixed range endpoint remains valid when its cell is blank", () => {
  const blankEndpointSheet: ParsedSheet = {
    id: "blank-endpoint",
    name: "空端点",
    rowCount: 2,
    colCount: 2,
    cells: [
      [{ value: null, display: "" }, { value: null, display: "" }],
      [{ value: null, display: "" }, { value: 10, display: "10" }],
    ],
  };
  const list = resolveList("A1:end(B, value is number)", blankEndpointSheet);
  assert.deepEqual(list.addresses, ["A1", "B1", "A2", "B2"]);
  assert.equal(list.values[0], null);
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

test("start and end support row lambdas that read same-row columns", () => {
  const list = resolveList(
    'start(C, row => row.A == "华东区", 2):end(C, row => row.A == "华北区", 1)',
    salesSheet,
  );
  assert.deepEqual(list.addresses, ["C6", "C7", "C8"]);
});

test("start and end accept custom parenthesized lambda parameters", () => {
  const list = resolveList(
    'start(C, (item) => item.A == "华南区", 1):end(C, item => item.A == "华南区", 1)',
    salesSheet,
  );
  assert.deepEqual(list.addresses, ["C3", "C4", "C5", "C6", "C7"]);
});

test("start and end validate lambda row references and empty conditions", () => {
  assert.throws(
    () => resolveList("start(C, row => other.A is text):end(C, row => row.C is number)", salesSheet),
    /未知的行参数：other/,
  );
  assert.throws(
    () => resolveList("start(C, row => row.Z is number):end(C, row => row.C is number)", salesSheet),
    /工作表中不存在 Z 列/,
  );
  assert.throws(
    () => resolveList("start(C, row => ):end(C, row => row.C is number)", salesSheet),
    /Lambda 条件不能为空/,
  );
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

test("map keeps target addresses and replaces values with row lambda results", () => {
  const list = resolveList("map(C, row => row.D)", salesSheet);
  assert.deepEqual(list.addresses, ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"]);
  assert.deepEqual(list.values, ["成本", 94200, 72500, 110900, 63100, 129800, 86400, 158700]);
});

test("map supports row arithmetic, parentheses, custom parameters, and conditions", () => {
  const numericSheet: ParsedSheet = {
    id: "numeric",
    name: "数值",
    rowCount: 2,
    colCount: 2,
    cells: [
      [{ value: 10, display: "10" }, { value: 3, display: "3" }],
      [{ value: 20, display: "20" }, { value: 5, display: "5" }],
    ],
  };
  const calculated = resolveList("map(A, (item) => (item.A - item.B) * 2)", numericSheet);
  assert.deepEqual(calculated.values, [14, 30]);

  const conditions = resolveList("map(A, item => item.A > item.B)", numericSheet);
  assert.deepEqual(conditions.values, [true, true]);
});

test("map arithmetic treats blank cells as zero while preserving errors for text", () => {
  const blankSheet: ParsedSheet = {
    id: "map-blanks",
    name: "空值算术",
    rowCount: 3,
    colCount: 7,
    cells: [
      [null, null, null, { value: null, display: "" }, null, { value: 2, display: "2" }, { value: 10, display: "10" }],
      [null, null, null, { value: 3, display: "3" }, null, { value: null, display: "" }, { value: 10, display: "10" }],
      [null, null, null, { value: null, display: "" }, null, { value: null, display: "" }, { value: 10, display: "10" }],
    ].map((row) => row.map((cell) => cell ?? { value: null, display: "" })),
  };

  const mapped = resolveList("filter(G, value is number).map(row => value * (row.D + row.F))", blankSheet);
  assert.deepEqual(mapped.values, [20, 30, 0]);
  assert.deepEqual(resolveList("map(D, row => -row.D)", blankSheet).values, [0, -3, 0]);

  blankSheet.cells[0][3] = { value: "文本", display: "文本" };
  assert.throws(
    () => resolveList("G1:G1.map(row => value * (row.D + row.F))", blankSheet),
    /在 G1 计算失败.*两侧必须都是数值/,
  );
});

test("map accepts a filtered list so headers can be excluded before arithmetic", () => {
  const list = resolveList("map(filter(C, row => row.C is number), row => row.C - row.D)", salesSheet);
  assert.deepEqual(list.addresses, ["C2", "C3", "C4", "C5", "C6", "C7", "C8"]);
  assert.deepEqual(list.values, [34200, 24300, 42700, 24100, 42500, 32500, 42800]);
});

test("filter and map can be chained on ranges and List fields", () => {
  const filtered = resolveList('C2:C8.filter(row => value > 100000 and row.A != "华南区")', salesSheet);
  assert.deepEqual(filtered.addresses, ["C2", "C4", "C6", "C8"]);
  assert.deepEqual(filtered.values, [128400, 153600, 172300, 201500]);

  const mapped = resolveList("C2:C4.map(row => value - row.D)", salesSheet);
  assert.deepEqual(mapped.addresses, ["C2", "C3", "C4"]);
  assert.deepEqual(mapped.values, [34200, 24300, 42700]);

  const fields: FieldDefinition[] = [
    { id: "income", name: "income", type: "list", formula: "C2:C8" },
    { id: "adjusted", name: "adjusted", type: "list", formula: "income.filter(row => value > 150000).map(row => value - row.D)" },
    { id: "total", name: "total", type: "number", formula: "sum(income.filter(row => value > 150000).map(row => value - row.D))" },
  ];
  const results = evaluateFieldSet(fields, salesSheet);
  assert.deepEqual(results.get("adjusted")?.value, {
    kind: "list",
    addresses: ["C4", "C6", "C8"],
    values: [42700, 42500, 42800],
  });
  assert.deepEqual(results.get("total")?.value, { kind: "number", value: 128000 });
});

test("chained filter keeps legacy conditions and chained map validates lambdas", () => {
  const legacy = resolveList("C1:C8.filter(value is number)", salesSheet);
  assert.deepEqual(legacy.addresses, ["C2", "C3", "C4", "C5", "C6", "C7", "C8"]);

  assert.throws(
    () => resolveList("C2:C4.filter()", salesSheet),
    /List\.filter\(\) 需要一个 Lambda 条件/,
  );
  assert.throws(
    () => resolveList("C2:C4.map(value * 2)", salesSheet),
    /参数必须是行 Lambda/,
  );
  assert.throws(
    () => resolveList("C2:C4.map(row => value / 0)", salesSheet),
    /在 C2 计算失败.*不能除以 0/,
  );
});

test("map validates its lambda and reports the source address for calculation errors", () => {
  assert.throws(
    () => resolveList("map(C, row.C)", salesSheet),
    /第二个参数必须是行 Lambda/,
  );
  assert.throws(
    () => resolveList("map(C, row => )", salesSheet),
    /Lambda 表达式不能为空/,
  );
  assert.throws(
    () => resolveList("map(C, row => row.C - row.D)", salesSheet),
    /在 C1 计算失败.*两侧必须都是数值/,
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

test("start and end reject invalid ordinals and return an empty range for unavailable ordinals", () => {
  assert.throws(
    () => resolveList("start(C, value is number, 0):end(C, value is number)", salesSheet),
    /第三个参数必须是大于 0 的整数/,
  );
  assert.deepEqual(
    resolveList("start(C, value is number, 8):end(C, value is number)", salesSheet),
    { kind: "list", addresses: [], values: [] },
  );
});
