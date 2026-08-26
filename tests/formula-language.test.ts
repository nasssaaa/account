import assert from "node:assert/strict";
import test from "node:test";
import {
  buildFormulaCompletionUsage, formulaCompletionSortText, formulaCompletionUsageKey,
  formulaConditionCompletionUsage, learnedFormulaFunctionSnippet, prefersLegacyFormulaCondition,
  savedFormulaConditionSuggestions,
} from "../app/formula-completion-ranking";
import { formulaValueSyncAction } from "../app/formula-editor-sync";
import { isFormulaPageToggleShortcut, type FormulaPageToggleKey } from "../app/formula-editor-shortcuts";
import { diagnosticFromError, FORMULA_FUNCTIONS, FORMULA_LIST_METHODS, formulaHelpForName, syntaxDiagnostics } from "../app/formula-language";

test("syntax diagnostics reports an unclosed function at the opening bracket", () => {
  const formula = "sum(income";
  const [diagnostic] = syntaxDiagnostics(formula);
  assert.equal(diagnostic.message, "缺少右括号 )");
  assert.equal(diagnostic.start, 3);
  assert.equal(diagnostic.end, 4);
});

test("formula editor ignores stale controlled values while rapid input is pending", () => {
  assert.equal(formulaValueSyncAction("money", "mon", "money"), "ignore-stale-external");
  assert.equal(formulaValueSyncAction("money", "money", "money"), "acknowledge-local");
  assert.equal(formulaValueSyncAction("old", "new", null), "apply-external");
  assert.equal(formulaValueSyncAction("same", "same", null), "none");
});

test("formula editor toggles the main page with middle dot or the Backquote key", () => {
  const key = (overrides: Partial<FormulaPageToggleKey>): FormulaPageToggleKey => ({
    key: "",
    code: "",
    ctrlKey: false,
    metaKey: false,
    altKey: false,
    shiftKey: false,
    isComposing: false,
    repeat: false,
    ...overrides,
  });
  assert.equal(isFormulaPageToggleShortcut(key({ key: "·" })), true);
  assert.equal(isFormulaPageToggleShortcut(key({ key: "`", code: "Backquote" })), true);
  assert.equal(isFormulaPageToggleShortcut(key({ key: "~", code: "Backquote", shiftKey: true })), false);
  assert.equal(isFormulaPageToggleShortcut(key({ key: "·", ctrlKey: true })), false);
  assert.equal(isFormulaPageToggleShortcut(key({ key: "·", repeat: true })), false);
});

test("formula completion regression learns functions and fields from saved formulas", () => {
  const usage = buildFormulaCompletionUsage([
    { name: "income", formula: "filter(C, value is number)", savedAt: 100 },
    { name: "total", formula: "sum(income) + sum(income)", savedAt: 200 },
  ]);
  const frequent = formulaCompletionSortText({
    label: "sum",
    query: "",
    basePriority: "0_function",
    usage: usage[formulaCompletionUsageKey("function", "sum")],
  });
  const unused = formulaCompletionSortText({ label: "average", query: "", basePriority: "0_function" });
  assert.ok(frequent < unused);
  assert.deepEqual(usage[formulaCompletionUsageKey("function", "sum")], { count: 2, lastUsedAt: 200 });
  assert.deepEqual(usage[formulaCompletionUsageKey("field", "income")], { count: 2, lastUsedAt: 200 });
});

test("formula completion ranking keeps a typed prefix ahead of unrelated frequent candidates", () => {
  const prefixMatch = formulaCompletionSortText({ label: "sum", query: "su", basePriority: "0_function" });
  const frequentUnrelated = formulaCompletionSortText({
    label: "average",
    query: "su",
    basePriority: "0_function",
    usage: { count: 999, lastUsedAt: 999 },
  });
  assert.ok(prefixMatch < frequentUnrelated);
});

test("formula completion regression prefers the condition style used by saved formulas", () => {
  const legacyUsage = buildFormulaCompletionUsage([
    { name: "legacy_1", formula: "filter(C, value is number)" },
    { name: "legacy_2", formula: "filter(D, value is number and value > 0)" },
    { name: "lambda_1", formula: "filter(E, row => row.E is number)" },
  ]);
  assert.equal(prefersLegacyFormulaCondition(legacyUsage, "filter", false), true);
  assert.ok((formulaConditionCompletionUsage(legacyUsage, "filter", false, "legacy", "value is number")?.count ?? 0) > 0);
  assert.equal(
    learnedFormulaFunctionSnippet("filter", "filter(${1:C}, ${2:row} => ${3:row}.${4:C} is number)", legacyUsage, false),
    "filter(${1:C}, ${2:value is number})",
  );

  const lambdaUsage = buildFormulaCompletionUsage([
    { name: "lambda_1", formula: "filter(C, row => row.C is number)" },
    { name: "lambda_2", formula: "filter(D, row => row.D is number)" },
    { name: "legacy_1", formula: "filter(E, value is number)" },
  ]);
  assert.equal(prefersLegacyFormulaCondition(lambdaUsage, "filter", false), false);
  assert.equal(
    learnedFormulaFunctionSnippet("filter", "filter(${1:C}, ${2:row} => ${3:row}.${4:C} is number)", lambdaUsage, false),
    "filter(${1:C}, ${2:row} => ${3:row}.${4:C} is number)",
  );

  const perFunctionUsage = buildFormulaCompletionUsage([
    { name: "filter_legacy", formula: "filter(C, value is number)" },
    { name: "start_lambda_1", formula: "start(C, row => row.C is number)" },
    { name: "start_lambda_2", formula: "start(D, row => row.D is number)" },
  ]);
  assert.equal(prefersLegacyFormulaCondition(perFunctionUsage, "filter", false), true);

  const learnedConditions = buildFormulaCompletionUsage([
    { name: "custom_1", formula: 'filter(C, value == "保留原始大小写")' },
    { name: "custom_2", formula: 'filter(D, value == "保留原始大小写")' },
    { name: "standard", formula: "filter(E, value is number)" },
  ]);
  assert.equal(savedFormulaConditionSuggestions(learnedConditions)[0], 'value == "保留原始大小写"');
});

test("syntax diagnostics validates list literal square brackets", () => {
  const [missing] = syntaxDiagnostics("[A1, A2");
  assert.equal(missing.message, "缺少右方括号 ]");
  assert.equal(missing.start, 0);

  const [extra] = syntaxDiagnostics("[A1]]");
  assert.equal(extra.message, "多余的右方括号 ]");

  const [mismatch] = syntaxDiagnostics("if(true, [A1), [])");
  assert.equal(mismatch.message, "括号不匹配，应使用 ]");
});

test("engine errors highlight the field that caused the problem", () => {
  const formula = "sum(income) - missingCost";
  const diagnostic = diagnosticFromError(formula, "未定义字段：missingCost");
  assert.equal(formula.slice(diagnostic.start, diagnostic.end), "missingCost");
});

test("formula help is case insensitive", () => {
  assert.equal(formulaHelpForName("AVERAGE")?.returns, "Number");
  assert.equal(formulaHelpForName("DROPFIRST")?.signature, "list.dropFirst(count = 1)");
});

test("formula snippets do not create linked multi-cursor placeholders", () => {
  for (const item of FORMULA_FUNCTIONS) {
    for (const snippet of [item.snippet, item.methodSnippet].filter((value): value is string => Boolean(value))) {
      const placeholderIds = [...snippet.matchAll(/\$\{(\d+):/g)].map((match) => match[1]);
      assert.equal(new Set(placeholderIds).size, placeholderIds.length, `${item.name} 含有重复占位符`);
    }
  }
});

test("filter help recommends a row-aware lambda", () => {
  const help = formulaHelpForName("filter");
  assert.equal(help?.signature, "filter(column, row => condition)");
  assert.equal(help?.methodSignature, "list.filter(row => condition)");
  assert.equal(help?.invocation, "function-and-list-method");
  assert.match(help?.detail ?? "", /row\.A/);
  assert.match(help?.detail ?? "", /value 是当前列表元素/);
});

test("start and end help recommend row-aware lambdas", () => {
  assert.equal(formulaHelpForName("start")?.signature, "start(column, row => condition, index = 1)");
  assert.equal(formulaHelpForName("end")?.signature, "end(column, row => condition, index = 1)");
  assert.match(formulaHelpForName("start")?.detail ?? "", /row\.A/);
  assert.match(formulaHelpForName("start")?.detail ?? "", /后接 filter\/map\/offset\/signedBy\/dropFirst\/dropLast 时会先作为单元素 List/);
  assert.equal(formulaHelpForName("start")?.returns, "Cell / Number / List / null");
  assert.equal(formulaHelpForName("end")?.returns, "Cell / Number / List / null");
  assert.match(formulaHelpForName("start")?.detail ?? "", /找不到时返回 null/);
  assert.match(formulaHelpForName("end")?.detail ?? "", /左端点位于右端点之后时返回空列表/);
});

test("map help describes row transformation results", () => {
  const help = formulaHelpForName("map");
  assert.equal(help?.signature, "map(column/list, row => expression)");
  assert.equal(help?.methodSignature, "list.map(row => expression)");
  assert.equal(help?.invocation, "function-and-list-method");
  assert.match(help?.detail ?? "", /row\.C - row\.D/);
  assert.match(help?.detail ?? "", /income\.map/);
});

test("formula editor offers filter and map as List chain methods", () => {
  const methodNames = FORMULA_LIST_METHODS.map((item) => item.name);
  assert.ok(methodNames.includes("filter"));
  assert.ok(methodNames.includes("map"));
});

test("List trimming methods document chain syntax and optional counts", () => {
  const dropFirst = FORMULA_FUNCTIONS.find((item) => item.name === "dropFirst");
  const dropLast = FORMULA_FUNCTIONS.find((item) => item.name === "dropLast");
  assert.equal(dropFirst?.invocation, "list-method");
  assert.equal(dropLast?.invocation, "list-method");
  assert.match(dropFirst?.detail ?? "", /默认为 1/);
  assert.match(dropLast?.detail ?? "", /链式调用/);
  assert.equal(dropFirst?.returns, "List");
  assert.equal(dropLast?.returns, "List");
});

test("offset help documents signed row movement as a List method", () => {
  const offset = FORMULA_FUNCTIONS.find((item) => item.name === "offset");
  assert.equal(offset?.invocation, "list-method");
  assert.equal(offset?.signature, "list.offset(rows)");
  assert.match(offset?.detail ?? "", /正数向下、负数向上/);
  assert.match(offset?.detail ?? "", /A2:A5\.offset\(1\).*A3:A6/);
  assert.equal(offset?.returns, "List");
});

test("signedBy help documents default and custom accounting directions", () => {
  const signedBy = FORMULA_FUNCTIONS.find((item) => item.name === "signedBy");
  assert.equal(signedBy?.invocation, "list-method");
  assert.match(signedBy?.signature ?? "", /positiveText = "借"/);
  assert.match(signedBy?.detail ?? "", /signedBy\(I\).*默认“借”为正、“贷”为负/);
  assert.match(signedBy?.detail ?? "", /方向为空、未知/);
  assert.equal(signedBy?.returns, "List");
});

test("if help documents type-matched conditional results", () => {
  const help = formulaHelpForName("if");
  assert.equal(help?.signature, "if(condition, whenTrue, whenFalse)");
  assert.equal(help?.returns, "Number / List");
  assert.match(help?.detail ?? "", /List 公式最终命中的分支必须是/);
  assert.match(help?.detail ?? "", /未命中的分支不会计算/);
  assert.match(help?.detail ?? "", /仅含一个可转为 Number 元素的 List/);
});
