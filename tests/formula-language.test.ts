import assert from "node:assert/strict";
import test from "node:test";
import { diagnosticFromError, formulaHelpForName, syntaxDiagnostics } from "../app/formula-language";

test("syntax diagnostics reports an unclosed function at the opening bracket", () => {
  const formula = "sum(income";
  const [diagnostic] = syntaxDiagnostics(formula);
  assert.equal(diagnostic.message, "缺少右括号 )");
  assert.equal(diagnostic.start, 3);
  assert.equal(diagnostic.end, 4);
});

test("engine errors highlight the field that caused the problem", () => {
  const formula = "sum(income) - missingCost";
  const diagnostic = diagnosticFromError(formula, "未定义字段：missingCost");
  assert.equal(formula.slice(diagnostic.start, diagnostic.end), "missingCost");
});

test("formula help is case insensitive", () => {
  assert.equal(formulaHelpForName("AVERAGE")?.returns, "Number");
});

test("filter help recommends a row-aware lambda", () => {
  const help = formulaHelpForName("filter");
  assert.equal(help?.signature, "filter(column, row => condition)");
  assert.match(help?.detail ?? "", /row\.A/);
});

test("start and end help recommend row-aware lambdas", () => {
  assert.equal(formulaHelpForName("start")?.signature, "start(column, row => condition, index = 1)");
  assert.equal(formulaHelpForName("end")?.signature, "end(column, row => condition, index = 1)");
  assert.match(formulaHelpForName("start")?.detail ?? "", /row\.A/);
  assert.equal(formulaHelpForName("start")?.returns, "Cell / Number");
  assert.match(formulaHelpForName("end")?.detail ?? "", /Number 公式时返回该单元格里的数值/);
});

test("map help describes row transformation results", () => {
  const help = formulaHelpForName("map");
  assert.equal(help?.signature, "map(column/list, row => expression)");
  assert.match(help?.detail ?? "", /row\.C - row\.D/);
});

test("if help documents Number-only conditional results", () => {
  const help = formulaHelpForName("if");
  assert.equal(help?.signature, "if(condition, whenTrue, whenFalse)");
  assert.equal(help?.returns, "Number");
  assert.match(help?.detail ?? "", /两个返回分支都必须为 Number/);
  assert.match(help?.detail ?? "", /I5 is number/);
});
