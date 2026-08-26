import type {
  CellPrimitive,
  EvaluatedValue,
  FieldDefinition,
  FieldResult,
  ListValue,
  ParsedSheet,
} from "./domain";

export function columnToIndex(column: string): number {
  let result = 0;
  for (const char of column.toUpperCase()) {
    if (char < "A" || char > "Z") throw new Error(`无效列名：${column}`);
    result = result * 26 + char.charCodeAt(0) - 64;
  }
  return result - 1;
}

export function indexToColumn(index: number): string {
  let value = index + 1;
  let result = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}

function valueAt(sheet: ParsedSheet, row: number, column: number): CellPrimitive {
  return sheet.cells[row]?.[column]?.value ?? null;
}

function normalizeCondition(condition: string): string {
  const trimmed = condition.trim();
  const legacyWrapper = trimmed.match(/^if\s*\(([\s\S]*)\)$/i);
  return (legacyWrapper?.[1] ?? trimmed).trim();
}

interface ConditionEvaluationContext {
  value: CellPrimitive;
  row: number;
  sheet: ParsedSheet;
}

interface ConditionCompileScope {
  rowParameter?: string;
}

type ConditionPredicate = (context: ConditionEvaluationContext) => boolean;
type OperandResolver = (context: ConditionEvaluationContext) => CellPrimitive;

function mapArithmeticValue(value: CellPrimitive): CellPrimitive {
  return value === null || value === "" ? 0 : value;
}

function normalizeMapArithmeticZero(value: number): number {
  return Object.is(value, -0) ? 0 : value;
}

function isConditionWordCharacter(character: string | undefined): boolean {
  return Boolean(character && /[\p{L}\p{N}_]/u.test(character));
}

function splitTopLevelLogical(source: string, keyword: "and" | "or"): string[] {
  const parts: string[] = [];
  let start = 0;
  let depth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') {
      quote = character;
      continue;
    }
    if (character === "(") {
      depth += 1;
      continue;
    }
    if (character === ")") {
      depth -= 1;
      if (depth < 0) throw new Error(`条件表达式括号不完整：${source}`);
      continue;
    }
    if (
      depth === 0
      && source.slice(index, index + keyword.length).toLowerCase() === keyword
      && !isConditionWordCharacter(source[index - 1])
      && !isConditionWordCharacter(source[index + keyword.length])
    ) {
      const part = source.slice(start, index).trim();
      if (!part) throw new Error(`${keyword} 左侧缺少条件`);
      parts.push(part);
      start = index + keyword.length;
      index += keyword.length - 1;
    }
  }
  if (quote || depth !== 0) throw new Error(`条件表达式括号或引号不完整：${source}`);
  if (parts.length === 0) return [source.trim()];
  const last = source.slice(start).trim();
  if (!last) throw new Error(`${keyword} 右侧缺少条件`);
  parts.push(last);
  return parts;
}

function unwrapConditionParentheses(source: string): string {
  let expression = source.trim();
  while (expression.startsWith("(")) {
    let depth = 0;
    let quote: "'" | '"' | null = null;
    let closingIndex = -1;
    for (let index = 0; index < expression.length; index += 1) {
      const character = expression[index];
      if (quote) {
        if (character === quote && expression[index - 1] !== "\\") quote = null;
        continue;
      }
      if (character === "'" || character === '"') quote = character;
      else if (character === "(") depth += 1;
      else if (character === ")") {
        depth -= 1;
        if (depth < 0) throw new Error(`条件表达式括号不完整：${source}`);
        if (depth === 0) {
          closingIndex = index;
          break;
        }
      }
    }
    if (closingIndex < 0) throw new Error(`条件表达式缺少右括号：${source}`);
    if (closingIndex !== expression.length - 1) break;
    expression = expression.slice(1, -1).trim();
  }
  return expression;
}

function isBlank(value: CellPrimitive): boolean {
  return value === null || value === "";
}

function compileOperand(source: string, scope: ConditionCompileScope): OperandResolver {
  const operand = source.trim();
  if (/^value$/i.test(operand)) return (context) => context.value;
  if (/^null$/i.test(operand)) return () => null;
  if (/^(true|false)$/i.test(operand)) return () => operand.toLowerCase() === "true";
  if (/^-?\d+(?:\.\d+)?$/.test(operand)) return () => Number(operand);

  const quoted = operand.match(/^(?:"([\s\S]*)"|'([\s\S]*)')$/);
  if (quoted) return () => quoted[1] ?? quoted[2];

  const rowReference = operand.match(/^([\p{L}_][\p{L}\p{N}_]*)\.([A-Z]+)$/iu);
  if (rowReference) {
    const [, parameter, columnNameSource] = rowReference;
    if (!scope.rowParameter || parameter.toLowerCase() !== scope.rowParameter.toLowerCase()) {
      throw new Error(`未知的行参数：${parameter}`);
    }
    const columnName = columnNameSource.toUpperCase();
    const column = columnToIndex(columnName);
    return (context) => {
      if (column >= context.sheet.colCount) throw new Error(`工作表中不存在 ${columnName} 列`);
      return valueAt(context.sheet, context.row, column);
    };
  }

  throw new Error(`无法识别的条件值：${source}`);
}

function compareConditionValues(left: CellPrimitive, right: CellPrimitive, operator: string): boolean {
  if (left instanceof Date && right instanceof Date) {
    return compareConditionValues(left.getTime(), right.getTime(), operator);
  }
  if (operator === "==") return right === null ? isBlank(left) : left === right;
  if (operator === "!=") return right === null ? !isBlank(left) : left !== right;
  if (typeof left === "number" && typeof right === "number") {
    if (operator === ">") return left > right;
    if (operator === ">=") return left >= right;
    if (operator === "<") return left < right;
    if (operator === "<=") return left <= right;
  }
  if (typeof left === "string" && typeof right === "string") {
    if (operator === ">") return left > right;
    if (operator === ">=") return left >= right;
    if (operator === "<") return left < right;
    if (operator === "<=") return left <= right;
  }
  return false;
}

function compileAtomicCondition(condition: string, scope: ConditionCompileScope): ConditionPredicate {
  if (/^object\s+is\s+not\s+null$/i.test(condition)) return (context) => !isBlank(context.value);
  if (/^object\s+is\s+null$/i.test(condition)) return (context) => isBlank(context.value);

  const typeCheck = condition.match(/^(.+?)\s+is\s+(not\s+null|null|number|text|string)$/i);
  if (typeCheck) {
    const resolveValue = compileOperand(typeCheck[1], scope);
    const check = typeCheck[2].toLowerCase().replace(/\s+/g, " ");
    return (context) => {
      const value = resolveValue(context);
      if (check === "not null") return !isBlank(value);
      if (check === "null") return isBlank(value);
      if (check === "number") return typeof value === "number" && Number.isFinite(value);
      return typeof value === "string" && value.length > 0;
    };
  }

  const comparison = condition.match(/^(.+?)\s*(>=|<=|!=|==|>|<)\s*(.+)$/i);
  if (!comparison) throw new Error(`暂不支持的条件：${condition}`);
  const resolveLeft = compileOperand(comparison[1], scope);
  const resolveRight = compileOperand(comparison[3], scope);
  return (context) => compareConditionValues(resolveLeft(context), resolveRight(context), comparison[2]);
}

function compileConditionExpression(source: string, scope: ConditionCompileScope): ConditionPredicate {
  const expression = unwrapConditionParentheses(source);
  if (!expression) throw new Error("条件表达式不能为空");

  const alternatives = splitTopLevelLogical(expression, "or");
  if (alternatives.length > 1) {
    const predicates = alternatives.map((part) => compileConditionExpression(part, scope));
    return (context) => predicates.some((predicate) => predicate(context));
  }

  const requirements = splitTopLevelLogical(expression, "and");
  if (requirements.length > 1) {
    const predicates = requirements.map((part) => compileConditionExpression(part, scope));
    return (context) => predicates.every((predicate) => predicate(context));
  }

  const negation = expression.match(/^not\b/i);
  if (negation) {
    const remainder = expression.slice(negation[0].length).trim();
    if (!remainder) throw new Error("not 后面缺少条件");
    const predicate = compileConditionExpression(remainder, scope);
    return (context) => !predicate(context);
  }

  return compileAtomicCondition(expression, scope);
}

function compileCondition(source: string, scope: ConditionCompileScope = {}): ConditionPredicate {
  return compileConditionExpression(normalizeCondition(source), scope);
}

class MapExpressionParser {
  private position = 0;

  constructor(
    private readonly source: string,
    private readonly scope: ConditionCompileScope,
  ) {}

  parse(): OperandResolver {
    const result = this.parseAdditive();
    this.skipWhitespace();
    if (this.position !== this.source.length) throw new Error(`无法识别：${this.source.slice(this.position)}`);
    return result;
  }

  private parseAdditive(): OperandResolver {
    let left = this.parseMultiplicative();
    while (true) {
      this.skipWhitespace();
      const operator = this.source[this.position];
      if (operator !== "+" && operator !== "-") return left;
      this.position += 1;
      const right = this.parseMultiplicative();
      left = this.combine(left, right, operator);
    }
  }

  private parseMultiplicative(): OperandResolver {
    let left = this.parseUnary();
    while (true) {
      this.skipWhitespace();
      const operator = this.source[this.position];
      if (operator !== "*" && operator !== "/") return left;
      this.position += 1;
      const right = this.parseUnary();
      left = this.combine(left, right, operator);
    }
  }

  private parseUnary(): OperandResolver {
    this.skipWhitespace();
    const operator = this.source[this.position];
    if (operator !== "+" && operator !== "-") return this.parsePrimary();
    this.position += 1;
    const operand = this.parseUnary();
    return (context) => {
      const value = mapArithmeticValue(operand(context));
      if (typeof value !== "number" || !Number.isFinite(value)) throw new Error(`一元 ${operator} 只能用于数值`);
      return normalizeMapArithmeticZero(operator === "-" ? -value : value);
    };
  }

  private parsePrimary(): OperandResolver {
    this.skipWhitespace();
    if (this.source[this.position] === "(") {
      this.position += 1;
      const expression = this.parseAdditive();
      this.skipWhitespace();
      if (this.source[this.position] !== ")") throw new Error("map() 表达式缺少右括号 )");
      this.position += 1;
      return expression;
    }

    const remaining = this.source.slice(this.position);
    const quoted = remaining.match(/^(?:"([^"\\]*(?:\\.[^"\\]*)*)"|'([^'\\]*(?:\\.[^'\\]*)*)')/);
    if (quoted) {
      this.position += quoted[0].length;
      const value = (quoted[1] ?? quoted[2]).replace(/\\([\\"'])/g, "$1");
      return () => value;
    }

    const number = remaining.match(/^\d+(?:\.\d+)?/);
    if (number) {
      this.position += number[0].length;
      const value = Number(number[0]);
      return () => value;
    }

    const identifier = remaining.match(/^[\p{L}_][\p{L}\p{N}_]*/u)?.[0];
    if (!identifier) throw new Error(`map() 表达式无法识别：${remaining || "表达式末尾"}`);
    this.position += identifier.length;
    if (this.source[this.position] === ".") {
      this.position += 1;
      const column = this.source.slice(this.position).match(/^[A-Z]+/i)?.[0];
      if (!column) throw new Error(`${identifier}. 后面需要列名`);
      this.position += column.length;
      return compileOperand(`${identifier}.${column}`, this.scope);
    }
    return compileOperand(identifier, this.scope);
  }

  private combine(left: OperandResolver, right: OperandResolver, operator: string): OperandResolver {
    return (context) => {
      const leftValue = mapArithmeticValue(left(context));
      const rightValue = mapArithmeticValue(right(context));
      if (operator === "+" && typeof leftValue === "string" && typeof rightValue === "string") {
        return leftValue + rightValue;
      }
      if (
        typeof leftValue !== "number" || !Number.isFinite(leftValue)
        || typeof rightValue !== "number" || !Number.isFinite(rightValue)
      ) {
        throw new Error(`${operator} 两侧必须都是数值${operator === "+" ? "或都是文本" : ""}`);
      }
      if (operator === "+") return normalizeMapArithmeticZero(leftValue + rightValue);
      if (operator === "-") return normalizeMapArithmeticZero(leftValue - rightValue);
      if (operator === "*") return normalizeMapArithmeticZero(leftValue * rightValue);
      if (rightValue === 0) throw new Error("不能除以 0");
      return normalizeMapArithmeticZero(leftValue / rightValue);
    };
  }

  private skipWhitespace(): void {
    while (/\s/.test(this.source[this.position] ?? "")) this.position += 1;
  }
}

function compileMapExpression(source: string, scope: ConditionCompileScope): OperandResolver {
  try {
    return new MapExpressionParser(source, scope).parse();
  } catch (valueExpressionError) {
    try {
      const predicate = compileCondition(source, scope);
      return (context) => predicate(context);
    } catch {
      throw valueExpressionError;
    }
  }
}

function parseSingleColumnArgument(source: string, sheet: ParsedSheet, functionName: "filter" | "map" | "signedBy"): { column: number; columnName: string } {
  const target = source.match(/^([A-Z]+)(?:\s*:\s*([A-Z]+))?$/i);
  if (!target || (target[2] && target[1].toUpperCase() !== target[2].toUpperCase())) {
    throw new Error(`${functionName}() 第一个参数必须是单列，例如 C（旧写法 C:C 也支持）`);
  }
  const columnName = target[1].toUpperCase();
  const column = columnToIndex(columnName);
  if (column >= sheet.colCount) throw new Error(`工作表中不存在 ${columnName} 列`);
  return { column, columnName };
}

function parseQuotedTextArgument(source: string, functionName: string, parameterName: string): string {
  const doubleQuoted = source.match(/^"((?:\\.|[^"\\])*)"$/);
  const singleQuoted = source.match(/^'((?:\\.|[^'\\])*)'$/);
  const raw = doubleQuoted?.[1] ?? singleQuoted?.[1];
  if (raw === undefined) throw new Error(`${functionName}() 的 ${parameterName} 必须是带引号的文本`);
  const value = raw.replace(/\\([\\"'])/g, "$1").trim();
  if (!value) throw new Error(`${functionName}() 的 ${parameterName} 不能为空`);
  return value;
}

function parseRowLambda(source: string): { rowParameter: string; expression: string } | null {
  const lambda = source.match(/^(?:\(\s*([\p{L}_][\p{L}\p{N}_]*)\s*\)|([\p{L}_][\p{L}\p{N}_]*))\s*=>\s*([\s\S]*)$/u);
  if (!lambda) return null;
  return { rowParameter: lambda[1] ?? lambda[2], expression: lambda[3].trim() };
}

function makeRange(
  sheet: ParsedSheet,
  startRow: number,
  startColumn: number,
  endRow: number,
  endColumn: number,
): ListValue {
  const addresses: string[] = [];
  const values: CellPrimitive[] = [];
  for (let row = Math.min(startRow, endRow); row <= Math.max(startRow, endRow); row += 1) {
    for (let column = Math.min(startColumn, endColumn); column <= Math.max(startColumn, endColumn); column += 1) {
      addresses.push(`${indexToColumn(column)}${row + 1}`);
      values.push(valueAt(sheet, row, column));
    }
  }
  return { kind: "list", addresses, values };
}

interface CellReference { row: number; column: number; }

function isRangeStartAfterEnd(start: CellReference, end: CellReference): boolean {
  return start.row > end.row || (start.row === end.row && start.column > end.column);
}

function splitTopLevelArguments(source: string): string[] {
  const argumentsList: string[] = [];
  let start = 0;
  let roundDepth = 0;
  let squareDepth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') quote = character;
    else if (character === "(") roundDepth += 1;
    else if (character === ")") roundDepth = Math.max(0, roundDepth - 1);
    else if (character === "[") squareDepth += 1;
    else if (character === "]") squareDepth = Math.max(0, squareDepth - 1);
    else if (character === "," && roundDepth === 0 && squareDepth === 0) {
      argumentsList.push(source.slice(start, index).trim());
      start = index + 1;
    }
  }
  argumentsList.push(source.slice(start).trim());
  return argumentsList;
}

interface ListOperationTerm {
  operator: "+" | "-";
  expression: string;
}

function combineListSigns(left: "+" | "-", right: "+" | "-"): "+" | "-" {
  return left === right ? "+" : "-";
}

function splitTopLevelListOperations(source: string): ListOperationTerm[] | null {
  const terms: ListOperationTerm[] = [];
  let start = 0;
  let operator: "+" | "-" = "+";
  let foundOperator = false;
  let roundDepth = 0;
  let squareDepth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') quote = character;
    else if (character === "(") roundDepth += 1;
    else if (character === ")") roundDepth = Math.max(0, roundDepth - 1);
    else if (character === "[") squareDepth += 1;
    else if (character === "]") squareDepth = Math.max(0, squareDepth - 1);
    else if ((character === "+" || character === "-") && roundDepth === 0 && squareDepth === 0) {
      const expression = source.slice(start, index).trim();
      foundOperator = true;
      if (expression) {
        terms.push({ operator, expression });
        operator = character;
      } else {
        operator = combineListSigns(operator, character);
      }
      start = index + 1;
    }
  }
  if (!foundOperator) return null;
  terms.push({ operator, expression: source.slice(start).trim() });
  return terms;
}

function unwrapParenthesizedListExpression(source: string): string | null {
  if (!source.startsWith("(")) return null;
  let depth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') {
      quote = character;
      continue;
    }
    if (character === "(") depth += 1;
    else if (character === ")") {
      depth -= 1;
      if (depth === 0) return index === source.length - 1 ? source.slice(1, -1).trim() : null;
    }
  }
  return null;
}

function unwrapListLiteral(source: string): string | null {
  if (!source.startsWith("[")) return null;
  let depth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') {
      quote = character;
      continue;
    }
    if (character === "[") depth += 1;
    else if (character === "]") {
      depth -= 1;
      if (depth < 0) throw new Error(`列表字面量多余右方括号 ]：${source}`);
      if (depth === 0) {
        if (index !== source.length - 1) throw new Error(`列表字面量右方括号 ] 后存在无法识别内容：${source.slice(index + 1)}`);
        return source.slice(1, -1);
      }
    }
  }
  if (quote) throw new Error("列表字面量中的字符串缺少结束引号");
  throw new Error("列表字面量缺少右方括号 ]");
}

function splitTopLevelRange(source: string): [string, string] | null {
  let depth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') {
      quote = character;
      continue;
    }
    if (character === "(") depth += 1;
    else if (character === ")") depth = Math.max(0, depth - 1);
    else if (character === ":" && depth === 0) {
      return [source.slice(0, index).trim(), source.slice(index + 1).trim()];
    }
  }
  return null;
}

function resolveRangeEndpoint(source: string, sheet: ParsedSheet): CellReference | null {
  const fixed = source.match(/^([A-Z]+)(\d+)$/i);
  if (fixed) {
    const column = columnToIndex(fixed[1]);
    const row = Number(fixed[2]) - 1;
    if (row < 0) throw new Error("单元格行号必须从 1 开始");
    return { row, column };
  }

  const dynamic = source.match(/^(start|end)\(([\s\S]*)\)$/i);
  if (!dynamic) throw new Error(`无效的列表范围端点：${source}`);
  const direction = dynamic[1].toLowerCase();
  const args = splitTopLevelArguments(dynamic[2]);
  if (args.length < 2 || args.length > 3 || args.some((argument) => !argument)) {
    throw new Error(`${dynamic[1]}() 需要列、条件和可选的序号三个参数`);
  }
  const columnName = args[0].toUpperCase();
  if (!/^[A-Z]+$/.test(columnName)) throw new Error(`无效列名：${args[0]}`);
  const column = columnToIndex(columnName);
  if (column >= sheet.colCount) throw new Error(`工作表中不存在 ${columnName} 列`);
  const ordinalSource = args[2] ?? "1";
  if (!/^\d+$/.test(ordinalSource) || Number(ordinalSource) < 1) {
    throw new Error(`${dynamic[1]}() 的第三个参数必须是大于 0 的整数`);
  }
  const ordinal = Number(ordinalSource);
  const lambda = parseRowLambda(args[1]);
  const condition = lambda?.expression ?? args[1];
  if (lambda && !condition) throw new Error(`${dynamic[1]}() 的 Lambda 条件不能为空`);
  const matchesCondition = compileCondition(condition, lambda ? { rowParameter: lambda.rowParameter } : {});
  let matchedCount = 0;

  if (direction === "start") {
    for (let row = 0; row < sheet.rowCount; row += 1) {
      if (matchesCondition({ value: valueAt(sheet, row, column), row, sheet }) && ++matchedCount === ordinal) return { row, column };
    }
  } else {
    for (let row = sheet.rowCount - 1; row >= 0; row -= 1) {
      if (matchesCondition({ value: valueAt(sheet, row, column), row, sheet }) && ++matchedCount === ordinal) return { row, column };
    }
  }
  return null;
}

type SymbolResolver = (name: string) => EvaluatedValue;

const EXCEL_MAX_ROW = 1_048_576;

export function resolveList(formula: string, sheet: ParsedSheet, resolveSymbol?: SymbolResolver): ListValue {
  const source = formula.trim().replace(/;$/, "").trim();

  const operationTerms = splitTopLevelListOperations(source);
  if (operationTerms) {
    if (operationTerms.some((term) => !term.expression)) {
      throw new Error("List + / - 的每一侧都需要 List 表达式");
    }
    const addresses: string[] = [];
    const values: CellPrimitive[] = [];
    for (let index = 0; index < operationTerms.length; index += 1) {
      const term = operationTerms[index];
      let operand: ListValue;
      try {
        operand = resolveList(term.expression, sheet, resolveSymbol);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new Error(`List + / - 的第 ${index + 1} 项必须返回 List：${message}`);
      }
      addresses.push(...operand.addresses);
      if (term.operator === "+") {
        values.push(...operand.values);
        continue;
      }
      for (let valueIndex = 0; valueIndex < operand.values.length; valueIndex += 1) {
        const numeric = coerceCellValueToNumber(operand.values[valueIndex]);
        const address = operand.addresses[valueIndex] ?? `第 ${valueIndex + 1} 个元素`;
        if (!numeric.converted) throw new Error(`List - 的 ${address} 不能转换为 Number`);
        values.push(numeric.value === 0 ? 0 : -numeric.value!);
      }
    }
    return { kind: "list", addresses, values };
  }

  const chainedMethod = source.match(/^([\s\S]+)\.\s*(dropFirst|dropLast|offset|signedBy|filter|map)\s*\(([\s\S]*)\)$/i);
  if (chainedMethod) {
    const receiver = resolveList(chainedMethod[1], sheet, resolveSymbol);
    const methodName = chainedMethod[2];
    const normalizedMethodName = methodName.toLowerCase();
    const argumentSource = chainedMethod[3].trim();
    const args = argumentSource ? splitTopLevelArguments(argumentSource) : [];

    if (normalizedMethodName === "filter") {
      if (args.length !== 1 || args.some((argument) => !argument)) {
        throw new Error("List.filter() 需要一个 Lambda 条件");
      }
      const lambda = parseRowLambda(args[0]);
      const rowParameter = lambda?.rowParameter;
      const condition = lambda?.expression ?? args[0];
      if (rowParameter && !condition.trim()) throw new Error("List.filter() 的 Lambda 条件不能为空");
      const matchesCondition = compileCondition(condition, rowParameter ? { rowParameter } : {});
      const addresses: string[] = [];
      const values: CellPrimitive[] = [];
      for (let index = 0; index < receiver.addresses.length; index += 1) {
        const address = receiver.addresses[index];
        const addressMatch = address.match(/^[A-Z]+(\d+)$/i);
        if (!addressMatch) throw new Error(`List.filter() 无法识别来源地址：${address}`);
        const row = Number(addressMatch[1]) - 1;
        if (matchesCondition({ value: receiver.values[index], row, sheet })) {
          addresses.push(address);
          values.push(receiver.values[index]);
        }
      }
      return { kind: "list", addresses, values };
    }

    if (normalizedMethodName === "map") {
      if (args.length !== 1 || args.some((argument) => !argument)) {
        throw new Error("List.map() 需要一个行 Lambda 表达式");
      }
      const lambda = parseRowLambda(args[0]);
      if (!lambda) throw new Error("List.map() 的参数必须是行 Lambda，例如 row => value * 2");
      if (!lambda.expression) throw new Error("List.map() 的 Lambda 表达式不能为空");
      const transform = compileMapExpression(lambda.expression, { rowParameter: lambda.rowParameter });
      const values: CellPrimitive[] = [];
      for (let index = 0; index < receiver.addresses.length; index += 1) {
        const address = receiver.addresses[index];
        const addressMatch = address.match(/^[A-Z]+(\d+)$/i);
        if (!addressMatch) throw new Error(`List.map() 无法识别来源地址：${address}`);
        const row = Number(addressMatch[1]) - 1;
        try {
          values.push(transform({ value: receiver.values[index], row, sheet }));
        } catch (error) {
          const message = error instanceof Error ? error.message : String(error);
          throw new Error(`List.map() 在 ${address} 计算失败：${message}`);
        }
      }
      return { kind: "list", addresses: [...receiver.addresses], values };
    }

    if (normalizedMethodName === "offset") {
      if (args.length !== 1 || args.some((argument) => !argument)) {
        throw new Error("offset() 需要一个行偏移整数");
      }
      if (!/^[+-]?\d+$/.test(args[0])) {
        throw new Error("offset() 的参数必须是整数，正数向下、负数向上");
      }
      const rowOffset = Number(args[0]);
      const addresses: string[] = [];
      const values: CellPrimitive[] = [];
      for (const address of receiver.addresses) {
        const cell = address.match(/^([A-Z]+)(\d+)$/i);
        if (!cell) throw new Error(`offset() 无法识别来源地址：${address}`);
        const targetRowNumber = Number(cell[2]) + rowOffset;
        if (targetRowNumber < 1 || targetRowNumber > EXCEL_MAX_ROW) {
          throw new Error(`offset(${rowOffset}) 会使 ${address} 超出 Excel 有效行号 1-${EXCEL_MAX_ROW}`);
        }
        const columnName = cell[1].toUpperCase();
        addresses.push(`${columnName}${targetRowNumber}`);
        values.push(valueAt(sheet, targetRowNumber - 1, columnToIndex(columnName)));
      }
      return { kind: "list", addresses, values };
    }

    if (normalizedMethodName === "signedby") {
      if ((args.length !== 1 && args.length !== 3) || args.some((argument) => !argument)) {
        throw new Error('signedBy() 需要方向列，或方向列、正向文本、负向文本三个参数');
      }
      const { column: directionColumn, columnName: directionColumnName } = parseSingleColumnArgument(args[0], sheet, "signedBy");
      const positiveText = args.length === 1 ? "借" : parseQuotedTextArgument(args[1], "signedBy", "正向文本");
      const negativeText = args.length === 1 ? "贷" : parseQuotedTextArgument(args[2], "signedBy", "负向文本");
      if (positiveText === negativeText) throw new Error("signedBy() 的正向文本和负向文本不能相同");

      const values: CellPrimitive[] = [];
      for (let index = 0; index < receiver.addresses.length; index += 1) {
        const address = receiver.addresses[index];
        const cell = address.match(/^([A-Z]+)(\d+)$/i);
        if (!cell) throw new Error(`signedBy() 无法识别来源地址：${address}`);
        const numeric = coerceCellValueToNumber(receiver.values[index]);
        if (!numeric.converted) throw new Error(`signedBy() 的 ${address} 不能转换为 Number`);

        const row = Number(cell[2]) - 1;
        const directionAddress = `${directionColumnName}${row + 1}`;
        const directionValue = valueAt(sheet, row, directionColumn);
        const direction = typeof directionValue === "string" ? directionValue.trim() : directionValue;
        if (direction === positiveText) values.push(Math.abs(numeric.value!));
        else if (direction === negativeText) values.push(-Math.abs(numeric.value!));
        else {
          const actual = direction === null || direction === "" ? "空白" : `“${String(direction)}”`;
          throw new Error(`signedBy() 在 ${address} 同行的 ${directionAddress} 方向为${actual}，只接受“${positiveText}”或“${negativeText}”`);
        }
      }
      return { kind: "list", addresses: [...receiver.addresses], values };
    }

    if (args.length > 1 || args.some((argument) => !argument)) {
      throw new Error(`${methodName}() 只接受一个可选的舍弃数量`);
    }
    const countSource = args[0] ?? "1";
    if (!/^\d+$/.test(countSource)) {
      throw new Error(`${methodName}() 的数量必须是大于等于 0 的整数`);
    }
    const count = Number(countSource);
    const isDropFirst = normalizedMethodName === "dropfirst";
    const start = isDropFirst ? Math.min(count, receiver.addresses.length) : 0;
    const end = isDropFirst ? receiver.addresses.length : Math.max(0, receiver.addresses.length - count);
    return {
      kind: "list",
      addresses: receiver.addresses.slice(start, end),
      values: receiver.values.slice(start, end),
    };
  }

  const conditional = source.match(/^if\s*\(([\s\S]*)\)$/i);
  if (conditional) {
    const args = splitTopLevelArguments(conditional[1]);
    if (args.length !== 3 || args.some((argument) => !argument)) {
      throw new Error("if() 需要条件、符合时返回值、不符合时返回值三个参数");
    }
    const condition = new NumberExpressionParser(
      args[0],
      resolveSymbol ?? ((name) => { throw new Error(`未定义字段：${name}`); }),
      sheet,
    ).parseCondition();
    const selectedBranch = condition ? args[1] : args[2];
    try {
      return resolveList(selectedBranch, sheet, resolveSymbol);
    } catch (error) {
      const branchName = condition ? "符合条件" : "不符合条件";
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`if() ${branchName}的返回值必须是 List：${message}`);
    }
  }

  const literalBody = unwrapListLiteral(source);
  if (literalBody !== null) {
    if (!literalBody.trim()) return { kind: "list", addresses: [], values: [] };
    const items = splitTopLevelArguments(literalBody);
    const addresses: string[] = [];
    const values: CellPrimitive[] = [];
    for (let index = 0; index < items.length; index += 1) {
      const item = items[index];
      if (!item) throw new Error(`列表字面量第 ${index + 1} 项不能为空`);
      const cell = item.match(/^([A-Z]+)(\d+)$/i);
      if (cell) {
        const address = item.toUpperCase();
        const row = Number(cell[2]) - 1;
        if (row < 0) throw new Error(`列表字面量中的单元格行号必须从 1 开始：${item}`);
        addresses.push(address);
        values.push(valueAt(sheet, row, columnToIndex(cell[1])));
        continue;
      }
      try {
        const list = resolveList(item, sheet, resolveSymbol);
        addresses.push(...list.addresses);
        values.push(...list.values);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new Error(`列表字面量第 ${index + 1} 项必须是单元格或 List：${message}`);
      }
    }
    return { kind: "list", addresses, values };
  }

  const endpointRange = splitTopLevelRange(source);
  if (endpointRange) {
    const start = resolveRangeEndpoint(endpointRange[0], sheet);
    const end = resolveRangeEndpoint(endpointRange[1], sheet);
    if (start === null || end === null) return { kind: "list", addresses: [], values: [] };
    if (isRangeStartAfterEnd(start, end)) return { kind: "list", addresses: [], values: [] };
    return makeRange(sheet, start.row, start.column, end.row, end.column);
  }

  if (/^(start|end)\(([\s\S]*)\)$/i.test(source)) {
    const endpoint = resolveRangeEndpoint(source, sheet);
    if (endpoint === null) return { kind: "list", addresses: [], values: [] };
    const address = `${indexToColumn(endpoint.column)}${endpoint.row + 1}`;
    return { kind: "list", addresses: [address], values: [valueAt(sheet, endpoint.row, endpoint.column)] };
  }

  const filtered = source.match(/^filter\s*\(([\s\S]*)\)$/i);
  if (filtered) {
    const args = splitTopLevelArguments(filtered[1]);
    if (args.length !== 2 || args.some((argument) => !argument)) {
      throw new Error("filter() 需要目标列和 Lambda 条件两个参数");
    }
    const { column, columnName } = parseSingleColumnArgument(args[0], sheet, "filter");
    const lambda = parseRowLambda(args[1]);
    const rowParameter = lambda?.rowParameter;
    const condition = lambda?.expression ?? args[1];
    if (rowParameter && !condition.trim()) throw new Error("filter() 的 Lambda 条件不能为空");
    const matchesCondition = compileCondition(condition, rowParameter ? { rowParameter } : {});
    const addresses: string[] = [];
    const values: CellPrimitive[] = [];
    for (let row = 0; row < sheet.rowCount; row += 1) {
      const value = valueAt(sheet, row, column);
      if (matchesCondition({ value, row, sheet })) {
        addresses.push(`${columnName}${row + 1}`);
        values.push(value);
      }
    }
    return { kind: "list", addresses, values };
  }

  const mapped = source.match(/^map\s*\(([\s\S]*)\)$/i);
  if (mapped) {
    const args = splitTopLevelArguments(mapped[1]);
    if (args.length !== 2 || args.some((argument) => !argument)) {
      throw new Error("map() 需要目标列和 Lambda 表达式两个参数");
    }
    const lambda = parseRowLambda(args[1]);
    if (!lambda) throw new Error("map() 的第二个参数必须是行 Lambda，例如 row => row.C");
    if (!lambda.expression) throw new Error("map() 的 Lambda 表达式不能为空");
    const transform = compileMapExpression(lambda.expression, { rowParameter: lambda.rowParameter });

    let sourceList: ListValue;
    if (/^[A-Z]+(?:\s*:\s*[A-Z]+)?$/i.test(args[0])) {
      const { column, columnName } = parseSingleColumnArgument(args[0], sheet, "map");
      sourceList = {
        kind: "list",
        addresses: Array.from({ length: sheet.rowCount }, (_, row) => `${columnName}${row + 1}`),
        values: Array.from({ length: sheet.rowCount }, (_, row) => valueAt(sheet, row, column)),
      };
    } else {
      try {
        sourceList = resolveList(args[0], sheet, resolveSymbol);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new Error(`map() 第一个参数需要是目标列或列表公式：${message}`);
      }
    }

    const addresses = [...sourceList.addresses];
    const values: CellPrimitive[] = [];
    for (let index = 0; index < sourceList.addresses.length; index += 1) {
      const address = sourceList.addresses[index];
      const addressMatch = address.match(/^[A-Z]+(\d+)$/i);
      if (!addressMatch) throw new Error(`map() 无法识别来源地址：${address}`);
      const row = Number(addressMatch[1]) - 1;
      const context = { value: sourceList.values[index], row, sheet };
      try {
        values.push(transform(context));
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new Error(`map() 在 ${address} 计算失败：${message}`);
      }
    }
    return { kind: "list", addresses, values };
  }

  const parenthesized = unwrapParenthesizedListExpression(source);
  if (parenthesized !== null) {
    const legacyAddresses = splitTopLevelArguments(parenthesized).map((item) => item.trim().toUpperCase());
    if (legacyAddresses.length > 0 && legacyAddresses.every((address) => /^[A-Z]+\d+$/.test(address))) {
      const values = legacyAddresses.map((address) => {
        const match = address.match(/^([A-Z]+)(\d+)$/)!;
        return valueAt(sheet, Number(match[2]) - 1, columnToIndex(match[1]));
      });
      return { kind: "list", addresses: legacyAddresses, values };
    }
    if (!parenthesized) throw new Error("List 括号内需要表达式");
    return resolveList(parenthesized, sheet, resolveSymbol);
  }

  if (resolveSymbol && /^[\p{L}_][\p{L}\p{N}_]*$/u.test(source)) {
    const resolved = resolveSymbol(source);
    if (resolved.kind !== "list") throw new Error(`${source} 是 Number 字段，List 公式需要返回 List`);
    return resolved;
  }

  throw new Error("列表公式需要使用 []、[A1, A3]、A1:A10、start/end、filter(...)、map(...)、List + List、List - List、List 字段或 List 链式方法（filter/map/offset/signedBy/dropFirst/dropLast）");
}

type ExpressionValue = number | ListValue | null;

interface NumberCoercionResult {
  converted: boolean;
  value?: number;
}

function coerceCellValueToNumber(value: CellPrimitive): NumberCoercionResult {
  if (typeof value === "number" && Number.isFinite(value)) return { converted: true, value };
  if (value === null) return { converted: true, value: 0 };
  if (typeof value === "string") {
    const normalized = value.trim();
    if (!normalized) return { converted: true, value: 0 };
    const converted = Number(normalized);
    if (Number.isFinite(converted)) return { converted: true, value: converted };
  }
  return { converted: false };
}

function coerceSingleElementListToNumber(list: ListValue): NumberCoercionResult {
  if (list.values.length !== 1) return { converted: false };
  return coerceCellValueToNumber(list.values[0]);
}

class NumberExpressionParser {
  private position = 0;

  constructor(
    private readonly source: string,
    private readonly resolveSymbol: SymbolResolver,
    private readonly sheet: ParsedSheet,
  ) {}

  parse(): number | null {
    const result = this.parseAdditive();
    this.skipWhitespace();
    if (this.position !== this.source.length) throw new Error(`无法识别：${this.source.slice(this.position)}`);
    if (result === null) return null;
    return this.requireNumber(result);
  }

  parseCondition(): boolean {
    return this.evaluateNumberCondition(this.source);
  }

  private parseAdditive(): ExpressionValue {
    let left = this.parseMultiplicative();
    while (true) {
      this.skipWhitespace();
      const operator = this.source[this.position];
      if (operator !== "+" && operator !== "-") return left;
      this.position += 1;
      const right = this.parseMultiplicative();
      const leftNumber = this.requireNumber(left);
      const rightNumber = this.requireNumber(right);
      left = operator === "+" ? leftNumber + rightNumber : leftNumber - rightNumber;
    }
  }

  private parseMultiplicative(): ExpressionValue {
    let left = this.parseUnary();
    while (true) {
      this.skipWhitespace();
      const operator = this.source[this.position];
      if (operator !== "*" && operator !== "/") return left;
      this.position += 1;
      const right = this.parseUnary();
      const leftNumber = this.requireNumber(left);
      const rightNumber = this.requireNumber(right);
      if (operator === "/" && rightNumber === 0) throw new Error("不能除以 0");
      left = operator === "*" ? leftNumber * rightNumber : leftNumber / rightNumber;
    }
  }

  private parseUnary(): ExpressionValue {
    this.skipWhitespace();
    if (this.source[this.position] === "+") {
      this.position += 1;
      return this.requireNumber(this.parseUnary());
    }
    if (this.source[this.position] === "-") {
      this.position += 1;
      return -this.requireNumber(this.parseUnary());
    }
    return this.parsePrimary();
  }

  private parsePrimary(): ExpressionValue {
    this.skipWhitespace();
    const primaryStart = this.position;
    if (this.source[this.position] === "(") {
      this.position += 1;
      const value = this.parseAdditive();
      this.skipWhitespace();
      if (this.source[this.position] !== ")") throw new Error("缺少右括号 )");
      this.position += 1;
      return value;
    }

    if (this.source[this.position] === "[") {
      const list = resolveList(this.readListLiteralSource(), this.sheet, this.resolveSymbol);
      return this.resolveTrailingListMethodChain(primaryStart) ?? list;
    }

    const rest = this.source.slice(this.position);
    const number = rest.match(/^\d+(?:\.\d+)?/);
    if (number) {
      this.position += number[0].length;
      return Number(number[0]);
    }

    const identifier = rest.match(/^[\p{L}_][\p{L}\p{N}_]*/u);
    if (!identifier) throw new Error(`期望数字、变量或函数，位置 ${this.position + 1}`);
    const name = identifier[0];
    this.position += name.length;
    this.skipWhitespace();

    if (this.source[this.position] === "(") {
      this.position += 1;
      const normalizedName = name.toLowerCase();
      if (normalizedName === "if") {
        return this.callIf(this.readFunctionArgumentSources(name));
      }
      if (["sum", "average", "avg", "count", "min", "max"].includes(normalizedName)) {
        return this.callListAggregate(name, this.readFunctionArgumentSources(name));
      }
      if (normalizedName === "start" || normalizedName === "end") {
        const args = this.readFunctionArgumentSources(name);
        return this.resolveTrailingListMethodChain(primaryStart) ?? this.callNumberEndpoint(name, args);
      }
      if (normalizedName === "filter" || normalizedName === "map") {
        this.readFunctionArgumentSources(name);
        const chained = this.resolveTrailingListMethodChain(primaryStart);
        return chained ?? resolveList(this.source.slice(primaryStart, this.position), this.sheet, this.resolveSymbol);
      }
      const args: ExpressionValue[] = [];
      this.skipWhitespace();
      if (this.source[this.position] !== ")") {
        while (true) {
          args.push(this.parseAdditive());
          this.skipWhitespace();
          if (this.source[this.position] !== ",") break;
          this.position += 1;
        }
      }
      if (this.source[this.position] !== ")") throw new Error(`函数 ${name} 缺少右括号 )`);
      this.position += 1;
      return this.call(name, args);
    }

    if (/^[A-Z]+\d+$/i.test(name)) {
      const cell = name.match(/^([A-Z]+)(\d+)$/i)!;
      const column = columnToIndex(cell[1]);
      const row = Number(cell[2]) - 1;
      if (column >= this.sheet.colCount || row < 0 || row >= this.sheet.rowCount) {
        throw new Error(`工作表中不存在 ${name.toUpperCase()} 单元格`);
      }
      const value = valueAt(this.sheet, row, column);
      if (isBlank(value)) return 0;
      if (typeof value !== "number") throw new Error(`${name.toUpperCase()} 不是数值单元格`);
      return value;
    }

    const resolved = this.resolveSymbol(name);
    if (resolved.kind === "number") return resolved.value;
    return this.resolveTrailingListMethodChain(primaryStart) ?? resolved;
  }

  private resolveTrailingListMethodChain(start: number): ListValue | null {
    let cursor = this.position;
    let foundMethod = false;
    while (true) {
      while (/\s/.test(this.source[cursor] ?? "")) cursor += 1;
      if (this.source[cursor] !== ".") break;
      const methodStart = cursor;
      cursor += 1;
      while (/\s/.test(this.source[cursor] ?? "")) cursor += 1;
      const method = this.source.slice(cursor).match(/^(filter|map|offset|signedBy|dropFirst|dropLast)\b/i);
      if (!method) {
        if (!foundMethod) return null;
        cursor = methodStart;
        break;
      }
      cursor += method[0].length;
      while (/\s/.test(this.source[cursor] ?? "")) cursor += 1;
      if (this.source[cursor] !== "(") throw new Error(`${method[0]}() 缺少左括号 (`);

      let depth = 0;
      let quote: "'" | '"' | null = null;
      let closed = false;
      for (; cursor < this.source.length; cursor += 1) {
        const character = this.source[cursor];
        if (quote) {
          if (character === quote && this.source[cursor - 1] !== "\\") quote = null;
          continue;
        }
        if (character === "'" || character === '"') quote = character;
        else if (character === "(") depth += 1;
        else if (character === ")") {
          depth -= 1;
          if (depth === 0) {
            cursor += 1;
            closed = true;
            break;
          }
        }
      }
      if (!closed) throw new Error(`${method[0]}() 缺少右括号 )`);
      foundMethod = true;
    }
    if (!foundMethod) return null;
    this.position = cursor;
    return resolveList(this.source.slice(start, cursor), this.sheet, this.resolveSymbol);
  }

  private call(name: string, args: ExpressionValue[]): number {
    const normalized = name.toLowerCase();
    if (args.length !== 1) throw new Error(`${name}() 目前只接受一个参数`);
    const list = args[0];
    if (typeof list === "number" || list === null) throw new Error(`${name}() 需要 List 参数`);
    const numericValues = list.values.filter((value): value is number => typeof value === "number" && Number.isFinite(value));

    switch (normalized) {
      case "sum": return numericValues.reduce((total, value) => total + value, 0);
      case "average":
      case "avg":
        if (numericValues.length === 0) throw new Error("average() 没有可计算的数值");
        return numericValues.reduce((total, value) => total + value, 0) / numericValues.length;
      case "count": return list.values.filter((value) => value !== null && value !== "").length;
      case "min":
        if (numericValues.length === 0) throw new Error("min() 没有可计算的数值");
        return Math.min(...numericValues);
      case "max":
        if (numericValues.length === 0) throw new Error("max() 没有可计算的数值");
        return Math.max(...numericValues);
      default: throw new Error(`未知函数：${name}`);
    }
  }

  private callIf(args: string[]): number {
    if (args.length !== 3 || args.some((argument) => !argument.trim())) {
      throw new Error("if() 需要条件、符合时返回值、不符合时返回值三个参数");
    }
    const condition = this.evaluateNumberCondition(args[0]);
    const selectedBranch = condition ? args[1] : args[2];
    try {
      const value = new NumberExpressionParser(selectedBranch, this.resolveSymbol, this.sheet).parse();
      if (value === null) throw new Error("返回了 null");
      return value;
    } catch (error) {
      const branchName = condition ? "符合条件" : "不符合条件";
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`if() ${branchName}的返回值必须是 Number：${message}`);
    }
  }

  private callListAggregate(name: string, args: string[]): number {
    if (args.length !== 1 || !args[0]?.trim()) throw new Error(`${name}() 需要一个 List 参数`);
    let list: ListValue;
    try {
      list = resolveList(args[0], this.sheet, this.resolveSymbol);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`${name}() 需要 List 参数：${message}`);
    }
    return this.call(name, [list]);
  }

  private callNumberEndpoint(name: string, args: string[]): number | null {
    const endpoint = resolveRangeEndpoint(`${name}(${args.join(", ")})`, this.sheet);
    if (endpoint === null) return null;
    const address = `${indexToColumn(endpoint.column)}${endpoint.row + 1}`;
    const value = valueAt(this.sheet, endpoint.row, endpoint.column);
    if (typeof value !== "number" || !Number.isFinite(value)) {
      throw new Error(`${name}() 找到的 ${address} 不是数值单元格`);
    }
    return value;
  }

  private evaluateNumberCondition(source: string): boolean {
    const expression = unwrapConditionParentheses(source);
    if (!expression) throw new Error("if() 条件不能为空");

    const alternatives = splitTopLevelLogical(expression, "or");
    if (alternatives.length > 1) return alternatives.some((part) => this.evaluateNumberCondition(part));

    const requirements = splitTopLevelLogical(expression, "and");
    if (requirements.length > 1) return requirements.every((part) => this.evaluateNumberCondition(part));

    const negation = expression.match(/^not\b/i);
    if (negation) {
      const remainder = expression.slice(negation[0].length).trim();
      if (!remainder) throw new Error("if() 条件中的 not 后面缺少条件");
      return !this.evaluateNumberCondition(remainder);
    }

    if (/^(true|false)$/i.test(expression)) return expression.toLowerCase() === "true";
    const typeCheck = expression.match(/^(.+?)\s+is\s+(not\s+)?(number|null|text|string)$/i);
    if (typeCheck) {
      const value = this.resolveConditionValue(typeCheck[1]);
      const expectedType = typeCheck[3].toLowerCase();
      const matches = expectedType === "number"
        ? typeof value === "number" && Number.isFinite(value)
          || typeof value === "object" && value !== null && "kind" in value && value.kind === "list" && coerceSingleElementListToNumber(value).converted
        : expectedType === "null"
          ? value === null || value === ""
          : typeof value === "string" && value.length > 0;
      return typeCheck[2] ? !matches : matches;
    }
    const comparison = this.splitNumberComparison(expression);
    if (!comparison) throw new Error("if() 条件需要使用 >、>=、<、<=、== 或 != 比较 Number");
    const left = new NumberExpressionParser(comparison.left, this.resolveSymbol, this.sheet).parse();
    const right = new NumberExpressionParser(comparison.right, this.resolveSymbol, this.sheet).parse();
    if (left === null || right === null) throw new Error("if() 条件不能使用 null 参与数值比较，请先用 is null 判断");
    switch (comparison.operator) {
      case ">": return left > right;
      case ">=": return left >= right;
      case "<": return left < right;
      case "<=": return left <= right;
      case "==": return left === right;
      case "!=": return left !== right;
      default: return false;
    }
  }

  private splitNumberComparison(source: string): { left: string; operator: string; right: string } | null {
    let depth = 0;
    for (let index = 0; index < source.length; index += 1) {
      const character = source[index];
      if (character === "(") depth += 1;
      else if (character === ")") depth -= 1;
      else if (depth === 0) {
        const operator = [">=", "<=", "!=", "==", ">", "<"].find((candidate) => source.startsWith(candidate, index));
        if (!operator) continue;
        const left = source.slice(0, index).trim();
        const right = source.slice(index + operator.length).trim();
        if (!left || !right) throw new Error(`if() 条件比较符 ${operator} 两侧都需要 Number 表达式`);
        return { left, operator, right };
      }
      if (depth < 0) throw new Error(`if() 条件括号不完整：${source}`);
    }
    if (depth !== 0) throw new Error(`if() 条件括号不完整：${source}`);
    return null;
  }

  private resolveConditionValue(source: string): unknown {
    const operand = source.trim();
    const cell = operand.match(/^([A-Z]+)(\d+)$/i);
    if (cell) {
      const column = columnToIndex(cell[1]);
      const row = Number(cell[2]) - 1;
      if (column >= this.sheet.colCount || row < 0 || row >= this.sheet.rowCount) {
        throw new Error(`工作表中不存在 ${operand.toUpperCase()} 单元格`);
      }
      return valueAt(this.sheet, row, column);
    }

    if (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(operand)) {
      const resolved = this.resolveSymbol(operand);
      return resolved.kind === "number" ? resolved.value : resolved;
    }

    return new NumberExpressionParser(operand, this.resolveSymbol, this.sheet).parse();
  }

  private readListLiteralSource(): string {
    const start = this.position;
    let depth = 0;
    let quote: "'" | '"' | null = null;
    for (let index = start; index < this.source.length; index += 1) {
      const character = this.source[index];
      if (quote) {
        if (character === quote && this.source[index - 1] !== "\\") quote = null;
        continue;
      }
      if (character === "'" || character === '"') {
        quote = character;
        continue;
      }
      if (character === "[") depth += 1;
      else if (character === "]") {
        depth -= 1;
        if (depth === 0) {
          this.position = index + 1;
          return this.source.slice(start, this.position);
        }
      }
    }
    throw new Error("列表字面量缺少右方括号 ]");
  }

  private readFunctionArgumentSources(name: string): string[] {
    const args: string[] = [];
    let start = this.position;
    let depth = 0;
    let squareDepth = 0;
    let quote: "'" | '"' | null = null;
    for (let index = this.position; index < this.source.length; index += 1) {
      const character = this.source[index];
      if (quote) {
        if (character === quote && this.source[index - 1] !== "\\") quote = null;
        continue;
      }
      if (character === "'" || character === '"') {
        quote = character;
        continue;
      }
      if (character === "[") squareDepth += 1;
      else if (character === "]") squareDepth = Math.max(0, squareDepth - 1);
      else if (character === "(") depth += 1;
      else if (character === ")") {
        if (depth > 0) {
          depth -= 1;
          continue;
        }
        if (squareDepth > 0) continue;
        args.push(this.source.slice(start, index).trim());
        this.position = index + 1;
        return args;
      } else if (character === "," && depth === 0 && squareDepth === 0) {
        args.push(this.source.slice(start, index).trim());
        start = index + 1;
      }
    }
    if (quote) throw new Error(`函数 ${name} 的引号不完整`);
    throw new Error(`函数 ${name} 缺少右括号 )`);
  }

  private requireNumber(value: ExpressionValue): number {
    if (value === null) throw new Error("null 不能参与数值运算");
    if (typeof value === "number" && Number.isFinite(value)) return value;
    if (typeof value !== "number") {
      const converted = coerceSingleElementListToNumber(value);
      if (converted.converted) return converted.value!;
      if (value.values.length !== 1) {
        throw new Error(`List 不能直接参与四则运算：当前包含 ${value.values.length} 个元素，请先使用 sum/average 等函数`);
      }
      const address = value.addresses[0] ?? "唯一元素";
      throw new Error(`List 的唯一元素 ${address} 不能转换为 Number`);
    }
    throw new Error("数值不是有效的有限 Number");
  }

  private skipWhitespace() {
    while (/\s/.test(this.source[this.position] ?? "")) this.position += 1;
  }
}

export function evaluateFieldSet(fields: FieldDefinition[], sheet: ParsedSheet): Map<string, FieldResult> {
  const results = new Map<string, FieldResult>();
  const fieldsByName = new Map<string, FieldDefinition>();
  const duplicateNames = new Set<string>();

  for (const field of fields) {
    if (fieldsByName.has(field.name)) duplicateNames.add(field.name);
    fieldsByName.set(field.name, field);
  }

  const evaluate = (field: FieldDefinition, stack: string[]): EvaluatedValue => {
    const cached = results.get(field.id);
    if (cached?.value) return cached.value;
    if (cached?.error) throw new Error(cached.error);
    if (duplicateNames.has(field.name)) throw new Error(`字段名重复：${field.name}`);
    if (stack.includes(field.name)) throw new Error(`检测到循环引用：${[...stack, field.name].join(" → ")}`);

    try {
      let value: EvaluatedValue;
      const resolveDependency: SymbolResolver = (name) => {
        const dependency = fieldsByName.get(name);
        if (!dependency) throw new Error(`未定义字段：${name}`);
        return evaluate(dependency, [...stack, field.name]);
      };
      if (field.type === "list") {
        value = resolveList(field.formula, sheet, resolveDependency);
      } else {
        const parser = new NumberExpressionParser(
          field.formula.replace(/;$/, ""),
          resolveDependency,
          sheet,
        );
        value = { kind: "number", value: parser.parse() };
      }
      results.set(field.id, { fieldId: field.id, value });
      return value;
    } catch (error) {
      const message = error instanceof Error ? error.message : "计算失败";
      results.set(field.id, { fieldId: field.id, error: message });
      throw error;
    }
  };

  for (const field of fields) {
    try {
      evaluate(field, []);
    } catch {
      // Error is stored per field; dependent fields receive their own propagated error.
    }
  }
  return results;
}
