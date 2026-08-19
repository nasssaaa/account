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
  return condition
    .trim()
    .replace(/^if\s*\((.*)\)$/i, "$1")
    .replace(/object\s+is\s+not\s+null/gi, "value != null")
    .replace(/object\s+is\s+null/gi, "value == null")
    .replace(/value\s+is\s+not\s+null/gi, "value != null")
    .replace(/value\s+is\s+null/gi, "value == null");
}

function matchesCondition(value: CellPrimitive, source: string): boolean {
  const condition = normalizeCondition(source);
  if (/^value\s*!=\s*null$/i.test(condition)) return value !== null && value !== "";
  if (/^value\s*==\s*null$/i.test(condition)) return value === null || value === "";
  if (/^value\s+is\s+number$/i.test(condition)) return typeof value === "number" && Number.isFinite(value);
  if (/^value\s+is\s+(text|string)$/i.test(condition)) return typeof value === "string" && value.length > 0;

  const comparison = condition.match(/^value\s*(>=|<=|!=|==|>|<)\s*(.+)$/i);
  if (!comparison) throw new Error(`暂不支持的条件：${source}`);

  const [, operator, rawRight] = comparison;
  let right: string | number | boolean;
  const trimmed = rawRight.trim();
  if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) right = Number(trimmed);
  else if (/^(true|false)$/i.test(trimmed)) right = trimmed.toLowerCase() === "true";
  else {
    const quoted = trimmed.match(/^(?:"([\s\S]*)"|'([\s\S]*)')$/);
    if (!quoted) throw new Error(`条件值需要是数字、布尔值或引号文本：${rawRight}`);
    right = quoted[1] ?? quoted[2];
  }

  switch (operator) {
    case "==": return value === right;
    case "!=": return value !== right;
    case ">": return typeof value === typeof right && value! > right!;
    case ">=": return typeof value === typeof right && value! >= right!;
    case "<": return typeof value === typeof right && value! < right!;
    case "<=": return typeof value === typeof right && value! <= right!;
    default: return false;
  }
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

export function resolveList(formula: string, sheet: ParsedSheet): ListValue {
  const source = formula.trim().replace(/;$/, "").trim();

  const dynamic = source.match(
    /^start\(\s*([A-Z]+)\s*,\s*(.+)\)\s*:\s*end\(\s*([A-Z]+)\s*,\s*(.+)\)$/i,
  );
  if (dynamic) {
    const [, startColumnName, startCondition, endColumnName, endCondition] = dynamic;
    const startColumn = columnToIndex(startColumnName);
    const endColumn = columnToIndex(endColumnName);
    if (startColumn !== endColumn) throw new Error("第一期 start/end 需要位于同一列");
    if (startColumn >= sheet.colCount) throw new Error(`工作表中不存在 ${startColumnName.toUpperCase()} 列`);

    let first = -1;
    let last = -1;
    for (let row = 0; row < sheet.rowCount; row += 1) {
      if (matchesCondition(valueAt(sheet, row, startColumn), startCondition)) {
        first = row;
        break;
      }
    }
    for (let row = sheet.rowCount - 1; row >= 0; row -= 1) {
      if (matchesCondition(valueAt(sheet, row, endColumn), endCondition)) {
        last = row;
        break;
      }
    }
    if (first < 0 || last < 0 || first > last) throw new Error("没有找到符合 start/end 条件的单元格");
    return makeRange(sheet, first, startColumn, last, endColumn);
  }

  const filtered = source.match(/^filter\(\s*([A-Z]+):\1\s*,\s*(.+)\)$/i);
  if (filtered) {
    const column = columnToIndex(filtered[1]);
    if (column >= sheet.colCount) throw new Error(`工作表中不存在 ${filtered[1].toUpperCase()} 列`);
    const addresses: string[] = [];
    const values: CellPrimitive[] = [];
    for (let row = 0; row < sheet.rowCount; row += 1) {
      const value = valueAt(sheet, row, column);
      if (matchesCondition(value, filtered[2])) {
        addresses.push(`${indexToColumn(column)}${row + 1}`);
        values.push(value);
      }
    }
    return { kind: "list", addresses, values };
  }

  const range = source.match(/^([A-Z]+)(\d+)\s*:\s*([A-Z]+)(\d+)$/i);
  if (range) {
    const startColumn = columnToIndex(range[1]);
    const startRow = Number(range[2]) - 1;
    const endColumn = columnToIndex(range[3]);
    const endRow = Number(range[4]) - 1;
    if (startRow < 0 || endRow < 0) throw new Error("单元格行号必须从 1 开始");
    return makeRange(sheet, startRow, startColumn, endRow, endColumn);
  }

  const discrete = source.match(/^\(([^)]+)\)$/);
  if (discrete) {
    const addresses = discrete[1].split(",").map((item) => item.trim().toUpperCase());
    const values = addresses.map((address) => {
      const match = address.match(/^([A-Z]+)(\d+)$/);
      if (!match) throw new Error(`无效单元格地址：${address}`);
      return valueAt(sheet, Number(match[2]) - 1, columnToIndex(match[1]));
    });
    return { kind: "list", addresses, values };
  }

  throw new Error("列表公式需要使用 A1:A10、start(...):end(...)、filter(...) 或离散单元格列表");
}

type ExpressionValue = number | ListValue;
type SymbolResolver = (name: string) => EvaluatedValue;

class NumberExpressionParser {
  private position = 0;

  constructor(
    private readonly source: string,
    private readonly resolveSymbol: SymbolResolver,
    private readonly sheet: ParsedSheet,
  ) {}

  parse(): number {
    const result = this.parseAdditive();
    this.skipWhitespace();
    if (this.position !== this.source.length) throw new Error(`无法识别：${this.source.slice(this.position)}`);
    return this.requireNumber(result);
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
    if (this.source[this.position] === "(") {
      this.position += 1;
      const value = this.parseAdditive();
      this.skipWhitespace();
      if (this.source[this.position] !== ")") throw new Error("缺少右括号 )");
      this.position += 1;
      return value;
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
      const value = valueAt(this.sheet, Number(cell[2]) - 1, columnToIndex(cell[1]));
      if (typeof value !== "number") throw new Error(`${name.toUpperCase()} 不是数值单元格`);
      return value;
    }

    const resolved = this.resolveSymbol(name);
    return resolved.kind === "number" ? resolved.value : resolved;
  }

  private call(name: string, args: ExpressionValue[]): number {
    const normalized = name.toLowerCase();
    if (args.length !== 1) throw new Error(`${name}() 目前只接受一个参数`);
    const list = args[0];
    if (typeof list === "number") throw new Error(`${name}() 需要 List 参数`);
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

  private requireNumber(value: ExpressionValue): number {
    if (typeof value !== "number" || !Number.isFinite(value)) throw new Error("List 不能直接参与四则运算，请先使用 sum/average 等函数");
    return value;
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
      if (field.type === "list") {
        value = resolveList(field.formula, sheet);
      } else {
        const parser = new NumberExpressionParser(
          field.formula.replace(/;$/, ""),
          (name) => {
            const dependency = fieldsByName.get(name);
            if (!dependency) throw new Error(`未定义字段：${name}`);
            return evaluate(dependency, [...stack, field.name]);
          },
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
