import type { FieldType } from "./domain";

export interface FormulaHelp {
  name: string;
  signature: string;
  description: string;
  detail: string;
  returns: string;
}

export interface FormulaEditorDiagnostic {
  message: string;
  start: number;
  end: number;
  severity: "error" | "warning";
}

export interface FormulaFunction extends FormulaHelp {
  snippet: string;
  methodSignature?: string;
  methodSnippet?: string;
  availableFor: FieldType[];
  invocation?: "function" | "list-method" | "function-and-list-method";
}

export const FORMULA_FUNCTIONS: FormulaFunction[] = [
  { name: "start", signature: "start(column, row => condition, index = 1)", description: "从上往下查找第 index 个符合条件的单元格", detail: "在范围两端使用时返回单元格位置；单独用于 Number 公式时返回单元格数值；后接 filter/map/offset/signedBy/dropFirst/dropLast 时会先作为单元素 List 完成链式计算，再按 Number 规则转换；单独用于 List 公式时返回仅含该单元格的 List。找不到时返回 null；范围运算 : 任一端为 null 或左端点位于右端点之后时返回空列表。固定端点即使单元格内容为空也仍是有效位置。Lambda 可用 row.A、row.B 读取同行其他列。", returns: "Cell / Number / List / null", snippet: "start(${1:C}, ${2:row} => ${3:row}.${4:C} is number, ${5:1})", availableFor: ["list", "number"] },
  { name: "end", signature: "end(column, row => condition, index = 1)", description: "从下往上查找倒数第 index 个符合条件的单元格", detail: "在范围两端使用时返回单元格位置；单独用于 Number 公式时返回单元格数值；后接 filter/map/offset/signedBy/dropFirst/dropLast 时会先作为单元素 List 完成链式计算，再按 Number 规则转换；单独用于 List 公式时返回仅含该单元格的 List。找不到时返回 null；范围运算 : 任一端为 null 或左端点位于右端点之后时返回空列表。固定端点即使单元格内容为空也仍是有效位置。Lambda 可用 row.A、row.B 读取同行其他列。", returns: "Cell / Number / List / null", snippet: "end(${1:C}, ${2:row} => ${3:row}.${4:C} is number, ${5:1})", availableFor: ["list", "number"] },
  { name: "filter", signature: "filter(column, row => condition)", methodSignature: "list.filter(row => condition)", description: "按行筛选目标列或当前列表，可访问同行其他列", detail: "函数写法例如 filter(C, row => row.A == \"华东区\" and row.C > 0)；链式写法例如 income.filter(row => value > 0 and row.A == \"华东区\")。链式写法中的 value 是当前列表元素。旧写法 filter(C:C, value is number) 仍兼容。", returns: "List", snippet: "filter(${1:C}, ${2:row} => ${3:row}.${4:C} is number)", methodSnippet: "filter(${1:row} => ${2:value} is number)", availableFor: ["list"], invocation: "function-and-list-method" },
  { name: "map", signature: "map(column/list, row => expression)", methodSignature: "list.map(row => expression)", description: "逐行转换目标列或当前列表，可访问同行其他列", detail: "函数写法例如 map(filter(C, row => row.C is number), row => row.C - row.D)；链式写法例如 income.map(row => value - row.D)。返回地址保持不变，列表值替换为每行表达式的结果；支持 +、-、*、/ 和括号，参与算术的空单元格自动按 0 处理。", returns: "List", snippet: "map(${1:C}, ${2:row} => ${3:row}.${4:C})", methodSnippet: "map(${1:row} => ${2:value})", availableFor: ["list"], invocation: "function-and-list-method" },
  { name: "offset", signature: "list.offset(rows)", description: "将列表中的所有单元格引用整体按行移动", detail: "返回一个新 List，并重新读取移动后单元格的值；正数向下、负数向上、0 保持不变。例如 A2:A5.offset(1) 返回 A3:A6，income.offset(-1) 整体上移一行。rows 必须是整数，可以继续链式调用其他 List 方法。", returns: "List", snippet: "offset(${1:1})", availableFor: ["list"], invocation: "list-method" },
  { name: "signedBy", signature: 'list.signedBy(directionColumn, positiveText = "借", negativeText = "贷")', description: "根据同行方向列为列表数值添加正负号", detail: "逐个读取列表元素同行的方向列；匹配正向文本时返回绝对值，匹配负向文本时返回负绝对值。signedBy(I) 默认“借”为正、“贷”为负；也可写 signedBy(I, \"借方\", \"贷方\")。方向为空、未知或列表值不能转为 Number 时会报错。", returns: "List", snippet: "signedBy(${1:I})", availableFor: ["list"], invocation: "list-method" },
  { name: "dropFirst", signature: "list.dropFirst(count = 1)", description: "舍弃列表开头的若干元素", detail: "返回一个新 List，不修改原列表。count 默认为 1，必须是大于等于 0 的整数；超过列表长度时返回空列表。可以继续链式调用 dropLast() 或 dropFirst()。", returns: "List", snippet: "dropFirst(${1:1})", availableFor: ["list"], invocation: "list-method" },
  { name: "dropLast", signature: "list.dropLast(count = 1)", description: "舍弃列表末尾的若干元素", detail: "返回一个新 List，不修改原列表。count 默认为 1，必须是大于等于 0 的整数；超过列表长度时返回空列表。可以继续链式调用 dropFirst() 或 dropLast()。", returns: "List", snippet: "dropLast(${1:1})", availableFor: ["list"], invocation: "list-method" },
  { name: "if", signature: "if(condition, whenTrue, whenFalse)", description: "根据条件选择符合当前字段类型的结果", detail: "Number 公式最终命中的分支必须是 Number，或仅含一个可转为 Number 元素的 List；List 公式最终命中的分支必须是 []、范围、start/end、filter、map、List 字段、List 链式方法或嵌套 List if。未命中的分支不会计算。", returns: "Number / List", snippet: "if(${1:I5} is number, ${2:I5}, ${3:0})", availableFor: ["number", "list"] },
  { name: "sum", signature: "sum(list)", description: "求列表中所有数值的总和", detail: "参数必须是 List 字段。", returns: "Number", snippet: "sum(${1:list})", availableFor: ["number"] },
  { name: "average", signature: "average(list)", description: "计算列表中数值的平均值", detail: "空列表或没有数值时会报错。", returns: "Number", snippet: "average(${1:list})", availableFor: ["number"] },
  { name: "count", signature: "count(list)", description: "统计列表中的非空单元格数量", detail: "文本和数值都会计入。", returns: "Number", snippet: "count(${1:list})", availableFor: ["number"] },
  { name: "min", signature: "min(list)", description: "返回列表中的最小数值", detail: "列表中至少需要一个数值。", returns: "Number", snippet: "min(${1:list})", availableFor: ["number"] },
  { name: "max", signature: "max(list)", description: "返回列表中的最大数值", detail: "列表中至少需要一个数值。", returns: "Number", snippet: "max(${1:list})", availableFor: ["number"] },
];

export const FORMULA_LIST_METHODS = FORMULA_FUNCTIONS.filter((item) => item.invocation === "list-method" || item.invocation === "function-and-list-method");

export const FORMULA_CONDITIONS = [
  { label: "value is number", description: "单元格是有限数值" },
  { label: "value is text", description: "单元格是非空文本" },
  { label: "value != null", description: "单元格非空" },
  { label: "value == null", description: "单元格为空" },
  { label: "value > 0", description: "单元格数值大于 0" },
  { label: "value >= 0", description: "单元格数值大于等于 0" },
  { label: "value is number and value > 0", description: "同时满足数值和大于 0" },
  { label: "value == null or value == 0", description: "为空或等于 0" },
  { label: "not (value is text)", description: "不是非空文本" },
];

export const FORMULA_CONDITION_OPERATORS = [
  { label: "and", description: "左右条件必须同时成立" },
  { label: "or", description: "左右条件任意一个成立" },
  { label: "not", description: "反转后面的条件结果" },
];

export function syntaxDiagnostics(formula: string): FormulaEditorDiagnostic[] {
  if (!formula.trim()) return [{ message: "请输入字段公式", start: 0, end: Math.max(1, formula.length), severity: "error" }];
  const stack: Array<{ character: "(" | "["; index: number }> = [];
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < formula.length; index += 1) {
    const character = formula[index];
    if (quote) {
      if (character === quote && formula[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') quote = character;
    else if (character === "(" || character === "[") stack.push({ character, index });
    else if (character === ")" || character === "]") {
      const expectedOpening = character === ")" ? "(" : "[";
      const opening = stack.at(-1);
      if (!opening) {
        const message = character === ")" ? "多余的右括号 )" : "多余的右方括号 ]";
        return [{ message, start: index, end: index + 1, severity: "error" }];
      }
      if (opening.character !== expectedOpening) {
        const expectedClosing = opening.character === "(" ? ")" : "]";
        return [{ message: `括号不匹配，应使用 ${expectedClosing}`, start: index, end: index + 1, severity: "error" }];
      }
      stack.pop();
    }
  }
  if (quote) return [{ message: "字符串缺少结束引号", start: Math.max(0, formula.lastIndexOf(quote)), end: formula.length, severity: "error" }];
  if (stack.length > 0) {
    const opening = stack.at(-1)!;
    const message = opening.character === "(" ? "缺少右括号 )" : "缺少右方括号 ]";
    return [{ message, start: opening.index, end: opening.index + 1, severity: "error" }];
  }
  return [];
}

export function diagnosticFromError(formula: string, message: string): FormulaEditorDiagnostic {
  const position = message.match(/位置\s*(\d+)/);
  if (position) {
    const start = Math.max(0, Number(position[1]) - 1);
    return { message, start, end: Math.min(formula.length, start + 1), severity: "error" };
  }
  const symbol = message.match(/(?:未定义字段|未知函数|字段名重复|无效列名)：\s*([\p{L}\p{N}_]+)/u)?.[1];
  if (symbol) {
    const start = formula.toLowerCase().indexOf(symbol.toLowerCase());
    if (start >= 0) return { message, start, end: start + symbol.length, severity: "error" };
  }
  const unrecognized = message.match(/无法识别：(.+)$/)?.[1];
  if (unrecognized) {
    const start = formula.lastIndexOf(unrecognized);
    if (start >= 0) return { message, start, end: formula.length, severity: "error" };
  }
  return { message, start: 0, end: Math.max(1, formula.length), severity: "error" };
}

export function formulaHelpForName(name: string): FormulaHelp | null {
  return FORMULA_FUNCTIONS.find((item) => item.name.toLowerCase() === name.toLowerCase()) ?? null;
}
