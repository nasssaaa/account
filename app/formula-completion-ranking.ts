export type FormulaCompletionKind = "function" | "field" | "method" | "condition";
export type FormulaConditionStyle = "legacy" | "lambda";

export interface FormulaCompletionUsageEntry {
  count: number;
  lastUsedAt: number;
  label?: string;
}

export type FormulaCompletionUsage = Record<string, FormulaCompletionUsageEntry>;

export interface SavedFormulaForCompletion {
  name: string;
  formula: string;
  savedAt?: number;
}

const maximumUsageCount = 999_999;
const maximumStoredEntries = 500;
const maximumTimestamp = 9_999_999_999_999;

export function formulaCompletionUsageKey(kind: FormulaCompletionKind, label: string): string {
  return `${kind}:${label.trim().toLocaleLowerCase()}`;
}

export function formulaConditionStyleUsageKey(
  functionName: string,
  isMethod: boolean,
  style: FormulaConditionStyle,
): string {
  return `condition-style:${isMethod ? "method" : "function"}:${functionName.toLocaleLowerCase()}:${style}`;
}

function globalConditionStyleUsageKey(style: FormulaConditionStyle): string {
  return `condition-style:${style}`;
}

interface FormulaCall {
  name: string;
  isMethod: boolean;
  args: string[];
}

function splitFormulaArguments(source: string): string[] {
  const args: string[] = [];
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
      args.push(source.slice(start, index).trim());
      start = index + 1;
    }
  }
  args.push(source.slice(start).trim());
  return args;
}

function closingParenthesis(source: string, openingIndex: number): number {
  let depth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = openingIndex; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') quote = character;
    else if (character === "(") depth += 1;
    else if (character === ")") {
      depth -= 1;
      if (depth === 0) return index;
    }
  }
  return -1;
}

function formulaCalls(source: string): FormulaCall[] {
  const calls: FormulaCall[] = [];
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
    if (!/[\p{L}_]/u.test(character)) continue;
    const start = index;
    index += 1;
    while (index < source.length && /[\p{L}\p{N}_]/u.test(source[index])) index += 1;
    const name = source.slice(start, index);
    let openingIndex = index;
    while (/\s/.test(source[openingIndex] ?? "")) openingIndex += 1;
    if (source[openingIndex] !== "(") {
      index -= 1;
      continue;
    }
    let precedingIndex = start - 1;
    while (precedingIndex >= 0 && /\s/.test(source[precedingIndex])) precedingIndex -= 1;
    const closingIndex = closingParenthesis(source, openingIndex);
    calls.push({
      name,
      isMethod: source[precedingIndex] === ".",
      args: closingIndex < 0 ? [] : splitFormulaArguments(source.slice(openingIndex + 1, closingIndex)),
    });
    index -= 1;
  }
  return calls;
}

function referencedFieldNames(source: string, availableNames: Map<string, string>): string[] {
  const references: string[] = [];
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
    if (!/[\p{L}_]/u.test(character)) continue;
    const start = index;
    index += 1;
    while (index < source.length && /[\p{L}\p{N}_]/u.test(source[index])) index += 1;
    const identifier = source.slice(start, index);
    let precedingIndex = start - 1;
    while (precedingIndex >= 0 && /\s/.test(source[precedingIndex])) precedingIndex -= 1;
    let followingIndex = index;
    while (/\s/.test(source[followingIndex] ?? "")) followingIndex += 1;
    const matchedName = availableNames.get(identifier.toLocaleLowerCase());
    if (matchedName && source[precedingIndex] !== "." && source[followingIndex] !== "(") references.push(matchedName);
    index -= 1;
  }
  return references;
}

function normalizedCondition(source: string): string {
  return source.trim().replace(/\s+/g, " ").toLocaleLowerCase();
}

function conditionFromCall(call: FormulaCall): string | null {
  const name = call.name.toLocaleLowerCase();
  if (name === "start" || name === "end") return call.args[1] || null;
  if (name === "filter") return call.args[call.isMethod ? 0 : 1] || null;
  return null;
}

function conditionStyle(condition: string): FormulaConditionStyle {
  return /^\s*(?:\(\s*[\p{L}_][\p{L}\p{N}_]*\s*\)|[\p{L}_][\p{L}\p{N}_]*)\s*=>/u.test(condition)
    ? "lambda"
    : "legacy";
}

export function buildFormulaCompletionUsage(formulas: SavedFormulaForCompletion[]): FormulaCompletionUsage {
  const availableNames = new Map(formulas.map((field) => [field.name.toLocaleLowerCase(), field.name]));
  const usage: FormulaCompletionUsage = {};
  const increment = (key: string, usedAt: number, label?: string) => {
    const current = usage[key];
    const next: FormulaCompletionUsageEntry = {
      count: Math.min(maximumUsageCount, (current?.count ?? 0) + 1),
      lastUsedAt: Math.min(maximumTimestamp, Math.max(0, Math.floor(usedAt))),
    };
    if (label ?? current?.label) next.label = label ?? current?.label;
    usage[key] = next;
  };
  formulas.forEach((field, fieldIndex) => {
    const usedAt = field.savedAt ?? fieldIndex + 1;
    for (const call of formulaCalls(field.formula)) {
      const kind: FormulaCompletionKind = call.isMethod ? "method" : "function";
      increment(formulaCompletionUsageKey(kind, call.name), usedAt);
      const condition = conditionFromCall(call);
      if (!condition) continue;
      const style = conditionStyle(condition);
      increment(formulaConditionStyleUsageKey(call.name, call.isMethod, style), usedAt);
      increment(globalConditionStyleUsageKey(style), usedAt);
      if (style === "legacy") {
        increment(formulaCompletionUsageKey("condition", normalizedCondition(condition)), usedAt, condition.trim());
      }
    }
    for (const fieldName of referencedFieldNames(field.formula, availableNames)) {
      increment(formulaCompletionUsageKey("field", fieldName), usedAt);
    }
  });
  const entries = Object.entries(usage);
  if (entries.length <= maximumStoredEntries) return usage;
  return Object.fromEntries(
    entries
      .sort((left, right) => right[1].lastUsedAt - left[1].lastUsedAt || right[1].count - left[1].count)
      .slice(0, maximumStoredEntries),
  );
}

export function savedFormulaConditionSuggestions(
  usage: FormulaCompletionUsage,
  limit = 8,
): string[] {
  return Object.entries(usage)
    .filter(([key, entry]) => key.startsWith("condition:") && Boolean(entry.label))
    .sort((left, right) => right[1].count - left[1].count || right[1].lastUsedAt - left[1].lastUsedAt)
    .slice(0, limit)
    .map(([, entry]) => entry.label!);
}

function combinedUsage(...entries: Array<FormulaCompletionUsageEntry | undefined>): FormulaCompletionUsageEntry | undefined {
  const present = entries.filter((entry): entry is FormulaCompletionUsageEntry => Boolean(entry));
  if (present.length === 0) return undefined;
  return {
    count: Math.min(maximumUsageCount, present.reduce((total, entry) => total + entry.count, 0)),
    lastUsedAt: Math.max(...present.map((entry) => entry.lastUsedAt)),
  };
}

export function formulaConditionCompletionUsage(
  usage: FormulaCompletionUsage,
  functionName: string,
  isMethod: boolean,
  style: FormulaConditionStyle,
  condition?: string,
): FormulaCompletionUsageEntry | undefined {
  const specificStyleUsage = usage[formulaConditionStyleUsageKey(functionName, isMethod, style)];
  const otherStyle: FormulaConditionStyle = style === "legacy" ? "lambda" : "legacy";
  const hasFunctionSpecificPreference = Boolean(
    specificStyleUsage || usage[formulaConditionStyleUsageKey(functionName, isMethod, otherStyle)],
  );
  return combinedUsage(
    specificStyleUsage ?? (hasFunctionSpecificPreference ? undefined : usage[globalConditionStyleUsageKey(style)]),
    style === "legacy" && condition
      ? usage[formulaCompletionUsageKey("condition", normalizedCondition(condition))]
      : undefined,
  );
}

export function prefersLegacyFormulaCondition(
  usage: FormulaCompletionUsage,
  functionName: string,
  isMethod: boolean,
): boolean {
  const legacy = formulaConditionCompletionUsage(usage, functionName, isMethod, "legacy")?.count ?? 0;
  const lambda = formulaConditionCompletionUsage(usage, functionName, isMethod, "lambda")?.count ?? 0;
  return legacy > lambda;
}

export function learnedFormulaFunctionSnippet(
  name: string,
  fallback: string,
  usage: FormulaCompletionUsage,
  isMethod: boolean,
): string {
  if (!prefersLegacyFormulaCondition(usage, name, isMethod)) return fallback;
  const normalizedName = name.toLocaleLowerCase();
  if (normalizedName === "filter") return isMethod
    ? "filter(${1:value is number})"
    : "filter(${1:C}, ${2:value is number})";
  if (!isMethod && (normalizedName === "start" || normalizedName === "end")) {
    return `${name}(\${1:C}, \${2:value is number}, \${3:1})`;
  }
  return fallback;
}

interface FormulaCompletionSortOptions {
  label: string;
  query: string;
  basePriority: string;
  usage?: FormulaCompletionUsageEntry;
}

export function formulaCompletionSortText({
  label,
  query,
  basePriority,
  usage,
}: FormulaCompletionSortOptions): string {
  const normalizedLabel = label.toLocaleLowerCase();
  const normalizedQuery = query.trim().toLocaleLowerCase();
  const matchPriority = normalizedQuery === ""
    ? "1"
    : normalizedLabel === normalizedQuery
      ? "0"
      : normalizedLabel.startsWith(normalizedQuery)
        ? "1"
        : normalizedLabel.includes(normalizedQuery) ? "2" : "3";
  const count = Math.min(maximumUsageCount, Math.max(0, Math.floor(usage?.count ?? 0)));
  const lastUsedAt = Math.min(maximumTimestamp, Math.max(0, Math.floor(usage?.lastUsedAt ?? 0)));
  const countPriority = String(maximumUsageCount - count).padStart(6, "0");
  const recencyPriority = String(maximumTimestamp - lastUsedAt).padStart(13, "0");
  return `${matchPriority}_${countPriority}_${recencyPriority}_${basePriority}_${normalizedLabel}`;
}
