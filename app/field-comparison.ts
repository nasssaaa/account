import type { CellPrimitive, FieldDefinition, FieldResult } from "./domain";

export type FieldComparisonStatus = "equal" | "different" | "error";

export interface FieldComparisonOptions {
  listDecimalPlaces?: number;
  comparisonFields?: readonly FieldDefinition[];
}

export interface ListDifferenceItem {
  address: string;
  value: CellPrimitive;
}

export interface ListMatchItem {
  primary: ListDifferenceItem;
  comparison: ListDifferenceItem;
}

export interface FieldComparison {
  fieldId: string;
  fieldName: string;
  fieldType: FieldDefinition["type"];
  status: FieldComparisonStatus;
  primaryResult?: FieldResult;
  comparisonResult?: FieldResult;
  listMatches: ListMatchItem[];
  primaryMatched: ListDifferenceItem[];
  primaryOnly: ListDifferenceItem[];
  comparisonOnly: ListDifferenceItem[];
  numberDelta?: number | null;
  error?: string;
}

const defaultListComparisonDecimalPlaces = 2;

function comparableFieldKey(field: Pick<FieldDefinition, "name" | "type">): string {
  return `${field.type}:${field.name.trim().normalize("NFKC").toLocaleLowerCase("zh-CN")}`;
}

function normalizedDecimalPlaces(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value)) return defaultListComparisonDecimalPlaces;
  return Math.max(0, Math.min(8, Math.trunc(value)));
}

function roundedListNumberToken(value: number, decimalPlaces: number): string {
  if (Number.isNaN(value)) return "number:NaN";
  if (!Number.isFinite(value)) return `number:${value}`;
  const factor = 10 ** decimalPlaces;
  const scaled = Math.abs(value) * factor;
  const rounded = Math.sign(value) * Math.round(scaled + Number.EPSILON * Math.max(1, scaled)) / factor;
  return `number:${Object.is(rounded, -0) ? (0).toFixed(decimalPlaces) : rounded.toFixed(decimalPlaces)}`;
}

function primitiveToken(value: CellPrimitive, decimalPlaces: number): string {
  if (value === null) return "null";
  if (value instanceof Date) return `date:${value.getTime()}`;
  if (typeof value === "number") return roundedListNumberToken(value, decimalPlaces);
  return `${typeof value}:${String(value)}`;
}

function numbersEqual(left: number | null, right: number | null): boolean {
  if (left === null || right === null) return left === right;
  if (Number.isNaN(left) || Number.isNaN(right)) return Number.isNaN(left) && Number.isNaN(right);
  if (!Number.isFinite(left) || !Number.isFinite(right)) return left === right;
  return Math.abs(left - right) <= Number.EPSILON * 16 * Math.max(1, Math.abs(left), Math.abs(right));
}

function errorComparison(field: FieldDefinition, primaryResult: FieldResult | undefined, comparisonResult: FieldResult | undefined, error: string): FieldComparison {
  return {
    fieldId: field.id,
    fieldName: field.name,
    fieldType: field.type,
    status: "error",
    primaryResult,
    comparisonResult,
    listMatches: [],
    primaryMatched: [],
    primaryOnly: [],
    comparisonOnly: [],
    error,
  };
}

function compareList(field: FieldDefinition, primaryResult: FieldResult, comparisonResult: FieldResult, decimalPlaces: number): FieldComparison {
  const primary = primaryResult.value;
  const comparison = comparisonResult.value;
  if (primary?.kind !== "list" || comparison?.kind !== "list") {
    return errorComparison(field, primaryResult, comparisonResult, "字段没有返回可比较的 List");
  }

  const comparisonBuckets = new Map<string, number[]>();
  comparison.values.forEach((value, index) => {
    const key = primitiveToken(value, decimalPlaces);
    const bucket = comparisonBuckets.get(key);
    if (bucket) bucket.push(index);
    else comparisonBuckets.set(key, [index]);
  });
  const matchedComparisonIndexes = new Set<number>();
  const listMatches: ListMatchItem[] = [];
  const primaryMatched: ListDifferenceItem[] = [];
  const primaryOnly: ListDifferenceItem[] = [];

  primary.values.forEach((value, index) => {
    const bucket = comparisonBuckets.get(primitiveToken(value, decimalPlaces));
    const matchedIndex = bucket?.pop();
    if (matchedIndex === undefined) {
      primaryOnly.push({ address: primary.addresses[index] ?? "", value });
    } else {
      matchedComparisonIndexes.add(matchedIndex);
      const primaryItem = { address: primary.addresses[index] ?? "", value };
      const comparisonItem = {
        address: comparison.addresses[matchedIndex] ?? "",
        value: comparison.values[matchedIndex],
      };
      listMatches.push({ primary: primaryItem, comparison: comparisonItem });
      primaryMatched.push(primaryItem);
    }
  });

  const comparisonOnly = comparison.values.flatMap((value, index) => (
    matchedComparisonIndexes.has(index)
      ? []
      : [{ address: comparison.addresses[index] ?? "", value }]
  ));
  return {
    fieldId: field.id,
    fieldName: field.name,
    fieldType: field.type,
    status: primaryOnly.length === 0 && comparisonOnly.length === 0 ? "equal" : "different",
    primaryResult,
    comparisonResult,
    listMatches,
    primaryMatched,
    primaryOnly,
    comparisonOnly,
  };
}

function compareNumber(field: FieldDefinition, primaryResult: FieldResult, comparisonResult: FieldResult): FieldComparison {
  const primary = primaryResult.value;
  const comparison = comparisonResult.value;
  if (primary?.kind !== "number" || comparison?.kind !== "number") {
    return errorComparison(field, primaryResult, comparisonResult, "字段没有返回可比较的 Number");
  }
  const equal = numbersEqual(primary.value, comparison.value);
  return {
    fieldId: field.id,
    fieldName: field.name,
    fieldType: field.type,
    status: equal ? "equal" : "different",
    primaryResult,
    comparisonResult,
    listMatches: [],
    primaryMatched: [],
    primaryOnly: [],
    comparisonOnly: [],
    numberDelta: primary.value === null || comparison.value === null ? null : primary.value - comparison.value,
  };
}

export function compareFieldResults(
  fields: readonly FieldDefinition[],
  primaryResults: ReadonlyMap<string, FieldResult>,
  comparisonResults: ReadonlyMap<string, FieldResult>,
  options: FieldComparisonOptions = {},
): Map<string, FieldComparison> {
  const comparisons = new Map<string, FieldComparison>();
  const listDecimalPlaces = normalizedDecimalPlaces(options.listDecimalPlaces);
  const comparisonFieldsByKey = options.comparisonFields
    ? new Map(options.comparisonFields.map((field) => [comparableFieldKey(field), field]))
    : null;
  for (const field of fields) {
    const primaryResult = primaryResults.get(field.id);
    const comparisonField = comparisonFieldsByKey?.get(comparableFieldKey(field));
    const comparisonResult = comparisonResults.get(comparisonField?.id ?? field.id);
    if (comparisonFieldsByKey && !comparisonField) {
      comparisons.set(field.id, errorComparison(
        field,
        primaryResult,
        undefined,
        `对比字段集中缺少同名 ${field.type === "list" ? "List" : "Number"} 字段：${field.name}`,
      ));
      continue;
    }
    const calculationError = primaryResult?.error || comparisonResult?.error;
    if (!primaryResult || !comparisonResult || calculationError) {
      comparisons.set(field.id, errorComparison(
        field,
        primaryResult,
        comparisonResult,
        calculationError ?? "字段缺少计算结果",
      ));
      continue;
    }
    comparisons.set(field.id, field.type === "list"
      ? compareList(field, primaryResult, comparisonResult, listDecimalPlaces)
      : compareNumber(field, primaryResult, comparisonResult));
  }
  return comparisons;
}
