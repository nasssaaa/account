import type { CellPrimitive, FieldDefinition, FieldResult } from "./domain";

export type FieldComparisonStatus = "equal" | "different" | "error";

export interface ListDifferenceItem {
  address: string;
  value: CellPrimitive;
}

export interface FieldComparison {
  fieldId: string;
  fieldName: string;
  fieldType: FieldDefinition["type"];
  status: FieldComparisonStatus;
  primaryResult?: FieldResult;
  comparisonResult?: FieldResult;
  primaryOnly: ListDifferenceItem[];
  comparisonOnly: ListDifferenceItem[];
  numberDelta?: number | null;
  error?: string;
}

const listComparisonDecimalPlaces = 2;

function roundedListNumberToken(value: number): string {
  if (Number.isNaN(value)) return "number:NaN";
  if (!Number.isFinite(value)) return `number:${value}`;
  const factor = 10 ** listComparisonDecimalPlaces;
  const scaled = Math.abs(value) * factor;
  const rounded = Math.sign(value) * Math.round(scaled + Number.EPSILON * Math.max(1, scaled)) / factor;
  return `number:${Object.is(rounded, -0) ? "0.00" : rounded.toFixed(listComparisonDecimalPlaces)}`;
}

function primitiveToken(value: CellPrimitive): string {
  if (value === null) return "null";
  if (value instanceof Date) return `date:${value.getTime()}`;
  if (typeof value === "number") return roundedListNumberToken(value);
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
    primaryOnly: [],
    comparisonOnly: [],
    error,
  };
}

function compareList(field: FieldDefinition, primaryResult: FieldResult, comparisonResult: FieldResult): FieldComparison {
  const primary = primaryResult.value;
  const comparison = comparisonResult.value;
  if (primary?.kind !== "list" || comparison?.kind !== "list") {
    return errorComparison(field, primaryResult, comparisonResult, "字段没有返回可比较的 List");
  }

  const comparisonBuckets = new Map<string, number[]>();
  comparison.values.forEach((value, index) => {
    const key = primitiveToken(value);
    const bucket = comparisonBuckets.get(key);
    if (bucket) bucket.push(index);
    else comparisonBuckets.set(key, [index]);
  });
  const matchedComparisonIndexes = new Set<number>();
  const primaryOnly: ListDifferenceItem[] = [];

  primary.values.forEach((value, index) => {
    const bucket = comparisonBuckets.get(primitiveToken(value));
    const matchedIndex = bucket?.pop();
    if (matchedIndex === undefined) {
      primaryOnly.push({ address: primary.addresses[index] ?? "", value });
    } else {
      matchedComparisonIndexes.add(matchedIndex);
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
    primaryOnly: [],
    comparisonOnly: [],
    numberDelta: primary.value === null || comparison.value === null ? null : primary.value - comparison.value,
  };
}

export function compareFieldResults(
  fields: readonly FieldDefinition[],
  primaryResults: ReadonlyMap<string, FieldResult>,
  comparisonResults: ReadonlyMap<string, FieldResult>,
): Map<string, FieldComparison> {
  const comparisons = new Map<string, FieldComparison>();
  for (const field of fields) {
    const primaryResult = primaryResults.get(field.id);
    const comparisonResult = comparisonResults.get(field.id);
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
      ? compareList(field, primaryResult, comparisonResult)
      : compareNumber(field, primaryResult, comparisonResult));
  }
  return comparisons;
}
