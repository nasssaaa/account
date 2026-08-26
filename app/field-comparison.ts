import type { CellPrimitive, FieldDefinition, FieldResult } from "./domain";

export type FieldComparisonStatus = "equal" | "different" | "error";

export interface FieldComparisonOptions {
  listDecimalPlaces?: number;
  listTolerance?: number;
  numberDecimalPlaces?: number;
  comparisonFields?: readonly FieldDefinition[];
}

export interface ListDifferenceItem {
  address: string;
  value: CellPrimitive;
}

export interface ListMatchItem {
  primary: ListDifferenceItem;
  comparison: ListDifferenceItem;
  method: "exact" | "rounded" | "tolerance";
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
const defaultListComparisonTolerance = 1;

function comparableFieldKey(field: Pick<FieldDefinition, "name" | "type">): string {
  return `${field.type}:${field.name.trim().normalize("NFKC").toLocaleLowerCase("zh-CN")}`;
}

function normalizedDecimalPlaces(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value)) return defaultListComparisonDecimalPlaces;
  return Math.max(0, Math.min(8, Math.trunc(value)));
}

function normalizedTolerance(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value)) return defaultListComparisonTolerance;
  return Math.max(0, value);
}

function roundedListNumber(value: number, decimalPlaces: number): number {
  const factor = 10 ** decimalPlaces;
  const scaled = Math.abs(value) * factor;
  const rounded = Math.sign(value) * Math.round(scaled + Number.EPSILON * Math.max(1, scaled)) / factor;
  return Object.is(rounded, -0) ? 0 : rounded;
}

function roundedListNumberToken(value: number, decimalPlaces: number): string {
  if (Number.isNaN(value)) return "number:NaN";
  if (!Number.isFinite(value)) return `number:${value}`;
  return `number:${roundedListNumber(value, decimalPlaces).toFixed(decimalPlaces)}`;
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

function compareList(
  field: FieldDefinition,
  primaryResult: FieldResult,
  comparisonResult: FieldResult,
  decimalPlaces: number,
  tolerance: number,
): FieldComparison {
  const primary = primaryResult.value;
  const comparison = comparisonResult.value;
  if (primary?.kind !== "list" || comparison?.kind !== "list") {
    return errorComparison(field, primaryResult, comparisonResult, "字段没有返回可比较的 List");
  }

  const comparisonBuckets = new Map<string, number[]>();
  comparison.values.forEach((value, index) => {
    if (typeof value === "number" && Number.isFinite(value)) return;
    const key = primitiveToken(value, decimalPlaces);
    const bucket = comparisonBuckets.get(key);
    if (bucket) bucket.push(index);
    else comparisonBuckets.set(key, [index]);
  });
  const matchedComparisonByPrimary = new Map<number, { comparisonIndex: number; method: ListMatchItem["method"] }>();
  const matchedComparisonIndexes = new Set<number>();
  const match = (primaryIndex: number, comparisonIndex: number, method: ListMatchItem["method"]) => {
    matchedComparisonByPrimary.set(primaryIndex, { comparisonIndex, method });
    matchedComparisonIndexes.add(comparisonIndex);
  };

  // Phase 1: match values that are already exactly equal before any rounding.
  primary.values.forEach((value, index) => {
    if (typeof value === "number" && Number.isFinite(value)) return;
    const matchedIndex = comparisonBuckets.get(primitiveToken(value, decimalPlaces))?.pop();
    if (matchedIndex === undefined) return;
    match(index, matchedIndex, "exact");
  });

  const exactNumberBuckets = new Map<number, number[]>();
  comparison.values.forEach((value, index) => {
    if (typeof value !== "number" || !Number.isFinite(value)) return;
    const bucket = exactNumberBuckets.get(value);
    if (bucket) bucket.push(index);
    else exactNumberBuckets.set(value, [index]);
  });
  primary.values.forEach((value, index) => {
    if (typeof value !== "number" || !Number.isFinite(value)) return;
    const matchedIndex = exactNumberBuckets.get(value)?.pop();
    if (matchedIndex === undefined) return;
    match(index, matchedIndex, "exact");
  });

  // Phase 2: match remaining numeric values after applying the selected rounding precision.
  const roundedNumberBuckets = new Map<string, number[]>();
  comparison.values.forEach((value, index) => {
    if (matchedComparisonIndexes.has(index) || typeof value !== "number" || !Number.isFinite(value)) return;
    const key = roundedListNumberToken(value, decimalPlaces);
    const bucket = roundedNumberBuckets.get(key);
    if (bucket) bucket.push(index);
    else roundedNumberBuckets.set(key, [index]);
  });
  primary.values.forEach((value, index) => {
    if (matchedComparisonByPrimary.has(index) || typeof value !== "number" || !Number.isFinite(value)) return;
    const matchedIndex = roundedNumberBuckets.get(roundedListNumberToken(value, decimalPlaces))?.pop();
    if (matchedIndex === undefined) return;
    match(index, matchedIndex, "rounded");
  });

  // Phase 3: use tolerance only for numeric values still unmatched after the first two phases.
  const primaryNumbers = primary.values.flatMap((value, index) => (
    !matchedComparisonByPrimary.has(index) && typeof value === "number" && Number.isFinite(value)
      ? [{ index, rounded: roundedListNumber(value, decimalPlaces) }]
      : []
  )).sort((left, right) => left.rounded - right.rounded || left.index - right.index);
  const comparisonNumbers = comparison.values.flatMap((value, index) => (
    !matchedComparisonIndexes.has(index) && typeof value === "number" && Number.isFinite(value)
      ? [{ index, rounded: roundedListNumber(value, decimalPlaces) }]
      : []
  )).sort((left, right) => left.rounded - right.rounded || left.index - right.index);
  let primaryNumberIndex = 0;
  let comparisonNumberIndex = 0;
  while (primaryNumberIndex < primaryNumbers.length && comparisonNumberIndex < comparisonNumbers.length) {
    const primaryNumber = primaryNumbers[primaryNumberIndex];
    const comparisonNumber = comparisonNumbers[comparisonNumberIndex];
    const difference = primaryNumber.rounded - comparisonNumber.rounded;
    const floatingPointSlack = Number.EPSILON * 16 * Math.max(
      1,
      Math.abs(primaryNumber.rounded),
      Math.abs(comparisonNumber.rounded),
      tolerance,
    );
    if (Math.abs(difference) <= tolerance + floatingPointSlack) {
      match(primaryNumber.index, comparisonNumber.index, "tolerance");
      primaryNumberIndex += 1;
      comparisonNumberIndex += 1;
    } else if (difference < 0) {
      primaryNumberIndex += 1;
    } else {
      comparisonNumberIndex += 1;
    }
  }

  const listMatches: ListMatchItem[] = [];
  const primaryMatched: ListDifferenceItem[] = [];
  const primaryOnly: ListDifferenceItem[] = [];

  primary.values.forEach((value, index) => {
    const matched = matchedComparisonByPrimary.get(index);
    if (matched === undefined) {
      primaryOnly.push({ address: primary.addresses[index] ?? "", value });
    } else {
      const { comparisonIndex: matchedIndex, method } = matched;
      matchedComparisonIndexes.add(matchedIndex);
      const primaryItem = { address: primary.addresses[index] ?? "", value };
      const comparisonItem = {
        address: comparison.addresses[matchedIndex] ?? "",
        value: comparison.values[matchedIndex],
      };
      listMatches.push({ primary: primaryItem, comparison: comparisonItem, method });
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

function compareNumber(
  field: FieldDefinition,
  primaryResult: FieldResult,
  comparisonResult: FieldResult,
  decimalPlaces?: number,
): FieldComparison {
  const primary = primaryResult.value;
  const comparison = comparisonResult.value;
  if (primary?.kind !== "number" || comparison?.kind !== "number") {
    return errorComparison(field, primaryResult, comparisonResult, "字段没有返回可比较的 Number");
  }
  const primaryComparable = primary.value === null || decimalPlaces === undefined
    ? primary.value
    : roundedListNumber(primary.value, decimalPlaces);
  const comparisonComparable = comparison.value === null || decimalPlaces === undefined
    ? comparison.value
    : roundedListNumber(comparison.value, decimalPlaces);
  const equal = numbersEqual(primaryComparable, comparisonComparable);
  const rawDelta = primaryComparable === null || comparisonComparable === null
    ? null
    : primaryComparable - comparisonComparable;
  const numberDelta = rawDelta === null || decimalPlaces === undefined
    ? rawDelta
    : roundedListNumber(rawDelta, decimalPlaces);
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
    numberDelta,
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
  const listTolerance = normalizedTolerance(options.listTolerance);
  const numberDecimalPlaces = options.numberDecimalPlaces === undefined
    ? undefined
    : normalizedDecimalPlaces(options.numberDecimalPlaces);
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
      ? compareList(field, primaryResult, comparisonResult, listDecimalPlaces, listTolerance)
      : compareNumber(field, primaryResult, comparisonResult, numberDecimalPlaces));
  }
  return comparisons;
}
