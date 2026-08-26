import type { FieldDefinition, FieldResult } from "./domain";

export type BalanceCurveKind = "gold" | "money";

export interface BalanceCurvePoint {
  step: number;
  amount: number;
  cumulativeAmount: number;
  balance: number;
}

export interface BalanceCurveData {
  kind: BalanceCurveKind;
  startBalance: number;
  endBalance: number;
  declaredEndBalance: number | null;
  itemCount: number;
  points: BalanceCurvePoint[];
}

function resultByName(
  fields: readonly FieldDefinition[],
  results: ReadonlyMap<string, FieldResult>,
  name: string,
): FieldResult | undefined {
  const field = fields.find((item) => item.name === name);
  return field ? results.get(field.id) : undefined;
}

function numberResultValue(result: FieldResult | undefined): number | null {
  const value = result?.value;
  return value?.kind === "number" && value.value !== null && Number.isFinite(value.value) ? value.value : null;
}

export function buildBalanceCurve(
  fields: readonly FieldDefinition[],
  results: ReadonlyMap<string, FieldResult>,
  kind: BalanceCurveKind,
): BalanceCurveData {
  const startBalance = numberResultValue(resultByName(fields, results, `${kind}_start`)) ?? 0;
  const declaredEndBalance = numberResultValue(resultByName(fields, results, `${kind}_end`));
  const listValue = resultByName(fields, results, kind)?.value;
  const amounts = listValue?.kind === "list"
    ? listValue.values.filter((value): value is number => typeof value === "number" && Number.isFinite(value)).sort((left, right) => right - left)
    : [];
  const points: BalanceCurvePoint[] = [{ step: 0, amount: 0, cumulativeAmount: 0, balance: startBalance }];
  let cumulativeAmount = 0;
  amounts.forEach((amount, index) => {
    cumulativeAmount += amount;
    points.push({
      step: index + 1,
      amount,
      cumulativeAmount,
      balance: startBalance + cumulativeAmount,
    });
  });
  return {
    kind,
    startBalance,
    endBalance: points.at(-1)?.balance ?? startBalance,
    declaredEndBalance,
    itemCount: amounts.length,
    points,
  };
}

export function sampleBalanceCurve(points: readonly BalanceCurvePoint[], maximumPoints = 140): BalanceCurvePoint[] {
  if (points.length <= maximumPoints) return [...points];
  const sampled: BalanceCurvePoint[] = [];
  const lastIndex = points.length - 1;
  for (let index = 0; index < maximumPoints; index += 1) {
    sampled.push(points[Math.round(index * lastIndex / (maximumPoints - 1))]);
  }
  return sampled;
}
