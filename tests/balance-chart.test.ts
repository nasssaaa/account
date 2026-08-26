import assert from "node:assert/strict";
import test from "node:test";
import { buildBalanceCurve, sampleBalanceCurve } from "../app/balance-chart";
import type { FieldDefinition, FieldResult } from "../app/domain";

const fields: FieldDefinition[] = [
  { id: "gold-start", name: "gold_start", type: "number", formula: "" },
  { id: "gold-list", name: "gold", type: "list", formula: "" },
  { id: "gold-end", name: "gold_end", type: "number", formula: "" },
];

const results = new Map<string, FieldResult>([
  ["gold-start", { fieldId: "gold-start", value: { kind: "number", value: 100 } }],
  ["gold-list", { fieldId: "gold-list", value: { kind: "list", addresses: ["A1", "A2", "A3", "A4"], values: [5, -2, 10, "忽略"] } }],
  ["gold-end", { fieldId: "gold-end", value: { kind: "number", value: 113 } }],
]);

test("balance curve sorts List numbers descending and accumulates the running balance", () => {
  const curve = buildBalanceCurve(fields, results, "gold");
  assert.equal(curve.startBalance, 100);
  assert.equal(curve.declaredEndBalance, 113);
  assert.equal(curve.endBalance, 113);
  assert.equal(curve.itemCount, 3);
  assert.deepEqual(curve.points.map((point) => point.amount), [0, 10, 5, -2]);
  assert.deepEqual(curve.points.map((point) => point.cumulativeAmount), [0, 10, 15, 13]);
  assert.deepEqual(curve.points.map((point) => point.balance), [100, 110, 115, 113]);
});

test("balance curve sampling preserves the first and last points", () => {
  const points = Array.from({ length: 500 }, (_, step) => ({ step, amount: 1, cumulativeAmount: step, balance: 100 + step }));
  const sampled = sampleBalanceCurve(points, 80);
  assert.equal(sampled.length, 80);
  assert.equal(sampled[0], points[0]);
  assert.equal(sampled.at(-1), points.at(-1));
});
