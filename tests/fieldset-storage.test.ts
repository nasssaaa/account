import assert from "node:assert/strict";
import test from "node:test";
import type { FieldSet } from "../app/domain";
import { collapseFieldSetVersions } from "../app/fieldset-storage";

function fieldSet(id: string, name: string, version: number, updatedAt: number): FieldSet {
  return { id, name, version, fields: [], createdAt: 1, updatedAt };
}

test("collapses saved field-set versions to one current record per name", () => {
  const collapsed = collapseFieldSetVersions([
    fieldSet("sales-v1", "销售", 1, 10),
    fieldSet("sales-v3", "销售", 3, 30),
    fieldSet("sales-v2", "销售", 2, 40),
    fieldSet("cost", "成本", 1, 20),
  ]);

  assert.deepEqual(collapsed.fieldSets.map((item) => item.id), ["sales-v3", "cost"]);
  assert.deepEqual(collapsed.fieldSets.map((item) => item.version), [1, 1]);
  assert.deepEqual(new Set(collapsed.obsoleteIds), new Set(["sales-v1", "sales-v2"]));
});
