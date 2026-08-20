import assert from "node:assert/strict";
import test from "node:test";
import type { FieldDefinition } from "../app/domain";
import { orderFieldsForDisplay } from "../app/field-order";

function field(id: string, starred = false): FieldDefinition {
  return { id, name: id, type: "number", formula: "1", starred };
}

test("puts starred fields first without changing their original relative order", () => {
  const fields = [field("a"), field("b", true), field("c"), field("d", true)];
  const ordered = orderFieldsForDisplay(fields);

  assert.deepEqual(ordered.map((item) => item.id), ["b", "d", "a", "c"]);
  assert.deepEqual(fields.map((item) => item.id), ["a", "b", "c", "d"]);
});
