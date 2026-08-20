import type { FieldDefinition } from "./domain";

export function orderFieldsForDisplay(fields: readonly FieldDefinition[]): FieldDefinition[] {
  const starred: FieldDefinition[] = [];
  const regular: FieldDefinition[] = [];
  for (const field of fields) (field.starred ? starred : regular).push(field);
  return [...starred, ...regular];
}
