import type { FieldDefinition, FieldSet, FieldType } from "./domain";

export interface IntrinsicFieldSpec {
  name: string;
  type: FieldType;
  remark: string;
  defaultFormula: string;
}

export const INTRINSIC_FIELD_SPECS: readonly IntrinsicFieldSpec[] = [
  { name: "gold_start", type: "number", remark: "金期初额", defaultFormula: "" },
  { name: "money_start", type: "number", remark: "款期初额", defaultFormula: "" },
  { name: "gold", type: "list", remark: "金发生额列表", defaultFormula: "" },
  { name: "money", type: "list", remark: "款发生额列表", defaultFormula: "" },
  { name: "gold_result", type: "number", remark: "金总发生额", defaultFormula: "sum(gold)" },
  { name: "money_result", type: "number", remark: "款总发生额", defaultFormula: "sum(money)" },
  { name: "gold_end", type: "number", remark: "金期末额", defaultFormula: "gold_start + gold_result" },
  { name: "money_end", type: "number", remark: "款期末额", defaultFormula: "money_start + money_result" },
];

const intrinsicFieldNames = new Set(INTRINSIC_FIELD_SPECS.map((field) => field.name));

function intrinsicFieldId(fieldSetId: string, fieldName: string): string {
  return `intrinsic-${fieldSetId}-${fieldName}`;
}

export function isIntrinsicField(field: Pick<FieldDefinition, "name" | "intrinsic">): boolean {
  return field.intrinsic === true || intrinsicFieldNames.has(field.name);
}

export function createIntrinsicFields(fieldSetId: string): FieldDefinition[] {
  return INTRINSIC_FIELD_SPECS.map((field) => ({
    id: intrinsicFieldId(fieldSetId, field.name),
    name: field.name,
    type: field.type,
    formula: field.defaultFormula,
    remark: field.remark,
    intrinsic: true,
  }));
}

export function ensureIntrinsicFields(fieldSet: FieldSet): FieldSet {
  let changed = false;
  const fields = fieldSet.fields.map((field) => {
    const spec = INTRINSIC_FIELD_SPECS.find((item) => item.name === field.name);
    if (!spec) return field;
    const remark = field.remark === undefined ? spec.remark : field.remark;
    if (field.type === spec.type && field.intrinsic === true && field.remark === remark) return field;
    changed = true;
    return { ...field, type: spec.type, remark, intrinsic: true };
  });
  const existingNames = new Set(fields.map((field) => field.name));
  for (const spec of INTRINSIC_FIELD_SPECS) {
    if (existingNames.has(spec.name)) continue;
    fields.push({
      id: intrinsicFieldId(fieldSet.id, spec.name),
      name: spec.name,
      type: spec.type,
      formula: spec.defaultFormula,
      remark: spec.remark,
      intrinsic: true,
    });
    changed = true;
  }
  return changed ? { ...fieldSet, fields } : fieldSet;
}
