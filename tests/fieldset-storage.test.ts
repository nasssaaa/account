import assert from "node:assert/strict";
import test from "node:test";
import type { FieldSet, ParsedWorkbook } from "../app/domain";
import { collapseFieldSetVersions, toSavedWorkbookSummary } from "../app/fieldset-storage";
import { ensureIntrinsicFields, INTRINSIC_FIELD_SPECS, intrinsicFieldsForComparison } from "../app/intrinsic-fields";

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

test("converts legacy full workbook records to lightweight summaries", () => {
  const workbook: ParsedWorkbook = {
    id: "workbook-old",
    name: "旧格式.xlsx",
    sheets: [
      { id: "sheet-1", name: "一月", rowCount: 0, colCount: 0, cells: [] },
      { id: "sheet-2", name: "二月", rowCount: 0, colCount: 0, cells: [] },
    ],
  };

  assert.deepEqual(toSavedWorkbookSummary({ id: workbook.id, workbook, updatedAt: 42 }), {
    id: "workbook-old",
    name: "旧格式.xlsx",
    sheetCount: 2,
    updatedAt: 42,
  });
});

test("adds all intrinsic accounting fields to a field set with their fixed types and remarks", () => {
  const normalized = ensureIntrinsicFields(fieldSet("finance", "财务", 1, 10));

  assert.deepEqual(
    normalized.fields.map(({ name, type, remark, intrinsic }) => ({ name, type, remark, intrinsic })),
    INTRINSIC_FIELD_SPECS.map(({ name, type, remark }) => ({ name, type, remark, intrinsic: true })),
  );
  assert.equal(normalized.fields.find((field) => field.name === "gold_result")?.formula, "sum(gold)");
  assert.equal(normalized.fields.find((field) => field.name === "gold_end")?.formula, "gold_start+gold_result");
  assert.equal(normalized.fields.find((field) => field.name === "money_end")?.formula, "money_start+money_result");
});

test("user comparison selects only the eight intrinsic accounting fields", () => {
  const normalized = ensureIntrinsicFields({
    ...fieldSet("finance", "财务", 1, 10),
    fields: [
      { id: "custom-list", name: "gold_1", type: "list", formula: "A1:A3" },
      { id: "custom-number", name: "check_total", type: "number", formula: "1" },
    ],
  });

  const comparisonFields = intrinsicFieldsForComparison(normalized.fields);
  assert.equal(comparisonFields.length, 8);
  assert.deepEqual(comparisonFields.map((field) => field.name), INTRINSIC_FIELD_SPECS.map((field) => field.name));
});

test("preserves existing intrinsic formulas while restoring the fixed type and remark", () => {
  const source: FieldSet = {
    ...fieldSet("finance", "财务", 1, 10),
    fields: [{
      id: "existing-gold",
      name: "gold",
      type: "number",
      formula: "filter(F, value is number)",
      remark: "自定义备注",
    }],
  };
  const normalized = ensureIntrinsicFields(source);
  const gold = normalized.fields.find((field) => field.name === "gold");

  assert.equal(gold?.id, "existing-gold");
  assert.equal(gold?.type, "list");
  assert.equal(gold?.formula, "filter(F, value is number)");
  assert.equal(gold?.remark, "金发生额列表");
  assert.equal(gold?.intrinsic, true);
});

test("normalizes intrinsic ending formulas and removes result suffixes from List references", () => {
  const source: FieldSet = {
    ...fieldSet("finance", "财务", 1, 10),
    fields: [
      { id: "gold", name: "gold", type: "list", formula: 'gold_1_result-gold_2_result+custom_result+filter(A, row => row.B == "keep_result")' },
      { id: "money", name: "money", type: "list", formula: "-money_1_result+money_extra_result" },
      { id: "gold-end", name: "gold_end", type: "number", formula: "gold_start+gold" },
      { id: "money-end", name: "money_end", type: "number", formula: "money_start+money" },
    ],
  };

  const normalized = ensureIntrinsicFields(source);
  assert.equal(normalized.fields.find((field) => field.name === "gold")?.formula, 'gold_1-gold_2+custom+filter(A, row => row.B == "keep_result")');
  assert.equal(normalized.fields.find((field) => field.name === "money")?.formula, "-money_1+money_extra");
  assert.equal(normalized.fields.find((field) => field.name === "gold_end")?.formula, "gold_start+gold_result");
  assert.equal(normalized.fields.find((field) => field.name === "money_end")?.formula, "money_start+money_result");
});
