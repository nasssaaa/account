import assert from "node:assert/strict";
import test from "node:test";
import {
  formulaEditorDimensions, formulaEditorZoomShortcutAction, nextFormulaEditorZoom, normalizeFormulaEditorZoom,
} from "../app/formula-editor-zoom";

function key(code: string, overrides: Partial<Parameters<typeof formulaEditorZoomShortcutAction>[0]> = {}) {
  return { altKey: false, ctrlKey: true, metaKey: false, code, key: "", ...overrides };
}

test("formula editor zoom uses Ctrl shortcuts independently from interface zoom", () => {
  assert.equal(formulaEditorZoomShortcutAction(key("Equal")), 1);
  assert.equal(formulaEditorZoomShortcutAction(key("NumpadAdd")), 1);
  assert.equal(formulaEditorZoomShortcutAction(key("Minus")), -1);
  assert.equal(formulaEditorZoomShortcutAction(key("NumpadSubtract")), -1);
  assert.equal(formulaEditorZoomShortcutAction(key("Digit0")), "reset");
  assert.equal(formulaEditorZoomShortcutAction(key("Equal", { ctrlKey: false })), 0);
  assert.equal(formulaEditorZoomShortcutAction(key("Equal", { altKey: true })), 0);
});

test("formula editor zoom stays within its own range and scales Monaco typography", () => {
  assert.equal(nextFormulaEditorZoom(100, 1), 110);
  assert.equal(nextFormulaEditorZoom(100, -1), 90);
  assert.equal(nextFormulaEditorZoom(200, 1), 200);
  assert.equal(nextFormulaEditorZoom(70, -1), 70);
  assert.equal(normalizeFormulaEditorZoom(undefined), 100);
  assert.deepEqual(formulaEditorDimensions(100), { fontSize: 13, lineHeight: 22 });
  assert.deepEqual(formulaEditorDimensions(200), { fontSize: 26, lineHeight: 44 });
});
