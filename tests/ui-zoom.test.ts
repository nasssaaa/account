import assert from "node:assert/strict";
import test from "node:test";
import { nextUiZoom, normalizeUiZoom, uiZoomCoordinate, uiZoomScale, uiZoomShortcutDirection } from "../app/ui-zoom";

function key(code: string, overrides: Partial<Parameters<typeof uiZoomShortcutDirection>[0]> = {}) {
  return { altKey: true, ctrlKey: false, metaKey: false, code, key: "", ...overrides };
}

test("Alt plus and minus shortcuts support the main keyboard and numpad", () => {
  assert.equal(uiZoomShortcutDirection(key("Equal")), 1);
  assert.equal(uiZoomShortcutDirection(key("NumpadAdd")), 1);
  assert.equal(uiZoomShortcutDirection(key("Minus")), -1);
  assert.equal(uiZoomShortcutDirection(key("NumpadSubtract")), -1);
});

test("interface zoom shortcuts do not intercept modified or unrelated keys", () => {
  assert.equal(uiZoomShortcutDirection(key("Equal", { altKey: false })), 0);
  assert.equal(uiZoomShortcutDirection(key("Equal", { ctrlKey: true })), 0);
  assert.equal(uiZoomShortcutDirection(key("Digit1")), 0);
});

test("interface zoom changes in ten percent steps and stays within bounds", () => {
  assert.equal(nextUiZoom(100, 1), 110);
  assert.equal(nextUiZoom(100, -1), 90);
  assert.equal(nextUiZoom(150, 1), 150);
  assert.equal(nextUiZoom(70, -1), 70);
  assert.equal(normalizeUiZoom(Number.NaN), 100);
  assert.equal(normalizeUiZoom(116), 120);
});

test("scaled interface coordinates preserve pointer alignment", () => {
  assert.equal(uiZoomScale(80), 0.8);
  assert.equal(uiZoomCoordinate(800, 80), 1000);
  assert.equal(uiZoomScale(125), 1.3);
  assert.equal(uiZoomCoordinate(650, 125), 500);
});
