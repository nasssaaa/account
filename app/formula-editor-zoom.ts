export const minimumFormulaEditorZoom = 70;
export const maximumFormulaEditorZoom = 200;
export const formulaEditorZoomStep = 10;
export const defaultFormulaEditorZoom = 100;

const baseFormulaEditorFontSize = 13;
const baseFormulaEditorLineHeight = 22;

interface FormulaEditorZoomKeyEvent {
  altKey: boolean;
  ctrlKey: boolean;
  metaKey: boolean;
  code: string;
  key: string;
}

export type FormulaEditorZoomAction = -1 | 0 | 1 | "reset";

export function normalizeFormulaEditorZoom(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value)) return defaultFormulaEditorZoom;
  const stepped = Math.round(value / formulaEditorZoomStep) * formulaEditorZoomStep;
  return Math.max(minimumFormulaEditorZoom, Math.min(maximumFormulaEditorZoom, stepped));
}

export function formulaEditorZoomShortcutAction(event: FormulaEditorZoomKeyEvent): FormulaEditorZoomAction {
  if ((!event.ctrlKey && !event.metaKey) || event.altKey) return 0;
  if (event.code === "Digit0" || event.code === "Numpad0" || event.key === "0") return "reset";
  if (event.code === "Equal" || event.code === "NumpadAdd" || event.key === "+") return 1;
  if (event.code === "Minus" || event.code === "NumpadSubtract" || event.key === "-") return -1;
  return 0;
}

export function nextFormulaEditorZoom(current: number, direction: -1 | 1): number {
  return normalizeFormulaEditorZoom(normalizeFormulaEditorZoom(current) + direction * formulaEditorZoomStep);
}

export function formulaEditorDimensions(percent: number): { fontSize: number; lineHeight: number } {
  const scale = normalizeFormulaEditorZoom(percent) / 100;
  return {
    fontSize: baseFormulaEditorFontSize * scale,
    lineHeight: baseFormulaEditorLineHeight * scale,
  };
}
