export type FormulaValueSyncAction = "none" | "ignore-stale-external" | "acknowledge-local" | "apply-external";

export function formulaValueSyncAction(
  editorValue: string,
  externalValue: string,
  pendingLocalValue: string | null,
): FormulaValueSyncAction {
  if (pendingLocalValue !== null) {
    if (externalValue !== pendingLocalValue) return "ignore-stale-external";
    return editorValue === externalValue ? "acknowledge-local" : "apply-external";
  }
  return editorValue === externalValue ? "none" : "apply-external";
}
