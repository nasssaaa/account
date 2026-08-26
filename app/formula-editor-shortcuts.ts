export interface FormulaPageToggleKey {
  key: string;
  code: string;
  ctrlKey: boolean;
  metaKey: boolean;
  altKey: boolean;
  shiftKey: boolean;
  isComposing: boolean;
  repeat: boolean;
}

export function isFormulaPageToggleShortcut(event: FormulaPageToggleKey): boolean {
  if (event.isComposing || event.repeat || event.ctrlKey || event.metaKey || event.altKey) return false;
  return event.key === "·" || (event.code === "Backquote" && !event.shiftKey);
}
