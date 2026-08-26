export const minimumUiZoom = 70;
export const maximumUiZoom = 150;
export const uiZoomStep = 10;
export const defaultUiZoom = 100;

interface UiZoomKeyEvent {
  altKey: boolean;
  ctrlKey: boolean;
  metaKey: boolean;
  code: string;
  key: string;
}

export function normalizeUiZoom(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value)) return defaultUiZoom;
  const stepped = Math.round(value / uiZoomStep) * uiZoomStep;
  return Math.max(minimumUiZoom, Math.min(maximumUiZoom, stepped));
}

export function uiZoomShortcutDirection(event: UiZoomKeyEvent): -1 | 0 | 1 {
  if (!event.altKey || event.ctrlKey || event.metaKey) return 0;
  if (event.code === "Equal" || event.code === "NumpadAdd" || event.key === "+") return 1;
  if (event.code === "Minus" || event.code === "NumpadSubtract" || event.key === "-") return -1;
  return 0;
}

export function nextUiZoom(current: number, direction: -1 | 1): number {
  return normalizeUiZoom(normalizeUiZoom(current) + direction * uiZoomStep);
}

export function uiZoomScale(percent: number): number {
  return normalizeUiZoom(percent) / 100;
}

export function uiZoomCoordinate(clientCoordinate: number, percent: number): number {
  return clientCoordinate / uiZoomScale(percent);
}
