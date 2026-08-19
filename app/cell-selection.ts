import type { ParsedSheet } from "./domain";
import { indexToColumn } from "./formula-engine";

export interface CellPosition { row: number; column: number; }
export interface CellSelection { anchor: CellPosition; focus: CellPosition; }
export interface SelectionBounds {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
}

export function normalizeSelection(selection: CellSelection): SelectionBounds {
  return {
    startRow: Math.min(selection.anchor.row, selection.focus.row),
    endRow: Math.max(selection.anchor.row, selection.focus.row),
    startColumn: Math.min(selection.anchor.column, selection.focus.column),
    endColumn: Math.max(selection.anchor.column, selection.focus.column),
  };
}

export function selectionAddress(bounds: SelectionBounds): string {
  const start = `${indexToColumn(bounds.startColumn)}${bounds.startRow + 1}`;
  const end = `${indexToColumn(bounds.endColumn)}${bounds.endRow + 1}`;
  return start === end ? start : `${start}:${end}`;
}

export function selectionSize(bounds: SelectionBounds): number {
  return (bounds.endRow - bounds.startRow + 1) * (bounds.endColumn - bounds.startColumn + 1);
}

export function selectionIncludes(bounds: SelectionBounds, row: number, column: number): boolean {
  return row >= bounds.startRow && row <= bounds.endRow
    && column >= bounds.startColumn && column <= bounds.endColumn;
}

function clipboardCell(value: string): string {
  return /[\t\r\n"]/.test(value) ? `"${value.replaceAll('"', '""')}"` : value;
}

export function selectionToTsv(sheet: ParsedSheet, bounds: SelectionBounds): string {
  const rows: string[] = [];
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
    const values: string[] = [];
    for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
      values.push(clipboardCell(sheet.cells[row]?.[column]?.display ?? ""));
    }
    rows.push(values.join("\t"));
  }
  return rows.join("\r\n");
}
