import assert from "node:assert/strict";
import test from "node:test";
import { moveCellPosition, normalizeSelection, selectionAddress, selectionIncludes, selectionSize, selectionToTsv, wasdNavigationDelta } from "../app/cell-selection";
import { sampleWorkbook } from "../app/sample-data";

test("normalizes a reverse drag into a rectangular selection", () => {
  const bounds = normalizeSelection({ anchor: { row: 4, column: 3 }, focus: { row: 1, column: 1 } });
  assert.deepEqual(bounds, { startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 });
  assert.equal(selectionAddress(bounds), "B2:D5");
  assert.equal(selectionSize(bounds), 12);
  assert.equal(selectionIncludes(bounds, 3, 2), true);
  assert.equal(selectionIncludes(bounds, 5, 2), false);
});

test("copies a selected rectangle as tab-separated rows", () => {
  const bounds = normalizeSelection({ anchor: { row: 0, column: 0 }, focus: { row: 1, column: 1 } });
  assert.equal(selectionToTsv(sampleWorkbook.sheets[0], bounds), "区域\t客户\r\n华东区\t云帆科技");
});

test("maps WASD to cell movement and clamps the result to the displayed grid", () => {
  assert.deepEqual(wasdNavigationDelta("w"), { row: -1, column: 0 });
  assert.deepEqual(wasdNavigationDelta("A"), { row: 0, column: -1 });
  assert.deepEqual(wasdNavigationDelta("s"), { row: 1, column: 0 });
  assert.deepEqual(wasdNavigationDelta("D"), { row: 0, column: 1 });
  assert.equal(wasdNavigationDelta("ArrowDown"), null);
  assert.deepEqual(moveCellPosition({ row: 2, column: 2 }, { row: -1, column: 0 }, 4, 4), { row: 1, column: 2 });
  assert.deepEqual(moveCellPosition({ row: 0, column: 0 }, { row: -1, column: -1 }, 4, 4), { row: 0, column: 0 });
  assert.deepEqual(moveCellPosition({ row: 3, column: 3 }, { row: 1, column: 1 }, 4, 4), { row: 3, column: 3 });
});
