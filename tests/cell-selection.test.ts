import assert from "node:assert/strict";
import test from "node:test";
import { normalizeSelection, selectionAddress, selectionIncludes, selectionSize, selectionToTsv } from "../app/cell-selection";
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
