import assert from "node:assert/strict";
import test from "node:test";
import { workbookNameFromJsonPrefix } from "../scripts/workbook-summary.mjs";

test("extracts an old saved workbook filename without parsing its cells", () => {
  const recordPrefix = JSON.stringify({
    id: "workbook-old",
    workbook: { id: "workbook-old", name: "恒达福&烨秦6.23.xlsx", sheets: [] },
  });
  assert.equal(workbookNameFromJsonPrefix(recordPrefix), "恒达福&烨秦6.23.xlsx");
});

test("decodes escaped filename characters from the saved JSON prefix", () => {
  const name = "报价\"备份\\2026.xlsx";
  const recordPrefix = JSON.stringify({ id: "workbook-old", workbook: { id: "workbook-old", name } });
  assert.equal(workbookNameFromJsonPrefix(recordPrefix), name);
});

test("ignores unrelated names outside the workbook object", () => {
  assert.equal(workbookNameFromJsonPrefix('{"name":"wrong","workbook":{"id":"only"}}'), null);
});
