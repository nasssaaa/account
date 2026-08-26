import type { FieldSet, ParsedWorkbook } from "./domain";
import { createIntrinsicFields } from "./intrinsic-fields";

const rawRows: Array<Array<string | number>> = [
  ["区域", "客户", "收入", "成本", "日期"],
  ["华东区", "云帆科技", 128400, 94200, "2026-08-03"],
  ["华南区", "远景制造", 96800, 72500, "2026-08-05"],
  ["华北区", "星河零售", 153600, 110900, "2026-08-07"],
  ["西南区", "森屿设计", 87200, 63100, "2026-08-09"],
  ["华东区", "澄明数据", 172300, 129800, "2026-08-12"],
  ["华南区", "微光医疗", 118900, 86400, "2026-08-14"],
  ["华北区", "观澜能源", 201500, 158700, "2026-08-16"],
];

export const sampleWorkbook: ParsedWorkbook = {
  id: "sample-workbook",
  name: "销售月报（示例）.xlsx",
  sheets: [
    {
      id: "sample-sales",
      name: "销售明细",
      rowCount: rawRows.length,
      colCount: 5,
      cells: rawRows.map((row) =>
        row.map((value) => ({
          value,
          display: typeof value === "number" ? value.toLocaleString("zh-CN") : String(value),
        })),
      ),
    },
    {
      id: "sample-summary",
      name: "区域汇总",
      rowCount: 5,
      colCount: 3,
      cells: [
        ["区域", "收入合计", "成本合计"],
        ["华东区", 300700, 224000],
        ["华南区", 215700, 158900],
        ["华北区", 355100, 269600],
        ["西南区", 87200, 63100],
      ].map((row) => row.map((value) => ({ value, display: typeof value === "number" ? value.toLocaleString("zh-CN") : String(value) }))),
    },
  ],
};

export const starterFieldSet: FieldSet = {
  id: "starter-sales-fields",
  name: "销售汇总",
  version: 1,
  createdAt: 1787112000000,
  updatedAt: 1787112000000,
  fields: [
    ...createIntrinsicFields("starter-sales-fields"),
    {
      id: "field-income",
      name: "income",
      type: "list",
      formula: "start(C, value is number):end(C, value is number)",
    },
    {
      id: "field-cost",
      name: "cost",
      type: "list",
      formula: "start(D, value is number):end(D, value is number)",
    },
    {
      id: "field-profit",
      name: "profit",
      type: "number",
      formula: "sum(income) - sum(cost)",
    },
  ],
};
