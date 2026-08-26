export type CellPrimitive = string | number | boolean | Date | null;

export interface CellData {
  value: CellPrimitive;
  display: string;
  formula?: string;
  error?: string;
}

export interface ParsedSheet {
  id: string;
  name: string;
  rowCount: number;
  colCount: number;
  cells: CellData[][];
}

export interface ParsedWorkbook {
  id: string;
  name: string;
  sheets: ParsedSheet[];
}

export type FieldType = "list" | "number";

export interface FieldDefinition {
  id: string;
  name: string;
  type: FieldType;
  formula: string;
  remark?: string;
  intrinsic?: boolean;
  starred?: boolean;
}

export interface FieldSet {
  id: string;
  name: string;
  version: number;
  fields: FieldDefinition[];
  createdAt: number;
  updatedAt: number;
}

export interface ListValue {
  kind: "list";
  addresses: string[];
  values: CellPrimitive[];
}

export interface NumberValue {
  kind: "number";
  value: number | null;
}

export type EvaluatedValue = ListValue | NumberValue;

export interface FieldResult {
  fieldId: string;
  value?: EvaluatedValue;
  error?: string;
}
