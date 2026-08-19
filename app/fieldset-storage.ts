import { openDB, type DBSchema } from "idb";
import type { FieldSet, ParsedWorkbook } from "./domain";

export interface SavedWorkbookRecord {
  id: string;
  workbook: ParsedWorkbook;
  updatedAt: number;
}

interface LocalDatabase extends DBSchema {
  fieldsets: {
    key: string;
    value: FieldSet;
    indexes: { "by-updated": number };
  };
  workbooks: {
    key: string;
    value: SavedWorkbookRecord;
    indexes: { "by-updated": number };
  };
}

const databasePromise = typeof window === "undefined"
  ? null
  : openDB<LocalDatabase>("excel-field-parser", 2, {
      upgrade(database, oldVersion) {
        if (oldVersion < 1) {
          const store = database.createObjectStore("fieldsets", { keyPath: "id" });
          store.createIndex("by-updated", "updatedAt");
        }
        if (oldVersion < 2) {
          const store = database.createObjectStore("workbooks", { keyPath: "id" });
          store.createIndex("by-updated", "updatedAt");
        }
      },
    });

export function collapseFieldSetVersions(fieldSets: FieldSet[]): { fieldSets: FieldSet[]; obsoleteIds: string[] } {
  const selectedByName = new Map<string, FieldSet>();
  for (const fieldSet of fieldSets) {
    const selected = selectedByName.get(fieldSet.name);
    if (!selected || fieldSet.version > selected.version || (fieldSet.version === selected.version && fieldSet.updatedAt > selected.updatedAt)) {
      selectedByName.set(fieldSet.name, fieldSet);
    }
  }
  const selectedIds = new Set([...selectedByName.values()].map((fieldSet) => fieldSet.id));
  return {
    fieldSets: [...selectedByName.values()]
      .map((fieldSet) => ({ ...fieldSet, version: 1 }))
      .sort((left, right) => right.updatedAt - left.updatedAt),
    obsoleteIds: fieldSets.filter((fieldSet) => !selectedIds.has(fieldSet.id)).map((fieldSet) => fieldSet.id),
  };
}

export async function loadFieldSets(): Promise<FieldSet[]> {
  const database = await databasePromise;
  if (!database) return [];
  const all = await database.getAllFromIndex("fieldsets", "by-updated");
  const collapsed = collapseFieldSetVersions(all);
  const transaction = database.transaction("fieldsets", "readwrite");
  const writes = [
    ...collapsed.obsoleteIds.map((id) => transaction.store.delete(id)),
    ...collapsed.fieldSets.map((fieldSet) => transaction.store.put(fieldSet)),
  ];
  await Promise.all([...writes, transaction.done]);
  return collapsed.fieldSets;
}

export async function persistFieldSet(fieldSet: FieldSet): Promise<void> {
  const database = await databasePromise;
  if (!database) return;
  await database.put("fieldsets", fieldSet);
}

export async function removeFieldSet(id: string): Promise<void> {
  const database = await databasePromise;
  if (!database) return;
  await database.delete("fieldsets", id);
}

export async function loadSavedWorkbooks(): Promise<SavedWorkbookRecord[]> {
  const database = await databasePromise;
  if (!database) return [];
  const all = await database.getAllFromIndex("workbooks", "by-updated");
  return all.reverse();
}

export async function persistWorkbook(workbook: ParsedWorkbook): Promise<SavedWorkbookRecord> {
  const database = await databasePromise;
  const record = { id: workbook.id, workbook, updatedAt: Date.now() };
  if (database) await database.put("workbooks", record);
  return record;
}

export async function removeSavedWorkbook(id: string): Promise<void> {
  const database = await databasePromise;
  if (!database) return;
  await database.delete("workbooks", id);
}
