import { openDB, type DBSchema } from "idb";
import type { FieldSet } from "./domain";

interface FieldSetDatabase extends DBSchema {
  fieldsets: {
    key: string;
    value: FieldSet;
    indexes: { "by-updated": number };
  };
}

const databasePromise = typeof window === "undefined"
  ? null
  : openDB<FieldSetDatabase>("excel-field-parser", 1, {
      upgrade(database) {
        const store = database.createObjectStore("fieldsets", { keyPath: "id" });
        store.createIndex("by-updated", "updatedAt");
      },
    });

export async function loadFieldSets(): Promise<FieldSet[]> {
  const database = await databasePromise;
  if (!database) return [];
  const all = await database.getAllFromIndex("fieldsets", "by-updated");
  return all.reverse();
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
