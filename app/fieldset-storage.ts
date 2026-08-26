import { openDB, type DBSchema, type IDBPDatabase } from "idb";
import type { FieldSet, ParsedWorkbook } from "./domain";
import { ensureIntrinsicFields } from "./intrinsic-fields";

export interface SavedWorkbookRecord {
  id: string;
  workbook: ParsedWorkbook;
  updatedAt: number;
}

export interface SavedWorkbookSummary {
  id: string;
  name: string;
  sheetCount: number | null;
  updatedAt: number;
}

const legacyWorkbookCache = new Map<string, SavedWorkbookRecord>();

function isSavedWorkbookRecord(value: SavedWorkbookSummary | SavedWorkbookRecord): value is SavedWorkbookRecord {
  return "workbook" in value;
}

export function toSavedWorkbookSummary(value: SavedWorkbookSummary | SavedWorkbookRecord): SavedWorkbookSummary {
  if (!isSavedWorkbookRecord(value)) return value;
  return {
    id: value.id,
    name: value.workbook.name,
    sheetCount: value.workbook.sheets.length,
    updatedAt: value.updatedAt,
  };
}

export interface WorkbookFieldSetBinding {
  workbookId: string;
  fieldSetId: string;
  sheetId: string;
  updatedAt: number;
}

interface LegacyLocalDatabase extends DBSchema {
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
  workbookBindings: {
    key: string;
    value: WorkbookFieldSetBinding;
    indexes: { "by-fieldset": string };
  };
}

const localApiBase = "http://127.0.0.1:3210/api";
const requiredFileServiceApiVersion = 4;
const legacyMigrationMarker = "excel-parser-file-migration-complete-v1";
let legacyDatabasePromise: Promise<IDBPDatabase<LegacyLocalDatabase>> | null = null;

function getLegacyDatabase(): Promise<IDBPDatabase<LegacyLocalDatabase>> | null {
  if (typeof window === "undefined") return null;
  legacyDatabasePromise ??= openDB<LegacyLocalDatabase>("excel-field-parser", 3, {
    upgrade(database, oldVersion) {
      if (oldVersion < 1) {
        const store = database.createObjectStore("fieldsets", { keyPath: "id" });
        store.createIndex("by-updated", "updatedAt");
      }
      if (oldVersion < 2) {
        const store = database.createObjectStore("workbooks", { keyPath: "id" });
        store.createIndex("by-updated", "updatedAt");
      }
      if (oldVersion < 3) {
        const store = database.createObjectStore("workbookBindings", { keyPath: "workbookId" });
        store.createIndex("by-fieldset", "fieldSetId");
      }
    },
  });
  return legacyDatabasePromise;
}

function jsonReplacer(this: Record<string, unknown>, key: string, value: unknown): unknown {
  const original = key ? this[key] : value;
  return original instanceof Date ? { $excelParserDate: original.toISOString() } : value;
}

function jsonReviver(_key: string, value: unknown): unknown {
  if (
    value && typeof value === "object"
    && "$excelParserDate" in value
    && typeof (value as { $excelParserDate?: unknown }).$excelParserDate === "string"
  ) {
    return new Date((value as { $excelParserDate: string }).$excelParserDate);
  }
  return value;
}

async function apiRequest<T>(path: string, init?: RequestInit): Promise<T> {
  let response: Response;
  try {
    const apiBase = typeof window === "undefined"
      ? localApiBase
      : `http://${window.location.hostname || "127.0.0.1"}:3210/api`;
    response = await fetch(`${apiBase}${path}`, init);
  } catch {
    throw new Error("本地文件服务未启动，请关闭启动窗口后重新运行“启动本地服务.cmd”");
  }
  const text = await response.text();
  const parsed = text ? JSON.parse(text, jsonReviver) as T | { error?: string } : undefined;
  if (!response.ok) {
    const message = parsed && typeof parsed === "object" && "error" in parsed ? parsed.error : undefined;
    throw new Error(typeof message === "string" ? message : `本地文件保存失败（HTTP ${response.status}）`);
  }
  return parsed as T;
}

function jsonBody(value: unknown): Pick<RequestInit, "body" | "headers"> {
  return {
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(value, jsonReplacer),
  };
}

let migrationPromise: Promise<void> | null = null;

async function migrateLegacyBrowserData(): Promise<void> {
  try {
    if (window.localStorage.getItem(legacyMigrationMarker) === "1") return;
  } catch {
    // Continue with the migration when browser storage is unavailable.
  }
  const databasePromise = getLegacyDatabase();
  const database = databasePromise ? await databasePromise : null;
  if (!database) return;
  const [fieldSets, workbooks, bindings] = await Promise.all([
    database.getAll("fieldsets"),
    database.getAll("workbooks"),
    database.getAll("workbookBindings"),
  ]);
  let preferences: unknown = null;
  try {
    const saved = window.localStorage.getItem("excel-parser-view-preferences");
    if (saved) preferences = JSON.parse(saved) as unknown;
  } catch {
    // Damaged legacy preferences are ignored during migration.
  }
  await apiRequest("/migrate", {
    method: "POST",
    ...jsonBody({ fieldSets, workbooks, bindings, preferences }),
  });
  const transaction = database.transaction(["fieldsets", "workbooks", "workbookBindings"], "readwrite");
  await Promise.all([
    transaction.objectStore("fieldsets").clear(),
    transaction.objectStore("workbooks").clear(),
    transaction.objectStore("workbookBindings").clear(),
    transaction.done,
  ]);
  database.close();
  try {
    window.localStorage.removeItem("excel-parser-view-preferences");
    window.localStorage.setItem(legacyMigrationMarker, "1");
  } catch { /* Legacy preferences and the completion marker are optional. */ }
}

async function ensureFileStorageReady(): Promise<void> {
  migrationPromise ??= (async () => {
    const health = await apiRequest<{ apiVersion?: number }>("/health");
    if ((health.apiVersion ?? 0) < requiredFileServiceApiVersion) {
      throw new Error("本地文件服务版本过旧。为避免一次读取全部工作簿，已停止加载；请关闭旧服务窗口后重新运行“启动本地服务.cmd”");
    }
    await migrateLegacyBrowserData();
  })();
  return migrationPromise;
}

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
  await ensureFileStorageReady();
  const all = await apiRequest<FieldSet[]>("/fieldsets");
  const collapsed = collapseFieldSetVersions(all);
  for (const id of collapsed.obsoleteIds) {
    await apiRequest(`/fieldsets/${encodeURIComponent(id)}`, { method: "DELETE" });
  }
  const normalizedFieldSets = collapsed.fieldSets.map(ensureIntrinsicFields);
  for (const fieldSet of normalizedFieldSets) {
    await apiRequest(`/fieldsets/${encodeURIComponent(fieldSet.id)}`, { method: "PUT", ...jsonBody(fieldSet) });
  }
  return normalizedFieldSets;
}

export async function loadPublicFieldSets(): Promise<FieldSet[]> {
  const fieldSets = await apiRequest<FieldSet[]>("/public/fieldsets");
  return collapseFieldSetVersions(fieldSets).fieldSets.map(ensureIntrinsicFields);
}

export async function persistFieldSet(fieldSet: FieldSet): Promise<void> {
  await ensureFileStorageReady();
  const normalized = ensureIntrinsicFields(fieldSet);
  await apiRequest(`/fieldsets/${encodeURIComponent(normalized.id)}`, { method: "PUT", ...jsonBody(normalized) });
}

export async function removeFieldSet(id: string): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest(`/fieldsets/${encodeURIComponent(id)}`, { method: "DELETE" });
}

export async function loadSavedWorkbooks(): Promise<SavedWorkbookSummary[]> {
  await ensureFileStorageReady();
  const saved = await apiRequest<Array<SavedWorkbookSummary | SavedWorkbookRecord>>("/workbooks");
  legacyWorkbookCache.clear();
  return saved.map((value) => {
    if (isSavedWorkbookRecord(value)) legacyWorkbookCache.set(value.id, value);
    return toSavedWorkbookSummary(value);
  });
}

export async function loadSavedWorkbook(id: string): Promise<SavedWorkbookRecord> {
  await ensureFileStorageReady();
  const legacy = legacyWorkbookCache.get(id);
  if (legacy) return legacy;
  return apiRequest<SavedWorkbookRecord>(`/workbooks/${encodeURIComponent(id)}`);
}

export async function persistWorkbook(workbook: ParsedWorkbook, sourceFile?: File): Promise<SavedWorkbookSummary> {
  await ensureFileStorageReady();
  if (sourceFile) {
    await apiRequest(`/workbooks/${encodeURIComponent(workbook.id)}/original?name=${encodeURIComponent(sourceFile.name)}`, {
      method: "PUT",
      headers: { "Content-Type": "application/octet-stream" },
      body: sourceFile,
    });
  }
  const record = { id: workbook.id, workbook, updatedAt: Date.now() };
  const saved = await apiRequest<SavedWorkbookSummary | SavedWorkbookRecord>(`/workbooks/${encodeURIComponent(workbook.id)}`, {
    method: "PUT",
    ...jsonBody(record),
  });
  if (isSavedWorkbookRecord(saved)) legacyWorkbookCache.set(saved.id, saved);
  return toSavedWorkbookSummary(saved);
}

export async function removeSavedWorkbook(id: string): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest(`/workbooks/${encodeURIComponent(id)}`, { method: "DELETE" });
  legacyWorkbookCache.delete(id);
}

export async function loadWorkbookFieldSetBindings(): Promise<WorkbookFieldSetBinding[]> {
  await ensureFileStorageReady();
  return apiRequest<WorkbookFieldSetBinding[]>("/bindings");
}

export async function persistWorkbookFieldSetBinding(binding: WorkbookFieldSetBinding): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest(`/bindings/${encodeURIComponent(binding.workbookId)}`, { method: "PUT", ...jsonBody(binding) });
}

export async function removeWorkbookFieldSetBinding(workbookId: string): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest(`/bindings/${encodeURIComponent(workbookId)}`, { method: "DELETE" });
}

export async function removeBindingsForFieldSet(fieldSetId: string): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest(`/bindings/by-fieldset/${encodeURIComponent(fieldSetId)}`, { method: "DELETE" });
}

export async function loadViewPreferences<Preferences>(): Promise<Partial<Preferences> | null> {
  await ensureFileStorageReady();
  return apiRequest<Partial<Preferences> | null>("/preferences");
}

export async function persistViewPreferences(preferences: unknown): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest("/preferences", { method: "PUT", ...jsonBody(preferences) });
}

export async function openLocalDataFolder(): Promise<void> {
  await ensureFileStorageReady();
  await apiRequest("/open-folder", { method: "POST" });
}
