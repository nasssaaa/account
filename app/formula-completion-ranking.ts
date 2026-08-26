export type FormulaCompletionKind = "function" | "field" | "method";

export interface FormulaCompletionUsageEntry {
  count: number;
  lastUsedAt: number;
}

export type FormulaCompletionUsage = Record<string, FormulaCompletionUsageEntry>;

const maximumUsageCount = 999_999;
const maximumStoredEntries = 500;
const maximumTimestamp = 9_999_999_999_999;

export function formulaCompletionUsageKey(kind: FormulaCompletionKind, label: string): string {
  return `${kind}:${label.trim().toLocaleLowerCase()}`;
}

export function normalizeFormulaCompletionUsage(value: unknown): FormulaCompletionUsage {
  if (!value || typeof value !== "object" || Array.isArray(value)) return {};
  const normalized: FormulaCompletionUsage = {};
  for (const [key, entry] of Object.entries(value)) {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) continue;
    const count = Number((entry as Partial<FormulaCompletionUsageEntry>).count);
    const lastUsedAt = Number((entry as Partial<FormulaCompletionUsageEntry>).lastUsedAt);
    if (!Number.isFinite(count) || count <= 0 || !Number.isFinite(lastUsedAt) || lastUsedAt < 0) continue;
    normalized[key] = {
      count: Math.min(maximumUsageCount, Math.max(1, Math.floor(count))),
      lastUsedAt: Math.min(maximumTimestamp, Math.floor(lastUsedAt)),
    };
  }
  return normalized;
}

export function recordFormulaCompletionUsage(
  usage: FormulaCompletionUsage,
  key: string,
  usedAt = Date.now(),
): FormulaCompletionUsage {
  const current = usage[key];
  const next = {
    ...usage,
    [key]: {
      count: Math.min(maximumUsageCount, (current?.count ?? 0) + 1),
      lastUsedAt: Math.min(maximumTimestamp, Math.max(0, Math.floor(usedAt))),
    },
  };
  const entries = Object.entries(next);
  if (entries.length <= maximumStoredEntries) return next;
  return Object.fromEntries(
    entries
      .sort((left, right) => right[1].lastUsedAt - left[1].lastUsedAt || right[1].count - left[1].count)
      .slice(0, maximumStoredEntries),
  );
}

interface FormulaCompletionSortOptions {
  label: string;
  query: string;
  basePriority: string;
  usage?: FormulaCompletionUsageEntry;
}

export function formulaCompletionSortText({
  label,
  query,
  basePriority,
  usage,
}: FormulaCompletionSortOptions): string {
  const normalizedLabel = label.toLocaleLowerCase();
  const normalizedQuery = query.trim().toLocaleLowerCase();
  const matchPriority = normalizedQuery === ""
    ? "1"
    : normalizedLabel === normalizedQuery
      ? "0"
      : normalizedLabel.startsWith(normalizedQuery)
        ? "1"
        : normalizedLabel.includes(normalizedQuery) ? "2" : "3";
  const count = Math.min(maximumUsageCount, Math.max(0, Math.floor(usage?.count ?? 0)));
  const lastUsedAt = Math.min(maximumTimestamp, Math.max(0, Math.floor(usage?.lastUsedAt ?? 0)));
  const countPriority = String(maximumUsageCount - count).padStart(6, "0");
  const recencyPriority = String(maximumTimestamp - lastUsedAt).padStart(13, "0");
  return `${matchPriority}_${countPriority}_${recencyPriority}_${basePriority}_${normalizedLabel}`;
}
