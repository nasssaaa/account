import { open } from "node:fs/promises";

const defaultPrefixBytes = 64 * 1024;

export function workbookNameFromJsonPrefix(source) {
  const workbookKey = source.search(/"workbook"\s*:/);
  if (workbookKey < 0) return null;
  const match = source.slice(workbookKey).match(/"name"\s*:\s*("(?:\\.|[^"\\])*")/);
  if (!match) return null;
  try {
    const name = JSON.parse(match[1]);
    return typeof name === "string" && name.trim() ? name : null;
  } catch {
    return null;
  }
}

export async function readWorkbookNameFromRecord(target, prefixBytes = defaultPrefixBytes) {
  let handle;
  try {
    handle = await open(target, "r");
    const buffer = Buffer.alloc(prefixBytes);
    const { bytesRead } = await handle.read(buffer, 0, buffer.length, 0);
    return workbookNameFromJsonPrefix(buffer.toString("utf8", 0, bytesRead));
  } catch (error) {
    if (error?.code === "ENOENT") return null;
    throw error;
  } finally {
    await handle?.close();
  }
}
