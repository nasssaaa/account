import { spawn } from "node:child_process";
import { createWriteStream } from "node:fs";
import { access, mkdir, readFile, readdir, rename, stat, unlink, writeFile } from "node:fs/promises";
import { createServer } from "node:http";
import path from "node:path";
import { pipeline } from "node:stream/promises";
import { fileURLToPath } from "node:url";
import { isLoopbackAddress, isPublicApiRead } from "./local-access.mjs";
import { readWorkbookNameFromRecord } from "./workbook-summary.mjs";

const scriptDirectory = path.dirname(fileURLToPath(import.meta.url));
const projectRoot = path.resolve(scriptDirectory, "..");
const dataRoot = process.env.EXCEL_PARSER_DATA_DIR
  ? path.resolve(process.env.EXCEL_PARSER_DATA_DIR)
  : path.join(projectRoot, "本地数据");
const workbooksRoot = path.join(dataRoot, "工作簿");
const recycleRoot = path.join(dataRoot, "回收站");
const fieldSetsPath = path.join(dataRoot, "字段集.json");
const bindingsPath = path.join(dataRoot, "工作簿字段集绑定.json");
const preferencesPath = path.join(dataRoot, "界面设置.json");
const apiHost = "0.0.0.0";
const apiPort = 3210;
const maxJsonBytes = 256 * 1024 * 1024;
const maxExcelBytes = 35 * 1024 * 1024;
const apiVersion = 4;
const workbookRecordFileName = "工作簿.json";
const workbookSummaryFileName = "工作簿信息.json";

function isAllowedWorkbenchOrigin(origin) {
  if (!origin) return true;
  try {
    const url = new URL(origin);
    return url.protocol === "http:" && url.port === "3000";
  } catch {
    return false;
  }
}

function setCors(request, response) {
  const origin = request.headers.origin;
  if (origin && isAllowedWorkbenchOrigin(origin)) response.setHeader("Access-Control-Allow-Origin", origin);
  response.setHeader("Access-Control-Allow-Methods", "GET, PUT, POST, DELETE, OPTIONS");
  response.setHeader("Access-Control-Allow-Headers", "Content-Type");
  response.setHeader("Vary", "Origin");
}

function sendJson(response, statusCode, value) {
  const body = JSON.stringify(value);
  response.writeHead(statusCode, { "Content-Type": "application/json; charset=utf-8", "Content-Length": Buffer.byteLength(body) });
  response.end(body);
}

function safeId(value) {
  if (!/^[a-z0-9_-]+$/i.test(value)) throw new Error("无效的数据标识");
  return value;
}

function safeFileName(value) {
  const base = [...path.basename(value).replace(/[<>:"/\\|?*]/g, "_")]
    .map((character) => character.charCodeAt(0) < 32 ? "_" : character)
    .join("")
    .trim();
  if (!base || !/\.xlsx?$/i.test(base)) throw new Error("原始文件名必须是 .xlsx 或 .xls");
  return base;
}

async function exists(target) {
  try {
    await access(target);
    return true;
  } catch {
    return false;
  }
}

async function readJson(target, fallback) {
  try {
    return JSON.parse(await readFile(target, "utf8"));
  } catch (error) {
    if (error?.code === "ENOENT") return fallback;
    throw error;
  }
}

async function writeJson(target, value) {
  await mkdir(path.dirname(target), { recursive: true });
  const temporary = `${target}.${process.pid}.${Date.now()}.tmp`;
  await writeFile(temporary, `${JSON.stringify(value, null, 2)}\n`, "utf8");
  await rename(temporary, target);
}

async function readRequestBody(request, limit = maxJsonBytes) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > limit) throw new Error("请求内容过大");
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

function summarizeWorkbookRecord(record) {
  return {
    id: record.id,
    name: record.workbook.name,
    sheetCount: Array.isArray(record.workbook.sheets) ? record.workbook.sheets.length : 0,
    updatedAt: record.updatedAt,
  };
}

async function readWorkbookSummaries() {
  if (!(await exists(workbooksRoot))) return [];
  const entries = await readdir(workbooksRoot, { withFileTypes: true });
  const summaries = [];
  for (const entry of entries) {
    if (!entry.isDirectory()) continue;
    const id = safeId(entry.name);
    const workbookDirectory = path.join(workbooksRoot, entry.name);
    const savedSummary = await readJson(path.join(workbookDirectory, workbookSummaryFileName), null);
    if (savedSummary) {
      summaries.push(savedSummary);
      continue;
    }

    // Older saves did not have a lightweight index. Use the original filename
    // for the list and defer reading the large parsed workbook until it is opened.
    const files = await readdir(workbookDirectory, { withFileTypes: true });
    const original = files.find((file) => file.isFile() && /\.xlsx?$/i.test(file.name));
    const recordPath = path.join(workbookDirectory, workbookRecordFileName);
    const indexedName = original?.name ?? await readWorkbookNameFromRecord(recordPath);
    const directoryStats = await stat(workbookDirectory);
    const summary = {
      id,
      name: indexedName ?? id,
      sheetCount: null,
      updatedAt: directoryStats.mtimeMs,
    };
    if (indexedName) await writeJson(path.join(workbookDirectory, workbookSummaryFileName), summary);
    summaries.push(summary);
  }
  return summaries.sort((left, right) => right.updatedAt - left.updatedAt);
}

async function saveWorkbookRecord(record) {
  const id = safeId(record.id);
  const workbookDirectory = path.join(workbooksRoot, id);
  await writeJson(path.join(workbookDirectory, workbookRecordFileName), record);
  await writeJson(path.join(workbookDirectory, workbookSummaryFileName), summarizeWorkbookRecord(record));
}

async function mergeMigration(payload) {
  const currentFieldSets = await readJson(fieldSetsPath, []);
  const fieldSetsById = new Map(payload.fieldSets.map((item) => [item.id, item]));
  for (const item of currentFieldSets) fieldSetsById.set(item.id, item);
  await writeJson(fieldSetsPath, [...fieldSetsById.values()].sort((left, right) => right.updatedAt - left.updatedAt));

  const currentWorkbooks = await readWorkbookSummaries();
  const currentWorkbookIds = new Set(currentWorkbooks.map((item) => item.id));
  for (const record of payload.workbooks) {
    if (!currentWorkbookIds.has(record.id)) await saveWorkbookRecord(record);
  }

  const currentBindings = await readJson(bindingsPath, []);
  const bindingsByWorkbook = new Map(payload.bindings.map((item) => [item.workbookId, item]));
  for (const item of currentBindings) bindingsByWorkbook.set(item.workbookId, item);
  await writeJson(bindingsPath, [...bindingsByWorkbook.values()]);

  if (!(await exists(preferencesPath)) && payload.preferences && typeof payload.preferences === "object") {
    await writeJson(preferencesPath, payload.preferences);
  }
}

async function handleApi(request, response) {
  setCors(request, response);
  if (request.method === "OPTIONS") {
    response.writeHead(204);
    response.end();
    return;
  }
  const origin = request.headers.origin;
  if (origin && !isAllowedWorkbenchOrigin(origin)) {
    sendJson(response, 403, { error: "只允许 Excel 解析器页面访问文件服务" });
    return;
  }

  const url = new URL(request.url ?? "/", `http://${apiHost}:${apiPort}`);
  const parts = url.pathname.split("/").filter(Boolean);
  if (parts[0] !== "api") {
    sendJson(response, 404, { error: "接口不存在" });
    return;
  }

  const isLocalRequest = isLoopbackAddress(request.socket.remoteAddress);
  const isPublicRead = isPublicApiRead(request.method, parts);
  if (!isLocalRequest && !isPublicRead) {
    sendJson(response, 403, { error: "管理员维护接口仅允许服务器本机访问" });
    return;
  }

  if (request.method === "GET" && parts[1] === "health") {
    sendJson(response, 200, { ok: true, apiVersion, ...(isLocalRequest ? { dataPath: dataRoot } : {}) });
    return;
  }

  if (request.method === "GET" && parts[1] === "public" && parts[2] === "fieldsets") {
    sendJson(response, 200, await readJson(fieldSetsPath, []));
    return;
  }

  if (request.method === "POST" && parts[1] === "open-folder") {
    const command = process.platform === "win32" ? "explorer.exe" : process.platform === "darwin" ? "open" : "xdg-open";
    const child = spawn(command, [dataRoot], { detached: true, stdio: "ignore", windowsHide: false });
    child.unref();
    sendJson(response, 200, { ok: true });
    return;
  }

  if (request.method === "POST" && parts[1] === "migrate") {
    const payload = JSON.parse((await readRequestBody(request)).toString("utf8"));
    await mergeMigration({
      fieldSets: Array.isArray(payload.fieldSets) ? payload.fieldSets : [],
      workbooks: Array.isArray(payload.workbooks) ? payload.workbooks : [],
      bindings: Array.isArray(payload.bindings) ? payload.bindings : [],
      preferences: payload.preferences,
    });
    sendJson(response, 200, { ok: true });
    return;
  }

  if (parts[1] === "fieldsets") {
    if (request.method === "GET" && parts.length === 2) {
      sendJson(response, 200, await readJson(fieldSetsPath, []));
      return;
    }
    if (parts[2]) {
      const id = safeId(decodeURIComponent(parts[2]));
      const fieldSets = await readJson(fieldSetsPath, []);
      if (request.method === "PUT") {
        const value = JSON.parse((await readRequestBody(request)).toString("utf8"));
        const next = [value, ...fieldSets.filter((item) => item.id !== id)];
        await writeJson(fieldSetsPath, next);
        sendJson(response, 200, value);
        return;
      }
      if (request.method === "DELETE") {
        await writeJson(fieldSetsPath, fieldSets.filter((item) => item.id !== id));
        sendJson(response, 200, { ok: true });
        return;
      }
    }
  }

  if (parts[1] === "workbooks") {
    if (request.method === "GET" && parts.length === 2) {
      sendJson(response, 200, await readWorkbookSummaries());
      return;
    }
    if (parts[2]) {
      const id = safeId(decodeURIComponent(parts[2]));
      const workbookDirectory = path.join(workbooksRoot, id);
      if (request.method === "GET" && parts.length === 3) {
        const record = await readJson(path.join(workbookDirectory, workbookRecordFileName), null);
        if (!record) {
          sendJson(response, 404, { error: "找不到本机工作簿" });
          return;
        }
        await writeJson(path.join(workbookDirectory, workbookSummaryFileName), summarizeWorkbookRecord(record));
        sendJson(response, 200, record);
        return;
      }
      if (request.method === "PUT" && parts.length === 3) {
        const record = JSON.parse((await readRequestBody(request)).toString("utf8"));
        await saveWorkbookRecord(record);
        sendJson(response, 200, summarizeWorkbookRecord(record));
        return;
      }
      if (request.method === "PUT" && parts[3] === "original") {
        const contentLength = Number(request.headers["content-length"] ?? 0);
        if (contentLength > maxExcelBytes) throw new Error("Excel 文件超过 35 MB");
        const fileName = safeFileName(url.searchParams.get("name") ?? "workbook.xlsx");
        await mkdir(workbookDirectory, { recursive: true });
        const target = path.join(workbookDirectory, fileName);
        const temporary = `${target}.${process.pid}.${Date.now()}.tmp`;
        let received = 0;
        request.on("data", (chunk) => {
          received += chunk.length;
          if (received > maxExcelBytes) request.destroy(new Error("Excel 文件超过 35 MB"));
        });
        await pipeline(request, createWriteStream(temporary));
        await rename(temporary, target);
        sendJson(response, 200, { ok: true, fileName });
        return;
      }
      if (request.method === "DELETE" && parts.length === 3) {
        const resolved = path.resolve(workbookDirectory);
        if (!resolved.startsWith(`${path.resolve(workbooksRoot)}${path.sep}`)) throw new Error("拒绝删除工作簿目录");
        if (await exists(resolved)) {
          await mkdir(recycleRoot, { recursive: true });
          await rename(resolved, path.join(recycleRoot, `${id}-${Date.now()}`));
        }
        sendJson(response, 200, { ok: true });
        return;
      }
    }
  }

  if (parts[1] === "bindings") {
    const bindings = await readJson(bindingsPath, []);
    if (request.method === "GET" && parts.length === 2) {
      sendJson(response, 200, bindings);
      return;
    }
    if (request.method === "PUT" && parts[2]) {
      const workbookId = safeId(decodeURIComponent(parts[2]));
      const value = JSON.parse((await readRequestBody(request)).toString("utf8"));
      await writeJson(bindingsPath, [value, ...bindings.filter((item) => item.workbookId !== workbookId)]);
      sendJson(response, 200, value);
      return;
    }
    if (request.method === "DELETE" && parts[2] === "by-fieldset" && parts[3]) {
      const fieldSetId = safeId(decodeURIComponent(parts[3]));
      await writeJson(bindingsPath, bindings.filter((item) => item.fieldSetId !== fieldSetId));
      sendJson(response, 200, { ok: true });
      return;
    }
    if (request.method === "DELETE" && parts[2]) {
      const workbookId = safeId(decodeURIComponent(parts[2]));
      await writeJson(bindingsPath, bindings.filter((item) => item.workbookId !== workbookId));
      sendJson(response, 200, { ok: true });
      return;
    }
  }

  if (parts[1] === "preferences") {
    if (request.method === "GET") {
      sendJson(response, 200, await readJson(preferencesPath, null));
      return;
    }
    if (request.method === "PUT") {
      const value = JSON.parse((await readRequestBody(request)).toString("utf8"));
      await writeJson(preferencesPath, value);
      sendJson(response, 200, value);
      return;
    }
  }

  sendJson(response, 404, { error: "接口不存在" });
}

await mkdir(workbooksRoot, { recursive: true });
const readmePath = path.join(dataRoot, "说明.txt");
if (!(await exists(readmePath))) {
  await writeFile(readmePath, "Excel 字段解析器的本地数据保存在这里。\r\n字段集、界面设置和工作簿解析结果是 JSON 文件；每个工作簿目录内还会保留新导入的原始 Excel 文件。\r\n从应用删除的工作簿会移入“回收站”目录。请勿在程序运行时直接修改 JSON 文件。\r\n", "utf8");
}

const server = createServer((request, response) => {
  void handleApi(request, response).catch((error) => {
    if (!response.headersSent) sendJson(response, 500, { error: error instanceof Error ? error.message : String(error) });
    else response.destroy(error instanceof Error ? error : undefined);
  });
});

await new Promise((resolve, reject) => {
  server.once("error", reject);
  server.listen(apiPort, apiHost, resolve);
});
console.log(`本地文件存储：${dataRoot}`);
console.log("管理员工作台仅允许通过 http://127.0.0.1:3000/admin 在本机访问。");

if (process.env.EXCEL_PARSER_STORAGE_ONLY === "1") {
  await new Promise(() => {});
}

let existingWebServer = false;
try {
  const response = await fetch("http://127.0.0.1:3000/", { signal: AbortSignal.timeout(2000) });
  existingWebServer = response.ok;
} catch {
  existingWebServer = false;
}
if (existingWebServer) {
  console.log("页面服务已经在运行，继续使用现有服务；本地文件存储已连接。");
  await new Promise((resolve) => {
    const shutdown = () => server.close(resolve);
    process.once("SIGINT", shutdown);
    process.once("SIGTERM", shutdown);
  });
  process.exit(0);
}

const vinextLockPath = path.join(projectRoot, ".vinext", "dev", "lock.json");
if (await exists(vinextLockPath)) {
  try {
    const lock = await readJson(vinextLockPath, null);
    let processIsAlive = false;
    if (lock && Number.isInteger(lock.pid) && lock.pid > 0) {
      try {
        process.kill(lock.pid, 0);
        processIsAlive = true;
      } catch {
        processIsAlive = false;
      }
    }
    if (lock?.cwd === projectRoot && !processIsAlive) {
      await unlink(vinextLockPath);
      console.log(`已清理停止进程留下的启动锁（PID ${lock.pid}）。`);
    }
  } catch (error) {
    console.warn(`检查 Vinext 启动锁失败：${error instanceof Error ? error.message : String(error)}`);
  }
}

const command = process.platform === "win32" ? (process.env.ComSpec ?? "cmd.exe") : "npm";
const args = process.platform === "win32" ? ["/d", "/s", "/c", "npm run dev:web"] : ["run", "dev:web"];
const web = spawn(command, args, { cwd: projectRoot, env: process.env, stdio: "inherit", windowsHide: true });

const shutdown = () => {
  if (!web.killed) web.kill("SIGTERM");
  server.close();
};
process.once("SIGINT", shutdown);
process.once("SIGTERM", shutdown);
web.once("error", (error) => {
  console.error(error);
  shutdown();
  process.exitCode = 1;
});
web.once("exit", (code) => {
  server.close(() => process.exit(code ?? 0));
});
