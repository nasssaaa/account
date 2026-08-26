"use client";

import {
  AlertCircle, CheckCircle2, Download, FileSpreadsheet, FolderOpen, Layers3,
  LoaderCircle, RotateCcw, ShieldCheck, Sparkles, Star, Table2,
} from "lucide-react";
import { useEffect, useMemo, useRef, useState } from "react";
import type { CellPrimitive, FieldDefinition, FieldResult, FieldSet, ParsedWorkbook } from "./domain";
import { orderFieldsForDisplay } from "./field-order";
import { matchFieldSetByTableName } from "./field-set-matching";
import { loadPublicFieldSets } from "./fieldset-storage";
import { evaluateFieldSet, indexToColumn } from "./formula-engine";
import { sampleWorkbook, starterFieldSet } from "./sample-data";
import { defaultUiZoom, nextUiZoom, uiZoomScale, uiZoomShortcutDirection } from "./ui-zoom";
import { parseExcelFile } from "./workbook-parser";

interface ResultEntry {
  field: FieldDefinition;
  result?: FieldResult;
}

interface WorkbookSelection {
  fieldSetId: string;
  sheetId: string;
  automatic: boolean;
  source?: "workbook" | "sheet";
  matchedName?: string;
}

function automaticSelection(workbook: ParsedWorkbook, fieldSets: readonly FieldSet[], fallbackFieldSetId: string): WorkbookSelection {
  const match = matchFieldSetByTableName(workbook, fieldSets);
  return match ? {
    fieldSetId: match.fieldSet.id,
    sheetId: match.sheet.id,
    automatic: true,
    source: match.source,
    matchedName: match.matchedName,
  } : {
    fieldSetId: fieldSets.some((item) => item.id === fallbackFieldSetId) ? fallbackFieldSetId : fieldSets[0]?.id ?? "",
    sheetId: workbook.sheets[0]?.id ?? "",
    automatic: false,
  };
}

function formatNumber(value: number | null): string {
  if (value === null) return "—";
  return new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 6 }).format(value);
}

function formatCell(value: CellPrimitive): string {
  if (value === null || value === "") return "空";
  if (value instanceof Date) return value.toLocaleDateString("zh-CN");
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return formatNumber(value);
  return value;
}

function resultRange(result?: FieldResult): string {
  if (result?.value?.kind !== "list" || result.value.addresses.length === 0) return "空列表";
  const first = result.value.addresses[0];
  const last = result.value.addresses.at(-1);
  return first === last ? first : `${first}:${last}`;
}

function exportResults(workbook: ParsedWorkbook, sheetName: string, fieldSet: FieldSet, entries: ResultEntry[]) {
  const payload = {
    workbook: workbook.name,
    sheet: sheetName,
    fieldSet: fieldSet.name,
    generatedAt: new Date().toISOString(),
    results: entries.map(({ field, result }) => ({
      name: field.name,
      remark: field.remark || undefined,
      type: field.type,
      value: result?.value?.kind === "number" ? result.value.value : result?.value?.kind === "list" ? result.value.values : null,
      addresses: result?.value?.kind === "list" ? result.value.addresses : undefined,
      error: result?.error,
    })),
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${workbook.name.replace(/\.xlsx?$/i, "")}-${fieldSet.name}-解析结果.json`;
  link.click();
  URL.revokeObjectURL(url);
}

export default function UserWorkbench() {
  const [workbooks, setWorkbooks] = useState<ParsedWorkbook[]>([sampleWorkbook]);
  const [activeWorkbookId, setActiveWorkbookId] = useState(sampleWorkbook.id);
  const [activeSheetId, setActiveSheetId] = useState(sampleWorkbook.sheets[0].id);
  const [fieldSets, setFieldSets] = useState<FieldSet[]>([starterFieldSet]);
  const [activeFieldSetId, setActiveFieldSetId] = useState(starterFieldSet.id);
  const [workbookSelections, setWorkbookSelections] = useState<Record<string, WorkbookSelection>>({
    [sampleWorkbook.id]: { fieldSetId: starterFieldSet.id, sheetId: sampleWorkbook.sheets[0].id, automatic: false },
  });
  const [isDemo, setIsDemo] = useState(true);
  const [isImporting, setIsImporting] = useState(false);
  const [importProgress, setImportProgress] = useState<{ current: number; total: number } | null>(null);
  const [notice, setNotice] = useState<{ kind: "error" | "info"; text: string } | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [zoomPercent, setZoomPercent] = useState(defaultUiZoom);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const interfaceScale = uiZoomScale(zoomPercent);

  useEffect(() => {
    const handleZoomShortcut = (event: KeyboardEvent) => {
      const direction = uiZoomShortcutDirection(event);
      if (direction === 0) return;
      event.preventDefault();
      event.stopPropagation();
      setZoomPercent((current) => nextUiZoom(current, direction));
    };
    window.addEventListener("keydown", handleZoomShortcut, true);
    return () => window.removeEventListener("keydown", handleZoomShortcut, true);
  }, []);

  useEffect(() => {
    let cancelled = false;
    void loadPublicFieldSets().then((loaded) => {
      if (cancelled || loaded.length === 0) return;
      setFieldSets(loaded);
      setActiveFieldSetId((current) => loaded.some((item) => item.id === current) ? current : loaded[0].id);
    }).catch(() => {
      if (!cancelled) setNotice({ kind: "info", text: "暂未连接管理员规则库，当前使用内置示例字段集。" });
    });
    return () => { cancelled = true; };
  }, []);

  const activeWorkbook = workbooks.find((item) => item.id === activeWorkbookId) ?? workbooks[0];
  const activeSheet = activeWorkbook?.sheets.find((item) => item.id === activeSheetId) ?? activeWorkbook?.sheets[0];
  const activeFieldSet = fieldSets.find((item) => item.id === activeFieldSetId) ?? fieldSets[0];
  const results = useMemo(
    () => activeFieldSet && activeSheet ? evaluateFieldSet(activeFieldSet.fields, activeSheet) : new Map<string, FieldResult>(),
    [activeFieldSet, activeSheet],
  );
  const entries = useMemo<ResultEntry[]>(
    () => orderFieldsForDisplay(activeFieldSet?.fields ?? []).map((field) => ({ field, result: results.get(field.id) })),
    [activeFieldSet, results],
  );
  const numberEntries = entries.filter(({ field }) => field.type === "number");
  const listEntries = entries.filter(({ field }) => field.type === "list");
  const errorEntries = entries.filter(({ result }) => Boolean(result?.error));
  const healthyCount = entries.length - errorEntries.length;
  const previewColumns = activeSheet ? Math.min(activeSheet.colCount, 20) : 0;
  const previewRows = activeSheet ? activeSheet.cells.slice(0, 60) : [];
  const activeWorkbookSelection = activeWorkbook ? workbookSelections[activeWorkbook.id] : undefined;

  const selectWorkbook = (workbook: ParsedWorkbook) => {
    const stored = workbookSelections[workbook.id];
    const selection = stored
      && fieldSets.some((item) => item.id === stored.fieldSetId)
      && workbook.sheets.some((item) => item.id === stored.sheetId)
      ? stored
      : automaticSelection(workbook, fieldSets, activeFieldSetId);
    setWorkbookSelections((current) => ({ ...current, [workbook.id]: selection }));
    setActiveWorkbookId(workbook.id);
    setActiveSheetId(selection.sheetId);
    setActiveFieldSetId(selection.fieldSetId);
  };

  const chooseFieldSet = (fieldSetId: string) => {
    setActiveFieldSetId(fieldSetId);
    if (!activeWorkbook) return;
    setWorkbookSelections((current) => ({
      ...current,
      [activeWorkbook.id]: {
        fieldSetId,
        sheetId: activeSheet?.id ?? activeWorkbook.sheets[0]?.id ?? "",
        automatic: false,
      },
    }));
  };

  const chooseSheet = (sheetId: string) => {
    setActiveSheetId(sheetId);
    if (!activeWorkbook) return;
    setWorkbookSelections((current) => ({
      ...current,
      [activeWorkbook.id]: {
        fieldSetId: activeFieldSet?.id ?? fieldSets[0]?.id ?? "",
        sheetId,
        automatic: false,
      },
    }));
  };

  const importFiles = async (files?: FileList | File[]) => {
    const selected = Array.from(files ?? []).filter((file) => /\.xlsx?$/i.test(file.name));
    if (selected.length === 0 || isImporting) return;
    setIsImporting(true);
    setNotice(null);
    setImportProgress({ current: 0, total: selected.length });
    const imported: ParsedWorkbook[] = [];
    const failures: string[] = [];
    for (let index = 0; index < selected.length; index += 1) {
      try {
        imported.push(await parseExcelFile(selected[index]));
      } catch (error) {
        failures.push(`${selected[index].name}：${error instanceof Error ? error.message : "读取失败"}`);
      }
      setImportProgress({ current: index + 1, total: selected.length });
    }
    if (imported.length > 0) {
      const nextSelections = { ...workbookSelections };
      for (const importedWorkbook of imported) {
        nextSelections[importedWorkbook.id] = automaticSelection(importedWorkbook, fieldSets, activeFieldSetId);
      }
      const firstSelection = nextSelections[imported[0].id];
      setWorkbooks((current) => isDemo ? imported : [...current, ...imported]);
      setWorkbookSelections(nextSelections);
      setIsDemo(false);
      setActiveWorkbookId(imported[0].id);
      setActiveSheetId(firstSelection.sheetId);
      setActiveFieldSetId(firstSelection.fieldSetId);
      const matchedCount = imported.filter((item) => nextSelections[item.id].automatic).length;
      if (failures.length === 0) {
        setNotice({
          kind: "info",
          text: matchedCount > 0
            ? `已根据表名自动匹配 ${matchedCount}/${imported.length} 个工作簿的字段集。`
            : "没有找到同名字段集，请手动选择解析规则。",
        });
      }
    }
    if (failures.length > 0) setNotice({ kind: "error", text: failures.join("；") });
    setIsImporting(false);
    setImportProgress(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const resetDemo = () => {
    setWorkbooks([sampleWorkbook]);
    setActiveWorkbookId(sampleWorkbook.id);
    setActiveSheetId(sampleWorkbook.sheets[0].id);
    setActiveFieldSetId(starterFieldSet.id);
    setWorkbookSelections({
      [sampleWorkbook.id]: { fieldSetId: starterFieldSet.id, sheetId: sampleWorkbook.sheets[0].id, automatic: false },
    });
    setIsDemo(true);
    setNotice(null);
  };

  return (
    <main
      className={`user-shell ${isDragging ? "is-dragging" : ""}`}
      style={{
        width: `${100 / interfaceScale}vw`,
        height: `${100 / interfaceScale}vh`,
        transform: `scale(${interfaceScale})`,
        transformOrigin: "top left",
      }}
      onDragEnter={(event) => { event.preventDefault(); setIsDragging(true); }}
      onDragOver={(event) => event.preventDefault()}
      onDragLeave={(event) => { if (event.currentTarget === event.target) setIsDragging(false); }}
      onDrop={(event) => { event.preventDefault(); setIsDragging(false); void importFiles(event.dataTransfer.files); }}
    >
      <input ref={fileInputRef} className="visually-hidden" type="file" accept=".xlsx,.xls" multiple onChange={(event) => void importFiles(event.target.files ?? undefined)} />

      <header className="user-topbar">
        <div className="user-brand"><span><Table2 size={18} /></span><div><strong>Excel 数据解析中心</strong><small>规则驱动的工作簿计算</small></div></div>
        <div className="user-mode"><ShieldCheck size={14} /><span>用户模式</span><small>只读</small></div>
        <button className="user-import-primary" disabled={isImporting} onClick={() => fileInputRef.current?.click()}>
          {isImporting ? <LoaderCircle className="spin" size={16} /> : <FolderOpen size={16} />}
          {importProgress ? `正在读取 ${importProgress.current}/${importProgress.total}` : "导入 Excel"}
        </button>
      </header>

      <div className="user-layout">
        <aside className="user-sidebar">
          <section className="user-intro">
            <span className="user-kicker"><Sparkles size={12} /> 自动解析</span>
            <h1>选择数据，直接查看结果</h1>
            <p>字段和公式已由管理员配置。你只需要导入工作簿并选择对应工作表。</p>
          </section>

          <button className="user-drop-button" disabled={isImporting} onClick={() => fileInputRef.current?.click()}>
            <FolderOpen size={21} />
            <span><strong>导入工作簿</strong><small>支持同时选择多个 .xlsx / .xls</small></span>
          </button>

          <section className="user-control-section">
            <div className="user-section-title"><span>工作簿</span><small>{isDemo ? "示例" : `${workbooks.length} 个`}</small></div>
            <div className="user-workbook-list">
              {workbooks.map((item) => <button key={item.id} className={item.id === activeWorkbook?.id ? "active" : ""} onClick={() => selectWorkbook(item)}>
                <FileSpreadsheet size={15} /><span>{item.name}</span><small>{item.sheets.length} 表</small>
              </button>)}
            </div>
          </section>

          <section className="user-control-section user-selectors">
            {activeWorkbookSelection?.automatic && <div className="user-auto-match"><Sparkles size={13} /><span>已根据{activeWorkbookSelection.source === "sheet" ? "工作表名称" : "文件名"}匹配 <strong>{activeFieldSet?.name}</strong></span></div>}
            <label><span><Layers3 size={13} /> 解析规则</span><select value={activeFieldSet?.id ?? ""} onChange={(event) => chooseFieldSet(event.target.value)}>{fieldSets.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>
            <label><span><Table2 size={13} /> 工作表</span><select value={activeSheet?.id ?? ""} onChange={(event) => chooseSheet(event.target.value)}>{activeWorkbook?.sheets.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>
          </section>

          {!isDemo && <button className="user-reset" onClick={resetDemo}><RotateCcw size={13} /> 返回示例</button>}
        </aside>

        <section className="user-report">
          <header className="user-report-header">
            <div><span className="user-kicker">计算报告</span><h2>{activeWorkbook?.name}</h2><p>{activeSheet?.name} · {activeFieldSet?.name}</p></div>
            <div className="user-report-actions">
              <span className={errorEntries.length ? "has-errors" : "healthy"}>{errorEntries.length ? <AlertCircle size={14} /> : <CheckCircle2 size={14} />}{healthyCount}/{entries.length} 个字段正常</span>
              <button disabled={!activeWorkbook || !activeSheet || !activeFieldSet || entries.length === 0} onClick={() => activeWorkbook && activeSheet && activeFieldSet && exportResults(activeWorkbook, activeSheet.name, activeFieldSet, entries)}><Download size={14} /> 导出结果</button>
            </div>
          </header>

          {notice && <div className={`user-notice ${notice.kind}`}><AlertCircle size={15} /><span>{notice.text}</span><button aria-label="关闭提示" onClick={() => setNotice(null)}>×</button></div>}

          {entries.length === 0 ? <div className="user-empty-results"><Layers3 size={28} /><strong>当前字段集还没有可展示的字段</strong><span>请联系管理员维护解析规则。</span></div> : <>
            {numberEntries.length > 0 && <section className="user-results-section">
              <div className="user-results-heading"><div><span>关键结果</span><small>Number</small></div><p>根据当前工作表实时计算</p></div>
              <div className="user-metric-grid">
                {numberEntries.map(({ field, result }) => <article key={field.id} className={`${field.starred ? "starred" : ""} ${result?.error ? "error" : ""}`}>
                  <header><span className="user-field-identity"><span>{field.remark || field.name}</span>{field.remark && <small>{field.name}</small>}</span>{field.starred && <Star size={14} fill="currentColor" />}</header>
                  {result?.error ? <p><AlertCircle size={14} /> {result.error}</p> : <strong>{result?.value?.kind === "number" ? formatNumber(result.value.value) : "—"}</strong>}
                </article>)}
              </div>
            </section>}

            {listEntries.length > 0 && <section className="user-results-section">
              <div className="user-results-heading"><div><span>明细列表</span><small>List</small></div><p>展示范围和部分元素预览</p></div>
              <div className="user-list-grid">
                {listEntries.map(({ field, result }) => <article key={field.id} className={result?.error ? "error" : ""}>
                  <header><div><span className="user-field-identity"><span>{field.remark || field.name}</span>{field.remark && <small>{field.name}</small>}</span>{field.starred && <Star size={12} fill="currentColor" />}</div><strong>{result?.value?.kind === "list" ? `${result.value.values.length} 项` : "—"}</strong></header>
                  {result?.error ? <p><AlertCircle size={13} /> {result.error}</p> : <><code>{resultRange(result)}</code><div>{result?.value?.kind === "list" && result.value.values.slice(0, 4).map((value, index) => <span key={`${field.id}-${index}`}>{formatCell(value)}</span>)}</div></>}
                </article>)}
              </div>
            </section>}
          </>}

          {activeSheet && <section className="user-preview-section">
            <div className="user-results-heading"><div><span>数据预览</span><small>{activeSheet.rowCount} 行 × {activeSheet.colCount} 列</small></div><p>最多预览前 60 行、20 列</p></div>
            <div className="user-table-wrap"><table><thead><tr><th aria-label="行号" />{Array.from({ length: previewColumns }, (_, column) => <th key={column}>{indexToColumn(column)}</th>)}</tr></thead><tbody>{previewRows.map((row, rowIndex) => <tr key={rowIndex}><th>{rowIndex + 1}</th>{Array.from({ length: previewColumns }, (_, column) => <td key={column} className={typeof row[column]?.value === "number" ? "numeric" : ""}>{row[column]?.display ?? ""}</td>)}</tr>)}</tbody></table></div>
          </section>}
        </section>
      </div>

      {isDragging && <div className="user-drop-overlay"><FolderOpen size={35} /><strong>释放以导入 Excel</strong><span>可以一次放入多个工作簿</span></div>}
    </main>
  );
}
