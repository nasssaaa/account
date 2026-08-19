"use client";

import {
  AlertCircle, Braces, Check, ChevronDown, CirclePlus, Copy, FileJson,
  FileSpreadsheet, FolderOpen, FunctionSquare, Layers3, Link2, MoreHorizontal,
  PanelRight, Plus, Save, Search, Settings, TableProperties, Trash2, X,
} from "lucide-react";
import { useEffect, useMemo, useRef, useState } from "react";
import type { FieldDefinition, FieldSet, FieldType, ParsedWorkbook } from "./domain";
import { loadFieldSets, persistFieldSet, removeFieldSet } from "./fieldset-storage";
import { evaluateFieldSet, indexToColumn } from "./formula-engine";
import { sampleWorkbook, starterFieldSet } from "./sample-data";
import { parseExcelFile } from "./workbook-parser";

interface FieldDraft { name: string; type: FieldType; formula: string; }
interface FieldDialogState { mode: "create" | "edit"; fieldId?: string; }
const emptyDraft: FieldDraft = { name: "", type: "list", formula: "" };

function makeId(prefix: string): string { return `${prefix}-${crypto.randomUUID()}`; }
function formatNumber(value: number): string {
  return new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 6 }).format(value);
}

function downloadFieldSet(fieldSet: FieldSet) {
  const blob = new Blob([JSON.stringify(fieldSet, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${fieldSet.name}-v${fieldSet.version}.fieldset.json`;
  link.click();
  URL.revokeObjectURL(url);
}

export default function ExcelWorkbench() {
  const [workbook, setWorkbook] = useState<ParsedWorkbook>(sampleWorkbook);
  const [activeSheetId, setActiveSheetId] = useState(sampleWorkbook.sheets[0].id);
  const [boundSheetId, setBoundSheetId] = useState(sampleWorkbook.sheets[0].id);
  const [fieldSets, setFieldSets] = useState<FieldSet[]>([starterFieldSet]);
  const [activeFieldSetId, setActiveFieldSetId] = useState(starterFieldSet.id);
  const [selectedCell, setSelectedCell] = useState({ row: 0, column: 0 });
  const [explorerMode, setExplorerMode] = useState<"workbook" | "fieldsets">("workbook");
  const [dialog, setDialog] = useState<FieldDialogState | null>(null);
  const [draft, setDraft] = useState<FieldDraft>(emptyDraft);
  const [notice, setNotice] = useState<{ kind: "error" | "success"; text: string } | null>(null);
  const [isImporting, setIsImporting] = useState(false);
  const [isFieldSetNameOpen, setIsFieldSetNameOpen] = useState(false);
  const [fieldSetName, setFieldSetName] = useState("");
  const fileInputRef = useRef<HTMLInputElement>(null);
  const fieldSetInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    let cancelled = false;
    void loadFieldSets().then(async (saved) => {
      if (cancelled) return;
      if (saved.length === 0) {
        await persistFieldSet(starterFieldSet);
        return;
      }
      setFieldSets(saved);
      setActiveFieldSetId(saved[0].id);
    });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    if (!notice) return;
    const timer = window.setTimeout(() => setNotice(null), 4200);
    return () => window.clearTimeout(timer);
  }, [notice]);

  const activeSheet = workbook.sheets.find((sheet) => sheet.id === activeSheetId) ?? workbook.sheets[0];
  const boundSheet = workbook.sheets.find((sheet) => sheet.id === boundSheetId) ?? workbook.sheets[0];
  const activeFieldSet = fieldSets.find((item) => item.id === activeFieldSetId) ?? fieldSets[0];
  const results = useMemo(
    () => activeFieldSet && boundSheet ? evaluateFieldSet(activeFieldSet.fields, boundSheet) : new Map(),
    [activeFieldSet, boundSheet],
  );
  const selectedCellData = activeSheet.cells[selectedCell.row]?.[selectedCell.column];

  const importWorkbook = async (file?: File) => {
    if (!file) return;
    setIsImporting(true);
    setNotice(null);
    try {
      const parsed = await parseExcelFile(file);
      setWorkbook(parsed);
      setActiveSheetId(parsed.sheets[0].id);
      setBoundSheetId(parsed.sheets[0].id);
      setSelectedCell({ row: 0, column: 0 });
      setNotice({ kind: "success", text: `已导入 ${parsed.sheets.length} 个工作表` });
    } catch (error) {
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "Excel 导入失败" });
    } finally {
      setIsImporting(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const createRevision = async (nextFields: FieldDefinition[]) => {
    if (!activeFieldSet) return;
    const revision: FieldSet = {
      ...activeFieldSet,
      id: makeId("fieldset"),
      version: activeFieldSet.version + 1,
      fields: nextFields,
      updatedAt: Date.now(),
    };
    setFieldSets((current) => [revision, ...current]);
    setActiveFieldSetId(revision.id);
    await persistFieldSet(revision);
    setNotice({ kind: "success", text: `已保存为 ${revision.name} v${revision.version}` });
  };

  const openCreateField = () => { setDraft(emptyDraft); setDialog({ mode: "create" }); };
  const openEditField = (field: FieldDefinition) => {
    setDraft({ name: field.name, type: field.type, formula: field.formula });
    setDialog({ mode: "edit", fieldId: field.id });
  };

  const submitField = async () => {
    if (!activeFieldSet) return;
    const name = draft.name.trim();
    const formula = draft.formula.trim();
    if (!/^[\p{L}_][\p{L}\p{N}_]*$/u.test(name)) {
      setNotice({ kind: "error", text: "字段名只能包含文字、数字和下划线，且不能以数字开头" });
      return;
    }
    if (!formula) { setNotice({ kind: "error", text: "请输入字段公式" }); return; }
    if (activeFieldSet.fields.some((field) => field.name === name && field.id !== dialog?.fieldId)) {
      setNotice({ kind: "error", text: `字段名 ${name} 已存在` });
      return;
    }
    const fields = dialog?.mode === "edit"
      ? activeFieldSet.fields.map((field) => field.id === dialog.fieldId ? { ...field, ...draft, name, formula } : field)
      : [...activeFieldSet.fields, { id: makeId("field"), ...draft, name, formula }];
    await createRevision(fields);
    setDialog(null);
  };

  const deleteField = async (fieldId: string) => {
    if (activeFieldSet) await createRevision(activeFieldSet.fields.filter((field) => field.id !== fieldId));
  };

  const createFieldSet = async () => {
    const name = fieldSetName.trim();
    if (!name) return;
    const now = Date.now();
    const fieldSet: FieldSet = { id: makeId("fieldset"), name, version: 1, fields: [], createdAt: now, updatedAt: now };
    setFieldSets((current) => [fieldSet, ...current]);
    setActiveFieldSetId(fieldSet.id);
    setFieldSetName("");
    setIsFieldSetNameOpen(false);
    await persistFieldSet(fieldSet);
    setDraft(emptyDraft);
    setDialog({ mode: "create" });
  };

  const duplicateFieldSet = async () => {
    if (!activeFieldSet) return;
    const now = Date.now();
    const copy: FieldSet = {
      ...activeFieldSet,
      id: makeId("fieldset"), name: `${activeFieldSet.name} 副本`, version: 1,
      fields: activeFieldSet.fields.map((field) => ({ ...field, id: makeId("field") })),
      createdAt: now, updatedAt: now,
    };
    setFieldSets((current) => [copy, ...current]);
    setActiveFieldSetId(copy.id);
    await persistFieldSet(copy);
    setNotice({ kind: "success", text: "字段集副本已创建" });
  };

  const deleteCurrentFieldSet = async () => {
    if (!activeFieldSet || fieldSets.length === 1) {
      setNotice({ kind: "error", text: "至少需要保留一个字段集" });
      return;
    }
    const remaining = fieldSets.filter((item) => item.id !== activeFieldSet.id);
    setFieldSets(remaining);
    setActiveFieldSetId(remaining[0].id);
    await removeFieldSet(activeFieldSet.id);
    setNotice({ kind: "success", text: "该字段集版本已删除" });
  };

  const importFieldSet = async (file?: File) => {
    if (!file) return;
    try {
      const imported = JSON.parse(await file.text()) as FieldSet;
      if (!imported.name || !Array.isArray(imported.fields)) throw new Error("不是有效的字段集文件");
      const now = Date.now();
      const next: FieldSet = {
        ...imported,
        id: makeId("fieldset"), name: `${imported.name}（导入）`,
        fields: imported.fields.map((field) => ({ ...field, id: makeId("field") })),
        createdAt: now, updatedAt: now,
      };
      setFieldSets((current) => [next, ...current]);
      setActiveFieldSetId(next.id);
      await persistFieldSet(next);
      setNotice({ kind: "success", text: "字段集已导入并可应用到当前工作表" });
    } catch (error) {
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "字段集导入失败" });
    } finally {
      if (fieldSetInputRef.current) fieldSetInputRef.current.value = "";
    }
  };

  const displayColumnCount = Math.min(Math.max(activeSheet.colCount, 5), 30);
  const displayRowCount = Math.min(Math.max(activeSheet.rowCount, 28), 300);
  const successCount = activeFieldSet?.fields.filter((field) => !results.get(field.id)?.error).length ?? 0;

  return (
    <main className="workbench-shell" onDragOver={(event) => event.preventDefault()} onDrop={(event) => { event.preventDefault(); void importWorkbook(event.dataTransfer.files[0]); }}>
      <input ref={fileInputRef} className="visually-hidden" type="file" accept=".xlsx,.xls" onChange={(event) => void importWorkbook(event.target.files?.[0])} />
      <input ref={fieldSetInputRef} className="visually-hidden" type="file" accept=".json" onChange={(event) => void importFieldSet(event.target.files?.[0])} />

      <header className="titlebar">
        <div className="brand-mark"><TableProperties size={16} /></div>
        <div className="app-name">Excel 字段解析器</div>
        <div className="command-center"><Search size={14} /><span>{workbook.name}</span></div>
        <div className="title-actions">
          <span className="saved-state"><Check size={13} /> 本地处理</span>
          <button aria-label="切换右侧面板"><PanelRight size={16} /></button>
          <button aria-label="更多"><MoreHorizontal size={17} /></button>
        </div>
      </header>

      <section className="workspace">
        <aside className="activitybar">
          <button className={`activity ${explorerMode === "workbook" ? "active" : ""}`} aria-label="工作簿" onClick={() => setExplorerMode("workbook")}><FileSpreadsheet size={21} /></button>
          <button className={`activity ${explorerMode === "fieldsets" ? "active" : ""}`} aria-label="字段集" onClick={() => setExplorerMode("fieldsets")}><Layers3 size={21} /></button>
          <button className="activity" aria-label="公式"><Braces size={21} /></button>
          <span className="activity-spacer" />
          <button className="activity" aria-label="设置"><Settings size={20} /></button>
        </aside>

        <aside className="explorer">
          {explorerMode === "workbook" ? (
            <>
              <div className="panel-heading"><span>工作簿</span><MoreHorizontal size={15} /></div>
              <button className="import-button" disabled={isImporting} onClick={() => fileInputRef.current?.click()}><FolderOpen size={15} /> {isImporting ? "正在解析…" : "导入 Excel"}</button>
              <div className="tree-label"><ChevronDown size={14} /> <span className="truncate">{workbook.name}</span></div>
              {workbook.sheets.map((sheet) => (
                <button key={sheet.id} className={`tree-item ${sheet.id === activeSheet.id ? "selected" : ""}`} onClick={() => { setActiveSheetId(sheet.id); setSelectedCell({ row: 0, column: 0 }); }}>
                  <FileSpreadsheet size={15} /> <span className="sheet-name">{sheet.name}</span><small>{sheet.rowCount} × {sheet.colCount}</small>
                </button>
              ))}
              <div className="explorer-foot">
                <div className="eyebrow">当前字段集</div>
                <button className="fieldset-chip" onClick={() => setExplorerMode("fieldsets")}><Layers3 size={14} /> {activeFieldSet?.name}<span>v{activeFieldSet?.version}</span></button>
              </div>
            </>
          ) : (
            <>
              <div className="panel-heading"><span>字段集库</span><button className="inline-icon" aria-label="新建字段集" onClick={() => setIsFieldSetNameOpen(true)}><Plus size={15} /></button></div>
              <div className="fieldset-tools"><button onClick={() => setIsFieldSetNameOpen(true)}><CirclePlus size={14} /> 新建</button><button onClick={() => fieldSetInputRef.current?.click()}><FileJson size={14} /> 导入</button></div>
              <div className="fieldset-library">
                {fieldSets.map((fieldSet) => (
                  <button key={fieldSet.id} className={`fieldset-row ${fieldSet.id === activeFieldSet?.id ? "selected" : ""}`} onClick={() => setActiveFieldSetId(fieldSet.id)}>
                    <Layers3 size={15} /><span><strong>{fieldSet.name}</strong><small>{fieldSet.fields.length} 个字段</small></span><em>v{fieldSet.version}</em>
                  </button>
                ))}
              </div>
              {activeFieldSet && <div className="library-actions"><button onClick={duplicateFieldSet}><Copy size={14} /> 复制</button><button onClick={() => downloadFieldSet(activeFieldSet)}><Save size={14} /> 导出</button><button className="danger" onClick={deleteCurrentFieldSet}><Trash2 size={14} /> 删除</button></div>}
            </>
          )}
        </aside>

        <section className="sheet-stage">
          <div className="sheet-toolbar"><div className="cell-reference">{indexToColumn(selectedCell.column)}{selectedCell.row + 1}</div><div className="formula-bar"><FunctionSquare size={16} /><span>{selectedCellData?.formula ? `=${selectedCellData.formula}` : selectedCellData?.display ?? ""}</span></div></div>
          <div className="grid-wrap">
            <table className="excel-grid live-grid" style={{ minWidth: displayColumnCount * 112 + 42 }}>
              <thead><tr className="column-letters"><th className="corner" />{Array.from({ length: displayColumnCount }, (_, column) => <th key={column}>{indexToColumn(column)}</th>)}</tr></thead>
              <tbody>
                {Array.from({ length: displayRowCount }, (_, row) => (
                  <tr key={row}><th className="row-number">{row + 1}</th>{Array.from({ length: displayColumnCount }, (__, column) => {
                    const cell = activeSheet.cells[row]?.[column];
                    const selected = selectedCell.row === row && selectedCell.column === column;
                    return <td key={column} className={`${selected ? "active-cell" : ""} ${typeof cell?.value === "number" ? "numeric" : ""} ${cell?.error ? "error-cell" : ""}`} onClick={() => setSelectedCell({ row, column })} title={cell?.formula ? `=${cell.formula}` : cell?.error}>{cell?.display ?? ""}</td>;
                  })}</tr>
                ))}
              </tbody>
            </table>
          </div>
          <footer className="sheet-tabs">
            <button className="add-sheet" aria-label="导入 Excel" onClick={() => fileInputRef.current?.click()}><Plus size={16} /></button>
            {workbook.sheets.map((sheet) => <button key={sheet.id} className={`sheet-tab ${sheet.id === activeSheet.id ? "active" : ""}`} onClick={() => setActiveSheetId(sheet.id)}>{sheet.name}</button>)}
            <span className="sheet-status">{activeSheet.rowCount} 行 · {activeSheet.colCount} 列</span>
          </footer>
        </section>

        <aside className="variable-panel">
          <div className="variable-head">
            <div><span className="eyebrow">字段集</span><select className="fieldset-select" value={activeFieldSet?.id ?? ""} onChange={(event) => setActiveFieldSetId(event.target.value)} aria-label="选择字段集">{fieldSets.map((fieldSet) => <option key={fieldSet.id} value={fieldSet.id}>{fieldSet.name} · v{fieldSet.version}</option>)}</select></div>
            <button className="icon-button" aria-label="新建字段" onClick={openCreateField}><Plus size={17} /></button>
          </div>
          <div className="target-binding"><Link2 size={13} /><span>应用到</span><select value={boundSheet.id} onChange={(event) => setBoundSheetId(event.target.value)} aria-label="字段集目标工作表">{workbook.sheets.map((sheet) => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}</select>{boundSheet.id !== activeSheet.id && <button title="应用到当前工作表" onClick={() => setBoundSheetId(activeSheet.id)}>当前</button>}</div>
          <div className="field-list">
            {activeFieldSet?.fields.map((field) => {
              const result = results.get(field.id);
              return (
                <article key={field.id} className={`field-card ${field.type === "number" && !result?.error ? "result-card" : ""} ${result?.error ? "field-error" : ""}`}>
                  <div className="field-title"><span className={`type-pill ${field.type}`}>{field.type.toUpperCase()}</span><button className="field-name" onClick={() => openEditField(field)}>{field.name}</button><button className="field-delete" aria-label={`删除 ${field.name}`} onClick={() => void deleteField(field.id)}><Trash2 size={13} /></button></div>
                  <button className="formula-preview" onClick={() => openEditField(field)}><code>{field.formula}</code></button>
                  {result?.error ? <div className="field-error-message"><AlertCircle size={12} /> {result.error}</div>
                    : result?.value?.kind === "list" ? <div className="field-result"><span>{result.value.addresses.length} 个单元格</span><strong>{result.value.addresses.length ? `${result.value.addresses[0]}:${result.value.addresses.at(-1)}` : "空列表"}</strong></div>
                    : result?.value?.kind === "number" ? <div className="result-value">{formatNumber(result.value.value)}</div> : null}
                </article>
              );
            })}
            {activeFieldSet?.fields.length === 0 && <button className="empty-fields" onClick={openCreateField}><Braces size={22} /><strong>还没有字段</strong><span>创建第一个 List 或 Number</span></button>}
          </div>
          <button className="new-field" onClick={openCreateField}><Plus size={15} /> 新建字段</button>
          <div className="panel-note"><span className={`status-dot ${successCount !== activeFieldSet?.fields.length ? "warning" : ""}`} /> {successCount}/{activeFieldSet?.fields.length ?? 0} 个字段计算正常</div>
        </aside>
      </section>

      {notice && <div className={`toast ${notice.kind}`}><span>{notice.kind === "error" ? <AlertCircle size={15} /> : <Check size={15} />}</span>{notice.text}<button onClick={() => setNotice(null)}><X size={14} /></button></div>}

      {dialog && <div className="dialog-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) setDialog(null); }}>
        <section className="field-dialog" role="dialog" aria-modal="true" aria-labelledby="field-dialog-title">
          <header><div><span className="eyebrow">{dialog.mode === "create" ? "新建字段" : "编辑并创建新版本"}</span><h2 id="field-dialog-title">字段定义</h2></div><button aria-label="关闭" onClick={() => setDialog(null)}><X size={18} /></button></header>
          <label>字段类型<div className="segmented"><button className={draft.type === "list" ? "active" : ""} onClick={() => setDraft((current) => ({ ...current, type: "list" }))}>List</button><button className={draft.type === "number" ? "active" : ""} onClick={() => setDraft((current) => ({ ...current, type: "number" }))}>Number</button></div></label>
          <label>字段名称<input autoFocus value={draft.name} onChange={(event) => setDraft((current) => ({ ...current, name: event.target.value }))} placeholder={draft.type === "list" ? "例如 income" : "例如 total"} /></label>
          <label>计算公式<textarea value={draft.formula} onChange={(event) => setDraft((current) => ({ ...current, formula: event.target.value }))} placeholder={draft.type === "list" ? "start(C, value is number):end(C, value is number)" : "sum(income) - sum(cost)"} /></label>
          <div className="syntax-help">{draft.type === "list" ? "支持 A1:A10、start/end、filter(A:A, condition) 和 (A1,A3)" : "支持 + - * /、括号、sum、average、count、min、max 和字段引用"}</div>
          <footer><button className="secondary" onClick={() => setDialog(null)}>取消</button><button className="primary" onClick={() => void submitField()}><Save size={14} /> 保存为新版本</button></footer>
        </section>
      </div>}

      {isFieldSetNameOpen && <div className="dialog-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) setIsFieldSetNameOpen(false); }}>
        <section className="name-dialog" role="dialog" aria-modal="true" aria-label="新建字段集">
          <span className="eyebrow">新建字段集</span><h2>保存一套可复用规则</h2>
          <input autoFocus value={fieldSetName} onChange={(event) => setFieldSetName(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") void createFieldSet(); }} placeholder="例如：销售月报模板" />
          <footer><button className="secondary" onClick={() => setIsFieldSetNameOpen(false)}>取消</button><button className="primary" onClick={() => void createFieldSet()}>创建</button></footer>
        </section>
      </div>}
    </main>
  );
}
