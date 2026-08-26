"use client";

import {
  AlertCircle, ArrowLeftRight, BookOpen, Braces, Check, ChevronDown, CirclePlus, Clipboard, Copy, Download, FileJson,
  FilePlus2, FileSpreadsheet, FolderOpen, FunctionSquare, Layers3, Link2,
  MoreHorizontal, PanelRight, Pencil, Plus, Save, Search, Settings,
  Star, TableProperties, Trash2, X,
} from "lucide-react";
import {
  useDeferredValue, useEffect, useMemo, useRef, useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import {
  moveCellPosition, normalizeSelection, selectionAddress, selectionIncludes, selectionSize, selectionToTsv, wasdNavigationDelta,
  type CellSelection,
} from "./cell-selection";
import { downloadComparisonExcel } from "./comparison-export";
import type { FieldDefinition, FieldResult, FieldSet, FieldType, ParsedWorkbook } from "./domain";
import { buildFormulaCompletionUsage } from "./formula-completion-ranking";
import { compareFieldResults, type FieldComparison } from "./field-comparison";
import { orderFieldsForDisplay } from "./field-order";
import { matchFieldSetByTableName, type FieldSetNameMatch } from "./field-set-matching";
import {
  loadFieldSets, loadSavedWorkbooks, loadViewPreferences, loadWorkbookFieldSetBindings,
  loadSavedWorkbook, openLocalDataFolder, persistFieldSet, persistViewPreferences,
  persistWorkbook, persistWorkbookFieldSetBinding, removeBindingsForFieldSet,
  removeFieldSet, removeSavedWorkbook, removeWorkbookFieldSetBinding,
  type SavedWorkbookSummary, type WorkbookFieldSetBinding,
} from "./fieldset-storage";
import { columnToIndex, evaluateFieldSet, indexToColumn } from "./formula-engine";
import { isFormulaPageToggleShortcut } from "./formula-editor-shortcuts";
import FormulaEditor, { type FormulaEditorHandle } from "./FormulaEditor";
import { defaultFormulaEditorZoom, normalizeFormulaEditorZoom } from "./formula-editor-zoom";
import FormulaWiki from "./FormulaWiki";
import { createIntrinsicFields, ensureIntrinsicFields, isIntrinsicField } from "./intrinsic-fields";
import {
  diagnosticFromError, FORMULA_CONDITIONS, FORMULA_FUNCTIONS, syntaxDiagnostics,
  type FormulaEditorDiagnostic, type FormulaHelp,
} from "./formula-language";
import { sampleWorkbook, starterFieldSet } from "./sample-data";
import { defaultUiZoom, nextUiZoom, normalizeUiZoom, uiZoomCoordinate, uiZoomScale, uiZoomShortcutDirection } from "./ui-zoom";
import { parseExcelFile } from "./workbook-parser";

interface FieldDraft { name: string; type: FieldType; formula: string; remark: string; }
interface FieldDialogState { mode: "create" | "edit"; fieldId?: string; intrinsic?: boolean; }
interface DraftFormulaPreview { formula: string; result?: FieldResult; error?: string; diagnostics: FormulaEditorDiagnostic[]; }
type ExplorerMode = "workbook" | "fieldsets" | "formulas";
type ActionMenu = "app" | "workbook";
interface ViewPreferences { clickEffects: boolean; compactGrid: boolean; fillBlankGrid: boolean; zoomPercent: number; formulaEditorZoomPercent: number; }
type CursorMode = "default" | "action" | "cell" | "text";
type ContextTarget =
  | { kind: "workspace" }
  | { kind: "cell"; row: number; column: number }
  | { kind: "field"; fieldId: string };
interface ContextMenuState { x: number; y: number; target: ContextTarget; }
interface ClickPulse { id: number; x: number; y: number; button: "left" | "right"; }
const emptyDraft: FieldDraft = { name: "", type: "list", formula: "", remark: "" };
const defaultViewPreferences: ViewPreferences = { clickEffects: true, compactGrid: false, fillBlankGrid: true, zoomPercent: defaultUiZoom, formulaEditorZoomPercent: defaultFormulaEditorZoom };

function makeId(prefix: string): string { return `${prefix}-${crypto.randomUUID()}`; }
function currentTimestamp(): number { return Date.now(); }
function formatNumber(value: number | null): string {
  if (value === null) return "null";
  return new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 6 }).format(value);
}

function formatComparisonValue(value: FieldComparison["primaryOnly"][number]["value"]): string {
  if (value === null) return "空";
  if (value instanceof Date) return value.toLocaleString("zh-CN");
  return typeof value === "number" ? formatNumber(value) : String(value);
}

function cellPreview(workbookSheet: ParsedWorkbook["sheets"][number], address: string): string {
  const match = address.match(/^([A-Z]+)(\d+)$/i);
  if (!match) return "";
  const value = workbookSheet.cells[Number(match[2]) - 1]?.[columnToIndex(match[1])]?.display;
  return value === undefined || value === "" ? "空" : value;
}

function getCursorMode(target: EventTarget | null): CursorMode {
  if (!(target instanceof Element)) return "default";
  if (target.closest("input, textarea, [contenteditable='true']")) return "text";
  if (target.closest("td[data-cell-row]")) return "cell";
  if (target.closest("button, a, select, label")) return "action";
  return "default";
}

function downloadFieldSet(fieldSet: FieldSet) {
  const blob = new Blob([JSON.stringify(fieldSet, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${fieldSet.name}.fieldset.json`;
  link.click();
  URL.revokeObjectURL(url);
}

function uniqueFieldSetName(baseName: string, fieldSets: FieldSet[]): string {
  const names = new Set(fieldSets.map((fieldSet) => fieldSet.name));
  if (!names.has(baseName)) return baseName;
  let suffix = 2;
  while (names.has(`${baseName} ${suffix}`)) suffix += 1;
  return `${baseName} ${suffix}`;
}

export default function ExcelWorkbench() {
  const [workbook, setWorkbook] = useState<ParsedWorkbook>(sampleWorkbook);
  const [activeSheetId, setActiveSheetId] = useState(sampleWorkbook.sheets[0].id);
  const [boundSheetId, setBoundSheetId] = useState(sampleWorkbook.sheets[0].id);
  const [fieldSets, setFieldSets] = useState<FieldSet[]>([starterFieldSet]);
  const [activeFieldSetId, setActiveFieldSetId] = useState(starterFieldSet.id);
  const [selectedCell, setSelectedCell] = useState({ row: 0, column: 0 });
  const [cellSelection, setCellSelection] = useState<CellSelection>({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
  const [savedWorkbooks, setSavedWorkbooks] = useState<SavedWorkbookSummary[]>([]);
  const [isWorkbookIndexLoading, setIsWorkbookIndexLoading] = useState(true);
  const [workbookIndexError, setWorkbookIndexError] = useState<string | null>(null);
  const [loadingWorkbookId, setLoadingWorkbookId] = useState<string | null>(null);
  const [workbookBindings, setWorkbookBindings] = useState<WorkbookFieldSetBinding[]>([]);
  const [workbookBindingsLoaded, setWorkbookBindingsLoaded] = useState(false);
  const [comparisonWorkbookId, setComparisonWorkbookId] = useState("");
  const [comparisonWorkbook, setComparisonWorkbook] = useState<ParsedWorkbook | null>(null);
  const [comparisonSheetId, setComparisonSheetId] = useState("");
  const [comparisonDecimalPlaces, setComparisonDecimalPlaces] = useState(2);
  const [comparisonToleranceInput, setComparisonToleranceInput] = useState("1");
  const [loadingComparisonWorkbookId, setLoadingComparisonWorkbookId] = useState<string | null>(null);
  const [isWorkbookTreeExpanded, setIsWorkbookTreeExpanded] = useState(false);
  const [explorerMode, setExplorerMode] = useState<ExplorerMode>("workbook");
  const [dialog, setDialog] = useState<FieldDialogState | null>(null);
  const [isFormulaEditorPeeked, setIsFormulaEditorPeeked] = useState(false);
  const [draft, setDraft] = useState<FieldDraft>(emptyDraft);
  const [formulaContextHelp, setFormulaContextHelp] = useState<FormulaHelp | null>(null);
  const [notice, setNotice] = useState<{ kind: "error" | "success"; text: string } | null>(null);
  const [isImporting, setIsImporting] = useState(false);
  const [importProgress, setImportProgress] = useState<{ current: number; total: number } | null>(null);
  const [isFieldSetNameOpen, setIsFieldSetNameOpen] = useState(false);
  const [fieldSetName, setFieldSetName] = useState("");
  const [isFieldSetPickerOpen, setIsFieldSetPickerOpen] = useState(false);
  const [fieldSetSearch, setFieldSetSearch] = useState("");
  const [fieldSetLibrarySearch, setFieldSetLibrarySearch] = useState("");
  const [fieldSetPendingDelete, setFieldSetPendingDelete] = useState<FieldSet | null>(null);
  const [previewedListFieldId, setPreviewedListFieldId] = useState<string | null>(null);
  const [cursorMode, setCursorMode] = useState<CursorMode>("default");
  const [pressedButton, setPressedButton] = useState<"left" | "right" | null>(null);
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
  const [clickPulse, setClickPulse] = useState<ClickPulse | null>(null);
  const [actionMenu, setActionMenu] = useState<ActionMenu | null>(null);
  const [isVariablePanelOpen, setIsVariablePanelOpen] = useState(true);
  const [isSettingsOpen, setIsSettingsOpen] = useState(false);
  const [viewPreferences, setViewPreferences] = useState<ViewPreferences>(defaultViewPreferences);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const fieldSetInputRef = useRef<HTMLInputElement>(null);
  const fieldSetPickerRef = useRef<HTMLDivElement>(null);
  const fieldSetSearchInputRef = useRef<HTMLInputElement>(null);
  const cursorRef = useRef<HTMLDivElement>(null);
  const gridWrapRef = useRef<HTMLDivElement>(null);
  const gridTableRef = useRef<HTMLTableElement>(null);
  const sheetTabsRef = useRef<HTMLDivElement>(null);
  const fieldNameInputRef = useRef<HTMLInputElement>(null);
  const formulaEditorRef = useRef<FormulaEditorHandle>(null);
  const cursorModeRef = useRef<CursorMode>("default");
  const isSelectingCellsRef = useRef(false);
  const comparisonLoadRequestRef = useRef(0);
  const interfaceScale = uiZoomScale(viewPreferences.zoomPercent);

  useEffect(() => {
    let cancelled = false;
    void loadFieldSets()
      .then(async (saved) => {
        if (cancelled) return;
        if (saved.length === 0) {
          await persistFieldSet(starterFieldSet);
          return;
        }
        setFieldSets(saved);
        setActiveFieldSetId(saved[0].id);
      })
      .catch((error) => {
        if (!cancelled) setNotice({ kind: "error", text: error instanceof Error ? error.message : "读取本地字段集失败" });
      });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    let cancelled = false;
    void loadWorkbookFieldSetBindings()
      .then((bindings) => { if (!cancelled) setWorkbookBindings(bindings); })
      .catch((error) => { if (!cancelled) setNotice({ kind: "error", text: error instanceof Error ? error.message : "读取工作簿字段集绑定失败" }); })
      .finally(() => { if (!cancelled) setWorkbookBindingsLoaded(true); });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    let cancelled = false;
    void loadViewPreferences<ViewPreferences>()
      .then((saved) => {
        if (!cancelled && saved) setViewPreferences({
          ...defaultViewPreferences,
          ...saved,
          zoomPercent: normalizeUiZoom(saved.zoomPercent),
          formulaEditorZoomPercent: normalizeFormulaEditorZoom(saved.formulaEditorZoomPercent),
        });
      })
      .catch(() => { /* File storage errors are reported by the main data loaders. */ });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    let cancelled = false;
    void loadSavedWorkbooks().then((saved) => {
      if (cancelled) return;
      setSavedWorkbooks(saved);
      setWorkbookIndexError(null);
    }).catch((error) => {
      if (cancelled) return;
      const message = error instanceof Error ? error.message : "读取本机工作簿失败";
      setWorkbookIndexError(message);
      setNotice({ kind: "error", text: message });
    }).finally(() => {
      if (!cancelled) setIsWorkbookIndexLoading(false);
    });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    if (!notice) return;
    const timer = window.setTimeout(() => setNotice(null), 4200);
    return () => window.clearTimeout(timer);
  }, [notice]);

  useEffect(() => {
    const handleZoomShortcut = (event: KeyboardEvent) => {
      const direction = uiZoomShortcutDirection(event);
      if (direction === 0) return;
      event.preventDefault();
      event.stopPropagation();
      setViewPreferences((current) => {
        const zoomPercent = nextUiZoom(current.zoomPercent, direction);
        if (zoomPercent === current.zoomPercent) return current;
        const next = { ...current, zoomPercent };
        void persistViewPreferences(next).catch(() => setNotice({ kind: "error", text: "界面缩放保存到本地文件失败" }));
        return next;
      });
    };
    window.addEventListener("keydown", handleZoomShortcut, true);
    return () => window.removeEventListener("keydown", handleZoomShortcut, true);
  }, []);

  useEffect(() => {
    if (!dialog) return;
    const frame = window.requestAnimationFrame(() => {
      if (dialog.intrinsic) {
        formulaEditorRef.current?.focus();
        return;
      }
      fieldNameInputRef.current?.focus();
      fieldNameInputRef.current?.select();
    });
    return () => window.cancelAnimationFrame(frame);
  }, [dialog]);

  useEffect(() => {
    if (!dialog) return;
    const toggleFormulaPage = (event: KeyboardEvent) => {
      if (!isFormulaPageToggleShortcut(event)) return;
      event.preventDefault();
      event.stopPropagation();
      setIsFormulaEditorPeeked((current) => {
        if (current) window.requestAnimationFrame(() => formulaEditorRef.current?.focus());
        return !current;
      });
    };
    window.addEventListener("keydown", toggleFormulaPage, true);
    return () => window.removeEventListener("keydown", toggleFormulaPage, true);
  }, [dialog]);

  useEffect(() => {
    if (!dialog || !isFormulaEditorPeeked) return;
    if (document.activeElement instanceof HTMLElement) document.activeElement.blur();
  }, [dialog, isFormulaEditorPeeked]);

  useEffect(() => {
    if (!dialog) return;
    const switchFieldType = (event: KeyboardEvent) => {
      if (dialog.intrinsic) return;
      if (!event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
      const type = event.code === "Digit1" ? "list" : event.code === "Digit2" ? "number" : null;
      if (!type) return;
      event.preventDefault();
      event.stopPropagation();
      setFormulaContextHelp(null);
      setDraft((current) => current.type === type ? current : { ...current, type });
    };
    window.addEventListener("keydown", switchFieldType, true);
    return () => window.removeEventListener("keydown", switchFieldType, true);
  }, [dialog]);

  useEffect(() => {
    const releasePointer = () => {
      setPressedButton(null);
      isSelectingCellsRef.current = false;
    };
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        setContextMenu(null);
        setActionMenu(null);
        setIsSettingsOpen(false);
        setDialog(null);
        setIsFieldSetNameOpen(false);
        setIsFieldSetPickerOpen(false);
        setFieldSetPendingDelete(null);
      }
    };
    window.addEventListener("pointerup", releasePointer);
    window.addEventListener("pointercancel", releasePointer);
    window.addEventListener("blur", releasePointer);
    window.addEventListener("keydown", closeOnEscape);
    return () => {
      window.removeEventListener("pointerup", releasePointer);
      window.removeEventListener("pointercancel", releasePointer);
      window.removeEventListener("blur", releasePointer);
      window.removeEventListener("keydown", closeOnEscape);
    };
  }, []);

  useEffect(() => {
    if (!isFieldSetPickerOpen) return;
    fieldSetSearchInputRef.current?.focus();
    const closeOutside = (event: PointerEvent) => {
      if (fieldSetPickerRef.current?.contains(event.target as Node)) return;
      setIsFieldSetPickerOpen(false);
    };
    document.addEventListener("pointerdown", closeOutside);
    return () => document.removeEventListener("pointerdown", closeOutside);
  }, [isFieldSetPickerOpen]);

  useEffect(() => {
    const grid = gridWrapRef.current;
    if (!grid) return;
    const handleHorizontalWheel = (event: WheelEvent) => {
      const rawDelta = Math.abs(event.deltaX) > 0.5 ? event.deltaX : event.shiftKey ? event.deltaY : 0;
      if (rawDelta === 0) return;
      const maxScrollLeft = grid.scrollWidth - grid.clientWidth;
      if (maxScrollLeft <= 0) return;
      const multiplier = event.deltaMode === WheelEvent.DOM_DELTA_LINE ? 24
        : event.deltaMode === WheelEvent.DOM_DELTA_PAGE ? grid.clientWidth
          : 1;
      event.preventDefault();
      grid.scrollLeft = Math.max(0, Math.min(maxScrollLeft, grid.scrollLeft + rawDelta * multiplier));
    };
    grid.addEventListener("wheel", handleHorizontalWheel, { passive: false });
    return () => grid.removeEventListener("wheel", handleHorizontalWheel);
  }, []);

  useEffect(() => {
    const tabs = sheetTabsRef.current;
    if (!tabs) return;
    const frame = window.requestAnimationFrame(() => {
      const activeTab = Array.from(tabs.querySelectorAll<HTMLElement>("[data-sheet-id]"))
        .find((tab) => tab.dataset.sheetId === activeSheetId);
      if (!activeTab) return;
      const left = activeTab.offsetLeft;
      const right = left + activeTab.offsetWidth;
      if (left < tabs.scrollLeft) tabs.scrollLeft = left;
      else if (right > tabs.scrollLeft + tabs.clientWidth) tabs.scrollLeft = right - tabs.clientWidth;
    });
    return () => window.cancelAnimationFrame(frame);
  }, [activeSheetId]);

  const activeSheet = workbook.sheets.find((sheet) => sheet.id === activeSheetId) ?? workbook.sheets[0];
  const boundSheet = workbook.sheets.find((sheet) => sheet.id === boundSheetId) ?? workbook.sheets[0];
  const activeFieldSet = fieldSets.find((item) => item.id === activeFieldSetId) ?? fieldSets[0];
  const parsedComparisonTolerance = Number(comparisonToleranceInput);
  const comparisonTolerance = comparisonToleranceInput.trim() !== "" && Number.isFinite(parsedComparisonTolerance)
    ? Math.max(0, parsedComparisonTolerance)
    : 1;
  const filteredFieldSets = useMemo(() => {
    const query = fieldSetSearch.trim().normalize("NFKC").toLocaleLowerCase("zh-CN");
    if (!query) return fieldSets;
    return fieldSets.filter((fieldSet) => fieldSet.name.normalize("NFKC").toLocaleLowerCase("zh-CN").includes(query));
  }, [fieldSetSearch, fieldSets]);
  const filteredLibraryFieldSets = useMemo(() => {
    const query = fieldSetLibrarySearch.trim().normalize("NFKC").toLocaleLowerCase("zh-CN");
    if (!query) return fieldSets;
    return fieldSets.filter((fieldSet) => fieldSet.name.normalize("NFKC").toLocaleLowerCase("zh-CN").includes(query));
  }, [fieldSetLibrarySearch, fieldSets]);
  const currentWorkbookBinding = workbookBindings.find((binding) => binding.workbookId === workbook.id);
  const workbookAppliedFieldSet = fieldSets.find((fieldSet) => fieldSet.id === currentWorkbookBinding?.fieldSetId);
  const activeFieldSetAppliedToWorkbook = Boolean(activeFieldSet && currentWorkbookBinding?.fieldSetId === activeFieldSet.id);
  const boundFieldSetStillExists = Boolean(currentWorkbookBinding && fieldSets.some((fieldSet) => fieldSet.id === currentWorkbookBinding.fieldSetId));
  const boundSheetStillExists = Boolean(currentWorkbookBinding && workbook.sheets.some((sheet) => sheet.id === currentWorkbookBinding.sheetId));
  const resolvedComparisonWorkbook = comparisonWorkbookId === workbook.id ? workbook : comparisonWorkbook;
  const comparisonSheet = resolvedComparisonWorkbook?.sheets.find((sheet) => sheet.id === comparisonSheetId) ?? resolvedComparisonWorkbook?.sheets[0];
  const comparisonWorkbookBinding = workbookBindings.find((binding) => binding.workbookId === resolvedComparisonWorkbook?.id);
  const comparisonFieldSet = resolvedComparisonWorkbook?.id === workbook.id
    ? activeFieldSet
    : fieldSets.find((fieldSet) => fieldSet.id === comparisonWorkbookBinding?.fieldSetId);
  const comparisonIsSameTable = resolvedComparisonWorkbook?.id === workbook.id && comparisonSheet?.id === boundSheet.id;
  const comparisonActive = Boolean(activeFieldSet && comparisonFieldSet && comparisonSheet && !comparisonIsSameTable);

  useEffect(() => {
    if (!workbookBindingsLoaded) return;
    const fieldSetId = currentWorkbookBinding?.fieldSetId;
    const sheetId = currentWorkbookBinding?.sheetId;
    if (!fieldSetId || !sheetId) return;
    const timer = window.setTimeout(() => {
      if (boundFieldSetStillExists) {
        setActiveFieldSetId((current) => current === fieldSetId ? current : fieldSetId);
      }
      if (boundSheetStillExists) {
        setBoundSheetId((current) => current === sheetId ? current : sheetId);
        setActiveSheetId((current) => current === sheetId ? current : sheetId);
        setPreviewedListFieldId(null);
        setSelectedCell({ row: 0, column: 0 });
        setCellSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
      }
    }, 0);
    return () => window.clearTimeout(timer);
  }, [boundFieldSetStillExists, boundSheetStillExists, currentWorkbookBinding?.fieldSetId, currentWorkbookBinding?.sheetId, workbook.id, workbookBindingsLoaded]);
  const results = useMemo<Map<string, FieldResult>>(
    () => activeFieldSet && boundSheet ? evaluateFieldSet(activeFieldSet.fields, boundSheet) : new Map<string, FieldResult>(),
    [activeFieldSet, boundSheet],
  );
  const comparisonResults = useMemo<Map<string, FieldResult>>(
    () => comparisonFieldSet && comparisonSheet && !comparisonIsSameTable
      ? evaluateFieldSet(comparisonFieldSet.fields, comparisonSheet)
      : new Map<string, FieldResult>(),
    [comparisonFieldSet, comparisonIsSameTable, comparisonSheet],
  );
  const fieldComparisons = useMemo(
    () => comparisonActive && activeFieldSet && comparisonFieldSet
      ? compareFieldResults(activeFieldSet.fields, results, comparisonResults, {
        listDecimalPlaces: comparisonDecimalPlaces,
        listTolerance: comparisonTolerance,
        comparisonFields: comparisonFieldSet.fields,
      })
      : new Map<string, FieldComparison>(),
    [activeFieldSet, comparisonActive, comparisonDecimalPlaces, comparisonFieldSet, comparisonResults, comparisonTolerance, results],
  );
  const comparisonSummary = useMemo(() => {
    let equal = 0;
    let different = 0;
    let error = 0;
    for (const comparison of fieldComparisons.values()) {
      if (comparison.status === "equal") equal += 1;
      else if (comparison.status === "different") different += 1;
      else error += 1;
    }
    return { equal, different, error, total: fieldComparisons.size };
  }, [fieldComparisons]);
  const comparisonMismatchFieldsByAddress = useMemo(() => {
    const addresses = new Map<string, string[]>();
    if (!activeFieldSet) return addresses;
    const add = (address: string, fieldName: string) => {
      if (!address) return;
      const normalized = address.toUpperCase();
      addresses.set(normalized, [...(addresses.get(normalized) ?? []), fieldName]);
    };
    for (const field of activeFieldSet.fields) {
      const comparison = fieldComparisons.get(field.id);
      if (comparison?.status !== "different") continue;
      comparison.primaryOnly.forEach((item) => add(item.address, field.name));
      if (field.type === "number") {
        const directCell = field.formula.trim().match(/^([A-Z]+\d+)$/i)?.[1];
        if (directCell) add(directCell, field.name);
      }
    }
    return addresses;
  }, [activeFieldSet, fieldComparisons]);
  const comparisonMatchedFieldsByAddress = useMemo(() => {
    const addresses = new Map<string, string[]>();
    for (const comparison of fieldComparisons.values()) {
      if (comparison.fieldType !== "list" || comparison.status === "error") continue;
      for (const item of comparison.primaryMatched) {
        if (!item.address) continue;
        const normalized = item.address.toUpperCase();
        addresses.set(normalized, [...(addresses.get(normalized) ?? []), comparison.fieldName]);
      }
    }
    return addresses;
  }, [fieldComparisons]);
  const previewedListAddresses = useMemo(() => {
    if (!previewedListFieldId) return new Set<string>();
    const result = results.get(previewedListFieldId);
    return result?.value?.kind === "list" ? new Set(result.value.addresses.map((address) => address.toUpperCase())) : new Set<string>();
  }, [previewedListFieldId, results]);
  const deferredDraft = useDeferredValue(draft);
  const formulaEditorFields = useMemo(() => activeFieldSet?.fields
    .filter((field) => field.id !== dialog?.fieldId)
    .map((field) => {
      const result = results.get(field.id);
      const preview = result?.error ? `错误：${result.error}`
        : result?.value?.kind === "number" ? formatNumber(result.value.value)
          : result?.value?.kind === "list" ? `${result.value.addresses.length} 个单元格`
            : "尚未计算";
      return { name: field.name, type: field.type, formula: field.formula, remark: field.remark, preview };
    }) ?? [], [activeFieldSet, dialog?.fieldId, results]);
  const formulaColumns = useMemo(
    () => Array.from({ length: Math.max(1, boundSheet.colCount) }, (_, column) => indexToColumn(column)),
    [boundSheet.colCount],
  );
  const draftFormulaPreview = useMemo<DraftFormulaPreview | null>(() => {
    if (!dialog || !activeFieldSet) return null;
    const formula = deferredDraft.formula;
    const diagnostics = syntaxDiagnostics(formula);
    if (diagnostics.length > 0) return { formula, diagnostics, error: diagnostics[0].message };
    const requestedName = deferredDraft.name.trim();
    const validName = /^[\p{L}_][\p{L}\p{N}_]*$/u.test(requestedName);
    const previewField: FieldDefinition = {
      id: dialog.fieldId ?? "__formula_preview_field__",
      name: validName ? requestedName : "__formula_preview__",
      type: deferredDraft.type,
      formula,
      remark: deferredDraft.remark.trim(),
      intrinsic: dialog.intrinsic,
    };
    const fields = dialog.mode === "edit"
      ? activeFieldSet.fields.map((field) => field.id === dialog.fieldId ? previewField : field)
      : [...activeFieldSet.fields, previewField];
    const result = evaluateFieldSet(fields, boundSheet).get(previewField.id);
    if (result?.error) {
      return { formula, result, error: result.error, diagnostics: [diagnosticFromError(formula, result.error)] };
    }
    return { formula, result, diagnostics: [] };
  }, [activeFieldSet, boundSheet, deferredDraft, dialog]);
  const draftName = draft.name.trim();
  const draftNameError = !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(draftName)
    ? "字段名只能包含文字、数字和下划线，且不能以数字开头"
    : activeFieldSet?.fields.some((field) => field.name === draftName && field.id !== dialog?.fieldId)
      ? `字段名 ${draftName} 已存在`
      : null;
  const canSubmitDraft = Boolean(
    activeFieldSet && !draftNameError && draftFormulaPreview
    && draftFormulaPreview.formula === draft.formula && !draftFormulaPreview.error,
  );
  const selectedCellData = activeSheet.cells[selectedCell.row]?.[selectedCell.column];
  const selectedBounds = normalizeSelection(cellSelection);
  const selectedRangeAddress = selectionAddress(selectedBounds);
  const selectedRangeSize = selectionSize(selectedBounds);

  const selectSheet = (sheetId: string) => {
    if (!workbook.sheets.some((sheet) => sheet.id === sheetId)) return;
    setPreviewedListFieldId(null);
    setActiveSheetId(sheetId);
    setBoundSheetId(sheetId);
    setSelectedCell({ row: 0, column: 0 });
    setCellSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
    if (!activeFieldSetAppliedToWorkbook || !activeFieldSet) return;
    const binding: WorkbookFieldSetBinding = {
      workbookId: workbook.id,
      fieldSetId: activeFieldSet.id,
      sheetId,
      updatedAt: currentTimestamp(),
    };
    setWorkbookBindings((current) => [binding, ...current.filter((item) => item.workbookId !== workbook.id)]);
    void persistWorkbookFieldSetBinding(binding).catch(() => setNotice({ kind: "error", text: "目标工作表保存失败" }));
  };

  const clearComparison = () => {
    comparisonLoadRequestRef.current += 1;
    setComparisonWorkbookId("");
    setComparisonWorkbook(null);
    setComparisonSheetId("");
    setLoadingComparisonWorkbookId(null);
  };

  const selectComparisonWorkbook = async (workbookId: string) => {
    const requestId = comparisonLoadRequestRef.current + 1;
    comparisonLoadRequestRef.current = requestId;
    setComparisonWorkbookId(workbookId);
    if (!workbookId) {
      setComparisonWorkbook(null);
      setComparisonSheetId("");
      setLoadingComparisonWorkbookId(null);
      return;
    }
    if (workbookId === workbook.id) {
      const sheet = workbook.sheets.find((item) => item.id !== boundSheet.id) ?? workbook.sheets[0];
      setComparisonWorkbook(workbook);
      setComparisonSheetId(sheet?.id ?? "");
      setLoadingComparisonWorkbookId(null);
      return;
    }
    const summary = savedWorkbooks.find((item) => item.id === workbookId);
    if (!summary) {
      clearComparison();
      return;
    }
    setComparisonWorkbook(null);
    setComparisonSheetId("");
    setLoadingComparisonWorkbookId(workbookId);
    try {
      const record = await loadSavedWorkbook(workbookId);
      if (comparisonLoadRequestRef.current !== requestId) return;
      if (!record.workbook.sheets.length) throw new Error("对比工作簿中没有可用的工作表");
      const sameNamedSheet = record.workbook.sheets.find((sheet) => (
        sheet.name.normalize("NFKC").toLocaleLowerCase("zh-CN")
        === boundSheet.name.normalize("NFKC").toLocaleLowerCase("zh-CN")
      ));
      setComparisonWorkbook(record.workbook);
      setComparisonSheetId((sameNamedSheet ?? record.workbook.sheets[0]).id);
    } catch (error) {
      if (comparisonLoadRequestRef.current !== requestId) return;
      clearComparison();
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "加载对比工作簿失败" });
    } finally {
      if (comparisonLoadRequestRef.current === requestId) setLoadingComparisonWorkbookId(null);
    }
  };

  const exportComparison = async () => {
    if (!comparisonActive || !activeFieldSet || !comparisonFieldSet || !comparisonSheet || !resolvedComparisonWorkbook) {
      setNotice({ kind: "error", text: "请先选择可以正常对比的工作簿和工作表" });
      return;
    }
    try {
      const filename = await downloadComparisonExcel({
        currentWorkbookName: workbook.name,
        currentSheetName: boundSheet.name,
        currentSheet: boundSheet,
        currentFieldSetName: activeFieldSet.name,
        comparisonWorkbookName: resolvedComparisonWorkbook.name,
        comparisonSheetName: comparisonSheet.name,
        comparisonSheet,
        comparisonFieldSetName: comparisonFieldSet.name,
        listDecimalPlaces: comparisonDecimalPlaces,
        listTolerance: comparisonTolerance,
        fields: activeFieldSet.fields,
        comparisons: fieldComparisons,
      });
      setNotice({ kind: "success", text: `已导出 ${filename}` });
    } catch (error) {
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "导出对比结果失败" });
    }
  };

  const beginCellSelection = (event: ReactPointerEvent<HTMLTableCellElement>, row: number, column: number) => {
    if (event.button !== 0) return;
    event.preventDefault();
    setPreviewedListFieldId(null);
    const next = { row, column };
    isSelectingCellsRef.current = true;
    setSelectedCell(next);
    setCellSelection((current) => event.shiftKey ? { anchor: current.anchor, focus: next } : { anchor: next, focus: next });
  };

  const extendCellSelection = (row: number, column: number) => {
    if (!isSelectingCellsRef.current) return;
    const next = { row, column };
    setSelectedCell(next);
    setCellSelection((current) => ({ ...current, focus: next }));
  };

  const importWorkbooks = async (source?: FileList | File[]) => {
    const files = source ? Array.from(source) : [];
    if (files.length === 0 || isImporting) return;
    setIsImporting(true);
    setImportProgress({ current: 1, total: files.length });
    setNotice(null);
    const imported: SavedWorkbookSummary[] = [];
    const importedBindings: WorkbookFieldSetBinding[] = [];
    let firstWorkbook: ParsedWorkbook | null = null;
    let firstWorkbookMatch: FieldSetNameMatch | null = null;
    let bindingFailureCount = 0;
    const failures: Array<{ name: string; message: string }> = [];
    try {
      for (let index = 0; index < files.length; index += 1) {
        const file = files[index];
        setImportProgress({ current: index + 1, total: files.length });
        try {
          const parsed = await parseExcelFile(file);
          const saved = await persistWorkbook(parsed, file);
          firstWorkbook ??= parsed;
          imported.push(saved);
          const match = matchFieldSetByTableName(parsed, fieldSets);
          if (match) {
            const binding: WorkbookFieldSetBinding = {
              workbookId: parsed.id,
              fieldSetId: match.fieldSet.id,
              sheetId: match.sheet.id,
              updatedAt: Date.now(),
            };
            try {
              await persistWorkbookFieldSetBinding(binding);
              importedBindings.push(binding);
              if (firstWorkbook.id === parsed.id) firstWorkbookMatch = match;
            } catch {
              bindingFailureCount += 1;
            }
          }
        } catch (error) {
          failures.push({ name: file.name, message: error instanceof Error ? error.message : "导入失败" });
        }
      }

      if (imported.length > 0 && firstWorkbook) {
        const firstSheet = firstWorkbookMatch?.sheet ?? firstWorkbook.sheets[0];
        setPreviewedListFieldId(null);
        setIsWorkbookTreeExpanded(false);
        setWorkbook(firstWorkbook);
        setActiveSheetId(firstSheet.id);
        setBoundSheetId(firstSheet.id);
        if (firstWorkbookMatch) setActiveFieldSetId(firstWorkbookMatch.fieldSet.id);
        setSelectedCell({ row: 0, column: 0 });
        setCellSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
        setSavedWorkbooks((current) => [
          ...imported,
          ...current.filter((item) => !imported.some((saved) => saved.id === item.id)),
        ]);
        if (importedBindings.length > 0) {
          setWorkbookBindings((current) => [
            ...importedBindings,
            ...current.filter((item) => !importedBindings.some((binding) => binding.workbookId === item.workbookId)),
          ]);
        }
      }

      const sheetCount = imported.reduce((total, record) => total + (record.sheetCount ?? 0), 0);
      const matchSummary = importedBindings.length > 0 ? `，自动匹配 ${importedBindings.length} 个字段集` : "";
      const bindingFailureSummary = bindingFailureCount > 0 ? `，${bindingFailureCount} 个匹配未能保存` : "";
      if (failures.length === 0) {
        setNotice({ kind: bindingFailureCount > 0 ? "error" : "success", text: `已导入并保存 ${imported.length} 个工作簿，共 ${sheetCount} 个工作表${matchSummary}${bindingFailureSummary}` });
      } else if (imported.length > 0) {
        setNotice({ kind: "error", text: `已导入 ${imported.length} 个工作簿，${failures.length} 个失败：${failures[0].name}` });
      } else {
        setNotice({ kind: "error", text: `${failures[0]?.name ?? "Excel"}：${failures[0]?.message ?? "导入失败"}` });
      }
    } finally {
      setIsImporting(false);
      setImportProgress(null);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const openSavedWorkbook = async (summary: SavedWorkbookSummary) => {
    if (loadingWorkbookId || summary.id === workbook.id) return;
    setLoadingWorkbookId(summary.id);
    setNotice(null);
    try {
      const record = await loadSavedWorkbook(summary.id);
      const next = record.workbook;
      if (!next.sheets.length) throw new Error("工作簿中没有可用的工作表");
      setPreviewedListFieldId(null);
      setIsWorkbookTreeExpanded(false);
      setWorkbook(next);
      setActiveSheetId(next.sheets[0].id);
      setBoundSheetId(next.sheets[0].id);
      setSelectedCell({ row: 0, column: 0 });
      setCellSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
      setSavedWorkbooks((current) => current.map((item) => item.id === record.id ? {
        id: record.id,
        name: next.name,
        sheetCount: next.sheets.length,
        updatedAt: record.updatedAt,
      } : item));
      setNotice({ kind: "success", text: `已按需加载本机工作簿 ${next.name}` });
    } catch (error) {
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "读取本机工作簿失败" });
    } finally {
      setLoadingWorkbookId(null);
    }
  };

  const deleteSavedWorkbook = async (record: SavedWorkbookSummary) => {
    try {
      await Promise.all([removeSavedWorkbook(record.id), removeWorkbookFieldSetBinding(record.id)]);
      if (comparisonWorkbookId === record.id) clearComparison();
      const remaining = savedWorkbooks.filter((item) => item.id !== record.id);
      setSavedWorkbooks(remaining);
      setWorkbookBindings((current) => current.filter((binding) => binding.workbookId !== record.id));
      if (workbook.id === record.id) {
        setIsWorkbookTreeExpanded(false);
        setWorkbook(sampleWorkbook);
        setActiveSheetId(sampleWorkbook.sheets[0].id);
        setBoundSheetId(sampleWorkbook.sheets[0].id);
        setSelectedCell({ row: 0, column: 0 });
        setCellSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
      }
      setNotice({ kind: "success", text: `已从本机移除 ${record.name}` });
    } catch {
      setNotice({ kind: "error", text: "删除本机工作簿失败" });
    }
  };

  const applyActiveFieldSetToWorkbook = async () => {
    if (!activeFieldSet || !boundSheet) return;
    const binding: WorkbookFieldSetBinding = {
      workbookId: workbook.id,
      fieldSetId: activeFieldSet.id,
      sheetId: boundSheet.id,
      updatedAt: Date.now(),
    };
    try {
      await persistWorkbookFieldSetBinding(binding);
      setWorkbookBindings((current) => [binding, ...current.filter((item) => item.workbookId !== workbook.id)]);
      setNotice({ kind: "success", text: `字段集 ${activeFieldSet.name} 已应用到工作簿 ${workbook.name}` });
    } catch {
      setNotice({ kind: "error", text: "字段集与工作簿的绑定保存失败" });
    }
  };

  const saveActiveFieldSet = async (nextFields: FieldDefinition[]) => {
    if (!activeFieldSet) return;
    const updated = ensureIntrinsicFields({
      ...activeFieldSet,
      version: 1,
      fields: nextFields,
      updatedAt: Date.now(),
    });
    setFieldSets((current) => [updated, ...current.filter((fieldSet) => fieldSet.id !== updated.id)]);
    await persistFieldSet(updated);
    setNotice({ kind: "success", text: `字段集 ${updated.name} 已更新` });
  };

  const showFieldDialog = (nextDialog: FieldDialogState) => {
    setIsFormulaEditorPeeked(false);
    setDialog(nextDialog);
  };

  const openCreateField = () => {
    if (!activeFieldSet) {
      setIsFieldSetNameOpen(true);
      setNotice({ kind: "error", text: "请先创建一个字段集" });
      return;
    }
    setDraft(emptyDraft);
    setFormulaContextHelp(null);
    showFieldDialog({ mode: "create" });
  };
  const openEditField = (field: FieldDefinition) => {
    setDraft({ name: field.name, type: field.type, formula: field.formula, remark: field.remark ?? "" });
    setFormulaContextHelp(null);
    showFieldDialog({ mode: "edit", fieldId: field.id, intrinsic: isIntrinsicField(field) });
  };

  const previewListField = (field: FieldDefinition) => {
    const result = results.get(field.id);
    if (result?.error) {
      setNotice({ kind: "error", text: result.error });
      return;
    }
    if (result?.value?.kind !== "list" || result.value.addresses.length === 0) {
      setNotice({ kind: "error", text: `${field.name} 当前是空列表` });
      return;
    }
    const positions = result.value.addresses.flatMap((address) => {
      const match = address.match(/^([A-Z]+)(\d+)$/i);
      return match ? [{ row: Number(match[2]) - 1, column: columnToIndex(match[1]) }] : [];
    });
    if (positions.length === 0) return;
    const start = {
      row: Math.min(...positions.map((position) => position.row)),
      column: Math.min(...positions.map((position) => position.column)),
    };
    const end = {
      row: Math.max(...positions.map((position) => position.row)),
      column: Math.max(...positions.map((position) => position.column)),
    };
    setPreviewedListFieldId(field.id);
    setActiveSheetId(boundSheet.id);
    setSelectedCell(positions[0]);
    setCellSelection({ anchor: start, focus: end });
    window.requestAnimationFrame(() => {
      gridWrapRef.current
        ?.querySelector<HTMLElement>(`[data-cell-row="${positions[0].row}"][data-cell-column="${positions[0].column}"]`)
        ?.scrollIntoView({ block: "center", inline: "center" });
    });
  };

  const submitField = async () => {
    if (!activeFieldSet) return;
    const editedField = dialog?.mode === "edit" ? activeFieldSet.fields.find((field) => field.id === dialog.fieldId) : undefined;
    const name = dialog?.intrinsic && editedField ? editedField.name : draft.name.trim();
    const type = dialog?.intrinsic && editedField ? editedField.type : draft.type;
    const formula = draft.formula.trim();
    const remark = draft.remark.trim();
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
      ? activeFieldSet.fields.map((field) => field.id === dialog.fieldId ? { ...field, ...draft, name, type, formula, remark } : field)
      : [...activeFieldSet.fields, { id: makeId("field"), ...draft, name, type, formula, remark }];
    await saveActiveFieldSet(fields);
    setDialog(null);
  };

  const deleteField = async (fieldId: string) => {
    const field = activeFieldSet?.fields.find((item) => item.id === fieldId);
    if (field && isIntrinsicField(field)) {
      setNotice({ kind: "error", text: `${field.name} 是字段集固有字段，不能删除` });
      return;
    }
    if (previewedListFieldId === fieldId) setPreviewedListFieldId(null);
    if (activeFieldSet) await saveActiveFieldSet(activeFieldSet.fields.filter((field) => field.id !== fieldId));
  };

  const toggleFieldStar = async (field: FieldDefinition) => {
    if (!activeFieldSet) return;
    const starred = !field.starred;
    await saveActiveFieldSet(activeFieldSet.fields.map((item) => item.id === field.id ? { ...item, starred } : item));
    setNotice({ kind: "success", text: starred ? `${field.name} 已标星并置顶` : `${field.name} 已取消星标` });
  };

  const createFieldSet = async () => {
    const name = fieldSetName.trim();
    if (!name) return;
    if (fieldSets.some((fieldSet) => fieldSet.name === name)) {
      setNotice({ kind: "error", text: `字段集 ${name} 已存在` });
      return;
    }
    const now = Date.now();
    const id = makeId("fieldset");
    const fieldSet: FieldSet = { id, name, version: 1, fields: createIntrinsicFields(id), createdAt: now, updatedAt: now };
    setFieldSets((current) => [fieldSet, ...current]);
    setActiveFieldSetId(fieldSet.id);
    setFieldSetName("");
    setIsFieldSetNameOpen(false);
    await persistFieldSet(fieldSet);
    setNotice({ kind: "success", text: `字段集 ${name} 已创建` });
  };

  const duplicateFieldSet = async () => {
    if (!activeFieldSet) return;
    const now = Date.now();
    const copyName = uniqueFieldSetName(`${activeFieldSet.name} 副本`, fieldSets);
    const copy: FieldSet = {
      ...activeFieldSet,
      id: makeId("fieldset"), name: copyName, version: 1,
      fields: activeFieldSet.fields.map((field) => ({ ...field, id: makeId("field") })),
      createdAt: now, updatedAt: now,
    };
    setFieldSets((current) => [copy, ...current]);
    setActiveFieldSetId(copy.id);
    await persistFieldSet(copy);
    setNotice({ kind: "success", text: "字段集副本已创建" });
  };

  const deleteFieldSetGroup = async () => {
    if (!fieldSetPendingDelete) return;
    try {
      await Promise.all([removeFieldSet(fieldSetPendingDelete.id), removeBindingsForFieldSet(fieldSetPendingDelete.id)]);
      const remaining = fieldSets.filter((item) => item.id !== fieldSetPendingDelete.id);
      setFieldSets(remaining);
      setWorkbookBindings((current) => current.filter((binding) => binding.fieldSetId !== fieldSetPendingDelete.id));
      if (fieldSetPendingDelete.id === activeFieldSetId) setActiveFieldSetId(remaining[0]?.id ?? "");
      setNotice({ kind: "success", text: `字段集 ${fieldSetPendingDelete.name} 已删除` });
      setFieldSetPendingDelete(null);
    } catch {
      setNotice({ kind: "error", text: "字段集删除失败，请重试" });
    }
  };

  const importFieldSet = async (file?: File) => {
    if (!file) return;
    try {
      const imported = JSON.parse(await file.text()) as FieldSet;
      if (!imported.name || !Array.isArray(imported.fields)) throw new Error("不是有效的字段集文件");
      const now = Date.now();
      const importedName = uniqueFieldSetName(`${imported.name}（导入）`, fieldSets);
      const next = ensureIntrinsicFields({
        ...imported,
        id: makeId("fieldset"), name: importedName, version: 1,
        fields: imported.fields.map((field) => ({ ...field, id: makeId("field") })),
        createdAt: now, updatedAt: now,
      });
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

  const handlePointerMove = (event: ReactPointerEvent<HTMLElement>) => {
    const cursor = cursorRef.current;
    if (cursor) {
      cursor.style.left = `${uiZoomCoordinate(event.clientX, viewPreferences.zoomPercent)}px`;
      cursor.style.top = `${uiZoomCoordinate(event.clientY, viewPreferences.zoomPercent)}px`;
      cursor.dataset.visible = "true";
    }
    const nextMode = getCursorMode(event.target);
    if (nextMode !== cursorModeRef.current) {
      cursorModeRef.current = nextMode;
      setCursorMode(nextMode);
    }
  };

  const handlePointerDown = (event: ReactPointerEvent<HTMLElement>) => {
    const button = event.button === 0 ? "left" : event.button === 2 ? "right" : null;
    if (!button) return;
    setPressedButton(button);
    if (viewPreferences.clickEffects) {
      const id = Date.now();
      setClickPulse({
        id,
        x: uiZoomCoordinate(event.clientX, viewPreferences.zoomPercent),
        y: uiZoomCoordinate(event.clientY, viewPreferences.zoomPercent),
        button,
      });
      window.setTimeout(() => {
        setClickPulse((current) => current?.id === id ? null : current);
      }, 320);
    }
    const target = event.target instanceof Element ? event.target : null;
    if (button === "left" && !target?.closest(".custom-context-menu")) setContextMenu(null);
    if (button === "left" && !target?.closest(".action-popover, [data-menu-trigger]")) setActionMenu(null);
  };

  const handleContextMenu = (event: ReactMouseEvent<HTMLElement>) => {
    event.preventDefault();
    setActionMenu(null);
    const target = event.target instanceof Element ? event.target : null;
    const cellElement = target?.closest<HTMLElement>("td[data-cell-row][data-cell-column]");
    const fieldElement = target?.closest<HTMLElement>("[data-field-id]");
    let contextTarget: ContextTarget = { kind: "workspace" };
    if (cellElement) {
      const row = Number(cellElement.dataset.cellRow);
      const column = Number(cellElement.dataset.cellColumn);
      contextTarget = { kind: "cell", row, column };
      setSelectedCell({ row, column });
      if (!selectionIncludes(selectedBounds, row, column)) {
        const next = { row, column };
        setCellSelection({ anchor: next, focus: next });
      }
    } else if (fieldElement?.dataset.fieldId) {
      contextTarget = { kind: "field", fieldId: fieldElement.dataset.fieldId };
    }
    const menuWidth = 244;
    const menuHeight = contextTarget.kind === "workspace" ? 222 : 236;
    const logicalViewportWidth = window.innerWidth / interfaceScale;
    const logicalViewportHeight = window.innerHeight / interfaceScale;
    setContextMenu({
      x: Math.max(8, Math.min(uiZoomCoordinate(event.clientX, viewPreferences.zoomPercent), logicalViewportWidth - menuWidth - 8)),
      y: Math.max(8, Math.min(uiZoomCoordinate(event.clientY, viewPreferences.zoomPercent), logicalViewportHeight - menuHeight - 8)),
      target: contextTarget,
    });
  };

  const copyText = async (value: string, successText: string) => {
    try {
      await navigator.clipboard.writeText(value);
    } catch {
      const textarea = document.createElement("textarea");
      textarea.value = value;
      textarea.style.position = "fixed";
      textarea.style.opacity = "0";
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand("copy");
      textarea.remove();
    }
    setNotice({ kind: "success", text: successText });
  };

  const uniqueFieldName = (base: string) => {
    if (!activeFieldSet?.fields.some((field) => field.name === base)) return base;
    let suffix = 2;
    while (activeFieldSet.fields.some((field) => field.name === `${base}_${suffix}`)) suffix += 1;
    return `${base}_${suffix}`;
  };

  const openFieldFromCell = (type: FieldType, row: number, column: number) => {
    const address = `${indexToColumn(column)}${row + 1}`;
    setDraft({
      name: uniqueFieldName(`${type}_${address.toLowerCase()}`),
      type,
      formula: type === "list" ? `${address}:${address}` : address,
      remark: "",
    });
    showFieldDialog({ mode: "create" });
    setContextMenu(null);
  };

  const openListFromSelection = () => {
    const suffix = selectedRangeAddress.toLowerCase().replace(":", "_");
    setDraft({ name: uniqueFieldName(`list_${suffix}`), type: "list", formula: selectedRangeAddress, remark: "" });
    showFieldDialog({ mode: "create" });
    setContextMenu(null);
  };

  const openNumberFromField = (field: FieldDefinition) => {
    setDraft({
      name: uniqueFieldName(`${field.name}_result`),
      type: "number",
      formula: field.type === "list" ? `sum(${field.name})` : field.name,
      remark: field.remark ? `${field.remark}结果` : "",
    });
    showFieldDialog({ mode: "create" });
    setContextMenu(null);
  };

  const updateViewPreference = <Key extends keyof ViewPreferences,>(key: Key, value: ViewPreferences[Key]) => {
    setViewPreferences((current) => {
      const next = { ...current, [key]: value };
      void persistViewPreferences(next).catch(() => setNotice({ kind: "error", text: "界面设置保存到本地文件失败" }));
      return next;
    });
  };

  const showLocalDataFolder = async () => {
    try {
      await openLocalDataFolder();
      setNotice({ kind: "success", text: "已打开本地数据文件夹" });
    } catch (error) {
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "无法打开本地数据文件夹" });
    }
  };

  const displayColumnCount = Math.min(Math.max(activeSheet.colCount, viewPreferences.fillBlankGrid ? 5 : 1), 30);
  const displayRowCount = Math.min(Math.max(activeSheet.rowCount, viewPreferences.fillBlankGrid ? 28 : 1), 300);
  const gridContentWidth = displayColumnCount * 112 + 42;
  const revealGridCell = (row: number, column: number) => {
    window.requestAnimationFrame(() => {
      const grid = gridWrapRef.current;
      const cell = grid?.querySelector<HTMLElement>(`[data-cell-row="${row}"][data-cell-column="${column}"]`);
      if (!grid || !cell) return;
      const gridRect = grid.getBoundingClientRect();
      const cellRect = cell.getBoundingClientRect();
      const topBoundary = gridRect.top + 22 * interfaceScale;
      const bottomBoundary = gridRect.bottom - 12 * interfaceScale;
      const leftBoundary = gridRect.left + 42 * interfaceScale;
      const rightBoundary = gridRect.right - 12 * interfaceScale;
      if (cellRect.top < topBoundary) grid.scrollTop += uiZoomCoordinate(cellRect.top - topBoundary, viewPreferences.zoomPercent);
      else if (cellRect.bottom > bottomBoundary) grid.scrollTop += uiZoomCoordinate(cellRect.bottom - bottomBoundary, viewPreferences.zoomPercent);
      if (cellRect.left < leftBoundary) grid.scrollLeft += uiZoomCoordinate(cellRect.left - leftBoundary, viewPreferences.zoomPercent);
      else if (cellRect.right > rightBoundary) grid.scrollLeft += uiZoomCoordinate(cellRect.right - rightBoundary, viewPreferences.zoomPercent);
    });
  };
  const handleGridKeyDown = (event: ReactKeyboardEvent<HTMLTableElement>) => {
    if (event.ctrlKey || event.metaKey || event.altKey || event.nativeEvent.isComposing) return;
    const delta = wasdNavigationDelta(event.key);
    if (!delta) return;
    event.preventDefault();
    event.stopPropagation();
    const next = moveCellPosition(selectedCell, delta, displayRowCount, displayColumnCount);
    setPreviewedListFieldId(null);
    setSelectedCell(next);
    setCellSelection((current) => event.shiftKey ? { anchor: current.anchor, focus: next } : { anchor: next, focus: next });
    revealGridCell(next.row, next.column);
  };
  const displayFields = useMemo(() => orderFieldsForDisplay(activeFieldSet?.fields ?? []), [activeFieldSet]);
  const formulaCompletionUsage = useMemo(() => buildFormulaCompletionUsage(
    fieldSets.flatMap((fieldSet) => fieldSet.fields.map((field) => ({
      name: field.name,
      formula: field.formula,
      savedAt: fieldSet.updatedAt,
    }))),
  ), [fieldSets]);
  const currentComparisonSource = activeFieldSet && comparisonFieldSet?.name === activeFieldSet.name
    ? `${activeFieldSet.name}（${workbook.name}）`
    : activeFieldSet?.name ?? "当前字段集";
  const otherComparisonSource = comparisonFieldSet && activeFieldSet?.name === comparisonFieldSet.name
    ? `${comparisonFieldSet.name}（${resolvedComparisonWorkbook?.name ?? "对比工作簿"}）`
    : comparisonFieldSet?.name ?? "对比字段集";
  const successCount = activeFieldSet?.fields.filter((field) => !results.get(field.id)?.error).length ?? 0;
  const contextFieldId = contextMenu?.target.kind === "field" ? contextMenu.target.fieldId : undefined;
  const contextField = contextFieldId
    ? activeFieldSet?.fields.find((field) => field.id === contextFieldId)
    : undefined;
  const contextCellTarget = contextMenu?.target.kind === "cell" ? contextMenu.target : undefined;
  const contextCellData = contextCellTarget
    ? activeSheet.cells[contextCellTarget.row]?.[contextCellTarget.column]
    : undefined;
  return (
    <main
      className={`workbench-shell custom-pointer-enabled ${viewPreferences.compactGrid ? "compact-grid" : ""}`}
      style={{
        width: `${100 / interfaceScale}vw`,
        height: `${100 / interfaceScale}vh`,
        transform: `scale(${interfaceScale})`,
        transformOrigin: "top left",
      }}
      onPointerMove={handlePointerMove}
      onPointerEnter={(event) => {
        if (cursorRef.current) cursorRef.current.dataset.visible = "true";
        handlePointerMove(event);
      }}
      onPointerLeave={() => { if (cursorRef.current) cursorRef.current.dataset.visible = "false"; }}
      onPointerDown={handlePointerDown}
      onContextMenu={handleContextMenu}
      onDragOver={(event) => event.preventDefault()}
      onDrop={(event) => { event.preventDefault(); void importWorkbooks(event.dataTransfer.files); }}
    >
      <input ref={fileInputRef} className="visually-hidden" type="file" accept=".xlsx,.xls" multiple aria-label="导入一个或多个 Excel 工作簿" onChange={(event) => void importWorkbooks(event.target.files ?? undefined)} />
      <input ref={fieldSetInputRef} className="visually-hidden" type="file" accept=".json" onChange={(event) => void importFieldSet(event.target.files?.[0])} />
      <div ref={cursorRef} className={`custom-cursor mode-${cursorMode} ${pressedButton ? `pressed-${pressedButton}` : ""}`} data-visible="false" aria-hidden="true">
        <span className="cursor-cross horizontal" />
        <span className="cursor-cross vertical" />
        <span className="cursor-core" />
        <span className="cursor-ring" />
      </div>
      {clickPulse && <span key={clickPulse.id} className={`pointer-pulse ${clickPulse.button}`} style={{ left: clickPulse.x, top: clickPulse.y }} aria-hidden="true" />}

      <header className="titlebar">
        <div className="brand-mark"><TableProperties size={16} /></div>
        <div className="app-name">Excel 字段解析器</div>
        <div className="command-center"><Search size={14} /><span>{explorerMode === "formulas" ? "公式 Wiki" : workbook.name}</span></div>
        <div className="title-actions">
          <span className="saved-state"><Check size={13} /> {savedWorkbooks.some((item) => item.id === workbook.id) ? "已保存到文件" : "本地文件模式"}</span>
          {explorerMode !== "formulas" && <button className={isVariablePanelOpen ? "active" : ""} aria-label={isVariablePanelOpen ? "收起右侧字段面板" : "展开右侧字段面板"} aria-pressed={isVariablePanelOpen} onClick={() => setIsVariablePanelOpen((current) => !current)}><PanelRight size={16} /></button>}
          <button data-menu-trigger aria-label="更多操作" aria-expanded={actionMenu === "app"} onClick={() => setActionMenu((current) => current === "app" ? null : "app")}><MoreHorizontal size={17} /></button>
        </div>
      </header>

      {actionMenu === "app" && <section className="action-popover app-action-popover" aria-label="应用操作菜单">
        <span className="popover-label">应用操作</span>
        <button onClick={() => { fileInputRef.current?.click(); setActionMenu(null); }}><FolderOpen size={14} /> 批量导入 Excel</button>
        <button onClick={() => { openCreateField(); setActionMenu(null); }}><Plus size={14} /> 新建字段</button>
        <button onClick={() => { setIsFieldSetNameOpen(true); setActionMenu(null); }}><Layers3 size={14} /> 新建字段集</button>
        <div className="context-separator" />
        <button onClick={() => { setIsVariablePanelOpen((current) => !current); setActionMenu(null); }}><PanelRight size={14} /> {isVariablePanelOpen ? "收起字段面板" : "展开字段面板"}</button>
        <button onClick={() => { setIsSettingsOpen(true); setActionMenu(null); }}><Settings size={14} /> 工作台设置</button>
      </section>}

      {actionMenu === "workbook" && <section className="action-popover workbook-action-popover" aria-label="工作簿操作菜单">
        <span className="popover-label">工作簿操作</span>
        <button onClick={() => { fileInputRef.current?.click(); setActionMenu(null); }}><FolderOpen size={14} /> 批量导入工作簿</button>
        <button onClick={() => { setExplorerMode("fieldsets"); setActionMenu(null); }}><Layers3 size={14} /> 打开字段集库</button>
        <button onClick={() => { setExplorerMode("formulas"); setActionMenu(null); }}><Braces size={14} /> 打开公式 Wiki</button>
      </section>}

      <section className={`workspace ${isVariablePanelOpen ? "" : "variable-collapsed"} ${explorerMode === "formulas" ? "formula-wiki-mode" : ""}`}>
        <aside className="activitybar">
          <button className={`activity ${explorerMode === "workbook" ? "active" : ""}`} aria-label="工作簿" onClick={() => setExplorerMode("workbook")}><FileSpreadsheet size={21} /></button>
          <button className={`activity ${explorerMode === "fieldsets" ? "active" : ""}`} aria-label="字段集" onClick={() => setExplorerMode("fieldsets")}><Layers3 size={21} /></button>
          <button className={`activity ${explorerMode === "formulas" ? "active" : ""}`} aria-label="公式 Wiki" title="公式 Wiki" onClick={() => setExplorerMode("formulas")}><Braces size={21} /></button>
          <span className="activity-spacer" />
          <button className={`activity ${isSettingsOpen ? "active" : ""}`} aria-label="工作台设置" aria-pressed={isSettingsOpen} onClick={() => setIsSettingsOpen(true)}><Settings size={20} /></button>
        </aside>

        <aside className="explorer">
          {explorerMode === "workbook" ? (
            <>
              <div className="panel-heading"><span>工作簿</span><button className="inline-icon" data-menu-trigger aria-label="工作簿操作" aria-expanded={actionMenu === "workbook"} onClick={() => setActionMenu((current) => current === "workbook" ? null : "workbook")}><MoreHorizontal size={15} /></button></div>
              <button className="import-button" disabled={isImporting} onClick={() => fileInputRef.current?.click()}><FolderOpen size={15} /> {importProgress ? `正在导入 ${importProgress.current}/${importProgress.total}` : "导入 Excel（可多选）"}</button>
              <button className="tree-label workbook-tree-toggle" aria-expanded={isWorkbookTreeExpanded} aria-controls="active-workbook-sheets" onClick={() => setIsWorkbookTreeExpanded((current) => !current)}><ChevronDown className={isWorkbookTreeExpanded ? "expanded" : ""} size={14} /><span className="truncate">{workbook.name}</span><small>{workbook.sheets.length}</small></button>
              {isWorkbookTreeExpanded && <div id="active-workbook-sheets" className="workbook-sheet-tree">{workbook.sheets.map((sheet) => (
                <button key={sheet.id} className={`tree-item ${sheet.id === activeSheet.id ? "selected" : ""}`} onClick={() => selectSheet(sheet.id)}>
                  <FileSpreadsheet size={15} /> <span className="sheet-name">{sheet.name}</span><small>{sheet.rowCount} × {sheet.colCount}</small>
                </button>
              ))}</div>}
              <div className="saved-workbooks">
                <div className="saved-workbooks-label"><span>本机工作簿索引</span><small>{isWorkbookIndexLoading ? "读取中…" : `${savedWorkbooks.length} 个`}</small></div>
                {workbookIndexError ? <div className="saved-workbooks-state error"><AlertCircle size={14} /><span>{workbookIndexError}</span></div>
                  : savedWorkbooks.length === 0 ? <div className="saved-workbooks-state"><FileSpreadsheet size={14} /><span>{isWorkbookIndexLoading ? "正在读取轻量索引…" : "暂无本机工作簿"}</span></div>
                    : <div className="saved-workbooks-list">{savedWorkbooks.map((record) => <div key={record.id} className={`saved-workbook-row ${record.id === workbook.id ? "current" : ""} ${loadingWorkbookId === record.id ? "loading" : ""}`}>
                    <button className="saved-workbook-open" disabled={loadingWorkbookId !== null} onClick={() => void openSavedWorkbook(record)}><Save size={13} /><span>{record.name}</span><small>{loadingWorkbookId === record.id ? "加载中…" : record.sheetCount === null ? "点击加载" : `${record.sheetCount} 表`}</small></button>
                    <button className="saved-workbook-delete" disabled={loadingWorkbookId !== null} aria-label={`从本机移除 ${record.name}`} onClick={() => void deleteSavedWorkbook(record)}><X size={12} /></button>
                  </div>)}</div>}
              </div>
              <div className="explorer-foot">
                <div className="eyebrow">当前字段集</div>
                {activeFieldSet
                  ? <button className="fieldset-chip" onClick={() => setExplorerMode("fieldsets")}><Layers3 size={14} /> {activeFieldSet.name}</button>
                  : <button className="fieldset-chip empty" onClick={() => setIsFieldSetNameOpen(true)}><Plus size={14} /> 创建字段集</button>}
              </div>
            </>
          ) : explorerMode === "fieldsets" ? (
            <>
              <div className="panel-heading"><span>字段集库</span><button className="inline-icon" aria-label="新建字段集" onClick={() => setIsFieldSetNameOpen(true)}><Plus size={15} /></button></div>
              <div className="fieldset-tools"><button onClick={() => setIsFieldSetNameOpen(true)}><CirclePlus size={14} /> 新建</button><button onClick={() => fieldSetInputRef.current?.click()}><FileJson size={14} /> 导入</button></div>
              <div className="fieldset-library-search"><Search size={13} /><input value={fieldSetLibrarySearch} onChange={(event) => setFieldSetLibrarySearch(event.target.value)} onKeyDown={(event) => { if (event.key === "Escape") setFieldSetLibrarySearch(""); }} placeholder="搜索字段集名称" aria-label="搜索左侧字段集库" /><small>{filteredLibraryFieldSets.length}/{fieldSets.length}</small>{fieldSetLibrarySearch && <button type="button" aria-label="清除字段集搜索" title="清除搜索" onClick={() => setFieldSetLibrarySearch("")}><X size={12} /></button>}</div>
              <div className="fieldset-library">
                {filteredLibraryFieldSets.map((fieldSet) => {
                  const active = fieldSet.id === activeFieldSet?.id;
                  return <div key={fieldSet.id} className={`fieldset-group ${active ? "active" : ""}`}>
                    <div className="fieldset-group-head">
                      <button className="fieldset-group-toggle fieldset-single" aria-pressed={active} onClick={() => { setPreviewedListFieldId(null); setActiveFieldSetId(fieldSet.id); }}>
                        <Layers3 size={15} />
                        <span><strong>{fieldSet.name}</strong><small>{fieldSet.fields.length} 个字段 · {new Date(fieldSet.updatedAt).toLocaleDateString("zh-CN")}</small></span>
                      </button>
                      <button className="fieldset-group-delete" aria-label={`删除字段集 ${fieldSet.name}`} onClick={() => setFieldSetPendingDelete(fieldSet)}><Trash2 size={13} /></button>
                    </div>
                  </div>;
                })}
                {fieldSets.length === 0 && <button className="empty-fieldsets" onClick={() => setIsFieldSetNameOpen(true)}><Layers3 size={20} /><strong>还没有字段集</strong><span>新建一套可复用字段规则</span></button>}
                {fieldSets.length > 0 && filteredLibraryFieldSets.length === 0 && <div className="fieldset-search-empty"><Search size={18} /><strong>没有找到“{fieldSetLibrarySearch.trim()}”</strong><button onClick={() => setFieldSetLibrarySearch("")}>清除搜索</button></div>}
              </div>
              {activeFieldSet && <div className="library-actions"><button onClick={duplicateFieldSet}><Copy size={14} /> 复制</button><button onClick={() => downloadFieldSet(activeFieldSet)}><Save size={14} /> 导出</button><button className="danger" onClick={() => setFieldSetPendingDelete(activeFieldSet)}><Trash2 size={14} /> 删除</button></div>}
            </>
          ) : (
            <>
              <div className="panel-heading"><span>公式 Wiki</span><BookOpen size={15} /></div>
              <nav className="formula-wiki-nav" aria-label="公式 Wiki 目录">
                <span>入门</span>
                <button onClick={() => document.getElementById("formula-wiki-start")?.scrollIntoView({ behavior: "smooth" })}><BookOpen size={14} /> Wiki 首页</button>
                <button onClick={() => document.getElementById("formula-wiki-syntax")?.scrollIntoView({ behavior: "smooth" })}><Braces size={14} /> 语法基础</button>
                <button onClick={() => document.getElementById("formula-wiki-conditions")?.scrollIntoView({ behavior: "smooth" })}><FunctionSquare size={14} /> 条件速查</button>
                <span>函数</span>
                {FORMULA_FUNCTIONS.map((item) => <button key={item.name} onClick={() => document.getElementById(`wiki-function-${item.name}`)?.scrollIntoView({ behavior: "smooth", block: "start" })}><code>{item.name}()</code><small>{item.returns}</small></button>)}
              </nav>
              <div className="explorer-foot formula-foot"><button className="import-button" onClick={openCreateField}><Plus size={14} /> 新建公式字段</button></div>
            </>
          )}
        </aside>

        {explorerMode === "formulas"
          ? <FormulaWiki onBack={() => setExplorerMode("workbook")} onCreateField={openCreateField} />
          : <>
        <section className="sheet-stage">
          <div className="sheet-toolbar"><div className="cell-reference">{selectedRangeAddress}</div><div className="formula-bar"><FunctionSquare size={16} /><span>{selectedCellData?.formula ? `=${selectedCellData.formula}` : selectedCellData?.display ?? ""}</span>{selectedRangeSize > 1 && <small>{selectedRangeSize} 个单元格</small>}</div></div>
          <div ref={gridWrapRef} className="grid-wrap">
            <table ref={gridTableRef} className="excel-grid live-grid" role="grid" tabIndex={0} aria-label="Excel 表格，使用 W A S D 移动当前单元格" aria-keyshortcuts="W A S D" onKeyDown={handleGridKeyDown} style={{ minWidth: gridContentWidth }}>
              <thead><tr className="column-letters"><th className="corner" />{Array.from({ length: displayColumnCount }, (_, column) => <th key={column}>{indexToColumn(column)}</th>)}</tr></thead>
              <tbody>
                {Array.from({ length: displayRowCount }, (_, row) => (
                  <tr key={row}><th className="row-number">{row + 1}</th>{Array.from({ length: displayColumnCount }, (__, column) => {
                    const cell = activeSheet.cells[row]?.[column];
                    const selected = selectedCell.row === row && selectedCell.column === column;
                    const rangeSelected = selectionIncludes(selectedBounds, row, column);
                    const address = `${indexToColumn(column)}${row + 1}`;
                    const listPreviewed = previewedListAddresses.has(address);
                    const comparisonFields = comparisonMismatchFieldsByAddress.get(address);
                    const comparisonMatchedFields = comparisonMatchedFieldsByAddress.get(address);
                    const comparisonMatched = Boolean(comparisonMatchedFields && !comparisonFields);
                    return <td
                      key={column}
                      data-cell-row={row}
                      data-cell-column={column}
                      className={`${selected ? "active-cell" : ""} ${rangeSelected && !previewedListFieldId ? "range-selected" : ""} ${listPreviewed ? "list-previewed" : ""} ${comparisonMatched ? "comparison-matched-cell" : ""} ${comparisonFields ? "comparison-different-cell" : ""} ${rangeSelected && row === selectedBounds.startRow ? "range-top" : ""} ${rangeSelected && row === selectedBounds.endRow ? "range-bottom" : ""} ${rangeSelected && column === selectedBounds.startColumn ? "range-left" : ""} ${rangeSelected && column === selectedBounds.endColumn ? "range-right" : ""} ${typeof cell?.value === "number" ? "numeric" : ""} ${cell?.error ? "error-cell" : ""}`}
                      title={comparisonFields ? `对比不一致：${comparisonFields.join("、")}` : comparisonMatchedFields ? `List 已匹配：${comparisonMatchedFields.join("、")}` : undefined}
                      onPointerDown={(event) => { gridTableRef.current?.focus({ preventScroll: true }); beginCellSelection(event, row, column); }}
                      onPointerEnter={() => extendCellSelection(row, column)}
                      onDragStart={(event) => event.preventDefault()}
                    >{cell?.display ?? ""}</td>;
                  })}</tr>
                ))}
              </tbody>
            </table>
          </div>
          <footer className="sheet-tabs">
            <button className="add-sheet" aria-label="导入一个或多个 Excel 工作簿" onClick={() => fileInputRef.current?.click()}><Plus size={16} /></button>
            <div ref={sheetTabsRef} className="sheet-tab-scroll" aria-label="工作表标签">
              {workbook.sheets.map((sheet) => <button key={sheet.id} data-sheet-id={sheet.id} title={sheet.name} className={`sheet-tab ${sheet.id === activeSheet.id ? "active" : ""}`} onClick={() => selectSheet(sheet.id)}>{sheet.name}</button>)}
            </div>
            <span className="sheet-status">{selectedRangeSize > 1 ? `${selectedRangeAddress} · ${selectedRangeSize} 格` : `${activeSheet.rowCount} 行 · ${activeSheet.colCount} 列`}</span>
          </footer>
        </section>

        <aside className="variable-panel">
          <div className="variable-head">
            <div ref={fieldSetPickerRef} className="fieldset-picker"><span className="eyebrow">字段集</span><button className="fieldset-picker-trigger" aria-label="搜索并选择字段集" aria-haspopup="listbox" aria-expanded={isFieldSetPickerOpen} onClick={() => { setFieldSetSearch(""); setIsFieldSetPickerOpen((current) => !current); }}><strong>{activeFieldSet?.name ?? "尚未创建字段集"}</strong><ChevronDown size={15} /></button>
              {isFieldSetPickerOpen && <div className="fieldset-picker-popover"><label><Search size={14} /><input ref={fieldSetSearchInputRef} value={fieldSetSearch} onChange={(event) => setFieldSetSearch(event.target.value)} onKeyDown={(event) => {
                if (event.key === "Enter" && filteredFieldSets[0]) {
                  event.preventDefault();
                  setPreviewedListFieldId(null);
                  setActiveFieldSetId(filteredFieldSets[0].id);
                  setIsFieldSetPickerOpen(false);
                }
              }} placeholder="搜索字段集名称" aria-label="搜索字段集名称" /></label><div className="fieldset-picker-results" role="listbox" aria-label="字段集搜索结果">{filteredFieldSets.map((fieldSet) => <button key={fieldSet.id} role="option" aria-selected={fieldSet.id === activeFieldSet?.id} className={fieldSet.id === activeFieldSet?.id ? "active" : ""} onClick={() => { setPreviewedListFieldId(null); setActiveFieldSetId(fieldSet.id); setIsFieldSetPickerOpen(false); }}><Layers3 size={13} /><span><strong>{fieldSet.name}</strong><small>{fieldSet.fields.length} 个字段</small></span>{fieldSet.id === activeFieldSet?.id && <Check size={13} />}</button>)}{filteredFieldSets.length === 0 && <div className="fieldset-picker-empty"><Search size={16} /><span>没有匹配的字段集</span></div>}</div></div>}
            </div>
            <button className="icon-button" aria-label="新建字段集" title="新建字段集" onClick={() => { setIsFieldSetPickerOpen(false); setIsFieldSetNameOpen(true); }}><Plus size={17} /></button>
          </div>
          <div className={`workbook-binding-card ${activeFieldSetAppliedToWorkbook ? "applied" : ""}`}>
            <div className="workbook-binding-title"><Link2 size={13} /><span>应用到工作簿</span>{activeFieldSetAppliedToWorkbook && <em><Check size={11} /> 已绑定</em>}</div>
            <strong title={workbook.name}>{workbook.name}</strong>
            <small>{workbookAppliedFieldSet ? `当前绑定：${workbookAppliedFieldSet.name}` : "该工作簿尚未绑定字段集"}</small>
            <button disabled={!activeFieldSet || activeFieldSetAppliedToWorkbook} onClick={() => void applyActiveFieldSetToWorkbook()}>{activeFieldSetAppliedToWorkbook ? "已应用" : workbookAppliedFieldSet ? "替换应用" : "应用字段集"}</button>
          </div>
          <div className="target-binding"><span>目标表</span><select value={activeSheet.id} onChange={(event) => selectSheet(event.target.value)} aria-label="选择当前工作表并作为字段集计算目标">{workbook.sheets.map((sheet) => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}</select></div>
          <section className={`comparison-control ${comparisonActive ? "active" : ""} ${comparisonSummary.different > 0 ? "has-difference" : ""}`} aria-label="表格字段对比">
            <header><ArrowLeftRight size={13} /><strong>表格对比</strong>{comparisonActive && <span>{comparisonSummary.different > 0 ? `${comparisonSummary.different} 项差异` : "全部一致"}</span>}{comparisonWorkbookId && <button aria-label="退出表格对比" title="退出对比" onClick={clearComparison}><X size={12} /></button>}</header>
            <label><span>工作簿</span><select value={comparisonWorkbookId} disabled={loadingComparisonWorkbookId !== null} onChange={(event) => void selectComparisonWorkbook(event.target.value)} aria-label="选择对比工作簿">
              <option value="">选择对比工作簿…</option>
              <option value={workbook.id}>{workbook.name}（当前）</option>
              {resolvedComparisonWorkbook && resolvedComparisonWorkbook.id !== workbook.id && !savedWorkbooks.some((item) => item.id === resolvedComparisonWorkbook.id) && <option value={resolvedComparisonWorkbook.id}>{resolvedComparisonWorkbook.name}（已载入）</option>}
              {savedWorkbooks.filter((item) => item.id !== workbook.id).map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}
            </select></label>
            {resolvedComparisonWorkbook && <label><span>工作表</span><select value={comparisonSheet?.id ?? ""} onChange={(event) => setComparisonSheetId(event.target.value)} aria-label="选择对比工作表">{resolvedComparisonWorkbook.sheets.map((sheet) => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}</select></label>}
            <label title="List 中的数值先按所选小数位四舍五入，再进行元素匹配"><span>匹配精度</span><select value={comparisonDecimalPlaces} onChange={(event) => setComparisonDecimalPlaces(Number(event.target.value))} aria-label="选择 List 四舍五入匹配精度">{Array.from({ length: 9 }, (_, places) => <option key={places} value={places}>{places === 0 ? "整数" : `${places} 位小数`}</option>)}</select></label>
            <label title="List 数值四舍五入后，差值不超过该范围即视为匹配"><span>容许误差</span><div className="comparison-tolerance"><span>±</span><input type="number" min="0" step="any" value={comparisonToleranceInput} onChange={(event) => setComparisonToleranceInput(event.target.value)} onBlur={() => setComparisonToleranceInput(String(comparisonTolerance))} aria-label="设置 List 数值匹配容许误差" /></div></label>
            <button className="comparison-export" disabled={!comparisonActive} onClick={() => void exportComparison()} title={comparisonActive ? "导出对比概览和字段结果；每个列表字段单独成表，差异单元格附带来源整行" : "请先选择有效的对比工作表"}><Download size={12} /> 导出对比结果</button>
            {loadingComparisonWorkbookId && <div className="comparison-loading">正在按需加载对比工作簿…</div>}
            {resolvedComparisonWorkbook && comparisonIsSameTable && <div className="comparison-warning"><AlertCircle size={12} /> 请选择与当前目标表不同的工作表</div>}
            {resolvedComparisonWorkbook && resolvedComparisonWorkbook.id !== workbook.id && !comparisonFieldSet && <div className="comparison-warning"><AlertCircle size={12} /> 对比工作簿尚未绑定字段集</div>}
            {comparisonActive && <div className="comparison-summary"><span><i className="equal" />{comparisonSummary.equal} 一致</span><span><i className="different" />{comparisonSummary.different} 差异</span>{comparisonSummary.error > 0 && <span><i className="error" />{comparisonSummary.error} 无法比较</span>}</div>}
          </section>
          <div className="field-list">
            {displayFields.map((field) => {
              const result = results.get(field.id);
              const comparison = fieldComparisons.get(field.id);
              const primaryListCount = comparison?.primaryResult?.value?.kind === "list" ? comparison.primaryResult.value.values.length : 0;
              const comparisonListCount = comparison?.comparisonResult?.value?.kind === "list" ? comparison.comparisonResult.value.values.length : 0;
              const primaryNumber = comparison?.primaryResult?.value?.kind === "number" ? comparison.primaryResult.value.value : null;
              const comparisonNumber = comparison?.comparisonResult?.value?.kind === "number" ? comparison.comparisonResult.value.value : null;
              return (
                <article key={field.id} data-field-id={field.id} className={`field-card ${field.starred ? "starred" : ""} ${field.type === "number" && !result?.error ? "result-card" : ""} ${result?.error ? "field-error" : ""} ${previewedListFieldId === field.id ? "previewing-list" : ""} ${comparison ? `comparison-${comparison.status}` : ""}`}>
                  <button className="field-interaction-layer" aria-label={field.type === "list" ? `单击显示 ${field.name} 的单元格范围，双击编辑` : `双击编辑 ${field.name}`} onClick={field.type === "list" ? () => previewListField(field) : undefined} onDoubleClick={() => openEditField(field)} />
                  <div className="field-title"><span className={`type-pill ${field.type}`}>{field.type.toUpperCase()}</span><span className="field-identity"><span className="field-name">{field.name}</span>{field.remark && <small title={field.remark}>{field.remark}</small>}</span>{isIntrinsicField(field) && <span className="intrinsic-badge">固有</span>}{comparison && <span className={`comparison-badge ${comparison.status}`}>{comparison.status === "equal" ? "一致" : comparison.status === "different" ? "不同" : "异常"}</span>}<button className={`field-star ${field.starred ? "active" : ""}`} aria-label={field.starred ? `取消 ${field.name} 的星标` : `标星并置顶 ${field.name}`} aria-pressed={Boolean(field.starred)} title={field.starred ? "取消星标" : "标星并置顶"} onClick={() => void toggleFieldStar(field)} onDoubleClick={(event) => event.stopPropagation()}><Star size={13} fill={field.starred ? "currentColor" : "none"} /></button>{!isIntrinsicField(field) && <button className="field-delete" aria-label={`删除 ${field.name}`} onClick={() => void deleteField(field.id)} onDoubleClick={(event) => event.stopPropagation()}><Trash2 size={13} /></button>}</div>
                  <div className="formula-preview"><code>{field.formula}</code></div>
                  {result?.error ? <div className="field-error-message"><AlertCircle size={12} /> {result.error}</div>
                    : result?.value?.kind === "list" ? <div className="field-result"><span>{result.value.addresses.length} 个单元格</span><strong>{result.value.addresses.length ? `${result.value.addresses[0]}:${result.value.addresses.at(-1)}` : "空列表"}</strong></div>
                    : result?.value?.kind === "number" ? <div className="result-value">{formatNumber(result.value.value)}</div> : null}
                  {comparison?.status === "different" && <div className={`field-comparison-detail ${field.type}`}>
                    <header><AlertCircle size={12} /><span>与对比表不一致</span></header>
                    {field.type === "list" ? <>
                      <div className="comparison-values"><span title={currentComparisonSource}>{currentComparisonSource} <strong>{primaryListCount}</strong></span><span title={otherComparisonSource}>{otherComparisonSource} <strong>{comparisonListCount}</strong></span></div>
                      {comparison.primaryOnly.length > 0 && <small title={comparison.primaryOnly.map((item) => `${item.address}=${formatComparisonValue(item.value)}`).join("；")}>仅 {currentComparisonSource} {comparison.primaryOnly.length} 项：{comparison.primaryOnly.slice(0, 3).map((item) => formatComparisonValue(item.value)).join("、")}{comparison.primaryOnly.length > 3 ? "…" : ""}</small>}
                      {comparison.comparisonOnly.length > 0 && <small title={comparison.comparisonOnly.map((item) => `${item.address}=${formatComparisonValue(item.value)}`).join("；")}>仅 {otherComparisonSource} {comparison.comparisonOnly.length} 项：{comparison.comparisonOnly.slice(0, 3).map((item) => formatComparisonValue(item.value)).join("、")}{comparison.comparisonOnly.length > 3 ? "…" : ""}</small>}
                    </> : <>
                      <div className="comparison-values"><span title={currentComparisonSource}>{currentComparisonSource} <strong>{formatNumber(primaryNumber)}</strong></span><span title={otherComparisonSource}>{otherComparisonSource} <strong>{formatNumber(comparisonNumber)}</strong></span></div>
                      <small>差值（{currentComparisonSource} − {otherComparisonSource}）：{formatNumber(comparison.numberDelta ?? null)}</small>
                    </>}
                  </div>}
                  {comparison?.status === "error" && <div className="field-comparison-detail error"><header><AlertCircle size={12} /><span>无法比较</span></header><small>{comparison.error}</small></div>}
                </article>
              );
            })}
            {activeFieldSet?.fields.length === 0 && <button className="empty-fields" onClick={openCreateField}><Braces size={22} /><strong>还没有字段</strong><span>创建第一个 List 或 Number</span></button>}
            {!activeFieldSet && <button className="empty-fields" onClick={() => setIsFieldSetNameOpen(true)}><Layers3 size={22} /><strong>还没有字段集</strong><span>先创建字段集，再添加字段</span></button>}
          </div>
          <button className="new-field" onClick={activeFieldSet ? openCreateField : () => setIsFieldSetNameOpen(true)}><Plus size={15} /> {activeFieldSet ? "新建字段" : "新建字段集"}</button>
          <div className="panel-note"><span className={`status-dot ${comparisonActive && comparisonSummary.different > 0 || activeFieldSet && successCount !== activeFieldSet.fields.length ? "warning" : ""}`} /> {comparisonActive ? `${comparisonSummary.equal}/${comparisonSummary.total} 个字段一致，${comparisonSummary.different} 个不同` : activeFieldSet ? `${successCount}/${activeFieldSet.fields.length} 个字段计算正常` : "等待创建字段集"}</div>
        </aside>
          </>}
      </section>

      {notice && <div className={`toast ${notice.kind}`}><span>{notice.kind === "error" ? <AlertCircle size={15} /> : <Check size={15} />}</span>{notice.text}<button onClick={() => setNotice(null)}><X size={14} /></button></div>}

      {contextMenu && <menu
        className="custom-context-menu"
        aria-label="自定义右键菜单"
        style={{ left: contextMenu.x, top: contextMenu.y }}
        onContextMenu={(event) => { event.preventDefault(); event.stopPropagation(); }}
      >
        <header>
          <span>{contextMenu.target.kind === "cell" ? "单元格" : contextMenu.target.kind === "field" ? "字段" : "工作台"}</span>
          <strong>{contextMenu.target.kind === "cell" ? selectedRangeAddress : contextField?.name ?? workbook.name}</strong>
        </header>
        <div className="context-menu-items">
          {contextMenu.target.kind === "cell" && <>
            <button role="menuitem" onClick={() => {
              const content = selectedRangeSize > 1
                ? selectionToTsv(activeSheet, selectedBounds)
                : contextCellData?.formula ? `=${contextCellData.formula}` : contextCellData?.display ?? "";
              void copyText(content, `已复制 ${selectedRangeAddress} 的内容`);
              setContextMenu(null);
            }}><Clipboard size={14} /><span>{selectedRangeSize > 1 ? "复制选区内容" : "复制单元格内容"}</span><kbd>Ctrl+C</kbd></button>
            <button role="menuitem" onClick={() => {
              void copyText(selectedRangeAddress, `已复制地址 ${selectedRangeAddress}`);
              setContextMenu(null);
            }}><Copy size={14} /><span>复制选区地址</span></button>
            <div className="context-separator" />
            <button role="menuitem" onClick={openListFromSelection}><FilePlus2 size={14} /><span>从当前选区新建 List</span></button>
            <button role="menuitem" onClick={() => { if (contextCellTarget) openFieldFromCell("number", contextCellTarget.row, contextCellTarget.column); }}><FunctionSquare size={14} /><span>从此单元格新建 Number</span></button>
          </>}

          {contextMenu.target.kind === "field" && contextField && <>
            <button role="menuitem" onClick={() => { openEditField(contextField); setContextMenu(null); }}><Pencil size={14} /><span>编辑字段</span></button>
            <button role="menuitem" onClick={() => { void toggleFieldStar(contextField); setContextMenu(null); }}><Star size={14} fill={contextField.starred ? "currentColor" : "none"} /><span>{contextField.starred ? "取消星标" : "标星并置顶"}</span></button>
            <button role="menuitem" onClick={() => { void copyText(contextField.formula, `已复制 ${contextField.name} 的公式`); setContextMenu(null); }}><Clipboard size={14} /><span>复制计算公式</span></button>
            <button role="menuitem" onClick={() => openNumberFromField(contextField)}><FunctionSquare size={14} /><span>基于此字段新建 Number</span></button>
            <div className="context-separator" />
            {!isIntrinsicField(contextField) && <button className="danger" role="menuitem" onClick={() => { void deleteField(contextField.id); setContextMenu(null); }}><Trash2 size={14} /><span>删除字段</span></button>}
          </>}

          {contextMenu.target.kind === "workspace" && <>
            <button role="menuitem" onClick={() => { fileInputRef.current?.click(); setContextMenu(null); }}><FolderOpen size={14} /><span>批量导入 Excel</span></button>
            <button role="menuitem" onClick={() => { openCreateField(); setContextMenu(null); }}><Plus size={14} /><span>新建字段</span></button>
            <div className="context-separator" />
            <button role="menuitem" onClick={() => { setIsFieldSetNameOpen(true); setContextMenu(null); }}><Layers3 size={14} /><span>新建字段集</span></button>
            <button role="menuitem" onClick={() => { setExplorerMode("fieldsets"); setContextMenu(null); }}><Braces size={14} /><span>打开字段集库</span></button>
          </>}
        </div>
        <footer><span>ESC 关闭</span><span className="mouse-hint"><i /> 自定义右键</span></footer>
      </menu>}

      {fieldSetPendingDelete && <div className="dialog-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) setFieldSetPendingDelete(null); }}>
        <section className="fieldset-delete-dialog" role="alertdialog" aria-modal="true" aria-labelledby="fieldset-delete-title" aria-describedby="fieldset-delete-description">
          <div className="delete-dialog-icon"><Trash2 size={20} /></div>
          <div><span className="eyebrow">删除字段集</span><h2 id="fieldset-delete-title">删除“{fieldSetPendingDelete.name}”？</h2></div>
          <p id="fieldset-delete-description">该字段集会从本机删除，操作无法撤销。工作簿和其他字段集不会受到影响。</p>
          <footer><button className="secondary" onClick={() => setFieldSetPendingDelete(null)}>取消</button><button className="danger-primary" onClick={() => void deleteFieldSetGroup()}><Trash2 size={14} /> 确认删除</button></footer>
        </section>
      </div>}

      {isSettingsOpen && <div className="dialog-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) setIsSettingsOpen(false); }}>
        <section className="settings-dialog" role="dialog" aria-modal="true" aria-labelledby="settings-dialog-title">
          <header><div><span className="eyebrow">本机偏好</span><h2 id="settings-dialog-title">工作台设置</h2></div><button aria-label="关闭设置" onClick={() => setIsSettingsOpen(false)}><X size={18} /></button></header>
          <div className="settings-list">
            <div className="settings-zoom">
              <span><strong>界面缩放</strong><small>Alt + + 放大，Alt + - 缩小</small></span>
              <div className="settings-zoom-control">
                <button aria-label="缩小界面" disabled={viewPreferences.zoomPercent <= 70} onClick={() => updateViewPreference("zoomPercent", nextUiZoom(viewPreferences.zoomPercent, -1))}>−</button>
                <output aria-label="当前界面缩放比例">{viewPreferences.zoomPercent}%</output>
                <button aria-label="放大界面" disabled={viewPreferences.zoomPercent >= 150} onClick={() => updateViewPreference("zoomPercent", nextUiZoom(viewPreferences.zoomPercent, 1))}>＋</button>
              </div>
            </div>
            <button role="switch" aria-checked={viewPreferences.clickEffects} onClick={() => updateViewPreference("clickEffects", !viewPreferences.clickEffects)}>
              <span><strong>左右键点击反馈</strong><small>显示蓝色左键与橙色右键波纹</small></span><i className={viewPreferences.clickEffects ? "on" : ""}><em /></i>
            </button>
            <button role="switch" aria-checked={viewPreferences.compactGrid} onClick={() => updateViewPreference("compactGrid", !viewPreferences.compactGrid)}>
              <span><strong>紧凑单元格</strong><small>缩小表格行高，显示更多数据</small></span><i className={viewPreferences.compactGrid ? "on" : ""}><em /></i>
            </button>
            <button role="switch" aria-checked={viewPreferences.fillBlankGrid} onClick={() => updateViewPreference("fillBlankGrid", !viewPreferences.fillBlankGrid)}>
              <span><strong>补齐空白网格</strong><small>数据较少时仍显示完整 Excel 工作区</small></span><i className={viewPreferences.fillBlankGrid ? "on" : ""}><em /></i>
            </button>
          </div>
          <div className="settings-note"><Check size={14} /> 工作簿、字段集和设置直接保存在项目的“本地数据”文件夹。</div>
          <footer><button className="secondary" onClick={() => void showLocalDataFolder()}><FolderOpen size={14} /> 打开数据文件夹</button><button className="secondary" onClick={() => {
            setViewPreferences(defaultViewPreferences);
            void persistViewPreferences(defaultViewPreferences).catch(() => setNotice({ kind: "error", text: "默认设置保存失败" }));
          }}>恢复默认</button><button className="primary" onClick={() => setIsSettingsOpen(false)}>完成</button></footer>
        </section>
      </div>}

      {dialog && <>
        <div className={`formula-screen ${isFormulaEditorPeeked ? "peeked" : ""}`} aria-hidden={isFormulaEditorPeeked}>
        <section className="field-dialog formula-dialog formula-dialog-fullscreen" role="dialog" aria-modal="true" aria-labelledby="field-dialog-title">
          <header><div><span className="eyebrow">{dialog.mode === "create" ? "新建字段" : "编辑字段"}</span><h2 id="field-dialog-title">公式编辑器</h2></div><div className="formula-screen-header-actions"><span><kbd>·</kbd> 暂看主页面</span><button aria-label="关闭" onClick={() => setDialog(null)}><X size={18} /></button></div></header>

          <div className="formula-dialog-meta">
            <div className="field-type-control"><span>字段类型{dialog.intrinsic && <small>（固有字段固定）</small>}</span><div className="segmented" role="group" aria-label="字段类型"><button disabled={dialog.intrinsic} aria-keyshortcuts="Alt+1" title={dialog.intrinsic ? "固有字段类型不可修改" : "切换为 List（Alt+1）"} className={draft.type === "list" ? "active" : ""} onClick={() => { setFormulaContextHelp(null); setDraft((current) => ({ ...current, type: "list" })); }}><span>List</span><kbd>Alt+1</kbd></button><button disabled={dialog.intrinsic} aria-keyshortcuts="Alt+2" title={dialog.intrinsic ? "固有字段类型不可修改" : "切换为 Number（Alt+2）"} className={draft.type === "number" ? "active" : ""} onClick={() => { setFormulaContextHelp(null); setDraft((current) => ({ ...current, type: "number" })); }}><span>Number</span><kbd>Alt+2</kbd></button></div></div>
            <label>字段名称<input ref={fieldNameInputRef} disabled={dialog.intrinsic} aria-keyshortcuts="Control+S Meta+S" value={draft.name} onChange={(event) => setDraft((current) => ({ ...current, name: event.target.value }))} onKeyDown={(event) => {
              if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
                event.preventDefault();
                event.stopPropagation();
                if (canSubmitDraft) void submitField();
                return;
              }
              if (event.key === "Enter") {
                event.preventDefault();
                formulaEditorRef.current?.focus();
              }
            }} placeholder={draft.type === "list" ? "例如 income" : "例如 total"} />{draftNameError && <small className="field-name-error"><AlertCircle size={12} /> {draftNameError}</small>}</label>
            <label>备注名{dialog.intrinsic ? "（固有字段固定）" : "（选填）"}<input disabled={dialog.intrinsic} aria-keyshortcuts="Control+S Meta+S" value={draft.remark} onChange={(event) => setDraft((current) => ({ ...current, remark: event.target.value }))} onKeyDown={(event) => {
              if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
                event.preventDefault();
                event.stopPropagation();
                if (canSubmitDraft) void submitField();
              }
            }} placeholder="例如：金期初额" maxLength={80} /><small className="field-remark-hint">{dialog.intrinsic ? "系统标准备注，不可修改" : "用于界面说明，不参与公式引用"}</small></label>
          </div>

          <div className="formula-workspace">
            <div className="formula-editor-column">
              <div className="formula-editor-heading">
                <span>计算公式</span>
                <div className="formula-editor-heading-actions">
                  <small title={boundSheet.name}>{boundSheet.name}</small>
                  <button type="button" title="查找全部（Ctrl+F）" aria-label="在公式中查找" onClick={() => formulaEditorRef.current?.openFind()}><Search size={12} /> 查找</button>
                  <button type="button" title="查找并替换（Ctrl+H）" aria-label="在公式中查找并替换" onClick={() => formulaEditorRef.current?.openReplace()}><Pencil size={12} /> 替换</button>
                </div>
              </div>
              <FormulaEditor
                ref={formulaEditorRef}
                value={draft.formula}
                fieldType={draft.type}
                fields={formulaEditorFields}
                columns={formulaColumns}
                diagnostics={draftFormulaPreview?.diagnostics ?? []}
                completionUsage={formulaCompletionUsage}
                zoomPercent={viewPreferences.formulaEditorZoomPercent}
                onChange={(formula) => setDraft((current) => ({ ...current, formula }))}
                onSave={() => { if (canSubmitDraft) void submitField(); }}
                onZoomChange={(zoomPercent) => updateViewPreference("formulaEditorZoomPercent", zoomPercent)}
                onContextHelpChange={setFormulaContextHelp}
              />
            </div>
            <aside className="formula-help-panel" aria-label="公式帮助">
              <div className="formula-help-title"><Braces size={14} /> 公式帮助</div>
              {formulaContextHelp ? <>
                <code>{formulaContextHelp.signature}</code>
                <strong>{formulaContextHelp.description}</strong>
                <p>{formulaContextHelp.detail}</p>
                <span>返回 <em>{formulaContextHelp.returns}</em></span>
              </> : <>
                <strong>{draft.type === "list" ? "创建单元格列表" : "计算数值结果"}</strong>
                <p>{draft.type === "list" ? "输入函数、列名或单元格地址时会自动提示。start/end 的第三个正整数参数指定正数或倒数第几个匹配项。" : "输入函数或字段名时会自动补全。直接引用空白单元格按 0 计算；单元素 List 可自动转为 Number，空列表或多元素 List 需要先聚合。"}</p>
                <div className="formula-help-functions">{FORMULA_FUNCTIONS.filter((item) => item.availableFor.includes(draft.type) || (draft.type === "number" && (item.invocation === "list-method" || item.invocation === "function-and-list-method"))).map((item) => <button key={item.name} onClick={() => setFormulaContextHelp(item)}><code>{item.name}()</code><span>{item.description}</span></button>)}</div>
                {draft.type === "list" && <div className="condition-hints"><small>可用条件</small>{FORMULA_CONDITIONS.slice(0, 4).map((condition) => <code key={condition.label}>{condition.label}</code>)}<code>row.A / row.B / ...</code><code>and / or / not</code></div>}
              </>}
            </aside>
          </div>

          <section className={`formula-live-preview ${draftFormulaPreview?.error ? "has-error" : ""}`} aria-live="polite">
            <div className="preview-heading"><span><FunctionSquare size={14} /> 实时预览</span><small>{deferredDraft.formula !== draft.formula ? "计算中…" : `基于 ${boundSheet.name}`}</small></div>
            {draftFormulaPreview?.error ? <div className="preview-error"><AlertCircle size={15} /><span>{draftFormulaPreview.error}</span></div>
              : draftFormulaPreview?.result?.value?.kind === "number" ? <div className="preview-number"><span className="type-pill number">NUMBER</span><strong>{formatNumber(draftFormulaPreview.result.value.value)}</strong></div>
                : draftFormulaPreview?.result?.value?.kind === "list" ? <div className="preview-list">
                  <div><span className="type-pill list">LIST</span><strong>{draftFormulaPreview.result.value.addresses.length} 个单元格</strong><small>{draftFormulaPreview.result.value.addresses.length ? `${draftFormulaPreview.result.value.addresses[0]}:${draftFormulaPreview.result.value.addresses.at(-1)}` : "空列表"}</small></div>
                  {draftFormulaPreview.result.value.addresses.length > 0 && <div className="preview-cell-list">{draftFormulaPreview.result.value.addresses.slice(0, 6).map((address) => <span key={address}><code>{address}</code><em>{cellPreview(boundSheet, address)}</em></span>)}</div>}
                </div>
                  : <div className="preview-empty">输入公式后将在这里显示结果</div>}
          </section>

          <footer><span className="dialog-save-note">Ctrl+S 保存并更新当前字段集</span><button className="secondary" onClick={() => setDialog(null)}>取消</button><button className="primary" disabled={!canSubmitDraft} onClick={() => void submitField()}><Save size={14} /> 保存字段</button></footer>
        </section>
        </div>
        {isFormulaEditorPeeked && <button className="formula-peek-return" onClick={() => { setIsFormulaEditorPeeked(false); window.requestAnimationFrame(() => formulaEditorRef.current?.focus()); }}><kbd>·</kbd><span>正在查看主页面</span><small>再按 · 返回公式编辑器</small></button>}
      </>}

      {isFieldSetNameOpen && <div className="dialog-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) setIsFieldSetNameOpen(false); }}>
        <section className="name-dialog" role="dialog" aria-modal="true" aria-label="新建字段集">
          <span className="eyebrow">新建字段集</span><h2>保存一套可复用规则</h2>
          <input value={fieldSetName} onChange={(event) => setFieldSetName(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") void createFieldSet(); }} placeholder="例如：销售月报模板" />
          <footer><button className="secondary" onClick={() => setIsFieldSetNameOpen(false)}>取消</button><button className="primary" onClick={() => void createFieldSet()}>创建</button></footer>
        </section>
      </div>}
    </main>
  );
}
