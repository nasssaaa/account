"use client";

import {
  AlertCircle, ArrowLeftRight, CheckCircle2, Download, FileSpreadsheet, FolderOpen, Layers3,
  LoaderCircle, RotateCcw, ShieldCheck, Sparkles, Table2,
} from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { buildBalanceCurve, sampleBalanceCurve, type BalanceCurveData } from "./balance-chart";
import { downloadComparisonExcel } from "./comparison-export";
import type { CellPrimitive, FieldDefinition, FieldSet, ParsedSheet, ParsedWorkbook } from "./domain";
import { compareFieldResults, type FieldComparison } from "./field-comparison";
import { orderFieldsForDisplay } from "./field-order";
import { matchFieldSetByTableName } from "./field-set-matching";
import { loadPublicFieldSets } from "./fieldset-storage";
import { evaluateFieldSet, indexToColumn } from "./formula-engine";
import { intrinsicFieldsForComparison } from "./intrinsic-fields";
import { defaultUiZoom, nextUiZoom, uiZoomScale, uiZoomShortcutDirection } from "./ui-zoom";
import { parseExcelFile } from "./workbook-parser";

interface SideSelection {
  workbookId: string;
  fieldSetId: string;
  sheetId: string;
  automatic: boolean;
  source?: "workbook" | "sheet";
}

interface ComparisonEntry {
  field: FieldDefinition;
  comparison?: FieldComparison;
}

interface PreviewMarks {
  matched: Set<string>;
  different: Set<string>;
}

function automaticSelection(workbook: ParsedWorkbook, fieldSets: readonly FieldSet[], fallbackFieldSetId: string): SideSelection {
  const match = matchFieldSetByTableName(workbook, fieldSets);
  return match ? {
    workbookId: workbook.id,
    fieldSetId: match.fieldSet.id,
    sheetId: match.sheet.id,
    automatic: true,
    source: match.source,
  } : {
    workbookId: workbook.id,
    fieldSetId: fieldSets.some((item) => item.id === fallbackFieldSetId) ? fallbackFieldSetId : fieldSets[0]?.id ?? "",
    sheetId: workbook.sheets[0]?.id ?? "",
    automatic: false,
  };
}

function emptySelection(): SideSelection {
  return { workbookId: "", fieldSetId: "", sheetId: "", automatic: false };
}

function formatNumber(value: number | null | undefined, maximumFractionDigits = 6): string {
  if (value === null || value === undefined) return "—";
  return new Intl.NumberFormat("zh-CN", { maximumFractionDigits }).format(value);
}

function formatCompactNumber(value: number): string {
  return new Intl.NumberFormat("zh-CN", { notation: "compact", maximumFractionDigits: 2 }).format(value);
}

function formatDifferenceValue(value: CellPrimitive): string {
  if (value === null || value === "") return "空";
  if (value instanceof Date) return value.toLocaleDateString("zh-CN");
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return formatNumber(value);
  return value;
}

function comparisonStatusText(status: FieldComparison["status"] | undefined): string {
  if (status === "equal") return "一致";
  if (status === "different") return "不同";
  return "无法比较";
}

function comparisonStatusOrder(status: FieldComparison["status"] | undefined): number {
  if (status === "different") return 0;
  if (status === "error" || status === undefined) return 1;
  return 2;
}

function buildPreviewMarks(comparisons: ReadonlyMap<string, FieldComparison>, side: "primary" | "comparison"): PreviewMarks {
  const matched = new Set<string>();
  const different = new Set<string>();
  for (const comparison of comparisons.values()) {
    if (comparison.fieldType !== "list") continue;
    for (const match of comparison.listMatches) matched.add(side === "primary" ? match.primary.address : match.comparison.address);
    for (const item of side === "primary" ? comparison.primaryOnly : comparison.comparisonOnly) different.add(item.address);
  }
  return { matched, different };
}

function WorkbookPreview({ label, workbook, sheet, marks }: { label: string; workbook: ParsedWorkbook; sheet: ParsedSheet; marks: PreviewMarks }) {
  const columnCount = Math.min(sheet.colCount, 20);
  const rows = sheet.cells.slice(0, 60);
  return <section className="user-preview-card">
    <header><span>{label}</span><strong title={workbook.name}>{workbook.name}</strong><small>{sheet.name} · {sheet.rowCount} 行 × {sheet.colCount} 列</small></header>
    <div className="user-table-wrap"><table><thead><tr><th aria-label="行号" />{Array.from({ length: columnCount }, (_, column) => <th key={column}>{indexToColumn(column)}</th>)}</tr></thead><tbody>{rows.map((row, rowIndex) => <tr key={rowIndex}><th>{rowIndex + 1}</th>{Array.from({ length: columnCount }, (_, column) => {
      const cell = row[column];
      const address = `${indexToColumn(column)}${rowIndex + 1}`;
      const stateClass = marks.different.has(address) ? "comparison-different" : marks.matched.has(address) ? "comparison-matched" : "";
      return <td key={column} title={stateClass ? `${address}：${stateClass === "comparison-matched" ? "已匹配" : `仅${label}存在`}` : undefined} className={`${typeof cell?.value === "number" ? "numeric" : ""} ${stateClass}`}>{cell?.display ?? ""}</td>;
    })}</tr>)}</tbody></table></div>
  </section>;
}

function smoothLinePath(points: Array<{ x: number; y: number }>): string {
  if (points.length === 0) return "";
  if (points.length === 1) return `M ${points[0].x} ${points[0].y}`;
  let path = `M ${points[0].x} ${points[0].y}`;
  for (let index = 0; index < points.length - 1; index += 1) {
    const previous = points[index - 1] ?? points[index];
    const current = points[index];
    const next = points[index + 1];
    const afterNext = points[index + 2] ?? next;
    const control1 = { x: current.x + (next.x - previous.x) / 6, y: current.y + (next.y - previous.y) / 6 };
    const control2 = { x: next.x - (afterNext.x - current.x) / 6, y: next.y - (afterNext.y - current.y) / 6 };
    path += ` C ${control1.x} ${control1.y}, ${control2.x} ${control2.y}, ${next.x} ${next.y}`;
  }
  return path;
}

function BalanceComparisonChart({
  kind,
  primary,
  comparison,
  decimalPlaces,
}: {
  kind: "gold" | "money";
  primary: BalanceCurveData;
  comparison: BalanceCurveData;
  decimalPlaces: number;
}) {
  const width = 1160;
  const height = 440;
  const plot = { left: 82, right: 30, top: 36, bottom: 68 };
  const series = [
    { key: "primary", label: "本表", color: "#48aee8", data: primary },
    { key: "comparison", label: "对方表", color: "#e5a260", data: comparison },
  ];
  const allPoints = series.flatMap((item) => item.data.points);
  const rawYMinimum = Math.min(...allPoints.map((point) => point.balance));
  const rawYMaximum = Math.max(...allPoints.map((point) => point.balance));
  const yPadding = rawYMinimum === rawYMaximum ? Math.max(1, Math.abs(rawYMinimum) * 0.08) : (rawYMaximum - rawYMinimum) * 0.08;
  const maximumStep = Math.max(1, ...allPoints.map((point) => point.step));
  const yMinimum = rawYMinimum - yPadding;
  const yMaximum = rawYMaximum + yPadding;
  const yRange = yMaximum - yMinimum || 1;
  const project = (point: { step: number; balance: number }) => ({
    x: plot.left + point.step / maximumStep * (width - plot.left - plot.right),
    y: plot.top + (yMaximum - point.balance) / yRange * (height - plot.top - plot.bottom),
  });
  const yTicks = Array.from({ length: 6 }, (_, index) => index / 5);
  const xTicks = maximumStep <= 6
    ? Array.from({ length: maximumStep + 1 }, (_, index) => index)
    : Array.from(new Set(Array.from({ length: 6 }, (_, index) => Math.round(index * maximumStep / 5))));
  const plotBottom = height - plot.bottom;
  const renderedSeries = series.map((item) => {
    const sampled = sampleBalanceCurve(item.data.points, 220);
    const projected = sampled.map(project);
    const linePath = smoothLinePath(projected);
    return {
      ...item,
      sampled,
      projected,
      linePath,
      areaPath: projected.length === 0
        ? ""
        : `${linePath} L ${projected.at(-1)?.x ?? plot.left} ${plotBottom} L ${projected[0].x} ${plotBottom} Z`,
    };
  });
  const primaryAreaPath = renderedSeries.find((item) => item.key === "primary")?.areaPath ?? "";
  const comparisonAreaPath = renderedSeries.find((item) => item.key === "comparison")?.areaPath ?? "";
  return <article className={`user-balance-chart ${kind}`} aria-label={`${kind === "gold" ? "金" : "款"}余额走势`}>
    <header>
      <div><strong>{kind === "gold" ? "金余额走势" : "款余额走势"}</strong><small>List 数值从大到小累计</small></div>
      <div className="user-chart-legend">
        {series.map((item) => <span key={item.key}><i style={{ background: item.color }} /><em>{item.label}</em><strong>期末 {formatNumber(item.data.declaredEndBalance ?? item.data.endBalance, decimalPlaces)}</strong><small>{item.data.itemCount} 项</small></span>)}
        <span className="overlap"><i /><em>重叠区域</em><strong>绿色渐变</strong><small>两块填充的交叠部分</small></span>
      </div>
    </header>
    <div className="user-chart-canvas">
      <svg viewBox={`0 0 ${width} ${height}`} role="img" aria-label={`${kind === "gold" ? "金" : "款"}累计发生额与余额双折线图`}>
        <defs>
          {series.map((item) => <linearGradient key={item.key} id={`${kind}-${item.key}-area-gradient`} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={item.color} stopOpacity="0.34" />
            <stop offset="62%" stopColor={item.color} stopOpacity="0.11" />
            <stop offset="100%" stopColor={item.color} stopOpacity="0" />
          </linearGradient>)}
          <clipPath id={`${kind}-chart-plot`}>
            <rect x={plot.left} y={plot.top} width={width - plot.left - plot.right} height={height - plot.top - plot.bottom} />
          </clipPath>
          <clipPath id={`${kind}-comparison-area`}>
            <path d={comparisonAreaPath} />
          </clipPath>
          <linearGradient id={`${kind}-overlap-area-gradient`} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor="#65dca5" stopOpacity="0.58" />
            <stop offset="62%" stopColor="#49b986" stopOpacity="0.28" />
            <stop offset="100%" stopColor="#49b986" stopOpacity="0.04" />
          </linearGradient>
        </defs>
        {yTicks.map((ratio) => {
          const y = plot.top + ratio * (height - plot.top - plot.bottom);
          const value = yMaximum - ratio * yRange;
          return <g key={`y-${ratio}`}><line className="chart-grid" x1={plot.left} x2={width - plot.right} y1={y} y2={y} /><text className="chart-tick" x={plot.left - 10} y={y + 4} textAnchor="end">{formatCompactNumber(value)}</text></g>;
        })}
        {xTicks.map((step) => {
          const x = plot.left + step / maximumStep * (width - plot.left - plot.right);
          return <g key={`x-${step}`}><line className="chart-grid vertical" x1={x} x2={x} y1={plot.top} y2={height - plot.bottom} /><text className="chart-tick" x={x} y={height - plot.bottom + 20} textAnchor="middle">{step}</text></g>;
        })}
        <text className="chart-axis-title" x={(plot.left + width - plot.right) / 2} y={height - 9} textAnchor="middle">发生额顺序号（0 为期初，向右递增）</text>
        <text className="chart-axis-title" x={14} y={(plot.top + height - plot.bottom) / 2} textAnchor="middle" transform={`rotate(-90 14 ${(plot.top + height - plot.bottom) / 2})`}>余额</text>
        <g clipPath={`url(#${kind}-chart-plot)`}>
          {renderedSeries.map((item) => <path key={`${item.key}-area`} className={`chart-area ${item.key}`} d={item.areaPath} fill={`url(#${kind}-${item.key}-area-gradient)`} />)}
          <path className="chart-area chart-area-overlap" d={primaryAreaPath} fill={`url(#${kind}-overlap-area-gradient)`} clipPath={`url(#${kind}-comparison-area)`} />
          {renderedSeries.map((item) => <g key={item.key} className={`chart-series ${item.key}`}>
            <path className="chart-line" d={item.linePath} fill="none" stroke={item.color} strokeWidth="3.4" vectorEffect="non-scaling-stroke" />
            {item.projected.map((point, index) => <circle key={item.sampled[index].step} cx={point.x} cy={point.y} r="3.2" fill={item.color}><title>{`${item.label} · 第 ${item.sampled[index].step} 项 · 累计发生额 ${formatNumber(item.sampled[index].cumulativeAmount, decimalPlaces)} · 余额 ${formatNumber(item.sampled[index].balance, decimalPlaces)}`}</title></circle>)}
          </g>)}
        </g>
      </svg>
    </div>
  </article>;
}

export default function UserWorkbench() {
  const [workbooks, setWorkbooks] = useState<ParsedWorkbook[]>([]);
  const [fieldSets, setFieldSets] = useState<FieldSet[]>([]);
  const [primarySelection, setPrimarySelection] = useState<SideSelection>(emptySelection);
  const [comparisonSelection, setComparisonSelection] = useState<SideSelection>(emptySelection);
  const [decimalPlaces, setDecimalPlaces] = useState(2);
  const [toleranceInput, setToleranceInput] = useState("1");
  const [activeFieldName, setActiveFieldName] = useState("");
  const [isImporting, setIsImporting] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [importProgress, setImportProgress] = useState<{ current: number; total: number } | null>(null);
  const [notice, setNotice] = useState<{ kind: "error" | "info"; text: string } | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [zoomPercent, setZoomPercent] = useState(defaultUiZoom);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const workbooksRef = useRef(workbooks);
  const interfaceScale = uiZoomScale(zoomPercent);

  useEffect(() => {
    workbooksRef.current = workbooks;
  }, [workbooks]);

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
      const reconcile = (selection: SideSelection) => {
        const workbook = workbooksRef.current.find((item) => item.id === selection.workbookId);
        if (!workbook || loaded.some((item) => item.id === selection.fieldSetId)) return selection;
        return automaticSelection(workbook, loaded, loaded[0].id);
      };
      setPrimarySelection(reconcile);
      setComparisonSelection(reconcile);
    }).catch(() => {
      if (!cancelled) setNotice({ kind: "error", text: "无法加载管理员字段集，请确认本地服务已正常启动。" });
    });
    return () => { cancelled = true; };
  }, []);

  const primaryWorkbook = workbooks.find((item) => item.id === primarySelection.workbookId);
  const comparisonWorkbook = workbooks.find((item) => item.id === comparisonSelection.workbookId);
  const primarySheet = primaryWorkbook?.sheets.find((item) => item.id === primarySelection.sheetId) ?? primaryWorkbook?.sheets[0];
  const comparisonSheet = comparisonWorkbook?.sheets.find((item) => item.id === comparisonSelection.sheetId) ?? comparisonWorkbook?.sheets[0];
  const primaryFieldSet = primaryWorkbook ? fieldSets.find((item) => item.id === primarySelection.fieldSetId) ?? fieldSets[0] : undefined;
  const comparisonFieldSet = comparisonWorkbook ? fieldSets.find((item) => item.id === comparisonSelection.fieldSetId) ?? fieldSets[0] : undefined;
  const toleranceValue = Number(toleranceInput);
  const tolerance = toleranceInput.trim() && Number.isFinite(toleranceValue) ? Math.max(0, toleranceValue) : 1;
  const canCompare = Boolean(primaryWorkbook && comparisonWorkbook && primarySheet && comparisonSheet && primaryFieldSet && comparisonFieldSet);

  const primaryResults = primaryFieldSet && primarySheet ? evaluateFieldSet(primaryFieldSet.fields, primarySheet) : new Map();
  const comparisonResults = comparisonFieldSet && comparisonSheet ? evaluateFieldSet(comparisonFieldSet.fields, comparisonSheet) : new Map();
  const primaryIntrinsicFields = intrinsicFieldsForComparison(primaryFieldSet?.fields ?? []);
  const comparisonIntrinsicFields = intrinsicFieldsForComparison(comparisonFieldSet?.fields ?? []);
  const comparisons = primaryFieldSet && comparisonFieldSet && canCompare
    ? compareFieldResults(primaryIntrinsicFields, primaryResults, comparisonResults, {
      comparisonFields: comparisonIntrinsicFields,
      listDecimalPlaces: decimalPlaces,
      listTolerance: tolerance,
      numberDecimalPlaces: decimalPlaces,
    })
    : new Map<string, FieldComparison>();
  const entries: ComparisonEntry[] = orderFieldsForDisplay(primaryIntrinsicFields)
    .map((field) => ({ field, comparison: comparisons.get(field.id) }))
    .sort((left, right) => comparisonStatusOrder(left.comparison?.status) - comparisonStatusOrder(right.comparison?.status));
  const summary = (() => {
    let equal = 0;
    let different = 0;
    let error = 0;
    for (const comparison of comparisons.values()) {
      if (comparison.status === "equal") equal += 1;
      else if (comparison.status === "different") different += 1;
      else error += 1;
    }
    return { equal, different, error };
  })();
  const primaryMarks = buildPreviewMarks(comparisons, "primary");
  const comparisonMarks = buildPreviewMarks(comparisons, "comparison");
  const selectedEntry = entries.find(({ field }) => field.name === activeFieldName) ?? entries[0];
  const selectedComparison = selectedEntry?.comparison;
  const selectedPrimaryValue = selectedComparison?.primaryResult?.value;
  const selectedOtherValue = selectedComparison?.comparisonResult?.value;
  const selectedExactMatches = selectedComparison?.listMatches.filter((item) => item.method === "exact").length ?? 0;
  const selectedRoundedMatches = selectedComparison?.listMatches.filter((item) => item.method === "rounded").length ?? 0;
  const selectedToleranceMatches = selectedComparison?.listMatches.filter((item) => item.method === "tolerance").length ?? 0;
  const primaryGoldCurve = buildBalanceCurve(primaryIntrinsicFields, primaryResults, "gold");
  const comparisonGoldCurve = buildBalanceCurve(comparisonIntrinsicFields, comparisonResults, "gold");
  const primaryMoneyCurve = buildBalanceCurve(primaryIntrinsicFields, primaryResults, "money");
  const comparisonMoneyCurve = buildBalanceCurve(comparisonIntrinsicFields, comparisonResults, "money");

  const setSideSelection = (side: "primary" | "comparison", selection: SideSelection) => {
    (side === "primary" ? setPrimarySelection : setComparisonSelection)(selection);
  };

  const chooseWorkbook = (side: "primary" | "comparison", workbookId: string) => {
    const workbook = workbooks.find((item) => item.id === workbookId);
    setSideSelection(side, workbook ? automaticSelection(workbook, fieldSets, fieldSets[0]?.id ?? "") : emptySelection());
  };

  const chooseFieldSet = (side: "primary" | "comparison", fieldSetId: string) => {
    const current = side === "primary" ? primarySelection : comparisonSelection;
    setSideSelection(side, { ...current, fieldSetId, automatic: false });
  };

  const chooseSheet = (side: "primary" | "comparison", sheetId: string) => {
    const current = side === "primary" ? primarySelection : comparisonSelection;
    setSideSelection(side, { ...current, sheetId, automatic: false });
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
      const nextWorkbooks = [...workbooks, ...imported];
      setWorkbooks(nextWorkbooks);
      if (!primarySelection.workbookId) {
        setPrimarySelection(automaticSelection(imported[0], fieldSets, fieldSets[0]?.id ?? ""));
        setComparisonSelection(imported[1] ? automaticSelection(imported[1], fieldSets, fieldSets[0]?.id ?? "") : emptySelection());
      } else if (!comparisonSelection.workbookId) {
        setComparisonSelection(automaticSelection(imported[0], fieldSets, fieldSets[0]?.id ?? ""));
      }
      const matchedCount = imported.filter((workbook) => automaticSelection(workbook, fieldSets, fieldSets[0]?.id ?? "").automatic).length;
      setNotice({ kind: "info", text: imported.length >= 2 ? `已导入 ${imported.length} 个工作簿，并自动匹配 ${matchedCount} 个字段集。` : "已导入 1 个工作簿，请再导入或选择另一份工作簿进行对比。" });
    }
    if (failures.length > 0) setNotice({ kind: "error", text: failures.join("；") });
    setIsImporting(false);
    setImportProgress(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const exportComparison = async () => {
    if (!primaryWorkbook || !comparisonWorkbook || !primarySheet || !comparisonSheet || !primaryFieldSet || !comparisonFieldSet) return;
    setIsExporting(true);
    try {
      const filename = await downloadComparisonExcel({
        currentWorkbookName: primaryWorkbook.name,
        currentSheetName: primarySheet.name,
        currentSheet: primarySheet,
        currentFieldSetName: primaryFieldSet.name,
        comparisonWorkbookName: comparisonWorkbook.name,
        comparisonSheetName: comparisonSheet.name,
        comparisonSheet,
        comparisonFieldSetName: comparisonFieldSet.name,
        listDecimalPlaces: decimalPlaces,
        listTolerance: tolerance,
        numberDecimalPlaces: decimalPlaces,
        fields: primaryIntrinsicFields,
        comparisons,
      });
      setNotice({ kind: "info", text: `已导出 ${filename}` });
    } catch (error) {
      setNotice({ kind: "error", text: error instanceof Error ? error.message : "导出对比结果失败" });
    } finally {
      setIsExporting(false);
    }
  };

  const clearWorkbooks = () => {
    setWorkbooks([]);
    setPrimarySelection(emptySelection());
    setComparisonSelection(emptySelection());
    setNotice(null);
  };

  const sides = [
    { key: "primary" as const, label: "本表", selection: primarySelection, workbook: primaryWorkbook, sheet: primarySheet, fieldSet: primaryFieldSet },
    { key: "comparison" as const, label: "对方表", selection: comparisonSelection, workbook: comparisonWorkbook, sheet: comparisonSheet, fieldSet: comparisonFieldSet },
  ];

  return <main
    className={`user-shell ${isDragging ? "is-dragging" : ""}`}
    style={{ width: `${100 / interfaceScale}vw`, height: `${100 / interfaceScale}vh`, transform: `scale(${interfaceScale})`, transformOrigin: "top left" }}
    onDragEnter={(event) => { event.preventDefault(); setIsDragging(true); }}
    onDragOver={(event) => event.preventDefault()}
    onDragLeave={(event) => { if (event.currentTarget === event.target) setIsDragging(false); }}
    onDrop={(event) => { event.preventDefault(); setIsDragging(false); void importFiles(event.dataTransfer.files); }}
  >
    <input ref={fileInputRef} className="visually-hidden" type="file" accept=".xlsx,.xls" multiple onChange={(event) => void importFiles(event.target.files ?? undefined)} />
    <header className="user-topbar">
      <div className="user-brand"><span><ArrowLeftRight size={18} /></span><div><strong>Excel 表格对比</strong><small>按字段规则核对两份工作簿</small></div></div>
      <div className="user-mode"><ShieldCheck size={14} /><span>用户模式</span><small>仅对比</small></div>
      <button className="user-import-primary" disabled={isImporting} onClick={() => fileInputRef.current?.click()}>{isImporting ? <LoaderCircle className="spin" size={16} /> : <FolderOpen size={16} />}{importProgress ? `正在读取 ${importProgress.current}/${importProgress.total}` : "导入对比文件"}</button>
    </header>

    <div className="user-layout user-comparison-layout">
      <aside className="user-sidebar">
        <section className="user-intro"><span className="user-kicker"><Sparkles size={12} /> 表格对比</span><h1>选择两份表，核对差异</h1><p>字段和公式由管理员维护。用户端只负责选择文件、查看差异和导出结果。</p></section>
        <button className="user-drop-button" disabled={isImporting} onClick={() => fileInputRef.current?.click()}><FolderOpen size={21} /><span><strong>导入工作簿</strong><small>建议一次选择两份 .xlsx / .xls</small></span></button>

        <div className="user-comparison-sides">
          {sides.map(({ key, label, selection, workbook, sheet, fieldSet }) => <section key={key} className={`user-compare-side side-${key}`}>
            <header><span>{label}</span>{selection.automatic && <small><Sparkles size={10} /> 已自动匹配</small>}</header>
            <label><span><FileSpreadsheet size={13} /> 工作簿</span><select value={selection.workbookId} onChange={(event) => chooseWorkbook(key, event.target.value)}><option value="">请选择工作簿</option>{workbooks.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>
            <label><span><Layers3 size={13} /> 字段集</span><select disabled={!workbook} value={fieldSet?.id ?? ""} onChange={(event) => chooseFieldSet(key, event.target.value)}>{fieldSets.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>
            <label><span><Table2 size={13} /> 工作表</span><select disabled={!workbook} value={sheet?.id ?? ""} onChange={(event) => chooseSheet(key, event.target.value)}>{workbook?.sheets.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>
          </section>)}
        </div>

        <section className="user-compare-settings">
          <div className="user-section-title"><span>数值匹配设置</span></div>
          <label><span>四舍五入精度</span><select value={decimalPlaces} onChange={(event) => setDecimalPlaces(Number(event.target.value))}>{Array.from({ length: 9 }, (_, value) => <option key={value} value={value}>{value === 0 ? "整数" : `${value} 位小数`}</option>)}</select></label>
          <label><span>容许误差</span><input type="number" min="0" step="0.01" value={toleranceInput} onChange={(event) => setToleranceInput(event.target.value)} /></label>
          <small>Number 按所选精度比较；List 依次使用：精确 → 四舍五入 → 容许误差（±{tolerance}）</small>
        </section>
        {workbooks.length > 0 && <button className="user-reset" onClick={clearWorkbooks}><RotateCcw size={13} /> 清空已导入文件</button>}
      </aside>

      <section className="user-report user-comparison-report">
        <header className="user-report-header">
          <div><span className="user-kicker">对比结果</span><h2><span>{primaryWorkbook?.name ?? "请选择本表"}</span><ArrowLeftRight size={18} /><span>{comparisonWorkbook?.name ?? "请选择对方表"}</span></h2><p>{primarySheet?.name ?? "—"} · {primaryFieldSet?.name ?? "—"} / {comparisonSheet?.name ?? "—"} · {comparisonFieldSet?.name ?? "—"}</p></div>
          <div className="user-report-actions"><span className={summary.different || summary.error ? "has-errors" : "healthy"}>{summary.different || summary.error ? <AlertCircle size={14} /> : <CheckCircle2 size={14} />}{summary.different} 个差异</span><button disabled={!canCompare || entries.length === 0 || isExporting} onClick={() => void exportComparison()}>{isExporting ? <LoaderCircle className="spin" size={14} /> : <Download size={14} />} 导出对比结果</button></div>
        </header>

        {notice && <div className={`user-notice ${notice.kind}`}><AlertCircle size={15} /><span>{notice.text}</span><button aria-label="关闭提示" onClick={() => setNotice(null)}>×</button></div>}

        {!canCompare ? <div className="user-empty-results"><ArrowLeftRight size={28} /><strong>请选择两份工作簿</strong><span>导入文件后，在左侧分别选择本表和对方表。</span></div> : <>
          <section className="user-comparison-summary" aria-label="字段对比汇总">
            <article className="different"><span>不同</span><strong>{summary.different}</strong><small>优先显示在下方</small></article>
            <article className="error"><span>无法比较</span><strong>{summary.error}</strong><small>公式错误或缺少字段</small></article>
            <article className="equal"><span>一致</span><strong>{summary.equal}</strong><small>精确、四舍五入或误差匹配</small></article>
          </section>

          <section className="user-chart-section">
            <div className="user-results-heading"><div><span>总体差异</span><small>余额曲线</small></div><p>两份表分别一条曲线；鼠标指向节点可查看累计值</p></div>
            <div className="user-chart-grid">
              <BalanceComparisonChart kind="gold" primary={primaryGoldCurve} comparison={comparisonGoldCurve} decimalPlaces={decimalPlaces} />
              <BalanceComparisonChart kind="money" primary={primaryMoneyCurve} comparison={comparisonMoneyCurve} decimalPlaces={decimalPlaces} />
            </div>
          </section>

          <section className="user-results-section">
            <div className="user-results-heading"><div><span>固有字段对比</span><small>{entries.length} 个字段</small></div><p>选择字段后单独查看差异</p></div>
            <div className="user-field-switcher" role="tablist" aria-label="选择固有字段">
              {entries.map(({ field, comparison }) => <button
                key={field.id}
                type="button"
                role="tab"
                aria-selected={selectedEntry?.field.name === field.name}
                className={`${selectedEntry?.field.name === field.name ? "active" : ""} ${comparison?.status ?? "error"}`}
                onClick={() => setActiveFieldName(field.name)}
              ><span className={`type-pill ${field.type}`}>{field.type.toUpperCase()}</span><span><strong>{field.remark || field.name}</strong><small>{field.name}</small></span><em>{comparisonStatusText(comparison?.status)}</em></button>)}
            </div>
            {selectedEntry && <article className={`user-comparison-card user-comparison-detail ${selectedComparison?.status ?? "error"}`} role="tabpanel">
              <header><div><span className={`type-pill ${selectedEntry.field.type}`}>{selectedEntry.field.type.toUpperCase()}</span><strong>{selectedEntry.field.remark || selectedEntry.field.name}</strong>{selectedEntry.field.remark && <small>{selectedEntry.field.name}</small>}</div><em>{comparisonStatusText(selectedComparison?.status)}</em></header>
              {selectedComparison?.error ? <p><AlertCircle size={15} /> {selectedComparison.error}</p> : <>
                <div className="user-comparison-values"><span><small>本表</small><strong>{selectedPrimaryValue?.kind === "number" ? formatNumber(selectedPrimaryValue.value, decimalPlaces) : selectedPrimaryValue?.kind === "list" ? `${selectedPrimaryValue.values.length} 项` : "—"}</strong></span><ArrowLeftRight size={18} /><span><small>对方表</small><strong>{selectedOtherValue?.kind === "number" ? formatNumber(selectedOtherValue.value, decimalPlaces) : selectedOtherValue?.kind === "list" ? `${selectedOtherValue.values.length} 项` : "—"}</strong></span></div>
                {selectedEntry.field.type === "number" ? <footer>差值（本表 − 对方表）：<strong>{formatNumber(selectedComparison?.numberDelta, decimalPlaces)}</strong></footer> : <>
                  <footer><span>精确匹配 {selectedExactMatches}</span><span>四舍五入匹配 {selectedRoundedMatches}</span><span>误差匹配 {selectedToleranceMatches}</span><span className={selectedComparison?.primaryOnly.length ? "has-difference" : ""}>仅 {primaryFieldSet?.name} {selectedComparison?.primaryOnly.length ?? 0}</span><span className={selectedComparison?.comparisonOnly.length ? "has-difference" : ""}>仅 {comparisonFieldSet?.name} {selectedComparison?.comparisonOnly.length ?? 0}</span></footer>
                  {(selectedComparison?.primaryOnly.length || selectedComparison?.comparisonOnly.length) ? <div className="user-list-difference-detail">
                    {[
                      { label: `仅 ${primaryFieldSet?.name}`, items: selectedComparison?.primaryOnly ?? [], side: "primary" },
                      { label: `仅 ${comparisonFieldSet?.name}`, items: selectedComparison?.comparisonOnly ?? [], side: "comparison" },
                    ].map((group) => <section key={group.side} className={`list-side-${group.side}`}><header><strong>{group.label}</strong><span>{group.items.length} 项</span></header><div>{group.items.slice(0, 14).map((item, index) => <p key={`${item.address}-${index}`}><code>{item.address || "—"}</code><span>{formatDifferenceValue(item.value)}</span></p>)}{group.items.length > 14 && <small>另有 {group.items.length - 14} 项，请导出 Excel 查看全部</small>}{group.items.length === 0 && <small>没有仅此表存在的项目</small>}</div></section>)}
                  </div> : null}
                </>}
              </>}
            </article>}
          </section>

          {primaryWorkbook && primarySheet && comparisonWorkbook && comparisonSheet && <section className="user-preview-section">
            <div className="user-results-heading"><div><span>单元格对比</span><small>绿色已匹配 · 红色仅一边有</small></div><p>最多预览前 60 行、20 列</p></div>
            <div className="user-preview-grid"><WorkbookPreview label="本表" workbook={primaryWorkbook} sheet={primarySheet} marks={primaryMarks} /><WorkbookPreview label="对方表" workbook={comparisonWorkbook} sheet={comparisonSheet} marks={comparisonMarks} /></div>
          </section>}
        </>}
      </section>
    </div>

    {isDragging && <div className="user-drop-overlay"><FolderOpen size={35} /><strong>释放以导入 Excel</strong><span>建议同时放入两份需要对比的工作簿</span></div>}
  </main>;
}
