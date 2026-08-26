"use client";

import { forwardRef, useCallback, useEffect, useImperativeHandle, useRef } from "react";
import type { editor as MonacoEditor, languages as MonacoLanguages } from "monaco-editor";
import type { FieldType } from "./domain";
import {
  formulaCompletionSortText, formulaCompletionUsageKey, formulaConditionCompletionUsage, learnedFormulaFunctionSnippet,
  savedFormulaConditionSuggestions,
  type FormulaCompletionKind, type FormulaCompletionUsage,
} from "./formula-completion-ranking";
import { formulaValueSyncAction } from "./formula-editor-sync";
import {
  defaultFormulaEditorZoom, formulaEditorDimensions, formulaEditorZoomShortcutAction, maximumFormulaEditorZoom,
  minimumFormulaEditorZoom, nextFormulaEditorZoom,
} from "./formula-editor-zoom";
import {
  FORMULA_CONDITIONS, FORMULA_CONDITION_OPERATORS, FORMULA_FUNCTIONS, FORMULA_LIST_METHODS, formulaHelpForName,
  type FormulaEditorDiagnostic, type FormulaHelp,
} from "./formula-language";

interface FormulaFieldSuggestion {
  name: string;
  type: FieldType;
  formula: string;
  remark?: string;
  preview: string;
}

interface FormulaEditorProps {
  value: string;
  fieldType: FieldType;
  fields: FormulaFieldSuggestion[];
  columns: string[];
  diagnostics: FormulaEditorDiagnostic[];
  completionUsage: FormulaCompletionUsage;
  zoomPercent: number;
  onChange: (value: string) => void;
  onSave: () => void;
  onZoomChange: (zoomPercent: number) => void;
  onContextHelpChange: (help: FormulaHelp | null) => void;
}

export interface FormulaEditorHandle {
  focus(): void;
  openFind(): void;
  openReplace(): void;
}

type MonacoApi = typeof import("monaco-editor/editor/editor.api.js");

function fieldHelp(field: FormulaFieldSuggestion): FormulaHelp {
  return {
    name: field.name,
    signature: `${field.name}: ${field.type.toUpperCase()}`,
    description: field.remark ? `${field.remark} · ${field.formula}` : field.formula,
    detail: field.preview,
    returns: field.type === "list" ? "List" : "Number",
  };
}

interface ActiveFormulaCall { name: string; args: string[]; isMethod: boolean; }

function formulaTargetColumn(source: string, fallback: string): string {
  const trimmed = source.trim();
  return trimmed.match(/^([A-Z]+)(?:\s*:|\s*$)/i)?.[1]?.toUpperCase()
    ?? trimmed.match(/^(?:filter|map)\s*\(\s*([A-Z]+)/i)?.[1]?.toUpperCase()
    ?? trimmed.match(/^start\s*\(\s*([A-Z]+)/i)?.[1]?.toUpperCase()
    ?? fallback;
}

function splitActiveArguments(source: string): string[] {
  const args: string[] = [];
  let start = 0;
  let roundDepth = 0;
  let squareDepth = 0;
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (quote) {
      if (character === quote && source[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') quote = character;
    else if (character === "(") roundDepth += 1;
    else if (character === ")") roundDepth = Math.max(0, roundDepth - 1);
    else if (character === "[") squareDepth += 1;
    else if (character === "]") squareDepth = Math.max(0, squareDepth - 1);
    else if (character === "," && roundDepth === 0 && squareDepth === 0) {
      args.push(source.slice(start, index));
      start = index + 1;
    }
  }
  args.push(source.slice(start));
  return args;
}

function activeFormulaCall(prefix: string): ActiveFormulaCall | null {
  const stack: Array<{ index: number; name?: string; isMethod: boolean }> = [];
  let quote: "'" | '"' | null = null;
  for (let index = 0; index < prefix.length; index += 1) {
    const character = prefix[index];
    if (quote) {
      if (character === quote && prefix[index - 1] !== "\\") quote = null;
      continue;
    }
    if (character === "'" || character === '"') {
      quote = character;
      continue;
    }
    if (character === "(") {
      const beforeParenthesis = prefix.slice(0, index);
      const nameMatch = beforeParenthesis.match(/([\p{L}_][\p{L}\p{N}_]*)\s*$/u);
      const name = nameMatch?.[1]?.toLowerCase();
      const beforeName = nameMatch?.index === undefined ? "" : beforeParenthesis.slice(0, nameMatch.index);
      stack.push({ index, name, isMethod: /\.\s*$/.test(beforeName) });
    } else if (character === ")") stack.pop();
  }
  const knownNames = new Set(FORMULA_FUNCTIONS.map((item) => item.name.toLowerCase()));
  const active = [...stack].reverse().find((item) => item.name && knownNames.has(item.name));
  return active?.name ? { name: active.name, args: splitActiveArguments(prefix.slice(active.index + 1)), isMethod: active.isMethod } : null;
}

const FormulaEditor = forwardRef<FormulaEditorHandle, FormulaEditorProps>(function FormulaEditor(props, forwardedRef) {
  const shellRef = useRef<HTMLDivElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const editorRef = useRef<MonacoEditor.IStandaloneCodeEditor | null>(null);
  const monacoRef = useRef<MonacoApi | null>(null);
  const changingInternallyRef = useRef(false);
  const pendingLocalValueRef = useRef<string | null>(null);
  const focusWhenReadyRef = useRef(false);
  const pendingFindActionRef = useRef<"find" | "replace" | null>(null);
  const latestRef = useRef(props);

  const changeZoom = useCallback((direction: -1 | 1) => {
    const current = latestRef.current;
    const zoomPercent = nextFormulaEditorZoom(current.zoomPercent, direction);
    if (zoomPercent === current.zoomPercent) return;
    latestRef.current = { ...current, zoomPercent };
    current.onZoomChange(zoomPercent);
  }, []);

  const resetZoom = useCallback(() => {
    const current = latestRef.current;
    if (current.zoomPercent === defaultFormulaEditorZoom) return;
    latestRef.current = { ...current, zoomPercent: defaultFormulaEditorZoom };
    current.onZoomChange(defaultFormulaEditorZoom);
  }, []);

  useImperativeHandle(forwardedRef, () => ({
    focus() {
      if (editorRef.current) {
        editorRef.current.focus();
        editorRef.current.trigger("field-name-enter", "editor.action.triggerSuggest", {});
      } else focusWhenReadyRef.current = true;
    },
    openFind() {
      if (editorRef.current) {
        editorRef.current.focus();
        editorRef.current.trigger("formula-toolbar", "actions.find", {});
      } else pendingFindActionRef.current = "find";
    },
    openReplace() {
      if (editorRef.current) {
        editorRef.current.focus();
        editorRef.current.trigger("formula-toolbar", "editor.action.startFindReplaceAction", {});
      } else pendingFindActionRef.current = "replace";
    },
  }), []);

  useEffect(() => {
    latestRef.current = props;
  }, [props]);

  useEffect(() => {
    const shell = shellRef.current;
    if (!shell) return;
    const handleWheel = (event: WheelEvent) => {
      if ((!event.ctrlKey && !event.metaKey) || event.deltaY === 0) return;
      event.preventDefault();
      event.stopPropagation();
      changeZoom(event.deltaY < 0 ? 1 : -1);
    };
    shell.addEventListener("wheel", handleWheel, { capture: true, passive: false });
    return () => shell.removeEventListener("wheel", handleWheel, { capture: true });
  }, [changeZoom]);

  useEffect(() => {
    let cancelled = false;
    const disposables: Array<{ dispose(): void }> = [];

    void (async () => {
      const [{ default: EditorWorker }, monaco] = await Promise.all([
        import("monaco-editor/editor/editor.worker.js?worker"),
        import("monaco-editor/editor/editor.api.js"),
        import("monaco-editor/editor/contrib/suggest/browser/suggestController.js"),
        import("monaco-editor/editor/contrib/snippet/browser/snippetController2.js"),
        import("monaco-editor/editor/contrib/parameterHints/browser/parameterHints.js"),
        import("monaco-editor/editor/contrib/hover/browser/hoverContribution.js"),
        import("monaco-editor/editor/contrib/bracketMatching/browser/bracketMatching.js"),
        import("monaco-editor/editor/contrib/find/browser/findController.js"),
      ]);
      if (cancelled || !containerRef.current) return;
      const container = containerRef.current;
      const workerScope = self as typeof self & { MonacoEnvironment?: { getWorker(): Worker } };
      workerScope.MonacoEnvironment = { getWorker: () => new EditorWorker() };
      monacoRef.current = monaco;

      if (!monaco.languages.getLanguages().some((language) => language.id === "excel-formula")) {
        monaco.languages.register({ id: "excel-formula" });
        monaco.languages.setLanguageConfiguration("excel-formula", {
          brackets: [["(", ")"], ["[", "]"]],
          autoClosingPairs: [{ open: "(", close: ")" }, { open: "[", close: "]" }, { open: '"', close: '"' }, { open: "'", close: "'" }],
          surroundingPairs: [{ open: "(", close: ")" }, { open: "[", close: "]" }, { open: '"', close: '"' }, { open: "'", close: "'" }],
        });
        const language: MonacoLanguages.IMonarchLanguage = {
          ignoreCase: true,
          functions: FORMULA_FUNCTIONS.map((item) => item.name),
          tokenizer: {
            root: [
              [/[A-Z]+\d+/, "variable.cell"],
              [/[\p{L}_][\p{L}\p{N}_]*\.[A-Z]+/u, "variable.column"],
              [/[A-Z]+(?=\s*:\s*[A-Z]+)/, "variable.column"],
              [/[\p{L}_][\p{L}\p{N}_]*(?=\s*\()/u, { cases: { "@functions": "keyword.function", "@default": "identifier" } }],
              [/\b(value|is|not|and|or|null|number|text|string|object|if|true|false)\b/i, "keyword"],
              [/[\p{L}_][\p{L}\p{N}_]*/u, "variable.field"],
              [/-?\d+(?:\.\d+)?/, "number"],
              [/"([^"\\]|\\.)*"|'([^'\\]|\\.)*'/, "string"],
              [/[+\-*/=<>!]+/, "operator"],
              [/[()[\]:,.;]/, "delimiter"],
              [/\s+/, "white"],
            ],
          },
        };
        monaco.languages.setMonarchTokensProvider("excel-formula", language);
        monaco.editor.defineTheme("excel-formula-dark", {
          base: "vs-dark",
          inherit: true,
          rules: [
            { token: "keyword.function", foreground: "DCDCAA" },
            { token: "variable.field", foreground: "9CDCFE" },
            { token: "variable.cell", foreground: "4EC9B0" },
            { token: "variable.column", foreground: "4EC9B0" },
            { token: "keyword", foreground: "C586C0" },
            { token: "number", foreground: "B5CEA8" },
            { token: "operator", foreground: "D4D4D4" },
          ],
          colors: {
            "editor.background": "#1b1b1c",
            "editor.lineHighlightBackground": "#232426",
            "editorSuggestWidget.background": "#252526",
            "editorSuggestWidget.selectedBackground": "#094771",
            "editorHoverWidget.background": "#252526",
            "editorWidget.background": "#252526",
            "editorWidget.border": "#454545",
            "input.background": "#1f1f1f",
            "input.border": "#3c3c3c",
            "focusBorder": "#007acc",
            "editor.findMatchBackground": "#515c6a",
            "editor.findMatchHighlightBackground": "#3a4350",
          },
        });
      }

      disposables.push(monaco.languages.registerCompletionItemProvider("excel-formula", {
        triggerCharacters: ["(", "[", ",", ":", ".", " "],
        provideCompletionItems(model, position) {
          const current = latestRef.current;
          const offset = model.getOffsetAt(position);
          const prefix = model.getValue().slice(0, offset);
          const listLiteralSnippet = prefix.endsWith("[") && model.getValue().slice(offset, offset + 1) === "]" ? "${1}" : "[${1}]";
          const word = model.getWordUntilPosition(position);
          const range = new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn);
          const suggestions: MonacoLanguages.CompletionItem[] = [];
          const rankedSortText = (kind: FormulaCompletionKind, label: string, basePriority: string) => {
            const key = formulaCompletionUsageKey(kind, label);
            return formulaCompletionSortText({
              label,
              query: word.word,
              basePriority,
              usage: current.completionUsage[key],
            });
          };
          const learnedSortText = (
            label: string,
            basePriority: string,
            usage: ReturnType<typeof formulaConditionCompletionUsage>,
          ) => formulaCompletionSortText({ label, query: word.word, basePriority, usage });
          const staticSortText = (label: string, basePriority: string) => formulaCompletionSortText({
            label,
            query: word.word,
            basePriority,
          });
          const activeCall = activeFormulaCall(prefix);
          const activeArgument = activeCall ? activeCall.args.length - 1 : -1;
          const ordinalContext = Boolean(activeCall && ["start", "end"].includes(activeCall.name) && activeArgument === 2);
          const conditionContext = Boolean(activeCall && (
            (["start", "end"].includes(activeCall.name) && activeArgument === 1)
            || (activeCall.name === "filter" && activeArgument === (activeCall.isMethod ? 0 : 1))
          ));
          const mapExpressionContext = Boolean(activeCall?.name === "map" && activeArgument === (activeCall.isMethod ? 0 : 1));
          const ifContext = Boolean(activeCall?.name === "if");
          const columnContext = Boolean(activeCall && activeArgument === 0 && (
            ["start", "end", "signedby"].includes(activeCall.name)
            || (!activeCall.isMethod && ["filter", "map"].includes(activeCall.name))
          ));
          const listArgumentContext = Boolean(activeCall && ["sum", "average", "avg", "count", "min", "max"].includes(activeCall.name) && activeArgument === 0);
          const listMethodOffsetContext = Boolean(activeCall?.name === "offset" && activeArgument === 0);
          const signedByTextContext = Boolean(activeCall?.name === "signedby" && (activeArgument === 1 || activeArgument === 2));
          const listMethodCountContext = Boolean(activeCall && ["dropfirst", "droplast"].includes(activeCall.name) && activeArgument === 0);
          const trailingListMember = prefix.match(/^([\s\S]+)\.[\p{L}_\p{N}]*$/u);
          const trailingListReceiver = trailingListMember?.[1].trim() ?? "";
          const listMethodContext = Boolean(
            trailingListMember
            && !(ifContext && activeArgument === 0)
            && (
              current.fieldType === "list"
              || listArgumentContext
              || /[\])]$/.test(trailingListReceiver)
              || current.fields.some((field) => field.type === "list" && field.name === trailingListReceiver)
            ),
          );

          if (signedByTextContext) {
            const preferred = activeArgument === 1 ? '"借"' : '"贷"';
            const alternative = activeArgument === 1 ? '"贷"' : '"借"';
            for (const [index, direction] of [preferred, alternative].entries()) {
              suggestions.push({
                label: direction,
                kind: monaco.languages.CompletionItemKind.Value,
                insertText: direction,
                detail: activeArgument === 1 ? "匹配时取正绝对值" : "匹配时取负绝对值",
                sortText: `${index}_signed_direction`,
                range,
              });
            }
          } else if (listMethodOffsetContext) {
            for (let rowOffset = -5; rowOffset <= 5; rowOffset += 1) {
              suggestions.push({
                label: String(rowOffset),
                kind: monaco.languages.CompletionItemKind.Value,
                insertText: String(rowOffset),
                detail: rowOffset === 0 ? "不移动" : rowOffset > 0 ? `向下移动 ${rowOffset} 行` : `向上移动 ${Math.abs(rowOffset)} 行`,
                sortText: rowOffset === 0 ? "0_offset" : `1_offset_${String(rowOffset + 5).padStart(2, "0")}`,
                range,
              });
            }
          } else if (listMethodCountContext) {
            for (let count = 0; count <= 5; count += 1) {
              suggestions.push({ label: String(count), kind: monaco.languages.CompletionItemKind.Value, insertText: String(count), detail: count === 0 ? "不舍弃元素" : `舍弃 ${count} 个元素`, range });
            }
          } else if (ordinalContext) {
            for (let ordinal = 1; ordinal <= 5; ordinal += 1) {
              suggestions.push({ label: String(ordinal), kind: monaco.languages.CompletionItemKind.Value, insertText: String(ordinal), detail: ordinal === 1 ? "第一个 / 倒数第一个（默认）" : `第 ${ordinal} 个 / 倒数第 ${ordinal} 个`, range });
            }
          } else if (conditionContext) {
            const conditionSource = activeCall?.args[activeArgument] ?? "";
            const lambda = conditionSource.match(/^\s*(?:\(\s*([\p{L}_][\p{L}\p{N}_]*)\s*\)|([\p{L}_][\p{L}\p{N}_]*))\s*=>/u);
            const rowParameter = lambda?.[1] ?? lambda?.[2];
            const targetColumn = formulaTargetColumn(activeCall?.args[0] ?? "", current.columns[0] ?? "A");
            const targetValue = activeCall?.isMethod ? "value" : rowParameter ? `${rowParameter}.${targetColumn}` : "value";
            if (activeCall && ["start", "end", "filter"].includes(activeCall.name) && !rowParameter) {
              const lambdaLabel = activeCall.isMethod ? "row => value is number" : `row => row.${targetColumn} is number`;
              const lambdaSnippet = activeCall.isMethod ? "${1:row} => ${2:value} is number" : `\${1:row} => \${2:row}.${targetColumn} is number`;
              suggestions.push({
                label: lambdaLabel,
                kind: monaco.languages.CompletionItemKind.Snippet,
                insertText: lambdaSnippet,
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                detail: `${activeCall.isMethod ? "List." : ""}${activeCall.name}() 行条件，可用 row.A 访问同行其他列`,
                sortText: learnedSortText(
                  lambdaLabel,
                  "0_lambda",
                  formulaConditionCompletionUsage(current.completionUsage, activeCall.name, activeCall.isMethod, "lambda"),
                ),
                range,
              });
            }
            const defaultConditionLabels = new Set(FORMULA_CONDITIONS.map((condition) => condition.label.toLocaleLowerCase()));
            const learnedConditions = rowParameter ? [] : savedFormulaConditionSuggestions(current.completionUsage)
              .filter((label) => !defaultConditionLabels.has(label.toLocaleLowerCase()))
              .map((label) => ({ label, description: "来自已保存字段公式" }));
            for (const condition of [...learnedConditions, ...FORMULA_CONDITIONS]) {
              const label = rowParameter ? condition.label.replace(/\bvalue\b/g, targetValue) : condition.label;
              suggestions.push({
                label,
                kind: monaco.languages.CompletionItemKind.Keyword,
                insertText: label,
                detail: condition.description,
                sortText: rowParameter
                  ? staticSortText(label, "1_condition")
                  : learnedSortText(
                    label,
                    "1_condition",
                    formulaConditionCompletionUsage(current.completionUsage, activeCall?.name ?? "filter", activeCall?.isMethod ?? false, "legacy", condition.label),
                  ),
                range,
              });
            }
            if (rowParameter) {
              const referenceSuffix = prefix.match(new RegExp(`${rowParameter}\\.[A-Z]*$`, "i"))?.[0];
              const referenceStart = referenceSuffix ? model.getPositionAt(offset - referenceSuffix.length) : null;
              const referenceRange = referenceStart
                ? new monaco.Range(referenceStart.lineNumber, referenceStart.column, position.lineNumber, position.column)
                : range;
              for (const column of current.columns) {
                suggestions.push({
                  label: `${rowParameter}.${column}`,
                  kind: monaco.languages.CompletionItemKind.Field,
                  insertText: `${rowParameter}.${column}`,
                  detail: `当前行的 ${column} 列单元格`,
                  sortText: `0_column_${column}`,
                  range: referenceRange,
                });
              }
            }
            for (const operator of FORMULA_CONDITION_OPERATORS) {
              suggestions.push({ label: operator.label, kind: monaco.languages.CompletionItemKind.Operator, insertText: operator.label, detail: operator.description, sortText: `0_${operator.label}`, range });
            }
          } else if (mapExpressionContext) {
            const expressionSource = activeCall?.args[activeArgument] ?? "";
            const lambda = expressionSource.match(/^\s*(?:\(\s*([\p{L}_][\p{L}\p{N}_]*)\s*\)|([\p{L}_][\p{L}\p{N}_]*))\s*=>/u);
            const rowParameter = lambda?.[1] ?? lambda?.[2];
            const targetColumn = formulaTargetColumn(activeCall?.args[0] ?? "", current.columns[0] ?? "A");
            if (!rowParameter) {
              const mapLabel = activeCall?.isMethod ? "row => value" : `row => row.${targetColumn}`;
              const mapSnippet = activeCall?.isMethod ? "${1:row} => ${2:value}" : `\${1:row} => \${2:row}.${targetColumn}`;
              suggestions.push({
                label: mapLabel,
                kind: monaco.languages.CompletionItemKind.Snippet,
                insertText: mapSnippet,
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                detail: activeCall?.isMethod ? "逐个转换当前 List 元素，可用 row.A 访问同行其他列" : `逐行转换 ${targetColumn} 列，可用 row.A 访问同行其他列`,
                sortText: "0_lambda",
                range,
              });
            } else {
              const referenceSuffix = prefix.match(new RegExp(`${rowParameter}\\.[A-Z]*$`, "i"))?.[0];
              const referenceStart = referenceSuffix ? model.getPositionAt(offset - referenceSuffix.length) : null;
              const referenceRange = referenceStart
                ? new monaco.Range(referenceStart.lineNumber, referenceStart.column, position.lineNumber, position.column)
                : range;
              for (const column of current.columns) {
                suggestions.push({
                  label: `${rowParameter}.${column}`,
                  kind: monaco.languages.CompletionItemKind.Field,
                  insertText: `${rowParameter}.${column}`,
                  detail: `当前行的 ${column} 列单元格`,
                  sortText: `0_column_${column}`,
                  range: referenceRange,
                });
              }
              suggestions.push({ label: "value", kind: monaco.languages.CompletionItemKind.Variable, insertText: "value", detail: activeCall?.isMethod ? "当前 List 元素的值" : `当前行 ${targetColumn} 列的值`, range });
            }
          } else if (listMethodContext) {
            for (const item of FORMULA_LIST_METHODS) {
              suggestions.push({
                label: item.name,
                kind: monaco.languages.CompletionItemKind.Method,
                insertText: learnedFormulaFunctionSnippet(item.name, item.methodSnippet ?? item.snippet, current.completionUsage, true),
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                detail: item.methodSignature ?? item.signature,
                documentation: `${item.description}\n\n返回：${item.returns}`,
                sortText: rankedSortText("method", item.name, "0_method"),
                range,
              });
            }
          } else if (ifContext) {
            const suggestionType = activeArgument === 0 ? "number" : current.fieldType;
            for (const item of FORMULA_FUNCTIONS.filter((entry) => entry.invocation !== "list-method" && entry.availableFor.includes(suggestionType))) {
              const insertText = item.name === "if" && suggestionType === "list"
                ? "if(${1:I5} is number, ${2:A1:A10}, ${3:B1:B10})"
                : learnedFormulaFunctionSnippet(item.name, item.snippet, current.completionUsage, false);
              suggestions.push({
                label: item.name,
                kind: monaco.languages.CompletionItemKind.Function,
                insertText,
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                detail: item.signature,
                documentation: item.description,
                sortText: rankedSortText("function", item.name, "1_function"),
                range,
              });
            }
            for (const field of current.fields.filter((item) => item.type === suggestionType)) {
              suggestions.push({ label: field.name, kind: monaco.languages.CompletionItemKind.Variable, insertText: field.name, detail: `${suggestionType.toUpperCase()}${field.remark ? ` · ${field.remark}` : ""} · ${field.preview}`, documentation: field.formula, sortText: rankedSortText("field", field.name, "0_field"), range });
            }
            if (suggestionType === "list") {
              suggestions.push({ label: "[]", kind: monaco.languages.CompletionItemKind.Snippet, insertText: listLiteralSnippet, insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet, detail: "List 字面量，可组合单元格、范围和 List 字段；留空即为空列表", sortText: staticSortText("[]", "0_list_literal"), range });
            }
            if (activeArgument === 0) {
              for (const operator of ["is number", "is not number", "is null", "is not null", "is text", ">", ">=", "<", "<=", "==", "!=", "and", "or", "not"]) {
                suggestions.push({ label: operator, kind: monaco.languages.CompletionItemKind.Operator, insertText: operator, detail: "if() 条件运算符", sortText: staticSortText(operator, "2_operator"), range });
              }
            }
          } else if (columnContext) {
            for (const column of current.columns) {
              suggestions.push({ label: column, kind: monaco.languages.CompletionItemKind.EnumMember, insertText: column, detail: `${column} 列`, range });
            }
          } else {
            const suggestionType = listArgumentContext ? "list" : current.fieldType;
            for (const item of FORMULA_FUNCTIONS.filter((entry) => entry.invocation !== "list-method" && entry.availableFor.includes(suggestionType))) {
              const insertText = item.name === "if" && suggestionType === "list"
                ? "if(${1:I5} is number, ${2:A1:A10}, ${3:B1:B10})"
                : learnedFormulaFunctionSnippet(item.name, item.snippet, current.completionUsage, false);
              suggestions.push({
                label: item.name,
                kind: monaco.languages.CompletionItemKind.Function,
                insertText,
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                detail: item.signature,
                documentation: `${item.description}\n\n返回：${item.returns}`,
                sortText: rankedSortText("function", item.name, "0_function"),
                filterText: item.name,
                command: ["sum", "average", "count", "min", "max"].includes(item.name)
                  ? { id: "editor.action.triggerSuggest", title: "继续补全 List 字段" }
                  : undefined,
                range,
              });
            }
            const fieldCandidates = listArgumentContext
              ? current.fields.filter((field) => field.type === "list")
              : current.fieldType === "number" ? current.fields : [];
            for (const field of fieldCandidates) {
              suggestions.push({ label: field.name, kind: monaco.languages.CompletionItemKind.Variable, insertText: field.name, detail: `${field.type.toUpperCase()}${field.remark ? ` · ${field.remark}` : ""} · ${field.preview}`, documentation: field.formula, sortText: rankedSortText("field", field.name, "1_field"), filterText: listArgumentContext ? `list ${field.name}` : field.name, range });
            }
            if (current.fieldType === "list" || listArgumentContext) {
              suggestions.push({ label: "[]", kind: monaco.languages.CompletionItemKind.Snippet, insertText: listLiteralSnippet, insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet, detail: "List 字面量，可组合单元格、范围和 List 字段；[] 表示空列表", sortText: staticSortText("[]", "0_list_literal"), range });
            }
          }
          return { suggestions };
        },
      }));

      disposables.push(monaco.languages.registerHoverProvider("excel-formula", {
        provideHover(model, position) {
          const word = model.getWordAtPosition(position);
          if (!word) return null;
          const matchedField = latestRef.current.fields.find((field) => field.name === word.word);
          const help = formulaHelpForName(word.word) ?? (matchedField ? fieldHelp(matchedField) : null);
          if (!help) return null;
          return {
            range: new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn),
            contents: [
              { value: `**${help.signature}**` },
              { value: help.description },
              { value: `${help.detail}\n\n返回：\`${help.returns}\`` },
            ],
          };
        },
      }));

      disposables.push(monaco.languages.registerSignatureHelpProvider("excel-formula", {
        signatureHelpTriggerCharacters: ["(", ","],
        provideSignatureHelp(model, position) {
          const prefix = model.getValue().slice(0, model.getOffsetAt(position));
          const activeCall = activeFormulaCall(prefix);
          const item = activeCall ? FORMULA_FUNCTIONS.find((entry) => entry.name.toLowerCase() === activeCall.name) : undefined;
          if (!item) return null;
          const activeParameter = Math.min(2, (activeCall?.args.length ?? 1) - 1);
          const parameters = item.name === "start" || item.name === "end"
            ? [{ label: "column", documentation: "目标列，例如 C" }, { label: "row => condition", documentation: "可用 row.A 读取同行其他列，例如 row => row.A == \"华东区\"；旧 value 条件仍兼容" }, { label: "index = 1", documentation: item.name === "start" ? "从上往下第几个匹配项，必须是正整数" : "从下往上倒数第几个匹配项，必须是正整数" }]
            : item.name === "filter"
              ? activeCall?.isMethod
                ? [{ label: "row => condition", documentation: "value 是当前 List 元素；row.A、row.B 可读取同行其他列" }]
                : [{ label: "column", documentation: "要返回的目标列，例如 C" }, { label: "row => condition", documentation: "逐行判断；row.A、row.B 可读取同行其他列，例如 row => row.A == \"华东区\"" }]
              : item.name === "map"
                ? activeCall?.isMethod
                  ? [{ label: "row => expression", documentation: "value 是当前 List 元素；可用 row.A 读取同行其他列" }]
                  : [{ label: "column/list", documentation: "目标列或列表公式，例如 C、filter(C, row => row.C is number)" }, { label: "row => expression", documentation: "逐行计算；例如 row => row.C - row.D，支持同行列引用和四则运算" }]
              : item.name === "if"
                ? [{ label: "condition", documentation: "支持 I5 is number 等类型判断，以及 >、>=、<、<=、==、!=、and、or、not" }, { label: "whenTrue", documentation: `条件成立时返回的 ${latestRef.current.fieldType === "list" ? "List" : "Number"}` }, { label: "whenFalse", documentation: `条件不成立时返回的 ${latestRef.current.fieldType === "list" ? "List" : "Number"}` }]
              : item.name === "offset"
                ? [{ label: "rows", documentation: "整数；正数向下移动，负数向上移动，0 保持不变" }]
                : item.name === "signedBy"
                  ? [{ label: "directionColumn", documentation: "读取列表元素同行的方向列，例如 I" }, { label: 'positiveText = "借"', documentation: "匹配时取正绝对值" }, { label: 'negativeText = "贷"', documentation: "匹配时取负绝对值" }]
                : item.invocation === "list-method"
                  ? [{ label: "count = 1", documentation: "要舍弃的元素数量，必须是大于等于 0 的整数，默认 1" }]
              : [{ label: "list", documentation: "List 类型字段" }];
          return {
            value: { signatures: [{ label: activeCall?.isMethod ? item.methodSignature ?? item.signature : item.signature, documentation: item.description, parameters }], activeSignature: 0, activeParameter },
            dispose() {},
          };
        },
      }));

      const initialDimensions = formulaEditorDimensions(latestRef.current.zoomPercent);
      const editor = monaco.editor.create(container, {
        value: latestRef.current.value,
        language: "excel-formula",
        theme: "excel-formula-dark",
        fontFamily: "var(--font-geist-mono), Consolas, monospace",
        fontSize: initialDimensions.fontSize,
        lineHeight: initialDimensions.lineHeight,
        lineNumbers: "on",
        lineNumbersMinChars: 2,
        minimap: { enabled: false },
        glyphMargin: false,
        folding: false,
        scrollBeyondLastLine: false,
        automaticLayout: false,
        wordWrap: "on",
        padding: { top: 10, bottom: 10 },
        quickSuggestions: { other: true, comments: false, strings: false },
        quickSuggestionsDelay: 40,
        suggestOnTriggerCharacters: true,
        acceptSuggestionOnEnter: "on",
        acceptSuggestionOnCommitCharacter: true,
        tabCompletion: "on",
        snippetSuggestions: "inline",
        suggestSelection: "first",
        suggest: {
          showIcons: true,
          showStatusBar: true,
          preview: true,
          previewMode: "subwordSmart",
          showWords: false,
          showFunctions: true,
          showVariables: true,
          showValues: true,
          showSnippets: true,
          selectionMode: "always",
          snippetsPreventQuickSuggestions: false,
        },
        parameterHints: { enabled: true },
        fixedOverflowWidgets: true,
        overviewRulerLanes: 0,
        hideCursorInOverviewRuler: true,
        scrollbar: {
          verticalScrollbarSize: 10,
          verticalSliderSize: 6,
          horizontalScrollbarSize: 10,
          horizontalSliderSize: 6,
          useShadows: false,
        },
        renderLineHighlight: "line",
        contextmenu: false,
      });
      editorRef.current = editor;
      let layoutFrame = 0;
      const resizeObserver = new ResizeObserver(([entry]) => {
        const { width, height } = entry.contentRect;
        window.cancelAnimationFrame(layoutFrame);
        layoutFrame = window.requestAnimationFrame(() => {
          if (width > 0 && height > 0) editor.layout({ width, height });
        });
      });
      resizeObserver.observe(container);
      disposables.push({
        dispose() {
          resizeObserver.disconnect();
          window.cancelAnimationFrame(layoutFrame);
        },
      });
      const initialModel = editor.getModel();
      if (initialModel) {
        monaco.editor.setModelMarkers(initialModel, "excel-formula", latestRef.current.diagnostics.map((diagnostic) => {
          const start = initialModel.getPositionAt(Math.min(diagnostic.start, initialModel.getValueLength()));
          const end = initialModel.getPositionAt(Math.min(Math.max(diagnostic.end, diagnostic.start + 1), initialModel.getValueLength()));
          return {
            message: diagnostic.message,
            severity: diagnostic.severity === "error" ? monaco.MarkerSeverity.Error : monaco.MarkerSeverity.Warning,
            startLineNumber: start.lineNumber,
            startColumn: start.column,
            endLineNumber: end.lineNumber,
            endColumn: end.column,
          };
        }));
      }
      editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS, () => latestRef.current.onSave());
      disposables.push(editor.onDidChangeModelContent(() => {
        if (changingInternallyRef.current) return;
        const value = editor.getValue();
        pendingLocalValueRef.current = value;
        latestRef.current.onChange(value);
      }));
      disposables.push(editor.onDidChangeCursorPosition(({ position }) => {
        const model = editor.getModel();
        if (!model) return;
        const word = model.getWordAtPosition(position)?.word ?? "";
        const matchedField = latestRef.current.fields.find((field) => field.name === word);
        const direct = formulaHelpForName(word) ?? (matchedField ? fieldHelp(matchedField) : null);
        if (direct) {
          latestRef.current.onContextHelpChange(direct);
          return;
        }
        const prefix = model.getValue().slice(0, model.getOffsetAt(position));
        const call = prefix.match(/([\p{L}_][\p{L}\p{N}_]*)\([^()]*$/u)?.[1];
        latestRef.current.onContextHelpChange(call ? formulaHelpForName(call) : null);
      }));
      if (pendingFindActionRef.current) {
        const pendingAction = pendingFindActionRef.current;
        pendingFindActionRef.current = null;
        editor.focus();
        editor.trigger(
          "formula-toolbar",
          pendingAction === "replace" ? "editor.action.startFindReplaceAction" : "actions.find",
          {},
        );
      } else if (focusWhenReadyRef.current) {
        focusWhenReadyRef.current = false;
        editor.focus();
        editor.trigger("field-name-enter", "editor.action.triggerSuggest", {});
      }
    })();

    return () => {
      cancelled = true;
      for (const disposable of disposables) disposable.dispose();
      const model = editorRef.current?.getModel();
      editorRef.current?.dispose();
      model?.dispose();
      editorRef.current = null;
      monacoRef.current = null;
    };
  }, []);

  useEffect(() => {
    const editor = editorRef.current;
    if (!editor) return;
    const action = formulaValueSyncAction(editor.getValue(), props.value, pendingLocalValueRef.current);
    if (action === "ignore-stale-external" || action === "none") return;
    if (action === "acknowledge-local") {
      pendingLocalValueRef.current = null;
      return;
    }
    const position = editor.getPosition();
    pendingLocalValueRef.current = null;
    changingInternallyRef.current = true;
    editor.setValue(props.value);
    if (position) editor.setPosition(position);
    changingInternallyRef.current = false;
  }, [props.value]);

  useEffect(() => {
    const editor = editorRef.current;
    const monaco = monacoRef.current;
    const model = editor?.getModel();
    if (!model || !monaco) return;
    monaco.editor.setModelMarkers(model, "excel-formula", props.diagnostics.map((diagnostic) => {
      const start = model.getPositionAt(Math.min(diagnostic.start, model.getValueLength()));
      const end = model.getPositionAt(Math.min(Math.max(diagnostic.end, diagnostic.start + 1), model.getValueLength()));
      return {
        message: diagnostic.message,
        severity: diagnostic.severity === "error" ? monaco.MarkerSeverity.Error : monaco.MarkerSeverity.Warning,
        startLineNumber: start.lineNumber,
        startColumn: start.column,
        endLineNumber: end.lineNumber,
        endColumn: end.column,
      };
    }));
  }, [props.diagnostics]);

  useEffect(() => {
    editorRef.current?.updateOptions(formulaEditorDimensions(props.zoomPercent));
  }, [props.zoomPercent]);

  return <div
    ref={shellRef}
    className="monaco-formula-shell"
    onKeyDownCapture={(event) => {
      const action = formulaEditorZoomShortcutAction(event);
      if (action === 0) return;
      event.preventDefault();
      event.stopPropagation();
      if (action === "reset") resetZoom();
      else changeZoom(action);
    }}
  >
    <div ref={containerRef} className="monaco-formula-editor" />
    <div className="formula-editor-status">
      <div className="formula-editor-shortcuts"><span>Enter / Tab 接受补全</span><span>根据已保存公式学习</span><span>Ctrl+Space 主动提示</span><span>Ctrl+F / Ctrl+H 查找替换</span><span>Ctrl+S 保存</span></div>
      <div className="formula-editor-zoom" role="group" aria-label="公式编辑器缩放">
        <button type="button" title="缩小代码（Ctrl+-）" aria-label="缩小公式代码" disabled={props.zoomPercent <= minimumFormulaEditorZoom} onClick={() => changeZoom(-1)}>−</button>
        <button type="button" className="formula-editor-zoom-value" title="恢复 100%（Ctrl+0）" aria-label={`当前公式代码缩放 ${props.zoomPercent}%，点击恢复 100%`} onClick={resetZoom}>{props.zoomPercent}%</button>
        <button type="button" title="放大代码（Ctrl++）" aria-label="放大公式代码" disabled={props.zoomPercent >= maximumFormulaEditorZoom} onClick={() => changeZoom(1)}>＋</button>
      </div>
    </div>
  </div>;
});

export default FormulaEditor;
