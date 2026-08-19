"use client";

import { forwardRef, useEffect, useImperativeHandle, useRef } from "react";
import type { editor as MonacoEditor, languages as MonacoLanguages } from "monaco-editor";
import type { FieldType } from "./domain";
import {
  FORMULA_CONDITIONS, FORMULA_FUNCTIONS, formulaHelpForName,
  type FormulaEditorDiagnostic, type FormulaHelp,
} from "./formula-language";

interface FormulaFieldSuggestion {
  name: string;
  type: FieldType;
  formula: string;
  preview: string;
}

interface FormulaEditorProps {
  value: string;
  fieldType: FieldType;
  fields: FormulaFieldSuggestion[];
  columns: string[];
  diagnostics: FormulaEditorDiagnostic[];
  onChange: (value: string) => void;
  onSave: () => void;
  onContextHelpChange: (help: FormulaHelp | null) => void;
}

export interface FormulaEditorHandle {
  focus(): void;
}

type MonacoApi = typeof import("monaco-editor/editor/editor.api.js");

function fieldHelp(field: FormulaFieldSuggestion): FormulaHelp {
  return {
    name: field.name,
    signature: `${field.name}: ${field.type.toUpperCase()}`,
    description: field.formula,
    detail: field.preview,
    returns: field.type === "list" ? "List" : "Number",
  };
}

const FormulaEditor = forwardRef<FormulaEditorHandle, FormulaEditorProps>(function FormulaEditor(props, forwardedRef) {
  const containerRef = useRef<HTMLDivElement>(null);
  const editorRef = useRef<MonacoEditor.IStandaloneCodeEditor | null>(null);
  const monacoRef = useRef<MonacoApi | null>(null);
  const changingInternallyRef = useRef(false);
  const focusWhenReadyRef = useRef(false);
  const latestRef = useRef(props);

  useImperativeHandle(forwardedRef, () => ({
    focus() {
      if (editorRef.current) {
        editorRef.current.focus();
        editorRef.current.trigger("field-name-enter", "editor.action.triggerSuggest", {});
      } else focusWhenReadyRef.current = true;
    },
  }), []);

  useEffect(() => {
    latestRef.current = props;
  }, [props]);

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
      ]);
      if (cancelled || !containerRef.current) return;
      const workerScope = self as typeof self & { MonacoEnvironment?: { getWorker(): Worker } };
      workerScope.MonacoEnvironment = { getWorker: () => new EditorWorker() };
      monacoRef.current = monaco;

      if (!monaco.languages.getLanguages().some((language) => language.id === "excel-formula")) {
        monaco.languages.register({ id: "excel-formula" });
        monaco.languages.setLanguageConfiguration("excel-formula", {
          brackets: [["(", ")"]],
          autoClosingPairs: [{ open: "(", close: ")" }, { open: '"', close: '"' }, { open: "'", close: "'" }],
          surroundingPairs: [{ open: "(", close: ")" }, { open: '"', close: '"' }, { open: "'", close: "'" }],
        });
        const language: MonacoLanguages.IMonarchLanguage = {
          ignoreCase: true,
          functions: FORMULA_FUNCTIONS.map((item) => item.name),
          tokenizer: {
            root: [
              [/[A-Z]+\d+/, "variable.cell"],
              [/[A-Z]+(?=\s*:\s*[A-Z]+)/, "variable.column"],
              [/[\p{L}_][\p{L}\p{N}_]*(?=\s*\()/u, { cases: { "@functions": "keyword.function", "@default": "identifier" } }],
              [/\b(value|is|not|null|number|text|string|object|if)\b/i, "keyword"],
              [/[\p{L}_][\p{L}\p{N}_]*/u, "variable.field"],
              [/-?\d+(?:\.\d+)?/, "number"],
              [/"([^"\\]|\\.)*"|'([^'\\]|\\.)*'/, "string"],
              [/[+\-*/=<>!]+/, "operator"],
              [/[():,;]/, "delimiter"],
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
          },
        });
      }

      disposables.push(monaco.languages.registerCompletionItemProvider("excel-formula", {
        triggerCharacters: ["(", ",", ":"],
        provideCompletionItems(model, position) {
          const current = latestRef.current;
          const offset = model.getOffsetAt(position);
          const prefix = model.getValue().slice(0, offset);
          const word = model.getWordUntilPosition(position);
          const range = new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn);
          const suggestions: MonacoLanguages.CompletionItem[] = [];
          const ordinalContext = /(?:start|end)\([^,)]*,[^,)]*,\s*\d*$/i.test(prefix);
          const conditionContext = /(?:start|end)\([^,)]*,\s*[^,)]*$/i.test(prefix)
            || /filter\([^,)]*,\s*[^)]*$/i.test(prefix);
          const columnContext = /(?:start|end)\(\s*[A-Z]*$/i.test(prefix);
          const listArgumentContext = /(?:sum|average|avg|count|min|max)\(\s*[\p{L}\p{N}_]*$/iu.test(prefix);

          if (ordinalContext) {
            for (let ordinal = 1; ordinal <= 5; ordinal += 1) {
              suggestions.push({ label: String(ordinal), kind: monaco.languages.CompletionItemKind.Value, insertText: String(ordinal), detail: ordinal === 1 ? "第一个 / 倒数第一个（默认）" : `第 ${ordinal} 个 / 倒数第 ${ordinal} 个`, range });
            }
          } else if (conditionContext) {
            for (const condition of FORMULA_CONDITIONS) {
              suggestions.push({ label: condition.label, kind: monaco.languages.CompletionItemKind.Keyword, insertText: condition.label, detail: condition.description, range });
            }
          } else if (columnContext) {
            for (const column of current.columns) {
              suggestions.push({ label: column, kind: monaco.languages.CompletionItemKind.EnumMember, insertText: column, detail: `${column} 列`, range });
            }
          } else {
            for (const item of FORMULA_FUNCTIONS.filter((entry) => entry.availableFor.includes(current.fieldType))) {
              suggestions.push({
                label: item.name,
                kind: monaco.languages.CompletionItemKind.Function,
                insertText: item.snippet,
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                detail: item.signature,
                documentation: `${item.description}\n\n返回：${item.returns}`,
                sortText: `0_${item.name}`,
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
              suggestions.push({ label: field.name, kind: monaco.languages.CompletionItemKind.Variable, insertText: field.name, detail: `${field.type.toUpperCase()} · ${field.preview}`, documentation: field.formula, sortText: `1_${field.name}`, filterText: listArgumentContext ? `list ${field.name}` : field.name, range });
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
          const match = prefix.match(/([\p{L}_][\p{L}\p{N}_]*)\([^()]*$/u);
          const item = match ? FORMULA_FUNCTIONS.find((entry) => entry.name === match[1].toLowerCase()) : undefined;
          if (!item) return null;
          const activeParameter = Math.min(2, (prefix.slice(prefix.lastIndexOf("(") + 1).match(/,/g) ?? []).length);
          const parameters = item.name === "start" || item.name === "end"
            ? [{ label: "column", documentation: "目标列，例如 C" }, { label: "condition", documentation: "匹配条件，例如 value is number" }, { label: "index = 1", documentation: item.name === "start" ? "从上往下第几个匹配项，必须是正整数" : "从下往上倒数第几个匹配项，必须是正整数" }]
            : item.name === "filter"
              ? [{ label: "column:column", documentation: "列范围，例如 C:C" }, { label: "condition", documentation: "筛选条件" }]
              : [{ label: "list", documentation: "List 类型字段" }];
          return {
            value: { signatures: [{ label: item.signature, documentation: item.description, parameters }], activeSignature: 0, activeParameter },
            dispose() {},
          };
        },
      }));

      const editor = monaco.editor.create(containerRef.current, {
        value: latestRef.current.value,
        language: "excel-formula",
        theme: "excel-formula-dark",
        fontFamily: "var(--font-geist-mono), Consolas, monospace",
        fontSize: 13,
        lineHeight: 22,
        lineNumbers: "on",
        lineNumbersMinChars: 2,
        minimap: { enabled: false },
        glyphMargin: false,
        folding: false,
        scrollBeyondLastLine: false,
        automaticLayout: true,
        wordWrap: "on",
        padding: { top: 10, bottom: 10 },
        quickSuggestions: { other: true, comments: false, strings: false },
        quickSuggestionsDelay: 40,
        suggestOnTriggerCharacters: true,
        acceptSuggestionOnEnter: "on",
        acceptSuggestionOnCommitCharacter: true,
        tabCompletion: "on",
        snippetSuggestions: "top",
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
        if (!changingInternallyRef.current) latestRef.current.onChange(editor.getValue());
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
      if (focusWhenReadyRef.current) {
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
    if (!editor || editor.getValue() === props.value) return;
    const position = editor.getPosition();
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

  return <div className="monaco-formula-shell"><div ref={containerRef} className="monaco-formula-editor" /><div className="formula-editor-status"><span>Enter / Tab 接受补全</span><span>Ctrl+Space 主动提示</span><span>Ctrl+S 保存</span></div></div>;
});

export default FormulaEditor;
