"use client";

import {
  ArrowLeft, BookOpen, Braces, Check, Copy, FunctionSquare, Hash, ListTree,
  Plus, Search, X,
} from "lucide-react";
import { useEffect, useMemo, useRef, useState } from "react";
import { FORMULA_CONDITIONS, FORMULA_CONDITION_OPERATORS, FORMULA_FUNCTIONS } from "./formula-language";

type WikiFilter = "all" | "list" | "number";

interface FormulaParameterDoc {
  name: string;
  type: string;
  description: string;
}

const functionExamples: Record<string, string> = {
  start: "start(C, row => row.C is number, 1)",
  end: "end(C, row => row.C is number, 2)",
  filter: 'income.filter(row => value > 0 and row.A == "华东区")',
  map: "income.filter(row => value is number).map(row => value - row.D)",
  offset: "income.offset(1).dropLast()",
  signedBy: 'start(J, row => row.J == "期末").offset(1).signedBy(I)',
  dropFirst: "income.dropFirst(2).dropLast()",
  dropLast: "income.dropLast(2).dropFirst()",
  if: "if(mode > 0, start(C, row => row.C is number), end(C, row => row.C is number))",
  sum: "sum(income)",
  average: "average(income)",
  count: "count(income)",
  min: "min(income)",
  max: "max(income)",
};

const functionParameters: Record<string, FormulaParameterDoc[]> = {
  start: [
    { name: "column", type: "Column", description: "要搜索的列，例如 C" },
    { name: "condition", type: "Lambda", description: "逐行判断条件，可访问 row.A、row.B 等同行单元格" },
    { name: "index", type: "正整数", description: "从上往下第几个匹配项，默认 1" },
  ],
  end: [
    { name: "column", type: "Column", description: "要搜索的列，例如 C" },
    { name: "condition", type: "Lambda", description: "逐行判断条件，可访问 row.A、row.B 等同行单元格" },
    { name: "index", type: "正整数", description: "从下往上倒数第几个匹配项，默认 1" },
  ],
  filter: [
    { name: "column", type: "Column（函数写法）", description: "返回结果所属的目标列；链式写法使用当前 List，可省略此参数" },
    { name: "condition", type: "Lambda", description: "逐个判断元素；链式写法中 value 是当前 List 元素，row 可访问同行其他列" },
  ],
  map: [
    { name: "column/list", type: "Column / List（函数写法）", description: "要逐行转换的列或已有列表；链式写法使用当前 List，可省略此参数" },
    { name: "expression", type: "Lambda", description: "每个元素的新值表达式；链式写法中 value 是当前值，row 可读取同行其他列" },
  ],
  offset: [{ name: "rows", type: "整数", description: "整体移动的行数；正数向下，负数向上，0 不移动" }],
  signedBy: [
    { name: "directionColumn", type: "Column", description: "读取列表元素同行的方向列，例如 I" },
    { name: "positiveText", type: "Text", description: "匹配时取正绝对值，默认“借”" },
    { name: "negativeText", type: "Text", description: "匹配时取负绝对值，默认“贷”" },
  ],
  dropFirst: [{ name: "count", type: "非负整数", description: "从开头舍弃的元素数量，默认 1" }],
  dropLast: [{ name: "count", type: "非负整数", description: "从末尾舍弃的元素数量，默认 1" }],
  if: [
    { name: "condition", type: "Boolean", description: "类型判断、比较或逻辑组合条件" },
    { name: "whenTrue", type: "Number / List", description: "条件成立时返回的结果" },
    { name: "whenFalse", type: "Number / List", description: "条件不成立时返回的结果，类型必须与字段一致" },
  ],
  sum: [{ name: "list", type: "List", description: "要求和的列表字段或列表表达式" }],
  average: [{ name: "list", type: "List", description: "要计算数值平均值的列表" }],
  count: [{ name: "list", type: "List", description: "要统计非空元素数量的列表" }],
  min: [{ name: "list", type: "List", description: "要查找最小数值的列表" }],
  max: [{ name: "list", type: "List", description: "要查找最大数值的列表" }],
};

const syntaxTopics = [
  {
    id: "cells",
    title: "单元格与范围",
    type: "基础语法",
    description: "单元格使用 Excel 地址；冒号连接两个位置形成有方向的连续范围。左端点位于右端点之后，或 start/end 找不到位置返回 null 时，结果都是空列表；固定地址即使内容为空也仍是有效端点。",
    examples: ["A1", "A1:A10", "F2:end(F, row => row.F is number)"],
  },
  {
    id: "lists",
    title: "列表创建与拼接",
    type: "List",
    description: "方括号创建列表，可组合单元格、范围、List 字段和其他 List 公式；[] 是空列表。+ 会按从左到右的顺序拼接两个 List；- 会将右侧 List 的数值逐项取负后再拼接。两种运算都保留元素的来源单元格。List 后可继续链式调用 filter()、map()、offset()、signedBy()、dropFirst() 和 dropLast()。",
    examples: ["[]", "[A1:A10, C1, income]", "gold + money", "gold - money", "(gold - money).dropFirst(1)"],
  },
  {
    id: "fields",
    title: "引用字段",
    type: "字段",
    description: "直接使用字段名称引用结果。Number 的 + 和 - 是数值加减；List 的 + 是有序拼接，List 的 - 是右侧列表取负后拼接。List 也可以先聚合或继续参与 List 公式。",
    examples: ["revenue - cost", "sum(income) + adjustment", "income + refund", "income - cost"],
  },
  {
    id: "lambda",
    title: "行 Lambda",
    type: "条件",
    description: "row 代表当前元素所在行；row.A、row.B 可访问同行的其他列。参数名可以自定义。",
    examples: ['row => row.A == "华东区"', "item => item.C is number and item.C > item.D"],
  },
  {
    id: "operators",
    title: "运算符与优先级",
    type: "List / Number / 条件",
    description: "Number 先计算括号和乘除，再计算加减。List 的 + 按顺序拼接，- 将右侧 List 取负后拼接；连续加减按从左到右的顺序处理。链式方法优先作用于紧邻的 List，用括号可先完成列表加减再链式处理。比较产生条件，not、and、or 依次组合条件。",
    examples: ["gold - money + adjustment", "gold - money.dropLast(1)", "(gold - money).dropLast(1)", "(revenue - cost) * rate"],
  },
  {
    id: "types",
    title: "类型规则",
    type: "List / Number",
    description: "字段最外层结果必须符合所选类型。Number 公式直接引用空白单元格时按 0 计算；仅含一个元素的 List 在元素是数字、数字文本或空白时会自动转为 Number，空白转为 0。空列表或多元素 List 仍需先聚合。start/end 未匹配时仍返回 null，需先用 is null 判断。",
    examples: ["I4 + 10", "singleCellList + 10", "sum(income) - sum(cost)", "if(missingValue is null, 0, missingValue)", "if(mode > 0, income, [])"],
  },
];

interface FormulaWikiProps {
  onBack(): void;
  onCreateField(): void;
}

export default function FormulaWiki({ onBack, onCreateField }: FormulaWikiProps) {
  const [query, setQuery] = useState("");
  const [filter, setFilter] = useState<WikiFilter>("all");
  const [copied, setCopied] = useState<string | null>(null);
  const copyTimerRef = useRef<number | null>(null);
  const normalizedQuery = query.trim().toLocaleLowerCase("zh-CN");

  useEffect(() => () => {
    if (copyTimerRef.current) window.clearTimeout(copyTimerRef.current);
  }, []);

  const visibleFunctions = useMemo(() => FORMULA_FUNCTIONS.filter((item) => {
    if (filter !== "all" && !item.availableFor.includes(filter)) return false;
    if (!normalizedQuery) return true;
    return [item.name, item.signature, item.description, item.detail, item.returns, functionExamples[item.name]]
      .join(" ").toLocaleLowerCase("zh-CN").includes(normalizedQuery);
  }), [filter, normalizedQuery]);

  const visibleTopics = useMemo(() => syntaxTopics.filter((topic) => {
    if (!normalizedQuery) return true;
    return [topic.title, topic.type, topic.description, ...topic.examples]
      .join(" ").toLocaleLowerCase("zh-CN").includes(normalizedQuery);
  }), [normalizedQuery]);

  const copyExample = async (key: string, example: string) => {
    await navigator.clipboard.writeText(example);
    setCopied(key);
    if (copyTimerRef.current) window.clearTimeout(copyTimerRef.current);
    copyTimerRef.current = window.setTimeout(() => setCopied(null), 1400);
  };

  const resultCount = visibleFunctions.length + visibleTopics.length;

  return <section className="formula-wiki-stage" aria-label="公式 Wiki">
    <header className="formula-wiki-header">
      <div className="formula-wiki-breadcrumb"><button onClick={onBack}><ArrowLeft size={14} /> 返回表格</button><span>/</span><span>公式 Wiki</span></div>
      <button className="formula-wiki-create" onClick={onCreateField}><Plus size={14} /> 新建公式字段</button>
    </header>

    <div className="formula-wiki-scroll">
      <div className="formula-wiki-content">
        <section className="formula-wiki-hero" id="formula-wiki-start">
          <div>
            <span className="wiki-kicker"><BookOpen size={14} /> Formula Language</span>
            <h1>公式 Wiki</h1>
            <p>Excel 字段解析器的完整公式手册。查找 List、Number、动态范围、行 Lambda、条件判断与聚合函数的实际用法。</p>
          </div>
          <div className="wiki-hero-stats">
            <span><strong>{FORMULA_FUNCTIONS.length}</strong> 个函数</span>
            <span><strong>2</strong> 种字段类型</span>
            <span><strong>{FORMULA_CONDITIONS.length}</strong> 个条件模板</span>
          </div>
        </section>

        <div className="formula-wiki-search-row">
          <label className="formula-wiki-search"><Search size={16} /><input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="搜索函数、语法或示例，例如 filter、Lambda、列表……" />{query && <button aria-label="清空搜索" onClick={() => setQuery("")}><X size={14} /></button>}</label>
          <div className="formula-wiki-filters" role="group" aria-label="按字段类型筛选">
            {(["all", "list", "number"] as const).map((item) => <button key={item} className={filter === item ? "active" : ""} aria-pressed={filter === item} onClick={() => setFilter(item)}>{item === "all" ? "全部" : item.toUpperCase()}</button>)}
          </div>
          <small>{resultCount} 项结果</small>
        </div>

        {visibleTopics.length > 0 && <section className="formula-wiki-section" id="formula-wiki-syntax">
          <div className="wiki-section-title"><Braces size={17} /><div><h2>语法基础</h2><p>字段公式中可直接使用的组成元素与类型规则</p></div></div>
          <div className="wiki-topic-grid">{visibleTopics.map((topic) => <article key={topic.id} id={`wiki-topic-${topic.id}`} className="wiki-topic-card">
            <span>{topic.type}</span><h3>{topic.title}</h3><p>{topic.description}</p>
            <div>{topic.examples.map((example) => <code key={example}>{example}</code>)}</div>
          </article>)}</div>
        </section>}

        {visibleFunctions.length > 0 && <section className="formula-wiki-section" id="formula-wiki-functions">
          <div className="wiki-section-title"><FunctionSquare size={17} /><div><h2>函数参考</h2><p>签名、参数、返回类型和可直接复制的示例</p></div></div>
          <div className="wiki-function-list">{visibleFunctions.map((item) => {
            const example = functionExamples[item.name];
            const parameters = functionParameters[item.name] ?? [];
            return <article key={item.name} id={`wiki-function-${item.name}`} className="wiki-function-card">
              <header><div><code>{item.name}()</code><div>{item.availableFor.map((type) => <span key={type} className={`type-pill ${type}`}>{type.toUpperCase()}</span>)}</div></div><span>返回 <strong>{item.returns}</strong></span></header>
              <h3>{item.description}</h3>
              <code className="wiki-signature">{item.signature}</code>
              <p>{item.detail}</p>
              <div className="wiki-parameter-table" role="table" aria-label={`${item.name} 参数`}>
                {parameters.map((parameter) => <div key={parameter.name} role="row"><code role="cell">{parameter.name}</code><span role="cell">{parameter.type}</span><p role="cell">{parameter.description}</p></div>)}
              </div>
              <div className="wiki-example"><span>示例</span><code>{example}</code><button aria-label={`复制 ${item.name} 示例`} onClick={() => void copyExample(item.name, example)}>{copied === item.name ? <Check size={13} /> : <Copy size={13} />}{copied === item.name ? "已复制" : "复制"}</button></div>
            </article>;
          })}</div>
        </section>}

        {!resultCount && <section className="formula-wiki-empty"><Search size={24} /><h2>没有找到相关内容</h2><p>尝试搜索函数名、字段类型、Lambda 或运算符。</p><button onClick={() => { setQuery(""); setFilter("all"); }}>清除筛选</button></section>}

        {!normalizedQuery && filter === "all" && <section className="formula-wiki-section" id="formula-wiki-conditions">
          <div className="wiki-section-title"><ListTree size={17} /><div><h2>条件速查</h2><p>用于 start、end、filter 和 if 的判断表达式</p></div></div>
          <div className="wiki-condition-grid">
            <article><h3><Hash size={14} /> 类型与比较</h3>{FORMULA_CONDITIONS.map((condition) => <div key={condition.label}><code>{condition.label}</code><span>{condition.description}</span></div>)}</article>
            <article><h3><Braces size={14} /> 逻辑组合</h3>{FORMULA_CONDITION_OPERATORS.map((operator) => <div key={operator.label}><code>{operator.label}</code><span>{operator.description}</span></div>)}<div><code>( condition )</code><span>使用括号明确计算顺序</span></div></article>
          </div>
        </section>}
      </div>
    </div>
  </section>;
}
