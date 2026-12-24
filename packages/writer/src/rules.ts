import { formatAddress, formatRuleRange, toFileFormula, type Area, type CompiledRule, type Comparison, type ConditionalFormat, type Validation } from "@xlsx-copilot/core";
import type { StyleTable } from "./styles.ts";
import { escapeXml } from "./xml.ts";

const OPERATORS: Record<Comparison, string> = {
  equal: "equal",
  notEqual: "notEqual",
  greater: "greaterThan",
  greaterOrEqual: "greaterThanOrEqual",
  less: "lessThan",
  lessOrEqual: "lessThanOrEqual",
  between: "between",
  notBetween: "notBetween",
};

const TEXT_TYPES = { contains: "containsText", notContains: "notContainsText", beginsWith: "beginsWith", endsWith: "endsWith" } as const;
const VALIDATION_TYPES = { list: "list", integer: "whole", number: "decimal", date: "date", time: "time", length: "textLength", formula: "custom" } as const;

const formulaXml = (tag: string, formula: string): string => `<${tag}>${escapeXml(toFileFormula(formula))}</${tag}>`;
const firstOf = (area: Area): string => formatAddress({ row: area.top, col: area.left });
/** `attributes` com valor indefinido ficam de fora. */
const attributes = (values: Record<string, string | number | undefined>): string =>
  Object.entries(values).flatMap(([name, value]) => (value === undefined ? [] : [` ${name}="${escapeXml(String(value))}"`])).join("");

/** As regras de formatação condicional. A ordem delas vai na prioridade, que não pode se repetir na aba. */
export function* conditionalFormatsXml(rules: readonly CompiledRule<ConditionalFormat>[], styles: StyleTable): Generator<string> {
  for (const [index, { rule, area, formulas }] of rules.entries()) {
    yield `<conditionalFormatting sqref="${formatRuleRange(area)}">${ruleXml(rule, index + 1, firstOf(area), formulas, styles)}</conditionalFormatting>`;
  }
}

function ruleXml(rule: ConditionalFormat, priority: number, cell: string, formulas: readonly string[], styles: StyleTable): string {
  if (rule.type === "scale") {
    const stops = rule.colors.length === 3 ? ['type="min"', 'type="percentile" val="50"', 'type="max"'] : ['type="min"', 'type="max"'];
    return `<cfRule type="colorScale" priority="${priority}"><colorScale>${stops.map((stop) => `<cfvo ${stop}/>`).join("")}${rule.colors.map(colorXml).join("")}</colorScale></cfRule>`;
  }
  if (rule.type === "bar") {
    return `<cfRule type="dataBar" priority="${priority}"><dataBar minLength="0" maxLength="100"><cfvo type="num" val="0"/><cfvo type="max"/>${colorXml(rule.color)}</dataBar></cfRule>`;
  }
  const common = { dxfId: styles.differenceOf(rule.style), priority, stopIfTrue: rule.stop ? 1 : undefined };
  const write = (type: string, more: Record<string, string | number | undefined> = {}, written: readonly string[] = []) =>
    `<cfRule type="${type}"${attributes({ ...common, ...more })}>${written.map((formula) => formulaXml("formula", formula)).join("")}</cfRule>`;
  switch (rule.type) {
    case "compare":
      return write("cellIs", { operator: OPERATORS[rule.operator] }, formulas);
    case "text":
      return write(TEXT_TYPES[rule.operator], { operator: rule.operator === "contains" ? "containsText" : rule.operator === "notContains" ? "notContains" : rule.operator, text: rule.text }, [textFormula(rule, cell)]);
    case "top":
      return write("top10", { percent: rule.percent ? 1 : undefined, bottom: rule.bottom ? 1 : undefined, rank: rule.percent ? Math.min(rule.count, 100) : rule.count });
    case "average":
      return write("aboveAverage", { aboveAverage: rule.below ? 0 : undefined });
    case "duplicate":
      return write(rule.unique ? "uniqueValues" : "duplicateValues");
    case "blank":
      return write(rule.filled ? "notContainsBlanks" : "containsBlanks", {}, [`LEN(TRIM(${cell}))${rule.filled ? ">" : "="}0`]);
    case "error":
      return write("containsErrors", {}, [`ISERROR(${cell})`]);
    case "formula":
      return write("expression", {}, formulas);
  }
}

/** O Excel aplica a fórmula, e usa o texto só para mostrar a regra na janela dela. */
function textFormula({ operator, text }: Extract<ConditionalFormat, { type: "text" }>, cell: string): string {
  const quoted = `"${text.replaceAll('"', '""')}"`;
  // SEARCH entende `*` e `?` como curingas, e aqui eles são só texto.
  const searched = quoted.replace(/[~*?]/g, "~$&");
  switch (operator) {
    case "contains":
      return `NOT(ISERROR(SEARCH(${searched},${cell})))`;
    case "notContains":
      return `ISERROR(SEARCH(${searched},${cell}))`;
    case "beginsWith":
      return `LEFT(${cell},LEN(${quoted}))=${quoted}`;
    case "endsWith":
      return `RIGHT(${cell},LEN(${quoted}))=${quoted}`;
  }
}

const colorXml = (color: string): string => `<color rgb="FF${color.slice(1).toUpperCase()}"/>`;

export function* validationsXml(rules: readonly CompiledRule<Validation>[]): Generator<string> {
  if (rules.length === 0) return;
  yield `<dataValidations count="${rules.length}">`;
  for (const { rule, area, formulas } of rules) {
    const { prompt, error, level, required } = rule;
    const message = (text: string | undefined) => (text === undefined ? undefined : text.replace(/\r\n?/g, "\n"));
    const start = attributes({
      type: VALIDATION_TYPES[rule.type],
      errorStyle: level,
      operator: "operator" in rule && rule.operator !== "between" ? OPERATORS[rule.operator] : undefined,
      allowBlank: required ? undefined : 1,
      showInputMessage: prompt ? 1 : undefined,
      showErrorMessage: 1,
    });
    // Uma quebra de linha solta em um atributo viraria um espaço.
    const texts = attributes({ errorTitle: error?.title, error: message(error?.text), promptTitle: prompt?.title, prompt: message(prompt?.text), sqref: formatRuleRange(area) }).replaceAll("\n", "&#10;");
    yield `<dataValidation${start}${texts}>${formulas.map((formula, index) => formulaXml(`formula${index + 1}`, formula)).join("")}</dataValidation>`;
  }
  yield "</dataValidations>";
}
