import { formatRuleRange, parseRuleRange, previewWorkbook, type Comparison, type ConditionalFormat, type RuleStyle, type SheetSpec, type Validation } from "@xlsx-copilot/core";
import { fromRuleFormula, readRange, toRuleFormula } from "../document/rules.ts";
import { checkFormula, describeArea } from "../editing/references.ts";

export type ConditionType = ConditionalFormat["type"];
type TextOperator = Extract<ConditionalFormat, { type: "text" }>["operator"];

/** Uma regra de formatação condicional em edição, com tudo como foi digitado. */
export interface ConditionDraft {
  range: string;
  type: ConditionType;
  operator: Comparison;
  value: string;
  other: string;
  textOperator: TextOperator;
  text: string;
  count: string;
  percent: boolean;
  /** Os menores, abaixo da média, os únicos ou as preenchidas, conforme o tipo. */
  inverted: boolean;
  formula: string;
  colors: string[];
  bar: string;
  style: RuleStyle;
  stop: boolean;
}

export const RULE_STYLES: Record<string, RuleStyle> = {
  "Vermelho claro": { fill: "#FFC7CE", color: "#9C0006" },
  "Amarelo claro": { fill: "#FFEB9C", color: "#7A5600" },
  "Verde claro": { fill: "#C6EFCE", color: "#006100" },
  "Azul claro": { fill: "#DDEBF7", color: "#1F4E78" },
  "Vermelho forte": { fill: "#C00000", color: "#FFFFFF", bold: true },
  "Só o texto": { color: "#C00000", bold: true },
};

export const SCALES: Record<string, string[]> = {
  "Vermelho, amarelo e verde": ["#F8696B", "#FFEB84", "#63BE7B"],
  "Verde, amarelo e vermelho": ["#63BE7B", "#FFEB84", "#F8696B"],
  "Branco e verde": ["#FFFFFF", "#63BE7B"],
  "Branco e vermelho": ["#FFFFFF", "#F8696B"],
  "Branco e azul": ["#FFFFFF", "#5A8AC6"],
  "Azul, branco e vermelho": ["#5A8AC6", "#FFFFFF", "#F8696B"],
};

export const COMPARISONS: Record<Comparison, string> = {
  greater: "maior que",
  greaterOrEqual: "maior ou igual a",
  less: "menor que",
  lessOrEqual: "menor ou igual a",
  between: "entre",
  notBetween: "fora do intervalo entre",
  equal: "igual a",
  notEqual: "diferente de",
};

export const TEXT_OPERATORS: Record<TextOperator, string> = { contains: "contém", notContains: "não contém", beginsWith: "começa com", endsWith: "termina com" };

export const CONDITION_TYPES: Record<ConditionType, string> = {
  compare: "Valor da célula",
  text: "Texto da célula",
  top: "Maiores ou menores valores",
  average: "Acima ou abaixo da média",
  duplicate: "Valores repetidos ou únicos",
  blank: "Células vazias ou preenchidas",
  error: "Células com erro",
  formula: "Uma fórmula decide",
  scale: "Escala de cores",
  bar: "Barras de dados",
};

export const usesTwo = (operator: Comparison): boolean => operator === "between" || operator === "notBetween";

export function newCondition(type: ConditionType, range: string): ConditionDraft {
  return {
    range, type, operator: "greater", value: "", other: "", textOperator: "contains", text: "", count: "10", percent: false, inverted: false, formula: "=",
    colors: Object.values(SCALES)[0]!, bar: "#638EC6", style: Object.values(RULE_STYLES)[0]!, stop: false,
  };
}

export function editCondition(rule: ConditionalFormat): ConditionDraft {
  const draft = newCondition(rule.type, showRange(rule.range));
  if (rule.type === "scale") return { ...draft, colors: rule.colors };
  if (rule.type === "bar") return { ...draft, bar: rule.color };
  const base = { ...draft, style: rule.style, stop: rule.stop ?? false };
  switch (rule.type) {
    case "compare":
      return { ...base, operator: rule.operator, value: fromRuleFormula(rule.value), other: rule.other === undefined ? "" : fromRuleFormula(rule.other) };
    case "text":
      return { ...base, textOperator: rule.operator, text: rule.text };
    case "top":
      return { ...base, count: String(rule.count), percent: rule.percent ?? false, inverted: rule.bottom ?? false };
    case "average":
      return { ...base, inverted: rule.below ?? false };
    case "duplicate":
      return { ...base, inverted: rule.unique ?? false };
    case "blank":
      return { ...base, inverted: rule.filled ?? false };
    case "formula":
      return { ...base, formula: asFormula(rule.formula) };
    case "error":
      return base;
  }
}

export type Built<Rule> = { rule: Rule; error?: never } | { rule?: never; error: string };

/** Monta a regra, ou diz o que falta nela. */
export function buildCondition(draft: ConditionDraft, sheet: string, sheetNames: readonly string[]): Built<ConditionalFormat> {
  const area = readRange(draft.range);
  if (!area) return { error: BAD_RANGE };
  const range = formatRuleRange(area);
  const base = { range, style: draft.style, ...(draft.stop && { stop: true }) };
  const isInverted = draft.inverted;
  const make = (): Built<ConditionalFormat> => {
    switch (draft.type) {
      case "compare": {
        const limits = readLimits(draft, sheetNames);
        return "error" in limits ? limits : { rule: { ...base, type: "compare", operator: draft.operator, ...limits } };
      }
      case "text":
        return draft.text === "" ? { error: "Escreva o texto que a regra procura." } : { rule: { ...base, type: "text", operator: draft.textOperator, text: draft.text } };
      case "top": {
        const count = Number(draft.count);
        const max = draft.percent ? 100 : 1000;
        if (!Number.isInteger(count) || count < 1 || count > max) return { error: `A quantidade vai de 1 a ${max.toLocaleString("pt-BR")}.` };
        return { rule: { ...base, type: "top", count, ...(draft.percent && { percent: true }), ...(isInverted && { bottom: true }) } };
      }
      case "average":
        return { rule: { ...base, type: "average", ...(isInverted && { below: true }) } };
      case "duplicate":
        return { rule: { ...base, type: "duplicate", ...(isInverted && { unique: true }) } };
      case "blank":
        return { rule: { ...base, type: "blank", ...(isInverted && { filled: true }) } };
      case "error":
        return { rule: { ...base, type: "error" } };
      case "formula": {
        const read = readFormula(draft.formula, sheetNames);
        return "error" in read ? read : { rule: { ...base, type: "formula", formula: read.formula } };
      }
      case "scale":
        return { rule: { range, type: "scale", colors: draft.colors } };
      case "bar":
        return { rule: { range, type: "bar", color: draft.bar } };
    }
  };
  const built = make();
  if (built.rule && "style" in built.rule && Object.keys(draft.style).length === 0) return { error: "Escolha o que a regra muda na célula." };
  return checked(built, sheet, sheetNames, (rule) => ({ conditionalFormats: [rule] }));
}

export type ValidationType = Validation["type"];

export const VALIDATION_TYPES: Record<ValidationType, string> = {
  list: "Lista de opções",
  integer: "Número inteiro",
  number: "Número",
  date: "Data",
  time: "Hora",
  length: "Tamanho do texto",
  formula: "Uma fórmula decide",
};

/** Uma validação em edição, com tudo como foi digitado. */
export interface ValidationDraft {
  range: string;
  type: ValidationType;
  operator: Comparison;
  value: string;
  other: string;
  /** As opções, uma por linha, ou uma fórmula com o intervalo delas. */
  options: string;
  formula: string;
  required: boolean;
  level: "stop" | "warning" | "information";
  promptTitle: string;
  prompt: string;
  errorTitle: string;
  error: string;
}

export function newValidation(range: string): ValidationDraft {
  return { range, type: "list", operator: "between", value: "", other: "", options: "", formula: "=", required: false, level: "stop", promptTitle: "", prompt: "", errorTitle: "", error: "" };
}

export function editValidation(rule: Validation): ValidationDraft {
  const draft: ValidationDraft = {
    ...newValidation(showRange(rule.range)),
    type: rule.type,
    required: rule.required ?? false,
    level: rule.level ?? "stop",
    promptTitle: rule.prompt?.title ?? "",
    prompt: rule.prompt?.text ?? "",
    errorTitle: rule.error?.title ?? "",
    error: rule.error?.text ?? "",
  };
  if (rule.type === "list") return { ...draft, options: rule.values?.join("\n") ?? asFormula(rule.source ?? "") };
  if (rule.type === "formula") return { ...draft, formula: asFormula(rule.formula) };
  return { ...draft, operator: rule.operator, value: fromRuleFormula(rule.value, rule.type), other: rule.other === undefined ? "" : fromRuleFormula(rule.other, rule.type) };
}

export function buildValidation(draft: ValidationDraft, sheet: string, sheetNames: readonly string[]): Built<Validation> {
  const area = readRange(draft.range);
  if (!area) return { error: BAD_RANGE };
  const message = (title: string, text: string) => (text.trim() === "" ? undefined : { ...(title.trim() && { title: title.trim() }), text: text.trim() });
  const prompt = message(draft.promptTitle, draft.prompt);
  const error = message(draft.errorTitle, draft.error);
  const base = { range: formatRuleRange(area), ...(draft.required && { required: true }), ...(draft.level !== "stop" && { level: draft.level }), ...(prompt && { prompt }), ...(error && { error }) };
  const make = (): Built<Validation> => {
    if (draft.type === "list") {
      const options = draft.options.trim();
      if (options === "") return { error: "Escreva as opções, uma por linha, ou o intervalo em que elas estão, como =Listas!A2:A20." };
      if (options.startsWith("=")) return { rule: { ...base, type: "list", source: normalizeSource(options.slice(1).trim(), sheetNames) } };
      const values = [...new Set(options.split(/\n|;/).map((value) => value.trim()).filter((value) => value !== ""))];
      return { rule: { ...base, type: "list", values } };
    }
    if (draft.type === "formula") {
      const read = readFormula(draft.formula, sheetNames);
      return "error" in read ? read : { rule: { ...base, type: "formula", formula: read.formula } };
    }
    const limits = readLimits(draft, sheetNames);
    return "error" in limits ? limits : { rule: { ...base, type: draft.type, operator: draft.operator, ...limits } };
  };
  return checked(make(), sheet, sheetNames, (rule) => ({ validations: [rule] }));
}

const BAD_RANGE = "Escreva um intervalo, como B2:B50, ou uma coluna inteira, como B:B.";

/** O intervalo como a pessoa o conhece: `B:B`, e não `B1:B1048576`. */
export function showRange(range: string): string {
  const area = parseRuleRange(range);
  return area ? describeArea(area) : range;
}

const asFormula = (formula: string): string => {
  const shown = fromRuleFormula(formula);
  return shown.startsWith("=") ? shown : `=${shown}`;
};

/** Escreve o intervalo como o documento guarda: em maiúsculas, com o nome certo da aba. */
function normalizeSource(source: string, sheetNames: readonly string[]): string {
  const { text } = checkFormula(`=LINS(${source})`, sheetNames);
  return toRuleFormula(text).replace(/^ROWS\((.*)\)$/s, "$1").replace(/\$?[a-z]{1,3}\$?\d+(?=:|$)/gi, (address) => address.toUpperCase());
}

function readFormula(text: string, sheetNames: readonly string[]): { formula: string } | { error: string } {
  const typed = text.trim().startsWith("=") ? text.trim() : `=${text.trim()}`;
  if (typed === "=") return { error: "Escreva a fórmula. Ela vale para as células em que der VERDADEIRO." };
  const { text: fixed, error } = checkFormula(typed, sheetNames);
  return error === null ? { formula: toRuleFormula(fixed) } : { error };
}

function readLimits({ operator, value, other }: { operator: Comparison; value: string; other: string }, sheetNames: readonly string[]): { value: string; other?: string } | { error: string } {
  const read = (text: string) => (text.trim().startsWith("=") ? readFormula(text, sheetNames) : text.trim() === "" ? { error: "Preencha o valor da comparação." } : { formula: toRuleFormula(text) });
  const first = read(value);
  if ("error" in first) return first;
  if (!usesTwo(operator)) return { value: first.formula };
  const second = read(other);
  return "error" in second ? { error: value.trim() === "" ? second.error : "Preencha os dois valores da comparação, sem erros nas fórmulas." } : { value: first.formula, other: second.formula };
}

/** Passa a regra pela mesma conferência do documento, em abas vazias com os mesmos nomes. */
function checked<Rule>(built: Built<Rule>, sheet: string, sheetNames: readonly string[], place: (rule: Rule) => Partial<SheetSpec>): Built<Rule> {
  const { rule } = built;
  if (rule === undefined) return built;
  const { problems } = previewWorkbook({ version: 1, sheets: sheetNames.map((name) => ({ name, blocks: [], ...(name === sheet && place(rule)) })) });
  const problem = problems.find(({ path }) => /\.(conditionalFormats|validations)\[/.test(path));
  return problem ? { error: problem.message } : built;
}

/** @example describeCondition({ type: "compare", operator: "greater", value: "10", … }) // "Valor maior que 10" */
export function describeCondition(rule: ConditionalFormat): string {
  switch (rule.type) {
    case "compare":
      return `Valor ${describeLimits(rule)}`;
    case "text":
      return `Texto ${TEXT_OPERATORS[rule.operator]} "${rule.text}"`;
    case "top":
      return `${rule.count}${rule.percent ? "%" : ""} ${rule.bottom ? "menores" : "maiores"} valores`;
    case "average":
      return rule.below ? "Abaixo da média" : "Acima da média";
    case "duplicate":
      return rule.unique ? "Valores únicos" : "Valores repetidos";
    case "blank":
      return rule.filled ? "Células preenchidas" : "Células vazias";
    case "error":
      return "Células com erro";
    case "formula":
      return asFormula(rule.formula);
    case "scale":
      return "Escala de cores";
    case "bar":
      return "Barras de dados";
  }
}

function describeLimits({ operator, value, other }: { operator: Comparison; value: string; other?: string | undefined }, type?: ValidationType): string {
  return `${COMPARISONS[operator]} ${fromRuleFormula(value, type)}${other === undefined ? "" : ` e ${fromRuleFormula(other, type)}`}`;
}

/** O que dizer de um valor recusado quando a regra não tem uma mensagem própria. */
export function describeValidation(rule: Validation): string {
  switch (rule.type) {
    case "list":
      return "Escolha uma das opções da lista desta célula.";
    case "formula":
      return "Este valor não atende à regra desta célula.";
    case "length":
      return `Esta célula aceita textos com a quantidade de caracteres ${describeLimits(rule)}.`;
    default: {
      const kind = { integer: "um número inteiro", number: "um número", date: "uma data", time: "uma hora" }[rule.type];
      return `Esta célula aceita ${kind} ${describeLimits(rule, rule.type)}.`;
    }
  }
}
