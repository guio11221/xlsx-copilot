import {
  adjustFormula,
  EXCEL,
  formatRuleRange,
  MAX_LIST_TEXT,
  parseAddress,
  parseRange,
  type Area,
  type Comparison,
  type ConditionalFormat,
  type RuleStyle,
  type Validation,
} from "@xlsx-copilot/core";
import type { TranslatedFormula } from "./formulas.ts";
import { readColor } from "./styles.ts";
import { isTrue, readXml, type Attributes } from "./xml.ts";

/** Uma regra de formatação condicional como está no arquivo. */
export interface RawCondition {
  areas: Area[];
  attributes: Attributes;
  formulas: string[];
  /** Os pontos e as cores de uma escala ou de uma barra. */
  stops: Attributes[];
  colors: Attributes[];
}

export interface RawValidation {
  areas: Area[];
  attributes: Attributes;
  formulas: string[];
}

/** As regras de uma aba que foram entendidas, e se alguma ficou de fora ou mudou. */
export interface TranslatedRules<Rule> {
  rules: Rule[];
  isMissing: boolean;
  isSimplified: boolean;
}

/** O teto do documento para cada aba. */
const MAX_RULES = 2000;

const OPERATORS: Record<string, Comparison> = {
  equal: "equal",
  notEqual: "notEqual",
  greaterThan: "greater",
  greaterThanOrEqual: "greaterOrEqual",
  lessThan: "less",
  lessThanOrEqual: "lessOrEqual",
  between: "between",
  notBetween: "notBetween",
};

/** @example readAreas("A1:B3 D5") // duas áreas */
export function readAreas(source: string): Area[] {
  return source.split(/\s+/).flatMap((text) => {
    const cell = parseAddress(text);
    return cell ? { top: cell.row, bottom: cell.row, left: cell.col, right: cell.col } : (parseRange(text) ?? wholeLines(text) ?? []);
  });
}

/** Colunas ou linhas inteiras, como `B:B`. */
function wholeLines(text: string): Area | null {
  const [from = "", to = ""] = text.split(":");
  return /^[A-Z]+$/i.test(from) ? parseRange(`${from}1:${to}${EXCEL.maxRows}`) : /^\d+$/.test(from) ? parseRange(`A${from}:XFD${to}`) : null;
}

/** Junta as regras de uma aba, conforme as marcas aparecem no XML dela. */
export class RuleCollector {
  readonly conditions: RawCondition[] = [];
  readonly validations: RawValidation[] = [];
  #areas: Area[] = [];
  #open: RawCondition | RawValidation | null = null;

  open(name: string, attributes: () => Attributes): void {
    const { conditions, validations } = this;
    if (name === "conditionalFormatting") this.#areas = readAreas(attributes().sqref ?? "");
    else if (name === "cfRule") conditions.push((this.#open = { areas: this.#areas, attributes: attributes(), formulas: [], stops: [], colors: [] }));
    else if (name === "dataValidation") validations.push((this.#open = { areas: readAreas(attributes().sqref ?? ""), attributes: attributes(), formulas: [] }));
    else if (this.#open && "stops" in this.#open) {
      if (name === "cfvo") this.#open.stops.push(attributes());
      if (name === "color") this.#open.colors.push(attributes());
    }
  }

  /** Diz se o texto dentro da marca faz parte de uma regra. */
  wants(name: string): boolean {
    return this.#open !== null && /^(formula[12]?|sqref)$/.test(name);
  }

  close(name: string, text: string): void {
    if (name === "cfRule" || name === "dataValidation") this.#open = null;
    else if (!this.#open) return;
    // As marcas `x14` trazem as células em uma marca, e não em um atributo.
    else if (name === "sqref") this.#open.areas = readAreas(text);
    else this.#open.formulas[name === "formula2" ? 1 : this.#open.formulas.length] = text;
  }
}

/**
 * O Excel guarda à parte as validações que usam células de outra aba, em uma
 * extensão que o resto da leitura pula.
 */
export function readExtendedValidations(source: string): RawValidation[] {
  const [part] = /<x14:dataValidations[\s>][\s\S]*?<\/x14:dataValidations>/.exec(source) ?? [];
  if (part === undefined) return [];
  const collector = new RuleCollector();
  let text = "";
  readXml(part, {
    open(name, attributes) {
      collector.open(name, attributes);
      if (name !== "f") text = "";
    },
    text: (content) => void (text += content),
    close: (name) => {
      if (name === "f") return;
      collector.close(name, text.trim());
    },
  });
  return collector.validations;
}

type Translate = (formula: string) => TranslatedFormula;

/** Passa as regras de formatação condicional para as do nosso documento. */
export function translateConditions(found: readonly RawCondition[], looks: readonly RuleStyle[], theme: readonly string[], translate: Translate): TranslatedRules<ConditionalFormat> {
  const result: TranslatedRules<ConditionalFormat> = { rules: [], isMissing: false, isSimplified: false };
  const ordered = found.toSorted((a, b) => Number(a.attributes.priority ?? 0) - Number(b.attributes.priority ?? 0));
  for (const raw of ordered) {
    const { attributes, areas } = raw;
    const formulas = translateAll(raw.formulas, translate);
    const style = looks[Number(attributes.dxfId)] ?? {};
    const rule = translateCondition(raw, formulas, style, theme);
    // Uma média ou um "10 maiores" de várias áreas é uma conta só, e separá-las mudaria o resultado.
    const isLocal = rule !== null && ["compare", "text", "blank", "error", "formula"].includes(rule.type);
    if (!rule || areas.length === 0 || (areas.length > 1 && !isLocal) || result.rules.length + areas.length > MAX_RULES) {
      result.isMissing = true;
      continue;
    }
    if (rule.type === "scale" || rule.type === "bar") result.isSimplified ||= !hasStandardStops(raw);
    const stop = isTrue(attributes.stopIfTrue) && "style" in rule ? { stop: true } : {};
    result.rules.push(...splitAreas({ ...rule, ...stop } as ConditionalFormat, areas));
  }
  return result;
}

/** Sem o intervalo, que é preenchido depois. */
function translateCondition({ attributes, colors }: RawCondition, formulas: string[] | null, style: RuleStyle, theme: readonly string[]): ConditionalFormat | null {
  const base = { range: "", style };
  const { type = "", operator = "", text } = attributes;
  const formula = formulas?.[0];
  const byFormula = (): ConditionalFormat | null => (formula === undefined ? null : { ...base, type: "formula", formula });
  const withText = (kind: "contains" | "notContains" | "beginsWith" | "endsWith"): ConditionalFormat | null =>
    text !== undefined && text !== "" && text.length <= 255 && !/[*?~]/.test(text) ? { ...base, type: "text", operator: kind, text } : byFormula();
  switch (type) {
    case "cellIs": {
      const comparison = OPERATORS[operator];
      if (!comparison || formula === undefined) return null;
      const other = comparison === "between" || comparison === "notBetween" ? formulas?.[1] : undefined;
      if (/etween$/.test(comparison) && other === undefined) return null;
      return { ...base, type: "compare", operator: comparison, value: formula, ...(other !== undefined && { other }) };
    }
    case "containsText":
      return withText("contains");
    case "notContainsText":
      return withText("notContains");
    case "beginsWith":
    case "endsWith":
      return withText(type);
    case "top10": {
      const count = Math.min(Math.max(Math.trunc(Number(attributes.rank ?? 10)) || 10, 1), 1000);
      return { ...base, type: "top", count, ...(isTrue(attributes.percent) && { percent: true }), ...(isTrue(attributes.bottom) && { bottom: true }) };
    }
    case "aboveAverage":
      if (attributes.stdDev !== undefined || isTrue(attributes.equalAverage)) return null;
      return { ...base, type: "average", ...(attributes.aboveAverage !== undefined && !isTrue(attributes.aboveAverage) && { below: true }) };
    case "duplicateValues":
      return { ...base, type: "duplicate" };
    case "uniqueValues":
      return { ...base, type: "duplicate", unique: true };
    case "containsBlanks":
      return { ...base, type: "blank" };
    case "notContainsBlanks":
      return { ...base, type: "blank", filled: true };
    case "containsErrors":
      return { ...base, type: "error" };
    case "expression":
    case "notContainsErrors":
    case "timePeriod":
      return byFormula();
    case "colorScale": {
      const read = colors.map((color) => readColor(color, theme));
      return (read.length === 2 || read.length === 3) && read.every((color) => color !== undefined) ? { range: "", type: "scale", colors: read } : null;
    }
    case "dataBar": {
      const color = readColor(colors[0] ?? {}, theme);
      return color ? { range: "", type: "bar", color } : null;
    }
    default:
      return null;
  }
}

/** Se a escala vai do menor ao maior valor, passando pela mediana, e a barra parte do zero. */
function hasStandardStops({ attributes, stops }: RawCondition): boolean {
  const [first, ...rest] = stops;
  if (attributes.type === "dataBar") return first?.type === "num" && Number(first.val) === 0 && rest[0]?.type === "max";
  const middle = rest.length === 2 ? rest[0] : null;
  return first?.type === "min" && rest.at(-1)?.type === "max" && (!middle || (middle.type === "percentile" && Number(middle.val) === 50));
}

/** Passa as validações para as do nosso documento. */
export function translateValidations(found: readonly RawValidation[], translate: Translate): TranslatedRules<Validation> {
  const result: TranslatedRules<Validation> = { rules: [], isMissing: false, isSimplified: false };
  const taken: Area[] = [];
  for (const { areas, attributes, formulas } of found) {
    const { type = "none", operator = "between", errorStyle } = attributes;
    const message = (title: string | undefined, text: string | undefined, max: number) =>
      text === undefined || text === "" ? undefined : { ...(title && { title: title.slice(0, 32) }), text: text.slice(0, max) };
    const prompt = isTrue(attributes.showInputMessage) ? message(attributes.promptTitle, attributes.prompt, 255) : undefined;
    const error = message(attributes.errorTitle, attributes.error, 225);
    // Sem a mensagem de erro, o Excel aceita qualquer valor, e a regra só serve para a lista e o aviso.
    const level: Validation["level"] = !isTrue(attributes.showErrorMessage) ? "information" : errorStyle === "warning" || errorStyle === "information" ? errorStyle : undefined;
    const base = { range: "", ...(!isTrue(attributes.allowBlank) && { required: true }), ...(level && { level }), ...(prompt && { prompt }), ...(error && { error }) };
    const rule = translateValidation(type, operator, formulas, base, translate);
    const isFree = areas.every((area) => !taken.some((other) => area.left <= other.right && other.left <= area.right && area.top <= other.bottom && other.top <= area.bottom));
    if (!rule || areas.length === 0 || !isFree || result.rules.length + areas.length > MAX_RULES) {
      // "Qualquer valor", sem aviso nenhum, não é uma regra.
      if (type !== "none" || prompt) result.isMissing = true;
      continue;
    }
    taken.push(...areas);
    result.rules.push(...splitAreas(rule, areas));
  }
  return result;
}

const LIMITED = { whole: "integer", decimal: "number", date: "date", time: "time", textLength: "length" } as const;

function translateValidation(type: string, operator: string, source: readonly string[], base: Pick<Validation, "range" | "required" | "level" | "prompt" | "error">, translate: Translate): Validation | null {
  if (type === "list") {
    const text = source[0]?.trim() ?? "";
    const written = /^"((?:[^"]|"")*)"$/.exec(text);
    if (written) {
      const values = written[1]!.replaceAll('""', '"').split(",").map((value) => value.trim()).filter((value) => value !== "");
      return values.length > 0 && values.length <= 200 && values.join(",").length <= MAX_LIST_TEXT ? { ...base, type: "list", values } : null;
    }
    // Um intervalo solto não é uma fórmula. Dentro de uma função, ele passa pela mesma tradução das outras.
    const translated = translate(`ROWS(${text})`);
    const range = "formula" in translated ? /^ROWS\(((?:'(?:[^']|'')*'!|[^'!():,]+!)?\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)\)$/i.exec(translated.formula)?.[1] : undefined;
    return range !== undefined && isLine(range) ? { ...base, type: "list", source: range } : null;
  }
  const formulas = translateAll(source, translate);
  const [value, second] = formulas ?? [];
  if (value === undefined) return null;
  if (type === "custom") return { ...base, type: "formula", formula: value };
  const comparison = OPERATORS[operator];
  if (!comparison || !Object.hasOwn(LIMITED, type)) return null;
  const other = comparison === "between" || comparison === "notBetween" ? second : undefined;
  if (/etween$/.test(comparison) && other === undefined) return null;
  return { ...base, type: LIMITED[type as keyof typeof LIMITED], operator: comparison, value, ...(other !== undefined && { other }) };
}

/** As opções de uma lista ficam em uma coluna ou em uma linha só. */
function isLine(range: string): boolean {
  const plain = range.slice(range.lastIndexOf("!") + 1).replaceAll("$", "").toUpperCase();
  const area = plain.includes(":") ? parseRange(plain) : null;
  return !area || area.left === area.right || area.top === area.bottom;
}

function translateAll(formulas: readonly string[], translate: Translate): string[] | null {
  const translated = formulas.filter((formula) => formula !== "").map(translate);
  return translated.every((result) => "formula" in result) ? translated.map((result) => result.formula) : null;
}

const FORMULA_FIELDS = ["value", "other", "formula", "source"] as const;

/** Uma regra por área. As fórmulas do arquivo valem para o canto do conjunto, e passam a valer para o de cada uma. */
function splitAreas<Rule extends ConditionalFormat | Validation>(rule: Rule, areas: readonly Area[]): Rule[] {
  const top = Math.min(...areas.map((area) => area.top));
  const left = Math.min(...areas.map((area) => area.left));
  return areas.map((area) => {
    const moved: Record<string, unknown> = { ...rule, range: formatRuleRange(area) };
    for (const field of FORMULA_FIELDS) {
      const formula = moved[field];
      if (typeof formula === "string") moved[field] = adjustFormula(formula, { kind: "copy", rows: area.top - top, cols: area.left - left });
    }
    return moved as Rule;
  });
}
