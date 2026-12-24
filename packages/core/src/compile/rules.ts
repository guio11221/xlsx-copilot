import type { Comparison, ConditionalFormat, NumericFormat, RuleStyle, Validation } from "@xlsx-copilot/spec";
import type { AnalyzedRule } from "../analysis/rules.ts";
import { formatAddress, type Area, type Position } from "../excel/address.ts";
import { serialToDate } from "../excel/dates.ts";
import { displayValue } from "../excel/display.ts";
import type { Expression } from "../formula/ast.ts";
import { compare, toBoolean, toText } from "../formula/convert.ts";
import { evaluate } from "../formula/evaluate.ts";
import { printFormula } from "../formula/print.ts";
import type { CellReader } from "../formula/range-view.ts";
import { isSameEverywhere, shiftExpression } from "../formula/shift.ts";
import { percentile } from "../formula/statistics.ts";
import { isError, type CellValue } from "../formula/values.ts";
import type { CompiledRule } from "./compiled.ts";

/** O que a formatação condicional muda em uma célula, com todas as regras somadas. */
export interface RuleLook {
  style?: RuleStyle;
  /** Uma barra atrás do valor. `size` vai de 0 a 1. */
  bar?: { color: string; size: number };
}

/** Uma opção de uma lista de validação. */
export interface ListOption {
  text: string;
  /** O valor da célula de onde ela veio. Uma data vem como `2026-12-23`. */
  value: string | number | boolean;
  format?: NumericFormat;
}

/** Leitura das células de uma aba, e das outras pelo nome. */
export type SheetReaders = (sheet: string | undefined) => CellReader;

/** Um intervalo maior que este só é percorrido até onde a aba tem conteúdo. */
const MAX_EMPTY_CELLS = 20_000;

export const compileRule = <Rule>({ rule, area, formulas }: AnalyzedRule<Rule>): CompiledRule<Rule> => ({ rule, area, formulas: formulas.map((formula) => printFormula(formula, () => "#REF!")) });

/** Aplica as regras de formatação condicional. O resultado tem só as células que mudam, pelo endereço. */
export function applyRules(rules: readonly AnalyzedRule<ConditionalFormat>[], cellsOf: SheetReaders, used: Area): Map<string, RuleLook> {
  const looks = new Map<string, RuleLook>();
  const stopped = new Set<string>();
  const reader = cellsOf(undefined);
  for (const { rule, area, formulas } of rules) {
    const part = usedPart(area, used);
    if (!part) continue;
    const look = prepare(rule, area, formulas, reader, cellsOf);
    if (!look) continue;
    for (let row = part.top; row <= part.bottom; row++) {
      for (let col = part.left; col <= part.right; col++) {
        const found = look(reader.at(row, col), { row, col });
        if (!found) continue;
        const address = formatAddress({ row, col });
        if (stopped.has(address)) continue;
        const before = looks.get(address);
        // Vale a primeira regra que mudou cada coisa.
        const style = found.style && { ...found.style, ...before?.style };
        looks.set(address, { ...found, ...before, ...(style && { style }) });
        if ("stop" in rule && rule.stop) stopped.add(address);
      }
    }
  }
  return looks;
}

/** O pedaço de um intervalo que vale a pena percorrer. `null` se não sobrar nada. */
function usedPart(area: Area, used: Area): Area | null {
  if ((area.bottom - area.top + 1) * (area.right - area.left + 1) <= MAX_EMPTY_CELLS) return area;
  const part = { ...area, bottom: Math.min(area.bottom, used.bottom), right: Math.min(area.right, used.right) };
  return part.bottom >= part.top && part.right >= part.left ? part : null;
}

type Look = (value: CellValue, position: Position) => RuleLook | null;

/** Resolve uma vez o que vale para o intervalo inteiro, como a média, e devolve a conta de cada célula. */
function prepare(rule: ConditionalFormat, area: Area, formulas: readonly Expression[], reader: CellReader, cellsOf: SheetReaders): Look | null {
  const styled = (test: (value: CellValue, position: Position) => boolean): Look => {
    const { style } = rule as Extract<ConditionalFormat, { style: unknown }>;
    return (value, position) => (test(value, position) ? { style } : null);
  };
  switch (rule.type) {
    case "compare": {
      const limits = formulas.map((formula) => createFormula(formula, area, cellsOf));
      return styled((value, position) => isWithin(value, rule.operator, limits.map((limit) => limit(position))));
    }
    case "formula": {
      const run = createFormula(formulas[0]!, area, cellsOf);
      return styled((_, position) => isTrue(run(position)));
    }
    case "text": {
      const wanted = rule.text.toLowerCase();
      const tests = {
        contains: (text: string) => text.includes(wanted),
        notContains: (text: string) => !text.includes(wanted),
        beginsWith: (text: string) => text.startsWith(wanted),
        endsWith: (text: string) => text.endsWith(wanted),
      };
      return styled((value) => (isError(value) ? rule.operator === "notContains" : tests[rule.operator](toText(value).toLowerCase())));
    }
    case "blank":
      return styled((value) => (!isError(value) && toText(value).trim() === "") !== (rule.filled ?? false));
    case "error":
      return styled(isError);
    case "duplicate": {
      const counts = new Map<string, number>();
      for (const { value } of filled(reader, area)) {
        const key = duplicateKey(value);
        if (key !== null) counts.set(key, (counts.get(key) ?? 0) + 1);
      }
      return styled((value) => {
        const count = counts.get(duplicateKey(value) ?? "\0") ?? 0;
        return rule.unique ? count === 1 : count > 1;
      });
    }
  }

  const numbers = numbersIn(reader, area);
  if (numbers.length === 0) return null;
  const isNumber = (value: CellValue): value is number => typeof value === "number";
  const max = numbers.reduce((a, b) => Math.max(a, b));
  switch (rule.type) {
    case "top": {
      const sorted = numbers.toSorted((a, b) => (rule.bottom ? a - b : b - a));
      const count = rule.percent ? Math.max(Math.floor((numbers.length * Math.min(rule.count, 100)) / 100), 1) : rule.count;
      const limit = sorted[Math.min(count, sorted.length) - 1]!;
      return styled((value) => isNumber(value) && (rule.bottom ? value <= limit : value >= limit));
    }
    case "average": {
      const average = numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
      return styled((value) => isNumber(value) && (rule.below ? compare(value, average) < 0 : compare(value, average) > 0));
    }
    case "scale": {
      const min = numbers.reduce((a, b) => Math.min(a, b));
      const middle = percentile(numbers.map((value) => ({ value, isCell: true })), 0.5);
      const stops = rule.colors.length === 2 || typeof middle !== "number" ? [min, max] : [min, middle, max];
      const colors = stops.length === rule.colors.length ? rule.colors : [rule.colors[0]!, rule.colors.at(-1)!];
      return (value) => (isNumber(value) ? { style: { fill: colorAt(value, stops, colors) } } : null);
    }
    case "bar":
      return (value) => (isNumber(value) && value > 0 && max > 0 ? { bar: { color: rule.color, size: value / max } } : null);
  }
}

function* filled(reader: CellReader, { top, left, bottom, right }: Area): Iterable<{ value: CellValue }> {
  const at = (row: number, col: number) => ({ row, col, fixedRow: true, fixedCol: true });
  yield* reader.within(at(top, left), at(bottom, right));
}

const numbersIn = (reader: CellReader, area: Area): number[] => [...filled(reader, area)].flatMap(({ value }) => (typeof value === "number" ? [value] : []));

function duplicateKey(value: CellValue): string | null {
  return value === null || value === "" || isError(value) ? null : toText(value).toLowerCase();
}

/** Uma fórmula de regra, que muda conforme a célula. A que não muda é calculada uma vez só. */
function createFormula(formula: Expression, area: Area, cellsOf: SheetReaders): (position: Position) => CellValue {
  if (isSameEverywhere(formula)) {
    const value = evaluate(formula, () => null, cellsOf, { row: area.top, col: area.left });
    return () => value;
  }
  return ({ row, col }) => evaluate(shiftExpression(formula, row - area.top, col - area.left), () => null, cellsOf, { row, col });
}

function isTrue(value: CellValue): boolean {
  return toBoolean(value) === true;
}

function isWithin(value: CellValue, operator: Comparison, limits: readonly CellValue[]): boolean {
  if (isError(value) || limits.some(isError)) return false;
  const [first = null, second = null] = limits as Exclude<CellValue, { error: unknown }>[];
  const difference = compare(value, first);
  switch (operator) {
    case "equal":
      return difference === 0;
    case "notEqual":
      return difference !== 0;
    case "greater":
      return difference > 0;
    case "greaterOrEqual":
      return difference >= 0;
    case "less":
      return difference < 0;
    case "lessOrEqual":
      return difference <= 0;
    case "between":
    case "notBetween": {
      // Os limites podem vir em qualquer ordem, como no Excel.
      const [low, high] = compare(first, second) <= 0 ? [first, second] : [second, first];
      return (compare(value, low) >= 0 && compare(value, high) <= 0) === (operator === "between");
    }
  }
}

/** A cor de um valor entre os pontos da escala. */
function colorAt(value: number, stops: readonly number[], colors: readonly string[]): string {
  let index = 0;
  while (index < stops.length - 2 && value > stops[index + 1]!) index++;
  const [from, to] = [stops[index]!, stops[index + 1]!];
  const share = to === from ? 0 : Math.min(Math.max((value - from) / (to - from), 0), 1);
  const channel = (offset: number) => {
    const [a, b] = [colors[index]!, colors[index + 1]!].map((color) => parseInt(color.slice(offset, offset + 2), 16)) as [number, number];
    return Math.round(a + (b - a) * share).toString(16).padStart(2, "0");
  };
  return `#${channel(1)}${channel(3)}${channel(5)}`.toUpperCase();
}

/** As validações de uma aba, prontas para conferir células. */
export class Validator {
  readonly #rules: readonly AnalyzedRule<Validation>[];
  readonly #cellsOf: SheetReaders;
  readonly #formatAt: (sheet: string | undefined, position: Position) => NumericFormat | undefined;

  constructor(rules: readonly AnalyzedRule<Validation>[], cellsOf: SheetReaders, formatAt: (sheet: string | undefined, position: Position) => NumericFormat | undefined) {
    this.#rules = rules;
    this.#cellsOf = cellsOf;
    this.#formatAt = formatAt;
  }

  #find({ row, col }: Position): AnalyzedRule<Validation> | undefined {
    return this.#rules.find(({ area }) => row >= area.top && row <= area.bottom && col >= area.left && col <= area.right);
  }

  /** A regra de uma célula. */
  ruleAt(position: Position): Validation | null {
    return this.#find(position)?.rule ?? null;
  }

  /** As opções da lista de uma célula. `null` se ela não tiver uma. */
  optionsAt(position: Position): ListOption[] | null {
    const found = this.#find(position);
    return found?.rule.type === "list" ? this.#options(found, position) : null;
  }

  isValid(position: Position): boolean {
    const found = this.#find(position);
    if (!found) return true;
    const { rule, area, formulas } = found;
    const value = this.#cellsOf(undefined).at(position.row, position.col);
    if (value === null || value === "") return !rule.required;
    if (isError(value)) return false;
    const run = (formula: Expression) => createFormula(formula, area, this.#cellsOf)(position);
    switch (rule.type) {
      case "list": {
        const text = toText(value);
        return this.#options(found, position).some((option) => (rule.values ? option.text === text : compare(this.#serial(option), value) === 0));
      }
      case "formula":
        return isTrue(run(formulas[0]!));
      case "length":
        return isWithin(toText(value).length, rule.operator, formulas.map(run));
      default:
        return typeof value === "number" && (rule.type !== "integer" || Number.isInteger(value)) && isWithin(value, rule.operator, formulas.map(run));
    }
  }

  #serial({ value, source }: ListOption & { source?: CellValue }): Exclude<CellValue, { error: unknown }> {
    return (source as number | undefined) ?? value;
  }

  #options({ rule, area, formulas }: AnalyzedRule<Validation>, { row, col }: Position): (ListOption & { source?: CellValue })[] {
    if (rule.type !== "list") return [];
    if (rule.values) return rule.values.map((text) => ({ text, value: text }));
    const node = shiftExpression(formulas[0]!, row - area.top, col - area.left);
    if (node.kind !== "range" && node.kind !== "cell") return [];
    const [from, to] = node.kind === "range" ? [node.from, node.to] : [node.ref, node.ref];
    const cells = [...this.#cellsOf(node.sheet).within(from, to)].sort((a, b) => a.row - b.row || a.col - b.col);
    return cells.flatMap(({ value, ...position }) => {
      if (value === null || value === "" || isError(value)) return [];
      const format = this.#formatAt(node.sheet, position);
      const date = format?.type === "date" && typeof value === "number" ? serialToDate(value) : null;
      return [{ text: displayValue(value, format), value: date ?? value, source: value, ...(format && { format }) }];
    });
  }
}

