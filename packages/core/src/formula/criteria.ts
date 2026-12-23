import { dateToSerial } from "../excel/dates.ts";
import type { BinaryOperator } from "./ast.ts";
import { compare, significant, toText } from "./convert.ts";
import { applyOperator } from "./operators.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

export interface Criterion {
  matches: (value: CellValue) => boolean;
  /** Em uma igualdade simples, as chaves (`criterionKey`) dos valores aceitos. Permite usar um índice. */
  keys?: string[];
}

/** Valores com a mesma chave atendem aos mesmos critérios de igualdade. */
export function criterionKey(value: Exclude<CellValue, CellError | null>): string {
  return typeof value === "number" ? `n${significant(value)}` : `t${toText(value).toLowerCase()}`;
}

/**
 * Critério de SUMIF, COUNTIFS e parecidas: um valor, uma comparação como
 * ">=10", ou um texto em que * e ? valem por outros caracteres.
 */
export function createCriterion(criterion: Exclude<CellValue, CellError>): Criterion {
  // Apontar para uma célula vazia vale como 0; o critério "" é que procura vazias.
  const [, operator = "", text = ""] = /^(<>|<=|>=|=|<|>)?([\s\S]*)$/.exec(toText(criterion ?? 0)) ?? [];
  const number = readNumber(text);
  const isPlain = !hasWildcard(text);
  const lower = text.toLowerCase();
  const pattern = isPlain ? null : wildcardPattern(text);
  const equals = (value: CellValue): boolean => {
    if (value === null) return text === "";
    if (isError(value)) return false;
    if (typeof value === "number") return number !== null && compare(value, number) === 0;
    return pattern ? pattern.test(toText(value)) : toText(value).toLowerCase() === lower;
  };
  if (operator === "<>") return { matches: (value) => !equals(value) };
  if (operator === "" || operator === "=") {
    // O critério "" também aceita as vazias, que não entram em um índice.
    if (!isPlain || text === "") return { matches: equals };
    return { matches: equals, keys: [`t${lower}`, ...(number === null ? [] : [criterionKey(number)])] };
  }
  const target = number ?? text;
  // Uma comparação só considera valores do mesmo tipo.
  return {
    matches: (value) =>
      typeof value === typeof target && applyOperator(operator as BinaryOperator, value as string | number, target) === true,
  };
}

/** Número, porcentagem ou data escritos no critério, como em ">=31/12/2025". */
function readNumber(text: string): number | null {
  const plain = text.trim();
  const [, day, month, year] = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(plain) ?? [];
  const date = dateToSerial(year ? `${year}-${month!.padStart(2, "0")}-${day!.padStart(2, "0")}` : plain);
  if (date !== null) return date;
  if (!/^[+-]?(\d+([.,]\d*)?|[.,]\d+)(e[+-]?\d+)?%?$/i.test(plain)) return null;
  const value = Number(plain.replace(",", ".").replace("%", ""));
  return plain.endsWith("%") ? value / 100 : value;
}

export const hasWildcard = (text: string): boolean => /[*?~]/.test(text);

/**
 * Texto do Excel com curingas: * é qualquer sequência, ? é um caractere, e ~
 * antes deles procura o próprio símbolo.
 */
export function wildcardPattern(text: string, { whole = true } = {}): RegExp {
  const source = text.replace(/~[*?~]|[*?]|[.+^${}()|[\]\\]/g, (found) =>
    // Asteriscos seguidos valem por um só. Repetidos, deixariam a busca lentíssima.
    found === "*" ? "[^]*?" : found === "?" ? "[^]" : `\\${found.at(-1)!}`,
  ).replace(/(\[\^\]\*\?)+/g, "[^]*?").replaceAll("\\~", "~");
  return new RegExp(whole ? `^${source}$` : source, "iu");
}
