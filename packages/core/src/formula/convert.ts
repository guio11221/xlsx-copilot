import { EXCEL } from "../excel/limits.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

// Conversões, comparação e arredondamento com as regras do Excel.

export function finite(value: number): number | CellError {
  return Number.isFinite(value) ? value : { error: "#NUM!" };
}

/** Textos maiores que uma célula dão erro, o que também impede uma fórmula de esgotar a memória. */
export function limitText(text: string): string | CellError {
  return text.length > EXCEL.maxCellText ? { error: "#VALUE!" } : text;
}

export function toNumber(value: CellValue): number | CellError {
  if (value === null) return 0;
  if (typeof value === "number" || isError(value)) return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  // O Excel também converte "1,5" ou "1.5", mas conforme o idioma do
  // computador. Só convertemos inteiros, que valem o mesmo em todos.
  return /^\s*[+-]?\d{1,15}\s*$/.test(value) ? Number(value) : { error: "#VALUE!" };
}

export function toBoolean(value: CellValue): boolean | CellError {
  if (typeof value === "string") {
    const upper = value.toUpperCase();
    return upper === "TRUE" ? true : upper === "FALSE" ? false : { error: "#VALUE!" };
  }
  const number = toNumber(value);
  return isError(number) ? number : number !== 0;
}

export function toText(value: Exclude<CellValue, CellError>): string {
  if (value === null) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return typeof value === "number" ? String(significant(value)) : value;
}

/** O Excel não diferencia maiúsculas: "SIM" = "sim". Criar um só é bem mais rápido que usar `localeCompare`. */
const COLLATOR = new Intl.Collator("pt-BR", { sensitivity: "accent" });

/** Negativo se `a < b`, zero se iguais, positivo se `a > b`. */
export function compare(a: Exclude<CellValue, CellError>, b: Exclude<CellValue, CellError>): number {
  // Uma célula vazia vale 0, "" ou FALSE, conforme o que está do outro lado.
  const left = a ?? emptyLike(b);
  const right = b ?? emptyLike(a);
  if (typeof left === "number" && typeof right === "number") {
    const difference = left - right;
    // Arredondar custa caro, e só muda algo quando os números são quase iguais.
    if (difference === 0 || Math.abs(difference) > 1e-12 * Math.max(Math.abs(left), Math.abs(right))) return difference;
    return significant(left) - significant(right);
  }
  if (typeof left === "string" && typeof right === "string") {
    return left === right ? 0 : COLLATOR.compare(left, right);
  }
  // Tipos diferentes nunca são iguais. A ordem do Excel é número < texto < lógico.
  const rank = { number: 0, string: 1, boolean: 2 };
  type Ranked = keyof typeof rank;
  return rank[typeof left as Ranked] - rank[typeof right as Ranked] || Number(left) - Number(right);
}

export function emptyLike(other: Exclude<CellValue, CellError>): string | number | boolean {
  return typeof other === "string" ? "" : typeof other === "boolean" ? false : 0;
}

/** O Excel trabalha com 15 dígitos, então para ele 0.1+0.2 é igual a 0.3. */
export function significant(value: number): number {
  return Number(value.toPrecision(15));
}

/**
 * Arredonda como o Excel: metades se afastam do zero (-2.5 vira -3).
 *
 * A vírgula é deslocada pelo expoente do texto porque multiplicar por 100
 * traz erro binário: 1.005 * 100 dá 100.49999, e o resultado sairia 1.00.
 *
 * @param adjust o que fazer com a sobra: `Math.ceil` e `Math.floor` fazem ROUNDUP e ROUNDDOWN.
 */
export function round(value: number, digits: number, adjust: (value: number) => number = Math.round): number | CellError {
  const shift = (number: number, places: number): number => {
    const [mantissa, exponent = "0"] = String(number).split("e");
    return Number(`${mantissa}e${Number(exponent) + places}`);
  };
  const scaled = shift(significant(Math.abs(value)), digits);
  // Mais casas do que o número consegue ter: não há o que arredondar.
  if (!Number.isFinite(scaled)) return value;
  const rounded = shift(adjust(scaled), -digits);
  return finite(value < 0 && rounded !== 0 ? -rounded : rounded);
}
