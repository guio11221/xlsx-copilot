import type { AggregateItem } from "./aggregate.ts";
import { finite, round, significant } from "./convert.ts";
import { numbersOf } from "./statistics.ts";
import type { CellError, CellValue } from "./values.ts";

const INVALID: CellError = { error: "#NUM!" };

/** CEILING, FLOOR e MROUND: arredonda até um múltiplo. */
export function toMultiple(name: "CEILING" | "FLOOR" | "MROUND", value: number, multiple: number): CellValue {
  if (value === 0) return 0;
  if (multiple === 0) return name === "FLOOR" ? { error: "#DIV/0!" } : 0;
  if (multiple < 0 ? value > 0 : name === "MROUND" && value < 0) return INVALID;
  // 0,3 dividido por 0,1 dá 2,9999: sem limpar a conta, o arredondamento erraria o múltiplo.
  const times = significant(value / multiple);
  const whole = name === "CEILING" ? Math.ceil(times) : name === "FLOOR" ? Math.floor(times) : Math.round(times);
  return finite(significant(whole * multiple));
}

/** EVEN e ODD: o próximo par ou ímpar, afastando-se do zero. */
export function nextParity(name: "EVEN" | "ODD", value: number): number {
  const size = Math.ceil(Math.abs(value));
  const result = name === "EVEN" ? size + (size % 2) : size % 2 === 1 ? size : size + 1;
  return value < 0 ? -result : result;
}

export const truncate = (value: number, digits: number): CellValue => round(value, Math.trunc(digits), Math.floor);

export function factorial(value: number): CellValue {
  const last = Math.trunc(value);
  if (last < 0 || last > 170) return INVALID;
  let result = 1;
  for (let number = 2; number <= last; number++) result *= number;
  return result;
}

export function combinations(total: number, chosen: number): CellValue {
  if (chosen < 0 || total < chosen) return INVALID;
  const steps = Math.min(chosen, total - chosen);
  if (steps > 100_000) return INVALID;
  let result = 1;
  for (let step = 1; step <= steps && Number.isFinite(result); step++) result = (result * (total - steps + step)) / step;
  return finite(result > Number.MAX_SAFE_INTEGER ? result : Math.round(result));
}

/** GCD e LCM. */
export function commonNumber(name: "GCD" | "LCM", items: Iterable<AggregateItem>): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  const wholes = numbers.map(Math.trunc);
  if (wholes.some((number) => number < 0 || number > Number.MAX_SAFE_INTEGER)) return INVALID;
  const divisor = (a: number, b: number): number => (b === 0 ? a : divisor(b, a % b));
  if (name === "GCD") return wholes.reduce(divisor, 0);
  if (wholes.length === 0 || wholes.includes(0)) return 0;
  const multiple = wholes.reduce((a, b) => (a / divisor(a, b)) * b, 1);
  return multiple > Number.MAX_SAFE_INTEGER ? INVALID : multiple;
}

export function logarithm(value: number, base: number): CellValue {
  if (value <= 0 || base <= 0) return INVALID;
  if (base === 1) return { error: "#DIV/0!" };
  // As funções próprias destas bases dão um resultado exato, sem 2,9999.
  return finite(base === 10 ? Math.log10(value) : base === 2 ? Math.log2(value) : Math.log(value) / Math.log(base));
}

export function randomBetween(low: number, high: number): CellValue {
  const [from, to] = [Math.ceil(low), Math.floor(high)];
  return from > to ? INVALID : from + Math.floor(Math.random() * (to - from + 1));
}
