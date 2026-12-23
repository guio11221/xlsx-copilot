import type { AggregateItem } from "./aggregate.ts";
import { finite, toNumber } from "./convert.ts";
import type { RangeView } from "./range-view.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

/** Os números de uma lista, com a regra de SUM: em células, só conta o que já é número. */
function numbersOf(items: Iterable<AggregateItem>): number[] | CellError {
  const numbers: number[] = [];
  for (const { value, isCell } of items) {
    if (isCell && !isError(value) && typeof value !== "number") continue;
    const number = toNumber(value);
    if (isError(number)) return number;
    numbers.push(number);
  }
  return numbers;
}

export function product(items: Iterable<AggregateItem>): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  return numbers.length === 0 ? 0 : finite(numbers.reduce((total, number) => total * number, 1));
}

export function median(items: Iterable<AggregateItem>): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  if (numbers.length === 0) return { error: "#NUM!" };
  numbers.sort((a, b) => a - b);
  const middle = numbers.length >> 1;
  return numbers.length % 2 === 1 ? numbers[middle]! : finite((numbers[middle - 1]! + numbers[middle]!) / 2);
}

/** LARGE e SMALL: o maior ou menor número em uma posição. */
export function nth(name: "LARGE" | "SMALL", items: Iterable<AggregateItem>, position: number): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  numbers.sort((a, b) => (name === "LARGE" ? b - a : a - b));
  return numbers[Math.ceil(position) - 1] ?? { error: "#NUM!" };
}

/** RANK: a posição de um número na lista. Números iguais ficam na mesma posição. */
export function rank(value: number, items: Iterable<AggregateItem>, ascending: boolean): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  if (!numbers.includes(value)) return { error: "#N/A" };
  return numbers.filter((number) => (ascending ? number < value : number > value)).length + 1;
}

/** SUMPRODUCT: multiplica as células de mesma posição e soma tudo. O que não é número vale 0. */
export function sumProduct(ranges: RangeView[]): CellValue {
  const [first, ...others] = ranges as [RangeView, ...RangeView[]];
  if (others.some(({ rows, cols }) => rows !== first.rows || cols !== first.cols)) return { error: "#VALUE!" };
  for (const range of ranges) for (const { value } of range.filled()) if (isError(value)) return value;
  const numberAt = (value: CellValue) => (typeof value === "number" ? value : 0);
  let sum = 0;
  for (const { row, col, value } of first.filled()) {
    sum += others.reduce((total, range) => total * numberAt(range.at(row, col)), numberAt(value));
  }
  return finite(sum);
}

/**
 * PMT: a parcela que paga um empréstimo.
 * @param atStart verdadeiro quando se paga no começo de cada período.
 */
export function payment(rate: number, periods: number, present: number, future: number, atStart: boolean): CellValue {
  if (periods === 0) return { error: "#NUM!" };
  if (rate === 0) return finite(-(present + future) / periods);
  const growth = (1 + rate) ** periods;
  return finite((-rate * (present * growth + future)) / ((growth - 1) * (atStart ? 1 + rate : 1)));
}
