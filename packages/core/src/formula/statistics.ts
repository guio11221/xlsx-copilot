import type { AggregateItem } from "./aggregate.ts";
import { finite, toNumber } from "./convert.ts";
import type { RangeView } from "./range-view.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

/** Os números de uma lista, com a regra de SUM: em células, só conta o que já é número. */
export function numbersOf(items: Iterable<AggregateItem>): number[] | CellError {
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

/** Uma conta com mais células do que isto travaria o aplicativo e a API. */
const MAX_COMPUTED_CELLS = 2_000_000;

/** SUMPRODUCT: multiplica as células de mesma posição e soma tudo. O que não é número vale 0. */
export function sumProduct(ranges: RangeView[]): CellValue {
  const [first, ...others] = ranges as [RangeView, ...RangeView[]];
  if (others.some(({ rows, cols }) => rows !== first.rows || cols !== first.cols)) return { error: "#VALUE!" };
  const numberAt = (value: CellValue) => (typeof value === "number" ? value : 0);
  if (ranges.some(({ isComputed }) => isComputed)) {
    const { rows, cols } = first;
    const used = Math.max(...ranges.map(({ usedRows }) => usedRows));
    // Depois do último conteúdo, todas as linhas dão o mesmo resultado.
    const last = Math.min(rows, used + 1);
    if (last * cols > MAX_COMPUTED_CELLS) return { error: "#NUM!" };
    let sum = 0;
    for (let row = 0; row < last; row++) {
      for (let col = 0; col < cols; col++) {
        let total = 1;
        for (const range of ranges) {
          const value = range.at(row, col);
          if (isError(value)) return value;
          total *= numberAt(value);
        }
        sum += row === used ? total * (rows - used) : total;
      }
    }
    return finite(sum);
  }
  for (const range of ranges) for (const { value } of range.filled()) if (isError(value)) return value;
  let sum = 0;
  for (const { row, col, value } of first.filled()) {
    sum += others.reduce((total, range) => total * numberAt(range.at(row, col)), numberAt(value));
  }
  return finite(sum);
}

/** VAR, VARP, STDEV e STDEVP. A amostra divide por um a menos que a população. */
export function deviation(items: Iterable<AggregateItem>, { isSample, isRoot }: { isSample: boolean; isRoot: boolean }): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  const divisor = numbers.length - (isSample ? 1 : 0);
  if (divisor < 1) return { error: "#DIV/0!" };
  const mean = average(numbers);
  const variance = numbers.reduce((sum, number) => sum + (number - mean) ** 2, 0) / divisor;
  return finite(isRoot ? Math.sqrt(variance) : variance);
}

/** MODE: o número que mais se repete. Em um empate, o que aparece primeiro. */
export function mode(items: Iterable<AggregateItem>): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  const counts = new Map<number, number>();
  for (const number of numbers) counts.set(number, (counts.get(number) ?? 0) + 1);
  let best: number | null = null;
  let most = 1;
  for (const [number, count] of counts) if (count > most) [best, most] = [number, count];
  return best ?? { error: "#N/A" };
}

/** PERCENTILE e QUARTILE. Entre dois números, calcula o ponto proporcional. */
export function percentile(items: Iterable<AggregateItem>, part: number): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  if (numbers.length === 0 || part < 0 || part > 1) return { error: "#NUM!" };
  numbers.sort((a, b) => a - b);
  const position = (numbers.length - 1) * part;
  const low = Math.floor(position);
  const from = numbers[low]!;
  return finite(from + ((numbers[low + 1] ?? from) - from) * (position - low));
}

export function geometricMean(items: Iterable<AggregateItem>): CellValue {
  const numbers = numbersOf(items);
  if (!Array.isArray(numbers)) return numbers;
  if (numbers.length === 0 || numbers.some((number) => number <= 0)) return { error: "#NUM!" };
  // Pelos logaritmos, porque o produto de muitos números passaria do limite.
  return finite(Math.exp(average(numbers.map(Math.log))));
}

/** CORREL, SLOPE, INTERCEPT e FORECAST, que comparam duas listas. Só contam as posições com número nas duas. */
export function relate(name: "CORREL" | "SLOPE" | "INTERCEPT" | "FORECAST", ys: RangeView, xs: RangeView, at = 0): CellValue {
  if (ys.rows * ys.cols !== xs.rows * xs.cols) return { error: "#N/A" };
  for (const range of [ys, xs]) for (const { value } of range.filled()) if (isError(value)) return value;
  const pairs: [number, number][] = [];
  for (const { row, col, value } of ys.filled()) {
    // Uma lista pode estar em pé e a outra deitada: vale a ordem de leitura.
    const position = row * ys.cols + col;
    const x = xs.at(Math.floor(position / xs.cols), position % xs.cols);
    if (typeof value === "number" && typeof x === "number") pairs.push([x, value]);
  }
  if (pairs.length === 0) return { error: "#DIV/0!" };
  const [meanX, meanY] = [average(pairs.map(([x]) => x)), average(pairs.map(([, y]) => y))];
  let [xx, yy, xy] = [0, 0, 0];
  for (const [x, y] of pairs) {
    xx += (x - meanX) ** 2;
    yy += (y - meanY) ** 2;
    xy += (x - meanX) * (y - meanY);
  }
  if (xx === 0 || (name === "CORREL" && yy === 0)) return { error: "#DIV/0!" };
  if (name === "CORREL") return finite(xy / Math.sqrt(xx * yy));
  const slope = xy / xx;
  return finite(name === "SLOPE" ? slope : meanY + slope * (at - meanX));
}

const average = (numbers: readonly number[]): number => numbers.reduce((sum, number) => sum + number, 0) / numbers.length;
