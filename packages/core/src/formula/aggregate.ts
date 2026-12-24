import { finite, toBoolean, toNumber } from "./convert.ts";
import { isError, type CellValue } from "./values.ts";

/** AND, OR e XOR: ignoram textos e vazios vindos de células, e falham se não sobrar nada. */
export function combine(name: "AND" | "OR" | "XOR", items: AggregateItem[]): CellValue {
  const tests: boolean[] = [];
  for (const { value, isCell } of items) {
    if (isCell && (value === null || typeof value === "string")) continue;
    const test = toBoolean(value);
    if (isError(test)) return test;
    tests.push(test);
  }
  if (tests.length === 0) return { error: "#VALUE!" };
  if (name === "XOR") return tests.filter(Boolean).length % 2 === 1;
  return name === "AND" ? tests.every(Boolean) : tests.some(Boolean);
}

export interface AggregateItem {
  value: CellValue;
  /** Veio direto de uma célula, e não de uma conta ou de um valor digitado. */
  isCell: boolean;
}

/**
 * SUM, AVERAGE, COUNT, COUNTA, MIN e MAX.
 *
 * Em valores vindos de células, o Excel ignora textos, lógicos e vazios. Em
 * valores escritos na fórmula, ele tenta converter: SUM(TRUE) é 1.
 */
export function aggregate(name: "SUM" | "AVERAGE" | "COUNT" | "COUNTA" | "MIN" | "MAX", items: Iterable<AggregateItem>): CellValue {
  let sum = 0;
  let count = 0;
  let min = Infinity;
  let max = -Infinity;

  for (const { value, isCell } of items) {
    if (name === "COUNTA") {
      // Conta tudo que está preenchido, inclusive textos vazios e erros.
      if (value !== null || !isCell) count++;
      continue;
    }
    if (isCell && !isError(value) && typeof value !== "number") continue;
    const number = toNumber(value);
    if (isError(number)) {
      // COUNT só conta o que é número e, diferente das outras, ignora erros.
      if (name === "COUNT") continue;
      return number;
    }
    sum += number;
    count++;
    if (number < min) min = number;
    if (number > max) max = number;
  }

  switch (name) {
    case "SUM":
      return finite(sum);
    case "COUNT":
    case "COUNTA":
      return count;
    case "AVERAGE":
      return count === 0 ? { error: "#DIV/0!" } : finite(sum / count);
    case "MIN":
      return count === 0 ? 0 : min;
    case "MAX":
      return count === 0 ? 0 : max;
  }
}
