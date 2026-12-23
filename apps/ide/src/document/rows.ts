import { isError, type CellValue } from "@xlsx-copilot/core";

type Row = readonly CellValue[];

/** Ordem do Excel: números, textos, lógicos e erros. As vazias ficam sempre no fim. */
export function compareValues(a: CellValue, b: CellValue, descending: boolean): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
  const rank = (value: NonNullable<CellValue>) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : isError(value) ? 3 : 2);
  const order = rank(a) - rank(b) || (typeof a === "string" ? a.localeCompare(b as string, "pt-BR", { sensitivity: "base" }) : Number(a) - Number(b) || 0);
  return descending ? -order : order;
}

/** A posição original de cada linha, na nova ordem. Linhas iguais não trocam de lugar entre si. */
export function sortOrder(rows: readonly Row[], column: number, descending: boolean): number[] {
  return rows.map((_, index) => index).sort((a, b) => compareValues(rows[a]![column] ?? null, rows[b]![column] ?? null, descending));
}

/** Separa a primeira linha de cada conteúdo das que o repetem. Como no Excel, maiúsculas não contam. */
export function splitDuplicates(rows: readonly Row[]): { unique: number[]; repeated: number[] } {
  const seen = new Set<string>();
  const unique: number[] = [];
  const repeated: number[] = [];
  rows.forEach((row, index) => {
    const key = JSON.stringify(row.map((value) => (typeof value === "string" ? value.toLowerCase() : value)));
    (seen.has(key) ? repeated : unique).push(index);
    seen.add(key);
  });
  return { unique, repeated };
}

/**
 * Adivinha se a primeira linha é de títulos: só tem textos, e abaixo de algum
 * deles há outro tipo de valor. Com tudo em texto, vale o negrito.
 */
export function looksLikeHeader(first: Row, second: Row, isFirstBold: boolean, isSecondBold: boolean): boolean {
  const filled = first.filter((value) => value !== null);
  if (filled.length === 0 || !filled.every((value) => typeof value === "string")) return false;
  return second.some((value, index) => value !== null && typeof value !== "string" && first[index] !== null) || (isFirstBold && !isSecondBold);
}
