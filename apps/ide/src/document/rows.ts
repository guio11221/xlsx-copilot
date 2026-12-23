import { isError, type CellValue } from "@xlsx-copilot/core";

type Row = readonly CellValue[];

/** Ordem do Excel: números, textos, lógicos e erros. As vazias ficam sempre no fim. */
export function compareValues(a: CellValue, b: CellValue, descending: boolean): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
  const rank = (value: NonNullable<CellValue>) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : isError(value) ? 3 : 2);
  const order = rank(a) - rank(b) || (typeof a === "string" ? a.localeCompare(b as string, "pt-BR", { sensitivity: "base" }) : Number(a) - Number(b) || 0);
  return descending ? -order : order;
}

/** Uma coluna pela qual classificar, contada a partir de zero. */
export interface SortKey {
  column: number;
  descending: boolean;
}

/**
 * A posição original de cada linha, na nova ordem. Cada critério só decide entre
 * as linhas que os anteriores deixaram iguais, e as iguais em todos não trocam de lugar.
 */
export function sortOrder(rows: readonly Row[], keys: readonly SortKey[]): number[] {
  return rows
    .map((_, index) => index)
    .sort((a, b) => {
      for (const { column, descending } of keys) {
        const order = compareValues(rows[a]![column] ?? null, rows[b]![column] ?? null, descending);
        if (order !== 0) return order;
      }
      return 0;
    });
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
