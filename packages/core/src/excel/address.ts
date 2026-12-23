import { EXCEL } from "./limits.ts";

/** Posição de uma célula. Linha e coluna começam em 1, como no Excel. */
export interface Position {
  row: number;
  col: number;
}

/** Um retângulo de células, com as duas pontas incluídas. */
export interface Area {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/** @example columnLetter(28) // "AB" */
export function columnLetter(col: number): string {
  let letters = "";
  // Não é uma base 26 comum: não existe o dígito zero (depois de Z vem AA),
  // daí o "- 1" em cada volta.
  for (let rest = col; rest > 0; rest = Math.floor((rest - 1) / 26)) {
    letters = String.fromCharCode(65 + ((rest - 1) % 26)) + letters;
  }
  return letters;
}

/** @example formatAddress({ row: 3, col: 2 }) // "B3" */
export function formatAddress({ row, col }: Position): string {
  return `${columnLetter(col)}${row}`;
}

/** Lê um endereço como `B3`. Devolve `null` se for inválido ou estiver fora da planilha. */
export function parseAddress(address: string): Position | null {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/i.exec(address);
  if (!match) return null;
  const [, letters = "", digits = ""] = match;
  const col = [...letters.toUpperCase()].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0);
  const row = Number(digits);
  return col <= EXCEL.maxColumns && row <= EXCEL.maxRows ? { row, col } : null;
}

/** @example formatRange({ top: 1, left: 1, bottom: 3, right: 2 }) // "A1:B3" */
export function formatRange({ top, left, bottom, right }: Area): string {
  return `${formatAddress({ row: top, col: left })}:${formatAddress({ row: bottom, col: right })}`;
}

/** Uma faixa de linhas ou de colunas, com as duas pontas incluídas. */
export interface Lines {
  from: number;
  to: number;
}

/** Lê uma faixa como `8:12`, `5`, `B:D` ou `C`. `null` se for inválida. */
export function parseLines(text: string, axis: "row" | "col"): Lines | null {
  const parts = text.split(":").map((part) => parseAddress(axis === "row" ? `A${part}` : `${part}1`)?.[axis]);
  const [from, to = from] = parts;
  return parts.length <= 2 && from !== undefined && to !== undefined && parts.every(Boolean) && from <= to ? { from, to } : null;
}

/** @example formatLines({ from: 2, to: 4 }, "col") // "B:D" */
export function formatLines({ from, to }: Lines, axis: "row" | "col"): string {
  const name = (index: number) => (axis === "row" ? String(index) : columnLetter(index));
  return from === to ? name(from) : `${name(from)}:${name(to)}`;
}

/** Junta números em faixas. @example groupLines([5, 3, 4, 9]) // [{ from: 3, to: 5 }, { from: 9, to: 9 }] */
export function groupLines(indexes: Iterable<number>): Lines[] {
  const groups: Lines[] = [];
  for (const index of [...new Set(indexes)].sort((a, b) => a - b)) {
    const last = groups.at(-1);
    if (last && last.to === index - 1) last.to = index;
    else groups.push({ from: index, to: index });
  }
  return groups;
}

/** Lê um intervalo como `A1:B3`, com os cantos em qualquer ordem. `null` se for inválido. */
export function parseRange(range: string): Area | null {
  const [from, to, ...rest] = range.split(":").map(parseAddress);
  if (!from || !to || rest.length > 0) return null;
  return {
    top: Math.min(from.row, to.row),
    left: Math.min(from.col, to.col),
    bottom: Math.max(from.row, to.row),
    right: Math.max(from.col, to.col),
  };
}
