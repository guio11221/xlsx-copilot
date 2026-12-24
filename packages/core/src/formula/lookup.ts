import { compare, significant, toText } from "./convert.ts";
import { hasWildcard, wildcardPattern } from "./criteria.ts";
import { cachedIndex, type RangeView } from "./range-view.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

type Wanted = Exclude<CellValue, CellError>;

/** Uma linha ou coluna em que se procura. */
interface Line {
  axis: "row" | "col";
  length: number;
  at(index: number): CellValue;
  view: RangeView;
}

const firstColumn = (view: RangeView): Line => ({
  axis: "col",
  length: view.usedRows,
  at: (index) => view.at(index, 0),
  view,
});
const firstRow = (view: RangeView): Line => ({
  axis: "row",
  length: view.usedRows === 0 ? 0 : view.cols,
  at: (index) => view.at(0, index),
  view,
});
/** `null` se o intervalo tiver mais de uma linha e mais de uma coluna. */
const asLine = (view: RangeView): Line | null => (view.cols === 1 ? firstColumn(view) : view.rows === 1 ? firstRow(view) : null);

/** VLOOKUP e HLOOKUP: procura na primeira coluna (ou linha) e traz o valor de outra. */
export function lookupTable(axis: "row" | "col", wanted: CellValue, table: RangeView, number: number, approximate: boolean): CellValue {
  if (isError(wanted)) return wanted;
  if (number < 1) return { error: "#VALUE!" };
  if (number > (axis === "col" ? table.cols : table.rows)) return { error: "#REF!" };
  const line = axis === "col" ? firstColumn(table) : firstRow(table);
  const found = approximate ? findSorted(line, wanted, 1) : findEqual(line, wanted);
  if (found === null) return { error: "#N/A" };
  return axis === "col" ? table.at(found, number - 1) : table.at(number - 1, found);
}

/**
 * MATCH: a posição do valor, começando em 1.
 * @param mode 0 procura igual; 1 e -1 supõem ordem crescente e decrescente.
 */
export function matchPosition(wanted: CellValue, range: RangeView, mode: number): CellValue {
  if (isError(wanted)) return wanted;
  const line = asLine(range);
  if (!line) return { error: "#N/A" };
  const found = mode === 0 ? findEqual(line, wanted) : findSorted(line, wanted, mode > 0 ? 1 : -1);
  return found === null ? { error: "#N/A" } : found + 1;
}

export interface XlookupOptions {
  /** 0 igual, -1 igual ou o menor mais próximo, 1 igual ou o maior mais próximo, 2 com curingas. */
  match: number;
  /** Negativo procura do fim para o começo. */
  search: number;
}

/** XLOOKUP. Devolve `null` se não encontrar, para quem chama usar o valor alternativo. */
export function xlookup(wanted: CellValue, where: RangeView, results: RangeView, { match, search }: XlookupOptions): { value: CellValue } | null {
  if (isError(wanted)) return { value: wanted };
  const line = asLine(where);
  const byRow = where.cols === 1 && (where.rows > 1 || results.cols === 1);
  // Um resultado com várias células preencheria as vizinhas, o que não fazemos.
  const fits = byRow ? results.rows === where.rows && results.cols === 1 : results.cols === where.cols && results.rows === 1;
  if (!line || !fits || !isXlookupOption(match, search)) return { value: { error: "#VALUE!" } };
  const found = search > 0 && match === 0 ? findIndexed(line, wanted) : scan(line, wanted, match, search < 0);
  if (found === null) return null;
  return { value: byRow ? results.at(found, 0) : results.at(0, found) };
}

/** XMATCH: a posição, começando em 1. */
export function xmatch(wanted: CellValue, range: RangeView, { match, search }: XlookupOptions): CellValue {
  if (isError(wanted)) return wanted;
  const line = asLine(range);
  if (!line || !isXlookupOption(match, search)) return { error: "#VALUE!" };
  const found = search > 0 && match === 0 ? findIndexed(line, wanted) : scan(line, wanted, match, search < 0);
  return found === null ? { error: "#N/A" } : found + 1;
}

const isXlookupOption = (match: number, search: number): boolean => [-1, 0, 1, 2].includes(match) && [-2, -1, 1, 2].includes(search);

/**
 * LOOKUP: o último valor que não passa do procurado, em uma lista em ordem. Sem a
 * lista de resultados, procura no lado maior da tabela e traz o outro extremo dela.
 */
export function lookupSorted(wanted: CellValue, where: RangeView, results: RangeView | null): CellValue {
  if (isError(wanted)) return wanted;
  const isWide = results ? where.rows === 1 : where.cols > where.rows;
  if (results && (!asLine(where) || !asLine(results))) return { error: "#N/A" };
  const found = findSorted(isWide ? firstRow(where) : firstColumn(where), wanted, 1);
  if (found === null) return { error: "#N/A" };
  if (results) return results.cols === 1 ? results.at(found, 0) : results.at(0, found);
  return isWide ? where.at(where.rows - 1, found) : where.at(found, where.cols - 1);
}

/** INDEX: a célula em uma linha e coluna do intervalo, começando em 1. */
export function indexCell(range: RangeView, row: number, col: number | null): CellValue {
  // Em uma única linha, o segundo argumento é a coluna.
  const [atRow, atCol] = col === null && range.rows === 1 ? [1, row] : [row, col ?? (range.cols === 1 ? 1 : 0)];
  if (atRow < 0 || atCol < 0) return { error: "#VALUE!" };
  if (atRow > range.rows || atCol > range.cols) return { error: "#REF!" };
  // Zero pede a linha ou coluna inteira, que só cabe em uma célula se tiver tamanho 1.
  if ((atRow === 0 && range.rows > 1) || (atCol === 0 && range.cols > 1)) return { error: "#VALUE!" };
  return range.at(Math.max(atRow, 1) - 1, Math.max(atCol, 1) - 1);
}

/** Busca exata de VLOOKUP e MATCH, em que um texto procurado pode ter curingas. */
function findEqual(line: Line, wanted: Wanted): number | null {
  return typeof wanted === "string" && hasWildcard(wanted) ? scan(line, wanted, 2, false) : findIndexed(line, wanted);
}

/** Em uma lista em ordem, o último valor que não passa do procurado. */
function findSorted(line: Line, wanted: Wanted, direction: 1 | -1): number | null {
  let found: number | null = null;
  for (let index = 0; index < line.length; index++) {
    const value = line.at(index);
    if (!isSameType(value, wanted)) continue;
    const order = compare(value, wanted) * direction;
    if (order > 0) break;
    found = index;
    // Na ordem decrescente o Excel fica com o primeiro igual.
    if (order === 0 && direction === -1) break;
  }
  return found;
}

/** Percorre tudo, sem supor nenhuma ordem. */
function scan(line: Line, wanted: Wanted, match: number, backwards: boolean): number | null {
  const pattern = match === 2 ? wildcardPattern(toText(wanted)) : null;
  let best: { index: number; value: Wanted } | null = null;
  for (let step = 0; step < line.length; step++) {
    const index = backwards ? line.length - 1 - step : step;
    const value = line.at(index);
    if (!isSameType(value, wanted)) continue;
    if (pattern && typeof value === "string") {
      if (pattern.test(value)) return index;
      continue;
    }
    const order = compare(value, wanted);
    if (order === 0) return index;
    if ((match === -1 && order < 0) || (match === 1 && order > 0)) {
      if (!best || compare(value, best.value) * match < 0) best = { index, value };
    }
  }
  return best?.index ?? null;
}

function isSameType(value: CellValue, wanted: Wanted): value is Exclude<Wanted, null> {
  // Procurar uma célula vazia é procurar 0.
  return value !== null && typeof value === typeof (wanted ?? 0);
}

type LineIndex = Map<string | number | boolean, number>;

/** O primeiro valor igual. Sem o índice, 20 mil PROCV na mesma lista fariam 400 milhões de comparações. */
function findIndexed(line: Line, wanted: Wanted): number | null {
  const index = cachedIndex(line.view, line.axis, () => buildIndex(line));
  return index ? (index.get(indexKey(wanted ?? 0)) ?? null) : scan(line, wanted, 0, false);
}

function buildIndex(line: Line): LineIndex {
  const index: LineIndex = new Map();
  for (let position = 0; position < line.length; position++) {
    const value = line.at(position);
    if (value === null || isError(value)) continue;
    const key = indexKey(value);
    if (!index.has(key)) index.set(key, position);
  }
  return index;
}

/** Iguala o que `compare` considera igual. */
function indexKey(value: string | number | boolean): string | number | boolean {
  if (typeof value === "number") return significant(value);
  return typeof value === "string" ? value.normalize("NFC").toLowerCase() : value;
}
