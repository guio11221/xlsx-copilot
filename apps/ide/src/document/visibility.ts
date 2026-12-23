import { columnLetter, EXCEL, filterKey, formatLines, formatRange, groupLines, MAX_HIDDEN_ROWS, parseAddress, parseLines, parseRange, type Area, type SheetSpec } from "@xlsx-copilot/core";
import { EditError } from "./edit-error.ts";
import type { Axis, Span } from "./merges.ts";

/** As linhas e colunas escondidas à mão. */
export type HiddenLines = Record<Axis, Set<number>>;

/** O filtro da aba, com as colunas pelo número. */
export interface Filter {
  area: Area;
  columns: Map<number, string[]>;
}

type Hidden = NonNullable<SheetSpec["hidden"]>;

export function readHidden(hidden: SheetSpec["hidden"]): HiddenLines {
  const read = (lines: readonly string[] | undefined, axis: Axis) =>
    new Set(
      (lines ?? []).flatMap((text) => {
        const line = parseLines(text, axis);
        return line ? Array.from({ length: line.to - line.from + 1 }, (_, index) => line.from + index) : [];
      }),
    );
  return { row: read(hidden?.rows, "row"), col: read(hidden?.columns, "col") };
}

export function writeHidden({ row, col }: HiddenLines): Hidden | undefined {
  if (row.size === 0 && col.size === 0) return undefined;
  const write = (lines: Set<number>, axis: Axis) => groupLines(lines).map((group) => formatLines(group, axis));
  return { rows: write(row, "row"), columns: write(col, "col") };
}

/** Esconde ou mostra uma faixa. Uma aba precisa de ao menos uma linha e uma coluna à vista. */
export function changeHidden(lines: Set<number>, axis: Axis, { from, to }: Span, hide: boolean): Set<number> {
  const max = axis === "row" ? EXCEL.maxRows : EXCEL.maxColumns;
  if (!hide) return new Set([...lines].filter((line) => line < from || line > to));
  const changed = new Set(lines);
  if (to - from + 1 >= max) throw new EditError(`Nem todas as ${axis === "row" ? "linhas" : "colunas"} podem ser ocultadas.`);
  if (axis === "row" && to - from + 1 + lines.size > MAX_HIDDEN_ROWS) throw new EditError(`Uma aba pode ter até ${MAX_HIDDEN_ROWS.toLocaleString("pt-BR")} linhas ocultas.`);
  for (let line = from; line <= to; line++) changed.add(line);
  if (changed.size >= max) throw new EditError(`Nem todas as ${axis === "row" ? "linhas" : "colunas"} podem ser ocultadas.`);
  return changed;
}

export function readFilter(filter: SheetSpec["filter"]): Filter | null {
  const area = filter && parseRange(filter.range);
  if (!area) return null;
  return { area, columns: new Map(Object.entries(filter.columns).flatMap(([letter, texts]) => {
    const position = parseAddress(`${letter}1`);
    return position ? [[position.col, texts]] : [];
  })) };
}

export function writeFilter(filter: Filter | null): SheetSpec["filter"] {
  if (!filter) return undefined;
  const { area } = filter;
  const inside = [...filter.columns].filter(([col]) => col >= area.left && col <= area.right).sort(([a], [b]) => a - b);
  return { range: formatRange(area), columns: Object.fromEntries(inside.map(([col, texts]) => [columnLetter(col), texts])) };
}

const EDGES = { row: ["top", "bottom", "left", "right"], col: ["left", "right", "top", "bottom"] } as const;

/** Acompanha linhas ou colunas inseridas. Com `across`, só se o filtro estiver todo naquela faixa. */
export function insertIntoFilter(filter: Filter | null, axis: Axis, at: number, count: number, across?: Span): Filter | null {
  if (!filter || !isInside(filter, axis, across)) return filter;
  const [start, end] = EDGES[axis];
  const { area, columns } = filter;
  const move = (index: number) => (index >= at ? index + count : index);
  return {
    area: { ...area, [start]: move(area[start]), [end]: move(area[end]) },
    columns: axis === "row" ? columns : new Map([...columns].map(([col, texts]) => [move(col), texts])),
  };
}

/** Acompanha linhas ou colunas excluídas. Sem os títulos, não sobra filtro. */
export function deleteFromFilter(filter: Filter | null, axis: Axis, at: number, count: number, across?: Span): Filter | null {
  if (!filter || !isInside(filter, axis, across)) return filter;
  const [start, end] = EDGES[axis];
  const { area, columns } = filter;
  const last = at + count - 1;
  if (axis === "row" && area.top >= at && area.top <= last) return null;
  const next = {
    ...area,
    [start]: area[start] > last ? area[start] - count : Math.min(area[start], at),
    [end]: area[end] > last ? area[end] - count : Math.min(area[end], at - 1),
  };
  if (next[start] > next[end]) return null;
  return {
    area: next,
    columns: axis === "row" ? columns : new Map([...columns].flatMap(([col, texts]) => (col < at ? [[col, texts]] : col > last ? [[col - count, texts]] : []))),
  };
}

function isInside({ area }: Filter, axis: Axis, across: Span | undefined): boolean {
  const [, , near, far] = EDGES[axis];
  return !across || (area[near] >= across.from && area[far] <= across.to);
}

/** Uma escolha possível na lista de um filtro. */
export interface FilterOption {
  text: string;
  count: number;
  isAccepted: boolean;
}

/**
 * Os textos de uma coluna do filtro, uma vez cada. Só entram os das linhas que
 * passam pelas outras colunas: os demais não mudariam nada na tela.
 *
 * @param rows o texto de cada linha, pela posição da coluna no filtro
 * @param accepted o que cada coluna aceita; `undefined` aceita tudo
 */
export function filterOptions(rows: readonly (readonly string[])[], accepted: readonly (readonly string[] | undefined)[], column: number): FilterOption[] {
  const sets = accepted.map((texts) => texts && new Set(texts.map(filterKey)));
  const options = new Map<string, FilterOption>();
  for (const row of rows) {
    if (sets.some((set, index) => index !== column && set && !set.has(filterKey(row[index]!)))) continue;
    const text = row[column]!;
    const key = filterKey(text);
    const option = options.get(key);
    if (option) option.count++;
    else options.set(key, { text, count: 1, isAccepted: sets[column]?.has(key) ?? true });
  }
  return [...options.values()];
}

/**
 * O novo critério de uma coluna depois de marcar e desmarcar a lista. O que
 * já era aceito e não estava à vista na lista continua aceito.
 *
 * @returns `null` se a coluna passa a aceitar tudo
 */
export function nextCriterion(options: readonly FilterOption[], checked: ReadonlySet<string>, before: readonly string[] | undefined): string[] | null {
  const listed = new Set(options.map(({ text }) => filterKey(text)));
  const others = (before ?? []).filter((text) => !listed.has(filterKey(text)));
  if (options.every(({ text }) => checked.has(text)) && others.length === 0) return null;
  return [...others, ...options.filter(({ text }) => checked.has(text)).map(({ text }) => text)];
}
