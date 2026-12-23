import { EXCEL, formatAddress, formatRange, isSameSheet, parseAddress, parseChartRange, printSheetPrefix, type Area, type CellValue, type Chart, type ChartSeries, type ChartType, type Position } from "@xlsx-copilot/core";
import { EditError } from "./edit-error.ts";
import type { Axis } from "./merges.ts";

/** Um campo com `null` volta ao padrão. */
export type ChartChange = { [Field in keyof Omit<Chart, "id">]?: Chart[Field] | null };

export type ChartCommand =
  | { type: "addChart"; sheet: number; chart: Chart }
  | { type: "setChart"; sheet: number; id: string; change: ChartChange }
  | { type: "removeChart"; sheet: number; id: string };

const MAX_CHARTS = 200;

export function editCharts(charts: Chart[], command: ChartCommand): Chart[] {
  if (command.type === "addChart") {
    if (charts.length >= MAX_CHARTS) throw new EditError(`Cada aba pode ter até ${MAX_CHARTS} gráficos.`);
    return [...charts, command.chart];
  }
  const index = charts.findIndex(({ id }) => id === command.id);
  if (index < 0) return charts;
  if (command.type === "removeChart") return charts.toSpliced(index, 1);
  const edited = Object.fromEntries(Object.entries({ ...charts[index]!, ...command.change }).filter(([, value]) => value !== null && value !== undefined));
  return charts.with(index, edited as Chart);
}

export function nextChartId(charts: readonly Chart[] = []): string {
  const taken = new Set(charts.map(({ id }) => id));
  let number = 1;
  while (taken.has(`chart${number}`)) number++;
  return `chart${number}`;
}

/**
 * Troca os intervalos de um gráfico. Uma série que perdeu as células sai dele.
 * Devolve o mesmo objeto se nada mudar.
 */
export function mapChartRanges(chart: Chart, edit: (range: string) => string): Chart {
  let changed = false;
  /** `undefined` se as células deixaram de existir. */
  const map = (range: string | undefined): string | undefined => {
    if (range === undefined) return undefined;
    const next = edit(range);
    if (next !== range) changed = true;
    return next.includes("#REF!") ? undefined : next;
  };
  const { categories, series, ...rest } = chart;
  const nextCategories = map(categories);
  const nextSeries = series.flatMap(({ nameFrom, values, ...item }): ChartSeries[] => {
    const nextName = map(nameFrom);
    const nextValues = map(values);
    return nextValues === undefined ? [] : [{ ...item, ...(nextName !== undefined && { nameFrom: nextName }), values: nextValues }];
  });
  return changed ? { ...rest, ...(nextCategories !== undefined && { categories: nextCategories }), series: nextSeries } : chart;
}

/** Leva o gráfico junto com a célula dele. `count` negativo é uma exclusão a partir de `at`. */
export function moveChartAnchor(chart: Chart, axis: Axis, at: number, count: number): Chart {
  const position = parseAddress(chart.at);
  if (!position || position[axis] < at) return chart;
  const limit = axis === "row" ? EXCEL.maxRows : EXCEL.maxColumns;
  return { ...chart, at: formatAddress({ ...position, [axis]: Math.min(Math.max(position[axis] + count, at), limit) }) };
}

/** Aceita o que se copia de uma fórmula: `=$B$2:$B$9` vira `B2:B9`. */
export function normalizeChartRange(text: string): string {
  const trimmed = text.trim().replace(/^=/, "").trim();
  const start = trimmed.lastIndexOf("!") + 1;
  const range = trimmed.slice(0, start) + trimmed.slice(start).replaceAll("$", "").toUpperCase();
  const parsed = parseChartRange(range);
  if (!parsed) return range;
  const { sheet, area } = parsed;
  const isCell = area.top === area.bottom && area.left === area.right;
  return (sheet === null ? "" : printSheetPrefix(sheet)) + (isCell ? formatAddress({ row: area.top, col: area.left }) : formatRange(area));
}

/** Explica o que há de errado em um intervalo digitado, ou devolve `undefined`. */
export function checkChartRange(text: string, sheetNames: readonly string[], isSingle = false): string | undefined {
  const range = parseChartRange(text);
  if (!range) return "Use um intervalo, como B2:B10 ou Vendas!B2:B10.";
  const { sheet, area } = range;
  if (sheet !== null && !sheetNames.some((name) => isSameSheet(name, sheet))) return `Não existe uma aba chamada "${sheet}".`;
  const isLine = area.top === area.bottom || area.left === area.right;
  if (isSingle) return area.top === area.bottom && area.left === area.right ? undefined : "O nome vem de uma célula só.";
  return isLine ? undefined : "Use uma coluna só ou uma linha só.";
}

export type ChartSource = Pick<Chart, "categories" | "series">;

interface SourceCell {
  value: CellValue;
  isDate: boolean;
}

/**
 * Descobre o que é título, categoria e série em uma área, como o Excel faz ao
 * inserir um gráfico. `null` se não houver números.
 *
 * @param options.isExact o usuário escolheu a área. Sem isso, ela foi deduzida,
 *   e os títulos acima da tabela e os totais ficam de fora.
 * @param options.isAcross obriga as séries a ficarem nas linhas ou nas colunas.
 */
export function suggestChartSource(area: Area, cellAt: (position: Position) => SourceCell, type: ChartType, options: { isExact: boolean; isAcross?: boolean }): ChartSource | null {
  const read = ({ row, col }: Position) => cellAt({ row, col });
  const isFilled = (position: Position) => read(position).value !== null && read(position).value !== "";
  const isNumber = (position: Position) => typeof read(position).value === "number" && !read(position).isDate;
  const span = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, index) => from + index);

  const { left, right } = area;
  let { top, bottom } = area;
  const rowHas = (row: number, count: number) => span(left, right).filter((col) => isFilled({ row, col })).length >= count;
  if (!options.isExact) {
    while (top < bottom && right > left && !rowHas(top, 2)) top++;
    while (bottom > top + 1 && /^\s*(sub)?tota(l|is)\b/i.test(String(read({ row: bottom, col: left }).value ?? ""))) bottom--;
  }
  while (bottom > top && !rowHas(bottom, 1)) bottom--;

  // As séries ficam nas colunas, a não ser que haja mais colunas que linhas.
  const isAcross = options.isAcross ?? right - left > bottom - top;
  const [firstLine, lastLine, firstItem, lastItem] = isAcross ? [left, right, top, bottom] : [top, bottom, left, right];
  /** `line` anda pelas categorias e `item`, pelas séries. */
  const at = (line: number, item: number): Position => (isAcross ? { row: item, col: line } : { row: line, col: item });
  const range = (item: number, from: number): string => {
    const [a, b] = [at(from, item), at(lastLine, item)];
    return from === lastLine ? formatAddress(a) : formatRange({ top: a.row, left: a.col, bottom: b.row, right: b.col });
  };

  const items = span(firstItem, lastItem);
  const corner = at(firstLine, firstItem);
  const body = (item: number) => span(firstLine + 1, lastLine).map((line) => at(line, item)).filter(isFilled);
  // Um título é um texto sobre números. Anos, como 2024, só contam se o canto estiver vazio.
  const hasHeader =
    lastLine > firstLine &&
    items.some((item) => (typeof read(at(firstLine, item)).value === "string" || (!isFilled(corner) && item > firstItem)) && isFilled(at(firstLine, item)) && body(item).some(isNumber));
  const start = hasHeader ? firstLine + 1 : firstLine;

  const isSeries = (item: number) => {
    const filled = span(start, lastLine).map((line) => at(line, item)).filter(isFilled);
    return filled.length > 0 && filled.filter(isNumber).length * 2 > filled.length;
  };
  let categories = items.length > 1 && (!isSeries(firstItem) || (hasHeader && !isFilled(corner))) ? firstItem : null;
  let series = items.filter((item) => item !== categories && isSeries(item));
  // Em uma dispersão, a primeira coluna de números é o eixo X.
  if (type === "scatter" && series.length > 1) [categories, ...series] = series as [number, ...number[]];
  if (series.length === 0) return null;
  return {
    ...(categories !== null && isFilled(at(start, categories)) && { categories: range(categories, start) }),
    series: series.slice(0, 255).map((item) => ({ ...(hasHeader && isFilled(at(firstLine, item)) && { nameFrom: formatAddress(at(firstLine, item)) }), values: range(item, start) })),
  };
}
