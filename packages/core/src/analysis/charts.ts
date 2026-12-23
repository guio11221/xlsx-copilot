import type { Chart, ChartSeries, PathSegment } from "@xlsx-copilot/spec";
import { parseAddress, parseRange, type Area, type Position } from "../excel/address.ts";
import { checkCellText } from "../excel/text.ts";
import { readSheetPrefix, SHEET_PREFIX } from "../formula/sheet-ref.ts";
import type { ProblemList } from "../problem-list.ts";
import type { SheetFinder } from "./cells.ts";

/** Pontos de uma série. É o que o Excel sempre aceitou, e mais do que cabe em uma tela. */
export const MAX_SERIES_POINTS = 32_000;
/** Pontos de todos os gráficos do documento. Eles são lidos de novo a cada edição. */
export const MAX_CHART_POINTS = 200_000;

/** Uma linha de células, em uma aba conhecida. */
export interface ChartArea {
  sheet: number;
  area: Area;
}

export interface AnalyzedChart {
  source: Chart;
  origin: Position;
  categories: ChartArea | null;
  /** Só as séries com dados válidos. `index` é a posição na lista original, que define a cor. */
  series: { source: ChartSeries; index: number; name: ChartArea | null; values: ChartArea }[];
}

const RANGE = new RegExp(`^(${SHEET_PREFIX})?([^!]+)$`, "u");

/**
 * Lê um intervalo de gráfico, sem conferir se a aba existe.
 * @example parseChartRange("Vendas!B2:B10") // { sheet: "Vendas", area: … }
 */
export function parseChartRange(text: string): { sheet: string | null; area: Area } | null {
  const [, prefix, cells = ""] = RANGE.exec(text) ?? [];
  const area = parseRange(cells.includes(":") ? cells : `${cells}:${cells}`);
  return area && { sheet: prefix === undefined ? null : readSheetPrefix(prefix), area };
}

/**
 * Confere os gráficos de uma aba. O que tiver problema fica de fora, para a IDE
 * continuar mostrando o resto. `points` soma os pontos do documento inteiro.
 */
export function analyzeCharts(
  charts: readonly Chart[],
  sheet: number,
  sheetPath: readonly PathSegment[],
  findSheet: SheetFinder,
  points: { total: number },
  problems: ProblemList,
): AnalyzedChart[] {
  const ids = new Set<string>();
  return charts.flatMap((chart, index) => {
    const path = [...sheetPath, "charts", index];
    if (ids.has(chart.id)) problems.add("CHART_ID_DUPLICATED", [...path, "id"], `Já existe um gráfico com o id "${chart.id}" nesta aba.`);
    ids.add(chart.id);

    const checkText = (text: string | undefined, at: readonly PathSegment[]) => {
      const error = text === undefined ? null : checkCellText(text);
      if (error) problems.add("TEXT_INVALID", [...path, ...at], error);
    };
    checkText(chart.title, ["title"]);
    checkText(chart.categoryTitle, ["categoryTitle"]);
    checkText(chart.valueTitle, ["valueTitle"]);

    const read = (text: string, at: readonly PathSegment[], single = false): ChartArea | null => {
      const fail = (code: "CHART_RANGE_INVALID" | "CHART_UNKNOWN_SHEET" | "CHART_TOO_LARGE", message: string) => {
        problems.add(code, [...path, ...at], message);
        return null;
      };
      const range = parseChartRange(text);
      if (!range) return fail("CHART_RANGE_INVALID", `"${text}" não é um intervalo de células, como B2:B10 ou Vendas!B2:B10.`);
      const { area } = range;
      const [rows, cols] = [area.bottom - area.top + 1, area.right - area.left + 1];
      if (single && rows * cols > 1) return fail("CHART_RANGE_INVALID", `O nome da série vem de uma célula só, e "${text}" tem várias.`);
      if (rows > 1 && cols > 1) return fail("CHART_RANGE_INVALID", `"${text}" precisa ficar em uma coluna só ou em uma linha só.`);
      const found = range.sheet === null ? sheet : findSheet(range.sheet);
      if (found === undefined) return fail("CHART_UNKNOWN_SHEET", `O gráfico usa a aba "${range.sheet}", que não existe.`);
      const size = rows * cols;
      if (size > MAX_SERIES_POINTS) return fail("CHART_TOO_LARGE", `"${text}" tem mais de ${MAX_SERIES_POINTS} células, o máximo de uma série.`);
      if (points.total + size > MAX_CHART_POINTS) return fail("CHART_TOO_LARGE", `Os gráficos do documento não podem usar mais de ${MAX_CHART_POINTS} células.`);
      points.total += size;
      return { sheet: found, area };
    };

    const categories = chart.categories === undefined ? null : read(chart.categories, ["categories"]);
    const series = chart.series.flatMap((source, position) => {
      checkText(source.name, ["series", position, "name"]);
      const name = source.nameFrom === undefined ? null : read(source.nameFrom, ["series", position, "nameFrom"], true);
      const values = read(source.values, ["series", position, "values"]);
      return values ? [{ source, index: position, name, values }] : [];
    });
    const origin = parseAddress(chart.at);
    if (!origin) {
      problems.add("CHART_POSITION_INVALID", [...path, "at"], `"${chart.at}" não é um endereço válido, como A1 ou F20.`);
      return [];
    }
    return [{ source: chart, origin, categories, series }];
  });
}
