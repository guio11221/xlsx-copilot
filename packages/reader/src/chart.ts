import { chartColor, isSameSheet, MAX_SERIES_POINTS, parseChartRange, printSheetPrefix, formatAddress, formatRange, type Chart, type ChartSeries, type ChartType } from "@xlsx-copilot/core";
import { expandWholeLines } from "./whole-lines.ts";
import { readDrawingColor } from "./styles.ts";
import { child, descendants, isTrue, parseTree, type XmlNode } from "./xml.ts";

/** O que um gráfico pode citar: as abas trazidas e até onde cada uma tem conteúdo. */
export interface ChartContext {
  /** Aba em que o gráfico está. */
  sheet: string;
  sheets: readonly { name: string; lastRow: () => number }[];
  theme: readonly string[];
}

export type ReadChart = Omit<Chart, "id" | "at" | "offset" | "width" | "height">;

const TYPES: Record<string, ChartType> = {
  barChart: "column",
  bar3DChart: "column",
  lineChart: "line",
  line3DChart: "line",
  areaChart: "area",
  area3DChart: "area",
  pieChart: "pie",
  pie3DChart: "pie",
  ofPieChart: "pie",
  doughnutChart: "doughnut",
  scatterChart: "scatter",
};
const LEGENDS: Record<string, NonNullable<Chart["legend"]>> = { t: "top", r: "right", tr: "right", b: "bottom", l: "left" };
/** Recursos que o gráfico perde. Os outros detalhes, como letras e margens, não mudam o que ele diz. */
const EXTRAS = ["trendline", "errBars", "logBase", "dTable", "upDownBars"];

/**
 * Traduz o XML de um gráfico. `null` se o tipo não existir aqui ou se os dados
 * não vierem de células. `isSimplified` avisa que ele não ficou igual.
 */
export function readChart(source: string, context: ChartContext): { chart: ReadChart; isSimplified: boolean } | null {
  const root = child(parseTree(source), "chartSpace", "chart");
  const area = child(root, "plotArea");
  if (!root || !area) return null;

  const groups = area.children.filter(({ name }) => name.endsWith("Chart"));
  const [first] = groups;
  if (!first || groups.some(({ name }) => !(name in TYPES))) return null;
  let isSimplified = groups.length > 1 || /3D|ofPie/.test(first.name) || EXTRAS.some((name) => descendants(area, name).length > 0);

  const type = first.name.startsWith("bar") && value(first, "barDir") === "bar" ? "bar" : TYPES[first.name]!;
  const isRound = type === "pie" || type === "doughnut";
  const isScatter = type === "scatter";
  const ranges = new RangeReader(context);

  const found = groups
    .flatMap((group) => group.children.filter(({ name }) => name === "ser"))
    .sort((a, b) => Number(value(a, "order") ?? 0) - Number(value(b, "order") ?? 0));
  const nodes = found.slice(0, 255);
  if (nodes.length < found.length) isSimplified = true;
  const categoryRefs = nodes.map((node) => dataOf(node, isScatter ? "xVal" : "cat"));
  // Em uma dispersão, X diferente por série muda o lugar dos pontos. Nos outros, só o texto do eixo.
  if (type === "doughnut" && nodes.length > 1) isSimplified = true;
  if (new Set(categoryRefs.filter((ref) => ref !== undefined)).size > 1) {
    if (isScatter) return null;
    isSimplified = true;
  }

  const series = nodes.flatMap((node, index): ChartSeries[] => {
    const values = ranges.line(dataOf(node, isScatter ? "yVal" : "val"));
    if (!values) return [];
    const nameFrom = ranges.cell(child(node, "tx", "strRef", "f")?.text);
    const name = cachedName(node);
    const color = colorOf(node, type, context.theme) ?? accent(index, context.theme);
    const pointColors = isRound ? slices(node, context.theme) : undefined;
    return [{ ...(nameFrom ? { nameFrom } : name && { name }), values, ...(!isRound && { color }), ...(pointColors && { pointColors }) }];
  });
  if (series.length === 0) return null;
  const categories = ranges.line(categoryRefs.find((ref) => ref !== undefined));

  const axes = area.children.filter(({ name }) => name.endsWith("Ax") && name !== "serAx");
  const horizontal = isScatter ? axes.find((axis) => /^[bt]$/.test(value(axis, "axPos") ?? "")) : axes.find(({ name }) => name !== "valAx");
  const vertical = axes.find((axis) => axis.name === "valAx" && axis !== horizontal);
  if (axes.length > 2 || axes.some((axis) => child(axis, "scaling", "min") ?? child(axis, "scaling", "max"))) isSimplified = true;
  if (series.length < nodes.length || ranges.isSimplified || nodes.some((node) => child(node, "smooth") && isTrue(value(node, "smooth") ?? "1"))) isSimplified = true;
  // Aqui os pontos de uma dispersão não são ligados por linhas.
  if (isScatter && nodes.some((node) => !child(node, "spPr", "ln", "noFill"))) isSimplified = true;

  const grouping = value(first, "grouping");
  const stack = isRound || isScatter ? undefined : grouping === "percentStacked" ? "percent" : grouping === "stacked" ? "normal" : undefined;
  const title = titleOf(root) ?? automaticTitle(root, nodes);
  const legend = child(root, "legend");
  const categoryTitle = horizontal && titleOf(horizontal);
  const valueTitle = vertical && titleOf(vertical);
  const chart: ReadChart = {
    type,
    ...(stack && { stack }),
    ...(title && { title }),
    ...(categories && { categories }),
    series,
    legend: legend ? (LEGENDS[value(legend, "legendPos") ?? "r"] ?? "right") : "none",
    ...(first.children.some(hasLabels) && { labels: true }),
    ...(categoryTitle && { categoryTitle }),
    ...(valueTitle && { valueTitle }),
    ...(type === "bar" && child(horizontal, "scaling", "orientation")?.attributes.val !== "maxMin" && { firstAtBottom: true }),
  };
  return { chart, isSimplified };
}

/** O endereço de onde vêm os valores. Texto vazio são valores digitados no gráfico, sem células. */
function dataOf(series: XmlNode, name: string): string | undefined {
  const data = child(series, name);
  if (!data) return undefined;
  return (child(data, "numRef", "f") ?? child(data, "strRef", "f") ?? child(data, "multiLvlStrRef", "f"))?.text ?? "";
}

/** Traduz endereços do arquivo e anota se algum precisou mudar. */
class RangeReader {
  isSimplified = false;
  readonly #context: ChartContext;

  constructor(context: ChartContext) {
    this.#context = context;
  }

  /** Uma linha de células. Com níveis de categorias, fica o mais detalhado, que é o último. */
  line(source: string | undefined): string | undefined {
    if (source === undefined) return undefined;
    const range = this.#read(source);
    if (!range) {
      this.isSimplified = true;
      return undefined;
    }
    let { area } = range;
    if (area.bottom > area.top && area.right > area.left) {
      this.isSimplified = true;
      area = area.bottom - area.top >= area.right - area.left ? { ...area, left: area.right } : { ...area, top: area.bottom };
    }
    // Colunas inteiras só interessam até onde há conteúdo.
    if (area.bottom - area.top >= MAX_SERIES_POINTS) area = { ...area, bottom: Math.min(Math.max(range.lastRow(), area.top), area.top + MAX_SERIES_POINTS - 1) };
    return range.prefix + (area.top === area.bottom && area.left === area.right ? formatAddress({ row: area.top, col: area.left }) : formatRange(area));
  }

  cell(source: string | undefined): string | undefined {
    const range = source === undefined ? null : this.#read(source);
    if (!range || range.area.top !== range.area.bottom || range.area.left !== range.area.right) return undefined;
    return range.prefix + formatAddress({ row: range.area.top, col: range.area.left });
  }

  #read(source: string) {
    // Nomes definidos, outros arquivos e intervalos separados não passam por aqui.
    const text = expandWholeLines(source.trim());
    // O nome da aba pode ter um "$" de verdade.
    const start = text.lastIndexOf("!") + 1;
    const range = parseChartRange(text.slice(0, start) + text.slice(start).replaceAll("$", ""));
    const { sheet, sheets } = this.#context;
    const target = range && sheets.find(({ name }) => isSameSheet(name, range.sheet ?? sheet));
    if (!range || !target) return null;
    return { area: range.area, lastRow: target.lastRow, prefix: isSameSheet(target.name, sheet) ? "" : printSheetPrefix(target.name) };
  }
}

const value = (node: XmlNode, name: string): string | undefined => child(node, name)?.attributes.val;
const clean = (text: string): string => text.replace(/\s+/g, " ").trim().slice(0, 255);

function titleOf(node: XmlNode): string | undefined {
  const text = child(node, "title", "tx");
  if (!text) return undefined;
  const cached = child(text, "strRef", "strCache", "pt", "v")?.text;
  return clean(cached ?? descendants(text, "p").map((paragraph) => descendants(paragraph, "t").map((part) => part.text).join("")).join(" ")) || undefined;
}

/** Sem um título escrito, o Excel mostra o nome da série quando há uma só. */
function automaticTitle(root: XmlNode, series: readonly XmlNode[]): string | undefined {
  const isRemoved = child(root, "autoTitleDeleted") && isTrue(value(root, "autoTitleDeleted") ?? "1");
  return isRemoved || series.length !== 1 ? undefined : cachedName(series[0]!);
}

function cachedName(series: XmlNode): string | undefined {
  const text = child(series, "tx", "strRef", "strCache", "pt", "v") ?? child(series, "tx", "v");
  return text && (clean(text.text) || undefined);
}

function hasLabels(node: XmlNode): boolean {
  if (node.name === "ser") return node.children.some(hasLabels);
  return node.name === "dLbls" && ["showVal", "showPercent"].some((name) => isTrue(value(node, name)));
}

function colorOf(series: XmlNode, type: ChartType, theme: readonly string[]): string | undefined {
  const line = child(series, "spPr", "ln", "solidFill");
  const own = child(series, "spPr", "solidFill");
  const fill = type === "line" ? line : type === "scatter" ? (child(series, "marker", "spPr", "solidFill") ?? line) : (own ?? line);
  return fill && readDrawingColor(fill, theme);
}

/** Cores das fatias. O Excel grava uma marca para cada uma. */
function slices(series: XmlNode, theme: readonly string[]): string[] | undefined {
  const colors = new Map<number, string>();
  for (const node of series.children) {
    const fill = node.name === "dPt" ? child(node, "spPr", "solidFill") : undefined;
    const color = fill && readDrawingColor(fill, theme);
    if (color) colors.set(Number(value(node, "idx")), color);
  }
  const count = Math.min(Math.max(-1, ...colors.keys()) + 1, 1000);
  return count > 0 ? Array.from({ length: count }, (_, index) => colors.get(index) ?? accent(index, theme)) : undefined;
}

/** A cor que o Excel dá sozinho: as seis de destaque do tema, em ordem. */
function accent(index: number, theme: readonly string[]): string {
  const color = theme[4 + (index % 6)];
  return color && index < 6 ? `#${color.toUpperCase()}` : chartColor(index);
}
