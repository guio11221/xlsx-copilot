import { inkOn, type CompiledChart, type CompiledChartSeries } from "@xlsx-copilot/core";
import { displayValue } from "@xlsx-copilot/core";
import { createScale, type Scale } from "./scale.ts";

export const INK = "#595959";
const TITLE_INK = "#262626";
const GRID = "#E3E6E5";
const AXIS = "#BFC4C1";
const PADDING = 12;
/** Tamanhos das letras em pixels, equivalentes aos 14 e 9 pontos do arquivo. */
const TITLE_SIZE = 18;
const TEXT_SIZE = 12;
/** Espaço entre as colunas de categorias diferentes, em relação à largura de uma. */
const GAP = 0.8;

export interface PlotText {
  x: number;
  y: number;
  text: string;
  size: number;
  color: string;
  anchor: "start" | "middle" | "end";
  bold?: true;
  /** Escrito de baixo para cima. */
  vertical?: true;
}

export interface PlotShape {
  d: string;
  fill?: string;
  stroke?: string;
  width?: number;
  opacity?: number;
}

export interface PlotTip {
  title: string;
  rows: { name: string; value: string; color: string }[];
  /** Onde a dica aponta. */
  x: number;
  y: number;
  /** Realce do que está sob o mouse. */
  highlight: PlotShape;
}

/** Um gráfico já calculado: só falta desenhar. As medidas são em pixels, sem zoom. */
export interface Plot {
  shapes: PlotShape[];
  texts: PlotText[];
  tipAt: (x: number, y: number) => PlotTip | null;
}

interface Box {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

type Measure = (text: string, size: number, bold?: boolean) => number;

/** Calcula o desenho de um gráfico. `measure` diz a largura de um texto. */
export function createPlot(chart: CompiledChart, measure: Measure): Plot {
  const shapes: PlotShape[] = [];
  const texts: PlotText[] = [];
  const box: Box = { left: PADDING, top: PADDING, right: chart.width - PADDING, bottom: chart.height - PADDING };
  if (chart.title) {
    texts.push({ x: chart.width / 2, y: box.top + 14, text: clip(chart.title, box.right - box.left, TITLE_SIZE, measure, true), size: TITLE_SIZE, color: TITLE_INK, anchor: "middle", bold: true });
    box.top += 30;
  }
  const context: Context = { chart, measure, shapes, texts, box, names: categoryNames(chart) };
  const isEmpty = chart.series.every(({ values }) => values.every((value) => value === null));
  if (isEmpty) {
    texts.push({ x: chart.width / 2, y: chart.height / 2, text: chart.series.length === 0 ? "Escolha os dados do gráfico" : "Sem números para mostrar", size: TEXT_SIZE, color: INK, anchor: "middle" });
    return { shapes, texts, tipAt: () => null };
  }
  addLegend(context);
  const tipAt = chart.type === "pie" || chart.type === "doughnut" ? addSlices(context) : chart.type === "scatter" ? addScatter(context) : addSeries(context);
  return { shapes, texts, tipAt };
}

interface Context {
  chart: CompiledChart;
  measure: Measure;
  shapes: PlotShape[];
  texts: PlotText[];
  /** O espaço que ainda está livre. */
  box: Box;
  names: string[];
}

type TipFinder = Plot["tipAt"];

function categoryNames({ categories, series }: CompiledChart): string[] {
  const length = Math.max(0, ...series.map(({ values }) => values.length));
  return Array.from({ length }, (_, index) => (categories ? displayValue(categories.values[index] ?? null, categories.format).replace(/\s+/g, " ") : String(index + 1)));
}

function addLegend({ chart, measure, shapes, texts, box, names }: Context): void {
  const { legend, series, type, width } = chart;
  if (legend === "none") return;
  const isRound = type === "pie" || type === "doughnut";
  const items = isRound ? names.map((name, index) => ({ name: name || String(index + 1), color: series[0]!.pointColors![index]! })) : series.map(({ name, color }) => ({ name, color }));
  const entry = ({ name, color }: { name: string; color: string }, x: number, y: number, room: number) => {
    shapes.push({ d: rectangle(x, y - 9, 9, 9), fill: color });
    texts.push({ x: x + 14, y, text: clip(name, room - 14, TEXT_SIZE, measure), size: TEXT_SIZE, color: INK, anchor: "start" });
  };

  if (legend === "left" || legend === "right") {
    const widest = items.reduce((most, { name }) => Math.max(most, measure(name, TEXT_SIZE)), 0);
    const room = Math.min(widest + 14, width * 0.35);
    const x = legend === "left" ? box.left : box.right - room;
    const shown = items.slice(0, Math.max(Math.floor((box.bottom - box.top) / 20), 1));
    const top = (box.top + box.bottom - shown.length * 20) / 2;
    shown.forEach((item, index) => entry(item, x, top + index * 20 + 14, room));
    if (legend === "left") box.left += room + 14;
    else box.right -= room + 14;
    return;
  }

  // Em linhas centralizadas. Sem espaço para todas, as últimas ficam de fora, como no Excel.
  const available = box.right - box.left;
  const lines: { item: (typeof items)[number]; room: number }[][] = [[]];
  let used = 0;
  for (const item of items) {
    const room = Math.min(measure(item.name, TEXT_SIZE) + 14, available);
    if (used > 0 && used + room > available) {
      lines.push([]);
      used = 0;
    }
    lines.at(-1)!.push({ item, room });
    used += room + 16;
  }
  const shown = lines.slice(0, Math.max(Math.floor((box.bottom - box.top) / 3 / 18), 1));
  const start = legend === "top" ? box.top : box.bottom - shown.length * 18;
  shown.forEach((line, index) => {
    let x = (box.left + box.right - line.reduce((sum, { room }) => sum + room + 16, -16)) / 2;
    for (const { item, room } of line) {
      entry(item, x, start + index * 18 + 13, room + 1);
      x += room + 16;
    }
  });
  if (legend === "top") box.top += shown.length * 18 + 8;
  else box.bottom -= shown.length * 18 + 8;
}

// Colunas, barras, linhas e áreas

/** Base e topo de cada ponto na escala dos valores, já empilhados. `null` é um ponto sem valor. */
type Span = { from: number; to: number } | null;

function stackSeries({ series, stack }: CompiledChart, count: number): Span[][] {
  if (!stack) return series.map(({ values }) => Array.from({ length: count }, (_, index) => (values[index] == null ? null : { from: 0, to: values[index] })));
  const up = new Array<number>(count).fill(0);
  const down = new Array<number>(count).fill(0);
  const totals = Array.from({ length: count }, (_, index) => (stack === "percent" ? series.reduce((sum, { values }) => sum + Math.abs(values[index] ?? 0), 0) || 1 : 1));
  return series.map(({ values }) =>
    Array.from({ length: count }, (_, index) => {
      if (values[index] == null) return null;
      const value = values[index] / totals[index]!;
      // Negativos se empilham para baixo, separados dos positivos.
      const base = value < 0 ? down : up;
      const from = base[index]!;
      base[index] = from + value;
      return { from, to: from + value };
    }),
  );
}

function addSeries(context: Context): TipFinder {
  const { chart, measure, shapes, texts, names } = context;
  const { type, series, stack } = chart;
  const isBar = type === "bar";
  const count = names.length;
  const spans = stackSeries(chart, count);
  const room = isBar ? (context.box.right - context.box.left) / 90 : (context.box.bottom - context.box.top) / 42;
  const scale = createScale(valuesOf(spans), type !== "line" || stack !== undefined, Math.min(Math.max(Math.round(room), 2), 8));
  // Cem por cento é o fim do eixo, e não há o que mostrar depois dele.
  if (stack === "percent") {
    scale.ticks = scale.ticks.filter((tick) => Math.abs(tick) <= 1.0001);
    scale.min = scale.ticks[0]!;
    scale.max = scale.ticks.at(-1)!;
  }

  const area = addAxes(context, scale, isBar);
  // Uma área vai de ponta a ponta; os outros tipos ficam no meio do espaço de cada categoria.
  const touches = type === "area" && count > 1;
  const [start, end] = isBar ? [area.top, area.bottom] : [area.left, area.right];
  const band = (end - start) / (touches ? count - 1 : count);
  const isFlipped = isBar && chart.firstAtBottom;
  const centerOf = (index: number) => start + band * ((isFlipped ? count - 1 - index : index) + (touches ? 0 : 0.5));
  const at = (value: number) => {
    const part = (value - scale.min) / (scale.max - scale.min);
    return isBar ? area.left + part * (area.right - area.left) : area.bottom - part * (area.bottom - area.top);
  };
  addCategoryLabels(context, area, isBar, band, centerOf);

  const across = stack ? 1 : series.length;
  const thickness = band / (across + GAP);
  series.forEach((item, position) => {
    const points = spans[position]!;
    if (type === "column" || type === "bar") {
      const offset = (stack ? 0 : position) * thickness - (across * thickness) / 2;
      // Um respiro entre vizinhas, que some quando não há espaço.
      const space = !stack && across > 1 && thickness > 5 ? 1 : 0;
      const bars = points.map((span, index) => {
        if (!span || span.from === span.to) return "";
        const near = centerOf(index) + (isFlipped ? -offset - thickness : offset) + space;
        const [a, b] = [at(span.from), at(span.to)].sort((x, y) => x - y) as [number, number];
        const size = Math.max(thickness - 2 * space, 0.5);
        return isBar ? rectangle(a, near, b - a, size) : rectangle(near, a, size, b - a);
      });
      shapes.push({ d: bars.join(""), fill: item.color });
      return;
    }
    const runs = splitRuns(points).map((run) => run.map(({ index, span }) => ({ x: centerOf(index), from: at(span.from), to: at(span.to) })));
    const line = runs.map((run) => polyline(run.map(({ x, to }) => [x, to]))).join("");
    if (type === "area") {
      const fill = runs.map((run) => `${polyline([...run.map(({ x, to }): [number, number] => [x, to]), ...run.toReversed().map(({ x, from }): [number, number] => [x, from])])}Z`).join("");
      shapes.push({ d: fill, fill: item.color, ...(!stack && { opacity: 0.25 }) });
      if (stack) return;
    }
    shapes.push({ d: line, stroke: item.color, width: 2 });
    // Um ponto sozinho entre vazios não teria linha para aparecer.
    const marked = type === "line" ? (chart.markers ? runs.flat() : runs.flatMap((run) => (run.length === 1 ? run : []))) : [];
    if (marked.length > 0) shapes.push({ d: marked.map(({ x, to }) => circle(x, to, 4)).join(""), fill: item.color, stroke: "#FFFFFF", width: 1 });
  });

  // Uma linha no zero, quando há valores dos dois lados dele.
  if (scale.min < 0 && scale.max > 0) shapes.push({ d: isBar ? `M${at(0)},${area.top}V${area.bottom}` : `M${area.left},${at(0)}H${area.right}`, stroke: AXIS, width: 1 });
  if (chart.labels) {
    const taken: Box[] = [];
    series.forEach((item, position) => {
      spans[position]!.forEach((span, index) => {
        if (!span) return;
        const text = displayValue(item.values[index]!, chart.labelFormat);
        const offset = type === "column" || type === "bar" ? (stack ? 0 : (position + 0.5) * thickness - (across * thickness) / 2) : 0;
        const center = centerOf(index) + (isFlipped ? -offset : offset);
        const size = measure(text, TEXT_SIZE);
        const isInside = stack !== undefined && type !== "line";
        const middle = (at(span.from) + at(span.to)) / 2;
        const isNegative = span.to < span.from;
        const label = isBar
          ? { x: isInside ? middle : at(span.to) + (isNegative ? -5 : 5), y: center + 4, anchor: isInside ? ("middle" as const) : isNegative ? ("end" as const) : ("start" as const) }
          : { x: center, y: isInside ? middle + 4 : isNegative ? at(span.to) + 14 : at(span.to) - (type === "line" ? 9 : 5), anchor: "middle" as const };
        const left = label.anchor === "middle" ? label.x - size / 2 : label.anchor === "end" ? label.x - size : label.x;
        const place = { left: left - 2, right: left + size + 2, top: label.y - 11, bottom: label.y + 2 };
        const length = Math.abs(at(span.to) - at(span.from));
        const fits = isInside ? length > (isBar ? size + 6 : 16) && (isBar ? thickness > 14 : thickness > size || type === "area") : true;
        // Um valor que não cabe continua na dica do mouse.
        if (!fits || place.left < (touches ? area.left - 2 : 0) || place.right > chart.width || taken.some((other) => overlaps(other, place))) return;
        taken.push(place);
        texts.push({ ...label, text, size: TEXT_SIZE, color: isInside ? inkOn(item.color) : INK });
      });
    });
  }

  return (x, y) => {
    if (x < area.left - 2 || x > area.right + 2 || y < area.top - 2 || y > area.bottom + 2 || count === 0) return null;
    const position = ((isBar ? y : x) - start) / band;
    const slot = Math.min(Math.max(touches ? Math.round(position) : Math.floor(position), 0), count - 1);
    const index = isFlipped ? count - 1 - slot : slot;
    const rows = series.flatMap(({ name, color, values, format }) => (values[index] == null ? [] : [{ name, color, value: displayValue(values[index], format) }]));
    if (rows.length === 0) return null;
    const center = centerOf(index);
    const highlight: PlotShape =
      type === "column" || type === "bar"
        ? { d: isBar ? rectangle(area.left, center - band / 2, area.right - area.left, band) : rectangle(center - band / 2, area.top, band, area.bottom - area.top), fill: "#000000", opacity: 0.05 }
        : { d: `M${center},${area.top}V${area.bottom}`, stroke: "#8B938F", width: 1 };
    return { title: names[index]!, rows, x: isBar ? x : center, y: isBar ? center : y, highlight };
  };
}

function* valuesOf(spans: readonly (readonly Span[])[]): Generator<number> {
  for (const points of spans) for (const span of points) if (span) yield span.to;
}

/** Separa os trechos seguidos: um vazio interrompe a linha. */
function splitRuns(points: readonly Span[]): { index: number; span: NonNullable<Span> }[][] {
  const runs: { index: number; span: NonNullable<Span> }[][] = [];
  points.forEach((span, index) => {
    if (!span) return;
    if (index > 0 && points[index - 1]) runs.at(-1)!.push({ index, span });
    else runs.push([{ index, span }]);
  });
  return runs;
}

// Eixos

/** Desenha a grade, os números e os títulos dos eixos. Devolve a área que sobrou para os dados. */
function addAxes({ chart, measure, shapes, texts, box, names }: Context, scale: Scale, isBar: boolean): Box {
  const labels = scale.ticks.map((tick) => displayValue(tick, chart.axisFormat));
  const [bottomTitle, leftTitle] = isBar ? [chart.valueTitle, chart.categoryTitle] : [chart.categoryTitle, chart.valueTitle];
  const area = { ...box };
  if (leftTitle) area.left += 20;
  if (bottomTitle) area.bottom -= 20;
  const titleLeft = box.left + 10;
  // Os textos ao lado podem ocupar até um terço da largura.
  area.left += isBar ? Math.min(widest(names, measure), (box.right - box.left) / 3) + 8 : widest(labels, measure) + 8;
  area.bottom -= 20;
  area.top += 4;
  if (isBar) area.right -= measure(labels.at(-1)!, TEXT_SIZE) / 2;
  area.right = Math.max(area.right, area.left + 10);
  area.bottom = Math.max(area.bottom, area.top + 10);
  if (leftTitle) texts.push({ x: titleLeft, y: (area.top + area.bottom) / 2, text: clip(leftTitle, area.bottom - area.top, TEXT_SIZE, measure), size: TEXT_SIZE, color: INK, anchor: "middle", vertical: true });
  if (bottomTitle) texts.push({ x: (area.left + area.right) / 2, y: box.bottom - 3, text: clip(bottomTitle, area.right - area.left, TEXT_SIZE, measure), size: TEXT_SIZE, color: INK, anchor: "middle" });

  const part = (tick: number) => (tick - scale.min) / (scale.max - scale.min);
  const lines = scale.ticks.map((tick, index) => {
    if (isBar) {
      const x = area.left + part(tick) * (area.right - area.left);
      texts.push({ x, y: area.bottom + 16, text: labels[index]!, size: TEXT_SIZE, color: INK, anchor: "middle" });
      return `M${crisp(x)},${area.top}V${area.bottom}`;
    }
    const y = area.bottom - part(tick) * (area.bottom - area.top);
    texts.push({ x: area.left - 8, y: y + 4, text: labels[index]!, size: TEXT_SIZE, color: INK, anchor: "end" });
    return `M${area.left},${crisp(y)}H${area.right}`;
  });
  shapes.push({ d: lines.join(""), stroke: GRID, width: 1 });
  shapes.push({ d: isBar ? `M${crisp(area.left)},${area.top}V${area.bottom}` : `M${area.left},${crisp(area.bottom)}H${area.right}`, stroke: AXIS, width: 1 });
  return area;
}

/** Nomes das categorias. Encurta os que não cabem e, com muitos, mostra um a cada tantos. */
function addCategoryLabels({ measure, texts, names }: Context, area: Box, isBar: boolean, band: number, centerOf: (index: number) => number): void {
  const longest = widest(names, measure);
  // Com menos espaço que isto, um texto cortado não diria nada.
  const every = isBar ? Math.ceil(15 / band) : band >= Math.min(longest + 6, 44) ? 1 : Math.ceil(Math.min(longest + 10, 90) / band);
  names.forEach((name, index) => {
    if (index % every !== 0) return;
    const text = clip(name, isBar ? area.left - PADDING - 8 : band * every - 4, TEXT_SIZE, measure);
    texts.push(isBar ? { x: area.left - 8, y: centerOf(index) + 4, text, size: TEXT_SIZE, color: INK, anchor: "end" } : { x: centerOf(index), y: area.bottom + 16, text, size: TEXT_SIZE, color: INK, anchor: "middle" });
  });
}

// Dispersão

function addScatter(context: Context): TipFinder {
  const { chart, measure, shapes, texts, box } = context;
  const { series, categories } = chart;
  // Sem números no eixo X, vale a posição de cada ponto.
  const xs = categories?.values.some((value) => typeof value === "number") ? categories.values : null;
  const points = series.flatMap((item) =>
    item.values.flatMap((y, index) => {
      const x = xs ? xs[index] : index + 1;
      return y === null || typeof x !== "number" ? [] : [{ x, y, series: item }];
    }),
  );
  const across = createScale(points.map(({ x }) => x), false, Math.min(Math.max(Math.round((box.right - box.left) / 90), 2), 8));
  const scale = createScale(points.map(({ y }) => y), false, Math.min(Math.max(Math.round((box.bottom - box.top) / 42), 2), 8));
  const area = addAxes({ ...context, names: [] }, scale, false);
  const xLabels = across.ticks.map((tick) => displayValue(tick, chart.categoryFormat));
  area.right -= measure(xLabels.at(-1)!, TEXT_SIZE) / 2;
  const xAt = (value: number) => area.left + ((value - across.min) / (across.max - across.min)) * (area.right - area.left);
  const yAt = (value: number) => area.bottom - ((value - scale.min) / (scale.max - scale.min)) * (area.bottom - area.top);
  shapes.push({ d: across.ticks.map((tick) => `M${crisp(xAt(tick))},${area.top}V${area.bottom}`).join(""), stroke: GRID, width: 1 });
  let last = -Infinity;
  across.ticks.forEach((tick, index) => {
    const half = measure(xLabels[index]!, TEXT_SIZE) / 2;
    if (xAt(tick) - half < last + 6) return;
    last = xAt(tick) + half;
    texts.push({ x: xAt(tick), y: area.bottom + 16, text: xLabels[index]!, size: TEXT_SIZE, color: INK, anchor: "middle" });
  });
  const placed = points.map((point) => ({ ...point, left: xAt(point.x), top: yAt(point.y) }));
  for (const item of series) shapes.push({ d: placed.filter((point) => point.series === item).map(({ left, top }) => circle(left, top, 4.5)).join(""), fill: item.color, stroke: "#FFFFFF", width: 1 });
  if (chart.labels) {
    const taken: Box[] = [];
    for (const { left, top, y } of placed) {
      const text = displayValue(y, chart.labelFormat);
      const half = measure(text, TEXT_SIZE) / 2 + 2;
      const place = { left: left - half, right: left + half, top: top - 20, bottom: top - 7 };
      if (place.left < 0 || place.right > chart.width || taken.some((other) => overlaps(other, place))) continue;
      taken.push(place);
      texts.push({ x: left, y: top - 9, text, size: TEXT_SIZE, color: INK, anchor: "middle" });
    }
  }
  return (x, y) => {
    let nearest: (typeof placed)[number] | null = null;
    let distance = 24;
    for (const point of placed) {
      const away = Math.hypot(point.left - x, point.top - y);
      if (away < distance) [nearest, distance] = [point, away];
    }
    if (!nearest) return null;
    const { left, top, series: item } = nearest;
    const row = { name: chart.valueTitle ?? "Y", color: item.color, value: displayValue(nearest.y, item.format) };
    const first = { name: chart.categoryTitle ?? "X", color: item.color, value: displayValue(nearest.x, categories?.format) };
    return { title: item.name, rows: [first, row], x: left, y: top, highlight: { d: circle(left, top, 8), stroke: item.color, width: 2 } };
  };
}

// Pizza e rosca

function addSlices({ chart, measure, shapes, texts, box, names }: Context): TipFinder {
  const item = chart.series[0] as CompiledChartSeries;
  const sizes = item.values.map((value) => Math.abs(value ?? 0));
  const total = sizes.reduce((sum, size) => sum + size, 0) || 1;
  const x = (box.left + box.right) / 2;
  const y = (box.top + box.bottom) / 2;
  // Na pizza as porcentagens ficam em volta, e na rosca, dentro.
  const isPie = chart.type === "pie";
  const margin = chart.labels && isPie ? 20 : 2;
  const radius = Math.max(Math.min(box.right - box.left, box.bottom - box.top) / 2 - margin, 5);
  const hole = isPie ? 0 : radius * 0.58;
  let angle = 0;
  const slices = sizes.map((size, index) => {
    const from = angle;
    angle += (size / total) * 2 * Math.PI;
    return { index, from, to: angle, share: size / total };
  });
  for (const { index, from, to, share } of slices) {
    if (share === 0) continue;
    shapes.push({ d: ring(x, y, radius, hole, from, to), fill: item.pointColors![index]!, stroke: "#FFFFFF", width: 2 });
    const text = `${Math.round(share * 100)}%`;
    const middle = (from + to) / 2;
    const reach = isPie ? radius + 13 : (radius + hole) / 2;
    // Só escreve se a fatia for larga o bastante para o texto não encostar no da vizinha.
    if (!chart.labels || (to - from) * reach < (isPie ? 14 : measure(text, TEXT_SIZE) + 4)) continue;
    texts.push({ x: x + Math.sin(middle) * reach, y: y - Math.cos(middle) * reach + 4, text, size: TEXT_SIZE, color: isPie ? INK : inkOn(item.pointColors![index]!), anchor: "middle" });
  }
  return (px, py) => {
    const distance = Math.hypot(px - x, py - y);
    if (distance > radius || distance < hole) return null;
    const pointed = (Math.atan2(px - x, y - py) + 2 * Math.PI) % (2 * Math.PI);
    const slice = slices.find(({ from, to }) => pointed >= from && pointed < to);
    if (!slice) return null;
    const value = `${displayValue(item.values[slice.index]!, item.format)} (${displayValue(slice.share, { type: "percent", decimals: 1 })})`;
    return {
      title: names[slice.index] || String(slice.index + 1),
      rows: [{ name: item.name, color: item.pointColors![slice.index]!, value }],
      x: px,
      y: py,
      highlight: { d: ring(x, y, radius, hole, slice.from, slice.to), fill: "#FFFFFF", opacity: 0.22 },
    };
  };
}

// Formas

/** Largura do maior texto. Os primeiros bastam: medir milhares travaria a tela. */
const widest = (items: readonly string[], measure: Measure): number => items.slice(0, 200).reduce((most, text) => Math.max(most, measure(text, TEXT_SIZE)), 0);

const number = (value: number): string => String(Math.round(value * 100) / 100);
/** Uma linha de 1 pixel só fica nítida no meio dele. */
const crisp = (value: number): number => Math.round(value - 0.5) + 0.5;
const rectangle = (x: number, y: number, width: number, height: number): string => `M${number(x)},${number(y)}h${number(width)}v${number(height)}h${number(-width)}Z`;
const circle = (x: number, y: number, radius: number): string => `M${number(x - radius)},${number(y)}a${radius},${radius} 0 1,0 ${2 * radius},0a${radius},${radius} 0 1,0 ${-2 * radius},0Z`;
const polyline = (points: readonly (readonly [number, number])[]): string => points.map(([x, y], index) => `${index === 0 ? "M" : "L"}${number(x)},${number(y)}`).join("");

/** Uma fatia, com os ângulos contados do alto no sentido do relógio. */
function ring(x: number, y: number, radius: number, hole: number, from: number, to: number): string {
  // Um arco completo começa e termina no mesmo ponto, e não seria desenhado.
  if (to - from > 2 * Math.PI - 0.0001) return ring(x, y, radius, hole, from, from + Math.PI) + ring(x, y, radius, hole, from + Math.PI, from + 2 * Math.PI - 0.0002);
  const at = (angle: number, size: number) => `${number(x + Math.sin(angle) * size)},${number(y - Math.cos(angle) * size)}`;
  const large = to - from > Math.PI ? 1 : 0;
  const outside = `${at(from, radius)}A${number(radius)},${number(radius)} 0 ${large},1 ${at(to, radius)}`;
  return hole === 0 ? `M${number(x)},${number(y)}L${outside}Z` : `M${outside}L${at(to, hole)}A${number(hole)},${number(hole)} 0 ${large},0 ${at(from, hole)}Z`;
}

const overlaps = (a: Box, b: Box): boolean => a.left < b.right && b.left < a.right && a.top < b.bottom && b.top < a.bottom;

/** Corta um texto com reticências para caber em um espaço. */
function clip(text: string, room: number, size: number, measure: Measure, bold = false): string {
  if (measure(text, size, bold) <= room) return text;
  let low = 0;
  let high = text.length;
  while (low < high) {
    const middle = (low + high + 1) >> 1;
    if (measure(`${text.slice(0, middle).trimEnd()}…`, size, bold) <= room) low = middle;
    else high = middle - 1;
  }
  return low === 0 ? "" : `${text.slice(0, low).trimEnd()}…`;
}
