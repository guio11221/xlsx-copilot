import { formatAddress, type Chart } from "@xlsx-copilot/core";
import type { Archive } from "./archive.ts";
import { readChart, type ChartContext } from "./chart.ts";
import type { LossList } from "./losses.ts";
import type { RawSheet } from "./worksheet.ts";
import { child, descendants, parseTree, type XmlNode } from "./xml.ts";

/** O teto do documento para cada aba. */
const MAX_CHARTS = 200;
const EMU_PER_PIXEL = 9525;
/** Medidas do Excel para linhas e colunas sem tamanho escolhido, em pixels. */
const COLUMN = 64;
const ROW = 20;

type Sizes = Pick<RawSheet, "columns" | "rowHeights">;

/** Lê os gráficos desenhados sobre uma aba. `path` é a parte dela no arquivo. */
export async function readCharts(archive: Archive, path: string, index: number, sizes: Sizes, context: ChartContext, losses: LossList): Promise<Chart[]> {
  const charts: Chart[] = [];
  for (const { type, path: drawing } of (await archive.relationships(path)).values()) {
    if (type !== "drawing") continue;
    const source = await archive.text(drawing);
    if (source === null) continue;
    const links = await archive.relationships(drawing);
    const root = parseTree(source);
    for (const anchor of ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"].flatMap((name) => descendants(root, name))) {
      // Um gráfico de tipo novo aparece como "chart" também, mas a ligação dele é de outro tipo.
      const frames = descendants(anchor, "graphicData").flatMap((data) => child(data, "chart") ?? []);
      if (frames.length === 0) {
        losses.add("image");
        continue;
      }
      const place = placeOf(anchor, sizes);
      const cell = { sheet: index, row: place.row, col: place.col };
      for (const frame of frames) {
        const link = links.get(frame.attributes.id ?? "");
        const xml = link?.type === "chart" && charts.length < MAX_CHARTS ? await archive.text(link.path) : null;
        const read = xml === null ? null : readChart(xml, context);
        if (!read) {
          losses.add("chart", cell);
          continue;
        }
        // Em um grupo, os gráficos dividiriam o mesmo lugar.
        if (read.isSimplified || frames.length > 1) losses.add("chartLook", cell);
        const { x, y, width, height } = place;
        charts.push({ id: `chart${charts.length + 1}`, at: formatAddress(place), ...((x > 0 || y > 0) && { offset: { x, y } }), width, height, ...read.chart });
      }
    }
  }
  return charts;
}

/** A célula do canto, a distância até ele e o tamanho em pixels. */
function placeOf(anchor: XmlNode, { columns, rowHeights }: Sizes) {
  const columnSize = (col: number) => {
    const width = columns.find(({ from, to }) => col >= from && col <= to)?.width;
    return width === undefined || !Number.isFinite(width) ? COLUMN : Math.round(width * 7 + 5);
  };
  const rowSize = (row: number) => Math.round((rowHeights.get(row) ?? ROW * 0.75) * (4 / 3)) || ROW;
  const number = (node: XmlNode | undefined, name: string) => Number(child(node, name)?.text) || 0;
  const pixels = (emu: number) => Math.round(emu / EMU_PER_PIXEL);
  const limit = (size: number, min: number, max: number) => Math.min(Math.max(size, min), max);

  const from = child(anchor, "from");
  const to = child(anchor, "to");
  const col = limit(number(from, "col") + 1, 1, 16_384);
  const row = limit(number(from, "row") + 1, 1, 1_048_576);
  const x = limit(pixels(number(from, "colOff")), 0, columnSize(col));
  const y = limit(pixels(number(from, "rowOff")), 0, rowSize(row));
  const { cx = "0", cy = "0" } = child(anchor, "ext")?.attributes ?? {};
  let width = pixels(Number(cx) || 0);
  let height = pixels(Number(cy) || 0);
  if (to) {
    // Presa a duas células, a área não tem tamanho próprio. Mais que o teto não precisa ser somado.
    width = pixels(number(to, "colOff")) - x;
    for (let index = col; index <= number(to, "col") && width < 4000; index++) width += columnSize(index);
    height = pixels(number(to, "rowOff")) - y;
    for (let index = row; index <= number(to, "row") && height < 4000; index++) height += rowSize(index);
  }
  return { row, col, x, y, width: limit(width, 120, 4000), height: limit(height, 90, 4000) };
}
