import { EXCEL, type PreviewSheet } from "@xlsx-copilot/core";
import { indexMerges } from "../document/merges.ts";
import { Axis } from "./axis.ts";
import { DEFAULT_FONT_SIZE, fontSizeOf, lineHeightOf, linesOf } from "./text.ts";

/** Altura do Excel para a fonte padrão, em pixels. */
const ROW_HEIGHT = 20;
/** O Excel não passa de 409 pontos. */
const MAX_ROW_HEIGHT = 545;
/** Largura do Excel para colunas sem conteúdo, em caracteres. */
const DEFAULT_WIDTH = 8.43;

/** 7 pixels por caractere, mais a margem, é a conta do Excel com a fonte padrão. */
export const widthToPixels = (width: number): number => Math.round(width * 7 + 5);
export const pixelsToWidth = (pixels: number): number => Math.max(Math.round(((pixels - 5) / 7) * 100) / 100, 1);
/** A altura das linhas é guardada em pontos, como no Excel. */
export const pixelsToPoints = (pixels: number): number => Math.round(pixels * 75) / 100;

export interface Metrics {
  rows: Axis;
  cols: Axis;
  zoom: number;
}

export function createMetrics({ columnWidths, rowHeights, merges, cells, hiddenRows, hiddenColumns }: PreviewSheet, zoom: number): Metrics {
  const heights = new Map<number, number>();
  const mergeAt = indexMerges(merges);
  const grow = (row: number, height: number) => heights.set(row, Math.max(heights.get(row) ?? ROW_HEIGHT, height));
  for (const cell of cells) {
    if (rowHeights.has(cell.row)) continue;
    const merge = mergeAt(cell);
    const size = fontSizeOf(cell);
    // Como no Excel, a linha cresce para caber a maior letra e o texto quebrado,
    // a não ser em uma área mesclada, em que não se sabe qual linha crescer.
    if (size > DEFAULT_FONT_SIZE + 1 && (!merge || merge.top === merge.bottom)) grow(cell.row, Math.ceil(size * (4 / 3) * 1.32) + 1);
    const lines = merge ? null : linesOf(cell, widthToPixels(columnWidths.get(cell.col) ?? DEFAULT_WIDTH));
    if (lines && lines.length > 1) grow(cell.row, Math.min(lines.length * lineHeightOf(size) + 1, MAX_ROW_HEIGHT));
  }
  for (const [row, points] of rowHeights) heights.set(row, Math.round(points * (4 / 3)));
  const scaled = (sizes: Iterable<[number, number]>, hidden: ReadonlySet<number>) => {
    const pixels = new Map(Array.from(sizes, ([index, size]) => [index, Math.round(size * zoom)]));
    for (const index of hidden) pixels.set(index, 0);
    return pixels;
  };
  return {
    rows: new Axis(EXCEL.maxRows, Math.round(ROW_HEIGHT * zoom), scaled(heights, hiddenRows)),
    cols: new Axis(
      EXCEL.maxColumns,
      Math.round(widthToPixels(DEFAULT_WIDTH) * zoom),
      scaled(Array.from(columnWidths, ([col, width]): [number, number] => [col, widthToPixels(width)]), hiddenColumns),
    ),
    zoom,
  };
}
