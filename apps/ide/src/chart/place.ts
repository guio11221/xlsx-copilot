import { EXCEL, formatAddress, type CompiledChart } from "@xlsx-copilot/core";
import type { Metrics } from "../grid/metrics.ts";

/** Retângulo na tela, em pixels já com zoom, a partir do canto da célula A1. */
export interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** O que muda no documento ao mover ou redimensionar. */
export interface Place {
  at: string;
  offset: { x: number; y: number };
  width: number;
  height: number;
}

export type Handle = "n" | "ne" | "e" | "se" | "s" | "sw" | "w" | "nw";
export const HANDLES: readonly Handle[] = ["n", "ne", "e", "se", "s", "sw", "w", "nw"];

/** Os mesmos limites do documento. */
const MIN = { width: 120, height: 90 };
const MAX = 4000;

export function boxOfChart({ origin, offset, width, height }: CompiledChart, { rows, cols, zoom }: Metrics): Box {
  return { left: cols.startOf(origin.col) + offset.x * zoom, top: rows.startOf(origin.row) + offset.y * zoom, width: width * zoom, height: height * zoom };
}

/** O caminho de volta: a célula do canto e as medidas que vão para o documento. */
export function placeOfBox({ left, top, width, height }: Box, { rows, cols, zoom }: Metrics): Place {
  const row = rows.at(Math.max(top, 0));
  const col = cols.at(Math.max(left, 0));
  const inside = (distance: number) => Math.min(Math.max(Math.round(distance / zoom), 0), 2000);
  const size = (pixels: number, min: number) => Math.min(Math.max(Math.round(pixels / zoom), min), MAX);
  return {
    at: formatAddress({ row: Math.min(row, EXCEL.maxRows), col: Math.min(col, EXCEL.maxColumns) }),
    offset: { x: inside(left - cols.startOf(col)), y: inside(top - rows.startOf(row)) },
    width: size(width, MIN.width),
    height: size(height, MIN.height),
  };
}

export function moveBox(box: Box, x: number, y: number): Box {
  return { ...box, left: Math.max(box.left + x, 0), top: Math.max(box.top + y, 0) };
}

/** Puxa uma borda ou um canto. O lado oposto fica parado, mesmo no tamanho mínimo. */
export function resizeBox(box: Box, handle: Handle, x: number, y: number, zoom: number, keepsShape: boolean): Box {
  const right = box.left + box.width;
  const bottom = box.top + box.height;
  const limit = (size: number, min: number) => Math.min(Math.max(size, min * zoom), MAX * zoom);
  let width = limit(handle.includes("e") ? box.width + x : handle.includes("w") ? Math.min(box.width - x, right) : box.width, MIN.width);
  let height = limit(handle.includes("s") ? box.height + y : handle.includes("n") ? Math.min(box.height - y, bottom) : box.height, MIN.height);
  if (keepsShape && handle.length === 2) {
    const scale = Math.max(width / box.width, height / box.height);
    width = limit(box.width * scale, MIN.width);
    height = limit(box.height * scale, MIN.height);
  }
  return { left: handle.includes("w") ? Math.max(right - width, 0) : box.left, top: handle.includes("n") ? Math.max(bottom - height, 0) : box.top, width, height };
}
