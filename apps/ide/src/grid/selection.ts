import { EXCEL, type Area, type Position } from "@xlsx-copilot/core";
import { expandToMerges } from "../document/merges.ts";
import type { SheetCells } from "./cells.ts";

type Merges = Pick<SheetCells, "merges" | "mergeAt">;
type Hidden = Pick<SheetCells, "hiddenRows" | "hiddenColumns">;

/** Células selecionadas. `active` é a que recebe o que for digitado. */
export interface Selection {
  active: Position;
  /** Canto oposto a `active` ao estender com Shift ou arrastar. */
  head: Position;
  area: Area;
}

export function selectCell(position: Position): Selection {
  return selectRange(position, position);
}

export function selectRange(active: Position, head: Position): Selection {
  return {
    active,
    head,
    area: {
      top: Math.min(active.row, head.row),
      left: Math.min(active.col, head.col),
      bottom: Math.max(active.row, head.row),
      right: Math.max(active.col, head.col),
    },
  };
}

export function selectArea(area: Area): Selection {
  return { active: { row: area.top, col: area.left }, head: { row: area.bottom, col: area.right }, area };
}

/** Linhas ou colunas inteiras, de `from` até `to`. */
export function selectLines(axis: "row" | "col", from: number, to: number): Selection {
  const [low, high] = from < to ? [from, to] : [to, from];
  const area =
    axis === "row"
      ? { top: low, bottom: high, left: 1, right: EXCEL.maxColumns }
      : { top: 1, bottom: EXCEL.maxRows, left: low, right: high };
  const active = axis === "row" ? { row: from, col: 1 } : { row: 1, col: from };
  return { active, head: axis === "row" ? { row: to, col: 1 } : { row: 1, col: to }, area };
}

export const isWholeColumns = (area: Area): boolean => area.top === 1 && area.bottom === EXCEL.maxRows;
export const isWholeRows = (area: Area): boolean => area.left === 1 && area.right === EXCEL.maxColumns;
export const isSingle = (area: Area): boolean => area.top === area.bottom && area.left === area.right;

export function clampPosition({ row, col }: Position): Position {
  return { row: Math.min(Math.max(row, 1), EXCEL.maxRows), col: Math.min(Math.max(col, 1), EXCEL.maxColumns) };
}

/**
 * Ajusta a seleção às áreas mescladas: ela nunca corta uma ao meio, e quem
 * recebe a digitação é sempre a primeira célula. Linhas e colunas inteiras
 * ficam como foram pedidas.
 */
export function fitSelection(selection: Selection, { merges, mergeAt }: Merges): Selection {
  if (merges.length === 0) return selection;
  const { active, area } = selection;
  const merge = mergeAt(active);
  return {
    ...selection,
    active: merge ? { row: merge.top, col: merge.left } : active,
    area: isWholeColumns(area) || isWholeRows(area) ? area : expandToMerges(area, merges),
  };
}

/** Diz se a seleção é uma célula só, mesmo que ela seja mesclada. */
export function isOneCell({ active, area }: Selection, { mergeAt }: Merges): boolean {
  const merge = mergeAt(active);
  return merge ? merge.top === area.top && merge.left === area.left && merge.bottom === area.bottom && merge.right === area.right : isSingle(area);
}

/** Anda a partir de uma célula. De dentro de uma área mesclada, sai pela borda dela. */
export function step(from: Position, rows: number, cols: number, cells: Merges & Hidden): Position {
  const { top, left, bottom, right } = cells.mergeAt(from) ?? { top: from.row, bottom: from.row, left: from.col, right: from.col };
  const next = {
    row: rows > 0 ? bottom + rows : rows < 0 ? top + rows : from.row,
    col: cols > 0 ? right + cols : cols < 0 ? left + cols : from.col,
  };
  return toShown(next, rows, cols, cells);
}

/** Se a célula estiver oculta, a próxima à vista naquele sentido ou, se não houver, no contrário. */
export function toShown(position: Position, rows: number, cols: number, { hiddenRows, hiddenColumns }: Hidden): Position {
  const find = (from: number, direction: number, hidden: ReadonlySet<number>, max: number) => {
    if (direction === 0 || !hidden.has(from)) return from;
    let index = from;
    while (hidden.has(index)) index += Math.sign(direction);
    if (index >= 1 && index <= max) return index;
    for (index = from; hidden.has(index); ) index -= Math.sign(direction);
    return index;
  };
  return { row: find(position.row, rows, hiddenRows, EXCEL.maxRows), col: find(position.col, cols, hiddenColumns, EXCEL.maxColumns) };
}

/** Como `stepInside`, sem parar no que está oculto ou por baixo de uma mesclagem. */
export function stepInsideVisible(area: Area, from: Position, rows: number, cols: number, { mergeAt, hiddenRows, hiddenColumns }: Merges & Hidden): Position {
  const isHidden = (position: Position) => {
    if (hiddenRows.has(position.row) || hiddenColumns.has(position.col)) return true;
    const merge = mergeAt(position);
    return merge !== undefined && (merge.top !== position.row || merge.left !== position.col);
  };
  let next = stepInside(area, from, rows, cols);
  // Com a seleção toda oculta, a volta completa termina onde começou.
  for (let left = (area.bottom - area.top + 1) * (area.right - area.left + 1); left > 0 && isHidden(next); left--) next = stepInside(area, next, rows, cols);
  return next;
}

/** A próxima célula dentro da seleção, dando a volta no fim. Vale para Enter e Tab. */
export function stepInside(area: Area, { row, col }: Position, rows: number, cols: number): Position {
  const height = area.bottom - area.top + 1;
  const width = area.right - area.left + 1;
  // Enter anda por colunas e Tab por linhas. O índice conta as células nessa ordem.
  const index = rows !== 0 ? (col - area.left) * height + (row - area.top) + rows : (row - area.top) * width + (col - area.left) + cols;
  const wrapped = (index + height * width) % (height * width);
  return rows !== 0
    ? { row: area.top + (wrapped % height), col: area.left + Math.floor(wrapped / height) }
    : { row: area.top + Math.floor(wrapped / width), col: area.left + (wrapped % width) };
}

/** Ctrl+seta: vai até o fim do conteúdo, ou até o próximo, se houver um vazio. */
export function jump(from: Position, rows: number, cols: number, cells: Pick<SheetCells, "isFilled" | "used"> & Hidden): Position {
  const { isFilled, used } = cells;
  const step = (position: Position) => toShown({ row: position.row + rows, col: position.col + cols }, rows, cols, cells);
  const beyond = ({ row, col }: Position) =>
    row < 1 || col < 1 || (rows > 0 && row > used.bottom) || (cols > 0 && col > used.right) || row > EXCEL.maxRows || col > EXCEL.maxColumns;
  const edge = toShown(clampPosition({ row: from.row + rows * EXCEL.maxRows, col: from.col + cols * EXCEL.maxColumns }), rows, cols, cells);

  let current = step(from);
  // No começo da planilha, com as primeiras linhas ocultas, não há para onde ir.
  if (beyond(current) || current.row === from.row && current.col === from.col) return edge;
  if (isFilled(from) && isFilled(current)) {
    for (let next = step(current); !beyond(next) && isFilled(next) && (next.row !== current.row || next.col !== current.col); next = step(next)) current = next;
    return current;
  }
  while (!isFilled(current)) {
    const next = step(current);
    if (beyond(next) || (next.row === current.row && next.col === current.col)) return edge;
    current = next;
  }
  return current;
}

/** O bloco de células preenchidas em volta de uma, como no Ctrl+A do Excel. */
export function currentRegion(position: Position, isFilled: (position: Position) => boolean): Area {
  const area = { top: position.row, left: position.col, bottom: position.row, right: position.col };
  const anyInRow = (row: number) => {
    for (let col = Math.max(area.left - 1, 1); col <= area.right + 1; col++) if (isFilled({ row, col })) return true;
    return false;
  };
  const anyInCol = (col: number) => {
    for (let row = Math.max(area.top - 1, 1); row <= area.bottom + 1; row++) if (isFilled({ row, col })) return true;
    return false;
  };
  for (let before = ""; before !== JSON.stringify(area); ) {
    before = JSON.stringify(area);
    // Cresce em uma direção até o fim antes de olhar as outras. Conferir as
    // quatro a cada linha faria milhões de consultas em uma tabela comprida.
    while (area.bottom < EXCEL.maxRows && anyInRow(area.bottom + 1)) area.bottom++;
    while (area.top > 1 && anyInRow(area.top - 1)) area.top--;
    while (area.right < EXCEL.maxColumns && anyInCol(area.right + 1)) area.right++;
    while (area.left > 1 && anyInCol(area.left - 1)) area.left--;
  }
  return area;
}
