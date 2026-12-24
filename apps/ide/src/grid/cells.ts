import type { Area, CompiledCell, Position, PreviewSheet, RuleLook } from "@xlsx-copilot/core";
import { indexMerges } from "../document/merges.ts";

/** Uma célula como a grade a desenha. */
export interface GridCell extends CompiledCell {
  /** A barra de dados, atrás do valor. */
  bar?: RuleLook["bar"];
}

/** As células de uma aba, organizadas para a tela achar rápido o que precisa. */
export interface SheetCells {
  at(position: Position): GridCell | undefined;
  isFilled(position: Position): boolean;
  /** Células de uma linha, da esquerda para a direita. */
  inRow(row: number): readonly GridCell[];
  within(area: Area): GridCell[];
  /** Áreas mescladas da aba. */
  merges: readonly Area[];
  /** A área mesclada em que a célula está, se houver. */
  mergeAt(position: Position): Area | undefined;
  hiddenRows: ReadonlySet<number>;
  hiddenColumns: ReadonlySet<number>;
  /** Das linhas escondidas, as que são do filtro. */
  filteredRows: ReadonlySet<number>;
  isShown(position: Position): boolean;
  /** Área com conteúdo. Uma aba vazia tem só a A1. */
  used: Area;
}

const NONE: ReadonlySet<number> = new Set();

export function indexCells({ cells, merges, hiddenRows, hiddenColumns, filter }: Pick<PreviewSheet, "cells" | "merges" | "hiddenRows" | "hiddenColumns" | "filter">): SheetCells {
  const rows = new Map<number, GridCell[]>();
  const used: Area = { top: 1, left: 1, bottom: 1, right: 1 };
  for (const cell of cells) {
    const row = rows.get(cell.row);
    if (row) row.push(cell);
    else rows.set(cell.row, [cell]);
    if (cell.value === null) continue;
    used.bottom = Math.max(used.bottom, cell.row);
    used.right = Math.max(used.right, cell.col);
  }
  for (const { bottom, right } of merges) {
    used.bottom = Math.max(used.bottom, bottom);
    used.right = Math.max(used.right, right);
  }
  for (const row of rows.values()) row.sort((a, b) => a.col - b.col);

  const inRow = (row: number) => rows.get(row) ?? [];
  const at = ({ row, col }: Position) => {
    const line = inRow(row);
    let low = 0;
    let high = line.length - 1;
    while (low <= high) {
      const middle = (low + high) >> 1;
      const cell = line[middle]!;
      if (cell.col === col) return cell;
      if (cell.col < col) low = middle + 1;
      else high = middle - 1;
    }
    return undefined;
  };
  return {
    at,
    isFilled: (position) => (at(position)?.value ?? null) !== null,
    inRow,
    within({ top, left, bottom, right }) {
      const lines = bottom - top < rows.size ? Array.from({ length: bottom - top + 1 }, (_, index) => top + index) : [...rows.keys()].filter((row) => row >= top && row <= bottom).sort((a, b) => a - b);
      return lines.flatMap((row) => inRow(row).filter(({ col }) => col >= left && col <= right));
    },
    merges,
    mergeAt: indexMerges(merges),
    hiddenRows,
    hiddenColumns,
    filteredRows: filter?.hiddenRows ?? NONE,
    isShown: ({ row, col }) => !hiddenRows.has(row) && !hiddenColumns.has(col),
    used,
  };
}
