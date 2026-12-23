import type { CellStyle, FreeCell } from "@xlsx-copilot/core";

/** Mudança de aparência. `null` volta ao padrão. */
export type StyleChange = { [K in keyof CellStyle]?: CellStyle[K] | null };

export function mergeStyle(style: CellStyle | undefined, change: StyleChange): CellStyle | undefined {
  const merged = { ...style, ...change };
  const kept = Object.entries(merged).filter(([, value]) => value !== null && value !== undefined);
  return kept.length === 0 ? undefined : (Object.fromEntries(kept) as CellStyle);
}

/** Troca o estilo de uma célula livre, removendo o campo quando ele fica vazio. */
export function withStyle(cell: FreeCell, style: CellStyle | undefined): FreeCell {
  const { style: _previous, ...rest } = cell;
  return style ? { ...rest, style } : rest;
}

export function isEmptyCell(cell: FreeCell): boolean {
  return Object.keys(cell).length === 0;
}
