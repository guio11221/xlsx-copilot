import { adjustFormula, serialToDate, type Area, type CompiledCell, type FreeCell, type Position } from "@xlsx-copilot/core";
import { PLAIN, toEditText } from "./input.ts";

/** Uma célula copiada, sem ligação com o lugar de onde veio. */
export interface ClipCell {
  /** Conteúdo e aparência, como célula livre. */
  cell: FreeCell;
  /** O valor em texto, para quando o destino não aceita fórmula nem formato. */
  text: string;
}

/** Só a aparência de uma célula, que o pincel leva para outras. */
export type Look = Pick<FreeCell, "style" | "format">;

export const EMPTY_CLIP: ClipCell = { cell: {}, text: "" };

/** Copia uma célula calculada, seja ela livre ou parte de um bloco. */
export function toClip(compiled: CompiledCell | undefined): ClipCell {
  if (!compiled) return EMPTY_CLIP;
  const { value, formula, format, style } = compiled;
  const isDate = format?.type === "date" && typeof value === "number";
  const plain = isDate ? serialToDate(value) : typeof value === "object" ? null : value;

  const cell: FreeCell = {};
  if (formula !== undefined) cell.formula = formula;
  else if (plain !== null) cell.value = plain;
  if (format) cell.format = pickFormat(format);
  if (style) cell.style = style;
  return { cell, text: toEditText(plain, format ?? PLAIN) };
}

/** Só os campos do formato: em uma tabela, ele vem junto com o resto da coluna. */
export function pickFormat(format: NonNullable<FreeCell["format"]>): NonNullable<FreeCell["format"]> {
  const decimals = "decimals" in format && format.decimals !== undefined ? { decimals: format.decimals } : {};
  switch (format.type) {
    case "currency":
      return { type: "currency", currency: format.currency, ...decimals };
    case "date":
      return { type: "date" };
    case "custom":
      return { type: "custom", code: format.code };
    default:
      return { type: format.type, ...decimals };
  }
}

/**
 * Repete as células copiadas até encher um retângulo, ajustando as fórmulas à
 * distância de cada cópia até o lugar de origem.
 */
export function tileClip(cells: readonly (readonly ClipCell[])[], from: Area, at: Position, rows: number, cols: number): ClipCell[][] {
  const height = cells.length;
  const width = cells[0]!.length;
  return Array.from({ length: rows }, (_, row) =>
    Array.from({ length: cols }, (_, col) => {
      const clip = cells[row % height]![col % width]!;
      if (clip.cell.formula === undefined) return clip;
      const change = {
        kind: "copy",
        rows: at.row + Math.floor(row / height) * height - from.top,
        cols: at.col + Math.floor(col / width) * width - from.left,
      } as const;
      return { ...clip, cell: { ...clip.cell, formula: adjustFormula(clip.cell.formula, change) } };
    }),
  );
}
