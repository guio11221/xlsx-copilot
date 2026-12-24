import { columnLetter, parseAddress, type PreviewSheet } from "@xlsx-copilot/core";
import type { GridCell } from "./cells.ts";

/** A aba como ela aparece: com a formatação condicional por cima da aparência de cada célula. */
export function withLooks(sheet: PreviewSheet): Omit<PreviewSheet, "cells"> & { cells: GridCell[] } {
  const looks = sheet.rules.looks();
  if (looks.size === 0) return sheet;
  const rest = new Map(looks);
  const cells = sheet.cells.map((cell): GridCell => {
    const address = addressOf(cell.row, cell.col);
    const look = looks.get(address);
    if (!look) return cell;
    rest.delete(address);
    return { ...cell, ...(look.style && { style: { ...cell.style, ...look.style } }), ...(look.bar && { bar: look.bar }) };
  });
  // Uma célula vazia só aparece se a regra der uma cor de fundo a ela.
  for (const [address, { style }] of rest) if (style?.fill) cells.push({ ...parseAddress(address)!, role: "free", value: null, style });
  return { ...sheet, cells };
}

const letters: string[] = [];
/** `formatAddress` com as letras guardadas: aqui ele roda uma vez por célula da aba. */
const addressOf = (row: number, col: number) => (letters[col] ??= columnLetter(col)) + row;
