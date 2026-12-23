import type { CellStyle, CompiledCell } from "@xlsx-copilot/core";
import { measureText } from "./measure.ts";
import { wrapLines } from "./wrap.ts";

const FALLBACK_FONTS = 'Calibri, Carlito, "Segoe UI", sans-serif';
/** A letra escolhida ou, se ela não existir no computador, a padrão. */
export const fontFamilyOf = (style: CellStyle | undefined): string => (style?.font ? `"${style.font}", ${FALLBACK_FONTS}` : FALLBACK_FONTS);
/** Espaço entre o texto e cada lado da célula. */
export const PADDING = 3;
export const DEFAULT_FONT = "Calibri";
export const DEFAULT_FONT_SIZE = 11;

// Os tamanhos repetem os do arquivo, em packages/writer/src/styles.ts.
const ROLE_FONT_SIZES: Partial<Record<CompiledCell["role"], number>> = { title: 16, subtitle: 12, note: 10 };

type Look = Pick<CompiledCell, "role" | "style">;

export function fontSizeOf({ role, style }: Look): number {
  return style?.fontSize ?? ROLE_FONT_SIZES[role] ?? DEFAULT_FONT_SIZE;
}

export const isBold = ({ role, style }: Look): boolean => style?.bold ?? (role === "title" || role === "header" || role === "summary");
export const isItalic = ({ role, style }: Look): boolean => style?.italic ?? role === "note";

/** O título de uma tabela fica no meio da linha, como no arquivo gerado. */
export const verticalAlignOf = ({ role, style }: Look): NonNullable<CellStyle["verticalAlign"]> => style?.verticalAlign ?? (role === "header" ? "middle" : "bottom");

/** A letra da célula, na forma que o navegador usa para medir. */
export function fontOf(cell: Look, zoom = 1): string {
  return `${isItalic(cell) ? "italic " : ""}${isBold(cell) ? "bold " : ""}${fontSizeOf(cell) * (4 / 3) * zoom}px ${fontFamilyOf(cell.style)}`;
}

/** Altura de uma linha de texto em pixels, com zoom de 100%. */
export const lineHeightOf = (fontSize: number): number => Math.round(fontSize * (4 / 3) * 1.32);

const cache = new Map<string, string[]>();

/**
 * As linhas de uma célula com quebra de texto, ou `null` se ela não quebra.
 * Vale a largura com zoom de 100%, para o zoom não mudar onde o texto quebra.
 */
export function linesOf(cell: CompiledCell, width: number): string[] | null {
  if (!cell.style?.wrap || typeof cell.value !== "string") return null;
  const font = fontOf(cell);
  const key = `${width}|${font}|${cell.value}`;
  let lines = cache.get(key);
  if (!lines) {
    if (cache.size > 50_000) cache.clear();
    // A última letra pode encostar na borda direita, para uma palavra justa não ser cortada.
    lines = wrapLines(cell.value, width - PADDING - 1, (part) => measureText(part, font));
    cache.set(key, lines);
  }
  return lines;
}
