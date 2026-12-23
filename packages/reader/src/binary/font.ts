import type { CellStyle } from "@xlsx-copilot/core";
import { DEFAULT_FONT, DEFAULT_FONT_SIZE, FONT_NAME } from "../styles.ts";

interface BinaryFont {
  /** Tamanho em vigésimos de ponto. */
  height: number;
  /** Marcas de itálico e de tachado. */
  flags: number;
  weight: number;
  underline: number;
  name: string;
  color: string | undefined;
}

const ITALIC = 0x02;
const STRIKE = 0x08;
const BOLD_FROM = 600;

/** Guarda só o que difere do padrão, como nas letras do .xlsx. */
export function toFontStyle({ height, flags, weight, underline, name, color }: BinaryFont): CellStyle {
  const size = Math.min(Math.max(height / 20, 6), 96);
  return {
    ...(weight >= BOLD_FROM && { bold: true }),
    ...((flags & ITALIC) !== 0 && { italic: true }),
    ...((flags & STRIKE) !== 0 && { strike: true }),
    ...(underline !== 0 && { underline: true }),
    ...(name !== DEFAULT_FONT && FONT_NAME.test(name) && { font: name }),
    ...(size !== DEFAULT_FONT_SIZE && { fontSize: size }),
    ...(color && color !== "#000000" && { color }),
  };
}
