import type { CellRole, CellStyle, CompiledCell } from "@xlsx-copilot/core";
import type { Style } from "exceljs";

// O nome é obrigatório em toda fonte: sem ele, cada programa escolhe uma, e
// as células com negrito ou cor sairiam com letra diferente das demais.
const font = { name: "Calibri", size: 11 };
const border = { style: "thin", color: { argb: "FFBFBFBF" } } as const;
const chosenBorder = { style: "thin", color: { argb: "FF000000" } } as const;

/** Aparência de cada papel de célula. É o único lugar com cores e fontes do arquivo. */
const ROLE_STYLES: Record<CellRole, Partial<Style>> = {
  title: { font: { ...font, bold: true, size: 16 } },
  subtitle: { font: { ...font, size: 12, color: { argb: "FF595959" } } },
  note: { font: { ...font, italic: true, size: 10, color: { argb: "FF7F7F7F" } } },
  header: {
    font: { ...font, bold: true, color: { argb: "FFFFFFFF" } },
    fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } },
    alignment: { vertical: "middle" },
  },
  data: { font, border: { bottom: border } },
  summary: { font: { ...font, bold: true } },
  free: { font },
};

/**
 * Devolve uma função que monta o estilo das células de um arquivo.
 *
 * Células iguais recebem o MESMO objeto, e não uma cópia: o ExcelJS reconhece
 * estilos repetidos pela identidade do objeto, e com um objeto por célula ele
 * refaria todo o trabalho em cada uma.
 */
export function createStyleCache(): (cell: Pick<CompiledCell, "role" | "numberFormat" | "align" | "style">) => Partial<Style> {
  const cache = new Map<string, Partial<Style>>();
  return ({ role, numberFormat, align, style: chosen }) => {
    const key = `${role}|${align ?? ""}|${numberFormat ?? ""}|${chosen ? JSON.stringify(chosen) : ""}`;
    let style = cache.get(key);
    if (!style) {
      style = { ...ROLE_STYLES[role] };
      if (numberFormat !== undefined) style.numFmt = numberFormat;
      if (align) style.alignment = { ...style.alignment, horizontal: align };
      if (chosen) applyChosenStyle(style, chosen);
      cache.set(key, style);
    }
    return style;
  };
}

/** Coloca por cima da aparência padrão só o que o usuário escolheu. */
function applyChosenStyle(target: Partial<Style>, style: CellStyle): void {
  target.font = {
    ...target.font,
    ...(style.bold !== undefined && { bold: style.bold }),
    ...(style.italic !== undefined && { italic: style.italic }),
    ...(style.underline !== undefined && { underline: style.underline }),
    ...(style.strike !== undefined && { strike: style.strike }),
    ...(style.font !== undefined && { name: style.font }),
    ...(style.fontSize !== undefined && { size: style.fontSize }),
    ...(style.color !== undefined && { color: { argb: toArgb(style.color) } }),
  };
  if (style.fill !== undefined) target.fill = { type: "pattern", pattern: "solid", fgColor: { argb: toArgb(style.fill) } };
  if (style.wrap !== undefined) target.alignment = { ...target.alignment, wrapText: style.wrap };
  if (style.verticalAlign !== undefined) target.alignment = { ...target.alignment, vertical: style.verticalAlign };
  if (style.align !== undefined) target.alignment = { ...target.alignment, horizontal: style.align };
  if (style.borders !== undefined) target.border = Object.fromEntries(style.borders.map((side) => [side, chosenBorder]));
}

/** O arquivo usa ARGB, em que FF é totalmente opaco. */
function toArgb(color: string): string {
  return `FF${color.slice(1).toUpperCase()}`;
}
