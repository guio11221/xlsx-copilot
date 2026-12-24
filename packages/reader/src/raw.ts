import type { CellStyle, RuleStyle } from "@xlsx-copilot/core";
import type { ReadFormat } from "./number-format.ts";
import { toBorders, type ReadStyle } from "./styles.ts";
import type { RawSheet } from "./worksheet.ts";

/** Um nome definido no arquivo, como `Taxa` para `Config!$B$1`. */
export interface DefinedName {
  name: string;
  formula: string;
  /** Nome da aba em que vale, quando não vale em todas. */
  sheet?: string;
}

/** Uma pasta de trabalho como está no arquivo. É o ponto em que todos os formatos do Excel se encontram. */
export interface RawWorkbook {
  sheets: {
    name: string;
    /** Onde ela está no pacote, para achar os gráficos. */
    path?: string;
    /** Lê as células. Uma aba por vez, para um arquivo grande não ficar inteiro na memória. */
    read(): RawSheet | Promise<RawSheet>;
  }[];
  uses1904: boolean;
  names: DefinedName[];
  styles: ReadStyle[];
  /** Para a formatação condicional: as aparências que as regras citam pela posição, e as cores do tema. */
  ruleLooks?: { styles: RuleStyle[]; isSimplified: boolean; theme: readonly string[] };
  /** Textos que as células citam pela posição. */
  texts: string[];
  /** Os que têm formatação em só uma parte. */
  formatted: Set<number>;
}

export const emptySheet = (): RawSheet => ({ cells: [], columns: [], rowHeights: new Map(), hiddenRows: new Set(), hiddenColumns: [], filter: null, merges: [], frozen: { rows: 0, cols: 0 }, conditions: [], validations: [], features: new Map() });

export function countFeature(sheet: RawSheet, feature: string): void {
  sheet.features.set(feature, (sheet.features.get(feature) ?? 0) + 1);
}

/** Aparência lida de um formato binário, ainda com os números dele. */
export interface BinaryLook {
  font: CellStyle | undefined;
  fill: string | undefined;
  /** Estilo da linha de cada lado (0 é sem borda) e a cor. */
  borders: readonly { side: NonNullable<CellStyle["borders"]>[number]; line: number; color: string | undefined }[];
  horizontal: number;
  vertical: number;
  wrap: boolean;
  number: ReadFormat;
}

const HORIZONTAL = [undefined, "left", "center", "right", undefined, undefined, "center"] as const;
const VERTICAL = ["top", "middle"] as const;
/** Os traçados de borda, pelo número. */
const LINES = ["none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];

export function toReadStyle({ font, fill, borders, horizontal, vertical, wrap, number }: BinaryLook): ReadStyle {
  const edges = toBorders(borders.filter(({ line }) => line !== 0).map((border) => ({ ...border, line: LINES[border.line] ?? "" })));
  const align = HORIZONTAL[horizontal];
  const verticalAlign = VERTICAL[vertical];
  const style: CellStyle = {
    ...font,
    ...(fill && { fill }),
    ...edges.style,
    ...(align && { align }),
    ...(verticalAlign && { verticalAlign }),
    ...(wrap && { wrap }),
  };
  return {
    ...(Object.keys(style).length > 0 && { style }),
    number,
    isSimplified: edges.isSimplified,
  };
}
