import type { CellStyle, NumericFormat } from "@xlsx-copilot/spec";
import type { Area } from "../excel/address.ts";
import type { CellValue } from "../formula/values.ts";

/** O papel da célula. `free` é a que não pertence a nenhum bloco. Quem grava ou desenha decide a aparência de cada um. */
export type CellRole = "title" | "subtitle" | "note" | "header" | "data" | "summary" | "free";

/** Uma célula pronta: posição, valor e formato definidos, sem mais nada a decidir. */
export interface CompiledCell {
  row: number;
  col: number;
  role: CellRole;
  /** Em células com fórmula, é o resultado já calculado. */
  value: CellValue;
  /** Fórmula na sintaxe do Excel, sem o `=`. */
  formula?: string;
  /** O resultado muda com o passar dos dias, porque a fórmula usa TODAY direta ou indiretamente. */
  isDaily?: true;
  /** Código de formato do Excel, como `0.00%`. */
  numberFormat?: string;
  /** O mesmo formato, como está na spec, para quem vai desenhar na tela. */
  format?: NumericFormat;
  /** Só aparece quando difere do padrão do Excel (texto à esquerda, número à direita). */
  align?: "right";
  /** Aparência escolhida pelo usuário. Vale mais que a do papel. */
  style?: CellStyle;
}

export interface CompiledSheet {
  name: string;
  cells: CompiledCell[];
  /** Largura por número de coluna, em caracteres. */
  columnWidths: Map<number, number>;
  /** Altura das linhas em que foi escolhida, em pontos. As outras acompanham o conteúdo. */
  rowHeights: Map<number, number>;
  /** Áreas mescladas, sem sobreposição. O conteúdo está na primeira célula de cada uma. */
  merges: Area[];
  /** Linhas e colunas que ficam paradas ao rolar. */
  frozen: { rows: number; cols: number };
}

/** A planilha em células, pronta para virar arquivo ou aparecer na tela. */
export interface CompiledWorkbook {
  sheets: CompiledSheet[];
}
