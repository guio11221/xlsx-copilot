import type { CellStyle, ChartType, ConditionalFormat, NumericFormat, Validation } from "@xlsx-copilot/spec";
import type { Area, Position } from "../excel/address.ts";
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
  /** O resultado muda sozinho, porque a fórmula usa TODAY, NOW ou um número aleatório, direta ou indiretamente. */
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

/** Dados de um gráfico tirados da planilha. */
export interface ChartData<T> {
  /** De onde vieram, na escrita do Excel, como `Vendas!$B$2:$B$10`. */
  ref: string;
  values: T[];
  /** O formato da primeira célula, que vale para todos. */
  format?: NumericFormat;
}

export interface CompiledChartSeries extends ChartData<number | null> {
  name: string;
  /** Célula do nome, quando ele vem de uma. */
  nameRef?: string;
  color: string;
  /** Uma cor por fatia, só em pizza e rosca. */
  pointColors?: string[];
}

/** Um gráfico com os dados já lidos e as escolhas automáticas já feitas. */
export interface CompiledChart {
  id: string;
  type: ChartType;
  stack?: "normal" | "percent";
  title?: string;
  /** Célula do canto de cima, à esquerda, e a distância até ele em pixels. */
  origin: Position;
  offset: { x: number; y: number };
  width: number;
  height: number;
  categories: ChartData<CellValue> | null;
  series: CompiledChartSeries[];
  legend: "top" | "right" | "bottom" | "left" | "none";
  labels: boolean;
  categoryTitle?: string;
  valueTitle?: string;
  firstAtBottom: boolean;
  /** Marca cada ponto da linha. Com muitos, as marcas esconderiam a linha. */
  markers: boolean;
  /** Formato dos números no eixo dos valores. */
  axisFormat?: NumericFormat;
  /** Formato dos valores escritos no gráfico. */
  labelFormat?: NumericFormat;
  /** Formato do eixo das categorias, quando elas são números ou datas. */
  categoryFormat?: NumericFormat;
}

export interface CompiledFilter {
  /** Os títulos e os dados. */
  area: Area;
  /** Colunas com alguma escolha feita. */
  columns: {
    /** Posição no filtro, a partir de zero. */
    index: number;
    /** Os textos aceitos que existem na coluna. */
    texts: string[];
    /** As datas aceitas, como `2026-12-23`. */
    dates: string[];
    acceptsBlank: boolean;
  }[];
  /** As linhas que não passaram. */
  hiddenRows: ReadonlySet<number>;
}

/** Uma regra de formatação condicional ou de validação, com as fórmulas na sintaxe do Excel. */
export interface CompiledRule<Rule> {
  rule: Rule;
  area: Area;
  formulas: string[];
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
  /** Linhas que não aparecem, escondidas à mão ou pelo filtro. */
  hiddenRows: ReadonlySet<number>;
  hiddenColumns: ReadonlySet<number>;
  filter: CompiledFilter | null;
  charts: CompiledChart[];
  conditionalFormats: CompiledRule<ConditionalFormat>[];
  validations: CompiledRule<Validation>[];
}

/** A planilha em células, pronta para virar arquivo ou aparecer na tela. */
export interface CompiledWorkbook {
  sheets: CompiledSheet[];
}
