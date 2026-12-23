import { z } from "zod";

/**
 * Formato do WorkbookSpec, o documento que a IDE e a API produzem.
 *
 * Aqui só se verifica a FORMA: tipos, campos obrigatórios e campos
 * desconhecidos. Tudo que depende de comparar partes do documento entre si,
 * ou de conhecer o Excel, é responsabilidade do pacote `core`.
 *
 * Os objetos são estritos de propósito: um campo com erro de digitação deve
 * virar erro, e não ser ignorado em silêncio.
 */

/** Só ASCII, porque a chave é escrita dentro das fórmulas, como `{preco}`. */
const key = z.string().regex(/^[A-Za-z][A-Za-z0-9_]*$/, "Use letras sem acento, números e _, começando por letra.");
/** Diz se um texto pode ser usado como chave de coluna. */
export const isColumnKey = (text: string): boolean => key.safeParse(text).success;

const blockId = z.string().regex(/^[A-Za-z][A-Za-z0-9_-]*$/, "Use letras sem acento, números, _ e -, começando por letra.");

const currency = z.enum(["BRL", "USD", "EUR"]);
const decimals = z.int().min(0).max(10);

const numberFormat = z.strictObject({ type: z.literal("number"), decimals: decimals.optional() });
const currencyFormat = z.strictObject({ type: z.literal("currency"), currency, decimals: decimals.optional() });
const percentFormat = z.strictObject({ type: z.literal("percent"), decimals: decimals.optional() });
const dateFormat = z.strictObject({ type: z.literal("date") });

/** Como exibir o resultado de uma fórmula. */
const formulaFormat = z.discriminatedUnion("type", [numberFormat, currencyFormat, percentFormat, dateFormat]);

const hexColor = z.string().regex(/^#[0-9A-Fa-f]{6}$/, "Use uma cor como #1F4E78.");

/** Aparência escolhida pelo usuário. O que não for informado segue o padrão do bloco. */
const style = z.strictObject({
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  strike: z.boolean().optional(),
  /** Nome da letra, como `Arial`. O arquivo só guarda o nome: ela precisa existir no computador de quem abrir. */
  font: z.string().regex(/^[\p{L}\p{N}][\p{L}\p{N} ._-]{0,30}$/u, "Use o nome de uma letra, como Arial.").optional(),
  color: hexColor.optional(),
  fill: hexColor.optional(),
  align: z.enum(["left", "center", "right"]).optional(),
  verticalAlign: z.enum(["top", "middle", "bottom"]).optional(),
  /** Quebra o texto em várias linhas dentro da célula. */
  wrap: z.boolean().optional(),
  fontSize: z.number().min(6).max(96).optional(),
  /** Lados com borda. Uma lista vazia remove a borda padrão do bloco. */
  borders: z.array(z.enum(["top", "right", "bottom", "left"])).max(4).optional(),
});

const columnBase = {
  key,
  header: z.string(),
  /** Largura em caracteres, na mesma unidade do Excel. Sem ela, é calculada pelo conteúdo. */
  width: z.number().min(1).max(255).optional(),
  /** Aparência dos dados da coluna, sem o cabeçalho. */
  style: style.optional(),
};

const column = z.discriminatedUnion("type", [
  z.strictObject({ ...columnBase, type: z.literal("text") }),
  z.strictObject({ ...columnBase, type: z.literal("boolean") }),
  numberFormat.extend(columnBase),
  currencyFormat.extend(columnBase),
  percentFormat.extend(columnBase),
  dateFormat.extend(columnBase),
  z.strictObject({ ...columnBase, type: z.literal("formula"), formula: z.string(), format: formulaFormat.optional() }),
]);

/** Datas são texto `AAAA-MM-DD`: JSON não tem data, e um texto sem hora não sofre com fuso. */
const rowValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);

const blockBase = {
  id: blockId,
  /** Posição fixa, como `A3`. Todo bloco usa `at` ou `below`, nunca os dois. */
  at: z.string().optional(),
  /** Id do bloco acima. A posição acompanha o tamanho dele. */
  below: z.string().optional(),
  /** Linhas vazias entre este bloco e o de `below`. */
  gap: z.int().min(0).max(1000).optional(),
};

const textBlock = z.strictObject({
  ...blockBase,
  type: z.literal("text"),
  text: z.string(),
  style: z.enum(["title", "subtitle", "note"]).default("title"),
});

const tableBlock = z.strictObject({
  ...blockBase,
  type: z.literal("table"),
  columns: z.array(column).min(1),
  rows: z.array(z.record(z.string(), rowValue)).default([]),
});

const summaryBlock = z.strictObject({
  ...blockBase,
  type: z.literal("summary"),
  /** Tabela resumida. Pode ser omitida quando `below` já aponta para ela. */
  table: z.string().optional(),
  column: z.string(),
  /** `count` conta as células preenchidas, de qualquer tipo. */
  fn: z.enum(["sum", "average", "count", "min", "max"]),
  label: z.string().optional(),
});

/**
 * Uma célula fora dos blocos, como em qualquer planilha. Tem um valor ou uma
 * fórmula com endereços, como `SUM(B2:B10) * $D$1`. Só com estilo, pode ficar
 * sobre um bloco, e muda a aparência daquela célula dele.
 */
const freeCell = z.strictObject({
  value: z.union([z.string(), z.number(), z.boolean()]).optional(),
  formula: z.string().optional(),
  /** Com o formato de data, o valor é o texto `AAAA-MM-DD`. */
  format: formulaFormat.optional(),
  style: style.optional(),
});

/**
 * De onde vem uma parte dos dados de um gráfico: uma célula ou uma linha de
 * células, como `B2:B10` ou `Vendas!B2:B10`. Sem o nome da aba, é a do gráfico.
 */
const chartRange = z.string().max(100);
const chartText = z.string().max(255);

const chartSeries = z.strictObject({
  /** Nome na legenda. `nameFrom` o busca em uma célula e vale mais que `name`. */
  name: chartText.optional(),
  nameFrom: chartRange.optional(),
  values: chartRange,
  /** Sem ela, a cor vem da posição da série. */
  color: hexColor.optional(),
  /** Cores das fatias, em gráficos de pizza e de rosca. */
  pointColors: z.array(hexColor).max(1000).optional(),
});

const chart = z.strictObject({
  id: blockId,
  type: z.enum(["column", "bar", "line", "area", "pie", "doughnut", "scatter"]),
  /** Empilha as séries, pelo valor ou pela participação no total. Não muda pizza, rosca e dispersão. */
  stack: z.enum(["normal", "percent"]).optional(),
  title: chartText.optional(),
  /** Célula em que fica o canto de cima, à esquerda. O gráfico acompanha essa célula. */
  at: z.string(),
  /** Distância até o canto da célula, em pixels. */
  offset: z.strictObject({ x: z.int().min(0).max(2000).default(0), y: z.int().min(0).max(2000).default(0) }).optional(),
  /** Tamanho em pixels. */
  width: z.int().min(120).max(4000).default(480),
  height: z.int().min(90).max(4000).default(288),
  /** Textos do eixo horizontal, nomes das fatias ou, na dispersão, os valores de X. */
  categories: chartRange.optional(),
  /** Pizza e rosca mostram só a primeira. */
  series: z.array(chartSeries).max(255).default([]),
  /** Sem ela, a legenda fica embaixo e só aparece quando há o que distinguir. */
  legend: z.enum(["top", "right", "bottom", "left", "none"]).optional(),
  /** Escreve os valores no gráfico. Em pizza e rosca, as porcentagens. */
  labels: z.boolean().optional(),
  /** Título do eixo das categorias e do eixo dos valores. */
  categoryTitle: chartText.optional(),
  valueTitle: chartText.optional(),
  /** Em barras, a primeira categoria vem em cima. Verdadeiro a põe embaixo, como o Excel faz sozinho. */
  firstAtBottom: z.boolean().optional(),
});

const sheet = z.strictObject({
  name: z.string(),
  /** O teto existe porque a busca por sobreposição compara os blocos dois a dois. */
  blocks: z.array(z.discriminatedUnion("type", [textBlock, tableBlock, summaryBlock])).max(1000).default([]),
  /** Células livres, pelo endereço: `{ "B2": { "value": 10 } }`. */
  cells: z.record(z.string(), freeCell).optional(),
  /** Larguras escolhidas, pela letra da coluna. Valem mais que as das tabelas. */
  columnWidths: z.record(z.string(), z.number().min(1).max(255)).optional(),
  /** Alturas escolhidas, em pontos, pelo número da linha. Sem elas, a altura acompanha o conteúdo. */
  rowHeights: z.record(z.string(), z.number().min(1).max(409)).optional(),
  /** Áreas mescladas, como `["A1:C1"]`. O conteúdo fica na primeira célula de cada uma. O teto existe pelo mesmo motivo dos blocos. */
  merges: z.array(z.string()).max(10_000).optional(),
  /** Quantas linhas de cima e colunas da esquerda ficam paradas ao rolar. */
  frozen: z.strictObject({ rows: z.int().min(0).max(1000).default(0), cols: z.int().min(0).max(100).default(0) }).optional(),
  /** Gráficos, do que fica atrás ao que fica na frente. */
  charts: z.array(chart).max(200).optional(),
});

export const workbookSchema = z.strictObject({
  /** Permite mudar o formato no futuro e ainda abrir documentos antigos. */
  version: z.literal(1),
  sheets: z.array(sheet).min(1),
});

/** O que se pode escrever: campos com valor padrão são opcionais. */
export type WorkbookInput = z.input<typeof workbookSchema>;
/** O documento já conferido, com os valores padrão preenchidos. */
export type WorkbookSpec = z.output<typeof workbookSchema>;

export type SheetSpec = WorkbookSpec["sheets"][number];
export type Block = SheetSpec["blocks"][number];
export type TextBlock = Extract<Block, { type: "text" }>;
export type TableBlock = Extract<Block, { type: "table" }>;
export type SummaryBlock = Extract<Block, { type: "summary" }>;
export type Column = TableBlock["columns"][number];
export type ColumnType = Column["type"];
export type RowValue = z.output<typeof rowValue>;
export type CellStyle = z.output<typeof style>;
export type FreeCell = z.output<typeof freeCell>;
export type Chart = z.output<typeof chart>;
export type ChartSeries = Chart["series"][number];
export type ChartType = Chart["type"];
export type NumericFormat = z.output<typeof formulaFormat>;
