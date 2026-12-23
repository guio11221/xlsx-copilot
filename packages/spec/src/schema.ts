import { boolean, integer, list, literal, number, object, oneOf, optional, record, scalar, text, variants, withDefault, type Input, type Output } from "./shape.ts";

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
const KEY = /^[A-Za-z][A-Za-z0-9_]*$/;
const key = text({ pattern: KEY, hint: "Use letras sem acento, números e _, começando por letra." });
/** Diz se um texto pode ser usado como chave de coluna. */
export const isColumnKey = (name: string): boolean => KEY.test(name);

const blockId = text({ pattern: /^[A-Za-z][A-Za-z0-9_-]*$/, hint: "Use letras sem acento, números, _ e -, começando por letra." });

const currency = oneOf("BRL", "USD", "EUR");
const decimals = integer(0, 10);

const numberFormat = object({ type: literal("number"), decimals: optional(decimals) });
const currencyFormat = object({ type: literal("currency"), currency, decimals: optional(decimals) });
const percentFormat = object({ type: literal("percent"), decimals: optional(decimals) });
const dateFormat = object({ type: literal("date") });
/**
 * Qualquer outro formato, pelo código do Excel em inglês: `hh:mm`, `0.0" kg"`.
 * Datas e horas são números, em dias, ou textos como `14:30` e `2026-12-23T14:30`.
 */
const customFormat = object({ type: literal("custom"), code: text({ max: 255 }) });

/** Como exibir o resultado de uma fórmula. */
const formulaFormat = variants(numberFormat, currencyFormat, percentFormat, dateFormat, customFormat);

const hexColor = text({ pattern: /^#[0-9A-Fa-f]{6}$/, hint: "Use uma cor como #1F4E78." });

const borderLine = object({ style: optional(oneOf("thin", "medium", "thick", "dashed", "dotted", "double")), color: optional(hexColor) });

/** Aparência escolhida pelo usuário. O que não for informado segue o padrão do bloco. */
const style = object({
  bold: optional(boolean),
  italic: optional(boolean),
  underline: optional(boolean),
  strike: optional(boolean),
  /** Nome da letra, como `Arial`. O arquivo só guarda o nome: ela precisa existir no computador de quem abrir. */
  font: optional(text({ pattern: /^[\p{L}\p{N}][\p{L}\p{N} ._-]{0,30}$/u, hint: "Use o nome de uma letra, como Arial." })),
  color: optional(hexColor),
  fill: optional(hexColor),
  align: optional(oneOf("left", "center", "right")),
  verticalAlign: optional(oneOf("top", "middle", "bottom")),
  /** Quebra o texto em várias linhas dentro da célula. */
  wrap: optional(boolean),
  fontSize: optional(number(6, 96)),
  /** Lados com borda. Uma lista vazia remove a borda padrão do bloco. */
  borders: optional(list(oneOf("top", "right", "bottom", "left"), { max: 4 })),
  /** Espessura e cor das bordas. O que não for informado é uma linha fina e preta. */
  borderLines: optional(object({ top: optional(borderLine), right: optional(borderLine), bottom: optional(borderLine), left: optional(borderLine) })),
});

const columnBase = {
  key,
  header: text(),
  /** Largura em caracteres, na mesma unidade do Excel. Sem ela, é calculada pelo conteúdo. */
  width: optional(number(1, 255)),
  /** Aparência dos dados da coluna, sem o cabeçalho. */
  style: optional(style),
};

const column = variants(
  object({ ...columnBase, type: literal("text") }),
  object({ ...columnBase, type: literal("boolean") }),
  object({ ...numberFormat.fields, ...columnBase }),
  object({ ...currencyFormat.fields, ...columnBase }),
  object({ ...percentFormat.fields, ...columnBase }),
  object({ ...dateFormat.fields, ...columnBase }),
  object({ ...customFormat.fields, ...columnBase }),
  object({ ...columnBase, type: literal("formula"), formula: text(), format: optional(formulaFormat) }),
);

/** Datas são texto `AAAA-MM-DD`: JSON não tem data, e um texto sem hora não sofre com fuso. */
const rowValue = scalar("string", "number", "boolean", "null");

const blockBase = {
  id: blockId,
  /** Posição fixa, como `A3`. Todo bloco usa `at` ou `below`, nunca os dois. */
  at: optional(text()),
  /** Id do bloco acima. A posição acompanha o tamanho dele. */
  below: optional(text()),
  /** Linhas vazias entre este bloco e o de `below`. */
  gap: optional(integer(0, 1000)),
};

const textBlock = object({
  ...blockBase,
  type: literal("text"),
  text: text(),
  style: withDefault(oneOf("title", "subtitle", "note"), () => "title" as const),
});

const tableBlock = object({
  ...blockBase,
  type: literal("table"),
  columns: list(column, { min: 1 }),
  rows: withDefault(list(record(rowValue)), () => []),
});

const summaryBlock = object({
  ...blockBase,
  type: literal("summary"),
  /** Tabela resumida. Pode ser omitida quando `below` já aponta para ela. */
  table: optional(text()),
  column: text(),
  /** `count` conta as células preenchidas, de qualquer tipo. */
  fn: oneOf("sum", "average", "count", "min", "max"),
  label: optional(text()),
});

/**
 * Uma célula fora dos blocos, como em qualquer planilha. Tem um valor ou uma
 * fórmula com endereços, como `SUM(B2:B10) * $D$1`. Só com estilo, pode ficar
 * sobre um bloco, e muda a aparência daquela célula dele.
 */
const freeCell = object({
  value: optional(scalar("string", "number", "boolean")),
  formula: optional(text()),
  /** Com o formato de data, o valor é o texto `AAAA-MM-DD`. */
  format: optional(formulaFormat),
  style: optional(style),
});

/**
 * De onde vem uma parte dos dados de um gráfico: uma célula ou uma linha de
 * células, como `B2:B10` ou `Vendas!B2:B10`. Sem o nome da aba, é a do gráfico.
 */
const chartRange = text({ max: 100 });
const chartText = text({ max: 255 });

const chartSeries = object({
  /** Nome na legenda. `nameFrom` o busca em uma célula e vale mais que `name`. */
  name: optional(chartText),
  nameFrom: optional(chartRange),
  values: chartRange,
  /** Sem ela, a cor vem da posição da série. */
  color: optional(hexColor),
  /** Cores das fatias, em gráficos de pizza e de rosca. */
  pointColors: optional(list(hexColor, { max: 1000 })),
});

const chart = object({
  id: blockId,
  type: oneOf("column", "bar", "line", "area", "pie", "doughnut", "scatter"),
  /** Empilha as séries, pelo valor ou pela participação no total. Não muda pizza, rosca e dispersão. */
  stack: optional(oneOf("normal", "percent")),
  title: optional(chartText),
  /** Célula em que fica o canto de cima, à esquerda. O gráfico acompanha essa célula. */
  at: text(),
  /** Distância até o canto da célula, em pixels. */
  offset: optional(object({ x: withDefault(integer(0, 2000), () => 0), y: withDefault(integer(0, 2000), () => 0) })),
  /** Tamanho em pixels. */
  width: withDefault(integer(120, 4000), () => 480),
  height: withDefault(integer(90, 4000), () => 288),
  /** Textos do eixo horizontal, nomes das fatias ou, na dispersão, os valores de X. */
  categories: optional(chartRange),
  /** Pizza e rosca mostram só a primeira. */
  series: withDefault(list(chartSeries, { max: 255 }), () => []),
  /** Sem ela, a legenda fica embaixo e só aparece quando há o que distinguir. */
  legend: optional(oneOf("top", "right", "bottom", "left", "none")),
  /** Escreve os valores no gráfico. Em pizza e rosca, as porcentagens. */
  labels: optional(boolean),
  /** Título do eixo das categorias e do eixo dos valores. */
  categoryTitle: optional(chartText),
  valueTitle: optional(chartText),
  /** Em barras, a primeira categoria vem em cima. Verdadeiro a põe embaixo, como o Excel faz sozinho. */
  firstAtBottom: optional(boolean),
});

const sheet = object({
  name: text(),
  /** O teto existe porque a busca por sobreposição compara os blocos dois a dois. */
  blocks: withDefault(list(variants(textBlock, tableBlock, summaryBlock), { max: 1000 }), () => []),
  /** Células livres, pelo endereço: `{ "B2": { "value": 10 } }`. */
  cells: optional(record(freeCell)),
  /** Larguras escolhidas, pela letra da coluna. Valem mais que as das tabelas. */
  columnWidths: optional(record(number(1, 255))),
  /** Alturas escolhidas, em pontos, pelo número da linha. Sem elas, a altura acompanha o conteúdo. */
  rowHeights: optional(record(number(1, 409))),
  /** Áreas mescladas, como `["A1:C1"]`. O conteúdo fica na primeira célula de cada uma. O teto existe pelo mesmo motivo dos blocos. */
  merges: optional(list(text(), { max: 10_000 })),
  /** Quantas linhas de cima e colunas da esquerda ficam paradas ao rolar. */
  frozen: optional(object({ rows: withDefault(integer(0, 1000), () => 0), cols: withDefault(integer(0, 100), () => 0) })),
  /** Linhas e colunas escondidas, em faixas: `["3", "8:12"]` e `["B:D"]`. */
  hidden: optional(object({ rows: withDefault(list(text(), { max: 100_000 }), () => []), columns: withDefault(list(text(), { max: 1000 }), () => []) })),
  /** Filtro da aba. Quais linhas ele esconde é calculado, e acompanha os dados. */
  filter: optional(
    object({
      /** Os títulos e os dados, como `A1:D20`. */
      range: text(),
      /**
       * O que mostrar em cada coluna, pela letra: `{ "B": ["Norte", ""] }`. São os
       * textos como aparecem na tela, e o vazio são as células sem conteúdo.
       */
      columns: withDefault(record(list(text(), { max: 100_000 })), () => ({})),
    }),
  ),
  /** Gráficos, do que fica atrás ao que fica na frente. */
  charts: optional(list(chart, { max: 200 })),
});

export const workbookSchema = object({
  /** Permite mudar o formato no futuro e ainda abrir documentos antigos. */
  version: literal(1),
  sheets: list(sheet, { min: 1 }),
});

/** O que se pode escrever: campos com valor padrão são opcionais. */
export type WorkbookInput = Input<typeof workbookSchema>;
/** O documento já conferido, com os valores padrão preenchidos. */
export type WorkbookSpec = Output<typeof workbookSchema>;

export type SheetSpec = WorkbookSpec["sheets"][number];
export type Block = SheetSpec["blocks"][number];
export type TextBlock = Extract<Block, { type: "text" }>;
export type TableBlock = Extract<Block, { type: "table" }>;
export type SummaryBlock = Extract<Block, { type: "summary" }>;
export type Column = TableBlock["columns"][number];
export type ColumnType = Column["type"];
export type RowValue = Output<typeof rowValue>;
export type CellStyle = Output<typeof style>;
export type FreeCell = Output<typeof freeCell>;
export type Chart = Output<typeof chart>;
export type ChartSeries = Chart["series"][number];
export type ChartType = Chart["type"];
export type NumericFormat = Output<typeof formulaFormat>;
