import type { CellReference } from "./ast.ts";
import type { CellValue } from "./values.ts";

/** Acesso aos valores de uma aba, para fórmulas que usam endereços. */
export interface CellReader {
  at(row: number, col: number): CellValue;
  /** As células preenchidas de um intervalo. As vazias não aparecem. */
  within(from: CellReference, to: CellReference): Iterable<{ row: number; col: number; value: CellValue }>;
  /** Última linha com algum valor. */
  lastRow: number;
  /** Se a linha não aparece. O filtro sempre conta; `chosen` inclui as escondidas à mão. */
  isHidden?(row: number, chosen: boolean): boolean;
  /** Se a célula é um SUBTOTAL, que os outros ignoram para nada ser somado duas vezes. */
  isSubtotal?(row: number, col: number): boolean;
}

/** Intervalo recebido por uma função. As posições começam em 0, no canto dele. */
export interface RangeView {
  rows: number;
  cols: number;
  /** Linhas até a última com conteúdo na aba. Evita percorrer A1:A1048576 inteiro. */
  usedRows: number;
  at(row: number, col: number): CellValue;
  /** As células preenchidas, sem ordem garantida entre colunas. */
  filled(): Iterable<{ row: number; col: number; value: CellValue }>;
  /** A mesma origem com outro tamanho, como o SUMIF faz com o terceiro argumento. */
  resize(rows: number, cols: number): RangeView;
  /** Identifica o intervalo, para reaproveitar o índice de busca. */
  source: { reader: CellReader; key: string } | null;
  /** Uma conta com intervalos. Depois de `usedRows`, as linhas dela não são vazias, mas são todas iguais. */
  isComputed?: true;
}

export function viewCells(reader: CellReader, from: CellReference, to: CellReference): RangeView {
  const rows = to.row - from.row + 1;
  const cols = to.col - from.col + 1;
  return {
    rows,
    cols,
    usedRows: Math.max(Math.min(rows, reader.lastRow - from.row + 1), 0),
    at: (row, col) => reader.at(from.row + row, from.col + col),
    *filled() {
      for (const { row, col, value } of reader.within(from, to)) yield { row: row - from.row, col: col - from.col, value };
    },
    resize: (height, width) => viewCells(reader, from, { ...from, row: from.row + height - 1, col: from.col + width - 1 }),
    source: { reader, key: `${from.row},${from.col},${to.row},${to.col}` },
  };
}

/** Uma conta feita célula a célula sobre intervalos. O valor de cada posição só é calculado quando alguém o lê. */
export function viewComputed(rows: number, cols: number, usedRows: number, at: RangeView["at"]): RangeView {
  const view: RangeView = {
    rows,
    cols,
    usedRows: Math.min(usedRows, rows),
    at: (row, col) => (row < rows && col < cols ? at(row, col) : null),
    *filled() {
      for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) yield { row, col, value: at(row, col) };
    },
    resize: (height, width) => viewComputed(height, width, usedRows, view.at),
    source: null,
    isComputed: true,
  };
  return view;
}

/** Índices já criados em cada aba, ou `"seen"` para um intervalo usado uma só vez. */
const indexes = new WeakMap<CellReader, Map<string, unknown>>();

/**
 * Um índice sobre um intervalo, criado só na segunda vez que ele é usado: na
 * primeira devolve `null`, porque percorrer direto custa menos.
 *
 * Vale guardar porque uma fórmula só é calculada depois de tudo que ela lê, e
 * cada cálculo do documento cria leitores novos.
 */
export function cachedIndex<T extends object>({ source }: RangeView, kind: string, build: () => T): T | null {
  if (!source) return null;
  let known = indexes.get(source.reader);
  if (!known) indexes.set(source.reader, (known = new Map()));
  const key = `${kind} ${source.key}`;
  const index = known.get(key);
  if (index === undefined) {
    known.set(key, "seen");
    return null;
  }
  if (index !== "seen") return index as T;
  const built = build();
  known.set(key, built);
  return built;
}

/** Um valor sozinho, como o de uma coluna de tabela, no papel de intervalo de uma célula. */
export function viewValue(value: CellValue): RangeView {
  const view: RangeView = {
    rows: 1,
    cols: 1,
    usedRows: 1,
    at: (row, col) => (row === 0 && col === 0 ? value : null),
    filled: () => (value === null ? [] : [{ row: 0, col: 0, value }]),
    resize: (rows, cols) => ({ ...view, rows, cols }),
    source: null,
  };
  return view;
}
