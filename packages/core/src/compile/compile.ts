import type { Column, NumericFormat, RowValue, SummaryBlock, TableBlock } from "@xlsx-copilot/spec";
import type { AnalyzedSheet, AnalyzedWorkbook } from "../analysis/analyze.ts";
import { isStyleOnly, type AnalyzedCell } from "../analysis/cells.ts";
import { tableRowCount } from "../analysis/layout.ts";
import type { SummaryTarget } from "../analysis/summary.ts";
import { formatAddress, type Area, type Position } from "../excel/address.ts";
import { dateToSerial, momentToSerial } from "../excel/dates.ts";
import { momentParts, totalFormat } from "../excel/format-code.ts";
import { displayLength, TEXT_FORMAT, toNumberFormat } from "../excel/number-format.ts";
import { CellIndex } from "../formula/cell-index.ts";
import { aggregate } from "../formula/aggregate.ts";
import { walk } from "../formula/ast.ts";
import { evaluate, MISSING_SHEET } from "../formula/evaluate.ts";
import { printFormula } from "../formula/print.ts";
import type { CellReader } from "../formula/range-view.ts";
import { DailyCells } from "./daily-cells.ts";
import type { CellValue } from "../formula/values.ts";
import { compileCharts } from "./charts.ts";
import { applyRules, compileRule, Validator, type RuleLook, type SheetReaders } from "./rules.ts";
import { compileFilter } from "./filter.ts";
import type { CompiledCell, CompiledSheet } from "./compiled.ts";
import { ColumnWidths } from "./widths.ts";

/** Valores calculados de cada coluna de uma tabela, na ordem das linhas. */
type TableValues = CellValue[][];

/** Uma aba em construção. */
interface SheetState {
  cells: CompiledCell[];
  widths: ColumnWidths;
  /** Valores já conhecidos, para as fórmulas. */
  values: CellIndex<CellValue>;
  reader: CellReader;
  /** Endereços das fórmulas com SUBTOTAL. */
  subtotals: Set<string>;
  /** Células que só pintam uma parte de um bloco, e já foram aplicadas nele. */
  covered: Set<AnalyzedCell>;
  /** Células mescladas com as colunas ao lado. O tamanho delas não vale para a primeira coluna. */
  wide: Set<string>;
}

/**
 * Transforma o documento em células prontas.
 *
 * Não valida nada, mas aceita um documento com problemas, porque a IDE precisa
 * mostrar a planilha enquanto ela é corrigida: fórmulas com erro aparecem como
 * `#NAME?`, e blocos sem posição são omitidos.
 */
export function compileSheets(workbook: AnalyzedWorkbook): CompiledSheet[] {
  return compileWithRules(workbook).map(({ sheet }) => sheet);
}

/** O que só a tela usa de uma aba. O arquivo leva as regras, e quem as aplica é o Excel. */
export interface SheetRules {
  /** A formatação condicional já aplicada, pelo endereço. A conta só é feita na primeira vez que alguém pede. */
  looks: () => ReadonlyMap<string, RuleLook>;
  validator: Validator;
}

export function compileWithRules(workbook: AnalyzedWorkbook): { sheet: CompiledSheet; rules: SheetRules }[] {
  const { sheets, formulas } = workbook;
  let states = calculate(workbook);
  // O filtro olha os valores prontos, e um gráfico não mostra o que está escondido.
  const visibility = sheets.map(({ hiddenRows: chosen, hiddenColumns, filter: source }, index) => {
    const filter = source && compileFilter(source, states[index]!.cells);
    return { filter, hiddenColumns, hiddenRows: filter ? new Set([...chosen, ...filter.hiddenRows]) : chosen };
  });
  // SUBTOTAL depende do que está escondido, que só se descobre com os valores prontos. Então a conta é refeita.
  if (visibility.some(({ hiddenRows }) => hiddenRows.size > 0) && formulas.some(usesSubtotal)) states = calculate(workbook, visibility);
  const chartsOf = compileCharts(sheets, states, visibility);
  return sheets.map(({ name, columnWidths, rowHeights, merges, frozen, conditionalFormats, validations }, index) => {
    const { cells, widths } = states[index]!;
    const indexOf = (other: string | undefined) => (other === undefined ? index : (workbook.findSheet(other) ?? -1));
    const readers: SheetReaders = (other) => states[indexOf(other)]?.reader ?? MISSING_SHEET;
    let looks: ReadonlyMap<string, RuleLook> | null = null;
    const rules: SheetRules = {
      looks: () => (looks ??= applyRules(conditionalFormats, readers, usedArea(cells))),
      validator: new Validator(validations, readers, (other, { row, col }) => states[indexOf(other)]?.cells.find((cell) => cell.row === row && cell.col === col)?.format),
    };
    for (const [col, width] of columnWidths) widths.override(col, width);
    const sheet = {
      name, cells, columnWidths: widths.resolve(), rowHeights, merges, frozen, ...visibility[index]!, charts: chartsOf[index]!,
      conditionalFormats: conditionalFormats.map(compileRule), validations: validations.map(compileRule),
    };
    return { sheet, rules };
  });
}

function usedArea(cells: readonly CompiledCell[]): Area {
  const used = { top: 1, left: 1, bottom: 1, right: 1 };
  for (const { row, col } of cells) {
    used.bottom = Math.max(used.bottom, row);
    used.right = Math.max(used.right, col);
  }
  return used;
}

type Visibility = Pick<CompiledSheet, "filter" | "hiddenRows">;

/** Calcula os blocos e as fórmulas de todas as abas. Sem `visibility`, tudo está à vista. */
function calculate({ sheets, formulas, findSheet }: AnalyzedWorkbook, visibility?: readonly Visibility[]): SheetState[] {
  // As fórmulas livres ficam para o fim, porque podem usar os valores de qualquer aba.
  const states = sheets.map((sheet, index) => {
    const state = compileBlocks(sheet, visibility?.[index]);
    for (const cell of sheet.cells) compileFreeCell(cell, state, () => state.reader);
    return state;
  });
  for (const cell of formulas) if (usesSubtotal(cell)) states[cell.sheet]!.subtotals.add(formatAddress(cell));
  const daily = new DailyCells(formulas);
  for (const cell of formulas) {
    const state = states[cell.sheet]!;
    compileFreeCell(cell, state, (name) => (name === undefined ? state : states[findSheet(name) ?? -1])?.reader ?? MISSING_SHEET);
    if (daily.check(cell, findSheet)) state.cells.at(-1)!.isDaily = true;
  }
  return states;
}

function usesSubtotal({ expression }: AnalyzedCell): boolean {
  let found = false;
  if (expression) walk(expression, (node) => (found ||= node.kind === "call" && node.name === "SUBTOTAL"));
  return found;
}

function compileBlocks(sheet: AnalyzedSheet, visibility: Visibility | undefined): SheetState {
  const cells: CompiledCell[] = [];
  const widths = new ColumnWidths();
  const values = new Map<TableBlock, TableValues>();
  const origins = new Map<TableBlock, Position>();

  // As tabelas vêm antes porque os resumos usam os valores calculados nelas.
  for (const [block, placement] of sheet.placements) {
    if (block.type !== "table" || placement.type !== "table") continue;
    origins.set(block, placement.origin);
    values.set(block, compileTable(block, sheet, placement.origin, cells, widths));
  }

  for (const [block, placement] of sheet.placements) {
    if (block.type === "text" && placement.type === "text") {
      // Não ajusta a largura: um título longo avança sobre as células vizinhas.
      cells.push({ ...placement.origin, role: block.style, value: block.text });
    } else if (block.type === "summary" && placement.type === "summary") {
      const target = sheet.targets.get(block);
      const origin = target && origins.get(target.table);
      if (!target || !origin) continue;
      if (placement.label && block.label !== undefined) {
        cells.push({ ...placement.label, role: "summary", value: block.label });
        widths.fit(placement.label.col, block.label.length);
      }
      const cell = compileSummary(block, target, origin, values.get(target.table)!, placement.value);
      cells.push(cell);
      widths.fit(cell.col, contentLength(cell.value, block.fn === "count" ? undefined : formatOf(target)));
    }
  }

  const known = new CellIndex<CellValue>();
  for (const cell of cells) if (cell.value !== null) known.set(cell, cell.value);
  const subtotals = new Set<string>();
  const reader: CellReader = {
    at: (row, col) => known.get(row, col) ?? null,
    within: (from, to) => known.within(from, to),
    get lastRow() {
      return known.lastRow;
    },
    isHidden: (row, chosen) => (chosen ? visibility?.hiddenRows : visibility?.filter?.hiddenRows)?.has(row) ?? false,
    isSubtotal: (row, col) => subtotals.size > 0 && subtotals.has(formatAddress({ row, col })),
  };

  const overlays = new CellIndex<AnalyzedCell>();
  for (const cell of sheet.cells) if (isStyleOnly(cell.source)) overlays.set(cell, cell);
  const covered = new Set<AnalyzedCell>();
  for (const cell of cells) {
    const overlay = overlays.get(cell.row, cell.col);
    if (!overlay) continue;
    // A espessura e a cor são das bordas da mesma origem: as da coluna não valem para as desta célula.
    const { borderLines, ...base } = cell.style ?? {};
    cell.style = { ...base, ...(borderLines && !overlay.source.style?.borders && { borderLines }), ...overlay.source.style };
    covered.add(overlay);
  }
  const wide = new Set(sheet.merges.filter(({ left, right }) => right > left).map(({ top, left }) => formatAddress({ row: top, col: left })));
  return { cells, widths, values: known, reader, subtotals, covered, wide };
}

function compileFreeCell(cell: AnalyzedCell, { cells, widths, values, covered, wide }: SheetState, cellsOf: (sheet: string | undefined) => CellReader): void {
  if (covered.has(cell)) return;
  const { source, expression, row, col } = cell;
  const value = calculateFreeCell(cell, cellsOf);
  if (value !== null) values.set(cell, value);

  const compiled: CompiledCell = { row, col, role: "free", value };
  if (expression) compiled.formula = printFormula(expression, () => "#REF!");
  if (source.format) compiled.format = source.format;
  // Um código como "00123" viraria o número 123 ao ser editado no Excel.
  const numberFormat = source.format ? toNumberFormat(source.format) : looksNumeric(source.value) ? TEXT_FORMAT : undefined;
  if (numberFormat !== undefined) compiled.numberFormat = numberFormat;
  if (source.style) compiled.style = source.style;
  cells.push(compiled);
  // Um texto avança sobre as células vizinhas, mas um número que não cabe vira "####".
  if (typeof value === "number" && !wide.has(formatAddress(cell))) widths.fit(col, contentLength(value, source.format));
}

function calculateFreeCell({ source, expression, circular, ...place }: AnalyzedCell, cellsOf: (sheet: string | undefined) => CellReader): CellValue {
  if (circular) return { error: "#REF!" };
  if (expression === null) return { error: "#NAME?" };
  if (expression) return evaluate(expression, () => null, cellsOf, place);
  const { value = null, format } = source;
  return toSerial(value, format);
}

/** Datas e horas vêm escritas por extenso no documento, e o Excel as guarda em dias. */
function toSerial<T>(value: T, format: NumericFormat | undefined): T | number {
  if (typeof value !== "string" || !format) return value;
  if (format.type === "date") return dateToSerial(value) ?? value;
  return (momentParts(format) && momentToSerial(value)) ?? value;
}

function looksNumeric(value: unknown): boolean {
  return typeof value === "string" && value.trim() !== "" && !Number.isNaN(Number(value));
}

function compileTable(
  table: TableBlock,
  sheet: AnalyzedSheet,
  origin: Position,
  cells: CompiledCell[],
  widths: ColumnWidths,
): TableValues {
  const formulas = sheet.formulas.get(table)!;
  const indexOf = new Map(table.columns.map((column, index) => [column.key, index]));
  const values: TableValues = table.columns.map(() => []);
  const formats = table.columns.map(numericFormat);
  const numberFormats = table.columns.map((column, index) => {
    const format = formats[index];
    // Sem o formato de texto, editar "00123" no Excel viraria o número 123.
    return column.type === "text" ? TEXT_FORMAT : format && toNumberFormat(format);
  });

  table.columns.forEach((column, index) => {
    const col = origin.col + index;
    const header: CompiledCell = { row: origin.row, col, role: "header", value: column.header };
    // O título acompanha os números, que o Excel alinha à direita.
    if (formats[index]) header.align = "right";
    cells.push(header);
    widths.fit(col, column.header.length);
    if (column.width !== undefined) widths.choose(col, column.width);
  });

  table.rows.forEach((source, rowIndex) => {
    const row = origin.row + 1 + rowIndex;
    const rowValues = table.columns.map((column): CellValue =>
      // Substituído logo abaixo, a não ser que a fórmula tenha erro.
      column.type === "formula" ? { error: "#NAME?" } :
      // hasOwn porque uma coluna chamada "constructor" existe em todo objeto.
      toCellValue(column, Object.hasOwn(source, column.key) ? source[column.key]! : null),
    );
    const colOf = (key: string) => origin.col + indexOf.get(key)!;
    const addressOf = (key: string) => formatAddress({ row, col: colOf(key) });

    // Na ordem de dependência, para cada fórmula encontrar as anteriores prontas.
    for (const [key, expression] of formulas) {
      rowValues[indexOf.get(key)!] = evaluate(expression, (used) => rowValues[indexOf.get(used)!]!, undefined, { row, col: colOf(key), colOf });
    }

    table.columns.forEach((column, index) => {
      const value = rowValues[index]!;
      values[index]!.push(value);
      const expression = formulas.get(column.key);
      // Células vazias também são geradas, para já terem formato quando alguém
      // as preencher no Excel.
      const cell: CompiledCell = { row, col: origin.col + index, role: "data", value };
      if (expression) cell.formula = printFormula(expression, addressOf);
      const numberFormat = numberFormats[index];
      if (numberFormat !== undefined) cell.numberFormat = numberFormat;
      const format = formats[index];
      if (format) cell.format = format;
      if (column.style) cell.style = column.style;
      cells.push(cell);
      if (value !== null) widths.fit(cell.col, contentLength(value, formats[index]));
    });
  });
  return values;
}

function compileSummary(
  summary: SummaryBlock,
  target: SummaryTarget,
  tableOrigin: Position,
  tableValues: TableValues,
  position: Position,
): CompiledCell {
  const col = tableOrigin.col + target.columnIndex;
  const first = formatAddress({ row: tableOrigin.row + 1, col });
  const last = formatAddress({ row: tableOrigin.row + tableRowCount(target.table), col });
  const values = tableValues[target.columnIndex]!;

  if (summary.fn === "count") {
    // COUNT ignoraria os textos; COUNTA conta tudo que está preenchido.
    const value = values.filter((item) => item !== null).length;
    return { ...position, role: "summary", value, formula: `COUNTA(${first}:${last})` };
  }

  const name = ({ sum: "SUM", average: "AVERAGE", min: "MIN", max: "MAX" } as const)[summary.fn];
  const cell: CompiledCell = {
    ...position,
    role: "summary",
    value: aggregate(name, values.map((value) => ({ value, isCell: true }))),
    formula: `${name}(${first}:${last})`,
  };
  const source = formatOf(target);
  const format = source && summary.fn === "sum" ? totalFormat(source) : source;
  if (format) cell.format = format;
  const numberFormat = format && toNumberFormat(format);
  if (numberFormat !== undefined) cell.numberFormat = numberFormat;
  return cell;
}

function toCellValue(column: Column, value: RowValue): CellValue {
  return toSerial(value, numericFormat(column));
}

function numericFormat(column: Column): NumericFormat | undefined {
  if (column.type === "formula") return column.format;
  return column.type === "text" || column.type === "boolean" ? undefined : column;
}

function formatOf({ table, columnIndex }: SummaryTarget): NumericFormat | undefined {
  return numericFormat(table.columns[columnIndex]!);
}

function contentLength(value: CellValue, format: NumericFormat | undefined): number {
  if (typeof value === "number") return displayLength(value, format);
  return typeof value === "string" ? value.length : 10;
}
