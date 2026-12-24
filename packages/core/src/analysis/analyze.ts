import type { Block, ConditionalFormat, SummaryBlock, TableBlock, Validation, WorkbookSpec } from "@xlsx-copilot/spec";
import { formatAddress, parseAddress, type Area } from "../excel/address.ts";
import { EXCEL } from "../excel/limits.ts";
import { checkCellText } from "../excel/text.ts";
import { printFormula } from "../formula/print.ts";
import type { ProblemList } from "../problem-list.ts";
import { layoutSheet, tableRowCount, type Placement } from "./layout.ts";
import { analyzeCells, createSheetFinder, sortFormulas, type AnalyzedCell, type SheetFinder } from "./cells.ts";
import { analyzeCharts, type AnalyzedChart } from "./charts.ts";
import { analyzeMerges } from "./merges.ts";
import { analyzeConditionalFormats, analyzeValidations, type AnalyzedRule } from "./rules.ts";
import { checkSheetNames } from "./sheet-names.ts";
import { resolveSummary, type SummaryTarget } from "./summary.ts";
import { analyzeFilter, analyzeHidden, type AnalyzedFilter } from "./visibility.ts";
import { analyzeTable, type TableFormulas } from "./table.ts";

/** Uma aba entendida: fórmulas interpretadas, resumos ligados e blocos posicionados. */
export interface AnalyzedSheet {
  name: string;
  formulas: Map<TableBlock, TableFormulas>;
  targets: Map<SummaryBlock, SummaryTarget>;
  placements: Map<Block, Placement>;
  /** Células livres que não dependem de outras. */
  cells: AnalyzedCell[];
  /** Larguras escolhidas, por número de coluna. */
  columnWidths: Map<number, number>;
  /** Alturas escolhidas, em pontos, por número de linha. */
  rowHeights: Map<number, number>;
  merges: Area[];
  frozen: { rows: number; cols: number };
  hiddenRows: Set<number>;
  hiddenColumns: Set<number>;
  filter: AnalyzedFilter | null;
  charts: AnalyzedChart[];
  conditionalFormats: AnalyzedRule<ConditionalFormat>[];
  validations: AnalyzedRule<Validation>[];
}

export interface AnalyzedWorkbook {
  sheets: AnalyzedSheet[];
  /** Fórmulas livres de todas as abas, na ordem de cálculo. */
  formulas: AnalyzedCell[];
  findSheet: SheetFinder;
}

/**
 * Confere o significado do documento e prepara o que a compilação precisa.
 * O resultado só está completo se nenhum problema tiver sido adicionado.
 */
export function analyzeWorkbook(spec: WorkbookSpec, problems: ProblemList): AnalyzedWorkbook {
  checkSheetNames(spec, problems);
  const findSheet = createSheetFinder(spec);
  const formulaCells: AnalyzedCell[] = [];
  const chartPoints = { total: 0 };

  const sheets = spec.sheets.map((sheet, sheetIndex) => {
    const sheetPath = ["sheets", sheetIndex];
    const byId = new Map<string, Block>();
    const formulas = new Map<TableBlock, TableFormulas>();
    const targets = new Map<SummaryBlock, SummaryTarget>();

    // Primeiro os ids, porque um resumo pode vir antes da tabela que ele cita.
    sheet.blocks.forEach((block, index) => {
      if (byId.has(block.id)) {
        const path = [...sheetPath, "blocks", index, "id"];
        problems.add("BLOCK_ID_DUPLICATED", path, `Já existe um bloco com o id "${block.id}" nesta aba.`);
      }
      byId.set(block.id, block);
    });

    sheet.blocks.forEach((block, index) => {
      const path = [...sheetPath, "blocks", index];
      if (block.type === "table") {
        formulas.set(block, analyzeTable(block, path, problems));
      } else if (block.type === "summary") {
        const target = resolveSummary(block, byId, path, problems);
        if (target) targets.set(block, target);
      } else {
        const error = checkCellText(block.text);
        if (error) problems.add("TEXT_INVALID", [...path, "text"], error);
      }
    });

    const placements = layoutSheet(sheet, targets, sheetPath, problems);

    // Só dá para medir a fórmula final com a tabela posicionada: {a} vira A1
    // ou XFD1048576. A última linha tem os endereços mais longos.
    sheet.blocks.forEach((block, index) => {
      const placement = placements.get(block);
      if (block.type !== "table" || placement?.type !== "table") return;
      const row = placement.origin.row + tableRowCount(block);
      block.columns.forEach((column, columnIndex) => {
        const expression = formulas.get(block)?.get(column.key);
        if (!expression) return;
        const col = (key: string) => placement.origin.col + block.columns.findIndex((other) => other.key === key);
        const { length } = printFormula(expression, (key) => formatAddress({ row, col: col(key) }));
        if (length <= EXCEL.maxFormula) return;
        const message = `Com os endereços das células, a fórmula passa de ${EXCEL.maxFormula} caracteres.`;
        problems.add("FORMULA_TOO_LONG", [...sheetPath, "blocks", index, "columns", columnIndex, "formula"], message);
      });
    });

    const columnWidths = new Map<number, number>();
    for (const [letter, width] of Object.entries(sheet.columnWidths ?? {})) {
      const position = parseAddress(`${letter}1`);
      if (position && letter === letter.toUpperCase()) columnWidths.set(position.col, width);
      else problems.add("COLUMN_INVALID", [...sheetPath, "columnWidths", letter], `"${letter}" não é uma coluna válida, como A ou AB.`);
    }

    const rowHeights = new Map<number, number>();
    for (const [row, height] of Object.entries(sheet.rowHeights ?? {})) {
      if (parseAddress(`A${row}`)) rowHeights.set(Number(row), height);
      else problems.add("ROW_INVALID", [...sheetPath, "rowHeights", row], `"${row}" não é uma linha válida, como 1 ou 20.`);
    }
    const merges = analyzeMerges(sheet, placements, sheetPath, problems);

    const { cells, formulas: found } = analyzeCells(sheet, sheetIndex, placements, sheetPath, findSheet, problems);
    for (const cell of found) formulaCells.push(cell);
    const charts = analyzeCharts(sheet.charts ?? [], sheetIndex, sheetPath, findSheet, chartPoints, problems);
    const frozen = sheet.frozen ?? { rows: 0, cols: 0 };
    const hiddenRows = analyzeHidden(sheet, "row", sheetPath, problems);
    const hiddenColumns = analyzeHidden(sheet, "col", sheetPath, problems);
    const filter = analyzeFilter(sheet, sheetPath, problems);
    const conditionalFormats = analyzeConditionalFormats(sheet, sheetPath, findSheet, problems);
    const validations = analyzeValidations(sheet, sheetPath, findSheet, problems);
    return { name: sheet.name, conditionalFormats, validations, hiddenRows, hiddenColumns, filter, formulas, targets, placements, cells, columnWidths, rowHeights, merges, frozen, charts };
  });
  return { sheets, formulas: sortFormulas(formulaCells, spec, findSheet, problems), findSheet };
}
