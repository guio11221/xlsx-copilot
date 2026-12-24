import { parseSpec, type Problem, type SheetSpec, type SummaryBlock, type WorkbookSpec } from "@xlsx-copilot/spec";
import { analyzeWorkbook } from "./analysis/analyze.ts";
import { layoutSheet } from "./analysis/layout.ts";
import { resolveSummary, type SummaryTarget } from "./analysis/summary.ts";
import { parseRange, type Area } from "./excel/address.ts";
import { compileSheets, compileWithRules, type SheetRules } from "./compile/compile.ts";
import type { CompiledSheet, CompiledWorkbook } from "./compile/compiled.ts";
import { MAX_PROBLEMS, ProblemList } from "./problem-list.ts";

export type { CellRole, ChartData, CompiledCell, CompiledChart, CompiledChartSeries, CompiledFilter, CompiledRule, CompiledSheet, CompiledWorkbook } from "./compile/compiled.ts";
export { isError, type CellError, type CellValue, type ErrorCode } from "./formula/values.ts";
export { MAX_PROBLEMS, type ProblemCode } from "./problem-list.ts";
export { columnLetter, formatAddress, formatLines, formatRange, groupLines, parseAddress, parseLines, parseRange, type Area, type Lines, type Position } from "./excel/address.ts";
export { INDEXED_COLORS } from "./excel/colors.ts";
export { checkFormatCode, isPercent, momentParts, totalFormat, type MomentParts } from "./excel/format-code.ts";
export { changeDecimals, formatFromPortuguese, formatToPortuguese, readPortugueseFormat } from "./excel/format-edit.ts";
export { formatGeneral, formatValue, type FormattedValue } from "./excel/format-value.ts";
export { displayCell, displayValue } from "./excel/display.ts";
export { showValue, toNumberFormat } from "./excel/number-format.ts";
export { EXCEL } from "./excel/limits.ts";
export { compileDraft } from "./compile/draft.ts";
export { EMBEDDED_PATH, embedDocument, readEmbeddedDocument, type PartRecord } from "./excel/embedded.ts";
export { adjustFormula, mapReferences, qualifyFormula, renameSheetInFormula, type ReferenceChange } from "./formula/adjust.ts";
export { walk, type CellReference, type Expression } from "./formula/ast.ts";
export { FUNCTIONS, type FunctionName } from "./formula/functions.ts";
export { fromFileFormula, fromPortuguese, toFileFormula, toPortuguese } from "./formula/locale.ts";
export { parseFormula } from "./formula/parse.ts";
export { printFormula, printReference } from "./formula/print.ts";
export { referencedRanges, type ReferencedRange } from "./formula/references.ts";
export { isSameSheet, printSheetPrefix } from "./formula/sheet-ref.ts";
export { FormulaSyntaxError } from "./formula/tokenize.ts";
export { MAX_CHART_POINTS, MAX_SERIES_POINTS, parseChartRange } from "./analysis/charts.ts";
export { chartColor, inkOn } from "./compile/chart-colors.ts";
export { filterKey, MAX_HIDDEN_ROWS } from "./analysis/visibility.ts";
export { formatRuleRange, MAX_LIST_TEXT, parseRuleRange } from "./analysis/rules.ts";
export type { SheetRules } from "./compile/compile.ts";
export type { ListOption, RuleLook } from "./compile/rules.ts";
export { MAX_MERGED_CELLS } from "./analysis/merges.ts";
export { checkSheetName } from "./analysis/sheet-names.ts";
export { checkValue } from "./analysis/values.ts";
export { dateToSerial, momentToSerial, serialToDate, serialToMoment } from "./excel/dates.ts";
export { parseDate, parseMoment, parseNumber } from "./excel/typed-text.ts";
export { renameInFormula } from "./formula/rename.ts";
export { isColumnKey, parseSpec, workbookJsonSchema } from "@xlsx-copilot/spec";
export type {
  Block,
  CellStyle,
  Chart,
  ChartSeries,
  ChartType,
  Column,
  ColumnType,
  Comparison,
  ConditionalFormat,
  FreeCell,
  NumericFormat,
  Problem,
  RowValue,
  RuleStyle,
  SheetSpec,
  SummaryBlock,
  TableBlock,
  TextBlock,
  Validation,
  WorkbookInput,
  WorkbookSpec,
} from "@xlsx-copilot/spec";

export interface CompileFailure {
  ok: false;
  problems: Problem[];
  /** Verdadeiro se há mais problemas do que os listados. */
  truncated: boolean;
}

export type CompileResult = { ok: true; workbook: CompiledWorkbook } | CompileFailure;

export interface CompileOptions {
  /** Máximo de células no documento. Sem ele, vale só o limite do Excel. */
  maxCells?: number;
}

/**
 * Valida um WorkbookSpec e o transforma em células prontas para gravar.
 *
 * É a única entrada do motor: a IDE e a API chamam esta função e por isso
 * aceitam e recusam exatamente os mesmos documentos. Não lança exceção por
 * causa do documento; os problemas voltam no resultado.
 *
 * @example
 * const result = compileWorkbook(JSON.parse(text));
 * if (!result.ok) console.error(result.problems);
 */
export function compileWorkbook(input: unknown, { maxCells = Infinity }: CompileOptions = {}): CompileResult {
  const parsed = parseSpec(input);
  // Sem a forma correta não dá para analisar o significado.
  if (!parsed.ok) {
    return {
      ok: false,
      problems: parsed.problems.slice(0, MAX_PROBLEMS),
      truncated: parsed.problems.length > MAX_PROBLEMS,
    };
  }

  const problems = new ProblemList();
  // Antes da análise, que já custa proporcional ao tamanho. Conta linhas vezes
  // colunas, e não valores: milhares de linhas `{}` ocupam pouco no JSON, mas
  // viram células do mesmo jeito.
  const cells = countCells(parsed.spec);
  if (cells > maxCells) {
    problems.add("DOCUMENT_TOO_LARGE", ["sheets"], `O documento tem ${cells} células; o limite é ${maxCells}.`);
    return { ok: false, problems: problems.items, truncated: false };
  }

  const analyzed = analyzeWorkbook(parsed.spec, problems);
  if (problems.items.length > 0) return { ok: false, problems: problems.items, truncated: problems.truncated };
  return { ok: true, workbook: { sheets: compileSheets(analyzed) } };
}

function countCells(spec: WorkbookSpec): number {
  let cells = 0;
  for (const { blocks, cells: free, merges = [] } of spec.sheets) {
    cells += Object.keys(free ?? {}).length;
    // No arquivo, cada célula escondida por uma mesclagem também é gravada.
    for (const merge of merges) {
      const area = parseRange(merge);
      if (area) cells += areaSize(area);
    }
    for (const block of blocks) cells += block.type === "table" ? block.columns.length * (block.rows.length + 1) : 1;
  }
  return cells;
}

const areaSize = ({ top, left, bottom, right }: Area) => (bottom - top + 1) * (right - left + 1);

export interface PreviewBlock {
  /** Posição do bloco em `sheet.blocks`. */
  index: number;
  areas: Area[];
}

/** Calcula só a posição dos blocos de uma aba, sem conferir nem calcular o conteúdo. */
export function placeBlocks(sheet: SheetSpec): PreviewBlock[] {
  const ignored = new ProblemList();
  const byId = new Map(sheet.blocks.map((block) => [block.id, block]));
  const targets = new Map<SummaryBlock, SummaryTarget>();
  for (const block of sheet.blocks) {
    const target = block.type === "summary" && resolveSummary(block, byId, [], ignored);
    if (target) targets.set(block as SummaryBlock, target);
  }
  const placements = layoutSheet(sheet, targets, [], ignored);
  return sheet.blocks.flatMap((block, index) => {
    const placement = placements.get(block);
    return placement ? [{ index, areas: placement.areas }] : [];
  });
}

export interface PreviewSheet extends CompiledSheet {
  /** Onde ficou cada bloco. Os que não puderam ser posicionados não aparecem. */
  blocks: PreviewBlock[];
  rules: SheetRules;
}

export interface Preview {
  sheets: PreviewSheet[];
  problems: Problem[];
  truncated: boolean;
}

/**
 * Calcula o que dá para mostrar de um documento em edição, mesmo com problemas.
 * O resultado é para a tela; para gerar o arquivo use `compileWorkbook`.
 */
export function previewWorkbook(spec: WorkbookSpec): Preview {
  const problems = new ProblemList();
  const analyzed = analyzeWorkbook(spec, problems);
  const sheets = compileWithRules(analyzed).map(({ sheet, rules }, sheetIndex) => ({
    ...sheet,
    rules,
    blocks: spec.sheets[sheetIndex]!.blocks.flatMap((block, index) => {
      const placement = analyzed.sheets[sheetIndex]!.placements.get(block);
      return placement ? [{ index, areas: placement.areas }] : [];
    }),
  }));
  return { sheets, problems: problems.items, truncated: problems.truncated };
}
