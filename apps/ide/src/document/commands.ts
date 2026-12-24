import {
  adjustFormula,
  checkSheetName,
  isSameSheet,
  qualifyFormula,
  renameSheetInFormula,
  type Area,
  type Block,
  type ConditionalFormat,
  type NumericFormat,
  type Position,
  type ReferenceChange,
  type SheetSpec,
  type SummaryBlock,
  type TableBlock,
  type TextBlock,
  type Validation,
  type WorkbookSpec,
} from "@xlsx-copilot/core";
import { deleteBlock, tableIdOf, withPosition, type BlockPosition } from "./blocks.ts";
import { editCharts, mapChartRanges, type ChartCommand } from "./charts.ts";
import type { ClipCell, Look } from "./clip.ts";
import { EditError } from "./edit-error.ts";
import { followsMove, mapRuleFormulas } from "./rules.ts";
import { SheetEditor, type Axis } from "./sheet-editor.ts";
import type { BorderKind, BorderLine, StyleChange } from "./style.ts";
import { editTable, type TableCommand } from "./table.ts";

/** Um bloco dentro do documento. */
export interface BlockRef {
  sheet: number;
  block: number;
}

/**
 * Todas as edições possíveis. Nenhum componente altera o documento por fora
 * daqui: é isso que torna o desfazer confiável e permite testar sem tela.
 */
export type Command = SheetCommand | GridCommand | ChartCommand | BlockCommand | TableCommand;

type SheetCommand =
  | { type: "renameSheet"; sheet: number; name: string }
  /** Cria uma aba vazia no fim. */
  | { type: "addSheet" }
  | { type: "removeSheet"; sheet: number }
  | { type: "moveSheet"; sheet: number; to: number }
  | { type: "duplicateSheet"; sheet: number };

/**
 * Edições na grade, que valem para células livres e tabelas. Uma impossível
 * lança `EditError`. `skipped` são as linhas que o filtro esconde, e que uma
 * edição de várias células não pode alterar sem a pessoa ver.
 */
type GridCommand = GridEdit & { skipped?: ReadonlySet<number> };

type GridEdit =
  /** Grava textos a partir de uma célula, como se fossem digitados. */
  | { type: "writeTexts"; sheet: number; at: Position; texts: string[][] }
  /**
   * Grava células copiadas. Com `movedFrom`, elas saem de lá, e as fórmulas
   * acompanham. `merges` são as áreas mescladas do trecho, a partir do canto dele.
   */
  | { type: "writeClip"; sheet: number; at: Position; cells: ClipCell[][]; merges?: Area[]; movedFrom?: { sheet: number; area: Area } }
  /** Troca o conteúdo de células soltas, em um passo só. */
  | { type: "replaceTexts"; sheet: number; entries: { at: Position; text: string }[] }
  /** Aplica a aparência copiada pelo pincel, repetindo-a até encher a área. */
  | { type: "paintLooks"; sheet: number; area: Area; looks: Look[][] }
  | { type: "clearContents"; sheet: number; area: Area }
  | { type: "clearStyles"; sheet: number; area: Area }
  | { type: "styleCells"; sheet: number; area: Area; change: StyleChange }
  | { type: "setBorders"; sheet: number; area: Area; kind: BorderKind; line?: BorderLine }
  | { type: "formatCells"; sheet: number; area: Area; format: NumericFormat | null }
  | { type: "insertLines" | "deleteLines"; sheet: number; axis: Axis; at: number; count: number }
  /** Largura em caracteres. `null` volta à automática. */
  | { type: "setColumnWidths"; sheet: number; cols: number[]; width: number | null }
  /** Altura em pontos. `null` volta à automática. */
  | { type: "setRowHeights"; sheet: number; rows: number[]; height: number | null }
  /** `across` mescla cada linha separadamente. */
  | { type: "mergeCells"; sheet: number; area: Area; mode: "all" | "center" | "across" }
  | { type: "unmergeCells"; sheet: number; area: Area }
  | { type: "setFrozen"; sheet: number; rows: number; cols: number }
  | { type: "setHidden"; sheet: number; axis: Axis; from: number; to: number; hidden: boolean }
  /** Cria o filtro, com os títulos na primeira linha da área, ou o tira. */
  | { type: "setFilter"; sheet: number; area: Area | null }
  /** Os textos que uma coluna do filtro mostra. `null` mostra todos. */
  | { type: "filterColumn"; sheet: number; col: number; texts: string[] | null }
  /** Volta a mostrar tudo, sem tirar o filtro. */
  | { type: "clearFilter"; sheet: number }
  /** Troca a lista de regras de formatação condicional da aba. */
  | { type: "setConditionalFormats"; sheet: number; rules: ConditionalFormat[] }
  /** Põe uma validação em uma área, no lugar da que houver, ou só a tira. */
  | { type: "setValidation"; sheet: number; area: Area; rule: Validation | null }
  | { type: "createTable"; sheet: number; area: Area }
  | ({ type: "convertToRange"; cells: (Position & ClipCell & { header: boolean })[] } & BlockRef)
  | ({ type: "toggleTotals" } & BlockRef)
  | ({ type: "insertTableRows" | "deleteTableRows"; row: number; count: number } & BlockRef)
  | ({ type: "insertTableColumn" | "deleteTableColumn"; column: number } & BlockRef)
  | ({ type: "moveTableColumn"; column: number; to: number } & BlockRef)
  | ({ type: "reorderTableRows"; order: number[] } & BlockRef);

type BlockCommand =
  | ({ type: "removeBlock" } & BlockRef)
  | ({ type: "setPosition"; position: BlockPosition } & BlockRef)
  | ({ type: "setText"; text: string } & BlockRef)
  | ({ type: "setTextStyle"; style: TextBlock["style"] } & BlockRef)
  | ({ type: "setSummary"; change: SummaryChange } & BlockRef);

export interface SummaryChange {
  table?: string;
  column?: string;
  fn?: SummaryBlock["fn"];
  /** Texto vazio remove o rótulo. */
  label?: string;
}

/** Aplica um comando e devolve um novo documento. O original nunca é alterado. */
export function applyCommand(spec: WorkbookSpec, command: Command): WorkbookSpec {
  const { sheets } = spec;
  switch (command.type) {
    case "addSheet":
      return { ...spec, sheets: [...sheets, { name: nextSheetName(sheets.map(({ name }) => name)), blocks: [] }] };
    case "removeSheet":
      // O formato exige ao menos uma aba.
      if (sheets.length === 1) return spec;
      return renameReferences({ ...spec, sheets: sheets.toSpliced(command.sheet, 1) }, sheets[command.sheet]!.name, null);
    case "moveSheet":
      return { ...spec, sheets: sheets.toSpliced(command.sheet, 1).toSpliced(command.to, 0, sheets[command.sheet]!) };
    case "renameSheet": {
      const { name } = command;
      const sheet = sheets[command.sheet]!;
      const error = checkSheetName(name);
      if (error) throw new EditError(error);
      // Com dois nomes iguais, não daria mais para saber de qual aba uma fórmula fala.
      if (sheets.some((other) => other !== sheet && isSameSheet(other.name, name))) throw new EditError(`Já existe uma aba chamada "${name}".`);
      return renameReferences({ ...spec, sheets: sheets.with(command.sheet, { ...sheet, name }) }, sheet.name, name);
    }
    case "duplicateSheet": {
      const copy = sheets[command.sheet]!;
      const name = uniqueName(copy.name, sheets.map(({ name }) => name));
      return { ...spec, sheets: sheets.toSpliced(command.sheet + 1, 0, { ...copy, name }) };
    }
    case "writeClip": {
      const { movedFrom, at, cells, merges } = command;
      if (!movedFrom) return editSheet(spec, command.sheet, (editor) => editor.writeClip(at, cells, merges), command.skipped);
      if (movedFrom.sheet !== command.sheet) {
        const from = sheets[movedFrom.sheet]!.name;
        // As fórmulas recortadas continuam lendo as células da aba de onde saíram.
        const qualified = cells.map((row) =>
          row.map((clip) => (clip.cell.formula === undefined ? clip : { ...clip, cell: { ...clip.cell, formula: qualifyFormula(clip.cell.formula, from) } })),
        );
        const cleared = editSheet(spec, movedFrom.sheet, (editor) => clearAll(editor, movedFrom.area));
        const pasted = editSheet(cleared, command.sheet, (editor) => editor.writeClip(at, qualified, merges));
        const { area } = movedFrom;
        const toSheet = sheets[command.sheet]!.name;
        return adjustReferences(pasted, [{ kind: "move", area, rows: at.row - area.top, cols: at.col - area.left, toSheet }], from);
      }
      return editSheet(spec, command.sheet, (editor) => {
        clearAll(editor, movedFrom.area);
        editor.writeClip(at, cells, merges);
        editor.followMove(movedFrom.area, at.row - movedFrom.area.top, at.col - movedFrom.area.left);
      });
    }
    case "writeTexts":
    case "replaceTexts":
    case "paintLooks":
    case "clearContents":
    case "clearStyles":
    case "styleCells":
    case "setBorders":
    case "formatCells":
    case "insertLines":
    case "deleteLines":
    case "setColumnWidths":
    case "setRowHeights":
    case "mergeCells":
    case "unmergeCells":
    case "setFrozen":
    case "setHidden":
    case "setFilter":
    case "filterColumn":
    case "clearFilter":
    case "setConditionalFormats":
    case "setValidation":
    case "createTable":
    case "convertToRange":
    case "toggleTotals":
    case "insertTableRows":
    case "deleteTableRows":
    case "insertTableColumn":
    case "deleteTableColumn":
    case "moveTableColumn":
    case "reorderTableRows":
      return editSheet(spec, command.sheet, (editor) => editGrid(editor, command), command.skipped);
    case "addChart":
    case "setChart":
    case "removeChart": {
      const sheet = sheets[command.sheet]!;
      const { charts: before = [], ...rest } = sheet;
      const charts = editCharts(before, command);
      return charts === before ? spec : { ...spec, sheets: sheets.with(command.sheet, { ...rest, ...(charts.length > 0 && { charts }) }) };
    }
    default: {
      const sheet = sheets[command.sheet]!;
      const blocks = editBlocks(sheet.blocks, command);
      return blocks === sheet.blocks ? spec : { ...spec, sheets: sheets.with(command.sheet, { ...sheet, blocks }) };
    }
  }
}

function editSheet(spec: WorkbookSpec, index: number, edit: (editor: SheetEditor) => void, skipped?: ReadonlySet<number>): WorkbookSpec {
  const sheet = spec.sheets[index]!;
  const editor = new SheetEditor(sheet, skipped);
  edit(editor);
  const edited = editor.finish();
  const next = edited === sheet ? spec : { ...spec, sheets: spec.sheets.with(index, edited) };
  // Na própria aba, o editor já ajustou as fórmulas.
  return editor.changes.length === 0 ? next : adjustReferences(next, editor.changes, sheet.name, index);
}

/** Atualiza os endereços que apontam para uma aba que mudou. `except` é uma aba já atualizada. */
function adjustReferences(spec: WorkbookSpec, changes: readonly ReferenceChange[], changedSheet: string, except?: number): WorkbookSpec {
  return editFormulas(spec, (formula, { name }, index, isRule) => {
    // Só quem está na própria aba a cita sem o nome.
    if (index === except || (!formula.includes("!") && !isSameSheet(name, changedSheet))) return formula;
    return changes.reduce((current, change) => (isRule && change.kind === "move" && !followsMove(current) ? current : adjustFormula(current, change, { changedSheet, formulaSheet: name })), formula);
  });
}

function renameReferences(spec: WorkbookSpec, from: string, to: string | null): WorkbookSpec {
  return editFormulas(spec, (formula) => (formula.includes("!") ? renameSheetInFormula(formula, from, to) : formula));
}

/** Troca as fórmulas livres, as das regras e os intervalos dos gráficos do documento inteiro, reaproveitando as abas que não mudarem. */
function editFormulas(spec: WorkbookSpec, edit: (formula: string, sheet: SheetSpec, index: number, isRule: boolean) => string): WorkbookSpec {
  let changed = false;
  const sheets = spec.sheets.map((sheet, index) => {
    const edited: NonNullable<SheetSpec["cells"]> = {};
    for (const [address, cell] of Object.entries(sheet.cells ?? {})) {
      if (cell.formula === undefined) continue;
      const formula = edit(cell.formula, sheet, index, false);
      if (formula !== cell.formula) edited[address] = { ...cell, formula };
    }
    const charts = sheet.charts?.map((chart) => mapChartRanges(chart, (range) => edit(range, sheet, index, false)));
    const conditionalFormats = sheet.conditionalFormats?.map((rule) => mapRuleFormulas(rule, (formula) => edit(formula, sheet, index, true)));
    const validations = sheet.validations?.map((rule) => mapRuleFormulas(rule, (formula) => edit(formula, sheet, index, true)));
    const hasCells = Object.keys(edited).length > 0;
    const hasCharts = charts?.some((chart, position) => chart !== sheet.charts![position]) ?? false;
    const hasFormats = conditionalFormats?.some((rule, position) => rule !== sheet.conditionalFormats![position]) ?? false;
    const hasValidations = validations?.some((rule, position) => rule !== sheet.validations![position]) ?? false;
    if (!hasCells && !hasCharts && !hasFormats && !hasValidations) return sheet;
    changed = true;
    return { ...sheet, ...(hasCells && { cells: { ...sheet.cells, ...edited } }), ...(hasCharts && { charts: charts! }), ...(hasFormats && { conditionalFormats: conditionalFormats! }), ...(hasValidations && { validations: validations! }) };
  });
  return changed ? { ...spec, sheets } : spec;
}

function clearAll(editor: SheetEditor, area: Area): void {
  editor.clearContents(area);
  editor.clearStyles(area);
}

function editGrid(editor: SheetEditor, command: Exclude<GridEdit, { type: "writeClip" }>): void {
  switch (command.type) {
    case "writeTexts":
      return editor.writeTexts(command.at, command.texts);
    case "replaceTexts":
      return editor.replaceTexts(command.entries);
    case "paintLooks":
      return editor.paintLooks(command.area, command.looks);
    case "clearContents":
      return editor.clearContents(command.area);
    case "clearStyles":
      return editor.clearStyles(command.area);
    case "styleCells":
      return editor.style(command.area, command.change);
    case "setBorders":
      return editor.setBorders(command.area, command.kind, command.line);
    case "formatCells":
      return editor.setFormat(command.area, command.format);
    case "insertLines":
      return editor.insertLines(command.axis, command.at, command.count);
    case "deleteLines":
      return editor.deleteLines(command.axis, command.at, command.count);
    case "setColumnWidths":
      return editor.setColumnWidths(command.cols, command.width);
    case "setRowHeights":
      return editor.setRowHeights(command.rows, command.height);
    case "mergeCells":
      return editor.mergeCells(command.area, command.mode);
    case "unmergeCells":
      return editor.unmergeCells(command.area);
    case "setFrozen":
      return editor.setFrozen(command.rows, command.cols);
    case "setHidden":
      return editor.setHidden(command.axis, command, command.hidden);
    case "setFilter":
      return editor.setFilter(command.area);
    case "filterColumn":
      return editor.filterColumn(command.col, command.texts);
    case "clearFilter":
      return editor.clearFilter();
    case "setConditionalFormats":
      return editor.setConditionalFormats(command.rules);
    case "setValidation":
      return editor.setValidation(command.area, command.rule);
    case "createTable":
      return editor.createTable(command.area);
    case "convertToRange":
      return editor.convertToRange(command.block, command.cells);
    case "toggleTotals":
      return editor.toggleTotals(command.block);
    case "insertTableRows":
      return editor.insertTableRows(command.block, command.row, command.count);
    case "deleteTableRows":
      return editor.deleteTableRows(command.block, command.row, command.count);
    case "insertTableColumn":
      return editor.insertTableColumn(command.block, command.column);
    case "deleteTableColumn":
      return editor.deleteTableColumn(command.block, command.column);
    case "moveTableColumn":
      return editor.moveTableColumn(command.block, command.column, command.to);
    case "reorderTableRows":
      return editor.reorderTableRows(command.block, command.order);
  }
}

/** @example uniqueName("Vendas", ["Vendas"]) // "Vendas (2)" */
function uniqueName(name: string, names: readonly string[]): string {
  const taken = new Set(names.map((other) => other.toLowerCase()));
  for (let number = 2; ; number++) {
    const suffix = ` (${number})`;
    // O Excel aceita até 31 caracteres.
    const candidate = name.slice(0, 31 - suffix.length) + suffix;
    if (!taken.has(candidate.toLowerCase())) return candidate;
  }
}

function nextSheetName(names: string[]): string {
  // O Excel não diferencia maiúsculas nos nomes de abas.
  const taken = new Set(names.map((name) => name.toLowerCase()));
  let number = names.length + 1;
  while (taken.has(`planilha${number}`)) number++;
  return `Planilha${number}`;
}

function editBlocks(blocks: Block[], command: BlockCommand | TableCommand): Block[] {
  const block = blocks[command.block];
  if (!block) throw new Error("O bloco não existe.");
  switch (command.type) {
    case "removeBlock":
      return deleteBlock(blocks, command.block);
    case "setPosition":
      return blocks.with(command.block, withPosition(block, command.position));
    case "setText":
      if (block.type !== "text") throw new Error("O comando espera um texto.");
      return blocks.with(command.block, { ...block, text: command.text });
    case "setTextStyle":
      if (block.type !== "text") throw new Error("O comando espera um texto.");
      return blocks.with(command.block, { ...block, style: command.style });
    case "setSummary": {
      if (block.type !== "summary") throw new Error("O comando espera um resumo.");
      const { label, ...rest } = { ...block, ...command.change };
      return blocks.with(command.block, label ? { ...rest, label } : rest);
    }
    default: {
      if (block.type !== "table") throw new Error("O comando espera uma tabela.");
      const edited = editTable(block, command);
      return edited === block ? blocks : updateSummaries(blocks.with(command.block, edited), block, edited, command);
    }
  }
}

/** Mantém os resumos ligados à coluna quando ela muda de nome ou deixa de existir. */
function updateSummaries(blocks: Block[], before: TableBlock, after: TableBlock, command: TableCommand): Block[] {
  if (command.type !== "setHeader" && command.type !== "renameKey" && command.type !== "removeColumn") return blocks;
  const key = before.columns[command.column]!.key;
  const usesColumn = (block: Block) => block.type === "summary" && tableIdOf(block) === before.id && block.column === key;

  if (command.type !== "removeColumn") {
    const renamed = after.columns[command.column]!.key;
    return blocks.map((block) => (usesColumn(block) ? ({ ...block, column: renamed } as Block) : block));
  }
  let remaining = blocks;
  for (let index = remaining.findIndex(usesColumn); index >= 0; index = remaining.findIndex(usesColumn)) {
    remaining = deleteBlock(remaining, index);
  }
  return remaining;
}

