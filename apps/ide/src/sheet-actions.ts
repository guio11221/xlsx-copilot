import {
  EXCEL,
  FUNCTIONS,
  isError,
  isSameSheet,
  parseAddress,
  type Area,
  type CompiledCell,
  type FunctionName,
  type NumericFormat,
  type Position,
  type PreviewSheet,
  type TableBlock,
  type WorkbookSpec,
} from "@xlsx-copilot/core";
import { fromPortuguese as fromPortugueseFormula, toPortuguese } from "@xlsx-copilot/core";
import { EMPTY_CLIP, pickFormat, tileClip, toClip, type ClipCell } from "./document/clip.ts";
import type { Command } from "./document/commands.ts";
import { fillCells } from "./document/fill.ts";
import { toEditText, toFreeEditText } from "./document/input.ts";
import { intersects } from "./document/areas.ts";
import { mergesInside, moveArea, tileMerges } from "./document/merges.ts";
import type { Axis } from "./document/sheet-editor.ts";
import type { StyleChange } from "./document/style.ts";
import { parseTsv, toTsv } from "./document/tsv.ts";
import { inferFormat } from "./editing/infer-format.ts";
import { formatArea } from "./editing/references.ts";
import type { CellEditor } from "./editing/useCellEditor.ts";
import type { SheetCells } from "./grid/cells.ts";
import { displayValue } from "./grid/display.ts";
import { measureText } from "./grid/measure.ts";
import { pixelsToWidth, widthToPixels } from "./grid/metrics.ts";
import { fontOf, linesOf } from "./grid/text.ts";
import { currentRegion, isOneCell, isSingle, isWholeColumns, isWholeRows, selectArea, selectCell, type Selection } from "./grid/selection.ts";
import { findTarget } from "./grid/target.ts";

export interface Copied {
  sheet: number;
  area: Area;
  cells: ClipCell[][];
  /** Áreas mescladas do trecho, contadas a partir do canto dele. */
  merges: Area[];
  /** O mesmo conteúdo em texto. Se a área de transferência tiver outro, algo foi copiado depois. */
  text: string;
  cut: boolean;
}

interface Context {
  spec: WorkbookSpec;
  sheetIndex: number;
  /** Todas as abas calculadas. */
  sheets: readonly PreviewSheet[];
  cells: SheetCells;
  selection: Selection;
  copied: Copied | null;
  editor: CellEditor;
  run: (command: Command, mergeKey?: string) => boolean;
  onSelect: (selection: Selection) => void;
  onCopied: (copied: Copied | null) => void;
  onError: (message: string) => void;
  /** Avisa de algo que deu certo, mas que convém saber. */
  onInfo: (message: string) => void;
}

/** Copiar mais do que isto travaria a tela. */
const MAX_COPIED_CELLS = 500_000;
let mergeCount = 0;

/**
 * O que o usuário pode fazer com a seleção. A faixa de opções, os atalhos e o
 * menu de contexto chamam estas mesmas funções, e por isso nunca divergem.
 */
export function createSheetActions(context: Context) {
  const { spec, sheetIndex, sheets, cells, selection, copied, editor, run, onSelect, onCopied, onError, onInfo } = context;
  const { area, active } = selection;
  const sheet = sheetIndex;
  const preview = sheets[sheetIndex]!;
  const { blocks, cells: freeCells = {} } = spec.sheets[sheetIndex]!;

  const targetAt = (position: Position) => findTarget(blocks, preview.blocks, position);
  const target = targetAt(active);
  const block = target ? blocks[target.block] : undefined;
  const table = block?.type === "table" ? { block: target!.block, area: preview.blocks.find(({ index }) => index === target!.block)!.areas[0]!, spec: block } : null;
  const activeCell = cells.at(active);
  const oneCell = isOneCell(selection, cells);
  const isMerged = cells.merges.some((merge) => intersects(merge, area));
  const { frozen } = preview;

  /** Conclui a digitação antes de agir. Falso se a fórmula tiver erro e continuar aberta. */
  const ready = () => editor.commit();
  const act = (command: Command, mergeKey?: string) => ready() && run(command, mergeKey);

  /** Troca linhas e colunas inteiras pela parte que tem conteúdo. */
  const usedPart = (whole: Area): Area => ({
    ...whole,
    ...(isWholeColumns(whole) && { bottom: Math.max(cells.used.bottom, active.row) }),
    ...(isWholeRows(whole) && { right: Math.max(cells.used.right, active.col) }),
  });
  const clipOf = ({ top, left, bottom, right }: Area): ClipCell[][] =>
    Array.from({ length: bottom - top + 1 }, (_, row) => Array.from({ length: right - left + 1 }, (_, col) => toClip(cells.at({ row: top + row, col: left + col }))));

  // Conteúdo

  const editTextAt = (position: Position): string => {
    const found = targetAt(position);
    if (!found) return toFreeEditText(freeCells[formatArea(selectCell(position).area)] ?? {});
    const compiled = cells.at(position);
    const owner = blocks[found.block]!;
    if (owner.type === "text") return owner.text;
    if (owner.type === "summary") return found.kind === "summary" && found.part === "label" ? (owner.label ?? "") : `=${toPortuguese(compiled?.formula ?? "")}`;
    if (found.kind !== "header" && found.kind !== "data") return "";
    const column = owner.columns[found.column]!;
    if (found.kind === "header") return column.header;
    // Mostra os endereços desta linha, como o Excel. Ao gravar, voltam a valer para a coluna.
    if (column.type === "formula") return `=${toPortuguese(compiled?.formula ?? column.formula)}`;
    return toEditText(owner.rows[found.row]?.[column.key] ?? null, column.type);
  };

  /** Grava o que foi digitado e, em uma fórmula nova, escolhe o formato do resultado. */
  const writeText = (position: Position, text: string): boolean => {
    const mergeKey = `digitar-${++mergeCount}`;
    if (!run({ type: "writeTexts", sheet, at: position, texts: [[text]] }, mergeKey)) return false;
    const existing = freeCells[formatArea(selectCell(position).area)];
    const found = targetAt(position);
    const owner = found?.kind === "data" ? blocks[found.block] : undefined;
    const column = found?.kind === "data" && owner?.type === "table" ? owner.columns[found.column] : undefined;
    // Uma coluna que já era calculada ou numérica mantém o formato escolhido antes.
    const isNew = found ? column?.type === "text" : !existing?.format;
    if (!text.startsWith("=") || text.length < 2 || !isNew) return true;
    const format = inferFormat(fromTyped(text), (cell, name) => {
      if (name === undefined) return cells.at(cell)?.format;
      return sheets.find((other) => isSameSheet(other.name, name))?.cells.find(({ row, col }) => row === cell.row && col === cell.col)?.format;
    });
    if (format) run({ type: "formatCells", sheet, area: selectCell(position).area, format }, mergeKey);
    return true;
  };

  const copy = (cut: boolean): string | null => {
    const part = usedPart(area);
    if ((part.bottom - part.top + 1) * (part.right - part.left + 1) > MAX_COPIED_CELLS) {
      onError("A seleção é grande demais para copiar de uma vez.");
      return null;
    }
    const text = toTsv(rowsOf(part).map((row) => colsOf(part).map((col) => shown(cells.at({ row, col })))));
    onCopied({ sheet, area: part, cells: clipOf(part), merges: mergesInside(cells.merges, part), text, cut });
    return text;
  };

  const paste = (text: string): void => {
    const start = { row: area.top, col: area.left };
    const normalized = text.replace(/\r\n/g, "\n").replace(/\n$/, "");
    if (copied && copied.text.replace(/\r\n/g, "\n") === normalized) {
      const height = copied.cells.length;
      const width = copied.cells[0]!.length;
      if (copied.cut) {
        const movedFrom = { sheet: copied.sheet, area: copied.area };
        if (run({ type: "writeClip", sheet, at: start, cells: copied.cells, merges: copied.merges, movedFrom })) finishPaste(start, height, width);
        onCopied(null);
        return;
      }
      if (oneCell && height === 1 && width === 1) {
        // Colar uma célula em outra que é mesclada troca o conteúdo sem separá-la.
        const [[cell]] = tileClip(copied.cells, copied.area, start, 1, 1) as [[ClipCell]];
        if (run({ type: "writeClip", sheet, at: start, cells: [[cell]] })) onSelect(selection);
        return;
      }
      // Uma seleção com espaço para várias cópias é preenchida por inteiro.
      const rows = area.bottom - area.top + 1;
      const cols = area.right - area.left + 1;
      const fits = rows % height === 0 && cols % width === 0 && rows * cols <= MAX_COPIED_CELLS;
      const size = fits ? { rows, cols } : { rows: height, cols: width };
      const tiled = tileClip(copied.cells, copied.area, start, size.rows, size.cols);
      const merges = tileMerges(copied.merges, height, width, size.rows, size.cols);
      if (run({ type: "writeClip", sheet, at: start, cells: tiled, merges })) finishPaste(start, size.rows, size.cols);
      return;
    }
    if (normalized === "") return;
    const texts = parseTsv(text);
    if (run({ type: "writeTexts", sheet, at: start, texts })) finishPaste(start, texts.length, Math.max(...texts.map((row) => row.length)));
  };
  const finishPaste = ({ row, col }: Position, rows: number, cols: number) =>
    onSelect(selectArea({ top: row, left: col, bottom: Math.min(row + rows - 1, EXCEL.maxRows), right: Math.min(col + cols - 1, EXCEL.maxColumns) }));

  const fill = (destination: Area): void => {
    if (!ready()) return;
    const source = usedPart(area);
    const filled = fillCells(clipOf(source), source, destination);
    const [height, width] = sizeOf(source);
    const [rows, cols] = sizeOf(destination);
    // Para cima ou para a esquerda, as repetições se contam a partir da origem.
    const skipRows = destination.bottom < source.top ? rows % height : 0;
    const skipCols = destination.right < source.left ? cols % width : 0;
    const merges = tileMerges(mergesInside(cells.merges, source), height, width, rows - skipRows, cols - skipCols).map((merge) => moveArea(merge, skipRows, skipCols));
    if (!run({ type: "writeClip", sheet, at: { row: destination.top, col: destination.left }, cells: filled, merges })) return;
    onSelect(
      selectArea({
        top: Math.min(area.top, destination.top),
        left: Math.min(area.left, destination.left),
        bottom: Math.max(area.bottom, destination.bottom),
        right: Math.max(area.right, destination.right),
      }),
    );
  };

  /** Duplo clique na alça: vai até onde a coluna ao lado tiver dados. */
  const fillDown = (): void => {
    const endOf = (col: number) => {
      let row = area.bottom;
      while (col >= 1 && row < EXCEL.maxRows && cells.isFilled({ row: row + 1, col })) row++;
      return row;
    };
    const bottom = Math.max(endOf(area.left - 1), endOf(area.right + 1));
    if (bottom > area.bottom) fill({ ...area, top: area.bottom + 1, bottom });
  };

  /** Ctrl+D e Ctrl+R: repetem a primeira linha ou coluna, sem criar sequências. */
  const repeat = (axis: Axis): void => {
    if (!ready()) return;
    const part = usedPart(area);
    const [start, end] = axis === "row" ? (["top", "bottom"] as const) : (["left", "right"] as const);
    // Com uma só linha selecionada, copia a de cima.
    const from = part[start] === part[end] ? part[start] - 1 : part[start];
    if (from < 1) return;
    const source = { ...part, [start]: from, [end]: from };
    const destination = { ...part, [start]: from + 1 };
    const at = { row: destination.top, col: destination.left };
    const cellsToWrite = tileClip(clipOf(source), source, at, destination.bottom - destination.top + 1, destination.right - destination.left + 1);
    run({ type: "writeClip", sheet, at, cells: cellsToWrite });
  };

  /** Ctrl+Enter: grava o mesmo conteúdo na seleção inteira. */
  const writeAll = (text: string): boolean => {
    if (oneCell) return writeText(active, text);
    const part = usedPart(area);
    const at = { row: part.top, col: part.left };
    const rows = part.bottom - part.top + 1;
    const cols = part.right - part.left + 1;
    // As células escondidas por uma mesclagem ficam de fora.
    const isHidden = (row: number, col: number) => {
      const merge = cells.mergeAt({ row: at.row + row, col: at.col + col });
      return merge !== undefined && (merge.top !== at.row + row || merge.left !== at.col + col);
    };
    if (!text.startsWith("=")) return run({ type: "writeTexts", sheet, at, texts: Array.from({ length: rows }, (_, row) => Array.from({ length: cols }, (_, col) => (isHidden(row, col) ? "" : text))) });
    const clip: ClipCell = { cell: { formula: fromTyped(text) }, text: "" };
    const tiled = tileClip([[clip]], { ...selectCell(active).area }, at, rows, cols);
    return run({ type: "writeClip", sheet, at, cells: tiled.map((line, row) => line.map((cell, col) => (isHidden(row, col) ? EMPTY_CLIP : cell))) });
  };

  /** Botão Σ. Propõe o intervalo de números acima ou à esquerda e deixa conferir antes de gravar. */
  const autoSum = (name: FunctionName): void => {
    if (!ready()) return;
    const isNumber = (position: Position) => typeof cells.at(position)?.value === "number";
    const formula = (range: Area) => `=${FUNCTIONS[name].portuguese}(${formatArea(range)})`;
    if (!oneCell) {
      // Com números selecionados, os resultados vão para a linha logo abaixo.
      const part = usedPart(area);
      const lastIsEmpty = colsOf(part).every((col) => !cells.isFilled({ row: part.bottom, col }));
      const bottom = lastIsEmpty ? part.bottom - 1 : part.bottom;
      const texts = colsOf(part).map((col) => {
        const column = { top: part.top, bottom, left: col, right: col };
        return rowsOf(column).some((row) => isNumber({ row, col })) ? formula(column) : "";
      });
      const mergeKey = `soma-${++mergeCount}`;
      texts.forEach((text, index) => {
        const position = { row: bottom + 1, col: part.left + index };
        if (!text || !run({ type: "writeTexts", sheet, at: position, texts: [[text]] }, mergeKey)) return;
        const format = cells.at({ row: bottom, col: position.col })?.format;
        if (format && !targetAt(position)) run({ type: "formatCells", sheet, area: selectCell(position).area, format: pickFormat(format) }, mergeKey);
      });
      return;
    }
    const scan = (axis: Axis): Area | null => {
      const at = (index: number): Position => ({ ...active, [axis]: index });
      let from = active[axis];
      while (from > 1 && isNumber(at(from - 1))) from--;
      if (from === active[axis]) return null;
      return axis === "row" ? { top: from, bottom: active.row - 1, left: active.col, right: active.col } : { top: active.row, bottom: active.row, left: from, right: active.col - 1 };
    };
    const range = scan("row") ?? scan("col");
    const text = range ? formula(range) : `=${FUNCTIONS[name].portuguese}()`;
    editor.start(text, editTextAt(active), "edit", "cell");
    editor.placeCaret(text.length - 1);
  };

  /** Começa uma função na célula, ou a insere na fórmula em edição. */
  const insertFunction = (name: FunctionName): void => {
    const call = `${FUNCTIONS[name].portuguese}(`;
    const current = editor.latest.current;
    if (current?.text.startsWith("=")) return editor.insertFunction(name, editor.caret);
    editor.start(`=${call}`, editTextAt(active), "edit", "cell");
    editor.placeCaret(call.length + 1);
  };

  // Aparência

  const styleCells = (change: StyleChange) => act({ type: "styleCells", sheet, area, change });
  const formatCells = (format: NumericFormat | null) => act({ type: "formatCells", sheet, area, format });
  const changeDecimals = (delta: 1 | -1) => {
    const current = activeCell?.format;
    if (current?.type === "date") return false;
    const automatic = typeof activeCell?.value === "number" ? (/\.(\d+)$/.exec(String(activeCell.value))?.[1]?.length ?? 0) : 0;
    const decimals = (current && "decimals" in current ? current.decimals : undefined) ?? (current && current.type !== "number" ? 2 : automatic);
    return formatCells({ ...(current ? pickFormat(current) : { type: "number" }), decimals: Math.min(Math.max(decimals + delta, 0), 10) } as NumericFormat);
  };

  const resizeColumns = (cols: number[], width: number | null): void => {
    if (width !== null) return void act({ type: "setColumnWidths", sheet, cols, width });
    // Largura automática: o maior conteúdo de cada coluna.
    const mergeKey = `largura-${++mergeCount}`;
    for (const col of cols) {
      const column = cells.within({ top: 1, bottom: EXCEL.maxRows, left: col, right: col });
      const widest = column.reduce((width, cell) => {
        // O texto de uma área mesclada se espalha por outras colunas.
        const merge = cells.mergeAt(cell);
        if (merge && merge.right > merge.left) return width;
        const current = preview.columnWidths.get(col);
        const lines = (current !== undefined && linesOf(cell, widthToPixels(current))) || [displayValue(cell.value, cell.format)];
        return Math.max(width, ...lines.map((line) => measureText(line, fontOf(cell))));
      }, 0);
      act({ type: "setColumnWidths", sheet, cols: [col], width: widest === 0 ? null : Math.min(pixelsToWidth(Math.ceil(widest) + 12), 255) }, mergeKey);
    }
  };

  const resizeRows = (rows: number[], height: number | null) => void act({ type: "setRowHeights", sheet, rows, height });

  const merge = (mode: "all" | "center" | "across"): void => {
    const filled = cells.within(area).filter(({ value, formula }) => value !== null || formula !== undefined);
    const kept = mode === "across" ? new Set(filled.map(({ row }) => row)).size : 1;
    if (!act({ type: "mergeCells", sheet, area, mode })) return;
    if (filled.length > kept) onInfo(`Ao mesclar, só o primeiro conteúdo ${mode === "across" ? "de cada linha " : ""}foi mantido. Ctrl+Z desfaz.`);
  };
  const unmerge = () => void act({ type: "unmergeCells", sheet, area });

  const freeze = (kind: "cell" | "row" | "col" | "none"): void => {
    if (kind === "cell" && active.row === 1 && active.col === 1) {
      onError("Selecione a célula abaixo das linhas e à direita das colunas que devem ficar paradas.");
      return;
    }
    const { rows, cols } = { cell: { rows: active.row - 1, cols: active.col - 1 }, row: { rows: 1, cols: 0 }, col: { rows: 0, cols: 1 }, none: { rows: 0, cols: 0 } }[kind];
    act({ type: "setFrozen", sheet, rows, cols });
  };

  // Estrutura

  const lineSpan = (axis: Axis) => (axis === "row" ? { at: area.top, count: area.bottom - area.top + 1 } : { at: area.left, count: area.right - area.left + 1 });
  const insertLines = (axis: Axis) => act({ type: "insertLines", sheet, axis, ...lineSpan(axis) });
  const deleteLines = (axis: Axis) => act({ type: "deleteLines", sheet, axis, ...lineSpan(axis) });

  const createTable = (): void => {
    const range = oneCell ? currentRegion(active, cells.isFilled) : usedPart(area);
    if (act({ type: "createTable", sheet, area: range })) onSelect(selectArea(range));
  };
  const convertToRange = (): void => {
    if (!table) return;
    const owned = preview.blocks.filter(({ index }) => {
      const other = blocks[index]!;
      return index === table.block || (other.type === "summary" && (other.table ?? other.below) === table.spec.id);
    });
    const converted = owned.flatMap(({ index, areas }) =>
      areas.flatMap((part) =>
        cells.within(part).map((cell) => ({ row: cell.row, col: cell.col, ...toClip(cell), header: index === table.block && cell.row === part.top })),
      ),
    );
    act({ type: "convertToRange", sheet, block: table.block, cells: converted });
  };
  const sortTable = (descending: boolean): void => {
    if (!table || (target?.kind !== "data" && target?.kind !== "header")) return;
    const col = table.area.left + target.column;
    const valueOf = (row: number) => cells.at({ row: table.area.top + 1 + row, col })?.value ?? null;
    const order = table.spec.rows.map((_, index) => index).sort((a, b) => compareValues(valueOf(a), valueOf(b), descending));
    act({ type: "reorderTableRows", sheet, block: table.block, order });
  };
  /** Linhas da tabela cobertas pela seleção. */
  const tableRows = (owner: { area: Area; spec: TableBlock }) => {
    const first = Math.max(area.top - owner.area.top - 1, 0);
    return { row: first, count: Math.max(Math.min(area.bottom, owner.area.bottom) - owner.area.top - 1 - first + 1, 1) };
  };
  const onTable = (command: "insertRow" | "appendRow" | "deleteRow" | "insertColumn" | "deleteColumn" | "toggleTotals"): void => {
    if (!table || !target || (target.kind !== "data" && target.kind !== "header")) return;
    const ref = { sheet, block: table.block };
    switch (command) {
      case "insertRow":
        return void act({ type: "insertTableRows", ...ref, ...tableRows(table) });
      case "appendRow": {
        const row = Math.max(table.spec.rows.length, 1);
        if (act({ type: "insertTableRows", ...ref, row, count: 1 })) onSelect(selectCell({ row: table.area.bottom + 1, col: table.area.left }));
        return;
      }
      case "deleteRow":
        return void act({ type: "deleteTableRows", ...ref, ...tableRows(table) });
      case "insertColumn":
        return void act({ type: "insertTableColumn", ...ref, column: target.column });
      case "deleteColumn":
        return void act({ type: "deleteTableColumn", ...ref, column: target.column });
      case "toggleTotals":
        return void act({ type: "toggleTotals", ...ref });
    }
  };

  // Navegação

  const goTo = (text: string): boolean => {
    const match = /^\$?([a-z]{1,3})\$?(\d+)(?::\$?([a-z]{1,3})\$?(\d+))?$/i.exec(text.trim());
    const from = match && parseAddress(`${match[1]}${match[2]}`);
    const to = match?.[3] ? parseAddress(`${match[3]}${match[4]}`) : from;
    if (!from || !to) return false;
    onSelect(selectArea({ top: Math.min(from.row, to.row), left: Math.min(from.col, to.col), bottom: Math.max(from.row, to.row), right: Math.max(from.col, to.col) }));
    return true;
  };
  const find = (text: string, direction: 1 | -1): { index: number; total: number } => {
    const wanted = text.toLowerCase();
    const found = cells.within({ top: 1, left: 1, bottom: EXCEL.maxRows, right: EXCEL.maxColumns }).filter((cell) => shown(cell).toLowerCase().includes(wanted));
    if (found.length === 0) return { index: 0, total: 0 };
    const after = (cell: Position) => cell.row > active.row || (cell.row === active.row && cell.col > active.col);
    const before = (cell: Position) => cell.row < active.row || (cell.row === active.row && cell.col < active.col);
    const next = direction === 1 ? found.findIndex(after) : found.findLastIndex(before);
    const index = next >= 0 ? next : direction === 1 ? 0 : found.length - 1;
    onSelect(selectCell(found[index]!));
    return { index: index + 1, total: found.length };
  };

  return {
    target,
    table,
    activeCell,
    editTextAt,
    writeText,
    writeAll,
    copy,
    paste,
    fill,
    fillDown,
    repeat,
    autoSum,
    insertFunction,
    clearContents: () => act({ type: "clearContents", sheet, area }),
    clearStyles: () => act({ type: "clearStyles", sheet, area }),
    clearAll: () => {
      const mergeKey = `limpar-${++mergeCount}`;
      act({ type: "clearStyles", sheet, area }, mergeKey);
      act({ type: "clearContents", sheet, area }, mergeKey);
      act({ type: "formatCells", sheet, area, format: null }, mergeKey);
    },
    styleCells,
    setBorders: (kind: "all" | "outer" | "bottom" | "none") => act({ type: "setBorders", sheet, area, kind }),
    formatCells,
    changeDecimals,
    resizeColumns,
    resizeRows,
    isMerged,
    merge,
    unmerge,
    isFrozen: frozen.rows > 0 || frozen.cols > 0,
    freeze,
    insertLines,
    deleteLines,
    createTable,
    convertToRange,
    sortTable,
    onTable,
    goTo,
    find,
    selectRegion: () => {
      const region = currentRegion(active, cells.isFilled);
      const already = formatArea(region) === formatArea(area);
      onSelect(
        isSingle(region) || already
          ? { active, head: active, area: { top: 1, left: 1, bottom: EXCEL.maxRows, right: EXCEL.maxColumns } }
          : { active, head: active, area: region },
      );
    },
  };
}

export type SheetActions = ReturnType<typeof createSheetActions>;

function shown(cell: CompiledCell | undefined): string {
  return cell ? displayValue(cell.value, cell.format) : "";
}

function fromTyped(text: string): string {
  return fromPortugueseFormula(text.slice(1).trim());
}

const sizeOf = ({ top, left, bottom, right }: Area): [number, number] => [bottom - top + 1, right - left + 1];
const rowsOf = ({ top, bottom }: Area) => Array.from({ length: bottom - top + 1 }, (_, index) => top + index);
const colsOf = ({ left, right }: Area) => Array.from({ length: right - left + 1 }, (_, index) => left + index);

/** Ordem do Excel: números, textos, lógicos e erros. As vazias ficam sempre no fim. */
function compareValues(a: CompiledCell["value"], b: CompiledCell["value"], descending: boolean): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
  const rank = (value: NonNullable<CompiledCell["value"]>) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : isError(value) ? 3 : 2);
  const order = rank(a) - rank(b) || (typeof a === "string" ? a.localeCompare(b as string, "pt-BR", { sensitivity: "base" }) : Number(a) - Number(b) || 0);
  return descending ? -order : order;
}
