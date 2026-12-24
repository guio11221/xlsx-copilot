import {
  changeDecimals as changeCodeDecimals,
  columnLetter,
  displayValue,
  EXCEL,
  filterKey,
  FUNCTIONS,
  groupLines,
  isError,
  isSameSheet,
  momentParts,
  parseAddress,
  serialToDate,
  type Area,
  type CompiledCell,
  type ConditionalFormat,
  type FreeCell,
  type FunctionName,
  type ListOption,
  type NumericFormat,
  type Position,
  type PreviewSheet,
  type TableBlock,
  type Validation,
  type WorkbookSpec,
  previewWorkbook,
} from "@xlsx-copilot/core";
import { fromPortuguese as fromPortugueseFormula, toPortuguese } from "@xlsx-copilot/core";
import { EMPTY_CLIP, pickFormat, tileClip, toClip, type ClipCell, type ClipPlace, type Look } from "./document/clip.ts";
import { applyCommand, type Command } from "./document/commands.ts";
import { EditError } from "./document/edit-error.ts";
import { seekGoal, type GoalResult } from "./document/goal-seek.ts";
import { clearRules, readRange } from "./document/rules.ts";
import { fillCells } from "./document/fill.ts";
import { PLAIN, toEditText, toFreeEditText } from "./document/input.ts";
import { contains, intersects } from "./document/areas.ts";
import { mergesInside, moveArea, tileMerges } from "./document/merges.ts";
import { compareValues, looksLikeHeader, sortOrder, splitDuplicates, type SortKey } from "./document/rows.ts";
import { matches, replaceIn, type SearchQuery } from "./document/search.ts";
import type { Axis } from "./document/sheet-editor.ts";
import type { BorderKind, BorderLine, StyleChange } from "./document/style.ts";
import { changeText, numberText, splitTexts, type TextChange } from "./document/text-tools.ts";
import { parseTsv, toTsv } from "./document/tsv.ts";
import { filterOptions, nextCriterion, type FilterOption } from "./document/visibility.ts";
import { inferFormat } from "./editing/infer-format.ts";
import { describeValidation } from "./rules/drafts.ts";
import { checkFormula, describeArea, formatArea } from "./editing/references.ts";
import type { CellEditor } from "./editing/useCellEditor.ts";
import type { SheetCells } from "./grid/cells.ts";
import { measureText } from "./grid/measure.ts";
import { pixelsToWidth, widthToPixels } from "./grid/metrics.ts";
import { fontOf, isBold, linesOf } from "./grid/text.ts";
import { clampPosition, currentRegion, isOneCell, isSingle, isWholeColumns, isWholeRows, selectArea, selectCell, toShown, type Selection } from "./grid/selection.ts";
import { findTarget } from "./grid/target.ts";

export interface Copied {
  sheet: number;
  area: Area;
  /** Linhas de onde elas vieram. O que o filtro escondia não é copiado. */
  rows: number[];
  cells: ClipCell[][];
  /** O que cada uma mostrava, para colar só os valores. */
  values: FreeCell["value"][][];
  /** Áreas mescladas do trecho, contadas a partir do canto dele. */
  merges: Area[];
  /** O mesmo conteúdo em texto. Se a área de transferência tiver outro, algo foi copiado depois. */
  text: string;
  cut: boolean;
}

export type PasteKind = "values" | "formulas" | "looks" | "transpose";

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
/** Quanto a busca de uma meta pode demorar, em um documento grande. */
const MAX_SEEK_MS = 8_000;
/** Acima disto, o pincel leva só a aparência da célula ativa. */
const MAX_PAINTED_CELLS = 10_000;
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
  const { blocks, cells: freeCells = {}, conditionalFormats = [] } = spec.sheets[sheetIndex]!;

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

  // Com um filtro, as edições em várias células valem só para as linhas à vista.
  const skipped = cells.filteredRows;
  const visibleRows = (part: Area) => (skipped.size === 0 ? rowsOf(part) : rowsOf(part).filter((row) => !skipped.has(row)));
  const hasSkipped = (part: Area) => skipped.size > 0 && visibleRows(part).length < part.bottom - part.top + 1;
  /** As próximas `count` linhas que não estão filtradas. */
  const nextRows = (from: number, count: number): number[] => {
    const found: number[] = [];
    for (let row = from; found.length < count; row++) if (!skipped.has(row)) found.push(row);
    return found;
  };
  const placeOf = (part: Area): ClipPlace => ({ rows: visibleRows(part), left: part.left });

  /** Troca linhas e colunas inteiras pela parte que tem conteúdo. */
  const usedPart = (whole: Area): Area => ({
    ...whole,
    ...(isWholeColumns(whole) && { bottom: Math.max(cells.used.bottom, active.row) }),
    ...(isWholeRows(whole) && { right: Math.max(cells.used.right, active.col) }),
  });
  const clipOf = (part: Area): ClipCell[][] => visibleRows(part).map((row) => colsOf(part).map((col) => toClip(cells.at({ row, col }))));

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
    return toEditText(owner.rows[found.row]?.[column.key] ?? null, column);
  };

  /** Confere um texto com a validação da célula, antes de gravar. O resultado de uma fórmula também vale. */
  const accepts = (position: Position, text: string): boolean => {
    const rule = preview.rules.validator.ruleAt(position);
    if (!rule) return true;
    try {
      const next = previewWorkbook(applyCommand(spec, { type: "writeTexts", sheet, at: position, texts: [[text]] }));
      if (next.sheets[sheet]!.rules.validator.isValid(position)) return true;
    } catch (error) {
      // Uma edição recusada por outro motivo tem a própria mensagem, ao gravar.
      if (error instanceof EditError) return true;
      throw error;
    }
    const message = [rule.error?.title, rule.error?.text ?? (text === "" ? "Esta célula não pode ficar vazia." : describeValidation(rule))].filter(Boolean).join(": ");
    if (rule.level) onInfo(message);
    else onError(message);
    return rule.level !== undefined;
  };

  /** Grava o que foi digitado e, em uma fórmula nova, escolhe o formato do resultado. */
  const writeText = (position: Position, text: string): boolean => {
    if (!accepts(position, text)) return false;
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
    if (cut && hasSkipped(part)) {
      onError("O filtro esconde linhas no meio da seleção. Limpe o filtro para recortar.");
      return null;
    }
    const rows = visibleRows(part);
    const text = toTsv(rows.map((row) => colsOf(part).map((col) => shown(cells.at({ row, col })))));
    const values = rows.map((row) => colsOf(part).map((col) => plainValue(cells.at({ row, col }))));
    onCopied({ sheet, area: part, rows, cells: clipOf(part), values, merges: hasSkipped(part) ? [] : mergesInside(cells.merges, part), text, cut });
    return text;
  };

  /** Uma seleção com espaço para várias cópias é preenchida por inteiro. */
  const pasteTarget = (height: number, width: number): { place: ClipPlace; rows: number; cols: number } => {
    const rows = visibleRows(area).length;
    const cols = area.right - area.left + 1;
    const fits = rows > 0 && rows % height === 0 && cols % width === 0 && rows * cols <= MAX_COPIED_CELLS;
    const size = fits ? { rows, cols } : { rows: height, cols: width };
    return { ...size, place: { rows: nextRows(area.top, size.rows), left: area.left } };
  };

  const paste = (text: string): void => {
    const start = { row: area.top, col: area.left };
    const normalized = text.replace(/\r\n/g, "\n").replace(/\n$/, "");
    if (copied && copied.text.replace(/\r\n/g, "\n") === normalized) {
      const height = copied.cells.length;
      const width = copied.cells[0]!.length;
      if (copied.cut) {
        const movedFrom = { sheet: copied.sheet, area: copied.area };
        if (hasSkipped({ ...area, bottom: area.top + height - 1 })) return onError("O filtro esconde linhas no lugar de destino. Limpe o filtro para mover células para cá.");
        if (run({ type: "writeClip", sheet, at: start, cells: copied.cells, merges: copied.merges, movedFrom })) finishPaste(start, height, width);
        onCopied(null);
        return;
      }
      if (oneCell && height === 1 && width === 1) {
        // Colar uma célula em outra que é mesclada troca o conteúdo sem separá-la.
        const [[cell]] = tileClip(copied.cells, { rows: copied.rows, left: copied.area.left }, { rows: [start.row], left: start.col }, 1) as [[ClipCell]];
        if (run({ type: "writeClip", sheet, at: start, cells: [[cell]] })) onSelect(selection);
        return;
      }
      const { place, rows, cols } = pasteTarget(height, width);
      const tiled = tileClip(copied.cells, { rows: copied.rows, left: copied.area.left }, place, cols);
      // Uma área mesclada não teria como pular as linhas filtradas.
      const merges = place.rows.at(-1)! - start.row + 1 === rows ? { merges: tileMerges(copied.merges, height, width, rows, cols) } : {};
      if (run({ type: "writeClip", sheet, at: start, cells: tiled, ...merges, skipped })) finishPaste(start, place.rows.at(-1)! - start.row + 1, cols);
      return;
    }
    if (normalized === "") return;
    const texts = parseTsv(text);
    const last = nextRows(start.row, texts.length).at(-1)!;
    if (run({ type: "writeTexts", sheet, at: start, texts, skipped })) finishPaste(start, last - start.row + 1, Math.max(...texts.map((row) => row.length)));
  };
  const finishPaste = ({ row, col }: Position, rows: number, cols: number) =>
    onSelect(selectArea({ top: row, left: col, bottom: Math.min(row + rows - 1, EXCEL.maxRows), right: Math.min(col + cols - 1, EXCEL.maxColumns) }));

  /** Cola só uma parte do que foi copiado aqui, e mantém o resto do destino como está. */
  const pasteSpecial = (kind: PasteKind): void => {
    if (!ready()) return;
    if (!copied || copied.cut) return onError("Copie células desta planilha antes de usar esta opção.");
    const start = { row: area.top, col: area.left };
    if (kind === "looks") {
      const { place, rows, cols } = pasteTarget(copied.cells.length, copied.cells[0]!.length);
      const bottom = place.rows.at(-1)!;
      const looks = tileRows(copied.cells, rows, cols).map((line) => line.map(({ cell: { style, format } }) => ({ ...(style && { style }), ...(format && { format }) })));
      if (run({ type: "paintLooks", sheet, area: { top: start.row, left: start.col, bottom, right: start.col + cols - 1 }, looks, skipped })) finishPaste(start, bottom - start.row + 1, cols);
      return;
    }
    const flip = <T,>(lines: readonly (readonly T[])[]) => (kind === "transpose" ? lines[0]!.map((_, col) => lines.map((line) => line[col]!)) : lines);
    const values = flip(copied.values);
    const source = flip(copied.cells);
    const { place, rows, cols } = pasteTarget(source.length, source[0]!.length);
    const formulas = kind === "formulas" ? tileClip(source, { rows: copied.rows, left: copied.area.left }, place, cols) : null;
    const written = tileRows(source, rows, cols).map((line, row) =>
      line.map((clip, col): ClipCell => {
        const value = values[row % values.length]![col % values[0]!.length];
        const own = freeCells[formatArea(selectCell({ row: place.rows[row]!, col: place.left + col }).area)];
        const look = kind === "transpose" ? clip.cell : own;
        // Uma data sem o formato dela seria só um texto.
        const format = clip.cell.format?.type === "date" ? clip.cell.format : (look?.format?.type === "date" ? undefined : look?.format) ?? clip.cell.format;
        const formula = formulas?.[row]![col]!.cell.formula;
        const content = formula !== undefined ? { formula } : value !== undefined ? { value } : {};
        return { text: clip.text, cell: { ...content, ...(format && { format }), ...(look?.style && { style: look.style }) } };
      }),
    );
    if (run({ type: "writeClip", sheet, at: start, cells: written, skipped })) finishPaste(start, place.rows.at(-1)! - start.row + 1, cols);
  };

  const fill = (destination: Area): void => {
    if (!ready()) return;
    const source = usedPart(area);
    // As sequências contam também as linhas filtradas, que não são alteradas.
    const lines = rowsOf(source).map((row) => colsOf(source).map((col) => toClip(cells.at({ row, col }))));
    const filled = fillCells(lines, source, destination).filter((_, index) => !skipped.has(destination.top + index));
    if (filled.length === 0) return;
    const [height, width] = sizeOf(source);
    const [rows, cols] = sizeOf(destination);
    // Para cima ou para a esquerda, as repetições se contam a partir da origem.
    const skipRows = destination.bottom < source.top ? rows % height : 0;
    const skipCols = destination.right < source.left ? cols % width : 0;
    const merges = tileMerges(mergesInside(cells.merges, source), height, width, rows - skipRows, cols - skipCols).map((merge) => moveArea(merge, skipRows, skipCols));
    const withMerges = hasSkipped(destination) ? {} : { merges };
    if (!run({ type: "writeClip", sheet, at: { row: destination.top, col: destination.left }, cells: filled, ...withMerges, skipped })) return;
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

  /** Ctrl+D e Ctrl+R: repetem a primeira linha ou coluna, sem criar sequências. Ao contrário, repetem a última. */
  const repeat = (axis: Axis, backwards = false): void => {
    if (!ready()) return;
    const part = usedPart(area);
    const [start, end] = axis === "row" ? (["top", "bottom"] as const) : (["left", "right"] as const);
    const [near, far] = backwards ? [end, start] : [start, end];
    const direction = backwards ? 1 : -1;
    const hidden = axis === "row" ? skipped : new Set<number>();
    const isSingle = part[start] === part[end];
    // Com uma só linha selecionada, copia a de cima ou, ao contrário, a de baixo.
    let from = isSingle ? part[near] + direction : part[near];
    while (hidden.has(from)) from += isSingle ? direction : -direction;
    if (from < 1 || (!isSingle && (from - part[far]) * direction <= 0)) return;
    const source = { ...part, [start]: from, [end]: from };
    const destination = { ...part, [near]: from - direction };
    const written = tileClip(clipOf(source), placeOf(source), placeOf(destination), destination.right - destination.left + 1);
    run({ type: "writeClip", sheet, at: { row: destination.top, col: destination.left }, cells: written, skipped });
  };

  /** Ctrl+Enter: grava o mesmo conteúdo na seleção inteira. */
  const writeAll = (text: string): boolean => {
    if (oneCell) return writeText(active, text);
    if (!accepts(active, text)) return false;
    const part = usedPart(area);
    const at = { row: part.top, col: part.left };
    const place = placeOf(part);
    // As células escondidas por uma mesclagem ficam de fora.
    const isHidden = (row: number, col: number) => {
      const merge = cells.mergeAt({ row, col });
      return merge !== undefined && (merge.top !== row || merge.left !== col);
    };
    if (!text.startsWith("=")) return run({ type: "writeTexts", sheet, at, texts: place.rows.map((row) => colsOf(part).map((col) => (isHidden(row, col) ? "" : text))), skipped });
    const clip: ClipCell = { cell: { formula: fromTyped(text) }, text: "" };
    const tiled = tileClip([[clip]], { rows: [active.row], left: active.col }, place, part.right - part.left + 1);
    return run({ type: "writeClip", sheet, at, cells: tiled.map((line, row) => line.map((cell, col) => (isHidden(place.rows[row]!, part.left + col) ? EMPTY_CLIP : cell))), skipped });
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

  const styleCells = (change: StyleChange) => act({ type: "styleCells", sheet, area, change, skipped });
  const formatCells = (format: NumericFormat | null) => act({ type: "formatCells", sheet, area, format, skipped });
  const changeDecimals = (delta: 1 | -1) => {
    const current = activeCell?.format;
    if (current?.type === "date") return false;
    if (current?.type === "custom") {
      const code = changeCodeDecimals(current.code, delta);
      return code !== null && formatCells({ type: "custom", code });
    }
    const automatic = typeof activeCell?.value === "number" ? (/\.(\d+)$/.exec(String(activeCell.value))?.[1]?.length ?? 0) : 0;
    const decimals = (current && "decimals" in current ? current.decimals : undefined) ?? (current && current.type !== "number" ? 2 : automatic);
    return formatCells({ ...(current ? pickFormat(current) : { type: "number" }), decimals: Math.min(Math.max(decimals + delta, 0), 10) } as NumericFormat);
  };

  /** A aparência da seleção, para o pincel. */
  const copyLooks = (): Look[][] => {
    const part = usedPart(area);
    const [rows, cols] = sizeOf(part);
    const source = oneCell || rows * cols > MAX_PAINTED_CELLS ? { top: active.row, bottom: active.row, left: active.col, right: active.col } : part;
    return clipOf(source).map((line) => line.map(({ cell: { style, format } }) => ({ ...(style && { style }), ...(format && { format }) })));
  };
  const paintLooks = (looks: Look[][]): void => {
    // Um clique em uma célula pinta uma área do tamanho da copiada.
    const target = oneCell && !cells.mergeAt(active)
      ? { top: active.row, left: active.col, bottom: Math.min(active.row + looks.length - 1, EXCEL.maxRows), right: Math.min(active.col + looks[0]!.length - 1, EXCEL.maxColumns) }
      : area;
    if (act({ type: "paintLooks", sheet, area: target, looks, skipped })) onSelect(selectArea(target));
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
        // O botão do filtro fica por cima do título.
        const button = filter && contains(filter.area, cell) && cell.row === filter.area.top ? 20 : 0;
        return Math.max(width, ...lines.map((line) => measureText(line, fontOf(cell)) + button));
      }, 0);
      act({ type: "setColumnWidths", sheet, cols: [col], width: widest === 0 ? null : Math.min(pixelsToWidth(Math.ceil(widest) + 12), 255) }, mergeKey);
    }
  };

  const resizeRows = (rows: number[], height: number | null) => void act({ type: "setRowHeights", sheet, rows, height });

  /** As linhas ou colunas da seleção, para mudar o tamanho de todas. De uma aba inteira, só as usadas. */
  const selectedLines = (axis: Axis) => (axis === "row" ? visibleRows(usedPart(area)) : colsOf(usedPart(area)));
  const setHidden = (axis: Axis, hidden: boolean): void => {
    const [start, end] = axis === "row" ? (["top", "bottom"] as const) : (["left", "right"] as const);
    let [from, to] = [area[start], area[end]];
    if (hidden) {
      if (!act({ type: "setHidden", sheet, axis, from, to, hidden })) return;
      // A seleção ficaria em um lugar que não aparece.
      const next = axis === "row" ? { row: to + 1, col: active.col } : { row: active.row, col: to + 1 };
      return onSelect(selectCell(toShown(clampPosition(next), axis === "row" ? 1 : 0, axis === "col" ? 1 : 0, cells)));
    }
    // As ocultas ao lado também voltam: sem isso, não haveria como selecionar a primeira linha.
    const lines = axis === "row" ? cells.hiddenRows : cells.hiddenColumns;
    while (from > 1 && lines.has(from - 1)) from--;
    while (lines.has(to + 1)) to++;
    if (axis === "row" && rowsOf({ ...area, top: from, bottom: Math.min(to, cells.used.bottom) }).some((row) => skipped.has(row))) onInfo("As linhas que o filtro esconde continuam ocultas.");
    act({ type: "setHidden", sheet, axis, from, to, hidden });
  };

  const merge = (mode: "all" | "center" | "across"): void => {
    if (hasSkipped(area)) return onError("O filtro esconde linhas no meio da seleção. Limpe o filtro para mesclar.");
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
  const deleteLines = (axis: Axis) => act({ type: "deleteLines", sheet, axis, ...lineSpan(axis), skipped });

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

  /**
   * As linhas de dados em volta da seleção, sem os títulos. Com uma só coluna
   * selecionada, vale a região toda: mexer só nela separaria cada valor do resto
   * da linha dele. `null` se não der para trocar as linhas de lugar.
   */
  const dataRows = (): Area | null => {
    if (filter && contains(filter.area, active)) return { ...filterData(filter.area) };
    const part = area.left === area.right ? currentRegion(active, cells.isFilled) : usedPart(area);
    if (preview.blocks.some(({ areas }) => areas.some((other) => intersects(other, part)))) {
      onError("A seleção mistura uma tabela com outras células. Selecione uma célula da tabela, ou só as de fora dela.");
      return null;
    }
    if (cells.merges.some((merge) => intersects(merge, part))) {
      onError("Há células mescladas nestas linhas. Desfaça a mesclagem primeiro.");
      return null;
    }
    if (part.top === part.bottom) return part;
    const [first, second] = valuesOf({ ...part, bottom: part.top + 1 }) as [CompiledCell["value"][], CompiledCell["value"][]];
    const allBold = (row: number) => colsOf(part).every((col) => !cells.isFilled({ row, col }) || isBold(cells.at({ row, col })!));
    return looksLikeHeader(first, second, allBold(part.top), allBold(part.top + 1)) ? { ...part, top: part.top + 1 } : part;
  };
  const valuesOf = (part: Area) => rowsOf(part).map((row) => colsOf(part).map((col) => cells.at({ row, col })?.value ?? null));
  const tableData = (owner: { area: Area }): Area => ({ ...owner.area, top: owner.area.top + 1 });
  /** Copia linhas inteiras para uma nova ordem, com as fórmulas acompanhando. */
  const rowsInOrder = (part: Area, order: readonly number[]): ClipCell[][] => {
    const width = part.right - part.left + 1;
    return order.map((from, to) => {
      const row = part.top + from;
      const line = colsOf(part).map((col) => toClip(cells.at({ row, col })));
      return tileClip([line], { rows: [row], left: part.left }, { rows: [part.top + to], left: part.left }, width)[0]!;
    });
  };

  /**
   * Classifica linhas inteiras, inclusive as que o filtro esconde: elas são da
   * mesma lista, e deixá-las paradas misturaria a ordem quando ele for limpo.
   */
  const sortRows = (part: Area, keys: readonly SortKey[]): boolean => {
    const order = sortOrder(valuesOf(part), keys);
    const owner = preview.blocks.find(({ index, areas: [own] }) => blocks[index]!.type === "table" && intersects(own!, part));
    if (owner) return act({ type: "reorderTableRows", sheet, block: owner.index, order });
    return act({ type: "writeClip", sheet, at: { row: part.top, col: part.left }, cells: rowsInOrder(part, order) });
  };
  const sort = (descending: boolean): void => {
    if (!ready()) return;
    const part = table ? tableData(table) : dataRows();
    if (!part || !sortRows(part, [{ column: active.col - part.left, descending }]) || table || cells.filteredRows.size > 0) return;
    onSelect({ active: { row: part.top, col: active.col }, head: { row: part.bottom, col: part.right }, area: part });
  };
  /** As colunas que a janela de classificação oferece. `null` se não houver o que classificar. */
  const sortSource = (): { part: Area; columns: string[]; current: number } | null => {
    if (!ready()) return null;
    const part = table ? tableData(table) : dataRows();
    if (!part) return null;
    if (part.top === part.bottom) {
      onError("Selecione uma célula da lista que você quer classificar.");
      return null;
    }
    const hasHeader = table !== null || (part.top > 1 && colsOf(part).some((col) => typeof cells.at({ row: part.top - 1, col })?.value === "string"));
    const columns = colsOf(part).map((col) => (hasHeader && shown(cells.at({ row: part.top - 1, col }))) || `Coluna ${columnLetter(col)}`);
    return { part, columns, current: active.col - part.left };
  };

  // Filtro

  const filter = preview.filter;
  const criteria = spec.sheets[sheetIndex]!.filter?.columns ?? {};
  /** Os dados do filtro, sem os títulos e sem o vazio depois do último conteúdo. */
  const filterData = (whole: Area): Area => ({ ...whole, top: whole.top + 1, bottom: Math.max(Math.min(whole.bottom, cells.used.bottom), whole.top + 1) });
  const toggleFilter = (): void => {
    if (filter) return void act({ type: "setFilter", sheet, area: null });
    const part = table ? table.area : oneCell ? currentRegion(active, cells.isFilled) : usedPart(area);
    if (part.top === part.bottom) return onError("Selecione uma célula da lista que você quer filtrar. A lista precisa de uma linha de títulos e de dados abaixo dela.");
    act({ type: "setFilter", sheet, area: part });
  };
  /** O que a lista de uma coluna mostra, com os valores em ordem. */
  const filterList = (col: number): FilterOption[] => {
    if (!filter) return [];
    const data = filterData(filter.area);
    const values = new Map<string, CompiledCell["value"]>();
    const texts = rowsOf(data).map((row) => colsOf(data).map((column) => {
      const cell = cells.at({ row, col: column });
      const text = shown(cell);
      if (column === col && !values.has(filterKey(text))) values.set(filterKey(text), cell?.value ?? null);
      return text;
    }));
    const accepted = colsOf(data).map((column) => criteria[columnLetter(column)]);
    const valueOf = ({ text }: FilterOption) => values.get(filterKey(text)) ?? null;
    return filterOptions(texts, accepted, col - data.left).sort((a, b) => compareValues(valueOf(a), valueOf(b), false));
  };
  const applyFilter = (col: number, options: readonly FilterOption[], checked: ReadonlySet<string>) =>
    act({ type: "filterColumn", sheet, col, texts: nextCriterion(options, checked, criteria[columnLetter(col)]) });
  /** Mostra só as linhas com o mesmo conteúdo da célula ativa, criando o filtro se for preciso. */
  const filterByValue = (): void => {
    const mergeKey = `filtrar-${++mergeCount}`;
    if (!filter || !contains(filter.area, active)) {
      const part = table ? table.area : currentRegion(active, cells.isFilled);
      if (part.top === active.row) return onError("Selecione um valor da lista, abaixo dos títulos.");
      if (!act({ type: "setFilter", sheet, area: part }, mergeKey)) return;
    } else if (filter.area.top === active.row) return onError("Selecione um valor da lista, abaixo dos títulos.");
    act({ type: "filterColumn", sheet, col: active.col, texts: [shown(activeCell)] }, mergeKey);
  };

  const removeDuplicates = (): void => {
    if (!ready()) return;
    const part = table ? tableData(table) : dataRows();
    if (!part) return;
    const { unique, repeated } = splitDuplicates(valuesOf(part));
    if (repeated.length === 0) return onInfo("Não há linhas repetidas.");
    let done: boolean;
    if (table) {
      // As repetidas vão para o fim, e saem de uma vez.
      const mergeKey = `repetidas-${++mergeCount}`;
      const ref = { sheet, block: table.block };
      done = run({ type: "reorderTableRows", ...ref, order: [...unique, ...repeated] }, mergeKey) && run({ type: "deleteTableRows", ...ref, row: unique.length, count: repeated.length }, mergeKey);
    } else {
      const empty = repeated.map(() => colsOf(part).map(() => EMPTY_CLIP));
      done = run({ type: "writeClip", sheet, at: { row: part.top, col: part.left }, cells: [...rowsInOrder(part, unique), ...empty] });
    }
    if (done) onInfo(`${repeated.length === 1 ? "1 linha repetida removida" : `${repeated.length} linhas repetidas removidas`}. Ctrl+Z desfaz.`);
  };
  // Textos

  /** Troca os textos digitados na seleção, sem mexer em fórmulas, números e datas. */
  const editTexts = (change: (cell: CompiledCell) => string | null, nothing: string, [one, many]: [string, string]): void => {
    if (!ready()) return;
    const entries = cells.within(area).flatMap((cell) => {
      if (typeof cell.value !== "string" || cell.formula !== undefined || !cells.isShown(cell)) return [];
      const text = change(cell);
      return text === null ? [] : [{ at: { row: cell.row, col: cell.col }, text }];
    });
    if (entries.length === 0) return onInfo(nothing);
    if (run({ type: "replaceTexts", sheet, entries })) onInfo(`${entries.length === 1 ? `1 célula ${one}` : `${entries.length.toLocaleString("pt-BR")} células ${many}`}. Ctrl+Z desfaz.`);
  };
  const transformText = (change: TextChange) =>
    editTexts(
      (cell) => {
        const next = changeText(cell.value as string, change);
        if (next === cell.value) return null;
        const isValue = targetAt(cell) === null || targetAt(cell)!.kind === "data";
        return isValue ? toFreeEditText({ value: next }) : next;
      },
      "Nenhum texto da seleção precisa mudar.",
      ["alterada", "alteradas"],
    );
  const toNumbers = () => editTexts((cell) => numberText(cell.value), "Nenhum texto da seleção é um número.", ["convertida em número", "convertidas em número"]);

  /** Os textos da coluna selecionada, para dividir. `null` se não der. */
  const splitSource = (): { rows: number[]; col: number; texts: string[] } | null => {
    if (!ready()) return null;
    const part = usedPart(area);
    if (part.left !== part.right) {
      onError("Selecione uma coluna só. Cada parte do texto vai para uma coluna à direita dela.");
      return null;
    }
    if (preview.blocks.some(({ areas }) => areas.some((other) => intersects(other, part)))) {
      onError("A coluna faz parte de uma tabela, em que cada coluna tem um tipo. Converta a tabela em intervalo para dividir o texto.");
      return null;
    }
    const rows = visibleRows(part);
    const texts = rows.map((row) => shown(cells.at({ row, col: part.left })));
    if (texts.every((text) => text === "")) {
      onError("Selecione as células com o texto que você quer dividir.");
      return null;
    }
    return { rows, col: part.left, texts };
  };
  /** As células à direita que a divisão cobriria, se já tiverem conteúdo. */
  const splitOverwrites = ({ rows, col }: { rows: number[]; col: number }, parts: readonly (readonly string[])[]): boolean =>
    rows.some((row, index) => parts[index]!.some((text, offset) => offset > 0 && text !== "" && cells.isFilled({ row, col: col + offset })));
  const splitColumn = ({ rows, col, texts }: { rows: number[]; col: number; texts: string[] }, separator: string): void => {
    const parts = splitTexts(texts, separator);
    if (run({ type: "writeTexts", sheet, at: { row: rows[0]!, col }, texts: parts, skipped })) onSelect(selectArea({ top: rows[0]!, bottom: rows.at(-1)!, left: col, right: col + parts[0]!.length - 1 }));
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
      case "deleteRow": {
        const { row, count } = tableRows(table);
        const first = table.area.top + 1 + row;
        const mergeKey = `excluir-${++mergeCount}`;
        // De baixo para cima, para as que faltam não mudarem de lugar.
        for (const { from, to } of groupLines(visibleRows({ ...area, top: first, bottom: first + count - 1 })).reverse()) {
          if (!act({ type: "deleteTableRows", ...ref, row: from - table.area.top - 1, count: to - from + 1 }, mergeKey)) return;
        }
        return;
      }
      case "insertColumn":
        return void act({ type: "insertTableColumn", ...ref, column: target.column });
      case "deleteColumn":
        return void act({ type: "deleteTableColumn", ...ref, column: target.column });
      case "toggleTotals":
        return void act({ type: "toggleTotals", ...ref });
    }
  };

  /** De onde tirar os dados de um gráfico: a seleção ou, com uma célula só, o que há em volta dela. */
  const dataArea = (): { area: Area; isExact: boolean } => {
    if (!oneCell) return { area: usedPart(area), isExact: true };
    return { area: table ? table.area : currentRegion(active, cells.isFilled), isExact: false };
  };
  const sourceCellAt = (position: Position) => {
    const cell = cells.at(position);
    return { value: cell?.value ?? null, isDate: momentParts(cell?.format) !== null };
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
  /** Células com o texto. Para substituir, vale o que se edita, e não o resultado de uma fórmula. */
  const search = (query: SearchQuery, onlyEditable: boolean): CompiledCell[] =>
    cells
      .within({ top: 1, left: 1, bottom: EXCEL.maxRows, right: EXCEL.maxColumns })
      .filter((cell) => cells.isShown(cell) && (onlyEditable ? matches(replaceableText(cell), query) : matches(shown(cell), query)));
  /** O valor de um total é calculado, então não há o que substituir nele. */
  const replaceableText = (cell: CompiledCell): string => {
    const found = targetAt(cell);
    return found?.kind === "summary" && found.part !== "label" ? "" : editTextAt(cell);
  };
  const goToNext = (found: readonly CompiledCell[], direction: 1 | -1): { index: number; total: number } => {
    if (found.length === 0) return { index: 0, total: 0 };
    const after = (cell: Position) => cell.row > active.row || (cell.row === active.row && cell.col > active.col);
    const before = (cell: Position) => cell.row < active.row || (cell.row === active.row && cell.col < active.col);
    const next = direction === 1 ? found.findIndex(after) : found.findLastIndex(before);
    const index = next >= 0 ? next : direction === 1 ? 0 : found.length - 1;
    onSelect(selectCell(found[index]!));
    return { index: index + 1, total: found.length };
  };
  const find = (query: SearchQuery, direction: 1 | -1, onlyEditable: boolean) => goToNext(search(query, onlyEditable), direction);

  /** Vai até a próxima célula com um erro de cálculo. */
  const nextError = (): void => {
    const errors = cells.within({ top: 1, left: 1, bottom: EXCEL.maxRows, right: EXCEL.maxColumns }).filter((cell) => isError(cell.value) && cells.isShown(cell));
    const { total, index } = goToNext(errors, 1);
    onInfo(total === 0 ? "Nenhuma fórmula desta aba está com erro." : `Erro ${index} de ${total}`);
  };

  // Regras

  const { validator } = preview.rules;
  const setConditionalFormats = (rules: ConditionalFormat[]) => act({ type: "setConditionalFormats", sheet, rules });
  const clearConditionalFormats = (whole: boolean): void => {
    const left = whole ? [] : clearRules(conditionalFormats, area);
    if (left.length === conditionalFormats.length && left.every((rule, index) => rule === conditionalFormats[index])) return onInfo(whole ? "Esta aba não tem regras de formatação." : "A seleção não tem regras de formatação.");
    if (setConditionalFormats(left)) onInfo("Regras de formatação retiradas. Ctrl+Z desfaz.");
  };

  const removeValidation = (rule: Validation, mergeKey?: string) => act({ type: "setValidation", sheet, area: readRange(rule.range)!, rule: null }, mergeKey);
  /** Aplica uma validação. `previous` é a que estava em edição, que sai de onde estava. */
  const setValidation = (rule: Validation, previous: Validation | null): boolean => {
    const mergeKey = `validar-${++mergeCount}`;
    if (previous && !removeValidation(previous, mergeKey)) return false;
    return act({ type: "setValidation", sheet, area: readRange(rule.range)!, rule }, mergeKey);
  };
  /** Escreve na célula uma opção da lista dela. */
  const pickOption = ({ value, format, text }: ListOption): void => {
    const isTyped = activeRule?.type === "list" && activeRule.values !== undefined;
    writeText(active, isTyped ? text : target ? toEditText(value, format ?? PLAIN) : toFreeEditText({ value, ...(format && { format }) }));
  };
  const activeRule = validator.ruleAt(active);
  /** Vai até a próxima célula com um valor que a validação dela não aceita. */
  const nextInvalid = (): void => {
    const invalid = cells.within({ top: 1, left: 1, bottom: EXCEL.maxRows, right: EXCEL.maxColumns }).filter((cell) => cells.isShown(cell) && !validator.isValid(cell));
    const { total, index } = goToNext(invalid, 1);
    onInfo(total === 0 ? "Todos os valores desta aba atendem às validações." : `Valor inválido ${index} de ${total}`);
  };

  /** O texto que, digitado na célula, dá este número. */
  const numberTextAt = (position: Position, value: number): string => {
    const found = targetAt(position);
    const owner = found && blocks[found.block]!;
    const plain = /e-/i.test(String(value)) ? Number(value.toFixed(12)) : value;
    if (found?.kind === "data" && owner?.type === "table") return toEditText(plain, owner.columns[found.column]!);
    const format = freeCells[formatArea(selectCell(position).area)]?.format;
    return toFreeEditText({ value: plain, ...(format && { format }) });
  };
  /** Procura o valor de uma célula que faz a fórmula de outra chegar à meta. Um texto explica por que não deu. */
  const findGoal = (formula: string, goal: number, input: string): GoalResult | string => {
    const read = (text: string): Position | null => {
      const found = readRange(text);
      return found && isSingle(found) ? { row: found.top, col: found.left } : null;
    };
    const [from, to] = [read(input), read(formula)];
    if (!to) return "Escreva o endereço da célula com a fórmula, como B5.";
    if (cells.at(to)?.formula === undefined) return `A célula ${formula.toUpperCase()} não tem uma fórmula.`;
    if (!from) return "Escreva o endereço da célula que vai mudar, como B2.";
    const start = cells.at(from);
    if (start?.formula !== undefined) return `A célula ${input.toUpperCase()} tem uma fórmula. Escolha uma com um número.`;
    if (start && start.value !== null && typeof start.value !== "number") return `A célula ${input.toUpperCase()} não tem um número.`;
    const deadline = performance.now() + MAX_SEEK_MS;
    const outputs = new Set<number>();
    const calculate = (value: number): number | null => {
      if (performance.now() > deadline) return null;
      const next = previewWorkbook(applyCommand(spec, { type: "writeTexts", sheet, at: from, texts: [[numberTextAt(from, value)]] }));
      const output = next.sheets[sheet]!.cells.find((cell) => cell.row === to.row && cell.col === to.col)?.value;
      if (typeof output !== "number") return null;
      outputs.add(output);
      return output;
    };
    try {
      const result = seekGoal(calculate, typeof start?.value === "number" ? start.value : 0, goal);
      if (!result) return "A fórmula não dá um número com o valor atual da célula.";
      return outputs.size === 1 && !result.isExact ? `O resultado de ${formula.toUpperCase()} não muda com o valor de ${input.toUpperCase()}.` : result;
    } catch (error) {
      if (error instanceof EditError) return error.message;
      throw error;
    }
  };
  const applyGoal = (input: string, { input: value }: GoalResult): boolean => {
    const { top: row, left: col } = readRange(input)!;
    if (!ready() || !writeText({ row, col }, numberTextAt({ row, col }, value))) return false;
    onSelect(selectCell({ row, col }));
    return true;
  };

  /** Grava as trocas em um passo só. Se alguma fórmula ficasse errada, nada muda. */
  const replaceCells = (found: readonly CompiledCell[], query: SearchQuery, replacement: string): boolean => {
    const names = spec.sheets.map(({ name }) => name);
    const entries = found.map((cell) => ({ at: { row: cell.row, col: cell.col }, text: replaceIn(replaceableText(cell), query, replacement) }));
    const broken = entries.find(({ text }) => checkFormula(text, names).error);
    if (broken) {
      onError(`A fórmula de ${formatArea(selectCell(broken.at).area)} ficaria com erro. Nada foi substituído.`);
      return false;
    }
    return act({ type: "replaceTexts", sheet, entries });
  };
  const replace = (query: SearchQuery, replacement: string): { index: number; total: number } => {
    const found = search(query, true);
    const current = found.find((cell) => cell.row === active.row && cell.col === active.col);
    if (!current || !replaceCells([current], query, replacement)) return goToNext(found, 1);
    const stillMatches = matches(replaceIn(replaceableText(current), query, replacement), query);
    return goToNext(stillMatches ? found : found.filter((cell) => cell !== current), 1);
  };
  const replaceAll = (query: SearchQuery, replacement: string): void => {
    const found = search(query, true);
    if (found.length === 0) return onInfo("Nenhuma célula com este texto.");
    if (replaceCells(found, query, replacement)) onInfo(`${found.length === 1 ? "1 célula alterada" : `${found.length.toLocaleString("pt-BR")} células alteradas`}. Ctrl+Z desfaz.`);
  };

  return {
    area,
    activePosition: active,
    sheetName: spec.sheets[sheet]!.name,
    sheetNames: spec.sheets.map(({ name }) => name),
    selectedRange: describeArea(area),
    conditionalFormats,
    setConditionalFormats,
    clearConditionalFormats,
    activeValidation: activeRule,
    /** As opções da célula ativa. `null` se ela não tiver uma lista. */
    activeOptions: () => validator.optionsAt(active),
    pickOption,
    setValidation,
    removeValidation,
    nextInvalid,
    seekGoal: findGoal,
    applyGoal,
    target,
    table,
    activeCell,
    editTextAt,
    writeText,
    writeAll,
    copy,
    paste,
    canPasteSpecial: copied !== null && !copied.cut,
    pasteSpecial,
    fill,
    fillDown,
    repeat,
    autoSum,
    insertFunction,
    clearContents: () => act({ type: "clearContents", sheet, area, skipped }),
    clearStyles: () => act({ type: "clearStyles", sheet, area, skipped }),
    clearAll: () => {
      const mergeKey = `limpar-${++mergeCount}`;
      act({ type: "clearStyles", sheet, area, skipped }, mergeKey);
      act({ type: "clearContents", sheet, area, skipped }, mergeKey);
      act({ type: "formatCells", sheet, area, format: null, skipped }, mergeKey);
    },
    styleCells,
    setBorders: (kind: BorderKind, line: BorderLine) => act({ type: "setBorders", sheet, area, kind, line, skipped }),
    formatCells,
    changeDecimals,
    resizeColumns,
    resizeRows,
    selectedLines,
    setHidden,
    isMerged,
    merge,
    unmerge,
    isFrozen: frozen.rows > 0 || frozen.cols > 0,
    freeze,
    insertLines,
    deleteLines,
    createTable,
    convertToRange,
    sort,
    sortSource,
    sortRows,
    filter,
    filterCriteria: criteria,
    /** A última linha do filtro que tem conteúdo. */
    lastFilteredRow: () => (filter ? filterData(filter.area).bottom : 0),
    toggleFilter,
    filterList,
    applyFilter,
    clearFilter: () => act({ type: "clearFilter", sheet }),
    filterByValue,
    transformText,
    toNumbers,
    splitSource,
    splitOverwrites,
    splitColumn,
    nextError,
    removeDuplicates,
    onTable,
    dataArea,
    sourceCellAt,
    goTo,
    find,
    replace,
    replaceAll,
    copyLooks,
    paintLooks,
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

/** O valor de uma célula, sem a fórmula. Datas voltam como o documento as guarda, e um erro, como o texto dele. */
function plainValue(cell: CompiledCell | undefined): FreeCell["value"] {
  if (!cell || cell.value === null) return undefined;
  if (isError(cell.value)) return cell.value.error;
  return (cell.format?.type === "date" && typeof cell.value === "number" && serialToDate(cell.value)) || cell.value;
}

/** Repete linhas de células até encher um retângulo. */
const tileRows = <T,>(lines: readonly (readonly T[])[], rows: number, cols: number): T[][] =>
  Array.from({ length: rows }, (_, row) => Array.from({ length: cols }, (_, col) => lines[row % lines.length]![col % lines[0]!.length]!));

function fromTyped(text: string): string {
  return fromPortugueseFormula(text.slice(1).trim());
}

const sizeOf = ({ top, left, bottom, right }: Area): [number, number] => [bottom - top + 1, right - left + 1];
const rowsOf = ({ top, bottom }: Area) => Array.from({ length: bottom - top + 1 }, (_, index) => top + index);
const colsOf = ({ left, right }: Area) => Array.from({ length: right - left + 1 }, (_, index) => left + index);
