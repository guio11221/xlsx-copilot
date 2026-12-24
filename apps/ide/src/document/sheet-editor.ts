import {
  adjustFormula,
  checkValue,
  columnLetter,
  dateToSerial,
  EXCEL,
  formatAddress,
  formatRange,
  groupLines,
  mapReferences,
  MAX_MERGED_CELLS,
  momentParts,
  momentToSerial,
  parseAddress,
  parseRange,
  placeBlocks,
  serialToDate,
  toNumberFormat,
  type Area,
  type Block,
  type Chart,
  type Column,
  type ConditionalFormat,
  type FreeCell,
  type NumericFormat,
  type Position,
  type PreviewBlock,
  type ReferenceChange,
  type RowValue,
  type SheetSpec,
  type TableBlock,
  type Validation,
} from "@xlsx-copilot/core";
import { findTarget } from "../grid/target.ts";
import { contains, covers, intersects } from "./areas.ts";
import { deleteBlock, tableIdOf } from "./blocks.ts";
import { mapChartRanges, moveChartAnchor } from "./charts.ts";
import { pickFormat, type ClipCell, type Look } from "./clip.ts";
import { EditError } from "./edit-error.ts";
import { parseFreeInput, parseInput } from "./input.ts";
import { keyFromHeader } from "./keys.ts";
import { deleteFromMerges, indexMerges, insertIntoMerges, moveArea, type Axis, type Span } from "./merges.ts";
import { clearRules, moveRules } from "./rules.ts";
import { bordersOf, isEmptyCell, mergeStyle, withBorders, withoutBorder, withStyle, type BorderKind, type BorderLine, type StyleChange } from "./style.ts";
import { editTable } from "./table.ts";
import { changeHidden, deleteFromFilter, insertIntoFilter, readFilter, readHidden, writeFilter, writeHidden, type Filter, type HiddenLines } from "./visibility.ts";

export type { Axis } from "./merges.ts";

/** Formatar uma linha ou coluna inteira vale até aqui, ou até onde houver conteúdo. */
const WHOLE_LINE_LIMIT = 100;

const COVERED = "Esse lugar está dentro de uma área mesclada. Desfaça a mesclagem ou escolha outras células.";

/** O teto do documento para cada aba. */
const MAX_RULES = 2000;
const TOO_MANY_RULES = "Uma aba pode ter até 2.000 regras. Apague as que não usa mais.";

/** Palavras de quem está escrevendo um total abaixo da tabela, e não outra linha dela. */
const LOOKS_LIKE_TOTAL = /^\s*(sub)?tota(l|is)|^\s*(soma|média|media)\b/i;

/**
 * Edita uma aba como uma folha só, escondendo de quem usa se cada célula é
 * livre ou pertence a uma tabela. Trabalha em uma cópia: o documento original
 * não muda, e uma edição que falha no meio não deixa nada pela metade.
 */
export class SheetEditor {
  readonly #sheet: SheetSpec;
  #cells: Record<string, FreeCell>;
  #widths: Record<string, number>;
  #heights: Record<string, number>;
  #merges: Area[];
  /** Busca por célula, refeita só quando a lista muda. */
  #mergeIndex: { merges: Area[]; at: (position: Position) => Area | undefined } | null = null;
  #frozen: { rows: number; cols: number };
  #hidden: HiddenLines;
  #filter: Filter | null;
  /** A tabela que o filtro cobre. Ele a acompanha quando ela ganha ou perde linhas. */
  #filteredTable: string | null;
  /** Linhas que o filtro esconde. As edições em várias células passam por cima delas. */
  readonly #skipped: ReadonlySet<number>;
  #charts: Chart[];
  #conditionalFormats: ConditionalFormat[];
  #validations: Validation[];
  #blocks: Block[];
  #placed: PreviewBlock[];
  /** Tabelas cujas linhas já foram copiadas e podem ser alteradas no lugar. */
  readonly #owned = new WeakSet<TableBlock>();
  /** Linhas ganhas no fim de cada tabela, para ajustar as fórmulas de uma vez. */
  readonly #growth = new Map<string, { area: Area; count: number }>();
  /** O que mudou de lugar, para as fórmulas das outras abas acompanharem. */
  readonly changes: ReferenceChange[] = [];

  constructor(sheet: SheetSpec, skipped: ReadonlySet<number> = new Set()) {
    this.#sheet = sheet;
    this.#skipped = skipped;
    this.#cells = { ...sheet.cells };
    this.#widths = { ...sheet.columnWidths };
    this.#heights = { ...sheet.rowHeights };
    this.#merges = (sheet.merges ?? []).flatMap((range) => parseRange(range) ?? []);
    this.#frozen = sheet.frozen ?? { rows: 0, cols: 0 };
    this.#charts = sheet.charts ?? [];
    this.#conditionalFormats = sheet.conditionalFormats ?? [];
    this.#validations = sheet.validations ?? [];
    this.#blocks = [...sheet.blocks];
    this.#placed = placeBlocks(sheet);
    this.#hidden = readHidden(sheet.hidden);
    this.#filter = readFilter(sheet.filter);
    this.#filteredTable = this.#tableAt(this.#filter?.area);
  }

  finish(): SheetSpec {
    for (const { area, count } of this.#growth.values()) {
      const across = { from: area.left, to: area.right };
      this.#adjustFormulas({ kind: "extend", firstRow: area.top + 1, lastRow: area.bottom, count, across });
    }
    const { cells = {}, columnWidths = {}, rowHeights = {}, merges = [], frozen = { rows: 0, cols: 0 }, charts = [], conditionalFormats = [], validations = [], hidden, filter, ...rest } = this.#sheet;
    const mergesNow = this.#merges.map(formatRange);
    const hiddenNow = writeHidden(this.#hidden);
    const filterNow = writeFilter(this.#followTable());
    // Devolver a mesma aba evita um passo vazio no desfazer.
    const unchanged =
      this.#blocks.length === rest.blocks.length &&
      this.#blocks.every((block, index) => block === rest.blocks[index]) &&
      sameEntries(this.#cells, cells) &&
      sameEntries(this.#widths, columnWidths) &&
      sameEntries(this.#heights, rowHeights) &&
      mergesNow.length === merges.length &&
      mergesNow.every((range, index) => range === merges[index]) &&
      sameEntries(this.#frozen, frozen) &&
      JSON.stringify([hiddenNow, filterNow]) === JSON.stringify([hidden, filter]) &&
      sameItems(this.#charts, charts) &&
      sameItems(this.#conditionalFormats, conditionalFormats) &&
      sameItems(this.#validations, validations);
    if (unchanged) return this.#sheet;
    return {
      ...rest,
      blocks: this.#blocks,
      ...(Object.keys(this.#cells).length > 0 && { cells: this.#cells }),
      ...(Object.keys(this.#widths).length > 0 && { columnWidths: this.#widths }),
      ...(Object.keys(this.#heights).length > 0 && { rowHeights: this.#heights }),
      ...(mergesNow.length > 0 && { merges: mergesNow }),
      ...((this.#frozen.rows > 0 || this.#frozen.cols > 0) && { frozen: this.#frozen }),
      ...(hiddenNow && { hidden: hiddenNow }),
      ...(filterNow && { filter: filterNow }),
      ...(this.#charts.length > 0 && { charts: this.#charts }),
      ...(this.#conditionalFormats.length > 0 && { conditionalFormats: this.#conditionalFormats }),
      ...(this.#validations.length > 0 && { validations: this.#validations }),
    };
  }

  // Conteúdo

  writeTexts(start: Position, texts: readonly (readonly string[])[]): void {
    const single = texts.length === 1 && texts[0]!.length === 1;
    this.#forEach(start, texts, (position, text) => this.#writeText(position, text, single));
  }

  replaceTexts(entries: readonly { at: Position; text: string }[]): void {
    for (const { at, text } of entries) this.#writeText(at, text, false);
  }

  /**
   * Grava células copiadas. Com `merges`, as áreas mescladas do trecho copiado,
   * contadas a partir do canto dele, tomam o lugar das que havia no destino.
   */
  writeClip(start: Position, cells: readonly (readonly ClipCell[])[], merges?: readonly Area[]): void {
    if (merges) {
      const target = { top: start.row, left: start.col, bottom: start.row + cells.length - 1, right: start.col + (cells[0]?.length ?? 1) - 1 };
      const hit = this.#merges.filter((merge) => intersects(merge, target));
      if (hit.some((merge) => !covers(target, merge))) throw new EditError("O destino pega só um pedaço de uma área mesclada. Escolha outro lugar ou desfaça a mesclagem.");
      this.#removeMerges(target);
      for (const merge of merges) this.#addMerge(moveArea(merge, start.row, start.col));
    }
    this.#forEach(start, cells, (position, clip) => {
      if (this.#isCovered(position)) {
        // Da célula escondida só se aproveita a borda, que aparece na ponta da área.
        if (clip.text !== "" || clip.cell.formula !== undefined) throw new EditError(COVERED);
        if (merges) this.#setCell(position, onlyBorders(clip.cell));
        return;
      }
      const target = this.#find(position);
      const grows = !target && clip.cell.formula === undefined && this.#growTable(position, clip.text);
      // Fora das tabelas, colar troca tudo, inclusive a aparência.
      if (target || grows) this.#writeText(position, clip.text.startsWith("=") ? `'${clip.text}` : clip.text, false);
      else {
        this.#growFilter(position, clip.text);
        this.#setCell(position, clip.cell);
      }
    });
  }

  /** Leva as fórmulas que apontavam para uma área recortada até o novo lugar dela. */
  followMove(area: Area, rows: number, cols: number): void {
    this.#adjustFormulas({ kind: "move", area, rows, cols });
  }

  /** Apaga o conteúdo e mantém a aparência, como a tecla Delete. */
  clearContents(area: Area): void {
    this.#editCellsIn(area, (cell) => withStyle({ ...(cell.format && cell.format.type !== "date" && { format: cell.format }) }, cell.style));
    const removed: string[] = [];
    for (const { index, areas } of this.#placed) {
      const block = this.#blocks[index]!;
      if (areas.every((part) => covers(area, part) && !this.#isSkippedIn(part))) removed.push(block.id);
      else if (block.type === "table") this.#clearRows(index, areas[0]!, area);
      else if (block.type === "summary" && areas.length === 2 && intersects(area, areas[0]!)) {
        const { label: _label, ...rest } = block;
        this.#blocks[index] = rest;
      }
    }
    for (const id of removed) this.#removeBlock(id);
  }

  clearStyles(area: Area): void {
    this.#removeMerges(area);
    this.#editCellsIn(area, (cell) => {
      const { style: _style, format, ...rest } = cell;
      // Sem o formato, uma data viraria um texto, e uma hora, um número. Elas ficam como estão.
      return momentParts(format) ? { ...rest, format } : rest;
    });
    this.#forEachColumnIn(area, (index, column) => {
      const table = this.#blocks[index] as TableBlock;
      const { style: _style, ...rest } = table.columns[column]!;
      this.#blocks[index] = { ...table, columns: table.columns.with(column, rest) };
    });
  }

  // Aparência

  style(area: Area, change: StyleChange): void {
    const limited = this.#limit(area);
    const wholeColumns: Area[] = [];
    // A coluna inteira de uma tabela guarda o estilo nela, para valer também
    // para as linhas que ainda vão ser criadas.
    this.#forEachColumnIn(limited, (index, column, part) => {
      const table = this.#blocks[index] as TableBlock;
      const { style, ...rest } = table.columns[column]!;
      const merged = mergeStyle(style, change);
      this.#blocks[index] = { ...table, columns: table.columns.with(column, merged ? { ...rest, style: merged } : rest) };
      wholeColumns.push(part);
    });
    this.#forEachPosition(limited, (position) => {
      const address = formatAddress(position);
      const cell = this.#cells[address];
      if (this.#isCovered(position)) return;
      const inColumn = wholeColumns.some((part) => contains(part, position));
      if (inColumn && !cell?.style) return;
      this.#setCell(position, withStyle(cell ?? {}, mergeStyle(cell?.style, change)));
    });
  }

  /** Troca toda a aparência pela copiada. O formato de número de uma tabela é da coluna, e por isso fica como está. */
  paintLooks(area: Area, looks: readonly (readonly Look[])[]): void {
    const limited = this.#limit(area);
    this.#forEachPosition(limited, (position) => {
      if (this.#isCovered(position)) return;
      const line = looks[(position.row - limited.top) % looks.length]!;
      const { style, format = null } = line[(position.col - limited.left) % line.length]!;
      const cell = this.#cells[formatAddress(position)] ?? {};
      this.#setCell(position, withStyle(this.#find(position) ? cell : withFormat(cell, format), style));
    });
  }

  /** Desenha ou apaga bordas. `line` é a espessura e a cor das que forem desenhadas. */
  setBorders(area: Area, kind: BorderKind, line: BorderLine = {}): void {
    const limited = this.#limit(area);
    const rows = span(limited.top, limited.bottom).filter((row) => !this.#skipped.has(row));
    const [top, bottom] = [rows[0], rows.at(-1)];
    if (top === undefined || bottom === undefined) return;
    const { left, right } = limited;
    this.#forEachPosition(limited, (position) => {
      const { row, col } = position;
      const cell = this.#cells[formatAddress(position)];
      const sides = bordersOf(kind, { top: row === top, bottom: row === bottom, left: col === left, right: col === right });
      if (sides.length === 0 && kind !== "none") return;
      const inBlock = this.#find(position) !== null;
      const change = kind === "none" ? { borders: inBlock ? [] : null, borderLines: null } : withBorders(cell?.style, sides, line);
      if (!cell && change.borders === null) return;
      this.#setCell(position, withStyle(cell ?? {}, mergeStyle(cell?.style, change)));
    });
    // A borda entre duas células pode ser de qualquer uma. A da vizinha cobriria a nova, ou continuaria lá depois de apagar.
    const edges = kind === "none" ? (["top", "right", "bottom", "left"] as const) : bordersOf(kind, { top: true, right: true, bottom: true, left: true });
    for (const edge of edges) {
      const vertical = edge === "top" || edge === "bottom";
      const at = { top: top - 1, bottom: bottom + 1, left: left - 1, right: right + 1 }[edge];
      const opposite = ({ top: "bottom", bottom: "top", left: "right", right: "left" } as const)[edge];
      for (const index of vertical ? span(left, right) : rows) {
        const position = vertical ? { row: at, col: index } : { row: index, col: at };
        const cell = this.#cells[formatAddress(position)];
        if (cell?.style?.borders?.includes(opposite)) this.#setCell(position, withStyle(cell, withoutBorder(cell.style, opposite, this.#find(position) !== null)));
      }
    }
  }

  /** Muda o formato de número. `null` é o formato Geral. */
  setFormat(area: Area, format: NumericFormat | null): void {
    const limited = this.#limit(area);
    const columns = new Set<string>();
    this.#forEachPosition(limited, (position) => {
      if (this.#isCovered(position)) return;
      const target = this.#find(position);
      if (!target) return this.#setCell(position, withFormat(this.#cells[formatAddress(position)] ?? {}, format));
      if (target.kind === "data") columns.add(`${target.block}:${target.column}`);
    });
    // O formato é da coluna: os valores dela têm todos o mesmo tipo.
    for (const id of columns) {
      const [block, column] = id.split(":").map(Number) as [number, number];
      this.#formatColumn(block, column, format);
    }
  }

  setColumnWidths(cols: readonly number[], width: number | null): void {
    for (const col of cols) {
      const letter = columnLetter(col);
      if (width === null) delete this.#widths[letter];
      else this.#widths[letter] = Math.min(Math.max(width, 1), 255);
    }
  }

  /** Altura em pontos. `null` volta a acompanhar o conteúdo. */
  setRowHeights(rows: readonly number[], height: number | null): void {
    for (const row of rows) {
      if (height === null) delete this.#heights[row];
      else this.#heights[row] = Math.min(Math.max(height, 1), 409);
    }
  }

  /** Quantas linhas e colunas ficam paradas ao rolar. */
  setFrozen(rows: number, cols: number): void {
    if (rows > 1000 || cols > 100) throw new EditError("Dá para congelar até 1.000 linhas e 100 colunas.");
    this.#frozen = { rows, cols };
  }

  /** Oculta uma faixa de linhas ou colunas, ou volta a mostrar as que houver nela. */
  setHidden(axis: Axis, lines: Span, hide: boolean): void {
    this.#hidden = { ...this.#hidden, [axis]: changeHidden(this.#hidden[axis], axis, lines, hide) };
  }

  /** Cria um filtro em volta de uma área, com os títulos na primeira linha, ou o tira. */
  setFilter(area: Area | null): void {
    this.#filter = area && { area, columns: new Map() };
    this.#filteredTable = this.#tableAt(area ?? undefined);
  }

  /** Escolhe o que uma coluna do filtro mostra. `null` volta a mostrar tudo. */
  filterColumn(col: number, texts: string[] | null): void {
    if (!this.#filter) return;
    const columns = new Map(this.#filter.columns);
    if (texts === null) columns.delete(col);
    else columns.set(col, texts);
    this.#filter = { ...this.#filter, columns };
  }

  clearFilter(): void {
    if (this.#filter) this.#filter = { ...this.#filter, columns: new Map() };
  }

  // Regras

  setConditionalFormats(rules: ConditionalFormat[]): void {
    if (rules.length > MAX_RULES) throw new EditError(TOO_MANY_RULES);
    this.#conditionalFormats = rules;
  }

  /** Troca a validação de uma área. `null` só tira a que houver. */
  setValidation(area: Area, rule: Validation | null): void {
    const others = clearRules(this.#validations, area);
    if (others.length >= MAX_RULES) throw new EditError(TOO_MANY_RULES);
    this.#validations = rule ? [...others, rule] : others;
  }

  // Mesclagem

  /** Junta as células em uma só. Fica o primeiro conteúdo encontrado, como no Excel. */
  mergeCells(area: Area, mode: "all" | "center" | "across"): void {
    if (mode === "across") {
      const { top, bottom } = this.#limit(area);
      // Uma área de várias linhas não caberia em cada uma delas.
      this.#removeMerges(area);
      for (let row = top; row <= bottom; row++) this.mergeCells({ ...area, top: row, bottom: row }, "all");
      return;
    }
    if (area.top === area.bottom && area.left === area.right) throw new EditError("Selecione mais de uma célula para mesclar.");
    const start = { row: area.top, col: area.left };
    for (const { index, areas } of this.#placed) {
      if (this.#blocks[index]!.type !== "table" && areas.some((part) => intersects(part, area) && (part.top !== area.top || part.left !== area.left))) {
        throw new EditError("Há um título ou um total no meio da seleção. Comece a seleção por ele.");
      }
    }
    this.#removeMerges(area);
    this.#addMerge(area);

    const own = this.#cells[formatAddress(start)] ?? {};
    let kept = own;
    this.#forEachPosition(area, (position) => {
      const cell = this.#cells[formatAddress(position)];
      if (!cell) return;
      if (hasNoContent(kept) && !hasNoContent(cell) && !this.#find(start)) kept = cell;
      this.#setCell(position, onlyBorders(cell));
    });
    this.#setCell(start, withStyle(kept, mergeStyle(own.style ?? kept.style, mode === "center" ? { align: "center" } : {})));
  }

  unmergeCells(area: Area): void {
    this.#removeMerges(area);
  }

  // Linhas e colunas da aba

  insertLines(axis: Axis, at: number, count: number): void {
    const end = axis === "row" ? "bottom" : "right";
    const start = axis === "row" ? "top" : "left";
    const before = this.#placed;
    for (const { index, areas } of before) {
      const area = areas[0]!;
      const block = this.#blocks[index]!;
      if (block.type === "table" && area[start] < at && at <= area[end]) {
        if (axis === "row") this.#insertEmptyRows(index, at - area.top - 1, count);
        else this.#insertEmptyColumns(index, at - area.left, count);
      }
    }
    if (axis === "row") {
      // Um bloco posicionado abaixo de outro só desce se o espaço entre eles crescer.
      for (const { index, areas } of before) {
        const block = this.#blocks[index]!;
        const above = this.#bottomOfParent(block, before);
        if (above !== null && above < at && at <= areas[0]!.top) this.#blocks[index] = { ...block, gap: Math.min((block.gap ?? 0) + count, 1000) };
      }
    }
    this.#shift(axis, at, count, undefined, before);
  }

  deleteLines(axis: Axis, at: number, count: number): void {
    if (axis === "row" && this.#isSkippedIn({ top: at, bottom: at + count - 1, left: 1, right: 1 })) {
      // De baixo para cima, para as que faltam não mudarem de lugar.
      const runs = groupLines(span(at, at + count - 1).filter((row) => !this.#skipped.has(row)));
      for (const { from, to } of runs.reverse()) this.#deleteLines(axis, from, to - from + 1);
    } else this.#deleteLines(axis, at, count);
  }

  #deleteLines(axis: Axis, at: number, count: number): void {
    const last = at + count - 1;
    const end = axis === "row" ? "bottom" : "right";
    const start = axis === "row" ? "top" : "left";
    const before = this.#placed;
    const removed: string[] = [];

    for (const { index, areas } of before) {
      const block = this.#blocks[index]!;
      if (areas.every((area) => area[start] >= at && area[end] <= last)) {
        removed.push(block.id);
        continue;
      }
      if (block.type === "table") {
        const area = areas[0]!;
        const from = Math.max(area[start], at);
        const to = Math.min(area[end], last);
        if (from <= to && axis === "row") this.#cutRows(index, from - area.top - 1, to - from + 1);
        if (from <= to && axis === "col") this.#cutColumns(index, from - area.left, to - from + 1);
      } else if (axis === "col" && areas.some((area) => area.left >= at && area.left <= last)) {
        // Resumo com o rótulo ou o valor em uma coluna excluída.
        removed.push(block.id);
      }
      const above = this.#bottomOfParent(block, before);
      if (axis === "row" && above !== null) {
        const lost = Math.min(last, areas[0]!.top - 1) - Math.max(at, above + 1) + 1;
        if (lost > 0) this.#blocks[index] = { ...this.#blocks[index]!, gap: Math.max((block.gap ?? 0) - lost, 0) };
      }
    }

    this.#cells = Object.fromEntries(
      Object.entries(this.#cells).flatMap(([address, cell]) => {
        const position = parseAddress(address)!;
        if (position[axis] >= at && position[axis] <= last) return [];
        return [[position[axis] > last ? formatAddress({ ...position, [axis]: position[axis] - count }) : address, cell]];
      }),
    );
    this.#merges = deleteFromMerges(this.#merges, axis, at, count);
    this.#filter = deleteFromFilter(this.#filter, axis, at, count);
    this.#moveSizes(axis, (index) => (index < at ? index : index > last ? index - count : null));
    const frozen = axis === "row" ? "rows" : "cols";
    const lost = Math.min(last, this.#frozen[frozen]) - at + 1;
    if (lost > 0) this.#frozen = { ...this.#frozen, [frozen]: this.#frozen[frozen] - lost };
    this.#charts = this.#charts.map((chart) => moveChartAnchor(chart, axis, at, -count));
    for (const { index, areas } of before) {
      const block = this.#blocks[index]!;
      const origin = areas[0]![start];
      if (block.at !== undefined && origin > at) this.#moveBlock(index, axis, Math.max(at, origin - count) - origin);
    }
    this.#adjustFormulas({ kind: "delete", axis, at, count });
    for (const id of removed) this.#removeBlock(id);
    this.#placeAgain();
  }

  // Tabelas

  insertTableRows(index: number, row: number, count: number): void {
    const { table, area } = this.#table(index);
    if (table.rows.length === 0) this.#blocks[index] = { ...table, rows: [{}] };
    const at = area.top + 1 + row;
    const across = { from: area.left, to: area.right };
    const atEnd = at === area.bottom + 1;
    this.#insertEmptyRows(index, row, count);
    this.#shift("row", at, count, across, this.#placed);
    if (atEnd) this.#adjustFormulas({ kind: "extend", firstRow: area.top + 1, lastRow: area.bottom, count, across });
  }

  deleteTableRows(index: number, row: number, count: number): void {
    const { table, area } = this.#table(index);
    const available = Math.min(count, table.rows.length - row);
    if (available <= 0) return;
    const at = area.top + 1 + row;
    const across = { from: area.left, to: area.right };
    if (available === table.rows.length) {
      // Uma tabela tem sempre ao menos uma linha, mesmo que vazia.
      if (table.rows.length > 1) this.deleteTableRows(index, 1, table.rows.length - 1);
      this.#blocks[index] = { ...(this.#blocks[index] as TableBlock), rows: [{}] };
      return;
    }
    this.#cutRows(index, row, available);
    this.#removeAndShift("row", at, available, across);
  }

  insertTableColumn(index: number, column: number): void {
    const { area } = this.#table(index);
    this.#insertEmptyColumns(index, column, 1);
    this.#shift("col", area.left + column, 1, { from: area.top, to: area.bottom }, this.#placed, index);
  }

  deleteTableColumn(index: number, column: number): void {
    const { table, area } = this.#table(index);
    if (table.columns.length === 1) return this.#removeBlock(table.id);
    this.#cutColumns(index, column, 1);
    this.#removeAndShift("col", area.left + column, 1, { from: area.top, to: area.bottom });
  }

  moveTableColumn(index: number, column: number, to: number): void {
    const { table, area } = this.#table(index);
    this.#blocks[index] = editTable(table, { type: "moveColumn", sheet: 0, block: index, column, to });
    // A aparência de cada célula acompanha a coluna dela.
    const order = table.columns.map((_, position) => position).toSpliced(column, 1).toSpliced(to, 0, column);
    if (this.#filter && this.#filteredTable === table.id) {
      this.#filter = { ...this.#filter, columns: new Map([...this.#filter.columns].map(([col, texts]) => [area.left + order.indexOf(col - area.left), texts])) };
    }
    this.#cells = Object.fromEntries(
      Object.entries(this.#cells).map(([address, cell]) => {
        const position = parseAddress(address)!;
        return [contains(area, position) ? formatAddress({ ...position, col: area.left + order.indexOf(position.col - area.left) }) : address, cell];
      }),
    );
  }

  /** Muda a ordem das linhas. `order` diz, para cada posição, qual linha vai para ela. */
  reorderTableRows(index: number, order: readonly number[]): void {
    const { table, area } = this.#table(index);
    this.#blocks[index] = { ...table, rows: order.map((row) => table.rows[row] ?? {}) };
    const destination = new Map(order.map((row, position) => [row, position]));
    const data = { ...area, top: area.top + 1 };
    this.#cells = Object.fromEntries(
      Object.entries(this.#cells).map(([address, cell]) => {
        const position = parseAddress(address)!;
        if (!contains(data, position)) return [address, cell];
        const row = position.row - data.top;
        return [formatAddress({ ...position, row: data.top + (destination.get(row) ?? row) }), cell];
      }),
    );
  }

  /** Transforma um intervalo em tabela, descobrindo o tipo de cada coluna pelos valores. */
  createTable(area: Area): void {
    if (this.#placed.some(({ areas }) => areas.some((part) => intersects(part, area)))) {
      throw new EditError("A seleção já contém uma tabela. Escolha outras células.");
    }
    if (this.#merges.some((merge) => intersects(merge, area))) throw new EditError("A seleção tem células mescladas. Desfaça a mesclagem para criar a tabela.");
    const cellAt = (row: number, col: number) => this.#cells[formatAddress({ row, col })];
    const cols = span(area.left, area.right);
    const firstRow = cols.map((col) => cellAt(area.top, col));
    const isBlank = cols.every((col) => span(area.top, area.bottom).every((row) => hasNoContent(cellAt(row, col))));
    const hasHeader = isBlank || firstRow.some((cell) => typeof cell?.value === "string");
    let top = area.top;
    if (!hasHeader) {
      // Os títulos precisam de uma linha própria, que empurra os dados.
      this.#shift("row", area.top, 1, { from: area.left, to: area.right }, this.#placed);
      top++;
    }
    const bottom = hasHeader ? area.bottom : area.bottom + 1;
    const dataRows = span(hasHeader ? top + 1 : top, bottom);

    const keys: string[] = [];
    const headers = cols.map((col, position) => {
      const cell = hasHeader ? cellAt(area.top, col) : undefined;
      const { value } = cell ?? {};
      return value === undefined ? `Coluna ${position + 1}` : String(value);
    });
    for (const header of headers) keys.push(keyFromHeader(header, keys));

    const rows: TableBlock["rows"] = dataRows.map(() => ({}));
    const columns = cols.map((col, position): Column => {
      const base = { key: keys[position]!, header: headers[position]! };
      const cells = dataRows.map((row) => cellAt(row, col));
      const formula = commonFormula(cells, dataRows, area.left, keys);
      const format = cells.find((cell) => cell?.format)?.format;
      if (formula !== null) return { ...base, type: "formula", formula, ...(format && { format }) };
      if (cells.some((cell) => cell?.formula !== undefined)) {
        throw new EditError(`A coluna "${base.header}" mistura fórmulas diferentes. Em uma tabela, a fórmula é a mesma na coluna toda.`);
      }
      const column = inferColumn(base, cells);
      cells.forEach((cell, index) => {
        const value = cell?.value;
        if (value !== undefined && value !== "") rows[index]![base.key] = column.type === "text" ? String(value) : value;
      });
      return column;
    });
    while (rows.length > 1 && Object.keys(rows.at(-1)!).length === 0 && isBlank === false) rows.pop();

    this.#editCellsIn({ ...area, bottom }, () => ({}));
    const taken = new Set(this.#blocks.map(({ id }) => id));
    let number = 1;
    while (taken.has(`tabela${number}`)) number++;
    this.#blocks.push({ id: `tabela${number}`, type: "table", at: formatAddress({ row: area.top, col: area.left }), columns, rows });
    this.#placeAgain();
  }

  /** Desfaz a tabela e deixa no lugar as células que ela mostrava. */
  convertToRange(index: number, cells: readonly (Position & ClipCell & { header: boolean })[]): void {
    const { id } = this.#blocks[index]!;
    // O filtro continua, agora sobre as células soltas.
    this.#filter = this.#followTable();
    if (this.#filteredTable === id) this.#filteredTable = null;
    this.#removeBlock(id);
    for (const { row, col, cell, header } of cells) {
      const style = header ? { bold: true, fill: "#1F4E78", color: "#FFFFFF", ...cell.style } : cell.style;
      this.#setCell({ row, col }, withStyle(cell, style));
    }
  }

  /** Mostra ou esconde a linha de totais. */
  toggleTotals(index: number): void {
    const { table, area } = this.#table(index);
    const summaries = this.#blocks.filter((block) => block.type === "summary" && tableIdOf(block) === table.id);
    if (summaries.length > 0) {
      const rows = new Set(this.#placed.filter(({ index }) => summaries.includes(this.#blocks[index]!)).flatMap(({ areas }) => areas.map(({ top }) => top)));
      for (const { id } of summaries) this.#removeBlock(id);
      for (const row of [...rows].sort((a, b) => b - a)) this.#removeAndShift("row", row, 1, { from: area.left, to: area.right });
      return;
    }
    const numeric = table.columns.filter(isWorthAdding);
    const totals = numeric.length > 0 ? numeric : [table.columns.at(-1)!];
    this.#shift("row", area.bottom + 1, 1, { from: area.left, to: area.right }, this.#placed);
    const hasLabelSpace = totals[0] !== table.columns[0];
    totals.forEach((column, position) => {
      this.#blocks.push({
        id: this.#freeId("total"),
        type: "summary",
        below: table.id,
        table: table.id,
        column: column.key,
        fn: numeric.length > 0 ? "sum" : "count",
        ...(position === 0 && hasLabelSpace && { label: "Total" }),
      });
    });
    this.#placeAgain();
  }

  // Apoio

  #writeText(position: Position, text: string, single: boolean): void {
    if (this.#isCovered(position)) {
      if (text === "") return;
      throw new EditError(COVERED);
    }
    this.#writeVisible(position, text, single);
    // Uma quebra digitada com Alt+Enter só aparece com a quebra de texto ligada.
    if (!text.includes("\n") || this.#cells[formatAddress(position)]?.style?.wrap !== undefined) return;
    const cell = this.#cells[formatAddress(position)] ?? {};
    if (typeof cell.value === "string" || this.#find(position)) this.#setCell(position, withStyle(cell, mergeStyle(cell.style, { wrap: true })));
  }

  #writeVisible(position: Position, text: string, single: boolean): void {
    let target = this.#find(position);
    if (!target && (this.#growTable(position, text) || this.#widenTable(position, text))) target = this.#find(position);
    if (!target) {
      this.#growFilter(position, text);
      return this.#setCell(position, parseFreeInput(text, this.#cells[formatAddress(position)]));
    }

    const block = this.#blocks[target.block]!;
    if (block.type === "text") {
      this.#blocks[target.block] = { ...block, text };
    } else if (block.type === "summary") {
      if (target.kind === "summary" && target.part === "label") {
        const { label: _label, ...rest } = block;
        this.#blocks[target.block] = text ? { ...rest, label: text } : rest;
      } else if (single) {
        throw new EditError("Este total é calculado. Para mudar o cálculo, use as propriedades na guia Tabela.");
      }
    } else if (target.kind === "header") {
      this.#editTableHeader(target.block, target.column, text);
    } else if (target.kind === "data") {
      this.#writeTableCell(target.block, target.row, target.column, position, text, single);
    }
  }

  #writeTableCell(index: number, row: number, column: number, position: Position, text: string, single: boolean): void {
    const table = this.#blocks[index] as TableBlock;
    const definition = table.columns[column]!;
    if (text.startsWith("=") && text.length > 1) return this.#setColumnFormula(index, column, row, position, text);
    if (definition.type === "formula") {
      // Ao colar várias células, as calculadas são só puladas.
      if (!single) return;
      throw new EditError("Esta coluna é calculada por uma fórmula. Comece com = para mudar a fórmula da coluna.");
    }
    this.#chooseType(index, column, text);
    const { type } = (this.#blocks[index] as TableBlock).columns[column]!;
    if (type !== definition.type) return this.#writeTableCell(index, row, column, position, text, single);
    this.#setRowValue(index, row, definition.key, parseInput(text.replace(/^'/, ""), definition));
  }

  /** Uma fórmula digitada em uma tabela vale para a coluna toda, como no Excel. */
  #setColumnFormula(index: number, column: number, row: number, position: Position, text: string): void {
    const { table, area } = this.#table(index);
    const definition = table.columns[column]!;
    const { formula = "" } = parseFreeInput(text, undefined);
    const converted = toColumnFormula(formula, position.row, area, table.columns.map(({ key }) => key));
    if (converted === null) {
      throw new EditError("Em uma tabela, a fórmula vale para a coluna toda e só pode usar células da mesma linha. Para outras contas, use uma célula fora dela.");
    }
    let next = table;
    if (definition.type !== "formula") {
      const others = table.rows.some((values, other) => other !== row && values[definition.key] !== undefined);
      if (others) throw new EditError("Esta coluna já tem valores digitados. Apague-os antes de usar uma fórmula, que vale para a coluna toda.");
      const format = isNumeric(definition) ? pickFormat(definition) : null;
      next = editTable(table, { type: "setColumnType", sheet: 0, block: index, column, columnType: "formula" });
      next = editTable(next, { type: "setFormat", sheet: 0, block: index, column, format });
    }
    this.#blocks[index] = editTable(next, { type: "setFormula", sheet: 0, block: index, column, formula: converted });
  }

  #editTableHeader(index: number, column: number, header: string): void {
    const table = this.#blocks[index] as TableBlock;
    const edited = editTable(table, { type: "setHeader", sheet: 0, block: index, column, header });
    this.#blocks[index] = edited;
    this.#renameInSummaries(table.id, table.columns[column]!.key, edited.columns[column]!.key);
  }

  #renameInSummaries(table: string, from: string, to: string): void {
    this.#blocks = this.#blocks.map((block) =>
      block.type === "summary" && tableIdOf(block) === table && block.column === from ? { ...block, column: to } : block,
    );
  }

  /**
   * Digitar logo abaixo de uma tabela cria uma linha nela. Só se a linha estiver
   * livre e o valor servir para a coluna: um total ou uma observação ficam fora.
   */
  #growTable(position: Position, text: string): boolean {
    if (text.trim() === "" || text.startsWith("=") || LOOKS_LIKE_TOTAL.test(text)) return false;
    for (const { index, areas } of this.#placed) {
      const block = this.#blocks[index]!;
      const area = areas[0]!;
      if (block.type !== "table" || position.row !== area.bottom + 1 || position.col < area.left || position.col > area.right) continue;
      const column = block.columns[position.col - area.left]!;
      if (column.type === "formula" || checkValue(column, parseInput(text, column))) return false;
      const line = { top: position.row, bottom: position.row, left: area.left, right: area.right };
      if (this.#placed.some(({ areas }) => areas.some((part) => intersects(part, line)))) return false;
      if (this.#merges.some((merge) => intersects(merge, line))) return false;
      if (span(area.left, area.right).some((col) => !hasNoContent(this.#cells[formatAddress({ row: position.row, col })]))) return false;

      if (this.#blocks.some(({ below }) => below === block.id)) {
        // Algo vai descer junto com a tabela, então o que está abaixo também desce.
        this.insertTableRows(index, block.rows.length, 1);
        return true;
      }
      const growth = this.#growth.get(block.id) ?? { area, count: 0 };
      this.#growth.set(block.id, { area: growth.area, count: growth.count + 1 });
      this.#ownRows(index).push({});
      this.#placeAgain();
      return true;
    }
    return false;
  }

  /** Como nas tabelas, o que se escreve logo abaixo de um filtro passa a fazer parte dele. */
  #growFilter({ row, col }: Position, text: string): void {
    if (!this.#filter || this.#filteredTable !== null || text.trim() === "" || LOOKS_LIKE_TOTAL.test(text)) return;
    const { area } = this.#filter;
    if (row === area.bottom + 1 && col >= area.left && col <= area.right) this.#filter = { ...this.#filter, area: { ...area, bottom: row } };
  }

  /** O filtro com a área atual da tabela dele. Se ela foi excluída, ele vai junto. */
  #followTable(): Filter | null {
    if (!this.#filter || this.#filteredTable === null) return this.#filter;
    const index = this.#blocks.findIndex(({ id }) => id === this.#filteredTable);
    const area = this.#placed.find((placed) => placed.index === index)?.areas[0];
    return area ? { ...this.#filter, area } : null;
  }

  #tableAt(area: Area | undefined): string | null {
    const found = area && this.#placed.find(({ index, areas: [own] }) => this.#blocks[index]!.type === "table" && covers(own!, area) && covers(area, own!));
    return found ? this.#blocks[found.index]!.id : null;
  }

  #isSkippedIn({ top, bottom }: Area): boolean {
    if (this.#skipped.size === 0) return false;
    if (bottom - top > this.#skipped.size) return [...this.#skipped].some((row) => row >= top && row <= bottom);
    return span(top, bottom).some((row) => this.#skipped.has(row));
  }

  /** Digitar um título logo à direita dos títulos de uma tabela cria uma coluna nela. */
  #widenTable(position: Position, text: string): boolean {
    if (text.trim() === "" || text.startsWith("=")) return false;
    const placed = this.#placed.find(({ index, areas: [area] }) => this.#blocks[index]!.type === "table" && area!.top === position.row && area!.right + 1 === position.col);
    if (!placed) return false;
    const { top, bottom } = placed.areas[0]!;
    const line = { top, bottom, left: position.col, right: position.col };
    if (this.#placed.some(({ areas }) => areas.some((part) => intersects(part, line)))) return false;
    if (this.#merges.some((merge) => intersects(merge, line))) return false;
    if (span(top, bottom).some((row) => !hasNoContent(this.#cells[formatAddress({ row, col: position.col })]))) return false;
    this.#insertEmptyColumns(placed.index, position.col - placed.areas[0]!.left, 1);
    this.#placeAgain();
    return true;
  }

  /**
   * O primeiro valor de uma coluna de texto ainda vazia define o tipo dela.
   * Assim, digitar números em uma coluna nova não cria textos que não somam.
   */
  #chooseType(index: number, column: number, text: string): void {
    const table = this.#blocks[index] as TableBlock;
    const { type, key } = table.columns[column]!;
    if (type !== "text" || table.rows.some((row) => row[key] !== undefined)) return;
    const { value, format } = parseFreeInput(text, undefined);
    if (format) this.#formatColumn(index, column, format);
    else if (typeof value === "number") this.#formatColumn(index, column, { type: "number" });
    else if (typeof value === "boolean") this.#blocks[index] = editTable(table, { type: "setColumnType", sheet: 0, block: index, column, columnType: "boolean" });
  }

  #formatColumn(index: number, column: number, format: NumericFormat | null): void {
    const table = this.#blocks[index] as TableBlock;
    const definition = table.columns[column]!;
    const at = { sheet: 0, block: index, column };
    if (definition.type === "formula") {
      this.#blocks[index] = editTable(table, { type: "setFormat", ...at, format });
      return;
    }
    // Texto e lógico já são "Geral": não há formato de número a tirar.
    if (!format && !isNumeric(definition)) return;
    const wanted: NumericFormat = format ?? { type: "number" };
    let next = editTable(table, { type: "setColumnType", ...at, columnType: wanted.type });
    next = editTable(next, { type: "setFormat", ...at, format: wanted });
    const changed = next.columns[column]!;
    if (next.rows.some((row) => row[changed.key] !== undefined && checkValue(changed, row[changed.key]!) !== null)) {
      throw new EditError(`A coluna "${definition.header}" tem valores que não combinam com este formato.`);
    }
    this.#blocks[index] = next;
  }

  #clearRows(index: number, table: Area, area: Area): void {
    if (!intersects(table, area)) return;
    const { columns } = this.#blocks[index] as TableBlock;
    const rows = this.#ownRows(index);
    const keys = columns.filter((_, position) => table.left + position >= area.left && table.left + position <= area.right).map(({ key }) => key);
    for (let row = Math.max(area.top - table.top - 1, 0); row <= Math.min(area.bottom - table.top - 1, rows.length - 1); row++) {
      if (this.#skipped.has(table.top + 1 + row)) continue;
      rows[row] = Object.fromEntries(Object.entries(rows[row]!).filter(([key]) => !keys.includes(key)));
    }
  }

  #insertEmptyRows(index: number, row: number, count: number): void {
    const table = this.#blocks[index] as TableBlock;
    // `row` pode passar das linhas gravadas quando a tabela mostra uma vazia.
    const rows = [...table.rows];
    while (rows.length < row) rows.push({});
    this.#blocks[index] = { ...table, rows: rows.toSpliced(row, 0, ...Array.from({ length: count }, () => ({}))) };
  }

  #insertEmptyColumns(index: number, column: number, count: number): void {
    for (let added = 0; added < count; added++) {
      this.#blocks[index] = editTable(this.#blocks[index] as TableBlock, { type: "addColumn", sheet: 0, block: index, column });
    }
  }

  #cutRows(index: number, row: number, count: number): void {
    if (row < 0) throw new EditError("O título da tabela não pode ser excluído sozinho. Selecione a tabela inteira.");
    const table = this.#blocks[index] as TableBlock;
    if (count >= Math.max(table.rows.length, 1)) throw new EditError("A tabela ficaria sem linhas. Selecione também o título para excluir a tabela.");
    this.#blocks[index] = { ...table, rows: table.rows.toSpliced(row, count) };
  }

  #cutColumns(index: number, column: number, count: number): void {
    const { id } = this.#blocks[index]!;
    for (let removed = 0; removed < count; removed++) {
      const at = this.#blocks.findIndex((block) => block.id === id);
      const table = this.#blocks[at] as TableBlock;
      const { key } = table.columns[column]!;
      this.#blocks[at] = editTable(table, { type: "removeColumn", sheet: 0, block: at, column });
      // Um total sem a coluna dele não teria o que calcular.
      for (const block of this.#blocks) {
        if (block.type === "summary" && tableIdOf(block) === id && block.column === key) this.#pending.push(block.id);
      }
    }
    for (const summary of this.#pending.splice(0)) this.#blocks = deleteBlock(this.#blocks, this.#blocks.findIndex((block) => block.id === summary));
  }
  readonly #pending: string[] = [];

  #removeBlock(id: string): void {
    const index = this.#blocks.findIndex((block) => block.id === id);
    // Um total pode já ter saído junto com a tabela.
    if (index < 0) return;
    this.#blocks = deleteBlock(this.#blocks, index);
    this.#placeAgain();
  }

  /** Remove as células de uma faixa e puxa para cima, ou para a esquerda, o que vinha depois. */
  #removeAndShift(axis: Axis, at: number, count: number, across: Span): void {
    const other = axis === "row" ? "col" : "row";
    const last = at + count - 1;
    this.#cells = Object.fromEntries(
      Object.entries(this.#cells).flatMap(([address, cell]) => {
        const position = parseAddress(address)!;
        if (position[other] < across.from || position[other] > across.to || position[axis] < at) return [[address, cell]];
        return position[axis] <= last ? [] : [[formatAddress({ ...position, [axis]: position[axis] - count }), cell]];
      }),
    );
    this.#merges = deleteFromMerges(this.#merges, axis, at, count, across);
    this.#filter = deleteFromFilter(this.#filter, axis, at, count, across);
    this.#moveFixedBlocks(axis, last + 1, -count, across, this.#placed);
    this.#adjustFormulas({ kind: "delete", axis, at, count, across });
    this.#placeAgain();
  }

  /** Empurra tudo a partir de `at`. Com `across`, só o que estiver naquela faixa. */
  #shift(axis: Axis, at: number, count: number, across: Span | undefined, placed: PreviewBlock[], except?: number): void {
    const other = axis === "row" ? "col" : "row";
    const limit = axis === "row" ? EXCEL.maxRows : EXCEL.maxColumns;
    this.#cells = Object.fromEntries(
      Object.entries(this.#cells).map(([address, cell]) => {
        const position = parseAddress(address)!;
        if (position[axis] < at || (across && (position[other] < across.from || position[other] > across.to))) return [address, cell];
        if (position[axis] + count > limit) throw new EditError("Não há espaço: o conteúdo passaria do fim da planilha.");
        return [formatAddress({ ...position, [axis]: position[axis] + count }), cell];
      }),
    );
    this.#merges = insertIntoMerges(this.#merges, axis, at, count, limit, across);
    this.#filter = insertIntoFilter(this.#filter, axis, at, count, across);
    if (!across) {
      this.#charts = this.#charts.map((chart) => moveChartAnchor(chart, axis, at, count));
      this.#moveSizes(axis, (index) => (index < at ? index : index + count));
      const frozen = axis === "row" ? "rows" : "cols";
      const max = axis === "row" ? 1000 : 100;
      if (at <= this.#frozen[frozen]) this.#frozen = { ...this.#frozen, [frozen]: Math.min(this.#frozen[frozen] + count, max) };
    }
    this.#moveFixedBlocks(axis, at, count, across, placed, except);
    this.#adjustFormulas({ kind: "insert", axis, at, count, ...(across && { across }) });
    this.#placeAgain();
  }

  #moveFixedBlocks(axis: Axis, at: number, count: number, across: Span | undefined, placed: PreviewBlock[], except?: number): void {
    const [start, near, far] = axis === "row" ? (["top", "left", "right"] as const) : (["left", "top", "bottom"] as const);
    for (const { index, areas } of placed) {
      const area = areas[0]!;
      if (index === except || this.#blocks[index]?.at === undefined || area[start] < at) continue;
      if (across && (area[far] < across.from || area[near] > across.to)) continue;
      this.#moveBlock(index, axis, count);
    }
  }

  #moveBlock(index: number, axis: Axis, count: number): void {
    const block = this.#blocks[index]!;
    const position = parseAddress(block.at!)!;
    this.#blocks[index] = { ...block, at: formatAddress({ ...position, [axis]: position[axis] + count }) };
  }

  /** Leva as larguras ou as alturas escolhidas, e o que está oculto, junto com as colunas ou linhas. */
  #moveSizes(axis: Axis, move: (index: number) => number | null): void {
    const max = axis === "row" ? EXCEL.maxRows : EXCEL.maxColumns;
    const hidden = [...this.#hidden[axis]].map(move).filter((line) => line !== null && line <= max);
    this.#hidden = { ...this.#hidden, [axis]: new Set(hidden) };
    if (axis === "row") {
      this.#heights = Object.fromEntries(
        Object.entries(this.#heights).flatMap(([line, height]) => {
          const row = move(Number(line));
          return row === null || row > EXCEL.maxRows ? [] : [[row, height]];
        }),
      );
      return;
    }
    this.#widths = Object.fromEntries(
      Object.entries(this.#widths).flatMap(([letter, width]) => {
        const col = move(parseAddress(`${letter}1`)!.col);
        return col === null || col > EXCEL.maxColumns ? [] : [[columnLetter(col), width]];
      }),
    );
  }

  /** Diz se a célula está escondida por uma área mesclada. */
  #isCovered(position: Position): boolean {
    if (this.#mergeIndex?.merges !== this.#merges) this.#mergeIndex = { merges: this.#merges, at: indexMerges(this.#merges) };
    const merge = this.#mergeIndex.at(position);
    return merge !== undefined && (merge.top !== position.row || merge.left !== position.col);
  }

  #removeMerges(area: Area): void {
    if (this.#merges.some((merge) => intersects(merge, area))) this.#merges = this.#merges.filter((merge) => !intersects(merge, area));
  }

  #addMerge(area: Area): void {
    if (area.bottom > EXCEL.maxRows || area.right > EXCEL.maxColumns) throw new EditError("Não há espaço: uma área mesclada passaria do fim da planilha.");
    const total = [...this.#merges, area].reduce((sum, { top, left, bottom, right }) => sum + (bottom - top + 1) * (right - left + 1), 0);
    if (total > MAX_MERGED_CELLS) throw new EditError(`A área é grande demais. Cada aba pode ter até ${MAX_MERGED_CELLS.toLocaleString("pt-BR")} células mescladas.`);
    if (this.#placed.some(({ index, areas }) => this.#blocks[index]!.type === "table" && areas.some((part) => intersects(part, area)))) {
      throw new EditError("As células de uma tabela não podem ser mescladas.");
    }
    this.#merges = [...this.#merges, area];
  }

  #adjustFormulas(change: ReferenceChange): void {
    this.changes.push(change);
    const place = { changedSheet: this.#sheet.name, formulaSheet: this.#sheet.name };
    for (const [address, cell] of Object.entries(this.#cells)) {
      if (cell.formula === undefined) continue;
      const formula = adjustFormula(cell.formula, change, place);
      if (formula !== cell.formula) this.#cells[address] = { ...cell, formula };
    }
    this.#charts = this.#charts.map((chart) => mapChartRanges(chart, (range) => adjustFormula(range, change, place)));
    this.#conditionalFormats = moveRules(this.#conditionalFormats, change, this.#sheet.name);
    this.#validations = moveRules(this.#validations, change, this.#sheet.name);
  }

  #bottomOfParent(block: Block, placed: PreviewBlock[]): number | null {
    if (block.below === undefined) return null;
    const parent = placed.find(({ index }) => this.#blocks[index]?.id === block.below);
    return parent ? Math.max(...parent.areas.map(({ bottom }) => bottom)) : null;
  }

  #table(index: number): { table: TableBlock; area: Area } {
    const table = this.#blocks[index];
    const area = this.#placed.find((placed) => placed.index === index)?.areas[0];
    if (table?.type !== "table" || !area) throw new EditError("A tabela não está em uma posição válida.");
    return { table, area };
  }

  /** Linhas de uma tabela em uma cópia que pode ser alterada, feita só na primeira vez. */
  #ownRows(index: number): TableBlock["rows"] {
    let table = this.#blocks[index] as TableBlock;
    if (!this.#owned.has(table)) {
      table = { ...table, rows: [...table.rows] };
      this.#owned.add(table);
      this.#blocks[index] = table;
    }
    return table.rows;
  }

  #setRowValue(index: number, row: number, key: string, value: RowValue): void {
    const rows = this.#ownRows(index);
    while (rows.length <= row) rows.push({});
    const { [key]: _previous, ...rest } = rows[row]!;
    rows[row] = value === null ? rest : { ...rest, [key]: value };
  }

  #setCell(position: Position, cell: FreeCell): void {
    const address = formatAddress(position);
    if (isEmptyCell(cell)) delete this.#cells[address];
    else this.#cells[address] = cell;
  }

  #find(position: Position) {
    return findTarget(this.#blocks, this.#placed, position);
  }

  #placeAgain(): void {
    this.#placed = placeBlocks({ ...this.#sheet, blocks: this.#blocks });
  }

  /** Limita linhas e colunas inteiras ao que faz sentido percorrer. */
  #limit(area: Area): Area {
    const wholeColumns = area.bottom >= EXCEL.maxRows;
    const wholeRows = area.right >= EXCEL.maxColumns;
    if (!wholeColumns && !wholeRows) return area;
    let bottom = WHOLE_LINE_LIMIT;
    let right = WHOLE_LINE_LIMIT;
    for (const address of Object.keys(this.#cells)) {
      const position = parseAddress(address)!;
      bottom = Math.max(bottom, position.row);
      right = Math.max(right, position.col);
    }
    for (const { areas } of this.#placed) {
      for (const part of areas) {
        bottom = Math.max(bottom, part.bottom);
        right = Math.max(right, part.right);
      }
    }
    return { ...area, ...(wholeColumns && { bottom }), ...(wholeRows && { right }) };
  }

  /** Cada linha vai para a próxima que não estiver filtrada. */
  #forEach<T>(start: Position, lines: readonly (readonly T[])[], visit: (position: Position, item: T) => void): void {
    let { row } = start;
    for (const line of lines) {
      while (this.#skipped.has(row)) row++;
      line.forEach((item, offset) => {
        const position = { row, col: start.col + offset };
        if (row <= EXCEL.maxRows && position.col <= EXCEL.maxColumns) visit(position, item);
      });
      row++;
    }
  }

  #forEachPosition(area: Area, visit: (position: Position) => void): void {
    for (let row = area.top; row <= area.bottom; row++) if (!this.#skipped.has(row)) for (let col = area.left; col <= area.right; col++) visit({ row, col });
  }

  /** Percorre só as células que existem, para valer também para colunas inteiras. */
  #editCellsIn(area: Area, edit: (cell: FreeCell) => FreeCell): void {
    for (const [address, cell] of Object.entries(this.#cells)) {
      const position = parseAddress(address)!;
      if (contains(area, position) && !this.#skipped.has(position.row)) this.#setCell(position, edit(cell));
    }
  }

  /** Colunas de tabela cujos dados estão todos dentro da área. */
  #forEachColumnIn(area: Area, visit: (index: number, column: number, data: Area) => void): void {
    for (const { index, areas } of this.#placed) {
      const block = this.#blocks[index]!;
      if (block.type !== "table") continue;
      const table = areas[0]!;
      block.columns.forEach((_, column) => {
        const col = table.left + column;
        const data = { top: table.top + 1, bottom: table.bottom, left: col, right: col };
        if (covers(area, data) && !this.#isSkippedIn(data)) visit(index, column, data);
      });
    }
  }

  #freeId(prefix: string): string {
    const taken = new Set(this.#blocks.map(({ id }) => id));
    let number = 1;
    while (taken.has(`${prefix}${number}`)) number++;
    return `${prefix}${number}`;
  }
}

function sameEntries(a: Record<string, unknown>, b: Record<string, unknown>): boolean {
  const keys = Object.keys(a);
  return keys.length === Object.keys(b).length && keys.every((key) => a[key] === b[key]);
}

function withFormat(cell: FreeCell, format: NumericFormat | null): FreeCell {
  const { format: previous, ...rest } = cell;
  let { value } = cell;
  if (previous?.type === "date" && format?.type !== "date" && typeof value === "string") value = dateToSerial(value) ?? value;
  if (previous?.type === "custom" && typeof value === "string" && momentParts(previous)) value = momentToSerial(value) ?? value;
  // Nossas datas não guardam a hora. Com ela, o valor continua sendo um número.
  if (format?.type === "date" && typeof value === "number" && !Number.isInteger(value)) {
    return { ...rest, value, format: { type: "custom", code: toNumberFormat(format)! } };
  }
  if (format?.type === "date" && previous?.type !== "date" && value !== undefined) {
    // Um texto não vira data só por mudar o formato, e um número pode não ser uma data.
    const date = typeof value === "number" ? serialToDate(value) : null;
    if (date === null) return cell;
    value = date;
  }
  return { ...rest, ...(value !== undefined && { value }), ...(format && { format }) };
}

/** Diz se faz sentido somar a coluna. Datas, porcentagens e horários como o de entrada não têm total. */
function isWorthAdding(column: Column): boolean {
  if (column.type === "text" || column.type === "boolean" || column.type === "percent") return false;
  const moment = momentParts(column.type === "formula" ? column.format : column);
  return moment === null || moment.elapsed;
}

function isNumeric(column: Column): column is Extract<Column, NumericFormat> {
  return ["number", "currency", "percent", "date", "custom"].includes(column.type);
}

/** Troca `B2*C2` por `{quantidade}*{preco}`. `null` se usar algo fora da linha. */
function toColumnFormula(formula: string, row: number, area: Area, keys: readonly string[]): string | null {
  let valid = true;
  const converted = mapReferences(formula, (from, to, _position, sheet) => {
    if (sheet || to || from.row !== row || from.col < area.left || from.col > area.right) valid = false;
    return `{${keys[from.col - area.left]}}`;
  });
  return valid ? converted : null;
}

/** A fórmula que serve para a coluna inteira, ou `null` se as células não tiverem a mesma. */
function commonFormula(cells: readonly (FreeCell | undefined)[], rows: readonly number[], left: number, keys: readonly string[]): string | null {
  const area = { top: 1, bottom: EXCEL.maxRows, left, right: left + keys.length - 1 };
  const converted = cells.map((cell, index) => (cell?.formula === undefined ? null : toColumnFormula(cell.formula, rows[index]!, area, keys)));
  const [first] = converted;
  return first !== undefined && first !== null && converted.every((formula) => formula === first) ? first : null;
}

function inferColumn(base: { key: string; header: string }, cells: readonly (FreeCell | undefined)[]): Column {
  const filled = cells.filter((cell) => cell?.value !== undefined && cell.value !== "") as FreeCell[];
  if (filled.length === 0) return { ...base, type: "text" };
  if (filled.every(({ value }) => typeof value === "boolean")) return { ...base, type: "boolean" };
  if (filled.every(({ format }) => format?.type === "date")) return { ...base, type: "date" };
  if (!filled.every(({ value }) => typeof value === "number")) return { ...base, type: "text" };
  const format = filled.find((cell) => cell.format)?.format;
  return format && format.type !== "date" ? { ...base, ...format } : { ...base, type: "number" };
}

/** O que sobra de uma célula escondida por uma mesclagem. */
function onlyBorders({ style }: FreeCell): FreeCell {
  return style?.borders ? { style: { borders: style.borders, ...(style.borderLines && { borderLines: style.borderLines }) } } : {};
}

function sameItems<T>(a: readonly T[], b: readonly T[]): boolean {
  return a.length === b.length && a.every((item, index) => item === b[index]);
}

function hasNoContent(cell: FreeCell | undefined): boolean {
  return cell === undefined || (cell.value === undefined && cell.formula === undefined);
}

function span(from: number, to: number): number[] {
  return Array.from({ length: Math.max(to - from + 1, 0) }, (_, index) => from + index);
}
