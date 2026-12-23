import { chartColor, isSameSheet, momentParts, parseAddress, parseChartRange, printSheetPrefix, type Area, type Chart, type ChartSeries, type ChartType, type PreviewSheet, type WorkbookSpec } from "@xlsx-copilot/core";
import { mapChartRanges, nextChartId, suggestChartSource, type ChartChange } from "../document/charts.ts";
import type { Command } from "../document/commands.ts";
import { indexCells } from "../grid/cells.ts";
import type { SheetActions } from "../sheet-actions.ts";
import { formatArea } from "../editing/references.ts";

export interface CopiedChart {
  chart: Chart;
  /** Aba de onde ele veio, que os intervalos sem nome citam. */
  sheet: string;
  /** O que foi para a área de transferência. Se ela tiver outro texto, algo foi copiado depois. */
  text: string;
}

interface Context {
  spec: WorkbookSpec;
  sheetIndex: number;
  sheets: readonly PreviewSheet[];
  selected: string | null;
  actions: SheetActions;
  ready: () => boolean;
  run: (command: Command, mergeKey?: string) => boolean;
  /** `isNew` pede que a planilha role até ele. */
  onSelect: (id: string | null, isNew?: boolean) => void;
  onError: (message: string) => void;
}

/** O que o usuário pode fazer com gráficos, a partir de qualquer botão, atalho ou menu. */
export function createChartActions({ spec, sheetIndex, sheets, selected, actions, ready, run, onSelect, onError }: Context) {
  const sheet = sheetIndex;
  const { charts = [], name: sheetName } = spec.sheets[sheet]!;
  const current = charts.find(({ id }) => id === selected) ?? null;

  const add = (chart: Omit<Chart, "id">): boolean => {
    const id = nextChartId(charts);
    if (!run({ type: "addChart", sheet, chart: { ...chart, id } })) return false;
    onSelect(id, true);
    return true;
  };

  /** Ao lado dos dados, ou abaixo do último gráfico que já estiver lá. */
  const freePlace = (area: Area): string => {
    const col = area.right + 2;
    // Na linha 1, a borda de cima ficaria escondida pelo cabeçalho.
    let row = Math.max(area.top, 2);
    const taken = sheets[sheet]!.charts.filter(({ origin }) => origin.col === col);
    // 20 pixels é a altura comum de uma linha. Um lugar aproximado basta, porque dá para arrastar.
    for (let hit = true; hit; ) {
      const other = taken.find(({ origin, height }) => row < origin.row + Math.ceil(height / 20) + 1 && row + 15 > origin.row);
      hit = other !== undefined;
      if (other) row = other.origin.row + Math.ceil(other.height / 20) + 1;
    }
    return formatArea({ top: row, left: col, bottom: row, right: col });
  };

  /** Falso se não houver o que mostrar, e então nada muda. */
  const insert = (type: ChartType): boolean => {
    if (!ready()) return false;
    const { area, isExact } = actions.dataArea();
    const source = suggestChartSource(area, actions.sourceCellAt, type, { isExact });
    if (!source) {
      onError("Não há números para o gráfico. Selecione a tabela com os dados, com os títulos, e tente de novo.");
      return false;
    }
    return add({ type, ...source, at: freePlace(area), width: 480, height: 288 });
  };

  const change = (next: ChartChange, mergeKey?: string): void => {
    if (current) run({ type: "setChart", sheet, id: current.id, change: next }, mergeKey);
  };
  const changeSeries = (index: number, next: { [Field in keyof ChartSeries]?: ChartSeries[Field] | null }, mergeKey?: string): void => {
    if (!current) return;
    const edited = Object.fromEntries(Object.entries({ ...current.series[index]!, ...next }).filter(([, value]) => value !== null && value !== undefined));
    change({ series: current.series.with(index, edited as ChartSeries) }, mergeKey);
  };

  const remove = (): void => {
    if (current && run({ type: "removeChart", sheet, id: current.id })) onSelect(null);
  };

  /** Põe uma cópia um pouco abaixo e à direita, para as duas aparecerem. */
  const duplicate = (): void => {
    if (!current) return;
    const { x, y } = current.offset ?? { x: 0, y: 0 };
    const { id: _id, ...copy } = current;
    add({ ...copy, offset: { x: Math.min(x + 24, 2000), y: Math.min(y + 24, 2000) } });
  };

  const copy = (cut: boolean): CopiedChart | null => {
    if (!current) return null;
    if (cut) remove();
    return { chart: current, sheet: sheetName, text: `Gráfico: ${current.title ?? "sem título"}` };
  };
  const paste = ({ chart, sheet: from }: CopiedChart, at: string): void => {
    const { id: _id, offset: _offset, ...rest } = isSameSheet(from, sheetName) ? chart : mapChartRanges(chart, (range) => (range.includes("!") ? range : printSheetPrefix(from) + range));
    add({ ...rest, at });
  };

  /** Troca o que é série pelo que é categoria, a partir da área que o gráfico usa. */
  const switchLines = (): void => {
    if (!current) return;
    const ranges = [current.categories, ...current.series.flatMap(({ nameFrom, values }) => [nameFrom, values])].flatMap((range) => (range === undefined ? [] : (parseChartRange(range) ?? [])));
    const owner = ranges[0]?.sheet ?? null;
    const [first] = current.series;
    if (!first || ranges.some(({ sheet: other }) => !isSameSheet(other ?? sheetName, owner ?? sheetName))) return onError("Os dados deste gráfico vêm de abas diferentes. Troque os intervalos no painel de propriedades.");
    const area = {
      top: Math.min(...ranges.map(({ area }) => area.top)),
      left: Math.min(...ranges.map(({ area }) => area.left)),
      bottom: Math.max(...ranges.map(({ area }) => area.bottom)),
      right: Math.max(...ranges.map(({ area }) => area.right)),
    };
    const { area: values } = parseChartRange(first.values)!;
    const isAcross = values.top === values.bottom && values.right > values.left;
    const cells = indexCells(sheets.find(({ name }) => isSameSheet(name, owner ?? sheetName)) ?? sheets[sheet]!);
    const source = suggestChartSource(area, (position) => ({ value: cells.at(position)?.value ?? null, isDate: momentParts(cells.at(position)?.format) !== null }), current.type, { isExact: true, isAcross: !isAcross });
    if (!source) return onError("Não dá para trocar as linhas pelas colunas com estes dados.");
    const prefix = owner === null ? "" : printSheetPrefix(owner);
    change({
      categories: source.categories === undefined ? null : prefix + source.categories,
      series: source.series.map(({ nameFrom, values: range }) => ({ ...(nameFrom !== undefined && { nameFrom: prefix + nameFrom }), values: prefix + range })),
    });
  };

  /** Repete o intervalo da última série na coluna ou linha seguinte, para ajustar depois. */
  const addSeries = (): void => {
    if (!current) return;
    const last = current.series.at(-1);
    const next = (range: string): string => {
      const { sheet: owner, area } = parseChartRange(range)!;
      const isRow = area.top === area.bottom && area.right > area.left;
      const moved = isRow ? { ...area, top: area.top + 1, bottom: area.bottom + 1 } : { ...area, left: area.left + 1, right: area.right + 1 };
      return (owner === null ? "" : printSheetPrefix(owner)) + formatArea(moved);
    };
    const { area } = actions.dataArea();
    const fallback = { values: formatArea({ ...area, right: area.left }) };
    const isReadable = last !== undefined && parseChartRange(last.values) !== null && (last.nameFrom === undefined || parseChartRange(last.nameFrom) !== null);
    change({ series: [...current.series, isReadable ? { ...(last.nameFrom !== undefined && { nameFrom: next(last.nameFrom) }), values: next(last.values) } : fallback] });
  };

  /** Move com as setas do teclado, um pouco por vez. */
  const nudge = (rows: number, cols: number): void => {
    const position = current && parseAddress(current.at);
    if (!position) return;
    change({ at: formatArea({ top: Math.max(position.row + rows, 1), bottom: Math.max(position.row + rows, 1), left: Math.max(position.col + cols, 1), right: Math.max(position.col + cols, 1) }) });
  };

  return {
    current,
    /** A cor em uso por uma série, escolhida ou automática. */
    colorOf: (index: number) => current?.series[index]?.color ?? chartColor(index),
    insert,
    change,
    changeSeries,
    removeSeries: (index: number) => current && change({ series: current.series.toSpliced(index, 1) }),
    addSeries,
    place: (id: string, place: ChartChange) => void run({ type: "setChart", sheet, id, change: place }),
    remove,
    duplicate,
    copy,
    paste,
    switchLines,
    nudge,
  };
}

export type ChartActions = ReturnType<typeof createChartActions>;
