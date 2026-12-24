import { columnLetter, formatAddress, formatRange, isError, toFileFormula, type Area, type CompiledCell, type CompiledFilter, type CompiledSheet } from "@xlsx-copilot/core";
import type { SharedStrings } from "./shared-strings.ts";
import { conditionalFormatsXml, validationsXml } from "./rules.ts";
import type { StyleTable } from "./styles.ts";
import { escapeCellText, escapeXml, HEADER, MAIN, RELATIONSHIPS } from "./xml.ts";

/** A largura do Excel para uma coluna sem conteúdo. */
const DEFAULT_WIDTH = 9.14;

/** Uma célula pronta para gravar. Sem conteúdo, só leva o estilo, como nas áreas mescladas. */
interface Slot {
  col: number;
  style: number;
  cell?: CompiledCell;
}

interface WorksheetParts {
  styles: StyleTable;
  strings: SharedStrings;
  isFirst: boolean;
  /** Id da ligação com o desenho dos gráficos, se houver. */
  drawing?: string;
}

/**
 * O XML de uma aba, linha por linha, para uma planilha grande não ficar inteira
 * na memória. A ordem dos elementos é a exigida pelo formato: fora dela, o Excel
 * diz que o arquivo está corrompido.
 */
export function* worksheetXml(sheet: CompiledSheet, { styles, strings, isFirst, drawing }: WorksheetParts): Generator<string> {
  const rows = arrangeRows(sheet, styles);
  yield `${HEADER}<worksheet xmlns="${MAIN}" xmlns:r="${RELATIONSHIPS}"><dimension ref="${usedRange(rows)}"/>`;
  yield `<sheetViews><sheetView${isFirst ? ' tabSelected="1"' : ""} workbookViewId="0">${paneXml(sheet.frozen)}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>`;
  const columns = [...new Set([...sheet.columnWidths.keys(), ...sheet.hiddenColumns])].sort((a, b) => a - b);
  if (columns.length > 0) {
    const column = (col: number) => `<col min="${col}" max="${col}" width="${sheet.columnWidths.get(col) ?? DEFAULT_WIDTH}" customWidth="1"${sheet.hiddenColumns.has(col) ? ' hidden="1"' : ""}/>`;
    yield `<cols>${columns.map(column).join("")}</cols>`;
  }
  yield "<sheetData>";
  for (const [row, slots] of rows) {
    const height = sheet.rowHeights.get(row);
    const start = `<row r="${row}"${height === undefined ? "" : ` ht="${height}" customHeight="1"`}${sheet.hiddenRows.has(row) ? ' hidden="1"' : ""}`;
    yield slots.length === 0 ? `${start}/>` : `${start}>${slots.map((slot) => cellXml(row, slot, strings)).join("")}</row>`;
  }
  yield "</sheetData>";
  if (sheet.filter) yield filterXml(sheet.filter);
  if (sheet.merges.length > 0) yield `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((area) => `<mergeCell ref="${formatRange(area)}"/>`).join("")}</mergeCells>`;
  yield* conditionalFormatsXml(sheet.conditionalFormats, styles);
  yield* validationsXml(sheet.validations);
  yield `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>`;
  if (drawing) yield `<drawing r:id="${drawing}"/>`;
  yield "</worksheet>";
}

/** As linhas em ordem, cada uma com as células em ordem, como o formato exige. */
function arrangeRows({ cells, merges, rowHeights, hiddenRows }: CompiledSheet, styles: StyleTable): [number, Slot[]][] {
  const rows = new Map<number, Slot[]>();
  const rowOf = (row: number): Slot[] => {
    let slots = rows.get(row);
    if (!slots) rows.set(row, (slots = []));
    return slots;
  };
  for (const cell of cells) rowOf(cell.row).push({ col: cell.col, style: styles.indexOf(cell), cell });
  for (const row of [...rowHeights.keys(), ...hiddenRows]) rowOf(row);
  for (const area of merges) fillMerge(area, rowOf, styles);
  for (const slots of rows.values()) slots.sort((a, b) => a.col - b.col);
  return [...rows].sort(([a], [b]) => a - b);
}

/**
 * O Excel desenha a borda de uma área mesclada com o estilo da célula de cada
 * ponta. As que não têm uma própria repetem o da primeira.
 */
function fillMerge({ top, left, bottom, right }: Area, rowOf: (row: number) => Slot[], styles: StyleTable): void {
  const first = rowOf(top).find(({ col }) => col === left)?.style ?? styles.indexOf({ role: "free" });
  for (let row = top; row <= bottom; row++) {
    const slots = rowOf(row);
    const existing = new Map(slots.filter(({ col }) => col >= left && col <= right).map((slot) => [slot.col, slot]));
    for (let col = left; col <= right; col++) {
      const slot = existing.get(col);
      if (!slot) slots.push({ col, style: first });
      else if (!slot.cell?.style?.borders) slot.style = first;
    }
  }
}

function cellXml(row: number, { col, style, cell }: Slot, strings: SharedStrings): string {
  const start = `<c r="${columnLetter(col)}${row}" s="${style}"`;
  if (!cell) return `${start}/>`;
  const { value, formula } = cell;
  if (formula === undefined) {
    if (value === null) return `${start}/>`;
    // Um texto que começa com "=" segue como texto: só vira fórmula o que
    // chega em `formula`. É isso que impede a injeção de fórmulas pelos dados.
    if (typeof value === "string") return `${start} t="s"><v>${strings.indexOf(value)}</v></c>`;
  }
  const source = formula === undefined ? "" : `<f>${escapeXml(toFileFormula(formula))}</f>`;
  if (value === null) return `${start}>${source}</c>`;
  if (typeof value === "number") return `${start}>${source}<v>${value}</v></c>`;
  if (typeof value === "boolean") return `${start} t="b">${source}<v>${value ? 1 : 0}</v></c>`;
  if (isError(value)) return `${start} t="e">${source}<v>${value.error}</v></c>`;
  // O texto que uma fórmula devolve fica na própria célula, e não na lista de textos.
  return `${start} t="str">${source}<v${/^\s|\s$|\n/.test(value) ? ' xml:space="preserve"' : ""}>${escapeCellText(value)}</v></c>`;
}

function filterXml({ area, columns }: CompiledFilter): string {
  const criteria = columns.map(({ index, texts, dates, acceptsBlank }) => {
    const items = [
      ...texts.map((text) => `<filter val="${escapeXml(text)}"/>`),
      ...dates.map((date) => {
        const [year, month, day] = date.split("-").map(Number);
        return `<dateGroupItem year="${year}" month="${month}" day="${day}" dateTimeGrouping="day"/>`;
      }),
    ];
    return `<filterColumn colId="${index}"><filters${acceptsBlank ? ' blank="1"' : ""}>${items.join("")}</filters></filterColumn>`;
  });
  return `<autoFilter ref="${formatRange(area)}">${criteria.join("")}</autoFilter>`;
}

function paneXml({ rows, cols }: CompiledSheet["frozen"]): string {
  if (rows === 0 && cols === 0) return "";
  const active = rows > 0 && cols > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
  const split = `${cols > 0 ? ` xSplit="${cols}"` : ""}${rows > 0 ? ` ySplit="${rows}"` : ""}`;
  return `<pane${split} topLeftCell="${formatAddress({ row: rows + 1, col: cols + 1 })}" activePane="${active}" state="frozen"/><selection pane="${active}"/>`;
}

function usedRange(rows: readonly [number, Slot[]][]): string {
  let top = Infinity;
  let left = Infinity;
  let bottom = 0;
  let right = 0;
  for (const [row, slots] of rows) {
    if (slots.length === 0) continue;
    top = Math.min(top, row);
    bottom = row;
    left = Math.min(left, slots[0]!.col);
    right = Math.max(right, slots.at(-1)!.col);
  }
  return bottom === 0 ? "A1" : formatRange({ top, left, bottom, right });
}
