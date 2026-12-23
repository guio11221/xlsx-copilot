import {
  columnLetter,
  EXCEL,
  formatAddress,
  formatRange,
  isError,
  MAX_CHART_POINTS,
  MAX_MERGED_CELLS,
  parseAddress,
  parseChartRange,
  parseSpec,
  previewWorkbook,
  serialToDate,
  type Area,
  type CellValue,
  type FreeCell,
  type SheetSpec,
  type WorkbookSpec,
} from "@xlsx-copilot/core";
import { Archive } from "./archive.ts";
import { translateFormula } from "./formulas.ts";
import { readCharts } from "./drawings.ts";
import { LossList, type Loss, type LossCell } from "./losses.ts";
import { damaged, ReadError } from "./read-error.ts";
import { readStyles, readTheme, type ReadStyle } from "./styles.ts";
import { readSharedStrings } from "./text.ts";
import { readWorksheet, type RawCell, type RawSheet } from "./worksheet.ts";
import { isTrue, readXml } from "./xml.ts";

export type { Loss, LossCell, LossCode } from "./losses.ts";
export { ReadError } from "./read-error.ts";

export interface ReadResult {
  spec: WorkbookSpec;
  /** O que não coube no nosso formato, do mais ao menos importante. */
  losses: Loss[];
}

/** Acima disto, cada edição ficaria lenta demais. */
const MAX_CELLS = 300_000;
/** O teto do documento para cada aba. */
const MAX_MERGES = 10_000;
/** Dias entre as duas origens de data do Excel: a do Windows e a dos Macs antigos. */
const DAYS_FROM_1904 = 1462;

/**
 * Lê um arquivo .xlsx e o traduz para um documento de células livres.
 *
 * Nada some em silêncio: o que não tem equivalente aparece em `losses`. Uma
 * fórmula que o motor não calcula é trocada pelo resultado gravado no arquivo.
 *
 * @throws {ReadError} com uma mensagem pronta para o usuário.
 */
export async function readXlsx(bytes: Uint8Array): Promise<ReadResult> {
  try {
    return await readDocument(bytes);
  } catch (error) {
    if (error instanceof ReadError) throw error;
    // Um arquivo malformado pode quebrar qualquer etapa. A causa fica guardada para investigação.
    throw new ReadError("O arquivo está danificado ou tem um conteúdo inesperado.", { cause: error });
  }
}

async function readDocument(bytes: Uint8Array): Promise<ReadResult> {
  const archive = await Archive.open(bytes);
  const losses = new LossList();
  const { sheets, uses1904 } = await readWorkbook(archive, losses);
  const parts = await readShared(archive);

  const results = new Map<string, CellValue>();
  const sheetNames = sheets.map(({ name }) => name);
  const converted: SheetSpec[] = [];
  const sizes: Pick<RawSheet, "columns" | "rowHeights">[] = [];
  let count = 0;
  for (const { path } of sheets) {
    const source = await archive.text(path);
    if (source === null) throw damaged();
    const raw = readWorksheet(source);
    count += raw.cells.length;
    if (count > MAX_CELLS) throw new ReadError(`O arquivo tem mais de ${MAX_CELLS.toLocaleString("pt-BR")} células, o máximo que dá para abrir.`);
    const reader = new SheetReader(sheetNames, converted.length, uses1904 ? DAYS_FROM_1904 : 0, parts, losses, results);
    converted.push(reader.read(raw));
    sizes.push({ columns: raw.columns, rowHeights: raw.rowHeights });
  }
  await addCharts(archive, sheets, converted, sizes, parts.theme, losses);
  findExtras(archive.names, losses);

  // Passa pela mesma conferência de qualquer documento: o que vem de fora não é confiável.
  const parsed = parseSpec({ version: 1, sheets: converted });
  if (!parsed.ok) throw new ReadError(`O arquivo tem um conteúdo que não dá para abrir: ${parsed.problems[0]!.message}`);
  compareResults(parsed.spec, results, losses);
  return { spec: parsed.spec, losses: losses.items };
}

/** Só depois de ler todas as abas, porque um gráfico pode usar dados de qualquer uma. */
async function addCharts(
  archive: Archive,
  sheets: readonly { name: string; path: string }[],
  converted: SheetSpec[],
  sizes: readonly Pick<RawSheet, "columns" | "rowHeights">[],
  theme: readonly string[],
  losses: LossList,
): Promise<void> {
  const known = converted.map(({ name, cells = {} }) => ({ name, lastRow: () => Object.keys(cells).reduce((last, address) => Math.max(last, parseAddress(address)!.row), 1) }));
  let points = 0;
  for (const [index, { name, path }] of sheets.entries()) {
    const found = await readCharts(archive, path, index, sizes[index]!, { sheet: name, sheets: known, theme }, losses);
    const charts = found.filter((chart) => {
      const size = [chart.categories, ...chart.series.flatMap(({ values, nameFrom }) => [values, nameFrom])].reduce((sum, range) => sum + pointsOf(range), 0);
      const fits = points + size <= MAX_CHART_POINTS;
      if (fits) points += size;
      else losses.add("chart", { sheet: index, ...parseAddress(chart.at)! });
      return fits;
    });
    if (charts.length > 0) converted[index] = { ...converted[index]!, charts };
  }
}

function pointsOf(range: string | undefined): number {
  const area = range === undefined ? null : parseChartRange(range)?.area;
  return area ? (area.bottom - area.top + 1) * (area.right - area.left + 1) : 0;
}

async function readWorkbook(archive: Archive, losses: LossList): Promise<{ sheets: { name: string; path: string }[]; uses1904: boolean }> {
  const [root] = [...(await archive.relationships("")).values()].filter(({ type }) => type === "officeDocument");
  const path = root?.path ?? "xl/workbook.xml";
  const source = await archive.text(path);
  if (!source) throw new ReadError("O arquivo não é uma planilha .xlsx.");
  const relationships = await archive.relationships(path);

  const sheets: { name: string; path: string }[] = [];
  let uses1904 = false;
  readXml(source, {
    open(tag, attributes) {
      if (tag === "workbookPr") uses1904 = isTrue(attributes().date1904);
      if (tag !== "sheet") return;
      const { name = "", id = "", state } = attributes();
      const target = relationships.get(id);
      // Uma aba que é só um gráfico não tem células.
      if (target?.type === "chartsheet") losses.add("chart");
      if (target?.type !== "worksheet") return;
      if (state === "hidden" || state === "veryHidden") losses.add("hidden");
      sheets.push({ name, path: target.path });
    },
  });
  if (sheets.length === 0) throw new ReadError("O arquivo não tem nenhuma aba com células.");
  return { sheets, uses1904 };
}

interface SharedParts {
  theme: string[];
  styles: ReadStyle[];
  texts: string[];
  formatted: Set<number>;
}

async function readShared(archive: Archive): Promise<SharedParts> {
  const theme = readTheme(await archive.text("xl/theme/theme1.xml"));
  const styles = readStyles(await archive.text("xl/styles.xml"), theme);
  return { theme, styles, ...readSharedStrings(await archive.text("xl/sharedStrings.xml")) };
}

/** Traduz as células de uma aba. */
class SheetReader {
  readonly #sheetNames: readonly string[];
  readonly #index: number;
  readonly #dayOffset: number;
  readonly #parts: SharedParts;
  readonly #losses: LossList;
  readonly #results: Map<string, CellValue>;

  constructor(sheetNames: readonly string[], index: number, dayOffset: number, parts: SharedParts, losses: LossList, results: Map<string, CellValue>) {
    this.#sheetNames = sheetNames;
    this.#index = index;
    this.#dayOffset = dayOffset;
    this.#parts = parts;
    this.#losses = losses;
    this.#results = results;
  }

  read({ cells: rawCells, columns, rowHeights: heights, merges, frozen, features }: RawSheet): SheetSpec {
    const { accepted, covered } = this.#readMerges(merges);
    for (const feature of features.keys()) this.#losses.add(feature === "hiddenLine" ? "hidden" : (feature as "autoFilter"));

    const cells: Record<string, FreeCell> = {};
    let lastColumn = 0;
    let lastRow = 0;
    for (const raw of rawCells) {
      if (raw.row > EXCEL.maxRows || raw.col > EXCEL.maxColumns) continue;
      const address = formatAddress(raw);
      let cell = this.#readCell(raw, address);
      if (covered.has(address)) {
        if (cell.value !== undefined || cell.formula !== undefined) this.#losses.add("mergedContent", { sheet: this.#index, row: raw.row, col: raw.col });
        // Da célula escondida só interessa a borda, que aparece na ponta da área.
        this.#results.delete(`${this.#index}!${address}`);
        cell = cell.style?.borders ? { style: { borders: cell.style.borders } } : {};
      }
      if (Object.keys(cell).length === 0) continue;
      cells[address] = cell;
      lastColumn = Math.max(lastColumn, raw.col);
      lastRow = Math.max(lastRow, raw.row);
    }
    for (const { bottom, right } of accepted) {
      lastColumn = Math.max(lastColumn, right);
      lastRow = Math.max(lastRow, bottom);
    }

    const columnWidths: Record<string, number> = {};
    for (const { from, to, width } of columns) {
      if (!Number.isFinite(width)) continue;
      // O arquivo costuma repetir a última largura até o fim da planilha.
      for (let col = Math.max(from, 1); col <= Math.min(to, lastColumn); col++) columnWidths[columnLetter(col)] = Math.min(Math.max(width, 1), 255);
    }
    const rowHeights: Record<string, number> = {};
    for (const [row, height] of heights) if (row <= lastRow && Number.isFinite(height)) rowHeights[row] = Math.min(Math.max(height, 1), 409);
    const rows = Math.min(Math.trunc(frozen.rows) || 0, 1000);
    const cols = Math.min(Math.trunc(frozen.cols) || 0, 100);
    return {
      name: this.#sheetNames[this.#index]!,
      blocks: [],
      cells,
      columnWidths,
      ...(Object.keys(rowHeights).length > 0 && { rowHeights }),
      ...(accepted.length > 0 && { merges: accepted.map(formatRange) }),
      ...((rows > 0 || cols > 0) && { frozen: { rows, cols } }),
    };
  }

  /** Fica com as áreas que o nosso documento aceita e lista as células que elas escondem. */
  #readMerges(merges: readonly Area[]): { accepted: Area[]; covered: Set<string> } {
    const accepted: Area[] = [];
    const taken = new Set<string>();
    const covered = new Set<string>();
    for (const area of merges) {
      const { top, left, bottom, right } = area;
      const size = (bottom - top + 1) * (right - left + 1);
      if (size === 1) continue;
      const addresses: string[] = [];
      if (accepted.length < MAX_MERGES && taken.size + size <= MAX_MERGED_CELLS) {
        for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) addresses.push(formatAddress({ row, col }));
      }
      if (addresses.length === 0 || addresses.some((address) => taken.has(address))) {
        this.#losses.add("merge", { sheet: this.#index, row: top, col: left });
        continue;
      }
      accepted.push(area);
      for (const address of addresses) taken.add(address);
      for (const address of addresses.slice(1)) covered.add(address);
    }
    return { accepted, covered };
  }

  #readCell(raw: RawCell, address: string): FreeCell {
    const place: LossCell = { sheet: this.#index, row: raw.row, col: raw.col };
    const { style, number, isSimplified } = this.#parts.styles[raw.styleIndex] ?? { number: {}, isSimplified: false };
    const value = this.#readValue(raw, place);
    const look: FreeCell = style ? { style: { ...style } } : {};
    if (isSimplified) this.#losses.add("appearance", place);

    if (raw.formula !== undefined) {
      const translated = raw.isArray ? { loss: "formulaOther" as const } : translateFormula(raw.formula, this.#sheetNames[this.#index]!, this.#sheetNames);
      if ("formula" in translated) {
        if (value !== undefined) this.#results.set(`${this.#index}!${address}`, value);
        if (number.hasTime) this.#losses.add("time", place);
        else if (number.isApproximate) this.#losses.add("numberFormat", place);
        return { formula: translated.formula, ...(number.format && !number.hasTime && { format: number.format }), ...look };
      }
      if (value === undefined) {
        this.#losses.add("formulaNoResult", place);
        return { value: `=${raw.formula}`, ...look };
      }
      this.#losses.add(translated.loss, place, translated.detail);
    }

    if (value === undefined || value === null || value === "") {
      // Mantém o formato de células vazias, para o que ainda vai ser digitado.
      return { ...(number.format && { format: number.format }), ...look };
    }
    if (isError(value)) {
      if (raw.formula === undefined) this.#losses.add("errorValue", place);
      return { value: value.error, ...look };
    }
    if (typeof value !== "number") return { value, ...look };
    return { ...this.#readNumber(value, number, place), ...look };
  }

  #readNumber(value: number, { format, hasTime, isPlainInteger, isApproximate }: ReadStyle["number"], place: LossCell): FreeCell {
    if (format?.type === "date" || hasTime) {
      const date = Number.isInteger(value) && format ? serialToDate(value) : null;
      if (date !== null && isApproximate) this.#losses.add("numberFormat", place);
      if (date !== null) return { value: date, format: { type: "date" } };
      this.#losses.add("time", place);
      return { value };
    }
    if (isApproximate) this.#losses.add("numberFormat", place);
    // Sem formato, 2026 continua 2026 em vez de virar 2.026.
    if (isPlainInteger && !Number.isInteger(value)) return { value, format: { type: "number", decimals: 0 } };
    return { value, ...(format && { format }) };
  }

  /** `undefined` é uma célula sem valor gravado. */
  #readValue({ type, value, styleIndex }: RawCell, place: LossCell): CellValue | undefined {
    if (value === undefined) return undefined;
    switch (type) {
      case "s": {
        const text = this.#parts.texts[Number(value)];
        if (text === undefined) throw damaged();
        if (this.#parts.formatted.has(Number(value))) this.#losses.add("richText", place);
        return text;
      }
      case "str":
      case "inlineStr":
        return value;
      case "b":
        return value === "1" || value === "true";
      case "e":
        return { error: value as "#N/A" };
      case "d":
        // Data por extenso, permitida pelo formato e gravada por poucos programas.
        return value;
      default: {
        const number = Number(value);
        if (value.trim() === "" || !Number.isFinite(number)) return undefined;
        const { format, hasTime } = this.#parts.styles[styleIndex]?.number ?? {};
        const days = format?.type === "date" || hasTime ? number + this.#dayOffset : number;
        // Além de 15 dígitos o Excel não garante o valor, e o nosso formato recusa.
        return Number.isInteger(days) ? Number(days.toPrecision(15)) : days;
      }
    }
  }
}

/** Recursos que aparecem como arquivos dentro do xlsx. */
const EXTRAS = [
  [/^xl\/pivottables\//, "pivot"],
  [/^xl\/media\//, "image"],
  [/^xl\/tables\//, "table"],
  [/^xl\/(threaded)?comments/, "comment"],
  [/vbaproject\.bin$/, "macro"],
] as const;

function findExtras(names: readonly string[], losses: LossList): void {
  for (const [pattern, code] of EXTRAS) if (names.some((name) => pattern.test(name))) losses.add(code);
}

/**
 * Refaz as contas e compara com os resultados gravados. Uma diferença mostra
 * que o nosso motor não entendeu a fórmula como o programa de origem.
 */
function compareResults(spec: WorkbookSpec, results: ReadonlyMap<string, CellValue>, losses: LossList): void {
  if (results.size === 0) return;
  previewWorkbook(spec).sheets.forEach(({ cells }, sheet) => {
    for (const cell of cells) {
      // O resultado de HOJE() no arquivo é o do dia em que ele foi salvo.
      if (cell.formula === undefined || cell.isDaily) continue;
      const saved = results.get(`${sheet}!${formatAddress(cell)}`);
      if (saved !== undefined && !isSame(cell.value, saved)) losses.add("formulaResult", { sheet, row: cell.row, col: cell.col });
    }
  });
}

function isSame(ours: CellValue, saved: CellValue): boolean {
  if (typeof ours === "number" && typeof saved === "number") return Math.abs(ours - saved) <= 1e-9 * Math.max(1, Math.abs(saved));
  if (isError(ours) && isError(saved)) return ours.error === saved.error;
  return ours === saved || (ours === null && (saved === 0 || saved === ""));
}
