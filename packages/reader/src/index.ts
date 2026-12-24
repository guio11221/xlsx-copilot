import { EMBEDDED_PATH, MAX_CHART_POINTS, parseAddress, parseChartRange, parseSpec, readEmbeddedDocument, type CellValue, type SheetSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { openZip } from "@xlsx-copilot/zip";
import { Archive } from "./archive.ts";
import { compareResults } from "./check-results.ts";
import { readCharts } from "./drawings.ts";
import { restoreFilters } from "./filters.ts";
import { LossList, type Loss } from "./losses.ts";
import type { RawWorkbook } from "./raw.ts";
import { ReadError } from "./read-error.ts";
import { SheetTranslator } from "./sheet.ts";
import { readTheme } from "./styles.ts";
import { readTextFile } from "./text-file/text-file.ts";
import { readXlsx } from "./workbook.ts";
import type { RawFilter, RawSheet } from "./worksheet.ts";
import { CompoundFile, isCompoundFile } from "./xls/compound.ts";
import { readXls } from "./xls/workbook.ts";
import { readXlsb } from "./xlsb/workbook.ts";

export type { Loss, LossCell, LossCode } from "./losses.ts";
export { ReadError } from "./read-error.ts";

export interface ReadResult {
  spec: WorkbookSpec;
  /** O que não coube no nosso formato, do mais ao menos importante. */
  losses: Loss[];
}

export interface ReadOptions {
  /** Teto de células. O padrão é o que a edição aguenta sem ficar lenta. */
  maxCells?: number;
  /** Nome da aba, para os formatos que não têm abas. */
  name?: string;
  /** Avisa em que ponto a leitura está, para a tela mostrar. */
  onProgress?: (progress: ReadProgress) => void;
}

export interface ReadProgress {
  /** Parte já feita, de 0 a 1. */
  done: number;
  /** A aba que começou a ser lida. Ausente enquanto as fórmulas são conferidas. */
  sheet?: { name: string; number: number; count: number };
}

/** Quanto do trabalho é ler as abas. O resto é refazer as contas para conferir. */
const READING_SHARE = 0.7;

const MB = 1024 * 1024;
const MAX_FILE = 50 * MB;

/** As extensões que sabemos ler. O formato é reconhecido pelo conteúdo, e não por elas. */
export const READABLE_EXTENSIONS = ["xlsx", "xlsm", "xltx", "xltm", "xlsb", "xls", "xlt", "csv", "tsv", "txt", "htm", "html"] as const;

/**
 * Lê uma planilha e a traduz para um documento de células livres.
 *
 * O formato é descoberto pelo conteúdo: .xlsx, .xlsb, .xls, texto separado ou
 * página HTML. Muitos sistemas gravam os dois últimos com a extensão `.xls`.
 *
 * Nada some em silêncio: o que não tem equivalente aparece em `losses`. Uma
 * fórmula que o motor não calcula é trocada pelo resultado gravado no arquivo.
 *
 * @throws {ReadError} com uma mensagem pronta para o usuário.
 */
export async function readSpreadsheet(bytes: Uint8Array, { maxCells = 300_000, name = "Planilha1", onProgress = () => undefined }: ReadOptions = {}): Promise<ReadResult> {
  if (bytes.length > MAX_FILE) throw new ReadError(`O arquivo tem mais de ${MAX_FILE / MB} MB, o máximo que dá para abrir.`);
  try {
    const losses = new LossList();
    if (isCompoundFile(bytes)) return await translate(readXls(new CompoundFile(bytes), losses), null, losses, maxCells, onProgress);
    // Todo ZIP começa com "PK".
    if (bytes[0] === 0x50 && bytes[1] === 0x4b) {
      const archive = Archive.open(bytes);
      return await translate(await readPackage(archive, losses), archive, losses, maxCells, onProgress);
    }
    return checked([readTextFile(bytes, name, maxCells, losses)], new Map(), losses);
  } catch (error) {
    if (error instanceof ReadError) throw error;
    // Um arquivo malformado pode quebrar qualquer etapa. A causa fica guardada para investigação.
    throw new ReadError("O arquivo está danificado ou tem um conteúdo inesperado.", { cause: error });
  }
}

/**
 * O documento completo, se o arquivo foi salvo pelo aplicativo e ninguém o
 * mudou depois. `null` nos outros casos: aí o arquivo é lido como qualquer outro.
 */
export async function readSavedDocument(bytes: Uint8Array): Promise<WorkbookSpec | null> {
  if (bytes.length > MAX_FILE || bytes[0] !== 0x50 || bytes[1] !== 0x4b) return null;
  try {
    const entries = openZip(bytes);
    const own = entries.find(({ path }) => path === EMBEDDED_PATH);
    return own ? readEmbeddedDocument(await own.text(), entries.filter((entry) => entry !== own)) : null;
  } catch {
    // Danificado ou não, quem explica é a leitura comum.
    return null;
  }
}

/** Os formatos novos são o mesmo pacote. O tipo da parte principal diz se por dentro é XML ou binário. */
async function readPackage(archive: Archive, losses: LossList): Promise<RawWorkbook> {
  const [root] = [...(await archive.relationships("")).values()].filter(({ type }) => type === "officeDocument");
  const path = root?.path ?? "xl/workbook.xml";
  const theme = readTheme(await archive.text("xl/theme/theme1.xml"));
  return path.toLowerCase().endsWith(".bin") ? readXlsb(archive, path, theme, losses) : readXlsx(archive, path, theme, losses);
}

/** @param archive de onde vêm os gráficos. O .xls os guarda de outro jeito, que ainda não lemos. */
async function translate(workbook: RawWorkbook, archive: Archive | null, losses: LossList, maxCells: number, onProgress: (progress: ReadProgress) => void): Promise<ReadResult> {
  if (workbook.sheets.length === 0) throw new ReadError("O arquivo não tem nenhuma aba com células.");
  const results = new Map<string, CellValue>();
  const sheetNames = workbook.sheets.map(({ name }) => name);
  const converted: SheetSpec[] = [];
  const sizes: Sizes[] = [];
  const filters: (RawFilter | null)[] = [];
  let count = 0;
  for (const [index, sheet] of workbook.sheets.entries()) {
    onProgress({ done: (index / sheetNames.length) * READING_SHARE, sheet: { name: sheet.name, number: index + 1, count: sheetNames.length } });
    const raw = await sheet.read();
    // Traduzir as células é a segunda metade do trabalho de uma aba.
    onProgress({ done: ((index + 0.5) / sheetNames.length) * READING_SHARE, sheet: { name: sheet.name, number: index + 1, count: sheetNames.length } });
    count += raw.cells.length;
    if (count > maxCells) throw new ReadError(`O arquivo tem mais de ${maxCells.toLocaleString("pt-BR")} células, o máximo que dá para abrir.`);
    converted.push(new SheetTranslator(sheetNames, converted.length, workbook, losses, results).read(raw));
    filters.push(raw.filter);
    sizes.push({ columns: raw.columns, rowHeights: raw.rowHeights });
  }
  if (archive) {
    await addCharts(archive, workbook.sheets, converted, sizes, losses);
    findExtras(archive.names, losses);
  }
  onProgress({ done: READING_SHARE });
  return checked(converted, results, losses, filters);
}

/** Passa pela mesma conferência de qualquer documento: o que vem de fora não é confiável. */
function checked(sheets: SheetSpec[], results: ReadonlyMap<string, CellValue>, losses: LossList, filters: readonly (RawFilter | null)[] = []): ReadResult {
  const parsed = parseSpec({ version: 1, sheets });
  if (!parsed.ok) throw new ReadError(`O arquivo tem um conteúdo que não dá para abrir: ${parsed.problems[0]!.message}`);
  compareResults(parsed.spec, results, losses);
  // Depois das fórmulas, que podem ter virado o valor gravado.
  restoreFilters(parsed.spec, filters, losses);
  return { spec: parsed.spec, losses: losses.items };
}

type Sizes = Pick<RawSheet, "columns" | "rowHeights">;

/** Só depois de ler todas as abas, porque um gráfico pode usar dados de qualquer uma. */
async function addCharts(
  archive: Archive,
  sheets: RawWorkbook["sheets"],
  converted: SheetSpec[],
  sizes: readonly Sizes[],
  losses: LossList,
): Promise<void> {
  const theme = readTheme(await archive.text("xl/theme/theme1.xml"));
  const known = converted.map(({ name, cells = {} }) => ({ name, lastRow: () => Object.keys(cells).reduce((last, address) => Math.max(last, parseAddress(address)!.row), 1) }));
  let points = 0;
  for (const [index, { name, path }] of sheets.entries()) {
    if (path === undefined) continue;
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
