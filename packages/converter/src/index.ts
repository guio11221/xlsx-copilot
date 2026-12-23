import { compileWorkbook, formatAddress, type WorkbookSpec } from "@xlsx-copilot/core";
import { ReadError, readSpreadsheet, type Loss, type LossCode, type ReadOptions } from "@xlsx-copilot/reader";
import { writeXlsx } from "@xlsx-copilot/writer";

export { READABLE_EXTENSIONS, ReadError as ConversionError } from "@xlsx-copilot/reader";

/** Sem a edição na tela, dá para aceitar bem mais do que o aplicativo abre. */
const MAX_CELLS = 2_000_000;

/** O que saiu diferente do original. */
export interface Difference {
  code: LossCode;
  message: string;
  count: number;
  /** As primeiras células afetadas, quando faz sentido apontá-las. */
  cells: { sheet: string; cell: string }[];
}

export interface ConversionReport {
  sheets: string[];
  /** Células com conteúdo. */
  cells: number;
  /** Fórmulas que continuam vivas no arquivo novo. Todas foram recalculadas e comparadas com o original. */
  formulas: number;
  /** Do mais ao menos importante. Vazio quando nada mudou. */
  differences: Difference[];
}

export interface Conversion {
  /** O .xlsx pronto. */
  bytes: Uint8Array;
  report: ConversionReport;
}

/**
 * Converte qualquer formato que sabemos ler em um .xlsx, junto com um relatório
 * do que não pôde ser levado. É a mesma conversão no aplicativo, na API e na
 * linha de comando.
 *
 * @throws {ConversionError} com uma mensagem pronta para o usuário.
 */
export async function convertToXlsx(source: Uint8Array, options: ReadOptions = {}): Promise<Conversion> {
  const { spec, report } = await convertToDocument(source, options);
  const result = compileWorkbook(spec);
  if (!result.ok) throw new ReadError(`O arquivo tem um conteúdo que não dá para gravar: ${result.problems[0]!.message}`);
  return { bytes: await writeXlsx(result.workbook), report };
}

/** Converte para o documento do projeto, que é JSON. Serve a programas que querem os dados. */
export async function convertToDocument(source: Uint8Array, { maxCells = MAX_CELLS, ...options }: ReadOptions = {}): Promise<{ spec: WorkbookSpec; report: ConversionReport }> {
  const { spec, losses } = await readSpreadsheet(source, { maxCells, ...options });
  return { spec, report: createReport(spec, losses) };
}

function createReport({ sheets }: WorkbookSpec, losses: readonly Loss[]): ConversionReport {
  let cells = 0;
  let formulas = 0;
  for (const sheet of sheets) {
    for (const { value, formula } of Object.values(sheet.cells ?? {})) {
      if (value !== undefined || formula !== undefined) cells++;
      if (formula !== undefined) formulas++;
    }
  }
  return {
    sheets: sheets.map(({ name }) => name),
    cells,
    formulas,
    differences: losses.map(({ cells: places, ...loss }) => ({ ...loss, cells: places.map((place) => ({ sheet: sheets[place.sheet]!.name, cell: formatAddress(place) })) })),
  };
}
