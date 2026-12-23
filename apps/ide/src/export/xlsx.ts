import { compileWorkbook, type WorkbookSpec } from "@xlsx-copilot/core";

/** Gera o conteúdo do xlsx, ou `null` se o documento ainda tiver problemas. */
export async function createXlsx(spec: WorkbookSpec): Promise<Uint8Array | null> {
  const result = compileWorkbook(spec);
  if (!result.ok) return null;
  // Carregado só aqui para o ExcelJS não atrasar a abertura do aplicativo.
  const { writeXlsx } = await import("@xlsx-copilot/writer");
  return writeXlsx(result.workbook);
}
