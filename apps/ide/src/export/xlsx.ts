import { compileWorkbook, type WorkbookSpec } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";

/** Gera o conteúdo do xlsx, ou `null` se o documento ainda tiver problemas. */
export async function createXlsx(spec: WorkbookSpec): Promise<Uint8Array | null> {
  const result = compileWorkbook(spec);
  if (!result.ok) return null;
  return writeXlsx(result.workbook);
}
