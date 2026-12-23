import type { WorkbookSpec } from "@xlsx-copilot/core";
import type { Loss } from "@xlsx-copilot/reader";

export type OpenedXlsx = { ok: true; spec: WorkbookSpec; losses: Loss[] } | { ok: false; message: string };

/** Traduz uma planilha de outro programa. `name` dá nome à aba nos formatos sem abas. O leitor só é carregado quando alguém abre uma. */
export async function openXlsx(bytes: Uint8Array, name: string): Promise<OpenedXlsx> {
  const { readSpreadsheet, ReadError } = await import("@xlsx-copilot/reader");
  try {
    return { ok: true, ...(await readSpreadsheet(bytes, { name })) };
  } catch (error) {
    if (!(error instanceof ReadError)) throw error;
    return { ok: false, message: error.message };
  }
}
