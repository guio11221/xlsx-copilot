import type { WorkbookSpec } from "@xlsx-copilot/core";
import type { Loss } from "@xlsx-copilot/reader";

export type OpenedXlsx = { ok: true; spec: WorkbookSpec; losses: Loss[] } | { ok: false; message: string };

/** Traduz uma planilha do Excel. O leitor só é carregado quando alguém abre uma. */
export async function openXlsx(bytes: Uint8Array): Promise<OpenedXlsx> {
  const { readXlsx, ReadError } = await import("@xlsx-copilot/reader");
  try {
    return { ok: true, ...(await readXlsx(bytes)) };
  } catch (error) {
    if (!(error instanceof ReadError)) throw error;
    return { ok: false, message: error.message };
  }
}
