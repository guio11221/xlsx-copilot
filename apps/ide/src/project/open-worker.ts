import { ReadError, readSavedDocument, readSpreadsheet, type Loss, type ReadProgress } from "@xlsx-copilot/reader";
import type { WorkbookSpec } from "@xlsx-copilot/core";

export interface OpenRequest {
  bytes: Uint8Array;
  name: string;
}

export type OpenedXlsx = { ok: true; spec: WorkbookSpec; losses: Loss[]; /** Salvo pelo aplicativo, e por isso completo. */ isOwn: boolean } | { ok: false; message: string };
export type OpenReply = { type: "progress"; progress: ReadProgress } | { type: "result"; result: OpenedXlsx };

const send = (reply: OpenReply) => self.postMessage(reply);

/**
 * Lê uma planilha fora da tela, que continua respondendo e pode desistir no
 * meio. Um arquivo que esgote a memória também derruba só isto.
 */
self.onmessage = async ({ data: { bytes, name } }: MessageEvent<OpenRequest>) => {
  try {
    const saved = await readSavedDocument(bytes);
    if (saved) return send({ type: "result", result: { ok: true, spec: saved, losses: [], isOwn: true } });
    const read = await readSpreadsheet(bytes, { name, onProgress: (progress) => send({ type: "progress", progress }) });
    send({ type: "result", result: { ok: true, ...read, isOwn: false } });
  } catch (error) {
    if (!(error instanceof ReadError)) console.error(error);
    send({ type: "result", result: { ok: false, message: error instanceof ReadError ? error.message : "Algo deu errado ao ler este arquivo." } });
  }
};
