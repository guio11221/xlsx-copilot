import { ReadError, readSpreadsheet, type Loss, type ReadProgress } from "@xlsx-copilot/reader";
import type { WorkbookSpec } from "@xlsx-copilot/core";

export interface OpenRequest {
  bytes: Uint8Array;
  name: string;
}

export type OpenedXlsx = { ok: true; spec: WorkbookSpec; losses: Loss[] } | { ok: false; message: string };
export type OpenReply = { type: "progress"; progress: ReadProgress } | { type: "result"; result: OpenedXlsx };

const send = (reply: OpenReply) => self.postMessage(reply);

/**
 * Lê uma planilha fora da tela, que continua respondendo e pode desistir no
 * meio. Um arquivo que esgote a memória também derruba só isto.
 */
self.onmessage = async ({ data: { bytes, name } }: MessageEvent<OpenRequest>) => {
  try {
    const read = await readSpreadsheet(bytes, { name, onProgress: (progress) => send({ type: "progress", progress }) });
    send({ type: "result", result: { ok: true, ...read } });
  } catch (error) {
    if (!(error instanceof ReadError)) console.error(error);
    send({ type: "result", result: { ok: false, message: error instanceof ReadError ? error.message : "Algo deu errado ao ler este arquivo." } });
  }
};
