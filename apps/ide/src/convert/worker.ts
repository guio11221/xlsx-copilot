import { ConversionError, convertToXlsx, type ConversionReport } from "@xlsx-copilot/converter";

export interface ConversionRequest {
  bytes: Uint8Array;
  name: string;
}

export type ConversionReply = { ok: true; bytes: Uint8Array; report: ConversionReport } | { ok: false; message: string };

/**
 * Converte fora da tela, que continua respondendo durante um arquivo grande.
 * Um arquivo que esgote a memória também derruba só isto, e não o projeto aberto.
 */
self.onmessage = async ({ data: { bytes, name } }: MessageEvent<ConversionRequest>) => {
  let reply: ConversionReply;
  try {
    reply = { ok: true, ...(await convertToXlsx(bytes, { name })) };
  } catch (error) {
    if (!(error instanceof ConversionError)) console.error(error);
    reply = { ok: false, message: error instanceof ConversionError ? error.message : "Algo deu errado ao converter este arquivo." };
  }
  self.postMessage(reply, { transfer: reply.ok ? [reply.bytes.buffer as ArrayBuffer] : [] });
};
