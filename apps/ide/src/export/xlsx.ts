import type { WorkbookSpec } from "@xlsx-copilot/core";
import type { BuildReply } from "./worker.ts";

export interface BuildRequest {
  spec: WorkbookSpec;
  /** Guarda o documento dentro do arquivo, para reabrir com as tabelas e os totais. */
  keepsDocument: boolean;
}

export interface BuiltXlsx {
  bytes: Uint8Array;
  /** O documento tem problemas, e o que eles afetam ficou de fora das células. */
  hasProblems: boolean;
}

/** Gera o conteúdo do .xlsx fora da tela, que continua respondendo enquanto isso. */
export function buildXlsx(request: BuildRequest): Promise<BuiltXlsx> {
  const worker = new Worker(new URL("./worker.ts", import.meta.url), { type: "module" });
  return new Promise<BuiltXlsx>((resolve, reject) => {
    worker.onmessage = ({ data }: MessageEvent<BuildReply>) => (data.ok ? resolve(data) : reject(new Error(data.message)));
    worker.onerror = (event) => reject(new Error(event.message || "A gravação parou."));
    worker.postMessage(request);
  }).finally(() => worker.terminate());
}
