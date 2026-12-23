import type { ReadProgress } from "@xlsx-copilot/reader";
import type { OpenedXlsx, OpenReply, OpenRequest } from "./open-worker.ts";

interface OpenOptions {
  onProgress: (progress: ReadProgress) => void;
  signal: AbortSignal;
}

/**
 * Traduz uma planilha de outro programa. `name` dá nome à aba nos formatos sem
 * abas. Devolve `null` se o usuário desistir.
 */
export function openXlsx(request: OpenRequest, { onProgress, signal }: OpenOptions): Promise<OpenedXlsx | null> {
  const worker = new Worker(new URL("./open-worker.ts", import.meta.url), { type: "module" });
  return new Promise<OpenedXlsx | null>((resolve, reject) => {
    worker.onmessage = ({ data }: MessageEvent<OpenReply>) => {
      if (data.type === "progress") onProgress(data.progress);
      else resolve(data.result);
    };
    worker.onerror = (event) => reject(new Error(event.message || "A leitura parou."));
    if (signal.aborted) resolve(null);
    signal.addEventListener("abort", () => resolve(null));
    worker.postMessage(request, [request.bytes.buffer as ArrayBuffer]);
    // Encerrar também interrompe a leitura, e devolve a memória usada.
  }).finally(() => worker.terminate());
}
