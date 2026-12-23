import type { ConversionReport } from "@xlsx-copilot/converter";
import { useCallback, useRef, useState } from "react";
import type { ConversionFile } from "../../shared/desktop-api.ts";
import type { ConversionReply, ConversionRequest } from "./worker.ts";

export type ConversionState =
  | { status: "waiting" | "running" }
  | { status: "done"; fileName: string; report: ConversionReport }
  | { status: "failed"; message: string };

export type ConversionItem = ConversionFile & { state: ConversionState };

/**
 * Fila de conversão. Fica acima da tela inicial, para continuar se o usuário
 * voltar à planilha no meio.
 */
export function useConversions() {
  const [items, setItems] = useState<ConversionItem[]>([]);
  const queue = useRef<ConversionFile[]>([]);
  const isRunning = useRef(false);

  const choose = useCallback(async () => {
    const files = await window.desktop.chooseConversions();
    if (files.length === 0) return;
    queue.current.push(...files);
    setItems((all) => [...all, ...files.map((file): ConversionItem => ({ ...file, state: { status: "waiting" } }))]);
    if (isRunning.current) return;
    isRunning.current = true;
    // Um por vez: arquivos grandes ao mesmo tempo disputariam a memória.
    for (let file = queue.current.shift(); file; file = queue.current.shift()) {
      const { id } = file;
      const update = (state: ConversionState) => setItems((all) => all.map((item) => (item.id === id ? { ...item, state } : item)));
      update({ status: "running" });
      try {
        update(await convert(file));
      } catch (error) {
        console.error(error);
        update({ status: "failed", message: "Algo deu errado ao converter este arquivo." });
      }
    }
    isRunning.current = false;
  }, []);

  const clear = useCallback(() => setItems((all) => all.filter(({ state }) => state.status === "waiting" || state.status === "running")), []);

  return { items, choose, clear };
}

async function convert({ id, name }: ConversionFile): Promise<ConversionState> {
  const source = await window.desktop.readConversion(id);
  if (source.status === "failed") return source;
  const reply = await runWorker({ bytes: source.bytes, name });
  if (!reply.ok) return { status: "failed", message: reply.message };
  const saved = await window.desktop.saveConversion(id, reply.bytes);
  return saved.status === "failed" ? saved : { status: "done", fileName: saved.fileName, report: reply.report };
}

/** Uma por arquivo: ao encerrar, toda a memória usada é devolvida. */
function runWorker(request: ConversionRequest): Promise<ConversionReply> {
  const worker = new Worker(new URL("./worker.ts", import.meta.url), { type: "module" });
  return new Promise<ConversionReply>((resolve, reject) => {
    worker.onmessage = ({ data }: MessageEvent<ConversionReply>) => resolve(data);
    worker.onerror = (event) => reject(new Error(event.message || "A conversão parou."));
    worker.postMessage(request, [request.bytes.buffer as ArrayBuffer]);
  }).finally(() => worker.terminate());
}
