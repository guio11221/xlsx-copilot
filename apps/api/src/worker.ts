import { parentPort } from "node:worker_threads";
import { compileWorkbook, type CompileFailure } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import type { Reply } from "./thread-pool.ts";

export interface Task {
  input: unknown;
  maxCells: number;
  /** Se falso, só valida. */
  generate: boolean;
}

export type TaskResult = CompileFailure | { ok: true; bytes?: Uint8Array };

/** Executa um pedido em uma thread separada. É o único lugar da API que usa o motor. */
async function runTask({ input, maxCells, generate }: Task): Promise<TaskResult> {
  const result = compileWorkbook(input, { maxCells });
  if (!result.ok) return result;
  if (!generate) return { ok: true };
  return { ok: true, bytes: await writeXlsx(result.workbook) };
}

parentPort!.on("message", (task: Task) => {
  void runTask(task).then(
    (value) => {
      // O arquivo muda de dono em vez de ser copiado entre as threads.
      const files = value.ok && value.bytes ? [value.bytes.buffer as ArrayBuffer] : [];
      parentPort!.postMessage({ ok: true, value } satisfies Reply<TaskResult>, files);
    },
    (error: unknown) => parentPort!.postMessage({ ok: false, error } satisfies Reply<TaskResult>),
  );
});
