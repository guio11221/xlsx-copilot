import { parentPort } from "node:worker_threads";
import { ConversionError, convertToDocument, convertToXlsx, type ConversionReport } from "@xlsx-copilot/converter";
import { compileWorkbook, type Problem, type WorkbookSpec } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import type { Reply } from "./thread-pool.ts";

/** O que se pode pedir a uma thread. */
export type Work =
  /** Gera o arquivo de um documento, ou só o confere. */
  | { kind: "generate" | "validate"; input: unknown }
  /** Converte um arquivo de outro formato em .xlsx ou no documento em JSON. */
  | { kind: "convert" | "read"; source: Uint8Array; name: string };

export type Task = Work & { maxCells: number };

export interface TaskSuccess {
  ok: true;
  bytes?: Uint8Array;
  spec?: WorkbookSpec;
  report?: ConversionReport;
}

export type TaskResult =
  | TaskSuccess
  | { ok: false; problems: Problem[]; truncated: boolean }
  /** O arquivo não dá para ler. A mensagem é para quem o enviou. */
  | { ok: false; unreadable: string };

/** Executa um pedido em uma thread separada. É o único lugar da API que usa o motor. */
async function runTask(task: Task): Promise<TaskResult> {
  const { maxCells } = task;
  if ("source" in task) {
    const { source, name } = task;
    try {
      return { ok: true, ...(await (task.kind === "convert" ? convertToXlsx : convertToDocument)(source, { maxCells, name })) };
    } catch (error) {
      if (error instanceof ConversionError) return { ok: false, unreadable: error.message };
      throw error;
    }
  }
  const result = compileWorkbook(task.input, { maxCells });
  if (!result.ok) return result;
  return task.kind === "validate" ? { ok: true } : { ok: true, bytes: await writeXlsx(result.workbook) };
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
