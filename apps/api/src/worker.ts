import { compileWorkbook, type CompileFailure } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";

export interface Task {
  input: unknown;
  maxCells: number;
  /** Se falso, só valida. */
  generate: boolean;
}

export type TaskResult = CompileFailure | { ok: true; bytes?: Uint8Array };

/** Executa um pedido em uma thread separada. É o único lugar da API que usa o motor. */
export default async function runTask({ input, maxCells, generate }: Task): Promise<TaskResult> {
  const result = compileWorkbook(input, { maxCells });
  if (!result.ok) return result;
  if (!generate) return { ok: true };
  return { ok: true, bytes: await writeXlsx(result.workbook) };
}
