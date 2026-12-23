import { Piscina } from "piscina";
import type { Config } from "./config.ts";
import { ApiError } from "./errors.ts";
import type { Task, TaskResult } from "./worker.ts";

/** Memória de cada thread. Um documento no limite de células cabe com folga. */
const WORKER_MEMORY_MB = 1024;

export interface Pool {
  run(input: unknown, options: { generate: boolean }): Promise<TaskResult>;
  close(): Promise<void>;
}

/**
 * Threads que geram os arquivos. Gerar ocupa o processador por segundos, e na
 * thread principal isso pararia todos os outros pedidos. Além disso, só uma
 * thread separada pode ser interrompida quando demora ou usa memória demais.
 */
export function createPool(config: Config): Pool {
  const pool = new Piscina<Task, TaskResult>({
    filename: new URL("./worker.ts", import.meta.url).href,
    minThreads: 1,
    maxThreads: config.workers,
    resourceLimits: { maxOldGenerationSizeMb: WORKER_MEMORY_MB },
  });
  // Uma thread interrompida também avisa aqui. O pedido já recebe o erro em
  // `run`, e sem um ouvinte o Node encerraria o servidor.
  pool.on("error", () => {});

  let pending = 0;
  return {
    async run(input, { generate }) {
      // Recusar logo é melhor do que aceitar e deixar o tempo esgotar na fila.
      if (pending >= config.workers + config.maxQueue) {
        throw new ApiError(503, "BUSY", "O servidor está ocupado. Tente de novo em alguns segundos.");
      }
      pending++;
      const signal = AbortSignal.timeout(config.timeoutMs);
      try {
        return await pool.run({ input, maxCells: config.maxCells, generate }, { signal });
      } catch (error) {
        throw toApiError(error, signal.aborted);
      } finally {
        pending--;
      }
    },
    close: () => pool.destroy(),
  };
}

function toApiError(error: unknown, timedOut: boolean): unknown {
  if (timedOut) return new ApiError(503, "TIMEOUT", "A geração demorou demais. Divida o documento em partes menores.");
  if ((error as { code?: string }).code === "ERR_WORKER_OUT_OF_MEMORY") {
    return new ApiError(413, "TOO_LARGE", "O documento usa memória demais. Divida-o em partes menores.");
  }
  return error;
}
