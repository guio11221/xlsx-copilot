import type { WorkbookSpec } from "@xlsx-copilot/core";

const MAX_STEPS = 200;

/**
 * O documento e seus estados anteriores. Guardar o documento inteiro a cada
 * passo é barato porque os comandos reaproveitam tudo que não mudou.
 */
export interface History {
  past: WorkbookSpec[];
  present: WorkbookSpec;
  future: WorkbookSpec[];
  /** Identifica a última edição, para juntar as seguintes a ela. */
  mergeKey: string | null;
}

export type HistoryAction =
  /** Edições seguidas com o mesmo `mergeKey` viram um só passo do desfazer. */
  | { type: "edit"; spec: WorkbookSpec; mergeKey?: string }
  /** Começa outro documento, sem histórico. */
  | { type: "load"; spec: WorkbookSpec }
  | { type: "undo" }
  | { type: "redo" };

export function createHistory(present: WorkbookSpec): History {
  return { past: [], present, future: [], mergeKey: null };
}

export function historyReducer(history: History, action: HistoryAction): History {
  const { past, present, future } = history;
  switch (action.type) {
    case "edit": {
      const next = action.spec;
      if (next === present) return history;
      const mergeKey = action.mergeKey ?? null;
      const merges = mergeKey !== null && mergeKey === history.mergeKey;
      return { past: merges ? past : [...past, present].slice(-MAX_STEPS), present: next, future: [], mergeKey };
    }
    case "load":
      return createHistory(action.spec);
    case "undo": {
      const previous = past.at(-1);
      if (!previous) return history;
      return { past: past.slice(0, -1), present: previous, future: [present, ...future], mergeKey: null };
    }
    case "redo": {
      const [next, ...rest] = future;
      if (!next) return history;
      return { past: [...past, present], present: next, future: rest, mergeKey: null };
    }
  }
}
