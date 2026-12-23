import type { WorkbookSpec } from "@xlsx-copilot/core";
import { useCallback, useRef, useState } from "react";
import { applyCommand, type Command } from "./commands.ts";
import { EditError } from "./edit-error.ts";
import { createHistory, historyReducer, type HistoryAction } from "./history.ts";
import { INITIAL_DOCUMENT } from "./initial.ts";

/** O documento aberto e seu histórico. `onError` recebe a explicação de uma edição recusada. */
export function useDocument(onError: (message: string) => void) {
  const [history, setHistory] = useState(() => createHistory(INITIAL_DOCUMENT));
  // Um mesmo gesto pode gerar vários comandos, e cada um parte do resultado do
  // anterior, antes mesmo de a tela ser redesenhada.
  const latest = useRef(history);

  const dispatch = useCallback((action: HistoryAction) => {
    latest.current = historyReducer(latest.current, action);
    setHistory(latest.current);
  }, []);

  /** Executa uma edição. Devolve falso se ela não puder ser feita, e nada muda. */
  const run = useCallback(
    (command: Command, mergeKey?: string): boolean => {
      try {
        const spec = applyCommand(latest.current.present, command);
        dispatch({ type: "edit", spec, ...(mergeKey !== undefined && { mergeKey }) });
        return true;
      } catch (error) {
        if (!(error instanceof EditError)) throw error;
        onError(error.message);
        return false;
      }
    },
    [dispatch, onError],
  );

  return {
    spec: history.present,
    canUndo: history.past.length > 0,
    canRedo: history.future.length > 0,
    run,
    undo: useCallback(() => dispatch({ type: "undo" }), [dispatch]),
    redo: useCallback(() => dispatch({ type: "redo" }), [dispatch]),
    load: useCallback((spec: WorkbookSpec) => dispatch({ type: "load", spec }), [dispatch]),
  };
}
