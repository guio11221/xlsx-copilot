import type { Area, FunctionName } from "@xlsx-copilot/core";
import { FUNCTIONS } from "@xlsx-copilot/core";
import { useCallback, useRef, useState } from "react";
import { acceptsReference, checkFormula, formatArea } from "./references.ts";

export type EditorField = "cell" | "bar";

export interface Editing {
  text: string;
  /**
   * `enter` é a digitação direta, em que as setas concluem e mudam de célula.
   * `edit` vem do F2 ou de um clique, e nela as setas andam pelo texto.
   */
  mode: "enter" | "edit";
  field: EditorField;
  /** Trecho com o endereço inserido pelo mouse, que o próximo clique substitui. */
  pointed: { start: number; end: number } | null;
  error: string | null;
}

interface CellEditorOptions {
  /** Grava o texto. Devolve falso se a edição não puder ser feita. */
  onCommit: (text: string) => boolean;
  /** Abas que as fórmulas podem citar. */
  sheetNames: readonly string[];
}

/** Estado da digitação em uma célula, comum ao campo na grade e à barra de fórmulas. */
export function useCellEditor({ onCommit, sheetNames }: CellEditorOptions) {
  const [editing, setEditing] = useState<Editing | null>(null);
  // Vários eventos podem chegar antes de a tela ser redesenhada, e cada um
  // precisa enxergar o efeito do anterior.
  const latest = useRef<Editing | null>(null);
  const original = useRef("");
  const [caret, setCaret] = useState(0);
  const caretNow = useRef(0);
  /** Onde o cursor deve ficar depois de o texto mudar por fora do campo. */
  const [wantedCaret, setWantedCaret] = useState<{ at: number } | null>(null);

  const update = useCallback((next: Editing | null) => {
    latest.current = next;
    setEditing(next);
  }, []);
  const moveCaret = useCallback((at: number) => {
    caretNow.current = at;
    setCaret(at);
  }, []);
  const placeCaret = useCallback(
    (at: number) => {
      moveCaret(at);
      setWantedCaret({ at });
    },
    [moveCaret],
  );

  const start = useCallback(
    (text: string, originalText: string, mode: Editing["mode"], field: EditorField) => {
      original.current = originalText;
      update({ text, mode, field, pointed: null, error: null });
    },
    [update],
  );

  const change = useCallback(
    (text: string, at: number) => {
      const current = latest.current;
      if (!current) return;
      moveCaret(at);
      update({ ...current, text, pointed: null, error: null });
    },
    [moveCaret, update],
  );

  const setText = useCallback(
    (text: string, at: number, pointed: Editing["pointed"] = null) => {
      const current = latest.current;
      if (!current) return;
      update({ ...current, text, pointed, error: null });
      placeCaret(at);
    },
    [placeCaret, update],
  );

  const cancel = useCallback(() => update(null), [update]);

  /**
   * Conclui a edição. Uma fórmula com erro continua aberta para correção, a
   * não ser que `force` seja usado, quando o usuário já foi para outro lugar.
   */
  const commit = useCallback(
    (force = false): boolean => {
      const current = latest.current;
      if (!current) return true;
      if (current.text === original.current) {
        update(null);
        return true;
      }
      const { text, error } = checkFormula(current.text, sheetNames);
      if (error && !force) {
        update({ ...current, error });
        return false;
      }
      // Limpa antes de gravar: gravar pode mover o foco e disparar outro commit.
      update(null);
      if (onCommit(text)) return true;
      if (!force) update(current);
      return false;
    },
    [onCommit, sheetNames, update],
  );

  /** Diz se um clique em uma célula agora entraria na fórmula. */
  const canPoint = useCallback((): boolean => {
    const current = latest.current;
    return current !== null && (current.pointed !== null || acceptsReference(current.text, caretNow.current));
  }, []);

  /** Insere na fórmula o endereço de uma área clicada. Falso se não couber ali. `prefix` traz o nome de outra aba. */
  const point = useCallback(
    (area: Area, begin: boolean, prefix = ""): boolean => {
      const current = latest.current;
      if (!current) return false;
      const at = caretNow.current;
      const replaces = current.pointed && (!begin || current.pointed.end === at) ? current.pointed : null;
      if (!replaces && !acceptsReference(current.text, at)) return false;
      const { start, end } = replaces ?? { start: at, end: at };
      const reference = prefix + formatArea(area);
      const next = { start, end: start + reference.length };
      setText(current.text.slice(0, start) + reference + current.text.slice(end), next.end, next);
      return true;
    },
    [setText],
  );

  const insertFunction = useCallback(
    (name: FunctionName, start: number) => {
      const current = latest.current;
      if (!current) return;
      const inserted = `${FUNCTIONS[name].portuguese}(`;
      setText(current.text.slice(0, start) + inserted + current.text.slice(caretNow.current), start + inserted.length);
    },
    [setText],
  );

  const setField = useCallback(
    (field: EditorField) => {
      const current = latest.current;
      if (current && current.field !== field) update({ ...current, field, mode: "edit" });
    },
    [update],
  );

  return { editing, latest, caret, wantedCaret, start, change, setText, moveCaret, placeCaret, cancel, commit, canPoint, point, insertFunction, setField };
}

export type CellEditor = ReturnType<typeof useCellEditor>;
