import type { WorkbookSpec } from "@xlsx-copilot/core";
import type { Loss } from "@xlsx-copilot/reader";
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { flushSync } from "react-dom";
import type { MenuCommand, SaveResult } from "../../shared/desktop-api.ts";
import { INITIAL_DOCUMENT } from "../document/initial.ts";
import { createXlsx } from "../export/xlsx.ts";
import { openXlsx } from "./open-xlsx.ts";

/** Teclas que concluem ou cancelam a digitação na grade sem tirar o foco do campo. */
const ENDS_TYPING = new Set(["Enter", "Tab", "Escape", "ArrowUp", "ArrowDown"]);

export interface Notice {
  kind: "info" | "error";
  text: string;
}

/** Um comando do menu, ou um começo escolhido na tela inicial. */
export type ProjectAction = MenuCommand | { recent: string } | { template: WorkbookSpec };

/** Nome mostrado enquanto o projeto não foi salvo. */
const UNTITLED = "Sem título";

export interface ImportReport {
  name: string;
  losses: Loss[];
}

interface ProjectOptions {
  spec: WorkbookSpec;
  /** Troca o documento inteiro, ao criar ou abrir um projeto. */
  onLoad: (spec: WorkbookSpec) => void;
  onUndo: () => void;
  onRedo: () => void;
  onNotice: (notice: Notice | null) => void;
  /** Uma planilha do Excel foi aberta, talvez sem tudo que ela tinha. */
  onImport: (report: ImportReport) => void;
}

/**
 * Ciclo de vida do projeto: novo, abrir, salvar, exportar e fechar. Cuida de
 * nunca perder alterações sem perguntar.
 */
export function useProject({ spec, onLoad, onUndo, onRedo, onNotice: setNotice, onImport }: ProjectOptions) {
  /** O documento como está no disco. Comparar a referência basta: cada edição cria outro. */
  const [saved, setSaved] = useState(spec);
  const [name, setName] = useState(UNTITLED);
  const [typing, setTyping] = useState(false);
  const latest = useRef({ spec, saved });
  const busy = useRef(false);
  const unsaved = spec !== saved;

  useLayoutEffect(() => {
    latest.current = { spec, saved };
  }, [spec, saved]);

  useEffect(() => window.desktop.setUnsaved(unsaved || typing), [unsaved, typing]);

  // Alguns campos só gravam no documento ao perder o foco. Até lá o documento
  // não mudou, e sem isto a janela fecharia sem perguntar.
  useEffect(() => {
    const start = () => setTyping(true);
    const stop = () => setTyping(false);
    const onKeyDown = (event: KeyboardEvent) => {
      if (ENDS_TYPING.has(event.key)) stop();
    };
    window.addEventListener("input", start);
    window.addEventListener("focusout", stop);
    window.addEventListener("mousedown", stop);
    window.addEventListener("keydown", onKeyDown);
    return () => {
      window.removeEventListener("input", start);
      window.removeEventListener("focusout", stop);
      window.removeEventListener("mousedown", stop);
      window.removeEventListener("keydown", onKeyDown);
    };
  }, []);

  const execute = useCallback(
    async (action: ProjectAction) => {
      // Um segundo Ctrl+S com a janela de salvar aberta não deve abrir outra.
      if (busy.current) return;
      busy.current = true;
      finishTyping();
      setNotice(null);

      const report = (result: SaveResult, success: string) => {
        if (result.status === "saved") setNotice({ kind: "info", text: success });
        if (result.status === "failed") setNotice({ kind: "error", text: result.message });
        return result.status === "saved";
      };
      const save = async (as: boolean) => {
        const { spec: current } = latest.current;
        const result = await window.desktop.saveProject(current, { as });
        const done = report(result, "Projeto salvo.");
        if (result.status === "saved") setName(result.name);
        // Marca o que foi gravado, e não o atual: pode ter havido edição no meio.
        if (done) setSaved(current);
        return done;
      };
      /** Resolve as alterações pendentes. `false` significa que o usuário desistiu. */
      const canLeave = async () => {
        if (latest.current.spec === latest.current.saved) return true;
        const answer = await window.desktop.askToSave();
        return answer === "save" ? save(false) : answer === "discard";
      };
      const load = (next: WorkbookSpec) => {
        onLoad(next);
        setSaved(next);
      };

      const command = typeof action === "string" ? action : "recent" in action ? "open" : "new";
      try {
        switch (command) {
          case "new":
            if (!(await canLeave())) break;
            await window.desktop.startNewProject();
            load(typeof action === "object" && "template" in action ? action.template : INITIAL_DOCUMENT);
            setName(UNTITLED);
            break;
          case "open": {
            if (!(await canLeave())) break;
            const result = await (typeof action === "object" && "recent" in action ? window.desktop.openRecent(action.recent) : window.desktop.openProject());
            if (result.status === "opened") {
              load(result.spec);
              setName(result.name);
            }
            if (result.status === "xlsx") {
              setNotice({ kind: "info", text: `Abrindo ${result.name}…` });
              const read = await openXlsx(result.bytes, result.name);
              if (read.ok) {
                await window.desktop.finishImport();
                load(read.spec);
                setName(result.name);
                onImport({ name: result.name, losses: read.losses });
                setNotice({ kind: "info", text: "Planilha aberta como cópia. O arquivo original não será alterado." });
              } else setNotice({ kind: "error", text: read.message });
            }
            if (result.status === "failed") setNotice({ kind: "error", text: result.message });
            break;
          }
          case "save":
          case "saveAs":
            await save(command === "saveAs");
            break;
          case "export": {
            const bytes = await createXlsx(latest.current.spec);
            if (bytes) report(await window.desktop.exportXlsx(bytes), "Arquivo do Excel exportado.");
            else setNotice({ kind: "error", text: "Corrija os problemas antes de exportar." });
            break;
          }
          case "undo":
            onUndo();
            break;
          case "redo":
            onRedo();
            break;
          case "close":
            if (await canLeave()) window.desktop.closeWindow();
            break;
        }
      } catch (error) {
        console.error(error);
        setNotice({ kind: "error", text: "Algo deu errado. Seu projeto continua aberto; tente de novo." });
      } finally {
        busy.current = false;
      }
    },
    [onLoad, onUndo, onRedo, setNotice, onImport],
  );

  useEffect(() => window.desktop.onMenuCommand((command) => void execute(command)), [execute]);

  return { execute, name, unsaved: unsaved || typing };
}

/**
 * Conclui a digitação em andamento. Os atalhos do menu não tiram o foco do
 * campo, e sem isto Ctrl+S salvaria sem o que está sendo digitado.
 */
function finishTyping(): void {
  const field = document.activeElement;
  if (!(field instanceof HTMLElement)) return;
  flushSync(() => field.blur());
  field.focus({ preventScroll: true });
}
