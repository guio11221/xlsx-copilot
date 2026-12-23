import type { WorkbookSpec } from "@xlsx-copilot/core";
import type { Loss } from "@xlsx-copilot/reader";
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { flushSync } from "react-dom";
import type { ChosenFile, MenuCommand, SaveResult } from "../../shared/desktop-api.ts";
import { INITIAL_DOCUMENT } from "../document/initial.ts";
import { createXlsx } from "../export/xlsx.ts";
import { hasOpenDialog } from "../shell/Dialog.tsx";
import type { Loading } from "./LoadingDialog.tsx";
import { openXlsx } from "./open-xlsx.ts";
import type { SaveAnswer, SaveQuestion } from "./SaveDialog.tsx";

/** Teclas que concluem ou cancelam a digitação na grade sem tirar o foco do campo. */
const ENDS_TYPING = new Set(["Enter", "Tab", "Escape", "ArrowUp", "ArrowDown"]);

export interface Notice {
  kind: "info" | "error";
  text: string;
}

/** Um comando do menu, um começo escolhido na tela inicial ou um arquivo solto na janela. */
export type ProjectAction = MenuCommand | { recent: string } | { dropped: File } | { template: WorkbookSpec };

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
  const [loading, setLoading] = useState<Loading | null>(null);
  const latest = useRef({ spec, saved, name, loading: null as Loading | null });
  const busy = useRef(false);
  /** Pediram para sair no meio de uma abertura, que está sendo interrompida. */
  const closesNext = useRef(false);
  /** Onde o projeto está gravado e o que já se fez com ele, para a pergunta ao sair ser precisa. */
  const file = useRef<{ hasFile: boolean; savedAt: number | null; exported: { spec: WorkbookSpec; name: string } | null }>({ hasFile: false, savedAt: null, exported: null });
  const [question, setQuestion] = useState<SaveQuestion | null>(null);
  const unsaved = spec !== saved;

  useLayoutEffect(() => {
    latest.current = { spec, saved, name, loading };
  }, [spec, saved, name, loading]);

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
      if (busy.current) {
        const { loading: current } = latest.current;
        if (action !== "close" || !current?.cancel) return;
        closesNext.current = true;
        return current.cancel();
      }
      if (action !== "close" && hasOpenDialog()) return;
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
        if (result.status !== "saved") return done;
        setName(result.name);
        // Marca o que foi gravado, e não o atual: pode ter havido edição no meio.
        setSaved(current);
        file.current = { ...file.current, hasFile: true, savedAt: Date.now() };
        return done;
      };
      /** Resolve as alterações pendentes. `false` significa que o usuário desistiu. */
      const canLeave = async (reason: SaveQuestion["reason"]) => {
        const { spec: current, saved: onDisk, name: currentName } = latest.current;
        if (current === onDisk) return true;
        const { hasFile, savedAt, exported } = file.current;
        const exportedTo = exported?.spec === current ? exported.name : null;
        const answer = await new Promise<SaveAnswer>((resolve) => setQuestion({ name: currentName, reason, hasFile, savedAt, exportedTo, answer: resolve }));
        setQuestion(null);
        return answer === "save" ? save(false) : answer === "discard";
      };
      const load = (next: WorkbookSpec, nextName: string, hasFile: boolean) => {
        onLoad(next);
        setSaved(next);
        setName(nextName);
        file.current = { hasFile, savedAt: null, exported: null };
      };
      const open = async (chosen: ChosenFile) => {
        if (chosen.status === "failed") setNotice({ kind: "error", text: chosen.message });
        if (chosen.status !== "chosen" || !(await canLeave({ type: "open", fileName: chosen.fileName }))) return;
        const { fileName } = chosen;
        const stop = new AbortController();
        const show = (step: string, done: number | null) => setLoading({ fileName, step, done, cancel: () => stop.abort() });
        show("Lendo o arquivo…", null);
        const result = await window.desktop.readChosen();
        if (stop.signal.aborted) return;
        if (result.status === "failed") return setNotice({ kind: "error", text: `${fileName} não foi aberto. ${result.message}` });
        const read =
          result.status === "opened"
            ? { ok: true as const, spec: result.spec, losses: null }
            : await openXlsx(result, { signal: stop.signal, onProgress: ({ done, sheet }) => show(sheet ? describeSheet(sheet) : "Conferindo as fórmulas…", done) });
        if (!read) return;
        if (!read.ok) return setNotice({ kind: "error", text: `${fileName} não foi aberto. ${read.message}` });
        // Daqui em diante a tela fica ocupada calculando. O aviso precisa aparecer antes.
        setLoading({ fileName, step: "Montando a planilha…", done: 1 });
        await nextPaint();
        await window.desktop.finishOpen();
        load(read.spec, result.name, result.status === "opened");
        if (read.losses) {
          onImport({ name: result.name, losses: read.losses });
          setNotice({ kind: "info", text: "Planilha aberta como cópia. O arquivo original não será alterado." });
        }
        await nextPaint();
      };

      try {
        if (typeof action === "object") {
          if ("recent" in action) await open(await window.desktop.chooseRecent(action.recent));
          else if ("dropped" in action) await open(await window.desktop.chooseDropped(action.dropped));
          else if (await canLeave({ type: "new" })) {
            await window.desktop.startNewProject();
            load(action.template, UNTITLED, false);
          }
          return;
        }
        switch (action) {
          case "new":
            if (!(await canLeave({ type: "new" }))) break;
            await window.desktop.startNewProject();
            load(INITIAL_DOCUMENT, UNTITLED, false);
            break;
          case "open":
            await open(await window.desktop.chooseFile());
            break;
          case "save":
          case "saveAs":
            await save(action === "saveAs");
            break;
          case "export": {
            const { spec: current } = latest.current;
            const bytes = await createXlsx(current);
            if (!bytes) {
              setNotice({ kind: "error", text: "Corrija os problemas antes de exportar." });
              break;
            }
            const result = await window.desktop.exportXlsx(bytes);
            if (report(result, "Arquivo do Excel exportado.") && result.status === "saved") file.current = { ...file.current, exported: { spec: current, name: `${result.name}.xlsx` } };
            break;
          }
          case "undo":
            onUndo();
            break;
          case "redo":
            onRedo();
            break;
          case "close":
            if (await canLeave({ type: "close" })) window.desktop.closeWindow();
            break;
        }
      } catch (error) {
        console.error(error);
        setNotice({ kind: "error", text: "Algo deu errado. Seu projeto continua aberto; tente de novo." });
      } finally {
        setLoading(null);
        busy.current = false;
        if (closesNext.current) {
          closesNext.current = false;
          window.desktop.closeWindow();
        }
      }
    },
    [onLoad, onUndo, onRedo, setNotice, onImport],
  );

  useEffect(() => window.desktop.onMenuCommand((command) => void execute(command)), [execute]);

  return { execute, name, unsaved: unsaved || typing, question, loading };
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

const describeSheet = ({ name, number, count }: { name: string; number: number; count: number }): string =>
  count === 1 ? `Lendo a aba ${name}…` : `Lendo a aba ${name} (${number} de ${count})…`;

/** Espera a tela ser desenhada. O segundo quadro só vem depois de o primeiro aparecer. */
const nextPaint = (): Promise<void> => new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
