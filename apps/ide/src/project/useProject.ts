import type { WorkbookSpec } from "@xlsx-copilot/core";
import type { Loss } from "@xlsx-copilot/reader";
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { flushSync } from "react-dom";
import type { ChosenFile, MenuCommand } from "../../shared/desktop-api.ts";
import { INITIAL_DOCUMENT } from "../document/initial.ts";
import { buildXlsx } from "../export/xlsx.ts";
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

/** Nome mostrado enquanto a planilha não foi salva. */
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
 * Ciclo de vida do documento: novo, abrir, salvar, exportar e fechar. Cuida de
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
  const isSaving = useRef(false);
  /** Pediram para sair no meio de outra coisa: `now` já respondeu à pergunta sobre salvar; `ask` ainda não. */
  const closesNext = useRef<"now" | "ask" | null>(null);
  const [saving, setSaving] = useState(false);
  /** Se há onde gravar e o que já se fez com ele, para a pergunta ao sair ser precisa. */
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
    (first: ProjectAction) => {
      const perform = async (action: ProjectAction): Promise<void> => {
      // Um segundo Ctrl+S com a janela de salvar aberta não deve abrir outra.
      if (busy.current) {
        const { loading: current } = latest.current;
        if (action !== "close") return;
        if (!current?.cancel) {
          // Uma gravação não é interrompida. A saída espera por ela.
          if (isSaving.current) closesNext.current = "ask";
          return;
        }
        closesNext.current = "now";
        return current.cancel();
      }
      if (action !== "close" && hasOpenDialog()) return;
      busy.current = true;
      finishTyping();
      setNotice(null);

      /** @param blocks impede de editar enquanto grava, porque o documento vai sair da tela em seguida */
      const save = async (as: boolean, blocks = false) => {
        const { spec: current } = latest.current;
        const target = await window.desktop.chooseSaveTarget({ as });
        if (target.status === "failed") setNotice({ kind: "error", text: target.message });
        if (target.status !== "chosen") return false;
        const { fileName } = target;
        isSaving.current = true;
        setSaving(true);
        if (blocks) setLoading({ title: `Salvando ${fileName}`, step: "Gravando a planilha…", done: null });
        const { bytes, hasProblems } = await buildXlsx({ spec: current, keepsDocument: true });
        const result = await window.desktop.saveDocument(bytes);
        isSaving.current = false;
        setSaving(false);
        if (blocks) setLoading(null);
        if (result.status === "failed") setNotice({ kind: "error", text: `${fileName} não foi salvo. ${result.message}` });
        if (result.status !== "saved") return false;
        setNotice({ kind: "info", text: hasProblems ? `${fileName} salvo. Corrija os problemas apontados para ele ficar completo também no Excel.` : `${fileName} salvo.` });
        setName(result.name);
        // Marca o que foi gravado, e não o atual: pode ter havido edição no meio.
        setSaved(current);
        file.current = { ...file.current, hasFile: true, savedAt: Date.now() };
        return true;
      };
      /** Resolve as alterações pendentes. `false` significa que o usuário desistiu. */
      const canLeave = async (reason: SaveQuestion["reason"]) => {
        const { spec: current, saved: onDisk, name: currentName } = latest.current;
        if (current === onDisk) return true;
        const { hasFile, savedAt, exported } = file.current;
        const exportedTo = exported?.spec === current ? exported.name : null;
        const answer = await new Promise<SaveAnswer>((resolve) => setQuestion({ name: currentName, reason, hasFile, savedAt, exportedTo, answer: resolve }));
        setQuestion(null);
        return answer === "save" ? save(false, true) : answer === "discard";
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
        const show = (step: string, done: number | null) => setLoading({ title: `Abrindo ${fileName}`, step, done, cancel: () => stop.abort() });
        show("Lendo o arquivo…", null);
        const result = await window.desktop.readChosen();
        if (stop.signal.aborted) return;
        if (result.status === "failed") return setNotice({ kind: "error", text: `${fileName} não foi aberto. ${result.message}` });
        const read =
          result.status === "opened"
            ? { ok: true as const, spec: result.spec, losses: [], isOwn: false }
            : await openXlsx(result, { signal: stop.signal, onProgress: ({ done, sheet }) => show(sheet ? describeSheet(sheet) : "Conferindo as fórmulas…", done) });
        if (!read) return;
        if (!read.ok) return setNotice({ kind: "error", text: `${fileName} não foi aberto. ${read.message}` });
        // Daqui em diante a tela fica ocupada calculando. O aviso precisa aparecer antes.
        setLoading({ title: `Abrindo ${fileName}`, step: "Montando a planilha…", done: 1 });
        await nextPaint();
        await window.desktop.finishOpen({ isOwn: read.isOwn });
        // Um .xls ou um .csv não guardam o que o aplicativo salva, mesmo que o conteúdo seja nosso.
        const hasFile = read.isOwn && /\.xlsx$/i.test(fileName);
        load(read.spec, result.name, hasFile);
        if (read.losses.length > 0) onImport({ name: result.name, losses: read.losses });
        if (!hasFile) setNotice({ kind: "info", text: "Aberta como cópia: ao salvar, você escolhe o nome do novo arquivo .xlsx." });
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
            const { bytes, hasProblems } = await buildXlsx({ spec: current, keepsDocument: false });
            if (hasProblems) {
              setNotice({ kind: "error", text: "Corrija os problemas antes de exportar." });
              break;
            }
            const result = await window.desktop.exportCopy(bytes, current);
            if (result.status === "failed") setNotice({ kind: "error", text: result.message });
            if (result.status === "saved") {
              setNotice({ kind: "info", text: `Cópia gravada em ${result.fileName}.` });
              file.current = { ...file.current, exported: { spec: current, name: result.fileName } };
            }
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
        setNotice({ kind: "error", text: "Algo deu errado. Sua planilha continua aberta; tente de novo." });
      } finally {
        setLoading(null);
        setSaving(false);
        isSaving.current = false;
        busy.current = false;
        const next = closesNext.current;
        closesNext.current = null;
        if (next === "now") window.desktop.closeWindow();
        // Pode ter havido outra edição durante a gravação.
        if (next === "ask") void perform("close");
      }
      };
      return perform(first);
    },
    [onLoad, onUndo, onRedo, setNotice, onImport],
  );

  useEffect(() => window.desktop.onMenuCommand((command) => void execute(command)), [execute]);

  return { execute, name, unsaved: unsaved || typing, question, loading, saving };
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
