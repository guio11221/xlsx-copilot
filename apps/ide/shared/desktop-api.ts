import type { WorkbookSpec } from "@xlsx-copilot/core";

/** Ações do menu do aplicativo que a tela executa. */
export type MenuCommand = "new" | "open" | "save" | "saveAs" | "export" | "undo" | "redo" | "close";

export type OpenResult =
  | { status: "opened"; name: string; spec: WorkbookSpec }
  /** Uma planilha do Excel, ainda por traduzir. O projeto atual continua aberto até `finishImport`. */
  | { status: "xlsx"; name: string; bytes: Uint8Array }
  | { status: "failed"; message: string }
  | { status: "canceled" };

export type SaveResult = { status: "saved"; name: string } | { status: "failed"; message: string } | { status: "canceled" };

/**
 * Tudo que a tela pode pedir ao sistema. A lista é curta de propósito: a tela
 * não tem acesso ao disco e nunca informa caminhos. Quem escolhe o arquivo é o
 * usuário, na janela do sistema, e só o processo principal sabe onde ele está.
 */
export interface DesktopApi {
  openProject(): Promise<OpenResult>;
  /** Avisa que a planilha lida virou o documento atual. Sem arquivo de projeto: salvar pergunta onde. */
  finishImport(): Promise<void>;
  /** Grava no arquivo atual. Sem arquivo atual, ou com `as`, pergunta onde. */
  saveProject(spec: WorkbookSpec, options: { as: boolean }): Promise<SaveResult>;
  /** Esquece o arquivo atual, para o próximo salvamento perguntar onde. */
  startNewProject(): Promise<void>;
  exportXlsx(bytes: Uint8Array): Promise<SaveResult>;
  /** Recorta, copia ou cola como o atalho faria. A tela não pode ler a área de transferência sozinha. */
  edit(action: "cut" | "copy" | "paste"): void;
  askToSave(): Promise<"save" | "discard" | "cancel">;
  /** Atualiza o título da janela e o aviso ao fechar. */
  setUnsaved(unsaved: boolean): void;
  /** Fecha sem perguntar de novo. */
  closeWindow(): void;
  /** Escuta o menu. Devolve a função que para de escutar. */
  onMenuCommand(listener: (command: MenuCommand) => void): () => void;
}

/** Nomes das mensagens entre os processos, em um lugar só para não divergirem. */
export const CHANNELS = {
  open: "project:open",
  finishImport: "project:finish-import",
  save: "project:save",
  startNew: "project:new",
  export: "project:export",
  askToSave: "project:ask-to-save",
  unsaved: "window:unsaved",
  close: "window:close",
  edit: "window:edit",
  menu: "menu:command",
} as const;
