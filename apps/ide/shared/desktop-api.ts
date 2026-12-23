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

/** Um arquivo da lista de recentes. O caminho serve só para mostrar: para abrir, usa-se o `id`. */
export interface RecentFile {
  id: string;
  name: string;
  fileName: string;
  folder: string;
  kind: "xlsx" | "project";
  /** Quando foi aberto ou salvo pela última vez, em milissegundos. */
  usedAt: number;
  pinned: boolean;
}

/** Um arquivo escolhido para converter. O caminho completo fica no processo principal. */
export interface ConversionFile {
  id: string;
  name: string;
  fileName: string;
  folder: string;
}

export type Failed = { status: "failed"; message: string };

/**
 * Tudo que a tela pode pedir ao sistema. A lista é curta de propósito: a tela
 * não tem acesso ao disco e nunca informa caminhos. Quem escolhe o arquivo é o
 * usuário, na janela do sistema ou entre os recentes, e só o processo principal sabe onde ele está.
 */
export interface DesktopApi {
  openProject(): Promise<OpenResult>;
  /** Os fixados primeiro e, em cada grupo, os mais recentes. */
  listRecent(): Promise<RecentFile[]>;
  openRecent(id: string): Promise<OpenResult>;
  pinRecent(id: string, pinned: boolean): Promise<void>;
  /** Tira da lista, sem mexer no arquivo. */
  removeRecent(id: string): Promise<void>;
  /** Avisa que a planilha lida virou o documento atual. Sem arquivo de projeto: salvar pergunta onde. */
  finishImport(): Promise<void>;
  /** Grava no arquivo atual. Sem arquivo atual, ou com `as`, pergunta onde. */
  saveProject(spec: WorkbookSpec, options: { as: boolean }): Promise<SaveResult>;
  /** Esquece o arquivo atual, para o próximo salvamento perguntar onde. */
  startNewProject(): Promise<void>;
  /** Pergunta quais arquivos converter. Vazio se o usuário desistir. */
  chooseConversions(): Promise<ConversionFile[]>;
  readConversion(id: string): Promise<{ status: "read"; bytes: Uint8Array } | Failed>;
  /** Grava o .xlsx ao lado do original, com outro nome se já houver um. */
  saveConversion(id: string, bytes: Uint8Array): Promise<{ status: "saved"; fileName: string } | Failed>;
  /** Abre a pasta do arquivo convertido, com ele selecionado. */
  showConversion(id: string): void;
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
  listRecent: "recent:list",
  openRecent: "recent:open",
  pinRecent: "recent:pin",
  removeRecent: "recent:remove",
  finishImport: "project:finish-import",
  save: "project:save",
  startNew: "project:new",
  export: "project:export",
  chooseConversions: "convert:choose",
  readConversion: "convert:read",
  saveConversion: "convert:save",
  showConversion: "convert:show",
  askToSave: "project:ask-to-save",
  unsaved: "window:unsaved",
  close: "window:close",
  edit: "window:edit",
  menu: "menu:command",
} as const;
