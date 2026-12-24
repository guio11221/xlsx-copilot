import type { WorkbookSpec } from "@xlsx-copilot/core";

/** Ações do menu do aplicativo que a tela executa. */
export type MenuCommand = "new" | "open" | "save" | "saveAs" | "export" | "undo" | "redo" | "close";

/** O arquivo que o usuário quer abrir. Nada foi lido ainda. */
export type ChosenFile = { status: "chosen"; name: string; fileName: string } | { status: "failed"; message: string } | { status: "canceled" };

/** O conteúdo do arquivo escolhido. O documento atual continua aberto até `finishOpen`. */
export type OpenResult =
  | { status: "opened"; name: string; spec: WorkbookSpec }
  /** Uma planilha do Excel, ainda por traduzir. */
  | { status: "xlsx"; name: string; bytes: Uint8Array }
  | { status: "failed"; message: string };

/** Onde salvar. O conteúdo é preparado depois, para o usuário não esperar antes da pergunta. */
export type SaveTarget = { status: "chosen"; fileName: string } | { status: "failed"; message: string } | { status: "canceled" };

export type SaveResult = { status: "saved"; name: string; fileName: string } | { status: "failed"; message: string } | { status: "canceled" };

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
  /** Pergunta qual arquivo abrir. */
  chooseFile(): Promise<ChosenFile>;
  /** Os fixados primeiro e, em cada grupo, os mais recentes. */
  listRecent(): Promise<RecentFile[]>;
  chooseRecent(id: string): Promise<ChosenFile>;
  /** Um arquivo solto sobre a janela. */
  chooseDropped(file: File): Promise<ChosenFile>;
  /** Lê o arquivo escolhido por último. */
  readChosen(): Promise<OpenResult>;
  /** Avisa que o arquivo lido virou o documento atual. Se ele não foi salvo pelo aplicativo (`isOwn`), salvar pergunta onde. */
  finishOpen(options: { isOwn: boolean }): Promise<void>;
  pinRecent(id: string, pinned: boolean): Promise<void>;
  /** Tira da lista, sem mexer no arquivo. */
  removeRecent(id: string): Promise<void>;
  /** Decide onde salvar: no arquivo atual ou, sem um ou com `as`, onde o usuário escolher. */
  chooseSaveTarget(options: { as: boolean }): Promise<SaveTarget>;
  /** Grava o .xlsx no lugar decidido por último, que passa a ser o arquivo atual. */
  saveDocument(bytes: Uint8Array): Promise<SaveResult>;
  /** Esquece o arquivo atual, para o próximo salvamento perguntar onde. */
  startNewProject(): Promise<void>;
  /** Pergunta quais arquivos converter. Vazio se o usuário desistir. */
  chooseConversions(): Promise<ConversionFile[]>;
  readConversion(id: string): Promise<{ status: "read"; bytes: Uint8Array } | Failed>;
  /** Grava o .xlsx ao lado do original, com outro nome se já houver um. */
  saveConversion(id: string, bytes: Uint8Array): Promise<{ status: "saved"; fileName: string } | Failed>;
  /** Abre a pasta do arquivo convertido, com ele selecionado. */
  showConversion(id: string): void;
  /** Grava uma cópia, em .xlsx ou como modelo em JSON para a API. O arquivo atual continua o mesmo. */
  exportCopy(bytes: Uint8Array, spec: WorkbookSpec): Promise<SaveResult>;
  /** Recorta, copia ou cola como o atalho faria. A tela não pode ler a área de transferência sozinha. */
  edit(action: "cut" | "copy" | "paste"): void;
  /** Atualiza o título da janela e o aviso ao fechar. */
  setUnsaved(unsaved: boolean): void;
  /** Fecha sem perguntar de novo. */
  closeWindow(): void;
  /** Escuta o menu. Devolve a função que para de escutar. */
  onMenuCommand(listener: (command: MenuCommand) => void): () => void;
}

/** Nomes das mensagens entre os processos, em um lugar só para não divergirem. */
export const CHANNELS = {
  choose: "open:choose",
  chooseRecent: "open:recent",
  chooseDropped: "open:dropped",
  readChosen: "open:read",
  finishOpen: "open:finish",
  listRecent: "recent:list",
  pinRecent: "recent:pin",
  removeRecent: "recent:remove",
  chooseSave: "project:choose-save",
  save: "project:save",
  startNew: "project:new",
  export: "project:export",
  chooseConversions: "convert:choose",
  readConversion: "convert:read",
  saveConversion: "convert:save",
  showConversion: "convert:show",
  unsaved: "window:unsaved",
  close: "window:close",
  edit: "window:edit",
  menu: "menu:command",
} as const;
