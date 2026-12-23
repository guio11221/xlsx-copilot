import { join } from "node:path";
import type { WorkbookSpec } from "@xlsx-copilot/core";
import { app, BrowserWindow, dialog, ipcMain, Menu, session, type FileFilter } from "electron";
import { CHANNELS, type OpenResult, type SaveResult } from "../shared/desktop-api.ts";
import { FileError, isExcelFile, projectName, readExcelFile, readProject, writeProject, writeSafely } from "./files.ts";
import { createMenu } from "./menu.ts";

/**
 * Processo principal: cria a janela e é o único que acessa o disco. Toda a
 * edição acontece na tela, que fala com ele pelas funções de `DesktopApi`.
 */

const UNTITLED = "Sem título";
const PROJECT_FILES: FileFilter[] = [{ name: "Projeto do xlsx-copilot", extensions: ["json"] }];
const OPENABLE_FILES: FileFilter[] = [
  { name: "Planilhas e projetos", extensions: ["xlsx", "xlsm", "json"] },
  { name: "Planilhas do Excel", extensions: ["xlsx", "xlsm"] },
  ...PROJECT_FILES,
];
const EXCEL_FILES: FileFilter[] = [{ name: "Pasta de trabalho do Excel", extensions: ["xlsx"] }];

/** Endereço do servidor de desenvolvimento. Nunca é aceito no aplicativo instalado. */
const devUrl = app.isPackaged ? undefined : process.env.IDE_DEV_URL;

/** Precisa combinar com `.title-bar`, em `src/styles.css`. */
const TITLE_BAR = { color: "#e9eeeb", height: 36 };

let window: BrowserWindow;
let projectPath: string | null = null;
/** Planilha de onde veio o documento atual. Só serve para sugerir nomes: ela nunca é alterada. */
let importedPath: string | null = null;
/** Planilha entregue à tela, que ainda pode recusá-la. */
let pendingImport: string | null = null;
let unsaved = false;

const currentName = () => projectName(projectPath ?? importedPath ?? UNTITLED);
const updateTitle = () => window.setTitle(`${unsaved ? "• " : ""}${currentName()} - xlsx-copilot`);

function createWindow(): void {
  window = new BrowserWindow({
    width: 1280,
    height: 800,
    minWidth: 760,
    minHeight: 480,
    show: false,
    backgroundColor: "#ffffff",
    // A tela desenha a barra de título. O Windows só coloca os botões da janela.
    titleBarStyle: "hidden",
    titleBarOverlay: { color: TITLE_BAR.color, symbolColor: "#3b4742", height: TITLE_BAR.height },
    webPreferences: {
      preload: join(import.meta.dirname, "preload.cjs"),
      // São os padrões do Electron. Ficam escritos porque a segurança depende deles.
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  updateTitle();
  // Mostrar só depois de pronta evita uma janela em branco ao abrir.
  window.once("ready-to-show", () => window.show());
  // O título é nosso, e não o da página.
  window.on("page-title-updated", (event) => event.preventDefault());
  window.on("close", (event) => {
    if (!unsaved) return;
    // A tela tem o documento, então é ela que pergunta, salva e pede para fechar.
    event.preventDefault();
    window.webContents.send(CHANNELS.menu, "close");
  });
  // Se a tela parar de funcionar, ninguém responderia ao pedido acima e a
  // janela não fecharia mais.
  window.webContents.on("render-process-gone", () => {
    unsaved = false;
  });

  // O aplicativo não abre páginas: qualquer navegação seria um erro ou um ataque.
  window.webContents.on("will-navigate", (event) => event.preventDefault());
  window.webContents.setWindowOpenHandler(() => ({ action: "deny" }));

  if (devUrl) void window.loadURL(devUrl);
  else void window.loadFile(join(import.meta.dirname, "renderer", "index.html"));
}

/** Pergunta onde salvar. Sugere o nome do projeto, na pasta em que ele está. */
async function askPath(filters: FileFilter[], title: string): Promise<string | null> {
  const extension = filters[0]!.extensions[0]!;
  const base = (projectPath ?? importedPath ?? UNTITLED).replace(/\.[^.\\/]*$/, "");
  // Exportar com o nome da planilha original apagaria o que não foi trazido dela.
  const isOriginal = importedPath !== null && `${base}.${extension}`.toLowerCase() === importedPath.toLowerCase();
  const defaultPath = `${base}${isOriginal ? " (editado)" : ""}.${extension}`;
  const { filePath, canceled } = await dialog.showSaveDialog(window, { title, filters, defaultPath });
  return canceled || !filePath ? null : filePath;
}

/** Transforma erros de arquivo em resultado. Os demais são defeitos e seguem adiante. */
async function trySave(save: () => Promise<SaveResult>): Promise<SaveResult> {
  try {
    return await save();
  } catch (error) {
    if (!(error instanceof FileError)) throw error;
    return { status: "failed", message: error.message };
  }
}

ipcMain.handle(CHANNELS.open, async (): Promise<OpenResult> => {
  const { filePaths } = await dialog.showOpenDialog(window, { title: "Abrir", filters: OPENABLE_FILES, properties: ["openFile"] });
  const path = filePaths[0];
  if (!path) return { status: "canceled" };
  try {
    if (isExcelFile(path)) {
      const bytes = await readExcelFile(path);
      pendingImport = path;
      return { status: "xlsx", name: projectName(path), bytes };
    }
    const spec = await readProject(path);
    // Só depois de ler: se falhasse, Salvar gravaria por cima do arquivo errado.
    projectPath = path;
    importedPath = null;
    unsaved = false;
    updateTitle();
    return { status: "opened", name: currentName(), spec };
  } catch (error) {
    if (!(error instanceof FileError)) throw error;
    return { status: "failed", message: error.message };
  }
});

ipcMain.handle(CHANNELS.save, (_event, spec: WorkbookSpec, { as }: { as: boolean }) =>
  trySave(async () => {
    const path = as || !projectPath ? await askPath(PROJECT_FILES, "Salvar projeto") : projectPath;
    if (!path) return { status: "canceled" };
    await writeProject(path, spec);
    projectPath = path;
    updateTitle();
    return { status: "saved", name: currentName() };
  }),
);

ipcMain.handle(CHANNELS.finishImport, () => {
  importedPath = pendingImport;
  pendingImport = null;
  projectPath = null;
  unsaved = false;
  updateTitle();
});

ipcMain.handle(CHANNELS.startNew, () => {
  projectPath = null;
  importedPath = null;
  unsaved = false;
  updateTitle();
});

ipcMain.handle(CHANNELS.export, (_event, bytes: Uint8Array) =>
  trySave(async () => {
    const path = await askPath(EXCEL_FILES, "Exportar para Excel");
    if (!path) return { status: "canceled" };
    await writeSafely(path, bytes);
    return { status: "saved", name: projectName(path) };
  }),
);

ipcMain.handle(CHANNELS.askToSave, async () => {
  const { response } = await dialog.showMessageBox(window, {
    type: "warning",
    message: `Salvar as alterações em "${currentName()}"?`,
    detail: "Se não salvar, as alterações serão perdidas.",
    buttons: ["Salvar", "Não salvar", "Cancelar"],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  });
  return (["save", "discard", "cancel"] as const)[response];
});

ipcMain.on(CHANNELS.unsaved, (_event, value: boolean) => {
  unsaved = value;
  updateTitle();
});

ipcMain.on(CHANNELS.edit, (_event, action: unknown) => {
  if (action === "cut") window.webContents.cut();
  if (action === "copy") window.webContents.copy();
  if (action === "paste") window.webContents.paste();
});

ipcMain.on(CHANNELS.close, () => {
  unsaved = false;
  window.close();
});

// O mesmo id do instalador, para o Windows juntar janela e atalho na barra de tarefas.
app.setAppUserModelId("xlsx-copilot");

void app.whenReady().then(() => {
  // A tela não precisa de câmera, localização nem de nenhuma outra permissão.
  session.defaultSession.setPermissionRequestHandler((_contents, _permission, callback) => callback(false));
  Menu.setApplicationMenu(createMenu((command) => window.webContents.send(CHANNELS.menu, command), !app.isPackaged));
  createWindow();
});

app.on("window-all-closed", () => app.quit());
