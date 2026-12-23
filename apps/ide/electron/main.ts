import { randomUUID } from "node:crypto";
import { basename, dirname, join } from "node:path";
import type { WorkbookSpec } from "@xlsx-copilot/core";
import { app, BrowserWindow, dialog, ipcMain, Menu, session, shell, type FileFilter } from "electron";
import { CHANNELS, type ConversionFile, type Failed, type OpenResult, type SaveResult } from "../shared/desktop-api.ts";
import { FileError, isSpreadsheet, projectName, readProject, readSpreadsheetFile, writeBeside, writeProject, writeSafely } from "./files.ts";
import { createMenu } from "./menu.ts";
import { RecentFiles } from "./recent.ts";
import { openWithSplash } from "./splash.ts";

/**
 * Processo principal: cria a janela e é o único que acessa o disco. Toda a
 * edição acontece na tela, que fala com ele pelas funções de `DesktopApi`.
 */

const UNTITLED = "Sem título";
const PROJECT_FILES: FileFilter[] = [{ name: "Projeto do xlsx-copilot", extensions: ["json"] }];
const SPREADSHEETS: FileFilter[] = [
  { name: "Planilhas do Excel", extensions: ["xlsx", "xlsm", "xlsb", "xls", "xltx", "xltm", "xlt"] },
  { name: "Texto e páginas da Web", extensions: ["csv", "tsv", "txt", "htm", "html"] },
];
const ALL_SPREADSHEETS = SPREADSHEETS.flatMap(({ extensions }) => extensions);
const OPENABLE_FILES: FileFilter[] = [{ name: "Planilhas e projetos", extensions: [...ALL_SPREADSHEETS, "json"] }, ...SPREADSHEETS, ...PROJECT_FILES];
const CONVERTIBLE_FILES: FileFilter[] = [{ name: "Todas as planilhas", extensions: ALL_SPREADSHEETS }, ...SPREADSHEETS];
const EXCEL_FILES: FileFilter[] = [{ name: "Pasta de trabalho do Excel", extensions: ["xlsx"] }];

/** Endereço do servidor de desenvolvimento. Nunca é aceito no aplicativo instalado. */
const devUrl = app.isPackaged ? undefined : process.env.IDE_DEV_URL;

/** Precisa combinar com `.title-bar`, em `src/styles.css`. */
const TITLE_BAR = { color: "#e9eeeb", height: 36 };

const recent = new RecentFiles(join(app.getPath("userData"), "recentes.json"));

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

  // Mostrar só depois de pronta evita uma janela em branco ao abrir.
  openWithSplash(window, devUrl);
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
async function tryFile<Result>(action: () => Promise<Result>): Promise<Result | Failed> {
  try {
    return await action();
  } catch (error) {
    if (!(error instanceof FileError)) throw error;
    return { status: "failed", message: error.message };
  }
}

/** Lê um arquivo escolhido pelo usuário, na janela do sistema ou na lista de recentes. */
async function openPath(path: string): Promise<OpenResult> {
  try {
    if (isSpreadsheet(path)) {
      const bytes = await readSpreadsheetFile(path);
      pendingImport = path;
      return { status: "xlsx", name: projectName(path), bytes };
    }
    const spec = await readProject(path);
    // Só depois de ler: se falhasse, Salvar gravaria por cima do arquivo errado.
    projectPath = path;
    importedPath = null;
    unsaved = false;
    updateTitle();
    await recent.add(path);
    return { status: "opened", name: currentName(), spec };
  } catch (error) {
    if (!(error instanceof FileError)) throw error;
    return { status: "failed", message: error.message };
  }
}

ipcMain.handle(CHANNELS.open, async (): Promise<OpenResult> => {
  const { filePaths } = await dialog.showOpenDialog(window, { title: "Abrir", filters: OPENABLE_FILES, properties: ["openFile"] });
  return filePaths[0] ? openPath(filePaths[0]) : { status: "canceled" };
});

ipcMain.handle(CHANNELS.listRecent, () => recent.list());
ipcMain.handle(CHANNELS.openRecent, async (_event, id: string): Promise<OpenResult> => {
  const path = await recent.pathOf(id);
  return path ? openPath(path) : { status: "failed", message: "Este arquivo não está mais na lista." };
});
ipcMain.handle(CHANNELS.pinRecent, (_event, id: string, pinned: boolean) => recent.pin(id, pinned === true));
ipcMain.handle(CHANNELS.removeRecent, (_event, id: string) => recent.remove(id));

ipcMain.handle(CHANNELS.save, (_event, spec: WorkbookSpec, { as }: { as: boolean }) =>
  tryFile<SaveResult>(async () => {
    const path = as || !projectPath ? await askPath(PROJECT_FILES, "Salvar projeto") : projectPath;
    if (!path) return { status: "canceled" };
    await writeProject(path, spec);
    projectPath = path;
    updateTitle();
    await recent.add(path);
    return { status: "saved", name: currentName() };
  }),
);

ipcMain.handle(CHANNELS.finishImport, async () => {
  importedPath = pendingImport;
  pendingImport = null;
  projectPath = null;
  unsaved = false;
  updateTitle();
  // Só agora: uma planilha que não pôde ser lida não deve entrar na lista.
  if (importedPath) await recent.add(importedPath);
});

ipcMain.handle(CHANNELS.startNew, () => {
  projectPath = null;
  importedPath = null;
  unsaved = false;
  updateTitle();
});

ipcMain.handle(CHANNELS.export, (_event, bytes: Uint8Array) =>
  tryFile<SaveResult>(async () => {
    const path = await askPath(EXCEL_FILES, "Exportar para Excel");
    if (!path) return { status: "canceled" };
    await writeSafely(path, bytes);
    return { status: "saved", name: projectName(path) };
  }),
);

/** Arquivos escolhidos para converter, e onde ficou cada resultado. A tela só conhece o `id`. */
const conversions = new Map<string, { source: string; target?: string }>();

ipcMain.handle(CHANNELS.chooseConversions, async (): Promise<ConversionFile[]> => {
  const { filePaths } = await dialog.showOpenDialog(window, { title: "Converter para .xlsx", buttonLabel: "Converter", filters: CONVERTIBLE_FILES, properties: ["openFile", "multiSelections"] });
  return filePaths.map((source) => {
    const id = randomUUID();
    conversions.set(id, { source });
    return { id, name: projectName(source), fileName: basename(source), folder: dirname(source) };
  });
});

ipcMain.handle(CHANNELS.readConversion, (_event, id: string) => tryFile(async () => ({ status: "read" as const, bytes: await readSpreadsheetFile(conversionOf(id).source) })));
ipcMain.handle(CHANNELS.saveConversion, (_event, id: string, bytes: Uint8Array) =>
  tryFile(async () => {
    const conversion = conversionOf(id);
    conversion.target = await writeBeside(conversion.source, bytes);
    return { status: "saved" as const, fileName: basename(conversion.target) };
  }),
);
ipcMain.on(CHANNELS.showConversion, (_event, id: string) => {
  const { target } = conversionOf(id);
  if (target) shell.showItemInFolder(target);
});

function conversionOf(id: string): { source: string; target?: string } {
  const conversion = conversions.get(id);
  if (!conversion) throw new FileError("Este arquivo não está mais na lista.");
  return conversion;
}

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
