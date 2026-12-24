import { randomUUID } from "node:crypto";
import { basename, dirname, extname, join } from "node:path";
import type { WorkbookSpec } from "@xlsx-copilot/core";
import { app, BrowserWindow, dialog, ipcMain, Menu, session, shell, type FileFilter } from "electron";
import { CHANNELS, type ChosenFile, type ConversionFile, type Failed, type OpenResult, type SaveResult, type SaveTarget } from "../shared/desktop-api.ts";
import { FileError, isOpenable, isSpreadsheet, projectName, readProject, readSpreadsheetFile, writeBeside, writeProject, writeSafely } from "./files.ts";
import { createMenu } from "./menu.ts";
import { RecentFiles } from "./recent.ts";
import { openWithSplash } from "./splash.ts";

/**
 * Processo principal: cria a janela e é o único que acessa o disco. Toda a
 * edição acontece na tela, que fala com ele pelas funções de `DesktopApi`.
 */

const UNTITLED = "Sem título";
const PROJECT_FILES: FileFilter[] = [{ name: "Modelo para a API", extensions: ["json"] }];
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
/** O .xlsx em que Salvar grava. */
let documentPath: string | null = null;
/** Arquivo de outro programa, ou modelo da API, de onde veio o documento atual. Só sugere nomes: ele nunca é alterado sem o usuário pedir. */
let importedPath: string | null = null;
/** Arquivo escolhido para abrir, enquanto não toma o lugar do atual. */
let chosenPath: string | null = null;
/** Onde o usuário escolheu salvar, enquanto a tela prepara o arquivo. */
let savePath: string | null = null;
let unsaved = false;

const currentName = () => projectName(documentPath ?? importedPath ?? UNTITLED);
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
    // Fechada pela barra de tarefas, a janela pode estar minimizada, e a pergunta não apareceria.
    if (window.isMinimized()) window.restore();
    window.focus();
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

/** Pergunta onde salvar. Sugere o nome do documento, na pasta em que ele está. */
async function askPath(filters: FileFilter[], title: string, isCopy = false): Promise<string | null> {
  const extension = filters[0]!.extensions[0]!;
  const base = (documentPath ?? importedPath ?? UNTITLED).replace(/\.[^.\\/]*$/, "");
  // Exportar com o nome da planilha original apagaria o que não foi trazido dela.
  const isOriginal = importedPath !== null && `${base}.${extension}`.toLowerCase() === importedPath.toLowerCase();
  const suffix = isOriginal ? " (editado)" : isCopy && documentPath ? " (cópia)" : "";
  const defaultPath = `${base}${suffix}.${extension}`;
  const { filePath, canceled } = await dialog.showSaveDialog(window, { title, filters, defaultPath });
  if (canceled || !filePath) return null;
  // Com outra extensão, o arquivo teria um conteúdo que o nome não diz.
  if (!filters.some(({ extensions }) => extensions.includes(extname(filePath).slice(1).toLowerCase()))) {
    throw new FileError(`O nome precisa terminar em ${filters.map(({ extensions }) => `.${extensions[0]}`).join(" ou ")}.`);
  }
  return filePath;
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

/** Guarda o arquivo que o usuário quer abrir. Ler fica para depois: antes, ele decide o que fazer com o documento atual. */
function choose(path: string): ChosenFile {
  chosenPath = path;
  return { status: "chosen", name: projectName(path), fileName: basename(path) };
}

ipcMain.handle(CHANNELS.choose, async (): Promise<ChosenFile> => {
  const { filePaths } = await dialog.showOpenDialog(window, { title: "Abrir", filters: OPENABLE_FILES, properties: ["openFile"] });
  return filePaths[0] ? choose(filePaths[0]) : { status: "canceled" };
});
ipcMain.handle(CHANNELS.chooseRecent, async (_event, id: string): Promise<ChosenFile> => {
  const path = await recent.pathOf(id);
  return path ? choose(path) : { status: "failed", message: "Este arquivo não está mais na lista." };
});
ipcMain.handle(CHANNELS.chooseDropped, (_event, path: unknown): ChosenFile => {
  // Um texto ou uma imagem arrastados de uma página não têm caminho.
  if (typeof path !== "string" || path === "") return { status: "failed", message: "O que foi solto aqui não é um arquivo." };
  if (!isOpenable(path)) return { status: "failed", message: `Não dá para abrir ${basename(path)}: o aplicativo lê planilhas e projetos.` };
  return choose(path);
});

ipcMain.handle(CHANNELS.readChosen, () =>
  tryFile<OpenResult>(async () => {
    if (!chosenPath) throw new FileError("Nenhum arquivo foi escolhido.");
    const name = projectName(chosenPath);
    if (isSpreadsheet(chosenPath)) return { status: "xlsx", name, bytes: await readSpreadsheetFile(chosenPath) };
    return { status: "opened", name, spec: await readProject(chosenPath) };
  }),
);

ipcMain.handle(CHANNELS.finishOpen, async (_event, { isOwn }: { isOwn: boolean }) => {
  // Só depois de ler: se falhasse, Salvar gravaria por cima do arquivo errado,
  // e um arquivo que não pôde ser lido entraria na lista.
  const path = chosenPath;
  if (!path) return;
  chosenPath = null;
  // Só o que o aplicativo salvou pode ser regravado sem perder nada.
  documentPath = isOwn && extname(path).toLowerCase() === ".xlsx" ? path : null;
  importedPath = documentPath ? null : path;
  unsaved = false;
  updateTitle();
  await recent.add(path);
});

ipcMain.handle(CHANNELS.listRecent, () => recent.list());
ipcMain.handle(CHANNELS.pinRecent, (_event, id: string, pinned: boolean) => recent.pin(id, pinned === true));
ipcMain.handle(CHANNELS.removeRecent, (_event, id: string) => recent.remove(id));

ipcMain.handle(CHANNELS.chooseSave, (_event, { as }: { as: boolean }) =>
  tryFile<SaveTarget>(async () => {
    savePath = as || !documentPath ? await askPath(EXCEL_FILES, "Salvar planilha") : documentPath;
    return savePath ? { status: "chosen", fileName: basename(savePath) } : { status: "canceled" };
  }),
);

ipcMain.handle(CHANNELS.save, (_event, bytes: Uint8Array) =>
  tryFile<SaveResult>(async () => {
    const path = savePath;
    if (!path) return { status: "canceled" };
    savePath = null;
    await writeSafely(path, bytes);
    documentPath = path;
    importedPath = null;
    updateTitle();
    await recent.add(path);
    return { status: "saved", name: currentName(), fileName: basename(path) };
  }),
);

ipcMain.handle(CHANNELS.startNew, () => {
  documentPath = null;
  importedPath = null;
  unsaved = false;
  updateTitle();
});

ipcMain.handle(CHANNELS.export, (_event, bytes: Uint8Array, spec: WorkbookSpec) =>
  tryFile<SaveResult>(async () => {
    const path = await askPath([...EXCEL_FILES, ...PROJECT_FILES], "Exportar uma cópia", true);
    if (!path) return { status: "canceled" };
    // A cópia não leva as tabelas e os totais, que o arquivo atual perderia.
    if (path.toLowerCase() === documentPath?.toLowerCase()) throw new FileError("Este é o arquivo aberto. Para gravar nele, use Salvar.");
    if (extname(path).toLowerCase() === ".json") await writeProject(path, spec);
    else await writeSafely(path, bytes);
    return { status: "saved", name: projectName(path), fileName: basename(path) };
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
  session.defaultSession.setPermissionRequestHandler((_contents, permission, callback) => callback(permission === "fullscreen"));
  Menu.setApplicationMenu(createMenu((command) => window.webContents.send(CHANNELS.menu, command), !app.isPackaged));
  createWindow();
});

app.on("window-all-closed", () => app.quit());
