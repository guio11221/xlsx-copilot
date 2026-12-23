import { join } from "node:path";
import { BrowserWindow } from "electron";

/** Tempo para a animação terminar. Sumir no meio dela pareceria um defeito. */
const MIN_TIME = 1600;
/** Se a janela principal não ficar pronta, ela aparece assim mesmo, com o que tiver. */
const MAX_TIME = 10_000;
/** Para a barra ser vista cheia antes de a janela sumir. */
const LAST_STEP = 200;

/** Mostra a abertura e, quando a janela principal estiver pronta, passa para ela. */
export function openWithSplash(main: BrowserWindow, devUrl: string | undefined): void {
  const splash = new BrowserWindow({
    width: 598,
    height: 340,
    frame: false,
    resizable: false,
    maximizable: false,
    fullscreenable: false,
    show: false,
    backgroundColor: "#12402a",
    title: "xlsx-copilot",
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  splash.webContents.on("will-navigate", (event) => event.preventDefault());
  splash.webContents.setWindowOpenHandler(() => ({ action: "deny" }));

  // A janela não tem código: o andamento chega como estilo. Sem `!important`, valeria o da página.
  const show = (done: number, step: string) => {
    if (!splash.isDestroyed()) void splash.webContents.insertCSS(`:root { --done: ${done} !important; --step: ${JSON.stringify(step)} !important; }`);
  };
  splash.webContents.once("dom-ready", () => show(0.15, "Abrindo o editor…"));
  main.webContents.once("dom-ready", () => show(0.6, "Preparando a planilha…"));

  const shown = new Promise<void>((resolve) => {
    splash.once("ready-to-show", () => {
      if (!splash.isDestroyed()) splash.show();
      setTimeout(resolve, MIN_TIME);
    });
  });
  const ready = new Promise<void>((resolve) => main.once("ready-to-show", () => resolve()));
  const giveUp = new Promise<void>((resolve) => setTimeout(resolve, MAX_TIME));
  const finished = Promise.all([shown, ready]).then(() => {
    show(1, "Pronto");
    return new Promise<void>((resolve) => setTimeout(resolve, LAST_STEP));
  });
  void Promise.race([finished, giveUp]).then(() => {
    // A principal primeiro: sem nenhuma janela aberta, o aplicativo se encerraria.
    if (!main.isDestroyed()) main.show();
    if (!splash.isDestroyed()) splash.destroy();
  });

  if (devUrl) void splash.loadURL(new URL("splash.html", devUrl).href);
  else void splash.loadFile(join(import.meta.dirname, "renderer", "splash.html"));
}
