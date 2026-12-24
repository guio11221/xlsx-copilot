import { join } from "node:path";
import { BrowserWindow } from "electron";

/** Tempo para a animação terminar. Sumir no meio dela pareceria um defeito. */
const MIN_TIME = 2300;
/** Se a janela principal não ficar pronta, ela aparece assim mesmo, com o que tiver. */
const MAX_TIME = 10_000;
/** Para a barra ser vista cheia antes de a janela sumir. */
const LAST_STEP = 260;
/** A abertura some por cima da janela principal, que já está pronta atrás dela. */
const FADE = 220;

/** Mostra a abertura e, quando a janela principal estiver pronta, passa para ela. */
export function openWithSplash(main: BrowserWindow, devUrl: string | undefined): void {
  const splash = new BrowserWindow({
    width: 720,
    height: 420,
    frame: false,
    resizable: false,
    maximizable: false,
    fullscreenable: false,
    show: false,
    backgroundColor: "#0e3322",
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
  void ready.then(() => show(0.9, "Quase pronto…"));
  const giveUp = new Promise<void>((resolve) => setTimeout(resolve, MAX_TIME));
  const finished = Promise.all([shown, ready]).then(() => {
    show(1, "Pronto");
    return new Promise<void>((resolve) => setTimeout(resolve, LAST_STEP));
  });
  void Promise.race([finished, giveUp]).then(() => {
    // A principal primeiro: sem nenhuma janela aberta, o aplicativo se encerraria.
    if (!main.isDestroyed()) main.show();
    if (splash.isDestroyed()) return;
    splash.moveTop();
    fadeOut(splash);
  });

  if (devUrl) void splash.loadURL(new URL("splash.html", devUrl).href);
  else void splash.loadFile(join(import.meta.dirname, "renderer", "splash.html"));
}

/** O Electron não anima a opacidade de uma janela, então ela muda a cada quadro. */
function fadeOut(splash: BrowserWindow): void {
  const start = Date.now();
  const timer = setInterval(() => {
    const left = 1 - (Date.now() - start) / FADE;
    if (left > 0 && !splash.isDestroyed()) return splash.setOpacity(left);
    clearInterval(timer);
    if (!splash.isDestroyed()) splash.destroy();
  }, 16);
}
