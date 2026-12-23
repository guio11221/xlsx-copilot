import { join } from "node:path";
import { BrowserWindow } from "electron";

/** Tempo para a animação terminar. Sumir no meio dela pareceria um defeito. */
const MIN_TIME = 1500;
/** Se a janela principal não ficar pronta, ela aparece assim mesmo, com o que tiver. */
const MAX_TIME = 10_000;

/** Mostra a abertura e, quando a janela principal estiver pronta, passa para ela. */
export function openWithSplash(main: BrowserWindow, devUrl: string | undefined): void {
  const splash = new BrowserWindow({
    width: 560,
    height: 320,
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

  const shown = new Promise<void>((resolve) => {
    splash.once("ready-to-show", () => {
      if (!splash.isDestroyed()) splash.show();
      setTimeout(resolve, MIN_TIME);
    });
  });
  const ready = new Promise<void>((resolve) => main.once("ready-to-show", () => resolve()));
  const giveUp = new Promise<void>((resolve) => setTimeout(resolve, MAX_TIME));
  void Promise.race([Promise.all([shown, ready]), giveUp]).then(() => {
    // A principal primeiro: sem nenhuma janela aberta, o aplicativo se encerraria.
    if (!main.isDestroyed()) main.show();
    if (!splash.isDestroyed()) splash.destroy();
  });

  if (devUrl) void splash.loadURL(new URL("splash.html", devUrl).href);
  else void splash.loadFile(join(import.meta.dirname, "renderer", "splash.html"));
}
