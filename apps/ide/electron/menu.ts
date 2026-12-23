import { Menu, type MenuItemConstructorOptions } from "electron";
import type { MenuCommand } from "../shared/desktop-api.ts";

/**
 * Monta o menu do aplicativo. A tela tem a própria faixa de opções, então ele
 * não aparece: serve para os atalhos de teclado funcionarem em qualquer lugar.
 */
export function createMenu(send: (command: MenuCommand) => void, isDevelopment: boolean): Menu {
  const item = (label: string, command: MenuCommand, accelerator: string): MenuItemConstructorOptions => ({
    label,
    accelerator,
    click: () => send(command),
  });
  // A tela já trata estes atalhos, porque dentro de um campo de texto eles têm
  // outro efeito.
  const handledByPage = { registerAccelerator: false };

  return Menu.buildFromTemplate([
    {
      label: "&Arquivo",
      submenu: [
        item("&Novo", "new", "CmdOrCtrl+N"),
        item("&Abrir…", "open", "CmdOrCtrl+O"),
        { type: "separator" },
        item("&Salvar", "save", "CmdOrCtrl+S"),
        item("Salvar &como…", "saveAs", "CmdOrCtrl+Shift+S"),
        { type: "separator" },
        item("&Exportar para Excel…", "export", "CmdOrCtrl+E"),
        { type: "separator" },
        { label: "Sai&r", role: "close", accelerator: "Alt+F4" },
      ],
    },
    {
      label: "&Editar",
      submenu: [
        { ...item("&Desfazer", "undo", "CmdOrCtrl+Z"), ...handledByPage },
        { ...item("&Refazer", "redo", "CmdOrCtrl+Y"), ...handledByPage },
        { type: "separator" },
        { label: "Recor&tar", role: "cut" },
        { label: "&Copiar", role: "copy" },
        { label: "C&olar", role: "paste" },
      ],
    },
    {
      label: "E&xibir",
      submenu: [
        { label: "Tela cheia", role: "togglefullscreen" },
        ...(isDevelopment ? [{ label: "Ferramentas de desenvolvimento", role: "toggleDevTools" } as const] : []),
      ],
    },
  ]);
}
