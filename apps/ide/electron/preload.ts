import { contextBridge, ipcRenderer } from "electron";
import { CHANNELS, type DesktopApi, type MenuCommand } from "../shared/desktop-api.ts";

/**
 * Ponte entre a tela e o processo principal. Roda isolada: a tela recebe só
 * estas funções, e não o `ipcRenderer`, que permitiria enviar qualquer mensagem.
 */
const api: DesktopApi = {
  openProject: () => ipcRenderer.invoke(CHANNELS.open),
  listRecent: () => ipcRenderer.invoke(CHANNELS.listRecent),
  openRecent: (id) => ipcRenderer.invoke(CHANNELS.openRecent, id),
  pinRecent: (id, pinned) => ipcRenderer.invoke(CHANNELS.pinRecent, id, pinned),
  removeRecent: (id) => ipcRenderer.invoke(CHANNELS.removeRecent, id),
  finishImport: () => ipcRenderer.invoke(CHANNELS.finishImport),
  saveProject: (spec, options) => ipcRenderer.invoke(CHANNELS.save, spec, options),
  startNewProject: () => ipcRenderer.invoke(CHANNELS.startNew),
  chooseConversions: () => ipcRenderer.invoke(CHANNELS.chooseConversions),
  readConversion: (id) => ipcRenderer.invoke(CHANNELS.readConversion, id),
  saveConversion: (id, bytes) => ipcRenderer.invoke(CHANNELS.saveConversion, id, bytes),
  showConversion: (id) => ipcRenderer.send(CHANNELS.showConversion, id),
  exportXlsx: (bytes) => ipcRenderer.invoke(CHANNELS.export, bytes),
  askToSave: () => ipcRenderer.invoke(CHANNELS.askToSave),
  edit: (action) => ipcRenderer.send(CHANNELS.edit, action),
  setUnsaved: (unsaved) => ipcRenderer.send(CHANNELS.unsaved, unsaved),
  closeWindow: () => ipcRenderer.send(CHANNELS.close),
  onMenuCommand: (listener) => {
    const handler = (_event: unknown, command: MenuCommand) => listener(command);
    ipcRenderer.on(CHANNELS.menu, handler);
    return () => ipcRenderer.off(CHANNELS.menu, handler);
  },
};

contextBridge.exposeInMainWorld("desktop", api);
