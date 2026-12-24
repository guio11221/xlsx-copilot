import { contextBridge, ipcRenderer, webUtils } from "electron";
import { CHANNELS, type DesktopApi, type MenuCommand } from "../shared/desktop-api.ts";

/**
 * Ponte entre a tela e o processo principal. Roda isolada: a tela recebe só
 * estas funções, e não o `ipcRenderer`, que permitiria enviar qualquer mensagem.
 */
const api: DesktopApi = {
  chooseFile: () => ipcRenderer.invoke(CHANNELS.choose),
  listRecent: () => ipcRenderer.invoke(CHANNELS.listRecent),
  chooseRecent: (id) => ipcRenderer.invoke(CHANNELS.chooseRecent, id),
  // O caminho é descoberto aqui: a tela entrega o arquivo e nunca sabe onde ele está.
  chooseDropped: (file) => ipcRenderer.invoke(CHANNELS.chooseDropped, webUtils.getPathForFile(file)),
  readChosen: () => ipcRenderer.invoke(CHANNELS.readChosen),
  finishOpen: (options) => ipcRenderer.invoke(CHANNELS.finishOpen, options),
  pinRecent: (id, pinned) => ipcRenderer.invoke(CHANNELS.pinRecent, id, pinned),
  removeRecent: (id) => ipcRenderer.invoke(CHANNELS.removeRecent, id),
  chooseSaveTarget: (options) => ipcRenderer.invoke(CHANNELS.chooseSave, options),
  saveDocument: (bytes) => ipcRenderer.invoke(CHANNELS.save, bytes),
  startNewProject: () => ipcRenderer.invoke(CHANNELS.startNew),
  chooseConversions: () => ipcRenderer.invoke(CHANNELS.chooseConversions),
  readConversion: (id) => ipcRenderer.invoke(CHANNELS.readConversion, id),
  saveConversion: (id, bytes) => ipcRenderer.invoke(CHANNELS.saveConversion, id, bytes),
  showConversion: (id) => ipcRenderer.send(CHANNELS.showConversion, id),
  exportCopy: (bytes, spec) => ipcRenderer.invoke(CHANNELS.export, bytes, spec),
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
