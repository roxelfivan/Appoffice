import { contextBridge, ipcRenderer } from "electron";

export type ApeofficeApi = {
  openPptxDialog: () => Promise<string | null>;
  savePptxDialog: (defaultName?: string) => Promise<string | null>;
  readText: (filePath: string) => Promise<string>;
  readBytes: (filePath: string) => Promise<string>;
  writeBytes: (filePath: string, base64: string) => Promise<string>;
  artifactsDir: () => Promise<string>;
  revealInFolder: (targetPath: string) => Promise<void>;
};

const api: ApeofficeApi = {
  openPptxDialog: () => ipcRenderer.invoke("dialog:openPptx"),
  savePptxDialog: (defaultName) =>
    ipcRenderer.invoke("dialog:savePptx", defaultName),
  readText: (filePath) => ipcRenderer.invoke("fs:readText", filePath),
  readBytes: (filePath) => ipcRenderer.invoke("fs:readBytes", filePath),
  writeBytes: (filePath, base64) =>
    ipcRenderer.invoke("fs:writeBytes", filePath, base64),
  artifactsDir: () => ipcRenderer.invoke("path:artifactsDir"),
  revealInFolder: (targetPath) => ipcRenderer.invoke("shell:reveal", targetPath),
};

contextBridge.exposeInMainWorld("apeoffice", api);
