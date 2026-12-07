import { contextBridge, ipcRenderer } from "electron";

export type FetchedBytes = {
  base64: string;
  mime: string;
};

export type GoogleImageRow = {
  name: string;
  mime: string;
  base64: string;
  title: string;
  pageUrl: string;
};

export type ApeofficeApi = {
  openPptxDialog: () => Promise<string | null>;
  openImagesDialog: () => Promise<string[]>;
  savePptxDialog: (defaultName?: string) => Promise<string | null>;
  readText: (filePath: string) => Promise<string>;
  readBytes: (filePath: string) => Promise<string>;
  writeBytes: (filePath: string, base64: string) => Promise<string>;
  artifactsDir: () => Promise<string>;
  pptTemplateDir: () => Promise<string>;
  listPptTemplateFiles: () => Promise<string[]>;
  /** Returns base64 of ppt_template/{fileName}. */
  readPptTemplateFile: (fileName: string) => Promise<string>;
  revealInFolder: (targetPath: string) => Promise<void>;
  fetchBytes: (url: string) => Promise<FetchedBytes>;
  searchGoogleImages: (
    query: string,
    count: number,
  ) => Promise<GoogleImageRow[]>;
};

const api: ApeofficeApi = {
  openPptxDialog: () => ipcRenderer.invoke("dialog:openPptx"),
  openImagesDialog: () => ipcRenderer.invoke("dialog:openImages"),
  savePptxDialog: (defaultName) =>
    ipcRenderer.invoke("dialog:savePptx", defaultName),
  readText: (filePath) => ipcRenderer.invoke("fs:readText", filePath),
  readBytes: (filePath) => ipcRenderer.invoke("fs:readBytes", filePath),
  writeBytes: (filePath, base64) =>
    ipcRenderer.invoke("fs:writeBytes", filePath, base64),
  artifactsDir: () => ipcRenderer.invoke("path:artifactsDir"),
  pptTemplateDir: () => ipcRenderer.invoke("path:pptTemplateDir"),
  listPptTemplateFiles: () => ipcRenderer.invoke("pptTemplate:listFiles"),
  readPptTemplateFile: (fileName) =>
    ipcRenderer.invoke("pptTemplate:readFile", fileName),
  revealInFolder: (targetPath) => ipcRenderer.invoke("shell:reveal", targetPath),
  fetchBytes: (url) => ipcRenderer.invoke("net:fetchBytes", url),
  searchGoogleImages: (query, count) =>
    ipcRenderer.invoke("search:googleImages", query, count),
};

contextBridge.exposeInMainWorld("apeoffice", api);
