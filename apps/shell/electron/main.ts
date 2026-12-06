import { app, BrowserWindow, dialog, ipcMain } from "electron";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { searchGoogleImagesInWindow } from "./google-images.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

process.env.APP_ROOT = path.join(__dirname, "..");
const VITE_DEV_SERVER_URL = process.env.VITE_DEV_SERVER_URL;
const RENDERER_DIST = path.join(process.env.APP_ROOT, "dist");

let mainWindow: BrowserWindow | null = null;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 840,
    minWidth: 960,
    minHeight: 640,
    title: "Apeoffice",
    webPreferences: {
      preload: path.join(__dirname, "preload.mjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  if (VITE_DEV_SERVER_URL) {
    mainWindow.loadURL(VITE_DEV_SERVER_URL);
  } else {
    mainWindow.loadFile(path.join(RENDERER_DIST, "index.html"));
  }
}

app.whenReady().then(() => {
  createWindow();
  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});

ipcMain.handle("dialog:openPptx", async () => {
  const result = await dialog.showOpenDialog({
    properties: ["openFile"],
    filters: [{ name: "PowerPoint", extensions: ["pptx"] }],
  });
  if (result.canceled || !result.filePaths[0]) return null;
  return result.filePaths[0];
});

ipcMain.handle("dialog:openImages", async () => {
  const result = await dialog.showOpenDialog({
    properties: ["openFile", "multiSelections"],
    filters: [
      { name: "Images", extensions: ["png", "jpg", "jpeg", "webp"] },
    ],
  });
  if (result.canceled) return [];
  return result.filePaths;
});

ipcMain.handle(
  "search:googleImages",
  async (_event, query: string, count: number) => {
    return searchGoogleImagesInWindow(String(query ?? ""), Number(count));
  },
);

ipcMain.handle("net:fetchBytes", async (_event, url: string) => {
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    throw new Error("Invalid URL");
  }
  if (parsed.protocol !== "https:" && parsed.protocol !== "http:") {
    throw new Error("Only http(s) image URLs are allowed");
  }
  const response = await fetch(parsed.toString(), {
    headers: {
      "User-Agent":
        "Apeoffice/0.0.4 (https://github.com/roxelfivan/Appoffice)",
      Accept: "image/*,application/json;q=0.9,*/*;q=0.1",
    },
  });
  if (!response.ok) {
    throw new Error(`Fetch failed ${response.status}`);
  }
  const buffer = Buffer.from(await response.arrayBuffer());
  if (buffer.byteLength > 8 * 1024 * 1024) {
    throw new Error("File is larger than 8 MB");
  }
  return {
    base64: buffer.toString("base64"),
    mime: response.headers.get("content-type") ?? "application/octet-stream",
  };
});

ipcMain.handle("dialog:savePptx", async (_event, defaultName?: string) => {
  const result = await dialog.showSaveDialog({
    defaultPath: defaultName ?? "presentation.pptx",
    filters: [{ name: "PowerPoint", extensions: ["pptx"] }],
  });
  if (result.canceled || !result.filePath) return null;
  return result.filePath;
});

ipcMain.handle("fs:readText", async (_event, filePath: string) => {
  return fs.readFile(filePath, "utf8");
});

ipcMain.handle("fs:readBytes", async (_event, filePath: string) => {
  const buffer = await fs.readFile(filePath);
  return buffer.toString("base64");
});

ipcMain.handle(
  "fs:writeBytes",
  async (_event, filePath: string, base64: string) => {
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, Buffer.from(base64, "base64"));
    return filePath;
  },
);

ipcMain.handle("path:artifactsDir", async () => {
  const dir = path.join(app.getPath("userData"), "artifacts");
  await fs.mkdir(dir, { recursive: true });
  return dir;
});

ipcMain.handle("shell:reveal", async (_event, targetPath: string) => {
  const { shell } = await import("electron");
  shell.showItemInFolder(targetPath);
});
