import { BrowserWindow } from "electron";
import {
  clampImageCount,
  downloadImageBytes,
  GOOGLE_IMAGES_COLLECT_SCRIPT,
  googleImagesSearchUrl,
  rankGoogleImageHits,
  type GoogleImageHit,
} from "@apeoffice/agent";

export type GoogleImageAssetRow = {
  name: string;
  mime: string;
  base64: string;
  title: string;
  pageUrl: string;
};

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function waitForImageGrid(win: BrowserWindow): Promise<void> {
  const deadline = Date.now() + 120_000;
  while (Date.now() < deadline) {
    if (win.isDestroyed()) throw new Error("Google Images window closed");
    const href = win.webContents.getURL();
    const onConsent = href.includes("consent.google");
    const count = onConsent
      ? 0
      : Number(
          await win.webContents.executeJavaScript(
            "document.querySelectorAll('img').length",
          ),
        );
    if (!onConsent && count >= 8) {
      await sleep(700);
      return;
    }
    await sleep(350);
  }
}

export async function searchGoogleImagesInWindow(
  query: string,
  count: number,
): Promise<GoogleImageAssetRow[]> {
  const trimmed = query.trim();
  if (!trimmed) return [];
  const limit = clampImageCount(count);

  const win = new BrowserWindow({
    width: 1100,
    height: 820,
    show: true,
    title: "Google Images",
    autoHideMenuBar: true,
    webPreferences: {
      partition: "persist:google-images",
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  try {
    await win.loadURL(googleImagesSearchUrl(trimmed));
    await waitForImageGrid(win);
    const raw = (await win.webContents.executeJavaScript(
      GOOGLE_IMAGES_COLLECT_SCRIPT,
    )) as GoogleImageHit[];
    const hits = rankGoogleImageHits(Array.isArray(raw) ? raw : [], limit);
    const sessionFetch: typeof fetch = async (input, init) => {
      const headers: Record<string, string> = {
        Accept: "image/*,*/*;q=0.8",
        Referer: "https://www.google.com/",
      };
      if (init?.headers && typeof init.headers === "object") {
        if (init.headers instanceof Headers) {
          init.headers.forEach((value, key) => {
            headers[key] = value;
          });
        } else if (!Array.isArray(init.headers)) {
          for (const [key, value] of Object.entries(init.headers)) {
            if (typeof value === "string") headers[key] = value;
          }
        }
      }
      const response = await win.webContents.session.fetch(String(input), {
        headers,
      });
      return response as unknown as Response;
    };

    const rows: GoogleImageAssetRow[] = [];
    for (const hit of hits) {
      const downloaded =
        (await downloadImageBytes(hit.url, sessionFetch)) ??
        (hit.thumbnail
          ? await downloadImageBytes(hit.thumbnail, sessionFetch)
          : null);
      if (!downloaded) continue;
      rows.push({
        name: hit.title || trimmed,
        mime: downloaded.mime,
        base64: Buffer.from(downloaded.bytes).toString("base64"),
        title: hit.title || trimmed,
        pageUrl: hit.url,
      });
      if (rows.length >= limit) break;
    }
    return rows;
  } finally {
    if (!win.isDestroyed()) win.close();
  }
}
