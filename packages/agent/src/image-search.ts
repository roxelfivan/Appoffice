import {
  APP_VERSION,
  createAssetId,
  hasApiKey,
  type AppSettings,
  type DeckAsset,
  activeProviderConfig,
} from "@apeoffice/shared";
import { chatCompletions } from "./openai-compatible.js";

const OPENVERSE_URL = "https://api.openverse.org/v1/images/";
const OPENVERSE_UA =
  `Apeoffice/${APP_VERSION} (https://github.com/roxelfivan/Appoffice; local PowerPoint generator)`;
const MAX_COUNT = 12;
const MAX_BYTES = 8 * 1024 * 1024;

export type SearchWebImagesOptions = {
  query: string;
  count: number;
  settings: AppSettings;
  onProgress?: (message: string) => void;
  fetchImpl?: typeof fetch;
};

type OpenverseResult = {
  id?: string;
  title?: string | null;
  creator?: string | null;
  license?: string | null;
  license_url?: string | null;
  url?: string | null;
  foreign_landing_url?: string | null;
};

type OpenverseResponse = {
  results?: OpenverseResult[];
};

function clampCount(count: number): number {
  if (!Number.isFinite(count)) return 4;
  return Math.min(MAX_COUNT, Math.max(1, Math.round(count)));
}

function sniffMime(bytes: Uint8Array, header: string): string | null {
  const type = header.split(";")[0]?.trim().toLowerCase() ?? "";
  if (type === "image/jpeg" || type === "image/jpg") return "image/jpeg";
  if (type === "image/png") return "image/png";
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return "image/jpeg";
  }
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    return "image/png";
  }
  return null;
}

export async function rewriteSearchQuery(
  query: string,
  settings: AppSettings,
): Promise<string> {
  const trimmed = query.trim();
  if (!trimmed || !hasApiKey(settings)) return trimmed;
  const config = activeProviderConfig(settings);
  try {
    const completion = await chatCompletions({
      endpoint: config.apiEndpoint,
      apiKey: config.apiKey,
      model: config.model,
      temperature: 0.2,
      messages: [
        {
          role: "system",
          content:
            "Rewrite the user request into a short English image-search query for Openverse (Creative Commons photos). Reply with the query only, no quotes.",
        },
        { role: "user", content: trimmed },
      ],
    });
    const text = completion.choices[0]?.message?.content?.trim();
    return text?.split("\n")[0]?.replace(/^["']|["']$/g, "").trim() || trimmed;
  } catch {
    return trimmed;
  }
}

async function downloadImage(
  url: string,
  fetchImpl: typeof fetch,
): Promise<{ bytes: Uint8Array; mime: string } | null> {
  const response = await fetchImpl(url, {
    headers: { "User-Agent": OPENVERSE_UA, Accept: "image/*" },
  });
  if (!response.ok) return null;
  const buffer = new Uint8Array(await response.arrayBuffer());
  if (buffer.byteLength === 0 || buffer.byteLength > MAX_BYTES) return null;
  const mime = sniffMime(
    buffer,
    response.headers.get("content-type") ?? "",
  );
  if (!mime) return null;
  return { bytes: buffer, mime };
}

/** Search Openverse and download image bytes locally. */
export async function searchWebImages(
  options: SearchWebImagesOptions,
): Promise<DeckAsset[]> {
  const fetchImpl = options.fetchImpl ?? fetch;
  const count = clampCount(options.count);
  const rewritten = await rewriteSearchQuery(options.query, options.settings);
  if (!rewritten) return [];

  options.onProgress?.(`Searching Openverse for “${rewritten}”…`);

  const url = new URL(OPENVERSE_URL);
  url.searchParams.set("q", rewritten);
  url.searchParams.set("page_size", String(Math.min(20, count + 4)));
  url.searchParams.set("mature", "false");

  const response = await fetchImpl(url.toString(), {
    headers: {
      "User-Agent": OPENVERSE_UA,
      Accept: "application/json",
    },
  });
  if (!response.ok) {
    const text = await response.text();
    throw new Error(
      `Openverse error ${response.status}: ${text.slice(0, 240)}`,
    );
  }

  const payload = (await response.json()) as OpenverseResponse;
  const results = payload.results ?? [];
  const assets: DeckAsset[] = [];

  for (const item of results) {
    if (assets.length >= count) break;
    const imageUrl = item.url?.trim();
    if (!imageUrl) continue;
    try {
      const downloaded = await downloadImage(imageUrl, fetchImpl);
      if (!downloaded) continue;
      const title = (item.title ?? "").trim() || rewritten;
      const creator = (item.creator ?? "").trim();
      assets.push({
        id: createAssetId(),
        source: "web",
        name: title,
        mime: downloaded.mime,
        bytes: downloaded.bytes,
        caption: title,
        attribution: creator ? `${creator} / Openverse` : "Openverse",
        license: item.license ?? undefined,
        pageUrl: item.foreign_landing_url ?? imageUrl,
      });
    } catch {
      // Skip a single failed download; keep looking.
    }
  }

  options.onProgress?.(
    assets.length > 0
      ? `Downloaded ${assets.length} image(s).`
      : "No downloadable Openverse images for that query.",
  );
  return assets;
}
