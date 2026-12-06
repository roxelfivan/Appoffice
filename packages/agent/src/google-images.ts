export type GoogleImageHit = {
  url: string;
  thumbnail?: string;
  title?: string;
};

const MAX_COUNT = 12;
const MAX_BYTES = 8 * 1024 * 1024;

export function clampImageCount(count: number): number {
  if (!Number.isFinite(count)) return 4;
  return Math.min(MAX_COUNT, Math.max(1, Math.round(count)));
}

export function googleImagesSearchUrl(query: string): string {
  const url = new URL("https://www.google.com/search");
  url.searchParams.set("tbm", "isch");
  url.searchParams.set("udm", "2");
  url.searchParams.set("safe", "active");
  url.searchParams.set("hl", "en");
  url.searchParams.set("q", query.trim());
  return url.toString();
}

function isUsableImageUrl(value: string): boolean {
  try {
    const url = new URL(value);
    if (url.protocol !== "https:" && url.protocol !== "http:") return false;
    const host = url.hostname.toLowerCase();
    if (host === "www.google.com" || host === "google.com") return false;
    if (host.includes("gstatic.com") && url.pathname.includes("logo")) {
      return false;
    }
    return true;
  } catch {
    return false;
  }
}

function scoreHit(hit: GoogleImageHit): number {
  try {
    const host = new URL(hit.url).hostname.toLowerCase();
    if (host.includes("encrypted-tbn")) return 1;
    if (host.includes("gstatic.com")) return 2;
    return 4;
  } catch {
    return 0;
  }
}

/** Prefer original photo URLs over Google thumbnail CDNs; keep first N unique. */
export function rankGoogleImageHits(
  hits: GoogleImageHit[],
  count: number,
): GoogleImageHit[] {
  const limit = clampImageCount(count);
  const seen = new Set<string>();
  const usable = hits
    .map((hit) => ({
      url: hit.url.trim(),
      thumbnail: hit.thumbnail?.trim() || undefined,
      title: hit.title?.trim() || undefined,
    }))
    .filter((hit) => isUsableImageUrl(hit.url))
    .sort((a, b) => scoreHit(b) - scoreHit(a));

  const picked: GoogleImageHit[] = [];
  for (const hit of usable) {
    const key = hit.url.split("?")[0] ?? hit.url;
    if (seen.has(key) || seen.has(hit.url)) continue;
    seen.add(key);
    seen.add(hit.url);
    picked.push(hit);
    if (picked.length >= limit) break;
  }
  return picked;
}

export function sniffImageMime(
  bytes: Uint8Array,
  header: string,
): string | null {
  const type = header.split(";")[0]?.trim().toLowerCase() ?? "";
  if (type === "image/jpeg" || type === "image/jpg") return "image/jpeg";
  if (type === "image/png") return "image/png";
  if (type === "image/webp") return "image/webp";
  if (type === "image/gif") return "image/gif";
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
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return "image/webp";
  }
  return null;
}

export async function downloadImageBytes(
  url: string,
  fetchImpl: typeof fetch = fetch,
): Promise<{ bytes: Uint8Array; mime: string } | null> {
  try {
    const response = await fetchImpl(url, {
      headers: { Accept: "image/*,*/*;q=0.8" },
      referrerPolicy: "no-referrer",
    });
    if (!response.ok) return null;
    const buffer = new Uint8Array(await response.arrayBuffer());
    if (buffer.byteLength === 0 || buffer.byteLength > MAX_BYTES) return null;
    const mime = sniffImageMime(
      buffer,
      response.headers.get("content-type") ?? "",
    );
    if (!mime) return null;
    return { bytes: buffer, mime };
  } catch {
    return null;
  }
}

/**
 * Script run inside a real Google Images tab (Chromium).
 * Collects imgurl= links first, then visible photos.
 */
export const GOOGLE_IMAGES_COLLECT_SCRIPT = `(() => {
  const out = [];
  const seen = new Set();
  const add = (raw, title) => {
    if (!raw || typeof raw !== "string") return;
    try {
      const url = new URL(raw, location.href);
      if (url.protocol !== "http:" && url.protocol !== "https:") return;
      const href = url.href;
      if (seen.has(href)) return;
      seen.add(href);
      out.push({ url: href, title: title || "" });
    } catch {}
  };
  for (const a of document.querySelectorAll("a[href]")) {
    try {
      const href = new URL(a.href, location.href);
      const imgurl = href.searchParams.get("imgurl");
      if (imgurl) add(imgurl, a.getAttribute("aria-label") || a.innerText || "");
    } catch {}
  }
  for (const img of document.querySelectorAll("img")) {
    const src = img.currentSrc || img.src;
    if (!src || img.naturalWidth < 32) continue;
    add(src, img.alt || "");
  }
  return out;
})()`;
