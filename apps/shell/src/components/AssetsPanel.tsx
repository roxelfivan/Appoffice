import { useState } from "react";
import { googleImagesSearchUrl, toBase64 } from "@apeoffice/agent";
import {
  createAssetId,
  imageExtensionForMime,
  t,
  type AppSettings,
  type DeckAsset,
  type Locale,
} from "@apeoffice/shared";

export type LibraryAsset = DeckAsset & { previewUrl: string };

type Props = {
  locale: Locale;
  settings: AppSettings;
  assets: LibraryAsset[];
  onChange: (assets: LibraryAsset[]) => void;
};

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function mimeFromPath(filePath: string): string {
  const lower = filePath.toLowerCase();
  if (lower.endsWith(".png")) return "image/png";
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg";
  if (lower.endsWith(".webp")) return "image/webp";
  return "application/octet-stream";
}

async function rasterToPng(blob: Blob): Promise<Uint8Array> {
  const bitmap = await createImageBitmap(blob);
  const canvas = document.createElement("canvas");
  canvas.width = bitmap.width;
  canvas.height = bitmap.height;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("Could not convert image");
  ctx.drawImage(bitmap, 0, 0);
  const pngBlob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob(
      (next) => (next ? resolve(next) : reject(new Error("PNG encode failed"))),
      "image/png",
    );
  });
  return new Uint8Array(await pngBlob.arrayBuffer());
}

async function normalizeImage(
  bytes: Uint8Array,
  mime: string,
  name: string,
): Promise<Pick<DeckAsset, "bytes" | "mime" | "name">> {
  const type = mime.split(";")[0]?.trim().toLowerCase() ?? "";
  if (type === "image/jpeg" || type === "image/jpg" || type === "image/png") {
    return {
      bytes,
      mime: type === "image/jpg" ? "image/jpeg" : type,
      name,
    };
  }
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy.buffer], { type: type || "image/webp" });
  const png = await rasterToPng(blob);
  const stem = name.replace(/\.[^.]+$/, "") || "image";
  return { bytes: png, mime: "image/png", name: `${stem}.png` };
}

function withPreview(asset: DeckAsset): LibraryAsset {
  const copy = new Uint8Array(asset.bytes.byteLength);
  copy.set(asset.bytes);
  const previewUrl = URL.createObjectURL(
    new Blob([copy.buffer], { type: asset.mime }),
  );
  return { ...asset, bytes: copy, previewUrl };
}

async function persistAsset(asset: DeckAsset): Promise<void> {
  if (!window.apeoffice) return;
  const dir = await window.apeoffice.artifactsDir();
  const ext = imageExtensionForMime(asset.mime);
  await window.apeoffice.writeBytes(
    `${dir.replace(/\/$/, "")}/assets/${asset.id}.${ext}`,
    toBase64(asset.bytes),
  );
}

export function AssetsPanel({ locale, assets, onChange }: Props) {
  const [query, setQuery] = useState("");
  const [count, setCount] = useState(4);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  async function addAssets(incoming: DeckAsset[]) {
    const next: LibraryAsset[] = [];
    for (const asset of incoming) {
      const normalized = await normalizeImage(asset.bytes, asset.mime, asset.name);
      const ready: DeckAsset = { ...asset, ...normalized };
      await persistAsset(ready);
      next.push(withPreview(ready));
    }
    onChange([...assets, ...next]);
  }

  async function fromFiles(files: File[]) {
    const images = files.filter((file) => file.type.startsWith("image/"));
    if (images.length === 0) return;
    setError(null);
    const incoming: DeckAsset[] = [];
    for (const file of images) {
      incoming.push({
        id: createAssetId(),
        source: "upload",
        name: file.name,
        mime: file.type || "image/png",
        bytes: new Uint8Array(await file.arrayBuffer()),
        caption: file.name.replace(/\.[^.]+$/, ""),
      });
    }
    await addAssets(incoming);
  }

  async function fromElectron() {
    const paths = await window.apeoffice?.openImagesDialog();
    if (!paths?.length || !window.apeoffice?.readBytes) return;
    setError(null);
    const incoming: DeckAsset[] = [];
    for (const filePath of paths) {
      const base64 = await window.apeoffice.readBytes(filePath);
      const name = filePath.split(/[/\\]/).pop() ?? "image";
      incoming.push({
        id: createAssetId(),
        source: "upload",
        name,
        mime: mimeFromPath(filePath),
        bytes: base64ToBytes(base64),
        caption: name.replace(/\.[^.]+$/, ""),
      });
    }
    await addAssets(incoming);
  }

  async function onSearch() {
    if (!query.trim() || busy) return;
    setBusy(true);
    setError(null);
    setMessage(null);
    try {
      if (!window.apeoffice?.searchGoogleImages) {
        window.open(googleImagesSearchUrl(query.trim()), "_blank", "noopener");
        setError(t(locale, "assets.googleDesktop"));
        return;
      }
      setMessage(t(locale, "assets.searching"));
      const rows = await window.apeoffice.searchGoogleImages(
        query.trim(),
        count,
      );
      const found: DeckAsset[] = rows.map((row) => ({
        id: createAssetId(),
        source: "web",
        name: row.name || query.trim(),
        mime: row.mime,
        bytes: base64ToBytes(row.base64),
        caption: row.title || row.name,
        attribution: "Google Images",
        pageUrl: row.pageUrl,
      }));
      if (found.length === 0) {
        setError(t(locale, "assets.error"));
        return;
      }
      await addAssets(found);
      setMessage(t(locale, "assets.found", { count: String(found.length) }));
    } catch (err) {
      setError(err instanceof Error ? err.message : t(locale, "assets.error"));
    } finally {
      setBusy(false);
    }
  }

  function removeAt(id: string) {
    const target = assets.find((item) => item.id === id);
    if (target) URL.revokeObjectURL(target.previewUrl);
    onChange(assets.filter((item) => item.id !== id));
  }

  return (
    <div className="assets-panel">
      <div>
        <h2 className="assets-panel__title">{t(locale, "assets.title")}</h2>
        <p className="assets-panel__hint">{t(locale, "assets.hint")}</p>
      </div>

      <div
        className="assets-panel__drop"
        onDragOver={(event) => event.preventDefault()}
        onDrop={(event) => {
          event.preventDefault();
          void fromFiles(Array.from(event.dataTransfer.files));
        }}
      >
        <p>{t(locale, "assets.drop")}</p>
        {window.apeoffice ? (
          <button
            type="button"
            className="btn-secondary"
            onClick={() => void fromElectron()}
          >
            {t(locale, "assets.upload")}
          </button>
        ) : (
          <label className="btn-secondary" style={{ cursor: "pointer" }}>
            {t(locale, "assets.upload")}
            <input
              type="file"
              accept="image/png,image/jpeg,image/webp"
              multiple
              className="sr-only"
              onChange={(event) => {
                const files = Array.from(event.target.files ?? []);
                void fromFiles(files);
                event.currentTarget.value = "";
              }}
            />
          </label>
        )}
      </div>

      <div className="assets-panel__search">
        <label style={{ display: "grid", gap: "0.35rem" }}>
          <span style={{ fontWeight: 600 }}>{t(locale, "assets.searchLabel")}</span>
          <input
            className="field"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
            placeholder={t(locale, "assets.searchPlaceholder")}
            aria-label={t(locale, "assets.searchLabel")}
          />
        </label>
        <div className="assets-panel__search-row">
          <label style={{ display: "grid", gap: "0.35rem" }}>
            <span style={{ fontWeight: 600 }}>{t(locale, "assets.searchCount")}</span>
            <input
              className="field"
              type="number"
              min={1}
              max={12}
              value={count}
              aria-describedby="assets-count-hint"
              onChange={(event) =>
                setCount(Number(event.target.value) || 1)
              }
            />
            <span id="assets-count-hint" className="assets-panel__hint">
              {t(locale, "assets.countHint")}
            </span>
          </label>
          <button
            type="button"
            className="btn-primary"
            disabled={busy || !query.trim()}
            onClick={() => void onSearch()}
          >
            {busy ? t(locale, "assets.searching") : t(locale, "assets.search")}
          </button>
        </div>
        <p className="assets-panel__privacy">{t(locale, "assets.privacy")}</p>
      </div>

      {message ? <p className="assets-panel__status">{message}</p> : null}
      {error ? (
        <p role="alert" style={{ color: "var(--over)", margin: 0 }}>
          {error}
        </p>
      ) : null}

      {assets.length === 0 ? (
        <p className="assets-panel__hint">{t(locale, "assets.empty")}</p>
      ) : (
        <ul className="assets-panel__grid">
          {assets.map((asset) => (
            <li key={asset.id} className="assets-panel__card">
              <img src={asset.previewUrl} alt={asset.caption || asset.name} />
              <span className="assets-panel__badge">
                {asset.source === "web"
                  ? t(locale, "assets.web")
                  : t(locale, "assets.uploadBadge")}
              </span>
              <p className="assets-panel__caption">{asset.caption || asset.name}</p>
              {asset.attribution ? (
                <p className="assets-panel__attr">{asset.attribution}</p>
              ) : null}
              <button
                type="button"
                className="btn-secondary"
                onClick={() => removeAt(asset.id)}
              >
                {t(locale, "assets.remove")}
              </button>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
