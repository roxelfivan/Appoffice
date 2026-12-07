import { useEffect, useMemo, useState } from "react";
import { openPptx } from "@apeoffice/pptx-core";
import {
  buildPptFileTemplate,
  listPptFileTemplateCatalog,
  resolveGalleryReferenceSlides,
  t,
  type Locale,
  type PptFileTemplate,
  type SlideSpec,
} from "@apeoffice/shared";

type Props = {
  locale: Locale;
  selectedId: string | null;
  onSelect: (
    template: PptFileTemplate | null,
    preview?: SlideSpec[],
    pptxBytes?: Uint8Array | null,
  ) => void;
};

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function loadPptxBytes(fileName: string): Promise<Uint8Array | null> {
  if (window.apeoffice?.pptTemplateDir && window.apeoffice.readBytes) {
    const dir = await window.apeoffice.pptTemplateDir();
    const full = `${dir.replace(/\/$/, "")}/${fileName}`;
    try {
      const base64 = await window.apeoffice.readBytes(full);
      const bytes = base64ToBytes(base64);
      if (bytes.byteLength > 0) return bytes;
    } catch {
      // Fall through to HTTP fetch (Vite /ppt_template).
    }
  }
  try {
    // Keep underscores/dots unescaped; only encode unsafe path chars.
    const response = await fetch(`/ppt_template/${encodeURI(fileName)}`);
    if (!response.ok) return null;
    const bytes = new Uint8Array(await response.arrayBuffer());
    return bytes.byteLength > 0 ? bytes : null;
  } catch {
    return null;
  }
}

function thumbUrl(id: string): string {
  return `/ppt_template/thumbs/${encodeURIComponent(id)}.webp`;
}

export function PptTemplatePanel({ locale, selectedId, onSelect }: Props) {
  const catalog = useMemo(() => listPptFileTemplateCatalog(), []);
  const [query, setQuery] = useState("");
  const [available, setAvailable] = useState<Set<string>>(new Set());
  const [loadingId, setLoadingId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let cancelled = false;
    async function scan() {
      if (window.apeoffice?.listPptTemplateFiles) {
        const files = await window.apeoffice.listPptTemplateFiles();
        const dir = window.apeoffice.pptTemplateDir
          ? await window.apeoffice.pptTemplateDir()
          : null;
        if (cancelled) return;
        setAvailable(
          new Set(files.map((name) => name.replace(/\.pptx$/i, ""))),
        );
        return;
      }
      try {
        const response = await fetch("/ppt_template/manifest.json");
        if (!response.ok) return;
        const payload = (await response.json()) as {
          templates?: Array<{ id: string }>;
        };
        if (cancelled) return;
        setAvailable(new Set((payload.templates ?? []).map((item) => item.id)));
      } catch {
        if (!cancelled) setAvailable(new Set(catalog.map((item) => item.id)));
      }
    }
    void scan();
    return () => {
      cancelled = true;
    };
  }, [catalog]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return catalog.filter((item) => {
      if (!q) return true;
      const hay = `${item.title} ${item.styleName} ${item.tags.join(" ")} ${item.id}`.toLowerCase();
      return hay.includes(q);
    });
  }, [catalog, query]);

  async function choose(item: PptFileTemplate) {
    setError(null);
    setLoadingId(item.id);
    try {
      const bytes = await loadPptxBytes(item.fileName);
      if (!bytes) {
        setError(t(locale, "pptTemplate.missing"));
        return;
      }
      const opened = await openPptx(bytes, item.fileName);
      // Prefer examples.json roles/descs (same as viewer.html), enrich with PPTX body.
      const resolved = resolveGalleryReferenceSlides(item.id, opened.slides);
      onSelect(
        buildPptFileTemplate(item.id, {
          hasThumb: item.hasThumb,
          fileName: item.fileName,
        }),
        resolved,
        bytes,
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : t(locale, "pptTemplate.missing"));
    } finally {
      setLoadingId(null);
    }
  }

  return (
    <div className="ppt-template-panel">
      <div>
        <h2 className="ppt-template-panel__title">{t(locale, "pptTemplate.title")}</h2>
        <p className="ppt-template-panel__hint">{t(locale, "pptTemplate.hint")}</p>
      </div>

      <label style={{ display: "grid", gap: "0.35rem" }}>
        <span style={{ fontWeight: 600 }}>{t(locale, "pptTemplate.search")}</span>
        <input
          className="field"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          placeholder={t(locale, "pptTemplate.search")}
        />
      </label>

      {selectedId ? (
        <div className="ppt-template-panel__selected">
          <span>{t(locale, "pptTemplate.selected")}</span>
          <strong>{catalog.find((item) => item.id === selectedId)?.title ?? selectedId}</strong>
          <button
            type="button"
            className="btn-secondary"
            onClick={() => onSelect(null)}
          >
            {t(locale, "pptTemplate.clear")}
          </button>
        </div>
      ) : (
        <p className="ppt-template-panel__hint">{t(locale, "pptTemplate.none")}</p>
      )}

      {error ? (
        <p role="alert" style={{ color: "var(--over)", margin: 0 }}>
          {error}
        </p>
      ) : null}

      {filtered.length === 0 ? (
        <p className="ppt-template-panel__hint">{t(locale, "pptTemplate.empty")}</p>
      ) : (
        <ul className="ppt-template-panel__grid">
          {filtered.map((item) => {
            const selected = item.id === selectedId;
            const onDisk = available.size === 0 || available.has(item.id);
            return (
              <li key={item.id}>
                <button
                  type="button"
                  className={
                    selected
                      ? "ppt-template-card is-selected"
                      : "ppt-template-card"
                  }
                  disabled={loadingId === item.id}
                  onClick={() => void choose(item)}
                >
                  <span
                    className="ppt-template-card__swatch"
                    style={{ background: `#${item.color}` }}
                    aria-hidden="true"
                  >
                    {onDisk ? (
                      <img
                        src={thumbUrl(item.id)}
                        alt=""
                        loading="lazy"
                        onError={(event) => {
                          event.currentTarget.style.display = "none";
                        }}
                      />
                    ) : null}
                  </span>
                  <span className="ppt-template-card__body">
                    <span className="ppt-template-card__title">{item.title}</span>
                    <span className="ppt-template-card__meta">{item.styleName}</span>
                    <span className="ppt-template-card__action">
                      {loadingId === item.id
                        ? t(locale, "pptTemplate.loading")
                        : t(locale, "pptTemplate.use")}
                    </span>
                  </span>
                </button>
              </li>
            );
          })}
        </ul>
      )}
    </div>
  );
}
