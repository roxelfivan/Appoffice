import { useEffect, useMemo, useRef, useState } from "react";
import { generateDeck, toBase64 } from "@apeoffice/agent";
import { openPptx } from "@apeoffice/pptx-core";
import {
  clampSlideCount,
  DEFAULT_SLIDE_COUNT,
  hasApiKey,
  MAX_SLIDE_COUNT,
  MIN_SLIDE_COUNT,
  gallerySvgPreviewForExample,
  t,
  type AppSettings,
  type DeckStyleTokens,
  type DeckThemeId,
  type GallerySvgPreviewSlide,
  type GenerationJob,
  type PptFileTemplate,
  type SlideSpec,
} from "@apeoffice/shared";
import { AppShell } from "./components/AppShell";
import { AssetsPanel, type LibraryAsset } from "./components/AssetsPanel";
import { PptTemplatePanel } from "./components/PptTemplatePanel";
import { SettingsModal } from "./components/SettingsModal";
import { SlidesStage } from "./components/SlidesStage";
import { TemplatePicker } from "./components/TemplatePicker";
import { loadSettings, saveSettings } from "./storage";

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function App() {
  const [settings, setSettings] = useState<AppSettings>(() => loadSettings());
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [prompt, setPrompt] = useState("");
  const [slideCount, setSlideCount] = useState(DEFAULT_SLIDE_COUNT);
  const [templateId, setTemplateId] = useState("auto");
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState<string[]>([]);
  const [job, setJob] = useState<GenerationJob | null>(null);
  const [slides, setSlides] = useState<SlideSpec[]>([]);
  const [openedPath, setOpenedPath] = useState<string | null>(null);
  const [themeId, setThemeId] = useState<DeckThemeId | undefined>();
  const [deckStyle, setDeckStyle] = useState<Partial<DeckStyleTokens> | undefined>();
  const [mainTab, setMainTab] = useState<"generate" | "assets" | "pptTemplate">(
    "generate",
  );
  const [assets, setAssets] = useState<LibraryAsset[]>([]);
  const [pptTemplate, setPptTemplate] = useState<PptFileTemplate | null>(null);
  const [pptPreviewSlides, setPptPreviewSlides] = useState<SlideSpec[]>([]);
  const [pptTemplateBytes, setPptTemplateBytes] = useState<Uint8Array | null>(
    null,
  );
  const [galleryPreview, setGalleryPreview] = useState<
    GallerySvgPreviewSlide[] | null
  >(null);
  const assetsRef = useRef(assets);
  assetsRef.current = assets;

  const ready = useMemo(() => hasApiKey(settings), [settings]);
  const locale = settings.locale;

  useEffect(() => {
    return () => {
      for (const asset of assetsRef.current) {
        URL.revokeObjectURL(asset.previewUrl);
      }
    };
  }, []);

  async function onGenerate() {
    if (!ready || busy || !prompt.trim()) return;
    setBusy(true);
    setProgress([]);
    setJob(null);
    try {
      const artifactsDir =
        (await window.apeoffice?.artifactsDir()) ?? "artifacts";
      const colorPresetId = templateId;

      let availableTemplateIds: string[] = [];
      if (window.apeoffice?.listPptTemplateFiles) {
        const files = await window.apeoffice.listPptTemplateFiles();
        availableTemplateIds = files.map((name) =>
          name.replace(/\.pptx$/i, ""),
        );
      } else {
        try {
          const response = await fetch("/ppt_template/manifest.json");
          if (response.ok) {
            const manifest = (await response.json()) as {
              templates?: Array<{ id?: string; fileName?: string }>;
            };
            availableTemplateIds = (manifest.templates ?? [])
              .map((row) => row.id ?? row.fileName?.replace(/\.pptx$/i, ""))
              .filter((id): id is string => Boolean(id));
          }
        } catch {
          availableTemplateIds = [];
        }
      }

      const byteCache = new Map<string, Uint8Array>();
      const loadTemplateBytes = async (templateIdKey: string) => {
        const hit = byteCache.get(templateIdKey);
        if (hit) return hit;
        const fileName = templateIdKey.endsWith(".pptx")
          ? templateIdKey
          : `${templateIdKey}.pptx`;
        try {
          let buffer: Uint8Array | null = null;
          if (window.apeoffice?.readPptTemplateFile) {
            const base64 = await window.apeoffice.readPptTemplateFile(fileName);
            buffer = base64ToBytes(base64);
          } else {
            const response = await fetch(
              `/ppt_template/${encodeURIComponent(fileName)}`,
            );
            if (!response.ok) return null;
            buffer = new Uint8Array(await response.arrayBuffer());
          }
          // Truncated gallery downloads (PK header, no EOCD) must not reach JSZip.
          if (
            !buffer ||
            buffer.byteLength < 22 ||
            buffer[0] !== 0x50 ||
            buffer[1] !== 0x4b
          ) {
            return null;
          }
          byteCache.set(templateIdKey, buffer);
          return buffer;
        } catch (error) {
          return null;
        }
      };

      const result = await generateDeck({
        prompt: prompt.trim(),
        settings,
        templateId: colorPresetId,
        themeId: undefined,
        availableTemplateIds,
        loadTemplateBytes,
        slideCount: clampSlideCount(slideCount),
        assets: assets.map(({ previewUrl: _preview, ...asset }) => asset),
        artifactsDir,
        writePptx: async (fileName, bytes) => {
          if (window.apeoffice) {
            const fullPath = `${artifactsDir.replace(/\/$/, "")}/${fileName}`;
            return window.apeoffice.writeBytes(fullPath, toBase64(bytes));
          }
          // Browser preview: download the file
          const copy = new Uint8Array(bytes.byteLength);
          copy.set(bytes);
          const blob = new Blob([copy.buffer], {
            type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
          });
          const url = URL.createObjectURL(blob);
          const anchor = document.createElement("a");
          anchor.href = url;
          anchor.download = fileName;
          anchor.click();
          URL.revokeObjectURL(url);
          return fileName;
        },
        onProgress: (event) => {
          setProgress((prev) => [...prev, `${event.status}: ${event.message}`]);
        },
      });
      setJob(result);
      if (result.status === "done") {
        setOpenedPath(result.outputPath ?? null);
        setSlides(result.pages ?? []);
        setThemeId(result.outline?.themeId);
        setDeckStyle(result.outline?.style);
        setGalleryPreview(null);
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      setJob({
        id: "local-error",
        prompt,
        createdAt: new Date().toISOString(),
        status: "error",
        error: message,
      });
    } finally {
      setBusy(false);
    }
  }

  async function onOpenPptx() {
    const filePath = await window.apeoffice?.openPptxDialog();
    if (!filePath || !window.apeoffice?.readBytes) return;
    const base64 = await window.apeoffice.readBytes(filePath);
    const opened = await openPptx(base64ToBytes(base64), filePath);
    setOpenedPath(filePath);
    setSlides(opened.slides);
    setThemeId(undefined);
    setDeckStyle(undefined);
    setGalleryPreview(null);
  }

  async function onOpenLocalFile(file: File) {
    const buffer = await file.arrayBuffer();
    const opened = await openPptx(buffer, file.name);
    setOpenedPath(file.name);
    setSlides(opened.slides);
    setThemeId(undefined);
    setDeckStyle(undefined);
    setGalleryPreview(null);
  }

  return (
    <>
      <AppShell
        locale={locale}
        title={t(locale, "home.title")}
        subtitle={t(locale, "app.subtitle")}
        onOpenSettings={() => setSettingsOpen(true)}
      >
        <div className="layout-split">
          <section
            style={{
              background: "var(--card)",
              border: "1px solid var(--line)",
              borderRadius: "1.25rem",
              padding: "1.25rem",
              display: "grid",
              gap: "1rem",
            }}
          >
            <div
              className="workspace-tabs"
              role="tablist"
              aria-label={`${t(locale, "nav.generate")} / ${t(locale, "nav.pptTemplate")} / ${t(locale, "nav.assets")}`}
            >
              <button
                type="button"
                role="tab"
                id="tab-generate"
                aria-controls="panel-generate"
                aria-selected={mainTab === "generate"}
                className={
                  mainTab === "generate"
                    ? "workspace-tabs__tab is-selected"
                    : "workspace-tabs__tab"
                }
                onClick={() => setMainTab("generate")}
              >
                {t(locale, "nav.generate")}
              </button>
              <button
                type="button"
                role="tab"
                id="tab-ppt-template"
                aria-controls="panel-ppt-template"
                aria-selected={mainTab === "pptTemplate"}
                className={
                  mainTab === "pptTemplate"
                    ? "workspace-tabs__tab is-selected"
                    : "workspace-tabs__tab"
                }
                onClick={() => setMainTab("pptTemplate")}
              >
                {t(locale, "nav.pptTemplate")}
              </button>
              <button
                type="button"
                role="tab"
                id="tab-assets"
                aria-controls="panel-assets"
                aria-selected={mainTab === "assets"}
                className={
                  mainTab === "assets"
                    ? "workspace-tabs__tab is-selected"
                    : "workspace-tabs__tab"
                }
                onClick={() => setMainTab("assets")}
              >
                {t(locale, "nav.assets")}
                {assets.length > 0 ? ` (${assets.length})` : ""}
              </button>
            </div>

            {mainTab === "assets" ? (
              <div id="panel-assets" role="tabpanel" aria-labelledby="tab-assets">
                <AssetsPanel
                  locale={locale}
                  assets={assets}
                  onChange={setAssets}
                />
              </div>
            ) : mainTab === "pptTemplate" ? (
              <div
                id="panel-ppt-template"
                role="tabpanel"
                aria-labelledby="tab-ppt-template"
              >
                <PptTemplatePanel
                  locale={locale}
                  selectedId={pptTemplate?.id ?? null}
                  onSelect={(template, preview, pptxBytes) => {
                    setPptTemplate(template);
                    setPptPreviewSlides(preview ?? []);
                    setPptTemplateBytes(pptxBytes ?? null);
                    if (template && preview) {
                      setOpenedPath(template.fileName);
                      setSlides(preview);
                      // Browse-only: preview gallery SVG; do not drive Brand or generate.
                      const svgPreview = gallerySvgPreviewForExample(template.id);
                      setGalleryPreview(svgPreview.length > 0 ? svgPreview : null);
                    }
                    if (!template) {
                      setPptPreviewSlides([]);
                      setPptTemplateBytes(null);
                      setGalleryPreview(null);
                    }
                  }}
                />
              </div>
            ) : (
              <div
                id="panel-generate"
                role="tabpanel"
                aria-labelledby="tab-generate"
                style={{ display: "grid", gap: "1rem" }}
              >
            <div>
              <h1 className="display" style={{ margin: 0, fontSize: "2rem" }}>
                {t(locale, "home.title")}
              </h1>
              <p style={{ margin: "0.5rem 0 0", color: "var(--muted)" }}>
                {t(locale, "home.hint")}
              </p>
            </div>

            <TemplatePicker
              locale={locale}
              value={templateId}
              onChange={(next) => {
                setTemplateId(next);
              }}
            />

            <label style={{ display: "grid", gap: "0.4rem", maxWidth: "12rem" }}>
              <span style={{ fontWeight: 600 }}>{t(locale, "home.slideCount")}</span>
              <input
                className="field"
                type="number"
                min={MIN_SLIDE_COUNT}
                max={MAX_SLIDE_COUNT}
                value={slideCount}
                aria-describedby="home-slide-count-hint"
                onChange={(event) => {
                  const next = Number(event.target.value);
                  if (!Number.isFinite(next)) return;
                  setSlideCount(
                    Math.min(
                      MAX_SLIDE_COUNT,
                      Math.max(0, Math.round(next)),
                    ),
                  );
                }}
              />
              <span id="home-slide-count-hint" style={{ color: "var(--muted)", fontSize: "0.9rem" }}>
                {t(locale, "home.slideCountHint")}
              </span>
            </label>

            <label style={{ display: "grid", gap: "0.4rem" }}>
              <span style={{ fontWeight: 600 }}>{t(locale, "home.promptLabel")}</span>
              <textarea
                className="field"
                rows={6}
                value={prompt}
                onChange={(event) => setPrompt(event.target.value)}
                placeholder={t(locale, "home.promptPlaceholder")}
              />
            </label>

            {!ready ? (
              <div
                role="status"
                style={{
                  display: "flex",
                  flexWrap: "wrap",
                  gap: "0.75rem",
                  alignItems: "center",
                  padding: "0.85rem 1rem",
                  borderRadius: "1rem",
                  background: "var(--chip)",
                }}
              >
                <span>{t(locale, "home.needKey")}</span>
                <button
                  type="button"
                  className="btn-secondary"
                  onClick={() => setSettingsOpen(true)}
                >
                  {t(locale, "home.openSettings")}
                </button>
              </div>
            ) : null}

            <div style={{ display: "flex", flexWrap: "wrap", gap: "0.75rem" }}>
              <button
                type="button"
                className="btn-primary"
                disabled={!ready || busy || !prompt.trim()}
                onClick={() => void onGenerate()}
              >
                {busy ? "…" : t(locale, "home.generate")}
              </button>
              {window.apeoffice ? (
                <button
                  type="button"
                  className="btn-secondary"
                  onClick={() => void onOpenPptx()}
                >
                  {t(locale, "slides.open")}
                </button>
              ) : (
                <label className="btn-secondary" style={{ cursor: "pointer" }}>
                  {t(locale, "slides.open")}
                  <input
                    type="file"
                    accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    className="sr-only"
                    onChange={(event) => {
                      const file = event.target.files?.[0];
                      if (file) void onOpenLocalFile(file);
                      event.currentTarget.value = "";
                    }}
                  />
                </label>
              )}
            </div>

            <div>
              <h2 style={{ margin: "0 0 0.5rem", fontSize: "1.05rem" }}>
                {t(locale, "home.progress")}
              </h2>
              {progress.length === 0 ? (
                <p style={{ margin: 0, color: "var(--muted)" }}>{t(locale, "home.idle")}</p>
              ) : (
                <ol style={{ margin: 0, paddingLeft: "1.2rem" }}>
                  {progress.map((line) => (
                    <li key={line}>{line}</li>
                  ))}
                </ol>
              )}
              {job?.status === "error" ? (
                <p role="alert" style={{ color: "var(--over)" }}>
                  {job.error}
                </p>
              ) : null}
              {job?.outputPath ? (
                <p style={{ marginTop: "0.75rem" }}>
                  <strong>{t(locale, "home.output")}:</strong> {job.outputPath}{" "}
                  {window.apeoffice ? (
                    <button
                      type="button"
                      className="btn-secondary"
                      style={{ marginLeft: "0.5rem", minHeight: "2.5rem" }}
                      onClick={() =>
                        void window.apeoffice?.revealInFolder(job.outputPath!)
                      }
                    >
                      Reveal
                    </button>
                  ) : null}
                </p>
              ) : null}
            </div>
              </div>
            )}
          </section>

          <aside
            style={{
              background: "var(--card)",
              border: "1px solid var(--line)",
              borderRadius: "1.25rem",
              padding: "1.25rem",
              minHeight: "320px",
            }}
          >
            <SlidesStage
              locale={locale}
              path={openedPath}
              slides={slides}
              themeId={themeId}
              style={deckStyle}
              galleryPreview={galleryPreview}
              assets={assets.map((asset) => ({
                id: asset.id,
                previewUrl: asset.previewUrl,
              }))}
            />
          </aside>
        </div>
      </AppShell>

      <SettingsModal
        open={settingsOpen}
        initial={settings}
        onClose={() => setSettingsOpen(false)}
        onSave={(next) => {
          const saved = saveSettings(next);
          setSettings(saved);
          setSettingsOpen(false);
          document.documentElement.lang =
            saved.locale === "zh-Hant" ? "zh-Hant" : "en";
        }}
      />
    </>
  );
}
