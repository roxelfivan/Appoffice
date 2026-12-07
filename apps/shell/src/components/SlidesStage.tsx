import { useEffect, useMemo, useState, type CSSProperties } from "react";
import {
  layoutSupportsUserImage,
  resolveDeckTheme,
  t,
  type DeckStyleTokens,
  type DeckThemeId,
  type GallerySvgPreviewSlide,
  type Locale,
  type SlideLayoutId,
  type SlideSpec,
} from "@apeoffice/shared";

import { ComponentPreview } from "./ComponentPreview";

type PreviewAsset = { id: string; previewUrl: string };

type Props = {
  locale: Locale;
  path: string | null;
  slides: SlideSpec[];
  themeId?: DeckThemeId;
  style?: Partial<DeckStyleTokens>;
  assets?: PreviewAsset[];
  /** ppt-master svg_final preview (viewer.html), preferred over text layouts. */
  galleryPreview?: GallerySvgPreviewSlide[] | null;
};

function cssHex(value: string): string {
  return value.startsWith("#") ? value : `#${value}`;
}

const ON_ACCENT_LAYOUTS = new Set<SlideLayoutId>([
  "section",
  "cover",
  "agenda",
  "hero_statement",
]);
const CARDISH = new Set<SlideLayoutId>([
  "cards",
  "mosaic",
  "timeline",
  "triptych",
  "three_block",
  "matrix",
  "kpi_row",
]);

export function SlidesStage({
  locale,
  path,
  slides,
  themeId,
  style,
  assets = [],
  galleryPreview = null,
}: Props) {
  const [active, setActive] = useState(0);
  const theme = useMemo(
    () => resolveDeckTheme(themeId, style),
    [themeId, style],
  );

  useEffect(() => {
    setActive(0);
  }, [path, slides, galleryPreview]);

  useEffect(() => {
    const first = galleryPreview?.[0]?.svgUrl;
    if (!first) return;
  }, [galleryPreview]);

  if (galleryPreview && galleryPreview.length > 0) {
    const safeIndex = Math.min(active, galleryPreview.length - 1);
    const current = galleryPreview[safeIndex]!;
    return (
      <div className="slides-stage slides-stage--gallery">
        <header className="slides-stage__header">
          <h2 className="display slides-stage__heading">
            {t(locale, "pptTemplate.preview")}
          </h2>
          {path ? <p className="slides-stage__path">{path}</p> : null}
          <p className="slides-stage__theme">
            {t(locale, "pptTemplate.slides", {
              count: String(galleryPreview.length),
            })}
            {current.role ? ` · ${current.role}` : ""}
          </p>
        </header>

        <div
          className="slides-stage__svg-frame"
          role="region"
          aria-label={t(locale, "slides.stage")}
        >
          <object
            key={current.svgUrl}
            data={current.svgUrl}
            type="image/svg+xml"
            className="slides-stage__svg"
            aria-label={current.title}
          >
            <img src={current.svgUrl} alt={current.title} />
          </object>
          <p className="slides-stage__index">
            {t(locale, "slides.of", {
              current: String(safeIndex + 1),
              total: String(galleryPreview.length),
            })}
          </p>
          <h3 className="slides-stage__title">{current.title}</h3>
        </div>

        <div
          className="slides-filmstrip"
          role="listbox"
          aria-label={t(locale, "slides.filmstrip")}
        >
          {galleryPreview.map((slide, index) => {
            const selected = index === safeIndex;
            return (
              <button
                key={`${slide.svgUrl}-${index}`}
                type="button"
                role="option"
                aria-selected={selected}
                className={
                  selected
                    ? "slides-filmstrip__thumb is-active"
                    : "slides-filmstrip__thumb"
                }
                onClick={() => setActive(index)}
              >
                <span className="slides-filmstrip__swatch" aria-hidden="true">
                  <img src={slide.svgUrl} alt="" loading="lazy" />
                </span>
                <span className="slides-filmstrip__num">{index + 1}</span>
                <span className="slides-filmstrip__label">{slide.title}</span>
              </button>
            );
          })}
        </div>
      </div>
    );
  }

  if (slides.length === 0) {
    return (
      <div className="slides-stage slides-stage--empty">
        <h2 className="display slides-stage__heading">{t(locale, "slides.title")}</h2>
        <p className="slides-stage__empty">{t(locale, "slides.empty")}</p>
      </div>
    );
  }

  const safeIndex = Math.min(active, slides.length - 1);
  const current = slides[safeIndex]!;
  const layout: SlideLayoutId = current.layoutId ?? "content";
  const onAccent = ON_ACCENT_LAYOUTS.has(layout);
  const bullets = current.bullets ?? [];
  const photoUrl = current.imageAssetId
    ? assets.find((asset) => asset.id === current.imageAssetId)?.previewUrl
    : undefined;

  const fieldBg =
    layout === "section" || layout === "cover" ? theme.primary : theme.background;

  const canvasStyle: CSSProperties = {
    ["--slide-bg" as string]: cssHex(fieldBg),
    ["--slide-surface" as string]: cssHex(theme.surface),
    ["--slide-text" as string]: cssHex(
      onAccent ? theme.textOnAccent : theme.text,
    ),
    ["--slide-muted" as string]: cssHex(
      onAccent ? theme.textOnAccent : theme.muted,
    ),
    ["--slide-primary" as string]: cssHex(theme.primary),
    ["--slide-secondary" as string]: cssHex(theme.secondary),
    ["--slide-accent" as string]: cssHex(
      theme.accents[safeIndex % theme.accents.length] ?? theme.primary,
    ),
    ["--slide-on-accent" as string]: cssHex(theme.textOnAccent),
    ["--slide-stroke" as string]: cssHex(theme.stroke),
    ["--card-count" as string]: String(
      Math.max(1, Math.min(4, CARDISH.has(layout) ? bullets.length : 1)),
    ),
  };

  function bulletList(items: string[], keyPrefix: string) {
    if (items.length === 0) {
      return <p className="slides-stage__empty-bullets">—</p>;
    }
    return (
      <ul className="slides-stage__bullets">
        {items.map((bullet, index) => (
          <li
            key={`${current.id}-${keyPrefix}${index}`}
            style={{
              ["--bullet" as string]: cssHex(
                theme.accents[index % theme.accents.length] ?? theme.primary,
              ),
            }}
          >
            {bullet}
          </li>
        ))}
      </ul>
    );
  }

  function renderBody() {
    if (
      current.component &&
      (current.component.type === "chart" ||
        current.component.type === "table" ||
        current.component.type === "kpi_row" ||
        current.component.type === "timeline" ||
        current.component.type === "matrix_2x2")
    ) {
      return <ComponentPreview component={current.component} theme={theme} />;
    }

    if (
      (layout === "fact" || layout === "big_number" || layout === "kpi_row") &&
      bullets[0]
    ) {
      return (
        <div className={`slides-stage__bignum is-${layout}`}>
          <p className="slides-stage__hero-num">{bullets[0]}</p>
          {bulletList(bullets.slice(1), "b")}
        </div>
      );
    }

    if (layout === "statement" || layout === "hero_statement") {
      return (
        <p className="slides-stage__statement">{bullets[0] ?? current.title}</p>
      );
    }

    if (layout === "data_story" && bullets[0]) {
      return (
        <div className="slides-stage__bignum is-data_story">
          <p className="slides-stage__hero-num">{bullets[0]}</p>
          {bulletList(bullets.slice(1), "b")}
        </div>
      );
    }

    if (layout === "picture_caption") {
      return bulletList(bullets.slice(0, 2), "cap");
    }

    if (layout === "comparison") {
      return (
        <div className="slides-stage__compare">
          <div
            className="slides-stage__compare-pane"
            style={{ background: cssHex(theme.primary) }}
          >
            {bullets[0] ?? "—"}
          </div>
          <span className="slides-stage__vs">VS</span>
          <div
            className="slides-stage__compare-pane"
            style={{ background: cssHex(theme.secondary) }}
          >
            {bullets[1] ?? "—"}
          </div>
        </div>
      );
    }

    if (layout === "quote" && bullets[0]) {
      return (
        <blockquote className="slides-stage__quote">{bullets[0]}</blockquote>
      );
    }

    if (CARDISH.has(layout) && bullets.length > 0) {
      return (
        <div className={`slides-stage__cards is-${layout}`}>
          {bullets.slice(0, 4).map((bullet, index) => (
            <div
              key={`${current.id}-card-${index}`}
              className="slides-stage__card"
              style={{
                background: cssHex(
                  theme.accents[index % theme.accents.length] ?? theme.primary,
                ),
              }}
            >
              {layout === "timeline" ? (
                <span className="slides-stage__card-num">{index + 1}</span>
              ) : null}
              <span className="slides-stage__card-text">{bullet}</span>
            </div>
          ))}
        </div>
      );
    }

    if (
      (layout === "agenda" ||
        layout === "checklist" ||
        layout === "process") &&
      bullets.length > 0
    ) {
      return (
        <ol className={`slides-stage__stack is-${layout}`}>
          {bullets.slice(0, 6).map((bullet, index) => (
            <li
              key={`${current.id}-s${index}`}
              style={{
                ["--row" as string]: cssHex(
                  theme.accents[index % theme.accents.length] ?? theme.primary,
                ),
              }}
            >
              <span className="slides-stage__stack-num">{index + 1}</span>
              <span className="slides-stage__stack-text">{bullet}</span>
            </li>
          ))}
        </ol>
      );
    }

    if (layout === "two_column") {
      const mid = Math.ceil(bullets.length / 2) || 1;
      return (
        <div className="slides-stage__split is-two_column">
          <div className="slides-stage__split-pane">
            {bulletList(bullets.slice(0, mid), "l")}
          </div>
          <div className="slides-stage__split-pane">
            {bulletList(bullets.slice(mid), "r")}
          </div>
        </div>
      );
    }

    if (layout === "split_media") {
      const noteIndex = bullets.length > 1 ? bullets.length - 1 : -1;
      const left =
        noteIndex >= 0 ? bullets.slice(0, noteIndex) : bullets;
      return bulletList(left.length ? left : bullets, "l");
    }

    if (layout === "banner" && bullets[0]) {
      return (
        <div className="slides-stage__banner">
          <p className="slides-stage__banner-lead">{bullets[0]}</p>
          {bulletList(bullets.slice(1, 3), "rest")}
        </div>
      );
    }

    if (bullets.length > 0) return bulletList(bullets, "b");
    return <p className="slides-stage__empty-bullets">—</p>;
  }

  function renderMedia() {
    if (layout === "split_media") {
      const note =
        bullets.length > 1 ? bullets[bullets.length - 1] : theme.name;
      return (
        <div className="slides-stage__media">
          {photoUrl ? (
            <img className="slides-stage__split-photo" src={photoUrl} alt="" />
          ) : (
            <p className="slides-stage__media-label">{note}</p>
          )}
        </div>
      );
    }
    if (layoutSupportsUserImage(layout) && photoUrl) {
      return (
        <div className="slides-stage__media">
          <img className="slides-stage__split-photo" src={photoUrl} alt="" />
        </div>
      );
    }
    if (layout === "title_split") {
      return <div className="slides-stage__rail" aria-hidden="true" />;
    }
    return null;
  }

  return (
    <div className="slides-stage">
      <header className="slides-stage__header">
        <h2 className="display slides-stage__heading">{t(locale, "slides.title")}</h2>
        {path ? <p className="slides-stage__path">{path}</p> : null}
        <p className="slides-stage__theme">
          {theme.name} ·{" "}
          {current.component
            ? current.component.type === "chart"
              ? `chart (${current.component.chartType})`
              : current.component.type
            : layout}
        </p>
      </header>

      <div
        className={`slides-stage__canvas is-${layout}${photoUrl ? " has-photo" : ""}`}
        role="region"
        aria-label={t(locale, "slides.stage")}
        style={canvasStyle}
      >
        {renderMedia()}
        <p className="slides-stage__index">
          {t(locale, "slides.of", {
            current: String(safeIndex + 1),
            total: String(slides.length),
          })}
        </p>
        <h3 className="slides-stage__title">{current.title}</h3>
        <div className="slides-stage__body">{renderBody()}</div>
      </div>

      <div
        className="slides-filmstrip"
        role="listbox"
        aria-label={t(locale, "slides.filmstrip")}
      >
        {slides.map((slide, index) => {
          const selected = index === safeIndex;
          const thumbAccent =
            theme.accents[index % theme.accents.length] ?? theme.primary;
          return (
            <button
              key={slide.id}
              type="button"
              role="option"
              aria-selected={selected}
              className={
                selected
                  ? "slides-filmstrip__thumb is-active"
                  : "slides-filmstrip__thumb"
              }
              style={{ ["--thumb-accent" as string]: cssHex(thumbAccent) }}
              onClick={() => setActive(index)}
            >
              <span className="slides-filmstrip__swatch" aria-hidden="true" />
              <span className="slides-filmstrip__num">
                {index + 1}
                {slide.layoutId ? ` · ${slide.layoutId}` : ""}
              </span>
              <span className="slides-filmstrip__label">{slide.title}</span>
            </button>
          );
        })}
      </div>
    </div>
  );
}
