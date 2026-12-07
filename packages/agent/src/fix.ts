import {
  autoUpgradeComponent,
  componentToLegacySlide,
  type SlideComponent,
  type SlideSpec,
} from "@apeoffice/shared";
import { auditSlides } from "./audit.js";

const MAX_BULLETS = 6;
const MAX_BULLET_CHARS = 120;

function trimBullet(text: string): string {
  const trimmed = text.trim();
  if (trimmed.length <= MAX_BULLET_CHARS) return trimmed;
  return `${trimmed.slice(0, MAX_BULLET_CHARS - 1).trimEnd()}…`;
}

function clampTextUnits(text: string, maxUnits: number): string {
  const clean = text.trim();
  let u = 0;
  let cut = clean.length;
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i]!;
    u += /[\u2E80-\u9FFF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF]/.test(ch)
      ? 1
      : 0.56;
    if (u > maxUnits) {
      cut = Math.max(1, i - 1);
      break;
    }
  }
  return cut < clean.length ? `${clean.slice(0, cut).trimEnd()}…` : clean;
}

function fixComponent(
  component: SlideComponent,
  slideId: string,
  applied: string[],
): SlideComponent {
  const promoted = autoUpgradeComponent(component);
  if (promoted.type !== component.type) {
    applied.push(`Auto-upgraded ${slideId} from ${component.type} to ${promoted.type}`);
  }

  switch (promoted.type) {
    case "chart": {
      const catLen = Math.max(2, promoted.categories.length);
      const categories = Array.from(
        { length: catLen },
        (_, i) => clampTextUnits(promoted.categories[i] ?? `Item ${i + 1}`, 14),
      );
      const series = (
        promoted.series.length > 0
          ? promoted.series
          : [{ name: "Value", values: categories.map((_, i) => (i + 1) * 10) }]
      ).map((s) => ({
        name: clampTextUnits(s.name || "Series", 16),
        values: Array.from({ length: catLen }, (_, i) => {
          const val = s.values[i];
          return typeof val === "number" && Number.isFinite(val) ? val : 0;
        }),
      }));
      if (
        promoted.categories.length !== catLen ||
        promoted.series.some((s) => s.values.length !== catLen)
      ) {
        applied.push(`Aligned chart series lengths on ${slideId}`);
      }
      return {
        ...promoted,
        title: clampTextUnits(promoted.title, 42),
        categories,
        series,
      };
    }
    case "table": {
      const colCount = Math.max(2, promoted.headers.length);
      const headers = Array.from(
        { length: colCount },
        (_, i) => clampTextUnits(promoted.headers[i] ?? `Col ${i + 1}`, 16),
      );
      const rows = promoted.rows.slice(0, 6).map((r) =>
        Array.from({ length: colCount }, (_, i) => clampTextUnits(r[i] ?? "—", 28)),
      );
      if (promoted.rows.some((r) => r.length !== colCount)) {
        applied.push(`Normalized table row widths on ${slideId}`);
      }
      return {
        ...promoted,
        title: clampTextUnits(promoted.title, 42),
        headers,
        rows,
      };
    }
    case "matrix_2x2": {
      const quadrants = Array.from({ length: 4 }, (_, i) => ({
        title: clampTextUnits(promoted.quadrants[i]?.title ?? `Quadrant ${i + 1}`, 20),
        body: clampTextUnits(promoted.quadrants[i]?.body ?? "", 72),
      }));
      if (promoted.quadrants.length !== 4) {
        applied.push(`Completed 4 quadrants on ${slideId}`);
      }
      return {
        ...promoted,
        title: clampTextUnits(promoted.title, 42),
        quadrants,
      };
    }
    default:
      if ("title" in promoted && typeof promoted.title === "string") {
        return {
          ...promoted,
          title: clampTextUnits(promoted.title, 42),
        };
      }
      return promoted;
  }
}

/** Deterministic fixes for common structural + component audit findings before writing .pptx. */
export function fixSlides(pages: SlideSpec[]): {
  pages: SlideSpec[];
  applied: string[];
} {
  const applied: string[] = [];
  const next = pages.map((page, index) => {
    if (page.component) {
      const fixedComp = fixComponent(page.component, page.id, applied);
      const legacy = componentToLegacySlide(fixedComp);
      const title = clampTextUnits(legacy.title || `Slide ${index + 1}`, 42);
      const bullets = legacy.bullets.map(trimBullet).filter(Boolean).slice(0, MAX_BULLETS);
      return {
        ...page,
        title,
        bullets,
        layoutId: page.layoutId ?? legacy.layoutId,
        imageAssetId: page.imageAssetId ?? legacy.imageAssetId,
        component: fixedComp,
      };
    }

    let title = page.title.trim();
    let bullets = [...(page.bullets ?? [])].map(trimBullet).filter(Boolean);

    if (!title) {
      title = `Slide ${index + 1}`;
      applied.push(`Filled empty title on ${page.id}`);
    }

    if (bullets.length === 0) {
      bullets = ["Add supporting detail"];
      applied.push(`Added placeholder bullet on ${page.id}`);
    }

    if (bullets.length > MAX_BULLETS) {
      bullets = bullets.slice(0, MAX_BULLETS);
      applied.push(`Trimmed bullets to ${MAX_BULLETS} on ${page.id}`);
    }

    for (let i = 0; i < bullets.length; i++) {
      const before = page.bullets?.[i] ?? "";
      if (before.trim().length > MAX_BULLET_CHARS) {
        applied.push(`Shortened long bullet on ${page.id}`);
        break;
      }
    }

    return { ...page, title, bullets };
  });

  const remaining = auditSlides(next).filter((f) => f.severity === "error");
  if (remaining.length === 0 && applied.length > 0) {
    applied.push("Structural errors cleared");
  }

  return { pages: next, applied };
}
