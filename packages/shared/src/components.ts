/**
 * Typed, weak-LLM-friendly Slide Component schema, catalog, and deterministic
 * normalizer / auto-promoter.
 *
 * Weak models choose a semantic component + fill shallow fields; deterministic
 * TypeScript renderers handle all DrawingML coordinates, scaling, and typography.
 */
import type { SlideLayoutId } from "./deck.js";

export const COMPONENT_TYPES = [
  "cover",
  "section",
  "agenda",
  "kpi_row",
  "chart",
  "timeline",
  "process",
  "comparison",
  "matrix_2x2",
  "table",
  "cards",
  "split_media",
  "statement",
  "quote",
  "closing",
] as const;

export type SlideComponentType = (typeof COMPONENT_TYPES)[number];

export function isSlideComponentType(value: unknown): value is SlideComponentType {
  return (
    typeof value === "string" &&
    (COMPONENT_TYPES as readonly string[]).includes(value)
  );
}

export type ChartKind = "bar" | "line" | "donut" | "waterfall";

export type SlideComponent =
  | {
      type: "cover";
      title: string;
      subtitle?: string;
      kicker?: string;
      imageAssetId?: string;
    }
  | {
      type: "section";
      number?: string;
      title: string;
      lead?: string;
    }
  | {
      type: "agenda";
      title: string;
      items: Array<{ label: string; detail?: string }>;
    }
  | {
      type: "kpi_row";
      title: string;
      metrics: Array<{ value: string; label: string; delta?: string }>;
      takeaway?: string;
    }
  | {
      type: "chart";
      title: string;
      chartType: ChartKind;
      unit?: string;
      categories: string[];
      series: Array<{ name: string; values: number[] }>;
      takeaway?: string;
    }
  | {
      type: "timeline";
      title: string;
      steps: Array<{ time: string; label: string; detail?: string }>;
    }
  | {
      type: "process";
      title: string;
      orientation?: "horizontal" | "vertical";
      stages: Array<{ name: string; detail?: string }>;
    }
  | {
      type: "comparison";
      title: string;
      left: { heading: string; points: string[] };
      right: { heading: string; points: string[] };
    }
  | {
      type: "matrix_2x2";
      title: string;
      xLabel?: string;
      yLabel?: string;
      quadrants: Array<{ title: string; body: string }>;
    }
  | {
      type: "table";
      title: string;
      headers: string[];
      rows: string[][];
      note?: string;
    }
  | {
      type: "cards";
      title: string;
      cards: Array<{ heading: string; body: string; tag?: string }>;
    }
  | {
      type: "split_media";
      title: string;
      points: string[];
      caption?: string;
      imageAssetId?: string;
    }
  | {
      type: "statement";
      statement: string;
      support?: string;
      kicker?: string;
    }
  | {
      type: "quote";
      quote: string;
      attribution?: string;
      kicker?: string;
    }
  | {
      type: "closing";
      title: string;
      cta?: string;
      points?: string[];
      imageAssetId?: string;
    };

export type ComponentCatalogEntry = {
  type: SlideComponentType;
  whenToUse: string;
  minItems?: number;
  maxItems?: number;
};

export const COMPONENT_CATALOG: readonly ComponentCatalogEntry[] = [
  {
    type: "cover",
    whenToUse: "Slide 1 opening cover with deck title, short subtitle, and optional kicker/image.",
  },
  {
    type: "section",
    whenToUse: "Chapter transition divider between major parts of a longer deck.",
  },
  {
    type: "agenda",
    whenToUse: "Table of contents or roadmap overview (3-6 sections).",
    minItems: 2,
    maxItems: 6,
  },
  {
    type: "kpi_row",
    whenToUse: "2-4 headline numbers or KPI scorecard metrics without a full time-series.",
    minItems: 2,
    maxItems: 4,
  },
  {
    type: "chart",
    whenToUse:
      "Any slide comparing >=3 numeric values across categories/time (bar, line, donut share, or waterfall bridge).",
    minItems: 2,
    maxItems: 10,
  },
  {
    type: "timeline",
    whenToUse: "Chronological events, dates, quarters, or historical/roadmap milestones (3-6 steps).",
    minItems: 3,
    maxItems: 6,
  },
  {
    type: "process",
    whenToUse: "Step-by-step workflow or layered system architecture stack (3-5 stages).",
    minItems: 3,
    maxItems: 5,
  },
  {
    type: "comparison",
    whenToUse: "Side-by-side A vs B, Before vs After, or Pros vs Cons.",
  },
  {
    type: "matrix_2x2",
    whenToUse: "4-quadrant categorization, risk/priority matrix, or 2-axis positioning.",
    minItems: 4,
    maxItems: 4,
  },
  {
    type: "table",
    whenToUse: "Structured multi-column specs, benchmarks, or feature matrix (2-5 columns, 2-6 rows).",
  },
  {
    type: "cards",
    whenToUse: "3-4 parallel pillars, key findings, or grouped recommendations.",
    minItems: 2,
    maxItems: 4,
  },
  {
    type: "split_media",
    whenToUse: "Photo or visual-led explanation paired with 2-4 concise talking points.",
  },
  {
    type: "statement",
    whenToUse: "Single bold takeaway, thesis, or strategic claim.",
  },
  {
    type: "quote",
    whenToUse: "Direct quotation or executive voice with attribution.",
  },
  {
    type: "closing",
    whenToUse: "Final slide with call-to-action, summary points, or contact.",
  },
];

/** Compact guide injected into weak-LLM prompts. */
export function compactComponentRoutingGuide(): string {
  return [
    "Choose the best component type for each slide:",
    ...COMPONENT_CATALOG.map((c) => `- ${c.type}: ${c.whenToUse}`),
    "Rules: never put all body slides on 'cards'; use 'chart' whenever comparing >=3 numbers; use 'timeline' for dates/quarters/phases; use 'table' for multi-attribute specs.",
  ].join("\n");
}

/** Parse numbers from noisy weak-LLM values like "$24.5B", "+51.7%", "1,234". */
export function parseLooseNumber(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value !== "string") return null;
  const cleaned = value.replace(/,/g, "").trim();
  const m = cleaned.match(/^[-+]?\d+(?:\.\d+)?/);
  if (!m) {
    const inner = cleaned.match(/[-+]?\d+(?:\.\d+)?/);
    if (!inner) return null;
    const n = Number(inner[0]);
    return Number.isFinite(n) ? n : null;
  }
  const n = Number(m[0]);
  return Number.isFinite(n) ? n : null;
}

/** Map a typed SlideComponent to legacy { title, bullets, layoutId } for fallback/UI compatibility. */
export function componentToLegacySlide(component: SlideComponent): {
  title: string;
  bullets: string[];
  layoutId: SlideLayoutId;
  imageAssetId?: string;
} {
  switch (component.type) {
    case "cover":
      return {
        title: component.title,
        bullets: [component.subtitle, component.kicker].filter((v): v is string => Boolean(v)),
        layoutId: "cover",
        imageAssetId: component.imageAssetId,
      };
    case "section":
      return {
        title: component.title,
        bullets: [component.lead, component.number].filter((v): v is string => Boolean(v)),
        layoutId: "section",
      };
    case "agenda":
      return {
        title: component.title,
        bullets: component.items.map((it) => (it.detail ? `${it.label}: ${it.detail}` : it.label)),
        layoutId: "agenda",
      };
    case "kpi_row":
      return {
        title: component.title,
        bullets: component.metrics.map((m) =>
          [m.value, m.label, m.delta].filter(Boolean).join(" · "),
        ),
        layoutId: "kpi_row",
      };
    case "chart": {
      const unit = component.unit ? ` (${component.unit})` : "";
      const primary = component.series[0];
      const bullets = component.categories.map((cat, idx) => {
        const val = primary?.values[idx];
        return val !== undefined ? `${cat}: ${val}${component.unit ? component.unit : ""}` : cat;
      });
      if (component.takeaway) bullets.unshift(`${component.takeaway}${unit}`);
      return {
        title: component.title,
        bullets: bullets.slice(0, 6),
        layoutId: "data_story",
      };
    }
    case "timeline":
      return {
        title: component.title,
        bullets: component.steps.map((s) =>
          s.detail ? `${s.time} — ${s.label}: ${s.detail}` : `${s.time} — ${s.label}`,
        ),
        layoutId: "timeline",
      };
    case "process":
      return {
        title: component.title,
        bullets: component.stages.map((s) => (s.detail ? `${s.name}: ${s.detail}` : s.name)),
        layoutId: "process",
      };
    case "comparison":
      return {
        title: component.title,
        bullets: [
          `${component.left.heading}: ${component.left.points.join("; ")}`,
          `${component.right.heading}: ${component.right.points.join("; ")}`,
        ],
        layoutId: "comparison",
      };
    case "matrix_2x2":
      return {
        title: component.title,
        bullets: component.quadrants.map((q) => `${q.title}: ${q.body}`),
        layoutId: "matrix",
      };
    case "table":
      return {
        title: component.title,
        bullets: [
          component.headers.join(" | "),
          ...component.rows.slice(0, 5).map((r) => r.join(" | ")),
        ],
        layoutId: "content",
      };
    case "cards":
      return {
        title: component.title,
        bullets: component.cards.map((c) => (c.body ? `${c.heading}: ${c.body}` : c.heading)),
        layoutId: "cards",
      };
    case "split_media":
      return {
        title: component.title,
        bullets: component.caption
          ? [...component.points, component.caption]
          : component.points,
        layoutId: "split_media",
        imageAssetId: component.imageAssetId,
      };
    case "statement":
      return {
        title: component.support || component.kicker || component.statement,
        bullets: [component.statement],
        layoutId: "hero_statement",
      };
    case "quote":
      return {
        title: component.attribution || component.kicker || "Quote",
        bullets: [component.quote],
        layoutId: "quote",
      };
    case "closing":
      return {
        title: component.title,
        bullets: [component.cta, ...(component.points ?? [])].filter((v): v is string => Boolean(v)),
        layoutId: "closing",
        imageAssetId: component.imageAssetId,
      };
  }
}

function asString(v: unknown, fallback = ""): string {
  return typeof v === "string" ? v.trim() : v == null ? fallback : String(v).trim();
}

function asStringArray(v: unknown, max = 6): string[] {
  if (!Array.isArray(v)) return [];
  return v.map((item) => asString(item)).filter(Boolean).slice(0, max);
}

/**
 * Normalize noisy LLM JSON into a strictly valid SlideComponent.
 * Never throws; coerces missing/malformed fields into safe defaults.
 */
export function normalizeSlideComponent(
  raw: Record<string, unknown>,
  fallbackTitle = "Slide",
): SlideComponent {
  const type = isSlideComponentType(raw.type) ? raw.type : "cards";
  const title = asString(raw.title, fallbackTitle) || fallbackTitle;

  switch (type) {
    case "cover":
      return {
        type: "cover",
        title,
        subtitle: asString(raw.subtitle) || undefined,
        kicker: asString(raw.kicker) || undefined,
        imageAssetId: asString(raw.imageAssetId) || undefined,
      };
    case "section":
      return {
        type: "section",
        number: asString(raw.number) || undefined,
        title,
        lead: asString(raw.lead) || undefined,
      };
    case "agenda": {
      const rawItems = Array.isArray(raw.items) ? raw.items : [];
      const items = rawItems
        .map((it) => {
          if (typeof it === "string") return { label: it.trim() };
          const obj = (it ?? {}) as Record<string, unknown>;
          return {
            label: asString(obj.label ?? obj.title, "Section"),
            detail: asString(obj.detail) || undefined,
          };
        })
        .filter((it) => it.label)
        .slice(0, 6);
      return {
        type: "agenda",
        title,
        items: items.length > 0 ? items : [{ label: "Overview" }],
      };
    }
    case "kpi_row": {
      const rawMetrics = Array.isArray(raw.metrics) ? raw.metrics : [];
      const metrics = rawMetrics
        .map((m) => {
          const obj = (m ?? {}) as Record<string, unknown>;
          return {
            value: asString(obj.value, "—"),
            label: asString(obj.label, "Metric"),
            delta: asString(obj.delta) || undefined,
          };
        })
        .slice(0, 4);
      return {
        type: "kpi_row",
        title,
        metrics: metrics.length > 0 ? metrics : [{ value: "100%", label: title }],
        takeaway: asString(raw.takeaway) || undefined,
      };
    }
    case "chart": {
      const chartTypeRaw = asString(raw.chartType, "bar").toLowerCase();
      const chartType: ChartKind =
        chartTypeRaw === "line" ||
        chartTypeRaw === "donut" ||
        chartTypeRaw === "waterfall"
          ? chartTypeRaw
          : "bar";
      const categories = asStringArray(raw.categories, 10);
      const rawSeries = Array.isArray(raw.series) ? raw.series : [];
      const series = rawSeries
        .map((s, idx) => {
          const obj = (s ?? {}) as Record<string, unknown>;
          const vals = Array.isArray(obj.values)
            ? obj.values.map((v) => parseLooseNumber(v) ?? 0)
            : [];
          return {
            name: asString(obj.name, `Series ${idx + 1}`),
            values: vals,
          };
        })
        .filter((s) => s.values.length > 0)
        .slice(0, 4);

      const catCount = Math.max(
        categories.length,
        series[0]?.values.length ?? 0,
        2,
      );
      const safeCats =
        categories.length >= catCount
          ? categories.slice(0, catCount)
          : Array.from({ length: catCount }, (_, i) => categories[i] ?? `Item ${i + 1}`);

      const safeSeries =
        series.length > 0
          ? series.map((s) => ({
              name: s.name,
              values: Array.from({ length: catCount }, (_, i) => s.values[i] ?? 0),
            }))
          : [{ name: "Value", values: safeCats.map((_, i) => (i + 1) * 10) }];

      return {
        type: "chart",
        title,
        chartType,
        unit: asString(raw.unit) || undefined,
        categories: safeCats,
        series: safeSeries,
        takeaway: asString(raw.takeaway) || undefined,
      };
    }
    case "timeline": {
      const rawSteps = Array.isArray(raw.steps) ? raw.steps : [];
      const steps = rawSteps
        .map((s, idx) => {
          const obj = (s ?? {}) as Record<string, unknown>;
          return {
            time: asString(obj.time, `Phase ${idx + 1}`),
            label: asString(obj.label ?? obj.title, `Milestone ${idx + 1}`),
            detail: asString(obj.detail) || undefined,
          };
        })
        .slice(0, 6);
      return {
        type: "timeline",
        title,
        steps:
          steps.length > 0
            ? steps
            : [{ time: "Step 1", label: title }],
      };
    }
    case "process": {
      const rawStages = Array.isArray(raw.stages) ? raw.stages : [];
      const stages = rawStages
        .map((s, idx) => {
          const obj = (s ?? {}) as Record<string, unknown>;
          return {
            name: asString(obj.name ?? obj.title, `Stage ${idx + 1}`),
            detail: asString(obj.detail) || undefined,
          };
        })
        .slice(0, 5);
      const orientation =
        raw.orientation === "vertical" ? "vertical" : "horizontal";
      return {
        type: "process",
        title,
        orientation,
        stages: stages.length > 0 ? stages : [{ name: title }],
      };
    }
    case "comparison": {
      const leftObj = (raw.left ?? {}) as Record<string, unknown>;
      const rightObj = (raw.right ?? {}) as Record<string, unknown>;
      const leftPoints = asStringArray(leftObj.points, 5);
      const rightPoints = asStringArray(rightObj.points, 5);
      return {
        type: "comparison",
        title,
        left: {
          heading: asString(leftObj.heading, "Option A"),
          points: leftPoints.length > 0 ? leftPoints : ["Key advantage"],
        },
        right: {
          heading: asString(rightObj.heading, "Option B"),
          points: rightPoints.length > 0 ? rightPoints : ["Key trade-off"],
        },
      };
    }
    case "matrix_2x2": {
      const rawQ = Array.isArray(raw.quadrants) ? raw.quadrants : [];
      const quads = Array.from({ length: 4 }, (_, idx) => {
        const q = (rawQ[idx] ?? {}) as Record<string, unknown>;
        return {
          title: asString(q.title, `Quadrant ${idx + 1}`),
          body: asString(q.body, ""),
        };
      });
      return {
        type: "matrix_2x2",
        title,
        xLabel: asString(raw.xLabel) || undefined,
        yLabel: asString(raw.yLabel) || undefined,
        quadrants: quads,
      };
    }
    case "table": {
      const headers = asStringArray(raw.headers, 5);
      const rawRows = Array.isArray(raw.rows) ? raw.rows : [];
      const colCount = Math.max(headers.length, 2);
      const safeHeaders = Array.from(
        { length: colCount },
        (_, i) => headers[i] ?? `Column ${i + 1}`,
      );
      const rows = rawRows
        .filter((r): r is unknown[] => Array.isArray(r))
        .slice(0, 6)
        .map((r) =>
          Array.from({ length: colCount }, (_, i) => asString(r[i], "—")),
        );
      return {
        type: "table",
        title,
        headers: safeHeaders,
        rows: rows.length > 0 ? rows : [safeHeaders.map(() => "—")],
        note: asString(raw.note) || undefined,
      };
    }
    case "cards": {
      const rawCards = Array.isArray(raw.cards) ? raw.cards : [];
      const cards = rawCards
        .map((c, idx) => {
          if (typeof c === "string") return { heading: c.trim(), body: "" };
          const obj = (c ?? {}) as Record<string, unknown>;
          return {
            heading: asString(obj.heading ?? obj.title, `Point ${idx + 1}`),
            body: asString(obj.body ?? obj.detail, ""),
            tag: asString(obj.tag) || undefined,
          };
        })
        .slice(0, 4);
      return {
        type: "cards",
        title,
        cards: cards.length > 0 ? cards : [{ heading: title, body: "" }],
      };
    }
    case "split_media": {
      const points = asStringArray(raw.points, 5);
      return {
        type: "split_media",
        title,
        points: points.length > 0 ? points : [title],
        caption: asString(raw.caption) || undefined,
        imageAssetId: asString(raw.imageAssetId) || undefined,
      };
    }
    case "statement":
      return {
        type: "statement",
        statement: asString(raw.statement, title),
        support: asString(raw.support) || undefined,
        kicker: asString(raw.kicker) || undefined,
      };
    case "quote":
      return {
        type: "quote",
        quote: asString(raw.quote, title),
        attribution: asString(raw.attribution) || undefined,
        kicker: asString(raw.kicker) || undefined,
      };
    case "closing":
      return {
        type: "closing",
        title,
        cta: asString(raw.cta) || undefined,
        points: asStringArray(raw.points, 3),
        imageAssetId: asString(raw.imageAssetId) || undefined,
      };
  }
}

/**
 * Deterministic safety net for weak LLMs:
 * If a slide arrived as generic `cards` (or raw `title + bullets`), inspect the
 * text for numeric series or chronological dates and promote it to `chart` or `timeline`.
 */
export function autoUpgradeComponent(component: SlideComponent): SlideComponent {
  if (component.type !== "cards") return component;

  const pairs = component.cards.map((c) => ({
    label: c.heading,
    text: c.body ? `${c.heading} ${c.body}` : c.heading,
    body: c.body,
  }));

  // 1. Check for chronological pattern: 3-4 items starting with year/quarter/phase/month
  const datePattern = /^((?:19|20)\d{2}|Q[1-4](?:\s*\d{2,4})?|Phase\s*\d+|Step\s*\d+|第[一二三四五六\d]+[階段步季年]|Month\s*\d+)/i;
  if (pairs.length >= 3 && pairs.every((p) => datePattern.test(p.label))) {
    return {
      type: "timeline",
      title: component.title,
      steps: pairs.map((p) => ({
        time: p.label,
        label: p.body || p.label,
      })),
    };
  }

  // 2. Check for numeric series across >=3 cards: e.g. heading "Q1" + body "$120M" or "42%"
  const parsedNums = pairs.map((p) => parseLooseNumber(p.body));
  if (
    pairs.length >= 3 &&
    parsedNums.every((n): n is number => n !== null)
  ) {
    const unitMatch = pairs[0]?.body.match(/(%|\$|€|£|¥|USD|M|B|K|億|萬)/i)?.[1];
    return {
      type: "chart",
      title: component.title,
      chartType: unitMatch === "%" && parsedNums.reduce((a, b) => a + b, 0) <= 105 ? "donut" : "bar",
      unit: unitMatch,
      categories: pairs.map((p) => p.label),
      series: [{ name: component.title.slice(0, 24), values: parsedNums }],
    };
  }

  return component;
}

/** Promote legacy { title, bullets } slide into a typed SlideComponent (used for fallback / fixtures). */
export function componentFromLegacySlide(
  slide: { title: string; bullets?: string[]; layoutId?: SlideLayoutId; imageAssetId?: string },
  index: number,
  total: number,
): SlideComponent {
  const bullets = (slide.bullets ?? []).map((b) => b.trim()).filter(Boolean);
  if (index === 0 || slide.layoutId === "cover") {
    return {
      type: "cover",
      title: slide.title,
      subtitle: bullets[0],
      kicker: bullets[1],
      imageAssetId: slide.imageAssetId,
    };
  }
  if ((index === total - 1 && total > 1) || slide.layoutId === "closing") {
    return {
      type: "closing",
      title: slide.title,
      cta: bullets[0],
      points: bullets.slice(1, 4),
      imageAssetId: slide.imageAssetId,
    };
  }
  if (slide.layoutId === "section") {
    return { type: "section", title: slide.title, lead: bullets[0] };
  }
  if (slide.layoutId === "quote") {
    return { type: "quote", quote: bullets[0] ?? slide.title, attribution: slide.title };
  }
  if (slide.layoutId === "statement" || slide.layoutId === "hero_statement") {
    return { type: "statement", statement: bullets[0] ?? slide.title, support: slide.title };
  }
  if (slide.layoutId === "agenda" || slide.layoutId === "checklist") {
    return {
      type: "agenda",
      title: slide.title,
      items: bullets.map((b) => ({ label: b })),
    };
  }
  if (slide.layoutId === "timeline") {
    return {
      type: "timeline",
      title: slide.title,
      steps: bullets.map((b, i) => ({ time: `Step ${i + 1}`, label: b })),
    };
  }
  if (slide.layoutId === "process") {
    return {
      type: "process",
      title: slide.title,
      stages: bullets.map((b) => ({ name: b })),
    };
  }
  if (slide.layoutId === "comparison") {
    return {
      type: "comparison",
      title: slide.title,
      left: { heading: "Option A", points: [bullets[0] ?? "—"] },
      right: { heading: "Option B", points: [bullets[1] ?? "—"] },
    };
  }
  if (slide.layoutId === "matrix") {
    return {
      type: "matrix_2x2",
      title: slide.title,
      quadrants: Array.from({ length: 4 }, (_, i) => ({
        title: `Q${i + 1}`,
        body: bullets[i] ?? "",
      })),
    };
  }
  if (slide.layoutId === "kpi_row" || slide.layoutId === "fact" || slide.layoutId === "big_number") {
    return {
      type: "kpi_row",
      title: slide.title,
      metrics: bullets.slice(0, 4).map((b, i) => ({
        value: b.split(/\s+/)[0] ?? b,
        label: b.split(/\s+/).slice(1).join(" ") || `Metric ${i + 1}`,
      })),
    };
  }
  if (slide.layoutId === "split_media" || slide.imageAssetId) {
    return {
      type: "split_media",
      title: slide.title,
      points: bullets.length > 0 ? bullets : [slide.title],
      imageAssetId: slide.imageAssetId,
    };
  }
  return autoUpgradeComponent({
    type: "cards",
    title: slide.title,
    cards: bullets.slice(0, 4).map((b) => {
      const colonIdx = b.indexOf(":");
      if (colonIdx > 0 && colonIdx < 32) {
        return { heading: b.slice(0, colonIdx).trim(), body: b.slice(colonIdx + 1).trim() };
      }
      return { heading: b, body: "" };
    }),
  });
}
