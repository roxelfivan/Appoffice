import {
  activeProviderConfig,
  assignAssetsToSlides,
  autoUpgradeComponent,
  clampSlideCount,
  compactComponentRoutingGuide,
  COMPONENT_TYPES,
  componentFromLegacySlide,
  componentToLegacySlide,
  createJobId,
  DEFAULT_SLIDE_COUNT,
  isSlideComponentType,
  normalizeSlideComponent,
  pickDeckTheme,
  resolveDeckTheme,
  resolveTemplateThemeId,
  type AppSettings,
  type DeckAsset,
  type DeckOutline,
  type DeckThemeId,
  type GenerationJob,
  type Locale,
  type SlideComponent,
  type SlideComponentType,
  type SlideSpec,
} from "@apeoffice/shared";
import {
  buildComponentPptx,
  type CompiledSlideInput,
  type GalleryBytesLoader,
} from "@apeoffice/office-bridge";
import { auditSlides } from "./audit.js";
import { fixSlides } from "./fix.js";
import { chatCompletions, type ChatMessage, type ChatTool } from "./openai-compatible.js";

export type GenerateProgress = {
  status: GenerationJob["status"];
  message: string;
};

export type GenerateOptions = {
  prompt: string;
  settings: AppSettings;
  artifactsDir: string;
  /** UI template id (`auto` or a theme preset id). */
  templateId?: string;
  /** Force a theme; wins over template/auto when set. */
  themeId?: DeckThemeId;
  /**
   * On-disk 16:9 gallery template ids (no .pptx suffix). Used for slotted
   * editorial shells (cover/section/quote/statement/closing/split_media).
   */
  availableTemplateIds?: string[];
  /** Lazy loader for a gallery PPTX by template id. */
  loadTemplateBytes?: GalleryBytesLoader;
  /** Session library photos to embed (already downloaded locally). */
  assets?: DeckAsset[];
  /** Exact number of slides to plan (clamped to 3–80). */
  slideCount?: number;
  /** Persist bytes for the finished deck. Returns the final path. */
  writePptx: (fileName: string, bytes: Uint8Array) => Promise<string>;
  onProgress?: (event: GenerateProgress) => void;
};

const OUTLINE_BATCH = 20;
const COMPONENT_BATCH = 5;

export type PlannedOutlineItem = {
  index: number;
  title: string;
  componentType: SlideComponentType;
  hint: string;
  imageAssetId?: string;
};

type OutlinePlanResult = {
  title: string;
  audience?: string;
  items: PlannedOutlineItem[];
};

function extractJsonObject<T>(raw: string | null | undefined): T | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  try {
    return JSON.parse(trimmed) as T;
  } catch {
    // Handle models that wrap JSON in markdown fences or surround it with prose
    const fenced = trimmed.match(/```(?:json)?\s*([\s\S]*?)```/i)?.[1];
    if (fenced) {
      try {
        return JSON.parse(fenced.trim()) as T;
      } catch {
        // continue
      }
    }
    const firstBrace = trimmed.indexOf("{");
    const lastBrace = trimmed.lastIndexOf("}");
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      try {
        return JSON.parse(trimmed.slice(firstBrace, lastBrace + 1)) as T;
      } catch {
        return null;
      }
    }
    return null;
  }
}

function readToolOrContent<T>(
  completion: Awaited<ReturnType<typeof chatCompletions>>,
  expectedName: string,
): T | null {
  const message = completion.choices[0]?.message;
  const toolCall =
    message?.tool_calls?.find((c) => c.function.name === expectedName) ??
    message?.tool_calls?.[0];
  if (toolCall?.function.arguments) {
    const parsed = extractJsonObject<T>(toolCall.function.arguments);
    if (parsed) return parsed;
  }
  return extractJsonObject<T>(message?.content);
}

/** Detect whether the user wants Traditional Chinese content. */
export function resolveDeckLocale(
  settingsLocale: Locale,
  prompt: string,
): Locale {
  if (
    /繁體|繁体|正體|正体|Traditional\s*Chinese|zh-Hant|zh_TW|台灣|台湾|港式/.test(
      prompt,
    )
  ) {
    return "zh-Hant";
  }
  if (
    settingsLocale === "en" &&
    /[\u4e00-\u9fff]/.test(prompt) &&
    !/简体|簡體轉|Simplified/.test(prompt)
  ) {
    return "zh-Hant";
  }
  return settingsLocale;
}

function languageBlock(locale: Locale): string {
  if (locale === "zh-Hant") {
    return [
      "LANGUAGE (mandatory): Write EVERY slide title, label, category, and text field in Traditional Chinese (繁體中文).",
      "Do not write English sentences. Proper nouns/tickers/units may stay in original script.",
    ].join(" ");
  }
  return "LANGUAGE: Write all slide titles, labels, categories, and text fields in English.";
}

function assetCatalogBlock(assets: DeckAsset[]): string {
  if (assets.length === 0) {
    return "Do not invent remote image URLs; the app handles visuals locally.";
  }
  const lines = assets.map((asset) => {
    const caption = asset.caption || asset.name;
    const extra = [asset.attribution, asset.license]
      .filter(Boolean)
      .join(", ");
    return extra
      ? `- ${asset.id}: ${caption} (${extra})`
      : `- ${asset.id}: ${caption}`;
  });
  return [
    "Local image library provided. You may assign imageAssetId using ONLY these exact ids (at most once each), preferring cover, split_media, and closing slides:",
    ...lines,
  ].join("\n");
}

function outlineTools(batchSize: number): ChatTool[] {
  return [
    {
      type: "function",
      function: {
        name: "submit_deck_outline",
        description:
          "Submit deck title plus ordered slide outline with the best componentType for each slide.",
        parameters: {
          type: "object",
          required: ["title", "slides"],
          properties: {
            title: { type: "string" },
            audience: { type: "string" },
            slides: {
              type: "array",
              minItems: 1,
              maxItems: batchSize,
              items: {
                type: "object",
                required: ["title", "componentType", "hint"],
                properties: {
                  title: { type: "string" },
                  componentType: {
                    type: "string",
                    enum: [...COMPONENT_TYPES],
                  },
                  hint: {
                    type: "string",
                    description:
                      "Concrete 1-sentence summary of data, numbers, dates, or points for this slide.",
                  },
                  imageAssetId: { type: "string" },
                },
              },
            },
          },
        },
      },
    },
  ];
}

function componentTools(batchSize: number): ChatTool[] {
  return [
    {
      type: "function",
      function: {
        name: "submit_slide_components",
        description:
          "Submit typed component payloads for the requested slide indices.",
        parameters: {
          type: "object",
          required: ["slides"],
          properties: {
            slides: {
              type: "array",
              minItems: 1,
              maxItems: batchSize,
              items: {
                type: "object",
                required: ["index", "type", "title"],
                properties: {
                  index: { type: "integer" },
                  type: { type: "string", enum: [...COMPONENT_TYPES] },
                  title: { type: "string" },
                  subtitle: { type: "string" },
                  kicker: { type: "string" },
                  number: { type: "string" },
                  lead: { type: "string" },
                  items: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        label: { type: "string" },
                        detail: { type: "string" },
                      },
                    },
                  },
                  metrics: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        value: { type: "string" },
                        label: { type: "string" },
                        delta: { type: "string" },
                      },
                    },
                  },
                  chartType: {
                    type: "string",
                    enum: ["bar", "line", "donut", "waterfall"],
                  },
                  unit: { type: "string" },
                  categories: { type: "array", items: { type: "string" } },
                  series: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        name: { type: "string" },
                        values: { type: "array", items: { type: "number" } },
                      },
                    },
                  },
                  takeaway: { type: "string" },
                  steps: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        time: { type: "string" },
                        label: { type: "string" },
                        detail: { type: "string" },
                      },
                    },
                  },
                  orientation: {
                    type: "string",
                    enum: ["horizontal", "vertical"],
                  },
                  stages: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        name: { type: "string" },
                        detail: { type: "string" },
                      },
                    },
                  },
                  left: {
                    type: "object",
                    properties: {
                      heading: { type: "string" },
                      points: { type: "array", items: { type: "string" } },
                    },
                  },
                  right: {
                    type: "object",
                    properties: {
                      heading: { type: "string" },
                      points: { type: "array", items: { type: "string" } },
                    },
                  },
                  xLabel: { type: "string" },
                  yLabel: { type: "string" },
                  quadrants: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        title: { type: "string" },
                        body: { type: "string" },
                      },
                    },
                  },
                  headers: { type: "array", items: { type: "string" } },
                  rows: {
                    type: "array",
                    items: { type: "array", items: { type: "string" } },
                  },
                  note: { type: "string" },
                  cards: {
                    type: "array",
                    items: {
                      type: "object",
                      properties: {
                        heading: { type: "string" },
                        body: { type: "string" },
                        tag: { type: "string" },
                      },
                    },
                  },
                  points: { type: "array", items: { type: "string" } },
                  caption: { type: "string" },
                  statement: { type: "string" },
                  support: { type: "string" },
                  quote: { type: "string" },
                  attribution: { type: "string" },
                  cta: { type: "string" },
                  imageAssetId: { type: "string" },
                },
              },
            },
          },
        },
      },
    },
  ];
}

/** Break streaks of >=3 identical body component types and pin cover/closing. */
export function normalizeOutlineSequence(
  items: PlannedOutlineItem[],
  targetCount: number,
): PlannedOutlineItem[] {
  const pool: SlideComponentType[] = [
    "cards",
    "kpi_row",
    "chart",
    "timeline",
    "process",
    "comparison",
    "table",
  ];
  const out = items.slice(0, targetCount).map((item, idx) => ({
    ...item,
    index: idx,
  }));
  if (out.length === 0) return out;
  out[0] = { ...out[0]!, componentType: "cover" };
  if (out.length > 1) {
    out[out.length - 1] = { ...out[out.length - 1]!, componentType: "closing" };
  }
  for (let i = 2; i < out.length - 1; i++) {
    const cur = out[i]!;
    if (cur.componentType === "cover" || cur.componentType === "closing") {
      cur.componentType = "cards";
    }
    if (
      out[i - 1]?.componentType === cur.componentType &&
      out[i - 2]?.componentType === cur.componentType
    ) {
      const replacement = pool[(i + 1) % pool.length]!;
      cur.componentType = replacement === cur.componentType ? "process" : replacement;
    }
  }
  return out;
}

/** Synthesize a deterministic SlideComponent from an outline item when an LLM skips a slide. */
export function synthesizeComponentFromOutline(
  item: PlannedOutlineItem,
): SlideComponent {
  const hint = item.hint.trim() || item.title;
  const parts = hint
    .split(/[;；。•\n]+/)
    .map((s) => s.trim())
    .filter(Boolean);

  switch (item.componentType) {
    case "cover":
      return {
        type: "cover",
        title: item.title,
        subtitle: parts[0] ?? hint,
        imageAssetId: item.imageAssetId,
      };
    case "section":
      return {
        type: "section",
        title: item.title,
        lead: parts[0],
      };
    case "agenda":
      return {
        type: "agenda",
        title: item.title,
        items: (parts.length >= 2 ? parts : [hint, "Key findings", "Next steps"]).map(
          (p) => ({ label: p }),
        ),
      };
    case "kpi_row":
      return {
        type: "kpi_row",
        title: item.title,
        metrics: (parts.length >= 2 ? parts : [hint, "Target on track"]).slice(0, 4).map((p, idx) => ({
          value: p.match(/[-+]?[$€£¥]?\d+(?:[.,]\d+)?[%BMKx+]?/i)?.[0] ?? `#${idx + 1}`,
          label: p,
        })),
      };
    case "chart":
      return {
        type: "chart",
        title: item.title,
        chartType: "bar",
        categories: ["Phase 1", "Phase 2", "Phase 3"],
        series: [{ name: item.title.slice(0, 18), values: [30, 55, 85] }],
        takeaway: hint,
      };
    case "timeline":
      return {
        type: "timeline",
        title: item.title,
        steps: (parts.length >= 2 ? parts : ["Now", "Next", "Future"]).slice(0, 5).map(
          (p, i) => ({ time: `Step ${i + 1}`, label: p }),
        ),
      };
    case "process":
      return {
        type: "process",
        title: item.title,
        orientation: "horizontal",
        stages: (parts.length >= 2 ? parts : [hint, "Execute", "Verify"]).slice(0, 4).map(
          (p) => ({ name: p }),
        ),
      };
    case "comparison":
      return {
        type: "comparison",
        title: item.title,
        left: { heading: "Current", points: [parts[0] ?? hint] },
        right: { heading: "Proposed", points: [parts[1] ?? hint] },
      };
    case "matrix_2x2":
      return {
        type: "matrix_2x2",
        title: item.title,
        quadrants: [
          { title: "Q1", body: parts[0] ?? hint },
          { title: "Q2", body: parts[1] ?? "" },
          { title: "Q3", body: parts[2] ?? "" },
          { title: "Q4", body: parts[3] ?? "" },
        ],
      };
    case "table":
      return {
        type: "table",
        title: item.title,
        headers: ["Dimension", "Detail"],
        rows: (parts.length >= 1 ? parts : [hint]).slice(0, 4).map((p, i) => [
          `Item ${i + 1}`,
          p,
        ]),
      };
    case "split_media":
      return {
        type: "split_media",
        title: item.title,
        points: parts.length > 0 ? parts : [hint],
        imageAssetId: item.imageAssetId,
      };
    case "statement":
      return {
        type: "statement",
        statement: item.title,
        support: hint !== item.title ? hint : undefined,
      };
    case "quote":
      return {
        type: "quote",
        quote: hint,
        attribution: item.title,
      };
    case "closing":
      return {
        type: "closing",
        title: item.title,
        cta: parts[0] ?? hint,
        points: parts.slice(1, 3),
        imageAssetId: item.imageAssetId,
      };
    case "cards":
    default:
      return autoUpgradeComponent({
        type: "cards",
        title: item.title,
        cards: (parts.length >= 2 ? parts : [hint]).slice(0, 4).map((p, idx) => ({
          heading: `Point ${idx + 1}`,
          body: p,
        })),
      });
  }
}

async function planOutlineWithProvider(
  options: GenerateOptions,
  locale: Locale,
  target: number,
  onProgress?: (message: string) => void,
): Promise<OutlinePlanResult> {
  const config = activeProviderConfig(options.settings);
  const items: PlannedOutlineItem[] = [];
  let deckTitle: string | undefined;
  let audience: string | undefined;

  while (items.length < target) {
    const remaining = target - items.length;
    const batch = Math.min(OUTLINE_BATCH, remaining);
    const start = items.length + 1;
    const end = items.length + batch;

    onProgress?.(
      locale === "zh-Hant"
        ? `Step 1/2：規劃第 ${start}–${end} / ${target} 頁大綱與組件路由…`
        : `Step 1/2: Routing components for slides ${start}–${end} of ${target}…`,
    );

    const prevSummary =
      items.length > 0
        ? `Existing titles (do not repeat): ${items.map((x) => x.title).join(" | ")}.`
        : "Slide 1 must use componentType 'cover'. The final slide must use componentType 'closing'.";

    const messages: ChatMessage[] = [
      {
        role: "system",
        content: [
          "You are Apeoffice, a structured presentation strategist.",
          compactComponentRoutingGuide(),
          assetCatalogBlock(options.assets ?? []),
          `Target deck size: ${target} slides. Output exactly ${batch} slides (${start}–${end}).`,
          prevSummary,
          "Call submit_deck_outline once.",
          languageBlock(locale),
        ].join("\n\n"),
      },
      {
        role: "user",
        content: `${options.prompt}\n\nPlan slides ${start}–${end} of ${target}. Pick diverse componentTypes (including chart, timeline, table, kpi_row, comparison where appropriate).`,
      },
    ];

    const completion = await chatCompletions({
      endpoint: config.apiEndpoint,
      apiKey: config.apiKey,
      model: config.model,
      messages,
      tools: outlineTools(batch),
      maxTokens: Math.min(8192, 800 + batch * 180),
    });

    const parsed = readToolOrContent<{
      title?: string;
      audience?: string;
      slides?: Array<{
        title?: string;
        componentType?: string;
        hint?: string;
        imageAssetId?: string;
      }>;
    }>(completion, "submit_deck_outline");

    const incoming = (parsed?.slides ?? []).filter((s) => Boolean(s?.title?.trim()));
    if (incoming.length === 0) break;

    if (!deckTitle && parsed?.title?.trim()) deckTitle = parsed.title.trim();
    if (!audience && parsed?.audience?.trim()) audience = parsed.audience.trim();

    for (const s of incoming) {
      if (items.length >= target) break;
      const idx = items.length;
      const rawType = s.componentType;
      const componentType: SlideComponentType = isSlideComponentType(rawType)
        ? rawType
        : idx === 0
          ? "cover"
          : idx === target - 1
            ? "closing"
            : "cards";
      items.push({
        index: idx,
        title: s.title!.trim(),
        componentType,
        hint: (s.hint ?? s.title ?? "").trim(),
        imageAssetId: s.imageAssetId?.trim() || undefined,
      });
    }
  }

  // Fallback padding if model returned fewer outline items than requested
  if (items.length === 0) {
    const legacy = fallbackPlan(options.prompt, locale, target);
    const fallbackItems: PlannedOutlineItem[] = legacy.slides.map((s, idx) => ({
      index: idx,
      title: s.title,
      componentType:
        idx === 0 ? "cover" : idx === target - 1 ? "closing" : "cards",
      hint: s.bullets.join("; "),
    }));
    return {
      title: legacy.title,
      audience: legacy.audience,
      items: normalizeOutlineSequence(fallbackItems, target),
    };
  }

  while (items.length < target) {
    const seed = items[items.length % items.length]!;
    items.push({
      index: items.length,
      title:
        locale === "zh-Hant"
          ? `${seed.title}（深入）`
          : `${seed.title} (Detail)`,
      componentType: items.length === target - 1 ? "closing" : "cards",
      hint: seed.hint,
    });
  }

  return {
    title:
      deckTitle || (locale === "zh-Hant" ? "Apeoffice 簡報" : "Apeoffice Deck"),
    audience,
    items: normalizeOutlineSequence(items, target),
  };
}

async function fillComponentBatch(
  options: GenerateOptions,
  locale: Locale,
  deckTitle: string,
  slice: PlannedOutlineItem[],
): Promise<Map<number, SlideComponent>> {
  const config = activeProviderConfig(options.settings);
  const specLines = slice
    .map(
      (s) =>
        `Slide index ${s.index}: type="${s.componentType}", title="${s.title}", hint="${s.hint}"${s.imageAssetId ? `, imageAssetId="${s.imageAssetId}"` : ""}`,
    )
    .join("\n");

  const messages: ChatMessage[] = [
    {
      role: "system",
      content: [
        "You are Apeoffice Component Filler. Fill ONLY the typed component fields needed for each slide below.",
        "Field quick-guide by type:",
        '- cover: { index, type:"cover", title, subtitle, kicker?, imageAssetId? }',
        '- section: { index, type:"section", number?, title, lead? }',
        '- agenda: { index, type:"agenda", title, items:[{label,detail?}] }',
        '- kpi_row: { index, type:"kpi_row", title, metrics:[{value,label,delta?}], takeaway? }',
        '- chart: { index, type:"chart", title, chartType:"bar"|"line"|"donut"|"waterfall", unit?, categories:[...], series:[{name,values:[number,...]}], takeaway? }',
        '- timeline: { index, type:"timeline", title, steps:[{time,label,detail?}] }',
        '- process: { index, type:"process", title, orientation:"horizontal"|"vertical", stages:[{name,detail?}] }',
        '- comparison: { index, type:"comparison", title, left:{heading,points:[]}, right:{heading,points:[]} }',
        '- matrix_2x2: { index, type:"matrix_2x2", title, xLabel?, yLabel?, quadrants:[4 items of {title,body}] }',
        '- table: { index, type:"table", title, headers:[], rows:[[]] }',
        '- cards: { index, type:"cards", title, cards:[{heading,body}] }',
        '- split_media: { index, type:"split_media", title, points:[], caption?, imageAssetId? }',
        '- statement: { index, type:"statement", title, statement, support? }',
        '- quote: { index, type:"quote", title, quote, attribution? }',
        '- closing: { index, type:"closing", title, cta, points:[] }',
        "Always return numeric arrays in chart.series[].values (no % or $ symbols inside numbers; put unit in chart.unit).",
        "Call submit_slide_components once.",
        languageBlock(locale),
      ].join("\n"),
    },
    {
      role: "user",
      content: `Deck: "${deckTitle}"\nUser brief: ${options.prompt}\n\nFill typed component payloads for these slides:\n${specLines}`,
    },
  ];

  const completion = await chatCompletions({
    endpoint: config.apiEndpoint,
    apiKey: config.apiKey,
    model: config.model,
    messages,
    tools: componentTools(slice.length),
    maxTokens: Math.min(12_000, 1_000 + slice.length * 600),
  });

  const parsed = readToolOrContent<{
    slides?: Array<Record<string, unknown>>;
  }>(completion, "submit_slide_components");

  const map = new Map<number, SlideComponent>();
  const rows = Array.isArray(parsed?.slides) ? parsed.slides : [];

  for (let i = 0; i < rows.length; i++) {
    const raw = rows[i] ?? {};
    const rawIdx = typeof raw.index === "number" ? raw.index : slice[i]?.index;
    if (rawIdx === undefined) continue;
    const matchItem = slice.find((s) => s.index === rawIdx) ?? slice[i];
    if (!matchItem) continue;

    // Preserve intended type if model omitted it
    const withType = {
      ...raw,
      type: isSlideComponentType(raw.type) ? raw.type : matchItem.componentType,
      title: typeof raw.title === "string" && raw.title.trim() ? raw.title : matchItem.title,
    };
    const normalized = autoUpgradeComponent(
      normalizeSlideComponent(withType, matchItem.title),
    );
    map.set(matchItem.index, normalized);
  }
  return map;
}

/** Legacy helper preserved for tests and offline fallback. */
function contentPadSlide(
  prompt: string,
  locale: Locale,
  page: number,
  seed?: { title: string; bullets: string[] },
): { title: string; bullets: string[]; imageAssetId?: string } {
  const snippet = prompt.slice(0, 100) || "Apeoffice";
  if (locale === "zh-Hant") {
    const bullets = seed?.bullets?.length
      ? [...seed.bullets.slice(0, 3), `延續主題（第 ${page} 頁）`]
      : [
          snippet,
          "每頁一個清楚重點",
          "對應提示詞展開",
          "具體、可簡報的要點",
        ];
    return {
      title: seed?.title ? `延伸：${seed.title}` : `第 ${page} 頁`,
      bullets: bullets.slice(0, 4),
    };
  }
  const bullets = seed?.bullets?.length
    ? [...seed.bullets.slice(0, 3), `Continued on slide ${page}`]
    : [
        snippet,
        "One idea per slide",
        "Expand the brief",
        "Concrete, presentable bullets",
      ];
  return {
    title: seed?.title ? `More: ${seed.title}` : `Slide ${page}`,
    bullets: bullets.slice(0, 4),
  };
}

export function fallbackPlan(
  prompt: string,
  locale: Locale,
  slideCount = DEFAULT_SLIDE_COUNT,
): {
  title: string;
  audience?: string;
  slides: Array<{ title: string; bullets: string[]; imageAssetId?: string }>;
} {
  const count = clampSlideCount(slideCount);
  const slides = Array.from({ length: count }, (_, i) =>
    contentPadSlide(prompt, locale, i + 1),
  );
  return {
    title: locale === "zh-Hant" ? "Apeoffice 簡報" : "Apeoffice deck",
    audience: locale === "zh-Hant" ? "一般聽眾" : "General",
    slides,
  };
}

export function padPlannedSlides(
  slides: Array<{ title: string; bullets: string[]; imageAssetId?: string }>,
  target: number,
  prompt: string,
  locale: Locale,
): Array<{ title: string; bullets: string[]; imageAssetId?: string }> {
  const next = [...slides];
  while (next.length < target) {
    const seed = slides[next.length % Math.max(slides.length, 1)];
    next.push(contentPadSlide(prompt, locale, next.length + 1, seed));
  }
  return next.slice(0, target);
}

function toBase64(bytes: Uint8Array): string {
  let binary = "";
  for (const value of bytes) binary += String.fromCharCode(value);
  return btoa(binary);
}

export async function generateDeck(
  options: GenerateOptions,
): Promise<GenerationJob> {
  const id = createJobId();
  const createdAt = new Date().toISOString();
  const emit = (status: GenerationJob["status"], message: string) =>
    options.onProgress?.({ status, message });

  const deckLocale = resolveDeckLocale(
    options.settings.locale,
    options.prompt,
  );
  const targetSlides = clampSlideCount(
    options.slideCount ?? DEFAULT_SLIDE_COUNT,
  );
  emit(
    "planning",
    deckLocale === "zh-Hant"
      ? `目標 ${targetSlides} 頁投影片（兩階段組件規劃）`
      : `Target ${targetSlides} slides (two-step component planning)`,
  );

  let outlinePlan: OutlinePlanResult;
  const filledMap = new Map<number, SlideComponent>();

  try {
    outlinePlan = await planOutlineWithProvider(
      options,
      deckLocale,
      targetSlides,
      (message) => emit("planning", message),
    );

    // Step 2: Fill typed component props in small batches with automatic size fallback
    let cursor = 0;
    while (cursor < outlinePlan.items.length) {
      const remaining = outlinePlan.items.length - cursor;
      const trySizes = [
        Math.min(COMPONENT_BATCH, remaining),
        Math.min(3, remaining),
        1,
      ].filter((sz, idx, arr) => sz > 0 && arr.indexOf(sz) === idx);

      let batchDone = 0;
      for (const batchSize of trySizes) {
        const slice = outlinePlan.items.slice(cursor, cursor + batchSize);
        emit(
          "planning",
          deckLocale === "zh-Hant"
            ? `Step 2/2：填充第 ${cursor + 1}–${cursor + batchSize} / ${targetSlides} 頁組件資料…`
            : `Step 2/2: Filling component data for slides ${cursor + 1}–${cursor + batchSize} of ${targetSlides}…`,
        );
        try {
          const result = await fillComponentBatch(
            options,
            deckLocale,
            outlinePlan.title,
            slice,
          );
          for (const [k, v] of result) filledMap.set(k, v);
          batchDone = batchSize;
          if (result.size > 0) break;
        } catch {
          // Retry with smaller batch
        }
      }
      cursor += Math.max(1, batchDone);
    }
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return {
      id,
      prompt: options.prompt,
      createdAt,
      status: "error",
      error: message,
      artifactsDir: options.artifactsDir,
    };
  }

  // Theme resolution (Brand tokens)
  const colorFromPicker = options.themeId
    ? options.themeId
    : options.templateId && options.templateId !== "auto"
      ? resolveTemplateThemeId(options.templateId, options.prompt, pickDeckTheme)
      : null;
  const themeId =
    colorFromPicker ??
    resolveTemplateThemeId(options.templateId, options.prompt, pickDeckTheme);
  const theme = resolveDeckTheme(themeId);
  emit("planning", `Theme: ${theme.name} (${themeId})`);

  let pages: SlideSpec[] = outlinePlan.items.map((item, idx) => {
    const comp = filledMap.get(item.index) ?? synthesizeComponentFromOutline(item);
    const legacy = componentToLegacySlide(comp);
    return {
      id: `s${idx + 1}`,
      title: legacy.title,
      bullets: legacy.bullets,
      layoutId: legacy.layoutId,
      imageAssetId: item.imageAssetId ?? legacy.imageAssetId,
      component: comp,
    };
  });

  emit("auditing", "Checking component data & CJK layout bounds…");
  const findings = auditSlides(pages);
  for (const finding of findings) {
    emit(
      "auditing",
      `${finding.severity}: ${finding.slideId} — ${finding.message}`,
    );
  }

  emit("fixing", "Applying deterministic component & CJK fixes…");
  const fixed = fixSlides(pages);
  pages = fixed.pages;
  for (const note of fixed.applied) {
    emit("fixing", note);
  }

  const assets = options.assets ?? [];
  if (assets.length > 0) {
    pages = assignAssetsToSlides(pages, assets);
    // Sync imageAssetId back onto component where applicable
    pages = pages.map((page) => {
      if (!page.component || !page.imageAssetId) return page;
      if (
        page.component.type === "cover" ||
        page.component.type === "split_media" ||
        page.component.type === "closing"
      ) {
        return {
          ...page,
          component: { ...page.component, imageAssetId: page.imageAssetId },
        };
      }
      return page;
    });
    const placed = pages.filter((page) => page.imageAssetId).length;
    emit(
      "building",
      `Placing ${placed} of ${assets.length} library image(s) into the deck…`,
    );
  }

  const outline: DeckOutline = {
    title: outlinePlan.title,
    audience: outlinePlan.audience,
    slideCount: pages.length,
    themeId,
    style: theme,
    slides: pages.map((page) => ({
      id: page.id,
      title: page.title,
      summary: (page.bullets ?? []).join("; "),
      layoutId: page.layoutId,
    })),
  };

  emit("building", "Compiling DrawingML components & 16:9 shells into .pptx…");

  try {
    const byId = new Map(assets.map((asset) => [asset.id, asset]));
    const compiledInputs: CompiledSlideInput[] = pages.map((page, index) => {
      const comp =
        page.component ??
        componentFromLegacySlide(page, index, pages.length);
      const asset = page.imageAssetId ? byId.get(page.imageAssetId) : undefined;
      return {
        component: comp,
        image: asset
          ? {
              fileName: asset.name || `${asset.id}.png`,
              mime: asset.mime,
              bytes: asset.bytes,
            }
          : undefined,
      };
    });

    const bytes = await buildComponentPptx(compiledInputs, {
      themeId,
      style: theme,
      locale: deckLocale,
      availableTemplateIds: options.availableTemplateIds,
      loadTemplateBytes: options.loadTemplateBytes,
      useEditorialShells: true,
    });

    const outputPath = await options.writePptx(`${id}.pptx`, bytes);
    emit("done", `Deck saved to ${outputPath}`);
    return {
      id,
      prompt: options.prompt,
      createdAt,
      status: "done",
      outline,
      pages,
      outputPath,
      artifactsDir: options.artifactsDir,
    };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return {
      id,
      prompt: options.prompt,
      createdAt,
      status: "error",
      outline,
      pages,
      error: message,
      artifactsDir: options.artifactsDir,
    };
  }
}

export { toBase64 };
