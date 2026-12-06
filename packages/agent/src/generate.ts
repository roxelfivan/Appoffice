import {
  assignAssetsToSlides,
  assignSlideLayouts,
  createJobId,
  imageExtensionForMime,
  pickDeckTheme,
  resolveDeckTheme,
  resolveTemplateThemeId,
  type AppSettings,
  type DeckAsset,
  type DeckOutline,
  type DeckThemeId,
  type GenerationJob,
  type Locale,
  type SlideSpec,
  activeProviderConfig,
  clampSlideCount,
  DEFAULT_SLIDE_COUNT,
} from "@apeoffice/shared";
import { buildMinimalPptx } from "@apeoffice/office-bridge";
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
  /** Session library photos to embed (already downloaded locally). */
  assets?: DeckAsset[];
  /** Exact number of slides to plan (clamped to 3–80). */
  slideCount?: number;
  /** Persist bytes for the finished deck. Returns the final path. */
  writePptx: (fileName: string, bytes: Uint8Array) => Promise<string>;
  onProgress?: (event: GenerateProgress) => void;
};

/** How many slides to request per provider call (avoids truncated tool JSON). */
const PLAN_BATCH = 8;

function planTools(batchSize: number): ChatTool[] {
  const size = Math.max(1, Math.min(PLAN_BATCH, batchSize));
  return [
    {
      type: "function",
      function: {
        name: "submit_deck_plan",
        description:
          "Submit deck title plus this batch of slides used to build a local .pptx file.",
        parameters: {
          type: "object",
          additionalProperties: false,
          required: ["title", "slides"],
          properties: {
            title: { type: "string" },
            audience: { type: "string" },
            slides: {
              type: "array",
              minItems: 1,
              maxItems: size,
              items: {
                type: "object",
                additionalProperties: false,
                required: ["title", "bullets"],
                properties: {
                  title: { type: "string" },
                  bullets: {
                    type: "array",
                    items: { type: "string" },
                    minItems: 1,
                    maxItems: 6,
                  },
                  imageAssetId: {
                    type: "string",
                    description:
                      "Optional id from the provided asset catalog. Use each id at most once. Never invent URLs.",
                  },
                },
              },
            },
          },
        },
      },
    },
  ];
}

type PlannedDeck = {
  title: string;
  audience?: string;
  slides: Array<{ title: string; bullets: string[]; imageAssetId?: string }>;
};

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
    // Chinese characters in the prompt → prefer Traditional when app/UI is not forced otherwise.
    return "zh-Hant";
  }
  return settingsLocale;
}

function languageBlock(locale: Locale): string {
  if (locale === "zh-Hant") {
    return [
      "LANGUAGE (mandatory): Write EVERY slide title and EVERY bullet in Traditional Chinese (繁體中文).",
      "Do not use English sentences. Proper nouns may stay in original script.",
      "title / audience / bullets fields must all be 繁體中文.",
    ].join(" ");
  }
  return "LANGUAGE: Write slide titles and bullets in English.";
}

function assetCatalogBlock(assets: DeckAsset[]): string {
  if (assets.length === 0) {
    return "Do not invent remote image URLs or stock-photo links; the app adds free local geometric illustrations.";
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
    "The user provided a local image library. Assign images with imageAssetId using only these ids; each id at most once.",
    "Prefer cover, split_media, intro, and closing slides for photos. Never invent remote URLs.",
    "Asset catalog:",
    ...lines,
  ].join(" ");
}

function systemPrompt(
  locale: Locale,
  assets: DeckAsset[],
  target: number,
  batch: number,
  startIndex: number,
  previousTitles: string[],
): string {
  const start = startIndex + 1;
  const end = startIndex + batch;
  const used =
    previousTitles.length > 0
      ? `Do not repeat these existing titles: ${previousTitles.join(" | ")}.`
      : "Open with a cover, then develop the topic fully; end the whole deck with a close on the last slide.";
  return [
    "You are Apeoffice, a local PowerPoint planner.",
    "Plan concise, presentation-ready slides.",
    assetCatalogBlock(assets),
    "Prefer 3–5 short bullets per slide so pages stay as readable body slides (not a mosaic of tiny panes).",
    "Do not force a comparison pair or a 4-card grid on most pages. Use a KPI or one-line statement only when the content is truly a single metric or quote.",
    `The finished deck MUST contain exactly ${target} slides.`,
    `This call: submit exactly ${batch} slides (numbers ${start}–${end} of ${target}).`,
    used,
    "Always call submit_deck_plan exactly once.",
    languageBlock(locale),
  ].join(" ");
}

function contentPadSlide(
  prompt: string,
  locale: Locale,
  page: number,
  seed?: { title: string; bullets: string[] },
): PlannedDeck["slides"][number] {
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
): PlannedDeck {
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
  slides: PlannedDeck["slides"],
  target: number,
  prompt: string,
  locale: Locale,
): PlannedDeck["slides"] {
  const next = [...slides];
  while (next.length < target) {
    const seed = slides[next.length % Math.max(slides.length, 1)];
    next.push(contentPadSlide(prompt, locale, next.length + 1, seed));
  }
  return next.slice(0, target);
}

function parsePlannedDeck(raw: string): PlannedDeck | null {
  try {
    const parsed = JSON.parse(raw) as PlannedDeck;
    if (Array.isArray(parsed.slides) && parsed.slides.length > 0) {
      return parsed;
    }
  } catch {
    return null;
  }
  return null;
}

function readPlanFromCompletion(
  completion: Awaited<ReturnType<typeof chatCompletions>>,
): PlannedDeck | null {
  const message = completion.choices[0]?.message;
  const toolCall = message?.tool_calls?.[0];
  if (toolCall?.function.name === "submit_deck_plan") {
    const parsed = parsePlannedDeck(toolCall.function.arguments);
    if (parsed) return parsed;
  }
  if (message?.content) {
    return parsePlannedDeck(message.content);
  }
  return null;
}

async function planBatch(
  options: GenerateOptions,
  locale: Locale,
  target: number,
  startIndex: number,
  batch: number,
  previousTitles: string[],
  title?: string,
): Promise<PlannedDeck | null> {
  const config = activeProviderConfig(options.settings);
  const start = startIndex + 1;
  const end = startIndex + batch;
  const continueHint =
    previousTitles.length > 0
      ? `\n\nContinue the deck titled “${title ?? "Untitled"}”. Submit only slides ${start}–${end}.`
      : "";
  const zhHint =
    locale === "zh-Hant" ? "\n\n（請以繁體中文輸出所有投影片標題與要點。）" : "";
  const messages: ChatMessage[] = [
    {
      role: "system",
      content: systemPrompt(
        locale,
        options.assets ?? [],
        target,
        batch,
        startIndex,
        previousTitles,
      ),
    },
    {
      role: "user",
      content: `${options.prompt}\n\nCreate a ${target}-slide deck. This request is for slides ${start}–${end} of ${target}.${continueHint}${zhHint}`,
    },
  ];

  const completion = await chatCompletions({
    endpoint: config.apiEndpoint,
    apiKey: config.apiKey,
    model: config.model,
    messages,
    tools: planTools(batch),
    maxTokens: Math.min(16_384, 1_200 + batch * 420),
  });
  return readPlanFromCompletion(completion);
}

async function planWithProvider(
  options: GenerateOptions,
  locale: Locale,
  onProgress?: (message: string) => void,
): Promise<PlannedDeck> {
  const target = clampSlideCount(options.slideCount ?? DEFAULT_SLIDE_COUNT);
  const slides: PlannedDeck["slides"] = [];
  let title: string | undefined;
  let audience: string | undefined;

  while (slides.length < target) {
    const remaining = target - slides.length;
    let incoming: PlannedDeck["slides"] = [];
    let planned: PlannedDeck | null = null;
    const trySizes = [
      Math.min(PLAN_BATCH, remaining),
      Math.min(6, remaining),
      Math.min(4, remaining),
    ].filter((size, index, all) => size > 0 && all.indexOf(size) === index);

    for (const batch of trySizes) {
      const start = slides.length + 1;
      const end = slides.length + batch;
      onProgress?.(
        locale === "zh-Hant"
          ? `規劃第 ${start}–${end} / ${target} 頁…`
          : `Planning slides ${start}–${end} of ${target}…`,
      );
      planned = await planBatch(
        options,
        locale,
        target,
        slides.length,
        batch,
        slides.map((slide) => slide.title),
        title,
      );
      incoming = (planned?.slides ?? []).filter(
        (slide) =>
          typeof slide?.title === "string" &&
          Array.isArray(slide.bullets) &&
          slide.bullets.length > 0,
      );
      if (incoming.length > 0) break;
    }
    if (!incoming.length) break;
    if (!title && planned?.title) title = planned.title;
    if (!audience && planned?.audience) audience = planned.audience;
    slides.push(...incoming);
  }

  if (slides.length === 0) {
    return fallbackPlan(options.prompt, locale, target);
  }
  if (slides.length < target) {
    onProgress?.(
      locale === "zh-Hant"
        ? `模型只規劃了 ${slides.length} 頁，補齊至 ${target} 頁…`
        : `Model returned ${slides.length} slides; padding to ${target}…`,
    );
    return {
      title:
        title || (locale === "zh-Hant" ? "Apeoffice 簡報" : "Apeoffice deck"),
      audience,
      slides: padPlannedSlides(slides, target, options.prompt, locale),
    };
  }
  return {
    title: title || (locale === "zh-Hant" ? "Apeoffice 簡報" : "Apeoffice deck"),
    audience,
    slides: slides.slice(0, target),
  };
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
  emit(
    "planning",
    deckLocale === "zh-Hant"
      ? "以繁體中文規劃投影片…"
      : "Planning slides with your AI provider…",
  );

  const targetSlides = clampSlideCount(
    options.slideCount ?? DEFAULT_SLIDE_COUNT,
  );
  emit(
    "planning",
    deckLocale === "zh-Hant"
      ? `目標 ${targetSlides} 頁投影片`
      : `Target ${targetSlides} slides`,
  );

  let planned: PlannedDeck;
  try {
    planned = await planWithProvider(options, deckLocale, (message) =>
      emit("planning", message),
    );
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

  const themeId =
    options.themeId ??
    resolveTemplateThemeId(options.templateId, options.prompt, pickDeckTheme);
  const theme = resolveDeckTheme(themeId);
  emit("planning", `Theme: ${theme.name} (${themeId})`);

  const outline: DeckOutline = {
    title: planned.title,
    audience: planned.audience,
    slideCount: planned.slides.length,
    themeId,
    style: theme,
    slides: planned.slides.map((slide, index) => ({
      id: `s${index + 1}`,
      title: slide.title,
      summary: slide.bullets.join("; "),
    })),
  };

  let pages: SlideSpec[] = planned.slides.map((slide, index) => ({
    id: `s${index + 1}`,
    title: slide.title,
    bullets: slide.bullets,
    imageAssetId: slide.imageAssetId,
  }));

  emit("auditing", "Checking slide structure…");
  const findings = auditSlides(pages);
  for (const finding of findings) {
    emit(
      "auditing",
      `${finding.severity}: ${finding.slideId} — ${finding.message}`,
    );
  }

  if (findings.length > 0) {
    emit("fixing", "Applying deterministic layout fixes…");
    const fixed = fixSlides(pages);
    pages = fixed.pages;
    for (const note of fixed.applied) {
      emit("fixing", note);
    }
  }

  const layouts = assignSlideLayouts(pages);
  pages = pages.map((page, index) => ({
    ...page,
    layoutId: layouts[index],
  }));
  const assets = options.assets ?? [];
  if (assets.length > 0) {
    pages = assignAssetsToSlides(pages, assets);
    const placed = pages.filter((page) => page.imageAssetId).length;
    emit(
      "building",
      `Placing ${placed} of ${assets.length} library image(s) into the deck…`,
    );
  }
  outline.slideCount = pages.length;
  outline.slides = pages.map((page) => ({
    id: page.id,
    title: page.title,
    summary: (page.bullets ?? []).join("; "),
    layoutId: page.layoutId,
  }));

  emit("building", "Writing colorful .pptx on disk…");

  try {
    const byId = new Map(assets.map((asset) => [asset.id, asset]));
    const bytes = await buildMinimalPptx(
      pages.map((slide) => {
        const asset = slide.imageAssetId
          ? byId.get(slide.imageAssetId)
          : undefined;
        const ext = asset ? imageExtensionForMime(asset.mime) : "png";
        return {
          title: slide.title,
          bullets: slide.bullets,
          layoutId: slide.layoutId,
          image: asset
            ? {
                fileName: `${asset.id}.${ext}`,
                mime: asset.mime,
                bytes: asset.bytes,
              }
            : undefined,
        };
      }),
      {
        themeId,
        style: theme,
        locale: deckLocale,
        illustrations: true,
      },
    );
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
