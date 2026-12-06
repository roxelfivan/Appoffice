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
  /** Persist bytes for the finished deck. Returns the final path. */
  writePptx: (fileName: string, bytes: Uint8Array) => Promise<string>;
  onProgress?: (event: GenerateProgress) => void;
};

const tools: ChatTool[] = [
  {
    type: "function",
    function: {
      name: "submit_deck_plan",
      description:
        "Submit the final deck outline and per-slide content used to build a local .pptx file.",
      parameters: {
        type: "object",
        additionalProperties: false,
        required: ["title", "slides"],
        properties: {
          title: { type: "string" },
          audience: { type: "string" },
          slides: {
            type: "array",
            minItems: 3,
            maxItems: 12,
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

function systemPrompt(locale: Locale, assets: DeckAsset[]): string {
  return [
    "You are Apeoffice, a local PowerPoint planner.",
    "Plan concise, presentation-ready slides.",
    assetCatalogBlock(assets),
    "Maximize layout variety via bullet density: include a one-line statement, a KPI fact (first bullet starts with a number/%), a 2-bullet comparison, a 3-step sequence, a 4-item card set, and denser agenda slides when the deck is long enough.",
    "Prefer concrete short bullets suitable for cover/intro/statement/fact layouts from Slidev-style decks.",
    "Always call submit_deck_plan exactly once with 3–12 slides.",
    languageBlock(locale),
  ].join(" ");
}

function fallbackPlan(prompt: string, locale: Locale): PlannedDeck {
  if (locale === "zh-Hant") {
    return {
      title: "Apeoffice 簡報",
      audience: "一般聽眾",
      slides: [
        {
          title: "概覽",
          bullets: [prompt.slice(0, 160) || "以 Apeoffice 本機產生"],
        },
        {
          title: "重點",
          bullets: ["本機 .pptx 檔案", "設定中使用自備 API 金鑰", "不上傳 Office 檔案"],
        },
        {
          title: "下一步",
          bullets: ["開啟檔案", "在慣用軟體中編輯", "用新提示詞再迭代"],
        },
      ],
    };
  }
  return {
    title: "Apeoffice deck",
    audience: "General",
    slides: [
      {
        title: "Overview",
        bullets: [prompt.slice(0, 160) || "Generated locally with Apeoffice"],
      },
      {
        title: "Key points",
        bullets: [
          "Local .pptx on disk",
          "BYOK AI in Settings",
          "No upload of Office files",
        ],
      },
      {
        title: "Next steps",
        bullets: [
          "Open the file",
          "Edit in your preferred app",
          "Iterate with another prompt",
        ],
      },
    ],
  };
}

async function planWithProvider(
  options: GenerateOptions,
  locale: Locale,
): Promise<PlannedDeck> {
  const config = activeProviderConfig(options.settings);
  const messages: ChatMessage[] = [
    { role: "system", content: systemPrompt(locale, options.assets ?? []) },
    {
      role: "user",
      content:
        locale === "zh-Hant"
          ? `${options.prompt}\n\n（請以繁體中文輸出所有投影片標題與要點。）`
          : options.prompt,
    },
  ];

  const completion = await chatCompletions({
    endpoint: config.apiEndpoint,
    apiKey: config.apiKey,
    model: config.model,
    messages,
    tools,
  });

  const message = completion.choices[0]?.message;
  const toolCall = message?.tool_calls?.[0];
  if (toolCall?.function.name === "submit_deck_plan") {
    const parsed = JSON.parse(toolCall.function.arguments) as PlannedDeck;
    if (Array.isArray(parsed.slides) && parsed.slides.length > 0) {
      return parsed;
    }
  }

  if (message?.content) {
    try {
      const parsed = JSON.parse(message.content) as PlannedDeck;
      if (Array.isArray(parsed.slides) && parsed.slides.length > 0) {
        return parsed;
      }
    } catch {
      // fall through
    }
  }

  return fallbackPlan(options.prompt, locale);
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

  let planned: PlannedDeck;
  try {
    planned = await planWithProvider(options, deckLocale);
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
    emit("building", `Placing ${assets.length} library image(s) into the deck…`);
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
