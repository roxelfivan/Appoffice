import { DECK_THEMES, type DeckThemeId } from "./deck.js";
import type { Locale } from "./providers.js";

/** Curated free templates shown in the Generate UI (Presenton explore + Auto). */
export type DeckTemplatePreset = {
  id: string;
  themeId: DeckThemeId;
  /** `auto` follows prompt keywords instead of a fixed theme. */
  auto?: boolean;
  /** Presenton explore free template (Apache-2.0). */
  source?: "presenton";
  label: Record<Locale, string>;
  blurb: Record<Locale, string>;
};

/**
 * Free Presenton templates from https://presenton.ai/explore
 * (Dynamic, Executive, Momentum, General, Modern, Standard, Swift).
 */
export const DECK_TEMPLATES: DeckTemplatePreset[] = [
  {
    id: "auto",
    themeId: "general",
    auto: true,
    label: { en: "Auto", "zh-Hant": "自動" },
    blurb: {
      en: "Pick a free theme from your prompt keywords.",
      "zh-Hant": "依提示詞關鍵字自動選擇免費主題。",
    },
  },
  {
    id: "dynamic",
    themeId: "dynamic",
    source: "presenton",
    label: { en: "Dynamic", "zh-Hant": "Dynamic 動態" },
    blurb: {
      en: "Dark cinematic field + warm accents — vision & keynotes.",
      "zh-Hant": "深色高對比＋暖色強調，願景／演講用。",
    },
  },
  {
    id: "executive",
    themeId: "executive",
    source: "presenton",
    label: { en: "Executive", "zh-Hant": "Executive 高管" },
    blurb: {
      en: "Violet boardroom restraint for strategy decisions.",
      "zh-Hant": "紫調董事會風，策略決策簡報。",
    },
  },
  {
    id: "momentum",
    themeId: "momentum",
    source: "presenton",
    label: { en: "Momentum", "zh-Hant": "Momentum 動能" },
    blurb: {
      en: "High-energy business blue for reviews & roadmaps.",
      "zh-Hant": "企業藍動能風，績效／路線圖用。",
    },
  },
  {
    id: "general",
    themeId: "general",
    source: "presenton",
    label: { en: "General", "zh-Hant": "General 通用" },
    blurb: {
      en: "Clean multipurpose spacing for everyday decks.",
      "zh-Hant": "乾淨通用版面，日常簡報適用。",
    },
  },
  {
    id: "modern",
    themeId: "modern",
    source: "presenton",
    label: { en: "Modern", "zh-Hant": "Modern 現代" },
    blurb: {
      en: "Blue + amber accents for product & brand pitches.",
      "zh-Hant": "藍＋琥珀強調，產品／品牌提案。",
    },
  },
  {
    id: "standard",
    themeId: "standard",
    source: "presenton",
    label: { en: "Standard", "zh-Hant": "Standard 標準" },
    blurb: {
      en: "Balanced green/blue business reports.",
      "zh-Hant": "綠藍平衡風，商務報告用。",
    },
  },
  {
    id: "swift",
    themeId: "swift",
    source: "presenton",
    label: { en: "Swift", "zh-Hant": "Swift 迅捷" },
    blurb: {
      en: "Bright cyan energy for fast pitches & updates.",
      "zh-Hant": "亮青動能，快速 pitch／更新用。",
    },
  },
];

export function templateSwatch(themeId: DeckThemeId): {
  primary: string;
  secondary: string;
  background: string;
} {
  const theme = DECK_THEMES[themeId];
  return {
    primary: theme.primary,
    secondary: theme.secondary,
    background: theme.background,
  };
}

export function resolveTemplateThemeId(
  templateId: string | undefined,
  prompt: string,
  pickTheme: (prompt: string) => DeckThemeId,
): DeckThemeId {
  const preset = DECK_TEMPLATES.find((item) => item.id === templateId);
  if (!preset || preset.auto) return pickTheme(prompt);
  return preset.themeId;
}
