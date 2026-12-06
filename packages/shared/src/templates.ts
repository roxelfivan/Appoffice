import { DECK_THEMES, type DeckThemeId } from "./deck.js";
import type { Locale } from "./providers.js";

/** Curated example templates shown in the Generate UI (theme + use-case). */
export type DeckTemplatePreset = {
  id: string;
  themeId: DeckThemeId;
  /** `auto` follows prompt keywords instead of a fixed theme. */
  auto?: boolean;
  label: Record<Locale, string>;
  blurb: Record<Locale, string>;
};

export const DECK_TEMPLATES: DeckTemplatePreset[] = [
  {
    id: "auto",
    themeId: "warm",
    auto: true,
    label: { en: "Auto", "zh-Hant": "自動" },
    blurb: {
      en: "Pick a theme from your prompt keywords.",
      "zh-Hant": "依提示詞關鍵字自動選擇主題。",
    },
  },
  {
    id: "warm",
    themeId: "warm",
    label: { en: "Warm Gold", "zh-Hant": "暖金" },
    blurb: {
      en: "Cream paper + gold accent — everyday decks.",
      "zh-Hant": "奶油紙底＋金色強調，日常簡報。",
    },
  },
  {
    id: "presenton",
    themeId: "presenton",
    label: { en: "Presenton Blue", "zh-Hant": "專業藍" },
    blurb: {
      en: "Clean corporate blue (Presenton-style tokens).",
      "zh-Hant": "乾淨企業藍（Presenton 風格）。",
    },
  },
  {
    id: "cyan",
    themeId: "cyan",
    label: { en: "Slidev Cyan", "zh-Hant": "Slidev 青" },
    blurb: {
      en: "Developer-talk cyan from Slidev default.",
      "zh-Hant": "開發者演講風，取自 Slidev 預設青。",
    },
  },
  {
    id: "seriph",
    themeId: "seriph",
    label: { en: "Seriph Slate", "zh-Hant": "Seriph 灰青" },
    blurb: {
      en: "Editorial keynote slate (Slidev Seriph).",
      "zh-Hant": "敘事 keynote 灰青（Slidev Seriph）。",
    },
  },
  {
    id: "consulting",
    themeId: "consulting",
    label: { en: "Consulting Navy", "zh-Hant": "顧問海軍藍" },
    blurb: {
      en: "Navy + electric accent for strategy reports.",
      "zh-Hant": "海軍藍＋電光藍，策略報告用。",
    },
  },
  {
    id: "technical",
    themeId: "technical",
    label: { en: "Technical Depth", "zh-Hant": "技術深色" },
    blurb: {
      en: "Dark schematic field for architecture talks.",
      "zh-Hant": "深色示意底，架構／技術簡報。",
    },
  },
  {
    id: "mint",
    themeId: "mint",
    label: { en: "Mint Blue", "zh-Hant": "薄荷藍" },
    blurb: {
      en: "Calm mint surfaces for product updates.",
      "zh-Hant": "清爽薄荷色，產品更新用。",
    },
  },
  {
    id: "rose",
    themeId: "rose",
    label: { en: "Light Rose", "zh-Hant": "淺玫瑰" },
    blurb: {
      en: "Soft rose field for creative pitches.",
      "zh-Hant": "柔和玫瑰底，創意提案用。",
    },
  },
  {
    id: "edge",
    themeId: "edge",
    label: { en: "Edge Yellow", "zh-Hant": "邊緣黃" },
    blurb: {
      en: "High-attention yellow for bold launches.",
      "zh-Hant": "高對比黃色，大膽發表會用。",
    },
  },
  {
    id: "sunset",
    themeId: "sunset",
    label: { en: "Sunset", "zh-Hant": "日落橙" },
    blurb: {
      en: "Warm orange energy for startup pitches.",
      "zh-Hant": "暖橘能量，新創 pitch 用。",
    },
  },
  {
    id: "signal",
    themeId: "signal",
    label: { en: "Signal Dark", "zh-Hant": "訊號深色" },
    blurb: {
      en: "Dark ops palette with lime/danger accents.",
      "zh-Hant": "深色維運風，萊姆／警示強調色。",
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
