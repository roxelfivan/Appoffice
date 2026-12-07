import { DECK_THEMES, type DeckThemeId } from "./deck.js";
import {
  PPT_MASTER_EXAMPLES,
  PPT_MASTER_GALLERY_URL,
} from "./ppt-master-examples.js";
import type { Locale } from "./providers.js";

export type TemplateSource = "presenton" | "ppt-master";
export type TemplateCategory =
  | "all"
  | "presenton"
  | "ppt-master-style"
  | "ppt-master-look"
  | "business"
  | "technology"
  | "education"
  | "culture"
  | "design"
  | "data";

/** Curated free templates shown in the Generate UI. */
export type DeckTemplatePreset = {
  id: string;
  themeId: DeckThemeId;
  /** `auto` follows prompt keywords instead of a fixed theme. */
  auto?: boolean;
  source?: TemplateSource;
  /** UI filter chips (gallery-aligned). */
  categories: TemplateCategory[];
  label: Record<Locale, string>;
  blurb: Record<Locale, string>;
};

const L = (en: string, zh: string): Record<Locale, string> => ({
  en,
  "zh-Hant": zh,
});

const presenton = (
  id: DeckThemeId,
  label: Record<Locale, string>,
  blurb: Record<Locale, string>,
): DeckTemplatePreset => ({
  id,
  themeId: id,
  source: "presenton",
  categories: ["presenton"],
  label,
  blurb,
});

const pmStyle = (
  id: DeckThemeId,
  label: Record<Locale, string>,
  blurb: Record<Locale, string>,
  extra: TemplateCategory[] = ["business"],
): DeckTemplatePreset => ({
  id,
  themeId: id,
  source: "ppt-master",
  categories: ["ppt-master-style", ...extra],
  label,
  blurb,
});

const pmLook = (
  id: DeckThemeId,
  label: Record<Locale, string>,
  blurb: Record<Locale, string>,
  extra: TemplateCategory[] = ["design"],
): DeckTemplatePreset => ({
  id,
  themeId: id,
  source: "ppt-master",
  categories: ["ppt-master-look", ...extra],
  label,
  blurb,
});

/**
 * Free template bank:
 * - Presenton explore (Apache-2.0)
 * - ppt-master style workspaces + visual looks from the MIT examples gallery
 *   https://hugohe3.github.io/ppt-master-examples/
 */
export const DECK_TEMPLATES: DeckTemplatePreset[] = [
  {
    id: "auto",
    themeId: "general",
    auto: true,
    categories: [],
    label: L("Auto", "自動"),
    blurb: L(
      "Match Presenton or ppt-master looks from your prompt.",
      "依提示詞自動匹配 Presenton／ppt-master 風格。",
    ),
  },

  // Presenton free explore
  presenton(
    "dynamic",
    L("Dynamic", "Dynamic 動態"),
    L("Dark cinematic + warm accents.", "深色高對比＋暖色強調。"),
  ),
  presenton(
    "executive",
    L("Executive", "Executive 高管"),
    L("Violet boardroom restraint.", "紫調董事會風。"),
  ),
  presenton(
    "momentum",
    L("Momentum", "Momentum 動能"),
    L("High-energy business blue.", "企業藍動能風。"),
  ),
  presenton(
    "general",
    L("General", "General 通用"),
    L("Clean multipurpose spacing.", "乾淨通用版面。"),
  ),
  presenton(
    "modern",
    L("Modern", "Modern 現代"),
    L("Blue + amber product pitches.", "藍＋琥珀產品提案。"),
  ),
  presenton(
    "standard",
    L("Standard", "Standard 標準"),
    L("Balanced green/blue reports.", "綠藍平衡商務報告。"),
  ),
  presenton(
    "swift",
    L("Swift", "Swift 迅捷"),
    L("Bright cyan fast updates.", "亮青快速更新。"),
  ),

  // ppt-master style templates (method + fallback colors)
  pmStyle(
    "pm_mbb",
    L("MBB Consulting", "顧問策略稿"),
    L("Answer-first dense exhibits.", "結論先行、展證密集。"),
    ["business"],
  ),
  pmStyle(
    "pm_consulting",
    L("Consulting Decision", "決策備忘錄"),
    L("Evidence-led decision memo.", "證據導向決策備忘。"),
    ["business"],
  ),
  pmStyle(
    "pm_investor",
    L("Investor Pitch", "融資 Pitch"),
    L("Why-now fundraising narrative.", "Why now 融資敘事。"),
    ["business"],
  ),
  pmStyle(
    "pm_ops",
    L("Operating Review", "經營檢討"),
    L("Variance, cause, owned actions.", "差異／原因／行動歸屬。"),
    ["business", "data"],
  ),
  pmStyle(
    "pm_postmortem",
    L("Incident Postmortem", "事故複盤"),
    L("Blameless timeline review.", "無責時間線複盤。"),
    ["technology", "business"],
  ),
  pmStyle(
    "pm_solution",
    L("Solution Proposal", "方案提案"),
    L("Client proposal, costed plan.", "客戶提案與落地計畫。"),
    ["business"],
  ),
  pmStyle(
    "pm_creative",
    L("Creative Pitch", "創意提案"),
    L("Campaign concept on dark field.", "深色場上的創意概念。"),
    ["design", "culture"],
  ),
  pmStyle(
    "pm_product",
    L("Product Launch", "產品發表"),
    L("Dark-tech capability demo.", "深色科技產品發布。"),
    ["technology", "business"],
  ),
  pmStyle(
    "pm_technical",
    L("Technical Deep Dive", "技術深潛"),
    L("Mechanism-first architecture.", "機制優先的架構說明。"),
    ["technology"],
  ),
  pmStyle(
    "pm_duty",
    L("Duty Manual", "勤務手冊"),
    L("Dark grid, rules from mechanisms.", "深底網格，機制→規則。"),
    ["technology"],
  ),
  pmStyle(
    "pm_academic",
    L("Academic Research", "學術研究"),
    L("Question → method → result.", "問題→方法→結果。"),
    ["education", "technology"],
  ),
  pmStyle(
    "pm_science",
    L("Science Explainer", "科普說明"),
    L("Analogy-first public science.", "類比優先的科普。"),
    ["education"],
  ),
  pmStyle(
    "pm_workshop",
    L("Workshop Teaching", "工作坊教學"),
    L("Warm paper learn-by-doing.", "暖紙實作教學。"),
    ["education"],
  ),
  pmStyle(
    "pm_narrative",
    L("Narrative Keynote", "敘事 Keynote"),
    L("Tension, turn, human detail.", "張力、轉折與細節。"),
    ["culture", "design"],
  ),

  // ppt-master visual looks (gallery exemplars)
  pmLook(
    "pm_swiss",
    L("Swiss Minimal", "瑞士極簡"),
    L("Grid, red accent, vast whitespace.", "網格＋紅強調＋大留白。"),
    ["design", "data"],
  ),
  pmLook(
    "pm_soft",
    L("Soft Rounded", "柔角卡片"),
    L("Approachable rounded cards.", "親和圓角卡片。"),
    ["culture", "design"],
  ),
  pmLook(
    "pm_glass",
    L("Glassmorphism", "玻璃擬態"),
    L("Translucent panels on dark UI.", "深色場上的玻璃面板。"),
    ["technology", "business"],
  ),
  pmLook(
    "pm_darktech",
    L("Dark Tech", "深色科技"),
    L("Glow accents, geometric precision.", "發光強調與幾何精度。"),
    ["technology"],
  ),
  pmLook(
    "pm_blueprint",
    L("Blueprint", "工程藍圖"),
    L("Schematic line work on dark paper.", "深色底上的示意線稿。"),
    ["technology", "education"],
  ),
  pmLook(
    "pm_editorial",
    L("Editorial", "編輯排版"),
    L("Magazine hierarchy, warm paper.", "雜誌層次＋暖紙。"),
    ["design", "culture"],
  ),
  pmLook(
    "pm_photo",
    L("Photo Editorial", "攝影編輯"),
    L("Full-bleed photo-led pages.", "滿版攝影主導。"),
    ["design", "culture"],
  ),
  pmLook(
    "pm_dataj",
    L("Data Journalism", "數據新聞"),
    L("Dense charts, source lines.", "密集圖表與出處行。"),
    ["data", "business"],
  ),
  pmLook(
    "pm_brutalist",
    L("Brutalist", "粗野主義"),
    L("Newsprint density, raw rules.", "報紙密度與硬線框。"),
    ["design"],
  ),
  pmLook(
    "pm_memphis",
    L("Memphis Pop", "孟菲斯波普"),
    L("Clashing blocks, bold outlines.", "撞色色塊與粗外框。"),
    ["design", "culture"],
  ),
  pmLook(
    "pm_zine",
    L("Risograph Zine", "孔版 Zine"),
    L("Riso grit, limited palette.", "孔版質感與限色。"),
    ["design", "culture"],
  ),
  pmLook(
    "pm_vintage",
    L("Vintage Poster", "復古海報"),
    L("Mid-century flat poster blocks.", "中世紀平面海報塊面。"),
    ["culture", "design"],
  ),
  pmLook(
    "pm_papercut",
    L("Paper Cut", "剪紙夜色"),
    L("Layered cut-paper on night field.", "夜色場上的層疊剪紙。"),
    ["culture"],
  ),
  pmLook(
    "pm_sketch",
    L("Sketch Notes", "手繪筆記"),
    L("Warm paper doodle energy.", "暖紙手繪節奏。"),
    ["education", "culture"],
  ),
  pmLook(
    "pm_inknotes",
    L("Ink Notes", "墨線筆記"),
    L("Pale field, black ink accents.", "淺底黑墨強調。"),
    ["culture", "education"],
  ),
  pmLook(
    "pm_chalk",
    L("Chalkboard", "黑板教學"),
    L("Dark slate + chalk pastels.", "深黑板＋粉筆色。"),
    ["education"],
  ),
  pmLook(
    "pm_inkwash",
    L("Ink Wash", "水墨"),
    L("Rice-paper quiet, seal accent.", "宣紙留白與印泥點綴。"),
    ["culture"],
  ),
  pmLook(
    "pm_pixel",
    L("Pixel Art", "像素風"),
    L("Strict pixel grid, limited palette.", "像素網格與限色。"),
    ["design", "culture"],
  ),
  pmLook(
    "pm_bronze",
    L("Bronze Kiosk", "青銅金線"),
    L("Dark museum field, gold + verdigris.", "展廳暗場＋金線青銅。"),
    ["culture", "design"],
  ),
  pmLook(
    "pm_majlis",
    L("Majlis Editorial", "Majlis 編輯"),
    L("Warm sand paper, copper rules.", "暖沙紙面＋銅尺線。"),
    ["culture"],
  ),
  pmLook(
    "pm_depth",
    L("Depth Record", "水深紀錄"),
    L("Salt-paper editorial, sea horizon.", "鹽紙編輯＋海平面。"),
    ["culture", "data"],
  ),
  pmLook(
    "pm_deepspace",
    L("Deep Space", "深空儀表"),
    L("Near-black sky, signal-blue orbits.", "近黑天場＋信號藍軌道。"),
    ["technology", "education"],
  ),
  pmLook(
    "pm_bloomberg",
    L("Bloomberg Editorial", "Bloomberg 編輯"),
    L("Dark graphite finance briefing.", "深石墨財經簡報。"),
    ["data", "business"],
  ),
  pmLook(
    "pm_scale",
    L("Scale & Evidence", "刻度與證據"),
    L("Warm paper data journalism.", "暖紙數據新聞。"),
    ["data", "education"],
  ),
  pmLook(
    "pm_architecture",
    L("Architecture Editorial", "建築編輯"),
    L("Rice-paper field, brass accents.", "宣紙場＋銅金強調。"),
    ["design", "culture"],
  ),
  pmLook(
    "pm_bleed",
    L("Editorial Bleed", "出血大圖"),
    L("Full-bleed photo, container orange.", "滿版攝影＋貨櫃橙。"),
    ["design", "business"],
  ),
  pmLook(
    "pm_sports",
    L("Sports Data Dark", "運動數據暗場"),
    L("Neon metrics on night pitch.", "夜場螢光數據。"),
    ["data", "design"],
  ),
  pmLook(
    "pm_municipal",
    L("Municipal Info", "市政資訊"),
    L("Clear civic teal + status accents.", "市政青綠＋狀態色。"),
    ["education", "business"],
  ),
  pmLook(
    "pm_desert",
    L("Desert Archive", "沙漠檔案"),
    L("Parchment archive, bronze seals.", "羊皮紙檔案＋銅印。"),
    ["culture", "education"],
  ),
  pmLook(
    "pm_copperplate",
    L("Copperplate", "銅版雕刻"),
    L("Engraved red ink on cream stock.", "奶油紙上的銅版紅墨。"),
    ["culture", "education"],
  ),
];

export const TEMPLATE_CATEGORIES: Array<{
  id: TemplateCategory;
  label: Record<Locale, string>;
}> = [
  { id: "all", label: L("All", "全部") },
  { id: "presenton", label: L("Presenton", "Presenton") },
  { id: "ppt-master-style", label: L("ppt-master Styles", "ppt-master 方法") },
  { id: "ppt-master-look", label: L("ppt-master Looks", "ppt-master 視覺") },
  { id: "business", label: L("Business", "商務") },
  { id: "technology", label: L("Technology", "技術") },
  { id: "education", label: L("Education", "教育") },
  { id: "culture", label: L("Culture", "文化") },
  { id: "design", label: L("Design", "設計") },
  { id: "data", label: L("Data", "數據") },
];

export function filterDeckTemplates(
  category: TemplateCategory,
): DeckTemplatePreset[] {
  if (category === "all") return DECK_TEMPLATES;
  return DECK_TEMPLATES.filter(
    (item) => item.auto || item.categories.includes(category),
  );
}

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

export function pptMasterExampleCount(): number {
  return PPT_MASTER_EXAMPLES.length;
}

export function pptMasterGalleryUrl(): string {
  return PPT_MASTER_GALLERY_URL;
}
