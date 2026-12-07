/** Shared generation contracts for the local PPT pipeline. */

import type { SlideComponent } from "./components.js";
import type { DeckStyleTokens } from "./deck-tokens.js";
import { PPT_MASTER_EXAMPLES, PPT_MASTER_STYLE_MAP } from "./ppt-master-examples.js";
import { PPT_MASTER_THEMES } from "./ppt-master-themes.js";

export type { DeckStyleTokens } from "./deck-tokens.js";

/**
 * Layout intents inspired by free OSS slide systems:
 * - Slidev: cover / intro / section / fact / statement / quote
 * - ppt-master: brand-neutral page roles + sparse keynote vs dense report
 * - Presenton / GenOffice / Hermes: cards, timeline, comparison, split media
 */
export const SLIDE_LAYOUTS = [
  "cover",
  "title",
  "title_split",
  "intro",
  "section",
  "statement",
  "hero_statement",
  "fact",
  "big_number",
  "kpi_row",
  "quote",
  "two_column",
  "comparison",
  "three_block",
  "matrix",
  "timeline",
  "process",
  "cards",
  "triptych",
  "mosaic",
  "agenda",
  "checklist",
  "data_story",
  "banner",
  "picture_caption",
  "split_media",
  "content",
  "closing",
] as const;

export type SlideLayoutId = (typeof SLIDE_LAYOUTS)[number];

export function isSlideLayoutId(value: unknown): value is SlideLayoutId {
  return (
    typeof value === "string" &&
    (SLIDE_LAYOUTS as readonly string[]).includes(value)
  );
}

const TITLE_POOL: SlideLayoutId[] = ["cover", "intro", "title"];
const CLOSING_POOL: SlideLayoutId[] = ["closing"];

/** Candidate pools by bullet density — prefer unused layouts mid-deck. */
function candidatesForSlide(
  slide: { title: string; bullets?: string[] },
  index: number,
  total: number,
): SlideLayoutId[] {
  if (index === 0) return TITLE_POOL;
  if (index === total - 1 && total > 1) return CLOSING_POOL;

  const bullets = slide.bullets ?? [];
  const n = bullets.length;
  const looksNumeric = n >= 1 && /^[\d$€£¥%+\-.]/.test(bullets[0]!.trim());

  // Prefer presentation_core / report_core / editorial_bleed page roles from
  // https://hugohe3.github.io/ppt-master-examples/ while staying readable.
  if (looksNumeric && n <= 3) return ["fact", "kpi_row", "big_number", "content"];
  if (n <= 1) return ["hero_statement", "statement", "content", "section"];
  if (n === 2) return ["two_column", "comparison", "content"];
  if (n === 3) return ["three_block", "triptych", "cards", "content"];
  if (n === 4) return ["matrix", "cards", "data_story", "content"];
  if (n <= 5) return ["data_story", "checklist", "content"];
  return ["agenda", "data_story", "content", "checklist"];
}

function pickPreferringFresh(
  pool: SlideLayoutId[],
  used: Set<SlideLayoutId>,
  salt: number,
): SlideLayoutId {
  const fresh = pool.filter((id) => !used.has(id));
  const source = fresh.length > 0 ? fresh : pool;
  return source[salt % source.length]!;
}

/**
 * Free theme palettes adapted from OSS defaults (no trademarked brand kits):
 * - Presenton Apache-2.0 explore templates (https://presenton.ai/explore)
 * - Presenton DEFAULT_TEMPLATE_THEME / graph ramps
 * - Slidev MIT + ppt-master MIT style/gallery palettes
 *   https://hugohe3.github.io/ppt-master-examples/
 */
const BASE_DECK_THEMES = {
  warm: {
    name: "Warm Gold",
    primary: "D89612",
    secondary: "B14228",
    accent: "F0B429",
    background: "F4EFE4",
    surface: "FFFDF8",
    text: "1A1611",
    textOnAccent: "FFFDF8",
    muted: "564C3F",
    stroke: "D7CCBA",
    accents: ["D89612", "246338", "B14228", "F0B429", "2E75B6", "C55A11"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Presenton free explore: Dynamic — dark + warm accents. */
  dynamic: {
    name: "Dynamic",
    primary: "C24D12",
    secondary: "F4511E",
    accent: "FD7536",
    background: "171717",
    surface: "242424",
    text: "FFFFFF",
    textOnAccent: "FFFFFF",
    muted: "E6E6E6",
    stroke: "333333",
    accents: ["FF9257", "C24D12", "983608", "E26C2C", "FD7536", "F4511E"],
    fontFamily: "Calibri",
    tone: "dark",
  },
  /** Presenton free explore: Executive — violet boardroom. */
  executive: {
    name: "Executive",
    primary: "8554EB",
    secondary: "5F4F9B",
    accent: "A386EA",
    background: "F8F7FB",
    surface: "F0EEF8",
    text: "000000",
    textOnAccent: "FFFFFF",
    muted: "6354A3",
    stroke: "9081C8",
    accents: ["A386EA", "8554EB", "8958F4", "5F4F9B", "6354A3", "8F84BE"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Presenton free explore: Momentum — business blue. */
  momentum: {
    name: "Momentum",
    primary: "213EBB",
    secondary: "1A3DB3",
    accent: "4F68C4",
    background: "F6F7FC",
    surface: "FFFFFF",
    text: "000000",
    textOnAccent: "FFFFFF",
    muted: "2E3545",
    stroke: "1A3DB3",
    accents: ["4F68C4", "213EBB", "2745BF", "7D92D8", "1A3DB3", "1E43C6"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Presenton free explore: General — multipurpose purple/blue. */
  general: {
    name: "General",
    primary: "9333EA",
    secondary: "3B82F6",
    accent: "C084FC",
    background: "F8F9FA",
    surface: "FFFFFF",
    text: "111827",
    textOnAccent: "FFFFFF",
    muted: "4B5563",
    stroke: "E5E7EB",
    accents: ["EF4444", "3B82F6", "10B981", "C084FC", "A855F7", "9333EA"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Presenton free explore: Modern — blue + amber accents. */
  modern: {
    name: "Modern",
    primary: "234CD9",
    secondary: "F59E0B",
    accent: "3B82F6",
    background: "F5F8FE",
    surface: "FFFFFF",
    text: "334155",
    textOnAccent: "FFFFFF",
    muted: "6B7280",
    stroke: "E5E7EB",
    accents: ["3B82F6", "F59E0B", "234CD9", "3182BD", "E4EAF3", "CBE3CC"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Presenton free explore: Standard — green + blue graph ramp. */
  standard: {
    name: "Standard",
    primary: "1B8C2D",
    secondary: "3182BD",
    accent: "3387C5",
    background: "FFFFFF",
    surface: "F3F4F6",
    text: "111827",
    textOnAccent: "FFFFFF",
    muted: "6B7280",
    stroke: "E5E7EB",
    accents: ["1A4665", "20567D", "276695", "2D77AD", "3387C5", "4796CF"],
    fontFamily: "Georgia",
    tone: "light",
  },
  /** Presenton free explore: Swift — bright cyan energy. */
  swift: {
    name: "Swift",
    primary: "111827",
    secondary: "0EA5B7",
    accent: "9A9CF4",
    background: "BFF4FF",
    surface: "FFFFFF",
    text: "111827",
    textOnAccent: "FFFFFF",
    muted: "6B7280",
    stroke: "E5E7EB",
    accents: ["111827", "BDEFF8", "9A9CF4", "E198F4", "F49ABC", "0EA5B7"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Presenton DEFAULT_TEMPLATE_THEME professional blue (legacy). */
  presenton: {
    name: "Presenton Blue",
    primary: "4A6EBD",
    secondary: "3153A0",
    accent: "749CEF",
    background: "FFFFFF",
    surface: "E8E8E8",
    text: "060301",
    textOnAccent: "DEDEDE",
    muted: "667085",
    stroke: "D1D1D1",
    accents: [
      "09256D",
      "1C3C86",
      "3153A0",
      "476BBA",
      "5D83D4",
      "749CEF",
      "8CB6FF",
      "A5D0FF",
    ],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Slidev default theme primary. */
  cyan: {
    name: "Slidev Cyan",
    primary: "3AB9D5",
    secondary: "0E7490",
    accent: "67E8F9",
    background: "FAFBFC",
    surface: "FFFFFF",
    text: "1B1B1B",
    textOnAccent: "FFFFFF",
    muted: "67676C",
    stroke: "E5E5E5",
    accents: ["3AB9D5", "0E7490", "F59E0B", "F43F5E", "8B5CF6", "10B981"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** Slidev seriph editorial slate. */
  seriph: {
    name: "Seriph Slate",
    primary: "5D8392",
    secondary: "3E5C68",
    accent: "A8C5CE",
    background: "F7F5F0",
    surface: "FFFFFF",
    text: "2A2A2A",
    textOnAccent: "FFFFFF",
    muted: "6B7280",
    stroke: "D6D3D1",
    accents: ["5D8392", "3E5C68", "C2410C", "B45309", "0F766E", "7C3AED"],
    fontFamily: "Georgia",
    tone: "light",
  },
  /** ppt-master mbb-consulting style fallback (generic, not a firm brand). */
  consulting: {
    name: "Consulting Navy",
    primary: "051C2C",
    secondary: "2251FF",
    accent: "8FB8FF",
    background: "FFFFFF",
    surface: "F7F7F7",
    text: "333333",
    textOnAccent: "FFFFFF",
    muted: "7F7F7F",
    stroke: "B7B7B7",
    accents: ["051C2C", "2251FF", "8FB8FF", "B3261E", "333333", "7F7F7F"],
    fontFamily: "Calibri",
    tone: "light",
  },
  /** ppt-master technical-deepdive fallback. */
  technical: {
    name: "Technical Depth",
    primary: "4FC9E8",
    secondary: "4A7BA7",
    accent: "E8A54F",
    background: "0F1C2B",
    surface: "16283C",
    text: "E6EDF5",
    textOnAccent: "0F1C2B",
    muted: "8FA3BC",
    stroke: "2A3F5C",
    accents: ["4FC9E8", "4A7BA7", "E8A54F", "E6EDF5", "8FB8FF", "E85D2B"],
    fontFamily: "Calibri",
    tone: "dark",
  },
  /** ppt-master duty-manual fallback (dark + signal accents). */
  signal: {
    name: "Signal Dark",
    primary: "4A9FD8",
    secondary: "D8F04A",
    accent: "E85D2B",
    background: "0E1B2E",
    surface: "1A2C46",
    text: "DCE6F0",
    textOnAccent: "0E1B2E",
    muted: "8FA3BC",
    stroke: "2A3F5C",
    accents: ["4A9FD8", "D8F04A", "E85D2B", "DCE6F0", "8FA3BC", "2E7D5B"],
    fontFamily: "Calibri",
    tone: "dark",
  },
  mint: {
    name: "Mint Blue",
    primary: "0D9488",
    secondary: "0284C7",
    accent: "2DD4BF",
    background: "F0FDFA",
    surface: "FFFFFF",
    text: "134E4A",
    textOnAccent: "FFFFFF",
    muted: "5B7C7A",
    stroke: "CCFBF1",
    accents: ["0D9488", "0284C7", "2DD4BF", "F59E0B", "6366F1", "F43F5E"],
    fontFamily: "Calibri",
    tone: "light",
  },
  rose: {
    name: "Light Rose",
    primary: "E11D48",
    secondary: "BE123C",
    accent: "FB7185",
    background: "FFF1F2",
    surface: "FFFFFF",
    text: "4C0519",
    textOnAccent: "FFFFFF",
    muted: "9F1239",
    stroke: "FECDD3",
    accents: ["E11D48", "FB7185", "F59E0B", "8B5CF6", "0EA5E9", "10B981"],
    fontFamily: "Calibri",
    tone: "light",
  },
  edge: {
    name: "Edge Yellow",
    primary: "CA8A04",
    secondary: "A16207",
    accent: "FACC15",
    background: "FFFBEB",
    surface: "FFFFFF",
    text: "422006",
    textOnAccent: "422006",
    muted: "92400E",
    stroke: "FDE68A",
    accents: ["CA8A04", "FACC15", "2563EB", "DC2626", "059669", "7C3AED"],
    fontFamily: "Calibri",
    tone: "light",
  },
  forest: {
    name: "Forest",
    primary: "246338",
    secondary: "70AD47",
    accent: "D89612",
    background: "F3F7F1",
    surface: "FFFFFF",
    text: "14201A",
    textOnAccent: "FFFFFF",
    muted: "4A6354",
    stroke: "C5D5C8",
    accents: ["246338", "70AD47", "D89612", "2E75B6", "ED7D31", "5B9BD5"],
    fontFamily: "Calibri",
    tone: "light",
  },
  sunset: {
    name: "Sunset",
    primary: "ED7D31",
    secondary: "C55A11",
    accent: "FFC000",
    background: "FFF8F1",
    surface: "FFFFFF",
    text: "2A1810",
    textOnAccent: "FFFFFF",
    muted: "7A5340",
    stroke: "F5D0B5",
    accents: ["ED7D31", "FFC000", "E11D48", "7C3AED", "2563EB", "10B981"],
    fontFamily: "Calibri",
    tone: "light",
  },
} as const satisfies Record<string, DeckStyleTokens>;

export const DECK_THEMES = {
  ...BASE_DECK_THEMES,
  ...PPT_MASTER_THEMES,
} as const satisfies Record<string, DeckStyleTokens>;

export type DeckThemeId = keyof typeof DECK_THEMES;

export function isDeckThemeId(value: unknown): value is DeckThemeId {
  return typeof value === "string" && value in DECK_THEMES;
}

export function resolveDeckTheme(
  id?: DeckThemeId | null,
  partial?: Partial<DeckStyleTokens>,
): DeckStyleTokens {
  const base = DECK_THEMES[id ?? "warm"];
  if (!partial) {
    return { ...base, accents: [...base.accents] };
  }
  return {
    ...base,
    ...partial,
    stroke: partial.stroke ?? base.stroke,
    tone: partial.tone ?? base.tone,
    accents: partial.accents?.length ? [...partial.accents] : [...base.accents],
  };
}

/**
 * Map ppt-master gallery role slugs (examples.json `slides[].title`) to layouts.
 * Matches how viewer.html indexes pages — by role, not raw PPTX text runs.
 */
export function layoutFromGalleryRole(
  role: string | undefined,
  index: number,
  total: number,
): SlideLayoutId | null {
  const r = (role ?? "").trim().toLowerCase();
  if (!r) return null;
  if (index === 0 || /^(cover|封面|title|opening)$/i.test(r)) return "cover";
  if (
    index === total - 1 ||
    /^(closing|ending|conclusion|结语|結尾|结尾|epilogue|sources|appendix|致谢)$/i.test(
      r,
    )
  ) {
    return "closing";
  }
  if (/(agenda|toc|contents|overview|导览|導覽|目录|目錄|roadmap)/i.test(r)) {
    return "agenda";
  }
  if (/(timeline|gantt|甘特|时间线|時間線)/i.test(r)) return "timeline";
  if (/(process|steps|stages|步骤|步驟|流程)/i.test(r)) return "process";
  if (/(comparison|versus|\bvs\b|对比|對比|比较|比較)/i.test(r)) {
    return "comparison";
  }
  if (/(quote|citation|引文|金句)/i.test(r)) return "quote";
  if (/(kpi|metric|scorecard|数字|數字|数据|數據|chart|table)/i.test(r)) {
    return "kpi_row";
  }
  if (/(matrix|grid|四宫|矩阵|矩陣)/i.test(r)) return "matrix";
  if (/(architecture|stack|diagram|layer|topology|blueprint)/i.test(r)) {
    return "data_story";
  }
  if (/(takeaway|summary|recommendation|checklist|when to use)/i.test(r)) {
    return "hero_statement";
  }
  if (/(people|team|roster|索引)/i.test(r)) return "three_block";
  return null;
}

/**
 * Infer a layout role from a reference PPTX page (title + bullets), using
 * gallery rhythm cues rather than only the generated page's bullet count.
 */
export function inferLayoutFromReferenceSlide(
  slide: { title: string; bullets?: string[]; role?: string },
  index: number,
  total: number,
): SlideLayoutId {
  const fromRole = layoutFromGalleryRole(slide.role, index, total);
  if (fromRole) return fromRole;

  if (index === 0) return "cover";
  if (index === total - 1 && total > 1) return "closing";

  const title = slide.title.toLowerCase();
  const bullets = slide.bullets ?? [];
  const n = bullets.length;
  const first = bullets[0]?.trim() ?? "";
  const looksNumeric = n >= 1 && /^[\d$€£¥%+\-.]/.test(first);

  if (/(agenda|目录|目錄|contents|toc|roadmap)/i.test(title)) return "agenda";
  if (/(quote|引|“|”|「|」)/i.test(title) || (n === 1 && first.length > 40)) {
    return "quote";
  }
  if (/(vs|versus|对比|對比|比较|比較)/i.test(title) || n === 2) {
    return "comparison";
  }
  if (/(timeline|时间线|時間線|process|步骤|步驟)/i.test(title)) {
    return n >= 4 ? "timeline" : "process";
  }
  if (/(kpi|metric|scorecard|记分|記分|数据|數據|数字|數字)/i.test(title) || looksNumeric) {
    return n >= 3 ? "kpi_row" : "fact";
  }
  if (n <= 1) return "hero_statement";
  if (n === 3) return "three_block";
  if (n === 4) return "matrix";
  if (n >= 5) return "data_story";
  return "content";
}

function resampleReferenceLayouts(
  reference: Array<{ title: string; bullets?: string[]; role?: string }>,
  targetCount: number,
): SlideLayoutId[] {
  const refLayouts = reference.map((slide, index) =>
    inferLayoutFromReferenceSlide(slide, index, reference.length),
  );
  if (refLayouts.length === 0) return [];
  if (refLayouts.length === targetCount) return refLayouts;
  return Array.from({ length: targetCount }, (_, index) => {
    if (index === 0) return "cover";
    if (index === targetCount - 1 && targetCount > 1) return "closing";
    const mapped =
      reference.length <= 2
        ? 0
        : Math.round(((index + 1) / (targetCount + 1)) * (reference.length - 1));
    const clamped = Math.min(reference.length - 1, Math.max(0, mapped));
    const layout = refLayouts[clamped]!;
    if (layout === "cover" || layout === "closing") {
      return candidatesForSlide(
        reference[clamped] ?? { title: "", bullets: [] },
        Math.min(clamped, reference.length - 1),
        reference.length,
      )[0]!;
    }
    return layout;
  });
}

/**
 * Assign varied layouts (Hermes rule: content pages must not all look the same).
 * When a PPT-template reference is present, mirror that deck's page rhythm.
 */
export function assignSlideLayouts(
  slides: Array<{ title: string; bullets?: string[] }>,
  options?: {
    referenceSlides?: Array<{ title: string; bullets?: string[]; role?: string }>;
  },
): SlideLayoutId[] {
  const total = slides.length;
  const reference = options?.referenceSlides ?? [];
  if (reference.length > 0) {
    const mirrored = resampleReferenceLayouts(reference, total);
    // Blend: keep mirrored role, but if generated bullets strongly disagree,
    // prefer a density-compatible sibling from the same family.
    return slides.map((slide, index) => {
      const hinted = mirrored[index]!;
      const pool = candidatesForSlide(slide, index, total);
      if (pool.includes(hinted)) return hinted;
      if (index === 0) return "cover";
      if (index === total - 1 && total > 1) return "closing";
      // Keep the reference hint when it is a deliberate gallery role.
      if (
        [
          "hero_statement",
          "kpi_row",
          "three_block",
          "matrix",
          "data_story",
          "comparison",
          "timeline",
          "process",
          "quote",
          "fact",
          "agenda",
        ].includes(hinted)
      ) {
        return hinted;
      }
      return pool[0]!;
    });
  }

  const used = new Set<SlideLayoutId>();
  return slides.map((slide, index) => {
    const pool = candidatesForSlide(slide, index, total);
    const chosen = pickPreferringFresh(pool, used, index * 7 + (slide.bullets?.length ?? 0));
    used.add(chosen);
    return chosen;
  });
}

/** Match ppt-master gallery style names / example tags before Presenton defaults. */
function pickPptMasterTheme(prompt: string): DeckThemeId | null {
  const lower = prompt.toLowerCase();
  for (const entry of PPT_MASTER_STYLE_MAP) {
    if (entry.keys.some((key) => lower.includes(key.toLowerCase()))) {
      if (isDeckThemeId(entry.themeId)) return entry.themeId;
    }
  }
  for (const example of PPT_MASTER_EXAMPLES) {
    const hay = `${example.styleName} ${example.tags.join(" ")} ${example.title}`.toLowerCase();
    const hits = example.tags.filter((tag) => lower.includes(tag.toLowerCase()));
    if (hits.length >= 2 || (example.styleName && lower.includes(example.styleName.toLowerCase()))) {
      // map by styleName via style map again
      for (const entry of PPT_MASTER_STYLE_MAP) {
        if (entry.keys.some((key) => hay.includes(key.toLowerCase()))) {
          if (isDeckThemeId(entry.themeId)) return entry.themeId;
        }
      }
    }
  }
  return null;
}

/** Pick a free theme from prompt keywords; prefers ppt-master, then Presenton. */
export function pickDeckTheme(prompt: string): DeckThemeId {
  const fromMaster = pickPptMasterTheme(prompt);
  if (fromMaster) return fromMaster;

  const lower = prompt.toLowerCase();
  if (/(executive|board|leadership)/.test(lower)) return "executive";
  if (/(consult|strategy|mbb)/.test(lower)) return "pm_mbb";
  if (/(momentum|quarterly|performance|roadmap|sales\b)/.test(lower)) {
    return "momentum";
  }
  if (/(dynamic|cinematic|vision)/.test(lower)) return "dynamic";
  if (/(keynote|campaign|story|narrative)/.test(lower)) return "pm_narrative";
  if (/(modern|startup|agency|brand\b|saas|cloud)/.test(lower)) return "modern";
  if (/(product|launch)/.test(lower)) return "pm_product";
  if (/(swift|standup|fast|concise)/.test(lower)) return "swift";
  if (/(investor|fundraising|seed\b|pitch)/.test(lower)) return "pm_investor";
  if (/(postmortem|incident|blameless)/.test(lower)) return "pm_postmortem";
  if (/(duty|manual|safety|ops)/.test(lower)) return "pm_duty";
  if (/(technical|architect|infra|schema|deep.?dive|api\b|blueprint)/.test(lower)) {
    return "pm_technical";
  }
  if (/(swiss|minimal)/.test(lower)) return "pm_swiss";
  if (/(bloomberg|finance briefing|capital market)/.test(lower)) {
    return "pm_bloomberg";
  }
  if (/(bronze|sanxingdui|三星堆|museum kiosk)/.test(lower)) return "pm_bronze";
  if (/(deep.?space|beidou|北斗|orbit)/.test(lower)) return "pm_deepspace";
  if (/(architecture|pritzker|concrete)/.test(lower)) return "pm_architecture";
  if (/(editorial bleed|container|shipping|满幅)/.test(lower)) return "pm_bleed";
  if (/(sports|marathon|race|athlete)/.test(lower)) return "pm_sports";
  if (/(memphis|pop\b)/.test(lower)) return "pm_memphis";
  if (/(chalkboard|classroom)/.test(lower)) return "pm_chalk";
  if (/(standard|report|business|corporate|company)/.test(lower)) {
    return "standard";
  }
  if (/(general|team|simple|everyday|multipurpose)/.test(lower)) return "general";
  if (/(seriph|slidev|cyan|developer)/.test(lower)) return "seriph";
  if (/(mint|teal|calm|wellness)/.test(lower)) return "mint";
  if (/(rose|pink|creative)/.test(lower)) return "pm_creative";
  if (/(edge|yellow|bright|attention)/.test(lower)) return "edge";
  if (/(forest|green|sustain|eco|health|nature)/.test(lower)) return "forest";
  if (/(sunset|warm|orange|energy|bold)/.test(lower)) return "sunset";
  return "general";
}

export type DeckOutline = {
  title: string;
  audience?: string;
  slideCount: number;
  themeId?: DeckThemeId;
  style?: Partial<DeckStyleTokens>;
  slides: Array<{
    id: string;
    title: string;
    summary?: string;
    layoutId?: SlideLayoutId;
  }>;
};

export type SlideShapeSpec = {
  type: "title" | "body" | "shape";
  text?: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  fill?: string;
};

export type DeckAssetSource = "upload" | "web";

/** Local image used when generating a deck (bytes stay on-device). */
export type DeckAsset = {
  id: string;
  source: DeckAssetSource;
  name: string;
  mime: string;
  bytes: Uint8Array;
  width?: number;
  height?: number;
  caption?: string;
  attribution?: string;
  license?: string;
  pageUrl?: string;
};

/** Layouts that can embed a user or web photo instead of geometric art. */
export const USER_IMAGE_LAYOUTS = [
  "cover",
  "intro",
  "split_media",
  "picture_caption",
  "closing",
  "content",
  "checklist",
  "agenda",
  "two_column",
  "statement",
  "hero_statement",
  "fact",
  "kpi_row",
  "quote",
  "section",
  "title",
  "cards",
  "three_block",
  "data_story",
] as const satisfies readonly SlideLayoutId[];

export function layoutSupportsUserImage(
  layout: SlideLayoutId | undefined,
): boolean {
  return (
    layout !== undefined &&
    (USER_IMAGE_LAYOUTS as readonly SlideLayoutId[]).includes(layout)
  );
}

export function createAssetId(): string {
  return `asset_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}

function spreadOntoSlots(
  next: SlideSpec[],
  remaining: string[],
): void {
  const slots: number[] = [];
  for (let i = 0; i < next.length; i++) {
    if (next[i]!.imageAssetId) continue;
    if (!layoutSupportsUserImage(next[i]!.layoutId)) continue;
    slots.push(i);
  }
  const n = Math.min(remaining.length, slots.length);
  if (n === 0) return;
  const usedSlots = new Set<number>();
  for (let k = 0; k < n; k++) {
    const ideal =
      n === 1 ? 0 : Math.round((k * (slots.length - 1)) / (n - 1));
    let pick = -1;
    for (let d = 0; d < slots.length; d++) {
      const right = ideal + d;
      const left = ideal - d;
      if (right < slots.length && !usedSlots.has(slots[right]!)) {
        pick = slots[right]!;
        break;
      }
      if (left >= 0 && !usedSlots.has(slots[left]!)) {
        pick = slots[left]!;
        break;
      }
    }
    if (pick < 0) break;
    usedSlots.add(pick);
    next[pick] = { ...next[pick]!, imageAssetId: remaining.shift() };
  }
}

/**
 * Bind library images to slides. Planner-assigned ids win when the layout
 * can show a photo. Leftovers fill cover / intro / closing first, then
 * spread across body pages (content, checklist, …) without rewriting
 * those pages to split_media.
 */
export function assignAssetsToSlides(
  slides: SlideSpec[],
  assets: Array<Pick<DeckAsset, "id">>,
): SlideSpec[] {
  const validIds = new Set(assets.map((asset) => asset.id));
  const next: SlideSpec[] = slides.map((slide) => {
    const imageAssetId =
      slide.imageAssetId && validIds.has(slide.imageAssetId)
        ? slide.imageAssetId
        : undefined;
    if (!imageAssetId) {
      const copy = { ...slide };
      delete copy.imageAssetId;
      return copy;
    }
    if (!layoutSupportsUserImage(slide.layoutId)) {
      const copy = { ...slide };
      delete copy.imageAssetId;
      return copy;
    }
    return { ...slide, imageAssetId };
  });

  const used = new Set(
    next
      .map((slide) => slide.imageAssetId)
      .filter((id): id is string => Boolean(id)),
  );
  const remaining = assets
    .map((asset) => asset.id)
    .filter((id) => !used.has(id));

  const preferred: SlideLayoutId[] = [
    "cover",
    "intro",
    "closing",
    "split_media",
  ];
  for (const layout of preferred) {
    if (remaining.length === 0) break;
    const index = next.findIndex(
      (slide) => slide.layoutId === layout && !slide.imageAssetId,
    );
    if (index >= 0) {
      next[index] = { ...next[index]!, imageAssetId: remaining.shift() };
    }
  }

  spreadOntoSlots(next, remaining);
  return next;
}

export function imageExtensionForMime(mime: string): "png" | "jpeg" {
  const lower = mime.toLowerCase();
  if (lower.includes("jpeg") || lower.includes("jpg")) return "jpeg";
  return "png";
}

export type SlideSpec = {
  id: string;
  layoutId?: SlideLayoutId;
  title: string;
  bullets?: string[];
  notes?: string;
  shapes?: SlideShapeSpec[];
  imageAssetId?: string;
  /** Typed semantic component payload (chart, timeline, table, slotted shell, etc.). */
  component?: SlideComponent;
};

export type GenerationJobStatus =
  | "queued"
  | "planning"
  | "building"
  | "auditing"
  | "fixing"
  | "done"
  | "error";

export type GenerationJob = {
  id: string;
  prompt: string;
  createdAt: string;
  status: GenerationJobStatus;
  outline?: DeckOutline;
  pages?: SlideSpec[];
  outputPath?: string;
  error?: string;
  artifactsDir?: string;
};

export function createJobId(): string {
  return `job_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}
