/** Shared generation contracts for the local PPT pipeline. */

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
  "fact",
  "big_number",
  "quote",
  "two_column",
  "comparison",
  "timeline",
  "process",
  "cards",
  "mosaic",
  "agenda",
  "checklist",
  "banner",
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

  // Keep mid-deck pages on layouts the preview can render without stacked
  // panes (no mosaic / split_media / timeline / process / comparison).
  if (looksNumeric && n <= 3) return ["fact", "content"];
  if (n <= 1) return ["statement", "content", "section"];
  if (n === 2) return ["two_column", "content"];
  if (n <= 4) return ["content", "cards", "checklist"];
  return ["agenda", "content", "checklist"];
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
 * Assign varied layouts (Hermes rule: content pages must not all look the same).
 * Prefers unused layouts from density-matched pools so mid-deck pages diverge.
 */
export function assignSlideLayouts(
  slides: Array<{ title: string; bullets?: string[] }>,
): SlideLayoutId[] {
  const total = slides.length;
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
  "closing",
  "content",
  "checklist",
  "agenda",
  "two_column",
  "statement",
  "fact",
  "quote",
  "section",
  "title",
  "cards",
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
