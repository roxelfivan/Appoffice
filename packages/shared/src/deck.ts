/** Shared generation contracts for the local PPT pipeline. */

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

const TITLE_POOL: SlideLayoutId[] = ["cover", "intro", "title", "title_split"];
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
  const titleLen = slide.title.trim().length;
  const looksNumeric = n >= 1 && /^[\d$€£¥%+\-.]/.test(bullets[0]!.trim());

  if (looksNumeric && n <= 3) {
    return ["fact", "big_number", "banner", "statement"];
  }
  if (n <= 1 && titleLen <= 56) {
    return ["statement", "section", "quote", "fact", "banner"];
  }
  if (n === 2) {
    return ["comparison", "two_column", "split_media", "banner", "quote"];
  }
  if (n === 3) {
    return ["timeline", "process", "cards", "two_column", "checklist"];
  }
  if (n === 4) {
    return ["cards", "mosaic", "checklist", "timeline", "agenda"];
  }
  return ["agenda", "content", "checklist", "process", "split_media"];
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

export type DeckStyleTokens = {
  name: string;
  primary: string;
  secondary: string;
  accent: string;
  background: string;
  surface: string;
  text: string;
  textOnAccent: string;
  muted: string;
  /** Presenton-style structural stroke / hairline. */
  stroke: string;
  accents: string[];
  fontFamily: string;
  tone: "light" | "dark";
};

/**
 * Free theme palettes adapted from OSS defaults (no trademarked brand kits):
 * - Presenton Apache-2.0 DEFAULT_TEMPLATE_THEME / graph ramps
 * - Slidev MIT theme primaries (default cyan, seriph slate)
 * - ppt-master MIT style fallback schemes (consulting / technical / duty)
 */
export const DECK_THEMES = {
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
  /** Presenton default professional blue + graph ramp. */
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
  /** Presenton-like mint / rose / edge tones (generic free palettes). */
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

/** Pick a theme from prompt keywords; default warm (Apehealth-aligned). */
export function pickDeckTheme(prompt: string): DeckThemeId {
  const lower = prompt.toLowerCase();
  if (/(consult|strategy|board|mbb|exec(utive)?|report)/.test(lower)) {
    return "consulting";
  }
  if (/(technical|architect|infra|schema|deep.?dive|api\b)/.test(lower)) {
    return "technical";
  }
  if (/(signal|ops|manual|safety|incident|dark.?mode)/.test(lower)) {
    return "signal";
  }
  if (/(seriph|editorial|keynote|story|narrative)/.test(lower)) return "seriph";
  if (/(cyan|developer|dev.?talk|slidev)/.test(lower)) return "cyan";
  if (/(mint|teal|calm|wellness)/.test(lower)) return "mint";
  if (/(rose|pink|creative|campaign)/.test(lower)) return "rose";
  if (/(edge|yellow|bright|attention)/.test(lower)) return "edge";
  if (/(presenton|professional.?blue|corporate)/.test(lower)) {
    return "presenton";
  }
  if (/(ocean|saas|cloud|ai\b|data)/.test(lower)) return "presenton";
  if (/(forest|green|sustain|eco|health|nature)/.test(lower)) return "forest";
  if (/(sunset|warm|orange|startup|pitch|energy|bold)/.test(lower)) {
    return "sunset";
  }
  return "warm";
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

export type SlideSpec = {
  id: string;
  layoutId?: SlideLayoutId;
  title: string;
  bullets?: string[];
  notes?: string;
  shapes?: SlideShapeSpec[];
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
