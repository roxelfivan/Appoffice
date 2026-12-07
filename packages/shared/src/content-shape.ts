/**
 * ppt-master–style content-shape vocabulary.
 * Strategist maps each planned page to a shape, then Executor binds a
 * roster prototype whose geometry supports that shape (not index-only).
 */

export type ContentShape =
  | "cover"
  | "closing"
  | "hero"
  | "statement"
  | "sparse"
  | "body"
  | "dense"
  | "kpi"
  | "comparison"
  | "agenda";

export type ShapeSlide = {
  title: string;
  bullets?: string[];
  role?: string;
};

const SHAPE_ORDER: ContentShape[] = [
  "cover",
  "closing",
  "hero",
  "statement",
  "sparse",
  "body",
  "dense",
  "kpi",
  "comparison",
  "agenda",
];

/** Map gallery role slugs → content shapes (examples.json titles). */
export function contentShapeFromRole(role: string | undefined): ContentShape | null {
  const r = (role ?? "").trim().toLowerCase();
  if (!r) return null;
  if (/^(cover|封面|title|opening)$/.test(r)) return "cover";
  if (
    /^(closing|ending|conclusion|结语|結尾|结尾|epilogue|sources|appendix|致谢)$/.test(
      r,
    )
  ) {
    return "closing";
  }
  if (/(agenda|toc|contents|overview|导览|導覽|目录|目錄|roadmap)/.test(r)) {
    return "agenda";
  }
  if (/(kpi|metric|scorecard|数字|數字|数据|數據|chart|table)/.test(r)) {
    return "kpi";
  }
  if (/(comparison|versus|\bvs\b|对比|對比|比较|比較)/.test(r)) {
    return "comparison";
  }
  if (/(quote|citation|引文|金句|takeaway|summary|checklist)/.test(r)) {
    return "statement";
  }
  if (/(architecture|stack|diagram|layer|topology|blueprint|dense)/.test(r)) {
    return "dense";
  }
  if (/(hero|claim|hook)/.test(r)) return "hero";
  return null;
}

/** Classify a slide from role + title/bullets (content-driven). */
export function classifyContentShape(
  slide: ShapeSlide,
  index: number,
  total: number,
): ContentShape {
  if (index === 0) return "cover";
  if (index === total - 1 && total > 1) return "closing";

  const fromRole = contentShapeFromRole(slide.role);
  if (fromRole && fromRole !== "cover" && fromRole !== "closing") {
    return fromRole;
  }

  const bullets = (slide.bullets ?? []).map((b) => b.trim()).filter(Boolean);
  const n = bullets.length;
  const first = bullets[0] ?? "";
  const title = slide.title.toLowerCase();

  if (/(agenda|目录|目錄|contents|toc|roadmap)/i.test(title)) return "agenda";
  if (n === 2 || /(vs|versus|对比|對比)/i.test(title)) return "comparison";
  if (n >= 1 && /^[\d$€£¥%+\-.]/.test(first)) return "kpi";
  if (n <= 1 && first.length > 48) return "statement";
  if (n <= 1) return "hero";
  if (n === 2) return "sparse";
  if (n >= 5) return "dense";
  if (n === 4) return "body";
  return "body";
}

export function shapeDistance(a: ContentShape, b: ContentShape): number {
  if (a === b) return 0;
  const family: Record<ContentShape, ContentShape[]> = {
    cover: ["cover", "hero"],
    closing: ["closing", "statement"],
    hero: ["hero", "statement", "sparse"],
    statement: ["statement", "hero", "sparse"],
    sparse: ["sparse", "body", "hero"],
    body: ["body", "sparse", "dense"],
    dense: ["dense", "body"],
    kpi: ["kpi", "sparse", "body"],
    comparison: ["comparison", "sparse", "body"],
    agenda: ["agenda", "body", "sparse"],
  };
  if (family[a]?.includes(b)) return 1;
  return 2 + Math.abs(SHAPE_ORDER.indexOf(a) - SHAPE_ORDER.indexOf(b)) * 0.1;
}

/**
 * Bind each planned page to a roster prototype index (ppt-master page_layouts).
 * Prefers unused prototypes with matching content shape; cover/closing pinned.
 */
export function pickPrototypeIndices(
  pages: ShapeSlide[],
  reference: ShapeSlide[],
): number[] {
  const refCount = reference.length;
  if (refCount === 0) return pages.map((_, i) => i);
  if (refCount === 1) return pages.map(() => 0);

  const refShapes = reference.map((slide, index) =>
    classifyContentShape(slide, index, refCount),
  );
  const used = new Set<number>();
  const picks: number[] = [];

  for (let index = 0; index < pages.length; index++) {
    const need = classifyContentShape(pages[index]!, index, pages.length);
    if (index === 0) {
      picks.push(0);
      used.add(0);
      continue;
    }
    if (index === pages.length - 1 && pages.length > 1) {
      picks.push(refCount - 1);
      used.add(refCount - 1);
      continue;
    }

    let best = -1;
    let bestScore = Number.POSITIVE_INFINITY;
    for (let r = 0; r < refCount; r++) {
      // Soft-prefer unused shells (mirror: one prototype per page when possible).
      const reusePenalty = used.has(r) ? 3 : 0;
      const score = shapeDistance(need, refShapes[r]!) + reusePenalty;
      // Slight preference for mid-deck prototypes for body pages.
      const positionBias = Math.abs(r / (refCount - 1) - index / (pages.length - 1)) * 0.2;
      const total = score + positionBias;
      if (total < bestScore) {
        bestScore = total;
        best = r;
      }
    }
    picks.push(best < 0 ? Math.min(index, refCount - 1) : best);
    used.add(picks[picks.length - 1]!);
  }

  return picks;
}

const BULLET_BUDGET: Record<ContentShape, number> = {
  cover: 1,
  closing: 2,
  hero: 1,
  statement: 1,
  sparse: 2,
  body: 4,
  dense: 5,
  kpi: 3,
  comparison: 2,
  agenda: 5,
};

/** Clip planned copy to the shape budget before filling a prototype shell. */
export function trimSlideToContentShape(
  slide: ShapeSlide,
  index: number,
  total: number,
): ShapeSlide {
  const shape = classifyContentShape(slide, index, total);
  const max = BULLET_BUDGET[shape];
  const bullets = (slide.bullets ?? [])
    .map((text) => text.trim())
    .filter(Boolean)
    .slice(0, max)
    .map((text) => {
      // Soft length gate — prefer full phrases; hard clip only at very long lines.
      if (text.length > 160) return `${text.slice(0, 157)}…`;
      return text;
    });
  const title =
    slide.title.length > 96 ? `${slide.title.slice(0, 93)}…` : slide.title;
  return { ...slide, title, bullets };
}

/**
 * Compact shape-budget prompt (no gallery catalog — token-safe).
 * Layout shells are chosen locally after planning.
 */
export function compactShapeBudgetGuide(): string {
  return [
    "Vary page density: cover/hero/statement = 1 short line; sparse = 2 short bullets; body = 3–4; dense = 5 short; kpi = 3 metric-like; comparison = exactly 2; agenda = 3–5; closing = 1–2.",
    "Prefer short titles (≤8 words). Do not make every page a dense body slide.",
  ].join(" ");
}

/** @deprecated Prefer compactShapeBudgetGuide — avoids dumping roster into the prompt. */
export function contentShapePlanningGuide(
  _reference?: Array<{ title: string; bullets?: string[]; role?: string }>,
): string {
  return compactShapeBudgetGuide();
}
