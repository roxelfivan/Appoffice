/**
 * Global slide roster across all ppt_template gallery decks.
 * Layout picking is local (zero LLM tokens) — never serialize this into prompts.
 */
import {
  classifyContentShape,
  contentShapeFromRole,
  shapeDistance,
  type ContentShape,
  type ShapeSlide,
} from "./content-shape.js";
import { PPT_MASTER_EXAMPLE_SLIDES } from "./ppt-master-example-slides.js";

export type GlobalSlideCandidate = {
  templateId: string;
  slideIndex: number;
  role: string;
  title: string;
  contentShape: ContentShape;
  fileName: string;
};

export type GalleryPrototypePick = {
  templateId: string;
  slideIndex: number;
  role: string;
  contentShape: ContentShape;
};

function candidateKey(c: Pick<GlobalSlideCandidate, "templateId" | "slideIndex">): string {
  return `${c.templateId}#${c.slideIndex}`;
}

/**
 * Flatten examples-slides index into candidates.
 * Pass `availableTemplateIds` (from manifest / disk) to skip missing PPTX.
 */
export function buildGlobalSlideRoster(
  availableTemplateIds?: Iterable<string>,
  options?: { only169?: boolean },
): GlobalSlideCandidate[] {
  const only169 = options?.only169 ?? true;
  const allow =
    availableTemplateIds == null
      ? null
      : new Set(
          [...availableTemplateIds].map((id) => id.replace(/\.pptx$/i, "")),
        );

  const out: GlobalSlideCandidate[] = [];
  for (const [templateId, slides] of Object.entries(PPT_MASTER_EXAMPLE_SLIDES)) {
    if (only169 && !templateId.startsWith("ppt169_")) continue;
    if (allow && !allow.has(templateId)) continue;
    const total = slides.length;
    for (let slideIndex = 0; slideIndex < slides.length; slideIndex++) {
      const slide = slides[slideIndex]!;
      const role = slide.role || `page-${slideIndex + 1}`;
      const fromRole = contentShapeFromRole(role);
      const contentShape =
        fromRole ??
        classifyContentShape(
          { title: slide.title, role, bullets: [] },
          slideIndex,
          total,
        );
      out.push({
        templateId,
        slideIndex,
        role,
        title: slide.title,
        contentShape,
        fileName: `${templateId}.pptx`,
      });
    }
  }
  return out;
}

function scoreCandidate(
  need: ContentShape,
  candidate: GlobalSlideCandidate,
  used: Set<string>,
  usedTemplates: Set<string>,
  pageIndex: number,
  pageCount: number,
): number {
  let score = shapeDistance(need, candidate.contentShape);
  if (need === candidate.contentShape) score -= 0.5;
  // Prefer exact role family already encoded in contentShapeFromRole.
  if (used.has(candidateKey(candidate))) score += 4;
  // Prefer staying in already-used templates for Brand/color cohesion.
  if (usedTemplates.size > 0 && !usedTemplates.has(candidate.templateId)) {
    score += 1.4;
  }
  // Prefer cover shells early / closing late within their template.
  if (need === "cover") {
    score += candidate.slideIndex * 0.05;
  } else if (need === "closing") {
    score += Math.max(0, 8 - candidate.slideIndex) * 0.05;
  } else {
    const pageFrac = pageCount <= 1 ? 0.5 : pageIndex / (pageCount - 1);
    // Prefer mid-deck shells for mid pages (heuristic).
    score += Math.abs(candidate.slideIndex / 10 - pageFrac) * 0.15;
  }
  return score;
}

/**
 * Pick best gallery shell per planned page (local Executor — no tokens).
 */
export function pickGlobalPrototypes(
  pages: ShapeSlide[],
  roster: GlobalSlideCandidate[],
): GalleryPrototypePick[] {
  if (pages.length === 0) return [];
  if (roster.length === 0) {
    return pages.map(() => ({
      templateId: "",
      slideIndex: 0,
      role: "body",
      contentShape: "body" as ContentShape,
    }));
  }

  const byShape = new Map<ContentShape, GlobalSlideCandidate[]>();
  for (const c of roster) {
    const list = byShape.get(c.contentShape) ?? [];
    list.push(c);
    byShape.set(c.contentShape, list);
  }

  const used = new Set<string>();
  const usedTemplates = new Set<string>();
  const picks: GalleryPrototypePick[] = [];

  for (let index = 0; index < pages.length; index++) {
    const need = classifyContentShape(pages[index]!, index, pages.length);
    let best: GlobalSlideCandidate | null = null;
    let bestScore = Number.POSITIVE_INFINITY;

    // Prefer same-shape pool first, then full roster.
    const pools = [byShape.get(need) ?? [], roster];
    for (const pool of pools) {
      for (const candidate of pool) {
        const total = scoreCandidate(
          need,
          candidate,
          used,
          usedTemplates,
          index,
          pages.length,
        );
        if (total < bestScore) {
          bestScore = total;
          best = candidate;
        }
      }
      if (best && shapeDistance(need, best.contentShape) === 0) break;
    }

    const chosen = best ?? roster[0]!;
    used.add(candidateKey(chosen));
    usedTemplates.add(chosen.templateId);
    picks.push({
      templateId: chosen.templateId,
      slideIndex: chosen.slideIndex,
      role: chosen.role,
      contentShape: chosen.contentShape,
    });
  }

  return picks;
}

/** Distinct template ids required for a set of picks (lazy load list). */
export function uniqueTemplateIdsForPicks(
  picks: GalleryPrototypePick[],
): string[] {
  return [...new Set(picks.map((p) => p.templateId).filter(Boolean))];
}
