import type { SlideSpec } from "@apeoffice/shared";
import { auditSlides } from "./audit.js";

const MAX_BULLETS = 6;
const MAX_BULLET_CHARS = 120;

function trimBullet(text: string): string {
  const trimmed = text.trim();
  if (trimmed.length <= MAX_BULLET_CHARS) return trimmed;
  return `${trimmed.slice(0, MAX_BULLET_CHARS - 1).trimEnd()}…`;
}

/** Deterministic fixes for common audit findings before writing .pptx. */
export function fixSlides(pages: SlideSpec[]): {
  pages: SlideSpec[];
  applied: string[];
} {
  const applied: string[] = [];
  const next = pages.map((page, index) => {
    let title = page.title.trim();
    let bullets = [...(page.bullets ?? [])].map(trimBullet).filter(Boolean);

    if (!title) {
      title = `Slide ${index + 1}`;
      applied.push(`Filled empty title on ${page.id}`);
    }

    if (bullets.length === 0) {
      bullets = ["Add supporting detail"];
      applied.push(`Added placeholder bullet on ${page.id}`);
    }

    if (bullets.length > MAX_BULLETS) {
      bullets = bullets.slice(0, MAX_BULLETS);
      applied.push(`Trimmed bullets to ${MAX_BULLETS} on ${page.id}`);
    }

    for (let i = 0; i < bullets.length; i++) {
      const before = page.bullets?.[i] ?? "";
      if (before.trim().length > MAX_BULLET_CHARS) {
        applied.push(`Shortened long bullet on ${page.id}`);
        break;
      }
    }

    return { ...page, title, bullets };
  });

  // Re-audit to confirm structural issues are cleared where possible.
  const remaining = auditSlides(next).filter((f) => f.severity === "error");
  if (remaining.length === 0 && applied.length > 0) {
    applied.push("Structural errors cleared");
  }

  return { pages: next, applied };
}
