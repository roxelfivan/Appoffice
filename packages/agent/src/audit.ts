import type { SlideSpec } from "@apeoffice/shared";

export type AuditFinding = {
  slideId: string;
  severity: "warn" | "error";
  code: "empty_title" | "too_many_bullets" | "long_bullet" | "empty_bullets";
  message: string;
};

/** Phase 5 starter: structural slide audits before/after generation. */
export function auditSlides(pages: SlideSpec[]): AuditFinding[] {
  const findings: AuditFinding[] = [];
  for (const page of pages) {
    if (!page.title.trim()) {
      findings.push({
        slideId: page.id,
        severity: "error",
        code: "empty_title",
        message: "Slide title is empty",
      });
    }
    const bullets = page.bullets ?? [];
    if (bullets.length === 0) {
      findings.push({
        slideId: page.id,
        severity: "warn",
        code: "empty_bullets",
        message: "Slide has no bullets",
      });
    }
    if (bullets.length > 6) {
      findings.push({
        slideId: page.id,
        severity: "warn",
        code: "too_many_bullets",
        message: `Slide has ${bullets.length} bullets (prefer ≤6)`,
      });
    }
    for (const bullet of bullets) {
      if (bullet.length > 120) {
        findings.push({
          slideId: page.id,
          severity: "warn",
          code: "long_bullet",
          message: `Bullet is long (${bullet.length} chars)`,
        });
      }
    }
  }
  return findings;
}
