import type { SlideSpec } from "@apeoffice/shared";

export type AuditFinding = {
  slideId: string;
  severity: "warn" | "error";
  code:
    | "empty_title"
    | "too_many_bullets"
    | "long_bullet"
    | "empty_bullets"
    | "chart_series_mismatch"
    | "table_shape_mismatch"
    | "matrix_incomplete"
    | "cjk_title_overflow";
  message: string;
};

function displayUnits(text: string): number {
  let u = 0;
  for (const ch of text) {
    u += /[\u2E80-\u9FFF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF]/.test(ch)
      ? 1
      : 0.56;
  }
  return u;
}

/** Component-aware structural & spatial slide audits before export. */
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
    } else if (displayUnits(page.title.trim()) > 44) {
      findings.push({
        slideId: page.id,
        severity: "warn",
        code: "cjk_title_overflow",
        message: "Slide title may wrap past 2 lines",
      });
    }

    const bullets = page.bullets ?? [];
    if (bullets.length === 0 && !page.component) {
      findings.push({
        slideId: page.id,
        severity: "warn",
        code: "empty_bullets",
        message: "Slide has no bullets",
      });
    }
    if (bullets.length > 6 && page.component?.type !== "chart") {
      findings.push({
        slideId: page.id,
        severity: "warn",
        code: "too_many_bullets",
        message: `Slide has ${bullets.length} bullets (prefer <=6)`,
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

    const comp = page.component;
    if (comp?.type === "chart") {
      const catLen = comp.categories.length;
      if (
        catLen < 2 ||
        comp.series.length === 0 ||
        comp.series.some((s) => s.values.length !== catLen)
      ) {
        findings.push({
          slideId: page.id,
          severity: "error",
          code: "chart_series_mismatch",
          message: "Chart series lengths do not match categories",
        });
      }
    } else if (comp?.type === "table") {
      const colCount = comp.headers.length;
      if (colCount === 0 || comp.rows.some((r) => r.length !== colCount)) {
        findings.push({
          slideId: page.id,
          severity: "warn",
          code: "table_shape_mismatch",
          message: "Table row width does not match headers",
        });
      }
    } else if (comp?.type === "matrix_2x2") {
      if (comp.quadrants.length !== 4) {
        findings.push({
          slideId: page.id,
          severity: "warn",
          code: "matrix_incomplete",
          message: `2x2 matrix has ${comp.quadrants.length} quadrants (expected 4)`,
        });
      }
    }
  }
  return findings;
}
