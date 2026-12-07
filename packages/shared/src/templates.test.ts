import assert from "node:assert/strict";
import { test } from "node:test";
import { DECK_THEMES } from "./deck.js";
import { PPT_MASTER_EXAMPLES } from "./ppt-master-examples.js";
import { PPT_MASTER_THEMES } from "./ppt-master-themes.js";
import {
  DECK_TEMPLATES,
  filterDeckTemplates,
  pptMasterExampleCount,
  resolveTemplateThemeId,
} from "./templates.js";

test("template bank includes Presenton free + ppt-master styles/looks", () => {
  assert.equal(DECK_TEMPLATES[0]?.id, "auto");
  const presenton = DECK_TEMPLATES.filter((item) => item.source === "presenton");
  const master = DECK_TEMPLATES.filter((item) => item.source === "ppt-master");
  assert.equal(presenton.length, 7);
  assert.ok(master.length >= 40, `expected ≥40 ppt-master presets, got ${master.length}`);
  for (const item of DECK_TEMPLATES) {
    if (item.auto) continue;
    assert.ok(item.themeId in DECK_THEMES, item.themeId);
  }
});

test("ppt-master example bank indexes the public gallery", () => {
  assert.equal(pptMasterExampleCount(), 72);
  assert.equal(PPT_MASTER_EXAMPLES.length, 72);
  assert.ok(Object.keys(PPT_MASTER_THEMES).length >= 40);
});

test("category filters keep Auto and matching sources", () => {
  const presenton = filterDeckTemplates("presenton");
  assert.ok(presenton.some((item) => item.auto));
  assert.ok(presenton.every((item) => item.auto || item.source === "presenton"));
  const looks = filterDeckTemplates("ppt-master-look");
  assert.ok(looks.some((item) => item.id === "pm_swiss"));
});

test("resolveTemplateThemeId uses fixed ppt-master themes", () => {
  assert.equal(
    resolveTemplateThemeId("pm_memphis", "ignored", () => "general"),
    "pm_memphis",
  );
  assert.equal(
    resolveTemplateThemeId("auto", "swiss minimal grid", (prompt) =>
      prompt.includes("swiss") ? "pm_swiss" : "general",
    ),
    "pm_swiss",
  );
});
