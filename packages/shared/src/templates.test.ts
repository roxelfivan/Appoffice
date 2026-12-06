import assert from "node:assert/strict";
import { test } from "node:test";
import { DECK_THEMES } from "./deck.js";
import {
  DECK_TEMPLATES,
  resolveTemplateThemeId,
} from "./templates.js";

const PRESENTON_FREE = [
  "dynamic",
  "executive",
  "momentum",
  "general",
  "modern",
  "standard",
  "swift",
] as const;

test("template picker lists Auto plus Presenton free explore templates only", () => {
  assert.equal(DECK_TEMPLATES[0]?.id, "auto");
  assert.equal(DECK_TEMPLATES[0]?.auto, true);
  const choosable = DECK_TEMPLATES.filter((item) => !item.auto);
  assert.deepEqual(
    choosable.map((item) => item.id),
    [...PRESENTON_FREE],
  );
  for (const item of choosable) {
    assert.equal(item.source, "presenton");
    assert.ok(item.themeId in DECK_THEMES);
  }
});

test("resolveTemplateThemeId uses fixed Presenton free themes", () => {
  assert.equal(
    resolveTemplateThemeId("executive", "ignored", () => "general"),
    "executive",
  );
  assert.equal(
    resolveTemplateThemeId("auto", "swift pitch launch", (prompt) =>
      prompt.includes("swift") ? "swift" : "general",
    ),
    "swift",
  );
});
