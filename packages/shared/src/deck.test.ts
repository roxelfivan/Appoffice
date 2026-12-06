import assert from "node:assert/strict";
import { test } from "node:test";
import {
  assignSlideLayouts,
  DECK_THEMES,
  pickDeckTheme,
  SLIDE_LAYOUTS,
} from "./deck.js";

test("assignSlideLayouts maximizes mid-deck variety", () => {
  const layouts = assignSlideLayouts([
    { title: "Welcome", bullets: ["Hello world"] },
    { title: "Focus", bullets: ["One idea"] },
    { title: "42%", bullets: ["42%", "Growth this quarter"] },
    { title: "Compare", bullets: ["Build", "Buy"] },
    { title: "Steps", bullets: ["A", "B", "C"] },
    { title: "Pillars", bullets: ["W", "X", "Y", "Z"] },
    { title: "Agenda list", bullets: ["1", "2", "3", "4", "5"] },
    { title: "Thanks", bullets: ["CTA"] },
  ]);

  assert.ok(
    layouts[0] === "cover" ||
      layouts[0] === "intro" ||
      layouts[0] === "title" ||
      layouts[0] === "title_split",
  );
  assert.equal(layouts.at(-1), "closing");
  const mid = layouts.slice(1, -1);
  assert.ok(
    new Set(mid).size >= 5,
    `expected ≥5 unique mid layouts, got ${mid.join(",")}`,
  );
  for (const layout of layouts) {
    assert.ok((SLIDE_LAYOUTS as readonly string[]).includes(layout));
  }
});

test("assignSlideLayouts prefers unused layouts across similar slides", () => {
  const layouts = assignSlideLayouts([
    { title: "T", bullets: ["s"] },
    { title: "A", bullets: ["1", "2"] },
    { title: "B", bullets: ["1", "2"] },
    { title: "C", bullets: ["1", "2"] },
    { title: "End", bullets: ["bye"] },
  ]);
  const mid = layouts.slice(1, -1);
  assert.equal(new Set(mid).size, mid.length);
});

test("pickDeckTheme maps prompt keywords across Presenton + ppt-master", () => {
  assert.equal(pickDeckTheme("executive board leadership"), "executive");
  assert.equal(pickDeckTheme("mbb consulting strategy document"), "pm_mbb");
  assert.equal(pickDeckTheme("swiss minimal briefing"), "pm_swiss");
  assert.equal(pickDeckTheme("memphis pop festival"), "pm_memphis");
  assert.equal(pickDeckTheme("blameless incident postmortem"), "pm_postmortem");
  assert.equal(pickDeckTheme("technical deep dive"), "pm_technical");
  assert.equal(pickDeckTheme("kubernetes engineering blueprint"), "pm_blueprint");
  assert.equal(pickDeckTheme("hello world"), "general");
});

test("deck themes include Presenton + ppt-master gallery palettes", () => {
  assert.equal(DECK_THEMES.dynamic.primary, "C24D12");
  assert.equal(DECK_THEMES.executive.primary, "8554EB");
  assert.equal(DECK_THEMES.pm_mbb.primary, "051C2C");
  assert.equal(DECK_THEMES.pm_swiss.primary, "C8102E");
  assert.equal(DECK_THEMES.pm_memphis.primary, "FF4488");
  assert.equal(DECK_THEMES.pm_duty.tone, "dark");
  assert.ok(DECK_THEMES.presenton.stroke);
});
