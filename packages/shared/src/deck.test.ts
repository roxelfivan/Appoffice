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

test("pickDeckTheme maps prompt keywords to free Presenton explore themes", () => {
  assert.equal(pickDeckTheme("executive board strategy"), "executive");
  assert.equal(pickDeckTheme("quarterly performance roadmap"), "momentum");
  assert.equal(pickDeckTheme("dynamic vision keynote campaign"), "dynamic");
  assert.equal(pickDeckTheme("modern startup product saas"), "modern");
  assert.equal(pickDeckTheme("swift pitch launch standup"), "swift");
  assert.equal(pickDeckTheme("standard business report"), "standard");
  assert.equal(pickDeckTheme("general classroom team update"), "general");
  assert.equal(pickDeckTheme("hello world"), "general");
});

test("deck themes include Presenton explore free palettes", () => {
  assert.equal(DECK_THEMES.dynamic.primary, "C24D12");
  assert.equal(DECK_THEMES.dynamic.tone, "dark");
  assert.equal(DECK_THEMES.executive.primary, "8554EB");
  assert.equal(DECK_THEMES.momentum.primary, "213EBB");
  assert.equal(DECK_THEMES.general.primary, "9333EA");
  assert.equal(DECK_THEMES.modern.primary, "234CD9");
  assert.equal(DECK_THEMES.standard.primary, "1B8C2D");
  assert.equal(DECK_THEMES.swift.background, "BFF4FF");
  assert.ok(DECK_THEMES.presenton.stroke);
});
