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

test("pickDeckTheme maps prompt keywords to free OSS-inspired themes", () => {
  assert.equal(pickDeckTheme("consulting strategy board report"), "consulting");
  assert.equal(pickDeckTheme("technical architecture deep dive"), "technical");
  assert.equal(pickDeckTheme("slidev developer talk"), "cyan");
  assert.equal(pickDeckTheme("editorial keynote narrative"), "seriph");
  assert.equal(pickDeckTheme("mint teal wellness"), "mint");
  assert.equal(pickDeckTheme("saas cloud AI deck"), "presenton");
  assert.equal(pickDeckTheme("quarterly update"), "warm");
});

test("deck themes include stroke + tone from Presenton/ppt-master model", () => {
  assert.ok(DECK_THEMES.presenton.primary.includes("4A6EBD") || DECK_THEMES.presenton.primary === "4A6EBD");
  assert.equal(DECK_THEMES.cyan.primary, "3AB9D5");
  assert.equal(DECK_THEMES.seriph.primary, "5D8392");
  assert.equal(DECK_THEMES.consulting.secondary, "2251FF");
  assert.equal(DECK_THEMES.technical.tone, "dark");
  assert.ok(DECK_THEMES.presenton.stroke);
});
