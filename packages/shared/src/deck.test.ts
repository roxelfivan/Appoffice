import assert from "node:assert/strict";
import { test } from "node:test";
import {
  assignAssetsToSlides,
  assignSlideLayouts,
  DECK_THEMES,
  pickDeckTheme,
  SLIDE_LAYOUTS,
  type SlideLayoutId,
} from "./deck.js";

const READABLE_BODY = new Set([
  "content",
  "cards",
  "checklist",
  "agenda",
  "two_column",
  "statement",
  "section",
  "fact",
]);

test("assignSlideLayouts keeps body slides on readable layouts", () => {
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

  assert.ok(["cover", "intro", "title"].includes(layouts[0]!));
  assert.equal(layouts.at(-1), "closing");
  for (const layout of layouts.slice(1, -1)) {
    assert.ok(READABLE_BODY.has(layout), `unexpected body layout ${layout}`);
  }
});

test("assignSlideLayouts does not use split_media or mosaic for similar body slides", () => {
  const layouts = assignSlideLayouts([
    { title: "T", bullets: ["s"] },
    { title: "A", bullets: ["1", "2"] },
    { title: "B", bullets: ["1", "2", "3"] },
    { title: "C", bullets: ["1", "2", "3", "4"] },
    { title: "End", bullets: ["bye"] },
  ]);
  for (const layout of layouts.slice(1, -1)) {
    assert.ok(layout !== "split_media" && layout !== "mosaic" && layout !== "timeline");
  }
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

test("assignAssetsToSlides fills cover then split_media", () => {
  const slides = [
    { id: "s1", title: "Welcome", layoutId: "cover" as const, bullets: ["Hi"] },
    {
      id: "s2",
      title: "Focus",
      layoutId: "content" as const,
      bullets: ["One", "Two"],
    },
    { id: "s3", title: "Thanks", layoutId: "closing" as const, bullets: ["Bye"] },
  ];
  const bound = assignAssetsToSlides(slides, [{ id: "a1" }, { id: "a2" }]);
  assert.equal(bound[0]?.imageAssetId, "a1");
  assert.equal(bound[0]?.layoutId, "cover");
  assert.equal(bound[2]?.imageAssetId, "a2");
  assert.equal(bound[2]?.layoutId, "closing");
});

test("assignAssetsToSlides does not coerce leftover body slides to split_media", () => {
  const slides = [
    { id: "s1", title: "A", layoutId: "title" as const, bullets: ["x"] },
    { id: "s2", title: "B", layoutId: "content" as const, bullets: ["y"] },
    { id: "s3", title: "C", layoutId: "closing" as const, bullets: ["z"] },
  ];
  const bound = assignAssetsToSlides(slides, [
    { id: "photo-1" },
    { id: "photo-2" },
  ]);
  assert.equal(bound[2]?.imageAssetId, "photo-1");
  assert.equal(bound[2]?.layoutId, "closing");
  assert.equal(bound[0]?.layoutId, "title");
  assert.equal(bound[1]?.layoutId, "content");
  const leftover = [bound[0]?.imageAssetId, bound[1]?.imageAssetId];
  assert.ok(leftover.includes("photo-2"));
});

test("assignAssetsToSlides spreads leftover photos across a long deck", () => {
  const slides = Array.from({ length: 50 }, (_, i) => ({
    id: `s${i + 1}`,
    title: `S${i + 1}`,
    layoutId: (i === 0 ? "cover" : i === 49 ? "closing" : "content") as SlideLayoutId,
    bullets: ["a", "b", "c"],
  }));
  const assets = Array.from({ length: 11 }, (_, i) => ({ id: `photo-${i + 1}` }));
  const bound = assignAssetsToSlides(slides, assets);
  const placed = bound.filter((slide) => slide.imageAssetId);
  assert.equal(placed.length, 11);
  assert.equal(bound[0]?.imageAssetId, "photo-1");
  assert.equal(bound[49]?.imageAssetId, "photo-2");
  assert.equal(bound.filter((slide) => slide.layoutId === "split_media").length, 0);
});

test("assignSlideLayouts uses readable body layouts across a long deck", () => {
  const slides = Array.from({ length: 16 }, (_, i) => ({
    title: `S${i + 1}`,
    bullets: ["a", "b", "c"],
  }));
  const layouts = assignSlideLayouts(slides);
  assert.ok(["cover", "intro", "title"].includes(layouts[0]!));
  assert.equal(layouts.at(-1), "closing");
  for (const layout of layouts.slice(1, -1)) {
    assert.ok(READABLE_BODY.has(layout), `unexpected body layout ${layout}`);
  }
});

test("assignAssetsToSlides keeps planner ids and drops unknown ones", () => {
  const slides = [
    {
      id: "s1",
      title: "A",
      layoutId: "cards" as const,
      bullets: ["w", "x", "y", "z"],
      imageAssetId: "keep",
    },
    {
      id: "s2",
      title: "B",
      layoutId: "content" as const,
      imageAssetId: "ghost",
    },
  ];
  const bound = assignAssetsToSlides(slides, [{ id: "keep" }]);
  assert.equal(bound[0]?.imageAssetId, "keep");
  assert.equal(bound[0]?.layoutId, "cards");
  assert.equal(bound[1]?.imageAssetId, undefined);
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
