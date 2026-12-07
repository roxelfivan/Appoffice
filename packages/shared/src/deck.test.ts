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
  "comparison",
  "three_block",
  "triptych",
  "matrix",
  "data_story",
  "kpi_row",
  "big_number",
  "hero_statement",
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
  assert.equal(pickDeckTheme("bloomberg finance briefing"), "pm_bloomberg");
  assert.equal(pickDeckTheme("sanxingdui bronze museum kiosk"), "pm_bronze");
  assert.equal(pickDeckTheme("hello world"), "general");
});

test("gallery-inspired layouts are registered", () => {
  for (const id of [
    "hero_statement",
    "kpi_row",
    "three_block",
    "matrix",
    "triptych",
    "data_story",
    "picture_caption",
  ] as SlideLayoutId[]) {
    assert.ok(SLIDE_LAYOUTS.includes(id), id);
  }
});

test("assignSlideLayouts mirrors reference PPT template rhythm", () => {
  const reference = [
    { title: "Cover", bullets: ["hook"] },
    { title: "Big claim", bullets: ["one idea"] },
    { title: "KPIs", bullets: ["12%", "8%", "3%"] },
    { title: "Three pillars", bullets: ["a", "b", "c"] },
    { title: "Thanks", bullets: ["bye"] },
  ];
  const pages = [
    { title: "A", bullets: ["x"] },
    { title: "B", bullets: ["y"] },
    { title: "C", bullets: ["1%", "2%", "3%"] },
    { title: "D", bullets: ["p", "q", "r"] },
    { title: "E", bullets: ["z"] },
  ];
  const layouts = assignSlideLayouts(pages, { referenceSlides: reference });
  assert.equal(layouts[0], "cover");
  assert.equal(layouts.at(-1), "closing");
  assert.ok(
    ["hero_statement", "statement", "content"].includes(layouts[1]!),
    layouts[1],
  );
  assert.ok(["kpi_row", "fact"].includes(layouts[2]!), layouts[2]);
  assert.equal(layouts[3], "three_block");
});

test("assignSlideLayouts uses gallery role slugs from examples.json", () => {
  const reference = [
    { title: "封面", role: "cover", bullets: [] },
    { title: "导览", role: "agenda", bullets: ["a", "b"] },
    { title: "时间线", role: "timeline", bullets: ["1", "2", "3", "4"] },
    { title: "架构", role: "architecture", bullets: ["x", "y", "z"] },
    { title: "结尾", role: "closing", bullets: [] },
  ];
  const pages = reference.map((slide, index) => ({
    title: `P${index}`,
    bullets: slide.bullets,
  }));
  const layouts = assignSlideLayouts(pages, { referenceSlides: reference });
  assert.deepEqual(layouts, [
    "cover",
    "agenda",
    "timeline",
    "data_story",
    "closing",
  ]);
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
  assert.equal(DECK_THEMES.pm_swiss.primary, "1A1A1A");
  assert.equal(DECK_THEMES.pm_swiss.accent, "D9251D");
  assert.equal(DECK_THEMES.pm_memphis.primary, "FF4488");
  assert.equal(DECK_THEMES.pm_bloomberg.tone, "dark");
  assert.equal(DECK_THEMES.pm_bronze.primary, "C9A227");
  assert.equal(DECK_THEMES.pm_duty.tone, "dark");
  assert.ok(DECK_THEMES.presenton.stroke);
});
