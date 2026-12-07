import assert from "node:assert/strict";
import { test } from "node:test";
import { fixSlides } from "./fix.js";

test("fixSlides fills empty titles and trims long bullets", () => {
  const { pages, applied } = fixSlides([
    { id: "s1", title: "  ", bullets: [] },
    { id: "s2", title: "Ok", bullets: ["x".repeat(140), "two", "3", "4", "5", "6", "7"] },
  ]);

  assert.equal(pages[0]?.title, "Slide 1");
  assert.equal(pages[0]?.bullets?.length, 1);
  assert.ok((pages[1]?.bullets?.[0]?.length ?? 0) <= 120);
  assert.equal(pages[1]?.bullets?.length, 6);
  assert.ok(applied.length > 0);
});

test("fixSlides aligns chart series and auto-upgrades numeric cards", () => {
  const { pages, applied } = fixSlides([
    {
      id: "s1",
      title: "Mismatched Chart",
      component: {
        type: "chart",
        title: "Mismatched Chart",
        chartType: "bar",
        categories: ["Q1", "Q2", "Q3"],
        series: [{ name: "Rev", values: [10] }],
      },
    },
    {
      id: "s2",
      title: "Hidden Timeline",
      component: {
        type: "cards",
        title: "Hidden Timeline",
        cards: [
          { heading: "2024", body: "Alpha" },
          { heading: "2025", body: "Beta" },
          { heading: "2026", body: "Gamma" },
        ],
      },
    },
  ]);
  assert.equal(pages[0]?.component?.type, "chart");
  if (pages[0]?.component?.type === "chart") {
    assert.deepEqual(pages[0].component.series[0]?.values, [10, 0, 0]);
  }
  assert.equal(pages[1]?.component?.type, "timeline");
  assert.ok(applied.length >= 2);
});
