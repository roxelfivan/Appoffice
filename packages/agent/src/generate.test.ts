import assert from "node:assert/strict";
import { test } from "node:test";
import {
  fallbackPlan,
  normalizeOutlineSequence,
  padPlannedSlides,
  synthesizeComponentFromOutline,
} from "./generate.js";

test("fallbackPlan honors a 50-slide request", () => {
  const plan = fallbackPlan("50 page pitch", "en", 50);
  assert.equal(plan.slides.length, 50);
  assert.equal(plan.slides[0]?.bullets.length, 4);
  assert.ok(plan.slides[49]?.title);
});

test("fallbackPlan clamps below the minimum", () => {
  const plan = fallbackPlan("tiny", "zh-Hant", 1);
  assert.equal(plan.slides.length, 3);
});

test("padPlannedSlides continues from real slides instead of Next-steps filler", () => {
  const padded = padPlannedSlides(
    [
      {
        title: "工程設計循環",
        bullets: ["界定問題", "設計與製作", "測試"],
      },
    ],
    8,
    "STEM 課堂",
    "zh-Hant",
  );
  assert.equal(padded.length, 8);
  assert.equal(padded[0]?.title, "工程設計循環");
  assert.ok(padded[6]?.title.startsWith("延伸："));
  assert.equal(padded[6]?.bullets.length, 4);
});

test("normalizeOutlineSequence pins cover/closing and diversifies repeated components", () => {
  const seq = normalizeOutlineSequence(
    [
      { index: 0, title: "Intro", componentType: "cards", hint: "a" },
      { index: 1, title: "P1", componentType: "cards", hint: "b" },
      { index: 2, title: "P2", componentType: "cards", hint: "c" },
      { index: 3, title: "P3", componentType: "cards", hint: "d" },
      { index: 4, title: "End", componentType: "cards", hint: "e" },
    ],
    5,
  );
  assert.equal(seq[0]?.componentType, "cover");
  assert.equal(seq[4]?.componentType, "closing");
  assert.notEqual(seq[3]?.componentType, "cards");
});

test("synthesizeComponentFromOutline builds valid typed components when LLM misses a slide", () => {
  const chart = synthesizeComponentFromOutline({
    index: 2,
    title: "Revenue Trend",
    componentType: "chart",
    hint: "Steady growth across quarters",
  });
  assert.equal(chart.type, "chart");
  if (chart.type === "chart") {
    assert.ok(chart.categories.length >= 2);
    assert.equal(chart.series[0]?.values.length, chart.categories.length);
  }
});
