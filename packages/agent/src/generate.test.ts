import assert from "node:assert/strict";
import { test } from "node:test";
import { fallbackPlan, padPlannedSlides } from "./generate.js";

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
