import assert from "node:assert/strict";
import { test } from "node:test";
import { fallbackPlan } from "./generate.js";

test("fallbackPlan honors a 50-slide request", () => {
  const plan = fallbackPlan("50 page pitch", "en", 50);
  assert.equal(plan.slides.length, 50);
  assert.equal(plan.slides[0]?.title, "Overview");
  assert.ok(plan.slides[49]?.title);
});

test("fallbackPlan clamps below the minimum", () => {
  const plan = fallbackPlan("tiny", "zh-Hant", 1);
  assert.equal(plan.slides.length, 3);
});
