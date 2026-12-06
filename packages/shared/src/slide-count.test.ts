import assert from "node:assert/strict";
import { test } from "node:test";
import {
  clampSlideCount,
  DEFAULT_SLIDE_COUNT,
  MAX_SLIDE_COUNT,
  MIN_SLIDE_COUNT,
} from "./slide-count.js";

test("clampSlideCount stays in 3–80", () => {
  assert.equal(clampSlideCount(Number.NaN), DEFAULT_SLIDE_COUNT);
  assert.equal(clampSlideCount(1), MIN_SLIDE_COUNT);
  assert.equal(clampSlideCount(50), 50);
  assert.equal(clampSlideCount(99), MAX_SLIDE_COUNT);
  assert.equal(clampSlideCount(8.6), 9);
});
