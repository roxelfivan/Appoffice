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
