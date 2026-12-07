import assert from "node:assert/strict";
import { test } from "node:test";
import {
  classifyContentShape,
  contentShapeFromRole,
  pickPrototypeIndices,
  trimSlideToContentShape,
} from "./content-shape.js";

test("contentShapeFromRole maps gallery roles", () => {
  assert.equal(contentShapeFromRole("cover"), "cover");
  assert.equal(contentShapeFromRole("closing"), "closing");
  assert.equal(contentShapeFromRole("kpi-row"), "kpi");
  assert.equal(contentShapeFromRole("comparison"), "comparison");
  assert.equal(contentShapeFromRole("agenda"), "agenda");
});

test("classifyContentShape uses density when role missing", () => {
  assert.equal(
    classifyContentShape({ title: "A", bullets: [] }, 0, 5),
    "cover",
  );
  assert.equal(
    classifyContentShape({ title: "Z", bullets: ["bye"] }, 4, 5),
    "closing",
  );
  assert.equal(
    classifyContentShape(
      { title: "Mid", bullets: ["one", "two", "three", "four"] },
      2,
      5,
    ),
    "body",
  );
  assert.equal(
    classifyContentShape({ title: "Hook", bullets: ["one line"] }, 1, 5),
    "hero",
  );
  assert.equal(
    classifyContentShape(
      { title: "Dense", bullets: ["a", "b", "c", "d", "e"] },
      2,
      5,
    ),
    "dense",
  );
});

test("pickPrototypeIndices binds by shape not raw index", () => {
  const roster = [
    { title: "Cover", role: "cover", bullets: ["hook"] },
    { title: "Hero", role: "hero", bullets: ["claim"] },
    { title: "Dense", role: "architecture", bullets: ["a", "b", "c", "d", "e"] },
    { title: "KPI", role: "kpi", bullets: ["12%", "3x", "$1m"] },
    { title: "Close", role: "closing", bullets: ["end"] },
  ];
  const pages = [
    { title: "New Cover", bullets: ["start"] },
    { title: "Big number", bullets: ["42%", "2x", "99"] },
    { title: "Deep dive", bullets: ["1", "2", "3", "4", "5"] },
    { title: "Bye", bullets: ["thanks"] },
  ];
  const picks = pickPrototypeIndices(pages, roster);
  assert.equal(picks[0], 0);
  assert.equal(picks[picks.length - 1], roster.length - 1);
  // KPI-like page should prefer the KPI roster shell (index 3).
  assert.equal(picks[1], 3);
  // Dense page should prefer architecture shell (index 2).
  assert.equal(picks[2], 2);
});

test("trimSlideToContentShape enforces budgets", () => {
  const trimmed = trimSlideToContentShape(
    {
      title: "Cover",
      bullets: ["a", "b", "c", "d"],
    },
    0,
    3,
  );
  assert.equal(trimmed.bullets?.length, 1);
});
