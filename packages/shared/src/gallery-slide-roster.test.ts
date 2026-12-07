import assert from "node:assert/strict";
import { test } from "node:test";
import {
  buildGlobalSlideRoster,
  pickGlobalPrototypes,
  uniqueTemplateIdsForPicks,
} from "./gallery-slide-roster.js";

test("buildGlobalSlideRoster flattens 16:9 gallery slides only by default", () => {
  const all = buildGlobalSlideRoster();
  assert.ok(all.length > 200, `expected large roster, got ${all.length}`);
  assert.ok(all.every((c) => c.templateId && c.role));
  assert.ok(all.every((c) => c.templateId.startsWith("ppt169_")));
});

test("buildGlobalSlideRoster filters to available template ids", () => {
  const filtered = buildGlobalSlideRoster([
    "ppt169_sqlite_everywhere",
    "ppt169_kubernetes_blueprint_2026",
  ]);
  assert.ok(filtered.length > 0);
  assert.ok(
    filtered.every(
      (c) =>
        c.templateId === "ppt169_sqlite_everywhere" ||
        c.templateId === "ppt169_kubernetes_blueprint_2026",
    ),
  );
});

test("pickGlobalPrototypes binds cover/kpi/dense across shapes", () => {
  const roster = buildGlobalSlideRoster();
  const pages = [
    { title: "Cover", bullets: ["hook"] },
    { title: "Metrics", bullets: ["12%", "3x", "$4m"] },
    {
      title: "Architecture",
      bullets: ["a", "b", "c", "d", "e"],
    },
    { title: "Close", bullets: ["thanks"] },
  ];
  const picks = pickGlobalPrototypes(pages, roster);
  assert.equal(picks.length, 4);
  assert.equal(picks[0]!.contentShape, "cover");
  assert.equal(picks[1]!.contentShape, "kpi");
  assert.equal(picks[2]!.contentShape, "dense");
  assert.equal(picks[3]!.contentShape, "closing");
  const templates = uniqueTemplateIdsForPicks(picks);
  assert.ok(templates.length >= 1);
});
