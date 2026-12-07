import assert from "node:assert/strict";
import { test } from "node:test";
import {
  autoUpgradeComponent,
  compactComponentRoutingGuide,
  componentToLegacySlide,
  DISTILLED_169_SHELLS,
  EXCLUDED_NON_169_TEMPLATES,
  normalizeSlideComponent,
  parseLooseNumber,
} from "./index.js";

test("parseLooseNumber extracts numbers from formatted KPI strings", () => {
  assert.equal(parseLooseNumber("$24.5B"), 24.5);
  assert.equal(parseLooseNumber("+51.7%"), 51.7);
  assert.equal(parseLooseNumber("1,234 units"), 1234);
  assert.equal(parseLooseNumber("not a number"), null);
});

test("normalizeSlideComponent repairs noisy chart and table payloads", () => {
  const chart = normalizeSlideComponent({
    type: "chart",
    title: "Quarterly Revenue",
    chartType: "bar",
    categories: ["Q1", "Q2", "Q3"],
    series: [{ name: "Revenue", values: ["$10M", "$15M", "$22.5M"] }],
  });
  assert.equal(chart.type, "chart");
  if (chart.type === "chart") {
    assert.deepEqual(chart.series[0]?.values, [10, 15, 22.5]);
    assert.equal(chart.categories.length, 3);
  }

  const table = normalizeSlideComponent({
    type: "table",
    title: "Specs",
    headers: ["Tier", "Price"],
    rows: [["Pro", "$20", "extra"]],
  });
  assert.equal(table.type, "table");
  if (table.type === "table") {
    assert.equal(table.rows[0]?.length, 2);
  }
});

test("autoUpgradeComponent promotes numeric or dated cards into chart or timeline", () => {
  const timeline = autoUpgradeComponent({
    type: "cards",
    title: "Roadmap",
    cards: [
      { heading: "2024", body: "Seed launch" },
      { heading: "2025", body: "Series A" },
      { heading: "2026", body: "Global expansion" },
    ],
  });
  assert.equal(timeline.type, "timeline");

  const chart = autoUpgradeComponent({
    type: "cards",
    title: "Market Share",
    cards: [
      { heading: "Alpha", body: "45%" },
      { heading: "Beta", body: "30%" },
      { heading: "Gamma", body: "25%" },
    ],
  });
  assert.equal(chart.type, "chart");
  if (chart.type === "chart") {
    assert.equal(chart.chartType, "donut");
    assert.deepEqual(chart.series[0]?.values, [45, 30, 25]);
  }
});

test("distilled 16:9 shell index excludes non-16:9 templates and has subtitle slots", () => {
  assert.ok(DISTILLED_169_SHELLS.length >= 80);
  assert.ok(EXCLUDED_NON_169_TEMPLATES.includes("a4_four_day_week_decision_memo"));
  assert.ok(
    DISTILLED_169_SHELLS.every((s) => s.templateId.startsWith("ppt169_")),
  );
  const telecomCover = DISTILLED_169_SHELLS.find(
    (s) => s.id === "ppt169_china_telecom_2025#0",
  );
  assert.ok(telecomCover);
  assert.ok(telecomCover.slots.some((slot) => slot.role === "subtitle"));
});

test("componentToLegacySlide preserves title and bullets for fallback views", () => {
  const legacy = componentToLegacySlide({
    type: "timeline",
    title: "Milestones",
    steps: [
      { time: "Q1", label: "Alpha" },
      { time: "Q2", label: "Beta" },
    ],
  });
  assert.equal(legacy.layoutId, "timeline");
  assert.equal(legacy.bullets.length, 2);
  assert.ok(compactComponentRoutingGuide().includes("chart:"));
});
