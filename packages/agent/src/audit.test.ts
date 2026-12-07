import assert from "node:assert/strict";
import { test } from "node:test";
import { auditSlides } from "./audit.js";

test("auditSlides flags empty titles and long bullets", () => {
  const findings = auditSlides([
    { id: "s1", title: "", bullets: ["ok"] },
    {
      id: "s2",
      title: "Ok",
      bullets: ["x".repeat(130)],
    },
  ]);
  assert.ok(findings.some((f) => f.code === "empty_title"));
  assert.ok(findings.some((f) => f.code === "long_bullet"));
});

test("auditSlides validates chart series lengths and table widths", () => {
  const findings = auditSlides([
    {
      id: "s1",
      title: "Bad Chart",
      component: {
        type: "chart",
        title: "Bad Chart",
        chartType: "bar",
        categories: ["Q1", "Q2", "Q3"],
        series: [{ name: "Rev", values: [10, 20] }],
      },
    },
    {
      id: "s2",
      title: "Bad Table",
      component: {
        type: "table",
        title: "Bad Table",
        headers: ["A", "B", "C"],
        rows: [["1", "2"]],
      },
    },
  ]);
  assert.ok(findings.some((f) => f.code === "chart_series_mismatch"));
  assert.ok(findings.some((f) => f.code === "table_shape_mismatch"));
});
