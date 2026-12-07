import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { test } from "node:test";
import JSZip from "jszip";
import type { SlideComponent } from "@apeoffice/shared";
import { buildComponentPptx } from "./build-component-pptx.js";
import { SLIDE_H, SLIDE_W } from "./xml-primitives.js";

const SAMPLE_COMPONENTS: SlideComponent[] = [
  { type: "cover", title: "2026 Product & AI Roadmap", subtitle: "Component-driven Deck", kicker: "APEOFFICE" },
  { type: "agenda", title: "Agenda", items: [{ label: "Market", detail: "Sizing" }, { label: "Growth", detail: "Metrics" }, { label: "Roadmap", detail: "Q1-Q4" }] },
  { type: "section", number: "01", title: "Financial Momentum", lead: "Revenue & margin acceleration" },
  { type: "kpi_row", title: "Core KPIs", metrics: [{ value: "$42M", label: "ARR", delta: "+38% YoY" }, { value: "94%", label: "Retention" }, { value: "1.8x", label: "NRR" }], takeaway: "Net retention expanded across enterprise cohorts." },
  { type: "chart", title: "Quarterly Revenue (Bar)", chartType: "bar", unit: "$M", categories: ["Q1", "Q2", "Q3", "Q4"], series: [{ name: "Actual", values: [12, 16, 21, 28] }, { name: "Target", values: [11, 15, 19, 25] }], takeaway: "Every quarter outperformed target." },
  { type: "chart", title: "Adoption Trend (Line)", chartType: "line", unit: "%", categories: ["Jan", "Feb", "Mar", "Apr"], series: [{ name: "Active", values: [22, 35, 51, 68] }] },
  { type: "chart", title: "Revenue Mix (Donut)", chartType: "donut", unit: "%", categories: ["Cloud", "Enterprise", "Services"], series: [{ name: "Share", values: [54, 31, 15] }] },
  { type: "chart", title: "ARR Bridge (Waterfall)", chartType: "waterfall", unit: "$M", categories: ["Start", "New", "Expansion", "Churn", "End"], series: [{ name: "Bridge", values: [30, 10, 6, -4, 42] }] },
  { type: "timeline", title: "2026 Delivery Timeline", steps: [{ time: "Q1", label: "Component Extractor", detail: "Distill 16:9 templates" }, { time: "Q2", label: "Weak-LLM Router", detail: "Two-step schema" }, { time: "Q3", label: "Vector Charts", detail: "DrawingML engine" }, { time: "Q4", label: "Enterprise GA", detail: "Full suite" }] },
  { type: "process", title: "Architecture Pipeline", orientation: "horizontal", stages: [{ name: "Outline", detail: "Route component" }, { name: "Fill", detail: "Typed props" }, { name: "Audit", detail: "CJK & bounds" }, { name: "Compile", detail: "OOXML zip" }] },
  { type: "comparison", title: "Raw LLM vs Component Compiler", left: { heading: "Raw SVG LLM", points: ["Needs frontier model", "Risk of clipped text"] }, right: { heading: "Component Compiler", points: ["Works with compact models", "Deterministic 16:9 layout"] } },
  { type: "matrix_2x2", title: "Priority Matrix", xLabel: "Effort", yLabel: "Impact", quadrants: [{ title: "Quick Wins", body: "High impact, low effort" }, { title: "Major Bets", body: "High impact, high effort" }, { title: "Fill-ins", body: "Low impact, low effort" }, { title: "Defer", body: "Low impact, high effort" }] },
  { type: "table", title: "Model Compatibility Matrix", headers: ["Model Tier", "JSON Load", "Layout Risk"], rows: [["MiniMax / Small", "Low", "Near zero"], ["Frontier", "Low", "Near zero"]], note: "Measured across 15 components." },
  { type: "cards", title: "Three Design Pillars", cards: [{ heading: "Clarity", body: "One idea per card" }, { heading: "Contrast", body: "WCAG AA verified" }, { heading: "Portability", body: "Keynote & PowerPoint" }] },
  { type: "split_media", title: "Visual Showcase", points: ["Preserves aspect ratio", "Supports local photos"], caption: "Embedded local media" },
  { type: "statement", statement: "Design intelligence belongs in the compiler, not solely in prompt tokens.", support: "Appoffice Component Architecture" },
  { type: "quote", quote: "Simplicity is about subtracting the obvious and adding the meaningful.", attribution: "John Maeda" },
  { type: "closing", title: "Thank You", cta: "Ready to generate", points: ["github.com/roxelfivan/Appoffice"] },
];

test("buildComponentPptx compiles all 15 components + 4 chart types within 16:9 bounds", async () => {
  const bytes = await buildComponentPptx(
    SAMPLE_COMPONENTS.map((component) => ({ component })),
    { themeId: "consulting", locale: "en" },
  );
  const zip = await JSZip.loadAsync(bytes);
  const slides = Object.keys(zip.files).filter((n) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(n),
  );
  assert.equal(slides.length, SAMPLE_COMPONENTS.length);

  // Check donut custGeom, table <a:tbl>, and strict 16:9 bounding boxes
  let foundTable = false;
  let foundCustGeom = false;
  for (const s of slides) {
    const xml = await zip.file(s)!.async("string");
    if (xml.includes("<a:tbl>")) foundTable = true;
    if (xml.includes("<a:custGeom>")) foundCustGeom = true;
    for (const m of xml.matchAll(
      /<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"\s*\/>\s*<a:ext\s+cx="(\d+)"\s+cy="(\d+)"\s*\/>/g,
    )) {
      const x = Number(m[1]);
      const y = Number(m[2]);
      const w = Number(m[3]);
      const h = Number(m[4]);
      assert.ok(x >= 0 && y >= 0, `negative offset in ${s}: (${x},${y})`);
      assert.ok(x + w <= SLIDE_W + 2, `width overflow in ${s}: ${x + w}`);
      assert.ok(y + h <= SLIDE_H + 2, `height overflow in ${s}: ${y + h}`);
    }
  }
  assert.ok(foundTable, "expected native <a:tbl> table");
  assert.ok(foundCustGeom, "expected DrawingML <a:custGeom> donut arcs");
});

test("buildComponentPptx embeds user photos and uses 16:9 slotted shells when available", async () => {
  const tplDir = path.resolve(process.cwd(), "../../ppt_template");
  const hasShell = fs.existsSync(path.join(tplDir, "ppt169_china_telecom_2025.pptx"));
  const tinyPng = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR42mP8z8BQzwAEjDAGACfWAwF7rK3zAAAAAElFTkSuQmCC",
    "base64",
  );
  const bytes = await buildComponentPptx(
    [
      {
        component: { type: "cover", title: "Slotted Cover Test", subtitle: "With telecom shell" },
      },
      {
        component: { type: "split_media", title: "Attached Photo", points: ["Point A", "Point B"] },
        image: { fileName: "demo.png", mime: "image/png", bytes: new Uint8Array(tinyPng) },
      },
    ],
    {
      themeId: "pm_mbb",
      availableTemplateIds: hasShell ? ["ppt169_china_telecom_2025"] : [],
      loadTemplateBytes: async (id) => {
        const p = path.join(tplDir, `${id}.pptx`);
        return fs.existsSync(p) ? fs.readFileSync(p) : null;
      },
    },
  );
  const zip = await JSZip.loadAsync(bytes);
  const s1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
  assert.ok(s1.includes("Slotted Cover Test"));
  const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith("ppt/media/"));
  assert.ok(mediaFiles.some((f) => f.includes("demo.png")));
});
