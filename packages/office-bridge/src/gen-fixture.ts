import path from "node:path";
import { fileURLToPath } from "node:url";
import { createDeck, validatePptxZip } from "./node.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const out = path.resolve(__dirname, "../../../artifacts/fixture-deck.pptx");

const result = await createDeck({
  outputPath: out,
  theme: { themeId: "consulting", locale: "en" },
  slides: [],
  components: [
    {
      component: {
        type: "cover",
        kicker: "APEOFFICE COMPONENT ENGINE",
        title: "Robust Slides from Compact Models",
        subtitle: "Distilled 16:9 shells + DrawingML vector components",
      },
    },
    {
      component: {
        type: "agenda",
        title: "Presentation Overview",
        items: [
          { label: "Component Architecture", detail: "Distill once, compose deterministically" },
          { label: "Data Visualization", detail: "Bar, line, donut & waterfall DrawingML charts" },
          { label: "Structured Layouts", detail: "Timelines, tables, 2x2 matrices & comparisons" },
          { label: "Delivery Roadmap", detail: "Verified 16:9 export" },
        ],
      },
    },
    {
      component: {
        type: "kpi_row",
        title: "Key Performance Snapshot",
        metrics: [
          { value: "54", label: "16:9 Decks Distilled", delta: "814 slides" },
          { value: "15", label: "Typed Components", delta: "Zero raw XML" },
          { value: "100%", label: "Native DrawingML", delta: "Fully editable" },
        ],
        takeaway: "Compact models only choose component semantics and fill shallow fields.",
      },
    },
    {
      component: {
        type: "chart",
        title: "Quarterly Adoption Velocity",
        chartType: "bar",
        unit: "k",
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Active Decks", values: [18, 34, 58, 92] },
          { name: "Target", values: [15, 30, 50, 80] },
        ],
        takeaway: "Every quarter exceeded target by 15–20%.",
      },
    },
    {
      component: {
        type: "chart",
        title: "ARR Bridge Breakdown",
        chartType: "waterfall",
        unit: "$M",
        categories: ["Start", "New", "Expansion", "Churn", "Ending"],
        series: [{ name: "ARR", values: [24, 9, 5, -2, 36] }],
      },
    },
    {
      component: {
        type: "timeline",
        title: "Implementation Milestones",
        steps: [
          { time: "Phase 1", label: "Distill", detail: "Extract 16:9 shells & slots" },
          { time: "Phase 2", label: "Route", detail: "2-step weak-LLM planner" },
          { time: "Phase 3", label: "Compile", detail: "DrawingML charts & tables" },
          { time: "Phase 4", label: "Verify", detail: "CJK & bounds audit" },
        ],
      },
    },
    {
      component: {
        type: "table",
        title: "Component Selection Matrix",
        headers: ["Component", "Trigger", "Output Primitive"],
        rows: [
          ["chart", ">=3 numeric values", "DrawingML bars/lines/arcs"],
          ["timeline", "Dates or phases", "Track + milestone cards"],
          ["table", "Multi-attribute specs", "Native <a:tbl> grid"],
          ["comparison", "A vs B trade-offs", "Dual cards + VS badge"],
        ],
      },
    },
    {
      component: {
        type: "comparison",
        title: "Raw SVG Authoring vs. Component Compiler",
        left: {
          heading: "Raw SVG Authoring",
          points: ["Requires frontier LLM", "Brittle coordinate math", "Frequent text clipping"],
        },
        right: {
          heading: "Component Compiler",
          points: ["Works with compact models", "Deterministic 16:9 geometry", "CJK-aware font fitting"],
        },
      },
    },
    {
      component: {
        type: "closing",
        title: "Ready for Production",
        cta: "Generate locally with your own API key",
        points: ["Apache-2.0 local pipeline", "github.com/roxelfivan/Appoffice"],
      },
    },
  ],
});

const ok = await validatePptxZip(result.outputPath);
if (!ok) {
  console.error("Fixture is not a valid ZIP/PPTX");
  process.exit(1);
}

console.log(JSON.stringify({ ...result, bytes: undefined, validZip: ok }, null, 2));
