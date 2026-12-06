import path from "node:path";
import { fileURLToPath } from "node:url";
import { createDeck, validatePptxZip } from "./node.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const out = path.resolve(__dirname, "../../../artifacts/fixture-deck.pptx");

const result = await createDeck({
  outputPath: out,
  theme: { themeId: "seriph" },
  slides: [
    { title: "Apeoffice", layoutId: "cover", bullets: ["Local-first PowerPoint"] },
    { title: "Why local?", layoutId: "statement", bullets: ["Files never leave your machine."] },
    { title: "Impact", layoutId: "fact", bullets: ["10x", "Faster local iteration"] },
    { title: "Intro", layoutId: "intro", bullets: ["BYOK AI in Settings", "Color themes from free OSS"] },
    { title: "Build vs buy", layoutId: "comparison", bullets: ["Own the OOXML stack", "Rent a cloud converter"] },
    { title: "Roadmap", layoutId: "timeline", bullets: ["Plan", "Theme", "Layouts", "Ship"] },
    { title: "Pillars", layoutId: "mosaic", bullets: ["Slidev layouts", "ppt-master tones", "Presenton tokens", "MiniMax BYOK"] },
    { title: "Checklist", layoutId: "checklist", bullets: ["Paste key", "Generate", "Open locally", "Iterate"] },
    { title: "Next", layoutId: "closing", bullets: ["Generate a colorful deck", "Open in PowerPoint", "Keep iterating"] },
  ],
});

const ok = await validatePptxZip(result.outputPath);
if (!ok) {
  console.error("Fixture is not a valid ZIP/PPTX");
  process.exit(1);
}

console.log(JSON.stringify({ ...result, bytes: undefined, validZip: ok }, null, 2));
