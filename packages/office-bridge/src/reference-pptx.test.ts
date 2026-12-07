import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import JSZip from "jszip";
import {
  bakeThemeColors,
  buildPptxFromReference,
  estimateShapeCapacity,
  fillSlideXml,
  fitTextToCapacity,
  parseThemeSchemeColors,
  resolvePrototypeIndices,
} from "./reference-pptx.js";

const repoRoot = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "../../..",
);
const sample = path.join(
  repoRoot,
  "ppt_template/ppt169_sqlite_everywhere.pptx",
);

test("fillSlideXml replaces content runs and clears leftovers", () => {
  const xml = `<p:sld><a:t>PAGE 1</a:t><a:t>Old Title</a:t><a:t>Old A</a:t><a:t>Old B</a:t></p:sld>`;
  const filled = fillSlideXml(xml, {
    title: "New Title",
    bullets: ["Alpha"],
  });
  // Source chrome (PAGE 1) is cleared on mashup fills so leftovers don't leak.
  assert.doesNotMatch(filled, /PAGE 1/);
  assert.match(filled, /<a:t>New Title<\/a:t>/);
  assert.match(filled, /<a:t>Alpha<\/a:t>/);
  assert.match(filled, /<a:t><\/a:t>/);
});

test("fitTextToCapacity truncates with ellipsis", () => {
  assert.equal(fitTextToCapacity("hello world", 20), "hello world");
  assert.match(fitTextToCapacity("abcdefghijklmnopqrstuvwxyz", 10), /…$/);
  assert.ok(fitTextToCapacity("abcdefghijklmnopqrstuvwxyz", 10).length <= 10);
});

test("shape fill gatekeeps tiny boxes and clips overflow", () => {
  const tiny = `<p:sp><p:spPr><a:xfrm><a:ext cx="1200000" cy="200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1200"/><a:t>Label</a:t></a:r></a:p></p:txBody></p:sp>`;
  const wide = `<p:sp><p:spPr><a:xfrm><a:ext cx="9000000" cy="800000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2400"/><a:t>Big Title Here</a:t></a:r></a:p></p:txBody></p:sp>`;
  const slide = `<p:sld>${tiny}${wide}</p:sld>`;
  const filled = fillSlideXml(slide, {
    title: "A reasonably long title for the hero band",
    bullets: [
      "This bullet is intentionally far too long for a tiny caption strip and must be truncated",
    ],
  });
  assert.match(filled, /vertOverflow="clip"/);
  assert.match(filled, /A reasonably long title/);
  // Tiny shape should not keep the full long bullet.
  assert.doesNotMatch(
    filled,
    /intentionally far too long for a tiny caption strip and must be truncated/,
  );
  const tinyCap = estimateShapeCapacity(tiny);
  assert.ok(tinyCap.capacity < 40, String(tinyCap.capacity));
});

test("buildPptxFromReference clones template geometry", async () => {
  if (!fs.existsSync(sample)) {
    return;
  }
  const reference = fs.readFileSync(sample);
  const bytes = await buildPptxFromReference(
    [
      { title: "Clone Cover", bullets: ["hook"] },
      { title: "Clone Body", bullets: ["one", "two", "three"] },
      { title: "Clone Close", bullets: ["bye"] },
    ],
    reference,
  );
  const zip = await JSZip.loadAsync(bytes);
  const slide1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const slide2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
  assert.match(slide1, /Clone Cover/);
  assert.match(slide2, /Clone Body/);
  const shapes = (slide2.match(/<p:sp[\s>]/g) ?? []).length;
  assert.ok(shapes >= 20, `expected cloned density, got ${shapes} shapes`);
  assert.ok(
    bytes.byteLength > 80_000,
    `expected large cloned pptx, got ${bytes.byteLength}`,
  );
  const types = await zip.file("[Content_Types].xml")!.async("string");
  assert.match(types, /slideMasters\/slideMaster1\.xml/);
  assert.match(types, /slideLayouts\/slideLayout/);
  assert.match(types, /theme\/theme1\.xml/);
  // Template palette baked as concrete srgb (dk1 is light EAF2FB on this deck).
  assert.match(slide1, /srgbClr val="EAF2FB"/i);
  assert.doesNotMatch(slide1, /schemeClr val="dk1"/i);
});

test("resolvePrototypeIndices prefers shape match over positional map", () => {
  const picks = resolvePrototypeIndices(
    [
      { title: "Cover", bullets: ["hi"] },
      { title: "Metrics", bullets: ["12%", "3x", "$4"] },
      { title: "Close", bullets: ["bye"] },
    ],
    5,
    {
      referenceSlides: [
        { title: "C", role: "cover", bullets: ["x"] },
        { title: "H", role: "hero", bullets: ["y"] },
        { title: "D", role: "architecture", bullets: ["a", "b", "c", "d", "e"] },
        { title: "K", role: "kpi", bullets: ["1", "2", "3"] },
        { title: "E", role: "closing", bullets: ["z"] },
      ],
    },
  );
  assert.equal(picks[0], 0);
  assert.equal(picks[1], 3);
  assert.equal(picks[2], 4);
});

test("parseThemeSchemeColors + bakeThemeColors use template palette", () => {
  const theme = `<a:clrScheme name="x"><a:dk1><a:srgbClr val="EAF2FB"/></a:dk1><a:lt1><a:srgbClr val="0B1F3A"/></a:lt1><a:accent1><a:srgbClr val="8CC4EE"/></a:accent1></a:clrScheme>`;
  const colors = parseThemeSchemeColors(theme);
  assert.equal(colors.dk1, "EAF2FB");
  assert.equal(colors.lt1, "0B1F3A");
  const baked = bakeThemeColors(
    `<a:solidFill><a:schemeClr val="dk1"></a:schemeClr></a:solidFill>`,
    colors,
  );
  assert.equal(
    baked,
    `<a:solidFill><a:srgbClr val="EAF2FB"/></a:solidFill>`,
  );
});
