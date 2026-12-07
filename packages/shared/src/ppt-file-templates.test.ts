import assert from "node:assert/strict";
import { test } from "node:test";
import {
  buildPptFileTemplate,
  listPptFileTemplateCatalog,
  resolveGalleryReferenceSlides,
  themeIdForPptFileTemplate,
  toPptReferenceTemplate,
} from "./ppt-file-templates.js";

test("catalog covers the gallery example bank", () => {
  const catalog = listPptFileTemplateCatalog();
  assert.ok(catalog.length >= 70);
  assert.ok(catalog.every((item) => item.fileName.endsWith(".pptx")));
});

test("theme mapping prefers bloomberg / bronze gallery looks", () => {
  assert.equal(
    themeIdForPptFileTemplate({
      styleName: "Bloomberg Editorial",
      tags: ["Data Journalism", "Finance"],
      title: "Global AI Capital",
    }),
    "pm_bloomberg",
  );
  assert.equal(
    buildPptFileTemplate("ppt169_sanxingdui_kiosk_zh").themeId,
    "pm_bronze",
  );
});

test("reference payload keeps slide titles for the planner", () => {
  const template = buildPptFileTemplate("ppt169_swiss_grid_systems");
  const ref = toPptReferenceTemplate(template, [
    { title: "Cover", bullets: ["hook"] },
    { title: "Quote", bullets: ["one line"] },
    { title: "Grid", bullets: ["a", "b", "c", "d"] },
  ]);
  assert.equal(ref.id, "ppt169_swiss_grid_systems");
  assert.deepEqual(ref.slideTitles, ["Cover", "Quote", "Grid"]);
  assert.equal(ref.slides?.length, 3);
});

test("gallery resolve prefers examples.json roles like viewer.html", () => {
  const resolved = resolveGalleryReferenceSlides("ppt169_sqlite_everywhere", [
    {
      id: "s1",
      title: "PAGE 1",
      bullets: ["B-TREE", "Why SQLite Is", "Everywhere"],
    },
  ]);
  assert.ok(resolved.length >= 12);
  assert.match(resolved[0]!.title, /SQLite|fopen|无处不在/i);
  assert.equal(resolved[0]!.notes, "galleryRole:cover");
  const ref = toPptReferenceTemplate(
    buildPptFileTemplate("ppt169_sqlite_everywhere"),
    resolved,
  );
  assert.equal(ref.slides?.[0]?.role, "cover");
  assert.equal(ref.slides?.[ref.slides.length - 1]?.role, "closing");
});

test("gallery SVG preview paths mirror viewer.html folder/file layout", async () => {
  const { gallerySvgPreviewForExample } = await import(
    "./ppt-master-example-slides.js"
  );
  const preview = gallerySvgPreviewForExample("ppt169_sqlite_everywhere");
  assert.ok(preview.length >= 12);
  assert.match(
    preview[0]!.svgUrl,
    /\/ppt_gallery\/ppt169_sqlite_everywhere\/svg_final\/01_cover\.svg$/,
  );
});
