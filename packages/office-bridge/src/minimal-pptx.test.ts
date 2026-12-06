import assert from "node:assert/strict";
import { test } from "node:test";
import JSZip from "jszip";
import { SLIDE_LAYOUTS } from "@apeoffice/shared";
import { buildMinimalPptx } from "./minimal-pptx.js";

const SLIDE_W = 12192000;
const SLIDE_H = 6858000;

function xfrmBoxes(xml: string): Array<{ x: number; y: number; w: number; h: number }> {
  const boxes = [];
  const re =
    /<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(-?\d+)" cy="(-?\d+)"\/>/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(xml))) {
    boxes.push({
      x: Number(match[1]),
      y: Number(match[2]),
      w: Number(match[3]),
      h: Number(match[4]),
    });
  }
  return boxes;
}

test("buildMinimalPptx returns a zip buffer", async () => {
  const bytes = await buildMinimalPptx([
    { title: "Hello", bullets: ["One", "Two"] },
  ]);
  assert.equal(bytes[0], 0x50);
  assert.equal(bytes[1], 0x4b);
  assert.ok(bytes.byteLength > 500);
});

test("buildMinimalPptx embeds colorful fills and varied layouts", async () => {
  const bytes = await buildMinimalPptx(
    [
      { title: "Deck", layoutId: "title_split", bullets: ["Colorful local PPT"] },
      { title: "Focus", layoutId: "section", bullets: ["Theme accents"] },
      { title: "KPI", layoutId: "fact", bullets: ["92%", "Adoption"] },
      { title: "Cover", layoutId: "cover", bullets: ["Local decks"] },
      { title: "Say it", layoutId: "statement", bullets: ["Designed, not dumped."] },
      { title: "Vs", layoutId: "comparison", bullets: ["Local", "Cloud"] },
      { title: "Path", layoutId: "timeline", bullets: ["A", "B", "C"] },
      { title: "Grid", layoutId: "mosaic", bullets: ["A", "B", "C", "D"] },
      { title: "Thanks", layoutId: "closing", bullets: ["Generate again"] },
    ],
    { themeId: "sunset" },
  );

  const zip = await JSZip.loadAsync(bytes);
  const theme = await zip.file("ppt/theme/theme1.xml")?.async("string");
  const slide1 = await zip.file("ppt/slides/slide1.xml")?.async("string");
  const slide3 = await zip.file("ppt/slides/slide3.xml")?.async("string");
  const slide4 = await zip.file("ppt/slides/slide4.xml")?.async("string");
  const slide6 = await zip.file("ppt/slides/slide6.xml")?.async("string");
  const slide8 = await zip.file("ppt/slides/slide8.xml")?.async("string");

  assert.ok(theme?.includes("ED7D31"));
  assert.ok(slide1?.includes("srgbClr"));
  assert.ok(slide3?.includes("7200"));
  assert.ok(slide6?.includes("VS"));
  assert.ok(slide8?.includes("roundRect"));

  const media = Object.keys(zip.files).filter((name) =>
    name.startsWith("ppt/media/image"),
  );
  assert.ok(media.length >= 1, "expected embedded illustration PNGs");
});

test("buildMinimalPptx embeds a user JPEG instead of a motif PNG", async () => {
  const jpeg = Uint8Array.from([
    0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 0x01,
    0x01, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, 0xff, 0xd9,
  ]);
  const bytes = await buildMinimalPptx(
    [
      {
        title: "Cover",
        layoutId: "cover",
        bullets: ["Photo"],
        image: {
          fileName: "hero.jpeg",
          mime: "image/jpeg",
          bytes: jpeg,
        },
      },
    ],
    { illustrations: true, themeId: "sunset" },
  );
  const zip = await JSZip.loadAsync(bytes);
  const media = Object.keys(zip.files).filter((name) =>
    name.startsWith("ppt/media/"),
  );
  assert.ok(media.some((name) => name.endsWith(".jpeg")));
  const types = await zip.file("[Content_Types].xml")?.async("string");
  assert.ok(types?.includes('Extension="jpeg"'));
  const rels = await zip
    .file("ppt/slides/_rels/slide1.xml.rels")
    ?.async("string");
  assert.ok(rels?.includes("hero.jpeg"));
  const slide = await zip.file("ppt/slides/slide1.xml")?.async("string");
  assert.ok(slide?.includes("<p:pic>"));
});

test("every layout keeps shapes inside the 16:9 slide", async () => {
  const slides = SLIDE_LAYOUTS.map((layoutId) => ({
    title: `Layout ${layoutId}`,
    layoutId,
    bullets: ["Alpha metric 42%", "Local vs cloud", "Plan", "Build", "Ship", "Review"],
  }));
  const bytes = await buildMinimalPptx(slides, { themeId: "sunset" });
  const zip = await JSZip.loadAsync(bytes);
  for (let i = 0; i < slides.length; i++) {
    const xml = await zip.file(`ppt/slides/slide${i + 1}.xml`)?.async("string");
    assert.ok(xml, `missing slide ${i + 1}`);
    const boxes = xfrmBoxes(xml).filter((box) => box.w > 0 || box.h > 0);
    assert.ok(boxes.length > 0, `${slides[i]?.layoutId} has no shapes`);
    for (const box of boxes) {
      assert.ok(box.x >= 0, `${slides[i]?.layoutId} x ${box.x}`);
      assert.ok(box.y >= 0, `${slides[i]?.layoutId} y ${box.y}`);
      assert.ok(box.w > 0 && box.h > 0, `${slides[i]?.layoutId} empty box`);
      assert.ok(
        box.x + box.w <= SLIDE_W,
        `${slides[i]?.layoutId} overflow x ${box.x + box.w}`,
      );
      assert.ok(
        box.y + box.h <= SLIDE_H,
        `${slides[i]?.layoutId} overflow y ${box.y + box.h}`,
      );
    }
  }
});

test("buildMinimalPptx uses CJK font for zh-Hant locale", async () => {
  const bytes = await buildMinimalPptx(
    [{ title: "概覽", layoutId: "intro", bullets: ["本機優先"] }],
    { themeId: "mint", locale: "zh-Hant" },
  );
  const zip = await JSZip.loadAsync(bytes);
  const slide1 = await zip.file("ppt/slides/slide1.xml")?.async("string");
  assert.ok(slide1?.includes("Microsoft JhengHei"));
  assert.ok(slide1?.includes('lang="zh-Hant"'));
});
