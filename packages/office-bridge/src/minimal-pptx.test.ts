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

test("buildMinimalPptx embeds a user photo on a content slide", async () => {
  const jpeg = Uint8Array.from([
    0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 0x01,
    0x01, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, 0xff, 0xd9,
  ]);
  const slides = Array.from({ length: 11 }, (_, i) => ({
    title: `Page ${i + 1}`,
    layoutId: "content" as const,
    bullets: ["One", "Two", "Three"],
    image: {
      fileName: `lib${i + 1}.jpeg`,
      mime: "image/jpeg",
      bytes: jpeg,
    },
  }));
  const bytes = await buildMinimalPptx(slides, { illustrations: false });
  const zip = await JSZip.loadAsync(bytes);
  const media = Object.keys(zip.files).filter(
    (name) => name.startsWith("ppt/media/") && !name.endsWith("/"),
  );
  assert.equal(media.length, 11);
  const slide3 = await zip.file("ppt/slides/slide3.xml")?.async("string");
  assert.ok(slide3?.includes("<p:pic>"));
  assert.ok(slide3?.includes('noChangeAspect="1"'));
  const boxes = xfrmBoxes(slide3 ?? "").filter((box) => box.w > 0 || box.h > 0);
  for (const box of boxes) {
    assert.ok(box.x >= 0 && box.y >= 0);
    assert.ok(box.x + box.w <= SLIDE_W);
    assert.ok(box.y + box.h <= SLIDE_H);
  }
});

test("user photos keep their pixel aspect ratio inside the slot", async () => {
  const widePng = Uint8Array.of(
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
    0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x01, 0x90, 0x00, 0x00, 0x00, 0xc8,
  );
  const bytes = await buildMinimalPptx(
    [
      {
        title: "Photo page",
        layoutId: "content",
        bullets: ["Keep ratio"],
        image: { fileName: "wide.png", mime: "image/png", bytes: widePng },
      },
    ],
    { illustrations: false },
  );
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("ppt/slides/slide1.xml")?.async("string");
  const pic = xml?.split("<p:pic>")[1] ?? "";
  const off = /<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(-?\d+)" cy="(-?\d+)"\/>/.exec(
    pic,
  );
  assert.ok(off);
  const w = Number(off![3]);
  const h = Number(off![4]);
  assert.ok(h > 0);
  assert.ok(Math.abs(w / h - 2) < 0.02);
  assert.ok(xml?.includes(`cx="${SLIDE_W}"`));
  assert.ok(xml?.includes(`cy="${SLIDE_H}"`));
});

function namedBoxes(
  xml: string,
): Array<{ name: string; x: number; y: number; w: number; h: number; text: boolean }> {
  const boxes = [];
  const parts = xml.split(/<p:sp[\s>]/).slice(1);
  for (const part of parts) {
    const name = /<p:cNvPr id="\d+" name="([^"]+)"/.exec(part)?.[1] ?? "";
    const off = /<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(-?\d+)" cy="(-?\d+)"\/>/.exec(
      part,
    );
    if (!off) continue;
    boxes.push({
      name,
      x: Number(off[1]),
      y: Number(off[2]),
      w: Number(off[3]),
      h: Number(off[4]),
      text: part.includes("<a:t>"),
    });
  }
  return boxes;
}

function overlapArea(
  a: { x: number; y: number; w: number; h: number },
  b: { x: number; y: number; w: number; h: number },
): number {
  const ix = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
  const iy = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  return ix > 0 && iy > 0 ? ix * iy : 0;
}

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

test("text boxes clip overflow and do not cover sibling text", async () => {
  const longZh =
    "各組舉卡：我們設55°C，因為照顧者徒手試洗嬰兒洗澡水時需要明確的安全線，並且用溫度計讀數作為證據而不是猜測";
  const slides = SLIDE_LAYOUTS.map((layoutId) => ({
    title: `很長的標題：${layoutId} 智能溫度警報器課程`,
    layoutId,
    bullets: [longZh, longZh, "第三點也相當長需要換行", "第四張卡片內容", "第五", "第六"],
  }));
  const bytes = await buildMinimalPptx(slides, { themeId: "sunset", locale: "zh-Hant" });
  const zip = await JSZip.loadAsync(bytes);
  for (let i = 0; i < slides.length; i++) {
    const layout = slides[i]?.layoutId ?? "";
    const xml = await zip.file(`ppt/slides/slide${i + 1}.xml`)?.async("string");
    assert.ok(xml);
    assert.ok(xml.includes('vertOverflow="clip"'), `${layout} missing clip`);
    const texts = namedBoxes(xml).filter((box) => box.text);
    for (let a = 0; a < texts.length; a++) {
      for (let b = a + 1; b < texts.length; b++) {
        const area = overlapArea(texts[a]!, texts[b]!);
        assert.equal(
          area,
          0,
          `${layout} text overlap ${texts[a]?.name}/${texts[b]?.name} area=${area}`,
        );
      }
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
