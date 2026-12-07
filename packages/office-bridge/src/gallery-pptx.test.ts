import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import JSZip from "jszip";
import { resolveDeckTheme } from "@apeoffice/shared";
import {
  brandSchemeColors,
  buildPptxFromGalleryPicks,
  looksLikeCompleteZip,
  recolorSlideToBrand,
} from "./gallery-pptx.js";

const repoRoot = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "../../..",
);
const sampleA = path.join(repoRoot, "ppt_template/ppt169_sqlite_everywhere.pptx");
const sampleB = path.join(
  repoRoot,
  "ppt_template/ppt169_kubernetes_blueprint_2026.pptx",
);

test("brandSchemeColors maps theme tokens", () => {
  const theme = resolveDeckTheme("warm");
  const colors = brandSchemeColors(theme);
  assert.equal(colors.accent1, theme.accents[0]!.toUpperCase());
  assert.equal(colors.dk1, theme.text.toUpperCase());
});

test("recolorSlideToBrand maps foreign srgb onto theme", () => {
  const theme = resolveDeckTheme("forest");
  const xml = `<a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill><a:solidFill><a:srgbClr val="0B1026"/></a:solidFill><a:solidFill><a:srgbClr val="F3EFE2"/></a:solidFill>`;
  const out = recolorSlideToBrand(xml, theme);
  assert.doesNotMatch(out, /38BDF8/i);
  assert.doesNotMatch(out, /0B1026/i);
  assert.doesNotMatch(out, /F3EFE2/i);
  assert.match(out, new RegExp(theme.text, "i"));
  assert.match(out, new RegExp(theme.surface, "i"));
  // Mid accent mapped into Brand accent family.
  const brandAccents = new Set(
    [theme.primary, theme.secondary, theme.accent, ...theme.accents].map((c) =>
      c.toUpperCase(),
    ),
  );
  assert.ok([...brandAccents].some((c) => out.toUpperCase().includes(c)));
});

test("looksLikeCompleteZip rejects truncated PPTX", () => {
  if (!fs.existsSync(sampleA)) return;
  const full = fs.readFileSync(sampleA);
  assert.equal(looksLikeCompleteZip(full), true);
  assert.equal(looksLikeCompleteZip(full.subarray(0, Math.floor(full.length / 2))), false);
  assert.equal(looksLikeCompleteZip(new Uint8Array([0, 1, 2])), false);
});

test("buildPptxFromGalleryPicks skips corrupt template without throwing", async () => {
  if (!fs.existsSync(sampleA)) return;
  const good = fs.readFileSync(sampleA);
  const truncated = good.subarray(0, Math.floor(good.length / 2));
  assert.equal(looksLikeCompleteZip(truncated), false);
  const theme = resolveDeckTheme("warm");
  const bytes = await buildPptxFromGalleryPicks(
    [
      { title: "From bad", bullets: ["a"] },
      { title: "From good", bullets: ["b"] },
    ],
    [
      {
        templateId: "corrupt_template",
        slideIndex: 0,
        role: "cover",
        contentShape: "cover",
      },
      {
        templateId: "ppt169_sqlite_everywhere",
        slideIndex: 1,
        role: "body",
        contentShape: "body",
      },
    ],
    {
      theme,
      loadTemplateBytes: async (id) =>
        id.includes("corrupt") ? truncated : good,
    },
  );
  const zip = await JSZip.loadAsync(bytes);
  const slide1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const slide2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
  assert.match(slide1, /From bad/);
  assert.match(slide2, /From good/);
});

test("buildPptxFromGalleryPicks merges shells from two templates", async () => {
  if (!fs.existsSync(sampleA) || !fs.existsSync(sampleB)) {
    return;
  }
  const bytesA = fs.readFileSync(sampleA);
  const bytesB = fs.readFileSync(sampleB);
  const theme = resolveDeckTheme("warm");
  const bytes = await buildPptxFromGalleryPicks(
    [
      { title: "Gallery Cover", bullets: ["hook"] },
      { title: "Kube Body", bullets: ["one", "two", "three"] },
      { title: "SQLite Close", bullets: ["bye"] },
    ],
    [
      {
        templateId: "ppt169_sqlite_everywhere",
        slideIndex: 0,
        role: "cover",
        contentShape: "cover",
      },
      {
        templateId: "ppt169_kubernetes_blueprint_2026",
        slideIndex: 2,
        role: "architecture",
        contentShape: "dense",
      },
      {
        templateId: "ppt169_sqlite_everywhere",
        slideIndex: 8,
        role: "closing",
        contentShape: "closing",
      },
    ],
    {
      theme,
      loadTemplateBytes: async (id) => {
        if (id.includes("sqlite")) return bytesA;
        if (id.includes("kubernetes")) return bytesB;
        return null;
      },
    },
  );

  const zip = await JSZip.loadAsync(bytes);
  const slide1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const slide2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
  assert.match(slide1, /Gallery Cover/);
  assert.match(slide2, /Kube Body/);
  assert.ok(bytes.byteLength > 20_000, String(bytes.byteLength));
  // Brand text color baked (warm theme text).
  assert.match(slide1, new RegExp(`srgbClr val="${theme.text}"`, "i"));
  const media = Object.keys(zip.files).filter(
    (n) => n.startsWith("ppt/media/") && !n.endsWith("/") && zip.files[n] && !zip.files[n]!.dir,
  );
  assert.ok(media.length >= 1, "expected namespaced media from sources");
  assert.ok(media.every((n) => n.includes("__")));
});
