#!/usr/bin/env node
/**
 * Offline distillation script: scan 16:9 ppt-master .pptx files in ./ppt_template
 * and extract a compact, slotted shell + design-grammar index into
 * ./ppt_template/components-index.json.
 *
 * Non-16:9 templates (a4_*, story_*, banner_*, custom_*, ppt43_*, wechat_*,
 * xiaohongshu_*, moments_*) are excluded from the 16:9 component library.
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const TEMPLATE_DIR = path.join(ROOT, "ppt_template");
const OUT_PATH = path.join(TEMPLATE_DIR, "components-index.json");

const SLIDE_W_169 = 12192000;
const SLIDE_H_169 = 6858000;

function decodeXml(text) {
  return text
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");
}

function hexLum(hex) {
  const h = hex.replace("#", "");
  if (h.length !== 6) return 0.5;
  const r = Number.parseInt(h.slice(0, 2), 16) / 255;
  const g = Number.parseInt(h.slice(2, 4), 16) / 255;
  const b = Number.parseInt(h.slice(4, 6), 16) / 255;
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function isChromeLabel(text) {
  const v = text.trim();
  if (!v) return true;
  if (/^PAGE\s*\d+$/i.test(v)) return true;
  if (/^SHEET\s*\d+/i.test(v)) return true;
  if (/^PART\s+[IVX0-9]+/i.test(v)) return true;
  if (v.length <= 2 && !/\p{Script=Han}/u.test(v)) return true;
  return false;
}

function detectSlideTone(slideXml, themeColors) {
  const bgBlock = slideXml.match(/<p:bg\b[\s\S]*?<\/p:bg>/i)?.[0] ?? "";
  const bgHex =
    bgBlock.match(/srgbClr\s+val="([0-9A-Fa-f]{6})"/i)?.[1] ??
    (() => {
      const scheme = bgBlock.match(/schemeClr\s+val="([^"]+)"/i)?.[1]?.toLowerCase();
      return scheme ? themeColors[scheme] : undefined;
    })();
  if (bgHex) {
    return hexLum(bgHex) < 0.42 ? "dark" : "light";
  }
  // Check first full-bleed background rectangle if <p:bg> is omitted.
  for (const m of slideXml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
    const sp = m[0];
    const ext = sp.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
    if (!ext) continue;
    const w = Number(ext[1]);
    const h = Number(ext[2]);
    if (w >= SLIDE_W_169 * 0.85 && h >= SLIDE_H_169 * 0.85) {
      const fill = sp.match(/<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/i)?.[1];
      if (fill) return hexLum(fill) < 0.42 ? "dark" : "light";
    }
  }
  return "light";
}

function parseThemeColors(themeXml) {
  const colors = {};
  const scheme = themeXml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/i)?.[1];
  if (!scheme) return colors;
  for (const m of scheme.matchAll(
    /<a:([a-z0-9]+)>\s*(?:<a:srgbClr\s+val="([0-9A-Fa-f]{6})"\s*\/>|<a:sysClr\b[^>]*lastClr="([0-9A-Fa-f]{6})")/gi,
  )) {
    const hex = (m[2] || m[3] || "").toUpperCase();
    if (hex) colors[m[1].toLowerCase()] = hex;
  }
  if (colors.dk1) colors.tx1 = colors.dk1;
  if (colors.lt1) colors.bg1 = colors.lt1;
  if (colors.dk2) colors.tx2 = colors.dk2;
  if (colors.lt2) colors.bg2 = colors.lt2;
  return colors;
}

function parseTextShapes(slideXml) {
  const shapes = [];
  let index = 0;
  for (const match of slideXml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
    const xml = match[0];
    const shapeIndex = index++;
    const name = xml.match(/cNvPr[^>]*\bname="([^"]*)"/)?.[1] ?? "";
    const off = xml.match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/);
    const ext = xml.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
    const x = off ? Number(off[1]) : 0;
    const y = off ? Number(off[2]) : 0;
    const w = ext ? Number(ext[1]) : 0;
    const h = ext ? Number(ext[2]) : 0;
    const sizes = [...xml.matchAll(/\bsz="(\d+)"/g)].map((m) => Number(m[1]));
    const fontPt = sizes.length > 0 ? Math.round(Math.min(...sizes) / 100) : 14;
    const texts = [...xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)]
      .map((m) => decodeXml(m[1] ?? "").trim())
      .filter(Boolean);
    const joined = texts.join(" ").trim();
    const srgb = xml.match(/<a:rPr[\s\S]*?<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/i)?.[1]?.toUpperCase();
    shapes.push({
      shapeIndex,
      name,
      x,
      y,
      w,
      h,
      area: w * h,
      fontPt,
      text: joined,
      textColor: srgb,
      isSlotCarrier: name.includes("-slot") || name.includes("Placeholder Carrier"),
    });
  }
  return shapes;
}

function parsePictureShapes(slideXml) {
  const pics = [];
  let index = 0;
  for (const match of slideXml.matchAll(/<p:pic\b[\s\S]*?<\/p:pic>/g)) {
    const xml = match[0];
    const picIndex = index++;
    const name = xml.match(/cNvPr[^>]*\bname="([^"]*)"/)?.[1] ?? "";
    const off = xml.match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/);
    const ext = xml.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
    const embed = xml.match(/<a:blip[^>]*r:embed="([^"]+)"/)?.[1] ?? "";
    pics.push({
      picIndex,
      name,
      embed,
      x: off ? Number(off[1]) : 0,
      y: off ? Number(off[2]) : 0,
      w: ext ? Number(ext[1]) : 0,
      h: ext ? Number(ext[2]) : 0,
    });
  }
  return pics;
}

function classifyEditorialRole(galleryRole, slideIndex, totalSlides, textShapes, picCount) {
  const r = (galleryRole || "").toLowerCase();
  const hasSlotPrefix = (prefix) =>
    textShapes.some((s) => s.name.toLowerCase().startsWith(prefix));

  if (hasSlotPrefix("cover-") || slideIndex === 0 || /^(cover|封面|title|opening)$/i.test(r)) {
    return "cover";
  }
  if (
    hasSlotPrefix("closing-") ||
    slideIndex === totalSlides - 1 ||
    /^(closing|ending|conclusion|结语|結尾|结尾|epilogue|致谢)$/i.test(r)
  ) {
    return "closing";
  }
  if (hasSlotPrefix("quote-") || /(quote|citation|引文|金句|maxim)/i.test(r)) {
    return "quote";
  }
  if (hasSlotPrefix("section-") || hasSlotPrefix("chapter-") || /(section|chapter|章节|章節)/i.test(r)) {
    return "section";
  }
  if (hasSlotPrefix("full-statement-") || /(statement|manifesto|verdict|claim|hero|takeaway)/i.test(r)) {
    return "statement";
  }
  if (hasSlotPrefix("split-bleed-") || (picCount >= 1 && textShapes.filter((s) => s.text).length <= 6)) {
    return "split_media";
  }
  return null;
}

function slotRoleFromShape(shape, componentType, indexInContent) {
  const n = shape.name.toLowerCase();
  if (n.includes("kicker") || n.includes("section-slot")) return "kicker";
  if (n.includes("number-slot")) return "number";
  if (n.includes("subtitle-slot") || n.includes("desc-slot")) return "subtitle";
  if (n.includes("title-slot")) return "title";
  if (n.includes("attribution-slot")) return "attribution";
  if (n.includes("quote-text-slot")) return "quote";
  if (n.includes("message-slot")) return componentType === "closing" ? "cta" : "statement";
  if (n.includes("support-slot")) return "support";
  if (n.includes("contact-slot")) return "contact";
  if (n.includes("body-slot")) return "body";

  // Spatial + typography fallback for non-carrier slides
  if (shape.y < 950000 && shape.fontPt <= 16) return "kicker";
  if (shape.y > 6100000 && shape.fontPt <= 14) return "chrome";
  if (isChromeLabel(shape.text)) return "chrome";

  if (componentType === "quote") {
    return indexInContent === 0 ? "quote" : "attribution";
  }
  if (componentType === "statement") {
    return indexInContent === 0 ? "statement" : "support";
  }
  if (componentType === "section") {
    if (/^\d{1,2}$/.test(shape.text.trim())) return "number";
    return indexInContent === 0 ? "title" : "lead";
  }
  if (componentType === "closing") {
    return indexInContent === 0 ? "title" : indexInContent === 1 ? "cta" : "contact";
  }
  if (indexInContent === 0) return "title";
  if (indexInContent === 1) return componentType === "cover" ? "subtitle" : "body";
  return "extra";
}

function estimateCapacity(w, h, fontPt) {
  const EMU_PER_PT = 12700;
  const pt = Math.max(8, fontPt || 14);
  const charW = EMU_PER_PT * 0.65 * pt;
  const lineH = EMU_PER_PT * 1.25 * pt;
  const cols = Math.max(4, Math.floor(w / charW));
  const rows = Math.max(1, Math.floor(h / lineH));
  return Math.max(8, Math.min(280, cols * rows));
}

function detectArchetypeHints(galleryRole, textShapes) {
  const r = (galleryRole || "").toLowerCase();
  const nonEmpty = textShapes.filter((s) => s.text && !isChromeLabel(s.text));
  const numericCount = nonEmpty.filter((s) => /^[\d$€£¥%+\-.]/.test(s.text)).length;
  const hasAxisTicks = numericCount >= 4 && nonEmpty.some((s) => /[%$€£¥]|\b20\d{2}\b/.test(s.text));

  if (/(timeline|roadmap|甘特|时间线|時間線)/i.test(r)) return "timeline";
  if (/(comparison|versus|\bvs\b|对比|對比|比较|比較)/i.test(r)) return "comparison";
  if (/(matrix|quadrant|四宫|矩阵|矩陣)/i.test(r)) return "matrix_2x2";
  if (/(table|scorecard|表)/i.test(r)) return "table";
  if (/(chart|bridge|waterfall|donut|sankey|pareto|trend|growth|mix|share)/i.test(r) || hasAxisTicks) {
    return "chart";
  }
  if (/(agenda|toc|contents|目录|目錄|导览|導覽)/i.test(r)) return "agenda";
  if (/(process|steps|stages|layer|stack|architecture|流程|步骤|步驟)/i.test(r)) return "process";
  if (/(kpi|metric|数字|數字)/i.test(r)) return "kpi_row";
  return "cards";
}

async function main() {
  const examplesSlides = JSON.parse(
    fs.readFileSync(path.join(TEMPLATE_DIR, "examples-slides.json"), "utf8"),
  );
  const manifest = JSON.parse(
    fs.readFileSync(path.join(TEMPLATE_DIR, "manifest.json"), "utf8"),
  );

  const shells = [];
  const archetypeCounts = {};
  const excludedNon169 = [];
  let scannedDecks = 0;
  let scannedSlides = 0;

  for (const entry of manifest.templates ?? []) {
    const id = entry.id;
    const filePath = path.join(TEMPLATE_DIR, entry.fileName);
    if (!fs.existsSync(filePath)) continue;

    if (!id.startsWith("ppt169_")) {
      excludedNon169.push(id);
      continue;
    }

    const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
    const presXml = (await zip.file("ppt/presentation.xml")?.async("string")) ?? "";
    const sldSz = presXml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
    const cx = sldSz ? Number(sldSz[1]) : 0;
    const cy = sldSz ? Number(sldSz[2]) : 0;
    if (cx !== SLIDE_W_169 || cy !== SLIDE_H_169) {
      excludedNon169.push(id);
      continue;
    }

    scannedDecks += 1;
    const themeXml = (await zip.file("ppt/theme/theme1.xml")?.async("string")) ?? "";
    const themeColors = parseThemeColors(themeXml);
    const slideFiles = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)/i)?.[1] ?? 0);
        const nb = Number(b.match(/slide(\d+)/i)?.[1] ?? 0);
        return na - nb;
      });

    const galleryMeta = examplesSlides.projects?.[id] ?? [];

    for (let slideIndex = 0; slideIndex < slideFiles.length; slideIndex++) {
      scannedSlides += 1;
      const slideXml = (await zip.file(slideFiles[slideIndex])?.async("string")) ?? "";
      const role = galleryMeta[slideIndex]?.role ?? "";
      const textShapes = parseTextShapes(slideXml);
      const pics = parsePictureShapes(slideXml);
      const tone = detectSlideTone(slideXml, themeColors);

      const archetype = detectArchetypeHints(role, textShapes);
      archetypeCounts[archetype] = (archetypeCounts[archetype] ?? 0) + 1;

      const editorialType = classifyEditorialRole(
        role,
        slideIndex,
        slideFiles.length,
        textShapes,
        pics.length,
      );
      if (!editorialType) continue;

      const contentShapes = textShapes
        .filter((s) => s.text && s.w > 0 && s.h > 0)
        .sort((a, b) => b.fontPt - a.fontPt || b.area - a.area);

      // Keep clean editorial shells with concise, bounded slot structure (<= 10 text shapes).
      if (contentShapes.length === 0 || contentShapes.length > 10) continue;

      let contentCursor = 0;
      const slots = [];
      const clearShapeIndexes = [];

      for (const shape of contentShapes) {
        const slotRole = slotRoleFromShape(shape, editorialType, contentCursor);
        if (slotRole === "chrome" || slotRole === "extra") {
          clearShapeIndexes.push(shape.shapeIndex);
          continue;
        }
        contentCursor += 1;
        slots.push({
          role: slotRole,
          shapeIndex: shape.shapeIndex,
          name: shape.name,
          fontPt: shape.fontPt,
          maxChars: estimateCapacity(shape.w, shape.h, shape.fontPt),
          x: shape.x,
          y: shape.y,
          w: shape.w,
          h: shape.h,
        });
      }

      if (slots.length === 0) continue;

      const pictureSlots = pics.map((p) => ({
        picIndex: p.picIndex,
        name: p.name,
        embed: p.embed,
        x: p.x,
        y: p.y,
        w: p.w,
        h: p.h,
      }));

      const hasCarrierSlots = textShapes.some((s) => s.isSlotCarrier);
      shells.push({
        id: `${id}#${slideIndex}`,
        templateId: id,
        slideIndex,
        componentType: editorialType,
        galleryRole: role || editorialType,
        tone,
        hasCarrierSlots,
        slots,
        clearShapeIndexes,
        pictureSlots,
      });
    }
  }

  // Sort carrier-annotated shells first, then clean minimal shells
  shells.sort((a, b) => {
    if (a.hasCarrierSlots !== b.hasCarrierSlots) {
      return a.hasCarrierSlots ? -1 : 1;
    }
    return a.id.localeCompare(b.id);
  });

  const summaryByType = {};
  for (const s of shells) {
    summaryByType[s.componentType] = (summaryByType[s.componentType] ?? 0) + 1;
  }

  const output = {
    version: 1,
    aspectRatio: "16:9",
    slideSizeEmu: { cx: SLIDE_W_169, cy: SLIDE_H_169 },
    scannedDecks,
    scannedSlides,
    excludedNon169,
    shellCountsByType: summaryByType,
    archetypeCounts,
    shells,
  };

  fs.writeFileSync(OUT_PATH, `${JSON.stringify(output, null, 2)}\n`);

  const tsOutPath = path.join(ROOT, "packages/shared/src/ppt-template-shells.ts");
  const tsContent = `/** Auto-generated by scripts/extract-ppt-components.mjs from 16:9 ppt_template decks. */
export type DistilledShellSlotRole =
  | "kicker"
  | "number"
  | "title"
  | "subtitle"
  | "lead"
  | "body"
  | "statement"
  | "support"
  | "quote"
  | "attribution"
  | "cta"
  | "contact";

export type DistilledShellType =
  | "cover"
  | "section"
  | "closing"
  | "split_media"
  | "quote"
  | "statement";

export type DistilledShellSlot = {
  role: DistilledShellSlotRole;
  shapeIndex: number;
  name: string;
  fontPt: number;
  maxChars: number;
  x: number;
  y: number;
  w: number;
  h: number;
};

export type DistilledPictureSlot = {
  picIndex: number;
  name: string;
  embed: string;
  x: number;
  y: number;
  w: number;
  h: number;
};

export type DistilledEditorialShell = {
  id: string;
  templateId: string;
  slideIndex: number;
  componentType: DistilledShellType;
  galleryRole: string;
  tone: "light" | "dark";
  hasCarrierSlots: boolean;
  slots: DistilledShellSlot[];
  clearShapeIndexes: number[];
  pictureSlots: DistilledPictureSlot[];
};

export const EXCLUDED_NON_169_TEMPLATES: readonly string[] = ${JSON.stringify(excludedNon169)};

export const DISTILLED_169_SHELLS: readonly DistilledEditorialShell[] = ${JSON.stringify(shells)};
`;
  fs.writeFileSync(tsOutPath, tsContent);

  console.log(
    `Distilled ${shells.length} slotted 16:9 shells from ${scannedDecks} ppt169 decks (${scannedSlides} slides). Excluded ${excludedNon169.length} non-16:9 decks.`,
  );
  console.log("Shells by type:", summaryByType);
  console.log("Archetype distribution:", archetypeCounts);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
