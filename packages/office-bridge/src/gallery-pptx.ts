/**
 * Assemble a deck by cloning shells from many gallery PPTX files
 * (global Strategist picks), then bake Brand theme colors.
 */
import JSZip from "jszip";
import type { DeckStyleTokens, GalleryPrototypePick } from "@apeoffice/shared";
import {
  bakeThemeColors,
  fillSlideXml,
  parseThemeSchemeColors,
  type ReferenceFillSlide,
} from "./reference-pptx.js";

export type GalleryBytesLoader = (
  templateId: string,
) => Promise<Uint8Array | ArrayBuffer | null>;

export type BuildFromGalleryOptions = {
  theme: DeckStyleTokens;
  loadTemplateBytes: GalleryBytesLoader;
};

function listSlidePaths(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)/i)?.[1] ?? 0);
      const nb = Number(b.match(/slide(\d+)/i)?.[1] ?? 0);
      return na - nb;
    });
}

/** True if buffer looks like a complete ZIP (PK local + EOCD). Truncated downloads fail this. */
export function looksLikeCompleteZip(
  bytes: ArrayBuffer | Uint8Array | null | undefined,
): boolean {
  if (!bytes) return false;
  const view =
    bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (view.byteLength < 22) return false;
  if (view[0] !== 0x50 || view[1] !== 0x4b) return false;
  // End of central directory signature near the end (ZIP comment ≤ 65535 bytes).
  const start = Math.max(0, view.byteLength - 65_557);
  for (let i = view.byteLength - 22; i >= start; i--) {
    if (
      view[i] === 0x50 &&
      view[i + 1] === 0x4b &&
      view[i + 2] === 0x05 &&
      view[i + 3] === 0x06
    ) {
      return true;
    }
  }
  return false;
}

function safeToken(id: string): string {
  return id.replace(/[^a-zA-Z0-9_-]+/g, "_").slice(0, 80);
}

/** Map DeckStyleTokens → scheme names for bakeThemeColors. */
export function brandSchemeColors(
  theme: DeckStyleTokens,
): Record<string, string> {
  const a = theme.accents;
  const colors: Record<string, string> = {
    dk1: theme.text.toUpperCase(),
    lt1: theme.surface.toUpperCase(),
    dk2: theme.text.toUpperCase(),
    lt2: theme.background.toUpperCase(),
    accent1: (a[0] ?? theme.primary).toUpperCase(),
    accent2: (a[1] ?? theme.secondary).toUpperCase(),
    accent3: (a[2] ?? theme.accent).toUpperCase(),
    accent4: (a[3] ?? theme.primary).toUpperCase(),
    accent5: (a[4] ?? theme.secondary).toUpperCase(),
    accent6: (a[5] ?? theme.accent).toUpperCase(),
    hlink: theme.primary.toUpperCase(),
    folhlink: theme.secondary.toUpperCase(),
    tx1: theme.text.toUpperCase(),
    bg1: theme.surface.toUpperCase(),
    tx2: theme.text.toUpperCase(),
    bg2: theme.background.toUpperCase(),
  };
  return colors;
}

function hexLum(hex: string): number {
  const h = hex.replace("#", "");
  const r = Number.parseInt(h.slice(0, 2), 16) / 255;
  const g = Number.parseInt(h.slice(2, 4), 16) / 255;
  const b = Number.parseInt(h.slice(4, 6), 16) / 255;
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function hexHue(hex: string): number {
  const h = hex.replace("#", "");
  const r = Number.parseInt(h.slice(0, 2), 16) / 255;
  const g = Number.parseInt(h.slice(2, 4), 16) / 255;
  const b = Number.parseInt(h.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  if (max === min) return 0;
  const d = max - min;
  let hue = 0;
  if (max === r) hue = ((g - b) / d) % 6;
  else if (max === g) hue = (b - r) / d + 2;
  else hue = (r - g) / d + 4;
  return ((hue * 60) + 360) % 360;
}

/**
 * Remap concrete srgb fills from mixed gallery shells onto the Brand palette
 * so mashups stay tonally consistent (schemeClr bake alone is not enough).
 */
export function recolorSlideToBrand(
  xml: string,
  theme: DeckStyleTokens,
): string {
  const brandHex = [
    theme.background,
    theme.surface,
    theme.text,
    theme.primary,
    theme.secondary,
    theme.accent,
    ...theme.accents,
  ].map((c) => c.replace("#", "").toUpperCase());
  const accents = [
    theme.primary,
    theme.secondary,
    theme.accent,
    ...theme.accents,
  ].map((c) => c.replace("#", "").toUpperCase());

  const found = new Set<string>();
  for (const match of xml.matchAll(/srgbClr val="([0-9A-Fa-f]{6})"/gi)) {
    found.add(match[1]!.toUpperCase());
  }
  if (found.size === 0) return xml;

  const map = new Map<string, string>();
  for (const color of found) {
    if (brandHex.includes(color)) {
      map.set(color, color);
      continue;
    }
    const L = hexLum(color);
    if (L >= 0.88) {
      map.set(color, theme.surface.replace("#", "").toUpperCase());
    } else if (L >= 0.72) {
      map.set(color, theme.background.replace("#", "").toUpperCase());
    } else if (L <= 0.12) {
      map.set(color, theme.text.replace("#", "").toUpperCase());
    } else if (L <= 0.28) {
      map.set(color, theme.primary.replace("#", "").toUpperCase());
    } else {
      const hue = hexHue(color);
      let best = accents[0]!;
      let bestDist = Number.POSITIVE_INFINITY;
      for (const accent of accents) {
        const d = Math.min(
          Math.abs(hexHue(accent) - hue),
          360 - Math.abs(hexHue(accent) - hue),
        );
        if (d < bestDist) {
          bestDist = d;
          best = accent;
        }
      }
      map.set(color, best);
    }
  }

  return xml.replace(/srgbClr val="([0-9A-Fa-f]{6})"/gi, (_, raw: string) => {
    const next = map.get(raw.toUpperCase()) ?? raw.toUpperCase();
    return `srgbClr val="${next}"`;
  });
}

function brandThemeXml(theme: DeckStyleTokens): string {
  const a = theme.accents;
  const hex = (v: string) => v.replace("#", "").toUpperCase();
  const esc = (v: string) =>
    v.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll('"', "&quot;");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${esc(theme.name)}">
  <a:themeElements>
    <a:clrScheme name="${esc(theme.name)}">
      <a:dk1><a:srgbClr val="${hex(theme.text)}"/></a:dk1>
      <a:lt1><a:srgbClr val="${hex(theme.surface)}"/></a:lt1>
      <a:dk2><a:srgbClr val="${hex(theme.text)}"/></a:dk2>
      <a:lt2><a:srgbClr val="${hex(theme.background)}"/></a:lt2>
      <a:accent1><a:srgbClr val="${hex(a[0] ?? theme.primary)}"/></a:accent1>
      <a:accent2><a:srgbClr val="${hex(a[1] ?? theme.secondary)}"/></a:accent2>
      <a:accent3><a:srgbClr val="${hex(a[2] ?? theme.accent)}"/></a:accent3>
      <a:accent4><a:srgbClr val="${hex(a[3] ?? theme.primary)}"/></a:accent4>
      <a:accent5><a:srgbClr val="${hex(a[4] ?? theme.secondary)}"/></a:accent5>
      <a:accent6><a:srgbClr val="${hex(a[5] ?? theme.accent)}"/></a:accent6>
      <a:hlink><a:srgbClr val="${hex(theme.primary)}"/></a:hlink>
      <a:folHlink><a:srgbClr val="${hex(theme.secondary)}"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="${esc(theme.name)}">
      <a:majorFont><a:latin typeface="${esc(theme.fontFamily)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="${esc(theme.fontFamily)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="${esc(theme.name)}">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
}

const BLANK_LAYOUT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld name="Blank"><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

const BLANK_LAYOUT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

const BLANK_MASTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`;

const BLANK_MASTER_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

function rewriteRelTargets(
  relsXml: string,
  templateId: string,
  copiedMedia: Map<string, string>,
): string {
  const prefix = safeToken(templateId);
  return relsXml.replace(/Target="([^"]+)"/g, (full, target: string) => {
    if (target.includes("slideLayout")) {
      return `Target="../slideLayouts/slideLayout1.xml"`;
    }
    if (target.startsWith("../media/")) {
      const base = target.slice("../media/".length);
      const dest = `ppt/media/${prefix}__${base}`;
      copiedMedia.set(`ppt/media/${base}`, dest);
      return `Target="../media/${prefix}__${base}"`;
    }
    if (target.startsWith("../charts/")) {
      const base = target.slice("../charts/".length);
      const dest = `ppt/charts/${prefix}__${base}`;
      copiedMedia.set(`ppt/charts/${base}`, dest);
      return `Target="../charts/${prefix}__${base}"`;
    }
    if (target.startsWith("../embeddings/")) {
      const base = target.slice("../embeddings/".length);
      const dest = `ppt/embeddings/${prefix}__${base}`;
      copiedMedia.set(`ppt/embeddings/${base}`, dest);
      return `Target="../embeddings/${prefix}__${base}"`;
    }
    // Drop notes / other fragile deps — blank layout covers structure.
    if (target.includes("notesSlide") || target.includes("tags/")) {
      return full.replace(/Target="[^"]+"/, 'Target=""');
    }
    return full;
  });
}

function presentationRels(slideCount: number): string {
  const parts: string[] = [
    `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
  ];
  for (let index = 0; index < slideCount; index++) {
    parts.push(
      `  <Relationship Id="rId${index + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${index + 1}.xml"/>`,
    );
  }
  parts.push(
    `  <Relationship Id="rId${slideCount + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`,
  );
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${parts.join("\n")}
</Relationships>`;
}

function presentationXml(slideCount: number): string {
  const ids = Array.from({ length: slideCount }, (_, index) => {
    return `    <p:sldId id="${256 + index}" r:id="rId${index + 2}"/>`;
  }).join("\n");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldIdLst>
${ids}
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;
}

function contentTypes(slideCount: number, extraParts: string[]): string {
  const overrides = [
    `  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`,
    `  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>`,
    `  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`,
    `  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
  ];
  for (let i = 0; i < slideCount; i++) {
    overrides.push(
      `  <Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    );
  }
  for (const part of extraParts) {
    if (part.startsWith("ppt/charts/") && part.endsWith(".xml")) {
      overrides.push(
        `  <Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
      );
    }
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Default Extension="wmf" ContentType="image/x-wmf"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.presentationml.printerSettings"/>
${overrides.join("\n")}
</Types>`;
}

/**
 * Build a deck from per-page gallery prototype picks across many PPTX files.
 * Slide geometry comes from each source slide; colors bake to Brand theme.
 */
export async function buildPptxFromGalleryPicks(
  slides: ReferenceFillSlide[],
  picks: GalleryPrototypePick[],
  options: BuildFromGalleryOptions,
): Promise<Uint8Array> {
  if (slides.length === 0) {
    throw new Error("At least one slide is required");
  }
  if (picks.length !== slides.length) {
    throw new Error(
      `Pick count ${picks.length} does not match slide count ${slides.length}`,
    );
  }

  const brandColors = brandSchemeColors(options.theme);
  const zipCache = new Map<string, JSZip>();
  const failedTemplates = new Set<string>();
  const loadZip = async (templateId: string): Promise<JSZip | null> => {
    if (!templateId || failedTemplates.has(templateId)) return null;
    const hit = zipCache.get(templateId);
    if (hit) return hit;
    try {
      const bytes = await options.loadTemplateBytes(templateId);
      if (!looksLikeCompleteZip(bytes)) {
        failedTemplates.add(templateId);
        return null;
      }
      const zip = await JSZip.loadAsync(bytes!);
      zipCache.set(templateId, zip);
      return zip;
    } catch (error) {
      failedTemplates.add(templateId);
      return null;
    }
  };

  /** Prefer the pick's template; on corrupt/missing PPTX, fall back to any loaded zip. */
  const resolveSourceZip = async (
    pick: GalleryPrototypePick,
    alternateIds: string[],
  ): Promise<{ zip: JSZip; slideIndex: number; templateId: string } | null> => {
    const primary = await loadZip(pick.templateId);
    if (primary) {
      return {
        zip: primary,
        slideIndex: pick.slideIndex,
        templateId: pick.templateId,
      };
    }
    for (const altId of alternateIds) {
      if (altId === pick.templateId) continue;
      const alt = await loadZip(altId);
      if (!alt) continue;
      const paths = listSlidePaths(alt);
      if (paths.length === 0) continue;
      return {
        zip: alt,
        slideIndex: Math.min(pick.slideIndex, paths.length - 1),
        templateId: altId,
      };
    }
    for (const [id, zip] of zipCache) {
      const paths = listSlidePaths(zip);
      if (paths.length === 0) continue;
      return {
        zip,
        slideIndex: Math.min(pick.slideIndex, paths.length - 1),
        templateId: id,
      };
    }
    return null;
  };

  const out = new JSZip();
  out.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  );
  out.file("ppt/theme/theme1.xml", brandThemeXml(options.theme));
  out.file("ppt/slideLayouts/slideLayout1.xml", BLANK_LAYOUT);
  out.file("ppt/slideLayouts/_rels/slideLayout1.xml.rels", BLANK_LAYOUT_RELS);
  out.file("ppt/slideMasters/slideMaster1.xml", BLANK_MASTER);
  out.file("ppt/slideMasters/_rels/slideMaster1.xml.rels", BLANK_MASTER_RELS);

  const extraParts: string[] = [];
  let usedFallback = 0;
  const alternateIds = [...new Set(picks.map((p) => p.templateId).filter(Boolean))];

  for (let index = 0; index < slides.length; index++) {
    const pick = picks[index]!;
    const slide = slides[index]!;
    let sourceXml: string | null = null;
    let sourceZip: JSZip | null = null;
    let sourcePath: string | null = null;
    let resolvedTemplateId = pick.templateId;

    const resolved = await resolveSourceZip(pick, alternateIds);
    if (resolved) {
      sourceZip = resolved.zip;
      resolvedTemplateId = resolved.templateId;
      const paths = listSlidePaths(sourceZip);
      sourcePath = paths[resolved.slideIndex] ?? paths[0] ?? null;
      if (sourcePath) {
        sourceXml = (await sourceZip.file(sourcePath)?.async("string")) ?? null;
      }
    }

    if (!sourceXml) {
      usedFallback += 1;
      // Minimal blank slide with title/bullets as simple text shapes.
      sourceXml = blankFilledSlideXml(slide);
      sourceXml = recolorSlideToBrand(
        bakeThemeColors(sourceXml, brandColors),
        options.theme,
      );
    } else {
      sourceXml = fillSlideXml(sourceXml, slide);
      // Brand theme wins: bake scheme → srgb, then remap leftover source srgb.
      sourceXml = bakeThemeColors(sourceXml, brandColors);
      sourceXml = recolorSlideToBrand(sourceXml, options.theme);
    }

    const outSlide = `ppt/slides/slide${index + 1}.xml`;
    out.file(outSlide, sourceXml);

    const mediaMap = new Map<string, string>();
    let relsXml = "";
    if (sourceZip && sourcePath) {
      const relsPath = sourcePath.replace(
        /^ppt\/slides\/(slide\d+\.xml)$/i,
        "ppt/slides/_rels/$1.rels",
      );
      relsXml = (await sourceZip.file(relsPath)?.async("string")) ?? "";
    }

    if (relsXml) {
      const rewritten = rewriteRelTargets(relsXml, resolvedTemplateId, mediaMap);
      // Ensure a slideLayout relationship exists.
      let finalRels = rewritten;
      if (!/slideLayout/i.test(finalRels)) {
        finalRels = finalRels.replace(
          /<\/Relationships>/,
          `  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
        );
      }
      // Strip empty Target relationships.
      finalRels = finalRels.replace(
        /<Relationship\b[^>]*Target=""[^>]*\/>\s*/g,
        "",
      );
      out.file(`ppt/slides/_rels/slide${index + 1}.xml.rels`, finalRels);

      for (const [srcPart, destPart] of mediaMap) {
        if (out.file(destPart)) continue;
        const data = await sourceZip!.file(srcPart)?.async("uint8array");
        if (data) {
          out.file(destPart, data);
          extraParts.push(destPart);
        }
      }
    } else {
      out.file(
        `ppt/slides/_rels/slide${index + 1}.xml.rels`,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
      );
    }
  }


  out.file("[Content_Types].xml", contentTypes(slides.length, extraParts));
  out.file("ppt/presentation.xml", presentationXml(slides.length));
  out.file("ppt/_rels/presentation.xml.rels", presentationRels(slides.length));

  return out.generateAsync({ type: "uint8array" });
}

function encodeXml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function blankFilledSlideXml(slide: ReferenceFillSlide): string {
  const bullets = (slide.bullets ?? []).filter(Boolean);
  const body = bullets
    .map(
      (b, i) => `
      <p:sp>
        <p:nvSpPr><p:cNvPr id="${i + 3}" name="Body ${i + 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="${1371600 + i * 600000}"/><a:ext cx="10820400" cy="500000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${encodeXml(b)}</a:t></a:r></a:p></p:txBody>
      </p:sp>`,
    )
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="685800" y="411480"/><a:ext cx="10820400" cy="800000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3200" b="1"/><a:t>${encodeXml(slide.title)}</a:t></a:r></a:p></p:txBody>
    </p:sp>
    ${body}
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}
