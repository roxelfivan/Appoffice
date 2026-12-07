import JSZip from "jszip";
import {
  isPptxChromeText,
  pickPrototypeIndices,
  type ShapeSlide,
} from "@apeoffice/shared";

export type ReferenceFillSlide = {
  title: string;
  bullets?: string[];
  /** Optional gallery / planner role for shape matching. */
  role?: string;
};

export type BuildFromReferenceOptions = {
  /**
   * Roster pages (roles + density) for ppt-master–style prototype binding.
   * Length should match the number of slides in the reference .pptx.
   */
  referenceSlides?: ShapeSlide[];
  /** Explicit prototype indices; when omitted, computed from content shapes. */
  prototypeIndices?: number[];
};

function encodeXml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function decodeXml(text: string): string {
  return text
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");
}

function listSlidePaths(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)/i)?.[1] ?? 0);
      const nb = Number(b.match(/slide(\d+)/i)?.[1] ?? 0);
      return na - nb;
    });
}

/** Legacy positional map — cover/closing pinned, mid pages scaled. */
export function mapReferenceIndex(
  outputIndex: number,
  outputCount: number,
  referenceCount: number,
): number {
  if (referenceCount <= 0) return 0;
  if (outputIndex === 0) return 0;
  if (outputIndex === outputCount - 1 && outputCount > 1) {
    return referenceCount - 1;
  }
  if (referenceCount === 1) return 0;
  const mapped = Math.round(
    ((outputIndex + 1) / (outputCount + 1)) * (referenceCount - 1),
  );
  return Math.min(referenceCount - 1, Math.max(0, mapped));
}

/**
 * Resolve which reference slide shell each output page should clone
 * (ppt-master page_layouts / mirror binding).
 */
export function resolvePrototypeIndices(
  slides: ReferenceFillSlide[],
  referenceCount: number,
  options?: BuildFromReferenceOptions,
): number[] {
  if (
    options?.prototypeIndices &&
    options.prototypeIndices.length === slides.length
  ) {
    return options.prototypeIndices.map((index) =>
      Math.min(referenceCount - 1, Math.max(0, index)),
    );
  }

  const roster: ShapeSlide[] =
    options?.referenceSlides && options.referenceSlides.length === referenceCount
      ? options.referenceSlides
      : Array.from({ length: referenceCount }, (_, index) => ({
          title: `ref-${index + 1}`,
          bullets: [],
        }));

  const pages: ShapeSlide[] = slides.map((slide) => ({
    title: slide.title,
    bullets: slide.bullets,
    role: slide.role,
  }));

  return pickPrototypeIndices(pages, roster);
}

/** Parse a:clrScheme entries from theme1.xml into name → RRGGBB. */
export function parseThemeSchemeColors(themeXml: string): Record<string, string> {
  const colors: Record<string, string> = {};
  const scheme = themeXml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/i);
  if (!scheme) return colors;
  for (const match of scheme[1]!.matchAll(
    /<a:([a-z0-9]+)>\s*(?:<a:srgbClr val="([0-9A-Fa-f]{6})"\s*\/>|<a:sysClr\b[^>]*lastClr="([0-9A-Fa-f]{6})")/gi,
  )) {
    const hex = (match[2] || match[3] || "").toUpperCase();
    if (hex) colors[match[1]!.toLowerCase()] = hex;
  }
  // clrMap aliases commonly used in slides
  if (colors.dk1) colors.tx1 = colors.dk1;
  if (colors.lt1) colors.bg1 = colors.lt1;
  if (colors.dk2) colors.tx2 = colors.dk2;
  if (colors.lt2) colors.bg2 = colors.lt2;
  return colors;
}

/**
 * Replace schemeClr with the template theme's exact srgb values so viewers
 * that ignore/mis-resolve inverted themes still show the drafting-sheet palette.
 */
export function bakeThemeColors(
  xml: string,
  colors: Record<string, string>,
): string {
  if (Object.keys(colors).length === 0) return xml;
  return xml.replace(
    /<a:schemeClr\s+val="([^"]+)"\s*(?:\/>|>([\s\S]*?)<\/a:schemeClr>)/gi,
    (full, rawName: string) => {
      const hex = colors[rawName.toLowerCase()];
      if (!hex) return full;
      return `<a:srgbClr val="${hex}"/>`;
    },
  );
}

const EMU_PER_PT = 12700;

export type TextFitSlot = {
  capacity: number;
  area: number;
  originalLen: number;
};

/** Estimate how many characters fit in a shape from extent + font size. */
export function estimateShapeCapacity(shapeXml: string): TextFitSlot {
  const ext = shapeXml.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
  const cx = ext ? Number(ext[1]) : 0;
  const cy = ext ? Number(ext[2]) : 0;
  const sizes = [...shapeXml.matchAll(/\bsz="(\d+)"/g)].map((m) => Number(m[1]));
  const sz = sizes.length > 0 ? Math.min(...sizes) : 1400; // 14pt default
  const fontPt = Math.max(8, sz / 100);
  const charW = Math.max(EMU_PER_PT * 0.45 * fontPt, 1);
  const lineH = Math.max(EMU_PER_PT * 1.15 * fontPt, 1);
  const cols = cx > 0 ? Math.max(1, Math.floor(cx / charW)) : 24;
  const rows = cy > 0 ? Math.max(1, Math.floor(cy / lineH)) : 1;
  const geometric = cols * rows;
  const texts = [...shapeXml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((m) =>
    decodeXml(m[1] ?? "").trim(),
  );
  const originalLen = texts
    .filter((t) => t && !isPptxChromeText(t))
    .reduce((n, t) => n + t.length, 0);
  // Prefer geometry; allow stretch vs original label. Cap high enough for body lines.
  const capacity = Math.max(
    12,
    Math.min(320, Math.max(Math.floor(geometric * 1.35), Math.ceil(originalLen * 1.4), 24)),
  );
  return { capacity, area: cx * cy, originalLen };
}

export function fitTextToCapacity(text: string, capacity: number): string {
  const trimmed = text.replace(/\s+/g, " ").trim();
  if (trimmed.length <= capacity) return trimmed;
  if (capacity <= 1) return "…";
  const cut = trimmed.slice(0, Math.max(1, capacity - 1)).replace(/\s+\S*$/, "");
  return `${(cut || trimmed.slice(0, capacity - 1)).trimEnd()}…`;
}

function clipBodyOverflow(shapeXml: string): string {
  return shapeXml.replace(/<a:bodyPr\b([^>]*)\/?>/g, (full, attrs: string) => {
    let next = attrs;
    if (!/\bvertOverflow=/.test(next)) next += ` vertOverflow="clip"`;
    if (!/\bhorzOverflow=/.test(next)) next += ` horzOverflow="clip"`;
    if (!/\bwrap=/.test(next)) next += ` wrap="square"`;
    if (full.endsWith("/>")) return `<a:bodyPr${next}/>`;
    return `<a:bodyPr${next}>`;
  });
}

function shrinkFontsInShape(shapeXml: string, ratio: number): string {
  return shapeXml.replace(/\bsz="(\d+)"/g, (_, raw: string) => {
    const next = Math.max(800, Math.round(Number(raw) * ratio));
    return `sz="${next}"`;
  });
}

function fillShapeWithText(
  shapeXml: string,
  text: string | null,
  options?: { clearChrome?: boolean },
): string {
  let clipped = clipBodyOverflow(shapeXml);
  const matches = [...clipped.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)];
  if (matches.length === 0) return clipped;
  const clearChrome = options?.clearChrome ?? false;

  const contentIndexes: number[] = [];
  matches.forEach((match, index) => {
    const value = decodeXml(match[1] ?? "").trim();
    if (!isPptxChromeText(value)) contentIndexes.push(index);
  });
  // Gallery mashups: clear leftover source chrome (B-TREE, $0, 。) too.
  const targets =
    clearChrome || contentIndexes.length === 0
      ? matches.map((_, index) => index)
      : contentIndexes;

  if (text) {
    let slot = estimateShapeCapacity(clipped);
    // Shrink fonts up to twice before ellipsizing — prefer fitting over "…".
    for (let pass = 0; pass < 2 && text.length > slot.capacity; pass++) {
      clipped = shrinkFontsInShape(clipped, 0.78);
      slot = estimateShapeCapacity(clipped);
    }
    const fitted = fitTextToCapacity(text, Math.max(slot.capacity, 16));
    let cursor = 0;
    let out = "";
    let placed = false;
    const rematched = [...clipped.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)];
    const contentAgain: number[] = [];
    rematched.forEach((match, index) => {
      const value = decodeXml(match[1] ?? "").trim();
      if (!isPptxChromeText(value)) contentAgain.push(index);
    });
    const use =
      clearChrome || contentAgain.length === 0
        ? rematched.map((_, index) => index)
        : contentAgain;
    for (let index = 0; index < rematched.length; index++) {
      const match = rematched[index]!;
      const start = match.index ?? 0;
      out += clipped.slice(cursor, start);
      if (use.includes(index) && !placed) {
        out += `<a:t>${encodeXml(fitted)}</a:t>`;
        placed = true;
      } else if (use.includes(index) || clearChrome) {
        out += "<a:t></a:t>";
      } else {
        out += match[0]!;
      }
      cursor = start + match[0]!.length;
    }
    out += clipped.slice(cursor);
    return out;
  }

  // Clear content runs (and chrome when mashup-filling).
  let cursor = 0;
  let out = "";
  for (let index = 0; index < matches.length; index++) {
    const match = matches[index]!;
    const start = match.index ?? 0;
    out += clipped.slice(cursor, start);
    out += targets.includes(index) || clearChrome ? "<a:t></a:t>" : match[0]!;
    cursor = start + match[0]!.length;
  }
  out += clipped.slice(cursor);
  return out;
}

/**
 * Replace text in cloned slide shells with gatekeeping:
 * assign copy to largest shapes first, truncate to capacity, clip overflow.
 */
export function fillSlideXml(
  slideXml: string,
  slide: ReferenceFillSlide,
): string {
  const bullets = (slide.bullets ?? [])
    .map((item) => item.trim())
    .filter(Boolean);
  const payload = [slide.title.trim(), ...bullets].filter(Boolean);

  type ShapeHit = {
    start: number;
    end: number;
    xml: string;
    capacity: number;
    area: number;
  };

  const shapes: ShapeHit[] = [];
  for (const match of slideXml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
    const xml = match[0]!;
    const start = match.index ?? 0;
    const texts = [...xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((m) =>
      decodeXml(m[1] ?? "").trim(),
    );
    // Include chrome-labeled shapes so we can clear source leftovers on mashup fills.
    const hasAnyText = texts.some((t) => Boolean(t));
    if (!hasAnyText) continue;
    const slot = estimateShapeCapacity(xml);
    const hasContent = texts.some((t) => t && !isPptxChromeText(t));
    shapes.push({
      start,
      end: start + xml.length,
      xml,
      capacity: slot.capacity,
      // Prefer real content boxes for payload; chrome-only shapes still clearable.
      area: hasContent ? slot.area : Math.max(1, Math.floor(slot.area * 0.15)),
    });
  }

  if (shapes.length === 0) {
    // Fallback: previous run-order fill with truncation only.
    const matches = [...slideXml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)];
    if (matches.length === 0 || payload.length === 0) return slideXml;
    let payloadIndex = 0;
    let cursor = 0;
    let out = "";
    for (const match of matches) {
      const start = match.index ?? 0;
      out += slideXml.slice(cursor, start);
      const raw = decodeXml(match[1] ?? "").trim();
      if (raw && payloadIndex < payload.length) {
        out += `<a:t>${encodeXml(fitTextToCapacity(payload[payloadIndex]!, 96))}</a:t>`;
        payloadIndex += 1;
      } else if (raw) {
        out += "<a:t></a:t>";
      } else {
        out += match[0]!;
      }
      cursor = start + match[0]!.length;
    }
    return out + slideXml.slice(cursor);
  }

  // Largest content shapes get title/bullets; all other text shapes cleared (incl. chrome).
  const order = shapes
    .map((shape, index) => ({ shape, index }))
    .sort((a, b) => b.shape.area - a.shape.area || b.shape.capacity - a.shape.capacity);

  const assignment = new Map<number, string | null>();
  for (let i = 0; i < order.length; i++) {
    assignment.set(order[i]!.index, payload[i] ?? null);
  }

  let out = "";
  let cursor = 0;
  const sorted = [...shapes].sort((a, b) => a.start - b.start);
  for (const shape of sorted) {
    const index = shapes.indexOf(shape);
    out += slideXml.slice(cursor, shape.start);
    out += fillShapeWithText(shape.xml, assignment.get(index) ?? null, {
      clearChrome: true,
    });
    cursor = shape.end;
  }
  out += slideXml.slice(cursor);
  return out;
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

function presentationXml(slideCount: number, sourcePresentation?: string): string {
  const ids = Array.from({ length: slideCount }, (_, index) => {
    const id = 256 + index;
    // rId1 is slideMaster; slides start at rId2
    return `    <p:sldId id="${id}" r:id="rId${index + 2}"/>`;
  }).join("\n");
  const sldSz =
    sourcePresentation?.match(/<p:sldSz\b[^/]*\/>/)?.[0] ??
    `<p:sldSz cx="12192000" cy="6858000"/>`;
  const notesSz =
    sourcePresentation?.match(/<p:notesSz\b[^/]*\/>/)?.[0] ??
    `<p:notesSz cx="6858000" cy="9144000"/>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldIdLst>
${ids}
  </p:sldIdLst>
  ${sldSz}
  ${notesSz}
</p:presentation>`;
}

const OVERRIDE_TYPES: Array<{ prefix: string; type: string }> = [
  {
    prefix: "/ppt/slideLayouts/",
    type: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
  },
  {
    prefix: "/ppt/slideMasters/",
    type: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
  },
  {
    prefix: "/ppt/theme/",
    type: "application/vnd.openxmlformats-officedocument.theme+xml",
  },
  {
    prefix: "/ppt/charts/",
    type: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
  },
  {
    prefix: "/ppt/notesMasters/",
    type: "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
  },
];

function contentTypes(slideCount: number, partNames: string[]): string {
  const seen = new Set<string>();
  const overrides: string[] = [
    `  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`,
  ];
  for (let index = 0; index < slideCount; index++) {
    overrides.push(
      `  <Override PartName="/ppt/slides/slide${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    );
  }
  for (const part of partNames) {
    if (!part.startsWith("/") || seen.has(part)) continue;
    const match = OVERRIDE_TYPES.find((entry) => part.startsWith(entry.prefix));
    if (!match) continue;
    if (part.endsWith(".rels")) continue;
    seen.add(part);
    overrides.push(
      `  <Override PartName="${part}" ContentType="${match.type}"/>`,
    );
  }
  // Always register the primary theme even if listing was incomplete.
  if (![...seen].some((part) => part.startsWith("/ppt/theme/"))) {
    overrides.push(
      `  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
    );
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.presentationml.printerSettings"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Default Extension="wmf" ContentType="image/x-wmf"/>
${overrides.join("\n")}
</Types>`;
}

/**
 * Build a deck by cloning slide shells from a reference .pptx and filling
 * new titles/bullets — the ppt-master "edit native PPTX" path for layout samples.
 */
export async function buildPptxFromReference(
  slides: ReferenceFillSlide[],
  referenceBytes: ArrayBuffer | Uint8Array,
  options?: BuildFromReferenceOptions,
): Promise<Uint8Array> {
  if (slides.length === 0) {
    throw new Error("At least one slide is required");
  }
  const source = await JSZip.loadAsync(referenceBytes);
  const sourceSlides = listSlidePaths(source);
  if (sourceSlides.length === 0) {
    throw new Error("Reference PPTX has no slides");
  }

  const prototypeIndices = resolvePrototypeIndices(
    slides,
    sourceSlides.length,
    options,
  );

  const out = new JSZip();
  out.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  );

  const themeXml =
    (await source.file("ppt/theme/theme1.xml")?.async("string")) ?? "";
  const themeColors = parseThemeSchemeColors(themeXml);

  // Copy theme + masters/layouts so cloned slides keep visual chrome + colors.
  const copyPrefixes = [
    "ppt/theme/",
    "ppt/slideMasters/",
    "ppt/slideLayouts/",
    "ppt/media/",
    "ppt/embeddings/",
    "ppt/charts/",
    "ppt/diagrams/",
    "ppt/notesMasters/",
  ];
  const copyExact = new Set([
    "ppt/presProps.xml",
    "ppt/viewProps.xml",
    "ppt/tableStyles.xml",
  ]);
  for (const [name, file] of Object.entries(source.files)) {
    if (file.dir) continue;
    if (
      copyExact.has(name) ||
      copyPrefixes.some((prefix) => name.startsWith(prefix))
    ) {
      // Bake masters/layouts to concrete srgb so palette cannot fall back to black.
      if (
        (name.startsWith("ppt/slideMasters/") ||
          name.startsWith("ppt/slideLayouts/")) &&
        name.endsWith(".xml") &&
        !name.includes("_rels")
      ) {
        const xml = await file.async("string");
        out.file(name, bakeThemeColors(xml, themeColors));
      } else {
        out.file(name, await file.async("uint8array"));
      }
    }
  }

  const mediaNeeded = new Set<string>();

  for (let index = 0; index < slides.length; index++) {
    const sourcePath = sourceSlides[prototypeIndices[index]!]!;
    const sourceXml = await source.file(sourcePath)?.async("string");
    if (!sourceXml) {
      throw new Error(`Missing ${sourcePath} in reference PPTX`);
    }
    const filled = bakeThemeColors(
      fillSlideXml(sourceXml, slides[index]!),
      themeColors,
    );
    const outSlidePath = `ppt/slides/slide${index + 1}.xml`;
    out.file(outSlidePath, filled);

    const relsPath = sourcePath.replace(
      /^ppt\/slides\/(slide\d+\.xml)$/i,
      "ppt/slides/_rels/$1.rels",
    );
    const relsXml = await source.file(relsPath)?.async("string");
    if (relsXml) {
      out.file(
        `ppt/slides/_rels/slide${index + 1}.xml.rels`,
        relsXml,
      );
      for (const match of relsXml.matchAll(/Target="([^"]+)"/g)) {
        const target = match[1]!;
        if (target.startsWith("../media/")) {
          mediaNeeded.add(`ppt/media/${target.slice("../media/".length)}`);
        }
        if (target.startsWith("../charts/")) {
          const chart = `ppt/charts/${target.slice("../charts/".length)}`;
          mediaNeeded.add(chart);
        }
        if (target.startsWith("../embeddings/")) {
          mediaNeeded.add(
            `ppt/embeddings/${target.slice("../embeddings/".length)}`,
          );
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

  // Ensure referenced media exists (already copied wholesale above).
  for (const mediaPath of mediaNeeded) {
    if (!out.file(mediaPath) && source.file(mediaPath)) {
      out.file(mediaPath, await source.file(mediaPath)!.async("uint8array"));
    }
  }

  const sourcePresentation = await source
    .file("ppt/presentation.xml")
    ?.async("string");

  // Register masters/layouts/themes — missing these makes scheme colors (dk1)
  // fall back to Office defaults (black text on dark drafting sheets).
  const partNames = Object.keys(out.files)
    .filter((name) => !out.files[name]?.dir && name.endsWith(".xml"))
    .map((name) => `/${name}`);
  out.file("[Content_Types].xml", contentTypes(slides.length, partNames));
  out.file(
    "ppt/presentation.xml",
    presentationXml(slides.length, sourcePresentation),
  );
  out.file("ppt/_rels/presentation.xml.rels", presentationRels(slides.length));

  // If theme was missing from source copy, leave as-is (should exist for gallery decks).
  if (!out.file("ppt/theme/theme1.xml")) {
    const theme = await source.file("ppt/theme/theme1.xml")?.async("uint8array");
    if (theme) out.file("ppt/theme/theme1.xml", theme);
  }

  return out.generateAsync({ type: "uint8array" });
}
