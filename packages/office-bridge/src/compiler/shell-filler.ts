import JSZip from "jszip";
import {
  DISTILLED_169_SHELLS,
  type DeckStyleTokens,
  type DistilledEditorialShell,
  type DistilledShellSlotRole,
  type SlideComponent,
} from "@apeoffice/shared";
import { brandSchemeColors, looksLikeCompleteZip, recolorSlideToBrand } from "../gallery-pptx.js";
import { bakeThemeColors, fitTextToCapacity } from "../reference-pptx.js";
import { displayCharUnits, escapeXml } from "./xml-primitives.js";

function slotValuesForComponent(
  component: SlideComponent,
  slideIndex: number,
): Partial<Record<DistilledShellSlotRole, string>> {
  switch (component.type) {
    case "cover":
      return {
        title: component.title,
        subtitle: component.subtitle ?? "",
        kicker: component.kicker ?? "",
      };
    case "section":
      return {
        number: component.number ?? String(slideIndex + 1).padStart(2, "0"),
        title: component.title,
        lead: component.lead ?? "",
        subtitle: component.lead ?? "",
      };
    case "statement":
      return {
        statement: component.statement,
        title: component.statement,
        support: component.support ?? "",
        subtitle: component.support ?? "",
        kicker: component.kicker ?? "",
      };
    case "quote":
      return {
        quote: component.quote,
        title: component.quote,
        attribution: component.attribution ?? "",
        kicker: component.kicker ?? "",
      };
    case "closing":
      return {
        title: component.title,
        cta: component.cta ?? "",
        subtitle: component.cta ?? "",
        contact: (component.points ?? []).join(" · "),
      };
    case "split_media":
      return {
        title: component.title,
        body: component.points.join("\n"),
        subtitle: component.caption ?? "",
      };
    default:
      return {};
  }
}

export function pickEditorialShell(
  component: SlideComponent,
  theme: DeckStyleTokens,
  availableTemplateIds: Set<string>,
  hasUserImage: boolean,
  usedShellIds: Set<string>,
): DistilledEditorialShell | null {
  if (
    component.type !== "cover" &&
    component.type !== "section" &&
    component.type !== "statement" &&
    component.type !== "quote" &&
    component.type !== "closing" &&
    component.type !== "split_media"
  ) {
    return null;
  }

  const candidates = DISTILLED_169_SHELLS.filter(
    (s) =>
      s.componentType === component.type &&
      availableTemplateIds.has(s.templateId),
  );
  if (candidates.length === 0) return null;

  let best: DistilledEditorialShell | null = null;
  let bestScore = Number.POSITIVE_INFINITY;

  for (const shell of candidates) {
    let score = 0;
    if (!shell.hasCarrierSlots) score += 2;
    if (shell.tone !== theme.tone) score += 1.5;
    if (hasUserImage && shell.pictureSlots.length === 0) score += 2;
    if (!hasUserImage && shell.pictureSlots.length > 0 && component.type !== "split_media") {
      score += 0.5;
    }
    if (usedShellIds.has(shell.id)) score += 3;
    if (score < bestScore) {
      bestScore = score;
      best = shell;
    }
  }
  return best;
}

function replaceTextRunsInShape(
  shapeXml: string,
  text: string | null,
  maxChars: number,
): string {
  // Ensure overflow is clipped safely inside the shell box
  let nextXml = shapeXml.replace(/<a:bodyPr\b([^>]*)\/?>/g, (full, attrs: string) => {
    let updated = attrs;
    if (!/\bvertOverflow=/.test(updated)) updated += ` vertOverflow="clip"`;
    if (!/\bhorzOverflow=/.test(updated)) updated += ` horzOverflow="clip"`;
    if (!/\bwrap=/.test(updated)) updated += ` wrap="square"`;
    return full.endsWith("/>") ? `<a:bodyPr${updated}/>` : `<a:bodyPr${updated}>`;
  });

  if (text && displayCharUnits(text) > maxChars * 1.15) {
    nextXml = nextXml.replace(/\bsz="(\d+)"/g, (_, raw: string) => {
      const shrunk = Math.max(900, Math.round(Number(raw) * 0.78));
      return `sz="${shrunk}"`;
    });
  }

  const safeText = text ? fitTextToCapacity(text, Math.max(12, Math.round(maxChars * 1.45))) : "";
  let placed = false;
  return nextXml.replace(/<a:t>([\s\S]*?)<\/a:t>/g, () => {
    if (!text) return "<a:t></a:t>";
    if (!placed) {
      placed = true;
      return `<a:t>${escapeXml(safeText)}</a:t>`;
    }
    return "<a:t></a:t>";
  });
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

export async function tryBuildEditorialShellSlide(params: {
  shell: DistilledEditorialShell;
  component: SlideComponent;
  slideIndex: number;
  theme: DeckStyleTokens;
  loadTemplateBytes: (templateId: string) => Promise<Uint8Array | ArrayBuffer | null>;
  zipCache: Map<string, JSZip>;
  userImage?: { fileName: string; bytes: Uint8Array };
}): Promise<{
  slideXml: string;
  relsXml: string;
  mediaParts: Map<string, Uint8Array>;
} | null> {
  const { shell, component, slideIndex, theme, loadTemplateBytes, zipCache, userImage } = params;
  let zip = zipCache.get(shell.templateId);
  if (!zip) {
    const raw = await loadTemplateBytes(shell.templateId);
    if (!looksLikeCompleteZip(raw)) return null;
    zip = await JSZip.loadAsync(raw!);
    zipCache.set(shell.templateId, zip);
  }

  const paths = listSlidePaths(zip);
  const slidePath = paths[shell.slideIndex];
  if (!slidePath) return null;
  let xml = await zip.file(slidePath)?.async("string");
  if (!xml) return null;

  const values = slotValuesForComponent(component, slideIndex);
  const slotByIndex = new Map(shell.slots.map((s) => [s.shapeIndex, s]));
  const clearSet = new Set(shell.clearShapeIndexes);

  // Rewrite <p:sp> blocks by exact shapeIndex (never guessing by area)
  let spIdx = 0;
  xml = xml.replace(/<p:sp\b[\s\S]*?<\/p:sp>/g, (spXml) => {
    const current = spIdx++;
    const slot = slotByIndex.get(current);
    if (slot) {
      const val = values[slot.role] ?? "";
      return replaceTextRunsInShape(spXml, val || null, slot.maxChars);
    }
    if (clearSet.has(current)) {
      return replaceTextRunsInShape(spXml, null, 10);
    }
    return spXml;
  });

  // Recolor shell cleanly onto active brand theme
  const brandColors = brandSchemeColors(theme);
  xml = bakeThemeColors(xml, brandColors);
  xml = recolorSlideToBrand(xml, theme);

  // Collect media & relationships
  const relsPath = slidePath.replace(
    /^ppt\/slides\/(slide\d+\.xml)$/i,
    "ppt/slides/_rels/$1.rels",
  );
  const sourceRels = (await zip.file(relsPath)?.async("string")) ?? "";
  const mediaParts = new Map<string, Uint8Array>();
  const prefix = shell.templateId.replace(/[^a-zA-Z0-9_-]+/g, "_").slice(0, 60);

  let replacedEmbedId: string | null = shell.pictureSlots[0]?.embed || null;
  let relsOut = sourceRels;

  if (relsOut) {
    const mediaTasks: Array<{ src: string; dest: string }> = [];
    relsOut = relsOut.replace(/Target="([^"]+)"/g, (full, target: string) => {
      if (target.includes("slideLayout")) {
        return `Target="../slideLayouts/slideLayout1.xml"`;
      }
      if (target.startsWith("../media/")) {
        const base = target.slice("../media/".length);
        const destBase = `${prefix}__${base}`;
        mediaTasks.push({ src: `ppt/media/${base}`, dest: `ppt/media/${destBase}` });
        return `Target="../media/${destBase}"`;
      }
      if (target.includes("notesSlide") || target.includes("tags/") || target.includes("charts/") || target.includes("embeddings/")) {
        return full.replace(/Target="[^"]+"/, 'Target=""');
      }
      return full;
    });
    relsOut = relsOut.replace(/<Relationship\b[^>]*Target=""[^>]*\/>\s*/g, "");
    if (!/slideLayout/i.test(relsOut)) {
      relsOut = relsOut.replace(
        /<\/Relationships>/,
        `  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>\n</Relationships>`,
      );
    }

    for (const task of mediaTasks) {
      const data = await zip.file(task.src)?.async("uint8array");
      if (data) mediaParts.set(task.dest, data);
    }
  } else {
    relsOut = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`;
  }

  // If user attached a photo and shell has a picture slot, swap the image bytes cleanly!
  if (userImage && replacedEmbedId) {
    const userMediaPath = `ppt/media/${userImage.fileName}`;
    mediaParts.set(userMediaPath, userImage.bytes);
    const rIdPattern = new RegExp(
      `(<Relationship\\b[^>]*Id="${replacedEmbedId}"[^>]*Target=")[^"]+(")`,
    );
    if (rIdPattern.test(relsOut)) {
      relsOut = relsOut.replace(rIdPattern, `$1../media/${userImage.fileName}$2`);
    } else {
      relsOut = relsOut.replace(
        /<\/Relationships>/,
        `  <Relationship Id="${replacedEmbedId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${userImage.fileName}"/>\n</Relationships>`,
      );
    }
  }

  return { slideXml: xml, relsXml: relsOut, mediaParts };
}
