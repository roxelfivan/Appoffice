/**
 * Local PPTX reference bank downloaded from
 * https://hugohe3.github.io/ppt-master-examples/
 *
 * Preview/layout resolution follows the gallery viewer: slide roles +
 * descriptions come from examples/examples.json (see viewer.html), not from
 * the first text run inside the .pptx.
 */
import {
  PPT_MASTER_EXAMPLES,
  PPT_MASTER_GALLERY_URL,
  PPT_MASTER_STYLE_MAP,
  type PptMasterExample,
} from "./ppt-master-examples.js";
import { gallerySlidesForExample } from "./ppt-master-example-slides.js";
import { isDeckThemeId, type DeckThemeId, type SlideSpec } from "./deck.js";

export const PPT_FILE_TEMPLATE_DIR = "ppt_template";

export type PptFileTemplate = {
  id: string;
  fileName: string;
  title: string;
  style: string;
  styleName: string;
  color: string;
  tags: string[];
  hasThumb: boolean;
  themeId: DeckThemeId;
  galleryUrl: string;
};

function exampleForId(id: string): PptMasterExample | undefined {
  return PPT_MASTER_EXAMPLES.find((item) => item.id === id);
}

/** Map a gallery example's style name / tags onto an apeoffice theme. */
export function themeIdForPptFileTemplate(
  example: Pick<PptMasterExample, "styleName" | "tags" | "title">,
): DeckThemeId {
  const hay =
    `${example.styleName} ${example.tags.join(" ")} ${example.title}`.toLowerCase();
  for (const entry of PPT_MASTER_STYLE_MAP) {
    if (entry.keys.some((key) => hay.includes(key.toLowerCase()))) {
      if (isDeckThemeId(entry.themeId)) return entry.themeId;
    }
  }
  return "general";
}

export function buildPptFileTemplate(
  id: string,
  options?: { hasThumb?: boolean; fileName?: string },
): PptFileTemplate {
  const example = exampleForId(id);
  const title = example?.title ?? id;
  const styleName = example?.styleName ?? "Gallery template";
  const tags = example?.tags ?? [];
  const style = example?.style ?? "design";
  const color = example?.color ?? "1F2A37";
  return {
    id,
    fileName: options?.fileName ?? `${id}.pptx`,
    title,
    style,
    styleName,
    color,
    tags,
    hasThumb: Boolean(options?.hasThumb),
    themeId: themeIdForPptFileTemplate({
      styleName,
      tags,
      title,
    }),
    galleryUrl: `${PPT_MASTER_GALLERY_URL}viewer.html?project=${encodeURIComponent(id)}`,
  };
}

/** Catalog entries for every known gallery example (files may or may not be on disk). */
export function listPptFileTemplateCatalog(): PptFileTemplate[] {
  return PPT_MASTER_EXAMPLES.map((example) =>
    buildPptFileTemplate(example.id, { hasThumb: true }),
  );
}

export function findPptFileTemplate(id: string | null | undefined): PptFileTemplate | null {
  if (!id) return null;
  const example = exampleForId(id);
  if (!example) return null;
  return buildPptFileTemplate(example.id, { hasThumb: true });
}

export type PptReferenceSlide = {
  title: string;
  bullets?: string[];
  /** Gallery role slug from examples.json (`cover`, `timeline`, …). */
  role?: string;
};

export type PptReferenceTemplate = {
  id: string;
  title: string;
  styleName: string;
  tags: string[];
  themeId: DeckThemeId;
  /** Slide titles sampled from the reference .pptx preview. */
  slideTitles?: string[];
  /** Full reference pages (titles + bullets) used to mirror layout rhythm. */
  slides?: PptReferenceSlide[];
};

/**
 * Resolve reference slides the same way viewer.html does: prefer
 * examples.json role + desc, then enrich bullets from opened PPTX text.
 */
export function resolveGalleryReferenceSlides(
  templateId: string,
  opened?: SlideSpec[],
): SlideSpec[] {
  const gallery = gallerySlidesForExample(templateId);
  if (!gallery?.length) {
    return (opened ?? []).map((slide, index) => ({
      id: slide.id || `s${index + 1}`,
      title: slide.title,
      bullets: slide.bullets ? [...slide.bullets] : [],
    }));
  }

  return gallery.map((page, index) => {
    const fromPptx = opened?.[index];
    const body = meaningfulPptxBullets(fromPptx);
    return {
      id: fromPptx?.id ?? `s${index + 1}`,
      title: page.title || page.role || fromPptx?.title || `Slide ${index + 1}`,
      bullets: body.length > 0 ? body : page.role ? [page.role] : [],
      notes: page.role ? `galleryRole:${page.role}` : undefined,
    };
  });
}

function meaningfulPptxBullets(slide: SlideSpec | undefined): string[] {
  if (!slide) return [];
  const texts = [slide.title, ...(slide.bullets ?? [])]
    .map((text) => text.trim())
    .filter(Boolean)
    .filter((text) => !isPptxChromeText(text));
  // Drop the first remaining line if it duplicates a short section label already
  // used as the gallery title; keep density cues for layout inference.
  return texts.slice(0, 12);
}

/** Decorative chrome common in ppt-master exports (not the real slide title). */
export function isPptxChromeText(text: string): boolean {
  const value = text.trim();
  if (!value) return true;
  if (/^PAGE\s*\d+$/i.test(value)) return true;
  if (/^SHEET\s*\d+/i.test(value)) return true;
  if (/^\d+\s*B$/i.test(value)) return true;
  if (/^(B-TREE|ONE FILE|WAL|VDBE)$/i.test(value)) return true;
  if (value.length <= 2 && !/\p{Script=Han}/u.test(value)) return true;
  return false;
}

export function toPptReferenceTemplate(
  template: PptFileTemplate,
  slides?: Array<PptReferenceSlide | SlideSpec>,
): PptReferenceTemplate {
  const gallery = gallerySlidesForExample(template.id);
  const pages = (slides ?? []).map((slide, index) => {
    const notes = "notes" in slide ? slide.notes : undefined;
    const fromNotes =
      typeof notes === "string" && notes.startsWith("galleryRole:")
        ? notes.slice("galleryRole:".length)
        : undefined;
    const explicitRole = "role" in slide ? slide.role : undefined;
    return {
      title: slide.title,
      bullets: slide.bullets ? [...slide.bullets] : [],
      role: explicitRole || fromNotes || gallery?.[index]?.role,
    };
  });
  return {
    id: template.id,
    title: template.title,
    styleName: template.styleName,
    tags: template.tags,
    themeId: template.themeId,
    slideTitles: pages.map((slide) => slide.title).slice(0, 24),
    slides: pages,
  };
}
