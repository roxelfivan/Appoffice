import JSZip from "jszip";
import type { SlideSpec } from "@apeoffice/shared";

export type OpenedPptx = {
  fileName: string;
  slideCount: number;
  slideTitles: string[];
  slides: SlideSpec[];
  zip: JSZip;
};

function decodeXml(text: string): string {
  return text
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");
}

function extractTexts(slideXml: string): string[] {
  const matches = [...slideXml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)];
  return matches
    .map((match) => decodeXml(match[1] ?? "").trim())
    .filter(Boolean);
}

function slideFromTexts(id: string, texts: string[]): SlideSpec {
  const title = texts[0] ?? "Untitled slide";
  const bullets = texts.slice(1);
  return { id, title, bullets };
}

/** Open a pptx and extract slide titles + body text for the GUI stage. */
export async function openPptx(
  bytes: ArrayBuffer | Uint8Array,
  fileName = "deck.pptx",
): Promise<OpenedPptx> {
  const zip = await JSZip.loadAsync(bytes);
  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)/i)?.[1] ?? 0);
      const nb = Number(b.match(/slide(\d+)/i)?.[1] ?? 0);
      return na - nb;
    });

  const slides: SlideSpec[] = [];
  for (let index = 0; index < slideFiles.length; index++) {
    const file = slideFiles[index]!;
    const xml = await zip.file(file)?.async("string");
    const texts = xml ? extractTexts(xml) : [];
    slides.push(slideFromTexts(`s${index + 1}`, texts));
  }

  return {
    fileName,
    slideCount: slides.length,
    slideTitles: slides.map((slide) => slide.title),
    slides,
    zip,
  };
}

export async function listSlides(opened: OpenedPptx): Promise<string[]> {
  return opened.slideTitles;
}
