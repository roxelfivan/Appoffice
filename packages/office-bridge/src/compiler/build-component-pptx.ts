import JSZip from "jszip";
import {
  imageExtensionForMime,
  resolveDeckTheme,
  type DeckStyleTokens,
  type DeckThemeId,
  type SlideComponent,
} from "@apeoffice/shared";
import { asImageBytes, readImagePixelSize } from "../image-size.js";
import type { GalleryBytesLoader } from "../gallery-pptx.js";
import { renderComponentToSlideXml } from "./components.js";
import { pickEditorialShell, tryBuildEditorialShellSlide } from "./shell-filler.js";
import { cleanHex } from "./color.js";
import { escapeXml, SLIDE_H, SLIDE_W } from "./xml-primitives.js";

export type CompiledSlideImage = {
  fileName: string;
  mime: string;
  bytes: Uint8Array;
};

export type CompiledSlideInput = {
  component: SlideComponent;
  image?: CompiledSlideImage;
};

export type BuildComponentPptxOptions = {
  themeId?: DeckThemeId;
  style?: Partial<DeckStyleTokens>;
  locale?: string;
  /** Optional 16:9 gallery template ids on disk for editorial shells. */
  availableTemplateIds?: string[];
  loadTemplateBytes?: GalleryBytesLoader;
  /** When false, renders all slides via pure DrawingML component renderers. */
  useEditorialShells?: boolean;
};

function themeXml(theme: DeckStyleTokens): string {
  const a = theme.accents;
  const h = (v: string) => cleanHex(v);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXml(theme.name)}">
  <a:themeElements>
    <a:clrScheme name="${escapeXml(theme.name)}">
      <a:dk1><a:sysClr val="windowText" lastClr="${h(theme.text)}"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="${h(theme.surface)}"/></a:lt1>
      <a:dk2><a:srgbClr val="${h(theme.text)}"/></a:dk2>
      <a:lt2><a:srgbClr val="${h(theme.background)}"/></a:lt2>
      <a:accent1><a:srgbClr val="${h(a[0] ?? theme.primary)}"/></a:accent1>
      <a:accent2><a:srgbClr val="${h(a[1] ?? theme.secondary)}"/></a:accent2>
      <a:accent3><a:srgbClr val="${h(a[2] ?? theme.accent)}"/></a:accent3>
      <a:accent4><a:srgbClr val="${h(a[3] ?? theme.primary)}"/></a:accent4>
      <a:accent5><a:srgbClr val="${h(a[4] ?? theme.secondary)}"/></a:accent5>
      <a:accent6><a:srgbClr val="${h(a[5] ?? theme.accent)}"/></a:accent6>
      <a:hlink><a:srgbClr val="${h(theme.primary)}"/></a:hlink>
      <a:folHlink><a:srgbClr val="${h(theme.secondary)}"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="${escapeXml(theme.name)}">
      <a:majorFont><a:latin typeface="${escapeXml(theme.fontFamily)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="${escapeXml(theme.fontFamily)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="${escapeXml(theme.name)}">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:ln>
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

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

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

function presentationXml(slideCount: number): string {
  const sldIdLst = Array.from({ length: slideCount }, (_, i) => {
    return `<p:sldId id="${256 + i + 1}" r:id="rId${i + 1}"/>`;
  }).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId100"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;
}

function presentationRels(slideCount: number): string {
  const slideRels = Array.from({ length: slideCount }, (_, i) => {
    return `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`;
  }).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slideRels}
  <Relationship Id="rId100" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId101" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>`;
}

function contentTypes(slideCount: number): string {
  const overrides = Array.from({ length: slideCount }, (_, i) => {
    return `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
  }).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  ${overrides}
</Types>`;
}

function slideRelsXml(imageFileName?: string): string {
  const imgRel = imageFileName
    ? `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${imageFileName}"/>`
    : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  ${imgRel}
</Relationships>`;
}

/**
 * Compile typed SlideComponents into a valid, natively editable 16:9 .pptx deck:
 * - Data-driven slides (charts, tables, timelines, processes, matrices, KPIs, cards)
 *   compile via deterministic DrawingML vector renderers.
 * - Editorial slides (cover, section, statement, quote, closing, split_media)
 *   optionally clone slotted 16:9 ppt-master shells when available, falling back
 *   cleanly to DrawingML component renderers.
 */
export async function buildComponentPptx(
  slides: CompiledSlideInput[],
  options: BuildComponentPptxOptions = {},
): Promise<Uint8Array> {
  if (slides.length === 0) {
    throw new Error("At least one slide is required");
  }

  const locale = options.locale ?? "en";
  const isZh = locale.toLowerCase().startsWith("zh");
  const lang = isZh ? "zh-Hant" : "en-US";
  const baseTheme = resolveDeckTheme(options.themeId, options.style);
  const theme: DeckStyleTokens = {
    ...baseTheme,
    fontFamily: isZh ? "Microsoft JhengHei" : baseTheme.fontFamily,
  };

  const availableIds = new Set(
    (options.availableTemplateIds ?? [])
      .map((id) => id.replace(/\.pptx$/i, ""))
      .filter((id) => id.startsWith("ppt169_")),
  );
  const canUseShells =
    options.useEditorialShells !== false &&
    availableIds.size > 0 &&
    Boolean(options.loadTemplateBytes);

  const zipCache = new Map<string, JSZip>();
  const usedShellIds = new Set<string>();

  const out = new JSZip();
  out.file("[Content_Types].xml", contentTypes(slides.length));
  out.file("_rels/.rels", ROOT_RELS);
  out.file("ppt/presentation.xml", presentationXml(slides.length));
  out.file("ppt/_rels/presentation.xml.rels", presentationRels(slides.length));
  out.file("ppt/theme/theme1.xml", themeXml(theme));
  out.file("ppt/slideLayouts/slideLayout1.xml", BLANK_LAYOUT);
  out.file("ppt/slideLayouts/_rels/slideLayout1.xml.rels", BLANK_LAYOUT_RELS);
  out.file("ppt/slideMasters/slideMaster1.xml", BLANK_MASTER);
  out.file("ppt/slideMasters/_rels/slideMaster1.xml.rels", BLANK_MASTER_RELS);

  for (let i = 0; i < slides.length; i++) {
    const item = slides[i]!;
    const rawImg = item.image;
    let safeImageName: string | undefined;
    if (rawImg) {
      const ext = imageExtensionForMime(rawImg.mime);
      const base =
        rawImg.fileName.replace(/[^A-Za-z0-9._-]+/g, "_") || `img_${i + 1}`;
      safeImageName = base.toLowerCase().endsWith(`.${ext}`)
        ? `s${i + 1}_${base}`
        : `s${i + 1}_${base}.${ext}`;
    }

    // Try slotted 16:9 editorial shell if applicable
    if (canUseShells && options.loadTemplateBytes) {
      const shell = pickEditorialShell(
        item.component,
        theme,
        availableIds,
        Boolean(rawImg),
        usedShellIds,
      );
      if (shell && (!rawImg || shell.pictureSlots.length > 0)) {
        const builtShell = await tryBuildEditorialShellSlide({
          shell,
          component: item.component,
          slideIndex: i,
          theme,
          loadTemplateBytes: options.loadTemplateBytes,
          zipCache,
          userImage:
            rawImg && safeImageName
              ? { fileName: safeImageName, bytes: rawImg.bytes }
              : undefined,
        });
        if (builtShell) {
          usedShellIds.add(shell.id);
          out.file(`ppt/slides/slide${i + 1}.xml`, builtShell.slideXml);
          out.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, builtShell.relsXml);
          for (const [mediaPath, data] of builtShell.mediaParts) {
            if (!out.file(mediaPath)) {
              out.file(mediaPath, data);
            }
          }
          continue;
        }
      }
    }

    // Deterministic DrawingML component compilation
    let renderImage:
      | { rId: string; width?: number; height?: number }
      | undefined;
    if (rawImg && safeImageName) {
      out.file(`ppt/media/${safeImageName}`, rawImg.bytes);
      const imgBytes = asImageBytes(rawImg.bytes);
      const dims = imgBytes ? readImagePixelSize(imgBytes) : undefined;
      renderImage = {
        rId: "rId2",
        width: dims?.width,
        height: dims?.height,
      };
    }

    const slideXml = renderComponentToSlideXml(item.component, {
      theme,
      slideIndex: i,
      totalSlides: slides.length,
      lang,
      image: renderImage,
    });
    out.file(`ppt/slides/slide${i + 1}.xml`, slideXml);
    out.file(
      `ppt/slides/_rels/slide${i + 1}.xml.rels`,
      slideRelsXml(safeImageName),
    );
  }

  return out.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
