import JSZip from "jszip";
import {
  assignSlideLayouts,
  imageExtensionForMime,
  layoutSupportsUserImage,
  resolveDeckTheme,
  type DeckStyleTokens,
  type DeckThemeId,
  type SlideLayoutId,
} from "@apeoffice/shared";
import { asImageBytes, containBox, readImagePixelSize } from "./image-size.js";
import {
  createIllustrationPng,
  type IllustrationMotif,
} from "./png.js";

export type SlideImage = {
  fileName: string;
  mime: string;
  bytes: Uint8Array;
};

export type MinimalSlide = {
  title: string;
  bullets?: string[];
  layoutId?: SlideLayoutId;
  /** User or web photo; preferred over geometric illustrations. */
  image?: SlideImage;
};

export type BuildPptxOptions = {
  themeId?: DeckThemeId;
  style?: Partial<DeckStyleTokens>;
  /** BCP-47-ish locale for text language + CJK fonts. */
  locale?: string;
  /** Embed free local geometric PNG illustrations (default true). */
  illustrations?: boolean;
};

/** Widescreen 16:9 (13.333" × 7.5"). */
const SLIDE_W = 12192000;
const SLIDE_H = 6858000;
const MARGIN = 685800; // 0.75"
const GUTTER = 342900; // 0.375"
const TITLE_Y = 411480;
const TITLE_H = 822960;
const BODY_Y = 1371600;
const BODY_H = SLIDE_H - BODY_Y - MARGIN;
const MIN_ROW = 457200;
const INSET = 171450;

function fitBox(
  x: number,
  y: number,
  w: number,
  h: number,
): [number, number, number, number] {
  let nx = Math.round(x);
  let ny = Math.round(y);
  let nw = Math.round(w);
  let nh = Math.round(h);
  if (nw < 0) {
    nx += nw;
    nw = -nw;
  }
  if (nh < 0) {
    ny += nh;
    nh = -nh;
  }
  if (nx < 0) {
    nw += nx;
    nx = 0;
  }
  if (ny < 0) {
    nh += ny;
    ny = 0;
  }
  if (nx + nw > SLIDE_W) nw = SLIDE_W - nx;
  if (ny + nh > SLIDE_H) nh = SLIDE_H - ny;
  return [nx, ny, Math.max(0, nw), Math.max(0, nh)];
}

/** Right edge of the text column when a library photo sits on the side. */
const PHOTO_COL_X = 7772400;

function colSlots(
  count: number,
  margin = MARGIN,
  gap = GUTTER,
  right = SLIDE_W - margin,
): Array<{ x: number; w: number }> {
  const n = Math.max(1, count);
  const w = (right - margin - gap * (n - 1)) / n;
  return Array.from({ length: n }, (_, i) => ({
    x: margin + i * (w + gap),
    w,
  }));
}

function stackSlots(
  count: number,
  y = BODY_Y,
  totalH = BODY_H,
  gap = GUTTER,
  maxN = 6,
): Array<{ y: number; h: number }> {
  let n = Math.max(1, Math.min(count, maxN));
  while (n > 1 && (totalH - gap * (n - 1)) / n < MIN_ROW) n -= 1;
  const h = (totalH - gap * (n - 1)) / n;
  return Array.from({ length: n }, (_, i) => ({
    y: y + i * (h + gap),
    h,
  }));
}

function gridSlots(
  count: number,
  y = BODY_Y,
  totalH = BODY_H,
  right = SLIDE_W - MARGIN,
): Array<{ x: number; y: number; w: number; h: number }> {
  const n = Math.max(1, Math.min(count, 4));
  const cols = n >= 4 ? 2 : n;
  const rows = n >= 4 ? 2 : 1;
  const shown = Math.min(n, cols * rows);
  const colW = (right - MARGIN - GUTTER * (cols - 1)) / cols;
  const rowH = (totalH - GUTTER * (rows - 1)) / rows;
  return Array.from({ length: shown }, (_, i) => {
    const c = i % cols;
    const r = Math.floor(i / cols);
    return {
      x: MARGIN + c * (colW + GUTTER),
      y: y + r * (rowH + GUTTER),
      w: colW,
      h: rowH,
    };
  });
}

function textRight(hasPhoto: boolean): number {
  return hasPhoto ? PHOTO_COL_X - GUTTER : SLIDE_W - MARGIN;
}

function sidePhotoShapes(
  id: () => number,
  enabled: boolean,
  imgW?: number,
  imgH?: number,
): string[] {
  if (!enabled) return [];
  return [
    pictureShape(
      id(),
      "Photo",
      "rId2",
      PHOTO_COL_X,
      BODY_Y,
      SLIDE_W - PHOTO_COL_X - MARGIN,
      BODY_H,
      imgW,
      imgH,
    ),
  ];
}

function bodySize(text: string, base = 1800): number {
  if (text.length > 80) return Math.max(1200, base - 400);
  if (text.length > 40) return Math.max(1400, base - 200);
  return base;
}

function escapeXml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function hex(value: string): string {
  return value.replace(/^#/, "").toUpperCase();
}

function solidFill(color: string): string {
  return `<a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill>`;
}

function shapeOff(x: number, y: number, w: number, h: number): string {
  const [fx, fy, fw, fh] = fitBox(x, y, w, h);
  return `<a:xfrm>
    <a:off x="${fx}" y="${fy}"/>
    <a:ext cx="${fw}" cy="${fh}"/>
  </a:xfrm>`;
}

function nvSp(id: number, name: string, txBox = false): string {
  return `<p:nvSpPr>
    <p:cNvPr id="${id}" name="${escapeXml(name)}"/>
    <p:cNvSpPr${txBox ? ' txBox="1"' : ""}/>
    <p:nvPr/>
  </p:nvSpPr>`;
}

function rectShape(
  id: number,
  name: string,
  x: number,
  y: number,
  w: number,
  h: number,
  fill: string,
  prst = "rect",
): string {
  return `<p:sp>
    ${nvSp(id, name)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
      ${solidFill(fill)}
      <a:ln><a:noFill/></a:ln>
    </p:spPr>
    <p:style>
      <a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>
      <a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>
      <a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef>
      <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
    </p:style>
  </p:sp>`;
}

function textBox(
  id: number,
  name: string,
  x: number,
  y: number,
  w: number,
  h: number,
  paragraphs: string,
  anchor: "t" | "ctr" | "b" = "t",
  opts: { fill?: string; prst?: string } = {},
): string {
  const fillXml = opts.fill ? solidFill(opts.fill) : "<a:noFill/>";
  const prst = opts.prst ?? "rect";
  return `<p:sp>
    ${nvSp(id, name, true)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
      ${fillXml}
      <a:ln><a:noFill/></a:ln>
    </p:spPr>
    <p:txBody>
      <a:bodyPr wrap="square" lIns="${INSET}" tIns="114300" rIns="${INSET}" bIns="114300" anchor="${anchor}" vertOverflow="clip" horzOverflow="clip">
        <a:normAutofit/>
      </a:bodyPr>
      <a:lstStyle/>
      ${paragraphs}
    </p:txBody>
  </p:sp>`;
}

let activeTextLang = "en-US";

function run(
  text: string,
  opts: {
    size: number;
    bold?: boolean;
    color: string;
    font?: string;
  },
): string {
  const b = opts.bold ? ' b="1"' : "";
  const font = opts.font ?? "Calibri";
  return `<a:r>
    <a:rPr lang="${activeTextLang}" sz="${opts.size}"${b} dirty="0">
      <a:solidFill><a:srgbClr val="${hex(opts.color)}"/></a:solidFill>
      <a:latin typeface="${escapeXml(font)}"/>
      <a:ea typeface="${escapeXml(font)}"/>
      <a:cs typeface="${escapeXml(font)}"/>
    </a:rPr>
    <a:t>${escapeXml(text)}</a:t>
  </a:r>`;
}

function titlePara(
  text: string,
  size: number,
  color: string,
  font: string,
  align: "l" | "ctr" = "l",
): string {
  return `<a:p>
    <a:pPr algn="${align}"/>
    ${run(text, { size, bold: true, color, font })}
  </a:p>`;
}

function bodyPara(
  text: string,
  size: number,
  color: string,
  font: string,
  bulletColor?: string,
): string {
  const bullet = bulletColor
    ? `<a:pPr marL="285750" indent="-285750">
        <a:buFont typeface="Arial"/>
        <a:buClr><a:srgbClr val="${hex(bulletColor)}"/></a:buClr>
        <a:buChar char="●"/>
      </a:pPr>`
    : `<a:pPr/>`;
  return `<a:p>
    ${bullet}
    ${run(text, { size, color, font })}
  </a:p>`;
}

function contentTypes(slideCount: number): string {
  const overrides = Array.from({ length: slideCount }, (_, i) => {
    const n = i + 1;
    return `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
  }).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  ${overrides}
</Types>`;
}

function slideRelsXml(imageName?: string): string {
  const imageRel = imageName
    ? `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${imageName}"/>`
    : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  ${imageRel}
</Relationships>`;
}

function pictureShape(
  id: number,
  name: string,
  embedId: string,
  x: number,
  y: number,
  w: number,
  h: number,
  imgW?: number,
  imgH?: number,
): string {
  const [fx, fy, fw, fh] = containBox(x, y, w, h, imgW, imgH);
  return `<p:pic>
    <p:nvPicPr>
      <p:cNvPr id="${id}" name="${escapeXml(name)}"/>
      <p:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></p:cNvPicPr>
      <p:nvPr/>
    </p:nvPicPr>
    <p:blipFill>
      <a:blip r:embed="${embedId}"/>
      <a:stretch><a:fillRect/></a:stretch>
    </p:blipFill>
    <p:spPr>
      ${shapeOff(fx, fy, fw, fh)}
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    </p:spPr>
  </p:pic>`;
}

function motifForLayout(layout: SlideLayoutId): IllustrationMotif | null {
  switch (layout) {
    case "cover":
    case "closing":
      return "orbs";
    case "split_media":
    case "picture_caption":
      return "waves";
    case "intro":
    case "banner":
    case "kpi_row":
      return "bars";
    case "section":
    case "title_split":
    case "matrix":
      return "grid";
    default:
      return null;
  }
}

function presentationXml(slideCount: number): string {
  const sldIdLst = Array.from({ length: slideCount }, (_, i) => {
    const n = i + 1;
    const id = 256 + n;
    return `<p:sldId id="${id}" r:id="rId${n}"/>`;
  }).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId100"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;
}

function presentationRels(slideCount: number): string {
  const slideRels = Array.from({ length: slideCount }, (_, i) => {
    const n = i + 1;
    return `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`;
  }).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slideRels}
  <Relationship Id="rId100" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId101" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>`;
}

function themeXml(theme: DeckStyleTokens): string {
  const a = theme.accents;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXml(theme.name)}">
  <a:themeElements>
    <a:clrScheme name="${escapeXml(theme.name)}">
      <a:dk1><a:sysClr val="windowText" lastClr="${hex(theme.text)}"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="${hex(theme.surface)}"/></a:lt1>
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

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

const SLIDE_LAYOUT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

const SLIDE_LAYOUT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

const SLIDE_MASTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
</p:sldMaster>`;

const SLIDE_MASTER_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

function wrapSlide(bg: string, shapes: string[]): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        ${solidFill(bg)}
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="${SLIDE_W}" cy="${SLIDE_H}"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="${SLIDE_W}" cy="${SLIDE_H}"/>
        </a:xfrm>
      </p:grpSpPr>
      ${shapes.join("\n")}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

function centeredPara(
  text: string,
  size: number,
  color: string,
  font: string,
  bold = false,
): string {
  return `<a:p><a:pPr algn="ctr"/>${run(text, { size, bold, color, font })}</a:p>`;
}

type SlideBuild = {
  xml: string;
  imageMotif: IllustrationMotif | null;
  wantsPicture: boolean;
};

function slideXml(
  slide: MinimalSlide,
  layout: SlideLayoutId,
  theme: DeckStyleTokens,
  index: number,
  withImage: boolean,
): SlideBuild {
  const bullets = slide.bullets ?? [];
  const font = theme.fontFamily;
  const accents = theme.accents;
  let nextId = 2;
  const id = () => nextId++;
  const accentAt = (i: number) => accents[i % accents.length] ?? theme.primary;
  const userImage = Boolean(slide.image) && layoutSupportsUserImage(layout);
  const imageBytes = asImageBytes(slide.image?.bytes);
  const photoPx =
    userImage && imageBytes ? readImagePixelSize(imageBytes) : undefined;
  const photoW = photoPx?.width;
  const photoH = photoPx?.height;
  const imageMotif =
    !userImage && withImage && layoutSupportsUserImage(layout)
      ? motifForLayout(layout)
      : null;
  const showPicture = userImage || Boolean(imageMotif);
  const sidePhoto = userImage && !["cover", "intro", "closing", "split_media"].includes(layout);
  const finish = (bg: string, shapes: string[]): SlideBuild => ({
    xml: wrapSlide(bg, shapes),
    imageMotif,
    wantsPicture: showPicture,
  });

  switch (layout) {
    case "cover": {
      const subtitle = bullets[0] ?? theme.name;
      const mediaX = 6629400;
      const mediaW = SLIDE_W - mediaX - MARGIN;
      const mediaH = 4572000;
      return finish(theme.primary, [
        ...(showPicture
          ? [pictureShape(id(), "Illustration", "rId2", mediaX, MARGIN, mediaW, mediaH, photoW, photoH)]
          : [
              rectShape(
                id(),
                "Orb",
                SLIDE_W - MARGIN - 1828800,
                MARGIN,
                1828800,
                1828800,
                theme.accent,
                "ellipse",
              ),
            ]),
        rectShape(id(), "BottomBand", 0, SLIDE_H - 914400, SLIDE_W, 914400, theme.secondary),
        textBox(
          id(),
          "Title",
          MARGIN,
          1943100,
          5486400,
          2286000,
          titlePara(slide.title, 4400, theme.textOnAccent, font),
        ),
        textBox(
          id(),
          "Subtitle",
          MARGIN,
          4343400,
          5486400,
          685800,
          bodyPara(subtitle, 2000, theme.textOnAccent, font),
        ),
      ]);
    }
    case "intro": {
      const subtitle = bullets[0] ?? theme.name;
      const textW = showPicture ? 6858000 : SLIDE_W - MARGIN * 2;
      return finish(theme.background, [
        rectShape(id(), "TopRule", MARGIN, 1005840, 2286000, 91440, theme.primary),
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                8229600,
                BODY_Y,
                3200400,
                4114800,
                photoW,
                photoH,
              ),
            ]
          : []),
        textBox(
          id(),
          "Title",
          MARGIN,
          BODY_Y,
          textW,
          2057400,
          titlePara(slide.title, 4400, theme.text, font),
        ),
        textBox(
          id(),
          "Subtitle",
          MARGIN,
          3657600,
          textW,
          685800,
          bodyPara(subtitle, 2000, theme.muted, font),
        ),
        ...stackSlots(Math.min(2, Math.max(0, bullets.length - 1)), 4457700, SLIDE_H - 4457700 - MARGIN, GUTTER, 2).map(
          (row, i) =>
            textBox(
              id(),
              `Point${i}`,
              MARGIN,
              row.y,
              textW,
              row.h,
              bodyPara(bullets[i + 1] ?? "", bodySize(bullets[i + 1] ?? "", 1600), theme.text, font, accentAt(i)),
            ),
        ),
      ]);
    }
    case "statement": {
      const line = bullets[0] ?? slide.title;
      const dot = 457200;
      const right = textRight(sidePhoto);
      const width = right - MARGIN;
      return finish(theme.background, [
        rectShape(
          id(),
          "AccentDot",
          MARGIN + (width - dot) / 2,
          800100,
          dot,
          dot,
          theme.accent,
          "ellipse",
        ),
        textBox(
          id(),
          "Statement",
          MARGIN,
          1943100,
          width,
          2743200,
          titlePara(line, 3600, theme.text, font, "ctr"),
          "ctr",
        ),
        textBox(
          id(),
          "Attr",
          MARGIN,
          5486400,
          width,
          685800,
          centeredPara(slide.title, 1600, theme.muted, font),
          "ctr",
        ),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
    case "hero_statement": {
      // presentation_core 10_hero_statement — full-field claim page
      const line = bullets[0] ?? slide.title;
      return finish(theme.primary, [
        rectShape(id(), "AccentBar", MARGIN, 1600200, 1371600, 114300, theme.accent),
        textBox(
          id(),
          "Hero",
          MARGIN,
          1943100,
          SLIDE_W - MARGIN * 2,
          2971800,
          titlePara(line, 4000, theme.textOnAccent, font),
        ),
        textBox(
          id(),
          "Attr",
          MARGIN,
          5257800,
          SLIDE_W - MARGIN * 2,
          685800,
          bodyPara(slide.title, 1800, theme.textOnAccent, font),
        ),
      ]);
    }
    case "fact": {
      const hero = bullets[0] ?? "100%";
      const support = bullets[1] ?? slide.title;
      const width = textRight(sidePhoto) - MARGIN;
      return finish(theme.background, [
        textBox(
          id(),
          "Hero",
          MARGIN,
          1028700,
          width,
          2971800,
          centeredPara(hero, 7200, theme.primary, font, true),
          "ctr",
        ),
        textBox(
          id(),
          "Support",
          MARGIN,
          4229100,
          width,
          822960,
          centeredPara(support, 2400, theme.text, font, true),
          "ctr",
        ),
        ...(bullets[2]
          ? [
              textBox(
                id(),
                "Extra",
                MARGIN,
                5257800,
                width,
                685800,
                centeredPara(bullets[2], 1600, theme.muted, font),
                "ctr",
              ),
            ]
          : []),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
    case "title": {
      const subtitle = bullets[0] ?? theme.name;
      const rail = 457200;
      const orb = 1371600;
      const titleW = textRight(sidePhoto) - rail - GUTTER;
      return finish(theme.background, [
        rectShape(id(), "AccentRail", 0, 0, rail, SLIDE_H, theme.primary),
        rectShape(id(), "AccentBand", rail, 0, SLIDE_W - rail, 274320, theme.secondary),
        ...(sidePhoto
          ? []
          : [
              rectShape(
                id(),
                "Orb",
                SLIDE_W - MARGIN - orb,
                SLIDE_H - MARGIN - orb,
                orb,
                orb,
                accentAt(2),
                "ellipse",
              ),
            ]),
        textBox(
          id(),
          "Title",
          rail + GUTTER,
          2057400,
          titleW,
          1600200,
          titlePara(slide.title, 4000, theme.text, font),
        ),
        textBox(
          id(),
          "Subtitle",
          rail + GUTTER,
          3886200,
          titleW,
          914400,
          bodyPara(subtitle, 2000, theme.muted, font),
        ),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
    case "title_split": {
      const subtitle = bullets[0] ?? theme.name;
      const leftW = 5486400;
      const rightX = leftW + GUTTER;
      const rightW = SLIDE_W - rightX - MARGIN;
      return finish(theme.surface, [
        rectShape(id(), "LeftPanel", 0, 0, leftW, SLIDE_H, theme.primary),
        rectShape(id(), "Dot", MARGIN, SLIDE_H - MARGIN - 457200, 457200, 457200, theme.accent, "ellipse"),
        textBox(
          id(),
          "Brand",
          MARGIN,
          2057400,
          leftW - MARGIN * 2,
          2286000,
          titlePara(slide.title, 3600, theme.textOnAccent, font),
        ),
        textBox(
          id(),
          "Sub",
          rightX,
          2057400,
          rightW,
          1371600,
          bodyPara(subtitle, 2200, theme.text, font),
        ),
        ...bullets.slice(1, 3).map((b, i) =>
          textBox(
            id(),
            `Extra${i}`,
            rightX,
            3657600 + i * 685800,
            rightW,
            571500,
            bodyPara(b, 1600, theme.muted, font, accentAt(i)),
          ),
        ),
      ]);
    }
    case "section": {
      const width = textRight(sidePhoto) - MARGIN;
      return finish(theme.primary, [
        rectShape(id(), "AccentStripe", 0, SLIDE_H - 457200, SLIDE_W, 457200, theme.secondary),
        rectShape(id(), "Dot", MARGIN, MARGIN, 342900, 342900, theme.accent, "ellipse"),
        textBox(
          id(),
          "Title",
          MARGIN,
          2057400,
          width,
          1714500,
          titlePara(slide.title, 4000, theme.textOnAccent, font, "ctr"),
          "ctr",
        ),
        ...(bullets[0]
          ? [
              textBox(
                id(),
                "Body",
                MARGIN,
                4000500,
                width,
                914400,
                centeredPara(bullets[0], 2000, theme.textOnAccent, font),
                "ctr",
              ),
            ]
          : []),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
    case "big_number": {
      const hero = bullets[0] ?? "100%";
      const support = bullets.slice(1, 3);
      const leftW = 4572000;
      const rightX = leftW + GUTTER;
      const rightW = SLIDE_W - rightX - MARGIN;
      return finish(theme.background, [
        rectShape(id(), "Block", 0, 0, leftW, SLIDE_H, theme.primary),
        rectShape(id(), "Ribbon", leftW, SLIDE_H - 457200, SLIDE_W - leftW, 457200, theme.secondary),
        textBox(
          id(),
          "Title",
          rightX,
          TITLE_Y,
          rightW,
          TITLE_H,
          titlePara(slide.title, 2600, theme.text, font),
        ),
        textBox(
          id(),
          "Hero",
          342900,
          1943100,
          leftW - 685800,
          2971800,
          centeredPara(hero, 6400, theme.textOnAccent, font, true),
          "ctr",
        ),
        ...support.map((b, i) =>
          textBox(
            id(),
            `Support${i}`,
            rightX,
            BODY_Y + i * 1143000,
            rightW,
            1028700,
            bodyPara(b, 2000, theme.text, font, accentAt(i)),
          ),
        ),
      ]);
    }
    case "quote": {
      const quote = bullets[0] ?? slide.title;
      const barX = MARGIN;
      const barW = 228600;
      const textX = barX + barW + GUTTER;
      const textW = textRight(sidePhoto) - textX;
      return finish(theme.background, [
        rectShape(id(), "Bar", barX, BODY_Y, barW, 4114800, theme.primary),
        textBox(
          id(),
          "Quote",
          textX,
          BODY_Y,
          textW,
          3657600,
          bodyPara(quote, 2800, theme.text, font),
        ),
        textBox(
          id(),
          "Attr",
          textX,
          5257800,
          textW,
          685800,
          bodyPara(slide.title, 1800, theme.muted, font),
        ),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
    case "two_column": {
      const mid = Math.ceil(bullets.length / 2) || 1;
      const left = bullets.slice(0, mid);
      const right = bullets.slice(mid);
      const slots = colSlots(2, MARGIN, GUTTER, textRight(sidePhoto));
      return finish(theme.background, [
        rectShape(id(), "Top", 0, 0, SLIDE_W, 228600, theme.primary),
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          textRight(sidePhoto) - MARGIN,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        ...slots.map((slot, col) =>
          textBox(
            id(),
            col === 0 ? "LeftBody" : "RightBody",
            slot.x,
            BODY_Y,
            slot.w,
            BODY_H,
            (col === 0 ? left : right)
              .map((b, i) =>
                bodyPara(b, bodySize(b), theme.text, font, accentAt(i + col * 2)),
              )
              .join("") || `<a:p/>`,
            "t",
            { fill: theme.surface, prst: "roundRect" },
          ),
        ),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
    case "comparison": {
      const left = bullets[0] ?? "Option A";
      const right = bullets[1] ?? "Option B";
      const gap = 1371600;
      const slots = colSlots(2, MARGIN, gap);
      const vsW = 800100;
      const vsX = slots[0]!.x + slots[0]!.w + (gap - vsW) / 2;
      const vsY = BODY_Y + BODY_H / 2 - vsW / 2;
      return finish(theme.background, [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        textBox(
          id(),
          "LeftText",
          slots[0]!.x,
          BODY_Y,
          slots[0]!.w,
          BODY_H,
          centeredPara(left, bodySize(left, 2200), theme.textOnAccent, font, true),
          "ctr",
          { fill: theme.primary, prst: "roundRect" },
        ),
        textBox(
          id(),
          "RightText",
          slots[1]!.x,
          BODY_Y,
          slots[1]!.w,
          BODY_H,
          centeredPara(right, bodySize(right, 2200), theme.textOnAccent, font, true),
          "ctr",
          { fill: theme.secondary, prst: "roundRect" },
        ),
        textBox(
          id(),
          "VsText",
          vsX,
          vsY,
          vsW,
          vsW,
          centeredPara("VS", 1600, theme.textOnAccent, font, true),
          "ctr",
          { fill: theme.accent, prst: "ellipse" },
        ),
      ]);
    }
    case "timeline": {
      const steps = bullets.slice(0, 4);
      const n = Math.max(steps.length, 1);
      const slots = colSlots(n);
      const node = 274320;
      const lineY = BODY_Y;
      const cardY = BODY_Y + 685800;
      const cardH = SLIDE_H - cardY - MARGIN;
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      if (n > 1) {
        const lineX = slots[0]!.x + slots[0]!.w / 2;
        const lineW = slots[n - 1]!.x + slots[n - 1]!.w / 2 - lineX;
        shapes.push(
          rectShape(id(), "Line", lineX, lineY + node / 2 - 22860, lineW, 45720, theme.muted),
        );
      }
      steps.forEach((step, i) => {
        const slot = slots[i]!;
        const nodeX = slot.x + slot.w / 2 - node / 2;
        shapes.push(rectShape(id(), `Node${i}`, nodeX, lineY, node, node, accentAt(i), "ellipse"));
        shapes.push(
          textBox(
            id(),
            `Step${i}`,
            slot.x,
            cardY,
            slot.w,
            cardH,
            bodyPara(`${i + 1}. ${step}`, bodySize(step, 1500), theme.text, font),
            "t",
            { fill: theme.surface, prst: "roundRect" },
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "process": {
      const rail = 342900;
      const x = rail + GUTTER;
      const w = SLIDE_W - x - MARGIN;
      const rows = stackSlots(bullets.length);
      const shapes: string[] = [
        rectShape(id(), "Side", 0, 0, rail, SLIDE_H, theme.primary),
        textBox(
          id(),
          "Title",
          x,
          TITLE_Y,
          w,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      rows.forEach((row, i) => {
        const step = bullets[i] ?? "";
        shapes.push(
          textBox(
            id(),
            `RowText${i}`,
            x,
            row.y,
            w,
            row.h,
            bodyPara(`${i + 1}. ${step}`, bodySize(step), theme.textOnAccent, font),
            "ctr",
            { fill: accentAt(i), prst: "roundRect" },
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "cards": {
      const cards = bullets.slice(0, 4);
      const slots = gridSlots(Math.max(cards.length, 1), BODY_Y, BODY_H, textRight(sidePhoto));
      const shapes: string[] = [
        rectShape(id(), "TopBar", 0, 0, SLIDE_W, 171450, theme.primary),
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          textRight(sidePhoto) - MARGIN,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      slots.forEach((slot, i) => {
        const bullet = cards[i] ?? "";
        shapes.push(
          textBox(
            id(),
            `CardText${i}`,
            slot.x,
            slot.y,
            slot.w,
            slot.h,
            bodyPara(bullet, bodySize(bullet, 1600), theme.textOnAccent, font),
            "t",
            { fill: accentAt(i), prst: "roundRect" },
          ),
        );
      });
      shapes.push(...sidePhotoShapes(id, sidePhoto, photoW, photoH));
      return finish(theme.background, shapes);
    }
    case "kpi_row": {
      // report_core 07_kpi_row / presentation_core 13_kpi_dashboard
      const kpis = bullets.slice(0, 4);
      const slots = colSlots(Math.max(kpis.length, 1), MARGIN, GUTTER, textRight(sidePhoto));
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          textRight(sidePhoto) - MARGIN,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      slots.forEach((slot, i) => {
        const value = kpis[i] ?? "";
        shapes.push(
          rectShape(id(), `KpiBg${i}`, slot.x, BODY_Y, slot.w, BODY_H, theme.surface, "roundRect"),
          rectShape(id(), `KpiRule${i}`, slot.x, BODY_Y, slot.w, 91440, accentAt(i)),
          textBox(
            id(),
            `Kpi${i}`,
            slot.x + INSET,
            BODY_Y + 457200,
            slot.w - INSET * 2,
            BODY_H - 685800,
            centeredPara(value, bodySize(value, 2800), theme.text, font, true),
            "ctr",
          ),
        );
      });
      shapes.push(...sidePhotoShapes(id, sidePhoto, photoW, photoH));
      return finish(theme.background, shapes);
    }
    case "three_block": {
      // report_core 06_three_block
      const items = bullets.slice(0, 3);
      while (items.length < 3) items.push("");
      const slots = colSlots(3);
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      slots.forEach((slot, i) => {
        const item = items[i] ?? "";
        shapes.push(
          rectShape(id(), `Block${i}`, slot.x, BODY_Y, slot.w, BODY_H, theme.surface, "roundRect"),
          rectShape(id(), `BlockAccent${i}`, slot.x, BODY_Y, slot.w, 114300, accentAt(i)),
          textBox(
            id(),
            `BlockText${i}`,
            slot.x + INSET,
            BODY_Y + 342900,
            slot.w - INSET * 2,
            BODY_H - 457200,
            bodyPara(item, bodySize(item, 1800), theme.text, font),
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "matrix": {
      // report_core 11_matrix_2x2
      const cells = bullets.slice(0, 4);
      while (cells.length < 4) cells.push("");
      const slots = gridSlots(4);
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      slots.forEach((slot, i) => {
        const cell = cells[i] ?? "";
        shapes.push(
          rectShape(id(), `Cell${i}`, slot.x, slot.y, slot.w, slot.h, theme.surface),
          rectShape(id(), `CellEdge${i}`, slot.x, slot.y, 91440, slot.h, accentAt(i)),
          textBox(
            id(),
            `CellText${i}`,
            slot.x + 228600,
            slot.y + INSET,
            slot.w - 342900,
            slot.h - INSET * 2,
            bodyPara(cell, bodySize(cell, 1800), theme.text, font),
            "ctr",
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "triptych": {
      // editorial_bleed 07_triptych — three vertical panels
      const panels = bullets.slice(0, 3);
      while (panels.length < 3) panels.push("");
      const slots = colSlots(3, MARGIN, GUTTER / 2);
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      slots.forEach((slot, i) => {
        const panel = panels[i] ?? "";
        shapes.push(
          rectShape(id(), `Panel${i}`, slot.x, BODY_Y, slot.w, BODY_H, accentAt(i)),
          textBox(
            id(),
            `PanelText${i}`,
            slot.x + INSET,
            BODY_Y + INSET,
            slot.w - INSET * 2,
            BODY_H - INSET * 2,
            bodyPara(panel, bodySize(panel, 1800), theme.textOnAccent, font),
            "t",
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "data_story": {
      // presentation_core 15_data_story — insight + supporting list
      const insight = bullets[0] ?? slide.title;
      const support = bullets.slice(1, 5);
      const right = textRight(sidePhoto);
      const insightW = Math.min(4572000, right - MARGIN);
      const listX = insightW + MARGIN + GUTTER;
      const listW = Math.max(2286000, right - listX);
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          right - MARGIN,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        rectShape(id(), "InsightPanel", MARGIN, BODY_Y, insightW, BODY_H, theme.primary, "roundRect"),
        textBox(
          id(),
          "Insight",
          MARGIN + INSET,
          BODY_Y + 457200,
          insightW - INSET * 2,
          BODY_H - 685800,
          titlePara(insight, 3200, theme.textOnAccent, font),
          "ctr",
        ),
      ];
      support.forEach((item, i) => {
        const rowH = BODY_H / Math.max(support.length, 1);
        shapes.push(
          textBox(
            id(),
            `Support${i}`,
            listX,
            BODY_Y + i * rowH,
            listW,
            rowH - 91440,
            bodyPara(item, bodySize(item, 1800), theme.text, font, accentAt(i)),
            "ctr",
            { fill: theme.surface, prst: "roundRect" },
          ),
        );
      });
      shapes.push(...sidePhotoShapes(id, sidePhoto, photoW, photoH));
      return finish(theme.background, shapes);
    }
    case "picture_caption": {
      // presentation_core 09_picture_caption — media with caption strip
      const caption = bullets[0] ?? slide.title;
      const note = bullets[1] ?? theme.name;
      const stripH = 1600200;
      const stripY = SLIDE_H - stripH;
      const captionY = stripY + 171450;
      const captionH = 685800;
      const noteY = captionY + captionH + 114300;
      const noteH = SLIDE_H - noteY - 171450;
      return finish(theme.background, [
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                0,
                0,
                SLIDE_W,
                stripY,
                photoW,
                photoH,
              ),
            ]
          : [
              rectShape(id(), "Media", 0, 0, SLIDE_W, stripY, theme.primary),
              rectShape(
                id(),
                "MediaOrb",
                SLIDE_W - 2743200,
                stripY / 2 - 914400,
                1828800,
                1828800,
                theme.secondary,
                "ellipse",
              ),
            ]),
        rectShape(id(), "CaptionStrip", 0, stripY, SLIDE_W, stripH, theme.surface),
        textBox(
          id(),
          "Caption",
          MARGIN,
          captionY,
          SLIDE_W - MARGIN * 2,
          captionH,
          titlePara(caption, 2400, theme.text, font),
        ),
        textBox(
          id(),
          "Note",
          MARGIN,
          noteY,
          SLIDE_W - MARGIN * 2,
          Math.max(228600, noteH),
          bodyPara(note, 1600, theme.muted, font),
        ),
      ]);
    }
    case "mosaic": {
      const tiles = bullets.slice(0, 4);
      while (tiles.length < 4) tiles.push("");
      const slots = gridSlots(4);
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
      ];
      slots.forEach((slot, i) => {
        const tile = tiles[i] ?? "";
        shapes.push(
          textBox(
            id(),
            `TileText${i}`,
            slot.x,
            slot.y,
            slot.w,
            slot.h,
            tile ? bodyPara(tile, bodySize(tile, 1600), theme.textOnAccent, font) : "<a:p/>",
            "ctr",
            { fill: accentAt(i), prst: "roundRect" },
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "agenda": {
      const headerH = 1028700;
      const listY = headerH + GUTTER;
      const listH = SLIDE_H - listY - MARGIN;
      const rows = stackSlots(bullets.length, listY, listH);
      const itemW = textRight(sidePhoto) - MARGIN;
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          0,
          0,
          SLIDE_W,
          headerH,
          titlePara(slide.title, 2800, theme.textOnAccent, font),
          "ctr",
          { fill: theme.primary },
        ),
      ];
      rows.forEach((row, i) => {
        const item = bullets[i] ?? "";
        shapes.push(
          textBox(
            id(),
            `Item${i}`,
            MARGIN,
            row.y,
            itemW,
            row.h,
            bodyPara(`${i + 1}. ${item}`, bodySize(item), theme.text, font),
            "ctr",
            { fill: theme.surface, prst: "roundRect" },
          ),
        );
      });
      shapes.push(...sidePhotoShapes(id, sidePhoto, photoW, photoH));
      return finish(theme.background, shapes);
    }
    case "checklist": {
      const rows = stackSlots(bullets.length);
      const width = textRight(sidePhoto) - MARGIN;
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          width,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        rectShape(
          id(),
          "Underline",
          MARGIN,
          TITLE_Y + TITLE_H + 22860,
          Math.min(2286000, width),
          68580,
          theme.accent,
        ),
      ];
      rows.forEach((row, i) => {
        const item = bullets[i] ?? "";
        shapes.push(
          textBox(
            id(),
            `Item${i}`,
            MARGIN,
            row.y,
            width,
            row.h,
            bodyPara(`${i + 1}. ${item}`, bodySize(item), theme.text, font),
            "ctr",
            { fill: theme.surface, prst: "roundRect" },
          ),
        );
      });
      shapes.push(...sidePhotoShapes(id, sidePhoto, photoW, photoH));
      return finish(theme.background, shapes);
    }
    case "banner": {
      const lead = bullets[0] ?? "";
      const rest = bullets.slice(1, 3);
      const bandY = BODY_Y;
      const restH = rest.length > 0 ? 914400 : 0;
      const bandH = BODY_H - restH - (rest.length > 0 ? GUTTER : 0);
      return finish(theme.background, [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        textBox(
          id(),
          "Lead",
          0,
          bandY,
          SLIDE_W,
          bandH,
          centeredPara(lead, bodySize(lead, 2600), theme.textOnAccent, font, true),
          "ctr",
          { fill: theme.primary },
        ),
        ...rest.map((b, i) =>
          textBox(
            id(),
            `Rest${i}`,
            MARGIN,
            bandY + bandH + GUTTER + i * (restH / rest.length),
            SLIDE_W - MARGIN * 2,
            restH / rest.length - 22860,
            bodyPara(b, bodySize(b), theme.text, font, accentAt(i)),
          ),
        ),
      ]);
    }
    case "split_media": {
      const left = bullets.slice(0, Math.max(1, bullets.length - (bullets.length > 1 ? 1 : 0)));
      const rightNote = bullets.length > 1 ? bullets[bullets.length - 1]! : theme.name;
      const mediaX = 6400800;
      const mediaW = SLIDE_W - mediaX;
      const textW = mediaX - MARGIN - GUTTER;
      const labelH = 914400;
      return finish(theme.background, [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          textW,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        ...(showPicture
          ? [pictureShape(id(), "Illustration", "rId2", mediaX, 0, mediaW, SLIDE_H, photoW, photoH)]
          : [
              rectShape(id(), "Media", mediaX, 0, mediaW, SLIDE_H, theme.primary),
              rectShape(
                id(),
                "MediaOrb",
                mediaX + mediaW - 2286000 - MARGIN,
                SLIDE_H - 2286000 - MARGIN,
                2286000,
                2286000,
                theme.secondary,
                "ellipse",
              ),
            ]),
        rectShape(id(), "LabelBar", mediaX, SLIDE_H - labelH, mediaW, labelH, theme.secondary),
        textBox(
          id(),
          "MediaLabel",
          mediaX + 171450,
          SLIDE_H - labelH,
          mediaW - 342900,
          labelH,
          centeredPara(rightNote, 1600, theme.textOnAccent, font, true),
          "ctr",
        ),
        textBox(
          id(),
          "Body",
          MARGIN,
          BODY_Y,
          textW,
          SLIDE_H - BODY_Y - MARGIN,
          left.map((b, i) => bodyPara(b, 2000, theme.text, font, accentAt(i))).join("") || `<a:p/>`,
        ),
      ]);
    }
    case "closing": {
      const cta = bullets[0] ?? "Thank you";
      const heroH = 3657600;
      const pic = 2743200;
      return finish(theme.background, [
        rectShape(id(), "Hero", 0, 0, SLIDE_W, heroH, theme.primary),
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                SLIDE_W - MARGIN - pic,
                (heroH - pic) / 2,
                pic,
                pic,
                photoW,
                photoH,
              ),
            ]
          : [
              rectShape(
                id(),
                "AccentCorner",
                SLIDE_W - 2057400,
                0,
                2057400,
                2057400,
                theme.secondary,
              ),
            ]),
        textBox(
          id(),
          "Title",
          MARGIN,
          1371600,
          6400800,
          1714500,
          titlePara(slide.title, 3600, theme.textOnAccent, font),
        ),
        textBox(
          id(),
          "CTA",
          MARGIN,
          heroH + 228600,
          9601200,
          685800,
          titlePara(cta, 2400, theme.text, font),
        ),
        ...bullets.slice(1, 3).map((bullet, i) =>
          textBox(
            id(),
            `Point${i}`,
            MARGIN,
            heroH + 1028700 + i * 514350,
            9601200,
            457200,
            bodyPara(bullet, 1600, theme.muted, font, accentAt(i)),
          ),
        ),
      ]);
    }
    case "content":
    default: {
      const accent = accentAt(index);
      const rail = 342900;
      const x = rail + GUTTER;
      const w = textRight(sidePhoto) - x;
      return finish(theme.background, [
        rectShape(id(), "Rail", 0, 0, rail, SLIDE_H, accent),
        textBox(
          id(),
          "Title",
          x,
          TITLE_Y,
          w,
          TITLE_H,
          titlePara(slide.title, 2800, theme.text, font),
        ),
        rectShape(
          id(),
          "Underline",
          x,
          TITLE_Y + TITLE_H + 22860,
          Math.min(2286000, w),
          68580,
          theme.accent,
        ),
        textBox(
          id(),
          "Body",
          x,
          BODY_Y,
          w,
          BODY_H,
          bullets
            .slice(0, 6)
            .map((bullet, i) =>
              bodyPara(bullet, bodySize(bullet, 1800), theme.text, font, accentAt(i)),
            )
            .join("") || `<a:p><a:endParaRPr lang="${activeTextLang}"/></a:p>`,
          "t",
          { fill: theme.surface, prst: "roundRect" },
        ),
        ...sidePhotoShapes(id, sidePhoto, photoW, photoH),
      ]);
    }
  }
}

/** Build a colorful themed .pptx (GenOffice/Hermes/Presenton/Slidev-inspired). */
export async function buildMinimalPptx(
  slides: MinimalSlide[],
  options: BuildPptxOptions = {},
): Promise<Uint8Array> {
  if (slides.length === 0) {
    throw new Error("At least one slide is required");
  }

  const locale = options.locale ?? "en";
  const isZh = locale.toLowerCase().startsWith("zh");
  activeTextLang = isZh ? "zh-Hant" : "en-US";

  const baseTheme = resolveDeckTheme(options.themeId, options.style);
  const theme: DeckStyleTokens = {
    ...baseTheme,
    fontFamily: isZh ? "Microsoft JhengHei" : baseTheme.fontFamily,
  };
  const layouts =
    slides.every((slide) => slide.layoutId) ?
      slides.map((slide) => slide.layoutId!)
    : assignSlideLayouts(slides);
  const useIllustrations = options.illustrations !== false;

  const built = slides.map((slide, index) => {
    const layout = layouts[index] ?? "content";
    return {
      layout,
      ...slideXml(slide, layout, theme, index, useIllustrations),
    };
  });

  const imageSlots = built
    .map((item, index) => ({
      index,
      motif: item.imageMotif,
      image: item.wantsPicture ? slides[index]?.image : undefined,
    }))
    .filter(
      (
        item,
      ): item is {
        index: number;
        motif: IllustrationMotif | null;
        image: SlideImage | undefined;
      } => Boolean(item.image) || Boolean(item.motif),
    );

  const zip = new JSZip();
  zip.file("[Content_Types].xml", contentTypes(slides.length));
  zip.folder("_rels")?.file(".rels", ROOT_RELS);
  const ppt = zip.folder("ppt");
  ppt?.file("presentation.xml", presentationXml(slides.length));
  ppt?.folder("_rels")?.file("presentation.xml.rels", presentationRels(slides.length));
  ppt?.folder("theme")?.file("theme1.xml", themeXml(theme));
  ppt?.folder("slideLayouts")?.file("slideLayout1.xml", SLIDE_LAYOUT);
  ppt
    ?.folder("slideLayouts")
    ?.folder("_rels")
    ?.file("slideLayout1.xml.rels", SLIDE_LAYOUT_RELS);
  ppt?.folder("slideMasters")?.file("slideMaster1.xml", SLIDE_MASTER);
  ppt
    ?.folder("slideMasters")
    ?.folder("_rels")
    ?.file("slideMaster1.xml.rels", SLIDE_MASTER_RELS);

  const media = ppt?.folder("media");
  const imageNameBySlide = new Map<number, string>();
  const usedNames = new Set<string>();
  for (let i = 0; i < imageSlots.length; i++) {
    const slot = imageSlots[i]!;
    let fileName: string;
    if (slot.image) {
      const ext = imageExtensionForMime(slot.image.mime);
      const base =
        slot.image.fileName.replace(/[^A-Za-z0-9._-]+/g, "_") ||
        `image${i + 1}`;
      fileName = base.toLowerCase().endsWith(`.${ext}`)
        ? base
        : `${base}.${ext}`;
      if (usedNames.has(fileName)) {
        fileName = `image${i + 1}.${ext}`;
      }
      media?.file(fileName, slot.image.bytes);
    } else {
      fileName = `image${i + 1}.png`;
      const png = await createIllustrationPng(
        theme.primary,
        theme.secondary,
        theme.accent,
        theme.background,
        slot.motif ?? "orbs",
      );
      media?.file(fileName, png);
    }
    usedNames.add(fileName);
    imageNameBySlide.set(slot.index, fileName);
  }

  const slidesFolder = ppt?.folder("slides");
  const slideRels = slidesFolder?.folder("_rels");
  built.forEach((item, index) => {
    const n = index + 1;
    slidesFolder?.file(`slide${n}.xml`, item.xml);
    slideRels?.file(
      `slide${n}.xml.rels`,
      slideRelsXml(imageNameBySlide.get(index)),
    );
  });

  return zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
  });
}
