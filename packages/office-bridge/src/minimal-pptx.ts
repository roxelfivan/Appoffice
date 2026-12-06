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

function colSlots(
  count: number,
  margin = MARGIN,
  gap = GUTTER,
): Array<{ x: number; w: number }> {
  const n = Math.max(1, count);
  const w = (SLIDE_W - margin * 2 - gap * (n - 1)) / n;
  return Array.from({ length: n }, (_, i) => ({
    x: margin + i * (w + gap),
    w,
  }));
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
): string {
  return `<p:sp>
    ${nvSp(id, name, true)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:noFill/>
    </p:spPr>
    <p:txBody>
      <a:bodyPr wrap="square" lIns="114300" tIns="57150" rIns="114300" bIns="57150" anchor="${anchor}"/>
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
): string {
  return `<p:pic>
    <p:nvPicPr>
      <p:cNvPr id="${id}" name="${escapeXml(name)}"/>
      <p:cNvPicPr><a:picLocks noChangeAspect="0"/></p:cNvPicPr>
      <p:nvPr/>
    </p:nvPicPr>
    <p:blipFill>
      <a:blip r:embed="${embedId}"/>
      <a:stretch><a:fillRect/></a:stretch>
    </p:blipFill>
    <p:spPr>
      ${shapeOff(x, y, w, h)}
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
      return "waves";
    case "intro":
    case "banner":
      return "bars";
    case "section":
    case "title_split":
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
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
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
  const imageMotif =
    !userImage && withImage && layoutSupportsUserImage(layout)
      ? motifForLayout(layout)
      : null;
  const showPicture = userImage || Boolean(imageMotif);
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
          ? [pictureShape(id(), "Illustration", "rId2", mediaX, MARGIN, mediaW, mediaH)]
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
          822960,
          bodyPara(subtitle, 2200, theme.muted, font),
        ),
        ...bullets.slice(1, 3).map((b, i) =>
          textBox(
            id(),
            `Point${i}`,
            MARGIN,
            4686300 + i * 571500,
            textW,
            514350,
            bodyPara(b, 1600, theme.text, font, accentAt(i)),
          ),
        ),
      ]);
    }
    case "statement": {
      const line = bullets[0] ?? slide.title;
      const dot = 457200;
      return finish(theme.background, [
        rectShape(
          id(),
          "AccentDot",
          (SLIDE_W - dot) / 2,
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
          SLIDE_W - MARGIN * 2,
          2743200,
          titlePara(line, 3600, theme.text, font, "ctr"),
          "ctr",
        ),
        textBox(
          id(),
          "Attr",
          MARGIN,
          5486400,
          SLIDE_W - MARGIN * 2,
          685800,
          centeredPara(slide.title, 1600, theme.muted, font),
          "ctr",
        ),
      ]);
    }
    case "fact": {
      const hero = bullets[0] ?? "100%";
      const support = bullets[1] ?? slide.title;
      return finish(theme.background, [
        textBox(
          id(),
          "Hero",
          MARGIN,
          1028700,
          SLIDE_W - MARGIN * 2,
          2971800,
          centeredPara(hero, 7200, theme.primary, font, true),
          "ctr",
        ),
        textBox(
          id(),
          "Support",
          MARGIN,
          4229100,
          SLIDE_W - MARGIN * 2,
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
                SLIDE_W - MARGIN * 2,
                685800,
                centeredPara(bullets[2], 1600, theme.muted, font),
                "ctr",
              ),
            ]
          : []),
      ]);
    }
    case "title": {
      const subtitle = bullets[0] ?? theme.name;
      const rail = 457200;
      const orb = 1371600;
      return finish(theme.background, [
        rectShape(id(), "AccentRail", 0, 0, rail, SLIDE_H, theme.primary),
        rectShape(id(), "AccentBand", rail, 0, SLIDE_W - rail, 274320, theme.secondary),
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
        textBox(
          id(),
          "Title",
          rail + MARGIN,
          2057400,
          8229600,
          1600200,
          titlePara(slide.title, 4000, theme.text, font),
        ),
        textBox(
          id(),
          "Subtitle",
          rail + MARGIN,
          3886200,
          7315200,
          914400,
          bodyPara(subtitle, 2000, theme.muted, font),
        ),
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
    case "section":
      return finish(theme.primary, [
        rectShape(id(), "AccentStripe", 0, SLIDE_H - 457200, SLIDE_W, 457200, theme.secondary),
        rectShape(id(), "Dot", MARGIN, MARGIN, 342900, 342900, theme.accent, "ellipse"),
        textBox(
          id(),
          "Title",
          MARGIN,
          2057400,
          SLIDE_W - MARGIN * 2,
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
                SLIDE_W - MARGIN * 2,
                914400,
                centeredPara(bullets[0], 2000, theme.textOnAccent, font),
                "ctr",
              ),
            ]
          : []),
      ]);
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
      const textW = SLIDE_W - textX - MARGIN;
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
      ]);
    }
    case "two_column": {
      const mid = Math.ceil(bullets.length / 2) || 1;
      const left = bullets.slice(0, mid);
      const right = bullets.slice(mid);
      const slots = colSlots(2);
      const cardY = BODY_Y;
      const cardH = SLIDE_H - cardY - MARGIN;
      return finish(theme.background, [
        rectShape(id(), "Top", 0, 0, SLIDE_W, 228600, theme.primary),
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
        ...slots.flatMap((slot, col) => [
          rectShape(id(), col === 0 ? "LeftCard" : "RightCard", slot.x, cardY, slot.w, cardH, theme.surface, "roundRect"),
          rectShape(id(), col === 0 ? "LeftAccent" : "RightAccent", slot.x, cardY, slot.w, 171450, accentAt(col)),
          textBox(
            id(),
            col === 0 ? "LeftBody" : "RightBody",
            slot.x + 171450,
            cardY + 342900,
            slot.w - 342900,
            cardH - 457200,
            (col === 0 ? left : right)
              .map((b, i) => bodyPara(b, 1800, theme.text, font, accentAt(i + col * 2)))
              .join("") || `<a:p/>`,
          ),
        ]),
      ]);
    }
    case "comparison": {
      const left = bullets[0] ?? "Option A";
      const right = bullets[1] ?? "Option B";
      const gap = 1371600;
      const slots = colSlots(2, MARGIN, gap);
      const cardY = BODY_Y;
      const cardH = SLIDE_H - cardY - MARGIN;
      const vsW = 914400;
      const vsX = slots[0]!.x + slots[0]!.w + (gap - vsW) / 2;
      const vsY = cardY + cardH / 2 - vsW / 2;
      return finish(theme.background, [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
        rectShape(id(), "Left", slots[0]!.x, cardY, slots[0]!.w, cardH, theme.primary, "roundRect"),
        rectShape(id(), "Right", slots[1]!.x, cardY, slots[1]!.w, cardH, theme.secondary, "roundRect"),
        rectShape(id(), "Vs", vsX, vsY, vsW, vsW, theme.accent, "ellipse"),
        textBox(
          id(),
          "VsText",
          vsX,
          vsY,
          vsW,
          vsW,
          centeredPara("VS", 1800, theme.textOnAccent, font, true),
          "ctr",
        ),
        textBox(
          id(),
          "LeftText",
          slots[0]!.x + 171450,
          cardY + 457200,
          slots[0]!.w - 342900,
          cardH - 914400,
          centeredPara(left, 2400, theme.textOnAccent, font, true),
          "ctr",
        ),
        textBox(
          id(),
          "RightText",
          slots[1]!.x + 171450,
          cardY + 457200,
          slots[1]!.w - 342900,
          cardH - 914400,
          centeredPara(right, 2400, theme.textOnAccent, font, true),
          "ctr",
        ),
      ]);
    }
    case "timeline": {
      const steps = bullets.slice(0, 5);
      const n = Math.max(steps.length, 1);
      const slots = colSlots(n);
      const node = 342900;
      const lineY = 2743200;
      const cardY = 3314700;
      const cardH = SLIDE_H - cardY - MARGIN;
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
      ];
      if (n > 1) {
        const lineX = slots[0]!.x + slots[0]!.w / 2;
        const lineW = slots[n - 1]!.x + slots[n - 1]!.w / 2 - lineX;
        shapes.push(rectShape(id(), "Line", lineX, lineY + node / 2 - 45720, lineW, 91440, theme.muted));
      }
      steps.forEach((step, i) => {
        const slot = slots[i]!;
        const nodeX = slot.x + slot.w / 2 - node / 2;
        shapes.push(
          textBox(
            id(),
            `Num${i}`,
            nodeX - 114300,
            2057400,
            node + 228600,
            571500,
            centeredPara(String(i + 1), 1800, theme.text, font, true),
            "ctr",
          ),
        );
        shapes.push(rectShape(id(), `Node${i}`, nodeX, lineY, node, node, accentAt(i), "ellipse"));
        shapes.push(rectShape(id(), `Card${i}`, slot.x, cardY, slot.w, cardH, theme.surface, "roundRect"));
        shapes.push(
          textBox(
            id(),
            `Step${i}`,
            slot.x + 114300,
            cardY + 171450,
            slot.w - 228600,
            cardH - 342900,
            bodyPara(step, 1500, theme.text, font),
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "process": {
      const steps = bullets.slice(0, 5);
      const rail = 342900;
      const rowH = 800100;
      const rowGap = 114300;
      const shapes: string[] = [
        rectShape(id(), "Side", 0, 0, rail, SLIDE_H, theme.primary),
        textBox(
          id(),
          "Title",
          rail + GUTTER,
          TITLE_Y,
          SLIDE_W - rail - GUTTER - MARGIN,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
      ];
      steps.forEach((step, i) => {
        const y = BODY_Y + i * (rowH + rowGap);
        const x = rail + GUTTER;
        const w = SLIDE_W - x - MARGIN;
        shapes.push(rectShape(id(), `Row${i}`, x, y, w, rowH, accentAt(i), "roundRect"));
        shapes.push(
          textBox(
            id(),
            `RowText${i}`,
            x + 171450,
            y,
            w - 342900,
            rowH,
            bodyPara(`${i + 1}. ${step}`, 1800, theme.textOnAccent, font),
            "ctr",
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "cards": {
      const cards = bullets.slice(0, 4);
      const slots = colSlots(Math.max(cards.length, 1));
      const cardY = BODY_Y;
      const cardH = SLIDE_H - cardY - MARGIN;
      const shapes: string[] = [
        rectShape(id(), "TopBar", 0, 0, SLIDE_W, 171450, theme.primary),
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
      ];
      cards.forEach((bullet, i) => {
        const slot = slots[i]!;
        shapes.push(rectShape(id(), `Card${i}`, slot.x, cardY, slot.w, cardH, accentAt(i), "roundRect"));
        shapes.push(
          textBox(
            id(),
            `CardText${i}`,
            slot.x + 171450,
            cardY + 228600,
            slot.w - 342900,
            cardH - 457200,
            bodyPara(bullet, 1600, theme.textOnAccent, font),
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "mosaic": {
      const tiles = bullets.slice(0, 4);
      while (tiles.length < 4) tiles.push("");
      const gridY = BODY_Y;
      const gridH = SLIDE_H - gridY - MARGIN;
      const tileH = (gridH - GUTTER) / 2;
      const tileW = (SLIDE_W - MARGIN * 2 - GUTTER) / 2;
      const positions = [
        [MARGIN, gridY],
        [MARGIN + tileW + GUTTER, gridY],
        [MARGIN, gridY + tileH + GUTTER],
        [MARGIN + tileW + GUTTER, gridY + tileH + GUTTER],
      ] as const;
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
      ];
      tiles.forEach((tile, i) => {
        const [x, y] = positions[i]!;
        shapes.push(rectShape(id(), `Tile${i}`, x, y, tileW, tileH, accentAt(i), "roundRect"));
        if (tile) {
          shapes.push(
            textBox(
              id(),
              `TileText${i}`,
              x + 171450,
              y + 228600,
              tileW - 342900,
              tileH - 457200,
              bodyPara(tile, 1800, theme.textOnAccent, font),
              "ctr",
            ),
          );
        }
      });
      return finish(theme.background, shapes);
    }
    case "agenda": {
      const items = bullets.slice(0, 6);
      const headerH = 1143000;
      const rowH = 685800;
      const rowGap = 114300;
      const shapes: string[] = [
        rectShape(id(), "Header", 0, 0, SLIDE_W, headerH, theme.primary),
        textBox(
          id(),
          "Title",
          MARGIN,
          228600,
          SLIDE_W - MARGIN * 2,
          685800,
          titlePara(slide.title, 3000, theme.textOnAccent, font),
        ),
      ];
      items.forEach((item, i) => {
        const y = headerH + 228600 + i * (rowH + rowGap);
        const num = 685800;
        shapes.push(rectShape(id(), `Num${i}`, MARGIN, y, num, rowH, accentAt(i), "roundRect"));
        shapes.push(
          textBox(
            id(),
            `NumText${i}`,
            MARGIN,
            y,
            num,
            rowH,
            centeredPara(String(i + 1), 1800, theme.textOnAccent, font, true),
            "ctr",
          ),
        );
        shapes.push(
          textBox(
            id(),
            `Item${i}`,
            MARGIN + num + GUTTER,
            y,
            SLIDE_W - MARGIN * 2 - num - GUTTER,
            rowH,
            bodyPara(item, 2000, theme.text, font),
            "ctr",
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "checklist": {
      const items = bullets.slice(0, 6);
      const rowH = 685800;
      const rowGap = 114300;
      const shapes: string[] = [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
        rectShape(id(), "Underline", MARGIN, TITLE_Y + TITLE_H - 57150, 2286000, 91440, theme.accent),
      ];
      items.forEach((item, i) => {
        const y = BODY_Y + i * (rowH + rowGap);
        const check = 342900;
        shapes.push(
          rectShape(id(), `Row${i}`, MARGIN, y, SLIDE_W - MARGIN * 2, rowH, theme.surface, "roundRect"),
        );
        shapes.push(
          rectShape(
            id(),
            `Check${i}`,
            MARGIN + 171450,
            y + (rowH - check) / 2,
            check,
            check,
            accentAt(i),
            "ellipse",
          ),
        );
        shapes.push(
          textBox(
            id(),
            `Item${i}`,
            MARGIN + 171450 + check + GUTTER,
            y,
            SLIDE_W - MARGIN * 2 - check - GUTTER - 342900,
            rowH,
            bodyPara(item, 1800, theme.text, font),
            "ctr",
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "banner": {
      const lead = bullets[0] ?? "";
      const rest = bullets.slice(1, 3);
      const bandY = 1943100;
      const bandH = 2286000;
      return finish(theme.background, [
        textBox(
          id(),
          "Title",
          MARGIN,
          TITLE_Y,
          SLIDE_W - MARGIN * 2,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
        rectShape(id(), "Banner", 0, bandY, SLIDE_W, bandH, theme.primary),
        rectShape(id(), "Stripe", 0, bandY, SLIDE_W, 171450, theme.secondary),
        textBox(
          id(),
          "Lead",
          MARGIN,
          bandY + 342900,
          SLIDE_W - MARGIN * 2,
          bandH - 514350,
          centeredPara(lead, 2800, theme.textOnAccent, font, true),
          "ctr",
        ),
        ...rest.map((b, i) =>
          textBox(
            id(),
            `Rest${i}`,
            MARGIN,
            bandY + bandH + 228600 + i * 571500,
            SLIDE_W - MARGIN * 2,
            514350,
            bodyPara(b, 1800, theme.text, font, accentAt(i)),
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
          ? [pictureShape(id(), "Illustration", "rId2", mediaX, 0, mediaW, SLIDE_H)]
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
      const panelY = BODY_Y;
      const panelH = SLIDE_H - panelY - MARGIN;
      return finish(theme.background, [
        rectShape(id(), "Rail", 0, 0, rail, SLIDE_H, accent),
        rectShape(
          id(),
          "Panel",
          rail + GUTTER,
          panelY,
          SLIDE_W - rail - GUTTER - MARGIN,
          panelH,
          theme.surface,
          "roundRect",
        ),
        textBox(
          id(),
          "Title",
          rail + GUTTER,
          TITLE_Y,
          SLIDE_W - rail - GUTTER - MARGIN,
          TITLE_H,
          titlePara(slide.title, 3000, theme.text, font),
        ),
        rectShape(
          id(),
          "Underline",
          rail + GUTTER,
          TITLE_Y + TITLE_H - 57150,
          2286000,
          91440,
          theme.accent,
        ),
        textBox(
          id(),
          "Body",
          rail + GUTTER + 171450,
          panelY + 171450,
          SLIDE_W - rail - GUTTER - MARGIN - 342900,
          panelH - 342900,
          bullets.map((bullet, i) => bodyPara(bullet, 2000, theme.text, font, accentAt(i))).join("") ||
            `<a:p><a:endParaRPr lang="en-US"/></a:p>`,
        ),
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
