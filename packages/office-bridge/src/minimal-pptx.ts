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

const SLIDE_W = 12192000;
const SLIDE_H = 6858000;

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
  return `<a:xfrm>
    <a:off x="${Math.round(x)}" y="${Math.round(y)}"/>
    <a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/>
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
): string {
  return `<p:sp>
    ${nvSp(id, name, true)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:noFill/>
    </p:spPr>
    <p:txBody>
      <a:bodyPr wrap="square" anchor="t"/>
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
      <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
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
      // Slidev cover + ppt-master dark full-bleed cover field.
      const subtitle = bullets[0] ?? theme.name;
      return finish(theme.primary, [
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                6858000,
                914400,
                4572000,
                4114800,
              ),
            ]
          : [
              rectShape(id(), "Orb", 9601200, 685800, 1828800, 1828800, theme.accent, "ellipse"),
            ]),
        rectShape(id(), "BottomBand", 0, SLIDE_H - 1143000, SLIDE_W, 1143000, theme.secondary),
        textBox(
          id(),
          "Title",
          914400,
          2057400,
          5486400,
          2514600,
          titlePara(slide.title, 5200, theme.textOnAccent, font),
        ),
        textBox(
          id(),
          "Subtitle",
          914400,
          4800600,
          5486400,
          800000,
          bodyPara(subtitle, 2000, theme.textOnAccent, font),
        ),
      ]);
    }
    case "intro": {
      // Slidev intro: oversized title + short supporting line.
      const subtitle = bullets[0] ?? theme.name;
      return finish(theme.background, [
        rectShape(id(), "TopRule", 914400, 1143000, 2286000, 91440, theme.primary),
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                8229600,
                1371600,
                3200400,
                4114800,
              ),
            ]
          : []),
        textBox(
          id(),
          "Title",
          914400,
          1600200,
          6858000,
          2743200,
          titlePara(slide.title, 5200, theme.text, font),
        ),
        textBox(
          id(),
          "Subtitle",
          914400,
          4572000,
          6858000,
          1143000,
          bodyPara(subtitle, 2400, theme.muted, font),
        ),
        ...bullets.slice(1, 3).map((b, i) =>
          textBox(
            id(),
            `Point${i}`,
            914400,
            5715000 + i * 400000,
            6858000,
            400000,
            bodyPara(b, 1600, theme.text, font, accentAt(i)),
          ),
        ),
      ]);
    }
    case "statement": {
      // Slidev statement: one centered idea, sparse field.
      const line = bullets[0] ?? slide.title;
      return finish(theme.background, [
        rectShape(id(), "AccentDot", 5715000, 914400, 685800, 685800, theme.accent, "ellipse"),
        textBox(
          id(),
          "Statement",
          1143000,
          2286000,
          9906000,
          2743200,
          titlePara(line, 4000, theme.text, font, "ctr"),
        ),
        textBox(
          id(),
          "Attr",
          1143000,
          5486400,
          9906000,
          685800,
          centeredPara(slide.title, 1600, theme.muted, font),
        ),
      ]);
    }
    case "fact": {
      // Slidev fact: giant centered metric.
      const hero = bullets[0] ?? "100%";
      const support = bullets[1] ?? slide.title;
      return finish(theme.background, [
        textBox(
          id(),
          "Hero",
          685800,
          1371600,
          10820400,
          3200400,
          centeredPara(hero, 8000, theme.primary, font, true),
        ),
        textBox(
          id(),
          "Support",
          1371600,
          4800600,
          9448800,
          1143000,
          centeredPara(support, 2400, theme.text, font, true),
        ),
        ...(bullets[2]
          ? [
              textBox(
                id(),
                "Extra",
                1371600,
                5943600,
                9448800,
                457200,
                centeredPara(bullets[2], 1600, theme.muted, font),
              ),
            ]
          : []),
      ]);
    }
    case "title": {
      const subtitle = bullets[0] ?? theme.name;
      return finish(theme.background, [
        rectShape(id(), "AccentRail", 0, 0, 914400, SLIDE_H, theme.primary),
        rectShape(id(), "AccentBand", 914400, 0, SLIDE_W - 914400, 457200, theme.secondary),
        rectShape(id(), "Orb", 10058400, 4572000, 1524000, 1524000, accentAt(2), "ellipse"),
        rectShape(id(), "Orb2", 9144000, 5486400, 914400, 914400, accentAt(1), "ellipse"),
        textBox(id(), "Title", 1371600, 2286000, 9144000, 2286000, titlePara(slide.title, 4800, theme.text, font)),
        textBox(id(), "Subtitle", 1371600, 4572000, 8229600, 1143000, bodyPara(subtitle, 2000, theme.muted, font)),
      ]);
    }
    case "title_split": {
      const subtitle = bullets[0] ?? theme.name;
      return finish(theme.surface, [
        rectShape(id(), "LeftPanel", 0, 0, 5486400, SLIDE_H, theme.primary),
        rectShape(id(), "Slash", 4800600, 0, 1371600, SLIDE_H, theme.secondary),
        rectShape(id(), "Dot", 914400, 5486400, 685800, 685800, theme.accent, "ellipse"),
        textBox(id(), "Brand", 685800, 2286000, 4114800, 2286000, titlePara(slide.title, 4000, theme.textOnAccent, font)),
        textBox(id(), "Sub", 6400800, 2743200, 5029200, 2286000, bodyPara(subtitle, 2200, theme.text, font)),
        ...bullets.slice(1, 3).map((b, i) =>
          textBox(id(), `Extra${i}`, 6400800, 4572000 + i * 457200, 5029200, 400000, bodyPara(b, 1600, theme.muted, font, accentAt(i))),
        ),
      ]);
    }
    case "section":
      return finish(theme.primary, [
        rectShape(id(), "AccentStripe", 0, SLIDE_H - 685800, SLIDE_W, 685800, theme.secondary),
        rectShape(id(), "Dot", 457200, 457200, 457200, 457200, theme.accent, "ellipse"),
        textBox(id(), "Title", 914400, 2286000, 10363200, 2286000, titlePara(slide.title, 4400, theme.textOnAccent, font, "ctr")),
        ...(bullets[0]
          ? [textBox(id(), "Body", 1371600, 4114800, 9448800, 1143000, centeredPara(bullets[0], 2000, theme.textOnAccent, font))]
          : []),
      ]);
    case "big_number": {
      const hero = bullets[0] ?? "100%";
      const support = bullets.slice(1, 3);
      return finish(theme.background, [
        rectShape(id(), "Block", 0, 0, 4572000, SLIDE_H, theme.primary),
        rectShape(id(), "Ribbon", 4572000, 5486400, SLIDE_W - 4572000, 1371600, theme.secondary),
        textBox(id(), "Title", 5029200, 685800, 6400800, 914400, titlePara(slide.title, 2800, theme.text, font)),
        textBox(id(), "Hero", 457200, 2057400, 3657600, 2743200, centeredPara(hero, 7200, theme.textOnAccent, font, true)),
        ...support.map((b, i) =>
          textBox(id(), `Support${i}`, 5029200, 2057400 + i * 1143000, 6400800, 914400, bodyPara(b, 2000, theme.text, font, accentAt(i))),
        ),
      ]);
    }
    case "quote": {
      const quote = bullets[0] ?? slide.title;
      return finish(theme.background, [
        rectShape(id(), "Bar", 914400, 1714500, 274320, 3429000, theme.primary),
        rectShape(id(), "Chip", 914400, 914400, 1371600, 457200, theme.accent, "roundRect"),
        textBox(id(), "Mark", 1371600, 2057400, 9601200, 914400, titlePara("“", 7200, theme.primary, font)),
        textBox(id(), "Quote", 1600200, 2743200, 9601200, 2286000, bodyPara(quote, 2800, theme.text, font)),
        textBox(id(), "Attr", 1600200, 5486400, 9601200, 685800, bodyPara(slide.title, 1800, theme.muted, font)),
      ]);
    }
    case "two_column": {
      const mid = Math.ceil(bullets.length / 2) || 1;
      const left = bullets.slice(0, mid);
      const right = bullets.slice(mid);
      return finish(theme.background, [
        rectShape(id(), "Top", 0, 0, SLIDE_W, 274320, theme.primary),
        textBox(id(), "Title", 685800, 457200, 10820400, 914400, titlePara(slide.title, 3200, theme.text, font)),
        rectShape(id(), "LeftCard", 685800, 1714500, 5029200, 4114800, theme.surface, "roundRect"),
        rectShape(id(), "LeftAccent", 685800, 1714500, 5029200, 228600, accentAt(0)),
        rectShape(id(), "RightCard", 6400800, 1714500, 5029200, 4114800, theme.surface, "roundRect"),
        rectShape(id(), "RightAccent", 6400800, 1714500, 5029200, 228600, accentAt(1)),
        textBox(
          id(),
          "LeftBody",
          914400,
          2286000,
          4572000,
          3200400,
          left.map((b, i) => bodyPara(b, 1800, theme.text, font, accentAt(i))).join("") || `<a:p/>`,
        ),
        textBox(
          id(),
          "RightBody",
          6629400,
          2286000,
          4572000,
          3200400,
          right.map((b, i) => bodyPara(b, 1800, theme.text, font, accentAt(i + 2))).join("") || `<a:p/>`,
        ),
      ]);
    }
    case "comparison": {
      const left = bullets[0] ?? "Option A";
      const right = bullets[1] ?? "Option B";
      return finish(theme.background, [
        textBox(id(), "Title", 685800, 457200, 10820400, 914400, titlePara(slide.title, 3200, theme.text, font)),
        rectShape(id(), "Left", 685800, 1714500, 5029200, 4114800, theme.primary, "roundRect"),
        rectShape(id(), "Right", 6400800, 1714500, 5029200, 4114800, theme.secondary, "roundRect"),
        rectShape(id(), "Vs", 5486400, 3429000, 1143000, 914400, theme.accent, "ellipse"),
        textBox(id(), "VsText", 5486400, 3657600, 1143000, 457200, centeredPara("VS", 2000, theme.textOnAccent, font, true)),
        textBox(id(), "LeftText", 914400, 2743200, 4572000, 2286000, centeredPara(left, 2400, theme.textOnAccent, font, true)),
        textBox(id(), "RightText", 6629400, 2743200, 4572000, 2286000, centeredPara(right, 2400, theme.textOnAccent, font, true)),
      ]);
    }
    case "timeline": {
      const steps = bullets.slice(0, 5);
      const margin = 685800;
      const gap = 228600;
      const stepW =
        (SLIDE_W - margin * 2 - gap * Math.max(steps.length - 1, 0)) /
        Math.max(steps.length, 1);
      const shapes: string[] = [
        textBox(id(), "Title", margin, 457200, SLIDE_W - margin * 2, 914400, titlePara(slide.title, 3200, theme.text, font)),
        rectShape(id(), "Line", margin + stepW / 2, 3200400, SLIDE_W - margin * 2 - stepW, 91440, theme.muted),
      ];
      steps.forEach((step, i) => {
        const x = margin + i * (stepW + gap);
        shapes.push(rectShape(id(), `Node${i}`, x + stepW / 2 - 228600, 2971800, 457200, 457200, accentAt(i), "ellipse"));
        shapes.push(rectShape(id(), `Card${i}`, x, 3886200, stepW, 2057400, theme.surface, "roundRect"));
        shapes.push(
          textBox(id(), `Step${i}`, x + 114300, 4114800, stepW - 228600, 1600200, bodyPara(step, 1500, theme.text, font)),
        );
        shapes.push(
          textBox(id(), `Num${i}`, x + stepW / 2 - 228600, 2286000, 457200, 457200, centeredPara(String(i + 1), 1800, theme.text, font, true)),
        );
      });
      return finish(theme.background, shapes);
    }
    case "process": {
      const steps = bullets.slice(0, 5);
      const shapes: string[] = [
        rectShape(id(), "Side", 0, 0, 685800, SLIDE_H, theme.primary),
        textBox(id(), "Title", 1143000, 365760, 10287000, 914400, titlePara(slide.title, 3200, theme.text, font)),
      ];
      steps.forEach((step, i) => {
        const y = 1371600 + i * 1005840;
        const x = 1143000 + (i % 2) * 457200;
        shapes.push(rectShape(id(), `Row${i}`, x, y, 9601200, 822960, accentAt(i), "roundRect"));
        shapes.push(
          textBox(
            id(),
            `RowText${i}`,
            x + 228600,
            y + 171450,
            9144000,
            548640,
            bodyPara(`${i + 1}. ${step}`, 1800, theme.textOnAccent, font),
          ),
        );
      });
      return finish(theme.background, shapes);
    }
    case "cards": {
      const cards = bullets.slice(0, 4);
      const gap = 228600;
      const margin = 685800;
      const cardW =
        (SLIDE_W - margin * 2 - gap * Math.max(cards.length - 1, 0)) /
        Math.max(cards.length, 1);
      const shapes: string[] = [
        rectShape(id(), "TopBar", 0, 0, SLIDE_W, 274320, theme.primary),
        textBox(id(), "Title", margin, 457200, SLIDE_W - margin * 2, 1143000, titlePara(slide.title, 3200, theme.text, font)),
      ];
      cards.forEach((bullet, i) => {
        const x = margin + i * (cardW + gap);
        shapes.push(rectShape(id(), `Card${i}`, x, 2057400, cardW, 3657600, accentAt(i), "roundRect"));
        shapes.push(
          textBox(id(), `CardText${i}`, x + 137160, 2286000, cardW - 274320, 3200400, bodyPara(bullet, 1600, theme.textOnAccent, font)),
        );
      });
      return finish(theme.background, shapes);
    }
    case "mosaic": {
      const tiles = bullets.slice(0, 4);
      while (tiles.length < 4) tiles.push("");
      const positions = [
        [685800, 1371600],
        [6400800, 1371600],
        [685800, 4114800],
        [6400800, 4114800],
      ] as const;
      const shapes: string[] = [
        textBox(id(), "Title", 685800, 365760, 10820400, 800000, titlePara(slide.title, 3000, theme.text, font)),
      ];
      tiles.forEach((tile, i) => {
        const [x, y] = positions[i]!;
        shapes.push(rectShape(id(), `Tile${i}`, x, y, 5029200, 2286000, accentAt(i), "roundRect"));
        if (tile) {
          shapes.push(
            textBox(id(), `TileText${i}`, x + 228600, y + 457200, 4572000, 1371600, bodyPara(tile, 1800, theme.textOnAccent, font)),
          );
        }
      });
      return finish(theme.background, shapes);
    }
    case "agenda": {
      const items = bullets.slice(0, 6);
      const shapes: string[] = [
        rectShape(id(), "Header", 0, 0, SLIDE_W, 1371600, theme.primary),
        textBox(id(), "Title", 685800, 365760, 10820400, 800000, titlePara(slide.title, 3200, theme.textOnAccent, font)),
      ];
      items.forEach((item, i) => {
        const y = 1714500 + i * 800100;
        shapes.push(rectShape(id(), `Num${i}`, 685800, y, 685800, 685800, accentAt(i), "roundRect"));
        shapes.push(
          textBox(id(), `NumText${i}`, 685800, y + 114300, 685800, 457200, centeredPara(String(i + 1), 1800, theme.textOnAccent, font, true)),
        );
        shapes.push(textBox(id(), `Item${i}`, 1600200, y + 114300, 9601200, 457200, bodyPara(item, 2000, theme.text, font)));
      });
      return finish(theme.background, shapes);
    }
    case "checklist": {
      const items = bullets.slice(0, 6);
      const shapes: string[] = [
        textBox(id(), "Title", 685800, 365760, 10820400, 914400, titlePara(slide.title, 3200, theme.text, font)),
        rectShape(id(), "Underline", 685800, 1143000, 2286000, 91440, theme.accent),
      ];
      items.forEach((item, i) => {
        const y = 1485900 + i * 822960;
        shapes.push(rectShape(id(), `Row${i}`, 685800, y, 10820400, 685800, theme.surface, "roundRect"));
        shapes.push(rectShape(id(), `Check${i}`, 914400, y + 171450, 342900, 342900, accentAt(i), "ellipse"));
        shapes.push(textBox(id(), `Item${i}`, 1485900, y + 171450, 9601200, 400000, bodyPara(item, 1800, theme.text, font)));
      });
      return finish(theme.background, shapes);
    }
    case "banner": {
      const lead = bullets[0] ?? "";
      const rest = bullets.slice(1, 4);
      return finish(theme.background, [
        textBox(id(), "Title", 685800, 457200, 10820400, 914400, titlePara(slide.title, 3200, theme.text, font)),
        rectShape(id(), "Banner", 0, 2057400, SLIDE_W, 2286000, theme.primary),
        rectShape(id(), "Stripe", 0, 2057400, SLIDE_W, 228600, theme.secondary),
        textBox(id(), "Lead", 914400, 2514600, 10363200, 1371600, centeredPara(lead, 3200, theme.textOnAccent, font, true)),
        ...rest.map((b, i) =>
          textBox(id(), `Rest${i}`, 914400, 4572000 + i * 457200, 10363200, 400000, bodyPara(b, 1800, theme.text, font, accentAt(i))),
        ),
      ]);
    }
    case "split_media": {
      const left = bullets.slice(0, Math.ceil(bullets.length / 2) || 1);
      const rightNote = bullets[bullets.length - 1] ?? theme.name;
      return finish(theme.background, [
        textBox(id(), "Title", 685800, 365760, 5486400, 914400, titlePara(slide.title, 3000, theme.text, font)),
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                6858000,
                0,
                5334000,
                SLIDE_H,
              ),
            ]
          : [
              rectShape(id(), "Media", 6858000, 0, 5334000, SLIDE_H, theme.primary),
              rectShape(id(), "MediaOrb", 8229600, 4114800, 2286000, 2286000, theme.secondary, "ellipse"),
            ]),
        textBox(id(), "MediaLabel", 7315200, 5486400, 4114800, 800000, centeredPara(rightNote, 1800, theme.textOnAccent, font, true)),
        textBox(
          id(),
          "Body",
          685800,
          1485900,
          5486400,
          4572000,
          left.map((b, i) => bodyPara(b, 2000, theme.text, font, accentAt(i))).join("") || `<a:p/>`,
        ),
      ]);
    }
    case "closing": {
      const cta = bullets[0] ?? "Thank you";
      return finish(theme.background, [
        rectShape(id(), "Hero", 0, 0, SLIDE_W, 4114800, theme.primary),
        ...(showPicture
          ? [
              pictureShape(
                id(),
                "Illustration",
                "rId2",
                8229600,
                457200,
                3200400,
                3200400,
              ),
            ]
          : [
              rectShape(id(), "AccentCorner", SLIDE_W - 2286000, 0, 2286000, 2286000, theme.secondary),
            ]),
        textBox(id(), "Title", 914400, 1371600, 6858000, 1714500, titlePara(slide.title, 4000, theme.textOnAccent, font)),
        textBox(id(), "CTA", 914400, 4800600, 9144000, 1143000, titlePara(cta, 2400, theme.text, font)),
        ...bullets.slice(1, 3).map((bullet, i) =>
          textBox(id(), `Point${i}`, 914400, 5486400 + i * 457200, 9144000, 400000, bodyPara(bullet, 1600, theme.muted, font, accentAt(i))),
        ),
      ]);
    }
    case "content":
    default: {
      const accent = accentAt(index);
      return finish(theme.background, [
        rectShape(id(), "Rail", 0, 0, 457200, SLIDE_H, accent),
        rectShape(id(), "Panel", 685800, 1371600, 10820400, 4800600, theme.surface, "roundRect"),
        rectShape(id(), "Underline", 685800, 1143000, 2743200, 91440, theme.accent),
        textBox(id(), "Title", 685800, 365760, 10820400, 914400, titlePara(slide.title, 3200, theme.text, font)),
        textBox(
          id(),
          "Body",
          914400,
          1600200,
          10058400,
          4343400,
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
