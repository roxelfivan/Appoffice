import type { DeckStyleTokens } from "@apeoffice/shared";
import { cleanHex } from "./color.js";

/** Widescreen 16:9 canvas in EMU (13.333" × 7.5"). */
export const SLIDE_W = 12192000;
export const SLIDE_H = 6858000;
export const MARGIN = 685800; // 0.75"
export const GUTTER = 274320; // 0.3"
export const HEADER_Y = 365760;
export const HEADER_H = 777240;
export const BODY_Y = 1280160;
export const BODY_H = SLIDE_H - BODY_Y - 548640; // leave clean bottom footer margin
export const INSET = 152400;

export function escapeXml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

/**
 * Estimate CJK-aware display units (Han/fullwidth = 1.0, Latin = 0.55).
 * Prevents Chinese text clipping inside fixed EMU boxes.
 */
export function displayCharUnits(text: string): number {
  let units = 0;
  for (const ch of text) {
    if (/[\u2E80-\u9FFF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF]/.test(ch)) {
      units += 1;
    } else {
      units += 0.56;
    }
  }
  return units;
}

/** Compute an adaptive font size (hundredths of a pt) that fits inside (w, h). */
export function fitFontSizePt(
  text: string,
  wEmu: number,
  hEmu: number,
  preferredPt: number,
  minPt = 9,
): number {
  const units = Math.max(1, displayCharUnits(text));
  const EMU_PER_PT = 12700;
  for (let pt = preferredPt; pt >= minPt; pt -= 1) {
    const cols = Math.max(1, Math.floor((wEmu - INSET * 2) / (EMU_PER_PT * pt * 0.95)));
    const rows = Math.max(1, Math.floor((hEmu - INSET) / (EMU_PER_PT * pt * 1.28)));
    if (units <= cols * rows * 0.92) {
      return pt * 100;
    }
  }
  return minPt * 100;
}

export function fitBox(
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

export function shapeOff(x: number, y: number, w: number, h: number): string {
  const [fx, fy, fw, fh] = fitBox(x, y, w, h);
  return `<a:xfrm>
    <a:off x="${fx}" y="${fy}"/>
    <a:ext cx="${fw}" cy="${fh}"/>
  </a:xfrm>`;
}

export function solidFill(color: string): string {
  return `<a:solidFill><a:srgbClr val="${cleanHex(color)}"/></a:solidFill>`;
}

export function nvSp(id: number, name: string, txBox = false): string {
  return `<p:nvSpPr>
    <p:cNvPr id="${id}" name="${escapeXml(name)}"/>
    <p:cNvSpPr${txBox ? ' txBox="1"' : ""}/>
    <p:nvPr/>
  </p:nvSpPr>`;
}

export function rectShape(
  id: number,
  name: string,
  x: number,
  y: number,
  w: number,
  h: number,
  fill: string,
  opts: { prst?: string; stroke?: string; strokeW?: number } = {},
): string {
  const prst = opts.prst ?? "rect";
  const ln = opts.stroke
    ? `<a:ln w="${opts.strokeW ?? 12700}">${solidFill(opts.stroke)}</a:ln>`
    : `<a:ln><a:noFill/></a:ln>`;
  const avLst = prst === "roundRect" ? `<a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst>` : `<a:avLst/>`;
  return `<p:sp>
    ${nvSp(id, name)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:prstGeom prst="${prst}">${avLst}</a:prstGeom>
      ${fill ? solidFill(fill) : "<a:noFill/>"}
      ${ln}
    </p:spPr>
  </p:sp>`;
}

export function lineShape(
  id: number,
  name: string,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  color: string,
  widthEmu = 19050,
  dash: "solid" | "dash" = "solid",
): string {
  const x = Math.min(x1, x2);
  const y = Math.min(y1, y2);
  const w = Math.max(1, Math.abs(x2 - x1));
  const h = Math.max(1, Math.abs(y2 - y1));
  const flipH = x2 < x1 ? ' flipH="1"' : "";
  const flipV = y2 < y1 ? ' flipV="1"' : "";
  const dashXml = dash === "dash" ? `<a:prstDash val="dash"/>` : "";
  return `<p:cxnSp>
    <p:nvCxnSpPr>
      <p:cNvPr id="${id}" name="${escapeXml(name)}"/>
      <p:cNvCxnSpPr/>
      <p:nvPr/>
    </p:nvCxnSpPr>
    <p:spPr>
      <a:xfrm${flipH}${flipV}>
        <a:off x="${Math.round(x)}" y="${Math.round(y)}"/>
        <a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/>
      </a:xfrm>
      <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
      <a:ln w="${widthEmu}">${solidFill(color)}${dashXml}</a:ln>
    </p:spPr>
  </p:cxnSp>`;
}

export function runXml(
  text: string,
  opts: {
    size: number;
    bold?: boolean;
    color: string;
    font: string;
    lang?: string;
  },
): string {
  const b = opts.bold ? ' b="1"' : "";
  const lang = opts.lang ?? "en-US";
  return `<a:r>
    <a:rPr lang="${lang}" sz="${opts.size}"${b} dirty="0">
      <a:solidFill><a:srgbClr val="${cleanHex(opts.color)}"/></a:solidFill>
      <a:latin typeface="${escapeXml(opts.font)}"/>
      <a:ea typeface="${escapeXml(opts.font)}"/>
      <a:cs typeface="${escapeXml(opts.font)}"/>
    </a:rPr>
    <a:t>${escapeXml(text)}</a:t>
  </a:r>`;
}

export function paraXml(
  runs: string,
  align: "l" | "ctr" | "r" = "l",
  bulletColor?: string,
): string {
  if (bulletColor) {
    return `<a:p>
      <a:pPr algn="${align}" marL="240000" indent="-240000">
        <a:buFont typeface="Arial"/>
        <a:buClr><a:srgbClr val="${cleanHex(bulletColor)}"/></a:buClr>
        <a:buChar char="▪"/>
      </a:pPr>
      ${runs}
    </a:p>`;
  }
  return `<a:p><a:pPr algn="${align}"/>${runs}</a:p>`;
}

export function textBox(
  id: number,
  name: string,
  x: number,
  y: number,
  w: number,
  h: number,
  paragraphs: string,
  opts: {
    anchor?: "t" | "ctr" | "b";
    fill?: string;
    prst?: string;
    stroke?: string;
    strokeW?: number;
    lIns?: number;
    rIns?: number;
    tIns?: number;
    bIns?: number;
  } = {},
): string {
  const anchor = opts.anchor ?? "t";
  const prst = opts.prst ?? "rect";
  const fillXml = opts.fill ? solidFill(opts.fill) : "<a:noFill/>";
  const lnXml = opts.stroke
    ? `<a:ln w="${opts.strokeW ?? 12700}">${solidFill(opts.stroke)}</a:ln>`
    : `<a:ln><a:noFill/></a:ln>`;
  const avLst = prst === "roundRect" ? `<a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst>` : `<a:avLst/>`;
  const lIns = opts.lIns ?? INSET;
  const rIns = opts.rIns ?? INSET;
  const tIns = opts.tIns ?? 91440;
  const bIns = opts.bIns ?? 91440;
  return `<p:sp>
    ${nvSp(id, name, true)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:prstGeom prst="${prst}">${avLst}</a:prstGeom>
      ${fillXml}
      ${lnXml}
    </p:spPr>
    <p:txBody>
      <a:bodyPr wrap="square" lIns="${lIns}" tIns="${tIns}" rIns="${rIns}" bIns="${bIns}" anchor="${anchor}" vertOverflow="clip" horzOverflow="clip">
        <a:normAutofit/>
      </a:bodyPr>
      <a:lstStyle/>
      ${paragraphs || "<a:p/>"}
    </p:txBody>
  </p:sp>`;
}

export function pictureXml(
  id: number,
  name: string,
  embedId: string,
  x: number,
  y: number,
  w: number,
  h: number,
): string {
  const [fx, fy, fw, fh] = fitBox(x, y, w, h);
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

export function wrapSlideXml(bg: string, shapes: string[]): string {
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

/** Standard top header (accent strip + slide title + subtle divider) + bottom page number. */
export function slideChromeShapes(
  nextId: () => number,
  title: string,
  slideIndex: number,
  totalSlides: number,
  theme: DeckStyleTokens,
  lang: string,
  rightBound = SLIDE_W - MARGIN,
): string[] {
  const titleW = rightBound - MARGIN;
  const sz = fitFontSizePt(title, titleW, HEADER_H, 26, 16);
  const shapes: string[] = [
    rectShape(nextId(), "HeaderAccent", MARGIN, 250000, 548640, 54864, theme.primary),
    textBox(
      nextId(),
      "SlideTitle",
      MARGIN,
      HEADER_Y,
      titleW,
      HEADER_H,
      paraXml(
        runXml(title, {
          size: sz,
          bold: true,
          color: theme.text,
          font: theme.fontFamily,
          lang,
        }),
      ),
      { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
    ),
    rectShape(
      nextId(),
      "HeaderRule",
      MARGIN,
      HEADER_Y + HEADER_H + 30000,
      titleW,
      19050,
      theme.stroke,
    ),
    textBox(
      nextId(),
      "PageNum",
      SLIDE_W - MARGIN - 1100000,
      SLIDE_H - 420000,
      1100000,
      260000,
      paraXml(
        runXml(`${slideIndex + 1} / ${totalSlides}`, {
          size: 1000,
          color: theme.muted,
          font: theme.fontFamily,
          lang,
        }),
        "r",
      ),
      { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
    ),
  ];
  return shapes;
}
