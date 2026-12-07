import type { DeckStyleTokens, SlideComponent } from "@apeoffice/shared";
import { containBox } from "../image-size.js";
import { accentColorAt, mixHex, readableTextOn } from "./color.js";
import { renderChartShapes } from "./charts.js";
import {
  BODY_H,
  BODY_Y,
  escapeXml,
  fitBox,
  fitFontSizePt,
  GUTTER,
  INSET,
  lineShape,
  MARGIN,
  paraXml,
  pictureXml,
  rectShape,
  runXml,
  SLIDE_H,
  SLIDE_W,
  slideChromeShapes,
  solidFill,
  textBox,
  wrapSlideXml,
} from "./xml-primitives.js";

export type ComponentRenderImage = {
  rId: string;
  width?: number;
  height?: number;
};

function colGrid(
  count: number,
  x: number,
  w: number,
  gap = GUTTER,
): Array<{ x: number; w: number }> {
  const n = Math.max(1, count);
  const colW = (w - gap * (n - 1)) / n;
  return Array.from({ length: n }, (_, i) => ({
    x: x + i * (colW + gap),
    w: colW,
  }));
}

function tableXml(
  id: number,
  name: string,
  x: number,
  y: number,
  w: number,
  h: number,
  headers: string[],
  rows: string[][],
  theme: DeckStyleTokens,
  lang: string,
): string {
  const [fx, fy, fw, fh] = fitBox(x, y, w, h);
  const cols = Math.max(1, headers.length);
  const colW = Math.floor(fw / cols);
  const totalRows = 1 + rows.length;
  const rowH = Math.max(360000, Math.floor(fh / Math.max(1, totalRows)));

  const gridCols = headers.map(() => `<a:gridCol w="${colW}"/>`).join("");
  const border = (color: string) =>
    `<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr">${solidFill(color)}</a:ln>`;
  const cellBorders = (color: string) =>
    `<a:lnL w="9525">${solidFill(color)}</a:lnL><a:lnR w="9525">${solidFill(color)}</a:lnR><a:lnT w="9525">${solidFill(color)}</a:lnT><a:lnB w="9525">${solidFill(color)}</a:lnB>`;

  const headerTextColor = readableTextOn(theme.primary, theme);
  const headerCells = headers
    .map((hdr) => {
      const sz = fitFontSizePt(hdr, colW - 80000, rowH, 13, 9);
      return `<a:tc>
        <a:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          ${paraXml(
            runXml(hdr, {
              size: sz,
              bold: true,
              color: headerTextColor,
              font: theme.fontFamily,
              lang,
            }),
          )}
        </a:txBody>
        <a:tcPr anchor="ctr" marL="114300" marR="114300" marT="68580" marB="68580">
          ${cellBorders(theme.primary)}
          ${solidFill(theme.primary)}
        </a:tcPr>
      </a:tc>`;
    })
    .join("");

  const altBg = mixHex(theme.surface, theme.background, 0.55);
  const bodyRows = rows
    .map((row, rIdx) => {
      const bg = rIdx % 2 === 0 ? theme.surface : altBg;
      const tcColor = readableTextOn(bg, theme);
      const cells = headers
        .map((_, cIdx) => {
          const val = row[cIdx] ?? "—";
          const sz = fitFontSizePt(val, colW - 80000, rowH, 12, 9);
          return `<a:tc>
            <a:txBody>
              <a:bodyPr/>
              <a:lstStyle/>
              ${paraXml(
                runXml(val, {
                  size: sz,
                  bold: cIdx === 0,
                  color: tcColor,
                  font: theme.fontFamily,
                  lang,
                }),
              )}
            </a:txBody>
            <a:tcPr anchor="ctr" marL="114300" marR="114300" marT="57150" marB="57150">
              ${cellBorders(theme.stroke)}
              ${solidFill(bg)}
            </a:tcPr>
          </a:tc>`;
        })
        .join("");
      return `<a:tr h="${rowH}">${cells}</a:tr>`;
    })
    .join("");

  void border;
  return `<p:graphicFrame>
    <p:nvGraphicFramePr>
      <p:cNvPr id="${id}" name="${escapeXml(name)}"/>
      <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
      <p:nvPr/>
    </p:nvGraphicFramePr>
    <p:xfrm><a:off x="${fx}" y="${fy}"/><a:ext cx="${fw}" cy="${fh}"/></p:xfrm>
    <a:graphic>
      <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
        <a:tbl>
          <a:tblPr firstRow="1" bandRow="1"/>
          <a:tblGrid>${gridCols}</a:tblGrid>
          <a:tr h="${rowH}">${headerCells}</a:tr>
          ${bodyRows}
        </a:tbl>
      </a:graphicData>
    </a:graphic>
  </p:graphicFrame>`;
}

export function renderComponentToSlideXml(
  component: SlideComponent,
  options: {
    theme: DeckStyleTokens;
    slideIndex: number;
    totalSlides: number;
    lang: string;
    image?: ComponentRenderImage;
  },
): string {
  const { theme, slideIndex, totalSlides, lang, image } = options;
  let seq = 2;
  const nextId = () => seq++;

  const hasSidePhoto =
    Boolean(image) &&
    !["cover", "section", "closing", "split_media", "statement", "quote"].includes(
      component.type,
    );
  const photoSlotX = 7863840;
  const bodyRight = hasSidePhoto ? photoSlotX - GUTTER : SLIDE_W - MARGIN;
  const bodyW = bodyRight - MARGIN;

  const maybeSidePhoto = (): string[] => {
    if (!hasSidePhoto || !image) return [];
    const slotW = SLIDE_W - photoSlotX - MARGIN;
    const [px, py, pw, ph] = containBox(
      photoSlotX,
      BODY_Y,
      slotW,
      BODY_H,
      image.width,
      image.height,
    );
    return [
      rectShape(nextId(), "PhotoFrame", photoSlotX, BODY_Y, slotW, BODY_H, theme.surface, {
        prst: "roundRect",
        stroke: theme.stroke,
      }),
      pictureXml(nextId(), "SlidePhoto", image.rId, px, py, pw, ph),
    ];
  };

  switch (component.type) {
    case "cover": {
      const bg = theme.primary;
      const fg = readableTextOn(bg, theme);
      const textW = image ? 6200000 : SLIDE_W - MARGIN * 2;
      const shapes: string[] = [
        rectShape(nextId(), "BottomRibbon", 0, SLIDE_H - 720000, SLIDE_W, 720000, theme.secondary),
        rectShape(nextId(), "AccentPill", MARGIN, 1480000, 960000, 80000, theme.accent),
      ];
      if (component.kicker) {
        shapes.push(
          textBox(
            nextId(),
            "Kicker",
            MARGIN,
            1140000,
            textW,
            280000,
            paraXml(
              runXml(component.kicker, {
                size: 1300,
                bold: true,
                color: theme.accent,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { anchor: "b", lIns: 0, rIns: 0 },
          ),
        );
      }
      shapes.push(
        textBox(
          nextId(),
          "CoverTitle",
          MARGIN,
          1720000,
          textW,
          2100000,
          paraXml(
            runXml(component.title, {
              size: fitFontSizePt(component.title, textW, 2100000, 42, 24),
              bold: true,
              color: fg,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { anchor: "t", lIns: 0, rIns: 0 },
        ),
      );
      if (component.subtitle) {
        shapes.push(
          textBox(
            nextId(),
            "CoverSubtitle",
            MARGIN,
            4050000,
            textW,
            1100000,
            paraXml(
              runXml(component.subtitle, {
                size: fitFontSizePt(component.subtitle, textW, 1100000, 19, 13),
                color: fg,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { anchor: "t", lIns: 0, rIns: 0 },
          ),
        );
      }
      if (image) {
        const imgX = MARGIN + textW + GUTTER;
        const imgW = SLIDE_W - imgX - MARGIN;
        const [px, py, pw, ph] = containBox(
          imgX,
          MARGIN,
          imgW,
          SLIDE_H - MARGIN * 2 - 720000,
          image.width,
          image.height,
        );
        shapes.push(pictureXml(nextId(), "CoverPhoto", image.rId, px, py, pw, ph));
      } else {
        shapes.push(
          rectShape(
            nextId(),
            "CoverOrb",
            SLIDE_W - MARGIN - 2000000,
            MARGIN,
            2000000,
            2000000,
            theme.accent,
            { prst: "ellipse" },
          ),
        );
      }
      return wrapSlideXml(bg, shapes);
    }

    case "section": {
      const bg = theme.primary;
      const fg = readableTextOn(bg, theme);
      const numText = component.number ?? String(slideIndex + 1).padStart(2, "0");
      const shapes: string[] = [
        rectShape(nextId(), "Stripe", 0, SLIDE_H - 420000, SLIDE_W, 420000, theme.secondary),
        textBox(
          nextId(),
          "SectionNum",
          MARGIN,
          1350000,
          1800000,
          1300000,
          paraXml(
            runXml(numText, {
              size: 6400,
              bold: true,
              color: theme.accent,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { lIns: 0, rIns: 0 },
        ),
        textBox(
          nextId(),
          "SectionTitle",
          MARGIN,
          2700000,
          SLIDE_W - MARGIN * 2,
          1500000,
          paraXml(
            runXml(component.title, {
              size: fitFontSizePt(component.title, SLIDE_W - MARGIN * 2, 1500000, 38, 22),
              bold: true,
              color: fg,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { lIns: 0, rIns: 0 },
        ),
      ];
      if (component.lead) {
        shapes.push(
          textBox(
            nextId(),
            "SectionLead",
            MARGIN,
            4350000,
            SLIDE_W - MARGIN * 2,
            900000,
            paraXml(
              runXml(component.lead, {
                size: 1800,
                color: fg,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      }
      return wrapSlideXml(bg, shapes);
    }

    case "statement": {
      const bg = theme.primary;
      const fg = readableTextOn(bg, theme);
      const shapes: string[] = [
        rectShape(nextId(), "Rule", MARGIN, 1550000, 1200000, 91440, theme.accent),
      ];
      if (component.kicker) {
        shapes.push(
          textBox(
            nextId(),
            "Kicker",
            MARGIN,
            1150000,
            SLIDE_W - MARGIN * 2,
            320000,
            paraXml(
              runXml(component.kicker, {
                size: 1300,
                bold: true,
                color: theme.accent,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      }
      shapes.push(
        textBox(
          nextId(),
          "StatementText",
          MARGIN,
          1860000,
          SLIDE_W - MARGIN * 2,
          2900000,
          paraXml(
            runXml(component.statement, {
              size: fitFontSizePt(component.statement, SLIDE_W - MARGIN * 2, 2900000, 36, 20),
              bold: true,
              color: fg,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { anchor: "ctr", lIns: 0, rIns: 0 },
        ),
      );
      if (component.support) {
        shapes.push(
          textBox(
            nextId(),
            "StatementSupport",
            MARGIN,
            5100000,
            SLIDE_W - MARGIN * 2,
            800000,
            paraXml(
              runXml(component.support, {
                size: 1600,
                color: fg,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      }
      return wrapSlideXml(bg, shapes);
    }

    case "quote": {
      const shapes: string[] = [
        rectShape(nextId(), "QuoteBar", MARGIN, 1650000, 180000, 3300000, theme.primary),
        textBox(
          nextId(),
          "QuoteMark",
          MARGIN + 320000,
          1200000,
          800000,
          700000,
          paraXml(
            runXml("“", {
              size: 6400,
              bold: true,
              color: theme.accent,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { lIns: 0, rIns: 0 },
        ),
        textBox(
          nextId(),
          "QuoteBody",
          MARGIN + 360000,
          1850000,
          SLIDE_W - MARGIN * 2 - 420000,
          2700000,
          paraXml(
            runXml(component.quote, {
              size: fitFontSizePt(component.quote, SLIDE_W - MARGIN * 2 - 420000, 2700000, 28, 16),
              bold: true,
              color: theme.text,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { anchor: "ctr", lIns: 0, rIns: 0 },
        ),
      ];
      if (component.attribution) {
        shapes.push(
          textBox(
            nextId(),
            "QuoteAttr",
            MARGIN + 360000,
            4750000,
            SLIDE_W - MARGIN * 2 - 420000,
            500000,
            paraXml(
              runXml(`— ${component.attribution}`, {
                size: 1600,
                color: theme.muted,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      }
      return wrapSlideXml(theme.background, shapes);
    }

    case "agenda": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const items = component.items.slice(0, 6);
      const count = Math.max(1, items.length);
      const gap = 160000;
      const rowH = (BODY_H - gap * (count - 1)) / count;

      items.forEach((item, idx) => {
        const ry = BODY_Y + idx * (rowH + gap);
        const accent = accentColorAt(theme, idx);
        const numOnAccent = readableTextOn(accent, theme);
        const badgeW = Math.min(720000, rowH);
        const textX = MARGIN + badgeW + 180000;
        const textW = bodyW - badgeW - 260000;
        const bodyText = item.detail ? `${item.label} — ${item.detail}` : item.label;
        shapes.push(
          rectShape(nextId(), `AgendaCard${idx}`, MARGIN, ry, bodyW, rowH, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          textBox(
            nextId(),
            `AgendaNum${idx}`,
            MARGIN,
            ry,
            badgeW,
            rowH,
            paraXml(
              runXml(String(idx + 1).padStart(2, "0"), {
                size: 1800,
                bold: true,
                color: numOnAccent,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", fill: accent, prst: "roundRect", lIns: 0, rIns: 0 },
          ),
          textBox(
            nextId(),
            `AgendaText${idx}`,
            textX,
            ry,
            textW,
            rowH,
            paraXml(
              runXml(bodyText, {
                size: fitFontSizePt(bodyText, textW, rowH, 16, 11),
                bold: true,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { anchor: "ctr", lIns: 0, rIns: 0 },
          ),
        );
      });
      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "kpi_row": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const metrics = component.metrics.slice(0, 4);
      const hasTakeaway = Boolean(component.takeaway);
      const takeawayH = hasTakeaway ? 640000 : 0;
      const cardsH = BODY_H - (hasTakeaway ? takeawayH + GUTTER : 0);
      const cols = colGrid(metrics.length, MARGIN, bodyW);

      cols.forEach((col, idx) => {
        const m = metrics[idx]!;
        const accent = accentColorAt(theme, idx);
        shapes.push(
          rectShape(nextId(), `KpiCard${idx}`, col.x, BODY_Y, col.w, cardsH, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          rectShape(nextId(), `KpiTop${idx}`, col.x, BODY_Y, col.w, 100000, accent),
          textBox(
            nextId(),
            `KpiVal${idx}`,
            col.x + INSET,
            BODY_Y + 420000,
            col.w - INSET * 2,
            1350000,
            paraXml(
              runXml(m.value, {
                size: fitFontSizePt(m.value, col.w - INSET * 2, 1350000, 40, 20),
                bold: true,
                color: accent,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", lIns: 0, rIns: 0 },
          ),
          textBox(
            nextId(),
            `KpiLbl${idx}`,
            col.x + INSET,
            BODY_Y + 1900000,
            col.w - INSET * 2,
            Math.max(600000, cardsH - 2500000),
            paraXml(
              runXml(m.label, {
                size: fitFontSizePt(m.label, col.w - INSET * 2, 1000000, 16, 11),
                bold: true,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "t", lIns: 0, rIns: 0 },
          ),
        );
        if (m.delta) {
          shapes.push(
            textBox(
              nextId(),
              `KpiDelta${idx}`,
              col.x + INSET,
              BODY_Y + cardsH - 540000,
              col.w - INSET * 2,
              360000,
              paraXml(
                runXml(m.delta, {
                  size: 1200,
                  bold: true,
                  color: theme.muted,
                  font: theme.fontFamily,
                  lang,
                }),
                "ctr",
              ),
              { anchor: "ctr", lIns: 0, rIns: 0 },
            ),
          );
        }
      });

      if (component.takeaway) {
        const ty = BODY_Y + cardsH + GUTTER;
        const fill = mixHex(theme.surface, theme.primary, 0.08);
        shapes.push(
          rectShape(nextId(), "KpiTakeaway", MARGIN, ty, bodyW, takeawayH, fill, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          textBox(
            nextId(),
            "KpiTakeawayText",
            MARGIN + INSET,
            ty,
            bodyW - INSET * 2,
            takeawayH,
            paraXml(
              runXml(component.takeaway, {
                size: 1400,
                bold: true,
                color: readableTextOn(fill, theme),
                font: theme.fontFamily,
                lang,
              }),
            ),
            { anchor: "ctr", lIns: 0, rIns: 0 },
          ),
        );
      }

      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "chart": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      shapes.push(
        ...renderChartShapes(nextId, component, theme, lang, {
          x: MARGIN,
          y: BODY_Y,
          w: bodyW,
          h: BODY_H,
        }),
      );
      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "timeline": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const steps = component.steps.slice(0, 6);
      const cols = colGrid(steps.length, MARGIN, bodyW, 180000);
      const trackY = BODY_Y + 460000;
      const nodeSize = 260000;

      if (cols.length > 1) {
        const x1 = cols[0]!.x + cols[0]!.w / 2;
        const x2 = cols[cols.length - 1]!.x + cols[cols.length - 1]!.w / 2;
        shapes.push(
          lineShape(nextId(), "TimelineAxis", x1, trackY, x2, trackY, theme.stroke, 28575),
        );
      }

      cols.forEach((col, idx) => {
        const step = steps[idx]!;
        const accent = accentColorAt(theme, idx);
        const onAccent = readableTextOn(accent, theme);
        const cx = col.x + col.w / 2;
        const cardY = trackY + 260000;
        const cardH = BODY_Y + BODY_H - cardY;

        shapes.push(
          textBox(
            nextId(),
            `TimeBadge${idx}`,
            col.x,
            BODY_Y,
            col.w,
            300000,
            paraXml(
              runXml(step.time, {
                size: fitFontSizePt(step.time, col.w, 300000, 12, 9),
                bold: true,
                color: onAccent,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", fill: accent, prst: "roundRect", lIns: 40000, rIns: 40000 },
          ),
          rectShape(
            nextId(),
            `TimeNode${idx}`,
            cx - nodeSize / 2,
            trackY - nodeSize / 2,
            nodeSize,
            nodeSize,
            accent,
            { prst: "ellipse", stroke: theme.background, strokeW: 25400 },
          ),
          rectShape(nextId(), `TimeCard${idx}`, col.x, cardY, col.w, cardH, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          textBox(
            nextId(),
            `TimeLabel${idx}`,
            col.x + 110000,
            cardY + 140000,
            col.w - 220000,
            step.detail ? 950000 : cardH - 280000,
            paraXml(
              runXml(step.label, {
                size: fitFontSizePt(step.label, col.w - 220000, 950000, 15, 11),
                bold: true,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
        if (step.detail) {
          shapes.push(
            textBox(
              nextId(),
              `TimeDetail${idx}`,
              col.x + 110000,
              cardY + 1150000,
              col.w - 220000,
              Math.max(400000, cardH - 1290000),
              paraXml(
                runXml(step.detail, {
                  size: fitFontSizePt(step.detail, col.w - 220000, cardH - 1290000, 13, 10),
                  color: theme.muted,
                  font: theme.fontFamily,
                  lang,
                }),
              ),
              { lIns: 0, rIns: 0 },
            ),
          );
        }
      });

      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "process": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const stages = component.stages.slice(0, 5);
      const isVertical = component.orientation === "vertical" || stages.length >= 5;

      if (isVertical) {
        const count = Math.max(1, stages.length);
        const gap = 150000;
        const rowH = (BODY_H - gap * (count - 1)) / count;
        stages.forEach((st, idx) => {
          const ry = BODY_Y + idx * (rowH + gap);
          const accent = accentColorAt(theme, idx);
          const onAccent = readableTextOn(accent, theme);
          const pillW = 2400000;
          const descX = MARGIN + pillW + 180000;
          const descW = bodyW - pillW - 180000;
          shapes.push(
            textBox(
              nextId(),
              `LayerName${idx}`,
              MARGIN,
              ry,
              pillW,
              rowH,
              paraXml(
                runXml(`${idx + 1}. ${st.name}`, {
                  size: fitFontSizePt(`${idx + 1}. ${st.name}`, pillW - 160000, rowH, 15, 11),
                  bold: true,
                  color: onAccent,
                  font: theme.fontFamily,
                  lang,
                }),
              ),
              { anchor: "ctr", fill: accent, prst: "roundRect" },
            ),
            textBox(
              nextId(),
              `LayerDetail${idx}`,
              descX,
              ry,
              descW,
              rowH,
              paraXml(
                runXml(st.detail ?? "", {
                  size: fitFontSizePt(st.detail ?? "", descW - 160000, rowH, 14, 10),
                  color: theme.text,
                  font: theme.fontFamily,
                  lang,
                }),
              ),
              { anchor: "ctr", fill: theme.surface, stroke: theme.stroke, prst: "roundRect" },
            ),
          );
        });
      } else {
        const cols = colGrid(stages.length, MARGIN, bodyW, 240000);
        cols.forEach((col, idx) => {
          const st = stages[idx]!;
          const accent = accentColorAt(theme, idx);
          const onAccent = readableTextOn(accent, theme);
          const hdrH = 820000;
          shapes.push(
            rectShape(nextId(), `StageCard${idx}`, col.x, BODY_Y, col.w, BODY_H, theme.surface, {
              prst: "roundRect",
              stroke: theme.stroke,
            }),
            textBox(
              nextId(),
              `StageHead${idx}`,
              col.x,
              BODY_Y,
              col.w,
              hdrH,
              paraXml(
                runXml(`0${idx + 1} · ${st.name}`, {
                  size: fitFontSizePt(`0${idx + 1} · ${st.name}`, col.w - 160000, hdrH, 16, 11),
                  bold: true,
                  color: onAccent,
                  font: theme.fontFamily,
                  lang,
                }),
                "ctr",
              ),
              { anchor: "ctr", fill: accent, prst: "roundRect" },
            ),
            textBox(
              nextId(),
              `StageBody${idx}`,
              col.x + 120000,
              BODY_Y + hdrH + 160000,
              col.w - 240000,
              BODY_H - hdrH - 320000,
              paraXml(
                runXml(st.detail ?? "", {
                  size: fitFontSizePt(st.detail ?? "", col.w - 240000, BODY_H - hdrH - 320000, 15, 11),
                  color: theme.text,
                  font: theme.fontFamily,
                  lang,
                }),
              ),
              { lIns: 0, rIns: 0 },
            ),
          );
        });
      }

      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "comparison": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const vsGap = 760000;
      const cols = colGrid(2, MARGIN, bodyW, vsGap);
      const hdrH = 680000;

      const sides = [
        { data: component.left, col: cols[0]!, fill: theme.primary },
        { data: component.right, col: cols[1]!, fill: theme.secondary },
      ];
      sides.forEach((side, sIdx) => {
        const onFill = readableTextOn(side.fill, theme);
        const bodyParas = side.data.points
          .slice(0, 5)
          .map((pt) =>
            paraXml(
              runXml(pt, {
                size: 1500,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
              "l",
              side.fill,
            ),
          )
          .join("");
        shapes.push(
          rectShape(nextId(), `CmpCard${sIdx}`, side.col.x, BODY_Y, side.col.w, BODY_H, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          textBox(
            nextId(),
            `CmpHead${sIdx}`,
            side.col.x,
            BODY_Y,
            side.col.w,
            hdrH,
            paraXml(
              runXml(side.data.heading, {
                size: fitFontSizePt(side.data.heading, side.col.w - 160000, hdrH, 20, 13),
                bold: true,
                color: onFill,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", fill: side.fill, prst: "roundRect" },
          ),
          textBox(
            nextId(),
            `CmpBody${sIdx}`,
            side.col.x + 180000,
            BODY_Y + hdrH + 180000,
            side.col.w - 360000,
            BODY_H - hdrH - 320000,
            bodyParas,
            { lIns: 0, rIns: 0 },
          ),
        );
      });

      const vsSize = 620000;
      const vsX = cols[0]!.x + cols[0]!.w + (vsGap - vsSize) / 2;
      const vsY = BODY_Y + BODY_H / 2 - vsSize / 2;
      shapes.push(
        textBox(
          nextId(),
          "VsCircle",
          vsX,
          vsY,
          vsSize,
          vsSize,
          paraXml(
            runXml("VS", {
              size: 1500,
              bold: true,
              color: readableTextOn(theme.accent, theme),
              font: theme.fontFamily,
              lang,
            }),
            "ctr",
          ),
          { anchor: "ctr", fill: theme.accent, prst: "ellipse", lIns: 0, rIns: 0 },
        ),
      );

      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "matrix_2x2": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const axisOffset = component.yLabel ? 420000 : 0;
      const bottomOffset = component.xLabel ? 360000 : 0;
      const gridX = MARGIN + axisOffset;
      const gridW = bodyW - axisOffset;
      const gridH = BODY_H - bottomOffset;
      const colW = (gridW - GUTTER) / 2;
      const rowH = (gridH - GUTTER) / 2;

      if (component.yLabel) {
        shapes.push(
          textBox(
            nextId(),
            "MatrixY",
            MARGIN,
            BODY_Y,
            axisOffset - 80000,
            gridH,
            paraXml(
              runXml(component.yLabel, {
                size: 1200,
                bold: true,
                color: theme.muted,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", lIns: 0, rIns: 0 },
          ),
        );
      }
      if (component.xLabel) {
        shapes.push(
          textBox(
            nextId(),
            "MatrixX",
            gridX,
            BODY_Y + gridH + 60000,
            gridW,
            bottomOffset - 60000,
            paraXml(
              runXml(component.xLabel, {
                size: 1200,
                bold: true,
                color: theme.muted,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", lIns: 0, rIns: 0 },
          ),
        );
      }

      component.quadrants.slice(0, 4).forEach((q, idx) => {
        const c = idx % 2;
        const r = Math.floor(idx / 2);
        const qx = gridX + c * (colW + GUTTER);
        const qy = BODY_Y + r * (rowH + GUTTER);
        const accent = accentColorAt(theme, idx);
        shapes.push(
          rectShape(nextId(), `QuadBg${idx}`, qx, qy, colW, rowH, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          rectShape(nextId(), `QuadBar${idx}`, qx, qy, 85000, rowH, accent),
          textBox(
            nextId(),
            `QuadTitle${idx}`,
            qx + 180000,
            qy + 120000,
            colW - 280000,
            420000,
            paraXml(
              runXml(q.title, {
                size: fitFontSizePt(q.title, colW - 280000, 420000, 16, 11),
                bold: true,
                color: accent,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
          textBox(
            nextId(),
            `QuadBody${idx}`,
            qx + 180000,
            qy + 560000,
            colW - 280000,
            rowH - 680000,
            paraXml(
              runXml(q.body, {
                size: fitFontSizePt(q.body, colW - 280000, rowH - 680000, 14, 10),
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      });

      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "table": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const noteH = component.note ? 340000 : 0;
      const tblH = BODY_H - (noteH ? noteH + 140000 : 0);
      shapes.push(
        tableXml(
          nextId(),
          "DataTable",
          MARGIN,
          BODY_Y,
          bodyW,
          tblH,
          component.headers,
          component.rows,
          theme,
          lang,
        ),
      );
      if (component.note) {
        shapes.push(
          textBox(
            nextId(),
            "TableNote",
            MARGIN,
            BODY_Y + tblH + 120000,
            bodyW,
            noteH,
            paraXml(
              runXml(component.note, {
                size: 1100,
                color: theme.muted,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      }
      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "cards": {
      const shapes = slideChromeShapes(nextId, component.title, slideIndex, totalSlides, theme, lang, bodyRight);
      const cards = component.cards.slice(0, 4);
      const cols = colGrid(cards.length, MARGIN, bodyW);
      cols.forEach((col, idx) => {
        const card = cards[idx]!;
        const accent = accentColorAt(theme, idx);
        shapes.push(
          rectShape(nextId(), `CardBg${idx}`, col.x, BODY_Y, col.w, BODY_H, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          rectShape(nextId(), `CardTop${idx}`, col.x, BODY_Y, col.w, 100000, accent),
          textBox(
            nextId(),
            `CardHead${idx}`,
            col.x + INSET,
            BODY_Y + 240000,
            col.w - INSET * 2,
            900000,
            paraXml(
              runXml(card.heading, {
                size: fitFontSizePt(card.heading, col.w - INSET * 2, 900000, 18, 12),
                bold: true,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
          textBox(
            nextId(),
            `CardBody${idx}`,
            col.x + INSET,
            BODY_Y + 1220000,
            col.w - INSET * 2,
            BODY_H - 1400000,
            paraXml(
              runXml(card.body, {
                size: fitFontSizePt(card.body, col.w - INSET * 2, BODY_H - 1400000, 14, 10),
                color: theme.muted,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      });
      shapes.push(...maybeSidePhoto());
      return wrapSlideXml(theme.background, shapes);
    }

    case "split_media": {
      const mediaX = 6500000;
      const mediaW = SLIDE_W - mediaX - MARGIN;
      const textW = mediaX - MARGIN - GUTTER;
      const shapes = slideChromeShapes(
        nextId,
        component.title,
        slideIndex,
        totalSlides,
        theme,
        lang,
        mediaX - GUTTER,
      );
      const pts = component.points.slice(0, 5);
      const paras = pts
        .map((pt, idx) =>
          paraXml(
            runXml(pt, {
              size: fitFontSizePt(pt, textW - 240000, BODY_H / Math.max(1, pts.length), 16, 11),
              color: theme.text,
              font: theme.fontFamily,
              lang,
            }),
            "l",
            accentColorAt(theme, idx),
          ),
        )
        .join("");
      shapes.push(
        textBox(
          nextId(),
          "SplitBody",
          MARGIN,
          BODY_Y,
          textW,
          BODY_H,
          paras,
          { fill: theme.surface, stroke: theme.stroke, prst: "roundRect" },
        ),
      );
      if (image) {
        const capH = component.caption ? 560000 : 0;
        const picH = BODY_H - (capH ? capH + 120000 : 0);
        const [px, py, pw, ph] = containBox(
          mediaX,
          BODY_Y,
          mediaW,
          picH,
          image.width,
          image.height,
        );
        shapes.push(
          rectShape(nextId(), "SplitMediaBg", mediaX, BODY_Y, mediaW, picH, theme.surface, {
            prst: "roundRect",
            stroke: theme.stroke,
          }),
          pictureXml(nextId(), "SplitPhoto", image.rId, px, py, pw, ph),
        );
      } else {
        shapes.push(
          rectShape(nextId(), "SplitVisualBg", mediaX, BODY_Y, mediaW, BODY_H, theme.primary, {
            prst: "roundRect",
          }),
          rectShape(
            nextId(),
            "SplitOrb",
            mediaX + mediaW / 2 - 900000,
            BODY_Y + BODY_H / 2 - 900000,
            1800000,
            1800000,
            theme.accent,
            { prst: "ellipse" },
          ),
        );
      }
      if (component.caption) {
        shapes.push(
          textBox(
            nextId(),
            "SplitCaption",
            mediaX,
            BODY_Y + BODY_H - 520000,
            mediaW,
            520000,
            paraXml(
              runXml(component.caption, {
                size: 1200,
                bold: true,
                color: theme.muted,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "ctr", lIns: 0, rIns: 0 },
          ),
        );
      }
      return wrapSlideXml(theme.background, shapes);
    }

    case "closing": {
      const heroH = 3400000;
      const heroFg = readableTextOn(theme.primary, theme);
      const shapes: string[] = [
        rectShape(nextId(), "ClosingHero", 0, 0, SLIDE_W, heroH, theme.primary),
        rectShape(nextId(), "ClosingAccent", 0, heroH, SLIDE_W, 91440, theme.accent),
        textBox(
          nextId(),
          "ClosingTitle",
          MARGIN,
          1050000,
          image ? 7000000 : SLIDE_W - MARGIN * 2,
          1800000,
          paraXml(
            runXml(component.title, {
              size: fitFontSizePt(component.title, SLIDE_W - MARGIN * 2, 1800000, 38, 22),
              bold: true,
              color: heroFg,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { anchor: "ctr", lIns: 0, rIns: 0 },
        ),
      ];
      if (image) {
        const picW = 2800000;
        const [px, py, pw, ph] = containBox(
          SLIDE_W - MARGIN - picW,
          350000,
          picW,
          heroH - 700000,
          image.width,
          image.height,
        );
        shapes.push(pictureXml(nextId(), "ClosingPhoto", image.rId, px, py, pw, ph));
      }
      if (component.cta) {
        shapes.push(
          textBox(
            nextId(),
            "ClosingCTA",
            MARGIN,
            heroH + 360000,
            SLIDE_W - MARGIN * 2,
            720000,
            paraXml(
              runXml(component.cta, {
                size: 2200,
                bold: true,
                color: theme.primary,
                font: theme.fontFamily,
                lang,
              }),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      }
      (component.points ?? []).slice(0, 3).forEach((pt, idx) => {
        shapes.push(
          textBox(
            nextId(),
            `ClosingPt${idx}`,
            MARGIN,
            heroH + 1150000 + idx * 460000,
            SLIDE_W - MARGIN * 2,
            420000,
            paraXml(
              runXml(pt, {
                size: 1500,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
              "l",
              accentColorAt(theme, idx),
            ),
            { lIns: 0, rIns: 0 },
          ),
        );
      });
      return wrapSlideXml(theme.background, shapes);
    }
  }
}
