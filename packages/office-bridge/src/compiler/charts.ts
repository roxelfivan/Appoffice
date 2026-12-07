import type { DeckStyleTokens, SlideComponent } from "@apeoffice/shared";
import { accentColorAt, mixHex, readableTextOn } from "./color.js";
import {
  BODY_H,
  BODY_Y,
  fitFontSizePt,
  lineShape,
  MARGIN,
  nvSp,
  paraXml,
  rectShape,
  runXml,
  shapeOff,
  SLIDE_W,
  solidFill,
  textBox,
} from "./xml-primitives.js";

type ChartComponent = Extract<SlideComponent, { type: "chart" }>;

function niceMax(rawMax: number): number {
  if (rawMax <= 0) return 10;
  const exp = Math.floor(Math.log10(rawMax));
  const base = 10 ** exp;
  const frac = rawMax / base;
  let niceFrac = 10;
  if (frac <= 1.1) niceFrac = 1.2;
  else if (frac <= 1.5) niceFrac = 1.5;
  else if (frac <= 2) niceFrac = 2;
  else if (frac <= 2.5) niceFrac = 2.5;
  else if (frac <= 3) niceFrac = 3;
  else if (frac <= 5) niceFrac = 5;
  else if (frac <= 8) niceFrac = 8;
  return niceFrac * base;
}

function formatNum(v: number, unit?: string): string {
  const abs = Math.abs(v);
  let numStr: string;
  if (Number.isInteger(v)) numStr = v.toLocaleString("en-US");
  else if (abs >= 100) numStr = Math.round(v).toLocaleString("en-US");
  else numStr = Number(v.toFixed(1)).toString();
  if (!unit) return numStr;
  if (/^[$€£¥]$/.test(unit)) return `${unit}${numStr}`;
  return `${numStr}${unit}`;
}

function custPolygonShape(
  id: number,
  name: string,
  x: number,
  y: number,
  w: number,
  h: number,
  points: Array<{ x: number; y: number }>,
  fill: string,
  stroke?: string,
): string {
  if (points.length < 3) return "";
  const pathCommands = points
    .map((pt, idx) =>
      idx === 0
        ? `<a:moveTo><a:pt x="${Math.round(pt.x)}" y="${Math.round(pt.y)}"/></a:moveTo>`
        : `<a:lnTo><a:pt x="${Math.round(pt.x)}" y="${Math.round(pt.y)}"/></a:lnTo>`,
    )
    .join("");
  const ln = stroke
    ? `<a:ln w="12700">${solidFill(stroke)}</a:ln>`
    : `<a:ln><a:noFill/></a:ln>`;
  return `<p:sp>
    ${nvSp(id, name)}
    <p:spPr>
      ${shapeOff(x, y, w, h)}
      <a:custGeom>
        <a:avLst/>
        <a:gdLst/>
        <a:ahLst/>
        <a:cxnLst/>
        <a:rect l="l" t="t" r="r" b="b"/>
        <a:pathLst>
          <a:path w="${Math.round(w)}" h="${Math.round(h)}">
            ${pathCommands}
            <a:close/>
          </a:path>
        </a:pathLst>
      </a:custGeom>
      ${solidFill(fill)}
      ${ln}
    </p:spPr>
  </p:sp>`;
}

export function renderChartShapes(
  nextId: () => number,
  chart: ChartComponent,
  theme: DeckStyleTokens,
  lang: string,
  bounds?: { x: number; y: number; w: number; h: number },
): string[] {
  const boxX = bounds?.x ?? MARGIN;
  const boxY = bounds?.y ?? BODY_Y;
  const boxW = bounds?.w ?? SLIDE_W - MARGIN * 2;
  const boxH = bounds?.h ?? BODY_H;
  const shapes: string[] = [];

  // Optional takeaway callout banner at the top of the chart area
  let chartY = boxY;
  let chartH = boxH;
  if (chart.takeaway) {
    const calloutH = 480000;
    const fill = mixHex(theme.surface, theme.primary, 0.08);
    const txtColor = readableTextOn(fill, theme);
    shapes.push(
      rectShape(nextId(), "TakeawayCard", boxX, chartY, boxW, calloutH, fill, {
        prst: "roundRect",
        stroke: theme.stroke,
      }),
      rectShape(nextId(), "TakeawayBar", boxX, chartY, 76200, calloutH, theme.primary),
      textBox(
        nextId(),
        "TakeawayText",
        boxX + 140000,
        chartY,
        boxW - 200000,
        calloutH,
        paraXml(
          runXml(chart.takeaway, {
            size: fitFontSizePt(chart.takeaway, boxW - 240000, calloutH, 14, 10),
            bold: true,
            color: txtColor,
            font: theme.fontFamily,
            lang,
          }),
        ),
        { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
    );
    chartY += calloutH + 180000;
    chartH -= calloutH + 180000;
  }

  // Card backing container for crisp visual framing
  shapes.push(
    rectShape(nextId(), "ChartFrame", boxX, chartY, boxW, chartH, theme.surface, {
      prst: "roundRect",
      stroke: theme.stroke,
    }),
  );

  const innerX = boxX + 260000;
  const innerY = chartY + 200000;
  const innerW = boxW - 520000;
  const innerH = chartH - 360000;

  if (chart.chartType === "donut") {
    return [
      ...shapes,
      ...renderDonutChart(nextId, chart, theme, lang, innerX, innerY, innerW, innerH),
    ];
  }

  if (chart.chartType === "waterfall") {
    return [
      ...shapes,
      ...renderWaterfallChart(nextId, chart, theme, lang, innerX, innerY, innerW, innerH),
    ];
  }

  // Bar or Line Cartesian chart
  const legendH = chart.series.length > 1 ? 300000 : 0;
  if (chart.series.length > 1) {
    let lx = innerX + 700000;
    chart.series.forEach((s, idx) => {
      const col = accentColorAt(theme, idx);
      shapes.push(
        rectShape(nextId(), `LegendSwatch${idx}`, lx, innerY + 60000, 140000, 140000, col, {
          prst: "roundRect",
        }),
        textBox(
          nextId(),
          `LegendLabel${idx}`,
          lx + 180000,
          innerY,
          1700000,
          legendH,
          paraXml(
            runXml(s.name, {
              size: 1100,
              bold: true,
              color: theme.text,
              font: theme.fontFamily,
              lang,
            }),
          ),
          { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
        ),
      );
      lx += 1950000;
    });
  }

  const yAxisW = 780000;
  const xAxisH = 440000;
  const plotX = innerX + yAxisW;
  const plotY = innerY + legendH + 140000;
  const plotW = Math.max(1200000, innerW - yAxisW - 120000);
  const plotH = Math.max(900000, innerH - legendH - xAxisH - 180000);

  const allVals = chart.series.flatMap((s) => s.values);
  const maxVal = niceMax(Math.max(1, ...allVals, 0));
  const minVal = Math.min(0, ...allVals);
  const span = Math.max(1, maxVal - minVal);
  const yTicks = 4;

  // Gridlines & Y-axis labels
  for (let t = 0; t <= yTicks; t++) {
    const frac = t / yTicks;
    const tickVal = minVal + span * frac;
    const gy = plotY + plotH - frac * plotH;
    shapes.push(
      lineShape(
        nextId(),
        `GridY${t}`,
        plotX,
        gy,
        plotX + plotW,
        gy,
        t === 0 ? theme.muted : theme.stroke,
        t === 0 ? 15875 : 9525,
        t === 0 ? "solid" : "dash",
      ),
      textBox(
        nextId(),
        `YTick${t}`,
        innerX,
        gy - 140000,
        yAxisW - 90000,
        280000,
        paraXml(
          runXml(formatNum(tickVal, chart.unit), {
            size: 1000,
            color: theme.muted,
            font: theme.fontFamily,
            lang,
          }),
          "r",
        ),
        { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
    );
  }

  const catCount = Math.max(1, chart.categories.length);
  const catSlotW = plotW / catCount;
  const zeroY = plotY + plotH - ((0 - minVal) / span) * plotH;

  // X-axis category labels
  chart.categories.forEach((cat, cIdx) => {
    const cx = plotX + cIdx * catSlotW;
    const lblSize = fitFontSizePt(cat, catSlotW - 40000, xAxisH, 12, 9);
    shapes.push(
      textBox(
        nextId(),
        `XLabel${cIdx}`,
        cx + 20000,
        plotY + plotH + 45000,
        catSlotW - 40000,
        xAxisH - 45000,
        paraXml(
          runXml(cat, {
            size: lblSize,
            bold: true,
            color: theme.text,
            font: theme.fontFamily,
            lang,
          }),
          "ctr",
        ),
        { anchor: "t", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
    );
  });

  if (chart.chartType === "line") {
    chart.series.forEach((s, sIdx) => {
      const col = accentColorAt(theme, sIdx);
      const pts = s.values.map((val, cIdx) => ({
        x: plotX + (cIdx + 0.5) * catSlotW,
        y: plotY + plotH - ((val - minVal) / span) * plotH,
        val,
      }));
      for (let i = 0; i < pts.length - 1; i++) {
        const p0 = pts[i]!;
        const p1 = pts[i + 1]!;
        shapes.push(
          lineShape(nextId(), `Seg${sIdx}_${i}`, p0.x, p0.y, p1.x, p1.y, col, 31750),
        );
      }
      pts.forEach((pt, cIdx) => {
        const nodeSize = 130000;
        shapes.push(
          rectShape(
            nextId(),
            `Dot${sIdx}_${cIdx}`,
            pt.x - nodeSize / 2,
            pt.y - nodeSize / 2,
            nodeSize,
            nodeSize,
            col,
            { prst: "ellipse", stroke: theme.surface, strokeW: 19050 },
          ),
          textBox(
            nextId(),
            `Val${sIdx}_${cIdx}`,
            pt.x - 360000,
            Math.max(plotY - 220000, pt.y - 290000),
            720000,
            230000,
            paraXml(
              runXml(formatNum(pt.val, chart.unit), {
                size: 1000,
                bold: true,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "b", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
          ),
        );
      });
    });
  } else {
    // Vertical Bar / Grouped Bar
    const seriesCount = Math.max(1, chart.series.length);
    const groupPad = catSlotW * 0.18;
    const groupW = catSlotW - groupPad * 2;
    const barGap = seriesCount > 1 ? Math.min(60000, groupW * 0.08) : 0;
    const barW = Math.max(140000, (groupW - barGap * (seriesCount - 1)) / seriesCount);

    chart.series.forEach((s, sIdx) => {
      const col = accentColorAt(theme, sIdx);
      s.values.forEach((val, cIdx) => {
        const bx = plotX + cIdx * catSlotW + groupPad + sIdx * (barW + barGap);
        const valY = plotY + plotH - ((val - minVal) / span) * plotH;
        const top = Math.min(zeroY, valY);
        const barH = Math.max(36000, Math.abs(zeroY - valY));
        shapes.push(
          rectShape(nextId(), `Bar${sIdx}_${cIdx}`, bx, top, barW, barH, col, {
            prst: "roundRect",
          }),
          textBox(
            nextId(),
            `BarVal${sIdx}_${cIdx}`,
            bx - 90000,
            Math.max(plotY - 230000, top - 250000),
            barW + 180000,
            230000,
            paraXml(
              runXml(formatNum(val, chart.unit), {
                size: seriesCount > 2 ? 950 : 1100,
                bold: true,
                color: theme.text,
                font: theme.fontFamily,
                lang,
              }),
              "ctr",
            ),
            { anchor: "b", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
          ),
        );
      });
    });
  }

  return shapes;
}

function renderDonutChart(
  nextId: () => number,
  chart: ChartComponent,
  theme: DeckStyleTokens,
  lang: string,
  x: number,
  y: number,
  w: number,
  h: number,
): string[] {
  const shapes: string[] = [];
  const vals = (chart.series[0]?.values ?? []).map((v) => Math.max(0, v));
  const total = vals.reduce((a, b) => a + b, 0) || 1;

  const ringSize = Math.min(h - 120000, w * 0.44);
  const cx = x + ringSize / 2 + 120000;
  const cy = y + h / 2;
  const rOuter = ringSize / 2;
  const rInner = rOuter * 0.56;
  const boxLeft = cx - rOuter;
  const boxTop = cy - rOuter;
  const boxSize = rOuter * 2;

  let startAngle = -Math.PI / 2;
  vals.forEach((val, idx) => {
    const sweep = (val / total) * Math.PI * 2;
    if (sweep <= 0.01) return;
    const steps = Math.max(6, Math.ceil((sweep / (Math.PI * 2)) * 72));
    const pts: Array<{ x: number; y: number }> = [];
    for (let s = 0; s <= steps; s++) {
      const a = startAngle + (sweep * s) / steps;
      pts.push({
        x: rOuter + rOuter * Math.cos(a),
        y: rOuter + rOuter * Math.sin(a),
      });
    }
    for (let s = steps; s >= 0; s--) {
      const a = startAngle + (sweep * s) / steps;
      pts.push({
        x: rOuter + rInner * Math.cos(a),
        y: rOuter + rInner * Math.sin(a),
      });
    }
    shapes.push(
      custPolygonShape(
        nextId(),
        `DonutSlice${idx}`,
        boxLeft,
        boxTop,
        boxSize,
        boxSize,
        pts,
        accentColorAt(theme, idx),
        theme.surface,
      ),
    );
    startAngle += sweep;
  });

  // Center total callout
  const totalLabel = formatNum(total, chart.unit);
  shapes.push(
    textBox(
      nextId(),
      "DonutCenterTotal",
      cx - rInner * 0.85,
      cy - 340000,
      rInner * 1.7,
      460000,
      paraXml(
        runXml(totalLabel, {
          size: fitFontSizePt(totalLabel, rInner * 1.7, 460000, 24, 14),
          bold: true,
          color: theme.text,
          font: theme.fontFamily,
          lang,
        }),
        "ctr",
      ),
      { anchor: "b", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
    ),
    textBox(
      nextId(),
      "DonutCenterSub",
      cx - rInner * 0.85,
      cy + 120000,
      rInner * 1.7,
      260000,
      paraXml(
        runXml(chart.series[0]?.name || "Total", {
          size: 1100,
          color: theme.muted,
          font: theme.fontFamily,
          lang,
        }),
        "ctr",
      ),
      { anchor: "t", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
    ),
  );

  // Right-hand structured legend
  const legendX = boxLeft + boxSize + 480000;
  const legendW = Math.max(1800000, x + w - legendX);
  const count = Math.max(1, chart.categories.length);
  const rowH = Math.min(540000, (h - 100000) / count);
  const startY = y + (h - rowH * count) / 2;

  chart.categories.forEach((cat, idx) => {
    const val = vals[idx] ?? 0;
    const pct = Math.round((val / total) * 1000) / 10;
    const ry = startY + idx * rowH;
    const col = accentColorAt(theme, idx);
    shapes.push(
      rectShape(nextId(), `DonutRowBg${idx}`, legendX, ry + 35000, legendW, rowH - 70000, theme.background, {
        prst: "roundRect",
      }),
      rectShape(nextId(), `DonutRowDot${idx}`, legendX + 120000, ry + rowH / 2 - 90000, 180000, 180000, col, {
        prst: "ellipse",
      }),
      textBox(
        nextId(),
        `DonutRowCat${idx}`,
        legendX + 360000,
        ry + 35000,
        legendW * 0.54,
        rowH - 70000,
        paraXml(
          runXml(cat, {
            size: fitFontSizePt(cat, legendW * 0.54, rowH - 70000, 14, 10),
            bold: true,
            color: theme.text,
            font: theme.fontFamily,
            lang,
          }),
        ),
        { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
      textBox(
        nextId(),
        `DonutRowVal${idx}`,
        legendX + legendW * 0.62,
        ry + 35000,
        legendW * 0.34,
        rowH - 70000,
        paraXml(
          runXml(`${formatNum(val, chart.unit)} (${pct}%)`, {
            size: 1300,
            bold: true,
            color: theme.primary,
            font: theme.fontFamily,
            lang,
          }),
          "r",
        ),
        { anchor: "ctr", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
    );
  });

  return shapes;
}

function renderWaterfallChart(
  nextId: () => number,
  chart: ChartComponent,
  theme: DeckStyleTokens,
  lang: string,
  x: number,
  y: number,
  w: number,
  h: number,
): string[] {
  const shapes: string[] = [];
  const vals = chart.series[0]?.values ?? [];
  const cats = chart.categories;
  const count = Math.max(1, cats.length);

  // Compute cumulative floating segments (last item acts as total when > 0 and >= running sum, or append Total)
  let running = 0;
  const segments = vals.map((v, idx) => {
    const isLastTotal = idx === vals.length - 1 && vals.length >= 3 && Math.abs(v - running) < Math.abs(running) * 0.05;
    if (idx === 0 || isLastTotal) {
      const low = Math.min(0, v);
      const high = Math.max(0, v);
      if (idx === 0) running = v;
      return { low, high, val: v, isTotal: true };
    }
    const prev = running;
    running += v;
    return {
      low: Math.min(prev, running),
      high: Math.max(prev, running),
      val: v,
      isTotal: false,
    };
  });

  const maxY = niceMax(Math.max(1, ...segments.map((s) => s.high)));
  const minY = Math.min(0, ...segments.map((s) => s.low));
  const span = Math.max(1, maxY - minY);

  const plotY = y + 240000;
  const xAxisH = 440000;
  const plotH = Math.max(900000, h - xAxisH - 280000);
  const slotW = w / count;
  const barW = Math.min(1100000, slotW * 0.58);
  const zeroY = plotY + plotH - ((0 - minY) / span) * plotH;

  shapes.push(
    lineShape(nextId(), "WfZero", x, zeroY, x + w, zeroY, theme.muted, 12700),
  );

  segments.forEach((seg, idx) => {
    const bx = x + idx * slotW + (slotW - barW) / 2;
    const topY = plotY + plotH - ((seg.high - minY) / span) * plotH;
    const botY = plotY + plotH - ((seg.low - minY) / span) * plotH;
    const bh = Math.max(40000, botY - topY);
    const fill = seg.isTotal
      ? theme.primary
      : seg.val >= 0
        ? accentColorAt(theme, 1)
        : theme.secondary;

    if (idx > 0 && !seg.isTotal) {
      const prevSeg = segments[idx - 1]!;
      const prevEndY =
        prevSeg.val >= 0 || prevSeg.isTotal
          ? plotY + plotH - ((prevSeg.high - minY) / span) * plotH
          : plotY + plotH - ((prevSeg.low - minY) / span) * plotH;
      const prevRightX = x + (idx - 1) * slotW + (slotW + barW) / 2;
      shapes.push(
        lineShape(nextId(), `WfLink${idx}`, prevRightX, prevEndY, bx, prevEndY, theme.muted, 9525, "dash"),
      );
    }

    const prefix = !seg.isTotal && seg.val > 0 ? "+" : "";
    shapes.push(
      rectShape(nextId(), `WfBar${idx}`, bx, topY, barW, bh, fill, { prst: "roundRect" }),
      textBox(
        nextId(),
        `WfVal${idx}`,
        bx - 100000,
        Math.max(y, topY - 250000),
        barW + 200000,
        230000,
        paraXml(
          runXml(`${prefix}${formatNum(seg.val, chart.unit)}`, {
            size: 1100,
            bold: true,
            color: theme.text,
            font: theme.fontFamily,
            lang,
          }),
          "ctr",
        ),
        { anchor: "b", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
      textBox(
        nextId(),
        `WfCat${idx}`,
        x + idx * slotW + 20000,
        plotY + plotH + 45000,
        slotW - 40000,
        xAxisH - 45000,
        paraXml(
          runXml(cats[idx] ?? "", {
            size: fitFontSizePt(cats[idx] ?? "", slotW - 40000, xAxisH, 12, 9),
            bold: true,
            color: theme.text,
            font: theme.fontFamily,
            lang,
          }),
          "ctr",
        ),
        { anchor: "t", lIns: 0, rIns: 0, tIns: 0, bIns: 0 },
      ),
    );
  });

  return shapes;
}
