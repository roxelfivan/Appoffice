import type { DeckStyleTokens, SlideComponent } from "@apeoffice/shared";

function hex(v: string): string {
  return v.startsWith("#") ? v : `#${v}`;
}

function accentAt(theme: DeckStyleTokens, i: number): string {
  return hex(theme.accents[i % theme.accents.length] ?? theme.primary);
}

type Props = {
  component: SlideComponent;
  theme: DeckStyleTokens;
};

export function ComponentPreview({ component, theme }: Props) {
  switch (component.type) {
    case "chart": {
      const vals = component.series[0]?.values ?? [];
      const maxVal = Math.max(1, ...component.series.flatMap((s) => s.values));

      if (component.chartType === "donut") {
        const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
        let offset = 0;
        const r = 42;
        const circ = 2 * Math.PI * r;
        return (
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1.2fr", gap: "1rem", alignItems: "center", height: "100%" }}>
            <svg viewBox="0 0 120 120" style={{ width: "100%", maxHeight: "100%" }}>
              {vals.map((v, idx) => {
                const len = (Math.max(0, v) / total) * circ;
                const dashOffset = -offset;
                offset += len;
                return (
                  <circle
                    key={idx}
                    cx="60"
                    cy="60"
                    r={r}
                    fill="none"
                    stroke={accentAt(theme, idx)}
                    strokeWidth="20"
                    strokeDasharray={`${len} ${circ}`}
                    strokeDashoffset={dashOffset}
                    transform="rotate(-90 60 60)"
                  />
                );
              })}
              <text x="60" y="63" textAnchor="middle" fill={hex(theme.text)} fontSize="14" fontWeight="700">
                {total}
                {component.unit ?? ""}
              </text>
            </svg>
            <div style={{ display: "grid", gap: "0.4rem" }}>
              {component.categories.map((cat, idx) => (
                <div
                  key={idx}
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    alignItems: "center",
                    padding: "0.35rem 0.6rem",
                    borderRadius: "0.5rem",
                    background: hex(theme.surface),
                    border: `1px solid ${hex(theme.stroke)}`,
                    fontSize: "0.85em",
                  }}
                >
                  <span style={{ display: "flex", alignItems: "center", gap: "0.45rem", color: hex(theme.text) }}>
                    <span style={{ width: 10, height: 10, borderRadius: "50%", background: accentAt(theme, idx), display: "inline-block" }} />
                    {cat}
                  </span>
                  <strong style={{ color: hex(theme.primary) }}>
                    {vals[idx] ?? 0}
                    {component.unit ?? ""}
                  </strong>
                </div>
              ))}
            </div>
          </div>
        );
      }

      if (component.chartType === "line") {
        const W = 400;
        const H = 180;
        const padX = 30;
        const padY = 20;
        const plotW = W - padX * 2;
        const plotH = H - padY * 2;
        const count = Math.max(1, component.categories.length);
        return (
          <div style={{ display: "grid", gridTemplateRows: component.takeaway ? "auto minmax(0,1fr)" : "minmax(0,1fr)", gap: "0.5rem", height: "100%" }}>
            {component.takeaway ? (
              <div style={{ padding: "0.35rem 0.6rem", borderRadius: "0.4rem", background: hex(theme.surface), borderLeft: `4px solid ${hex(theme.primary)}`, fontSize: "0.8em", color: hex(theme.text), fontWeight: 600 }}>
                {component.takeaway}
              </div>
            ) : null}
            <svg viewBox={`0 0 ${W} ${H + 24}`} style={{ width: "100%", height: "100%", background: hex(theme.surface), borderRadius: "0.6rem", border: `1px solid ${hex(theme.stroke)}` }}>
              {component.series.map((s, sIdx) => {
                const col = accentAt(theme, sIdx);
                const pts = s.values.map((v, idx) => {
                  const x = padX + ((idx + 0.5) / count) * plotW;
                  const y = padY + plotH - (Math.max(0, v) / maxVal) * plotH;
                  return `${x},${y}`;
                });
                return (
                  <g key={sIdx}>
                    <polyline fill="none" stroke={col} strokeWidth="3" points={pts.join(" ")} />
                    {s.values.map((v, idx) => {
                      const x = padX + ((idx + 0.5) / count) * plotW;
                      const y = padY + plotH - (Math.max(0, v) / maxVal) * plotH;
                      return (
                        <g key={idx}>
                          <circle cx={x} cy={y} r="4.5" fill={col} stroke={hex(theme.surface)} strokeWidth="1.5" />
                          <text x={x} y={y - 8} textAnchor="middle" fontSize="10" fontWeight="700" fill={hex(theme.text)}>
                            {v}{component.unit ?? ""}
                          </text>
                        </g>
                      );
                    })}
                  </g>
                );
              })}
              {component.categories.map((cat, idx) => {
                const x = padX + ((idx + 0.5) / count) * plotW;
                return (
                  <text key={idx} x={x} y={H + 10} textAnchor="middle" fontSize="10" fill={hex(theme.muted)}>
                    {cat}
                  </text>
                );
              })}
            </svg>
          </div>
        );
      }

      // Bar / Waterfall preview
      return (
        <div style={{ display: "grid", gridTemplateRows: component.takeaway ? "auto minmax(0,1fr)" : "minmax(0,1fr)", gap: "0.5rem", height: "100%" }}>
          {component.takeaway ? (
            <div style={{ padding: "0.35rem 0.6rem", borderRadius: "0.4rem", background: hex(theme.surface), borderLeft: `4px solid ${hex(theme.primary)}`, fontSize: "0.8em", color: hex(theme.text), fontWeight: 600 }}>
              {component.takeaway}
            </div>
          ) : null}
          <div style={{ display: "grid", gridTemplateColumns: `repeat(${Math.max(1, component.categories.length)}, minmax(0,1fr))`, gap: "0.5rem", alignItems: "end", padding: "0.8rem", background: hex(theme.surface), borderRadius: "0.6rem", border: `1px solid ${hex(theme.stroke)}` }}>
            {component.categories.map((cat, idx) => {
              const v = vals[idx] ?? 0;
              const pct = Math.max(8, Math.round((Math.abs(v) / maxVal) * 100));
              return (
                <div key={idx} style={{ display: "grid", gridTemplateRows: "auto 1fr auto", gap: "0.25rem", height: "100%", alignItems: "end", textAlign: "center" }}>
                  <span style={{ fontSize: "0.75em", fontWeight: 700, color: hex(theme.text) }}>
                    {v}{component.unit ?? ""}
                  </span>
                  <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "center", height: "100%" }}>
                    <div style={{ width: "62%", height: `${pct}%`, background: accentAt(theme, idx), borderRadius: "0.35rem 0.35rem 0 0" }} />
                  </div>
                  <span style={{ fontSize: "0.75em", color: hex(theme.muted), overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                    {cat}
                  </span>
                </div>
              );
            })}
          </div>
        </div>
      );
    }

    case "table":
      return (
        <div style={{ overflow: "auto", height: "100%" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "0.82em", background: hex(theme.surface) }}>
            <thead>
              <tr>
                {component.headers.map((h, i) => (
                  <th key={i} style={{ padding: "0.45rem 0.6rem", background: hex(theme.primary), color: hex(theme.textOnAccent), textAlign: "left", border: `1px solid ${hex(theme.stroke)}` }}>
                    {h}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {component.rows.map((row, rIdx) => (
                <tr key={rIdx}>
                  {component.headers.map((_, cIdx) => (
                    <td key={cIdx} style={{ padding: "0.4rem 0.6rem", color: hex(theme.text), border: `1px solid ${hex(theme.stroke)}`, fontWeight: cIdx === 0 ? 600 : 400 }}>
                      {row[cIdx] ?? "—"}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );

    case "kpi_row":
      return (
        <div style={{ display: "grid", gridTemplateColumns: `repeat(${Math.max(1, component.metrics.length)}, minmax(0,1fr))`, gap: "0.65rem", height: "100%" }}>
          {component.metrics.map((m, idx) => (
            <div key={idx} style={{ background: hex(theme.surface), border: `1px solid ${hex(theme.stroke)}`, borderTop: `4px solid ${accentAt(theme, idx)}`, borderRadius: "0.6rem", padding: "0.7rem", display: "grid", alignContent: "center", textAlign: "center", gap: "0.25rem" }}>
              <strong style={{ fontSize: "1.6em", color: accentAt(theme, idx) }}>{m.value}</strong>
              <span style={{ fontSize: "0.85em", fontWeight: 600, color: hex(theme.text) }}>{m.label}</span>
              {m.delta ? <span style={{ fontSize: "0.75em", color: hex(theme.muted) }}>{m.delta}</span> : null}
            </div>
          ))}
        </div>
      );

    case "timeline":
      return (
        <div style={{ display: "grid", gridTemplateColumns: `repeat(${Math.max(1, component.steps.length)}, minmax(0,1fr))`, gap: "0.5rem", height: "100%" }}>
          {component.steps.map((s, idx) => (
            <div key={idx} style={{ display: "grid", gridTemplateRows: "auto 1fr", gap: "0.4rem" }}>
              <div style={{ padding: "0.25rem 0.45rem", borderRadius: "0.4rem", background: accentAt(theme, idx), color: hex(theme.textOnAccent), fontSize: "0.75em", fontWeight: 700, textAlign: "center" }}>
                {s.time}
              </div>
              <div style={{ padding: "0.55rem", borderRadius: "0.55rem", background: hex(theme.surface), border: `1px solid ${hex(theme.stroke)}`, display: "grid", alignContent: "start", gap: "0.25rem" }}>
                <strong style={{ fontSize: "0.82em", color: hex(theme.text) }}>{s.label}</strong>
                {s.detail ? <span style={{ fontSize: "0.75em", color: hex(theme.muted) }}>{s.detail}</span> : null}
              </div>
            </div>
          ))}
        </div>
      );

    case "matrix_2x2":
      return (
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gridTemplateRows: "1fr 1fr", gap: "0.55rem", height: "100%" }}>
          {component.quadrants.slice(0, 4).map((q, idx) => (
            <div key={idx} style={{ background: hex(theme.surface), border: `1px solid ${hex(theme.stroke)}`, borderLeft: `4px solid ${accentAt(theme, idx)}`, borderRadius: "0.5rem", padding: "0.55rem", display: "grid", alignContent: "start", gap: "0.2rem" }}>
              <strong style={{ fontSize: "0.85em", color: accentAt(theme, idx) }}>{q.title}</strong>
              <span style={{ fontSize: "0.78em", color: hex(theme.text) }}>{q.body}</span>
            </div>
          ))}
        </div>
      );

    default:
      return null;
  }
}
