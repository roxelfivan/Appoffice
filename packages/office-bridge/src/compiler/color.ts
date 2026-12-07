import type { DeckStyleTokens } from "@apeoffice/shared";

export function cleanHex(value: string): string {
  return value.replace(/^#/, "").toUpperCase();
}

function channelLum(c: number): number {
  const s = c / 255;
  return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
}

export function relativeLuminance(hex: string): number {
  const h = cleanHex(hex);
  if (h.length !== 6) return 0.5;
  const r = Number.parseInt(h.slice(0, 2), 16);
  const g = Number.parseInt(h.slice(2, 4), 16);
  const b = Number.parseInt(h.slice(4, 6), 16);
  return 0.2126 * channelLum(r) + 0.7152 * channelLum(g) + 0.0722 * channelLum(b);
}

export function contrastRatio(hexA: string, hexB: string): number {
  const l1 = relativeLuminance(hexA);
  const l2 = relativeLuminance(hexB);
  const bright = Math.max(l1, l2);
  const dark = Math.min(l1, l2);
  return (bright + 0.05) / (dark + 0.05);
}

/** Pick highest-contrast readable text color against a given background hex. */
export function readableTextOn(bgHex: string, theme: DeckStyleTokens): string {
  const candidates = [
    cleanHex(theme.text),
    cleanHex(theme.textOnAccent),
    "111827",
    "FFFFFF",
  ];
  let best = candidates[0]!;
  let bestRatio = -1;
  for (const cand of candidates) {
    const ratio = contrastRatio(cand, bgHex);
    if (ratio > bestRatio) {
      bestRatio = ratio;
      best = cand;
    }
  }
  return best;
}

/** Blend two hex colors (t in [0, 1], 0 = a, 1 = b). */
export function mixHex(hexA: string, hexB: string, t: number): string {
  const a = cleanHex(hexA);
  const b = cleanHex(hexB);
  const clamp = Math.max(0, Math.min(1, t));
  const channels = [0, 2, 4].map((idx) => {
    const va = Number.parseInt(a.slice(idx, idx + 2), 16);
    const vb = Number.parseInt(b.slice(idx, idx + 2), 16);
    return Math.round(va + (vb - va) * clamp)
      .toString(16)
      .padStart(2, "0")
      .toUpperCase();
  });
  return channels.join("");
}

export function accentColorAt(theme: DeckStyleTokens, index: number): string {
  const list = theme.accents.length > 0 ? theme.accents : [theme.primary, theme.secondary, theme.accent];
  return cleanHex(list[index % list.length] ?? theme.primary);
}
