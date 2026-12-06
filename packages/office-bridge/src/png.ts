/**
 * Minimal RGB PNG encoder for free local illustrations (no network assets).
 * Uses pako (via jszip's dependency) when available, else node:zlib.
 */

function crcTable(): Uint32Array {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
}

const CRC_TABLE = crcTable();

function crc32(buf: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]!) & 0xff]! ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function u32(value: number): Uint8Array {
  return Uint8Array.of(
    (value >>> 24) & 0xff,
    (value >>> 16) & 0xff,
    (value >>> 8) & 0xff,
    value & 0xff,
  );
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const typeBytes = new TextEncoder().encode(type);
  const len = u32(data.length);
  const body = new Uint8Array(typeBytes.length + data.length);
  body.set(typeBytes, 0);
  body.set(data, typeBytes.length);
  const crc = u32(crc32(body));
  const out = new Uint8Array(4 + body.length + 4);
  out.set(len, 0);
  out.set(body, 4);
  out.set(crc, 4 + body.length);
  return out;
}

async function deflateBytes(data: Uint8Array): Promise<Uint8Array> {
  try {
    const { deflateSync } = await import("node:zlib");
    return deflateSync(data);
  } catch {
    if (typeof CompressionStream !== "undefined") {
      const copy = new Uint8Array(data.byteLength);
      copy.set(data);
      const stream = new Blob([copy.buffer])
        .stream()
        .pipeThrough(new CompressionStream("deflate"));
      const buffer = await new Response(stream).arrayBuffer();
      return new Uint8Array(buffer);
    }
    throw new Error("PNG deflate backend unavailable");
  }
}

function parseHex(color: string): [number, number, number] {
  const h = color.replace("#", "");
  return [
    Number.parseInt(h.slice(0, 2), 16),
    Number.parseInt(h.slice(2, 4), 16),
    Number.parseInt(h.slice(4, 6), 16),
  ];
}

export type IllustrationMotif = "orbs" | "bars" | "waves" | "grid";

/** Paint a theme-colored geometric illustration (Presenton/Slidev-style local art). */
export async function createIllustrationPng(
  primary: string,
  secondary: string,
  accent: string,
  background: string,
  motif: IllustrationMotif = "orbs",
  width = 640,
  height = 360,
): Promise<Uint8Array> {
  const [pr, pg, pb] = parseHex(primary);
  const [sr, sg, sb] = parseHex(secondary);
  const [ar, ag, ab] = parseHex(accent);
  const [br, bg, bb] = parseHex(background);

  const stride = width * 3 + 1;
  const raw = new Uint8Array(stride * height);
  for (let y = 0; y < height; y++) {
    const row = y * stride;
    raw[row] = 0;
    for (let x = 0; x < width; x++) {
      let r = br;
      let g = bg;
      let b = bb;
      const nx = x / width;
      const ny = y / height;

      if (motif === "orbs") {
        const d1 = Math.hypot(nx - 0.72, ny - 0.35);
        const d2 = Math.hypot(nx - 0.55, ny - 0.7);
        if (d1 < 0.28) [r, g, b] = [pr, pg, pb];
        else if (d2 < 0.18) [r, g, b] = [sr, sg, sb];
        else if (nx > 0.82) [r, g, b] = [ar, ag, ab];
      } else if (motif === "bars") {
        const band = Math.floor(nx * 6);
        if (band % 2 === 0 && ny > 0.25 && ny < 0.85) {
          [r, g, b] = band % 4 === 0 ? [pr, pg, pb] : [sr, sg, sb];
        } else if (ny > 0.85) {
          [r, g, b] = [ar, ag, ab];
        }
      } else if (motif === "waves") {
        const wave = 0.55 + 0.12 * Math.sin(nx * Math.PI * 4);
        if (ny > wave) [r, g, b] = [pr, pg, pb];
        else if (ny > wave - 0.08) [r, g, b] = [sr, sg, sb];
      } else {
        // grid
        if (x % 40 < 3 || y % 40 < 3) [r, g, b] = [sr, sg, sb];
        if (nx > 0.55 && ny > 0.35 && nx < 0.9 && ny < 0.8) {
          [r, g, b] = [pr, pg, pb];
        }
        if (Math.hypot(nx - 0.25, ny - 0.3) < 0.12) {
          [r, g, b] = [ar, ag, ab];
        }
      }

      const i = row + 1 + x * 3;
      raw[i] = r;
      raw[i + 1] = g;
      raw[i + 2] = b;
    }
  }

  const compressed = await deflateBytes(raw);
  const ihdr = new Uint8Array(13);
  ihdr.set(u32(width), 0);
  ihdr.set(u32(height), 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // color type RGB
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const signature = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);
  const parts = [
    signature,
    chunk("IHDR", ihdr),
    chunk("IDAT", compressed),
    chunk("IEND", new Uint8Array()),
  ];
  const total = parts.reduce((sum, part) => sum + part.length, 0);
  const png = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    png.set(part, offset);
    offset += part.length;
  }
  return png;
}
