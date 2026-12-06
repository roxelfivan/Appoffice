/** Pixel size of a PNG or JPEG buffer (no decode). */

export type ImagePixelSize = { width: number; height: number };

function u16(bytes: Uint8Array, offset: number): number {
  return ((bytes[offset] ?? 0) << 8) | (bytes[offset + 1] ?? 0);
}

function u32(bytes: Uint8Array, offset: number): number {
  return (
    ((bytes[offset] ?? 0) << 24) |
    ((bytes[offset + 1] ?? 0) << 16) |
    ((bytes[offset + 2] ?? 0) << 8) |
    (bytes[offset + 3] ?? 0)
  );
}

function pngSize(bytes: Uint8Array): ImagePixelSize | undefined {
  if (bytes.length < 24) return undefined;
  if (bytes[0] !== 0x89 || bytes[1] !== 0x50 || bytes[2] !== 0x4e || bytes[3] !== 0x47) {
    return undefined;
  }
  const width = u32(bytes, 16);
  const height = u32(bytes, 20);
  if (width < 1 || height < 1) return undefined;
  return { width, height };
}

function jpegSize(bytes: Uint8Array): ImagePixelSize | undefined {
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return undefined;
  let i = 2;
  while (i + 9 < bytes.length) {
    if (bytes[i] !== 0xff) {
      i += 1;
      continue;
    }
    const marker = bytes[i + 1] ?? 0;
    if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      i += 2;
      continue;
    }
    const length = u16(bytes, i + 2);
    if (length < 2) return undefined;
    const sof =
      (marker >= 0xc0 && marker <= 0xc3) ||
      (marker >= 0xc5 && marker <= 0xc7) ||
      (marker >= 0xc9 && marker <= 0xcb) ||
      (marker >= 0xcd && marker <= 0xcf);
    if (sof && i + 8 < bytes.length) {
      const height = u16(bytes, i + 5);
      const width = u16(bytes, i + 7);
      if (width < 1 || height < 1) return undefined;
      return { width, height };
    }
    i += 2 + length;
  }
  return undefined;
}

export function asImageBytes(value: unknown): Uint8Array | undefined {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) {
    const view = value as ArrayBufferView;
    return new Uint8Array(view.buffer, view.byteOffset, view.byteLength);
  }
  return undefined;
}

export function readImagePixelSize(bytes: Uint8Array): ImagePixelSize | undefined {
  return pngSize(asImageBytes(bytes) ?? bytes) ?? jpegSize(asImageBytes(bytes) ?? bytes);
}

/** Fit `img` inside `slot` without changing aspect ratio (letterbox). */
export function containBox(
  slotX: number,
  slotY: number,
  slotW: number,
  slotH: number,
  imgW?: number,
  imgH?: number,
): [number, number, number, number] {
  if (!imgW || !imgH || imgW <= 0 || imgH <= 0 || slotW <= 0 || slotH <= 0) {
    return [slotX, slotY, slotW, slotH];
  }
  const slotAR = slotW / slotH;
  const imgAR = imgW / imgH;
  let w: number;
  let h: number;
  if (imgAR >= slotAR) {
    w = slotW;
    h = (slotW * imgH) / imgW;
  } else {
    h = slotH;
    w = (slotH * imgW) / imgH;
  }
  return [slotX + (slotW - w) / 2, slotY + (slotH - h) / 2, w, h];
}
