import assert from "node:assert/strict";
import { test } from "node:test";
import { containBox, readImagePixelSize } from "./image-size.js";

test("containBox letterboxes a wide photo into a tall slot", () => {
  const [x, y, w, h] = containBox(0, 0, 1000, 2000, 400, 100);
  assert.equal(w, 1000);
  assert.equal(h, 250);
  assert.equal(x, 0);
  assert.equal(y, 875);
});

test("containBox letterboxes a tall photo into a wide slot", () => {
  const [x, y, w, h] = containBox(10, 20, 400, 100, 50, 100);
  assert.equal(w, 50);
  assert.equal(h, 100);
  assert.equal(x, 185);
  assert.equal(y, 20);
});

test("readImagePixelSize reads PNG IHDR", () => {
  const png = Uint8Array.of(
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
    0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x01, 0x90, 0x00, 0x00, 0x00, 0xc8,
  );
  const size = readImagePixelSize(png);
  assert.deepEqual(size, { width: 400, height: 200 });
});

test("readImagePixelSize reads JPEG SOF0", () => {
  const jpeg = Uint8Array.of(
    0xff, 0xd8, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x01, 0x2c, 0x01, 0x90, 0x03, 0x01,
  );
  const size = readImagePixelSize(jpeg);
  assert.deepEqual(size, { width: 400, height: 300 });
});
