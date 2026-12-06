import assert from "node:assert/strict";
import { test } from "node:test";
import {
  clampImageCount,
  downloadImageBytes,
  googleImagesSearchUrl,
  rankGoogleImageHits,
  sniffImageMime,
} from "./google-images.js";

test("googleImagesSearchUrl builds a Google Images query", () => {
  const url = googleImagesSearchUrl("city skyline");
  assert.ok(url.startsWith("https://www.google.com/search?"));
  assert.ok(url.includes("tbm=isch"));
  assert.ok(url.includes("udm=2"));
  assert.ok(url.includes("q=city"));
});

test("rankGoogleImageHits prefers original hosts over tbn thumbs", () => {
  const picked = rankGoogleImageHits(
    [
      {
        url: "https://encrypted-tbn0.gstatic.com/images?q=tbn:A",
        title: "thumb",
      },
      { url: "https://upload.example/photo.jpg", title: "Original" },
      { url: "https://www.google.com/images/branding/logo.png" },
      { url: "https://upload.example/photo.jpg" },
    ],
    4,
  );
  assert.equal(picked.length, 2);
  assert.equal(picked[0]?.url, "https://upload.example/photo.jpg");
});

test("clampImageCount stays in 1–12", () => {
  assert.equal(clampImageCount(0), 1);
  assert.equal(clampImageCount(99), 12);
  assert.equal(clampImageCount(3.2), 3);
});

test("sniffImageMime reads JPEG magic when header is missing", () => {
  assert.equal(sniffImageMime(new Uint8Array([0xff, 0xd8, 0xff, 0xe0]), ""), "image/jpeg");
  assert.equal(sniffImageMime(new Uint8Array([0x00, 0x01]), "text/html"), null);
});

test("downloadImageBytes skips non-images", async () => {
  const fetchImpl: typeof fetch = async () =>
    new Response("<html></html>", {
      status: 200,
      headers: { "Content-Type": "text/html" },
    });
  const got = await downloadImageBytes("https://example.com/page", fetchImpl);
  assert.equal(got, null);
});
