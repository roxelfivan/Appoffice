import assert from "node:assert/strict";
import { test } from "node:test";
import { createDefaultSettings } from "@apeoffice/shared";
import { searchWebImages } from "./image-search.js";

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d,
]);

test("searchWebImages downloads Openverse results and skips failures", async () => {
  const calls: string[] = [];
  const fetchImpl: typeof fetch = async (input) => {
    const url = String(input);
    calls.push(url);
    if (url.includes("api.openverse.org")) {
      return new Response(
        JSON.stringify({
          results: [
            {
              title: "Farm",
              creator: "Ada",
              license: "cc0",
              url: "https://cdn.example/good.png",
              foreign_landing_url: "https://openverse.org/farm",
            },
            {
              title: "Missing",
              url: "https://cdn.example/missing.png",
            },
            {
              title: "Second",
              creator: "Lin",
              license: "by",
              url: "https://cdn.example/two.png",
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } },
      );
    }
    if (url.endsWith("missing.png")) {
      return new Response("nope", { status: 404 });
    }
    return new Response(PNG, {
      status: 200,
      headers: { "Content-Type": "image/png" },
    });
  };

  const assets = await searchWebImages({
    query: "solar farm",
    count: 2,
    settings: createDefaultSettings(),
    fetchImpl,
  });

  assert.equal(assets.length, 2);
  assert.equal(assets[0]?.source, "web");
  assert.equal(assets[0]?.name, "Farm");
  assert.equal(assets[0]?.attribution, "Ada / Openverse");
  assert.equal(assets[0]?.bytes.byteLength, PNG.byteLength);
  assert.ok(calls.some((url) => url.includes("q=solar+farm") || url.includes("q=solar%20farm")));
});

test("searchWebImages returns empty when Openverse has no urls", async () => {
  const fetchImpl: typeof fetch = async () =>
    new Response(JSON.stringify({ results: [{ title: "Nope" }] }), {
      status: 200,
      headers: { "Content-Type": "application/json" },
    });
  const assets = await searchWebImages({
    query: "nothing",
    count: 3,
    settings: createDefaultSettings(),
    fetchImpl,
  });
  assert.equal(assets.length, 0);
});
