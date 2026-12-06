import assert from "node:assert/strict";
import { test } from "node:test";
import { resolveDeckLocale } from "./generate.js";

test("resolveDeckLocale honors Settings zh-Hant", () => {
  assert.equal(resolveDeckLocale("zh-Hant", "make a pitch deck"), "zh-Hant");
});

test("resolveDeckLocale detects Traditional Chinese request in English UI", () => {
  assert.equal(
    resolveDeckLocale("en", "Please write the PowerPoint in Traditional Chinese"),
    "zh-Hant",
  );
  assert.equal(
    resolveDeckLocale("en", "請用繁體中文做一份投資人簡報"),
    "zh-Hant",
  );
});

test("resolveDeckLocale keeps English when requested", () => {
  assert.equal(resolveDeckLocale("en", "8-slide investor pitch"), "en");
});
