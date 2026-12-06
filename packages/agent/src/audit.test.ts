import assert from "node:assert/strict";
import { test } from "node:test";
import { auditSlides } from "./audit.js";

test("auditSlides flags empty titles and long bullets", () => {
  const findings = auditSlides([
    { id: "s1", title: "", bullets: ["ok"] },
    {
      id: "s2",
      title: "Ok",
      bullets: ["x".repeat(130)],
    },
  ]);
  assert.ok(findings.some((f) => f.code === "empty_title"));
  assert.ok(findings.some((f) => f.code === "long_bullet"));
});
