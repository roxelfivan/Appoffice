#!/usr/bin/env node
/**
 * Download primary .pptx exports (+ thumbs) from the MIT ppt-master-examples gallery
 * into ./ppt_template for the "PPT template" tab.
 *
 * Source: https://hugohe3.github.io/ppt-master-examples/
 * Repo:   https://github.com/hugohe3/ppt-master-examples
 */
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const OUT = path.join(ROOT, "ppt_template");
const TREE_URL =
  "https://api.github.com/repos/hugohe3/ppt-master-examples/git/trees/main?recursive=1";
const RAW =
  "https://raw.githubusercontent.com/hugohe3/ppt-master-examples/main/";

function curlJson(url) {
  const result = spawnSync(
    "curl",
    ["-fsSL", "--retry", "3", "--http1.1", url],
    { encoding: "utf8", maxBuffer: 32 * 1024 * 1024 },
  );
  if (result.status !== 0) {
    throw new Error(result.stderr || `curl failed for ${url}`);
  }
  return JSON.parse(result.stdout);
}

function download(url, dest) {
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  if (fs.existsSync(dest) && fs.statSync(dest).size > 1000) {
    return "skip";
  }
  const tmp = `${dest}.partial`;
  const result = spawnSync(
    "curl",
    ["-fsSL", "--retry", "3", "--http1.1", "-o", tmp, url],
    { encoding: "utf8" },
  );
  if (result.status !== 0) {
    try {
      fs.unlinkSync(tmp);
    } catch {
      /* ignore */
    }
    throw new Error((result.stderr || "").trim() || `download failed ${url}`);
  }
  fs.renameSync(tmp, dest);
  return "ok";
}

const tree = curlJson(TREE_URL);
const paths = (tree.tree ?? []).map((t) => t.path);
const byProject = new Map();
for (const p of paths) {
  if (!(p.startsWith("examples/") && p.includes("/exports/") && p.endsWith(".pptx"))) {
    continue;
  }
  const name = p.split("/").pop();
  if (name.includes("_native_charts_tables") || name.includes("_narrated")) {
    continue;
  }
  const project = p.split("/")[1];
  const score =
    name.startsWith(project) || name.replace(/\.pptx$/, "") === project ? 0 : 1;
  const cur = byProject.get(project);
  if (!cur || score < cur.score) {
    byProject.set(project, { score, path: p });
  }
}

const thumbs = new Map();
for (const p of paths) {
  if (p.startsWith("examples/_thumbs/") && p.endsWith(".webp")) {
    thumbs.set(path.basename(p, ".webp"), p);
  }
}

fs.mkdirSync(path.join(OUT, "thumbs"), { recursive: true });
const manifest = [];
let ok = 0;
let skip = 0;
let fail = 0;

for (const [project, entry] of [...byProject.entries()].sort((a, b) =>
  a[0].localeCompare(b[0]),
)) {
  const fileName = `${project}.pptx`;
  const dest = path.join(OUT, fileName);
  const hasThumb = thumbs.has(project);
  try {
    const status = download(RAW + entry.path, dest);
    if (status === "skip") skip += 1;
    else ok += 1;
    console.log(status, "pptx", project, fs.statSync(dest).size);
  } catch (error) {
    fail += 1;
    console.error("FAIL pptx", project, error.message);
  }
  if (hasThumb) {
    const thumbDest = path.join(OUT, "thumbs", `${project}.webp`);
    try {
      const status = download(RAW + thumbs.get(project), thumbDest);
      if (status === "skip") skip += 1;
      else ok += 1;
      console.log(status, "thumb", project, fs.statSync(thumbDest).size);
    } catch (error) {
      fail += 1;
      console.error("FAIL thumb", project, error.message);
    }
  }
  manifest.push({
    id: project,
    fileName,
    sourcePath: entry.path,
    hasThumb,
  });
}

fs.writeFileSync(
  path.join(OUT, "manifest.json"),
  `${JSON.stringify(
    {
      source: "https://hugohe3.github.io/ppt-master-examples/",
      repo: "https://github.com/hugohe3/ppt-master-examples",
      count: manifest.length,
      templates: manifest,
    },
    null,
    2,
  )}\n`,
);

// Compact slide index used the same way viewer.html reads examples.json.
try {
  const examples = curlJson(`${RAW}examples/examples.json`);
  const projects = {};
  const folders = {};
  for (const project of examples.projects ?? []) {
    folders[project.id] =
      project.folder || `${project.id}/svg_final`;
    projects[project.id] = (project.slides ?? []).map((slide) => ({
      role: String(slide.title ?? "").trim(),
      title: String(slide.desc ?? slide.title ?? "").trim(),
      file: String(slide.file ?? "").trim(),
    }));
  }
  fs.writeFileSync(
    path.join(OUT, "examples-slides.json"),
    `${JSON.stringify(
      { source: "examples/examples.json", folders, projects },
      null,
      0,
    )}\n`,
  );
  console.log(
    "examples-slides",
    Object.keys(projects).length,
    "projects",
    Object.values(projects).reduce((n, slides) => n + slides.length, 0),
    "slides",
  );
} catch (error) {
  console.error("FAIL examples.json", error.message);
}

console.log(
  `done ok=${ok} skip=${skip} fail=${fail} templates=${manifest.length}`,
);
