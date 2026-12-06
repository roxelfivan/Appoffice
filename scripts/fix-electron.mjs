import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const extract = require("extract-zip");
const electronDir = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "../node_modules/electron",
);
const zip =
  "/Users/ivanleung/Library/Caches/electron/020e126cad35e5d7c7aef970b1a4becbc8b14205b2f9a17c0427b97c2867ffe5/electron-v37.10.3-darwin-arm64.zip";

const dist = path.join(electronDir, "dist");
fs.rmSync(dist, { recursive: true, force: true });
fs.mkdirSync(dist, { recursive: true });
console.log("extracting", zip, "->", dist);
await extract(zip, { dir: dist });
const platformPath = "Electron.app/Contents/MacOS/Electron";
fs.writeFileSync(path.join(electronDir, "path.txt"), platformPath);
const binary = path.join(dist, platformPath);
console.log("size", fs.statSync(binary).size);
console.log("ok", require(electronDir));
