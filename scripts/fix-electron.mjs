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
const zip = process.argv[2] || process.env.ELECTRON_ZIP;
if (!zip) {
  console.error(
    "Usage: ELECTRON_ZIP=/path/to/electron.zip node scripts/fix-electron.mjs\n" +
      "   or: node scripts/fix-electron.mjs /path/to/electron.zip",
  );
  process.exit(1);
}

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
