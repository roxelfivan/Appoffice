import fs from "node:fs";
import path from "node:path";
import react from "@vitejs/plugin-react";
import { defineConfig, type Plugin } from "vite";
import electron from "vite-plugin-electron/simple";

const repoRoot = path.resolve(__dirname, "../..");
const pptTemplateRoot = path.join(repoRoot, "ppt_template");

/** Serve downloaded gallery PPTX / thumbs at /ppt_template/* during Vite dev. */
function servePptTemplates(): Plugin {
  return {
    name: "serve-ppt-templates",
    configureServer(server) {
      server.middlewares.use((req, res, next) => {
        const url = req.url?.split("?")[0] ?? "";
        if (!url.startsWith("/ppt_template/")) return next();
        const relative = decodeURIComponent(url.replace("/ppt_template/", ""));
        if (relative.includes("..")) {
          res.statusCode = 400;
          res.end("Bad path");
          return;
        }
        const filePath = path.join(pptTemplateRoot, relative || ".");
        let stat: fs.Stats;
        try {
          stat = fs.statSync(filePath);
        } catch {
          res.statusCode = 404;
          res.end("Not found");
          return;
        }
        if (
          !filePath.startsWith(pptTemplateRoot) ||
          !stat.isFile()
        ) {
          res.statusCode = 404;
          res.end("Not found");
          return;
        }
        const ext = path.extname(filePath).toLowerCase();
        const type =
          ext === ".pptx"
            ? "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            : ext === ".webp"
              ? "image/webp"
              : ext === ".json"
                ? "application/json"
                : "application/octet-stream";
        res.setHeader("Content-Type", type);
        const stream = fs.createReadStream(filePath);
        stream.on("error", () => {
          if (!res.headersSent) res.statusCode = 500;
          res.end();
        });
        stream.pipe(res);
      });
    },
  };
}

/**
 * Proxy ppt-master-examples svg_final/* the same way viewer.html loads
 * examples/${folder}/${file} — without bundling ~170MB of SVGs locally.
 */
function proxyPptGallerySvgs(): Plugin {
  const upstreamRoot =
    "https://raw.githubusercontent.com/hugohe3/ppt-master-examples/main/examples/";
  return {
    name: "proxy-ppt-gallery-svgs",
    configureServer(server) {
      server.middlewares.use((req, res, next) => {
        const url = req.url?.split("?")[0] ?? "";
        if (!url.startsWith("/ppt_gallery/")) return next();
        const relative = decodeURIComponent(url.replace("/ppt_gallery/", ""));
        if (!relative || relative.includes("..")) {
          res.statusCode = 400;
          res.end("Bad path");
          return;
        }
        const upstream = `${upstreamRoot}${relative.split("/").map(encodeURIComponent).join("/")}`;
        void fetch(upstream)
          .then(async (response) => {
            if (!response.ok) {
              res.statusCode = response.status;
              res.end(`Upstream ${response.status}`);
              return;
            }
            const body = Buffer.from(await response.arrayBuffer());
            res.setHeader(
              "Content-Type",
              response.headers.get("content-type") ?? "image/svg+xml",
            );
            res.setHeader("Cache-Control", "public, max-age=86400");
            res.end(body);
          })
          .catch((error: unknown) => {
            res.statusCode = 502;
            res.end(error instanceof Error ? error.message : "proxy failed");
          });
      });
    },
  };
}

export default defineConfig({
  plugins: [
    react(),
    servePptTemplates(),
    proxyPptGallerySvgs(),
    electron({
      main: {
        entry: "electron/main.ts",
        vite: {
          build: {
            outDir: "dist-electron",
            rollupOptions: {
              external: ["electron"],
            },
          },
        },
      },
      preload: {
        input: path.join(__dirname, "electron/preload.ts"),
        vite: {
          build: {
            outDir: "dist-electron",
            rollupOptions: {
              output: {
                entryFileNames: "preload.mjs",
              },
            },
          },
        },
      },
      renderer: {},
    }),
  ],
  resolve: {
    alias: {
      "@": path.resolve(__dirname, "src"),
    },
  },
  server: {
    port: 5173,
    fs: {
      allow: [repoRoot],
    },
  },
});
