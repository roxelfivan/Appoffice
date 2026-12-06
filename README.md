# Appoffice (apeoffice) — v0.0.3

Local-first PowerPoint generator. Create real `.pptx` files on your machine, with optional AI planning powered by **your own API key** (MiniMax or any OpenAI-compatible endpoint).

GitHub: [roxelfivan/Appoffice](https://github.com/roxelfivan/Appoffice)

- No account and no backend for Office files
- `.pptx` stays on disk; never uploaded
- Paste your API key in **Settings** (Apehealth-style BYOK)
- Template picker + colorful layouts; Traditional Chinese supported
- **Assets** tab: upload photos or find images via Google Images (desktop app); they are embedded in the generated `.pptx`

## Quick start

```bash
npm install
npm run dev
```

1. Open **Settings**, paste a MiniMax key from [platform.minimax.io](https://platform.minimax.io)
2. Pick a **template** (or Auto)
3. Optional: open the **Assets** tab to upload photos or search Google Images for a number of images (desktop app)
4. Set **Number of slides** (3–80; this is the page count, not a hint in the prompt)
5. Enter a prompt (use 繁體中文 / set Language to 繁體中文 for Traditional Chinese decks)
6. **Generate deck** — library images are placed on cover / split-media slides automatically

## Scripts

| Command | Purpose |
| --- | --- |
| `npm run dev` | Electron + Vite shell |
| `npm run gen:fixture` | Build a sample `.pptx` (no LLM) |
| `npm run typecheck` | TypeScript across workspaces |
| `npm run test` | Unit tests |
| `npm run build` | Production build |

## Docs

- [MVP status](docs/STATUS.md) — what ships in v0.0.3 vs plan gaps
- [Plan](docs/PLAN.md) — original phased build plan
- [NOTICE](NOTICE) — free OSS theme/layout attributions (Slidev, Presenton, ppt-master, …)
- [CHANGELOG](CHANGELOG.md)

## License

Apache-2.0. Upstream references retain their licenses; see `NOTICE`.
