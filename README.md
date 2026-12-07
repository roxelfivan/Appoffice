# Appoffice (apeoffice) — v0.0.6

Local-first PowerPoint generator. Create real `.pptx` files on your machine, with optional AI planning powered by **your own API key** (MiniMax or any OpenAI-compatible endpoint).

GitHub: [roxelfivan/Appoffice](https://github.com/roxelfivan/Appoffice)

- No account and no backend for Office files
- `.pptx` stays on disk; never uploaded
- Paste your API key in **Settings** (Apehealth-style BYOK)
- Template picker + colorful layouts; Traditional Chinese supported
- **PPT template** tab: pick a real deck from the local ppt-master gallery, preview it, and generate a new deck that **reuses that deck's layouts and styling**
- **Assets** tab: upload photos or find images via Google Images (desktop app); they are embedded in the generated `.pptx`

## Quick start

```bash
npm install
npm run sync:ppt-templates   # fetch the local .pptx template gallery (once)
npm run dev
```

1. Open **Settings**, paste a MiniMax key from [platform.minimax.io](https://platform.minimax.io)
2. Pick a **template** (or Auto) in the Generate tab
3. Optional: open the **PPT template** tab to choose a reference deck from the gallery — the generated deck inherits its layouts, rhythm and colours
4. Optional: open the **Assets** tab to upload photos or search Google Images for a number of images (desktop app)
5. Set **Number of slides** (3–80; this is the page count, not a hint in the prompt)
6. Enter a prompt (use 繁體中文 / set Language to 繁體中文 for Traditional Chinese decks)
7. **Generate deck** — library images are placed on cover / split-media slides automatically

## Scripts

| Command | Purpose |
| --- | --- |
| `npm run dev` | Electron + Vite shell |
| `npm run gen:fixture` | Build a sample `.pptx` (no LLM) |
| `npm run sync:ppt-templates` | Download the local `.pptx` template gallery |
| `npm run extract:components` | Extract reusable slide components from the gallery |
| `npm run typecheck` | TypeScript across workspaces |
| `npm run test` | Unit tests |
| `npm run build` | Production build |

## Docs

- [MVP status](docs/STATUS.md) — what ships in v0.0.6 vs plan gaps
- [Plan](docs/PLAN.md) — original phased build plan
- [NOTICE](NOTICE) — free OSS theme/layout attributions (Slidev, Presenton, ppt-master, …)
- [CHANGELOG](CHANGELOG.md)

## License

Apache-2.0. Upstream references retain their licenses; see `NOTICE`.
