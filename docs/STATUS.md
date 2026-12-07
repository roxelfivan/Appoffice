# Appoffice / Apeoffice MVP status — v0.0.6

Published: 2026-12-07  
Repository: https://github.com/roxelfivan/Appoffice

Local package name remains `apeoffice`; GitHub repo is **Appoffice**.

## What works in v0.0.6

- Electron + React + Vite monorepo shell with Apehealth-style BYOK Settings (MiniMax default + custom OpenAI-compatible)
- English + Traditional Chinese UI i18n; deck language follows Settings and/or 繁體 prompt cues
- Prompt + slide count (3–80) → MiniMax (or custom) plan → local colorful `.pptx` write (no Office file upload)
- Template picker: Auto + Presenton free explore (7) + MIT ppt-master style/look bank (32 themes, 72 gallery examples indexed from https://hugohe3.github.io/ppt-master-examples/) with category filters
- 21 layout types (cover, intro, statement, fact, cards, timeline, comparison, …)
- Structural audit + deterministic auto-fix before write
- Free local geometric PNG illustrations embedded in selected layouts
- Assets tab: upload photos or find images via Google Images in a desktop Chromium window; generation embeds them in the `.pptx`
- Version badge **v0.0.6** at the top left of the shell
- **PPT template** tab: browse the local ppt-master gallery, preview a deck (SVG stage + filmstrip), and use it as a real reference for generation
- Generated decks reuse the reference deck's slide prototypes (matched by content shape), recoloured to the brand palette, with text fitted to each shape's capacity
- Typed Slide Component schema + deterministic compiler (cover, section, agenda, kpi_row, chart, timeline, process, comparison, matrix_2x2, table, cards, split_media, statement, quote, closing)
- Native DrawingML charts (bar, line, donut, waterfall)
- Assets photos spread across the deck and letterbox at their original aspect ratio
- Open `.pptx` / reveal in Finder; filmstrip + stage preview
- Fixture generator: `npm run gen:fixture`

## Plan phases vs reality

See [PLAN.md](./PLAN.md). The original Cursor plan marked phases complete early; honest MVP gaps:

| Phase | Intent | v0.0.6 |
| --- | --- | --- |
| 0 Scaffold + BYOK | Monorepo, Settings, tokens | Done |
| 1 Local PPTX | Write `.pptx` on disk | Done — minimal OOXML builder + component compiler (OfficeCLI path removed) |
| 2 Agent loop | Plan → build | Done — outline pass then component pass, then local build |
| 3 Open existing decks | In-process parse for preview | Done — title/body text extract, plus gallery role resolution |
| 4 Slides GUI | Viewer | Partial — preview only (no canvas editor) |
| 5 Closed loop | Audits | Partial — structural audit/fix |
| 6 Harden | Packaging, NOTICE, recent files | Partial — NOTICE present; no electron-builder yet |

## Run

```bash
npm install
npm run sync:ppt-templates   # fetch the local .pptx template gallery (once)
npm run dev
```

Paste a MiniMax key in Settings, pick a template, generate. The **PPT template** tab lets you choose a reference deck from the local gallery first.

## License

Apache-2.0. Third-party design attributions: [NOTICE](../NOTICE).
