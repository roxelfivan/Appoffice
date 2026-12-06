# Appoffice / Apeoffice MVP status — v0.0.5

Published: 2026-12-06  
Repository: https://github.com/roxelfivan/Appoffice

Local package name remains `apeoffice`; GitHub repo is **Appoffice**.

## What works in v0.0.5

- Electron + React + Vite monorepo shell with Apehealth-style BYOK Settings (MiniMax default + custom OpenAI-compatible)
- English + Traditional Chinese UI i18n; deck language follows Settings and/or 繁體 prompt cues
- Prompt + slide count (3–80) → MiniMax (or custom) plan → local colorful `.pptx` write (no Office file upload)
- Template picker: Auto + Presenton free explore (7) + MIT ppt-master style/look bank (32 themes, 72 gallery examples indexed from https://hugohe3.github.io/ppt-master-examples/) with category filters
- 21 layout types (cover, intro, statement, fact, cards, timeline, comparison, …)
- Structural audit + deterministic auto-fix before write
- Free local geometric PNG illustrations embedded in selected layouts
- Assets tab: upload photos or find images via Google Images in a desktop Chromium window; generation embeds them in the `.pptx`
- Version badge **v0.0.5** at the top left of the shell
- Assets photos spread across the deck and letterbox at their original aspect ratio
- Open `.pptx` / reveal in Finder; filmstrip + stage preview
- Fixture generator: `npm run gen:fixture`

## Plan phases vs reality

See [PLAN.md](./PLAN.md). The original Cursor plan marked phases complete early; honest MVP gaps:

| Phase | Intent | v0.0.5 |
| --- | --- | --- |
| 0 Scaffold + BYOK | Monorepo, Settings, tokens | Done |
| 1 OfficeCLI bridge | Full path API tools | Partial — optional OfficeCLI; primary path is minimal OOXML builder |
| 2 Agent loop | Tool-calling over OfficeCLI | Partial — `submit_deck_plan` then local build |
| 3 GenOffice engines | Vendor pptx-engine + pptx-render | Stub — open/list titles only |
| 4 Slides GUI editor | Canvas edit + save patch | Partial — preview only |
| 5 Closed loop | Render audits, artifacts/shots | Partial — structural audit/fix |
| 6 Harden | Packaging, NOTICE, recent files | Partial — NOTICE present; no electron-builder yet |

## Run

```bash
npm install
npm run dev
```

Paste a MiniMax key in Settings, pick a template, generate.

## License

Apache-2.0. Third-party design attributions: [NOTICE](../NOTICE).
