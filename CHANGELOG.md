# Changelog

## 0.0.6 — 2026-12-07

- Header shows **v0.0.6** at the top left
- New **PPT template** tab: browse the local ppt-master gallery on disk, preview a deck slide-by-slide (SVG stage + filmstrip), and use the chosen file as a real style/rhythm reference
- Generated decks are now **built from the selected reference deck** — slide prototypes are matched by content shape (not raw index), so cover, KPI, dense and section pages come from the template you picked
- Reference slides are **recoloured to your brand palette** and the template theme colours are baked into the output
- Text is **fitted to each shape's real capacity** (estimated from the template's own placeholder geometry) instead of overflowing or being clipped
- New typed **Slide Component schema** (cover, section, agenda, kpi_row, chart, timeline, process, comparison, matrix_2x2, table, cards, split_media, statement, quote, closing) with a deterministic compiler — weak models pick a semantic component and TypeScript handles every coordinate
- Native **charts** (bar, line, donut, waterfall) rendered as real DrawingML, plus a new component compiler for slides
- Planner split into a fast **outline pass** then a **component pass**, so long decks plan reliably instead of truncating tool JSON
- **Gallery roster** across all 16:9 examples — prototypes are picked globally and bound by shape, letting one deck mix slides from several template files
- Incomplete/truncated gallery downloads are **detected and skipped** instead of crashing the build
- Removed the unused OfficeCLI experiment path; the local OOXML builder is the only engine
- Gallery thumbnails and manifests ship in the repo (`ppt_template/`); the large `.pptx` files stay local — run `npm run sync:ppt-templates` to fetch them

## 0.0.5 — 2026-12-06

- Header shows **v0.0.5** at the top left
- Leftover Assets photos spread across body slides (side photo, same layout)
- Photos letterbox at the original JPEG/PNG aspect ratio (no stretch)
- Slide group transform is 16:9 so hosts do not rescale/distort pictures

## 0.0.4 — 2026-12-06

- Header shows **v0.0.4** at the top left
- Generate / Assets tabs in the shell
- Upload photos or search Google Images (desktop Chromium window) for a chosen number of images
- Generation embeds those local bytes in the `.pptx` (JPEG/PNG) and shows them in the slide preview
- Generate tab: number of slides control (3–80); planner no longer caps decks at 12 pages
- Slide layouts: keep shapes on a 16:9 grid (no overflow, even gutters, text stays in cards)
- Slide preview: CSS grid regions instead of overlapping overlays; cards/panes scale with the 16:9 frame
- Long decks: later slides use the same planner path (retries, no generic “Next steps (n)” filler); leftover photos no longer rewrite body pages to split_media
- Body slides stay on readable layouts (content/agenda/cards); photos no longer turn half the deck into split_media
- Slide shapes: text lives inside filled cards/rows, overflow is clipped, and rows/cards scale to the 16:9 body so wording is not hidden under the next shape

## 0.0.3 — 2026-12-06

- Enriched template/theme bank with MIT ppt-master styles and looks from the examples gallery
- Indexed 72 gallery examples for Auto keyword matching
- Category filters in the template picker (Presenton / ppt-master Styles / Looks / Business / …)
- NOTICE updated for ppt-master examples attribution

## 0.0.2 — 2026-12-06

- Template picker offers Presenton’s free explore set only: Dynamic, Executive, Momentum, General, Modern, Standard, Swift (+ Auto)
- Theme tokens adapted from Presenton Apache-2.0 `template.json` color palettes
- Free badge in the template UI; NOTICE updated for explore attribution

## 0.0.1 — 2026-12-06

First public MVP on GitHub (`roxelfivan/Appoffice`).

- Local-first PowerPoint generation (Electron shell, BYOK MiniMax / custom)
- Colorful multi-layout OOXML builder + template picker
- Traditional Chinese deck language support
- Free local geometric illustrations in `.pptx`
- Plan + status docs under `docs/`
