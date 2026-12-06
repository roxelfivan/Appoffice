# Changelog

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
- Library photos: leftover Assets images spread across body slides (side photo, same layout) instead of only cover/closing
- Photos keep their original aspect ratio when fitted into a slide slot (no stretch)
- Photo frames use a 1:1 slide group transform so hosts do not rescale/distort pictures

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
