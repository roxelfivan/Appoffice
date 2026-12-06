# Local PowerPoint Generator (apeoffice)

## Goal

Ship a **fully local `.pptx` pipeline** (create / edit / save on disk) with an **AI generation loop** driven by **user-supplied API keys in Settings** (same BYOK pattern as [Apehealth](https://github.com/roxelfivan/Apehealth)). No Univer Slides commercial stack, no Office conversion server, no Genspark / no account required for core generation.

Split of concerns (locked):

- **OfficeCLI** — agent-facing path API over real `.pptx`
- **GenOffice engines** (`pptx-engine`, `pptx-render`, later `pptx-ops`) — in-process parse/patch/render for GUI + audits
- **BYOK Settings** — user pastes provider API key(s); key never leaves the device except as a credential to the chosen AI provider
- **MVP scope** — PowerPoint side only; Excel, image-search, and stock-photo tools deferred

```mermaid
flowchart TB
  Prompt[User prompt] --> Agent[Minimax agent loop]
  Agent --> Tools[Local tools]
  Tools --> OC[OfficeCLI]
  Tools --> Eng[pptx-engine]
  OC --> Disk[".pptx on disk"]
  Eng --> Disk
  Eng --> Render[pptx-render]
  Render --> GUI[Slides GUI]
  Disk --> GUI
```

## Stack (locked)

- **Electron + React + TypeScript** monorepo (matches GenOffice packaging model; keeps file access local)
- Workspace layout:

```text
apeoffice/
  apps/shell/          # Electron main + window chrome + Settings
  apps/slides/         # Slides GUI (viewer/editor)
  packages/agent/      # provider clients + tool loop
  packages/pptx-core/  # vendored/adapted pptx-engine + pptx-render
  packages/office-bridge/  # OfficeCLI process wrapper
  packages/shared/     # types, paths, provider defs, settings store
```

- License posture: Apache-2.0 engines/CLI; attribute GenOffice / OfficeCLI upstreams; **rebrand** (do not ship GenOffice/Hermes trademarks).

## UI direction (locked)

Adopt **interaction/structure** from [Apehealth](https://github.com/roxelfivan/Apehealth) and **design quality rules** from [ui-ux-pro-max-skill](https://github.com/nextlevelbuilder/ui-ux-pro-max-skill). Do **not** clone Apehealth’s cream/terracotta visual skin (that look is a banned AI-default); keep the Ape family UX patterns with an apeoffice-specific token set.

### From Apehealth (patterns to copy)

- App chrome: header with brand + title/subtitle, Settings gear, skip-to-content link ([`AppShell.tsx`](https://github.com/roxelfivan/Apehealth/blob/main/components/AppShell.tsx))
- Settings as a **modal** with focus trap, Escape to close, restore focus ([`SettingsModal.tsx`](https://github.com/roxelfivan/Apehealth/blob/main/components/SettingsModal.tsx))
- BYOK: provider tabs, show/hide key, ephemeral-key toggle, collapsible Advanced (endpoint/model), Cancel/Save
- CSS **semantic tokens** (`--background`, `--foreground`, `--card`, `--field`, `--line`, `--muted`, `--accent`, `--ring`, status colors) + `.btn-primary` / `.btn-secondary` / `.btn-icon` / `.field` utility classes ([`globals.css`](https://github.com/roxelfivan/Apehealth/blob/main/app/globals.css))
- `prefers-reduced-motion` respected; `:focus-visible` rings; min ~48px tap targets
- i18n: English + Traditional Chinese from day one (same as Apehealth); locale drives AI deck language
- Privacy copy near API key: key never leaves device except as credential to the provider

### From ui-ux-pro-max-skill (rules to enforce on every UI surface)

Before implementing UI, run the skill’s search guidance for product=`desktop productivity` / `AI presentation tool`, stack=`react`, and pick one style (lock **Soft UI / calm productivity**, not glassmorphism neon). Then apply:

- WCAG AA contrast; keyboard nav; visible `:focus-visible`; dialog focus trap
- Design tokens only — no one-off hex in components
- One primary CTA per viewport; clear hierarchy
- Touch targets ≥44×44; text reflows without clipping at zoom
- Badge/status meaning not color-alone; `prefers-reduced-motion`
- Anti-patterns to avoid: purple-on-white AI gradients, harsh neon, glow stacks, emoji decoration, dense dashboard chrome in the generate hero
- Pre-delivery checklist from the skill before marking Phase 0/4/6 UI done

### apeoffice token lock (aligned with Apehealth)

- Warm cream paper (`#f4efe4`) + terracotta/gold accent (`#d89612`) matching Apehealth
- Display + UI fonts: Fraunces + DM Sans (same pair as Apehealth), with Noto TC fallbacks
- Slide canvas stays light; dark mode uses Apehealth dark tokens

## Phase 0 — Scaffold, contracts, design system, BYOK Settings

- Init pnpm/npm workspace, Electron+Vite+React, TypeScript, Tailwind (or CSS variables + small utility layer like Apehealth), basic CI (`typecheck`, unit test).
- Install/apply [ui-ux-pro-max](https://github.com/nextlevelbuilder/ui-ux-pro-max-skill) for Cursor in-repo (`uipro init --ai cursor`) so later UI turns follow the skill.
- Create `packages/shared` design tokens + button/field classes matching the locked palette.
- Define generation contracts: `DeckOutline`, `SlideSpec`, `GenerationJob`.
- Shell UI (Apehealth-pattern): brand header, Generate home, Settings gear.
- **Settings → AI (BYOK)** modal (Apehealth behavior):
  - Provider switcher with **per-provider** `apiKey`, `apiEndpoint`, `model`
  - MVP providers: **MiniMax** (default) + **OpenAI-compatible custom**
  - Show/hide key, ephemeral key, Advanced endpoint/model presets
  - Persist in Electron `userData`; keys never committed; only sent to chosen provider
  - Generate CTA disabled until `hasApiKey()`; env `MINIMAX_API_KEY` can seed empty Settings in dev
- Success: app boots; Settings modal a11y works; user pastes MiniMax key and sees provider ready.

## Phase 1 — Local PPTX via OfficeCLI (first working generator)

Fastest path to real files.

- Add [`packages/office-bridge`](packages/office-bridge): spawn/manage OfficeCLI binary (npm package or pinned release download), JSON I/O helpers.
- Implement tool wrappers:
  - `create(path)`
  - `add slide / shape / picture / table` (subset)
  - `set` text/props by path (`/slide[n]/shape[m]`)
  - `get` / `view outline` / `validate`
- CLI/smoke script: `apeoffice gen --fixture` builds a hard-coded 3-slide deck to disk **without** LLM.
- Success: a valid `.pptx` opens in PowerPoint/Keynote/GenOffice; round-trip validate passes.

## Phase 2 — Provider agent loop (prompt → PPTX)

- Build [`packages/agent`](packages/agent): provider-agnostic chat client that reads **active Settings** (key / endpoint / model).
  - MiniMax via OpenAI-compatible Chat Completions + Bearer token (same contract as Apehealth’s MiniMax path)
  - Custom OpenAI-compatible endpoint uses the same wire format
- Streaming + tool-calling loop; tools mapped to OfficeCLI ops only (no web search, no image gen in MVP):
  - `deck_create`, `slide_add`, `shape_add`, `set_text`, `get_outline`, `validate`
- System prompt: force structured slide plans, path-based edits, max slides, reject inventing offline media URLs.
- UI: “Generate” panel — prompt in → progress events → output `.pptx` path; if no key, deep-link to Settings.
- Success: user pastes MiniMax key in Settings, enters one prompt, gets a multi-slide `.pptx` via local tools.

## Phase 3 — Vendor GenOffice PPT engines (in-process core)

Stop depending on CLI alone for GUI/fidelity.

- Copy/adapt Apache-2.0 packages from GenOffice into [`packages/pptx-core`](packages/pptx-core):
  - `pptx-engine` (open/save, surgical patch)
  - `pptx-render` (layout tree, EMU→px, fills, geometry)
- Thin facade: `openPptx`, `savePptx`, `listSlides`, `getSlideModel`, `renderSlide(slideIndex)`.
- Keep OfficeCLI for agent mutations **or** dual-write: agent can call engine APIs where safer; document one source of truth (prefer **file on disk** as SoT; both tools read/write the same path).
- Success: open a Phase-2-generated deck in-process and render slide thumbnails without OfficeCLI `view`.

## Phase 4 — Slides GUI (viewer + light edit)

- [`apps/slides`](apps/slides): canvas viewer (Konva or canvas2d) driven by `pptx-render` output.
- Layout: left filmstrip, center stage, right/bottom Generate panel — still **one primary CTA** (“Generate” or “Save”) per focused mode; reuse shared tokens/buttons from Phase 0.
- Features for MVP GUI:
  - Open/save `.pptx`
  - Slide filmstrip + stage
  - Select text shape → edit text → mark dirty → `savePptx` patch
  - Present/fullscreen (optional light)
- Empty/error/loading states with clear copy (ui-ux-pro-max UX guidelines); no color-only status.
- Success: generate with agent, immediately open/edit/save in GUI without leaving the app; UI passes focus/contrast smoke check.

## Phase 5 — Closed-loop generation quality

- Port GenOffice-style checks into local tools:
  - overflow / overlap audit (from render metrics)
  - `slides_replace`-equivalent: regenerate one slide from `SlideSpec`
- Agent loop: `plan → build → audit → fix (N rounds) → final save`.
- Persist job artifacts under a project folder: `outline.json`, `pages/*.json`, `out.pptx`, `shots/*.png` (PNG via local render or headless snapshot).
- Success: measurable reduction in broken layouts vs single-shot Phase 2.

## Phase 6 — Product hardening (still PPT-only)

- File UX: recent files, Save As, reveal in Finder.
- Error surfacing for provider rate limits / tool failures; resumable jobs; unsaved-change warning before discard (ui-ux-pro-max form/UX rules).
- Final UI pass with ui-ux-pro-max pre-delivery checklist (a11y, reduced motion, zoom, keyboard).
- Packaging: macOS arm64 Electron build (match your machine); ad-hoc sign for local dist.
- Docs: Settings BYOK walkthrough (Apehealth-style), what is local vs provider network, attribution NOTICE.
- Explicit non-goals remain: Excel, PDF, Genspark tools, stock image APIs, Univer Slides.

## Out of scope for this plan

- Univer commercial Slides / Exchange server
- Excel / Docs editors
- Image generation & web search (add later as optional Minimax media / Serper keys)
- Full PowerPoint parity (animations, morph, VBA)

## Risk notes

- GenOffice packages are monorepo-internal — expect **vendoring + adaptation**, not a clean npm install.
- OfficeCLI element coverage is broad; MVP must **subset** tools or the agent will thrash.
- “Fully local” means **files local**; LLM calls leave the machine to the user-chosen provider unless Settings points at a local OpenAI-compatible endpoint.
