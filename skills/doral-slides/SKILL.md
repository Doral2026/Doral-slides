---
name: doral-slides
description: >
  Modular, editable-first presentation engine that turns documents, outlines,
  images, or topics into native PowerPoint (.pptx) decks with editable text,
  native charts with embedded Excel data, native tables, speaker notes, and
  optional transitions. Supports 12 narrative scenarios decoupled from 12
  design-token themes (plus custom brand tokens), strict user outline/order
  locking, user-supplied image-first layouts, multi-canvas ratios (16:9, 4:3,
  3:4, 1:1, 9:16, A4), existing .pptx template hydration, and old-deck
  redesign. Use when the user asks to create, design, redesign, or fill a PPT,
  PPTX, slide deck, pitch deck, report deck, courseware, or social-card slides,
  or mentions Doral-slides / doral-slides.
author: Doral
source: https://github.com/Doral2026/Doral-slides
---

# Doral Slides

> ⚙️ Client-agnostic: works in Trae CN / Qoder / WorkBuddy / Claude Code / Codex / Cursor — any client supporting the Agent Skills spec.

A decoupled, editable-first presentation skill built on a three-layer architecture: **User Constraints > Visual Theme Tokens > Scenario Skeleton**. Instead of writing brittle coordinate-heavy SVG per slide, the agent authors a clean semantic JSON blueprint (`deck.json`), validates it with a deterministic linter, and compiles it into a 100% native editable `.pptx` file.

## When to Use

- Create a native editable `.pptx` deck from PDF, DOCX, XLSX, Markdown, URLs, pasted notes, or a topic.
- Build a presentation strictly following the user's custom slide order, per-slide outline, or uploaded photos/screenshots.
- Hydrate an existing `.pptx` template with new content while preserving its slide master and styling.
- Redesign or modernize an existing ugly `.pptx`, or reconstruct slide pages from images/PDFs into editable native slides.
- Generate multi-canvas visual decks (16:9 widescreen, 4:3, 3:4 Xiaohongshu cards, 1:1 square, 9:16 story, A4 handout) with speaker notes.

## Priority Hierarchy (User-First Override)

Resolve all decisions strictly in this precedence order:

1. **User-specified order, materials, and images (Highest)**: If the user gives a slide order, page count, exact wording, or assigns specific photos/data to specific pages, lock them verbatim. Never reorder, drop, or inject unrequested scenario slides.
2. **Theme and brand customization**: Honor user-requested theme names, brand hex colors, reference image aesthetics, or typography overrides.
3. **Built-in scenario skeleton (Fallback only)**: Use the 12 scenario packs only when the user does not provide a fixed outline.

## Execution Modes

- **Standard Co-Creation Mode (Default)**: After ingesting sources, present a concise 1-block Blueprint Confirmation (selected scenario or locked user order, theme token, canvas ratio, slide-by-slide title list, and asset mapping). Wait for confirmation before building.
- **Express Direct Mode**: Triggered when the user says "quickly", "direct", "skip confirmation", "直接生成", or "快速做". Resolve all defaults autonomously and deliver the validated `.pptx` in one uninterrupted pass.
- **Template Hydration Mode**: Triggered when the user supplies an existing `.pptx` template to fill. Pass `--template <path.pptx>` to `build_pptx.py` so layouts and unmodified slides stay intact.
- **Targeted Revision Mode**: For post-delivery edits (such as changing slide 3's chart or switching the global theme), edit only the affected nodes in `deck.json`, rerun `lint_deck.py`, and rebuild without redoing untouched slides.

## Four-Stage Workflow

### Stage 1: Source Intake and Asset Inspection

1. Collect all user-provided inputs (files, text, URLs, images, or existing `.pptx`).
2. Run the intake script to normalize documents and inspect image aspect ratios:

```bash
python3 scripts/ingest_sources.py <input_paths_or_dir> --out work/intake_summary.json
```

3. Separate verified source facts from illustrative/scenario estimates. Label any placeholder or simulated numbers explicitly on the slide and never fabricate factual citations.

### Stage 2: Narrative Planning and Art Direction

1. Read `references/scenarios.md` (if no user outline is locked) and `references/themes.md` to pick or synthesize a Theme Token.
2. Read `references/blueprint-schema.md` for exact JSON fields and layout types.
3. Lock three decoupled parameters:
   - **Canvas**: `16:9` (default), `4:3`, `3:4`, `1:1`, `9:16`, or `a4`.
   - **Theme**: Pick one of the 12 built-in themes or define `custom_theme` tokens extracted from the user's brand colors/photos.
   - **Slide Roster**: Respect user order if given; otherwise apply the chosen scenario arc. Vary layout types across adjacent slides so no two consecutive body slides share the exact same grid.

### Stage 3: Author Semantic Blueprint and Run Layout Linter

1. Write `work/deck.json` following `references/blueprint-schema.md`.
2. Apply **Asset-First Composition** whenever user photos or screenshots exist:
   - Wide landscape images (`ratio >= 1.35`) fit `hero_cover`, `image_split`, or `image_gallery`.
   - Portrait images (`ratio <= 0.85`) fit `image_split` (vertical side panel) or `gallery_3up`.
   - Never stretch images; the renderer always applies aspect-preserving cover/contain framing.
3. Include native editable objects wherever appropriate:
   - Use `chart` blocks (`bar`, `line`, `pie`, `doughnut`) for quantitative series so PowerPoint embeds real editable Excel data.
   - Use `table` blocks for structured comparisons.
   - Use `freeform` escape-hatch layers only when a slide needs bespoke callout badges or custom geometry outside standard layouts.
   - Write concise, spoken-style `notes` for every slide.
4. Run the deterministic preflight linter before building:

```bash
python3 scripts/lint_deck.py work/deck.json
```

5. Fix every reported `ERROR` (such as missing image files, severe text overflow, or failing contrast) and rerun until `lint_deck.py` exits with code `0`.

### Stage 4: Build Native PPTX and Verify Output

1. Compile the validated JSON blueprint into a native `.pptx`:

```bash
python3 scripts/build_pptx.py work/deck.json --out output/presentation.pptx
```

   Optional flags:
   - `--template <existing.pptx>`: Hydrate an existing PowerPoint template.
   - `--transition fade|push|none`: Apply slide transitions (default `fade`).
   - `--no-notes`: Omit speaker notes if the user explicitly asks for a clean deck without notes.

2. Verify the generated `.pptx` opens cleanly, confirm slide count and native shape/chart/table counts, and deliver the file to the user.

## Editable-First Contract

- Every text element must be a native editable PowerPoint text frame. Never rasterize text into flat images.
- Every quantitative chart should be rendered as a native PowerPoint chart with embedded worksheet data unless the user explicitly asks for a static custom figure.
- Every table must be a native PowerPoint table object.
- Keep body copy readable: maintain minimum 14 pt body size on 16:9 decks, strong foreground/background contrast (>= 4.5:1), and generous negative space.

## Gotchas

- Never override a user's explicit slide sequence with a built-in scenario's default chapters.
- Never place dark text on a dark slide polarity (`polarity: "dark"`) or light text on a light polarity (`polarity: "light"`). Rely on theme tokens rather than hardcoding random colors.
- Do not cram long paragraphs into KPI cards or 4-quadrant grids; keep card bullets under 28 Chinese characters (or 14 English words) per line so `lint_deck.py` passes cleanly.
- If `python-pptx`, `Pillow`, or `pypdf` is missing in the environment, install it first (`pip install python-pptx Pillow pypdf python-docx openpyxl`) before running the scripts.
