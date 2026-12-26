---
name: design-anti-slop
description: Institutional editorial aesthetic, grid discipline, tabular numerals, native OOXML chart polish, and anti-slop rules for OfficePilot PPTX slides and HTML audit reports.
---

# Design Anti-Slop

Synthesized from `taste-skill`, `impeccable`, `emilkowalski/skills`, and `anthropics-skills` (`pptx`, `frontend-design`) for OfficePilot's editable `.pptx` decks and standalone HTML audit reports.

## Scope

- PowerPoint slide compilation (`src/officepilot/compiler/`)
- Standalone HTML audit report (`src/officepilot/audit/`)

## Palette & Hierarchy (Institutional Editorial)

- **Neutral base dominates (80%+ of surface):** warm alabaster / crisp slate canvas (`#F7F7F5` or `#F8FAFC`), pure surface cards only where tabular grouping helps (`#FFFFFF`), hairline borders (`#E2E8F0` / 8% ink), deep charcoal primary text (`#1A1D21`), muted slate secondary text (`#525866`).
- **One primary accent:** one disciplined brand accent (e.g., deep slate navy `#1B365D` or steel blue `#2B4C7E`) for active headers, primary chart series, and key callouts. Never sprinkle multiple competing accents.
- **Semantic colors strictly for validation status:**
  - Green (`#166534` / subtle `#DCFCE7` tint): `PASS` / `RECALCULATED`
  - Amber (`#92400E` / subtle `#FEF3C7` tint): `WARN` / `CACHED_ONLY`
  - Red (`#991B1B` / subtle `#FEE2E2` tint): `FAIL` / formula errors
- **Banned AI-slop aesthetics:** purple/neon gradients, glowing cards, drop-shadow soup, decorative corner badges, gratuitous rounded SaaS trios, colored left-edge accent stripes on every box, routine `→` arrows, decorative icons, or hero marketing clutter on analytical pages.

## Typography & Numerals

- **Tabular numerals everywhere financial numbers appear:** `font-variant-numeric: tabular-nums` in HTML tables/KPIs; aligned right-justified numeric columns in PPTX tables.
- **Safe cross-platform PPTX fonts:** use fonts that render consistently across Office and LibreOffice (`Calibri`, `Arial`, `Cambria`). Avoid fonts with unreliable metrics substitution for tight table cells.
- **Tight display tracking & capped prose:** slightly tighter letter-spacing (`-0.02em`) on large HTML headings; cap narrative prose at `65ch–80ch`. Avoid ALL-CAPS eyebrow spam and single-word colored/italic headline tells.
- **Consistent financial number formatting:** currency with unit in header (`Revenue ($M)`), negatives in parentheses `($1.2M)`, zero as `–`, percentages to 1 decimal (`14.2%`).

## Slide Grid & Native OOXML Discipline

- **Strict 16:9 canvas with explicit margins:** set slide dimensions explicitly (`13.333" x 7.5"` widescreen), enforce a 12-column grid with outer margins (`>= 0.6"` left/right, `>= 0.5"` top/bottom), and keep generous whitespace.
- **Zero overlap:** never let chart labels, legends, callouts, table rows, or footers collide. Calculate box heights from font metrics and row counts.
- **Native PowerPoint charts:** always emit editable `python-pptx` native charts (never rasterized PNG substitutes for bar/column/line charts). Explicitly set titles, axis visibility, quiet hairline value gridlines, hidden redundant legends on single-series charts, and readable data label positions (`inEnd`/`ctr`/`inBase` on stacked charts—never `outEnd`).
- **One message per slide:** state the finding in the slide title (action title with the key number), back it with one primary visual or table, and align all supporting elements on the grid.
- **Mandatory cell-lineage footer:** every analytical slide carries a quiet, aligned footer citing exact workbook provenance and cache state (e.g., `Source: IS!D14 [Formula · Recalculated] | Unit: $M`).

## HTML Audit Report Craft

- **Start inside the data:** lead with workbook summary, tie-out status counts, and filterable findings/lineage table—no marketing hero.
- **Responsive and scannable:** single-column reflow on narrow viewports, sticky table headers, visible keyboard focus rings, clear empty states (`"No formula overrides detected."`), and zero unrequested looping motion.
- **Interaction restraint:** instant state switches for filters/tabs; if transitioning drawers or expandable rows, keep transitions under `200ms` with strong `ease-out` and respect `prefers-reduced-motion`.
