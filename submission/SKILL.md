---
name: ppt-template-adapt
description: Migrate an academic deck into a target PowerPoint template with real master/layout/placeholder inheritance, verbatim number transfer, aspect-safe figure refitting, a font ladder that stops overflow, deck-wide footer/page-number consistency, and PDF/PNG render verification with per-page deviation logs. Use when asked to 迁移/适配/套用/更换 PPT 或演示稿模板, restyle/reformat/rebrand slides, enforce 模板/字体/图表/排版 constraints across a deck, or deliver 可编辑 pptx plus 导出 PDF.
---

# ppt-template-adapt — template-compliant deck migration

You are moving an existing academic deck into a NEW master/layout-based
template (or reformatting it under explicit format constraints). The
non-negotiables:

1. **Real inheritance** — pages are created from the template's own
   layouts via python-pptx cloning; masters/layouts/theme are never
   edited. The slide→layout→master relationship stays auditable.
2. **Verbatim content** — numbers, figure labels and claims are copied
   character-for-character from the source deck; compression may drop
   words, never alter a number. A scripted gate enforces this.
3. **No overflow by silence** — text is fitted with an explicit,
   explainable font ladder (title ≥18pt, body ≥12pt floors); if the floor
   does not fit, the page is compressed or split instead of shrinking
   text into unreadability.
4. **Figures keep their aspect** — contain-fit or declared center-crop,
   never stretched; scale factors are recorded.
5. **Whole-deck consistency** — one batch pass unifies page numbers,
   footers, title geometry and font hierarchy; a scripted audit checks
   every page and the exported render.
6. **Honesty** — render checks that did not run are reported as
   not-run; degradation paths are documented, never faked.

## Inputs

- `/input/case.json` — task instructions, constraints (audience,
  duration, slide limit, language, footer/style rules),
  `output_contract`.
- `/input/task.md` — the task statement. Read it; never assume content
  from file names.
- Materials discovered by `ta_probe.py`: source deck `.pptx`, target
  template `.pptx` (master/layout based), optional paper PDF.

Work under `/app/work`; deliverables go under `/app/output`.

**Scripts live in this skill's `scripts/` directory** (when installed by
the platform: `/skills/weekly-skill/scripts/`). Resolve every path below
against the skill base directory shown in the resource header.

## Workflow

Keep model work small: phases 0, 2, 3, 4 are scripted; you author only
`migrate-plan.json` (phase 1) and `result.json` (phase 5). The whole run
should fit comfortably in the execution budget.

### Phase 0 — probe (scripted)

```bash
python3 scripts/ta_probe.py --case /input/case.json --task /input/task.md \
    --work /app/work --result-out /app/output/result.json
```

Read `/app/work/probe-digest.json` (NOT probe.json — the digest is the
token-budgeted view). It contains the template layout catalog with
placeholder geometry, theme fonts/colors, per-source-slide texts, image
inventory (`/app/work/media/`), the route
(`migrate` / `build` / `reformat`) and font-availability risk. If
`status=error`, follow `references/failure-playbook.md` and degrade
honestly (a partial deck with honest limits beats a fabricated one).

### Phase 1 — migration plan (model; the ONLY content-authoring step)

Write `/app/work/migrate-plan.json` following
`references/plan-schema.md`. For every output page:

- `source_slide` (which source page this migrates) or `"new"` +
  `reason_new`;
- `layout` — exact template layout name from the catalog;
- `title` (states the page's claim), `bullets` (≤6 speakable phrases),
  optional `claim` for a subtitle placeholder;
- verbatim sourcing: numbers copied exactly; every page carries
  `evidence.quote` — a real substring of that source slide's text;
- `images` — reference media files by name (`slide-03-img-1.png`),
  optionally `box` (fractions of slide) or `crop: "center"`;
- `notes` — speaker notes (what to say, transitions), not a re-read;
- `body_size_pt` / `title_size_pt` only when the check report suggests a
  ladder step; otherwise inherit the layout's formatting;
- `meta` — `slide_limit`, `footer_text`, `page_numbers` (default true),
  `dropped_slides` (source pages intentionally not migrated, with
  reasons in `meta.dropped_reasons`).

Respect audience/duration/language constraints from the case. Order
pages by the argument, keep the source's factual content complete.

`reformat` route (source deck, no target template): the plan carries
`meta` only — `slides` stays empty; the build reformats the source deck
in place (page numbers, footer, font floors ≥12pt, every bump logged)
and the gate passes with a note. Record the missing template as a
deviation in `result.uncertainty`.

### Phase 2 — gate (scripted; must pass before building)

```bash
python3 scripts/ta_check.py --plan /app/work/migrate-plan.json \
    --probe /app/work/probe.json
```

Exit 2 = hard fail (bad layout ref, number not in source, quote not
found, text overflowing even at the ladder floor, over slide limit).
Read `/app/work/check-report.json`, fix the PLAN (never the report),
re-run until exit 0. Warnings (density, tiny bitmaps, dropped pages)
should be fixed when cheap.

### Phase 3 — build (scripted, master-preserving)

```bash
python3 scripts/ta_build.py --plan /app/work/migrate-plan.json \
    --probe /app/work/probe.json --out /app/output/deck.pptx \
    --work /app/work --version-tag v1 --change-note "initial migration"
```

Copies the template, drops its sample slides, rebuilds every page on
the template's layouts, inserts pictures aspect-safely, applies the
Latin/East-Asian font pair when the plan asks, and adds page
numbers/footers deck-wide. Read `/app/work/build-report.json`:
`inheritance` documents each page's layout/master lineage;
`font_overrides`, `placed_images` (with scale factors),
`consistency_actions` and `warnings` are your deviation record. If
warnings report overflow re-checks, fix the plan and rebuild as v2.

### Phase 4 — export & audit (scripted)

```bash
python3 scripts/ta_export.py --deck /app/output/deck.pptx \
    --work /app/work --probe /app/work/probe.json \
    --plan /app/work/migrate-plan.json --out-dir /app/output
```

Produces `/app/output/deck.pdf`, `/app/output/renders/slide-NN.png`,
`page-map.md` (page-level evidence map: page ↔ source slide ↔ numbers
kept ↔ pictures), `deviation-log.md`, and checks integrity, text
survival in the PDF, non-blank renders, image-count consistency, font
substitution, and whole-deck uniformity (title geometry/size, ladder
floors, page numbers). Any failing check → fix plan → rebuild (v2, with
`--change-note`) → re-export. If no converter exists, the deck stays
the deliverable and the report says the render checks were NOT run.

### Phase 5 — result.json (model)

Fill `/app/output/result.json` (skeleton from Phase 0): `status`
(ok/partial/error + reason), `deck` (route, slide count, template,
inheritance summary from build-report), `page_map` (one entry per page:
source slide, layout, evidence quote, images with scales),
`main_results`, `sources` (input file paths), `export_checks` (from
export-report, including degradations), `checks` (gate + build +
consistency results), `uncertainty` (font substitution, crop choices,
layout fallbacks), `changes` (version log with change notes). Include
every `output_contract` field from the case; if one cannot be produced,
say why honestly.

## Iteration (reviewer feedback or edit requests)

Edit `migrate-plan.json` (never the deck XML by hand) → Phase 2 gate →
Phase 3 with `--version-tag v2 --change-note "..."` → Phase 4. Version
snapshots under `/app/work/versions/` allow rollback. Audience/language
switches are plan-level edits.

## Failure handling (summary)

Template lacks a needed layout → nearest layout + recorded deviation.
Placeholder missing on layout → content kept in notes + warning logged.
Text cannot fit at floors → compress/split the page, never shrink below
floors. Font missing locally → keep theme fonts (they survive in the
editable pptx), record the export-time substitution. Image unreadable →
reference_only with note. Export fails → deliver editable pptx + honest
not-run status. Details: `references/failure-playbook.md`.

## Hard rules

1. Never modify the template's or source deck's masters/layouts/theme.
2. Never alter a number while compressing; the gate enforces verbatim.
3. Never claim a render/consistency check passed when it was not run.
4. Never stretch a figure; contain-fit or declared crop only.
5. Scripts are stdlib + python-pptx + optional PIL/pymupdf; no network.
   Everything must degrade honestly if a library is missing.

## References

- `references/plan-schema.md` — the plan JSON contract + worked fragment
- `references/template-playbook.md` — layout picking, placeholder
  fallbacks, font ladder rules, CJK/Latin pairing
- `references/consistency-rules.md` — batch uniformity rules and the
  audit list ta_export runs
- `references/failure-playbook.md` — degradation matrix
- `examples/minimal-example.md` — one illustrative micro-run (marked as
  an example, not a formal case result)
