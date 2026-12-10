# migrate-plan.json — schema and worked fragment

The plan is the ONLY model-authored artifact. Everything downstream is
scripted from it, so keep it exact and complete.

## Top level

```json
{
  "schema": "ppt-template-adapt/plan/v1",
  "meta": {
    "route": "migrate",
    "slide_limit": 12,
    "language": "en",
    "audience": "group meeting",
    "footer_text": "FusionQA — group meeting 2026-12-10",
    "page_numbers": true,
    "font_latin": null,
    "font_ea": null,
    "dropped_slides": [7],
    "dropped_reasons": {"7": "backup slide (raw appendix table)"}
  },
  "slides": [ ... one entry per output page, in order ... ]
}
```

- `route` comes from the probe digest (`migrate` / `build` /
  `reformat`). For `reformat` (source deck, no target template) the
  plan is `meta` only — empty `slides`; the build reformats in place
  and the gate passes with a note.
- `slide_limit`, `audience`, `language`, footer rules come from the case.
- `font_latin` / `font_ea` only when the case or template demands an
  explicit pair; leaving them null inherits the theme fonts (preferred).
- `dropped_slides` silences the gate's dropped-pages warning; each drop
  needs a reason.

## Slide entry

```json
{
  "no": 4,
  "source_slide": 4,
  "layout": "Title and Content",
  "role": "content",
  "title": "Calibration lifts exact match on all three benchmarks",
  "bullets": [
    {"text": "NaturalQA: 62.4 → 71.8 EM"},
    {"text": "TriviaQA: 55.1 → 63.9 EM"},
    {"text": "SQuAD-open: 48.7 → 56.2 EM"}
  ],
  "claim": "Numbers are test-set exact match, copied verbatim",
  "images": [
    {"media": "slide-04-img-1.png", "box": [0.52, 0.30, 0.44, 0.60]}
  ],
  "notes": "Walk the three numbers left to right; stress that the gains
            hold across retrieval depths. Transition: why does calibration
            help? Next page shows the fusion error drop.",
  "evidence": {"kind": "source_slide", "loc": "slide 4 body",
               "quote": "62.4 to 71.8 on NaturalQA"},
  "body_size_pt": 16
}
```

Field rules:

- `no` — 1-based output page number, dense and ordered.
- `source_slide` — the source deck page this content migrates from, or
  `"new"` with `reason_new` (new pages carrying numbers must declare
  `numbers_exception` with provenance).
- `layout` — EXACT layout name from the probe digest catalog (the gate
  hard-fails unknown names; fuzzy matches only downgrade to warnings).
- `title` — one claim per page; ≤ ~10 words; verbatim numbers allowed.
- `bullets` — list of `{text}` (or plain strings), ≤6 per page, each a
  speakable phrase. Compression may drop words, never alter numbers.
- `images[].media` — file name from `/app/work/media/` exactly as the
  digest lists it. `box` is `[left, top, width, height]` as slide
  fractions; omit it to use the picture placeholder / safe area.
  `crop: "center"` only when the aspect mismatch is extreme.
- `evidence.quote` — ≥12 characters, must appear in the cited source
  slide (whitespace-normalized). This is what makes the page map
  auditable.
- `body_size_pt` / `title_size_pt` — set ONLY to a ladder step the check
  report suggested (`ladder_suggestions`); absent = inherit the layout.

## Verbatim number rule

Every number token (`\d+(?:[.,]\d+)?%?`) in `title` + `bullets` must
appear character-for-character in the source slide's text (or be listed
in `numbers_exception` with a provenance note, e.g. page numbers added
by the template). The gate enforces this; do not fight it — fix the
plan.

## What NOT to plan

- No colors (theme colors win; explicit `title_color` only when the case
  demands it — the gate flags low contrast).
- No geometry for placeholders (inherit from the layout); `box` is for
  images only.
- No new factual content beyond the source deck / provided material.
