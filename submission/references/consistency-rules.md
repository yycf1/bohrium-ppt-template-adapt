# Consistency rules — whole-deck uniformity

The skill enforces batch consistency BY CONSTRUCTION (every page is
created from the template's layouts in one scripted pass), then AUDITS
it on the final file. Nothing is hand-tuned per page.

## Applied uniformly at build time

1. **Page numbers** — a real `slidenum` field on every page: cloned from
   the layout's placeholder when it has one, otherwise inserted
   bottom-right at 12pt (recorded per page in
   `build-report.consistency_actions`). `meta.page_numbers: false` only
   when the case forbids them.
2. **Footer text** — `meta.footer_text` goes to the layout's footer
   placeholder when present (cloned to the slide), else a discreet 10pt
   text box bottom-left. Same string on every page.
3. **Title geometry & size** — titles come from layout placeholders; we
   never reposition them per page. Explicit ladder sizes, when needed,
   are uniform per part (all titles at one step).
4. **Font floors** — body never below 12pt, titles never below 18pt.
5. **Whitespace** — images stay inside the safe area (never over the
   title band); text placeholders are narrowed only when an image must
   share the page, and that adjustment is logged.

## Audited after build + export (ta_export)

| check | passes when |
|-|-|
| `title_position_uniform` | all pages' title placeholders share geometry (same layout family) |
| `title_size_uniform` | one title size across pages |
| `body_below_floor` | no body run < 12pt |
| `page_numbers_missing` | every page carries a slidenum field |
| `integrity` | pptx reopens; slide count matches plan; no broken image rels |
| `page_count_match` | PDF pages == pptx slides |
| `text_survival` | each page's title (first 24 chars) + body keywords appear in the PDF page |
| `non_blank` | every rendered PNG has pixel variance |
| `images_consistent` | per-page picture count: pptx == PDF |
| `font_substitution` | theme fonts vs fonts actually embedded in the PDF — recorded, not "passed" |

Failing checks mean: fix the plan → rebuild as the next version →
re-export. Checks that could not run (no converter / no PIL / no
pymupdf) are reported as not-run with the reason; the editable deck
remains the deliverable.

## Source-vs-final deviation log

`page-map.md` + `deviation-log.md` under `/app/output` list, per page:
source slide, title before/after, whether every source number survived,
picture counts src→out, notes kept. This is the reviewer's entry point
for "整册能否被他人按记录复跑并逐页核对".
