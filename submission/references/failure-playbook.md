# Failure playbook — degradation matrix

Principle: a partial result that names its limits beats a fabricated
complete one. Every degradation below must appear in
`result.status_reason`, `result.uncertainty` or `result.anomalies_and_issues`.

| # | failure | detect where | action |
|-|-|-|-|
| 1 | no source deck AND no template | probe (`route=error`) | result.json `status=error`; list what was searched; no deck built |
| 2 | template pptx unreadable/locked | probe `inspect_error` | if source deck exists: reformat route (in-place fixes, no template inheritance — big deviation, say so); else error |
| 3 | python-pptx unavailable | probe tools | error honestly: the pipeline cannot build pptx; report and stop (do not hand-write XML) |
| 4 | template lacks a needed layout | build fallback | nearest layout via hints; recorded in `layout_choices.via` + result.uncertainty |
| 5 | layout lacks body/title placeholder | build warnings | content kept in speaker notes; warning logged; consider another layout |
| 6 | text overflows even at ladder floor | gate hard fail | compress bullets (keep numbers verbatim) or split the page; NEVER plan sub-floor sizes |
| 7 | image file missing/corrupt in source | probe extract_error / build skip | reference_only: keep the figure label + caption in a bullet, note in uncertainty |
| 8 | bitmap too small (<300px) | gate warning | reference_only instead of soft upscale |
| 9 | theme font missing locally | probe `font_risk` | keep theme fonts (editable pptx still references them); export records the substitution; never inject exotic fonts |
| 10 | PDF converter missing | export degradation | deliver editable pptx; render checks marked not-run; renders/ absent |
| 11 | pymupdf/PIL missing | export render_check_error | PDF may still exist; PNG/blank checks not-run, stated |
| 12 | export shows blank pages / lost text | export checks | rebuild the affected page (plan fix), re-export; if systemic (converter quirk), document per page |
| 13 | slide limit exceeded | gate hard fail | merge weakest pages, record merges in meta.dropped_reasons |
| 14 | case asks the impossible (5 pages from 40) | planning | prioritize: claim chain > method > results > limitations; record the triage |
| 15 | repeated runs differ | any | the pipeline is deterministic given a plan; differences come from plan edits — the version log in `changes[]` is the audit trail |

Statuses for `result.json`:

- `ok` — all gate/export checks passed or only benign warnings.
- `partial` — deck delivered; name every degradation (e.g. render
  checks not-run, layout fallback, reference_only figure).
- `error` — no defensible deck could be built; say exactly why.

Never: fabricate a render result, silently drop a source page, edit
masters to "fix" a layout problem, or invent content to fill a template.
