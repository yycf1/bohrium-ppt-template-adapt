# Minimal calling example — ILLUSTRATIVE ONLY

This is a hand-written micro-example showing the interface and one
round of outputs. It is NOT a formal case result; the platform's fixed
cases provide their own materials. All numbers below are invented for
the illustration.

## Input (what a case provides)

```
/input/case.json   -> {"case_id": "demo-01", "slide_limit": 5,
                       "audience": "lab group meeting",
                       "output_contract": {...}}
/input/task.md     -> "把 source-deck.pptx 迁入 template.pptx，保持全部
                       数字与图表，16:9，页脚带日期，不超过 5 页"
materials          -> source-deck.pptx (6 slides, 4:3, 2 figures)
                      template.pptx (16:9, 6 layouts, theme fonts
                      Latin "Aptos" / EA "等线")
```

## Calls (in order)

```bash
python3 scripts/ta_probe.py --case /input/case.json \
    --task /input/task.md --work /app/work \
    --result-out /app/output/result.json
# model writes /app/work/migrate-plan.json from probe-digest.json
python3 scripts/ta_check.py --plan /app/work/migrate-plan.json \
    --probe /app/work/probe.json          # exit 0
python3 scripts/ta_build.py --plan /app/work/migrate-plan.json \
    --probe /app/work/probe.json --out /app/output/deck.pptx \
    --work /app/work --version-tag v1
python3 scripts/ta_export.py --deck /app/output/deck.pptx \
    --work /app/work --probe /app/work/probe.json --out-dir /app/output
# model fills /app/output/result.json
```

## Indicative output (abridged, marked as example)

```
/app/output/
  deck.pptx          5 slides, every page on a template layout,
                     page numbers on all pages, 2 figures contain-fitted
  deck.pdf           5 pages
  renders/slide-01..05.png
  page-map.md        page 4 <- source slide 4, numbers kept: yes,
                     pics 1->1, notes: yes ...
  deviation-log.md   title positions uniform; font substitution: Aptos
                     -> Liberation Sans in the PDF (theme fonts kept in
                     the pptx); source slide 6 dropped (appendix, reason
                     logged)
  result.json        status ok; page_map[]; export_checks{...};
                     uncertainty[font substitution, dropped slide];
                     changes[v1 initial migration]
/app/work/
  probe.json  probe-digest.json  migrate-plan.json  check-report.json
  build-report.json  slide-text.json  media/slide-04-img-1.png ...
  versions/v1/{migrate-plan.json, slide-text.json, deck.pptx, change.json}
```

## One gate rejection round (illustration)

First plan had bullet `"gain of about 10 points on NaturalQA"` — the
verbatim gate failed: `numbers not in source slide 4: ['10']`. Fix:
`"NaturalQA: 62.4 → 71.8 EM"` (both numbers copied character-for-
character). Re-run: exit 0. This is the intended loop: fix the PLAN,
never the reports.
