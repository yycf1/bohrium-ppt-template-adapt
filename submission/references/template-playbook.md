# Template playbook — layouts, placeholders, fonts, ladders

## Reading the template (from the probe digest)

- `template.layouts[]` — every layout with name, master, and
  placeholders (`idx`, `type`, `pos_in` = [left, top, width, height] in
  inches). This is your menu; the plan may only order from it.
- `template.theme` — `major_font`/`minor_font` (`latin` + `ea`) and the
  color scheme (`dk1/lt1/accent1..6`). Titles inherit major, bodies
  inherit minor; you normally set NEITHER.
- `template.slide_size_in` — if the source deck differs (e.g. 4:3 →
  16:9), say so in `result.uncertainty`: aspect-safe image refitting is
  mandatory, text gets re-flowed by the ladder.

## Picking a layout per page

Priority: exact task instruction > page role > default content layout.

| role | prefer name fragments |
|-|-|
| title/cover | title, 封面, 标题 |
| section break | section, 节标题 |
| content | title and content, 内容, one column |
| comparison | two content, comparison, 两栏 |
| figure page | picture, image, 图片, title only |
| closing | closing, thank, 致谢 |

Fallback order (recorded in build-report): exact name → fuzzy name →
role hint → second layout of the master. A fallback is a DEVIATION —
mention it in `result.uncertainty`.

## Placeholder filling

- `ta_build` clones every content placeholder from the layout (title,
  body, subtitle, picture) — that IS the inheritance. Footer-type
  placeholders (date/footer/slide-number) are not cloned by the library;
  the build inserts page-number fields and footer text itself so the
  deck is uniform.
- Title goes to the title placeholder (or idx 0 / CENTER_TITLE). Bullets
  go to the body/object placeholder; if the layout has none, the bullets
  are kept in the notes and a warning is logged — do not paste them into
  free text boxes.
- A picture placeholder receives `insert_picture` (PowerPoint keeps the
  aspect); otherwise images are placed in the plan `box` or the safe
  area (right 42%, below the title band), contain-fitted.

## Font ladder (版式约束, explainable)

Floors: title ≥18pt, body ≥12pt. Ladders tried by the gate:
title [36, 32, 28, 24, 20, 18], body [20, 18, 16, 14, 12].

- The gate reports the first step that fits (`ladder_suggestions`);
  copy it into `body_size_pt`/`title_size_pt` only then.
- If even the floor does not fit: compress the text (drop words, keep
  numbers) or split the page. NEVER plan a size below the floor, and
  never let text silently overflow — the export audit re-checks.
- Explicit sizes are deviations from the layout's own formatting; they
  are logged in `build-report.font_overrides` with the reason.

## CJK / Latin pairing (字体颜色)

- Default: inherit theme fonts on both axes. The pptx keeps referencing
  the theme's `latin`/`ea` typefaces even when the render machine lacks
  them (export records the substitution — that is the honest behavior).
- Only when the case demands an explicit pair, set `meta.font_latin` +
  `meta.font_ea`: the build writes `a:latin` AND `a:ea` on body runs, so
  mixed Chinese/English does not fall back unpredictably.
- Colors: theme colors win. Explicit `title_color` triggers a contrast
  check against the theme background (`lt1`); <3:1 is flagged. Do not
  hand-pick body colors.

## Figure adaptation (图表适配)

- Contain-fit by default: the image keeps its aspect inside the target
  box; the scale factor is recorded per image.
- `crop: "center"` only when aspect mismatch > 1.6 AND the cropped-away
  content is dispensable (charts usually are NOT — crop borders, not
  axes/legends).
- Bitmaps < 300 px on the long edge are flagged; prefer reference_only
  ("see Fig. 3 in the paper") over a soft upscale.
- Vector charts extracted from a PDF as pixmaps are bitmaps — treat them
  as bitmaps.
- Figure numbering: keep the source deck's figure labels verbatim
  ("Fig. 3"), so slide references stay aligned with the material.
