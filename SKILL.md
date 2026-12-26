---
name: academic-ppt-generate-edit
description: Generate a new academic PowerPoint deck from an outline/materials, or edit an existing .pptx — add/delete/move/duplicate slides, replace text, retitle, rewrite bullets, update native tables and chart data, add charts/tables/images/textboxes, move/resize shapes, restyle fonts, refresh footer/page numbers, set speaker notes — while preserving untouched slides and the deck's own master/style, with a before/after diff and programmatic audit as proof. Use when asked to 生成PPT/做幻灯片/学术汇报, or 修改/编辑已有PPT, 增删页, 改文字/图表/版式, update slides, fix a deck.
---

# Academic PPT Generation & Editing (v2, crash-proof)

## Workflow (always write spec.json first — that is where quality comes from)

```bash
mkdir -p /app/work /app/output
# 1) read /input/task.md (+ materials). Edit mode: first inventory the deck:
python3 /skills/weekly-skill/scripts/inspect_deck.py <input.pptx> --out /app/work/inspect.json
# 2) write /app/work/spec.json (schemas below), copying content/numbers
#    ONLY from the task materials — never invent data.
# 3) run the whole job in ONE command:
python3 /skills/weekly-skill/scripts/run_pipeline.py run \
  --input /input --output /app/output --spec /app/work/spec.json
# 4) read /app/output/result.json + report.md; if status=partial, fix the
#    spec per limits[] and re-run step 3 (idempotent). Do NOT hand-write
#    result.json — the pipeline writes a contract-complete placeholder
#    first, then the final result (case_id + every output_contract field).
```

Do NOT omit `--spec` as a shortcut: without a spec, a prose task yields a
2-slide stub and most edit requests yield 0 ops — both exit 0 and look
"done" while scoring near zero on content. The no-spec path exists only so
a crash still delivers a contract-complete `result.json`; it is never the
plan. If `result.json` shows `spec source: auto` or 0 ops applied, you
skipped the real work — write the spec and re-run.

## Content & visual quality (what the spec must contain)

- Generate: match slide count to scope — a full academic talk is typically
  8–12 slides: title → agenda → background/problem → method → results
  (native chart and/or table from the given numbers) → discussion →
  conclusion → references. Never pad with invented data; a shorter honest
  deck beats a longer fabricated one.
- ≤6 bullets/slide, each ≤ ~20 Chinese chars or ~12 English words; split
  or use `two_content` instead of walls of text. Vary layouts
  (section/chart/table/two_content) — do not repeat identical text slides.
  Numbers that compare belong in a native chart; exact values in a table.
- Style: restrained 3-color academic palette (`title_color` deep,
  `accent_color` mid, `body_color` dark gray, e.g. 1F3864/2E75B6/262626);
  keep one font family throughout. Short source line in `caption`, full
  citation in `notes`, `references_slide:true` when sources exist.
- Edit: read `inspect.json` (titles, tables, charts, shape names) and
  `examples/edit_spec.json` before writing ops; one op per requested
  change, targeted by `title_contains`. After the run, verify in
  `diff.json`/`deck.pptx.edit.json` that EVERY requested change actually
  applied (0 ops or empty changed list = failure, fix and re-run). If
  LibreOffice is available, render to PDF/PNG and eyeball overlap,
  clipping, chart axes and fonts before finishing.

## Spec schemas (examples/ has full samples)

- Generate: `{style:{title_font,body_font,title_color,body_color,
  accent_color,footer,page_numbers,title_size,body_size}, title, subtitle,
  agenda:true, references_slide:true, slides:[{layout:
  title|section|title_content|two_content|title_only, title, bullets[],
  table:{headers,rows}, chart:{type:column|bar|line|pie,categories,
  series:[{name,values}],title}, image, caption, sources[], notes}]}`.
  A given template .pptx in /input is built upon (its master/theme kept).
- Edit: `{style:{...for new slides/footer}, ops:[{op_id, op, ...}]}`.
  Ops: add_slide{after_slide|at,slide} (after_slide:0 = front),
  delete_slide, duplicate_slide{at?}, move_slide{to},
  replace_text{find,replace,slide?|title_contains?,regex?},
  set_title{text}, set_bullets/append_bullets{bullets},
  set_notes{notes,append?}, add_textbox{text,left_in,top_in,width_in,
  height_in,size?,color?,name?}, delete_shape/move_shape{shape_name|
  text_contains,left_in?,top_in?,width_in?,height_in?},
  set_font{font?,size?,color?,bold?,title_only?}, add_table{table{headers,
  rows},top_in?}, update_table{table_index?,cells:[{row,col,value}]|rows},
  add_chart{chart{type,categories,series,title},top_in?},
  update_chart{chart_index?,categories,series,title},
  add_image{image,left_in,top_in,width_in?}, set_background{color},
  set_footer{footer,page_numbers}. All slide-targeting ops accept
  `slide` (1-based) or `title_contains`.
  Target slides by `title_contains` (unique match required — a miss aborts
  preflight, it never falls back to editing every slide). Give every op an
  `op_id`: re-runs skip applied ops. Ops run sequentially; numbers shift
  after insert/delete, titles don't.

## Guarantees (machine-checked, in result.json)

- Edit: input never overwritten (sha256 before/after, `input_preserved`);
  only targeted slide parts are rewritten — untouched slides stay
  byte-identical and `diff.json` proves it with a full-element fingerprint
  (texts+notes+chart values+pictures+background+geometry+fonts).
- Native editable only: text placeholders, native tables, native charts
  (with embedded workbook), pictures; never a full-slide image. Sources go
  to caption + speaker notes + references slide. Long text shrink-to-fit.
- python-pptx used when present; when missing or crashing, a pure-stdlib
  OOXML engine does generate AND edit (same spec/ops/log). No exit-2
  give-up, no package installs needed.
- Any failure still leaves parseable `/app/output/result.json` with
  `status: partial|failed` and the exact error in `limits` — check there
  first, fix the spec, re-run. Preflight-aborted edits deliver the deck
  unchanged with diff proof instead of a half-edited file.

## Deliverables (pipeline writes all of these)

`deck.pptx` · `result.json` (case_id + all contract fields + mode/engine/
titles/edit-or-generate log/diff/audit/sources/limits) · `report.md` ·
`audit.json` · `spec_used.json` · edit mode also `inspect.json` +
`diff.json` + `deck.pptx.edit.json` (generate: `deck.pptx.generate.json`) ·
`validate_output.py` (re-check: `python3 /app/output/validate_output.py
--output-dir /app/output --input /input`).

Individual scripts (inspect/generate/edit/diff/audit/validate) remain for
debugging; each `--self-test` passes with or without python-pptx.
