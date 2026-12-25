---
name: academic-ppt-generate-edit
description: Generate a new academic PowerPoint deck from an outline/materials, or edit an existing .pptx — add/delete/move/duplicate slides, replace text, retitle, rewrite bullets, update native tables and chart data, add charts/tables/images/textboxes, move/resize shapes, restyle fonts, refresh footer/page numbers, set speaker notes — while preserving untouched slides and the deck's own master/style, with a before/after diff and programmatic audit as proof. Use when asked to 生成PPT/做幻灯片/学术汇报, or 修改/编辑已有PPT, 增删页, 改文字/图表/版式, update slides, fix a deck.
---

# Academic PPT Generation & Editing (v2, crash-proof)

## One command (do this; nothing else is required)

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

No spec? Still run step 3 without `--spec`: the pipeline auto-judges
generate vs edit, extracts content from task/materials (generate) or derives
explicit replace/delete ops (edit), and always delivers a contract-complete
`result.json` (exit 0). A spec is how you get full quality; the no-spec path
is the safety net, not the plan.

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
  delete/duplicate/move_slide, replace_text{find,replace,slide?|
  title_contains?,regex?}, set_title, set/append_bullets, set_notes{append?},
  add_textbox, delete/move_shape{shape_name|text_contains}, set_font,
  add/update_table{cells:[{row,col,value}]}, add/update_chart{categories,
  series,title}, add_image, set_background, set_footer.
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
