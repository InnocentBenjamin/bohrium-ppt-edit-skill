---
name: academic-ppt-generate-edit
description: Generate a new academic PowerPoint deck from an outline/materials, or edit an existing .pptx — add/delete/move/duplicate slides, replace text, retitle, rewrite bullets, update native tables and chart data, add charts/tables/images/textboxes, move/resize shapes, restyle fonts, refresh footer/page numbers, set speaker notes — while preserving untouched slides and the deck's own master/style, with a before/after diff and programmatic audit as proof. Use when asked to 生成PPT/做幻灯片/学术汇报, or 修改/编辑已有PPT, 增删页, 改文字/图表/版式, update slides, fix a deck.
---

# Academic PPT Generation & Editing Skill (v1)

> **Execution contract first**: input `/input/case.json` + `/input/task.md`;
> work in `/app/work`; deliver to `/app/output`. Minimum complete delivery
> per case = editable `.pptx` + edit/generation log + before/after diff
> (edit mode) + audit/self-check + `result.json`. Exact sequence in
> "Harbor execution contract"; if anything conflicts, that contract wins.

Two modes, one style system: **generate** a deck from a spec (title/agenda/
sections/bullets/native tables/native charts/images/notes/sources/
references), or **edit** an existing deck by an explicit ops list. Editing
never destroys the original and never silently changes untouched slides —
both are machine-checked, not promised.

## Hard rules (never break)

1. **Original is sacred (edit mode).** Never write over the input deck
   (`edit_pptx.py` refuses `--out` == input and records input sha256
   before/after). Work on a copy; deliver the edited file under a new name.
2. **Preserve what was not asked to change.** Untouched slides keep their
   content, layout and style; new/changed content inherits the deck's
   master/layouts and, where a shape is edited in place, its existing
   font/size/color. Prove it with `diff_decks.py` (unchanged slides listed).
3. **Native editable only.** Text in placeholders/text frames, data in
   native tables, charts as native chart objects with replaceable data.
   Never render a slide, table or chart as a full-slide picture.
4. **Plan edits from inventory, not memory.** Run `inspect_deck.py` first;
   target slides by `title_contains` when possible (numbers shift after
   insert/delete; ops run sequentially). Ambiguous title match = stop and
   disambiguate, never guess.
5. **Preflight, then mutate.** `edit_pptx.py --dry-run` validates every op
   target/payload against a simulated deck before anything is written;
   a failing op aborts with no partial output (atomic save).
6. **Idempotent re-runs.** Give every op an `op_id`; applied ids are stored as 8-char hashes in
   core-properties keywords (255-char limit), so re-running the same spec on the output
   skips them instead of duplicating slides/footers. Footer/page numbers
   are tagged shapes, replaced — never stacked.
7. **No overflow, no residue.** Long titles/bullets shrink-to-fit with a
   floor (logged); empty placeholders are removed; no "Click to add…",
   lorem, TODO, 点击添加 may survive. Audit before delivery.
8. **Content fidelity + sources.** Numbers/claims come from the task
   materials only. Each slide's `sources[]` becomes a caption line, goes
   into speaker notes, and is collected onto the references slide.
   Missing material is declared in `limits`, never fabricated.
9. **Honest degradation.** inspect/diff/audit/validate are stdlib-only.
   If `python-pptx` is unavailable, generate/edit exit 2 and write
   nothing — check `environment/resources.yaml` first, install only if
   the environment allows, otherwise report `partial` with the inventory
   and the exact ops that could not run. Never claim an edit that did
   not happen.

## Harbor execution contract

- Submission entry `/app/submission/SKILL.md`, mounted at
  `/skills/weekly-skill`; input `/input/case.json` + `/input/task.md`
  (deck/material paths inside), work `/app/work`, output `/app/output`
  with `result.json` containing `case_id` and **every** `output_contract`
  field. Budget: 64 model requests / 900 s / 16384 tokens per response.
  Resources ≤50 text files, ≤500KB each, ≤2MB total.
- Generate sequence (one command per step, no hand transcription):
  1. Write `/app/work/spec.json` (schema in `examples/generate_spec.json`):
     style block, title, `agenda`/`references_slide` flags, one entry per
     slide with bullets/table/chart/image/caption/sources/notes copied
     from the task materials.
  2. `python3 scripts/generate_pptx.py --spec /app/work/spec.json --out /app/output/deck.pptx`
     (add `--template <given.pptx>` to build on a supplied master).
  3. Audit + validate (steps below).
- Edit sequence:
  1. `python3 scripts/inspect_deck.py <input.pptx> --out /app/work/inspect.json`
     → per-slide titles, shape names/texts, table cells, chart
     series/values, notes, theme. Plan ops against this inventory.
  2. Write `/app/work/edit.json` (schema in `examples/edit_spec.json`):
     ops with `op_id`s, `title_contains` targets, style only for new
     slides/footer.
  3. `python3 scripts/edit_pptx.py --deck <input.pptx> --spec /app/work/edit.json --out /app/output/deck.pptx --dry-run`
     → fix every preflight error; then re-run without `--dry-run`.
  4. `python3 scripts/diff_decks.py <input.pptx> /app/output/deck.pptx --out /app/output/diff.json`
     → unchanged/changed/added/removed per slide; verify only intended
     slides changed. If an unintended slide changed, fix the ops, not
     the diff.
- Both modes, finish:
  5. `python3 scripts/audit_pptx.py /app/output/deck.pptx --spec /app/work/spec.json --out /app/output/audit.json`
     (edit mode: `--spec /app/work/edit.json`) → fix errors at the source
     and re-run until clean, or declare the remainder in `limits`.
  6. Write `result.json` from `examples/result_template.json`: copy
     `case_id`, fill every contract field, embed the edit/generate log
     highlights (before/after titles, per-op details, input_preserved),
     diff summary, audit summary, sources, honest `limits`.
  7. `python3 scripts/validate_output.py --output-dir /app/output --case /input/case.json`
     → adopt its status (`ok|partial|failed`) verbatim.

## Method notes

- **Ops catalogue** (full semantics in `edit_pptx.py` docstring):
  add/delete/duplicate/move slide; replace_text (all or one slide, regex
  optional, run formatting preserved); set_title; set/append bullets
  (existing font/size/color inherited); set_notes; add_textbox;
  delete/move/resize shape (版式调整 by shape name or text match);
  set_font (slide/shape/title scope); add/update table (cell-level);
  add/update chart (`replace_data` keeps chart type and formatting);
  add_image; set_background; set_footer. Order matters: do title-targeted
  ops before number-targeted inserts/deletes, or delete slides in
  descending number order.
- **Generate**: layout choice title→`title`, bullets→`title_content`,
  divider→`section`, table/chart/image-led→`title_only`, closing→
  `title_content`. `agenda:true` builds the outline from section titles;
  `references_slide:true` collects all `sources[]`. Bullets above a
  table/chart are kept in a top strip so nothing overlaps.
- **Slide order is display order.** All scripts follow
  `presentation.xml` + rels, not `slideN.xml` numbering (which diverges
  after edits) — diffs and audits therefore match what PowerPoint shows.
  Diff aligns slides by title sequence, so an inserted slide does not
  make every following slide look changed.
- **Duplicate slide** deep-copies shapes and remaps image/chart
  relationships; the copy shares image/chart parts with the source
  (declared in the log), notes text is copied.
- **Overflow model**: wrapped-line estimate (CJK double-width) drives
  2pt-step shrink-to-fit; audit re-checks independently (ratio >1.15 =
  error). Borderline warnings → shorten or split, do not ignore.
- **Tables/charts**: header row accent fill + white bold; keep tables
  ≤8 cols (split wide ones); chart series values must match category
  count (preflight-checked).

## Deliverables checklist (per case)

- [ ] `deck.pptx` — generated/edited, natively editable, original intact
- [ ] `deck.pptx.edit.json` or `.generate.json` — per-op/per-slide log
- [ ] `diff.json` (edit mode) — before/after对照, unchanged slides proven
- [ ] `audit.json` — residue/empty/overflow/editability check, errors=0
- [ ] `result.json` — case_id + all contract fields + sources/limits/status
