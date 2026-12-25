# Expected output (synthetic example, verified by --self-test + LibreOffice)

One command: `run_pipeline.py run --input <in> --output <out> --spec
examples/generate_spec.json` (case.json+task.md in <in>) → 9-slide editable
deck: title, auto agenda (from the two section slides), section, bullets
with notes+source caption, section, native column chart (embedded
workbook), native table, conclusion, auto references slide. Footer +
"n / 9" on content slides; `result.json` status ok, audit errors [].

Then `run_pipeline.py run` with that deck + `examples/edit_spec.json` →
10 slides: term replaced, conclusion retitled by title match, discussion
slide inserted after slide 2, table cell and chart data updated in place,
notes appended, footer refreshed without stacking. `diff.json` lists
unchanged/changed/added per slide (full-element fingerprint);
`deck.pptx.edit.json` records per-op details and `input_preserved: true`.
Re-running the same edit spec on the output skips every op (op_id
idempotence), slide count stays 10. Works identically without python-pptx
(stdlib OOXML engine). All example content is synthetic.
