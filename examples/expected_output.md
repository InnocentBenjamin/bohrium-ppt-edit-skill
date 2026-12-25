# Expected output (synthetic example, verified by --self-test)

`generate_pptx.py --spec examples/generate_spec.json` → 9-slide editable
deck: title, auto agenda (from the two section slides), section, bullets
with notes+source caption, section, native column chart, native table,
conclusion, auto references slide collecting both sources. Footer + "n / 9"
on content slides; `audit_pptx.py` status ok, errors [].

`edit_pptx.py --deck <that deck> --spec examples/edit_spec.json` → 10 slides:
term replaced everywhere (run formatting kept), conclusion retitled by
title match, discussion slide inserted after slide 2, table cell and chart
data updated in place, notes appended, footer refreshed without stacking.
`deck.pptx.edit.json` records before/after titles, per-op details and
`input_preserved: true` (input sha256 unchanged; --out == input is refused).
Re-running the same edit spec on the output skips every op (op_id
idempotence) and the slide count stays 10. `diff_decks.py` shows which
slides are unchanged/changed/added. All example content is synthetic.
