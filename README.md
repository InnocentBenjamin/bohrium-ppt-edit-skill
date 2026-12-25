# Academic PPT Generation & Editing Skill (v2)
按需求生成新学术 PPT（提纲→议程/章节/要点/原生表格/原生图表/备注/来源/
参考文献页），或对已有 PPT 增删改页、改文字与图表数据、调版式——保留未
改动页与原风格，原稿不被覆盖，编辑前后对照与自查均可程序验证。
玻尔挑战赛北化分站第二期「学术 PPT 生成与编辑」。

## Quick start (one command)
```bash
# write spec.json first (examples/generate_spec.json or edit_spec.json),
# or omit --spec and let the pipeline extract/derive from the task:
python3 scripts/run_pipeline.py run --input /input --output /app/output \
  --spec /app/work/spec.json
cat /app/output/result.json   # case_id + all contract fields, always present
```
The pipeline auto-judges generate vs edit, writes a contract-complete
placeholder `result.json` first, then inspect → generate/edit → diff
(edit) → audit → final `result.json` + `report.md`. python-pptx is used
when available; otherwise a pure-stdlib OOXML engine (native text/tables/
charts with embedded workbook/images/notes) does the same job — no installs,
no exit-2 give-up. Edit mode rewrites only targeted slide parts, so
untouched slides stay byte-identical and `diff.json` (full-element
fingerprint) proves it. Any failure still exits 0 with a parseable,
contract-complete `result.json` (`status: partial`, error in `limits`).

Individual scripts remain for debugging; every `--self-test` passes with
or without python-pptx. See SKILL.md for the full contract.
