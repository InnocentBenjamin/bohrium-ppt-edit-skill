# Academic PPT Generation & Editing Skill
按需求生成新学术 PPT（提纲→议程/章节/要点/原生表格/原生图表/备注/来源/
参考文献页），或对已有 PPT 增删改页、改文字与图表数据、调版式——保留未
改动页与原风格，原稿不被覆盖，编辑前后对照与自查均可程序验证。
玻尔挑战赛北化分站第二期「学术 PPT 生成与编辑」。
## Quick start
```bash
python3 scripts/generate_pptx.py --spec examples/generate_spec.json --out deck.pptx
python3 scripts/inspect_deck.py deck.pptx --out inspect.json
python3 scripts/edit_pptx.py --deck deck.pptx --spec examples/edit_spec.json --out deck2.pptx --dry-run
python3 scripts/edit_pptx.py --deck deck.pptx --spec examples/edit_spec.json --out deck2.pptx
python3 scripts/diff_decks.py deck.pptx deck2.pptx --out diff.json
python3 scripts/audit_pptx.py deck2.pptx --spec examples/edit_spec.json
python3 scripts/validate_output.py --output-dir .
```
inspect/diff/audit/validate are stdlib-only; generate/edit use python-pptx
(declared exit-2 fallback if unavailable). See SKILL.md for the full contract.
