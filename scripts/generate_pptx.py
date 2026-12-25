#!/usr/bin/env python3
"""Generate a new academic .pptx from a spec (python-pptx).

Spec: {style:{title_font,body_font,title_color,body_color,accent_color,
               footer,page_numbers,title_size,body_size,min_size,
               slide_width_in,slide_height_in},
       title, subtitle, agenda:bool, references_slide:bool,
       references:[..], slides:[{layout|kind, title, subtitle, bullets|body,
       table:{headers,rows}, chart:{type,categories,series:[{name,values}],
       title}, image, caption, sources:[..], notes}]}
- With --template, builds on that file's masters/layouts/theme (sample
  slides dropped); without, a blank 16:9 deck in the spec style.
- agenda:true inserts an agenda slide after the title, built from the
  section slides (or, if none, the content-slide titles).
- references_slide:true appends a 参考文献/References slide collecting every
  slide's sources[] (deduplicated, in order) plus spec.references.
- Native editable text/tables/charts only; long text shrink-to-fit (logged);
  empty placeholders removed; footer + page numbers on content slides.
Writes <out>.generate.json (per-slide events + limits).
Usage: generate_pptx.py --spec spec.json --out deck.pptx [--template t.pptx]
       | --self-test. python-pptx missing -> pure stdlib OOXML engine
(run_pipeline.generate_stdlib); never exit-2-and-give-up."""
import argparse, json, os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import build_slide, dump_json, refresh_footer

def expand_spec(spec):
    """Insert agenda + references slides; return (slides, events)."""
    slides = list(spec.get("slides", []))
    if spec.get("title") and not (slides and slides[0].get("layout") == "title"):
        slides.insert(0, {"layout": "title", "title": spec["title"],
                          "subtitle": spec.get("subtitle", "")})
    events = []
    if spec.get("agenda"):
        sections = [s["title"] for s in slides
                    if s.get("layout") == "section" and s.get("title")]
        items = sections or [s["title"] for s in slides[1:]
                             if s.get("title") and s.get("layout") != "title"]
        if items:
            agenda = {"layout": "title_content",
                      "title": spec.get("agenda_title", "汇报提纲 Outline"),
                      "bullets": [f"{i}. {t}" for i, t in enumerate(items, 1)]}
            pos = 1 if slides and slides[0].get("layout") == "title" else 0
            slides.insert(pos, agenda)
            events.append(f"agenda slide inserted with {len(items)} items")
    if spec.get("references_slide"):
        refs = []
        for s in slides:
            for src in s.get("sources", []):
                if str(src) not in refs:
                    refs.append(str(src))
        for src in spec.get("references", []):
            if str(src) not in refs:
                refs.append(str(src))
        if refs:
            slides.append({"layout": "title_content",
                           "title": spec.get("references_title",
                                             "参考文献 References"),
                           "bullets": [f"[{i}] {r}" for i, r in enumerate(refs, 1)]})
            events.append(f"references slide appended with {len(refs)} entries")
    return slides, events

def generate(spec, out, template=None):
    from pptx import Presentation
    from pptx.util import Inches
    style = spec.get("style", {})
    prs = Presentation(template) if template else Presentation()
    if template:
        while len(prs.slides) > 0:  # drop sample slides, keep master/theme
            r_id = prs.slides._sldIdLst[0].rId
            prs.part.drop_rel(r_id)
            del prs.slides._sldIdLst[0]
    else:
        prs.slide_width = Inches(style.get("slide_width_in", 13.333))
        prs.slide_height = Inches(style.get("slide_height_in", 7.5))
    slides_spec, expand_events = expand_spec(spec)
    log = {"mode": "generate", "template": template,
           "expand_events": expand_events, "slides": [], "limits": []}
    built = []
    for idx, ss in enumerate(slides_spec, 1):
        slide, events, limits = build_slide(prs, ss, style, idx)
        built.append(slide)
        log["slides"].append({"slide": idx, "title": ss.get("title", ""),
                              "layout": ss.get("layout", "title_content"),
                              "events": events})
        log["limits"] += [f"slide {idx}: {x}" for x in limits]
    for idx, slide in enumerate(built, 1):
        refresh_footer(slide, prs, style, idx, len(built))
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    log["output"], log["slide_count"] = out, len(built)
    dump_json(log, out + ".generate.json")
    return log

DEMO_SPEC = {
    "style": {"title_font": "Microsoft YaHei", "body_font": "Microsoft YaHei",
              "title_color": "1F3864", "body_color": "262626",
              "accent_color": "2E75B6", "footer": "北京化工大学 · 学术汇报",
              "page_numbers": True},
    "title": "催化剂性能研究（合成示例）", "subtitle": "作者 · 单位 · 日期",
    "agenda": True, "references_slide": True,
    "slides": [
        {"layout": "section", "title": "研究背景"},
        {"layout": "title_content", "title": "背景与问题",
         "bullets": ["问题一：活性与稳定性难以兼顾", "  - 子要点：现有路线能耗高",
                     "本工作：提出新合成路线"],
         "notes": "讲稿：先讲问题再讲路线。", "sources": ["合成示例来源 A"]},
        {"layout": "section", "title": "实验结果"},
        {"layout": "title_only", "title": "产率对比",
         "chart": {"type": "column", "title": "产率 %（合成数据）",
                   "categories": ["对照组", "实验组"],
                   "series": [{"name": "产率", "values": [71.2, 84.6]}]},
         "caption": "图 1 合成示例数据，非真实结果", "sources": ["合成示例来源 B"]},
        {"layout": "title_only", "title": "指标汇总",
         "table": {"headers": ["指标", "对照组", "实验组"],
                   "rows": [["产率 %", "71.2", "84.6"], ["能耗 kWh", "3.1", "2.7"]]},
         "caption": "表 1 合成示例数据"},
        {"layout": "title_content", "title": "结论",
         "bullets": ["新路线产率提升、能耗下降", "下一步：放大验证"]},
    ]}

def self_test():
    try:
        from pptx import Presentation
    except ImportError:
        from run_pipeline import generate_stdlib
        from audit_pptx import audit
        with tempfile.TemporaryDirectory() as d:
            out = os.path.join(d, "deck.pptx")
            log = generate_stdlib(DEMO_SPEC, out)
            assert log["slide_count"] == 9 and not log["limits"], log
            r = audit(out, DEMO_SPEC)
            assert r["status"] == "ok", r["errors"]
        print("self-test OK (generate stdlib fallback: 9 slides, audit clean)")
        return 0
    with tempfile.TemporaryDirectory() as d:
        out = os.path.join(d, "deck.pptx")
        log = generate(DEMO_SPEC, out)
        # title + agenda + 6 spec slides + references = 9
        assert log["slide_count"] == 9, log
        assert not log["limits"], log["limits"]
        prs = Presentation(out)
        texts = [" ".join(sh.text for sh in s.shapes if sh.has_text_frame)
                 for s in prs.slides]
        assert "汇报提纲" in texts[1] and "研究背景" in texts[1], texts[1]
        assert "参考文献" in texts[-1] and "合成示例来源 A" in texts[-1]
        assert any(sh.has_chart for s in prs.slides for sh in s.shapes)
        assert any(sh.has_table for s in prs.slides for sh in s.shapes)
        from audit_pptx import audit
        r = audit(out, DEMO_SPEC)
        assert r["status"] == "ok", r["errors"]
    print("self-test OK (generate: title/agenda/section/chart/table/"
          "references, audit clean)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec"); ap.add_argument("--out"); ap.add_argument("--template")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not (a.spec and a.out):
        ap.error("--spec and --out required")
    spec = json.load(open(a.spec, encoding="utf-8"))
    try:
        try:
            import pptx  # noqa
            log = generate(spec, a.out, a.template)
        except ImportError:
            from run_pipeline import generate_stdlib
            log = generate_stdlib(spec, a.out, a.template)
    except Exception as e:
        print(json.dumps({"status": "failed", "error": str(e)},
                         ensure_ascii=False))
        return 1
    print(json.dumps(log, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
