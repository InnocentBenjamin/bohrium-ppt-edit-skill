#!/usr/bin/env python3
"""Before/after对照 for an edit (stdlib only): compare two decks slide by
slide — titles, shape texts (incl. table cells), notes, AND a full-element
fingerprint (chart cached values/titles, picture bytes, background, shape
geometry/names, run fonts) so a chart/font/background/geometry change can
never masquerade as "unchanged". Slides are aligned
by title sequence (difflib), so inserting/deleting/moving a slide does not
make every following slide look changed; matched slides with identical
texts+notes are reported "unchanged", which is the machine-checkable proof
that an edit preserved untouched slides. Tagged footer/page-number shapes
are excluded (a footer refresh is not a content change; it is in the edit
log). A retitled slide aligns as changed/added+removed — read the title
sequences alongside.
Usage: diff_decks.py BEFORE.pptx AFTER.pptx [--out diff.json] | --self-test
Exit 0 always (a diff is information, not an error)."""
import argparse, difflib, json, os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import dump_json, slide_texts

def _pair(b, a):
    from collections import Counter
    if b["texts"] == a["texts"] and b["notes"] == a["notes"] and \
            b.get("fingerprint") == a.get("fingerprint"):
        return {"before_slide": b["slide"], "after_slide": a["slide"],
                "status": "unchanged", "title": a["title"],
                "moved": b["slide"] != a["slide"],
                "fingerprint": a.get("fingerprint")}
    removed = list((Counter(b["texts"]) - Counter(a["texts"])).elements())
    added = list((Counter(a["texts"]) - Counter(b["texts"])).elements())
    return {"before_slide": b["slide"], "after_slide": a["slide"],
            "status": "changed", "before_title": b["title"],
            "after_title": a["title"],
            "removed_texts": removed, "added_texts": added,
            "notes_changed": b["notes"] != a["notes"],
            "charts_changed": b.get("charts") != a.get("charts"),
            "fingerprint_before": b.get("fingerprint"),
            "fingerprint_after": a.get("fingerprint")}

def diff(before_path, after_path):
    before, after = slide_texts(before_path), slide_texts(after_path)
    sm = difflib.SequenceMatcher(None, [s["title"] for s in before],
                                 [s["title"] for s in after], autojunk=False)
    per_slide = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            per_slide += [_pair(before[i1 + k], after[j1 + k])
                          for k in range(i2 - i1)]
        elif tag == "delete":
            per_slide += [{"before_slide": s["slide"], "status": "removed",
                           "before_title": s["title"]} for s in before[i1:i2]]
        elif tag == "insert":
            per_slide += [{"after_slide": s["slide"], "status": "added",
                           "after_title": s["title"],
                           "added_texts": s["texts"][:10]}
                          for s in after[j1:j2]]
        else:  # replace: pair up in order, leftovers added/removed
            pairs = min(i2 - i1, j2 - j1)
            per_slide += [_pair(before[i1 + k], after[j1 + k])
                          for k in range(pairs)]
            per_slide += [{"before_slide": s["slide"], "status": "removed",
                           "before_title": s["title"]}
                          for s in before[i1 + pairs:i2]]
            per_slide += [{"after_slide": s["slide"], "status": "added",
                           "after_title": s["title"]}
                          for s in after[j1 + pairs:j2]]
    return {"before": os.path.basename(before_path),
            "after": os.path.basename(after_path),
            "slides_before": len(before), "slides_after": len(after),
            "titles_before": [s["title"] for s in before],
            "titles_after": [s["title"] for s in after],
            "unchanged_slides": sum(1 for s in per_slide
                                    if s["status"] == "unchanged"),
            "per_slide": per_slide}

def self_test():
    try:
        from pptx import Presentation
    except ImportError:
        from run_pipeline import generate_stdlib, edit_stdlib
        spec = {"style": {"body_font": "Microsoft YaHei",
                          "title_font": "Microsoft YaHei",
                          "page_numbers": False},
                "slides": [
                    {"layout": "title_content", "title": "甲", "bullets": ["a"]},
                    {"layout": "title_only", "title": "图",
                     "chart": {"type": "column", "categories": ["x"],
                               "series": [{"name": "s", "values": [1.0]}]}},
                    {"layout": "title_content", "title": "丁", "bullets": ["d"]}]}
        with tempfile.TemporaryDirectory() as d:
            b, a = os.path.join(d, "b.pptx"), os.path.join(d, "a.pptx")
            generate_stdlib(spec, b)
            # chart-only change must NOT read as unchanged
            edit_stdlib(b, {"ops": [{"op": "update_chart",
                                     "title_contains": "图",
                                     "categories": ["x"],
                                     "series": [{"name": "s",
                                                 "values": [9.0]}]}]}, a)
            r = diff(b, a)
            by_title = {p.get("title") or p.get("after_title"): p
                        for p in r["per_slide"]}
            assert by_title["甲"]["status"] == "unchanged", r
            assert by_title["图"]["status"] == "changed" and \
                by_title["图"]["charts_changed"], r
            assert r["unchanged_slides"] == 2, r
        print("self-test OK (diff stdlib: fingerprint catches chart-only "
              "change, untouched slides proven unchanged)")
        return 0
    with tempfile.TemporaryDirectory() as d:
        def make(path, titles):
            prs = Presentation()
            for t in titles:
                s = prs.slides.add_slide(prs.slide_layouts[1])
                s.shapes.title.text = t
                s.placeholders[1].text = "body " + t
            prs.save(path)
        b, a = os.path.join(d, "b.pptx"), os.path.join(d, "a.pptx")
        make(b, ["甲", "乙", "丁"])
        make(a, ["甲", "丙", "乙改", "丁"])  # insert + retitle; 甲/丁 untouched
        r = diff(b, a)
        assert r["unchanged_slides"] == 2, r
        statuses = [s["status"] for s in r["per_slide"]]
        assert "added" in statuses and statuses[0] == "unchanged", r
    print("self-test OK (diff: title-aligned, untouched slides proven "
          "unchanged despite insert/retitle)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("before", nargs="?")
    ap.add_argument("after", nargs="?")
    ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not (a.before and a.after):
        ap.error("before and after required")
    r = diff(a.before, a.after)
    if a.out:
        dump_json(r, a.out)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
