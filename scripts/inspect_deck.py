#!/usr/bin/env python3
"""Inventory an existing .pptx (stdlib only) so edits can be planned against
real targets: per slide (display order) title, shape names/texts, tables with
cell values, native charts (type/series/categories/values from chart XML
cache), pictures, notes; plus slide size, layouts, theme fonts/colors.
Usage: inspect_deck.py DECK.pptx [--out inspect.json] | --self-test"""
import argparse, json, os, re, sys, tempfile, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (NS, dump_json, iter_shapes, ordered_slide_parts,
                     parse_xml, placeholder_type, shape_box, shape_name,
                     shape_text, slide_chart_parts, slide_notes_text,
                     slide_size, slide_title, theme_fonts_colors, EMU_PER_INCH)

def _chart_info(zf, part):
    root = parse_xml(zf, part)
    title = ""
    t_el = root.find(f".//{{{NS['c']}}}title")
    if t_el is not None:
        title = "".join(t.text or "" for t in t_el.iter(f"{{{NS['a']}}}t"))
    kind = next((tag for tag in ("barChart", "lineChart", "pieChart",
                                 "scatterChart", "areaChart")
                 if root.find(f".//{{{NS['c']}}}{tag}") is not None), "chart")
    series = []
    for ser in root.iter(f"{{{NS['c']}}}ser"):
        name = ""
        tx = ser.find(f"{{{NS['c']}}}tx")
        if tx is not None:
            v = tx.find(f".//{{{NS['c']}}}v")
            name = (v.text if v is not None else "") or "".join(
                t.text or "" for t in tx.iter(f"{{{NS['a']}}}t"))
        cats, vals = [], []
        cat = ser.find(f"{{{NS['c']}}}cat")
        if cat is not None:
            cats = [v.text for v in cat.iter(f"{{{NS['c']}}}v")]
        val = ser.find(f"{{{NS['c']}}}val")
        if val is not None:
            vals = [v.text for v in val.iter(f"{{{NS['c']}}}v")]
        series.append({"name": name, "categories": cats, "values": vals})
    return {"part": part, "type": kind, "title": title, "series": series}

def _tables(root):
    out = []
    for gf in root.iter(f"{{{NS['p']}}}graphicFrame"):
        tbl = gf.find(f".//{{{NS['a']}}}tbl")
        if tbl is None:
            continue
        rows = []
        for tr in tbl.findall(f"{{{NS['a']}}}tr"):
            rows.append([shape_text(tc).strip()
                         for tc in tr.findall(f"{{{NS['a']}}}tc")])
        out.append({"name": shape_name(gf), "rows": rows})
    return out

def inspect(path):
    with zipfile.ZipFile(path) as zf:
        size = slide_size(zf)
        fonts, colors = theme_fonts_colors(zf)
        layouts = []
        for n in sorted(x for x in zf.namelist()
                        if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", x)):
            root = parse_xml(zf, n)
            layouts.append({"layout": n, "placeholders":
                            [placeholder_type(sp) for _, sp in iter_shapes(root)
                             if placeholder_type(sp)]})
        slides = []
        for idx, part in enumerate(ordered_slide_parts(zf), 1):
            root = parse_xml(zf, part)
            shapes = []
            for kind, sp in iter_shapes(root):
                box = shape_box(sp)
                shapes.append({
                    "kind": kind, "name": shape_name(sp),
                    "placeholder": placeholder_type(sp),
                    "text": shape_text(sp).strip()[:200],
                    "box_in": [round(v / EMU_PER_INCH, 2) for v in box]
                    if box else None})
            slides.append({
                "slide": idx, "part": part, "title": slide_title(root),
                "shapes": shapes, "tables": _tables(root),
                "charts": [_chart_info(zf, p)
                           for p in slide_chart_parts(zf, part)],
                "pictures": sum(1 for s in shapes if s["kind"] == "picture"),
                "notes": slide_notes_text(zf, part)[:500]})
        return {"file": os.path.basename(path),
                "slide_size_in": [round(size[0] / EMU_PER_INCH, 3),
                                  round(size[1] / EMU_PER_INCH, 3)] if size else None,
                "theme_fonts": fonts, "theme_colors": colors,
                "layouts": layouts, "slide_count": len(slides),
                "slides": slides}

def self_test():
    try:
        from pptx import Presentation
    except ImportError:
        from run_pipeline import generate_stdlib
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "t.pptx")
            generate_stdlib({"style": {"body_font": "Microsoft YaHei"},
                             "slides": [{"layout": "title_content",
                                         "title": "结果 Results",
                                         "bullets": ["要点一"],
                                         "notes": "备注 note"}]}, p)
            r = inspect(p)
            assert r["slide_count"] == 1 and \
                r["slides"][0]["title"] == "结果 Results", r
            assert "备注" in r["slides"][0]["notes"]
        print("self-test OK (inspect stdlib deck: title/notes/layouts)")
        return 0
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "t.pptx")
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = "结果 Results"
        s.placeholders[1].text = "要点一"
        s.notes_slide.placeholders[1].text = "备注 note"
        prs.save(p)
        r = inspect(p)
        assert r["slide_count"] == 1 and r["slides"][0]["title"] == "结果 Results", r
        assert "备注" in r["slides"][0]["notes"]
    print("self-test OK (inspect: title/notes/layouts in display order)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck", nargs="?")
    ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.deck:
        ap.error("deck required")
    r = inspect(a.deck)
    if a.out:
        dump_json(r, a.out)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
