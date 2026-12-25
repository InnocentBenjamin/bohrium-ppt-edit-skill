"""Shared helpers: OOXML (pptx) stdlib parsing in *presentation order*,
spec loading, JSON IO, and lazy python-pptx styling helpers.

Slide order note: after edits, ppt/slides/slideN.xml numbering need not match
display order. ordered_slide_parts() follows presentation.xml + rels, which
is the order PowerPoint shows; every script here uses it.
"""
import hashlib, json, os, re, zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
EMU_PER_INCH = 914400
PLACEHOLDER_PATTERNS = [
    r"lorem ipsum", r"click to (add|edit)", r"点击(此处)?(添加|编辑|输入)",
    r"\bxxx+\b", r"\bTODO\b", r"\bTBD\b", r"待补充", r"在此输入",
    r"your (title|text|name) here",
]

def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)

def dump_json(obj, path):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    return path

def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()

def parse_xml(zf, name):
    return ET.fromstring(zf.read(name))

def _rels(zf, part):
    """{rId: target_part} for a part, targets normalised to package paths."""
    d, base = os.path.split(part)
    rels_name = f"{d}/_rels/{base}.rels" if d else f"_rels/{base}.rels"
    if rels_name not in zf.namelist():
        return {}
    out = {}
    for rel in parse_xml(zf, rels_name):
        target = rel.get("Target", "")
        if target.startswith("/"):
            norm = target.lstrip("/")
        else:
            norm = os.path.normpath(os.path.join(d, target)).replace(os.sep, "/")
        out[rel.get("Id")] = norm
    return out

def ordered_slide_parts(zf):
    """Slide part names in display order (presentation.xml sldIdLst + rels)."""
    try:
        pres = parse_xml(zf, "ppt/presentation.xml")
        rels = _rels(zf, "ppt/presentation.xml")
        parts = []
        for sld_id in pres.iter(f"{{{NS['p']}}}sldId"):
            rid = sld_id.get(f"{{{NS['r']}}}id")
            if rid in rels:
                parts.append(rels[rid])
        if parts:
            return parts
    except Exception:
        pass
    names = [n for n in zf.namelist()
             if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n).group(1)))

def slide_notes_text(zf, slide_part):
    for target in _rels(zf, slide_part).values():
        if "notesSlides/" in target and target in zf.namelist():
            root = parse_xml(zf, target)
            texts = []
            for sp in root.iter(f"{{{NS['p']}}}sp"):
                if placeholder_type(sp) == "body":
                    t = shape_text(sp).strip()
                    if t:
                        texts.append(t)
            return "\n".join(texts)
    return ""

def slide_chart_parts(zf, slide_part):
    return [t for t in _rels(zf, slide_part).values()
            if re.search(r"charts/chart\d+\.xml$", t)]

def shape_text(sp):
    return "".join(t.text or "" for t in sp.iter(f"{{{NS['a']}}}t"))

def iter_shapes(root):
    for tag, kind in (("sp", "shape"), ("pic", "picture"),
                      ("graphicFrame", "frame")):
        for el in root.iter(f"{{{NS['p']}}}{tag}"):
            yield kind, el

def placeholder_type(sp):
    ph = sp.find(f".//{{{NS['p']}}}ph")
    return ph.get("type", "body") if ph is not None else None

def shape_name(sp):
    cnv = sp.find(f".//{{{NS['p']}}}cNvPr")
    return cnv.get("name") if cnv is not None else None

def shape_box(sp):
    off = sp.find(f".//{{{NS['a']}}}off")
    ext = sp.find(f".//{{{NS['a']}}}ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x", 0)), int(off.get("y", 0)),
            int(ext.get("cx", 0)), int(ext.get("cy", 0)))

def slide_title(root):
    fallback = ""
    for kind, sp in iter_shapes(root):
        text = shape_text(sp).strip()
        if not text:
            continue
        if placeholder_type(sp) in ("title", "ctrTitle"):
            return text
        if not fallback:
            fallback = text
    return fallback

def run_fonts_sizes(root):
    out = []
    for r in root.iter(f"{{{NS['a']}}}r"):
        rpr = r.find(f"{{{NS['a']}}}rPr")
        name, size = None, None
        if rpr is not None:
            latin = rpr.find(f"{{{NS['a']}}}latin")
            ea = rpr.find(f"{{{NS['a']}}}ea")
            name = (latin.get("typeface") if latin is not None else None) or \
                   (ea.get("typeface") if ea is not None else None)
            if rpr.get("sz"):
                size = int(rpr.get("sz")) / 100.0
        text = "".join(t.text or "" for t in r.iter(f"{{{NS['a']}}}t"))
        if text.strip():
            out.append((name, size, text))
    return out

def theme_fonts_colors(zf):
    fonts, colors = {}, {}
    for name in zf.namelist():
        if re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
            root = parse_xml(zf, name)
            for tag, key in (("majorFont", "major"), ("minorFont", "minor")):
                el = root.find(f".//{{{NS['a']}}}{tag}/{{{NS['a']}}}latin")
                ea = root.find(f".//{{{NS['a']}}}{tag}/{{{NS['a']}}}ea")
                fonts[key] = (el.get("typeface") if el is not None else None) or \
                             (ea.get("typeface") if ea is not None else None)
            scheme = root.find(f".//{{{NS['a']}}}clrScheme")
            if scheme is not None:
                for child in scheme:
                    srgb = child.find(f"{{{NS['a']}}}srgbClr")
                    sysc = child.find(f"{{{NS['a']}}}sysClr")
                    colors[child.tag.split("}")[1]] = (
                        srgb.get("val") if srgb is not None else
                        sysc.get("lastClr") if sysc is not None else None)
            break
    return fonts, colors

def slide_size(zf):
    root = parse_xml(zf, "ppt/presentation.xml")
    sz = root.find(f".//{{{NS['p']}}}sldSz")
    return (int(sz.get("cx")), int(sz.get("cy"))) if sz is not None else None

def est_text_overflow(text, box, font_pt):
    """Heuristic lines-needed / lines-that-fit; >1 = likely overflow."""
    if not box or not text.strip():
        return 0.0
    _, _, cx, cy = box
    w_in, h_in = cx / EMU_PER_INCH, cy / EMU_PER_INCH
    if w_in <= 0 or h_in <= 0:
        return 0.0
    pt = font_pt or 18.0
    char_w = pt * 0.0075
    lines = 0
    for para in text.split("\n"):
        width = sum(2.0 if ord(c) > 0x2E7F else 1.0 for c in para) * char_w
        lines += max(1, -(-int(width * 100) // max(1, int(w_in * 92))))
    fit = max(1.0, h_in / (pt * 1.25 / 72.0))
    return lines / fit

def placeholder_residue(text):
    low = text.lower()
    return [p for p in PLACEHOLDER_PATTERNS if re.search(p, low)]

def slide_texts(path):
    """Per-slide (display order) title + all shape texts + notes. Stdlib."""
    out = []
    with zipfile.ZipFile(path) as zf:
        for idx, part in enumerate(ordered_slide_parts(zf), 1):
            root = parse_xml(zf, part)
            # tagged footer/page-number shapes excluded: a footer refresh
            # must not make every slide look "changed" in a diff
            texts = [shape_text(sp).strip() for _, sp in iter_shapes(root)
                     if shape_name(sp) not in (FOOTER_NAME, PAGENUM_NAME)]
            # full-element fingerprint (v2): chart cached values/titles,
            # picture bytes, background, shape geometry/names, run fonts.
            # Tagged footer/pagenum shapes excluded (declared separately).
            rels = _rels(zf, part)
            chart_fp = []
            for cp in slide_chart_parts(zf, part):
                try:
                    croot = parse_xml(zf, cp)
                    chart_fp.append(
                        [t.text for t in croot.iter(f"{{{NS['a']}}}t")] +
                        [v.text for v in croot.iter(f"{{{NS['c']}}}v")])
                except Exception:
                    chart_fp.append(["<unparseable chart>"])
            pic_fp = []
            for rid, tgt in sorted(rels.items()):
                if "/media/" in tgt and tgt in zf.namelist():
                    pic_fp.append(hashlib.sha256(zf.read(tgt)).hexdigest()[:16])
            bg = root.find(f".//{{{NS['p']}}}bg")
            bg_fp = ET.tostring(bg, encoding="unicode") if bg is not None else ""
            geom = []
            for kind, sp in iter_shapes(root):
                if shape_name(sp) in (FOOTER_NAME, PAGENUM_NAME):
                    continue
                geom.append([kind, shape_name(sp), shape_box(sp),
                             placeholder_type(sp)])
            fonts = sorted({(f, sz) for f, sz, _ in run_fonts_sizes(root)
                            if f or sz}, key=lambda x: (str(x[0]), x[1] or 0))
            fp_src = json.dumps({"texts": texts, "charts": chart_fp,
                                 "pics": pic_fp, "bg": bg_fp, "geom": geom,
                                 "fonts": fonts}, ensure_ascii=False,
                                default=str, sort_keys=True)
            out.append({"slide": idx, "part": part,
                        "title": slide_title(root),
                        "texts": [t for t in texts if t],
                        "notes": slide_notes_text(zf, part),
                        "charts": chart_fp, "pictures": len(pic_fp),
                        "fingerprint": hashlib.sha256(
                            fp_src.encode()).hexdigest()[:16]})
    return out

# --- python-pptx styling helpers (imported lazily by callers) ---

def rgb(hexstr):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(str(hexstr).lstrip("#").upper())

def set_run(run, font=None, size=None, color=None, bold=None, italic=None):
    from pptx.util import Pt
    if font:
        run.font.name = font
        rpr = run._r.get_or_add_rPr()  # east-asian font so CJK uses it too
        for tag in ("a:ea", "a:cs"):
            from pptx.oxml.ns import qn
            el = rpr.find(qn(tag))
            if el is None:
                el = rpr.makeelement(qn(tag), {})
                rpr.append(el)
            el.set("typeface", font)
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = rgb(color)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic

def fit_size(text, box_emu, start_pt, min_pt):
    size, shrunk = start_pt, False
    while size > min_pt and est_text_overflow(text, box_emu, size) > 1.0:
        size = max(min_pt, size - 2)
        shrunk = True
    return size, shrunk

def fill_text_frame(tf, lines, font, size, color, box_emu, min_pt,
                    bold_first=False):
    """Replace a text frame's content; '- ' prefix + indent = sub-bullet."""
    tf.word_wrap = True
    tf.clear()
    events = []
    fit, shrunk = fit_size("\n".join(lines), box_emu, size, min_pt)
    if shrunk:
        events.append(f"font shrunk {size}->{fit}pt")
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        level = 0
        m = re.match(r"^(\s*)- (.*)$", line)
        if m:
            level, line = min(2, len(m.group(1)) // 2), m.group(2)
        para.level = level
        run = para.add_run()
        run.text = line
        set_run(run, font, fit if level == 0 else max(min_pt, fit - 2 * level),
                color, bold=True if (bold_first and i == 0) else None)
    return events

FOOTER_NAME, PAGENUM_NAME = "__skill_footer__", "__skill_pagenum__"

def refresh_footer(slide, prs, style, idx, total):
    """Idempotent footer/page-number: tagged shapes are replaced, not stacked.
    Title slide (idx 1) exempt unless style.footer_on_title."""
    from pptx.util import Inches
    for shape in list(slide.shapes):
        if shape.name in (FOOTER_NAME, PAGENUM_NAME):
            shape._element.getparent().remove(shape._element)
    if idx == 1 and not style.get("footer_on_title"):
        return
    w, h = prs.slide_width, prs.slide_height
    if style.get("footer"):
        tx = slide.shapes.add_textbox(Inches(0.4), h - Inches(0.42),
                                      w - Inches(1.6), Inches(0.3))
        tx.name = FOOTER_NAME
        run = tx.text_frame.paragraphs[0].add_run()
        run.text = style["footer"]
        set_run(run, style.get("body_font") or style.get("font"), 10,
                style.get("body_color"))
    if style.get("page_numbers"):
        tx = slide.shapes.add_textbox(w - Inches(1.1), h - Inches(0.42),
                                      Inches(0.7), Inches(0.3))
        tx.name = PAGENUM_NAME
        tx.text_frame.paragraphs[0].alignment = 2
        run = tx.text_frame.paragraphs[0].add_run()
        run.text = f"{idx} / {total}"
        set_run(run, style.get("body_font") or style.get("font"), 10,
                style.get("body_color"))

LAYOUT_KEYS = {"title": 0, "title_content": 1, "section": 2, "two_content": 3,
               "title_only": 5, "blank": 6, "content_caption": 8}
CHART_TYPES = {}  # filled lazily (needs python-pptx enums)

def _chart_type(name):
    from pptx.enum.chart import XL_CHART_TYPE
    return {"column": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "bar": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
            "pie": XL_CHART_TYPE.PIE,
            "scatter": XL_CHART_TYPE.XY_SCATTER}.get(str(name).lower(),
                                                     XL_CHART_TYPE.COLUMN_CLUSTERED)

def chart_data(chart_spec):
    from pptx.chart.data import CategoryChartData
    cd = CategoryChartData()
    cd.categories = [str(c) for c in chart_spec.get("categories", [])]
    for s in chart_spec.get("series", []):
        cd.add_series(str(s.get("name", "series")),
                      tuple(float(v) for v in s.get("values", [])))
    return cd

def style_table(table, style):
    hdr_fill = style.get("accent_color") or style.get("title_color")
    for r, row in enumerate(table.rows):
        for cell in row.cells:
            for para in cell.text_frame.paragraphs:
                for run in para.runs:
                    set_run(run, style.get("body_font") or style.get("font"),
                            style.get("table_size", 12),
                            "FFFFFF" if r == 0 and hdr_fill else style.get("body_color"),
                            bold=True if r == 0 else None)
            if r == 0 and hdr_fill:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(hdr_fill)

def add_table_shape(slide, prs, table_spec, style, top_in=1.7):
    from pptx.util import Inches
    rows = [table_spec.get("headers", [])] + table_spec.get("rows", [])
    rows = [r for r in rows if r]
    if not rows:
        return None
    cols = max(len(r) for r in rows)
    height = min(Inches(0.42 * len(rows)), prs.slide_height - Inches(top_in + 0.9))
    gf = slide.shapes.add_table(len(rows), cols, Inches(0.6), Inches(top_in),
                                prs.slide_width - Inches(1.2), height)
    for r, row in enumerate(rows):
        for c in range(cols):
            gf.table.cell(r, c).text = str(row[c]) if c < len(row) else ""
    style_table(gf.table, style)
    return f"native table {len(rows)}x{cols}"

def add_chart_shape(slide, prs, chart_spec, style, top_in=1.6):
    from pptx.util import Inches
    gf = slide.shapes.add_chart(
        _chart_type(chart_spec.get("type", "column")), Inches(0.6),
        Inches(top_in), prs.slide_width - Inches(1.2),
        prs.slide_height - Inches(top_in + 1.1), chart_data(chart_spec))
    chart = gf.chart
    if chart_spec.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = str(chart_spec["title"])
        for para in chart.chart_title.text_frame.paragraphs:
            for run in para.runs:
                set_run(run, style.get("body_font") or style.get("font"), 14,
                        style.get("title_color"), bold=True)
    chart.has_legend = len(chart_spec.get("series", [])) > 1
    if chart.has_legend:
        chart.legend.include_in_layout = False
    return (f"native {chart_spec.get('type', 'column')} chart, "
            f"{len(chart_spec.get('series', []))} series x "
            f"{len(chart_spec.get('categories', []))} categories")

def build_slide(prs, ss, style, idx=2):
    """Append one slide from a slide spec; returns (slide, events, limits).
    Shared by generate_pptx and edit_pptx add_slide so both style identically."""
    from pptx.util import Inches
    min_pt = style.get("min_size", 10)
    layout_key = ss.get("layout") or ss.get("kind") or "title_content"
    li = layout_key if isinstance(layout_key, int) else LAYOUT_KEYS.get(layout_key, 1)
    li = max(0, min(li, len(prs.slide_layouts) - 1))
    slide = prs.slides.add_slide(prs.slide_layouts[li])
    events, limits = [], []
    title_ph = slide.shapes.title
    body_phs = [p for p in slide.placeholders
                if p.placeholder_format.type not in (1, 3, 4) and p.has_text_frame]
    subtitle_ph = next((p for p in slide.placeholders
                        if p.placeholder_format.type == 4), None)
    if ss.get("title") and title_ph is not None:
        events += fill_text_frame(
            title_ph.text_frame, [str(ss["title"])],
            style.get("title_font") or style.get("font"),
            style.get("title_size", 40 if layout_key == "title" else 28),
            style.get("title_color"),
            (title_ph.left, title_ph.top, title_ph.width, title_ph.height),
            max(min_pt, 18), bold_first=True)
    if ss.get("subtitle") and subtitle_ph is not None:
        events += fill_text_frame(
            subtitle_ph.text_frame, [str(ss["subtitle"])],
            style.get("body_font") or style.get("font"),
            style.get("body_size", 18), style.get("body_color"),
            (subtitle_ph.left, subtitle_ph.top, subtitle_ph.width,
             subtitle_ph.height), min_pt)
    lines = ss.get("bullets") or ([ss["body"]] if ss.get("body") else [])
    lines = [str(x) for x in lines]
    has_visual = bool(ss.get("table") or ss.get("chart") or ss.get("image"))
    if lines and body_phs:
        ph = body_phs[0]
        box = (ph.left, ph.top, ph.width, ph.height)
        if has_visual:  # keep bullets in top strip, visual below
            ph.height = Inches(1.1)
            box = (ph.left, ph.top, ph.width, ph.height)
        events += fill_text_frame(ph.text_frame, lines,
                                  style.get("body_font") or style.get("font"),
                                  style.get("body_size", 18),
                                  style.get("body_color"), box, min_pt)
        body_phs = body_phs[1:]
    elif lines:
        tx = slide.shapes.add_textbox(Inches(0.6), Inches(1.5),
                                      prs.slide_width - Inches(1.2),
                                      prs.slide_height - Inches(2.3))
        events += fill_text_frame(
            tx.text_frame, lines, style.get("body_font") or style.get("font"),
            style.get("body_size", 18), style.get("body_color"),
            (tx.left, tx.top, tx.width, tx.height), min_pt)
    top = 2.9 if lines else 1.7
    if ss.get("table"):
        ev = add_table_shape(slide, prs, ss["table"], style, top_in=top)
        if ev:
            events.append(ev)
    if ss.get("chart"):
        try:
            events.append(add_chart_shape(slide, prs, ss["chart"], style,
                                          top_in=top - 0.1))
        except Exception as e:  # bad data must not kill the deck
            limits.append(f"chart failed ({e}); data kept in notes")
            ss = dict(ss, notes=(ss.get("notes", "") +
                                 f"\n[chart data] {json.dumps(ss['chart'], ensure_ascii=False)}"))
    if ss.get("image"):
        if os.path.exists(ss["image"]):
            pic = slide.shapes.add_picture(
                ss["image"], Inches(0.6), Inches(top),
                width=prs.slide_width - Inches(1.2))
            max_h = prs.slide_height - Inches(top + 0.9)
            if pic.height > max_h:  # shrink proportionally, never stretch
                pic.width = int(pic.width * max_h / pic.height)
                pic.height = max_h
                pic.left = int((prs.slide_width - pic.width) / 2)
            events.append(f"image {os.path.basename(ss['image'])} fitted")
        else:
            limits.append(f"image not found: {ss['image']}")
    caption = ss.get("caption")
    sources = [str(s) for s in ss.get("sources", [])]
    if sources and not caption:
        caption = "来源：" + "；".join(sources)
    if caption:
        tx = slide.shapes.add_textbox(Inches(0.6),
                                      prs.slide_height - Inches(0.95),
                                      prs.slide_width - Inches(1.2), Inches(0.35))
        run = tx.text_frame.paragraphs[0].add_run()
        run.text = str(caption)
        set_run(run, style.get("body_font") or style.get("font"), 11,
                style.get("body_color"), italic=True)
        events.append("caption/source line added")
    notes = ss.get("notes", "")
    if sources:
        notes = (notes + "\n" if notes else "") + "Sources: " + "; ".join(sources)
    if notes:
        tf = notes_text_frame(slide)
        if tf is not None:
            tf.text = str(notes)
            events.append("speaker notes set")
        else:
            limits.append("no notes placeholder; notes kept in log only")
    for ph in list(slide.placeholders):  # no empty-placeholder residue
        if ph.has_text_frame and not ph.text_frame.text.strip():
            ph._element.getparent().remove(ph._element)
    return slide, events, limits

# ---------- contract / crash-proof delivery helpers (v2) ----------
def atomic_dump_json(obj, path):
    """Tmp+os.replace: a killed run never leaves a half-written JSON."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return path

def read_case_tolerant(path):
    """(case_dict, error|None). Bad JSON: regex-salvage case_id."""
    if not path or not os.path.exists(path):
        return {}, "case.json not found"
    try:
        raw = open(path, "rb").read()
    except OSError as e:
        return {}, f"case.json unreadable: {e}"
    text = None
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            text = raw.decode(enc); break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode("utf-8", "replace")
    try:
        case = json.loads(text)
        if isinstance(case, dict):
            return case, None
        return {"_raw_case": case}, "case.json root is not an object"
    except Exception as e:
        m = re.search(r'"case_id"\s*:\s*"([^"]+)"', text)
        salvaged = {"case_id": m.group(1)} if m else {}
        return salvaged, (f"case.json invalid JSON ({e}); "
                          f"salvaged case_id={salvaged.get('case_id')}")

def contract_field_names(case):
    """output_contract field names from the many shapes cases use."""
    fields = []
    def add(x):
        if isinstance(x, str) and x and x not in fields:
            fields.append(x)
        elif isinstance(x, dict):
            for k in ("name", "field", "key"):
                if x.get(k):
                    add(x[k]); return
            for k in x:
                add(k)
        elif isinstance(x, (list, tuple)):
            for i in x:
                add(i)
    oc = (case or {}).get("output_contract") if isinstance(case, dict) else None
    if isinstance(oc, dict):
        for key in ("fields", "required_fields", "required", "properties",
                    "outputs"):
            if key in oc:
                add(oc[key])
        if not fields:
            add([k for k in oc if k not in ("type", "description", "format")])
    elif oc is not None:
        add(oc)
    for key in ("required_fields", "output_fields"):
        if isinstance(case, dict) and key in case:
            add(case[key])
    return fields

_PLURAL = ("files", "limits", "warnings", "evidence", "sources", "slides",
           "errors", "items", "results", "notes", "images", "tables",
           "changes", "ops", "titles", "assumptions")
_DICTISH = ("style", "audit", "inspect", "metadata", "details", "metrics",
            "fonts", "colors", "diff", "edit_log", "generate_log",
            "diagnostics")

def fill_contract(result, fields):
    """Every contract field present with a typed, non-fabricated value."""
    for f in fields or []:
        if f in result and result[f] not in (None, ""):
            continue
        low = f.lower()
        if low == "case_id":
            result[f] = result.get("case_id") or "unknown"
        elif low in ("status", "result_status"):
            result[f] = result.get("status") or "partial"
        elif any(k in low for k in ("pptx", "deck", "output_file",
                                    "file_path")):
            result[f] = result.get("pptx") or "not_reported"
        elif any(low.endswith(k) or k in low for k in _PLURAL):
            result[f] = result.get(f) or []
        elif any(k in low for k in _DICTISH):
            result[f] = result.get(f) or {}
        elif low.startswith(("is_", "has_", "page_numbers")):
            result[f] = bool(result.get(f))
        elif any(k in low for k in ("count", "number", "total", "pages")):
            result[f] = result.get("slide_count", 0)
        elif "summary" in low or "conclusion" in low:
            result[f] = result.get("summary") or "not_reported"
        elif "method" in low:
            result[f] = result.get("method") or "not_reported"
        elif "mode" in low:
            result[f] = result.get("mode") or "not_reported"
        else:
            result[f] = "not_reported"
    return result

def notes_text_frame(slide):
    """Speaker-notes body frame without assuming placeholders[1] exists."""
    try:
        ns = slide.notes_slide
    except Exception:
        return None
    for ph in ns.placeholders:
        try:
            if int(ph.placeholder_format.type) == 2 and ph.has_text_frame:
                return ph.text_frame  # PP_PLACEHOLDER.BODY
        except Exception:
            continue
    frames = [s.text_frame for s in ns.shapes if s.has_text_frame]
    return max(frames, key=lambda tf: len(tf.text)) if frames else None
