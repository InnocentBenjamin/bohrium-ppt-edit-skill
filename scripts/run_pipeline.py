#!/usr/bin/env python3
"""Academic PPT generation & editing — v2 crash-proof one-command pipeline.

ONE COMMAND (the whole job):
  python3 run_pipeline.py run --input /input --output /app/output \
      [--spec /app/work/spec.json] [--mode auto|generate|edit] \
      [--deck in.pptx] [--template t.pptx]

Contract: placeholder contract-complete result.json FIRST (case_id + every
output_contract field) -> discover case.json/task.md/deck/template/materials
anywhere under --input -> auto-judge generate vs edit -> inspect (edit) ->
generate/edit -> diff (edit: untouched slides proven unchanged) -> audit
(+auto-fix in generate mode) -> final contract-complete result.json.
python-pptx is used when available; when missing (or it crashes) a pure
stdlib OOXML engine (zipfile+XML, native text/tables/charts/images/notes)
does the same job — never exit-2-and-give-up. Edit mode never overwrites
the input (sha256 before/after) and only rewrites targeted slide parts, so
untouched slides stay byte-identical. Any exception still leaves a parseable
result.json (status partial/failed, error in limits, nothing fabricated).
Exit 0 whenever result.json exists. --self-test runs positive+negative cases.
Spec schemas: examples/generate_spec.json / examples/edit_spec.json.
"""
import argparse, csv, hashlib, io, json, os, re, shutil, sys, tempfile, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xesc
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (NS, atomic_dump_json, contract_field_names, dump_json,
                     est_text_overflow, fill_contract, placeholder_residue,
                     placeholder_type, read_case_tolerant, sha256_file,
                     shape_name, shape_text, slide_title, EMU_PER_INCH,
                     FOOTER_NAME, PAGENUM_NAME)

for _p, _u in NS.items():
    if _p != "rel":
        ET.register_namespace(_p, _u)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("cp", "http://schemas.openxmlformats.org/package/2006/metadata/core-properties")
ET.register_namespace("dc", "http://purl.org/dc/elements/1.1/")
A, P, R, C = NS["a"], NS["p"], NS["r"], NS["c"]
EMU = EMU_PER_INCH
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NSDECL = f'xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"'
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"

def q(ns, tag):
    return f"{{{ns}}}{tag}"

def _clean(text):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text))

def _hex(v, fallback="2E75B6"):
    v = str(v or "").lstrip("#").upper()
    return v if re.fullmatch(r"[0-9A-F]{6}", v) else fallback

# ---------------- slide XML generation (native editable shapes) ----------------
def _rpr(font, size_pt, color, bold=False):
    sz = f' sz="{int(size_pt * 100)}"' if size_pt else ""
    b = ' b="1"' if bold else ""
    fill = (f'<a:solidFill><a:srgbClr val="{_hex(color)}"/></a:solidFill>'
            if color else "")
    fonts = (f'<a:latin typeface="{xesc(font)}"/><a:ea typeface="{xesc(font)}"/>'
             f'<a:cs typeface="{xesc(font)}"/>' if font else "")
    return f'<a:rPr lang="zh-CN"{sz}{b} dirty="0">{fill}{fonts}</a:rPr>'

def _para(text, font, size, color, bold=False, level=0, align=None, space_after=6):
    algn = f' algn="{align}"' if align else ""
    return (f'<a:p><a:pPr lvl="{level}"{algn}>'
            f'<a:lnSpc><a:spcPct val="110000"/></a:lnSpc>'
            f'<a:spcAft><a:spcPts val="{int(space_after * 100)}"/></a:spcAft></a:pPr>'
            f'<a:r>{_rpr(font, size, color, bold)}<a:t>{xesc(_clean(text))}</a:t></a:r>'
            f'<a:endParaRPr lang="zh-CN"/></a:p>')

def _fit(text, box, start_pt, min_pt):
    size, shrunk = float(start_pt), False
    while size > min_pt and est_text_overflow(text, box, size) > 1.0:
        size = max(float(min_pt), size - 2); shrunk = True
    return size, shrunk

def _shape(sid, name, box, paras, ph_type=None, ph_idx=None):
    x, y, cx, cy = [int(v) for v in box]
    ph = ""
    if ph_type:
        idx = f' idx="{ph_idx}"' if ph_idx is not None else ""
        ph = f'<p:ph type="{ph_type}"{idx}/>'
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{xesc(name)}"/>'
            f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr>'
            f'<a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>')

def _table_frame(sid, box, rows, style):
    x, y, cx, cy = [int(v) for v in box]
    cols = max(len(r) for r in rows)
    col_w = cx // cols
    row_h = max(int(0.34 * EMU), cy // max(1, len(rows)))
    accent = _hex(style.get("accent_color"))
    grid = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(cols))
    trs = []
    for ri, row in enumerate(rows):
        cells = []
        for ci in range(cols):
            val = str(row[ci]) if ci < len(row) else ""
            fill = (f'<a:solidFill><a:srgbClr val="{accent}"/></a:solidFill>'
                    if ri == 0 else "")
            para = _para(val, style.get("body_font"), style.get("table_size", 12),
                         "FFFFFF" if ri == 0 else style.get("body_color"),
                         bold=(ri == 0), space_after=0)
            cells.append(f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{para}</a:txBody>'
                         f'<a:tcPr marL="68580" marR="68580" marT="22860" marB="22860" '
                         f'anchor="ctr">{fill}</a:tcPr></a:tc>')
        trs.append(f'<a:tr h="{row_h}">{"".join(cells)}</a:tr>')
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="Table"/>'
            f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>'
            f'<p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{row_h * len(rows)}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1">'
            f'<a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId>'
            f'</a:tblPr><a:tblGrid>{grid}</a:tblGrid>{"".join(trs)}</a:tbl>'
            f'</a:graphicData></a:graphic></p:graphicFrame>')

def _pic(sid, box, rid, name="Picture"):
    x, y, cx, cy = [int(v) for v in box]
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="{xesc(name)}"/>'
            f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')

def _chart_frame(sid, box, rid):
    x, y, cx, cy = [int(v) for v in box]
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="Chart"/>'
            f'<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="{C}" xmlns:r="{R}" r:id="{rid}"/>'
            f'</a:graphicData></a:graphic></p:graphicFrame>')

def _bullets(add, lines, box, style, bf, bc, min_pt, idx=1):
    parsed = []
    for line in lines:
        m = re.match(r"^(\s*)[-*•]?\s*(.*)$", str(line))
        level = min(2, len(m.group(1)) // 2) if m else 0
        parsed.append((level, m.group(2) if m else str(line)))
    text_all = "\n".join(t for _, t in parsed)
    size, shrunk = _fit(text_all, box, style.get("body_size", 18), min_pt)
    events = [f"body font shrunk to {size:g}pt"] if shrunk else []
    paras = [_para(t, bf, max(min_pt, size - 2 * lv), bc, level=lv)
             for lv, t in parsed if t.strip()]
    if paras:
        add("Content", box, paras, "body", idx)
    return events

def slide_xml(ss, style, size_emu, idx, total, image_rid=None, chart_rid=None,
              footer=True):
    """One slide's XML from a spec entry. Returns (xml, events)."""
    W, H = size_emu
    events, shapes, sid = [], [], 2
    layout = ss.get("layout") or ss.get("kind") or "title_content"
    min_pt = style.get("min_size", 10)
    tf = style.get("title_font") or style.get("font")
    bf = style.get("body_font") or style.get("font")
    tc, bc = style.get("title_color"), style.get("body_color")
    def add(*a, **k):
        nonlocal sid
        shapes.append(_shape(sid, *a, **k)); sid += 1
    title = str(ss.get("title", "") or "")
    if layout == "title":
        box = (0.7 * EMU, 0.30 * H, W - 1.4 * EMU, 0.22 * H)
        size, shrunk = _fit(title, box, style.get("title_size", 36), max(min_pt, 20))
        if shrunk: events.append(f"title font shrunk to {size:g}pt")
        if title:
            add("Title", box, [_para(title, tf, size, tc, True, align="ctr")], "ctrTitle")
        if ss.get("subtitle"):
            box2 = (0.9 * EMU, 0.55 * H, W - 1.8 * EMU, 0.18 * H)
            s2, _ = _fit(str(ss["subtitle"]), box2, style.get("body_size", 18), min_pt)
            add("Subtitle", box2, [_para(ss["subtitle"], bf, s2, bc, align="ctr")],
                "subTitle", 1)
    elif layout == "section":
        if title:
            box = (0.7 * EMU, 0.38 * H, W - 1.4 * EMU, 0.2 * H)
            size, shrunk = _fit(title, box, style.get("title_size", 32), max(min_pt, 20))
            if shrunk: events.append(f"title font shrunk to {size:g}pt")
            add("Title", box, [_para(title, tf, size, tc, True)], "title")
        lines = ss.get("bullets") or ([ss["body"]] if ss.get("body") else [])
        if lines:
            events += _bullets(add, lines, (0.75 * EMU, 0.62 * H, W - 1.5 * EMU,
                                            0.25 * H), style, bf, bc, min_pt)
    else:
        if title:
            box = (0.55 * EMU, 0.32 * EMU, W - 1.1 * EMU, 0.95 * EMU)
            size, shrunk = _fit(title, box, style.get("title_size", 28), max(min_pt, 18))
            if shrunk: events.append(f"title font shrunk to {size:g}pt")
            add("Title", box, [_para(title, tf, size, tc, True)], "title")
        lines = ss.get("bullets") or ([ss["body"]] if ss.get("body") else [])
        has_table, has_img, has_chart = bool(ss.get("table")), bool(image_rid), bool(chart_rid)
        visuals = sum((has_table, has_img, has_chart))
        body_top = 1.45 * EMU
        extra = 1.15 * EMU if (visuals or ss.get("caption")) else 0.75 * EMU
        body_h = max(0.8 * EMU, H - body_top - extra)
        if lines and layout == "two_content":
            mid = (len(lines) + 1) // 2
            for col, chunk in enumerate((lines[:mid], lines[mid:])):
                if not chunk: continue
                box = ((0.55 + col * (W / EMU / 2)) * EMU, body_top,
                       W / 2 - 0.85 * EMU, body_h)
                events += _bullets(add, chunk, box, style, bf, bc, min_pt, idx=1 + col)
        elif lines:
            if visuals:  # bullets in a top strip, visual below (no overlap)
                box = (0.65 * EMU, body_top, W - 1.3 * EMU, 1.05 * EMU)
            else:
                box = (0.65 * EMU, body_top, W - 1.3 * EMU, body_h)
            events += _bullets(add, lines, box, style, bf, bc, min_pt)
        vis_top = 2.65 * EMU if lines else 1.55 * EMU
        vis_h = max(0.7 * EMU, H - vis_top - 1.0 * EMU)
        slot = 0
        def vis_box():
            nonlocal slot
            if visuals <= 1:
                return (0.6 * EMU, vis_top, W - 1.2 * EMU, vis_h)
            w = (W - 1.5 * EMU) / visuals
            box = (0.6 * EMU + slot * (w + 0.3 * EMU), vis_top, w, vis_h)
            slot += 1
            return box
        if has_table:
            t = ss["table"]
            rows = [r for r in [t.get("headers", [])] + t.get("rows", []) if r]
            if rows:
                bx, by, bw, bh = vis_box()
                th = min(0.42 * len(rows) * EMU, bh)
                shapes.append(_table_frame(sid, (bx, by, bw, th), rows, style)); sid += 1
                events.append(f"native table {len(rows)}x{max(len(r) for r in rows)}")
        if has_chart:
            shapes.append(_chart_frame(sid, vis_box(), chart_rid)); sid += 1
            ch = ss.get("chart") or {}
            events.append(f"native {ch.get('type', 'column')} chart, "
                          f"{len(ch.get('series', []))} series x "
                          f"{len(ch.get('categories', []))} categories")
        if has_img:
            shapes.append(_pic(sid, vis_box(), image_rid,
                               os.path.basename(str(ss.get("image", "image")))))
            sid += 1; events.append("image fitted (native pic)")
        caption = ss.get("caption")
        sources = [str(s) for s in ss.get("sources", [])]
        if sources and not caption:
            caption = "来源：" + "；".join(sources)
        if caption:
            add("Caption", (0.6 * EMU, H - 0.92 * EMU, W - 1.2 * EMU, 0.32 * EMU),
                [_para(caption, bf, 11, bc, align="ctr")])
    if footer and idx > 1:
        if style.get("footer"):
            add(FOOTER_NAME, (0.4 * EMU, H - 0.42 * EMU, W - 1.7 * EMU, 0.3 * EMU),
                [_para(style["footer"], bf, 10, bc)], "ftr", 11)
        if style.get("page_numbers", True):
            add(PAGENUM_NAME, (W - 1.15 * EMU, H - 0.42 * EMU, 0.75 * EMU, 0.3 * EMU),
                [_para(f"{idx} / {total}", bf, 10, bc, align="r")], "sldNum", 12)
    xml = (XML_DECL + f'<p:sld {NSDECL}><p:cSld><p:spTree>'
           '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
           '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
           '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
           + "".join(shapes) + '</p:spTree></p:cSld>'
           '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
    return xml, events

# ---------------- native chart part + embedded workbook (stdlib) ----------------
def _xlsx_bytes(categories, series):
    """Minimal valid .xlsx holding the chart data (so PowerPoint can edit it)."""
    def col(n):
        s = ""
        n += 1
        while n:
            n, r = divmod(n - 1, 26); s = chr(65 + r) + s
        return s
    def cell(ref, val):
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return f'<c r="{ref}"><v>{val}</v></c>'
        return (f'<c r="{ref}" t="inlineStr"><is><t>{xesc(_clean(val))}</t>'
                f'</is></c>')
    rows = ['<row r="1">' + cell("A1", "") + "".join(
        cell(f"{col(i + 1)}1", s.get("name", f"series{i + 1}"))
        for i, s in enumerate(series)) + "</row>"]
    for ri, cat in enumerate(categories):
        cells = [cell(f"A{ri + 2}", cat)]
        for si, s in enumerate(series):
            vals = s.get("values", [])
            cells.append(cell(f"{col(si + 1)}{ri + 2}",
                              float(vals[ri]) if ri < len(vals) else 0))
        rows.append(f'<row r="{ri + 2}">{"".join(cells)}</row>')
    sheet = (XML_DECL + '<worksheet xmlns="http://schemas.openxmlformats.org/'
             'spreadsheetml/2006/main"><sheetData>' + "".join(rows) +
             '</sheetData></worksheet>')
    wb = (XML_DECL + '<workbook xmlns="http://schemas.openxmlformats.org/'
          'spreadsheetml/2006/main" xmlns:r="' + R + '"><sheets>'
          '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
    ct = (XML_DECL + f'<Types xmlns="{CT_NS}">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
          '</Types>')
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("_rels/.rels", _rels_xml(
            [("rId1", RT + "officeDocument", "xl/workbook.xml")]))
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", _rels_xml(
            [("rId1", RT + "worksheet", "worksheets/sheet1.xml")]))
        zf.writestr("xl/worksheets/sheet1.xml", sheet)
    return buf.getvalue()

def _col_letter(n):
    s = ""; n += 1
    while n:
        n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

def chart_xml(chart, style, embed_rid="rId1"):
    """Native chart part (column/bar/line/pie) with cached data + title."""
    cats = [str(c) for c in chart.get("categories", [])]
    series = chart.get("series", []) or [{"name": "series", "values": []}]
    kind = str(chart.get("type", "column")).lower()
    palette = [_hex(style.get("accent_color")), "ED7D31", "A5A5A5",
               "FFC000", "5B9BD5", "70AD47"]
    font = xesc(style.get("body_font") or "Microsoft YaHei")
    def txpr(size=1100, bold=False):
        return (f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'
                f'<a:defRPr sz="{size}"{" b=\"1\"" if bold else ""}>'
                f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/>'
                f'</a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p></c:txPr>')
    sers = []
    for i, s in enumerate(series):
        vals = [float(v) for v in s.get("values", [])]
        name = str(s.get("name", f"series{i + 1}"))
        col = _col_letter(i + 1)
        cat_cache = "".join(f'<c:pt idx="{j}"><c:v>{xesc(_clean(c))}</c:v></c:pt>'
                            for j, c in enumerate(cats))
        val_cache = "".join(f'<c:pt idx="{j}"><c:v>{v}</c:v></c:pt>'
                            for j, v in enumerate(vals))
        marker = ('<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>'
                  if kind == "line" else "")
        smooth = '<c:smooth val="0"/>' if kind == "line" else ""
        sers.append(
            f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>'
            f'<c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache>'
            f'<c:ptCount val="1"/><c:pt idx="0"><c:v>{xesc(_clean(name))}</c:v></c:pt>'
            f'</c:strCache></c:strRef></c:tx>'
            f'<c:spPr><a:solidFill><a:srgbClr val="{palette[i % len(palette)]}"/>'
            f'</a:solidFill><a:ln w="28575"><a:solidFill>'
            f'<a:srgbClr val="{palette[i % len(palette)]}"/></a:solidFill></a:ln></c:spPr>'
            f'{marker}'
            f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(cats) + 1}</c:f>'
            f'<c:strCache><c:ptCount val="{len(cats)}"/>{cat_cache}</c:strCache>'
            f'</c:strRef></c:cat>'
            f'<c:val><c:numRef><c:f>Sheet1!${col}$2:${col}${len(vals) + 1}</c:f>'
            f'<c:numCache><c:formatCode>General</c:formatCode>'
            f'<c:ptCount val="{len(vals)}"/>{val_cache}</c:numCache></c:numRef></c:val>'
            f'{smooth}</c:ser>')
    title = str(chart.get("title", "") or "")
    title_xml = ""
    if title:
        title_xml = (f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>'
                     f'<a:pPr><a:defRPr sz="1400" b="1">'
                     f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/>'
                     f'</a:defRPr></a:pPr><a:r><a:rPr lang="zh-CN" sz="1400" b="1"/>'
                     f'<a:t>{xesc(_clean(title))}</a:t></a:r></a:p></c:rich></c:tx>'
                     f'<c:layout/><c:overlay val="0"/></c:title>')
    if kind == "pie":
        plot = (f'<c:pieChart><c:varyColors val="1"/>{"".join(sers)}'
                f'<c:firstSliceAng val="0"/></c:pieChart>')
        axes = ""
    elif kind == "line":
        plot = (f'<c:lineChart><c:grouping val="standard"/>{"".join(sers)}'
                f'<c:marker val="1"/><c:axId val="100000001"/>'
                f'<c:axId val="100000002"/></c:lineChart>')
        axes = _axes_xml(txpr, cross="b")
    else:
        bardir = "bar" if kind == "bar" else "col"
        plot = (f'<c:barChart><c:barDir val="{bardir}"/>'
                f'<c:grouping val="clustered"/><c:varyColors val="0"/>'
                f'{"".join(sers)}<c:gapWidth val="120"/><c:overlap val="-10"/>'
                f'<c:axId val="100000001"/><c:axId val="100000002"/></c:barChart>')
        axes = _axes_xml(txpr, cross="b" if bardir == "col" else "l")
    legend = ""
    if len(series) > 1:
        legend = (f'<c:legend><c:legendPos val="b"/><c:layout/>'
                  f'<c:overlay val="0"/>{txpr()}</c:legend>')
    return (XML_DECL +
            f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}">'
            f'<c:date1904 val="0"/><c:lang val="zh-CN"/><c:roundedCorners val="0"/>'
            f'<c:chart>{title_xml}<c:autoTitleDeleted val="{0 if title else 1}"/>'
            f'<c:plotArea><c:layout/>{plot}{axes}</c:plotArea>{legend}'
            f'<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
            f'{txpr()}<c:externalData r:id="{embed_rid}"><c:autoUpdate val="0"/>'
            f'</c:externalData></c:chartSpace>')

def _axes_xml(txpr, cross="b"):
    cat_pos, val_pos = ("b", "l") if cross == "b" else ("l", "b")
    return (f'<c:catAx><c:axId val="100000001"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
            f'<c:delete val="0"/><c:axPos val="{cat_pos}"/><c:crossAx val="100000002"/>'
            f'<c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/>'
            f'<c:lblOffset val="100"/>{txpr()}</c:catAx>'
            f'<c:valAx><c:axId val="100000002"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
            f'<c:delete val="0"/><c:axPos val="{val_pos}"/><c:majorGridlines/>'
            f'<c:numFmt formatCode="General" sourceLinked="1"/>'
            f'<c:crossAx val="100000001"/><c:crosses val="autoZero"/>'
            f'<c:crossBetween val="between"/>{txpr()}</c:valAx>')

# ---------------- package parts helpers ----------------
def _rels_xml(pairs):
    items = "".join(f'<Relationship Id="{rid}" Type="{typ}" Target="{xesc(tgt)}"/>'
                    for rid, typ, tgt in pairs)
    return XML_DECL + f'<Relationships xmlns="{REL_NS}">{items}</Relationships>'

def read_parts(path):
    with zipfile.ZipFile(path) as zf:
        bad = zf.testzip()
        if bad:
            raise ValueError(f"corrupt member in pptx: {bad}")
        return {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

def write_pptx(parts, out):
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    tmp = out + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        names = sorted(parts, key=lambda n: (n != "[Content_Types].xml", n))
        for n in names:
            zf.writestr(n, parts[n])
    os.replace(tmp, out)
    return out

def _rels_name(part):
    d, base = os.path.split(part)
    return f"{d}/_rels/{base}.rels" if d else f"_rels/{base}.rels"

def _parse_rels(parts, part):
    name = _rels_name(part)
    if name not in parts:
        return []
    root = ET.fromstring(parts[name])
    return [(rel.get("Id"), rel.get("Type"), rel.get("Target"),
             rel.get("TargetMode")) for rel in root]

def _write_rels(parts, part, rels):
    items = "".join(
        f'<Relationship Id="{r[0]}" Type="{r[1]}" Target="{xesc(r[2])}"'
        + (f' TargetMode="{r[3]}"' if len(r) > 3 and r[3] else "") + "/>"
        for r in rels)
    parts[_rels_name(part)] = (XML_DECL +
        f'<Relationships xmlns="{REL_NS}">{items}</Relationships>').encode()

def _rel_target(part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    d = os.path.dirname(part)
    return os.path.normpath(os.path.join(d, target)).replace(os.sep, "/")

def _next_rid(rels):
    used = [int(re.search(r"\d+", r[0]).group()) for r in rels
            if r[0] and re.search(r"\d+", r[0])]
    return f"rId{(max(used) + 1) if used else 1}"

def _next_part(parts, pattern, fmt):
    nums = [int(m.group(1)) for n in parts
            for m in [re.fullmatch(pattern, n)] if m]
    return fmt.format((max(nums) + 1) if nums else 1)

def _ct_root(parts):
    return ET.fromstring(parts["[Content_Types].xml"])

def _ct_write(parts, root):
    xml = ET.tostring(root, encoding="unicode")
    xml = xml.replace("ns0:", "").replace(
        f'xmlns:ns0="{CT_NS}"', f'xmlns="{CT_NS}"')
    parts["[Content_Types].xml"] = (XML_DECL + xml).encode()

def _ct_ensure(parts, part_name=None, content_type=None, ext=None, ext_type=None):
    root = _ct_root(parts)
    changed = False
    if ext and not any(el.tag.endswith("Default") and
                       el.get("Extension", "").lower() == ext.lower()
                       for el in root):
        el = ET.SubElement(root, q(CT_NS, "Default"))
        el.set("Extension", ext); el.set("ContentType", ext_type); changed = True
    if part_name and not any(el.get("PartName") == "/" + part_name
                             for el in root):
        el = ET.SubElement(root, q(CT_NS, "Override"))
        el.set("PartName", "/" + part_name)
        el.set("ContentType", content_type); changed = True
    if changed:
        _ct_write(parts, root)

def _ct_remove(parts, part_name):
    root = _ct_root(parts)
    for el in list(root):
        if el.get("PartName") == "/" + part_name:
            root.remove(el)
    _ct_write(parts, root)

def _ordered_slides(parts):
    pres = ET.fromstring(parts["ppt/presentation.xml"])
    rels = {rid: _rel_target("ppt/presentation.xml", tgt)
            for rid, typ, tgt, _ in _parse_rels(parts, "ppt/presentation.xml")}
    out = []
    for sld_id in pres.iter(q(P, "sldId")):
        rid = sld_id.get(q(R, "id"))
        if rid in rels:
            out.append(rels[rid])
    if out:
        return out
    names = [n for n in parts if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n).group(1)))

def _slide_size(parts):
    m = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"',
                  parts["ppt/presentation.xml"].decode("utf-8", "replace"))
    return (int(m.group(1)), int(m.group(2))) if m else (12192000, 6858000)

def _layout_map(parts):
    out = {}
    for name in sorted(parts):
        if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", name):
            try:
                root = ET.fromstring(parts[name])
                phs = {ph.get("type", "body") for ph in root.iter(q(P, "ph"))}
                out[name] = (root.get("type", ""), phs)
            except ET.ParseError:
                out[name] = ("", set())
    return out

def _pick_layout(layouts, key):
    if isinstance(key, int):
        names = sorted(layouts)
        return names[min(key, len(names) - 1)] if names else None
    want = {"title": ({"ctrTitle", "subTitle"}, {"title"}),
            "title_content": ({"title", "body"}, {"title", "obj"}),
            "section": ({"title"}, set()),
            "two_content": ({"title", "body"}, set()),
            "title_only": ({"title"}, set()),
            "blank": (set(), set())}.get(key, ({"title", "body"}, set()))
    best, best_score = None, -1
    for name, (ltype, phs) in layouts.items():
        score = 2 * len(want[0] & phs) + len(want[1] & phs)
        if key == "section" and ltype == "secHead":
            score += 4
        if key == "title_only" and "body" not in phs and "obj" not in phs:
            score += 2
        if key == "blank" and not phs:
            score += 4
        if score > best_score:
            best, best_score = name, score
    return best

def _notes_master(parts):
    return next((n for n in parts if re.fullmatch(
        r"ppt/notesMasters/notesMaster\d+\.xml", n)), None)

def _add_notes_part(parts, slide_part, notes_text, style):
    """Create notesSlide for slide_part; returns rel tuple or None."""
    nm = _notes_master(parts)
    if not nm:
        return None
    npart = _next_part(parts, r"ppt/notesSlides/notesSlide(\d+)\.xml",
                       "ppt/notesSlides/notesSlide{}.xml")
    nxml = (XML_DECL + f'<p:notes {NSDECL}><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            + _shape(2, "Notes", (0.6 * EMU, 3.5 * EMU, 6 * EMU, 3 * EMU),
                     [_para(notes_text, style.get("body_font"), 12,
                            style.get("body_color"))], "body", 1)
            + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>')
    parts[npart] = nxml.encode()
    _write_rels(parts, npart, [
        ("rId1", RT + "slide", "../slides/" + os.path.basename(slide_part)),
        ("rId2", RT + "notesMaster", "../notesMasters/" + os.path.basename(nm))])
    _ct_ensure(parts, npart, "application/vnd.openxmlformats-officedocument."
               "presentationml.notesSlide+xml")
    return npart

def _add_chart_part(parts, chart, style):
    cpart = _next_part(parts, r"ppt/charts/chart(\d+)\.xml",
                       "ppt/charts/chart{}.xml")
    cats = [str(c) for c in chart.get("categories", [])]
    series = chart.get("series", [])
    epart = _next_part(parts, r"ppt/embeddings/Microsoft_Excel_Worksheet(\d+)\.xlsx",
                       "ppt/embeddings/Microsoft_Excel_Worksheet{}.xlsx")
    parts[epart] = _xlsx_bytes(cats, series)
    parts[cpart] = chart_xml(chart, style, "rId1").encode()
    _write_rels(parts, cpart, [("rId1", RT + "package",
                                "../embeddings/" + os.path.basename(epart))])
    _ct_ensure(parts, cpart, "application/vnd.openxmlformats-officedocument."
               "drawingml.chart+xml")
    _ct_ensure(parts, ext="xlsx", ext_type="application/vnd.openxmlformats-"
               "officedocument.spreadsheetml.sheet")
    return cpart

def _add_image_part(parts, image_path):
    ext = os.path.splitext(image_path)[1].lower().lstrip(".") or "png"
    if ext not in ("png", "jpg", "jpeg", "gif", "bmp"):
        raise ValueError(f"unsupported image type .{ext}")
    mpart = _next_part(parts, r"ppt/media/image(\d+)\.\w+",
                       "ppt/media/image{}.%s" % ext)
    parts[mpart] = open(image_path, "rb").read()
    _ct_ensure(parts, ext=ext, ext_type=f"image/{'jpeg' if ext == 'jpg' else ext}")
    return mpart

def make_slide_part(parts, ss, style, idx, total, footer=True):
    """Append a new slide part (not yet in sldIdLst). (part, events, limits)"""
    layouts = _layout_map(parts)
    if not layouts:
        raise ValueError("package has no slide layouts")
    layout_key = ss.get("layout") or ss.get("kind") or "title_content"
    layout_part = _pick_layout(layouts, layout_key)
    spart = _next_part(parts, r"ppt/slides/slide(\d+)\.xml",
                       "ppt/slides/slide{}.xml")
    rels = [("rId1", RT + "slideLayout",
             "../slideLayouts/" + os.path.basename(layout_part), None)]
    events, limits = [], []
    image_rid = chart_rid = None
    if ss.get("image"):
        if os.path.exists(str(ss["image"])):
            try:
                mpart = _add_image_part(parts, str(ss["image"]))
                image_rid = _next_rid(rels)
                rels.append((image_rid, RT + "image",
                             "../media/" + os.path.basename(mpart), None))
            except Exception as e:
                limits.append(f"slide {idx}: image skipped ({e})")
        else:
            limits.append(f"slide {idx}: image not found {ss['image']}")
    if ss.get("chart"):
        cpart = _add_chart_part(parts, ss["chart"], style)
        chart_rid = _next_rid(rels)
        rels.append((chart_rid, RT + "chart",
                     "../charts/" + os.path.basename(cpart), None))
    xml, ev = slide_xml(ss, style, _slide_size(parts), idx, total,
                        image_rid, chart_rid, footer=footer)
    events += ev
    parts[spart] = xml.encode()
    notes = ss.get("notes", "")
    sources = [str(s) for s in ss.get("sources", [])]
    if sources:
        notes = (str(notes) + "\n" if notes else "") + "Sources: " + "; ".join(sources)
    if notes:
        npart = _add_notes_part(parts, spart, str(notes), style)
        if npart:
            rels.append((_next_rid(rels), RT + "notesSlide",
                         "../notesSlides/" + os.path.basename(npart), None))
            events.append("speaker notes added")
        else:
            limits.append(f"slide {idx}: no notes master; notes in log only")
    _write_rels(parts, spart, rels)
    _ct_ensure(parts, spart, "application/vnd.openxmlformats-officedocument."
               "presentationml.slide+xml")
    return spart, events, limits

def _set_sld_id_lst(parts, ordered_parts):
    """Rewrite presentation sldIdLst + slide rels to match ordered_parts."""
    pres_rels = [(rid, typ, tgt, mode) for rid, typ, tgt, mode in
                 _parse_rels(parts, "ppt/presentation.xml")
                 if not typ.endswith("/slide")]
    ids = []
    for i, spart in enumerate(ordered_parts):
        rid = _next_rid(pres_rels)
        pres_rels.append((rid, RT + "slide",
                          "slides/" + os.path.basename(spart), None))
        ids.append(f'<p:sldId id="{255 + i + 1}" r:id="{rid}"/>')
    _write_rels(parts, "ppt/presentation.xml", pres_rels)
    pres = parts["ppt/presentation.xml"].decode("utf-8", "replace")
    new_lst = "<p:sldIdLst>" + "".join(ids) + "</p:sldIdLst>"
    if re.search(r"<p:sldIdLst>.*?</p:sldIdLst>", pres, re.S):
        pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", new_lst, pres, flags=re.S)
    elif "<p:sldIdLst/>" in pres:
        pres = pres.replace("<p:sldIdLst/>", new_lst)
    else:
        pres = pres.replace("</p:sldMasterIdLst>", "</p:sldMasterIdLst>" + new_lst)
    parts["ppt/presentation.xml"] = pres.encode()
    if "docProps/app.xml" in parts:
        app = parts["docProps/app.xml"].decode("utf-8", "replace")
        app = re.sub(r"<Slides>\d+</Slides>",
                     f"<Slides>{len(ordered_parts)}</Slides>", app)
        parts["docProps/app.xml"] = app.encode()

# ---------------- minimal scratch template (no/broken template fallback) ----------------
def _theme_xml(style):
    accent = _hex(style.get("accent_color"))
    title_c = _hex(style.get("title_color"), "1F3864")
    tf = xesc(style.get("title_font") or "Microsoft YaHei")
    bf = xesc(style.get("body_font") or "Microsoft YaHei")
    def font(name):
        return (f'<a:latin typeface="{name}"/><a:ea typeface="{name}"/>'
                f'<a:cs typeface="{name}"/>')
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    ln = '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    eff = '<a:effectStyle><a:effectLst/></a:effectStyle>'
    return (XML_DECL + f'<a:theme {NSDECL} name="Academic"><a:themeElements>'
            '<a:clrScheme name="Academic">'
            f'<a:dk1><a:srgbClr val="262626"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            f'<a:dk2><a:srgbClr val="{title_c}"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>'
            f'<a:accent1><a:srgbClr val="{accent}"/></a:accent1>'
            '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
            '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
            '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
            '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
            '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
            '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
            '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
            f'<a:fontScheme name="Academic"><a:majorFont>{font(tf)}</a:majorFont>'
            f'<a:minorFont>{font(bf)}</a:minorFont></a:fontScheme>'
            f'<a:fmtScheme name="Academic"><a:fillStyleLst>{fill * 3}</a:fillStyleLst>'
            f'<a:lnStyleLst>{ln * 3}</a:lnStyleLst>'
            f'<a:effectStyleLst>{eff * 3}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme>'
            '</a:themeElements></a:theme>')

def _grp_sp_pr():
    return ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')

def scratch_parts(style, size_emu):
    """Minimal valid pptx package (master+layout+theme+notesMaster), 0 slides."""
    W, H = size_emu
    master = (XML_DECL + f'<p:sldMaster {NSDECL}><p:cSld><p:spTree>' + _grp_sp_pr() +
              '</p:spTree></p:cSld>'
              '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
              'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
              'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
              '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
              '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="2800" b="1"/></a:lvl1pPr></p:titleStyle>'
              '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>'
              '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles>'
              '</p:sldMaster>')
    layout = (XML_DECL + f'<p:sldLayout {NSDECL} type="obj"><p:cSld name="Title and Content">'
              '<p:spTree>' + _grp_sp_pr()
              + _shape(2, "Title", (0.55 * EMU, 0.32 * EMU, W - 1.1 * EMU, 0.95 * EMU),
                       [_para("", None, 28, None)], "title")
              + _shape(3, "Content", (0.65 * EMU, 1.45 * EMU, W - 1.3 * EMU, H - 2.2 * EMU),
                       [_para("", None, 18, None)], "body", 1)
              + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')
    notes_master = (XML_DECL + f'<p:notesMaster {NSDECL}><p:cSld><p:spTree>'
                    + _grp_sp_pr()
                    + _shape(2, "Slide Image", (0.6 * EMU, 0.5 * EMU, 6 * EMU, 3.4 * EMU),
                             [_para("", None, 12, None)], "sldImg")
                    + _shape(3, "Notes", (0.6 * EMU, 4.2 * EMU, 6 * EMU, 3 * EMU),
                             [_para("", None, 12, None)], "body", 1)
                    + _shape(4, "Page Number", (6.8 * EMU, 9.6 * EMU, 0.7 * EMU, 0.3 * EMU),
                             [_para("", None, 10, None)], "sldNum", 2)
                    + '</p:spTree></p:cSld>'
                    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
                    'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
                    'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                    '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="1400"/></a:lvl1pPr></p:titleStyle>'
                    '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:bodyStyle>'
                    '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles>'
                    '</p:notesMaster>')
    pres = (XML_DECL + f'<p:presentation {NSDECL}>'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst>'
            '<p:sldIdLst></p:sldIdLst>'
            f'<p:sldSz cx="{W}" cy="{H}"/><p:notesSz cx="6858000" cy="9144000"/>'
            '</p:presentation>')
    ct = (XML_DECL + f'<Types xmlns="{CT_NS}">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Default Extension="jpg" ContentType="image/jpeg"/>'
          '<Default Extension="jpeg" ContentType="image/jpeg"/>'
          '<Default Extension="gif" ContentType="image/gif"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
          '</Types>')
    return {
        "[Content_Types].xml": ct.encode(),
        "_rels/.rels": _rels_xml([("rId1", RT + "officeDocument",
                                   "ppt/presentation.xml")]).encode(),
        "ppt/presentation.xml": pres.encode(),
        "ppt/_rels/presentation.xml.rels": _rels_xml([
            ("rId1", RT + "slideMaster", "slideMasters/slideMaster1.xml"),
            ("rId2", RT + "theme", "theme/theme1.xml"),
            ("rId3", RT + "notesMaster", "notesMasters/notesMaster1.xml")]).encode(),
        "ppt/slideMasters/slideMaster1.xml": master.encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _rels_xml([
            ("rId1", RT + "slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("rId2", RT + "theme", "../theme/theme1.xml")]).encode(),
        "ppt/slideLayouts/slideLayout1.xml": layout.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _rels_xml([
            ("rId1", RT + "slideMaster", "../slideMasters/slideMaster1.xml")]).encode(),
        "ppt/notesMasters/notesMaster1.xml": notes_master.encode(),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": _rels_xml([
            ("rId1", RT + "theme", "../theme/theme1.xml")]).encode(),
        "ppt/theme/theme1.xml": _theme_xml(style).encode(),
    }

def generate_stdlib(spec, out, template=None):
    """Generate deck with pure stdlib OOXML (template master kept if given)."""
    from generate_pptx import expand_spec
    style = spec.get("style", {})
    log = {"mode": "generate", "engine": "stdlib_ooxml", "slides": [],
           "limits": []}
    if template and os.path.exists(template):
        parts = read_parts(template)
        if "ppt/presentation.xml" not in parts:
            raise ValueError("template missing ppt/presentation.xml")
        log["template"] = os.path.basename(template)
        # drop sample slides/notes, keep masters/layouts/theme/media
        for n in [n for n in parts if re.match(r"ppt/(slides|notesSlides)/", n)]:
            del parts[n]
        ct = _ct_root(parts)
        for el in list(ct):
            if re.match(r"/ppt/(slides|notesSlides)/", el.get("PartName", "")):
                ct.remove(el)
        _ct_write(parts, ct)
    else:
        if template:
            log["limits"].append(f"template not found: {template}; built-in "
                                 "minimal academic master used")
        size = (9144000, 6858000) if style.get("aspect") == "4:3" else \
            (int(style.get("slide_width_in", 13.333) * EMU),
             int(style.get("slide_height_in", 7.5) * EMU))
        parts = scratch_parts(style, size)
        log["template"] = None
    slides_spec, expand_events = expand_spec(spec)
    if not slides_spec:
        slides_spec = [{"layout": "title", "title": spec.get("title", "学术汇报")}]
    log["expand_events"] = expand_events
    ordered = []
    for idx, ss in enumerate(slides_spec, 1):
        spart, events, limits = make_slide_part(
            parts, ss, style, idx, len(slides_spec))
        ordered.append(spart)
        log["slides"].append({"slide": idx, "title": ss.get("title", ""),
                              "layout": ss.get("layout", "title_content"),
                              "events": events})
        log["limits"] += limits
    _set_sld_id_lst(parts, ordered)
    write_pptx(parts, out)
    log.update({"output": out, "slide_count": len(ordered), "status": "ok"})
    dump_json(log, out + ".generate.json")
    return log

# ---------------- edit existing deck (stdlib, untouched parts byte-identical) ----------------
def _core_keywords(parts):
    if "docProps/core.xml" not in parts:
        return ""
    try:
        root = ET.fromstring(parts["docProps/core.xml"])
    except ET.ParseError:
        return ""
    for el in root.iter():
        if el.tag.endswith("}keywords"):
            return el.text or ""
    return ""

def _set_core_keywords(parts, kw):
    CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    DC = "http://purl.org/dc/elements/1.1/"
    if "docProps/core.xml" in parts:
        try:
            root = ET.fromstring(parts["docProps/core.xml"])
        except ET.ParseError:
            root = None
    else:
        root = None
    if root is None:
        root = ET.Element(q(CP, "coreProperties"))
        rels = _parse_rels(parts, "") if "_rels/.rels" in parts else []
        # _parse_rels with empty part resolves to _rels/.rels via _rels_name
        if not any(t.endswith("core-properties") for _, t, _, _ in rels):
            rels.append((_next_rid(rels), RT + "metadata/core-properties",
                         "docProps/core.xml", None))
            _write_rels(parts, "", rels)
        _ct_ensure(parts, "docProps/core.xml",
                   "application/vnd.openxmlformats-package.core-properties+xml")
    kw_el = next((el for el in root.iter() if el.tag.endswith("}keywords")), None)
    if kw_el is None:
        kw_el = ET.SubElement(root, q(CP, "keywords"))
    kw_el.text = kw
    parts["docProps/core.xml"] = (XML_DECL +
        ET.tostring(root, encoding="unicode")).encode()

def _applied_tokens(parts):
    kw = _core_keywords(parts)
    out = set(re.findall(r"edit-op:([A-Za-z0-9_.\-]+)", kw))
    m = re.search(r"edit-ops:([0-9a-f]+)", kw)
    if m:
        blob = m.group(1)
        out |= {blob[i:i + 8] for i in range(0, len(blob) - 7, 8)}
    return out

def _op_token(op_id):
    return hashlib.sha256(str(op_id).encode()).hexdigest()[:8]

def _slide_root(parts, spart):
    return ET.fromstring(parts[spart])

def _save_slide(parts, spart, root):
    parts[spart] = (XML_DECL + ET.tostring(root, encoding="unicode")).encode()

def _sp_tree(root):
    return root.find(f".//{q(P, 'spTree')}")

def _shapes(root):
    tree = _sp_tree(root)
    return list(tree) if tree is not None else []

def _first_run_style(shape):
    for r in shape.iter(q(A, "r")):
        t = r.find(q(A, "t"))
        if t is None or not (t.text or "").strip():
            continue
        rpr = r.find(q(A, "rPr"))
        font = size = color = None
        if rpr is not None:
            latin = rpr.find(q(A, "latin"))
            ea = rpr.find(q(A, "ea"))
            font = (latin.get("typeface") if latin is not None else None) or \
                   (ea.get("typeface") if ea is not None else None)
            if rpr.get("sz"):
                size = int(rpr.get("sz")) / 100.0
            srgb = rpr.find(f".//{q(A, 'srgbClr')}")
            if srgb is not None:
                color = srgb.get("val")
        return font, size, color
    return None, None, None

def _set_shape_paras(shape, lines, font, size, color, bold=False):
    tx = shape.find(q(P, "txBody"))
    if tx is None:
        tx = ET.SubElement(shape, q(P, "txBody"))
        ET.SubElement(tx, q(A, "bodyPr")); ET.SubElement(tx, q(A, "lstStyle"))
    for p in list(tx.findall(q(A, "p"))):
        tx.remove(p)
    for line in lines:
        m = re.match(r"^(\s*)- (.*)$", str(line))
        level = min(2, len(m.group(1)) // 2) if m else 0
        text = m.group(2) if m else str(line)
        frag = ET.fromstring(_para(text, font, size, color, bold, level=level)
                             .replace("<a:p>", f'<a:p xmlns:a="{A}">', 1))
        tx.append(frag)

def _find_shape_el(root, op):
    for sp in _shapes(root):
        if sp.tag.endswith("}nvGrpSpPr") or sp.tag.endswith("}grpSpPr"):
            continue
        if op.get("shape_name") and shape_name(sp) == op["shape_name"]:
            return sp
        if op.get("text_contains") and op["text_contains"] in shape_text(sp):
            return sp
    return None

def _title_shape(root):
    fallback = None
    for sp in _shapes(root):
        if placeholder_type(sp) in ("title", "ctrTitle"):
            return sp
        if fallback is None and shape_text(sp).strip():
            fallback = sp
    return fallback

def _body_shape(root):
    title = _title_shape(root)
    cands = [sp for sp in _shapes(root)
             if sp.tag.endswith("}sp") and sp is not title
             and placeholder_type(sp) not in ("dt", "ftr", "sldNum")]
    for sp in cands:
        if placeholder_type(sp) in ("body", "obj", "subTitle"):
            return sp
    def area(sp):
        ext = sp.find(f".//{q(A, 'ext')}")
        return int(ext.get("cx", 0)) * int(ext.get("cy", 0)) if ext is not None else 0
    return max(cands, key=area) if cands else None

def _replace_in_root(root, find, repl, regex):
    count = 0
    for para in root.iter(q(A, "p")):
        runs = para.findall(q(A, "r"))
        para_count = 0
        for run in runs:
            t = run.find(q(A, "t"))
            if t is None or not t.text:
                continue
            if regex:
                new, k = re.subn(find, repl, t.text)
            else:
                k = t.text.count(find); new = t.text.replace(find, repl)
            if k:
                t.text = new; para_count += k
        if not para_count and runs:  # match split across runs (per-paragraph)
            texts = [(r.find(q(A, "t")).text or "") if r.find(q(A, "t")) is not None
                     else "" for r in runs]
            full = "".join(texts)
            if (re.search(find, full) if regex else find in full):
                new = re.sub(find, repl, full) if regex else full.replace(find, repl)
                for i, r in enumerate(runs):
                    t = r.find(q(A, "t"))
                    if t is not None:
                        t.text = new if i == 0 else ""
                para_count += 1
        count += para_count
    return count

def _max_shape_id(root):
    ids = [int(el.get("id", 0)) for el in root.iter(q(P, "cNvPr"))]
    return max(ids) if ids else 1

def _append_shape_xml(root, xml):
    frag = ET.fromstring(xml.replace("<p:", f'<p: xmlns:p="{P}" xmlns:a="{A}" '
                                     f'xmlns:r="{R}" ', 1)
                         if False else _wrap_frag(xml))
    _sp_tree(root).append(frag)
    return frag

def _wrap_frag(xml):
    # wrap fragment with namespace decls, parse, return inner element xml via ET
    root = ET.fromstring(f'<root xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}" '
                         f'xmlns:c="{C}">{xml}</root>')
    return ET.tostring(list(root)[0], encoding="unicode")

def _chart_parts_of(parts, spart):
    out = []
    for rid, typ, tgt, _ in _parse_rels(parts, spart):
        if typ.endswith("/chart"):
            out.append(_rel_target(spart, tgt))
    return out

def _update_chart_part(parts, cpart, op, style):
    cats = [str(c) for c in op.get("categories", [])]
    series = op.get("series", [])
    root = ET.fromstring(parts[cpart])
    if not series and not cats:
        # title-only update: retitle in place, never wipe the data
        if op.get("title"):
            t_el = root.find(f".//{q(C, 'title')}//{q(A, 't')}")
            if t_el is not None:
                t_el.text = str(op["title"])
                parts[cpart] = (XML_DECL + ET.tostring(
                    root, encoding="unicode")).encode()
        return "chart title updated (data preserved)"
    sers = list(root.iter(q(C, "ser")))
    if len(sers) == len(series) and series:
        # in-place cache edit: chart type/formatting preserved
        for ser, s in zip(sers, series):
            tx_v = ser.find(f".//{q(C, 'tx')}//{q(C, 'v')}")
            if tx_v is not None and s.get("name"):
                tx_v.text = str(s["name"])
            for tag, values in (("cat", cats),
                                ("val", [float(v) for v in s.get("values", [])])):
                holder = ser.find(q(C, tag))
                if holder is None or not values:
                    continue
                cache = holder.find(f".//{q(C, 'strCache')}")
                if cache is None:
                    cache = holder.find(f".//{q(C, 'numCache')}")
                if cache is None:
                    continue
                for pt in list(cache.findall(q(C, "pt"))):
                    cache.remove(pt)
                pc = cache.find(q(C, "ptCount"))
                if pc is None:
                    pc = ET.Element(q(C, "ptCount")); cache.insert(0, pc)
                pc.set("val", str(len(values)))
                for j, v in enumerate(values):
                    pt = ET.SubElement(cache, q(C, "pt")); pt.set("idx", str(j))
                    vel = ET.SubElement(pt, q(C, "v")); vel.text = str(v)
        if op.get("title"):
            t_el = root.find(f".//{q(C, 'title')}//{q(A, 't')}")
            if t_el is not None:
                t_el.text = str(op["title"])
        parts[cpart] = (XML_DECL + ET.tostring(root, encoding="unicode")).encode()
        detail = "chart data replaced in place (type/format preserved)"
    else:
        kind = "line" if root.find(f".//{q(C, 'lineChart')}") is not None else \
            "pie" if root.find(f".//{q(C, 'pieChart')}") is not None else "column"
        chart = {"type": op.get("type", kind), "categories": cats,
                 "series": series, "title": op.get("title", "")}
        parts[cpart] = chart_xml(chart, style, "rId1").encode()
        detail = "chart rebuilt (series count changed)"
    # regenerate embedded workbook so edit-data stays consistent
    for rid, typ, tgt, _ in _parse_rels(parts, cpart):
        if typ.endswith("/package"):
            epart = _rel_target(cpart, tgt)
            if epart in parts:
                parts[epart] = _xlsx_bytes(cats, series)
    return detail

def _footer_shapes_xml(style, idx, total, size):
    W, H = size
    bf = style.get("body_font") or style.get("font")
    out = []
    if style.get("footer"):
        out.append(_shape(900 + idx, FOOTER_NAME,
                          (0.4 * EMU, H - 0.42 * EMU, W - 1.7 * EMU, 0.3 * EMU),
                          [_para(style["footer"], bf, 10, style.get("body_color"))],
                          "ftr", 11))
    if style.get("page_numbers", True):
        out.append(_shape(950 + idx, PAGENUM_NAME,
                          (W - 1.15 * EMU, H - 0.42 * EMU, 0.75 * EMU, 0.3 * EMU),
                          [_para(f"{idx} / {total}", bf, 10,
                                 style.get("body_color"), align="r")], "sldNum", 12))
    return out

def edit_stdlib(deck, spec, out, dry_run=False):
    """Edit deck by ops with pure stdlib OOXML. Untouched slide parts are
    copied byte-identical; input never overwritten; atomic save."""
    from edit_pptx import preflight, _resolve, _is_applied
    if os.path.abspath(deck) == os.path.abspath(out):
        raise ValueError("refusing to overwrite the input deck; "
                         "choose a different --out (original must survive)")
    style = spec.get("style", {})
    ops = spec.get("ops", [])
    parts = read_parts(deck)
    if "ppt/presentation.xml" not in parts:
        raise ValueError("input is not a pptx (no ppt/presentation.xml)")
    ordered = _ordered_slides(parts)
    def titles_of(order):
        return [slide_title(_slide_root(parts, p)) for p in order]
    titles_before = titles_of(ordered)
    applied = _applied_tokens(parts)
    errors, plan = preflight(ops, titles_before, applied)
    log = {"mode": "edit", "engine": "stdlib_ooxml", "input": deck,
           "input_sha256_before": sha256_file(deck),
           "slides_before": len(ordered), "titles_before": titles_before,
           "plan": plan, "preflight_errors": errors, "ops": [], "limits": []}
    if errors:
        log["status"] = "aborted_preflight"
        return log
    if dry_run:
        log["status"] = "dry_run"
        return log
    size = _slide_size(parts)
    order = list(ordered)
    order_changed = False
    for i, op in enumerate(ops, 1):
        if _is_applied(op, applied):
            log["ops"].append({"op": i, "kind": op["op"],
                               "status": "skipped_idempotent",
                               "op_id": op.get("op_id")})
            continue
        kind = op["op"]
        titles = titles_of(order)
        n = _resolve(op, titles)
        spart = order[n - 1] if n else None
        detail = ""
        if kind == "add_slide":
            at = op.get("at") if op.get("at") is not None else \
                (op["after_slide"] + 1 if op.get("after_slide") is not None
                 else len(order) + 1)
            ss = op.get("slide") or {}
            new_part, events, limits = make_slide_part(
                parts, ss, style, at, len(order) + 1)
            order.insert(at - 1, new_part); order_changed = True
            log["limits"] += limits
            detail = f"inserted at {at}: {events}"
        elif kind == "delete_slide":
            gone = order.pop(n - 1); order_changed = True
            for rid, typ, tgt, _ in _parse_rels(parts, gone):
                if typ.endswith("/notesSlide"):
                    np_ = _rel_target(gone, tgt)
                    parts.pop(np_, None); parts.pop(_rels_name(np_), None)
                    _ct_remove(parts, np_)
            parts.pop(gone, None); parts.pop(_rels_name(gone), None)
            _ct_remove(parts, gone)
            detail = f"deleted slide {n} ({titles[n-1]!r})"
        elif kind == "duplicate_slide":
            at = op.get("at") if op.get("at") is not None else n + 1
            src = order[n - 1]
            new_part = _next_part(parts, r"ppt/slides/slide(\d+)\.xml",
                                  "ppt/slides/slide{}.xml")
            parts[new_part] = parts[src]
            new_rels = []
            for rid, typ, tgt, mode in _parse_rels(parts, src):
                target = _rel_target(src, tgt)
                if typ.endswith("/chart") and target in parts:
                    # clone chart (+embedding): copies must not share data
                    cnew = _next_part(parts, r"ppt/charts/chart(\d+)\.xml",
                                      "ppt/charts/chart{}.xml")
                    parts[cnew] = parts[target]
                    crels = []
                    for crid, ctyp, ctgt, cmode in _parse_rels(parts, target):
                        ctarget = _rel_target(target, ctgt)
                        if ctyp.endswith("/package") and ctarget in parts:
                            enew = _next_part(
                                parts,
                                r"ppt/embeddings/Microsoft_Excel_Worksheet(\d+)\.xlsx",
                                "ppt/embeddings/Microsoft_Excel_Worksheet{}.xlsx")
                            parts[enew] = parts[ctarget]
                            crels.append((crid, ctyp, "../embeddings/" +
                                          os.path.basename(enew), cmode))
                        else:
                            crels.append((crid, ctyp, ctgt, cmode))
                    _write_rels(parts, cnew, crels)
                    _ct_ensure(parts, cnew, "application/vnd.openxmlformats-"
                               "officedocument.drawingml.chart+xml")
                    new_rels.append((rid, typ, "../charts/" +
                                     os.path.basename(cnew), mode))
                elif typ.endswith("/notesSlide") and target in parts:
                    nnew = _next_part(parts,
                                      r"ppt/notesSlides/notesSlide(\d+)\.xml",
                                      "ppt/notesSlides/notesSlide{}.xml")
                    parts[nnew] = parts[target]
                    nrels = [(r2, t2, ("../slides/" + os.path.basename(new_part)
                                       if t2.endswith("/slide") else g2), m2)
                             for r2, t2, g2, m2 in _parse_rels(parts, target)]
                    _write_rels(parts, nnew, nrels)
                    _ct_ensure(parts, nnew, "application/vnd.openxmlformats-"
                               "officedocument.presentationml.notesSlide+xml")
                    new_rels.append((rid, typ, "../notesSlides/" +
                                     os.path.basename(nnew), mode))
                else:
                    new_rels.append((rid, typ, tgt, mode))
            _write_rels(parts, new_part, new_rels)
            _ct_ensure(parts, new_part, "application/vnd.openxmlformats-"
                       "officedocument.presentationml.slide+xml")
            order.insert(at - 1, new_part); order_changed = True
            detail = f"duplicated slide {n} to {at} (chart/notes cloned, media shared)"
        elif kind == "move_slide":
            order.insert(op["to"] - 1, order.pop(n - 1)); order_changed = True
            detail = f"moved slide {n} -> {op['to']}"
        elif kind in ("replace_text", "set_font", "set_background"):
            targets = [spart] if spart else list(order)
            total = 0
            for tp in targets:
                root = _slide_root(parts, tp)
                changed = False
                if kind == "replace_text":
                    k = _replace_in_root(root, op["find"], op.get("replace", ""),
                                         op.get("regex"))
                    total += k; changed = k > 0
                elif kind == "set_font":
                    shapes = _shapes(root)
                    if op.get("shape_name") or op.get("text_contains"):
                        one = _find_shape_el(root, op)
                        shapes = [one] if one is not None else []
                    if op.get("title_only"):
                        t = _title_shape(root)
                        shapes = [t] if t is not None else []
                    for sp in shapes:
                        for r in sp.iter(q(A, "r")):
                            t = r.find(q(A, "t"))
                            if t is None or not (t.text or "").strip():
                                continue
                            rpr = r.find(q(A, "rPr"))
                            if rpr is None:
                                rpr = ET.Element(q(A, "rPr")); r.insert(0, rpr)
                            if op.get("size"):
                                rpr.set("sz", str(int(op["size"] * 100)))
                            if op.get("bold") is not None:
                                rpr.set("b", "1" if op["bold"] else "0")
                            if op.get("color"):
                                for old in rpr.findall(q(A, "solidFill")):
                                    rpr.remove(old)
                                fill = ET.Element(q(A, "solidFill"))
                                clr = ET.SubElement(fill, q(A, "srgbClr"))
                                clr.set("val", _hex(op["color"]))
                                rpr.insert(0, fill)
                            if op.get("font"):
                                for tag in ("latin", "ea", "cs"):
                                    el = rpr.find(q(A, tag))
                                    if el is None:
                                        el = ET.SubElement(rpr, q(A, tag))
                                    el.set("typeface", op["font"])
                            total += 1; changed = True
                else:  # set_background
                    csld = root.find(q(P, "cSld"))
                    for old in csld.findall(q(P, "bg")):
                        csld.remove(old)
                    bg = ET.fromstring(
                        f'<p:bg xmlns:p="{P}" xmlns:a="{A}"><p:bgPr><a:solidFill>'
                        f'<a:srgbClr val="{_hex(op.get("color"), "FFFFFF")}"/>'
                        f'</a:solidFill><a:effectLst/></p:bgPr></p:bg>')
                    csld.insert(0, bg); total += 1; changed = True
                if changed:  # untouched slides stay byte-identical
                    _save_slide(parts, tp, root)
            detail = {"replace_text": f"{total} replacement(s) of {op['find']!r}",
                      "set_font": f"restyled {total} run(s)",
                      "set_background": f"background set on {total} slide(s)"}[kind]
        elif kind == "set_footer" or kind == "refresh_footer":
            merged = dict(style, footer=op.get("footer", style.get("footer")),
                          page_numbers=op.get("page_numbers", True))
            for idx, tp in enumerate(order, 1):
                root = _slide_root(parts, tp)
                tree = _sp_tree(root)
                changed = False
                for sp in list(tree):
                    if shape_name(sp) in (FOOTER_NAME, PAGENUM_NAME):
                        tree.remove(sp); changed = True
                if idx > 1 or merged.get("footer_on_title"):
                    for xml in _footer_shapes_xml(merged, idx, len(order), size):
                        _append_shape_xml(root, xml); changed = True
                if changed:  # title slide stays byte-identical
                    _save_slide(parts, tp, root)
            detail = "footer/page numbers refreshed (tagged, idempotent)"
        else:
            root = _slide_root(parts, spart)
            if kind == "set_title":
                t = _title_shape(root)
                if t is None:
                    raise ValueError(f"slide {n} has no title shape")
                font, fsize, color = _first_run_style(t)
                _set_shape_paras(t, [op.get("text", "")],
                                 font or style.get("title_font"),
                                 fsize or style.get("title_size", 28),
                                 color or style.get("title_color"), bold=True)
                detail = f"title {titles[n-1]!r} -> {op.get('text')!r}"
            elif kind in ("set_bullets", "append_bullets"):
                body = _body_shape(root)
                if body is None:
                    raise ValueError(f"slide {n} has no body text frame")
                font, fsize, color = _first_run_style(body)
                lines = [str(x) for x in op.get("bullets", [])]
                if kind == "append_bullets":
                    old = [shape_text(p).strip() for p in body.iter(q(A, "p"))]
                    lines = [x for x in old if x] + lines
                _set_shape_paras(body, lines, font or style.get("body_font"),
                                 fsize or style.get("body_size", 18),
                                 color or style.get("body_color"))
                detail = f"{kind} {len(lines)} lines"
            elif kind == "set_notes":
                notes_part = None
                for rid, typ, tgt, _ in _parse_rels(parts, spart):
                    if typ.endswith("/notesSlide"):
                        notes_part = _rel_target(spart, tgt)
                text = str(op.get("notes", ""))
                if notes_part and notes_part in parts:
                    nroot = ET.fromstring(parts[notes_part])
                    body = next((sp for sp in _shapes(nroot)
                                 if placeholder_type(sp) == "body"), None)
                    if body is None:
                        body = _body_shape(nroot)
                    old = shape_text(body).strip() if body is not None else ""
                    new = (old + "\n" + text) if op.get("append") and old else text
                    if body is not None:
                        font, fsize, color = _first_run_style(body)
                        _set_shape_paras(body, new.split("\n"),
                                         font or style.get("body_font"),
                                         fsize or 12, color)
                    parts[notes_part] = (XML_DECL + ET.tostring(
                        nroot, encoding="unicode")).encode()
                    detail = f"notes set ({len(new)} chars)"
                else:
                    npart = _add_notes_part(parts, spart, text, style)
                    if npart:
                        rels = _parse_rels(parts, spart)
                        rels.append((_next_rid(rels), RT + "notesSlide",
                                     "../notesSlides/" + os.path.basename(npart),
                                     None))
                        _write_rels(parts, spart, rels)
                        detail = f"notes added ({len(text)} chars)"
                    else:
                        log["limits"].append(
                            f"slide {n}: no notes master; notes not stored")
                        detail = "notes NOT stored (no notes master; declared)"
            elif kind == "add_textbox":
                box = (op.get("left_in", 0.6) * EMU, op.get("top_in", 1.6) * EMU,
                       op.get("width_in", 6) * EMU, op.get("height_in", 0.8) * EMU)
                xml = _shape(_max_shape_id(root) + 1, op.get("name", "TextBox"),
                             box, [_para(op.get("text", ""),
                                         style.get("body_font"),
                                         op.get("size", 16),
                                         op.get("color") or style.get("body_color"))])
                _append_shape_xml(root, xml)
                detail = f"textbox added: {str(op.get('text',''))[:40]!r}"
            elif kind == "delete_shape":
                sp = _find_shape_el(root, op)
                if sp is None:
                    raise ValueError(f"slide {n}: shape not found {op}")
                _sp_tree(root).remove(sp)
                detail = f"deleted shape {shape_name(sp)!r}"
            elif kind == "move_shape":
                sp = _find_shape_el(root, op)
                if sp is None:
                    raise ValueError(f"slide {n}: shape not found {op}")
                xfrm = sp.find(f".//{q(A, 'xfrm')}")
                if xfrm is None:
                    raise ValueError(f"slide {n}: shape has no xfrm")
                off, ext = xfrm.find(q(A, "off")), xfrm.find(q(A, "ext"))
                if op.get("left_in") is not None and off is not None:
                    off.set("x", str(int(op["left_in"] * EMU)))
                if op.get("top_in") is not None and off is not None:
                    off.set("y", str(int(op["top_in"] * EMU)))
                if op.get("width_in") is not None and ext is not None:
                    ext.set("cx", str(int(op["width_in"] * EMU)))
                if op.get("height_in") is not None and ext is not None:
                    ext.set("cy", str(int(op["height_in"] * EMU)))
                detail = f"moved/resized shape {shape_name(sp)!r}"
            elif kind == "add_table":
                t = op["table"]
                rows = [r for r in [t.get("headers", [])] + t.get("rows", []) if r]
                if not rows:
                    detail = "empty table skipped"
                else:
                    top = op.get("top_in", 1.7) * EMU
                    box = (0.6 * EMU, top, size[0] - 1.2 * EMU,
                           min(0.42 * len(rows) * EMU, size[1] - top - 0.9 * EMU))
                    _append_shape_xml(root, _table_frame(
                        _max_shape_id(root) + 1, box, rows, style))
                    detail = f"native table {len(rows)}x{max(len(r) for r in rows)}"
            elif kind == "update_table":
                tables = [gf.find(f".//{q(A, 'tbl')}")
                          for gf in root.iter(q(P, "graphicFrame"))]
                tables = [t for t in tables if t is not None]
                idx = op.get("table_index", 0)
                if idx >= len(tables):
                    raise ValueError(f"slide {n} has {len(tables)} table(s)")
                trs = tables[idx].findall(q(A, "tr"))
                cells = op.get("cells") or [
                    {"row": r, "col": c, "value": v}
                    for r, row in enumerate(op.get("rows", []))
                    for c, v in enumerate(row)]
                changed = 0
                for cell in cells:
                    r, c = cell["row"], cell["col"]
                    if r >= len(trs) or c >= len(trs[r].findall(q(A, "tc"))):
                        raise ValueError(f"cell ({r},{c}) outside table")
                    tc = trs[r].findall(q(A, "tc"))[c]
                    font, fsize, color = _first_run_style(tc)
                    tx = tc.find(q(A, "txBody"))
                    for p in list(tx.findall(q(A, "p"))):
                        tx.remove(p)
                    frag = ET.fromstring(_para(
                        str(cell["value"]), font or style.get("body_font"),
                        fsize or style.get("table_size", 12), color,
                        bold=(r == 0), space_after=0).replace(
                            "<a:p>", f'<a:p xmlns:a="{A}">', 1))
                    tx.append(frag); changed += 1
                detail = f"updated {changed} table cell(s)"
            elif kind == "add_chart":
                cpart = _add_chart_part(parts, op["chart"], style)
                rels = _parse_rels(parts, spart)
                rid = _next_rid(rels)
                rels.append((rid, RT + "chart",
                             "../charts/" + os.path.basename(cpart), None))
                _write_rels(parts, spart, rels)
                top = op.get("top_in", 1.6) * EMU
                box = (0.6 * EMU, top, size[0] - 1.2 * EMU,
                       size[1] - top - 1.1 * EMU)
                _append_shape_xml(root, _chart_frame(
                    _max_shape_id(root) + 1, box, rid))
                detail = f"native {op['chart'].get('type', 'column')} chart added"
            elif kind == "update_chart":
                cparts = _chart_parts_of(parts, spart)
                idx = op.get("chart_index", 0)
                if idx >= len(cparts):
                    raise ValueError(f"slide {n} has {len(cparts)} chart(s)")
                detail = _update_chart_part(parts, cparts[idx], op, style)
                root = None  # slide XML itself untouched
            elif kind == "add_image":
                mpart = _add_image_part(parts, op["image"])
                rels = _parse_rels(parts, spart)
                rid = _next_rid(rels)
                rels.append((rid, RT + "image",
                             "../media/" + os.path.basename(mpart), None))
                _write_rels(parts, spart, rels)
                box = (op.get("left_in", 0.6) * EMU, op.get("top_in", 1.7) * EMU,
                       op.get("width_in", 6) * EMU, op.get("height_in", 3.4) * EMU)
                _append_shape_xml(root, _pic(_max_shape_id(root) + 1, box, rid,
                                             os.path.basename(op["image"])))
                detail = f"image {os.path.basename(op['image'])} added"
            else:
                raise ValueError(f"unhandled op {kind}")
            if root is not None:
                _save_slide(parts, spart, root)
        log["ops"].append({"op": i, "kind": kind, "status": "applied",
                           "op_id": op.get("op_id"), "detail": detail})
        if op.get("op_id"):
            applied.add(_op_token(op["op_id"]))
    if spec.get("refresh_footer"):
        merged = dict(style)
        for idx, tp in enumerate(order, 1):
            root = _slide_root(parts, tp)
            tree = _sp_tree(root)
            changed = False
            for sp in list(tree):
                if shape_name(sp) in (FOOTER_NAME, PAGENUM_NAME):
                    tree.remove(sp); changed = True
            if idx > 1 or merged.get("footer_on_title"):
                for xml in _footer_shapes_xml(merged, idx, len(order), size):
                    _append_shape_xml(root, xml); changed = True
            if changed:
                _save_slide(parts, tp, root)
        log["ops"].append({"kind": "refresh_footer", "status": "applied"})
    if order_changed:
        _set_sld_id_lst(parts, order)
    if applied:
        others = [t for t in re.split(r"[;\s]+", _core_keywords(parts))
                  if t and not t.startswith("edit-op")]
        # insertion order preserved (applied is a set; sort for determinism
        # only within this run's tokens, truncation declared honestly)
        tokens = sorted(t if re.fullmatch(r"[0-9a-f]{8}", t) else _op_token(t)
                        for t in applied)
        kw = "; ".join(others + ["edit-ops:" + "".join(tokens)])
        if len(kw) > 250:
            keep = max(0, (250 - len("; ".join(others)) - 12) // 8)
            tokens = tokens[-keep:] if keep else []
            kw = "; ".join(others + ["edit-ops:" + "".join(tokens)])
            log["limits"].append("op_id registry truncated to fit the "
                                 "255-char keywords limit; some ids may "
                                 "re-apply on a re-run")
        _set_core_keywords(parts, kw)
    write_pptx(parts, out)
    log.update({"status": "ok", "output": out,
                "output_sha256": sha256_file(out),
                "input_sha256_after": sha256_file(deck),
                "slides_after": len(order), "titles_after": titles_of(order)})
    log["input_preserved"] = log["input_sha256_before"] == log["input_sha256_after"]
    dump_json(log, out + ".edit.json")
    return log

# ---------------- discovery + content extraction (no-spec fallback) ----------------
def discover(inp):
    found = {"case": None, "task": None, "pptx": [], "materials": [],
             "images": [], "spec": None, "all": []}
    if inp and os.path.isfile(inp):
        inp = os.path.dirname(inp)
    if not inp or not os.path.isdir(inp):
        return found
    for root, dirs, files in os.walk(inp):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for f in sorted(files):
            path = os.path.join(root, f)
            low = f.lower()
            found["all"].append(path)
            if low == "case.json" and not found["case"]:
                found["case"] = path
            elif low in ("task.md", "task.txt", "任务.md") and not found["task"]:
                found["task"] = path
            elif low.endswith(".pptx"):
                found["pptx"].append(path)
            elif low in ("spec.json", "generate_spec.json", "edit_spec.json",
                         "slides.json"):
                found["spec"] = path
            elif low.endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp")):
                if not re.search(r"logo|icon|favicon", low):
                    found["images"].append(path)
            elif low.endswith((".md", ".txt", ".docx", ".csv", ".tsv")):
                if low not in ("readme.md", "submission.md", "skill.md"):
                    found["materials"].append(path)
    return found

def read_text_tolerant(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")

def _strip_md(text):
    text = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", text)
    text = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", text)
    return re.sub(r"(\*\*|__|[*_`])", "", text).strip()

def parse_markdown(text):
    """Markdown -> (title, subtitle, slides, images)."""
    title, subtitle, slides, images = "", "", [], []
    cur, in_fence = None, False
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        raw = lines[i].rstrip(); i += 1
        if raw.strip().startswith("```"):
            in_fence = not in_fence; continue
        if in_fence:
            continue
        for img in re.finditer(r"!\[([^\]]*)\]\(([^)]+)\)", raw):
            images.append({"alt": img.group(1), "path": img.group(2).strip()})
        h = re.match(r"^(#{1,4})\s+(.*)$", raw)
        if h:
            level, head = len(h.group(1)), _strip_md(h.group(2))
            if level == 1 and not title:
                title = head; continue
            if level <= 2:
                cur = {"layout": "title_content", "title": head, "bullets": []}
                slides.append(cur); continue
            if cur is not None:
                cur.setdefault("bullets", []).append(head); continue
            cur = {"layout": "title_content", "title": head, "bullets": []}
            slides.append(cur); continue
        if raw.strip().startswith("|") and i < len(lines) and \
                re.match(r"^\s*\|?[\s:|-]+\|?\s*$", lines[i]):
            rows = [[_strip_md(c) for c in raw.strip().strip("|").split("|")]]
            i += 1
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append([_strip_md(c) for c in
                             lines[i].strip().strip("|").split("|")]); i += 1
            tbl = {"layout": "title_only",
                   "title": (cur or {}).get("title", "数据表"),
                   "table": {"headers": rows[0], "rows": rows[1:]}}
            if cur is not None and not cur.get("bullets"):
                slides[slides.index(cur)] = tbl; cur = tbl
            else:
                slides.append(tbl); cur = tbl
            continue
        item = re.match(r"^(\s*)(?:[-*+]|\d+[.)、])\s+(.*)$", raw)
        if item:
            txt = _strip_md(item.group(2))
            if txt:
                if cur is None:
                    cur = {"layout": "title_content",
                           "title": title or "内容要点", "bullets": []}
                    slides.append(cur)
                indent = "  " if len(item.group(1)) >= 2 else ""
                cur.setdefault("bullets", []).append(indent + txt)
            continue
        txt = _strip_md(raw)
        if not txt or txt.startswith(("http://", "https://")):
            continue
        if re.match(r"(页脚|footer|字体|字号|页码|版式|模板|比例|尺寸)\s*[:：]",
                    txt, re.I):
            continue
        if cur is None and title and not subtitle and len(txt) < 120:
            subtitle = txt; continue
        if cur is not None:
            for sent in re.split(r"(?<=[。；;])\s*", txt):
                if sent.strip():
                    cur.setdefault("bullets", []).append(sent.strip())
    slides = [s for s in slides if s.get("bullets") or s.get("table")
              or s.get("title")]
    return title, subtitle, slides, images

def parse_constraints(text):
    c = {}
    m = re.search(r"(?:页脚|footer)\s*[:：]?\s*[「\"']?([^\n\"'」]{2,60})", text, re.I)
    if m:
        c["footer"] = m.group(1).strip()
    for font in ("Microsoft YaHei", "微软雅黑", "SimSun", "宋体", "SimHei",
                 "黑体", "KaiTi", "楷体", "Arial", "Calibri",
                 "Times New Roman", "思源黑体", "Noto Sans"):
        if font in text:
            c["font"] = {"微软雅黑": "Microsoft YaHei", "宋体": "SimSun",
                         "黑体": "SimHei", "楷体": "KaiTi",
                         "思源黑体": "Source Han Sans"}.get(font, font)
            break
    if re.search(r"4\s*[:：]\s*3", text):
        c["aspect"] = "4:3"
    if re.search(r"(不要|无需|不加|no)\s*(页码|page number)", text, re.I):
        c["page_numbers"] = False
    return c

def extract_docx(path):
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    return ["".join(t.text or "" for t in p.iter(q(W, "t"))).strip()
            for p in root.iter(q(W, "p"))
            if "".join(t.text or "" for t in p.iter(q(W, "t"))).strip()]

def split_long_slides(slides, max_bullets=8):
    out = []
    for s in slides:
        bullets = s.get("bullets") or []
        if len(bullets) <= max_bullets:
            out.append(s); continue
        for k in range(0, len(bullets), max_bullets):
            chunk = dict(s); chunk["bullets"] = bullets[k:k + max_bullets]
            if k:
                chunk["title"] = s.get("title", "") + "（续）"
            out.append(chunk)
    return out

def default_style(inspect_info, constraints):
    fonts = (inspect_info or {}).get("theme_fonts") or {}
    colors = (inspect_info or {}).get("theme_colors") or {}
    def hexok(v, fb):
        return v if v and re.fullmatch(r"[0-9A-Fa-f]{6}", str(v)) else fb
    font = constraints.get("font")
    return {"title_font": font or fonts.get("major") or "Microsoft YaHei",
            "body_font": font or fonts.get("minor") or "Microsoft YaHei",
            "title_color": hexok(colors.get("dk2"), "1F3864"),
            "body_color": hexok(colors.get("dk1"), "262626"),
            "accent_color": hexok(colors.get("accent1"), "2E75B6"),
            "title_size": 28, "body_size": 18, "min_size": 10,
            "table_size": 12, "footer": constraints.get("footer", ""),
            "page_numbers": constraints.get("page_numbers", True),
            "aspect": constraints.get("aspect", "16:9")}

def assemble_generate_spec(found, task_text, inspect_info, limits):
    constraints = parse_constraints(task_text)
    style = default_style(inspect_info, constraints)
    title, subtitle, slides, md_images = parse_markdown(task_text)
    for mat in found["materials"]:
        try:
            low = mat.lower()
            if low.endswith((".md", ".txt")):
                t2, _, s2, _ = parse_markdown(read_text_tolerant(mat))
                if s2:
                    slides += s2
                elif t2:
                    slides.append({"layout": "title_content", "title": t2,
                                   "bullets": []})
            elif low.endswith(".docx"):
                paras = extract_docx(mat)
                if paras:
                    if not title:
                        title, paras = paras[0], paras[1:]
                    for k in range(0, len(paras), 6):
                        slides.append({"layout": "title_content",
                                       "title": os.path.splitext(
                                           os.path.basename(mat))[0],
                                       "bullets": paras[k:k + 6]})
            elif low.endswith((".csv", ".tsv")):
                rows = [r for r in csv.reader(
                    io.StringIO(read_text_tolerant(mat)),
                    delimiter="\t" if low.endswith(".tsv") else ",") if any(r)]
                if rows:
                    slides.append({"layout": "title_only",
                                   "title": os.path.splitext(
                                       os.path.basename(mat))[0],
                                   "table": {"headers": rows[0],
                                             "rows": rows[1:13]}})
                    if len(rows) > 13:
                        limits.append(f"{os.path.basename(mat)}: table "
                                      f"truncated to 12 of {len(rows)-1} rows")
        except Exception as e:
            limits.append(f"material unreadable, skipped: "
                          f"{os.path.basename(mat)} ({type(e).__name__}: {e})")
    base_dirs = [os.path.dirname(found["task"])] if found["task"] else []
    for img in md_images:
        cand = [os.path.join(d, img["path"]) for d in base_dirs] + \
               [p for p in found["images"]
                if os.path.basename(p) == os.path.basename(img["path"])]
        path = next((c for c in cand if os.path.exists(c)), None)
        if path:
            slides.append({"layout": "title_only", "title": img["alt"] or "图",
                           "image": path, "caption": img["alt"]})
    loose = [p for p in found["images"]
             if not any(s.get("image") == p for s in slides)]
    if loose and re.search(r"图片|插图|配图|figure|image", task_text, re.I):
        for p in loose[:4]:
            slides.append({"layout": "title_only",
                           "title": os.path.splitext(os.path.basename(p))[0],
                           "image": p})
    slides = split_long_slides(slides)
    if not title:
        title = "学术汇报"
        limits.append("no title found in task/materials; generic title used")
    deck_slides = [{"layout": "title", "title": title, "subtitle": subtitle}]
    deck_slides += [s for s in slides if s.get("title") != title
                    or s.get("bullets") or s.get("table")]
    if len(deck_slides) == 1:
        deck_slides.append({"layout": "title_content", "title": "内容要点",
                            "bullets": ["任务材料未提供可抽取的正文内容，"
                                        "请在 spec.json 中补充后重跑"]})
        limits.append("no extractable body content in task/materials")
    if len(deck_slides) > 40:
        limits.append(f"slide count capped at 40 (had {len(deck_slides)})")
        deck_slides = deck_slides[:40]
    return {"style": style, "title": title, "slides": deck_slides}

def derive_edit_ops(task_text):
    """Best-effort ops from explicit task wording (no-spec fallback only)."""
    ops = []
    for m in re.finditer(
            r"(?:把|将)\s*[「『\"“]([^」』\"”]{1,80})[」』\"”]\s*"
            r"(?:改(?:为|成)|替换为|换成)\s*[「『\"“]([^」』\"”]{0,80})[」』\"”]",
            task_text):
        ops.append({"op": "replace_text", "find": m.group(1),
                    "replace": m.group(2)})
    for m in re.finditer(r"replace\s+[\"“]([^\"”]{1,80})[\"”]\s+with\s+"
                         r"[\"“]([^\"”]{0,80})[\"”]", task_text, re.I):
        ops.append({"op": "replace_text", "find": m.group(1),
                    "replace": m.group(2)})
    for m in re.finditer(r"删除(?:标题(?:为|含))?\s*[「『\"“]([^」』\"”]{1,60})"
                         r"[」』\"”]\s*(?:的)?(?:一)?页", task_text):
        ops.append({"op": "delete_slide", "title_contains": m.group(1)})
    return ops

EDIT_HINTS = re.compile(
    r"修改|编辑|改一|改成|改为|改大|改小|更新|增删|删页|增页|加页|删除|删掉|删去|替换|调整|重做|"
    r"(?:加|新增|新建|插入|补充|增加)一页|"
    r"已有|现有|原稿|原PPT|"
    r"edit|update|fix|revise|modify|replace|delete|remove|retitle|reorder|"
    r"existing\s+(?:deck|presentation|slides?)|this deck|"
    r"(?:duplicate|move|add|append|insert)\s+(?:a\s+|an\s+|one\s+)?slide", re.I)
GEN_HINTS = re.compile(
    r"生成|制作|新建|创建|做一|做份|做个|撰写|create|generate|make|build|"
    r"new deck|new presentation", re.I)
# Strong from-scratch signals only. Weak generate words (生成最终版/做一下调整/
# make the title bigger/create a revised copy) merely describe producing the
# output file, so they must not veto an edit of an existing deck; a new
# product as the object (生成一份发布会PPT/create a sales deck) still does.
STRONG_GEN_HINTS = re.compile(
    # 重新生成文件/最终版 is just producing the output; 重新生成一份PPT is
    # still caught by the 生成…PPT patterns below. 重做标题/全新配色 edit
    # part of an existing deck; only redoing the whole deck is strong.
    r"从零|从头开始|全新(?:的)?(?:PPT|演示|汇报|deck|presentation)|"
    r"重做(?:一份|一个|整个|全部|PPT|演示)|另起|重新(?:做|制作|创建)|新建(?!一页)|"
    r"另(?:做|制作|生成)一|"
    r"(?:生成|制作|创建)(?:一份|一个)(?!(?:最终|修订|修改|更新))"
    r"[^，。；,;]{0,14}?(?:PPT|演示文稿)(?!文件)|"
    r"(?:生成|制作|创建)(?!(?:一[份个]|最终|修订|修改|更新))"
    r"[^，。；,;]{0,14}?(?:PPT|演示文稿)(?!文件)|"
    r"(?:create|make|build)\s+(?:a\s+|an\s+)?(?:new\s+)?[\w-]+\s+"
    r"(?:deck|presentation)|new\s+(?:deck|presentation)|"
    r"from\s+scratch|brand[- ]new", re.I)
# Template used as an instrument (按/套用模板…) vs as the edit target.
TEMPLATE_AS_TOOL = re.compile(
    r"(?:按|用|使用|套用|基于|根据|参照)[^，。；,;]{0,8}"
    r"(?:模板|template|母版|master)|填入|填进|填充|套用", re.I)
TEMPLATE_HINTS = ("template", "模板", "master", "母版", "theme", "样式")

def decide_mode(mode_arg, spec, task_text, deck, template):
    if mode_arg in ("generate", "edit"):
        return mode_arg, "explicit --mode"
    if spec is not None:
        if spec.get("ops") is not None:
            return "edit", "spec has ops[]"
        if spec.get("slides") is not None or spec.get("title"):
            return "generate", "spec has slides[]/title"
    if deck and EDIT_HINTS.search(task_text) and \
            not STRONG_GEN_HINTS.search(task_text):
        return "edit", ("existing deck + edit wording in task "
                        "(weak generate wording = output file)")
    if GEN_HINTS.search(task_text):
        return "generate", "generate wording in task"
    if STRONG_GEN_HINTS.search(task_text):
        # e.g. 重做整个PPT/从零开始 with no weak generate word: the strong
        # from-scratch signal must not fall through to "deck -> edit"
        return "generate", "strong from-scratch wording in task"
    if deck:
        return "edit", "existing deck present, no generate wording"
    return "generate", "no existing deck"

# ---------------- pipeline ----------------
def base_result(case_id, status, summary, limits):
    return {"case_id": case_id or "unknown", "status": status,
            "mode": "not_reported", "engine": "not_reported",
            "pptx": "deck.pptx", "files": ["result.json"],
            "summary": summary,
            "method": "one-command pipeline: placeholder result -> discover "
                      "-> auto generate/edit (python-pptx or stdlib OOXML) "
                      "-> diff/audit -> contract-complete result.json",
            "slide_count": 0, "slides_before": 0, "slides_after": 0,
            "titles_before": [], "titles_after": [],
            "edit_log": {}, "generate_log": {}, "diff": {}, "audit": {},
            "evidence": [], "limits": list(limits), "warnings": [],
            "sources": [], "input_preserved": True,
            "uncertainty": "none"}

def write_result(out_dir, result, fields):
    fill_contract(result, fields)
    atomic_dump_json(result, os.path.join(out_dir, "result.json"))
    return result

def _has_pptx():
    if os.environ.get("PPT_FORCE_STDLIB"):
        return False
    try:
        import pptx  # noqa
        return True
    except Exception:
        return False

def run_pipeline(inp, out_dir, spec_override=None, mode_arg="auto",
                 deck_arg=None, template_arg=None):
    os.makedirs(out_dir, exist_ok=True)
    found = discover(inp)
    case, case_err = read_case_tolerant(found["case"])
    case_id = case.get("case_id") or "unknown"
    fields = contract_field_names(case)
    limits, warnings = [], []
    if case_err:
        limits.append(case_err)
    # placeholder FIRST: crash/timeout after this still leaves a
    # contract-complete result.json on disk.
    write_result(out_dir, base_result(
        case_id, "partial",
        "Pipeline started; if this placeholder remains, the run was "
        "interrupted before completion.",
        limits + ["interrupted before completion (placeholder)"]), fields)
    task_text = ""
    if found["task"]:
        try:
            task_text = read_text_tolerant(found["task"])
        except Exception as e:
            limits.append(f"task.md unreadable: {e}")
    else:
        limits.append("task.md not found under input")
    if not found["all"]:
        limits.append(f"input empty or missing: {inp}")
    # spec
    spec, spec_src = None, None
    spec_path = spec_override or found["spec"]
    if spec_path and os.path.exists(spec_path):
        try:
            spec = json.load(open(spec_path, encoding="utf-8-sig"))
            spec_src = os.path.basename(spec_path)
        except Exception as e:
            limits.append(f"spec unreadable ({spec_path}: {e}); "
                          "falling back to task/material extraction")
            spec = None
    if spec is not None:
        # Coerce plausible spec-shape variants that otherwise crash the
        # pipeline (no deck at all) or silently corrupt (bullets as one
        # string -> one bullet per character). Well-formed specs untouched.
        if isinstance(spec, list):
            spec = {"ops": spec} if spec and all(
                isinstance(x, dict) and "op" in x for x in spec) \
                else {"slides": spec}
        if isinstance(spec, dict):
            for key in ("ops", "slides"):
                if isinstance(spec.get(key), dict):
                    spec[key] = [spec[key]]
            if isinstance(spec.get("slides"), list):
                spec["slides"] = [
                    {"title": s} if isinstance(s, str) else s
                    for s in spec["slides"]]
                for s in spec["slides"]:
                    if isinstance(s, dict) and \
                            isinstance(s.get("bullets"), str):
                        s["bullets"] = [s["bullets"]] if s["bullets"] else []
        else:
            limits.append(f"spec is not an object ({type(spec).__name__}); "
                          "falling back to task/material extraction")
            spec = None
    # deck vs template classification
    pptxs = list(found["pptx"])
    template = template_arg or next(
        (p for p in pptxs if any(h in os.path.basename(p).lower()
                                 for h in TEMPLATE_HINTS)), None)
    deck = deck_arg or next((p for p in pptxs if p != template), None)
    if deck is None and template and spec is not None and spec.get("ops"):
        deck, template = template, None
    elif deck is None and template and spec is None and \
            EDIT_HINTS.search(task_text) and \
            not GEN_HINTS.search(task_text) and \
            not TEMPLATE_AS_TOOL.search(task_text):
        # Sole .pptx merely named like a template (…样式/模板…) but the task
        # edits it and never asks to generate: it is the deck, not a master.
        # A slides spec or 套模板 wording keeps it a template (above/below).
        deck, template = template, None
    mode, mode_reason = decide_mode(mode_arg, spec, task_text, deck, template)
    if mode == "edit" and not deck:
        limits.append("edit mode but no existing .pptx found; "
                      "generating a new deck instead")
        mode, mode_reason = "generate", "edit requested but no deck"
    if mode == "generate" and deck and not template and spec is None and \
            not GEN_HINTS.search(task_text):
        template = deck  # build on its master rather than discarding style
    # inspect existing deck/template (stdlib, evidence + style)
    inspect_info, inspect_src = None, deck if mode == "edit" else template
    if inspect_src:
        try:
            from inspect_deck import inspect as _inspect
            inspect_info = _inspect(inspect_src)
            dump_json(inspect_info, os.path.join(out_dir, "inspect.json"))
        except Exception as e:
            limits.append(f"inspect failed ({os.path.basename(inspect_src)}: "
                          f"{type(e).__name__}: {e}); file may be corrupt")
    constraints = parse_constraints(task_text)
    if spec is None:
        if mode == "generate":
            spec = assemble_generate_spec(found, task_text, inspect_info, limits)
            spec_src = "extracted_from_task_materials"
        else:
            ops = derive_edit_ops(task_text)
            spec = {"style": default_style(inspect_info, constraints),
                    "ops": ops}
            spec_src = "derived_from_task_wording"
            if not ops:
                limits.append("no edit ops could be derived from task wording "
                              "and no spec given; deck delivered unchanged "
                              "with diff proof — write spec.json ops and re-run")
    else:
        merged = default_style(inspect_info, constraints)
        merged.update(spec.get("style", {}))
        spec["style"] = merged
        # resolve relative image paths against input dir
        def fix_images(obj):
            if isinstance(obj, dict):
                for k, v in obj.items():
                    if k == "image" and isinstance(v, str) and \
                            not os.path.exists(v):
                        cand = [p for p in found["images"] + found["all"]
                                if os.path.basename(p) == os.path.basename(v)]
                        if cand:
                            obj[k] = cand[0]
                    else:
                        fix_images(v)
            elif isinstance(obj, list):
                for v in obj:
                    fix_images(v)
        fix_images(spec)
    dump_json(spec, os.path.join(out_dir, "spec_used.json"))
    out_pptx = os.path.join(out_dir, "deck.pptx")
    engine = "python_pptx" if _has_pptx() else "stdlib_ooxml"
    log, diff_r = None, {}
    input_hash_before = sha256_file(deck) if mode == "edit" and deck else None
    if mode == "generate":
        try:
            if engine == "python_pptx":
                from generate_pptx import generate as _gen
                log = _gen(spec, out_pptx, template)
            else:
                log = generate_stdlib(spec, out_pptx, template)
        except Exception as e:
            limits.append(f"primary generate failed ({type(e).__name__}: {e}); "
                          "retried with stdlib OOXML engine")
            engine = "stdlib_ooxml"
            try:
                log = generate_stdlib(spec, out_pptx, template)
            except Exception as e2:
                limits.append(f"stdlib generate on template failed ({e2}); "
                              "retried on built-in minimal master")
                log = generate_stdlib(spec, out_pptx, None)
    else:
        try:
            if engine == "python_pptx":
                from edit_pptx import edit as _edit
                log = _edit(deck, spec, out_pptx)
            else:
                log = edit_stdlib(deck, spec, out_pptx)
        except Exception as e:
            limits.append(f"primary edit failed ({type(e).__name__}: {e}); "
                          "retried with stdlib OOXML engine")
            engine = "stdlib_ooxml"
            try:
                log = edit_stdlib(deck, spec, out_pptx)
            except Exception as e2:
                # Both engines failed mid-apply (bad payload, missing
                # shape, out-of-range cell...). Deliver the input deck
                # unchanged with partial status instead of no deck at
                # all; limits tell the agent to fix the spec and re-run.
                titles_before = [s.get("title", "") for s in
                                 (inspect_info or {}).get("slides", [])]
                shutil.copyfile(deck, out_pptx)
                log = {"mode": "edit", "status": "failed_delivered_unchanged",
                       "engine": engine, "input": deck,
                       "slides_before": len(titles_before),
                       "slides_after": len(titles_before),
                       "titles_before": titles_before,
                       "titles_after": titles_before,
                       "plan": [], "preflight_errors": [], "ops": [],
                       "limits": [f"edit failed in both engines "
                                  f"({type(e2).__name__}: {e2}); deck "
                                  "delivered UNCHANGED — fix the spec "
                                  "per this error and re-run"],
                       "input_preserved": True}
        if log.get("status") == "aborted_preflight":
            limits.append("edit preflight aborted, deck delivered unchanged: "
                          + "; ".join(log.get("preflight_errors", [])))
            shutil.copyfile(deck, out_pptx)
            log["slides_after"] = log.get("slides_before", 0)
            log["titles_after"] = log.get("titles_before", [])
            log["input_preserved"] = True
        # diff evidence (untouched slides proven unchanged)
        try:
            from diff_decks import diff as _diff
            diff_r = _diff(deck, out_pptx)
            dump_json(diff_r, os.path.join(out_dir, "diff.json"))
        except Exception as e:
            limits.append(f"diff failed: {type(e).__name__}: {e}")
    limits += [x for x in log.get("limits", []) if x not in limits]
    # audit (+ auto-fix loop in generate mode only; edit must not silently
    # alter untouched slides)
    from audit_pptx import audit as _audit
    audit_r, rounds = None, 0
    for rounds in range(1, 4):
        try:
            audit_r = _audit(out_pptx, spec)
        except Exception as e:
            audit_r = {"errors": [f"audit failed: {e}"], "warnings": [],
                       "status": "errors", "slides": 0, "fonts_seen": {}}
            break
        if not audit_r["errors"] or rounds == 3 or mode != "generate":
            break
        fixed = _clean_deck(out_pptx)
        if any("overflow" in e for e in audit_r["errors"]):
            spec["style"]["body_size"] = max(12, spec["style"].get("body_size", 18) - 3)
            spec["style"]["title_size"] = max(20, spec["style"].get("title_size", 28) - 3)
            try:
                if engine == "python_pptx":
                    from generate_pptx import generate as _gen
                    log = _gen(spec, out_pptx, template)
                else:
                    log = generate_stdlib(spec, out_pptx, template)
                fixed += 1
            except Exception:
                pass
        if not fixed:
            break
    dump_json(audit_r, os.path.join(out_dir, "audit.json"))
    warnings += audit_r.get("warnings", [])
    if audit_r.get("errors"):
        limits.append("audit errors remain: " +
                      "; ".join(audit_r["errors"][:4]))
    # human-readable report, same source as result.json
    style = spec.get("style", {})
    report = ["# PPT generate/edit report", "",
              f"- Mode: {mode} ({mode_reason}; spec source: {spec_src})",
              f"- Engine: {engine}",
              f"- Input deck: {os.path.basename(deck) if deck else 'none'}; "
              f"template: {os.path.basename(template) if template else 'built-in minimal master'}",
              f"- Slides: {log.get('slides_before', 0)} -> "
              f"{audit_r.get('slides', log.get('slide_count', 0))}",
              f"- Titles after: {log.get('titles_after') or [s.get('title') for s in log.get('slides', [])]}",
              f"- Audit: errors={len(audit_r.get('errors', []))} "
              f"warnings={len(warnings)} (rounds={rounds})"]
    if mode == "edit":
        report.append(f"- Diff: unchanged={diff_r.get('unchanged_slides')} "
                      f"of {diff_r.get('slides_before')} before-slides; "
                      f"input preserved={log.get('input_preserved')}")
        report += ["", "## Ops"] + [
            f"- {o.get('kind')}: {o.get('status')} {o.get('detail', '')}"
            for o in log.get("ops", [])]
    else:
        report += ["", "## Slides"] + [
            f"- slide {s.get('slide')}: {s.get('title', '')} "
            f"({'; '.join(s.get('events', []))})" for s in log.get("slides", [])]
    if limits:
        report += ["", "## Limits"] + [f"- {x}" for x in limits]
    with open(os.path.join(out_dir, "report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(report) + "\n")
    try:
        shutil.copyfile(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     "validate_output.py"),
                        os.path.join(out_dir, "validate_output.py"))
    except Exception:
        pass
    slides_after = audit_r.get("slides", log.get("slides_after",
                                                 log.get("slide_count", 0)))
    status = "ok" if not limits and not audit_r.get("errors") else "partial"
    verb = "Generated" if mode == "generate" else "Edited"
    result = base_result(
        case_id, status,
        f"{verb} {slides_after}-slide editable deck (mode={mode}, "
        f"engine={engine}, spec={spec_src}); native text/tables/charts, "
        f"audit errors={len(audit_r.get('errors', []))}, "
        f"warnings={len(warnings)}"
        + (f", unchanged slides={diff_r.get('unchanged_slides')}/"
           f"{diff_r.get('slides_before')}, input preserved="
           f"{log.get('input_preserved')}" if mode == "edit" else "") + ".",
        limits)
    evidence = [f for f in ("inspect.json", "spec_used.json", "diff.json",
                            "audit.json", "report.md",
                            "deck.pptx.generate.json", "deck.pptx.edit.json")
                if os.path.exists(os.path.join(out_dir, f))]
    result.update({
        "mode": mode, "mode_reason": mode_reason, "engine": engine,
        "pptx": "deck.pptx",
        "files": ["deck.pptx", "result.json", "report.md", "audit.json",
                  "spec_used.json", "validate_output.py"] +
                 (["inspect.json"] if inspect_info else []) +
                 (["diff.json"] if mode == "edit" else []),
        "slide_count": slides_after,
        "slides_before": log.get("slides_before", 0),
        "slides_after": slides_after,
        "titles_before": log.get("titles_before", []),
        "titles_after": log.get("titles_after") or
                        [s.get("title", "") for s in log.get("slides", [])],
        "edit_log": log if mode == "edit" else {},
        "generate_log": log if mode == "generate" else {},
        "diff": diff_r,
        "audit": {"errors": audit_r.get("errors", []), "warnings": warnings,
                  "fonts_seen": audit_r.get("fonts_seen", {}),
                  "slides": slides_after, "autofix_rounds": rounds},
        "evidence": evidence, "warnings": warnings,
        "sources": [os.path.basename(p) for p in
                    ([found["task"]] if found["task"] else []) +
                    found["pptx"] + found["materials"]],
        "input_preserved": (sha256_file(deck) == input_hash_before
                            if mode == "edit" and deck else True),
        "style_applied": {k: style.get(k) for k in
                          ("title_font", "body_font", "title_color",
                           "body_color", "accent_color", "footer",
                           "page_numbers", "aspect")},
        "uncertainty": "; ".join(limits) if limits else "none",
    })
    write_result(out_dir, result, fields)
    return result

def _clean_deck(path):
    """Auto-fix (generate mode): remove empty/residue placeholders."""
    parts = read_parts(path)
    fixed = 0
    for name in [n for n in parts if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]:
        root = ET.fromstring(parts[name])
        tree = _sp_tree(root)
        if tree is None:
            continue
        changed = False
        for sp in list(tree):
            if not sp.tag.endswith("}sp"):
                continue
            text, ph = shape_text(sp), placeholder_type(sp)
            if ph and ph not in ("dt", "ftr", "sldNum") and \
                    (not text.strip() or placeholder_residue(text)):
                tree.remove(sp); fixed += 1; changed = True
        if changed:
            parts[name] = (XML_DECL + ET.tostring(root, encoding="unicode")).encode()
    if fixed:
        write_pptx(parts, path)
    return fixed

def emergency(out_dir, case_id, fields, error):
    os.makedirs(out_dir, exist_ok=True)
    r = base_result(case_id, "partial",
                    "Pipeline could not complete; this contract-complete "
                    "result records the exact error. No content was "
                    "fabricated.", [str(error)])
    r["uncertainty"] = str(error)
    r["pptx"] = "deck.pptx" if os.path.exists(
        os.path.join(out_dir, "deck.pptx")) else "not_reported"
    return write_result(out_dir, r, fields)

# ---------------- self-test (positive + negative, stdlib forced) ----------------
def _check_result(out_dir, fields):
    r = json.load(open(os.path.join(out_dir, "result.json"), encoding="utf-8"))
    assert r.get("case_id"), r
    for f in fields:
        assert f in r and r[f] not in (None, ""), (f, r)
    return r

def self_test():
    os.environ["PPT_FORCE_STDLIB"] = "1"
    from generate_pptx import DEMO_SPEC
    fields = ["case_id", "status", "summary", "pptx", "mode", "diff",
              "custom_field_xyz", "slide_count"]
    with tempfile.TemporaryDirectory() as d:
        # --- generate via pipeline (no python-pptx needed) ---
        inp, out = os.path.join(d, "in"), os.path.join(d, "out")
        os.makedirs(inp)
        dump_json({"case_id": "case-A",
                   "output_contract": {"required": fields}},
                  os.path.join(inp, "case.json"))
        open(os.path.join(inp, "task.md"), "w", encoding="utf-8").write(
            "# 催化剂性能研究\n作者 · 单位\n\n## 背景\n- 问题一\n- 问题二\n")
        dump_json(DEMO_SPEC, os.path.join(inp, "spec.json"))
        r = run_pipeline(inp, out)
        _check_result(out, fields)
        assert r["mode"] == "generate" and r["engine"] == "stdlib_ooxml", r
        assert r["slide_count"] == 9, r["slide_count"]
        assert r["status"] == "ok", r["limits"]
        deck = os.path.join(out, "deck.pptx")
        from inspect_deck import inspect as _inspect
        info = _inspect(deck)
        assert any(s["charts"] for s in info["slides"]), "native chart missing"
        assert any(s["tables"] for s in info["slides"]), "native table missing"
        assert any("讲稿" in s["notes"] for s in info["slides"]), "notes missing"
        chart = next(s["charts"][0] for s in info["slides"] if s["charts"])
        assert chart["series"][0]["values"] == ["71.2", "84.6"], chart
        # --- edit via pipeline: untouched slides byte-identical + diff ---
        inp2, out2 = os.path.join(d, "in2"), os.path.join(d, "out2")
        os.makedirs(inp2)
        shutil.copyfile(deck, os.path.join(inp2, "原稿.pptx"))
        dump_json({"case_id": "case-B",
                   "output_contract": {"properties": {f: {} for f in fields}}},
                  os.path.join(inp2, "case.json"))
        open(os.path.join(inp2, "task.md"), "w", encoding="utf-8").write(
            "修改已有PPT：替换术语、更新图表与表格、插入讨论页。\n")
        edit_spec = {"style": DEMO_SPEC["style"], "ops": [
            {"op_id": "fix", "op": "replace_text", "title_contains": "背景与问题",
             "find": "催化剂", "replace": "新型催化剂"},
            {"op_id": "retitle", "op": "set_title", "title_contains": "结论",
             "text": "结论与展望"},
            {"op_id": "add", "op": "add_slide", "after_slide": 2,
             "slide": {"layout": "title_content", "title": "讨论",
                       "bullets": ["局限：样本量小"], "notes": "讨论备注"}},
            {"op_id": "tbl", "op": "update_table", "title_contains": "指标汇总",
             "cells": [{"row": 1, "col": 2, "value": "86.0"}]},
            {"op_id": "cht", "op": "update_chart", "title_contains": "产率对比",
             "categories": ["对照组", "实验组"],
             "series": [{"name": "产率", "values": [71.2, 86.0]}],
             "title": "产率 %（更新）"},
            {"op_id": "foot", "op": "set_footer",
             "footer": "北京化工大学 · 学术汇报（更新）", "page_numbers": True},
        ]}
        dump_json(edit_spec, os.path.join(inp2, "spec.json"))
        before_hash = sha256_file(os.path.join(inp2, "原稿.pptx"))
        before_parts = read_parts(os.path.join(inp2, "原稿.pptx"))
        r2 = run_pipeline(inp2, out2)
        _check_result(out2, fields)
        assert r2["mode"] == "edit" and r2["input_preserved"], r2["limits"]
        assert sha256_file(os.path.join(inp2, "原稿.pptx")) == before_hash
        assert r2["slides_after"] == r2["slides_before"] + 1, r2
        assert "结论与展望" in r2["titles_after"] and "讨论" in r2["titles_after"]
        # targeted replace: title slide still says 催化剂 (not 新型) in its part
        after_parts = read_parts(os.path.join(out2, "deck.pptx"))
        untouched = [p for p in before_parts
                     if re.fullmatch(r"ppt/slides/slide\d+\.xml", p)
                     and before_parts[p] == after_parts.get(p)]
        assert untouched, "no slide part stayed byte-identical"
        assert r2["diff"]["unchanged_slides"] >= 1, r2["diff"]
        info2 = _inspect(os.path.join(out2, "deck.pptx"))
        chart2 = next(s["charts"][0] for s in info2["slides"] if s["charts"])
        assert chart2["series"][0]["values"] == ["71.2", "86.0"], chart2
        # idempotent re-run of same ops on output: all skipped
        log3 = edit_stdlib(os.path.join(out2, "deck.pptx"), edit_spec,
                           os.path.join(d, "again.pptx"))
        assert all(o["status"] == "skipped_idempotent" for o in log3["ops"]), log3
        assert log3["slides_after"] == r2["slides_after"]
        # --- negative: targeted op with bad title must NOT go global ---
        bad = edit_stdlib(deck, {"ops": [
            {"op": "replace_text", "title_contains": "不存在的标题",
             "find": "催化剂", "replace": "X"}]}, os.path.join(d, "bad.pptx"))
        assert bad["status"] == "aborted_preflight", bad
        assert not os.path.exists(os.path.join(d, "bad.pptx"))
        # after_slide=0 inserts at front
        front = edit_stdlib(deck, {"style": DEMO_SPEC["style"], "ops": [
            {"op": "add_slide", "after_slide": 0,
             "slide": {"layout": "title_content", "title": "前置页",
                       "bullets": ["x"]}}]}, os.path.join(d, "front.pptx"))
        assert front["titles_after"][0] == "前置页", front["titles_after"]
        # duplicate then update chart on copy only: original chart unchanged
        dup = edit_stdlib(deck, {"style": DEMO_SPEC["style"], "ops": [
            {"op": "duplicate_slide", "title_contains": "产率对比"},
            {"op": "update_chart", "slide": 7,
             "categories": ["对照组", "实验组"],
             "series": [{"name": "产率", "values": [1.0, 2.0]}]}]},
            os.path.join(d, "dup.pptx"))
        assert dup["status"] == "ok", dup
        dinfo = _inspect(os.path.join(d, "dup.pptx"))
        vals = [s["charts"][0]["series"][0]["values"]
                for s in dinfo["slides"] if s["charts"]]
        assert ["71.2", "84.6"] in vals and ["1.0", "2.0"] in vals, vals
        # --- negative inputs: contract-complete result, exit-0 semantics ---
        for name, setup in (
                ("empty", lambda p: os.makedirs(p)),
                ("badcase", lambda p: (os.makedirs(p), open(
                    os.path.join(p, "case.json"), "w").write(
                        '{"case_id": "case-C", broken'))),
                ("corruptdeck", lambda p: (os.makedirs(p),
                    dump_json({"case_id": "case-D", "output_contract":
                               {"fields": fields}}, os.path.join(p, "case.json")),
                    open(os.path.join(p, "task.md"), "w").write("修改已有PPT\n"),
                    open(os.path.join(p, "deck.pptx"), "wb").write(b"junk")))):
            ip, op_ = os.path.join(d, name + "_in"), os.path.join(d, name + "_out")
            setup(ip)
            try:
                rr = run_pipeline(ip, op_)
            except Exception as e:  # main() would emergency(); mirror it
                rr = emergency(op_, "unknown", fields, e)
            # empty/bad-case inputs carry no readable contract, so only
            # case_id+status are checkable there; corrupt-deck has fields
            got = _check_result(op_, fields if name == "corruptdeck"
                                else ["case_id", "status"])
            assert got["status"] in ("partial", "failed", "ok"), got
            if name == "badcase":
                assert got["case_id"] == "case-C", got
        # no-spec generate from task.md only
        inp3, out3 = os.path.join(d, "in3"), os.path.join(d, "out3")
        os.makedirs(inp3)
        dump_json({"case_id": "case-E", "output_contract": {"fields": fields}},
                  os.path.join(inp3, "case.json"))
        open(os.path.join(inp3, "task.md"), "w", encoding="utf-8").write(
            "# 生成学术汇报\n\n## 方法\n- 步骤一\n- 步骤二\n\n## 结果\n- 指标提升\n")
        r3 = run_pipeline(inp3, out3)
        _check_result(out3, fields)
        assert r3["mode"] == "generate" and r3["slide_count"] >= 3, r3
        # --- mode decision: weak generate wording must not veto an edit ---
        for text, want in (
                ("请修改已有PPT，做一下调整，生成最终版", "edit"),
                ("基于提供的PPT制作修订版，更新数据", "edit"),
                ("Edit the deck and make the title bigger, "
                 "create a revised copy", "edit"),
                ("Add a slide and create a chart in the existing deck",
                 "edit"),
                ("用模板生成一份新的PPT，修改配色", "generate"),
                ("从零生成一份全新PPT，参考已有材料修改结构", "generate"),
                ("参考这份PPT，增加市场分析章节，生成Q4汇报", "generate"),
                ("create a sales deck and add a pricing slide", "generate"),
                ("根据大纲生成学术汇报PPT", "generate")):
            got, _ = decide_mode("auto", None, text, "deck.pptx", None)
            assert got == want, (text, got, want)
        # sole template-named .pptx + pure edit task (no spec) = the deck
        inp4, out4 = os.path.join(d, "in4"), os.path.join(d, "out4")
        os.makedirs(inp4)
        shutil.copyfile(deck, os.path.join(inp4, "汇报模板.pptx"))
        dump_json({"case_id": "case-F", "output_contract": {"fields": fields}},
                  os.path.join(inp4, "case.json"))
        open(os.path.join(inp4, "task.md"), "w", encoding="utf-8").write(
            "修改已有PPT：把「催化剂」改为「新型催化剂」。\n")
        r4 = run_pipeline(inp4, out4)
        _check_result(out4, fields)
        assert r4["mode"] == "edit" and r4["input_preserved"], r4["limits"]
        assert r4["slides_after"] == r4["slides_before"] == 9, r4
        # --- spec-variant robustness: type variants apply, op failures
        # deliver the deck unchanged (partial) instead of no deck at all ---
        for text, want in (("给这份PPT加一页结论，生成最终版", "edit"),
                           ("把结论页删掉，重新生成文件", "edit"),
                           ("重做整个PPT，更新数据", "generate"),
                           ("参考模板新建一份汇报，插入一页议程", "generate")):
            got, _ = decide_mode("auto", None, text, "deck.pptx", None)
            assert got == want, (text, got, want)
        inp5, out5 = os.path.join(d, "in5"), os.path.join(d, "out5")
        os.makedirs(inp5)
        shutil.copyfile(deck, os.path.join(inp5, "deck.pptx"))
        dump_json({"case_id": "case-G",
                   "output_contract": {"fields": fields}},
                  os.path.join(inp5, "case.json"))
        open(os.path.join(inp5, "task.md"), "w", encoding="utf-8").write(
            "修改已有PPT\n")
        dump_json({"ops": [
            {"op_id": "v1", "op": "add_slide", "after_slide": "1",
             "slide": {"title": "变体页", "bullets": "一条要点"}},
            {"op_id": "v2", "op": "set_bullets", "title_contains": " 结论 ",
             "bullets": "只有一条要点"}]},
            os.path.join(inp5, "spec.json"))
        r5 = run_pipeline(inp5, out5)
        _check_result(out5, fields)
        assert r5["status"] == "ok" and r5["slides_after"] == 10, r5["limits"]
        assert "变体页" in r5["titles_after"], r5["titles_after"]
        out6 = os.path.join(d, "out6")
        dump_json({"ops": [{"op_id": "bad", "op": "delete_shape",
                            "title_contains": "结论",
                            "shape_name": "不存在的形状"}]},
                  os.path.join(inp5, "spec.json"))
        r6 = run_pipeline(inp5, out6)
        _check_result(out6, fields)
        assert r6["status"] == "partial" and r6["slide_count"] == 9, r6
        assert os.path.exists(os.path.join(out6, "deck.pptx")), r6
        assert any("UNCHANGED" in x for x in r6["limits"]), r6["limits"]
    print("self-test OK (pipeline stdlib: generate 9 slides native chart/"
          "table/notes, edit targeted+diff+byte-identical untouched+"
          "idempotent, bad-target preflight abort, after_slide=0, "
          "duplicate-chart isolation, empty/bad-case/corrupt-deck contract-"
          "complete, no-spec extraction)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", nargs="?", default="run")
    ap.add_argument("--input", default="/input")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--spec")
    ap.add_argument("--mode", default="auto",
                    choices=("auto", "generate", "edit"))
    ap.add_argument("--deck")
    ap.add_argument("--template")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test or a.cmd == "self-test":
        return self_test()
    # discover case_id/fields up-front so even emergency is addressed right
    found = discover(a.input)
    case, _ = read_case_tolerant(found["case"])
    case_id = case.get("case_id") or "unknown"
    fields = contract_field_names(case)
    try:
        result = run_pipeline(a.input, a.output, a.spec, a.mode,
                              a.deck, a.template)
    except Exception as e:
        result = emergency(a.output, case_id, fields,
                           f"{type(e).__name__}: {e}")
    print(json.dumps({"status": result["status"], "mode": result.get("mode"),
                      "engine": result.get("engine"),
                      "slide_count": result.get("slide_count"),
                      "pptx": result.get("pptx"),
                      "limits": result.get("limits", [])},
                     ensure_ascii=False, indent=2))
    return 0  # result.json exists: never derail the agent with exit != 0

if __name__ == "__main__":
    raise SystemExit(main())
