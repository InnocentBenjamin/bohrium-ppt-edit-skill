#!/usr/bin/env python3
"""Edit an existing .pptx by an explicit ops list (python-pptx), preserving
untouched slides and the deck's own master/style.

Spec: {style:{...for new slides/footer}, refresh_footer:bool,
       ops:[{op_id?, op, ...}, ...]}
Ops (slide target = 1-based number at the moment the op runs, or
{"title_contains": "..."} / title_contains field — prefer titles, numbers
shift after insert/delete):
  add_slide {at|after_slide, slide:{...generate slide spec...}}
  delete_slide | duplicate_slide {at} | move_slide {from,to}
  replace_text {find, replace, slide?, regex?}   (run formatting preserved)
  set_title {slide, text} | set_bullets {slide, bullets}
  append_bullets {slide, bullets} | set_notes {slide, notes, append?}
  add_textbox {slide, text, left_in, top_in, width_in, height_in, size, color}
  delete_shape {slide, shape_name|text_contains}
  move_shape {slide, shape_name|text_contains, left_in, top_in, width_in, height_in}
  set_font {slide?, shape_name|text_contains|title_only, font, size, color, bold}
  add_table {slide, table} | update_table {slide, table_index, cells:[{row,col,value}] | rows}
  add_chart {slide, chart} | update_chart {slide, chart_index, categories, series, title}
  add_image {slide, image, caption?} | set_background {slide?, color}
  set_footer {footer, page_numbers}  (tagged shapes replaced, never stacked)

Safety/reliability:
- Input is NEVER overwritten (--out == input is refused); input sha256 is
  recorded before/after in the log.
- Preflight simulates slide count/titles and validates every op target and
  payload BEFORE mutating; any error aborts with nothing written.
- Save is atomic (temp file + rename); a failing op leaves no partial deck.
- op_id idempotence: applied ids are stored (8-char hashes, 255-char
  keywords limit) in core-properties keywords; re-running the same spec on the output skips them, so a
  repeated run is stable instead of duplicating slides.
- --dry-run prints the validated plan and writes nothing.
Writes <out>.edit.json (before/after titles, per-op log, hashes, limits).
Usage: edit_pptx.py --deck in.pptx --spec edit.json --out out.pptx [--dry-run]
       | --self-test. python-pptx missing -> pure stdlib OOXML engine
(run_pipeline.edit_stdlib), same ops/log; never exit-2-and-give-up."""
import argparse, copy, json, os, re, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (add_chart_shape, add_table_shape, build_slide, chart_data,
                     dump_json, fill_text_frame, notes_text_frame,
                     refresh_footer, rgb, set_run, sha256_file)

KNOWN_OPS = {"add_slide", "delete_slide", "duplicate_slide", "move_slide",
             "replace_text", "set_title", "set_bullets", "append_bullets",
             "set_notes", "add_textbox", "delete_shape", "move_shape",
             "set_font", "add_table", "update_table", "add_chart",
             "update_chart", "add_image", "set_background", "set_footer"}

def _title(slide):
    t = slide.shapes.title
    return t.text.strip() if t is not None else ""

def _op_token(op_id):
    # core-properties keywords cap at 255 chars: store 8-char hashes of
    # op_ids, concatenated ("edit-ops:<h8><h8>..."), ~30 ops per deck.
    import hashlib
    return hashlib.sha256(str(op_id).encode()).hexdigest()[:8]

def _applied_ids(prs):
    """Set of applied op tokens (hashes) + any legacy plain op_ids."""
    kw = prs.core_properties.keywords or ""
    out = set(re.findall(r"edit-op:([A-Za-z0-9_.\-]+)", kw))
    m = re.search(r"edit-ops:([0-9a-f]+)", kw)
    if m:
        blob = m.group(1)
        out |= {blob[i:i + 8] for i in range(0, len(blob) - 7, 8)}
    return out

def _is_applied(op, applied):
    oid = op.get("op_id")
    return bool(oid) and (oid in applied or _op_token(oid) in applied)

def _resolve(op, titles):
    """1-based slide number for op target, or None if unresolvable."""
    target = op.get("slide", op.get("from"))
    needle = op.get("title_contains")
    if isinstance(target, dict):
        needle = target.get("title_contains", needle)
        target = None
    if needle:
        needle = str(needle).strip()
        hits = [i + 1 for i, t in enumerate(titles) if needle in t]
        if len(hits) != 1:  # exact miss/ambiguity: unique case-fold match
            low = needle.casefold()
            folded = [i + 1 for i, t in enumerate(titles)
                      if low in t.casefold()]
            if len(folded) == 1:
                return folded[0]
        return hits[0] if len(hits) == 1 else None
    if isinstance(target, int) and not isinstance(target, bool) \
            and 1 <= target <= len(titles):
        return target
    return None

def _as_int(v):
    """int for numeric strings / integral floats (spec type variants)."""
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and re.fullmatch(r"[+-]?\d+", v.strip()):
        return int(v.strip())
    return None

def _normalize_op(op):
    """Coerce plausible spec type variants in place; return error or None.

    Only rewrites values that would otherwise crash preflight/apply or
    silently corrupt (bullets as one string -> one bullet per character):
    numeric-string slide/at/to, bullets/notes as str/list, non-str text.
    Correctly typed ops are untouched."""
    if not isinstance(op, dict):
        return f"op is not an object: {op!r}"
    for k in ("slide", "from", "at", "after_slide", "to",
              "table_index", "chart_index"):
        if k in op and not isinstance(op[k], dict):
            coerced = _as_int(op[k])
            if coerced is not None:
                op[k] = coerced
    if isinstance(op.get("title_contains"), str):
        op["title_contains"] = op["title_contains"].strip()
    if isinstance(op.get("bullets"), str):
        op["bullets"] = [op["bullets"]] if op["bullets"] else []
    if isinstance(op.get("notes"), (list, tuple)):
        op["notes"] = "\n".join(str(x) for x in op["notes"])
    for k in ("find", "replace", "text"):
        if op.get(k) is not None and not isinstance(op[k], str):
            op[k] = str(op[k])
    for cell in op.get("cells") if isinstance(op.get("cells"), list) else []:
        if isinstance(cell, dict):
            for k in ("row", "col"):
                coerced = _as_int(cell.get(k))
                if coerced is not None:
                    cell[k] = coerced
    slide_spec = op.get("slide")
    if op.get("op") == "add_slide":
        if isinstance(slide_spec, str):
            op["slide"] = slide_spec = {"title": slide_spec}
        if isinstance(slide_spec, dict) and \
                isinstance(slide_spec.get("bullets"), str):
            slide_spec["bullets"] = [slide_spec["bullets"]]
    return None

# Required payload per op: missing payload used to crash mid-apply (no deck
# delivered at all) or silently blank title/bullets/notes. Preflight now
# aborts with a clear error instead; explicit empty values stay allowed.
_REQUIRED = {"add_table": "table", "add_chart": "chart",
             "set_background": "color", "set_title": "text",
             "set_bullets": "bullets", "append_bullets": "bullets",
             "set_notes": "notes", "add_textbox": "text"}

def preflight(ops, titles, applied):
    """Simulate titles/count; return (errors, plan). No mutation."""
    errors, plan, sim = [], [], list(titles)
    for i, op in enumerate(ops, 1):
        norm_err = _normalize_op(op)
        kind = op.get("op") if isinstance(op, dict) else None
        label = f"op{i} {kind}"
        if norm_err:
            errors.append(f"{label}: {norm_err}")
            continue
        if kind not in KNOWN_OPS:
            errors.append(f"{label}: unknown op")
            continue
        if kind in _REQUIRED and op.get(_REQUIRED[kind]) is None:
            errors.append(f"{label}: missing required "
                          f"{_REQUIRED[kind]!r} payload")
            continue
        if kind in ("add_table", "add_chart") and not isinstance(
                op.get(_REQUIRED[kind]), dict):
            errors.append(f"{label}: {_REQUIRED[kind]!r} must be an object")
            continue
        if kind == "update_table" and not op.get("cells") \
                and not op.get("rows"):
            errors.append(f"{label}: missing required 'cells'/'rows' payload")
            continue
        if kind == "update_chart" and not op.get("series") \
                and not op.get("categories") and not op.get("title"):
            errors.append(f"{label}: missing required "
                          f"'series'/'categories'/'title' payload")
            continue
        if kind in ("delete_shape", "move_shape") \
                and not op.get("shape_name") and not op.get("text_contains"):
            errors.append(f"{label}: missing required "
                          f"'shape_name'/'text_contains' payload")
            continue
        if _is_applied(op, applied):
            plan.append(f"{label}: SKIP (op_id already applied)")
            continue
        needs_slide = kind not in ("add_slide", "replace_text",
                                   "set_font", "set_background", "set_footer")
        n = _resolve(op, sim) if (needs_slide or op.get("slide")
                                  or op.get("title_contains")) else None
        targeted = bool(op.get("title_contains")) or \
            (op.get("slide") is not None and kind != "add_slide")
        if (needs_slide or targeted) and n is None:
            # CRITICAL: a targeted replace_text/set_font/set_background whose
            # title_contains misses must abort, never fall back to all slides
            errors.append(f"{label}: slide target unresolvable "
                          f"(deck has {len(sim)} slides, titles={sim})")
            continue
        if kind == "add_slide":
            at = op.get("at") if op.get("at") is not None else \
                (op["after_slide"] + 1 if op.get("after_slide") is not None
                 else len(sim) + 1)
            if not 1 <= at <= len(sim) + 1:
                errors.append(f"{label}: at={at} out of range")
                continue
            sim.insert(at - 1, (op.get("slide") or {}).get("title", ""))
        elif kind == "delete_slide":
            if len(sim) <= 1:
                errors.append(f"{label}: refusing to delete the only slide")
                continue
            sim.pop(n - 1)
        elif kind == "duplicate_slide":
            at = op.get("at") if op.get("at") is not None else n + 1
            if not 1 <= at <= len(sim) + 1:
                errors.append(f"{label}: at={at} out of range")
                continue
            sim.insert(at - 1, sim[n - 1])
        elif kind == "move_slide":
            to = op.get("to")
            if not (isinstance(to, int) and 1 <= to <= len(sim)):
                errors.append(f"{label}: to={to} out of range")
                continue
            sim.insert(to - 1, sim.pop(n - 1))
        elif kind == "set_title":
            sim[n - 1] = op.get("text", "")
        elif kind == "replace_text":
            if not op.get("find"):
                errors.append(f"{label}: find is empty")
                continue
            if op.get("regex"):
                try:
                    rx = re.compile(op["find"])
                except re.error as e:
                    errors.append(f"{label}: invalid regex: {e}")
                    continue
                sub = lambda t: rx.sub(op.get("replace", ""), t)
            else:
                sub = lambda t: t.replace(op["find"], op.get("replace", ""))
            # simulate only where the op actually applies: a targeted
            # replace must not rename other slides in the simulation
            if n:
                sim[n - 1] = sub(sim[n - 1])
            else:
                sim = [sub(t) for t in sim]
        slide_spec = op.get("slide") if isinstance(op.get("slide"), dict) else {}
        # add_slide carries its slide spec under "slide"; a dict target
        # {"title_contains":...} has no chart/image keys, so this is safe.
        c = op.get("chart") or slide_spec.get("chart")
        if c:
            cats = c.get("categories", [])
            for s in c.get("series", []):
                if cats and len(s.get("values", [])) != len(cats):
                    errors.append(f"{label}: series {s.get('name')!r} has "
                                  f"{len(s.get('values', []))} values for "
                                  f"{len(cats)} categories")
        img = op.get("image") or slide_spec.get("image")
        if img and not os.path.exists(img):
            errors.append(f"{label}: image not found: {img}")
        plan.append(f"{label}" + (f" -> slide {n}" if n else ""))
    return errors, plan

def _move_slide(prs, from_idx, to_idx):
    """Move slide (0-based) to final position to_idx (0-based)."""
    lst = prs.slides._sldIdLst
    el = lst[from_idx]
    del lst[from_idx]
    lst.insert(to_idx, el)

def _duplicate_slide(prs, idx):
    source = prs.slides[idx]
    blank = prs.slides.add_slide(source.slide_layout)
    for shape in list(blank.shapes):
        shape._element.getparent().remove(shape._element)
    for shape in source.shapes:
        blank.shapes._spTree.insert_element_before(
            copy.deepcopy(shape._element), "p:extLst")
    rid_map = {}
    for rid, rel in source.part.rels.items():
        if "slideLayout" in rel.reltype or "notesSlide" in rel.reltype:
            continue
        rid_map[rid] = blank.part.relate_to(rel.target_part, rel.reltype)
    for el in blank._element.iter():
        for attr, val in list(el.attrib.items()):
            if val in rid_map:
                el.set(attr, rid_map[val])
    if source.has_notes_slide:
        src_tf, dst_tf = notes_text_frame(source), notes_text_frame(blank)
        if src_tf is not None and dst_tf is not None and src_tf.text.strip():
            dst_tf.text = src_tf.text
    return blank

def _find_shape(slide, op):
    for shape in slide.shapes:
        if op.get("shape_name") and shape.name == op["shape_name"]:
            return shape
        if op.get("text_contains") and shape.has_text_frame and \
                op["text_contains"] in shape.text_frame.text:
            return shape
    return None

def _existing_run_style(tf):
    for para in tf.paragraphs:
        for run in para.runs:
            if run.text.strip():
                color = None
                try:
                    if run.font.color and run.font.color.rgb:
                        color = str(run.font.color.rgb)
                except Exception:
                    pass
                return (run.font.name,
                        run.font.size.pt if run.font.size else None, color)
    return None, None, None

def _body_frame(slide):
    cands = [p for p in slide.placeholders
             if p.placeholder_format.type not in (1, 3, 4) and p.has_text_frame]
    if cands:
        return cands[0]
    frames = [s for s in slide.shapes if s.has_text_frame
              and s != slide.shapes.title]
    return max(frames, key=lambda s: s.width * s.height) if frames else None

def _replace_in_frame(tf, find, repl, regex):
    count = 0
    for para in tf.paragraphs:
        para_count = 0
        for run in para.runs:
            if regex:
                new, k = re.subn(find, repl, run.text)
            else:
                k = run.text.count(find)
                new = run.text.replace(find, repl)
            if k:
                run.text, para_count = new, para_count + k
        if not para_count and para.runs:  # match split across runs
            full = "".join(r.text for r in para.runs)
            if (re.search(find, full) if regex else find in full):
                para.runs[0].text = (re.sub(find, repl, full) if regex
                                     else full.replace(find, repl))
                for r in para.runs[1:]:
                    r.text = ""
                para_count += 1
        count += para_count
    return count

def apply_op(prs, op, style):
    """Apply one op; return detail string. Raises on failure (caller aborts,
    nothing is saved)."""
    from pptx.util import Inches
    kind = op["op"]
    titles = [_title(s) for s in prs.slides]
    n = _resolve(op, titles)
    slide = prs.slides[n - 1] if n else None
    if kind == "add_slide":
        at = op.get("at") if op.get("at") is not None else \
            (op["after_slide"] + 1 if op.get("after_slide") is not None
             else len(prs.slides) + 1)
        new, events, limits = build_slide(prs, op.get("slide") or {}, style, at)
        _move_slide(prs, len(prs.slides) - 1, at - 1)
        return f"inserted at {at}: {events}" + (f" limits={limits}" if limits else "")
    if kind == "delete_slide":
        r_id = prs.slides._sldIdLst[n - 1].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[n - 1]
        return f"deleted slide {n} ({titles[n-1]!r})"
    if kind == "duplicate_slide":
        at = op.get("at") if op.get("at") is not None else n + 1
        _duplicate_slide(prs, n - 1)
        _move_slide(prs, len(prs.slides) - 1, at - 1)
        return (f"duplicated slide {n} to {at} "
                "(image/chart parts shared with source)")
    if kind == "move_slide":
        _move_slide(prs, n - 1, op["to"] - 1)
        return f"moved slide {n} -> {op['to']}"
    if kind == "replace_text":
        targets = [slide] if slide else list(prs.slides)
        total = 0
        for s in targets:
            for shape in s.shapes:
                if shape.has_text_frame:
                    total += _replace_in_frame(shape.text_frame, op["find"],
                                               op.get("replace", ""),
                                               op.get("regex"))
                if shape.has_table:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            total += _replace_in_frame(
                                cell.text_frame, op["find"],
                                op.get("replace", ""), op.get("regex"))
        return f"{total} replacement(s) of {op['find']!r}"
    if kind == "set_title":
        if slide.shapes.title is None:
            raise ValueError(f"slide {n} has no title placeholder")
        tf = slide.shapes.title.text_frame
        font, size, color = _existing_run_style(tf)
        fill_text_frame(tf, [op.get("text", "")],
                        font or style.get("title_font"), size or 28,
                        color or style.get("title_color"),
                        (slide.shapes.title.left, slide.shapes.title.top,
                         slide.shapes.title.width, slide.shapes.title.height),
                        18, bold_first=True)
        return f"title {titles[n-1]!r} -> {op.get('text')!r}"
    if kind in ("set_bullets", "append_bullets"):
        ph = _body_frame(slide)
        if ph is None:
            raise ValueError(f"slide {n} has no body text frame")
        font, size, color = _existing_run_style(ph.text_frame)
        lines = [str(x) for x in op.get("bullets", [])]
        if kind == "append_bullets":
            lines = [p.text for p in ph.text_frame.paragraphs if p.text] + lines
        events = fill_text_frame(
            ph.text_frame, lines, font or style.get("body_font"),
            size or style.get("body_size", 18), color or style.get("body_color"),
            (ph.left, ph.top, ph.width, ph.height), style.get("min_size", 10))
        return f"{kind} {len(lines)} lines {events}"
    if kind == "set_notes":
        tf = notes_text_frame(slide)
        if tf is None:
            raise ValueError(f"slide {n} has no notes placeholder")
        text = op.get("notes", "")
        tf.text = (tf.text + "\n" + text) if op.get("append") and tf.text else text
        return f"notes set ({len(tf.text)} chars)"
    if kind == "add_textbox":
        tx = slide.shapes.add_textbox(
            Inches(op.get("left_in", 0.6)), Inches(op.get("top_in", 1.6)),
            Inches(op.get("width_in", 6)), Inches(op.get("height_in", 0.8)))
        if op.get("name"):
            tx.name = op["name"]
        fill_text_frame(tx.text_frame, [op.get("text", "")],
                        style.get("body_font"), op.get("size", 16),
                        op.get("color") or style.get("body_color"),
                        (tx.left, tx.top, tx.width, tx.height), 10)
        return f"textbox added: {op.get('text','')[:40]!r}"
    if kind == "delete_shape":
        shape = _find_shape(slide, op)
        if shape is None:
            raise ValueError(f"slide {n}: shape not found {op}")
        shape._element.getparent().remove(shape._element)
        return f"deleted shape {shape.name!r}"
    if kind == "move_shape":
        shape = _find_shape(slide, op)
        if shape is None:
            raise ValueError(f"slide {n}: shape not found {op}")
        for field, attr in (("left_in", "left"), ("top_in", "top"),
                            ("width_in", "width"), ("height_in", "height")):
            if op.get(field) is not None:
                setattr(shape, attr, Inches(op[field]))
        return f"moved/resized shape {shape.name!r}"
    if kind == "set_font":
        targets = [slide] if slide else list(prs.slides)
        changed = 0
        for s in targets:
            shapes = list(s.shapes)
            if op.get("shape_name") or op.get("text_contains"):
                one = _find_shape(s, op)
                shapes = [one] if one else []
            if op.get("title_only"):
                shapes = [s.shapes.title] if s.shapes.title else []
            for shape in shapes:
                frames = [shape.text_frame] if shape.has_text_frame else []
                if shape.has_table:
                    frames += [c.text_frame for r in shape.table.rows
                               for c in r.cells]
                for tf in frames:
                    for para in tf.paragraphs:
                        for run in para.runs:
                            if run.text.strip():
                                set_run(run, op.get("font"), op.get("size"),
                                        op.get("color"), bold=op.get("bold"))
                                changed += 1
        return f"restyled {changed} run(s)"
    if kind == "add_table":
        return add_table_shape(slide, prs, op["table"], style,
                               top_in=op.get("top_in", 1.7)) or "empty table skipped"
    if kind == "update_table":
        tables = [s.table for s in slide.shapes if s.has_table]
        idx = op.get("table_index", 0)
        if idx >= len(tables):
            raise ValueError(f"slide {n} has {len(tables)} table(s)")
        table, changed = tables[idx], 0
        cells = op.get("cells") or [
            {"row": r, "col": c, "value": v}
            for r, row in enumerate(op.get("rows", []))
            for c, v in enumerate(row)]
        for cell in cells:
            r, c = cell["row"], cell["col"]
            if r >= len(table.rows) or c >= len(table.columns):
                raise ValueError(f"cell ({r},{c}) outside "
                                 f"{len(table.rows)}x{len(table.columns)} table")
            tf = table.cell(r, c).text_frame
            font, size, color = _existing_run_style(tf)
            tf.text = str(cell["value"])
            for para in tf.paragraphs:
                for run in para.runs:
                    set_run(run, font or style.get("body_font"),
                            size or style.get("table_size", 12), color,
                            bold=True if r == 0 else None)
            changed += 1
        return f"updated {changed} table cell(s)"
    if kind == "add_chart":
        return add_chart_shape(slide, prs, op["chart"], style,
                               top_in=op.get("top_in", 1.6))
    if kind == "update_chart":
        charts = [s.chart for s in slide.shapes if s.has_chart]
        idx = op.get("chart_index", 0)
        if idx >= len(charts):
            raise ValueError(f"slide {n} has {len(charts)} chart(s)")
        if op.get("series") or op.get("categories"):
            charts[idx].replace_data(chart_data(op))
        # title-only update must not wipe the chart data
        if op.get("title"):
            charts[idx].has_title = True
            charts[idx].chart_title.text_frame.text = op["title"]
        return "chart data replaced (type/format preserved)"
    if kind == "add_image":
        slide.shapes.add_picture(
            op["image"], Inches(op.get("left_in", 0.6)),
            Inches(op.get("top_in", 1.7)),
            width=Inches(op["width_in"]) if op.get("width_in")
            else prs.slide_width - Inches(1.2))
        return f"image {os.path.basename(op['image'])} added"
    if kind == "set_background":
        targets = [slide] if slide else list(prs.slides)
        for s in targets:
            fill = s.background.fill
            fill.solid()
            fill.fore_color.rgb = rgb(op["color"])
        return f"background set on {len(targets)} slide(s)"
    if kind == "set_footer":
        merged = dict(style, footer=op.get("footer"),
                      page_numbers=op.get("page_numbers", True))
        for i, s in enumerate(prs.slides, 1):
            refresh_footer(s, prs, merged, i, len(prs.slides))
        return "footer/page numbers refreshed (tagged, idempotent)"
    raise ValueError(f"unhandled op {kind}")

def edit(deck, spec, out, dry_run=False):
    from pptx import Presentation
    if os.path.abspath(deck) == os.path.abspath(out):
        raise ValueError("refusing to overwrite the input deck; "
                         "choose a different --out (original must survive)")
    style = spec.get("style", {})
    ops = spec.get("ops", [])
    prs = Presentation(deck)
    titles_before = [_title(s) for s in prs.slides]
    applied = _applied_ids(prs)
    errors, plan = preflight(ops, titles_before, applied)
    log = {"mode": "edit", "input": deck, "input_sha256_before": sha256_file(deck),
           "slides_before": len(titles_before), "titles_before": titles_before,
           "plan": plan, "preflight_errors": errors, "ops": [], "limits": []}
    if errors:
        log["status"] = "aborted_preflight"
        return log
    if dry_run:
        log["status"] = "dry_run"
        return log
    for i, op in enumerate(ops, 1):
        if _is_applied(op, applied):
            log["ops"].append({"op": i, "kind": op["op"],
                               "status": "skipped_idempotent",
                               "op_id": op["op_id"]})
            continue
        detail = apply_op(prs, op, style)  # raises -> caller aborts, no save
        log["ops"].append({"op": i, "kind": op["op"], "status": "applied",
                           "op_id": op.get("op_id"), "detail": detail})
        if op.get("op_id"):
            applied.add(_op_token(op["op_id"]))
    if spec.get("refresh_footer"):
        for i, s in enumerate(prs.slides, 1):
            refresh_footer(s, prs, style, i, len(prs.slides))
        log["ops"].append({"kind": "refresh_footer", "status": "applied"})
    if applied:
        others = [t for t in re.split(r"[;\s]+", prs.core_properties.keywords or "")
                  if t and not t.startswith("edit-op")]
        tokens = sorted(t if re.fullmatch(r"[0-9a-f]{8}", t) else _op_token(t)
                        for t in applied)
        kw = "; ".join(others + ["edit-ops:" + "".join(tokens)])
        if len(kw) > 250:  # keep the newest tokens that fit, declare it
            keep = max(0, (250 - len("; ".join(others)) - 12) // 8)
            tokens = tokens[-keep:] if keep else []
            kw = "; ".join(others + ["edit-ops:" + "".join(tokens)])
            log["limits"].append("op_id registry truncated to fit the "
                                 "255-char keywords limit; oldest ids may "
                                 "re-apply on a re-run")
        prs.core_properties.keywords = kw
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".pptx",
                               dir=os.path.dirname(os.path.abspath(out)))
    os.close(fd)
    try:
        prs.save(tmp)
        os.replace(tmp, out)  # atomic: no partial deck ever appears
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    log.update({"status": "ok", "output": out,
                "output_sha256": sha256_file(out),
                "input_sha256_after": sha256_file(deck),
                "slides_after": len(prs.slides),
                "titles_after": [_title(s) for s in prs.slides]})
    log["input_preserved"] = log["input_sha256_before"] == log["input_sha256_after"]
    dump_json(log, out + ".edit.json")
    return log

def self_test():
    try:
        from pptx import Presentation
    except ImportError:
        # stdlib engine must pass the same core checks without python-pptx
        from run_pipeline import edit_stdlib, generate_stdlib
        from generate_pptx import DEMO_SPEC
        with tempfile.TemporaryDirectory() as d:
            src, out = os.path.join(d, "in.pptx"), os.path.join(d, "o.pptx")
            generate_stdlib(DEMO_SPEC, src)
            spec = {"style": DEMO_SPEC["style"], "ops": [
                {"op_id": "a", "op": "replace_text",
                 "title_contains": "背景与问题",
                 "find": "催化剂", "replace": "新型催化剂"},
                {"op_id": "b", "op": "set_title", "title_contains": "结论",
                 "text": "结论与展望"}]}
            log = edit_stdlib(src, spec, out)
            assert log["status"] == "ok" and log["input_preserved"], log
            bad = edit_stdlib(src, {"ops": [
                {"op": "replace_text", "title_contains": "不存在",
                 "find": "x", "replace": "y"}]}, os.path.join(d, "bad.pptx"))
            assert bad["status"] == "aborted_preflight", bad
        print("self-test OK (edit stdlib fallback: targeted replace/retitle, "
              "bad target aborts instead of going global)")
        return 0
    from generate_pptx import DEMO_SPEC, generate
    with tempfile.TemporaryDirectory() as d:
        src, out, out2 = (os.path.join(d, x) for x in ("in.pptx", "o.pptx", "o2.pptx"))
        generate(DEMO_SPEC, src)
        before_hash = sha256_file(src)
        spec = {"style": DEMO_SPEC["style"], "ops": [
            {"op_id": "fix-term", "op": "replace_text",
             "find": "催化剂", "replace": "新型催化剂"},
            {"op_id": "retitle", "op": "set_title", "title_contains": "结论",
             "text": "结论与展望"},
            {"op_id": "add-disc", "op": "add_slide", "after_slide": 2,
             "slide": {"layout": "title_content", "title": "讨论",
                       "bullets": ["局限：样本量小", "对策：放大验证"],
                       "notes": "讨论备注", "sources": ["合成示例来源 C"]}},
            {"op_id": "upd-table", "op": "update_table", "title_contains": "指标汇总",
             "cells": [{"row": 1, "col": 2, "value": "86.0"}]},
            {"op_id": "upd-chart", "op": "update_chart", "title_contains": "产率对比",
             "categories": ["对照组", "实验组"],
             "series": [{"name": "产率", "values": [71.2, 86.0]}],
             "title": "产率 %（更新，合成数据）"},
            {"op_id": "dup", "op": "duplicate_slide", "title_contains": "讨论"},
            {"op_id": "del-dup", "op": "delete_slide", "slide": 4},
            {"op_id": "note", "op": "set_notes", "title_contains": "结论与展望",
             "notes": "收尾备注", "append": True},
            {"op_id": "foot", "op": "set_footer",
             "footer": "北京化工大学 · 学术汇报（更新）", "page_numbers": True},
        ]}
        dry = edit(src, spec, out, dry_run=True)
        assert dry["status"] == "dry_run" and not os.path.exists(out), dry
        bad = edit(src, {"ops": [{"op": "delete_slide", "slide": 99}]}, out)
        assert bad["status"] == "aborted_preflight" and not os.path.exists(out)
        try:
            edit(src, spec, src)
            raise AssertionError("overwrite not refused")
        except ValueError:
            pass
        log = edit(src, spec, out)
        assert log["status"] == "ok" and log["input_preserved"], log
        assert sha256_file(src) == before_hash
        assert log["slides_after"] == log["slides_before"] + 1, log
        assert "结论与展望" in log["titles_after"] and "讨论" in log["titles_after"]
        prs = Presentation(out)
        all_text = " ".join(
            [sh.text for s in prs.slides for sh in s.shapes if sh.has_text_frame]
            + [c.text for s in prs.slides for sh in s.shapes if sh.has_table
               for r in sh.table.rows for c in r.cells])
        assert "新型催化剂" in all_text and "86.0" in all_text, all_text[:300]
        # idempotent re-run on the output: every op skipped, count stable
        log2 = edit(out, spec, out2)
        assert all(o["status"] == "skipped_idempotent" for o in log2["ops"]), log2
        assert log2["slides_after"] == log["slides_after"]
        from diff_decks import diff
        r = diff(src, out)
        assert r["slides_after"] == r["slides_before"] + 1, r
        from audit_pptx import audit
        a = audit(out, DEMO_SPEC)
        assert a["status"] == "ok", a["errors"]
    print("self-test OK (edit: preflight/dry-run/no-overwrite/atomic, "
          "replace/retitle/add/table/chart/duplicate/delete/notes/footer, "
          "idempotent re-run, diff+audit)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck"); ap.add_argument("--spec"); ap.add_argument("--out")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not (a.deck and a.spec and a.out):
        ap.error("--deck, --spec and --out required")
    spec = json.load(open(a.spec, encoding="utf-8"))
    try:
        import pptx  # noqa
        log = edit(a.deck, spec, a.out, dry_run=a.dry_run)
    except ImportError:
        from run_pipeline import edit_stdlib
        try:
            log = edit_stdlib(a.deck, spec, a.out, dry_run=a.dry_run)
        except Exception as e:
            print(json.dumps({"status": "failed", "error": str(e),
                              "note": "nothing saved; input untouched"},
                             ensure_ascii=False))
            return 1
    except Exception as e:
        print(json.dumps({"status": "failed", "error": str(e),
                          "note": "nothing saved; input untouched"},
                         ensure_ascii=False))
        return 1
    print(json.dumps(log, ensure_ascii=False, indent=2))
    return 0 if log["status"] in ("ok", "dry_run") else 1

if __name__ == "__main__":
    raise SystemExit(main())
