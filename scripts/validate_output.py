#!/usr/bin/env python3
"""Validate /app/output/result.json against the case output_contract and the
actual files on disk; recommend status mechanically (binding).
Usage: validate_output.py --output-dir DIR [--case case.json] | --self-test"""
import argparse, json, os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import dump_json, load_json

def validate(output_dir, case=None):
    errors, warnings = [], []
    rpath = os.path.join(output_dir, "result.json")
    if not os.path.exists(rpath):
        return {"status": "failed", "errors": ["result.json missing"], "warnings": []}
    result = load_json(rpath)
    case = case or {}
    contract = case.get("output_contract") or result.get("output_contract") or {}
    fields = contract.get("fields") or contract.get("required_fields") or []
    if isinstance(fields, dict):
        fields = list(fields)
    for f in fields:
        if f not in result or result[f] in (None, ""):
            errors.append(f"output_contract field missing/empty: {f}")
    if case.get("case_id") and result.get("case_id") != case["case_id"]:
        errors.append("case_id mismatch with case.json")
    if not result.get("case_id"):
        errors.append("case_id missing")
    for key in ("pptx", "output_pptx", "deck"):
        val = result.get(key)
        if isinstance(val, str) and val.endswith(".pptx"):
            p = val if os.path.isabs(val) else os.path.join(output_dir, val)
            if not os.path.exists(p):
                errors.append(f"declared pptx not on disk: {val}")
    pptxs = [f for f in os.listdir(output_dir) if f.endswith(".pptx")]
    if not pptxs:
        errors.append("no .pptx in output dir")
    # edit-mode proof: original preserved + before/after diff declared
    edit_log = result.get("edit_log") or {}
    if edit_log and edit_log.get("input_preserved") is False:
        errors.append("edit_log says input deck was NOT preserved")
    if result.get("mode") == "edit" and not result.get("diff"):
        warnings.append("edit mode but no before/after diff in result.json")
    audit = result.get("audit") or {}
    if audit.get("errors"):
        errors.append(f"audit errors present: {audit['errors'][:3]}")
    if result.get("status") == "ok" and (errors or result.get("limits")):
        warnings.append("status ok but errors/limits present; downgrade to partial")
    status = "failed" if errors else ("partial" if result.get("limits") else "ok")
    return {"status": status, "errors": errors, "warnings": warnings,
            "pptx_files": pptxs}

def self_test():
    with tempfile.TemporaryDirectory() as d:
        open(os.path.join(d, "deck.pptx"), "wb").write(b"PK\x03\x04")
        dump_json({"case_id": "c1", "status": "ok", "pptx": "deck.pptx",
                   "summary": "done"}, os.path.join(d, "result.json"))
        r = validate(d, {"case_id": "c1",
                         "output_contract": {"fields": ["case_id", "summary"]}})
        assert r["status"] == "ok", r
        dump_json({"case_id": "c1", "status": "ok"}, os.path.join(d, "result.json"))
        r = validate(d, {"case_id": "c1",
                         "output_contract": {"fields": ["case_id", "summary"]}})
        assert r["status"] == "failed", r
    print("self-test OK (validate: contract fields + pptx on disk enforced)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--output-dir", default="/app/output")
    ap.add_argument("--case")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    case = load_json(a.case) if a.case and os.path.exists(a.case) else None
    r = validate(a.output_dir, case)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0 if r["status"] != "failed" else 1

if __name__ == "__main__":
    raise SystemExit(main())
