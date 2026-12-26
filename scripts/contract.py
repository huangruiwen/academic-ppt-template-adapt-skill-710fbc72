#!/usr/bin/env python3
"""Contract-first result.json handling.

The case's output_contract is the authoritative output schema.  A skeleton is
written BEFORE any heavy work, so an interrupted run still leaves a valid,
case-bound result.json.  Unknown fields receive type-preserving placeholders
and an explicit reason; they are never silently invented.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import load_json, now_iso, save_json  # noqa: E402

DEFAULT_KEYS = [
    "editable_source", "exported_artifacts", "rendered_preview",
    "page_evidence_mapping", "verification_report", "sources",
]

# Canonical semantic bindings for fields that commonly appear in output_contract.
FIELD_BINDINGS = {
    "editable_source": lambda st: st.get("editable_source"),
    "editable_pptx": lambda st: st.get("editable_source"),
    "presentation": lambda st: st.get("editable_source"),
    "deck": lambda st: st.get("editable_source"),
    "pptx": lambda st: st.get("editable_source"),
    "exported_artifacts": lambda st: st.get("exported_artifacts"),
    "exported_files": lambda st: st.get("exported_artifacts"),
    "artifacts": lambda st: st.get("exported_artifacts"),
    "rendered_preview": lambda st: st.get("rendered_preview"),
    "rendered_pdf": lambda st: (st.get("rendered_preview") or {}).get("pdf"),
    "preview": lambda st: st.get("rendered_preview"),
    "page_evidence_mapping": lambda st: st.get("page_evidence_mapping"),
    "evidence_map": lambda st: st.get("evidence_map"),
    "evidence_mapping": lambda st: st.get("evidence_map"),
    "template_rule_map": lambda st: st.get("template_rule_map"),
    "font_color_layout_mapping": lambda st: st.get("font_color_layout_mapping"),
    "verification_report": lambda st: st.get("verification_report"),
    "verification": lambda st: st.get("verification_report"),
    "consistency_report": lambda st: st.get("consistency_report"),
    "deviations": lambda st: st.get("deviations"),
    "deviation_report": lambda st: st.get("deviations"),
    "speaker_notes": lambda st: st.get("speaker_notes"),
    "notes": lambda st: st.get("speaker_notes"),
    "template_catalog": lambda st: st.get("template_catalog"),
    "audit_evidence": lambda st: st.get("audit_evidence"),
    "fit_match_rate": lambda st: st.get("fit_match_rate"),
    "gain": lambda st: st.get("gain"),
    "render": lambda st: st.get("render"),
    "slides": lambda st: st.get("slide_summaries"),
    "page_plan": lambda st: st.get("slide_summaries"),
    "change_records": lambda st: st.get("change_records"),
    "changelog": lambda st: st.get("change_records"),
    "uncertainty": lambda st: st.get("uncertainty"),
    "sources": lambda st: st.get("sources"),
    "case_id": lambda st: st.get("case_id"),
    "status": lambda st: st.get("status"),
}


def extract_case_id(case: dict) -> str | None:
    if not isinstance(case, dict):
        return None
    for key in ("case_id", "caseId", "caseID", "id"):
        v = case.get(key)
        if isinstance(v, (str, int)) and str(v).strip():
            return str(v)
    for parent in ("case", "metadata", "meta", "input"):
        nested = case.get(parent)
        if isinstance(nested, dict):
            for key in ("case_id", "caseId", "caseID", "id"):
                v = nested.get(key)
                if isinstance(v, (str, int)) and str(v).strip():
                    return str(v)
    return None


def _contract_spec(case: dict):
    for key in ("output_contract", "outputContract"):
        if key in case:
            return case[key]
    return None


def contract_keys(case: dict) -> list[str]:
    spec = _contract_spec(case if isinstance(case, dict) else {})
    keys: list[str] = []
    if isinstance(spec, dict):
        keys = [str(k) for k in spec.keys()]
    elif isinstance(spec, list):
        for item in spec:
            if isinstance(item, str):
                keys.append(item)
            elif isinstance(item, dict):
                name = item.get("name") or item.get("field") or item.get("key")
                if name:
                    keys.append(str(name))
    if not keys and isinstance(spec, dict) and isinstance(spec.get("fields"), (dict, list)):
        return contract_keys({"output_contract": spec["fields"]})
    seen, ordered = set(), []
    for k in keys:
        if k not in seen:
            seen.add(k)
            ordered.append(k)
    return ordered or list(DEFAULT_KEYS)


def contract_schema(case: dict) -> dict:
    """Return field -> declared type hint when case.json provides a dict contract."""
    spec = _contract_spec(case if isinstance(case, dict) else {})
    if isinstance(spec, dict):
        return {str(k): v for k, v in spec.items()}
    if isinstance(spec, list):
        out = {}
        for item in spec:
            if isinstance(item, dict):
                name = item.get("name") or item.get("field") or item.get("key")
                if name:
                    out[str(name)] = item
        return out
    return {}


def placeholder_for(field: str, schema: dict):
    """Type-preserving placeholder for an unmapped contract field."""
    hint = schema.get(field)
    t = None
    if isinstance(hint, dict):
        t = hint.get("type")
    elif isinstance(hint, str):
        t = hint
    t = str(t or "").lower()
    if "array" in t or "list" in t or field.endswith("s") and field not in ("status", "sources"):
        return []
    if "object" in t or "dict" in t or "map" in t:
        return {}
    if "integer" in t or "number" in t or t == "int":
        return 0
    if "boolean" in t or t == "bool":
        return False
    if "string" in t or t == "str":
        return ""
    return None


def skeleton(case: dict, out_dir: str | Path) -> dict:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / "result.json"
    existing = load_json(path)
    if isinstance(existing, dict) and existing.get("status") not in (None, "in_progress", "running", "partial"):
        return existing
    keys = contract_keys(case)
    case_id = extract_case_id(case)
    result = {"case_id": case_id, "status": "in_progress"}
    for k in keys:
        if k not in result:
            placeholder = placeholder_for(k, contract_schema(case))
            result[k] = placeholder
    result["sources"] = []
    result["uncertainty"] = []
    result["change_records"] = [
        {"time": now_iso(), "step": "skeleton",
         "action": "result.json scaffold written before material processing",
         "detail": {"contract_fields": keys, "case_id": case_id}}]
    reasons = {k: "not yet produced; filled after the full pipeline completes"
               for k in keys if result.get(k) in (None, "", [], {}, 0, False)}
    result["null_reasons"] = reasons
    result["contract_fields"] = keys
    save_json(path, result)
    return result


def fuzzy_bind(field: str, state: dict):
    """Map contract field names by keyword when no exact binding exists."""
    f = str(field or "").lower()
    if "github" in f or "url" in f and "viewer" not in f:
        return None
    if f in ("sources", "source_list", "materials"):
        return state.get("sources")
    if "editable" in f or "pptx" in f or ("source" in f and "sources" not in f):
        return state.get("editable_source")
    if "export" in f or "artifact" in f or "deliver" in f:
        return state.get("exported_artifacts")
    if "render" in f or "preview" in f or "pdf" in f or "png" in f:
        return state.get("rendered_preview")
    if "evidence" in f or "mapping" in f or "locator" in f:
        return state.get("page_evidence_mapping")
    if "font" in f or "color" in f or "colour" in f:
        return state.get("font_color_layout_mapping")
    if "rule" in f or "template" in f:
        return state.get("template_rule_map")
    if "verif" in f or "check" in f:
        return state.get("verification_report")
    if "consist" in f or "audit" in f:
        return state.get("consistency_report")
    if "deviat" in f or "gap" in f:
        return state.get("deviations")
    if "note" in f or "script" in f or "speaker" in f:
        return state.get("speaker_notes")
    if "change" in f or "log" in f or "record" in f:
        return state.get("change_records")
    if "uncertain" in f:
        return state.get("uncertainty")
    if "slide" in f or "page" in f:
        return state.get("slide_summaries")
    return None


def finalize(case: dict, state: dict, out_dir: str | Path) -> dict:
    """Merge actual pipeline state into the contract-shaped result.json."""
    out_dir = Path(out_dir)
    path = out_dir / "result.json"
    prev = load_json(path) or {}
    keys = contract_keys(case)
    schema = contract_schema(case)
    result = {
        "case_id": extract_case_id(case) or prev.get("case_id"),
        "status": state.get("status", "partial"),
    }
    bound, unmapped = {}, []
    for k in keys:
        if k in ("case_id", "status"):
            continue
        fn = FIELD_BINDINGS.get(k)
        val = fn(state) if fn else fuzzy_bind(k, state)
        if val is not None and val != [] and val != {} and val != "":
            result[k] = val
            bound[k] = "bound_to_pipeline_output" if fn else "bound_by_keyword_mapping"
        else:
            result[k] = prev.get(k) if k in prev and prev.get(k) not in (None, "", [], {}) else placeholder_for(k, schema)
            unmapped.append(k)
    result["sources"] = state.get("sources") or prev.get("sources") or []
    result["uncertainty"] = state.get("uncertainty") or prev.get("uncertainty") or []
    result["change_records"] = state.get("change_records") or prev.get("change_records") or []
    for extra in ("template_rule_map", "font_color_layout_mapping", "evidence_map", "render",
                  "verification", "audit_evidence", "fit_match_rate", "gain", "budget",
                  "contract_field_bindings", "output_contract_unmapped", "slide_summaries"):
        if state.get(extra) is not None:
            result[extra] = state[extra]
    result["contract_fields"] = keys
    result["contract_field_bindings"] = bound
    result["output_contract_unmapped"] = unmapped
    reasons = dict(prev.get("null_reasons") or {})
    for k in unmapped:
        reasons[k] = ("no semantic mapping from case output_contract field '%s' to a "
                      "produced artifact; type-preserving placeholder retained" % k)
    for k in list(reasons):
        if k in bound:
            del reasons[k]
    if reasons:
        result["null_reasons"] = reasons
    # ensure JSON validity before writing
    json.dumps(result, ensure_ascii=False, default=str)
    save_json(path, result)
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--state", default=None, help="JSON state file for finalization")
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()
    case = load_json(args.case, {}) or {}
    if args.state:
        state = load_json(args.state, {}) or {}
        res = finalize(case, state, args.out)
    else:
        res = skeleton(case, args.out)
    print(json.dumps({"status": res["status"], "case_id": res["case_id"],
                      "contract_fields": len(contract_keys(case)),
                      "result": str(Path(args.out) / "result.json")}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
