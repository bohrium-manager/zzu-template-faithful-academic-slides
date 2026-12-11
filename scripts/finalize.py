#!/usr/bin/env python3
"""Initialize an honest partial result and check the final case/output contract."""
import argparse
import importlib.metadata
import json
import os
from pathlib import Path
import re
import tempfile

from deck_tool import inspect_file, sha256, write_json


def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def contract_properties(contract):
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            return contract["properties"]
        if isinstance(contract.get("fields"), list):
            return {str(x.get("name")): x for x in contract["fields"] if isinstance(x, dict) and x.get("name")}
        metadata = {"$schema", "title", "description", "type", "required", "additionalProperties"}
        return {k: v for k, v in contract.items() if k not in metadata}
    if isinstance(contract, list):
        result = {}
        for item in contract:
            if isinstance(item, str):
                result[item] = ""
            elif isinstance(item, dict) and item.get("name"):
                result[str(item["name"])] = item
        return result
    return {}


def empty_value(spec):
    kind = spec.get("type") if isinstance(spec, dict) else None
    if isinstance(spec, dict) and not kind and not any(k in spec for k in ("description", "required", "properties", "items")):
        return {}
    if kind == "object" or isinstance(spec, dict):
        return {}
    if kind == "array" or isinstance(spec, list):
        return []
    if kind == "boolean" or isinstance(spec, bool):
        return False
    if kind in ("number", "integer") or isinstance(spec, (int, float)):
        return 0
    return ""


def is_empty(value):
    return value is None or value == "" or value == [] or value == {}


def normalize(text):
    table = str.maketrans({"ﬀ": "ff", "ﬁ": "fi", "ﬂ": "fl", "ﬃ": "ffi", "ﬄ": "ffl", "–": "-", "—": "-", "−": "-"})
    return re.sub(r"\s+", " ", str(text).translate(table)).strip().casefold()


def command_init(args):
    case = load_json(args.case)
    out = Path(args.out)
    if out.exists() and not args.force:
        raise FileExistsError(f"refusing to overwrite existing result: {out}")
    case_id = case.get("case_id", case.get("id"))
    if case_id is None:
        raise ValueError("case JSON has no case_id or id")
    contract = case.get("output_contract")
    if contract is None:
        raise ValueError("case JSON has no output_contract")
    result = {
        "case_id": case_id,
        "status": "partial",
        "sources": [],
        "uncertainty": [args.note],
        "artifacts": [],
        "change_records": [],
    }
    for key, spec in contract_properties(contract).items():
        if key not in result:
            result[key] = empty_value(spec)
    write_json(out, result)
    print(json.dumps({"out": str(out), "case_id": case_id, "status": "partial", "contract_fields": sorted(contract_properties(contract))}, ensure_ascii=False))


def source_pages(source_index):
    pages = {}
    source_hashes = {}
    for source in source_index.get("sources", []):
        source_hashes[source.get("source_id")] = source.get("sha256")
    for page in source_index.get("pages", []):
        pages[(page.get("source_id"), int(page.get("pdf_page", -1)))] = page
    return pages, source_hashes


def command_check(args):
    result = load_json(args.result)
    case = load_json(args.case)
    evidence = load_json(args.evidence)
    render = load_json(args.render_report)
    source_index = load_json(args.source_index)
    errors, warnings = [], []
    case_id = case.get("case_id", case.get("id"))
    if result.get("case_id") != case_id:
        errors.append({"code": "case_id_mismatch", "expected": case_id, "actual": result.get("case_id")})
    properties = contract_properties(case.get("output_contract"))
    for key, spec in properties.items():
        if key not in result:
            errors.append({"code": "missing_output_contract_field", "field": key})
        elif result.get("status") == "complete" and is_empty(result[key]):
            errors.append({"code": "empty_required_field_on_complete", "field": key})
        if key in result and isinstance(spec, dict) and spec.get("type"):
            expected = spec["type"]
            types = {"string": str, "array": list, "object": dict, "boolean": bool, "integer": int, "number": (int, float)}
            if expected in types and not isinstance(result[key], types[expected]):
                errors.append({"code": "output_field_type_mismatch", "field": key, "expected": expected})
    deck_info = inspect_file(args.deck)
    if evidence.get("deck_sha256") != deck_info["sha256"]:
        errors.append({"code": "stale_evidence_deck_hash"})
    if render.get("deck_sha256") != deck_info["sha256"]:
        errors.append({"code": "stale_render_deck_hash"})
    if render.get("status") not in ("passed", "warnings"):
        errors.append({"code": "render_not_passed", "status": render.get("status")})
    if render.get("errors"):
        errors.append({"code": "render_errors_present", "items": render["errors"]})
    if render.get("warnings"):
        warnings.append({"code": "render_warnings_require_review", "items": render["warnings"]})
        if result.get("status") == "complete" and is_empty(result.get("uncertainty")):
            errors.append({"code": "unrecorded_render_uncertainty"})
    evidence_slides = evidence.get("slides", [])
    if len(evidence_slides) != deck_info["slide_count"]:
        errors.append({"code": "evidence_slide_count_mismatch"})
    actual_by_index = {x["display_index"]: x for x in deck_info["slides"]}
    pages, source_hashes = source_pages(source_index)
    numeric_pattern = re.compile(r"(?<![\w])[-+±]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?%?")
    for row in evidence_slides:
        index = int(row.get("display_index", -1))
        actual = actual_by_index.get(index)
        if not actual:
            errors.append({"code": "evidence_display_index_missing", "display_index": index})
            continue
        if int(row.get("slide_id", -1)) != int(actual["slide_id"]):
            errors.append({"code": "slide_id_mismatch", "display_index": index})
        actual_text = "\n".join(x["text"] for x in actual["shapes"])
        if normalize(row.get("actual_slide_text", "")) != normalize(actual_text):
            errors.append({"code": "stale_slide_text_binding", "display_index": index})
        if normalize(row.get("actual_notes", "")) != normalize(actual["notes"]):
            errors.append({"code": "stale_notes_binding", "display_index": index})
        evidence_by_id = {x.get("id"): x for x in row.get("evidence", [])}
        for item in row.get("evidence", []):
            source_id = item.get("source_id")
            if source_id in ("task_instruction", "structural", "presenter_inference"):
                continue
            if source_id not in source_hashes:
                errors.append({"code": "unknown_source_id", "display_index": index, "source_id": source_id})
                continue
            if item.get("source_sha256") and item["source_sha256"] != source_hashes[source_id]:
                errors.append({"code": "source_hash_mismatch", "display_index": index, "evidence_id": item.get("id")})
            quote = item.get("quote", "")
            locator = item.get("locator", {})
            page_no = item.get("pdf_page", locator.get("pdf_page") if isinstance(locator, dict) else None)
            if quote and page_no is not None:
                page = pages.get((source_id, int(page_no)))
                if not page:
                    errors.append({"code": "source_page_missing", "evidence_id": item.get("id")})
                elif normalize(quote) not in normalize(page.get("text", "")):
                    errors.append({"code": "quote_not_found_on_source_page", "display_index": index, "evidence_id": item.get("id")})
            elif not quote:
                warnings.append({"code": "evidence_without_verbatim_quote", "display_index": index, "evidence_id": item.get("id")})
        for claim in row.get("claims", []):
            text = claim.get("claim_text", "")
            ids = claim.get("evidence_ids", [])
            if not text.strip():
                continue
            if normalize(text) not in normalize(actual_text):
                errors.append({"code": "claim_not_on_final_slide", "display_index": index, "claim": text[:120]})
            unknown = [x for x in ids if x not in evidence_by_id]
            if unknown:
                errors.append({"code": "unresolved_claim_evidence_id", "display_index": index, "ids": unknown})
            if not ids and claim.get("target_shape") == "body":
                errors.append({"code": "unmapped_body_claim", "display_index": index, "claim": text[:120]})
            numbers = numeric_pattern.findall(text)
            if numbers and ids:
                quotes = " ".join(str(evidence_by_id[x].get("quote", "")) for x in ids if x in evidence_by_id)
                normalized_quotes = normalize(quotes).replace(" ", "")
                absent = [x for x in numbers if normalize(x).replace(" ", "") not in normalized_quotes]
                if absent:
                    warnings.append({"code": "numeric_tokens_need_manual_check", "display_index": index, "claim": text[:120], "tokens": absent, "message": "Derived values/rounding must be documented; do not alter values merely to satisfy this check."})
        if row.get("actual_notes") and not row.get("notes_evidence_ids"):
            warnings.append({"code": "notes_without_evidence_ids", "display_index": index})
    if result.get("status") == "complete" and errors:
        warnings.append({"code": "complete_status_rejected_until_errors_fixed"})
    output_dir = Path(args.output_dir)
    report = {
        "schema_version": "contract-check/v1",
        "case_id": case_id,
        "result_status": result.get("status"),
        "final_deck_sha256": deck_info["sha256"],
        "status": "failed" if errors else ("warnings" if warnings else "passed"),
        "errors": errors,
        "warnings": warnings,
        "contract_fields_checked": sorted(properties),
    }
    write_json(args.report_out, report)
    artifacts = []
    for path in sorted(output_dir.rglob("*")):
        if path.is_file() and path.name != "run_manifest.json":
            artifacts.append({"path": str(path.relative_to(output_dir)), "bytes": path.stat().st_size, "sha256": sha256(path)})
    versions = {}
    for package in ("python-pptx", "PyMuPDF", "Pillow"):
        try:
            versions[package] = importlib.metadata.version(package)
        except importlib.metadata.PackageNotFoundError:
            versions[package] = None
    manifest = {
        "schema_version": "run-manifest/v1",
        "case_id": case_id,
        "final_deck_sha256": deck_info["sha256"],
        "result_sha256": sha256(args.result),
        "contract_report": str(Path(args.report_out).resolve()),
        "artifacts": artifacts,
        "python_packages": versions,
        "note": "Hashes bind files as delivered. Technical checks do not certify scientific quality.",
    }
    write_json(output_dir / "run_manifest.json", manifest)
    print(json.dumps({"status": report["status"], "errors": len(errors), "warnings": len(warnings), "contract_report": args.report_out, "run_manifest": str(output_dir / "run_manifest.json")}, ensure_ascii=False))
    if errors:
        raise SystemExit(2)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    init = sub.add_parser("init")
    init.add_argument("--case", required=True)
    init.add_argument("--out", required=True)
    init.add_argument("--note", default="Initialization only; materials and outputs have not yet been verified.")
    init.add_argument("--force", action="store_true")
    init.set_defaults(func=command_init)
    check = sub.add_parser("check")
    for name in ("case", "result", "deck", "evidence", "source-index", "render-report", "output-dir", "report-out"):
        check.add_argument("--" + name, required=True)
    check.set_defaults(func=command_check)
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
