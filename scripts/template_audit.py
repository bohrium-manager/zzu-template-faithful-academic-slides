#!/usr/bin/env python3
"""Inspect a real PPTX template and audit final-deck layout/format inheritance."""
import argparse
import hashlib
import io
import json
from pathlib import Path
import shutil
import subprocess
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image
from pptx import Presentation

from deck_tool import inspect_file, select_layout, write_json


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def placeholder_record(shape):
    kind = getattr(shape.placeholder_format.type, "name", str(shape.placeholder_format.type))
    return {
        "idx": int(shape.placeholder_format.idx), "type": kind, "name": shape.name,
        "left_emu": int(shape.left), "top_emu": int(shape.top),
        "width_emu": int(shape.width), "height_emu": int(shape.height),
    }


def theme_records(path):
    records = {}
    with zipfile.ZipFile(path) as archive:
        for name in sorted(x for x in archive.namelist() if x.startswith("ppt/theme/") and x.endswith(".xml")):
            root = ET.fromstring(archive.read(name))
            fonts, colors = {}, {}
            for element in root.iter():
                tag = element.tag.rsplit("}", 1)[-1]
                parent_hint = ""
                if tag in {"majorFont", "minorFont"}:
                    parent_hint = tag
                elif tag in {"latin", "ea", "cs"} and parent_hint:
                    fonts[parent_hint] = fonts.get(parent_hint, {})
                    fonts[parent_hint][tag] = element.get("typeface", "")
                if tag in {"dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}:
                    for child in element:
                        child_tag = child.tag.rsplit("}", 1)[-1]
                        if child_tag == "srgbClr":
                            colors[tag] = child.get("val")
                        elif child_tag == "sysClr":
                            colors[tag] = child.get("lastClr") or child.get("val")
            # ElementTree has no parent pointers; use a direct scheme query for major/minor fonts.
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for scheme in ("majorFont", "minorFont"):
                node = root.find(f".//a:{scheme}", ns)
                if node is not None:
                    fonts[scheme] = {tag: (node.find(f"a:{tag}", ns).get("typeface", "") if node.find(f"a:{tag}", ns) is not None else "") for tag in ("latin", "ea", "cs")}
            records[name] = {"fonts": fonts, "colors": colors, "sha256": hashlib.sha256(archive.read(name)).hexdigest()}
    return records


def package_typefaces(path):
    names = set()
    prefixes = ("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/", "ppt/theme/")
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if not name.startswith(prefixes) or not name.endswith(".xml"):
                continue
            try:
                root = ET.fromstring(archive.read(name))
            except ET.ParseError:
                continue
            for element in root.iter():
                if element.tag.rsplit("}", 1)[-1] in {"latin", "ea", "cs"}:
                    value = element.get("typeface", "").strip()
                    if value and not value.startswith("+"):
                        names.add(value)
    return sorted(names)


def inspect_template(path):
    prs = Presentation(path)
    layouts = []
    for index, layout in enumerate(prs.slide_layouts):
        layouts.append({
            "layout_index": index, "name": layout.name, "partname": str(layout.part.partname),
            "placeholders": [placeholder_record(x) for x in layout.placeholders],
        })
    return {
        "schema_version": "template-manifest/v1",
        "template_path": str(Path(path).resolve()), "template_sha256": sha256(path),
        "slide_width_emu": int(prs.slide_width), "slide_height_emu": int(prs.slide_height),
        "slide_width_inches": prs.slide_width / 914400, "slide_height_inches": prs.slide_height / 914400,
        "layouts": layouts, "themes": theme_records(path),
        "explicit_typefaces": package_typefaces(path),
        "protected_part_sha256": inspect_file(path)["protected_part_sha256"],
        "notes": ["Placeholder geometry and theme declarations do not prove final text fit or rendered font identity."],
    }


def run_fc_match(typeface):
    executable = shutil.which("fc-match")
    if not executable:
        return {"requested": typeface, "status": "fc-match unavailable"}
    completed = subprocess.run([executable, "-f", "%{family}\n", typeface], text=True, capture_output=True, timeout=10, check=False)
    if completed.returncode != 0:
        return {"requested": typeface, "status": "fc-match failed", "stderr": completed.stderr[-500:]}
    resolved = completed.stdout.strip().splitlines()[0] if completed.stdout.strip() else ""
    return {"requested": typeface, "resolved": resolved, "status": "resolved"}


def command_inspect(args):
    result = inspect_template(args.template)
    write_json(args.out, result)
    print(json.dumps({"out": args.out, "template_sha256": result["template_sha256"], "layouts": len(result["layouts"]), "typefaces": result["explicit_typefaces"]}, ensure_ascii=False))


def command_check(args):
    template, deck = Path(args.template), Path(args.deck)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    errors, warnings = [], []
    for path in (template, deck):
        if not path.is_file():
            raise FileNotFoundError(path)
        with zipfile.ZipFile(path) as archive:
            bad = archive.testzip()
            if bad:
                errors.append({"code": "corrupt_pptx_member", "path": str(path), "member": bad})
    manifest = inspect_template(template)
    final_inspection = inspect_file(deck)
    tprs, dprs = Presentation(template), Presentation(deck)
    if (tprs.slide_width, tprs.slide_height) != (dprs.slide_width, dprs.slide_height):
        errors.append({"code": "slide_size_changed", "template": [int(tprs.slide_width), int(tprs.slide_height)], "final": [int(dprs.slide_width), int(dprs.slide_height)]})
    old_parts, new_parts = manifest["protected_part_sha256"], final_inspection["protected_part_sha256"]
    part_changes = []
    for part in sorted(set(old_parts) | set(new_parts)):
        if old_parts.get(part) == new_parts.get(part):
            continue
        status = "added" if part not in old_parts else ("removed" if part not in new_parts else "modified")
        row = {"part": part, "status": status, "before_sha256": old_parts.get(part), "after_sha256": new_parts.get(part)}
        part_changes.append(row)
        if status in {"removed", "modified"}:
            errors.append({"code": "existing_template_part_changed", **row})
        else:
            warnings.append({"code": "template_part_added", **row, "message": "A notes master/theme addition can be legitimate; inspect its role and final render."})
    slides = plan.get("slides", [])
    if args.expected_slides is not None and len(dprs.slides) != args.expected_slides:
        errors.append({"code": "slide_count_mismatch", "expected": args.expected_slides, "actual": len(dprs.slides)})
    if len(slides) != len(dprs.slides):
        errors.append({"code": "plan_final_slide_count_mismatch", "plan": len(slides), "final": len(dprs.slides)})
    layout_rows, title_groups, image_rows, out_of_bounds, small_fonts = [], {}, [], [], []
    rules = plan.get("format_rules", {})
    min_font = args.min_font_pt if args.min_font_pt is not None else rules.get("min_explicit_font_pt")
    min_ppi = args.min_image_ppi if args.min_image_ppi is not None else rules.get("min_image_ppi")
    for index, slide in enumerate(dprs.slides, 1):
        spec = slides[index - 1] if index <= len(slides) and isinstance(slides[index - 1], dict) else {}
        try:
            expected_layout = select_layout(tprs, spec)
            expected_part = str(expected_layout.part.partname)
        except Exception as exc:
            errors.append({"code": "layout_selection_failed", "slide": index, "message": str(exc)})
            expected_part = None
        actual_part = str(slide.slide_layout.part.partname)
        if expected_part and actual_part != expected_part:
            errors.append({"code": "wrong_template_layout", "slide": index, "expected": expected_part, "actual": actual_part})
        allowed = {x["idx"]: x["type"] for x in next((x["placeholders"] for x in manifest["layouts"] if x["partname"] == actual_part), [])}
        actual_placeholders = []
        for shape in slide.placeholders:
            kind = getattr(shape.placeholder_format.type, "name", str(shape.placeholder_format.type))
            idx = int(shape.placeholder_format.idx)
            actual_placeholders.append({"idx": idx, "type": kind})
            if idx not in allowed or allowed[idx] != kind:
                errors.append({"code": "placeholder_not_in_selected_layout", "slide": index, "placeholder": {"idx": idx, "type": kind}, "layout": actual_part})
        layout_rows.append({"slide": index, "slide_id": int(slide.slide_id), "layout_part": actual_part, "layout_name": slide.slide_layout.name, "placeholders": actual_placeholders})
        title = slide.shapes.title
        if title is not None:
            geometry = [int(title.left), int(title.top), int(title.width), int(title.height)]
            title_groups.setdefault(actual_part, []).append({"slide": index, "geometry": geometry})
        bleed_allowed = set(spec.get("allowed_bleed_shapes", []))
        for shape in slide.shapes:
            outside = shape.left < -1000 or shape.top < -1000 or shape.left + shape.width > dprs.slide_width + 1000 or shape.top + shape.height > dprs.slide_height + 1000
            if outside and shape.name not in bleed_allowed:
                row = {"slide": index, "shape": shape.name, "box_emu": [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]}
                out_of_bounds.append(row)
                if getattr(shape, "has_text_frame", False) or hasattr(shape, "image"):
                    errors.append({"code": "content_outside_slide", **row})
                else:
                    warnings.append({"code": "possible_background_bleed", **row})
            if getattr(shape, "has_text_frame", False):
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text.strip() and run.font.size and min_font is not None and run.font.size.pt < float(min_font):
                            row = {"slide": index, "shape": shape.name, "size_pt": run.font.size.pt, "text": run.text[:100]}
                            small_fonts.append(row)
                            errors.append({"code": "explicit_font_below_rule", **row})
            try:
                image = shape.image
            except (AttributeError, ValueError):
                continue
            with Image.open(io.BytesIO(image.blob)) as im:
                pixel_width, pixel_height = im.size
            crop = [float(shape.crop_left), float(shape.crop_top), float(shape.crop_right), float(shape.crop_bottom)]
            horizontal = 1.0 - crop[0] - crop[2]
            vertical = 1.0 - crop[1] - crop[3]
            if horizontal <= 0 or vertical <= 0:
                errors.append({"code": "invalid_image_crop", "slide": index, "shape": shape.name, "crop": crop})
                continue
            visible_ratio = (pixel_width * horizontal) / (pixel_height * vertical)
            shape_ratio = float(shape.width) / float(shape.height)
            relative_error = abs(shape_ratio - visible_ratio) / visible_ratio
            width_inches = shape.width / 914400
            height_inches = shape.height / 914400
            ppi_x = pixel_width * horizontal / width_inches if width_inches > 0 else 0
            ppi_y = pixel_height * vertical / height_inches if height_inches > 0 else 0
            row = {
                "slide": index, "shape": shape.name, "source_pixel_size": [pixel_width, pixel_height],
                "crop": crop, "visible_aspect_ratio": visible_ratio, "shape_aspect_ratio": shape_ratio,
                "aspect_relative_error": relative_error, "effective_ppi": [ppi_x, ppi_y],
                "image_sha256": hashlib.sha256(image.blob).hexdigest(),
            }
            image_rows.append(row)
            if relative_error > 0.01:
                errors.append({"code": "image_aspect_distortion", **row})
            if min_ppi is not None and min(ppi_x, ppi_y) < float(min_ppi):
                warnings.append({"code": "image_below_resolution_rule", **row})
    for layout_part, rows in title_groups.items():
        variants = {tuple(x["geometry"]) for x in rows}
        if len(variants) > 1:
            allowed_variation = any(isinstance(spec, dict) and spec.get("allow_title_reposition") for spec in slides if isinstance(spec, dict))
            row = {"layout_part": layout_part, "slides": rows}
            if allowed_variation:
                warnings.append({"code": "title_reposition_explicitly_allowed", **row})
            else:
                warnings.append({"code": "same_layout_title_geometry_varies", **row})
    font_checks = []
    authorized = rules.get("authorized_font_fallbacks", {})
    for typeface in package_typefaces(deck):
        result = run_fc_match(typeface)
        resolved = result.get("resolved", "")
        result["substitution_risk"] = bool(resolved and typeface.casefold() not in resolved.casefold() and resolved.casefold() not in typeface.casefold())
        allowed_fallback = authorized.get(typeface)
        if isinstance(allowed_fallback, str):
            allowed_fallback = [allowed_fallback]
        if result["substitution_risk"] and allowed_fallback and resolved in allowed_fallback:
            result["authorized_fallback"] = True
            result["substitution_risk"] = False
        if result["substitution_risk"]:
            warnings.append({"code": "font_substitution_risk", **result, "message": "Verify actual PDF fonts and glyphs; fc-match is a risk signal, not render proof."})
        font_checks.append(result)
    status = "failed" if errors else ("warnings" if warnings else "passed")
    result = {
        "schema_version": "template-format-audit/v1", "status": status,
        "template_path": str(template.resolve()), "template_sha256": manifest["template_sha256"],
        "deck_path": str(deck.resolve()), "deck_sha256": final_inspection["sha256"],
        "slide_count": len(dprs.slides), "layouts": layout_rows,
        "existing_template_parts_unchanged": all(old_parts[k] == new_parts.get(k) for k in old_parts),
        "protected_part_changes": part_changes,
        "image_adaptation": image_rows, "font_checks": font_checks,
        "explicit_font_rule_pt": min_font, "image_resolution_rule_ppi": min_ppi,
        "errors": errors, "warnings": warnings,
        "limitations": ["Inherited font sizes and text overflow require final PDF/PNG review; package and geometry checks do not certify visual or scientific quality."],
    }
    write_json(args.out, result)
    print(json.dumps({"status": status, "deck_sha256": final_inspection["sha256"], "slides": len(dprs.slides), "images": len(image_rows), "fonts": len(font_checks), "errors": len(errors), "warnings": len(warnings), "out": args.out}, ensure_ascii=False))
    if errors:
        raise SystemExit(2)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    ins = sub.add_parser("inspect")
    ins.add_argument("--template", required=True)
    ins.add_argument("--out", required=True)
    ins.set_defaults(func=command_inspect)
    check = sub.add_parser("check")
    check.add_argument("--template", required=True)
    check.add_argument("--deck", required=True)
    check.add_argument("--plan", required=True)
    check.add_argument("--expected-slides", type=int)
    check.add_argument("--min-font-pt", type=float)
    check.add_argument("--min-image-ppi", type=float)
    check.add_argument("--out", required=True)
    check.set_defaults(func=command_check)
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
