#!/usr/bin/env python3
"""Inspect, build, bind and locally edit evidence-linked PPTX decks.

All coordinates in JSON plans are inches. Existing decks are never overwritten.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import tempfile

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def text_sha(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def write_json(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=path.name + ".", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.write("\n")
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def save_atomic(prs, out):
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".pptx", dir=str(out.parent))
    os.close(fd)
    try:
        prs.save(tmp)
        os.replace(tmp, out)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def placeholder_info(shape):
    if not shape.is_placeholder:
        return None
    pf = shape.placeholder_format
    return {"idx": pf.idx, "type": getattr(pf.type, "name", str(pf.type))}


def shape_info(shape):
    info = {
        "shape_id": shape.shape_id,
        "name": shape.name,
        "shape_type": str(shape.shape_type),
        "left_emu": int(shape.left),
        "top_emu": int(shape.top),
        "width_emu": int(shape.width),
        "height_emu": int(shape.height),
        "placeholder": placeholder_info(shape),
        "text": shape.text if getattr(shape, "has_text_frame", False) else "",
    }
    try:
        info["image_sha256"] = hashlib.sha256(shape.image.blob).hexdigest()
        info["crop"] = [float(shape.crop_left), float(shape.crop_top), float(shape.crop_right), float(shape.crop_bottom)]
    except (AttributeError, ValueError):
        pass
    if getattr(shape, "has_table", False):
        info["table"] = [[cell.text for cell in row.cells] for row in shape.table.rows]
    return info


def protected_part_hashes(prs):
    prefixes = ("/ppt/slideMasters/", "/ppt/slideLayouts/", "/ppt/theme/", "/ppt/notesMasters/")
    result = {}
    for part in prs.part.package.iter_parts():
        name = str(part.partname)
        if name.startswith(prefixes):
            result[name] = hashlib.sha256(part.blob).hexdigest()
    return result


def inspect_object(prs):
    slides = []
    for index, slide in enumerate(prs.slides, 1):
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({
            "display_index": index,
            "slide_id": int(slide.slide_id),
            "slide_part": str(slide.part.partname),
            "layout_name": slide.slide_layout.name,
            "hidden": bool(slide._element.get("show") == "0"),
            "notes": notes,
            "shapes": [shape_info(shape) for shape in slide.shapes],
        })
    return {
        "slide_count": len(slides),
        "slide_width_emu": int(prs.slide_width),
        "slide_height_emu": int(prs.slide_height),
        "slides": slides,
        "protected_part_sha256": protected_part_hashes(prs),
    }


def inspect_file(path):
    prs = Presentation(path)
    result = inspect_object(prs)
    result.update({"path": str(Path(path).resolve()), "sha256": sha256(path)})
    return result


def remove_slide_at(prs, zero_index):
    slide_id = prs.slides._sldIdLst[zero_index]
    rel_id = slide_id.rId
    prs.slides._sldIdLst.remove(slide_id)
    prs.part.drop_rel(rel_id)


def remove_all_slides(prs):
    for index in range(len(prs.slides) - 1, -1, -1):
        remove_slide_at(prs, index)


def select_layout(prs, spec):
    if "layout_index" in spec:
        index = int(spec["layout_index"])
        if not 0 <= index < len(prs.slide_layouts):
            raise ValueError(f"layout_index out of range: {index}")
        return prs.slide_layouts[index]
    if spec.get("layout_name"):
        matches = [x for x in prs.slide_layouts if x.name == spec["layout_name"]]
        if len(matches) != 1:
            raise ValueError(f"layout_name must match exactly once: {spec['layout_name']}")
        return matches[0]
    best, best_score = None, None
    for layout in prs.slide_layouts:
        types = [getattr(p.placeholder_format.type, "name", "") for p in layout.placeholders]
        has_title = any(x in types for x in ("TITLE", "CENTER_TITLE"))
        has_body = any(x in types for x in ("BODY", "OBJECT", "TEXT"))
        score = (0 if has_title and has_body else 10, len(types))
        if best_score is None or score < best_score:
            best, best_score = layout, score
    if best is None:
        raise ValueError("template has no slide layouts")
    return best


def set_paragraphs(text_frame, items):
    text_frame.clear()
    text_frame.word_wrap = True
    if isinstance(items, str):
        items = [items]
    if not items:
        text_frame.paragraphs[0].text = ""
        return
    for index, item in enumerate(items):
        data = {"text": item} if isinstance(item, str) else item
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        paragraph.text = str(data.get("text", ""))
        paragraph.level = int(data.get("level", 0))


def body_placeholder(slide):
    candidates = []
    for shape in slide.placeholders:
        kind = getattr(shape.placeholder_format.type, "name", "")
        if kind in ("BODY", "OBJECT", "TEXT"):
            candidates.append(shape)
    if not candidates:
        return None
    return sorted(candidates, key=lambda x: (x.top, x.left))[0]


def add_picture_contain(slide, image_path, box):
    if len(box) != 4 or float(box[2]) <= 0 or float(box[3]) <= 0:
        raise ValueError("image box must be [left, top, positive width, positive height] in inches")
    image_path = Path(image_path)
    if not image_path.is_file():
        raise FileNotFoundError(image_path)
    left, top, width, height = [float(x) for x in box]
    with Image.open(image_path) as im:
        pixel_width, pixel_height = im.size
    if pixel_width <= 0 or pixel_height <= 0:
        raise ValueError(f"invalid image dimensions: {image_path}")
    scale = min(width / pixel_width, height / pixel_height)
    draw_width, draw_height = pixel_width * scale, pixel_height * scale
    draw_left = left + (width - draw_width) / 2
    draw_top = top + (height - draw_height) / 2
    picture = slide.shapes.add_picture(
        str(image_path), Inches(draw_left), Inches(draw_top),
        width=Inches(draw_width), height=Inches(draw_height),
    )
    return picture, {
        "path": str(image_path.resolve()),
        "sha256": sha256(image_path),
        "target_shape": picture.name,
        "source_pixel_size": [pixel_width, pixel_height],
        "placed_box_inches": [draw_left, draw_top, draw_width, draw_height],
        "crop": [0.0, 0.0, 0.0, 0.0],
    }


def add_planned_slide(prs, spec):
    slide = prs.slides.add_slide(select_layout(prs, spec))
    targets = {}
    if slide.shapes.title is not None and spec.get("title") is not None:
        slide.shapes.title.text = str(spec.get("title", ""))
        targets["title"] = slide.shapes.title.name
    body = body_placeholder(slide)
    bullets = spec.get("bullets", [])
    if body is not None:
        set_paragraphs(body.text_frame, bullets)
        targets["body"] = body.name
    elif bullets:
        box = spec.get("body_box", [0.7, 1.45, prs.slide_width / 914400 - 1.4, prs.slide_height / 914400 - 2.1])
        if len(box) != 4:
            raise ValueError("body_box must have four inch coordinates")
        body = slide.shapes.add_textbox(*[Inches(float(x)) for x in box])
        body.name = str(spec.get("body_shape_name", "evidence_body"))
        set_paragraphs(body.text_frame, bullets)
        targets["body"] = body.name
    assets = []
    for image in spec.get("images", []):
        picture, asset = add_picture_contain(slide, image["path"], image["box"])
        if image.get("name"):
            picture.name = str(image["name"])
            asset["target_shape"] = picture.name
        asset["evidence_ids"] = list(image.get("evidence_ids", []))
        if image.get("caption"):
            left, top, width, height = [float(x) for x in image["box"]]
            caption = slide.shapes.add_textbox(Inches(left), Inches(top + height + 0.03), Inches(width), Inches(0.32))
            caption.name = str(image.get("caption_shape_name", picture.name + "_caption"))
            caption.text_frame.text = str(image["caption"])
            for paragraph in caption.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
            asset["caption_shape"] = caption.name
            asset["caption"] = str(image["caption"])
        assets.append(asset)
    notes = spec.get("notes", "")
    if isinstance(notes, list):
        notes = "\n".join(str(x) for x in notes)
    slide.notes_slide.notes_text_frame.text = str(notes)
    return slide, targets, assets


def evidence_map(prs, plan, deck_path):
    planned = plan.get("slides", [])
    if len(planned) != len(prs.slides):
        raise ValueError("evidence plan must contain exactly one entry per final display slide")
    records, seen_evidence = [], set()
    for offset, (slide, spec) in enumerate(zip(prs.slides, planned), 1):
        evidence = spec.get("evidence", [])
        for item in evidence:
            if not item.get("id") or not item.get("source_id"):
                raise ValueError("each evidence item requires id and source_id")
            if item["id"] in seen_evidence:
                raise ValueError(f"duplicate evidence id: {item['id']}")
            seen_evidence.add(item["id"])
        slide_evidence_ids = [x["id"] for x in evidence]
        claims = []
        title_ids = spec.get("title_evidence_ids", slide_evidence_ids)
        if spec.get("title"):
            claims.append({"claim_text": str(spec["title"]), "target_shape": "title", "evidence_ids": title_ids})
        for item in spec.get("bullets", []):
            data = {"text": item} if isinstance(item, str) else item
            claims.append({
                "claim_text": str(data.get("text", "")),
                "target_shape": "body",
                "evidence_ids": list(data.get("evidence_ids", slide_evidence_ids)),
            })
        notes = spec.get("notes", "")
        if isinstance(notes, list):
            notes = "\n".join(str(x) for x in notes)
        actual_text = "\n".join(x.text for x in slide.shapes if getattr(x, "has_text_frame", False))
        actual_notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        records.append({
            "display_index": offset,
            "slide_key": spec.get("key", f"s{offset:02d}"),
            "slide_id": int(slide.slide_id),
            "slide_part": str(slide.part.partname),
            "role": spec.get("role", ""),
            "section": spec.get("section", "main"),
            "seconds": spec.get("seconds"),
            "audience_purpose": spec.get("audience_purpose", ""),
            "evidence_strength": spec.get("evidence_strength", ""),
            "transition": spec.get("transition", ""),
            "qa_ids": list(spec.get("qa_ids", [])),
            "title": slide.shapes.title.text if slide.shapes.title is not None else "",
            "actual_slide_text": actual_text,
            "actual_notes": actual_notes,
            "claims": claims,
            "notes_evidence_ids": list(spec.get("notes_evidence_ids", slide_evidence_ids)),
            "assets": spec.get("_assets", []),
            "evidence": evidence,
            "uncertainty": list(spec.get("uncertainty", [])),
        })
    return {
        "schema_version": "slide-evidence/v1",
        "deck_path": str(Path(deck_path).resolve()),
        "deck_sha256": sha256(deck_path),
        "slides": records,
        "limitations": ["String and locator checks do not certify scientific interpretation; compare claims with cited source regions visually."],
    }


def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def command_inspect(args):
    result = inspect_file(args.deck)
    write_json(args.out, result)
    print(json.dumps({"out": args.out, "slide_count": result["slide_count"], "sha256": result["sha256"]}))


def command_build(args):
    plan = load_json(args.plan)
    template = Path(args.template or plan.get("template", ""))
    if not template.is_file():
        raise FileNotFoundError(f"actual template required: {template}")
    if template.resolve() == Path(args.out).resolve():
        raise ValueError("refusing to overwrite the template")
    prs = Presentation(template)
    remove_all_slides(prs)
    for spec in plan.get("slides", []):
        _, _, assets = add_planned_slide(prs, spec)
        spec["_assets"] = assets
    save_atomic(prs, args.out)
    result = inspect_file(args.out)
    if args.expected_slides is not None and result["slide_count"] != args.expected_slides:
        raise ValueError(f"expected {args.expected_slides} slides, built {result['slide_count']}")
    write_json(args.inspection_out, result)
    if args.evidence_out:
        write_json(args.evidence_out, evidence_map(prs, plan, args.out))
    print(json.dumps({"deck": args.out, "sha256": result["sha256"], "slides": result["slide_count"]}))


def find_slide(prs, operation):
    if "slide_id" in operation:
        matches = [x for x in prs.slides if int(x.slide_id) == int(operation["slide_id"])]
        if len(matches) != 1:
            raise ValueError(f"slide_id not found exactly once: {operation['slide_id']}")
        return matches[0]
    index = int(operation["display_index"])
    if not 1 <= index <= len(prs.slides):
        raise ValueError(f"display_index out of range: {index}")
    return prs.slides[index - 1]


def find_shape(slide, operation):
    if operation.get("shape_name"):
        matches = [x for x in slide.shapes if x.name == operation["shape_name"]]
    elif "placeholder_idx" in operation:
        matches = [x for x in slide.placeholders if x.placeholder_format.idx == int(operation["placeholder_idx"])]
    else:
        raise ValueError("edit requires shape_name or placeholder_idx")
    if len(matches) != 1:
        raise ValueError("shape target did not match exactly once")
    return matches[0]


def replace_in_runs(shape, old, new):
    if not getattr(shape, "has_text_frame", False):
        raise ValueError("target has no text frame")
    count = 0
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if old in run.text:
                count += run.text.count(old)
                run.text = run.text.replace(old, new)
    if count == 0:
        raise ValueError("old text was not contained in a single run; refusing to flatten rich formatting")
    return count


def command_edit(args):
    job = load_json(args.job)
    base = Path(args.base or job.get("base", ""))
    if not base.is_file():
        raise FileNotFoundError(f"actual starting deck required: {base}")
    if base.resolve() == Path(args.out).resolve():
        raise ValueError("refusing to overwrite the starting deck")
    expected = job.get("base_sha256")
    actual = sha256(base)
    if expected and expected != actual:
        raise ValueError("stale edit job: base_sha256 does not match")
    prs = Presentation(base)
    changes = []
    for operation in job.get("edits", []):
        slide = find_slide(prs, operation)
        slide_id = int(slide.slide_id)
        if "notes" in operation:
            notes = operation["notes"]
            if isinstance(notes, list):
                notes = "\n".join(str(x) for x in notes)
            slide.notes_slide.notes_text_frame.text = str(notes)
            changes.append({"slide_id": slide_id, "kind": "notes"})
        if any(k in operation for k in ("shape_name", "placeholder_idx")):
            shape = find_shape(slide, operation)
            old_hash = operation.get("expected_text_sha256")
            if old_hash and old_hash != text_sha(shape.text):
                raise ValueError(f"stale shape text on slide_id {slide_id}: {shape.name}")
            if "text" in operation or "paragraphs" in operation:
                set_paragraphs(shape.text_frame, operation.get("paragraphs", operation.get("text", "")))
                changes.append({"slide_id": slide_id, "shape": shape.name, "kind": "set_text"})
            for replacement in operation.get("replace", []):
                count = replace_in_runs(shape, replacement["old"], replacement["new"])
                changes.append({"slide_id": slide_id, "shape": shape.name, "kind": "replace_runs", "count": count})
        for image in operation.get("add_images", []):
            _, asset = add_picture_contain(slide, image["path"], image["box"])
            changes.append({"slide_id": slide_id, "kind": "add_image", "asset_sha256": asset["sha256"]})
    for index in sorted(job.get("remove_display_indexes", []), reverse=True):
        if not 1 <= int(index) <= len(prs.slides):
            raise ValueError(f"remove display index out of range: {index}")
        removed = int(prs.slides[int(index) - 1].slide_id)
        remove_slide_at(prs, int(index) - 1)
        changes.append({"slide_id": removed, "kind": "remove_slide"})
    for spec in job.get("add_slides", []):
        slide, _, assets = add_planned_slide(prs, spec)
        spec["_assets"] = assets
        changes.append({"slide_id": int(slide.slide_id), "kind": "add_slide"})
    if job.get("reorder_slide_ids"):
        order = [int(x) for x in job["reorder_slide_ids"]]
        current = [int(x.slide_id) for x in prs.slides]
        if len(order) != len(set(order)) or set(order) != set(current):
            raise ValueError("reorder_slide_ids must be a permutation of final slide IDs")
        elements = {int(prs.slides[i].slide_id): prs.slides._sldIdLst[i] for i in range(len(prs.slides))}
        for element in list(prs.slides._sldIdLst):
            prs.slides._sldIdLst.remove(element)
        for slide_id in order:
            prs.slides._sldIdLst.append(elements[slide_id])
        changes.append({"kind": "reorder", "slide_ids": order})
    save_atomic(prs, args.out)
    inspection = inspect_file(args.out)
    write_json(args.inspection_out, inspection)
    change_record = {
        "base_path": str(base.resolve()), "base_sha256": actual,
        "deck_path": str(Path(args.out).resolve()), "deck_sha256": inspection["sha256"],
        "job_sha256": sha256(args.job), "reason": job.get("reason", ""), "changes": changes,
    }
    write_json(args.changes_out, change_record)
    if args.evidence_plan and args.evidence_out:
        write_json(args.evidence_out, evidence_map(prs, load_json(args.evidence_plan), args.out))
    print(json.dumps({"deck": args.out, "sha256": inspection["sha256"], "slides": inspection["slide_count"], "changes": len(changes)}))


def command_bind(args):
    prs = Presentation(args.deck)
    result = evidence_map(prs, load_json(args.plan), args.deck)
    write_json(args.out, result)
    print(json.dumps({"out": args.out, "slides": len(result["slides"]), "deck_sha256": result["deck_sha256"]}))


def command_diff(args):
    before, after = inspect_file(args.before), inspect_file(args.after)
    old = {x["slide_id"]: x for x in before["slides"]}
    new = {x["slide_id"]: x for x in after["slides"]}
    rows = []
    for slide_id in sorted(set(old) | set(new)):
        if slide_id not in old:
            status = "added"
        elif slide_id not in new:
            status = "removed"
        else:
            status = "unchanged" if json.dumps(old[slide_id], sort_keys=True) == json.dumps(new[slide_id], sort_keys=True) else "changed"
        rows.append({
            "slide_id": slide_id, "status": status,
            "before_display_index": old.get(slide_id, {}).get("display_index"),
            "after_display_index": new.get(slide_id, {}).get("display_index"),
            "before": old.get(slide_id), "after": new.get(slide_id),
        })
    old_parts, new_parts = before["protected_part_sha256"], after["protected_part_sha256"]
    protected_changes = []
    for part in sorted(set(old_parts) | set(new_parts)):
        if old_parts.get(part) == new_parts.get(part):
            continue
        status = "added" if part not in old_parts else ("removed" if part not in new_parts else "modified")
        protected_changes.append({"part": part, "status": status, "before_sha256": old_parts.get(part), "after_sha256": new_parts.get(part)})
    existing_parts_unchanged = all(old_parts[k] == new_parts.get(k) for k in old_parts)
    result = {
        "before_sha256": before["sha256"], "after_sha256": after["sha256"],
        "before_slide_count": before["slide_count"], "after_slide_count": after["slide_count"],
        "slide_size_unchanged": (before["slide_width_emu"], before["slide_height_emu"]) == (after["slide_width_emu"], after["slide_height_emu"]),
        "protected_parts_unchanged": old_parts == new_parts,
        "existing_protected_parts_unchanged": existing_parts_unchanged,
        "changed_protected_parts": [x["part"] for x in protected_changes],
        "protected_part_changes": protected_changes,
        "slides": rows,
    }
    write_json(args.out, result)
    print(json.dumps({"out": args.out, "changed": sum(x["status"] == "changed" for x in rows), "added": sum(x["status"] == "added" for x in rows), "removed": sum(x["status"] == "removed" for x in rows), "protected_parts_unchanged": result["protected_parts_unchanged"], "existing_protected_parts_unchanged": existing_parts_unchanged}))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    ins = sub.add_parser("inspect")
    ins.add_argument("--deck", required=True)
    ins.add_argument("--out", required=True)
    ins.set_defaults(func=command_inspect)
    build = sub.add_parser("build")
    build.add_argument("--template")
    build.add_argument("--plan", required=True)
    build.add_argument("--out", required=True)
    build.add_argument("--expected-slides", type=int)
    build.add_argument("--inspection-out", required=True)
    build.add_argument("--evidence-out")
    build.set_defaults(func=command_build)
    edit = sub.add_parser("edit")
    edit.add_argument("--base")
    edit.add_argument("--job", required=True)
    edit.add_argument("--out", required=True)
    edit.add_argument("--inspection-out", required=True)
    edit.add_argument("--changes-out", required=True)
    edit.add_argument("--evidence-plan")
    edit.add_argument("--evidence-out")
    edit.set_defaults(func=command_edit)
    bind = sub.add_parser("bind")
    bind.add_argument("--deck", required=True)
    bind.add_argument("--plan", required=True)
    bind.add_argument("--out", required=True)
    bind.set_defaults(func=command_bind)
    diff = sub.add_parser("diff")
    diff.add_argument("--before", required=True)
    diff.add_argument("--after", required=True)
    diff.add_argument("--out", required=True)
    diff.set_defaults(func=command_diff)
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
