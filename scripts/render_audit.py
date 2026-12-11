#!/usr/bin/env python3
"""Really render a final PPTX to PDF/PNG and emit a hash-bound technical audit."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import zipfile

import fitz
from PIL import Image, ImageDraw, ImageStat
from pptx import Presentation

from deck_tool import inspect_file, sha256, write_json


def normalized_tokens(text):
    return re.findall(r"[\w]+", text.casefold(), flags=re.UNICODE)


def run_command(command, timeout):
    return subprocess.run(command, text=True, capture_output=True, timeout=timeout, check=False)


def make_contact_sheet(preview_paths, out):
    if not preview_paths:
        raise ValueError("no previews for contact sheet")
    thumb_w, thumb_h, label_h, columns = 400, 225, 26, 3
    rows = (len(preview_paths) + columns - 1) // columns
    sheet = Image.new("RGB", (columns * thumb_w, rows * (thumb_h + label_h)), "#d9d9d9")
    draw = ImageDraw.Draw(sheet)
    for index, path in enumerate(preview_paths):
        with Image.open(path) as source:
            image = source.convert("RGB")
            image.thumbnail((thumb_w - 8, thumb_h - 8))
            x = (index % columns) * thumb_w + (thumb_w - image.width) // 2
            y0 = (index // columns) * (thumb_h + label_h)
            y = y0 + (thumb_h - image.height) // 2
            sheet.paste(image, (x, y))
        draw.text(((index % columns) * thumb_w + 8, y0 + thumb_h + 4), f"Slide {index + 1}", fill="black")
    sheet.save(out)


def inspect_layout(deck, pdf_doc, allow_missing_notes):
    prs = Presentation(deck)
    inspection = inspect_file(deck)
    errors, warnings = [], []
    width, height = int(prs.slide_width), int(prs.slide_height)
    missing_notes, out_of_bounds, placeholders, small_fonts = [], [], [], []
    declared_fonts = set()
    slide_texts = []
    placeholder_pattern = re.compile(r"click to add|单击此处|^\s*todo\b|lorem ipsum|^\s*placeholder\s*$", re.I)
    for slide_index, slide in enumerate(prs.slides, 1):
        texts = []
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if not notes and not allow_missing_notes:
            missing_notes.append(slide_index)
        for shape in slide.shapes:
            if shape.left < -1000 or shape.top < -1000 or shape.left + shape.width > width + 1000 or shape.top + shape.height > height + 1000:
                out_of_bounds.append({"slide": slide_index, "shape": shape.name, "box_emu": [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]})
            if getattr(shape, "has_text_frame", False):
                texts.append(shape.text)
                if placeholder_pattern.search(shape.text):
                    placeholders.append({"slide": slide_index, "shape": shape.name, "text": shape.text[:200]})
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.name:
                            declared_fonts.add(run.font.name)
                        if run.font.size and run.font.size.pt < 10 and run.text.strip():
                            small_fonts.append({"slide": slide_index, "shape": shape.name, "size_pt": run.font.size.pt, "text": run.text[:100]})
        slide_texts.append("\n".join(texts))
    if missing_notes:
        errors.append({"code": "missing_notes", "slides": missing_notes})
    if placeholders:
        errors.append({"code": "placeholder_text", "items": placeholders})
    if out_of_bounds:
        warnings.append({"code": "shape_outside_slide", "items": out_of_bounds, "message": "Confirm deliberate bleed/backgrounds in PNG previews."})
    if small_fonts:
        warnings.append({"code": "very_small_text", "items": small_fonts})
    if len(pdf_doc) != len(prs.slides):
        errors.append({"code": "pdf_slide_count_mismatch", "pptx": len(prs.slides), "pdf": len(pdf_doc)})
    text_signals = []
    for index in range(min(len(pdf_doc), len(slide_texts))):
        pdf_text = pdf_doc[index].get_text("text")
        ppt_tokens = normalized_tokens(slide_texts[index])
        pdf_tokens = set(normalized_tokens(pdf_text))
        missing = sorted({x for x in ppt_tokens if len(x) > 2 and x not in pdf_tokens})
        if missing:
            text_signals.append({"slide": index + 1, "missing_token_sample": missing[:30], "message": "Inspect the render; extraction and vectorization can also cause this signal."})
        page = pdf_doc[index]
        deck_ratio = width / height
        pdf_ratio = page.rect.width / page.rect.height
        if abs(deck_ratio - pdf_ratio) / deck_ratio > 0.01:
            errors.append({"code": "aspect_ratio_mismatch", "slide": index + 1, "deck_ratio": deck_ratio, "pdf_ratio": pdf_ratio})
    if text_signals:
        warnings.append({"code": "ppt_pdf_text_difference", "items": text_signals})
    pdf_fonts = sorted({str(font[3]) for page in pdf_doc for font in page.get_fonts(full=True) if len(font) > 3})
    return inspection, errors, warnings, slide_texts, sorted(declared_fonts), pdf_fonts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--pdf-name", default="presentation.pdf")
    parser.add_argument("--preview-dir", default="previews")
    parser.add_argument("--report-out", required=True)
    parser.add_argument("--expected-slides", type=int)
    parser.add_argument("--dpi", type=int, default=120)
    parser.add_argument("--timeout", type=int, default=150)
    parser.add_argument("--allow-missing-notes", action="store_true")
    args = parser.parse_args()
    deck = Path(args.deck)
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    report = {"schema_version": "render-audit/v1", "deck_path": str(deck.resolve()), "deck_sha256": None, "status": "failed", "errors": [], "warnings": []}
    try:
        if not deck.is_file():
            raise FileNotFoundError(deck)
        report["deck_sha256"] = sha256(deck)
        with zipfile.ZipFile(deck) as archive:
            bad = archive.testzip()
            if bad:
                raise ValueError(f"corrupt PPTX member: {bad}")
        office = shutil.which("soffice") or shutil.which("libreoffice")
        if not office:
            raise RuntimeError("LibreOffice/soffice is not available")
        version = run_command([office, "--version"], 20)
        report["renderer"] = {"executable": office, "version": (version.stdout or version.stderr).strip(), "dpi_png": args.dpi}
        preview_dir = Path(args.preview_dir)
        if not preview_dir.is_absolute():
            preview_dir = output_dir / preview_dir
        preview_dir.mkdir(parents=True, exist_ok=True)
        for stale in preview_dir.glob("slide-*.png"):
            if stale.is_file():
                stale.unlink()
        pdf_path = output_dir / args.pdf_name
        with tempfile.TemporaryDirectory(prefix="render-", dir=str(output_dir)) as tmp:
            profile = Path(tmp) / "profile"
            convert_dir = Path(tmp) / "converted"
            convert_dir.mkdir()
            command = [office, "--headless", f"-env:UserInstallation={profile.resolve().as_uri()}", "--convert-to", "pdf", "--outdir", str(convert_dir), str(deck.resolve())]
            completed = run_command(command, args.timeout)
            report["render_command"] = command
            report["render_returncode"] = completed.returncode
            report["render_stdout"] = completed.stdout[-4000:]
            report["render_stderr"] = completed.stderr[-4000:]
            if completed.returncode != 0:
                raise RuntimeError(f"renderer exited {completed.returncode}: {completed.stderr[-1000:]}")
            produced = convert_dir / (deck.stem + ".pdf")
            if not produced.is_file() or produced.stat().st_size < 100:
                raise RuntimeError("renderer did not produce a nonempty PDF")
            shutil.copyfile(produced, pdf_path)
        if pdf_path.read_bytes()[:4] != b"%PDF":
            raise ValueError("export is not a PDF")
        pdf_doc = fitz.open(pdf_path)
        if args.expected_slides is not None and len(pdf_doc) != args.expected_slides:
            report["errors"].append({"code": "unexpected_slide_count", "expected": args.expected_slides, "actual": len(pdf_doc)})
        inspection, errors, warnings, _, declared_fonts, pdf_fonts = inspect_layout(deck, pdf_doc, args.allow_missing_notes)
        report["errors"].extend(errors)
        report["warnings"].extend(warnings)
        report["slide_count"] = inspection["slide_count"]
        report["pdf_page_count"] = len(pdf_doc)
        report["declared_run_fonts"] = declared_fonts
        report["pdf_fonts"] = pdf_fonts
        report["inspection_sha256_source"] = inspection["sha256"]
        previews, blank_signals = [], []
        matrix = fitz.Matrix(args.dpi / 72.0, args.dpi / 72.0)
        for index, page in enumerate(pdf_doc, 1):
            target = preview_dir / f"slide-{index:03d}.png"
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            pix.save(target)
            with Image.open(target) as im:
                stat = ImageStat.Stat(im.convert("L"))
                if stat.var[0] < 1.0:
                    blank_signals.append(index)
            previews.append(target)
        if blank_signals:
            report["warnings"].append({"code": "near_blank_render", "slides": blank_signals})
        if len(previews) != len(pdf_doc) or any(not x.is_file() or x.stat().st_size < 100 for x in previews):
            report["errors"].append({"code": "missing_or_empty_previews"})
        contact_sheet = output_dir / "contact_sheet.png"
        make_contact_sheet(previews, contact_sheet)
        pdf_doc.close()
        report["pdf"] = {"path": str(pdf_path.resolve()), "sha256": sha256(pdf_path), "bytes": pdf_path.stat().st_size}
        report["previews"] = [{"display_index": i, "path": str(p.resolve()), "sha256": sha256(p)} for i, p in enumerate(previews, 1)]
        report["contact_sheet"] = {"path": str(contact_sheet.resolve()), "sha256": sha256(contact_sheet)}
        report["status"] = "failed" if report["errors"] else ("warnings" if report["warnings"] else "passed")
        write_json(args.report_out, report)
        print(json.dumps({"status": report["status"], "deck_sha256": report["deck_sha256"], "slides": report.get("slide_count"), "errors": len(report["errors"]), "warnings": len(report["warnings"]), "report": args.report_out}, ensure_ascii=False))
        if report["errors"]:
            raise SystemExit(2)
    except SystemExit:
        raise
    except Exception as exc:
        report["errors"].append({"code": "render_runtime_failure", "message": str(exc), "type": type(exc).__name__})
        write_json(args.report_out, report)
        print(json.dumps({"status": "failed", "error": str(exc), "report": args.report_out}, ensure_ascii=False))
        raise SystemExit(1)


if __name__ == "__main__":
    main()
