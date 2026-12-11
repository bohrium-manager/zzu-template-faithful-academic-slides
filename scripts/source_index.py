#!/usr/bin/env python3
"""Index real PDF pages/blocks and render evidence clips. No scientific interpretation."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import tempfile

import fitz


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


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


def pdf_spec(value):
    if "=" in value:
        source_id, path = value.split("=", 1)
    else:
        path = value
        source_id = "SRC-" + hashlib.sha256(str(Path(path).resolve()).encode()).hexdigest()[:8]
    if not source_id or not path:
        raise ValueError("PDF must be PATH or SOURCE_ID=PATH")
    return source_id, Path(path)


def index_pdfs(args):
    sources, pages, warnings = [], [], []
    seen = set()
    for spec in args.pdf:
        source_id, path = pdf_spec(spec)
        if source_id in seen:
            raise ValueError(f"duplicate source_id: {source_id}")
        seen.add(source_id)
        if not path.is_file():
            raise FileNotFoundError(path)
        digest = sha256(path)
        doc = fitz.open(path)
        if doc.needs_pass:
            raise ValueError(f"encrypted PDF requires a password: {path}")
        source = {
            "source_id": source_id,
            "path": str(path.resolve()),
            "sha256": digest,
            "page_count": len(doc),
            "metadata": doc.metadata or {},
        }
        sources.append(source)
        for page_index, page in enumerate(doc):
            page_no = page_index + 1
            blocks = []
            for block_no, block in enumerate(page.get_text("blocks", sort=False)):
                if len(block) < 7 or block[6] != 0:
                    continue
                text = str(block[4]).strip()
                if not text:
                    continue
                blocks.append({
                    "block_id": f"{source_id}:p{page_no:04d}:b{block_no:03d}",
                    "bbox": [round(float(x), 3) for x in block[:4]],
                    "bbox_units": "PDF points",
                    "bbox_origin": "top-left",
                    "raw_text": text,
                    "extraction": "native-text",
                })
            text = page.get_text("text", sort=False)
            if len(text.strip()) < 40:
                warnings.append({
                    "code": "low_native_text",
                    "source_id": source_id,
                    "pdf_page": page_no,
                    "message": "Render and OCR this page if it contains required evidence; verify numbers visually.",
                })
            pages.append({
                "source_id": source_id,
                "source_sha256": digest,
                "pdf_page": page_no,
                "page_index": page_index,
                "width_pt": float(page.rect.width),
                "height_pt": float(page.rect.height),
                "text": text,
                "blocks": blocks,
            })
        doc.close()
    result = {
        "schema_version": "source-index/v1",
        "pymupdf_version": fitz.VersionBind,
        "sources": sources,
        "pages": pages,
        "warnings": warnings,
        "limitations": [
            "Native PDF extraction order may not follow multi-column reading order.",
            "OCR is not inferred or fabricated; low-text pages require separate OCR and visual verification.",
        ],
    }
    write_json(args.out, result)
    print(json.dumps({"out": str(args.out), "sources": len(sources), "pages": len(pages), "warnings": len(warnings)}, ensure_ascii=False))


def render_clip(args):
    path = Path(args.pdf)
    if not path.is_file():
        raise FileNotFoundError(path)
    doc = fitz.open(path)
    if not 1 <= args.page <= len(doc):
        raise ValueError(f"page must be in 1..{len(doc)}")
    page = doc[args.page - 1]
    clip = None
    if args.bbox:
        vals = [float(x) for x in args.bbox.split(",")]
        if len(vals) != 4:
            raise ValueError("bbox must be x0,y0,x1,y1 in PDF points")
        requested = fitz.Rect(*vals)
        clip = requested & page.rect
        if clip.is_empty or clip.width <= 0 or clip.height <= 0:
            raise ValueError("bbox does not intersect the PDF page")
    matrix = fitz.Matrix(args.dpi / 72.0, args.dpi / 72.0)
    pix = page.get_pixmap(matrix=matrix, clip=clip, alpha=False)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    pix.save(out)
    record = {
        "source_path": str(path.resolve()),
        "source_sha256": sha256(path),
        "pdf_page": args.page,
        "page_index": args.page - 1,
        "requested_bbox_pt": [float(x) for x in args.bbox.split(",")] if args.bbox else None,
        "rendered_bbox_pt": list(clip) if clip is not None else list(page.rect),
        "dpi": args.dpi,
        "asset_path": str(out.resolve()),
        "asset_sha256": sha256(out),
        "width_px": pix.width,
        "height_px": pix.height,
        "extraction": "rendered-pdf-clip",
    }
    write_json(str(out) + ".json", record)
    print(json.dumps(record, ensure_ascii=False))
    doc.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    idx = sub.add_parser("index")
    idx.add_argument("--pdf", action="append", required=True, help="PATH or SOURCE_ID=PATH; repeat for multiple PDFs")
    idx.add_argument("--out", required=True)
    idx.set_defaults(func=index_pdfs)
    clip = sub.add_parser("clip")
    clip.add_argument("--pdf", required=True)
    clip.add_argument("--page", type=int, required=True, help="one-based PDF page")
    clip.add_argument("--bbox", help="x0,y0,x1,y1 in PDF points; omit for full page")
    clip.add_argument("--dpi", type=int, default=200)
    clip.add_argument("--out", required=True)
    clip.set_defaults(func=render_clip)
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
