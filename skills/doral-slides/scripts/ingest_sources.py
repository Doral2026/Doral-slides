#!/usr/bin/env python3
"""Doral Slides - Multi-source document and image asset intake utility."""

# Copyright (c) 2026 Doral · MIT · github.com/Doral2026/doral-slides
__author__ = "Doral"

import argparse
import json
from pathlib import Path
from typing import Any, Dict, List

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}
TEXT_EXTS = {".md", ".txt", ".csv", ".tsv", ".json", ".yaml", ".yml"}


def inspect_image(path: Path) -> Dict[str, Any]:
    info: Dict[str, Any] = {"path": str(path), "name": path.name, "type": "image"}
    try:
        from PIL import Image

        with Image.open(path) as img:
            w, h = img.size
        ratio = round(w / h, 3) if h else 1.0
        if ratio >= 1.35:
            orientation = "landscape"
            recommended = ["cover", "image_split", "image_gallery"]
        elif ratio <= 0.85:
            orientation = "portrait"
            recommended = ["image_split", "image_gallery"]
        else:
            orientation = "square"
            recommended = ["image_split", "image_gallery"]
        info.update(
            {
                "width": w,
                "height": h,
                "aspect_ratio": ratio,
                "orientation": orientation,
                "recommended_layouts": recommended,
            }
        )
    except Exception as exc:
        info["error"] = f"Failed to inspect image: {exc}"
    return info


def extract_document(path: Path, max_chars: int = 30000) -> Dict[str, Any]:
    ext = path.suffix.lower()
    result: Dict[str, Any] = {"path": str(path), "name": path.name, "type": "document", "format": ext}
    text = ""
    try:
        if ext in TEXT_EXTS:
            text = path.read_text(encoding="utf-8", errors="replace")
        elif ext == ".pdf":
            from pypdf import PdfReader

            reader = PdfReader(str(path))
            pages = []
            for idx, page in enumerate(reader.pages, 1):
                pages.append(f"[Page {idx}]\n{(page.extract_text() or '').strip()}")
            text = "\n\n".join(pages)
            result["page_count"] = len(reader.pages)
        elif ext == ".docx":
            import docx

            doc = docx.Document(str(path))
            parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(c.text.strip() for c in row.cells))
            text = "\n".join(parts)
        elif ext == ".xlsx":
            import openpyxl

            wb = openpyxl.load_workbook(str(path), data_only=True)
            sheets = []
            for name in wb.sheetnames:
                ws = wb[name]
                rows = []
                for r in ws.iter_rows(values_only=True):
                    vals = ["" if v is None else str(v) for v in r]
                    if any(vals):
                        rows.append(" | ".join(vals))
                sheets.append(f"[Sheet: {name}]\n" + "\n".join(rows[:120]))
            text = "\n\n".join(sheets)
        elif ext == ".pptx":
            from pptx import Presentation

            prs = Presentation(str(path))
            slides = []
            for idx, sl in enumerate(prs.slides, 1):
                lines = []
                for sh in sl.shapes:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        lines.append(sh.text_frame.text.strip())
                slides.append(f"[Slide {idx}]\n" + "\n".join(lines))
            text = "\n\n".join(slides)
            result["slide_count"] = len(prs.slides)
        else:
            result["skipped"] = f"Unsupported extension: {ext}"
            return result
    except Exception as exc:
        result["error"] = f"Extraction failed: {exc}"
        return result

    result["char_count"] = len(text)
    result["truncated"] = len(text) > max_chars
    result["content"] = text[:max_chars]
    return result


def collect_paths(inputs: List[str]) -> List[Path]:
    found: List[Path] = []
    for raw in inputs:
        p = Path(raw)
        if p.is_dir():
            for child in sorted(p.rglob("*")):
                if child.is_file() and not child.name.startswith("."):
                    found.append(child)
        elif p.is_file():
            found.append(p)
    return found


def main() -> None:
    parser = argparse.ArgumentParser(description="Ingest source documents and images for Doral Slides.")
    parser.add_argument("inputs", nargs="+", help="Input file paths or directories.")
    parser.add_argument("--out", required=True, help="Output JSON summary path.")
    parser.add_argument("--max-chars", type=int, default=30000, help="Max characters per document.")
    args = parser.parse_args()

    paths = collect_paths(args.inputs)
    documents: List[Dict[str, Any]] = []
    images: List[Dict[str, Any]] = []

    for p in paths:
        if p.suffix.lower() in IMAGE_EXTS:
            images.append(inspect_image(p))
        else:
            documents.append(extract_document(p, max_chars=args.max_chars))

    payload = {
        "total_files": len(paths),
        "document_count": len(documents),
        "image_count": len(images),
        "documents": documents,
        "images": images,
    }

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[OK] Ingested {len(documents)} document(s) and {len(images)} image(s) -> {out_path}")


if __name__ == "__main__":
    main()
