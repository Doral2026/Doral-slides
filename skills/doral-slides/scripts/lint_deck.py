#!/usr/bin/env python3
"""Doral Slides - Deterministic preflight layout and contrast linter."""

# Copyright (c) 2026 Doral · MIT · github.com/Doral2026/Doral-slides
__author__ = "Doral"

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Tuple

VALID_CANVAS = {"16:9", "4:3", "3:4", "1:1", "9:16", "a4"}
VALID_LAYOUTS = {
    "cover",
    "statement",
    "kpi_trio",
    "table",
    "quad_cards",
    "chart_with_insights",
    "roadmap",
    "two_column",
    "image_split",
    "image_gallery",
    "closing",
}
VALID_THEMES = {
    "editorial_navy",
    "swiss_minimal",
    "midnight_tech",
    "warm_editorial",
    "academic_clean",
    "institutional_emerald",
    "bold_studio",
    "zen_wabi",
    "blueprint_mono",
    "soft_saas",
    "keynote_stage",
    "archive_press",
}


def hex_to_rgb(hex_str: str) -> Tuple[int, int, int]:
    h = hex_str.strip().lstrip("#")
    if len(h) != 6:
        raise ValueError(f"Invalid hex color: {hex_str}")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def relative_luminance(hex_str: str) -> float:
    r, g, b = [c / 255.0 for c in hex_to_rgb(hex_str)]

    def lin(v: float) -> float:
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def contrast_ratio(fg: str, bg: str) -> float:
    l1 = relative_luminance(fg)
    l2 = relative_luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def visual_len(text: str) -> int:
    total = 0
    for ch in text:
        total += 2 if ord(ch) > 127 else 1
    return total


def lint_deck(data: Dict[str, Any], base_dir: Path) -> Tuple[List[str], List[str]]:
    errors: List[str] = []
    warnings: List[str] = []

    meta = data.get("meta")
    slides = data.get("slides")
    if not isinstance(meta, dict):
        errors.append("Missing or invalid top-level 'meta' object.")
        return errors, warnings
    if not isinstance(slides, list) or not slides:
        errors.append("Top-level 'slides' must be a non-empty list.")
        return errors, warnings

    canvas = meta.get("canvas", "16:9")
    if canvas not in VALID_CANVAS:
        errors.append(f"Unsupported canvas '{canvas}'. Allowed: {sorted(VALID_CANVAS)}")

    theme = meta.get("theme", "editorial_navy")
    if theme not in VALID_THEMES:
        errors.append(f"Unknown theme '{theme}'. Allowed: {sorted(VALID_THEMES)}")

    overrides = meta.get("theme_overrides") or {}
    if isinstance(overrides, dict):
        for k in ("primary", "accent", "bg_light", "bg_dark", "text_dark", "text_light"):
            if k in overrides:
                try:
                    hex_to_rgb(str(overrides[k]))
                except ValueError:
                    errors.append(f"Invalid hex in theme_overrides.{k}: {overrides[k]}")
        if "text_dark" in overrides and "bg_light" in overrides:
            cr = contrast_ratio(overrides["text_dark"], overrides["bg_light"])
            if cr < 4.5:
                errors.append(f"Low contrast in custom light theme: {cr:.2f}:1 (< 4.5:1)")
        if "text_light" in overrides and "bg_dark" in overrides:
            cr = contrast_ratio(overrides["text_light"], overrides["bg_dark"])
            if cr < 4.5:
                errors.append(f"Low contrast in custom dark theme: {cr:.2f}:1 (< 4.5:1)")

    prev_body_layout = None
    for idx, slide in enumerate(slides, 1):
        sid = slide.get("id", f"slide_{idx}")
        layout = slide.get("layout")
        if layout not in VALID_LAYOUTS:
            errors.append(f"[{sid}] Invalid layout '{layout}'.")
            continue

        title = str(slide.get("title", "")).strip()
        if not title and layout != "statement":
            errors.append(f"[{sid}] Missing required slide title.")
        if visual_len(title) > 66:
            warnings.append(f"[{sid}] Title may wrap onto 2+ lines (visual length {visual_len(title)}).")

        if layout not in {"cover", "statement", "closing"}:
            if layout == prev_body_layout:
                warnings.append(f"[{sid}] Consecutive body slides share layout '{layout}'; consider varying rhythm.")
            prev_body_layout = layout

        content = slide.get("content") or {}
        if not isinstance(content, dict):
            errors.append(f"[{sid}] 'content' must be an object.")
            continue

        # Validate image paths if referenced
        image_paths: List[str] = []
        if isinstance(content.get("image"), str) and content["image"].strip():
            image_paths.append(content["image"].strip())
        if layout == "image_gallery":
            for item in content.get("items") or []:
                if isinstance(item, dict) and item.get("image"):
                    image_paths.append(str(item["image"]).strip())
        for img_raw in image_paths:
            p = Path(img_raw)
            if not p.is_absolute():
                p = base_dir / p
            if not p.exists():
                errors.append(f"[{sid}] Referenced image not found: {img_raw}")

        # Layout-specific integrity checks
        if layout == "kpi_trio":
            metrics = content.get("metrics") or []
            if not (2 <= len(metrics) <= 4):
                errors.append(f"[{sid}] kpi_trio requires 2 to 4 metrics (got {len(metrics)}).")
        elif layout == "table":
            headers = content.get("headers") or []
            rows = content.get("rows") or []
            if not headers or not rows:
                errors.append(f"[{sid}] table requires non-empty headers and rows.")
            for r_i, row in enumerate(rows, 1):
                if len(row) != len(headers):
                    errors.append(f"[{sid}] Table row {r_i} has {len(row)} cells, expected {len(headers)}.")
            if len(rows) > 7:
                warnings.append(f"[{sid}] Table has {len(rows)} rows; consider splitting for readability.")
        elif layout == "quad_cards":
            cards = content.get("cards") or []
            if not (2 <= len(cards) <= 4):
                errors.append(f"[{sid}] quad_cards requires 2 to 4 cards (got {len(cards)}).")
            for c_i, card in enumerate(cards, 1):
                if visual_len(str(card.get("body", ""))) > 115:
                    warnings.append(f"[{sid}] Card {c_i} body is long; keep concise to prevent crowding.")
        elif layout == "chart_with_insights":
            chart = content.get("chart") or {}
            cats = chart.get("categories") or []
            series = chart.get("series") or []
            if not cats or not series:
                errors.append(f"[{sid}] chart_with_insights requires categories and at least one series.")
            for s_i, ser in enumerate(series, 1):
                vals = ser.get("values") or []
                if len(vals) != len(cats):
                    errors.append(f"[{sid}] Chart series {s_i} length ({len(vals)}) != categories ({len(cats)}).")
        elif layout == "roadmap":
            phases = content.get("phases") or []
            if not (2 <= len(phases) <= 4):
                errors.append(f"[{sid}] roadmap requires 2 to 4 phases (got {len(phases)}).")

    return errors, warnings


def main() -> None:
    parser = argparse.ArgumentParser(description="Validate a Doral Slides deck.json blueprint.")
    parser.add_argument("blueprint", help="Path to deck.json")
    args = parser.parse_args()

    bp_path = Path(args.blueprint)
    if not bp_path.exists():
        print(f"[ERROR] Blueprint not found: {bp_path}")
        sys.exit(1)

    try:
        data = json.loads(bp_path.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"[ERROR] Invalid JSON: {exc}")
        sys.exit(1)

    errors, warnings = lint_deck(data, bp_path.parent)
    for w in warnings:
        print(f"[WARN]  {w}")
    for e in errors:
        print(f"[ERROR] {e}")

    print(f"[SUMMARY] Slides: {len(data.get('slides', []))} | Errors: {len(errors)} | Warnings: {len(warnings)}")
    if errors:
        sys.exit(1)
    print("[OK] Preflight linter passed.")


if __name__ == "__main__":
    main()
