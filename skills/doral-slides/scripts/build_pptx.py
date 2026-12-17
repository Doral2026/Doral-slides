#!/usr/bin/env python3
"""Doral Slides - Native editable PPTX renderer powered by python-pptx."""

# Copyright (c) 2026 Doral · MIT · github.com/Doral2026/doral-slides
__author__ = "Doral"

import argparse
import io
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

CANVAS_SIZES: Dict[str, Tuple[float, float]] = {
    "16:9": (13.333, 7.5),
    "4:3": (10.0, 7.5),
    "3:4": (7.5, 10.0),
    "1:1": (10.0, 10.0),
    "9:16": (7.5, 13.333),
    "a4": (8.27, 11.69),
}

THEMES: Dict[str, Dict[str, Any]] = {
    "editorial_navy": {
        "primary": "#123B59",
        "secondary": "#1C547A",
        "accent": "#C97A4B",
        "success": "#2A7B6F",
        "bg_light": "#F6F8FA",
        "bg_dark": "#123B59",
        "surface_light": "#FFFFFF",
        "surface_dark": "#1A4A6E",
        "tint_light": "#EBF2F7",
        "text_dark": "#1F2D3A",
        "text_muted": "#566878",
        "text_light": "#FFFFFF",
        "text_light_muted": "#C8D9E6",
        "border_light": "#D9E2EA",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "swiss_minimal": {
        "primary": "#111111",
        "secondary": "#333333",
        "accent": "#D93829",
        "success": "#1F6F54",
        "bg_light": "#FFFFFF",
        "bg_dark": "#111111",
        "surface_light": "#F7F7F7",
        "surface_dark": "#1F1F1F",
        "tint_light": "#EFEFEF",
        "text_dark": "#111111",
        "text_muted": "#555555",
        "text_light": "#FFFFFF",
        "text_light_muted": "#CCCCCC",
        "border_light": "#DCDCDC",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "midnight_tech": {
        "primary": "#0F172A",
        "secondary": "#1E293B",
        "accent": "#06B6D4",
        "success": "#10B981",
        "bg_light": "#F1F5F9",
        "bg_dark": "#0B1120",
        "surface_light": "#FFFFFF",
        "surface_dark": "#162033",
        "tint_light": "#E2E8F0",
        "text_dark": "#0F172A",
        "text_muted": "#475569",
        "text_light": "#F8FAFC",
        "text_light_muted": "#94A3B8",
        "border_light": "#CBD5E1",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "warm_editorial": {
        "primary": "#2B2A27",
        "secondary": "#5C5449",
        "accent": "#B86B43",
        "success": "#4F6D52",
        "bg_light": "#F8F5F0",
        "bg_dark": "#24221F",
        "surface_light": "#FFFDF9",
        "surface_dark": "#33302B",
        "tint_light": "#EFEAE1",
        "text_dark": "#2B2A27",
        "text_muted": "#666057",
        "text_light": "#FAF7F2",
        "text_light_muted": "#D1C8BC",
        "border_light": "#E2D9CC",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "academic_clean": {
        "primary": "#1E3A5F",
        "secondary": "#2B6CB0",
        "accent": "#C05621",
        "success": "#2F855A",
        "bg_light": "#FFFFFF",
        "bg_dark": "#1A2E4C",
        "surface_light": "#F8FAFC",
        "surface_dark": "#243E63",
        "tint_light": "#EDF2F7",
        "text_dark": "#1A202C",
        "text_muted": "#4A5568",
        "text_light": "#FFFFFF",
        "text_light_muted": "#CBD5E0",
        "border_light": "#CBD5E0",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "institutional_emerald": {
        "primary": "#134E4A",
        "secondary": "#115E59",
        "accent": "#B48A3E",
        "success": "#0F766E",
        "bg_light": "#F4F7F6",
        "bg_dark": "#0F3D3A",
        "surface_light": "#FFFFFF",
        "surface_dark": "#17524E",
        "tint_light": "#E6EFEF",
        "text_dark": "#162A29",
        "text_muted": "#4B6361",
        "text_light": "#FFFFFF",
        "text_light_muted": "#C2DBD9",
        "border_light": "#CFE0DE",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "bold_studio": {
        "primary": "#1D4ED8",
        "secondary": "#1E293B",
        "accent": "#EA580C",
        "success": "#059669",
        "bg_light": "#FFFBF2",
        "bg_dark": "#1E293B",
        "surface_light": "#FFFFFF",
        "surface_dark": "#283548",
        "tint_light": "#FEF3C7",
        "text_dark": "#1E293B",
        "text_muted": "#475569",
        "text_light": "#FFFFFF",
        "text_light_muted": "#CBD5E1",
        "border_light": "#E2E8F0",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "zen_wabi": {
        "primary": "#3F4238",
        "secondary": "#5E6254",
        "accent": "#8C6D46",
        "success": "#586F5B",
        "bg_light": "#F3F1EC",
        "bg_dark": "#2D3028",
        "surface_light": "#FAF9F6",
        "surface_dark": "#3A3E34",
        "tint_light": "#E7E4DC",
        "text_dark": "#2E302A",
        "text_muted": "#61645A",
        "text_light": "#F7F6F2",
        "text_light_muted": "#C8C6BC",
        "border_light": "#DBD7CC",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "blueprint_mono": {
        "primary": "#1E3A8A",
        "secondary": "#1D4ED8",
        "accent": "#0284C7",
        "success": "#0F766E",
        "bg_light": "#F0F5FA",
        "bg_dark": "#0F2557",
        "surface_light": "#FFFFFF",
        "surface_dark": "#183370",
        "tint_light": "#E0ECF8",
        "text_dark": "#0F1E40",
        "text_muted": "#475B82",
        "text_light": "#FFFFFF",
        "text_light_muted": "#BFDBFE",
        "border_light": "#C7D9EE",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "soft_saas": {
        "primary": "#3730A3",
        "secondary": "#4F46E5",
        "accent": "#0D9488",
        "success": "#059669",
        "bg_light": "#F5F6FB",
        "bg_dark": "#1E1B4B",
        "surface_light": "#FFFFFF",
        "surface_dark": "#2B276B",
        "tint_light": "#E8EAFB",
        "text_dark": "#1E1B4B",
        "text_muted": "#53507A",
        "text_light": "#FFFFFF",
        "text_light_muted": "#C7D2FE",
        "border_light": "#D9DCF2",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "keynote_stage": {
        "primary": "#0A0A0A",
        "secondary": "#262626",
        "accent": "#2563EB",
        "success": "#16A34A",
        "bg_light": "#FAFAFA",
        "bg_dark": "#0A0A0A",
        "surface_light": "#FFFFFF",
        "surface_dark": "#171717",
        "tint_light": "#EDEDED",
        "text_dark": "#0A0A0A",
        "text_muted": "#525252",
        "text_light": "#FFFFFF",
        "text_light_muted": "#A3A3A3",
        "border_light": "#D4D4D4",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
    "archive_press": {
        "primary": "#292524",
        "secondary": "#44403C",
        "accent": "#991B1B",
        "success": "#3F6212",
        "bg_light": "#F4EFE6",
        "bg_dark": "#1C1917",
        "surface_light": "#FBF9F4",
        "surface_dark": "#292524",
        "tint_light": "#E9E1D3",
        "text_dark": "#1C1917",
        "text_muted": "#57534E",
        "text_light": "#FAF7F2",
        "text_light_muted": "#D6D3D1",
        "border_light": "#D6CFC2",
        "font_title": "Microsoft YaHei",
        "font_body": "Microsoft YaHei",
    },
}


def rgb(hex_str: str) -> RGBColor:
    h = hex_str.strip().lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_slide_bg(slide, hex_color: str) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def add_transition(slide, style: str) -> None:
    if style == "none":
        return
    sld = slide._element
    trans = OxmlElement("p:transition")
    trans.set("spd", "med")
    child = OxmlElement("p:fade" if style == "fade" else "p:push")
    trans.append(child)
    sld.append(trans)


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: Optional[str] = None,
    border_hex: Optional[str] = None,
    border_pt: float = 1.0,
    rounded: bool = False,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded:
        sh.adjustments[0] = 0.06
    if fill_hex:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill_hex)
    else:
        sh.fill.background()
    if border_hex:
        sh.line.color.rgb = rgb(border_hex)
        sh.line.width = Pt(border_pt)
    else:
        sh.line.fill.background()
    return sh


def add_text(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_name: str,
    size_pt: float,
    color_hex: str,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.25,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        run.font.name = font_name
        run.font.size = Pt(size_pt)
        run.font.bold = bold
        run.font.color.rgb = rgb(color_hex)
    return tb


def add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: List[str],
    font_name: str,
    size_pt: float,
    color_hex: str,
    prefix: str = "• ",
    space_after_pt: float = 8.0,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after_pt)
        p.line_spacing = 1.25
        run = p.add_run()
        run.text = f"{prefix}{item}"
        run.font.name = font_name
        run.font.size = Pt(size_pt)
        run.font.color.rgb = rgb(color_hex)
    return tb


def add_fitted_image(
    slide,
    img_path: Path,
    left: float,
    top: float,
    width: float,
    height: float,
    fit: str = "cover",
) -> None:
    with Image.open(img_path) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "RGBA"):
            im = im.convert("RGB")
        target_ratio = width / height
        src_w, src_h = im.size
        src_ratio = src_w / src_h

        if fit == "cover":
            if src_ratio > target_ratio:
                new_w = int(src_h * target_ratio)
                x0 = (src_w - new_w) // 2
                cropped = im.crop((x0, 0, x0 + new_w, src_h))
            else:
                new_h = int(src_w / target_ratio)
                y0 = (src_h - new_h) // 2
                cropped = im.crop((0, y0, src_w, y0 + new_h))
            buf = io.BytesIO()
            cropped.save(buf, format="PNG")
            buf.seek(0)
            slide.shapes.add_picture(buf, Inches(left), Inches(top), Inches(width), Inches(height))
        else:
            if src_ratio > target_ratio:
                draw_w = width
                draw_h = width / src_ratio
                draw_l = left
                draw_t = top + (height - draw_h) / 2
            else:
                draw_h = height
                draw_w = height * src_ratio
                draw_l = left + (width - draw_w) / 2
                draw_t = top
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            buf.seek(0)
            slide.shapes.add_picture(buf, Inches(draw_l), Inches(draw_t), Inches(draw_w), Inches(draw_h))


def draw_header_footer(
    slide,
    slide_cfg: Dict[str, Any],
    meta: Dict[str, Any],
    theme: Dict[str, Any],
    W: float,
    H: float,
    slide_num: int,
    total_slides: int,
    is_dark: bool,
) -> float:
    m = W * 0.05
    # Top accent bar
    add_rect(slide, 0, 0, W, 0.06, fill_hex=theme["accent"] if is_dark else theme["secondary"])

    kicker = slide_cfg.get("kicker", "")
    title = slide_cfg.get("title", "")
    kicker_color = theme["accent"] if not is_dark else theme["text_light_muted"]
    title_color = theme["text_light"] if is_dark else theme["primary"]

    y_cursor = 0.34
    if kicker:
        add_text(slide, m, y_cursor, W - 2 * m, 0.28, kicker, theme["font_body"], 11, kicker_color, bold=True)
        y_cursor += 0.28
    add_text(slide, m, y_cursor, W - 2 * m, 0.65, title, theme["font_title"], 24, title_color, bold=True)
    y_cursor += 0.72
    add_rect(slide, m, y_cursor, W - 2 * m, 0.015, fill_hex=theme["border_light"] if not is_dark else theme["surface_dark"])

    # Footer
    footer_text = meta.get("footer_text") or meta.get("title", "")
    foot_color = theme["text_light_muted"] if is_dark else theme["text_muted"]
    add_text(slide, m, H - 0.42, W * 0.72, 0.28, footer_text, theme["font_body"], 10, foot_color)
    add_text(
        slide,
        W - m - 1.2,
        H - 0.42,
        1.2,
        0.28,
        f"{slide_num:02d} / {total_slides:02d}",
        theme["font_body"],
        10,
        foot_color,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )
    return y_cursor + 0.24


def render_freeform(slide, elements: List[Dict[str, Any]], theme: Dict[str, Any], W: float, H: float) -> None:
    for el in elements or []:
        etype = el.get("type", "rect")
        x = float(el.get("x", 0.1)) * W
        y = float(el.get("y", 0.1)) * H
        w = float(el.get("w", 0.2)) * W
        h = float(el.get("h", 0.08)) * H
        fill = el.get("fill", theme["accent"])
        tcolor = el.get("text_color", theme["text_light"])
        text = str(el.get("text", ""))
        if etype in ("rect", "pill"):
            sh = add_rect(slide, x, y, w, h, fill_hex=fill, rounded=(etype == "pill"))
            if text:
                tf = sh.text_frame
                tf.word_wrap = True
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                r = p.add_run()
                r.text = text
                r.font.name = theme["font_body"]
                r.font.size = Pt(float(el.get("font_size", 12)))
                r.font.bold = True
                r.font.color.rgb = rgb(tcolor)
        elif etype == "text":
            add_text(slide, x, y, w, h, text, theme["font_body"], float(el.get("font_size", 14)), tcolor, bold=bool(el.get("bold", False)))


def render_slide(
    slide,
    slide_cfg: Dict[str, Any],
    meta: Dict[str, Any],
    theme: Dict[str, Any],
    W: float,
    H: float,
    slide_num: int,
    total_slides: int,
    base_dir: Path,
) -> None:
    layout = slide_cfg["layout"]
    polarity = slide_cfg.get("polarity") or ("dark" if layout in {"cover", "statement"} else "light")
    is_dark = polarity == "dark"
    set_slide_bg(slide, theme["bg_dark"] if is_dark else theme["bg_light"])

    content = slide_cfg.get("content") or {}
    m = W * 0.05
    text_main = theme["text_light"] if is_dark else theme["text_dark"]
    text_sub = theme["text_light_muted"] if is_dark else theme["text_muted"]
    surface = theme["surface_dark"] if is_dark else theme["surface_light"]

    if layout == "cover":
        img_raw = content.get("image")
        if img_raw:
            img_p = Path(img_raw) if Path(img_raw).is_absolute() else base_dir / img_raw
            if img_p.exists():
                add_fitted_image(slide, img_p, W * 0.56, 0, W * 0.44, H, fit="cover")
        else:
            # Architectural geometric accent on right
            add_rect(slide, W * 0.68, H * 0.14, W * 0.25, H * 0.52, fill_hex=theme["secondary"], rounded=True)
            add_rect(slide, W * 0.72, H * 0.22, W * 0.22, H * 0.44, fill_hex=theme["accent"], rounded=True)

        kicker = slide_cfg.get("kicker", "")
        if kicker:
            add_rect(slide, m, H * 0.18, 0.55, 0.06, fill_hex=theme["accent"])
            add_text(slide, m + 0.7, H * 0.16, W * 0.5, 0.35, kicker, theme["font_body"], 13, theme["accent"], bold=True)

        add_text(slide, m, H * 0.26, W * 0.56, H * 0.28, slide_cfg.get("title", ""), theme["font_title"], 38, text_main, bold=True)
        if slide_cfg.get("subtitle"):
            add_text(slide, m, H * 0.53, W * 0.54, H * 0.14, slide_cfg["subtitle"], theme["font_body"], 17, text_sub)

        if content.get("badge_value"):
            add_rect(slide, W * 0.70, H * 0.38, W * 0.21, H * 0.20, fill_hex=theme["surface_light"], rounded=True)
            add_text(slide, W * 0.72, H * 0.40, W * 0.17, 0.65, str(content["badge_value"]), theme["font_title"], 34, theme["primary"], bold=True)
            add_text(slide, W * 0.72, H * 0.49, W * 0.17, 0.40, str(content.get("badge_label", "")), theme["font_body"], 12, theme["text_muted"])

        meta_line = content.get("meta_line") or f"{meta.get('author', '')}  |  {meta.get('date', '')}".strip(" |")
        add_rect(slide, m, H * 0.82, W * 0.46, 0.015, fill_hex=text_sub)
        add_text(slide, m, H * 0.84, W * 0.54, 0.35, meta_line, theme["font_body"], 12, text_sub)
        render_freeform(slide, slide_cfg.get("freeform_elements"), theme, W, H)
        return

    if layout == "statement":
        add_rect(slide, 0, 0, W, 0.08, fill_hex=theme["accent"])
        if slide_cfg.get("kicker"):
            add_text(slide, m, H * 0.24, W - 2 * m, 0.4, slide_cfg["kicker"], theme["font_body"], 14, theme["accent"], bold=True, align=PP_ALIGN.CENTER)
        quote = content.get("quote") or slide_cfg.get("title", "")
        add_text(slide, m * 1.4, H * 0.33, W - 2.8 * m, H * 0.34, quote, theme["font_title"], 34, text_main, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        if content.get("attribution"):
            add_text(slide, m, H * 0.70, W - 2 * m, 0.4, content["attribution"], theme["font_body"], 15, text_sub, align=PP_ALIGN.CENTER)
        render_freeform(slide, slide_cfg.get("freeform_elements"), theme, W, H)
        return

    # Standard framed slides
    body_top = draw_header_footer(slide, slide_cfg, meta, theme, W, H, slide_num, total_slides, is_dark)
    body_h = H - body_top - 0.58
    body_w = W - 2 * m

    if layout == "kpi_trio":
        metrics = content.get("metrics") or []
        has_takeaway = bool(content.get("takeaway_body") or content.get("takeaway_title"))
        card_h = body_h * (0.64 if has_takeaway else 0.88)
        n = max(1, len(metrics))
        gap = 0.28
        card_w = (body_w - gap * (n - 1)) / n
        accent_map = {"primary": theme["primary"], "secondary": theme["secondary"], "accent": theme["accent"], "success": theme["success"]}

        for i, item in enumerate(metrics):
            cx = m + i * (card_w + gap)
            bar_color = accent_map.get(item.get("accent"), [theme["secondary"], theme["accent"], theme["success"], theme["primary"]][i % 4])
            add_rect(slide, cx, body_top, card_w, card_h, fill_hex=surface, border_hex=theme["border_light"], rounded=True)
            add_rect(slide, cx, body_top, card_w, 0.08, fill_hex=bar_color)
            add_text(slide, cx + 0.24, body_top + 0.24, card_w - 0.48, 0.35, item.get("label", ""), theme["font_body"], 13, text_sub, bold=True)
            add_text(slide, cx + 0.24, body_top + 0.68, card_w - 0.48, 0.92, str(item.get("value", "")), theme["font_title"], 40, bar_color, bold=True)
            add_text(slide, cx + 0.24, body_top + 1.66, card_w - 0.48, card_h - 2.05, item.get("detail", ""), theme["font_body"], 14, text_main)
            if item.get("tag"):
                add_text(slide, cx + 0.24, body_top + card_h - 0.38, card_w - 0.48, 0.28, item["tag"], theme["font_body"], 11, text_sub)

        if has_takeaway:
            ty = body_top + card_h + 0.26
            th = body_h - card_h - 0.26
            add_rect(slide, m, ty, body_w, th, fill_hex=theme["tint_light"] if not is_dark else surface, rounded=True)
            add_rect(slide, m, ty, 0.08, th, fill_hex=theme["primary"])
            add_text(slide, m + 0.28, ty + 0.16, body_w - 0.48, 0.34, content.get("takeaway_title", ""), theme["font_title"], 15, theme["primary"] if not is_dark else text_main, bold=True)
            add_text(slide, m + 0.28, ty + 0.52, body_w - 0.48, th - 0.62, content.get("takeaway_body", ""), theme["font_body"], 14, text_main)

    elif layout == "table":
        headers = content.get("headers") or []
        rows = content.get("rows") or []
        has_callout = bool(content.get("callout"))
        tbl_h = body_h * (0.78 if has_callout else 0.94)
        tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(m), Inches(body_top), Inches(body_w), Inches(tbl_h))
        table = tbl_shape.table
        hl_col = content.get("highlight_col", -1)

        for c_idx, h_text in enumerate(headers):
            cell = table.cell(0, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(theme["primary"])
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = str(h_text)
            r.font.name = theme["font_title"]
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = rgb(theme["text_light"])

        for r_idx, row in enumerate(rows, 1):
            row_bg = theme["surface_light"] if r_idx % 2 == 1 else theme["tint_light"]
            for c_idx, val in enumerate(row):
                cell = table.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(row_bg)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                r = p.add_run()
                r.text = str(val)
                r.font.name = theme["font_body"]
                r.font.size = Pt(13)
                r.font.bold = (c_idx == 0 or c_idx == hl_col)
                r.font.color.rgb = rgb(theme["primary"] if c_idx == hl_col else theme["text_dark"])

        if has_callout:
            cy = body_top + tbl_h + 0.22
            ch = body_h - tbl_h - 0.22
            add_rect(slide, m, cy, body_w, ch, fill_hex=theme["tint_light"], rounded=True)
            add_rect(slide, m, cy, 0.08, ch, fill_hex=theme["accent"])
            add_text(slide, m + 0.26, cy + 0.14, body_w - 0.44, ch - 0.24, content["callout"], theme["font_body"], 14, theme["primary"], valign=MSO_ANCHOR.MIDDLE)

    elif layout == "quad_cards":
        cards = content.get("cards") or []
        cols = 2
        rows_cnt = (len(cards) + 1) // 2
        gap_x, gap_y = 0.28, 0.26
        cw = (body_w - gap_x) / cols
        ch = (body_h - gap_y * (rows_cnt - 1)) / max(1, rows_cnt)
        badge_colors = [theme["primary"], theme["secondary"], theme["success"], theme["accent"]]

        for i, card in enumerate(cards):
            r_i, c_i = divmod(i, 2)
            cx = m + c_i * (cw + gap_x)
            cy = body_top + r_i * (ch + gap_y)
            bc = badge_colors[i % len(badge_colors)]
            add_rect(slide, cx, cy, cw, ch, fill_hex=surface, border_hex=theme["border_light"], rounded=True)
            badge = add_rect(slide, cx + 0.24, cy + 0.24, 0.56, 0.56, fill_hex=bc, rounded=True)
            tf = badge.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = str(card.get("num", f"0{i+1}"))
            run.font.name = theme["font_title"]
            run.font.size = Pt(18)
            run.font.bold = True
            run.font.color.rgb = rgb(theme["text_light"])

            add_text(slide, cx + 0.96, cy + 0.22, cw - 1.2, 0.34, card.get("title", ""), theme["font_title"], 17, text_main, bold=True)
            if card.get("subtitle"):
                add_text(slide, cx + 0.96, cy + 0.56, cw - 1.2, 0.28, card["subtitle"], theme["font_body"], 12, theme["accent"], bold=True)
            add_text(slide, cx + 0.24, cy + 0.98, cw - 0.48, ch - 1.12, card.get("body", ""), theme["font_body"], 14, text_main)

    elif layout == "chart_with_insights":
        chart_cfg = content.get("chart") or {}
        insights = content.get("insights") or []
        left_w = body_w * (0.61 if insights else 1.0)
        add_rect(slide, m, body_top, left_w, body_h, fill_hex=surface, border_hex=theme["border_light"], rounded=True)
        if chart_cfg.get("title"):
            add_text(slide, m + 0.24, body_top + 0.16, left_w - 0.48, 0.35, chart_cfg["title"], theme["font_title"], 15, text_main, bold=True)

        chart_data = CategoryChartData()
        chart_data.categories = chart_cfg.get("categories") or []
        for ser in chart_cfg.get("series") or []:
            chart_data.add_series(ser.get("name", "Series"), ser.get("values") or [])

        ctype_map = {
            "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "bar": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
            "pie": XL_CHART_TYPE.PIE,
            "doughnut": XL_CHART_TYPE.DOUGHNUT,
        }
        xl_type = ctype_map.get(chart_cfg.get("type", "column"), XL_CHART_TYPE.COLUMN_CLUSTERED)
        chart_shape = slide.shapes.add_chart(
            xl_type,
            Inches(m + 0.2),
            Inches(body_top + 0.58),
            Inches(left_w - 0.4),
            Inches(body_h - 0.78),
            chart_data,
        )
        chart = chart_shape.chart
        chart.has_legend = len(chart_cfg.get("series") or []) > 1 or xl_type in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT)
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        palette = [theme["secondary"], theme["success"], theme["accent"], theme["primary"]]
        for s_idx, series in enumerate(chart.series):
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = rgb(palette[s_idx % len(palette)])

        if insights:
            rx = m + left_w + 0.28
            rw = body_w - left_w - 0.28
            fn_h = 0.52 if content.get("footnote") else 0.0
            avail_h = body_h - fn_h - (0.16 if fn_h else 0.0)
            ih = (avail_h - 0.22 * (len(insights) - 1)) / len(insights)
            for idx, ins in enumerate(insights):
                iy = body_top + idx * (ih + 0.22)
                hl = bool(ins.get("highlight"))
                card_bg = theme["primary"] if hl else surface
                t_head = theme["accent"] if hl else theme["secondary"]
                t_val = theme["text_light"] if hl else theme["primary"]
                t_det = theme["text_light_muted"] if hl else text_sub
                add_rect(slide, rx, iy, rw, ih, fill_hex=card_bg, border_hex=None if hl else theme["border_light"], rounded=True)
                if not hl:
                    add_rect(slide, rx, iy, 0.08, ih, fill_hex=theme["secondary"])
                add_text(slide, rx + 0.24, iy + 0.16, rw - 0.42, 0.32, ins.get("title", ""), theme["font_body"], 13, t_head, bold=True)
                add_text(slide, rx + 0.24, iy + 0.50, rw - 0.42, 0.65, str(ins.get("value", "")), theme["font_title"], 30, t_val, bold=True)
                add_text(slide, rx + 0.24, iy + 1.18, rw - 0.42, ih - 1.30, ins.get("detail", ""), theme["font_body"], 12.5, t_det)
            if content.get("footnote"):
                add_rect(slide, rx, body_top + avail_h + 0.16, rw, fn_h, fill_hex=theme["tint_light"], rounded=True)
                add_text(slide, rx + 0.18, body_top + avail_h + 0.22, rw - 0.32, fn_h - 0.1, content["footnote"], theme["font_body"], 10.5, text_sub, valign=MSO_ANCHOR.MIDDLE)

    elif layout == "roadmap":
        phases = content.get("phases") or []
        principles = content.get("principles") or []
        has_princ = bool(principles)
        ph_h = body_h * (0.58 if has_princ else 0.90)
        n = max(1, len(phases))
        gap = 0.28
        pw = (body_w - gap * (n - 1)) / n
        hdr_colors = [theme["secondary"], theme["primary"], theme["success"], theme["accent"]]

        for i, ph in enumerate(phases):
            px = m + i * (pw + gap)
            hc = hdr_colors[i % len(hdr_colors)]
            add_rect(slide, px, body_top, pw, ph_h, fill_hex=surface, border_hex=theme["border_light"], rounded=True)
            add_rect(slide, px, body_top, pw, 0.54, fill_hex=hc, rounded=True)
            head_txt = f"{ph.get('label', '')}  {ph.get('title', '')}".strip()
            add_text(slide, px + 0.18, body_top + 0.08, pw - 0.36, 0.38, head_txt, theme["font_title"], 14, theme["text_light"], bold=True, valign=MSO_ANCHOR.MIDDLE)
            add_bullets(slide, px + 0.20, body_top + 0.70, pw - 0.40, ph_h - 0.84, ph.get("bullets") or [], theme["font_body"], 13.5, text_main)

        if has_princ:
            py = body_top + ph_h + 0.24
            ph_b = body_h - ph_h - 0.24
            add_rect(slide, m, py, body_w, ph_b, fill_hex=theme["primary"], rounded=True)
            add_text(slide, m + 0.26, py + 0.16, body_w - 0.5, 0.34, content.get("principles_title", "Core Principles"), theme["font_title"], 15, theme["accent"], bold=True)
            col_w = (body_w - 0.52) / len(principles)
            for idx, pr in enumerate(principles):
                cx = m + 0.26 + idx * col_w
                add_text(slide, cx, py + 0.56, col_w - 0.22, 0.34, pr.get("title", ""), theme["font_title"], 14, theme["text_light"], bold=True)
                add_text(slide, cx, py + 0.92, col_w - 0.22, ph_b - 1.04, pr.get("detail", ""), theme["font_body"], 12.5, theme["text_light_muted"])

    elif layout == "two_column":
        gap = 0.30
        cw = (body_w - gap) / 2
        for idx, side_key in enumerate(("left", "right")):
            col = content.get(side_key) or {}
            cx = m + idx * (cw + gap)
            hl = bool(col.get("highlight"))
            c_bg = theme["primary"] if hl else surface
            t_hd = theme["text_light"] if hl else theme["primary"]
            t_bd = theme["text_light_muted"] if hl else text_main
            add_rect(slide, cx, body_top, cw, body_h, fill_hex=c_bg, border_hex=None if hl else theme["border_light"], rounded=True)
            add_rect(slide, cx, body_top, cw, 0.08, fill_hex=theme["accent"] if hl else theme["secondary"])
            add_text(slide, cx + 0.28, body_top + 0.28, cw - 0.56, 0.44, col.get("title", ""), theme["font_title"], 19, t_hd, bold=True)
            add_bullets(slide, cx + 0.28, body_top + 0.88, cw - 0.56, body_h - 1.08, col.get("bullets") or [], theme["font_body"], 15, t_bd, space_after_pt=10.0)

    elif layout == "image_split":
        side = content.get("image_side", "left")
        img_w = body_w * 0.48
        txt_w = body_w - img_w - 0.36
        img_x = m if side == "left" else m + txt_w + 0.36
        txt_x = m + img_w + 0.36 if side == "left" else m

        img_raw = content.get("image", "")
        if img_raw:
            img_p = Path(img_raw) if Path(img_raw).is_absolute() else base_dir / img_raw
            if img_p.exists():
                add_fitted_image(slide, img_p, img_x, body_top, img_w, body_h - (0.36 if content.get("caption") else 0.0), fit=content.get("fit", "cover"))
        if content.get("caption"):
            add_text(slide, img_x, body_top + body_h - 0.30, img_w, 0.28, content["caption"], theme["font_body"], 11, text_sub)

        if content.get("heading"):
            add_text(slide, txt_x, body_top + 0.10, txt_w, 0.50, content["heading"], theme["font_title"], 20, theme["primary"] if not is_dark else text_main, bold=True)
        add_bullets(slide, txt_x, body_top + 0.76, txt_w, body_h - 0.90, content.get("bullets") or [], theme["font_body"], 15, text_main, space_after_pt=12.0)

    elif layout == "image_gallery":
        items = content.get("items") or []
        n = max(1, len(items))
        gap = 0.24
        cw = (body_w - gap * (n - 1)) / n
        img_h = body_h * 0.72
        for i, item in enumerate(items):
            cx = m + i * (cw + gap)
            add_rect(slide, cx, body_top, cw, body_h, fill_hex=surface, border_hex=theme["border_light"], rounded=True)
            img_raw = item.get("image", "")
            if img_raw:
                img_p = Path(img_raw) if Path(img_raw).is_absolute() else base_dir / img_raw
                if img_p.exists():
                    add_fitted_image(slide, img_p, cx, body_top, cw, img_h, fit="cover")
            add_text(slide, cx + 0.18, body_top + img_h + 0.14, cw - 0.36, 0.34, item.get("title", ""), theme["font_title"], 14, text_main, bold=True)
            if item.get("detail"):
                add_text(slide, cx + 0.18, body_top + img_h + 0.50, cw - 0.36, body_h - img_h - 0.58, item["detail"], theme["font_body"], 12, text_sub)

    elif layout == "closing":
        points = content.get("summary_points") or []
        add_rect(slide, m, body_top, body_w, body_h * 0.70, fill_hex=surface, border_hex=theme["border_light"], rounded=True)
        add_bullets(slide, m + 0.36, body_top + 0.36, body_w - 0.72, body_h * 0.62, points, theme["font_body"], 17, text_main, prefix="→ ", space_after_pt=14.0)
        if content.get("cta"):
            cy = body_top + body_h * 0.76
            ch = body_h * 0.22
            add_rect(slide, m, cy, body_w, ch, fill_hex=theme["primary"], rounded=True)
            add_text(slide, m + 0.32, cy + 0.12, body_w - 0.64, ch - 0.24, content["cta"], theme["font_title"], 18, theme["text_light"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    render_freeform(slide, slide_cfg.get("freeform_elements"), theme, W, H)


def build_deck(blueprint_path: Path, out_path: Path, template_path: Optional[Path], transition: str, include_notes: bool) -> None:
    data = json.loads(blueprint_path.read_text(encoding="utf-8"))
    meta = data.get("meta") or {}
    slides_cfg = data.get("slides") or []

    theme_name = meta.get("theme", "editorial_navy")
    theme = dict(THEMES.get(theme_name, THEMES["editorial_navy"]))
    if isinstance(meta.get("theme_overrides"), dict):
        theme.update(meta["theme_overrides"])

    if template_path and template_path.exists():
        prs = Presentation(str(template_path))
        W = prs.slide_width.inches
        H = prs.slide_height.inches
    else:
        prs = Presentation()
        canvas = meta.get("canvas", "16:9")
        W, H = CANVAS_SIZES.get(canvas, CANVAS_SIZES["16:9"])
        prs.slide_width = Inches(W)
        prs.slide_height = Inches(H)

    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]

    for idx, slide_cfg in enumerate(slides_cfg, 1):
        slide = prs.slides.add_slide(blank_layout)
        render_slide(slide, slide_cfg, meta, theme, W, H, idx, len(slides_cfg), blueprint_path.parent)
        add_transition(slide, transition)
        if include_notes and slide_cfg.get("notes"):
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.text = str(slide_cfg["notes"])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.core_properties.author = "Doral"
    prs.core_properties.last_modified_by = "Doral"
    prs.core_properties.comments = "Crafted by Doral · github.com/Doral2026/doral-slides"
    prs.save(str(out_path))
    print(f"[OK] Built native PPTX ({len(slides_cfg)} slides, theme={theme_name}, canvas={W:.2f}x{H:.2f}in) -> {out_path}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Compile a Doral Slides deck.json blueprint into native PPTX.")
    parser.add_argument("blueprint", help="Path to deck.json")
    parser.add_argument("--out", required=True, help="Output .pptx file path")
    parser.add_argument("--template", default=None, help="Optional existing .pptx template to hydrate")
    parser.add_argument("--transition", choices=["fade", "push", "none"], default="fade", help="Slide transition effect")
    parser.add_argument("--no-notes", action="store_true", help="Disable speaker notes")
    args = parser.parse_args()

    bp = Path(args.blueprint)
    if not bp.exists():
        print(f"[ERROR] Blueprint not found: {bp}")
        sys.exit(1)

    build_deck(bp, Path(args.out), Path(args.template) if args.template else None, args.transition, not args.no_notes)


if __name__ == "__main__":
    main()
