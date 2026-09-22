#!/usr/bin/env python3
"""Build a green-header, section-colored Chinese research presentation."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Iterable

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


SLIDE_W = 13.333333
SLIDE_H = 7.5
HEADER_H = 1.152
NAV_UNDERLINE_Y = 0.86
GREEN = "54814F"
DARK_GREEN = "315F2A"
LIGHT_GREEN = "D6E8C8"
PALE_GREEN = "EFF5EA"
MUTED_GREEN = "A9BCA6"
TEXT = "172019"
MUTED_TEXT = "556157"
LIGHT_GRAY = "F1F2F0"
WHITE = "FFFFFF"
BODY_FONT = "Microsoft YaHei"
TITLE_FONT = "SimHei"
EMU_PER_INCH = 914400
SECTION_ACCENTS = ["5E7658", "936158", "587080", "4F7471", "706677", "87704E"]
SECTION_KEYWORDS = {
    "背景": "5E7658",
    "问题": "936158",
    "现状": "587080",
    "内容": "4F7471",
    "路线": "706677",
    "实验": "87704E",
}


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value.lstrip("#"))


def normalize_hex(value: str) -> str:
    value = str(value).strip().lstrip("#").upper()
    if len(value) != 6 or any(char not in "0123456789ABCDEF" for char in value):
        raise ValueError(f"Invalid color '{value}'; expected a six-digit hex color")
    return value


def mix_hex(base: str, target: str, target_weight: float) -> str:
    base = normalize_hex(base)
    target = normalize_hex(target)
    values = []
    for index in range(0, 6, 2):
        base_channel = int(base[index:index + 2], 16)
        target_channel = int(target[index:index + 2], 16)
        values.append(round(base_channel * (1 - target_weight) + target_channel * target_weight))
    return "".join(f"{channel:02X}" for channel in values)


def section_palette(name: str, index: int, overrides: dict[str, Any]) -> dict[str, str]:
    accent = overrides.get(name)
    if accent is None:
        accent = next((color for keyword, color in SECTION_KEYWORDS.items() if keyword in name), None)
    accent = normalize_hex(accent or SECTION_ACCENTS[index % len(SECTION_ACCENTS)])
    return {
        "accent": accent,
        "dark": mix_hex(accent, "000000", 0.25),
        "light": mix_hex(accent, WHITE, 0.72),
        "pale": mix_hex(accent, WHITE, 0.90),
        "frame": mix_hex(accent, WHITE, 0.42),
    }


def inches(value: float):
    return Inches(value)


def add_shape(slide, shape_type, x, y, w, h, *, fill=None, line=None, name=None):
    shape = slide.shapes.add_shape(shape_type, inches(x), inches(y), inches(w), inches(h))
    if name:
        shape.name = name
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(1)
    return shape


def style_run(run, *, size, color=TEXT, bold=False, font=BODY_FONT):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)


def add_text(
    slide,
    text,
    x,
    y,
    w,
    h,
    *,
    size=18,
    color=TEXT,
    bold=False,
    font=BODY_FONT,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.MIDDLE,
    margin=0.06,
    name=None,
):
    box = slide.shapes.add_textbox(inches(x), inches(y), inches(w), inches(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = inches(margin)
    tf.margin_right = inches(margin)
    tf.margin_top = inches(margin)
    tf.margin_bottom = inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    run = p.add_run()
    run.text = str(text)
    style_run(run, size=size, color=color, bold=bold, font=font)
    return box


def set_shape_text(shape, text, *, size=18, color=TEXT, bold=False, font=BODY_FONT, align=PP_ALIGN.CENTER):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = inches(0.08)
    tf.margin_right = inches(0.08)
    tf.margin_top = inches(0.04)
    tf.margin_bottom = inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    style_run(run, size=size, color=color, bold=bold, font=font)
    return shape


def add_logo(slide, logo_path: Path):
    pic = slide.shapes.add_picture(str(logo_path), inches(0.323), inches(0.075), inches(1.002), inches(1.002))
    pic.name = "style:school-emblem"
    return pic


def add_header(slide, nav: list[str], active: str, logo_path: Path):
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, HEADER_H, fill=GREEN, name="style:header")
    add_logo(slide, logo_path)
    if not nav:
        return
    start_x = 1.55
    end_x = 13.10
    tab_w = (end_x - start_x) / len(nav)
    inactive_size = 14 if len(nav) >= 6 else 17
    active_size = 18 if len(nav) >= 6 else 23
    for idx, label in enumerate(nav):
        is_active = label == active
        add_text(
            slide,
            label,
            start_x + idx * tab_w,
            0.23,
            tab_w,
            0.60,
            size=active_size if is_active else inactive_size,
            color=WHITE if is_active else MUTED_GREEN,
            bold=is_active,
            align=PP_ALIGN.CENTER,
            name=f"nav:{label}{':active' if is_active else ''}",
        )
        if is_active:
            add_shape(
                slide,
                MSO_SHAPE.RECTANGLE,
                start_x + idx * tab_w + 0.22,
                NAV_UNDERLINE_Y,
                tab_w - 0.44,
                0.035,
                fill=WHITE,
                name="style:active-underline",
            )


def add_content_frame(slide, palette, x=0.55, y=2.25, w=12.23, h=4.72):
    frame = add_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        x,
        y,
        w,
        h,
        line=palette["frame"],
        name="style:content-frame",
    )
    frame.line.width = Pt(1.25)
    frame.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return frame


def title_size(text: str) -> float:
    length = len(str(text))
    if length > 34:
        return 20
    if length > 24:
        return 22
    return 25


def add_slide_title(slide, title: str, palette: dict[str, str]):
    width = min(11.7, max(5.4, 2.1 + len(title) * 0.26))
    shape = add_shape(
        slide,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        0.52,
        1.43,
        width,
        0.62,
        fill=LIGHT_GRAY,
        line=palette["accent"],
        name="style:slide-title",
    )
    shape.line.width = Pt(1.1)
    set_shape_text(shape, title, size=title_size(title), bold=True, font=TITLE_FONT, align=PP_ALIGN.LEFT)
    add_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        0.52,
        1.43,
        0.075,
        0.62,
        fill=palette["accent"],
        name="style:title-accent",
    )


def add_footer(slide, slide_no: int, sources: Any = None):
    if sources:
        source_text = "；".join(str(x) for x in sources) if isinstance(sources, list) else str(sources)
        add_text(
            slide,
            f"资料来源：{source_text}",
            0.58,
            7.19,
            11.55,
            0.20,
            size=8.5,
            color=MUTED_TEXT,
            valign=MSO_ANCHOR.TOP,
        )
    add_text(
        slide,
        str(slide_no),
        12.40,
        7.18,
        0.35,
        0.20,
        size=8.5,
        color=MUTED_TEXT,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.TOP,
        name="style:page-number",
    )


def resolve_path(base: Path, value: str | Path) -> Path:
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = base / path
    path = path.resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Image not found: {path}")
    return path


def normalize_image(item: Any, base: Path) -> dict[str, Any]:
    if isinstance(item, str):
        return {"path": resolve_path(base, item), "caption": ""}
    if isinstance(item, dict) and item.get("path"):
        return {"path": resolve_path(base, item["path"]), "caption": str(item.get("caption", ""))}
    raise ValueError(f"Invalid image entry: {item!r}")


def add_cropped_picture(slide, image_path: Path, x, y, w, h, *, border=True, border_color=DARK_GREEN):
    with Image.open(image_path) as image:
        source_ratio = image.width / image.height
    box_ratio = w / h
    pic = slide.shapes.add_picture(str(image_path), inches(x), inches(y), inches(w), inches(h))
    if source_ratio > box_ratio:
        crop = (1 - box_ratio / source_ratio) / 2
        pic.crop_left = crop
        pic.crop_right = crop
    else:
        crop = (1 - source_ratio / box_ratio) / 2
        pic.crop_top = crop
        pic.crop_bottom = crop
    if border:
        pic.line.color.rgb = rgb(border_color)
        pic.line.width = Pt(1)
    return pic


def normalize_bullet(item: Any) -> tuple[str, str]:
    if isinstance(item, dict):
        return str(item.get("label", "")), str(item.get("text", item.get("body", "")))
    return "", str(item)


def summary_band(slide, summary: str, palette: dict[str, str], y=6.60):
    if not summary:
        return
    band = add_shape(
        slide,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        1.22,
        y,
        10.88,
        0.43,
        fill=palette["accent"],
        line=palette["dark"],
        name="style:summary",
    )
    size = 15 if len(summary) <= 64 else 13
    set_shape_text(band, summary, size=size, color=WHITE)


def add_bullets_slide(slide, spec: dict[str, Any], base: Path, palette: dict[str, str]):
    bullets = list(spec.get("bullets") or [])
    if len(bullets) > 7:
        raise ValueError(f"Slide '{spec.get('title', '')}' has {len(bullets)} bullets; split it into multiple slides")
    images = [normalize_image(item, base) for item in (spec.get("images") or [])]
    add_content_frame(slide, palette, h=4.40 if spec.get("summary") else 4.72)
    left_x = 0.82
    left_y = 2.49
    left_w = 7.2 if images else 11.65
    body_h = 3.76 if spec.get("summary") else 4.18
    if not bullets and spec.get("body"):
        bullets = [x for x in str(spec["body"]).splitlines() if x.strip()]
    row_h = body_h / max(1, len(bullets))
    font_size = 19 if len(bullets) <= 4 else 16.5
    for idx, item in enumerate(bullets):
        label, body = normalize_bullet(item)
        cy = left_y + idx * row_h + min(0.16, row_h * 0.14)
        marker = add_shape(
            slide,
            MSO_SHAPE.OVAL,
            left_x,
            cy,
            0.34,
            0.34,
            fill=palette["accent"],
            line=palette["accent"],
        )
        set_shape_text(marker, str(idx + 1), size=11, color=WHITE, bold=True)
        text = f"{label}：{body}" if label and body else label or body
        add_text(
            slide,
            text,
            left_x + 0.48,
            left_y + idx * row_h,
            left_w - 0.52,
            row_h,
            size=font_size,
            bold=bool(label),
        )
    if images:
        if len(images) > 2:
            raise ValueError("The bullets layout accepts at most two images; use image_grid for more")
        image_x, image_w = 8.35, 4.10
        available_h = 3.78 if spec.get("summary") else 4.18
        item_h = available_h / len(images)
        for idx, item in enumerate(images):
            caption_h = 0.30 if item["caption"] else 0
            y = 2.47 + idx * item_h
            add_cropped_picture(
                slide,
                item["path"],
                image_x,
                y,
                image_w,
                item_h - caption_h - 0.08,
                border_color=palette["dark"],
            )
            if item["caption"]:
                label = add_shape(
                    slide,
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    image_x + 0.12,
                    y + item_h - 0.32,
                    image_w - 0.24,
                    0.28,
                    fill=palette["light"],
                    line=palette["dark"],
                )
                set_shape_text(label, item["caption"], size=10.5)
    summary_band(slide, str(spec.get("summary", "")), palette)


def add_comparison_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    columns = list(spec.get("columns") or [])
    if not 2 <= len(columns) <= 4:
        raise ValueError("comparison layout requires two to four columns")
    add_content_frame(slide, palette, h=4.40 if spec.get("summary") else 4.72)
    gap = 0.20
    x0, width = 0.78, 11.77
    col_w = (width - gap * (len(columns) - 1)) / len(columns)
    y, h = 2.48, 3.82 if spec.get("summary") else 4.18
    for idx, column in enumerate(columns):
        x = x0 + idx * (col_w + gap)
        add_shape(
            slide,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x,
            y,
            col_w,
            h,
            fill=palette["pale"],
            line=palette["dark"],
        )
        title = str(column.get("title", f"方案 {idx + 1}"))
        header = add_shape(
            slide,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x,
            y,
            col_w,
            0.58,
            fill=palette["accent"],
            line=palette["accent"],
        )
        set_shape_text(header, title, size=16 if len(title) < 12 else 14, color=WHITE, bold=True)
        bullets = list(column.get("bullets") or [])
        if len(bullets) > 6:
            raise ValueError("A comparison column may contain at most six bullets")
        row_h = (h - 0.78) / max(1, len(bullets))
        for row, item in enumerate(bullets):
            label, body = normalize_bullet(item)
            text = f"• {label}：{body}" if label and body else f"• {label or body}"
            add_text(
                slide,
                text,
                x + 0.18,
                y + 0.68 + row * row_h,
                col_w - 0.36,
                row_h,
                size=14.5 if len(columns) <= 3 else 12.5,
                valign=MSO_ANCHOR.TOP,
            )
    summary_band(slide, str(spec.get("summary", "")), palette)


def normalize_step(item: Any, idx: int) -> tuple[str, str]:
    if isinstance(item, dict):
        return str(item.get("title", f"步骤 {idx}")), str(item.get("text", item.get("body", "")))
    return f"步骤 {idx}", str(item)


def add_process_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    steps = list(spec.get("flow") or [])
    if not 3 <= len(steps) <= 6:
        raise ValueError("process layout requires three to six stages")
    add_content_frame(slide, palette, h=4.40 if spec.get("summary") else 4.72)
    gap = 0.34
    x0, total_w = 0.78, 11.78
    card_w = (total_w - gap * (len(steps) - 1)) / len(steps)
    y, h = 2.83, 3.18
    for idx, item in enumerate(steps, 1):
        title, body = normalize_step(item, idx)
        x = x0 + (idx - 1) * (card_w + gap)
        add_shape(
            slide,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x,
            y,
            card_w,
            h,
            fill=palette["pale"],
            line=palette["dark"],
        )
        num = add_shape(
            slide,
            MSO_SHAPE.OVAL,
            x + card_w / 2 - 0.29,
            y - 0.29,
            0.58,
            0.58,
            fill=palette["accent"],
            line=palette["accent"],
        )
        set_shape_text(num, str(idx), size=15, color=WHITE, bold=True)
        add_text(
            slide,
            title,
            x + 0.12,
            y + 0.48,
            card_w - 0.24,
            0.68,
            size=16 if len(steps) <= 4 else 14,
            bold=True,
            align=PP_ALIGN.CENTER,
        )
        add_text(
            slide,
            body,
            x + 0.14,
            y + 1.23,
            card_w - 0.28,
            h - 1.42,
            size=14 if len(steps) <= 4 else 12,
            color=MUTED_TEXT,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.TOP,
        )
        if idx < len(steps):
            add_shape(
                slide,
                MSO_SHAPE.CHEVRON,
                x + card_w + 0.05,
                y + 1.28,
                gap - 0.10,
                0.52,
                fill=palette["accent"],
                line=palette["accent"],
                name="style:process-arrow",
            )
    summary_band(slide, str(spec.get("summary", "")), palette)


def add_table_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    table_spec = spec.get("table") or {}
    headers = [str(x) for x in table_spec.get("headers", [])]
    rows = [[str(x) for x in row] for row in table_spec.get("rows", [])]
    if not headers or not rows:
        raise ValueError("table layout requires non-empty headers and rows")
    if len(headers) > 6 or len(rows) > 8:
        raise ValueError("A table slide supports at most six columns and eight body rows")
    if any(len(row) != len(headers) for row in rows):
        raise ValueError("Every table row must have the same number of cells as headers")
    add_content_frame(slide, palette, h=4.40 if spec.get("summary") else 4.72)
    y = 2.54
    h = 3.66 if spec.get("summary") else 4.06
    table_shape = slide.shapes.add_table(
        len(rows) + 1,
        len(headers),
        inches(0.82),
        inches(y),
        inches(11.69),
        inches(h),
    )
    table_shape.name = "content:table"
    table = table_shape.table
    for col in range(len(headers)):
        table.columns[col].width = inches(11.69 / len(headers))
    font_size = 13.5 if len(headers) <= 4 else 11.5
    for row_index in range(len(rows) + 1):
        for col_index in range(len(headers)):
            cell = table.cell(row_index, col_index)
            cell.margin_left = inches(0.06)
            cell.margin_right = inches(0.06)
            cell.margin_top = inches(0.03)
            cell.margin_bottom = inches(0.03)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(
                palette["accent"] if row_index == 0 else (WHITE if row_index % 2 else palette["pale"])
            )
            cell.text = headers[col_index] if row_index == 0 else rows[row_index - 1][col_index]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.CENTER
                for run in paragraph.runs:
                    style_run(run, size=font_size, color=WHITE if row_index == 0 else TEXT, bold=row_index == 0)
    summary_band(slide, str(spec.get("summary", "")), palette)


def grid_geometry(count: int) -> tuple[int, int]:
    if count == 1:
        return 1, 1
    if count <= 3:
        return count, 1
    return 3, 2


def add_image_grid_slide(slide, spec: dict[str, Any], base: Path, palette: dict[str, str]):
    images = [normalize_image(item, base) for item in (spec.get("images") or [])]
    if not 1 <= len(images) <= 6:
        raise ValueError("image_grid layout requires one to six images")
    add_content_frame(slide, palette, h=4.40 if spec.get("summary") else 4.72)
    cols, rows = grid_geometry(len(images))
    gap_x, gap_y = 0.22, 0.22
    x0, y0 = 0.82, 2.48
    total_w = 11.69
    total_h = 3.86 if spec.get("summary") else 4.22
    cell_w = (total_w - gap_x * (cols - 1)) / cols
    cell_h = (total_h - gap_y * (rows - 1)) / rows
    for idx, item in enumerate(images):
        row, col = divmod(idx, cols)
        if rows == 2 and row == 1 and len(images) in (4, 5):
            count_on_row = len(images) - cols
            col_offset = (total_w - (count_on_row * cell_w + (count_on_row - 1) * gap_x)) / 2
        else:
            col_offset = 0
        x = x0 + col_offset + col * (cell_w + gap_x)
        y = y0 + row * (cell_h + gap_y)
        caption_h = 0.34 if item["caption"] else 0
        add_cropped_picture(
            slide,
            item["path"],
            x,
            y,
            cell_w,
            cell_h - caption_h,
            border_color=palette["dark"],
        )
        if item["caption"]:
            label = add_shape(
                slide,
                MSO_SHAPE.ROUNDED_RECTANGLE,
                x + 0.08,
                y + cell_h - 0.32,
                cell_w - 0.16,
                0.28,
                fill=palette["light"],
                line=palette["dark"],
            )
            set_shape_text(label, item["caption"], size=10.5)
    summary_band(slide, str(spec.get("summary", "")), palette)


def add_cards_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    cards = list(spec.get("cards") or [])
    if not 2 <= len(cards) <= 6:
        raise ValueError("cards layout requires two to six cards")
    add_content_frame(slide, palette, h=4.40 if spec.get("summary") else 4.72)
    cols = 3 if len(cards) > 2 else 2
    rows = 2 if len(cards) > 3 else 1
    gap_x, gap_y = 0.28, 0.30
    x0, y0 = 0.82, 2.60
    total_w = 11.69
    total_h = 3.62 if spec.get("summary") else 3.98
    card_w = (total_w - gap_x * (cols - 1)) / cols
    card_h = (total_h - gap_y * (rows - 1)) / rows
    for idx, item in enumerate(cards):
        row, col = divmod(idx, cols)
        x = x0 + col * (card_w + gap_x)
        y = y0 + row * (card_h + gap_y)
        add_shape(
            slide,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x,
            y,
            card_w,
            card_h,
            fill=palette["pale"],
            line=palette["dark"],
        )
        add_text(
            slide,
            str(item.get("title", f"要点 {idx + 1}")),
            x + 0.16,
            y + 0.15,
            card_w - 0.32,
            0.48,
            size=16,
            bold=True,
            color=palette["dark"],
            align=PP_ALIGN.CENTER,
        )
        add_text(
            slide,
            str(item.get("text", item.get("body", ""))),
            x + 0.18,
            y + 0.73,
            card_w - 0.36,
            card_h - 0.90,
            size=14,
            color=MUTED_TEXT,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.TOP,
        )
    summary_band(slide, str(spec.get("summary", "")), palette)


def infer_layout(spec: dict[str, Any]) -> str:
    if spec.get("layout"):
        return str(spec["layout"])
    if spec.get("flow"):
        return "process"
    if spec.get("columns"):
        return "comparison"
    if spec.get("table"):
        return "table"
    if spec.get("cards"):
        return "cards"
    if spec.get("images") and not spec.get("bullets"):
        return "image_grid"
    return "bullets"


def add_cover(prs: Presentation, data: dict[str, Any], base: Path, logo_path: Path):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = rgb(WHITE)
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, HEADER_H, fill=GREEN, name="style:header")
    add_logo(slide, logo_path)
    institution = str(data.get("institution", ""))
    if institution:
        add_text(slide, institution, 8.2, 0.32, 4.55, 0.42, size=15, color=WHITE, align=PP_ALIGN.RIGHT)
    cover_image = data.get("cover_image")
    if cover_image:
        image_path = resolve_path(base, cover_image)
        add_cropped_picture(slide, image_path, 0.72, 2.74, 5.85, 3.88, border=False)
        title_x, title_w = 6.93, 5.72
        title_y = 1.72
        align = PP_ALIGN.LEFT
    else:
        title_x, title_w = 1.03, 11.27
        title_y = 1.62
        align = PP_ALIGN.CENTER
        add_shape(slide, MSO_SHAPE.RECTANGLE, 5.22, 3.36, 2.90, 0.055, fill=GREEN)
    title = str(data.get("title", "研究汇报"))
    cover_size = 34 if len(title) <= 24 else 29 if len(title) <= 36 else 25
    add_text(
        slide,
        title,
        title_x,
        title_y,
        title_w,
        1.45,
        size=cover_size,
        bold=True,
        font=TITLE_FONT,
        align=align,
        name="cover:title",
    )
    subtitle = str(data.get("subtitle", ""))
    if subtitle:
        add_text(slide, subtitle, title_x, 3.48 if not cover_image else 3.30, title_w, 0.55, size=20, color=DARK_GREEN, align=align)
    meta = []
    if data.get("presenter"):
        meta.append(f"汇报人：{data['presenter']}")
    if data.get("advisor"):
        meta.append(f"指导教师：{data['advisor']}")
    if data.get("date"):
        meta.append(str(data["date"]))
    if meta:
        x = 7.10 if cover_image else 7.60
        y = 4.55 if cover_image else 4.70
        w = 5.1 if cover_image else 4.7
        for idx, line in enumerate(meta):
            tag = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + idx * 0.62, w, 0.43, fill=PALE_GREEN, line=DARK_GREEN)
            set_shape_text(tag, line, size=14, align=PP_ALIGN.LEFT)
    return slide


def add_closing(prs: Presentation, text: str, logo_path: Path):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = rgb(WHITE)
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, HEADER_H, fill=GREEN, name="style:header")
    add_logo(slide, logo_path)
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 2.25, 2.28, 8.83, 2.18, fill=PALE_GREEN, line=DARK_GREEN)
    add_text(
        slide,
        text,
        2.45,
        2.64,
        8.43,
        0.95,
        size=34 if len(text) <= 14 else 28,
        bold=True,
        font=TITLE_FONT,
        align=PP_ALIGN.CENTER,
    )
    add_shape(slide, MSO_SHAPE.RECTANGLE, 5.31, 3.78, 2.72, 0.055, fill=GREEN)
    return slide


def section_slides(section: dict[str, Any]) -> Iterable[dict[str, Any]]:
    slides = section.get("slides")
    if slides is None:
        yield {key: value for key, value in section.items() if key != "name"}
        return
    for slide in slides:
        if not isinstance(slide, dict):
            raise ValueError("Each section slide must be an object")
        yield slide


def validate_input(data: dict[str, Any]) -> None:
    if not str(data.get("title", "")).strip():
        raise ValueError("Top-level 'title' is required")
    sections = data.get("sections")
    if not isinstance(sections, list) or not sections:
        raise ValueError("Top-level 'sections' must be a non-empty array")
    for section in sections:
        if not isinstance(section, dict) or not str(section.get("name", "")).strip():
            raise ValueError("Every section requires a non-empty 'name'")


def build(data: dict[str, Any], base: Path, output: Path) -> None:
    validate_input(data)
    skill_dir = Path(__file__).resolve().parent.parent
    logo_path = skill_dir / "assets" / "school-emblem.png"
    if data.get("logo"):
        logo_path = resolve_path(base, data["logo"])
    prs = Presentation()
    prs.slide_width = inches(SLIDE_W)
    prs.slide_height = inches(SLIDE_H)
    add_cover(prs, data, base, logo_path)
    sections = data["sections"]
    color_overrides = data.get("section_colors") or {}
    if not isinstance(color_overrides, dict):
        raise ValueError("Top-level 'section_colors' must be an object mapping section names to hex colors")
    nav = [str(x) for x in (data.get("navigation") or [section["name"] for section in sections])]
    nav = list(dict.fromkeys(nav))
    if len(nav) > 6:
        raise ValueError("The header navigator supports at most six sections")
    slide_no = 1
    used_content_slides = 0
    for section_index, section in enumerate(sections):
        name = str(section["name"])
        section_overrides = dict(color_overrides)
        if section.get("color"):
            section_overrides[name] = section["color"]
        palette = section_palette(name, section_index, section_overrides)
        if name not in nav:
            nav.append(name)
        if len(nav) > 6:
            raise ValueError("Section names and navigation together exceed six labels")
        for spec in section_slides(section):
            if not spec:
                continue
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            bg = slide.background.fill
            bg.solid()
            bg.fore_color.rgb = rgb(WHITE)
            add_header(slide, nav, name, logo_path)
            add_slide_title(slide, str(spec.get("title", name)), palette)
            layout = infer_layout(spec)
            if layout == "bullets":
                add_bullets_slide(slide, spec, base, palette)
            elif layout == "comparison":
                add_comparison_slide(slide, spec, palette)
            elif layout == "process":
                add_process_slide(slide, spec, palette)
            elif layout == "table":
                add_table_slide(slide, spec, palette)
            elif layout == "image_grid":
                add_image_grid_slide(slide, spec, base, palette)
            elif layout == "cards":
                add_cards_slide(slide, spec, palette)
            else:
                raise ValueError(f"Unsupported layout: {layout}")
            add_footer(slide, slide_no, spec.get("sources"))
            slide_no += 1
            used_content_slides += 1
    if not used_content_slides:
        raise ValueError("No non-empty content slides were found")
    closing = data.get("closing", "感谢聆听，敬请指正")
    if closing is not False:
        add_closing(prs, str(closing), logo_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("content", type=Path, help="UTF-8 content JSON")
    parser.add_argument("output", type=Path, help="Destination .pptx")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        with args.content.open("r", encoding="utf-8") as handle:
            data = json.load(handle)
        build(data, args.content.resolve().parent, args.output.resolve())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    print(f"created: {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
