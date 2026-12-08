#!/usr/bin/env python3
"""Build a green-header, section-colored Chinese research presentation."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
from functools import lru_cache
from pathlib import Path
from typing import Any, Iterable

from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement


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
COVER_FONT = "Noto Sans CJK SC"
COVER_TEXT = "284234"
COVER_PANEL_X = 10.0
EMU_PER_INCH = 914400
FIXED_MODULES = ("研究背景", "研究问题", "研究现状", "研究内容", "技术路线", "实验设计")
PRESENTATION_TYPES = ("研究方案", "中期进展", "阶段结果", "学术答辩", "方法介绍")
ARGUMENT_ROLES = ("context", "question", "prior", "gap", "claim", "mechanism", "route", "evidence", "interpretation", "limitation", "conclusion")
ARGUMENT_FIELDS = (
    "why_it_matters",
    "question_or_claim",
    "what_is_missing",
    "what_this_work_does",
    "how_it_is_supported",
    "what_can_be_concluded",
)
ARGUMENT_SLIDE_FIELDS = ("argument_role", "answers", "depends_on", "leads_to", "evidence_status")
GENERIC_STORY_TITLES = {
    "研究背景", "研究问题", "研究现状", "研究内容", "技术路线", "实验设计",
    "当前进展", "数据处理流程", "模型结构", "实验结果", "方法介绍", "系统架构",
    "研究方案", "结果分析", "数据构建", "验证计划",
}
SECTION_ACCENTS = ["5E7658", "936158", "587080", "4F7471", "706677", "87704E"]
SECTION_KEYWORDS = {
    "背景": "5E7658",
    "问题": "936158",
    "现状": "587080",
    "内容": "4F7471",
    "路线": "706677",
    "实验": "87704E",
}


@lru_cache(maxsize=None)
def resolve_font(preferred: str) -> str:
    font_match = shutil.which("fc-match")
    if not font_match or preferred not in (BODY_FONT, TITLE_FONT, COVER_FONT):
        return preferred
    candidates = (preferred, "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei")
    for candidate in candidates:
        try:
            result = subprocess.run(
                [font_match, "--format=%{family}", candidate],
                text=True,
                capture_output=True,
                timeout=3,
                check=False,
            )
        except (OSError, subprocess.SubprocessError):
            return preferred
        families = {family.strip().casefold() for family in result.stdout.split(",")}
        if result.returncode == 0 and candidate.casefold() in families:
            return candidate
    print(f"warning: no matching Chinese font found for {preferred}; check rendered text", file=sys.stderr)
    return preferred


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
        "light": mix_hex(accent, WHITE, 0.80),
        "pale": mix_hex(accent, WHITE, 0.94),
        "frame": mix_hex(accent, WHITE, 0.72),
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
        shape.line.width = Pt(0.7)
    shape.shadow.inherit = False
    for effect_reference in shape._element.xpath("./p:style/a:effectRef"):
        effect_reference.set("idx", "0")
    return shape


def style_run(run, *, size, color=TEXT, bold=False, font=BODY_FONT):
    run.font.name = resolve_font(font)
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
    tf.text = str(text)
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = inches(margin)
    tf.margin_right = inches(margin)
    tf.margin_top = inches(margin)
    tf.margin_bottom = inches(margin)
    tf.vertical_anchor = valign
    for paragraph in tf.paragraphs:
        paragraph.alignment = align
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        for run in paragraph.runs:
            style_run(run, size=size, color=color, bold=bold, font=font)
    return box


def set_shape_text(shape, text, *, size=18, color=TEXT, bold=False, font=BODY_FONT, align=PP_ALIGN.CENTER):
    tf = shape.text_frame
    tf.text = str(text)
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = inches(0.08)
    tf.margin_right = inches(0.08)
    tf.margin_top = inches(0.04)
    tf.margin_bottom = inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for paragraph in tf.paragraphs:
        paragraph.alignment = align
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        for run in paragraph.runs:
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


def content_bounds(spec: dict[str, Any]) -> tuple[float, float, float, float]:
    return 0.72, 2.50, 11.89, 3.66 if spec.get("summary") else 4.12


def title_size(text: str) -> float:
    length = len(str(text))
    return 24 if length > 34 else 26 if length > 24 else 28


def add_slide_title(slide, title: str, palette: dict[str, str]):
    shape = add_shape(
        slide, MSO_SHAPE.RECTANGLE, 0.72, 1.49, 11.89, 0.62,
        fill=WHITE, name="style:slide-title",
    )
    set_shape_text(shape, title, size=title_size(title), bold=True, font=TITLE_FONT, align=PP_ALIGN.LEFT)
    shape.text_frame.margin_left = inches(0.22)
    shape.text_frame.margin_right = inches(0.04)
    add_shape(
        slide, MSO_SHAPE.RECTANGLE,
        shape.left / EMU_PER_INCH, shape.top / EMU_PER_INCH, 0.055, shape.height / EMU_PER_INCH,
        fill=palette["accent"], name="style:title-accent",
    )
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.72, 2.27, 11.89, 0.012, fill=palette["light"], name="style:title-rule")


def add_page_numbers(prs: Presentation) -> None:
    total = len(prs.slides)
    for index, slide in enumerate(prs.slides, 1):
        add_text(
            slide,
            f"{index} / {total}",
            12.0,
            7.12,
            0.78,
            0.24,
            size=12,
            color=MUTED_TEXT,
            align=PP_ALIGN.RIGHT,
            margin=0,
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
        return {"path": resolve_path(base, item), "caption": "", "fit": "contain"}
    if isinstance(item, dict) and item.get("path"):
        fit = item.get("fit", "contain")
        if fit not in ("contain", "cover"):
            raise ValueError("Image 'fit' must be 'contain' or 'cover'")
        return {"path": resolve_path(base, item["path"]), "caption": str(item.get("caption", "")), "fit": fit}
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


def add_figure(slide, item: dict[str, Any], x, y, w, h, palette):
    if item["fit"] == "cover":
        return add_cropped_picture(slide, item["path"], x, y, w, h, border=False)
    with Image.open(item["path"]) as image:
        ratio = image.width / image.height
    picture_w = min(w, h * ratio)
    picture_h = picture_w / ratio
    return slide.shapes.add_picture(
        str(item["path"]), inches(x + (w - picture_w) / 2), inches(y + (h - picture_h) / 2),
        inches(picture_w), inches(picture_h),
    )


def normalize_bullet(item: Any) -> tuple[str, str]:
    if isinstance(item, dict):
        return str(item.get("label", "")), str(item.get("text", item.get("body", "")))
    return "", str(item)


def summary_band(slide, summary: str, palette: dict[str, str], y=6.48):
    if not summary:
        return
    band = add_shape(
        slide, MSO_SHAPE.RECTANGLE, 0.72, y, 11.89, 0.50,
        fill=palette["pale"], name="style:summary",
    )
    set_shape_text(band, summary, size=16, color=palette["dark"], align=PP_ALIGN.LEFT)
    band.text_frame.margin_left = inches(0.22)
    band.text_frame.margin_right = inches(0.18)
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.72, y, 0.035, 0.50, fill=palette["accent"])


def add_bullets_slide(slide, spec: dict[str, Any], base: Path, palette: dict[str, str]):
    bullets = list(spec.get("bullets") or [])
    if not bullets and spec.get("body"):
        bullets = [line for line in str(spec["body"]).splitlines() if line.strip()]
    if len(bullets) > 7:
        raise ValueError(f"Slide '{spec.get('title', '')}' has {len(bullets)} bullets; split it into multiple slides")
    images = [normalize_image(item, base) for item in (spec.get("images") or [])]
    if len(images) > 2:
        raise ValueError("The bullets layout accepts at most two images; use image_grid for more")
    x, y, w, h = content_bounds(spec)
    text_w = 6.70 if images else w
    count = max(1, len(bullets))
    gap = 0.14 if count <= 4 else 0.09
    row_h = min(1.10, (h - gap * (count - 1)) / count)
    start_y = y + max(0, h - count * row_h - gap * (count - 1)) * 0.28
    for idx, item in enumerate(bullets):
        label, body = normalize_bullet(item)
        row_y = start_y + idx * (row_h + gap)
        add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.01, row_y + 0.15, 0.065, 0.065,
                  fill=palette["accent"], name=f"style:bullet-marker:{idx + 1}")
        stacked = bool(label and body and count <= 3)
        if stacked:
            add_text(slide, label, x + 0.22, row_y, text_w - 0.24, 0.36,
                     size=21, bold=True, color=palette["dark"], margin=0, valign=MSO_ANCHOR.TOP)
            add_text(slide, body, x + 0.22, row_y + 0.43, text_w - 0.24, row_h - 0.43,
                     size=18, color=MUTED_TEXT, margin=0, valign=MSO_ANCHOR.TOP)
        else:
            value = f"{label}：{body}" if label and body else label or body
            add_text(slide, value, x + 0.22, row_y + 0.02, text_w - 0.24, row_h - 0.04,
                     size=20 if count <= 4 else 18, margin=0, valign=MSO_ANCHOR.TOP)
        if idx < len(bullets) - 1:
            add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.22, row_y + row_h + gap / 2,
                      text_w - 0.24, 0.008, fill=palette["light"])
    if images:
        image_x, image_w = 8.02, 4.59
        image_gap = 0.24
        item_h = (h - image_gap * (len(images) - 1)) / len(images)
        for idx, item in enumerate(images):
            image_y = y + idx * (item_h + image_gap)
            caption_h = 0.48 if item["caption"] else 0
            add_figure(slide, item, image_x, image_y, image_w, item_h - caption_h, palette)
            if item["caption"]:
                add_text(slide, item["caption"], image_x, image_y + item_h - 0.40,
                         image_w, 0.36, size=16, color=MUTED_TEXT, margin=0)
    summary_band(slide, str(spec.get("summary", "")), palette)


def add_comparison_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    columns = list(spec.get("columns") or [])
    if not 2 <= len(columns) <= 4:
        raise ValueError("comparison layout requires two to four columns")
    x0, y0, width, available_h = content_bounds(spec)
    gap = 0.28
    col_w = (width - gap * (len(columns) - 1)) / len(columns)
    max_points = max(len(column.get("bullets") or []) for column in columns)
    h = min(available_h, 1.18 + max_points * 0.74)
    y = y0 + (available_h - h) / 2
    for idx, column in enumerate(columns):
        x = x0 + idx * (col_w + gap)
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, col_w, h, fill=palette["pale"])
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, col_w, 0.035, fill=palette["accent"])
        title = str(column.get("title", f"方案 {idx + 1}"))
        add_text(slide, title, x + 0.22, y + 0.22, col_w - 0.44, 0.48,
                 size=20 if len(columns) <= 3 else 18, color=palette["dark"], bold=True, margin=0)
        bullets = list(column.get("bullets") or [])
        if len(bullets) > 6:
            raise ValueError("A comparison column may contain at most six bullets")
        row_h = (h - 1.00) / max(1, len(bullets))
        for row, item in enumerate(bullets):
            label, body = normalize_bullet(item)
            value = f"{label}：{body}" if label and body else label or body
            row_y = y + 0.92 + row * row_h
            add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.23, row_y + 0.11, 0.045, 0.045, fill=palette["accent"])
            add_text(slide, value, x + 0.38, row_y, col_w - 0.58, row_h,
                     size=17 if len(columns) <= 3 else 16, margin=0, valign=MSO_ANCHOR.TOP)
    summary_band(slide, str(spec.get("summary", "")), palette)


def normalize_step(item: Any, idx: int) -> tuple[str, str]:
    if isinstance(item, dict):
        return str(item.get("title", f"步骤 {idx}")), str(item.get("text", item.get("body", "")))
    return f"步骤 {idx}", str(item)


def add_process_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    steps = list(spec.get("flow") or [])
    if not 3 <= len(steps) <= 6:
        raise ValueError("process layout requires three to six stages")
    x0, y0, width, available_h = content_bounds(spec)
    gap = 0.30
    col_w = (width - gap * (len(steps) - 1)) / len(steps)
    marker_y = y0 + 0.30
    first_center = x0 + col_w / 2
    last_center = x0 + width - col_w / 2
    add_shape(slide, MSO_SHAPE.RECTANGLE, first_center, marker_y + 0.22,
              last_center - first_center, 0.018, fill=palette["light"], name="style:process-line")
    for idx, item in enumerate(steps, 1):
        title, body = normalize_step(item, idx)
        x = x0 + (idx - 1) * (col_w + gap)
        marker = add_shape(slide, MSO_SHAPE.OVAL, x + col_w / 2 - 0.23, marker_y,
                           0.46, 0.46, fill=palette["accent"], name=f"style:process-step:{idx}")
        set_shape_text(marker, str(idx), size=15, color=WHITE, bold=True)
        add_text(slide, title, x + 0.04, marker_y + 0.88, col_w - 0.08, 0.72,
                 size=20 if len(steps) <= 4 else 17, bold=True, color=palette["dark"],
                 margin=0, align=PP_ALIGN.CENTER)
        add_text(slide, body, x + 0.08, marker_y + 1.85, col_w - 0.16, available_h - 2.20,
                 size=17 if len(steps) <= 4 else 16, color=MUTED_TEXT, margin=0,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP)
    summary_band(slide, str(spec.get("summary", "")), palette)


def set_cell_rules(cell, color: str, *, header=False):
    properties = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        for existing in list(properties):
            if existing.tag == OxmlElement(f"a:{edge}").tag:
                properties.remove(existing)
        rule = OxmlElement(f"a:{edge}")
        if edge == "lnB":
            rule.set("w", "12700" if header else "6350")
            fill = OxmlElement("a:solidFill")
            value = OxmlElement("a:srgbClr")
            value.set("val", color)
            fill.append(value)
            rule.append(fill)
        else:
            rule.append(OxmlElement("a:noFill"))
        properties.append(rule)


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
    x, y, w, available_h = content_bounds(spec)
    h = min(available_h, 0.62 + len(rows) * 0.61)
    y += min(0.30, (available_h - h) / 2)
    table_shape = slide.shapes.add_table(len(rows) + 1, len(headers), inches(x), inches(y), inches(w), inches(h))
    table_shape.name = "content:table"
    table = table_shape.table
    for column in table.columns:
        column.width = inches(w / len(headers))
    font_size = 18 if len(headers) <= 4 and len(rows) <= 5 else 16
    for row_index in range(len(rows) + 1):
        for col_index in range(len(headers)):
            cell = table.cell(row_index, col_index)
            cell.margin_left = inches(0.13)
            cell.margin_right = inches(0.10)
            cell.margin_top = inches(0.035)
            cell.margin_bottom = inches(0.035)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(palette["light"] if row_index == 0 else (WHITE if row_index % 2 else palette["pale"]))
            cell.text = headers[col_index] if row_index == 0 else rows[row_index - 1][col_index]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_rules(cell, palette["accent"] if row_index == 0 else palette["light"], header=row_index == 0)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.LEFT if col_index == 0 else PP_ALIGN.CENTER
                paragraph.space_before = Pt(0)
                paragraph.space_after = Pt(0)
                for run in paragraph.runs:
                    style_run(run, size=font_size, color=palette["dark"] if row_index == 0 else TEXT,
                              bold=row_index == 0)
    summary_band(slide, str(spec.get("summary", "")), palette)


def grid_geometry(count: int) -> tuple[int, int]:
    if count <= 3:
        return count, 1
    if count == 4:
        return 2, 2
    return 3, 2


def add_image_grid_slide(slide, spec: dict[str, Any], base: Path, palette: dict[str, str]):
    images = [normalize_image(item, base) for item in (spec.get("images") or [])]
    if not 1 <= len(images) <= 6:
        raise ValueError("image_grid layout requires one to six images")
    cols, rows = grid_geometry(len(images))
    x0, y0, total_w, total_h = content_bounds(spec)
    gap_x, gap_y = 0.30, 0.24
    cell_w = (total_w - gap_x * (cols - 1)) / cols
    cell_h = (total_h - gap_y * (rows - 1)) / rows
    for idx, item in enumerate(images):
        row, col = divmod(idx, cols)
        remaining = min(cols, len(images) - row * cols)
        offset = (total_w - remaining * cell_w - (remaining - 1) * gap_x) / 2
        x = x0 + offset + col * (cell_w + gap_x)
        y = y0 + row * (cell_h + gap_y)
        caption_h = 0.48 if item["caption"] else 0
        add_figure(slide, item, x, y, cell_w, cell_h - caption_h, palette)
        if item["caption"]:
            add_text(slide, item["caption"], x, y + cell_h - 0.38, cell_w, 0.36,
                     size=16, color=MUTED_TEXT, margin=0)
    summary_band(slide, str(spec.get("summary", "")), palette)


def add_cards_slide(slide, spec: dict[str, Any], palette: dict[str, str]):
    cards = list(spec.get("cards") or [])
    if not 2 <= len(cards) <= 6:
        raise ValueError("cards layout requires two to six cards")
    cols, rows = grid_geometry(len(cards))
    x0, y0, total_w, available_h = content_bounds(spec)
    gap_x, gap_y = 0.28, 0.24
    card_w = (total_w - gap_x * (cols - 1)) / cols
    total_h = min(available_h, 2.85) if rows == 1 else available_h
    card_h = (total_h - gap_y * (rows - 1)) / rows
    y0 += (available_h - total_h) / 2
    for idx, item in enumerate(cards):
        row, col = divmod(idx, cols)
        remaining = min(cols, len(cards) - row * cols)
        offset = (total_w - remaining * card_w - (remaining - 1) * gap_x) / 2
        x = x0 + offset + col * (card_w + gap_x)
        y = y0 + row * (card_h + gap_y)
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, card_h,
                  fill=palette["pale"], name=f"content:card:{idx + 1}")
        add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.22, y + 0.20, 0.38, 0.035, fill=palette["accent"])
        title_y = y + (0.42 if rows == 1 else 0.34)
        add_text(slide, str(item.get("title", f"要点 {idx + 1}")),
                 x + 0.22, title_y, card_w - 0.44, 0.46,
                 size=21 if rows == 1 else 18, bold=True, color=palette["dark"], margin=0)
        body_y = title_y + (0.78 if rows == 1 else 0.57)
        add_text(slide, str(item.get("text", item.get("body", ""))),
                 x + 0.22, body_y, card_w - 0.44, y + card_h - body_y - 0.15,
                 size=18 if rows == 1 else 16, color=MUTED_TEXT, margin=0, valign=MSO_ANCHOR.TOP)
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
    if spec.get("images") and not (spec.get("bullets") or spec.get("body")):
        return "image_grid"
    return "bullets"


@lru_cache(maxsize=None)
def cover_measure_font():
    """Measure the chosen cover face; Pillow is already a generator dependency."""
    font_match = shutil.which("fc-match")
    if font_match:
        try:
            result = subprocess.run(
                [font_match, "--format=%{file}", resolve_font(COVER_FONT) + ":style=Bold"],
                text=True, capture_output=True, timeout=3, check=False,
            )
            if result.returncode == 0 and Path(result.stdout).is_file():
                return ImageFont.truetype(result.stdout, 1000)
        except (OSError, subprocess.SubprocessError):
            pass
    return None


def fit_cover_text(text, width, height, sizes, max_lines, field):
    """Keep complete editable wording within the cover's fixed text regions."""
    font = cover_measure_font()
    tokens = [re.findall(r"[A-Za-z0-9_/-]+|.", line) for line in text.split("\n")]
    for size in sizes:
        lines, fits = 0, True
        for paragraph in tokens:
            used = 0
            lines += 1
            for token in paragraph:
                advance = (font.getlength(token) / 1000 if font else
                           sum(0.56 if ord(char) < 128 else 1 for char in token)) * size
                if advance > width * 72:
                    fits = False
                    break
                if used and used + advance > width * 72:
                    lines += 1
                    used = 0
                used += advance
        if fits and lines <= max_lines and (lines == 1 or lines * size * 1.25 <= height * 72):
            return size, lines
    raise ValueError(
        f"Cover {field} is too long for the fixed layout; use a concise title and "
        "move the complete descriptive wording into subtitle or the first content slide"
    )


def add_cover(prs: Presentation, data: dict[str, Any], base: Path, logo_path: Path):
    # Built-in split cover: white left 3/4, full-height green right 1/4.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = rgb(WHITE)
    add_shape(slide, MSO_SHAPE.RECTANGLE, COVER_PANEL_X, 0, SLIDE_W - COVER_PANEL_X, SLIDE_H,
              fill=GREEN, name="cover:side-panel")
    with Image.open(logo_path) as image:
        logo_w, logo_h = image.size
    scale = min(1.770833 / logo_w, 1.770833 / logo_h)
    logo_w, logo_h = logo_w * scale, logo_h * scale
    emblem = slide.shapes.add_picture(
        str(logo_path), inches(11.666667 - logo_w / 2), inches(3.645833 - logo_h / 2),
        inches(logo_w), inches(logo_h),
    )
    emblem.name = "style:school-emblem"

    title = str(data.get("title", "研究汇报"))
    size, lines = fit_cover_text(title, 8.541667, 1.40, (74, 66, 58, 50, 46, 42, 38, 36), 2, "title")
    title_box = add_text(
        slide, title, 0.729167, 1.083333, 8.541667, 1.166667 if lines == 1 else 1.40,
        size=size, color=COVER_TEXT, bold=True, font=COVER_FONT,
        valign=MSO_ANCHOR.TOP, margin=0, name="cover:title",
    )
    if lines > 1:
        for paragraph in title_box.text_frame.paragraphs:
            paragraph.line_spacing = Pt(size * 1.18)
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.791667, 2.552083, 0.833333, 0.052083,
              fill=GREEN, name="cover:accent")
    subtitle = str(data.get("subtitle", ""))
    if subtitle:
        size, lines = fit_cover_text(subtitle, 8.854167, 1.770833, (36, 34, 32, 30, 28), 3, "subtitle")
        subtitle_box = add_text(
            slide, subtitle, 0.729167, 2.968750, 8.854167, 1.770833,
            size=size, color=COVER_TEXT, bold=True, font=COVER_FONT,
            valign=MSO_ANCHOR.TOP, margin=0, name="cover:subtitle",
        )
        if lines > 2:
            for paragraph in subtitle_box.text_frame.paragraphs:
                paragraph.line_spacing = Pt(size * 1.18)

    meta = [str(data["institution"])] if data.get("institution") else []
    if data.get("presenter"):
        meta.append(f"汇报人：{data['presenter']}")
    if data.get("advisor"):
        meta.append(f"指导教师：{data['advisor']}")
    if data.get("date"):
        meta.append(str(data["date"]))
    meta_x, meta_w = 0.729167, 8.854167
    if data.get("cover_image"):
        # Only an explicitly requested extra picture occupies the lower left.
        image_path = resolve_path(base, data["cover_image"])
        with Image.open(image_path) as image:
            image_w, image_h = image.size
        scale = min(3.4 / image_w, 2.0 / image_h)
        picture = slide.shapes.add_picture(
            str(image_path), inches(0.729167), inches(4.98),
            inches(image_w * scale), inches(image_h * scale),
        )
        picture.name = "cover:image"
        meta_x, meta_w = 4.50, 5.08
    if meta:
        text = "\n".join(meta)
        fit_cover_text(text, meta_w, 1.55, (16,), 5, "metadata")
        box = add_text(slide, text, meta_x, 5.60, meta_w, 1.55, size=16,
                       color=COVER_TEXT, font=COVER_FONT, valign=MSO_ANCHOR.TOP,
                       margin=0, name="cover:metadata")
        for paragraph in box.text_frame.paragraphs:
            paragraph.line_spacing = 1.1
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


def validate_slide(spec: dict[str, Any], context: str) -> None:
    if not isinstance(spec, dict) or not spec:
        raise ValueError(f"{context}: each slide must be a non-empty object")
    if "title" in spec and (not isinstance(spec["title"], str) or not spec["title"].strip()):
        raise ValueError(f"{context}: slide title must be a non-empty string when supplied")
    fields_by_layout = {
        "bullets": {"bullets", "body", "images"},
        "comparison": {"columns"},
        "process": {"flow"},
        "table": {"table"},
        "image_grid": {"images"},
        "cards": {"cards"},
    }
    layout = infer_layout(spec)
    if layout not in fields_by_layout:
        raise ValueError(f"{context}: unsupported layout '{layout}'")
    populated = {field for fields in fields_by_layout.values() for field in fields if spec.get(field)}
    ignored = populated - fields_by_layout[layout]
    if ignored:
        raise ValueError(f"{context}: layout '{layout}' would ignore {', '.join(sorted(ignored))}; split the content or choose a matching layout")
    if spec.get("bullets") and spec.get("body"):
        raise ValueError(f"{context}: use either 'bullets' or 'body'; supplying both would discard content")
    required = {"bullets", "body"} if layout == "bullets" else fields_by_layout[layout]
    if not populated.intersection(required):
        raise ValueError(f"{context}: layout '{layout}' requires non-empty content; use an explicit pending-content note when needed")
    for field in populated - {"body", "table"}:
        if not isinstance(spec[field], list):
            raise ValueError(f"{context}: '{field}' must be an array")
    if spec.get("body") and (not isinstance(spec["body"], str) or not spec["body"].strip()):
        raise ValueError(f"{context}: 'body' must be a non-empty string")
    if spec.get("table") and not isinstance(spec["table"], dict):
        raise ValueError(f"{context}: 'table' must be an object")
    item_fields = {
        "bullets": ("label", "text", "body"),
        "columns": ("title", "bullets"),
        "flow": ("title", "text", "body"),
        "cards": ("title", "text", "body"),
        "images": ("path",),
    }
    for field in populated.intersection(item_fields):
        for index, item in enumerate(spec[field], 1):
            valid_text = isinstance(item, str) and bool(item.strip()) and field not in ("columns", "cards")
            valid_object = isinstance(item, dict) and any(
                value.strip() if isinstance(value, str) else value
                for value in (item.get(key) for key in item_fields[field])
            )
            if not (valid_text or valid_object):
                raise ValueError(f"{context}: '{field}' entry {index} has no usable content")


def validate_story_metadata(data: dict[str, Any]) -> None:
    """Check optional planning data without treating it as a content review."""
    if "story_review" in data and not isinstance(data["story_review"], bool):
        raise ValueError("Top-level 'story_review' must be a boolean when supplied")
    if "presentation_type" in data and data["presentation_type"] not in PRESENTATION_TYPES:
        choices = "、".join(PRESENTATION_TYPES)
        raise ValueError(f"'presentation_type', when supplied, must be one of: {choices}")
    for field in ("audience", "objective", "argument_architecture"):
        if field in data and (not isinstance(data[field], str) or not data[field].strip()):
            raise ValueError(f"Optional planning field '{field}' must be a non-empty string when supplied")
    if "duration_minutes" in data:
        duration = data["duration_minutes"]
        if not isinstance(duration, (int, float)) or isinstance(duration, bool) or duration <= 0:
            raise ValueError("'duration_minutes' must be a positive number when supplied")
    if "argument" in data:
        argument = data["argument"]
        if not isinstance(argument, dict):
            raise ValueError("Optional 'argument' must be an object when supplied")
        for field in ARGUMENT_FIELDS:
            if field in argument and (not isinstance(argument[field], str) or not argument[field].strip()):
                raise ValueError(f"Optional argument.{field} must be a non-empty string when supplied")
    for section in data.get("sections", []):
        for index, spec in enumerate(section_slides(section), 1):
            context = f"Section '{section.get('name', '')}', slide {index}"
            for field in ARGUMENT_SLIDE_FIELDS:
                if field in spec and (not isinstance(spec[field], str) or not spec[field].strip()):
                    raise ValueError(f"{context}: optional '{field}' must be a non-empty string when supplied")
            if "argument_role" in spec and spec["argument_role"] not in ARGUMENT_ROLES:
                raise ValueError(
                    f"{context}: argument_role must be one of: {', '.join(ARGUMENT_ROLES)}"
                )


def validate_input(data: dict[str, Any]) -> None:
    if not isinstance(data, dict):
        raise ValueError("Content JSON must be an object")
    if not isinstance(data.get("title"), str) or not data["title"].strip():
        raise ValueError("Top-level 'title' must be a non-empty string")
    if not isinstance(data.get("page_numbers", False), bool):
        raise ValueError("Top-level 'page_numbers' must be a boolean")
    sections = data.get("sections")
    if not isinstance(sections, list) or not sections:
        raise ValueError("Top-level 'sections' must be a non-empty array")
    names = []
    for section in sections:
        if not isinstance(section, dict) or not isinstance(section.get("name"), str) or not section["name"].strip():
            raise ValueError("Every section requires a non-empty string 'name'")
        names.append(section["name"])
        if "slides" in section and (not isinstance(section["slides"], list) or not section["slides"]):
            raise ValueError(f"Section '{section['name']}' requires a non-empty 'slides' array; preserve the module and supply its content")
        for index, spec in enumerate(section_slides(section), 1):
            validate_slide(spec, f"Section '{section['name']}', slide {index}")
    if len(set(names)) != len(names):
        raise ValueError("Section names must be unique")
    required = list(FIXED_MODULES)
    if names != required:
        raise ValueError("Sections must use the fixed six modules in this order: " + " → ".join(required))
    nav = data.get("navigation", required)
    if nav != required:
        raise ValueError("Top-level 'navigation' must use the fixed six modules in this order: " + " → ".join(required))
    validate_story_metadata(data)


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
    nav = list(FIXED_MODULES)
    used_content_slides = 0
    for section_index, section in enumerate(sections):
        name = str(section["name"])
        section_overrides = dict(color_overrides)
        if section.get("color"):
            section_overrides[name] = section["color"]
        palette = section_palette(name, section_index, section_overrides)
        for spec in section_slides(section):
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
            used_content_slides += 1
    if not used_content_slides:
        raise ValueError("No non-empty content slides were found")
    closing = data.get("closing", "感谢聆听，敬请指正")
    if closing is not False:
        add_closing(prs, str(closing), logo_path)
    if data.get("page_numbers", False):
        add_page_numbers(prs)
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
