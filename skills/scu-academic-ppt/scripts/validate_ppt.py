#!/usr/bin/env python3
"""Validate structural invariants of a generated research PPT."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE

from make_ppt import COVER_TEXT, GENERIC_STORY_TITLES, FIXED_MODULES, section_slides, validate_input


EMU_PER_INCH = 914400
EXPECTED_W = 13.333333
EXPECTED_H = 7.5
HEADER_GREEN = "54814F"


def fill_rgb(shape) -> str | None:
    try:
        value = shape.fill.fore_color.rgb
    except (AttributeError, TypeError, ValueError):
        return None
    return str(value) if value is not None else None


def validate_cover(slide, content_data):
    errors = []
    shapes = {shape.name: shape for shape in slide.shapes}
    if "style:header" in shapes or any(name.startswith("nav:") for name in shapes):
        errors.append("slide 1: cover must use the vertical green panel without a body header or navigation")
    fixed = {
        "cover:side-panel": (10.0, 0, 3.333333, 7.5),
        "cover:accent": (0.791667, 2.552083, 0.833333, 0.052083),
    }
    for name, bounds in fixed.items():
        shape = shapes.get(name)
        if shape is None:
            errors.append(f"slide 1: missing cover component '{name}'")
            continue
        actual = (shape.left, shape.top, shape.width, shape.height)
        if any(abs(value / EMU_PER_INCH - expected) > 0.015 for value, expected in zip(actual, bounds)):
            errors.append(f"slide 1: incorrect cover geometry for '{name}'")
        if fill_rgb(shape) != HEADER_GREEN:
            errors.append(f"slide 1: incorrect cover green for '{name}'")
    for field in ("title", "subtitle"):
        shape = shapes.get("cover:" + field)
        expected = content_data.get(field, "") if content_data else None
        if shape is None:
            if field == "title" or expected:
                errors.append(f"slide 1: missing cover {field}")
            continue
        if not shape.has_text_frame or not shape.text.strip():
            errors.append(f"slide 1: empty cover {field}")
        elif expected is not None and shape.text != expected:
            errors.append(f"slide 1: cover {field} does not match source JSON")
        if shape.left / EMU_PER_INCH < 0.70 or (shape.left + shape.width) / EMU_PER_INCH > 9.65:
            errors.append(f"slide 1: cover {field} must stay in the left white region")
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if not run.text.strip():
                        continue
                    try:
                        color = str(run.font.color.rgb)
                    except (AttributeError, TypeError, ValueError):
                        color = None
                    if color != COVER_TEXT:
                        errors.append(f"slide 1: cover {field} must use the reference dark green")
    emblem = shapes.get("style:school-emblem")
    if emblem is not None:
        cx = (emblem.left + emblem.width / 2) / EMU_PER_INCH
        cy = (emblem.top + emblem.height / 2) / EMU_PER_INCH
        if abs(cx - 11.666667) > 0.015 or abs(cy - 3.645833) > 0.015:
            errors.append("slide 1: school emblem must be centered in the reference green panel")
    return errors


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("presentation", type=Path)
    parser.add_argument("--content", type=Path, help="Check modules, slide count, titles, and grouping against the source JSON")
    parser.add_argument(
        "--allow-page-numbers",
        action="store_true",
        help="Allow user-requested bottom-right current / total page numbers on every slide",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    expected_navigation = list(FIXED_MODULES)
    expected_slides = None
    expected_total = None
    content_data = None
    if args.content is not None:
        try:
            content_data = json.loads(args.content.read_text(encoding="utf-8"))
            validate_input(content_data)
            expected_slides = [
                (section["name"], spec.get("title", section["name"]))
                for section in content_data["sections"] for spec in section_slides(section)
            ]
            expected_total = 1 + len(expected_slides) + (content_data.get("closing") is not False)
        except (OSError, ValueError) as exc:
            print(f"error: invalid content JSON: {exc}", file=sys.stderr)
            return 2
    try:
        prs = Presentation(args.presentation)
    except (OSError, ValueError) as exc:
        print(f"error: cannot open presentation: {exc}", file=sys.stderr)
        return 2

    errors: list[str] = []
    warnings: list[str] = []
    width = prs.slide_width / EMU_PER_INCH
    height = prs.slide_height / EMU_PER_INCH
    if abs(width - EXPECTED_W) > 0.02 or abs(height - EXPECTED_H) > 0.02:
        errors.append(f"expected 16:9 size {EXPECTED_W:.3f} x {EXPECTED_H:.3f}, got {width:.3f} x {height:.3f}")
    if len(prs.slides) < 3:
        warnings.append("deck has fewer than three slides")
    if expected_total is not None and len(prs.slides) != expected_total:
        errors.append(f"slide count does not match source JSON: expected {expected_total}, got {len(prs.slides)}")

    content_count = 0
    module_order = []
    accents_by_section: dict[str, set[str]] = {}
    for slide_index, slide in enumerate(prs.slides, 1):
        names = [shape.name for shape in slide.shapes]
        has_header = "style:header" in names
        has_logo = "style:school-emblem" in names
        has_nav = any(name.startswith("nav:") for name in names)
        has_title = "style:slide-title" in names
        page_numbers = [shape for shape in slide.shapes if shape.name == "style:page-number"]
        if args.allow_page_numbers:
            if len(page_numbers) != 1:
                errors.append(f"slide {slide_index}: expected one page number, found {len(page_numbers)}")
            else:
                page_number = page_numbers[0]
                if not page_number.has_text_frame or page_number.text.strip() != f"{slide_index} / {len(prs.slides)}":
                    errors.append(f"slide {slide_index}: incorrect page number")
                if page_number.left / EMU_PER_INCH < 11.5 or page_number.top / EMU_PER_INCH < 7.0:
                    errors.append(f"slide {slide_index}: page number must be in the bottom-right corner")
        elif page_numbers:
            errors.append(f"slide {slide_index}: page numbers require --allow-page-numbers")
        if slide_index == 1:
            errors.extend(validate_cover(slide, content_data))
        elif not has_header:
            errors.append(f"slide {slide_index}: missing green header")
        else:
            header_shape = next(shape for shape in slide.shapes if shape.name == "style:header")
            if fill_rgb(header_shape) != HEADER_GREEN:
                errors.append(
                    f"slide {slide_index}: header color changed; expected #{HEADER_GREEN}, "
                    f"got #{fill_rgb(header_shape) or 'none'}"
                )
        if not has_logo:
            errors.append(f"slide {slide_index}: missing school emblem")
        if has_nav or has_title:
            content_count += 1
            nav_shapes = sorted(
                (shape for shape in slide.shapes if shape.name.startswith("nav:")),
                key=lambda shape: shape.left,
            )
            labels = [shape.text if shape.has_text_frame else "" for shape in nav_shapes]
            if not labels or any(not label.strip() for label in labels) or len(set(labels)) != len(labels):
                errors.append(f"slide {slide_index}: navigation requires unique non-empty module names")
            if labels != expected_navigation:
                errors.append(f"slide {slide_index}: navigation does not match the fixed six module names and order")
            bottom_text_shapes = [
                shape for shape in slide.shapes
                if getattr(shape, "has_text_frame", False)
                and shape.text.strip()
                and shape.top / EMU_PER_INCH >= 7.0
                and not (args.allow_page_numbers and shape.name == "style:page-number")
            ]
            active_shapes = [
                shape for shape in slide.shapes
                if shape.name.startswith("nav:") and shape.name.endswith(":active")
            ]
            underline_shapes = [shape for shape in slide.shapes if shape.name == "style:active-underline"]
            accent_shapes = [shape for shape in slide.shapes if shape.name == "style:title-accent"]
            if not has_nav:
                errors.append(f"slide {slide_index}: content slide missing navigator")
            if len(active_shapes) != 1:
                errors.append(f"slide {slide_index}: expected one active navigator item, found {len(active_shapes)}")
            if len(underline_shapes) != 1:
                errors.append(f"slide {slide_index}: expected one active underline, found {len(underline_shapes)}")
            if len(accent_shapes) != 1:
                errors.append(f"slide {slide_index}: expected one section title accent, found {len(accent_shapes)}")
            title_shapes = [shape for shape in slide.shapes if shape.name == "style:slide-title"]
            if len(title_shapes) == 1 and title_shapes[0].text.strip() in GENERIC_STORY_TITLES:
                title = title_shapes[0].text.strip()
                warnings.append(
                    f"slide {slide_index}: generic title '{title}' may hide the page's point; "
                    "review the visible explanation and consider a more specific title"
                )
            if len(title_shapes) != 1:
                errors.append(f"slide {slide_index}: expected one content title, found {len(title_shapes)}")
            if expected_slides is not None and content_count <= len(expected_slides):
                expected_module, expected_title = expected_slides[content_count - 1]
                if slide_index != content_count + 1:
                    errors.append(f"slide {slide_index}: content position does not match source JSON")
                if len(active_shapes) == 1 and active_shapes[0].text != expected_module:
                    errors.append(f"slide {slide_index}: active module does not match source JSON; expected '{expected_module}'")
                if len(title_shapes) == 1 and title_shapes[0].text != expected_title:
                    errors.append(f"slide {slide_index}: content title or slide order does not match source JSON; expected '{expected_title}'")
            if len(title_shapes) == 1 and len(accent_shapes) == 1:
                title_shape = title_shapes[0]
                accent_shape = accent_shapes[0]
                if any(
                    abs(getattr(title_shape, edge) - getattr(accent_shape, edge)) > 914
                    for edge in ("left", "top", "height")
                ):
                    errors.append(f"slide {slide_index}: title accent does not align with title box")
                for component in (title_shape, accent_shape):
                    if component.auto_shape_type != MSO_SHAPE.RECTANGLE:
                        errors.append(f"slide {slide_index}: title components must have matching straight edges")
                    effect_references = component._element.xpath("./p:style/a:effectRef")
                    if component.shadow.inherit or any(reference.get("idx") != "0" for reference in effect_references):
                        errors.append(f"slide {slide_index}: title component inherits a separate shadow")
            if len(active_shapes) == 1 and len(underline_shapes) == 1:
                active_bottom = (active_shapes[0].top + active_shapes[0].height) / EMU_PER_INCH
                underline_top = underline_shapes[0].top / EMU_PER_INCH
                underline_gap = underline_top - active_bottom
                if underline_gap < -0.02 or underline_gap > 0.08:
                    errors.append(
                        f"slide {slide_index}: active underline gap is {underline_gap:.3f} in; "
                        "expected a visually attached gap between 0 and 0.08 in"
                    )
            if len(active_shapes) == 1:
                module = active_shapes[0].text
                if not module_order or module_order[-1] != module:
                    module_order.append(module)
                active_label = module.strip()
                duplicate_badges = [
                    shape for shape in slide.shapes
                    if shape is not active_shapes[0]
                    and getattr(shape, "has_text_frame", False)
                    and shape.text.strip() == active_label
                    and shape.left / EMU_PER_INCH > 10
                    and 1.15 < shape.top / EMU_PER_INCH < 2.2
                ]
                if duplicate_badges:
                    errors.append(f"slide {slide_index}: redundant upper-right section badge detected")
                if len(accent_shapes) == 1:
                    accent_color = fill_rgb(accent_shapes[0])
                    if accent_color:
                        accents_by_section.setdefault(active_label, set()).add(accent_color)
            if not has_title:
                errors.append(f"slide {slide_index}: content slide missing title")
            if bottom_text_shapes:
                errors.append(
                    f"slide {slide_index}: bottom footer text or page number detected; "
                    "content slides must not use persistent footers"
                )

        for shape in slide.shapes:
            x = shape.left / EMU_PER_INCH
            y = shape.top / EMU_PER_INCH
            w = shape.width / EMU_PER_INCH
            h = shape.height / EMU_PER_INCH
            if x < -0.01 or y < -0.01 or x + w > width + 0.01 or y + h > height + 0.01:
                errors.append(f"slide {slide_index}: shape '{shape.name}' extends beyond slide bounds")
            if has_nav or has_title:
                excluded = (
                    shape.name == "style:page-number"
                    or shape.name.startswith(("nav:", "style:bullet-marker:", "style:process-step:"))
                    or y < 1.152
                )
                if not excluded:
                    frames = [shape.text_frame] if getattr(shape, "has_text_frame", False) else []
                    if getattr(shape, "has_table", False):
                        frames.extend(cell.text_frame for cell in shape.table.iter_cells())
                    for frame in frames:
                        for paragraph in frame.paragraphs:
                            for run in paragraph.runs:
                                if run.text.strip() and run.font.size is not None and run.font.size.pt < 16:
                                    errors.append(
                                        f"slide {slide_index}: body text in '{shape.name}' is {run.font.size.pt:g} pt; minimum is 16 pt"
                                    )
            if getattr(shape, "has_text_frame", False):
                text = shape.text.strip()
                if not text:
                    continue
                area = max(w * h, 0.01)
                density = len(text) / area
                if density > 48 and len(text) > 40:
                    warnings.append(
                        f"slide {slide_index}: dense text in '{shape.name}' "
                        f"({len(text)} chars in {area:.2f} in^2)"
                    )

    if content_count == 0:
        errors.append("no content slides detected")
    elif module_order != expected_navigation:
        errors.append("content sections do not follow the required navigation module order")
    if expected_slides is not None and content_count != len(expected_slides):
        errors.append(f"content slide count does not match source JSON: expected {len(expected_slides)}, got {content_count}")
    for section, colors in accents_by_section.items():
        if len(colors) != 1:
            errors.append(f"section '{section}' uses inconsistent accent colors: {sorted(colors)}")
    for item in warnings:
        print(f"warning: {item}")
    for item in errors:
        print(f"error: {item}", file=sys.stderr)
    if errors:
        print(f"validation failed: {len(errors)} error(s), {len(warnings)} warning(s)", file=sys.stderr)
        return 1
    print(f"structural validation passed: {len(prs.slides)} slides, {content_count} content slides, {len(warnings)} warning(s)")
    print("Academic content quality requires review of the visible slides; planning metadata does not certify it.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
