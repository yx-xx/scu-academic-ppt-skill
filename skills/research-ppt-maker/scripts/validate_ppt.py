#!/usr/bin/env python3
"""Validate structural invariants of a generated research PPT."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pptx import Presentation


EMU_PER_INCH = 914400
EXPECTED_W = 13.333333
EXPECTED_H = 7.5
HEADER_GREEN = "54814F"


def fill_rgb(shape) -> str | None:
    try:
        value = shape.fill.fore_color.rgb
    except (AttributeError, TypeError):
        return None
    return str(value) if value is not None else None


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("presentation", type=Path)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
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

    content_count = 0
    accents_by_section: dict[str, set[str]] = {}
    for slide_index, slide in enumerate(prs.slides, 1):
        names = [shape.name for shape in slide.shapes]
        has_header = "style:header" in names
        has_logo = "style:school-emblem" in names
        has_nav = any(name.startswith("nav:") for name in names)
        has_title = "style:slide-title" in names
        if not has_header:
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
                active_label = active_shapes[0].text.strip()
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

        for shape in slide.shapes:
            x = shape.left / EMU_PER_INCH
            y = shape.top / EMU_PER_INCH
            w = shape.width / EMU_PER_INCH
            h = shape.height / EMU_PER_INCH
            if x < -0.01 or y < -0.01 or x + w > width + 0.01 or y + h > height + 0.01:
                errors.append(f"slide {slide_index}: shape '{shape.name}' extends beyond slide bounds")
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
    for section, colors in accents_by_section.items():
        if len(colors) != 1:
            errors.append(f"section '{section}' uses inconsistent accent colors: {sorted(colors)}")
    representative_colors = {next(iter(colors)) for colors in accents_by_section.values() if len(colors) == 1}
    if len(accents_by_section) > 1 and len(representative_colors) != len(accents_by_section):
        errors.append("different sections must use distinct low-saturation accent colors")
    for item in warnings:
        print(f"warning: {item}")
    for item in errors:
        print(f"error: {item}", file=sys.stderr)
    if errors:
        print(f"validation failed: {len(errors)} error(s), {len(warnings)} warning(s)", file=sys.stderr)
        return 1
    print(f"validation passed: {len(prs.slides)} slides, {content_count} content slides, {len(warnings)} warning(s)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
