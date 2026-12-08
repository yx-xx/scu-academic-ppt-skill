#!/usr/bin/env python3
"""Render a PPTX to a PDF and per-slide PNG files for visual QA."""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("presentation", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--dpi", type=int, default=110)
    return parser.parse_args()


def find_working_pdftoppm() -> str | None:
    """Skip incompatible runtime binaries when a working PATH entry exists."""
    seen = set()
    for directory in os.get_exec_path():
        candidate = shutil.which("pdftoppm", path=directory)
        if not candidate:
            continue
        resolved = Path(candidate).resolve()
        if resolved in seen:
            continue
        seen.add(resolved)
        try:
            result = subprocess.run(
                [candidate, "-v"], text=True, capture_output=True, timeout=5,
            )
        except (OSError, subprocess.SubprocessError):
            continue
        if result.returncode == 0:
            return candidate
    return None


def main() -> int:
    args = parse_args()
    source = args.presentation.resolve()
    output_dir = args.output_dir.resolve()
    if not source.is_file():
        print(f"error: presentation not found: {source}", file=sys.stderr)
        return 2
    office = shutil.which("libreoffice") or shutil.which("soffice")
    pdftoppm = find_working_pdftoppm()
    if not office or not pdftoppm:
        print("error: rendering requires libreoffice (or soffice) and a working pdftoppm", file=sys.stderr)
        return 2
    output_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="research-ppt-profile-") as profile:
        staged_dir = Path(profile) / "rendered"
        staged_dir.mkdir()
        env = os.environ.copy()
        env["HOME"] = profile
        command = [
            office,
            f"-env:UserInstallation=file://{profile}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(staged_dir),
            str(source),
        ]
        result = subprocess.run(command, env=env, text=True, capture_output=True)
        if result.returncode != 0:
            print(result.stdout, file=sys.stderr)
            print(result.stderr, file=sys.stderr)
            return result.returncode
        staged_pdf = staged_dir / f"{source.stem}.pdf"
        if not staged_pdf.is_file():
            print(f"error: LibreOffice did not produce {staged_pdf.name}", file=sys.stderr)
            return 1
        prefix = staged_dir / "slide"
        result = subprocess.run(
            [pdftoppm, "-png", "-r", str(args.dpi), str(staged_pdf), str(prefix)],
            text=True,
            capture_output=True,
        )
        if result.returncode != 0:
            print(result.stderr, file=sys.stderr)
            return result.returncode
        pngs = sorted(staged_dir.glob("slide-*.png"))
        if not pngs:
            print("error: pdftoppm did not produce any slide previews", file=sys.stderr)
            return 1
        pdf = output_dir / staged_pdf.name
        shutil.copy2(staged_pdf, pdf)
        for stale in output_dir.glob("slide-*.png"):
            if stale.stem.removeprefix("slide-").isdigit():
                stale.unlink()
        for image in pngs:
            shutil.copy2(image, output_dir / image.name)
        png_count = len(pngs)
    print(f"rendered: {pdf} and {png_count} PNG slide(s) in {output_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
