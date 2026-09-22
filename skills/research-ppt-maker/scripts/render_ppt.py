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


def main() -> int:
    args = parse_args()
    source = args.presentation.resolve()
    output_dir = args.output_dir.resolve()
    if not source.is_file():
        print(f"error: presentation not found: {source}", file=sys.stderr)
        return 2
    office = shutil.which("libreoffice") or shutil.which("soffice")
    pdftoppm = shutil.which("pdftoppm")
    if not office or not pdftoppm:
        print("error: rendering requires libreoffice (or soffice) and pdftoppm", file=sys.stderr)
        return 2
    output_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="research-ppt-profile-") as profile:
        env = os.environ.copy()
        env["HOME"] = profile
        command = [
            office,
            f"-env:UserInstallation=file://{profile}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(source),
        ]
        result = subprocess.run(command, env=env, text=True, capture_output=True)
        if result.returncode != 0:
            print(result.stdout, file=sys.stderr)
            print(result.stderr, file=sys.stderr)
            return result.returncode
    pdf = output_dir / f"{source.stem}.pdf"
    if not pdf.is_file():
        print(f"error: LibreOffice did not produce {pdf}", file=sys.stderr)
        return 1
    prefix = output_dir / "slide"
    result = subprocess.run(
        [pdftoppm, "-png", "-r", str(args.dpi), str(pdf), str(prefix)],
        text=True,
        capture_output=True,
    )
    if result.returncode != 0:
        print(result.stderr, file=sys.stderr)
        return result.returncode
    png_count = len(list(output_dir.glob("slide-*.png")))
    print(f"rendered: {pdf} and {png_count} PNG slide(s) in {output_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
