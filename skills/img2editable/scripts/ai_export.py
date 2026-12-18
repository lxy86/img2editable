#!/usr/bin/env python3
"""Open a Master SVG in Adobe Illustrator via COM ExtendScript and export .ai / .png."""
from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
from pathlib import Path


def build_jsx(svg_path: str, save_ai: str | None, export_png: str | None) -> str:
    lines = [
        f"var svgFile = new File({json.dumps(os.path.abspath(svg_path))});",
        "var doc = app.open(svgFile);",
        "app.redraw();",
    ]
    if save_ai:
        lines += [
            f"var aiFile = new File({json.dumps(os.path.abspath(save_ai))});",
            "var aiOpts = new IllustratorSaveOptions();",
            "doc.saveAs(aiFile, aiOpts);",
        ]
    if export_png:
        lines += [
            f"var pngFile = new File({json.dumps(os.path.abspath(export_png))});",
            "var pngOpts = new ExportOptionsPNG24();",
            "pngOpts.artBoardClipping = true;",
            "pngOpts.transparency = false;",
            "doc.exportFile(pngFile, ExportType.PNG24, pngOpts);",
        ]
    return "\n".join(lines) + "\n"


def main() -> int:
    ap = argparse.ArgumentParser(description="Open Master SVG in Adobe Illustrator and save .ai / .png.")
    ap.add_argument("svg")
    ap.add_argument("--save-ai", default=None)
    ap.add_argument("--export-png", default=None)
    ap.add_argument("--write-jsx", default=None, help="Only write the .jsx script without launching Illustrator.")
    args = ap.parse_args()

    jsx = build_jsx(args.svg, args.save_ai, args.export_png)
    if args.write_jsx:
        p = Path(args.write_jsx)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(jsx, encoding="utf-8")
        print(f"wrote JSX -> {p}")
        return 0

    if sys.platform != "win32":
        sys.exit("Illustrator COM execution requires Windows (use --write-jsx on other platforms).")

    import win32com.client as wc
    with tempfile.NamedTemporaryFile("w", suffix=".jsx", delete=False, encoding="utf-8") as f:
        f.write(jsx)
        jsx_path = f.name
    try:
        app = wc.Dispatch("Illustrator.Application")
        app.DoJavaScriptFile(jsx_path)
    finally:
        if os.path.exists(jsx_path):
            os.remove(jsx_path)
    print("Illustrator export complete.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
