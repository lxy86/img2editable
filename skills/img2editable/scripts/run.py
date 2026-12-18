#!/usr/bin/env python3
"""cell_su7_local one-shot pipeline:
original image -> auto OCR text-manifest.json -> clean text removal ->
VTracer spline SVG -> live text restoration (master.svg) ->
native editable PPTX (with compound holes & live text boxes) ->
optional PowerPoint playback / Illustrator export / fidelity comparison.
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
PY = sys.executable


def sh(*cmd: str) -> None:
    r = subprocess.run([PY, *cmd], capture_output=True, text=True)
    if r.stdout:
        sys.stdout.write(r.stdout)
    if r.stderr:
        sys.stderr.write(r.stderr)
    if r.returncode != 0:
        sys.exit(r.returncode)


def main() -> int:
    ap = argparse.ArgumentParser(description="Local free reproduction of cell_su7 image-to-editable-PPTX/AI pipeline.")
    ap.add_argument("--input-image", help="Original raster image (PNG/JPG/WebP)")
    ap.add_argument("--cleaned-image", help="Optional pre-cleaned (text-removed) image from an image-editing model")
    ap.add_argument("--text-manifest", help="Optional pre-built cell_su7 v1.0 text-manifest.json")
    ap.add_argument("--input-svg", help="Optional approved Master SVG (skips OCR/cleanup/vectorize)")
    ap.add_argument("--output-root", "-o", required=True)
    ap.add_argument("--preset", choices=["flat", "scientific", "photo"], default="flat")
    ap.add_argument("--no-text", action="store_true", help="Skip OCR text extraction (for text-free artwork)")
    ap.add_argument("--application", choices=["ppt", "ai", "none"], default="ppt")
    ap.add_argument("--mode", choices=["file", "insert", "reveal", "drag"], default="file")
    ap.add_argument("--new", action="store_true", help="PowerPoint: open in a new presentation")
    ap.add_argument("--compare", action="store_true", help="Render PPTX and compute SSIM/MAD + side_by_side.png")
    args = ap.parse_args()

    out = Path(args.output_root)
    out.mkdir(parents=True, exist_ok=True)

    master_svg = out / "master.svg"
    manifest_path = Path(args.text_manifest) if args.text_manifest else (out / "text-manifest.json")

    if args.input_svg:
        master_svg = Path(args.input_svg)
    else:
        if not args.input_image:
            sys.exit("Either --input-image or --input-svg is required.")
        # 1. Text manifest (auto RapidOCR unless provided or --no-text)
        has_manifest = False
        if not args.no_text:
            if not args.text_manifest:
                sh(str(HERE / "extract_text_manifest.py"), args.input_image, "-o", str(manifest_path))
            has_manifest = manifest_path.exists()

        # 2. Text removal (use model-cleaned image if provided, else local clean removal)
        if args.cleaned_image:
            vec_src = args.cleaned_image
        elif has_manifest:
            cleaned = out / "cleaned.png"
            sh(str(HERE / "remove_text.py"), args.input_image, str(manifest_path), "-o", str(cleaned))
            vec_src = str(cleaned)
        else:
            vec_src = args.input_image

        # 3. Local high-fidelity spline vectorization (VTracer)
        raw_svg = out / "raw.svg"
        sh(str(HERE / "vectorize_local.py"), vec_src, "-o", str(raw_svg), "--preset", args.preset)

        # 4. Live text restoration into Master SVG
        if has_manifest:
            sh(str(HERE / "merge_live_text.py"), "--input-svg", str(raw_svg),
               "--text-manifest", str(manifest_path), "--output-svg", str(master_svg))
        else:
            master_svg = raw_svg

    # 5. Native editable PPTX (always generated as deliverable / safety net)
    result_pptx = out / "result.pptx"
    sh(str(HERE / "svg_to_pptx.py"), str(master_svg), "-o", str(result_pptx))

    # 6. Optional visual comparison
    if args.compare and args.input_image:
        sh(str(HERE / "compare.py"), args.input_image, str(result_pptx), str(out / "check"))

    # 7. Optional live PowerPoint playback or Illustrator export
    if args.application == "ppt" and args.mode != "file":
        cmd = [str(HERE / "ppt_playback.py"), str(result_pptx), "--mode", args.mode]
        if args.new:
            cmd.append("--new")
        sh(*cmd)
    elif args.application == "ai":
        sh(str(HERE / "ai_export.py"), str(master_svg),
           "--save-ai", str(out / "result.ai"), "--export-png", str(out / "result_ai.png"))

    print(f"done: {result_pptx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
