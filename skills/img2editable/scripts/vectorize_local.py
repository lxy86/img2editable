#!/usr/bin/env python3
"""Local high-fidelity image -> vector SVG using VTracer (Rust spline engine).

Produces a clean, hierarchical, stacked Bézier SVG with an explicit viewBox
and zero raster <image> nodes. Presets tune precision for flat diagrams vs.
dense scientific figures.
"""
from __future__ import annotations

import argparse
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import cv2
import vtracer

SVG_NS = "http://www.w3.org/2000/svg"
ET.register_namespace("", SVG_NS)

PRESETS = {
    "flat": dict(
        colormode="color",
        hierarchical="stacked",
        mode="spline",
        filter_speckle=6,
        color_precision=6,
        layer_difference=18,
        corner_threshold=55,
        length_threshold=4.0,
        max_iterations=10,
        splice_threshold=45,
        path_precision=2,
    ),
    "scientific": dict(
        colormode="color",
        hierarchical="stacked",
        mode="spline",
        filter_speckle=4,
        color_precision=7,
        layer_difference=14,
        corner_threshold=60,
        length_threshold=3.5,
        max_iterations=10,
        splice_threshold=45,
        path_precision=2,
    ),
    "photo": dict(
        colormode="color",
        hierarchical="stacked",
        mode="spline",
        filter_speckle=8,
        color_precision=6,
        layer_difference=24,
        corner_threshold=65,
        length_threshold=5.0,
        max_iterations=8,
        splice_threshold=45,
        path_precision=2,
    ),
}


def ensure_viewbox_and_ids(svg_path: Path, width: int, height: int) -> int:
    tree = ET.parse(svg_path)
    root = tree.getroot()
    root.set("width", str(width))
    root.set("height", str(height))
    root.set("viewBox", f"0 0 {width} {height}")
    count = 0
    for node in root.iter():
        if node.tag.split("}")[-1] == "path":
            count += 1
            if not node.get("id"):
                node.set("id", f"path-{count}")
    tree.write(svg_path, encoding="utf-8", xml_declaration=True)
    return count


def vectorize_image(image_path: str, out_svg: str, preset: str = "flat", filter_speckle: int | None = None) -> int:
    img = cv2.imread(image_path, cv2.IMREAD_COLOR)
    if img is None:
        raise FileNotFoundError(f"Cannot read image: {image_path}")
    H, W = img.shape[:2]

    # vtracer accepts PNG/JPG/BMP/WebP; write temp PNG if input is WebP for maximum compatibility
    src = Path(image_path)
    out = Path(out_svg)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp_png = None
    if src.suffix.lower() not in {".png", ".jpg", ".jpeg", ".bmp"}:
        tmp_png = out.with_suffix(".vtracer_tmp.png")
        cv2.imwrite(str(tmp_png), img)
        in_file = str(tmp_png)
    else:
        in_file = str(src)

    cfg = dict(PRESETS.get(preset, PRESETS["flat"]))
    if filter_speckle is not None:
        cfg["filter_speckle"] = int(filter_speckle)

    try:
        if hasattr(vtracer, "convert_image_to_svg_py"):
            # vtracer < 1.0
            vtracer.convert_image_to_svg_py(in_file, str(out), **cfg)
        else:
            # vtracer >= 1.0: Config object + convert_file; colormode="color"
            # is the default (bw=False), so it has no Config attribute.
            config = vtracer.Config()
            for key, value in cfg.items():
                if key == "colormode":
                    continue  # color is the vtracer>=1.0 default
                elif hasattr(config, key):
                    setattr(config, key, value)
            vtracer.convert_file(in_file, str(out), config)
    finally:
        if tmp_png and tmp_png.exists():
            tmp_png.unlink()

    n_paths = ensure_viewbox_and_ids(out, W, H)
    print(f"vectorized {n_paths} spline paths ({W}x{H}, preset={preset}) -> {out}")
    return n_paths


def main() -> int:
    ap = argparse.ArgumentParser(description="Vectorize raster image to clean Bézier SVG via VTracer.")
    ap.add_argument("image")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--preset", choices=list(PRESETS.keys()), default="flat")
    ap.add_argument("--filter-speckle", type=int, default=None)
    args = ap.parse_args()
    vectorize_image(args.image, args.out, preset=args.preset, filter_speckle=args.filter_speckle)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
