#!/usr/bin/env python3
"""Merge a cell_su7 v1.0 text-manifest.json into a vector SVG as live editable <text>."""
from __future__ import annotations

import argparse
import json
import math
import re
import xml.etree.ElementTree as ET
from pathlib import Path

SVG_NS = "http://www.w3.org/2000/svg"
ET.register_namespace("", SVG_NS)


def parse_viewbox(root: ET.Element) -> tuple[float, float, float, float]:
    raw = root.get("viewBox")
    if raw:
        parts = [float(p) for p in re.split(r"[\s,]+", raw.strip()) if p]
        if len(parts) == 4 and parts[2] > 0 and parts[3] > 0:
            return parts[0], parts[1], parts[2], parts[3]
    w = float(re.sub(r"[^0-9.+-]", "", root.get("width", "0")) or 0)
    h = float(re.sub(r"[^0-9.+-]", "", root.get("height", "0")) or 0)
    if w <= 0 or h <= 0:
        raise ValueError("SVG requires valid viewBox or width/height")
    root.set("viewBox", f"0 0 {w:g} {h:g}")
    return 0.0, 0.0, w, h


def merge_text(input_svg: str, manifest_path: str, output_svg: str) -> int:
    tree = ET.parse(input_svg)
    root = tree.getroot()
    if any(n.tag.split("}")[-1] == "image" for n in root.iter()):
        raise ValueError("Input SVG contains a raster <image> node")

    manifest = json.loads(Path(manifest_path).read_text(encoding="utf-8-sig"))
    if manifest.get("schema_version") != "1.0":
        raise ValueError("text-manifest.json schema_version must be '1.0'")
    elements = manifest.get("text_elements", [])
    canvas = manifest.get("source_canvas", {})
    cw = float(canvas.get("width", 0))
    ch = float(canvas.get("height", 0))

    vx, vy, vw, vh = parse_viewbox(root)
    sx = (vw / cw) if cw > 0 else 1.0
    sy = (vh / ch) if ch > 0 else 1.0

    added = 0
    for idx, item in enumerate(elements, start=1):
        content = str(item.get("content", "")).strip()
        if not content:
            continue
        space = item.get("coordinate_space", "pixels")
        if space == "normalized":
            x = vx + float(item["x"]) * vw
            y = vy + float(item["y"]) * vh
        elif space == "pixels":
            x = vx + float(item["x"]) * sx
            y = vy + float(item["y"]) * sy
        else:
            x = float(item["x"])
            y = float(item["y"])

        fsize = float(item.get("font_size", 14))
        if item.get("font_size_space") == "normalized":
            fsize = fsize * vh
        elif space == "pixels":
            fsize = fsize * sy

        attrs = {
            "id": str(item.get("id", f"label-{idx}")),
            "x": f"{x:.2f}",
            "y": f"{y:.2f}",
            "fill": str(item.get("fill", "#111111")),
            "font-family": str(item.get("font_family", "Arial")),
            "font-size": f"{fsize:.2f}",
            "font-weight": str(item.get("font_weight", "normal")),
            "font-style": str(item.get("font_style", "normal")),
            "text-anchor": str(item.get("text_anchor", "start")),
            "data-paint-order": str(int(item.get("paint_order", 9000 + idx))),
        }
        if item.get("source_bbox"):
            bx, by, bw, bh = item["source_bbox"]
            attrs["data-bbox"] = f"{vx + bx * sx:.2f},{vy + by * sy:.2f},{bw * sx:.2f},{bh * sy:.2f}"
        rot = float(item.get("rotation", 0))
        if rot:
            attrs["transform"] = f"rotate({rot:g} {x:.2f} {y:.2f})"

        lines = content.splitlines()
        if len(lines) == 1:
            el = ET.SubElement(root, f"{{{SVG_NS}}}text", attrs)
            el.text = lines[0]
        else:
            lh = float(item.get("line_height", 1.2)) * fsize
            g = ET.SubElement(root, f"{{{SVG_NS}}}g", {"id": attrs["id"], "data-paint-order": attrs["data-paint-order"]})
            for li, line in enumerate(lines):
                la = dict(attrs)
                la["id"] = f"{attrs['id']}-line-{li + 1}"
                la["y"] = f"{y + li * lh:.2f}"
                sub = ET.SubElement(g, f"{{{SVG_NS}}}text", la)
                sub.text = line
        added += 1

    out = Path(output_svg)
    out.parent.mkdir(parents=True, exist_ok=True)
    tree.write(out, encoding="utf-8", xml_declaration=True)
    print(f"merged {added} live text elements -> {out}")
    return added


def main() -> int:
    ap = argparse.ArgumentParser(description="Merge text-manifest.json into vector SVG -> Master SVG.")
    ap.add_argument("--input-svg", required=True)
    ap.add_argument("--text-manifest", required=True)
    ap.add_argument("--output-svg", required=True)
    args = ap.parse_args()
    merge_text(args.input_svg, args.text_manifest, args.output_svg)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
