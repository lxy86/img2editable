#!/usr/bin/env python3
"""Automatic local CJK + Latin OCR -> cell_su7 v1.0 text-manifest.json.

Uses RapidOCR (ONNX, offline, free) to detect text boxes, text content,
foreground colour, approximate font size, weight, and rotation.
Writes text-manifest.json and an annotated text_overlay.png for review.
"""
from __future__ import annotations

import argparse
import json
import math
import os
from pathlib import Path

import cv2
import numpy as np


def has_cjk(text: str) -> bool:
    return any("\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" for ch in text)


def rgb_to_hex(rgb: list[int]) -> str:
    return "#{:02X}{:02X}{:02X}".format(
        max(0, min(255, int(rgb[0]))),
        max(0, min(255, int(rgb[1]))),
        max(0, min(255, int(rgb[2]))),
    )


def estimate_style(img_bgr: np.ndarray, bbox: list[int], text: str) -> tuple[str, str]:
    H, W = img_bgr.shape[:2]
    x, y, w, h = bbox
    x0, y0 = max(0, x - 2), max(0, y - 2)
    x1, y1 = min(W, x + w + 2), min(H, y + h + 2)
    roi = img_bgr[y0:y1, x0:x1]
    if roi.size == 0:
        return "#111111", "normal"
    border = np.concatenate([roi[0], roi[-1], roi[:, 0], roi[:, -1]]).astype(np.float32)
    bg = np.median(border, axis=0)
    dist = np.linalg.norm(roi.astype(np.float32) - bg, axis=-1)
    thr = max(25.0, float(np.percentile(dist, 82)))
    fg_mask = dist > thr
    if fg_mask.any():
        fg_bgr = np.median(roi[fg_mask], axis=0)
        fill = rgb_to_hex([int(round(fg_bgr[2])), int(round(fg_bgr[1])), int(round(fg_bgr[0]))])
    else:
        fill = "#111111"
    # Bold heuristic: high ink coverage inside tight text box or large title height
    inner = img_bgr[max(0, y):min(H, y + h), max(0, x):min(W, x + w)]
    if inner.size > 0:
        idist = np.linalg.norm(inner.astype(np.float32) - bg, axis=-1)
        coverage = float((idist > 35.0).mean())
    else:
        coverage = 0.0
    weight = "bold" if (h >= 24 or coverage > 0.30) else "normal"
    return fill, weight


def extract_manifest(image_path: str, min_score: float = 0.45) -> dict:
    from rapidocr_onnxruntime import RapidOCR

    img = cv2.imread(image_path, cv2.IMREAD_COLOR)
    if img is None:
        raise FileNotFoundError(f"Cannot read image: {image_path}")
    H, W = img.shape[:2]
    ocr = RapidOCR()
    results, _ = ocr(image_path)
    elements = []
    for idx, item in enumerate(results or [], start=1):
        quad, content, score = item[0], str(item[1]).strip(), float(item[2])
        if not content or score < min_score:
            continue
        pts = np.array(quad, dtype=np.float32)
        xs, ys = pts[:, 0], pts[:, 1]
        left = int(max(0, math.floor(float(xs.min()))))
        top = int(max(0, math.floor(float(ys.min()))))
        right = int(min(W, math.ceil(float(xs.max()))))
        bottom = int(min(H, math.ceil(float(ys.max()))))
        bw, bh = max(1, right - left), max(1, bottom - top)

        # Filter out low-confidence single-character icon false positives
        if len(content) == 1 and score < 0.85:
            continue
        # Estimate orientation from top edge vector (p0 -> p1)
        dx = float(pts[1, 0] - pts[0, 0])
        dy = float(pts[1, 1] - pts[0, 1])
        angle = math.degrees(math.atan2(dy, dx))
        rotation = 0
        if abs(angle + 90) < 25:
            rotation = 270
        elif abs(angle - 90) < 25:
            rotation = 90

        fill, weight = estimate_style(img, [left, top, bw, bh], content)
        # Visual height along reading direction
        line_h = bw if rotation in (90, 270) else bh
        font_size = round(max(6.0, line_h * 0.80), 2)
        font_family = "Microsoft YaHei" if has_cjk(content) else "Arial"
        # Baseline anchor: left edge, ~82% down from top
        bx = float(left)
        by = float(top + bh * 0.82)
        elements.append(
            {
                "id": f"label-{idx}",
                "content": content,
                "source_bbox": [left, top, bw, bh],
                "quad": [[round(float(p[0]), 1), round(float(p[1]), 1)] for p in pts],
                "x": round(bx, 2),
                "y": round(by, 2),
                "coordinate_space": "pixels",
                "font_size": font_size,
                "font_size_space": "pixels",
                "font_family": font_family,
                "font_weight": weight,
                "font_style": "normal",
                "fill": fill,
                "text_anchor": "start",
                "rotation": rotation,
                "line_height": 1.2,
                "paint_order": 9000 + idx,
                "confidence": round(score, 4),
            }
        )
    elements.sort(key=lambda e: (e["source_bbox"][1], e["source_bbox"][0]))
    for idx, el in enumerate(elements, start=1):
        el["id"] = f"label-{idx}"
        el["paint_order"] = 9000 + idx
    return {
        "schema_version": "1.0",
        "source_canvas": {"width": W, "height": H},
        "text_elements": elements,
    }


def write_overlay(image_path: str, manifest: dict, overlay_path: str) -> None:
    img = cv2.imread(image_path, cv2.IMREAD_COLOR)
    for idx, el in enumerate(manifest["text_elements"], start=1):
        x, y, w, h = el["source_bbox"]
        cv2.rectangle(img, (x, y), (x + w, y + h), (0, 0, 255), 2)
        cv2.putText(img, str(idx), (x, max(12, y - 2)), cv2.FONT_HERSHEY_SIMPLEX, 0.45, (0, 0, 255), 1)
    cv2.imwrite(overlay_path, img)


def main() -> int:
    ap = argparse.ArgumentParser(description="Extract cell_su7 v1.0 text manifest via local RapidOCR.")
    ap.add_argument("image")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--overlay", default=None)
    ap.add_argument("--min-score", type=float, default=0.45)
    args = ap.parse_args()

    manifest = extract_manifest(args.image, min_score=args.min_score)
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    overlay = args.overlay or str(out_path.with_name(out_path.stem + "_overlay.png"))
    write_overlay(args.image, manifest, overlay)
    print(f"extracted {len(manifest['text_elements'])} text elements -> {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
