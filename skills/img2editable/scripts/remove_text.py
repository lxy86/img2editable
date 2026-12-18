#!/usr/bin/env python3
"""Remove text pixels cleanly using a cell_su7 v1.0 text manifest.

On flat/uniform card backgrounds, replaces glyph pixels directly with the exact
local border colour (zero blur halo). On textured/gradient backgrounds, uses
OpenCV Telea inpainting. Non-text borders, arrows, and icons are preserved.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

import cv2
import numpy as np


def remove_text_from_image(image_path: str, manifest_path: str, out_path: str, pad: int = 2) -> int:
    img = cv2.imread(image_path, cv2.IMREAD_COLOR)
    if img is None:
        raise FileNotFoundError(f"Cannot read image: {image_path}")
    H, W = img.shape[:2]
    data = json.loads(Path(manifest_path).read_text(encoding="utf-8-sig"))
    elements = data.get("text_elements") if isinstance(data, dict) else data
    if elements is None:
        elements = data.get("items", [])

    cleaned = img.copy()
    inpaint_mask = np.zeros((H, W), dtype=np.uint8)
    total_px = 0

    for el in elements:
        bbox = el.get("source_bbox") or el.get("bbox")
        if not bbox:
            continue
        x, y, w, h = [int(round(float(v))) for v in bbox]
        x0, y0 = max(0, x - pad), max(0, y - pad)
        x1, y1 = min(W, x + w + pad), min(H, y + h + pad)
        sub = cleaned[y0:y1, x0:x1]
        if sub.size == 0:
            continue

        # Sample a 1px ring around the text box to determine local background colour & uniformity
        ring = np.concatenate([sub[0], sub[-1], sub[:, 0], sub[:, -1]]).astype(np.float32)
        bg = np.median(ring, axis=0)
        bg_std = float(np.std(ring, axis=0).mean())

        # Restrict edits inside polygon (if present) or inner bbox so nearby borders stay untouched
        poly_mask = np.zeros((y1 - y0, x1 - x0), dtype=np.uint8)
        if el.get("quad"):
            pts = np.array(el["quad"], dtype=np.int32) - np.array([x0, y0], dtype=np.int32)
            cv2.fillPoly(poly_mask, [pts], 255)
            poly_mask = cv2.dilate(poly_mask, np.ones((3, 3), np.uint8), iterations=1)
        else:
            poly_mask[:, :] = 255

        diff = np.linalg.norm(sub.astype(np.float32) - bg, axis=-1)
        glyph = ((diff > 24.0) & (poly_mask > 0)).astype(np.uint8) * 255
        glyph = cv2.dilate(glyph, np.ones((3, 3), np.uint8), iterations=1)
        # Never erase pixels outside the padded box
        px_count = int((glyph > 0).sum())
        total_px += px_count
        if px_count == 0:
            continue

        if bg_std < 14.0:
            # Uniform card / solid banner background -> exact solid fill (crisp, zero Telea smudge)
            sub[glyph > 0] = np.clip(np.round(bg), 0, 255).astype(np.uint8)
            cleaned[y0:y1, x0:x1] = sub
        else:
            inpaint_mask[y0:y1, x0:x1] |= glyph

    if (inpaint_mask > 0).any():
        cleaned = cv2.inpaint(cleaned, inpaint_mask, 3, cv2.INPAINT_TELEA)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    cv2.imwrite(str(out), cleaned)
    print(f"removed text: {total_px} px (inpainted {int((inpaint_mask > 0).sum())} px) -> {out}")
    return total_px


def main() -> int:
    ap = argparse.ArgumentParser(description="Remove text pixels listed in text-manifest.json.")
    ap.add_argument("image")
    ap.add_argument("manifest")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--pad", type=int, default=2)
    args = ap.parse_args()
    remove_text_from_image(args.image, args.manifest, args.out, pad=args.pad)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
