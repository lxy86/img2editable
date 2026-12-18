#!/usr/bin/env python3
"""Render PPTX -> PNG (LibreOffice or Windows PowerPoint COM) and score against original."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys

import cv2
import numpy as np
from skimage.metrics import structural_similarity as ssim


def render_pptx_to_png(pptx: str, outdir: str, w: int, h: int) -> str:
    render_png = os.path.abspath(os.path.join(outdir, "render.png"))
    soffice_py = "/mnt/skills/public/pptx/scripts/office/soffice.py"
    has_lo = (os.path.exists(soffice_py) or shutil.which("soffice") is not None) and shutil.which("pdftoppm") is not None
    if has_lo:
        cmd = ["python3", soffice_py] if os.path.exists(soffice_py) else ["soffice"]
        subprocess.run(cmd + ["--headless", "--convert-to", "pdf", "--outdir", outdir, pptx], check=True, capture_output=True)
        pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
        try:
            from pptx import Presentation
            slide_in = Presentation(pptx).slide_width / 914400.0
        except Exception:
            slide_in = 13.333
        dpi = max(110, int(round(w / slide_in)) + 1)
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-singlefile", pdf, os.path.join(outdir, "render")], check=True)
        return render_png
    if sys.platform == "win32":
        import win32com.client as wc
        launched = False
        try:
            app = wc.GetActiveObject("PowerPoint.Application")
        except Exception:
            app = wc.Dispatch("PowerPoint.Application")
            launched = True
        try:
            pres = app.Presentations.Open(os.path.abspath(pptx), ReadOnly=True, Untitled=False, WithWindow=False)
            try:
                pres.Slides(1).Export(render_png, "PNG", int(w), int(h))
            finally:
                pres.Close()
        finally:
            if launched and app.Presentations.Count == 0:
                app.Quit()
        return render_png
    raise RuntimeError("Neither LibreOffice nor Windows PowerPoint COM is available.")


def main() -> int:
    orig, pptx, outdir = sys.argv[1:4]
    os.makedirs(outdir, exist_ok=True)
    a = cv2.imread(orig)
    if a is None:
        sys.exit(f"Cannot read original image: {orig}")
    render_png = render_pptx_to_png(pptx, outdir, a.shape[1], a.shape[0])
    b = cv2.imread(render_png)
    if b.shape[:2] != a.shape[:2]:
        b = cv2.resize(b, (a.shape[1], a.shape[0]), interpolation=cv2.INTER_AREA)
    mad = float(np.abs(a.astype(float) - b.astype(float)).mean())
    s = float(ssim(cv2.cvtColor(a, cv2.COLOR_BGR2GRAY), cv2.cvtColor(b, cv2.COLOR_BGR2GRAY)))
    diff = cv2.applyColorMap(
        np.clip(np.abs(a.astype(int) - b.astype(int)).sum(-1) // 2, 0, 255).astype(np.uint8),
        cv2.COLORMAP_INFERNO,
    )
    cv2.imwrite(os.path.join(outdir, "side_by_side.png"), np.hstack([a, b, diff]))
    print(f"mean_abs_diff={mad:.2f}/255  ssim={s:.4f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
