#!/usr/bin/env python3
"""Windows PowerPoint COM live playback for cell_su7_local.

Modes:
  insert  (default)  Insert the native editable slide into active PowerPoint (or open it).
  reveal             Hide all shapes and reveal back-to-front in smooth batches.
  drag               Quick tracing (快速描摹): expand a drag preview rectangle over major
                     frames before revealing native shapes, then reveal editable text boxes.
"""
from __future__ import annotations

import argparse
import os
import sys
import time

MSO_FALSE, MSO_TRUE = 0, -1
MSO_SHAPE_RECTANGLE = 1


def get_app():
    import win32com.client as wc
    try:
        app = wc.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = wc.Dispatch("PowerPoint.Application")
    app.Visible = MSO_TRUE
    return app


def pump():
    try:
        import pythoncom
        pythoncom.PumpWaitingMessages()
    except Exception:
        pass


def insert_slide(app, pptx_path: str, new_pres: bool = False):
    abs_path = os.path.abspath(pptx_path)
    if new_pres or app.Presentations.Count == 0:
        pres = app.Presentations.Open(abs_path, ReadOnly=False, Untitled=True, WithWindow=True)
        return pres, pres.Slides(1)
    pres = app.ActivePresentation
    idx = pres.Slides.Count
    pres.Slides.InsertFromFile(abs_path, idx, 1, 1)
    slide = pres.Slides(idx + 1)
    try:
        app.ActiveWindow.View.GotoSlide(slide.SlideIndex)
    except Exception:
        pass
    return pres, slide


def play_reveal(slide, batch: int = 25, pause: float = 0.04):
    total = slide.Shapes.Count
    shapes = [slide.Shapes(i) for i in range(1, total + 1)]
    for sh in shapes:
        sh.Visible = MSO_FALSE
    pump()
    for i in range(0, len(shapes), max(1, batch)):
        for sh in shapes[i:i + batch]:
            sh.Visible = MSO_TRUE
        pump()
        time.sleep(pause)


def play_drag(slide, batch: int = 20, pause: float = 0.04):
    total = slide.Shapes.Count
    shapes = [slide.Shapes(i) for i in range(1, total + 1)]
    vector_shapes = [s for s in shapes if s.Type != 17]  # 17 = msoTextBox
    text_shapes = [s for s in shapes if s.Type == 17]
    for sh in shapes:
        sh.Visible = MSO_FALSE
    pump()

    # Animate drag box for large vector shapes, batch reveal smaller ones
    for i in range(0, len(vector_shapes), max(1, batch)):
        chunk = vector_shapes[i:i + batch]
        biggest = max(chunk, key=lambda s: float(s.Width) * float(s.Height))
        if float(biggest.Width) * float(biggest.Height) > 4000:
            box = slide.Shapes.AddShape(MSO_SHAPE_RECTANGLE, biggest.Left, biggest.Top, 2.0, 2.0)
            box.Fill.Visible = MSO_FALSE
            box.Line.Visible = MSO_TRUE
            box.Line.ForeColor.RGB = 0xD87800
            box.Line.Weight = 1.5
            for step in (0.35, 0.7, 1.0):
                box.Width = max(2.0, float(biggest.Width) * step)
                box.Height = max(2.0, float(biggest.Height) * step)
                pump()
                time.sleep(0.015)
            box.Delete()
        for sh in chunk:
            sh.Visible = MSO_TRUE
        pump()
        time.sleep(pause)

    # Reveal editable text boxes last
    for i in range(0, len(text_shapes), 8):
        for sh in text_shapes[i:i + 8]:
            sh.Visible = MSO_TRUE
        pump()
        time.sleep(pause)


def main() -> int:
    if sys.platform != "win32":
        sys.exit("PowerPoint COM playback requires Windows.")
    ap = argparse.ArgumentParser(description="Live PowerPoint playback for prepared editable PPTX.")
    ap.add_argument("pptx")
    ap.add_argument("--mode", choices=["insert", "reveal", "drag"], default="insert")
    ap.add_argument("--new", action="store_true")
    ap.add_argument("--batch", type=int, default=25)
    args = ap.parse_args()

    app = get_app()
    _, slide = insert_slide(app, args.pptx, new_pres=args.new)
    if args.mode == "reveal":
        play_reveal(slide, batch=args.batch)
    elif args.mode == "drag":
        play_drag(slide, batch=args.batch)
    print(f"PowerPoint playback complete (mode={args.mode}, shapes={slide.Shapes.Count})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
