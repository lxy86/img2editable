#!/usr/bin/env python3
"""Convert a Master SVG (VTracer / cell_su7 vector paths + live <text>) into a native editable PPTX.

- Every <path> becomes a native PowerPoint custom-geometry Freeform (<a:custGeom>)
  with cubic Bézier curves and preserved compound-path holes.
- Source paint order (back-to-front) is preserved strictly.
- Every <text> becomes a real editable PowerPoint TextBox (never outlined).
- Slide aspect ratio matches the SVG viewBox exactly with zero margins.
"""
from __future__ import annotations

import argparse
import math
import re
import xml.etree.ElementTree as ET
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

EMU_PER_IN = 914400
EMU_PER_PT = 12700.0
PATH_EXTENT = 100000

TOKEN_RE = re.compile(r"[MmLlHhVvCcSsQqTtZz]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?")
TRANSLATE_RE = re.compile(r"translate\(\s*([-+]?[\d.eE+-]+)(?:[\s,]+([-+]?[\d.eE+-]+))?\s*\)")
ROTATE_RE = re.compile(r"rotate\(\s*([-+]?[\d.eE+-]+)")
HEX_RE = re.compile(r"^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")
RGB_RE = re.compile(r"^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$")

ALIGN_MAP = {
    "start": PP_ALIGN.LEFT,
    "left": PP_ALIGN.LEFT,
    "middle": PP_ALIGN.CENTER,
    "center": PP_ALIGN.CENTER,
    "end": PP_ALIGN.RIGHT,
    "right": PP_ALIGN.RIGHT,
}


def esc(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def parse_color(val: str | None) -> tuple[int, int, int] | None:
    if not val:
        return None
    s = val.strip()
    if s.lower() == "none":
        return None
    m = HEX_RE.match(s)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    m = RGB_RE.match(s)
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    named = {"black": (0, 0, 0), "white": (255, 255, 255), "red": (255, 0, 0), "blue": (0, 0, 255)}
    return named.get(s.lower())


def parse_viewbox(root: ET.Element) -> tuple[float, float, float, float]:
    vb = root.get("viewBox")
    if vb:
        p = [float(x) for x in re.split(r"[\s,]+", vb.strip()) if x]
        if len(p) == 4 and p[2] > 0 and p[3] > 0:
            return p[0], p[1], p[2], p[3]
    w = float(re.sub(r"[^0-9.+-]", "", root.get("width", "0")) or 0)
    h = float(re.sub(r"[^0-9.+-]", "", root.get("height", "0")) or 0)
    if w <= 0 or h <= 0:
        raise ValueError("SVG missing valid viewBox/width/height")
    return 0.0, 0.0, w, h


def parse_translate(transform: str | None) -> tuple[float, float]:
    if not transform:
        return 0.0, 0.0
    tx, ty = 0.0, 0.0
    for m in TRANSLATE_RE.finditer(transform):
        tx += float(m.group(1))
        ty += float(m.group(2)) if m.group(2) is not None else 0.0
    return tx, ty


def parse_svg_path(d: str, tx: float = 0.0, ty: float = 0.0) -> list[tuple]:
    """Parse SVG path 'd' into absolute commands: ('M', x, y), ('L', x, y), ('C', x1, y1, x2, y2, x, y), ('Z',)."""
    tokens = TOKEN_RE.findall(d)
    cmds: list[tuple] = []
    i = 0
    n = len(tokens)
    cx, cy = 0.0, 0.0
    sx, sy = 0.0, 0.0
    last_ctrl = None
    last_cmd = ""

    def next_f() -> float:
        nonlocal i
        v = float(tokens[i])
        i += 1
        return v

    def is_num(idx: int) -> bool:
        return idx < n and not tokens[idx][0].isalpha()

    cmd = ""
    while i < n:
        if tokens[i][0].isalpha():
            cmd = tokens[i]
            i += 1
        elif not cmd:
            break

        if cmd in ("M", "m"):
            rel = cmd == "m"
            first = True
            while is_num(i):
                x, y = next_f(), next_f()
                if rel:
                    x += cx
                    y += cy
                cx, cy = x, y
                if first:
                    sx, sy = cx, cy
                    cmds.append(("M", cx + tx, cy + ty))
                    first = False
                else:
                    cmds.append(("L", cx + tx, cy + ty))
                last_ctrl = None
            last_cmd = cmd
            cmd = "l" if rel else "L"
        elif cmd in ("L", "l"):
            rel = cmd == "l"
            while is_num(i):
                x, y = next_f(), next_f()
                if rel:
                    x += cx
                    y += cy
                cx, cy = x, y
                cmds.append(("L", cx + tx, cy + ty))
                last_ctrl = None
            last_cmd = cmd
        elif cmd in ("H", "h"):
            rel = cmd == "h"
            while is_num(i):
                x = next_f()
                cx = cx + x if rel else x
                cmds.append(("L", cx + tx, cy + ty))
                last_ctrl = None
            last_cmd = cmd
        elif cmd in ("V", "v"):
            rel = cmd == "v"
            while is_num(i):
                y = next_f()
                cy = cy + y if rel else y
                cmds.append(("L", cx + tx, cy + ty))
                last_ctrl = None
            last_cmd = cmd
        elif cmd in ("C", "c"):
            rel = cmd == "c"
            while is_num(i):
                x1, y1, x2, y2, x, y = next_f(), next_f(), next_f(), next_f(), next_f(), next_f()
                if rel:
                    x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy
                cmds.append(("C", x1 + tx, y1 + ty, x2 + tx, y2 + ty, x + tx, y + ty))
                last_ctrl = (x2, y2)
                cx, cy = x, y
            last_cmd = cmd
        elif cmd in ("S", "s"):
            rel = cmd == "s"
            while is_num(i):
                x2, y2, x, y = next_f(), next_f(), next_f(), next_f()
                if rel:
                    x2 += cx; y2 += cy; x += cx; y += cy
                if last_cmd in ("C", "c", "S", "s") and last_ctrl is not None:
                    x1, y1 = 2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]
                else:
                    x1, y1 = cx, cy
                cmds.append(("C", x1 + tx, y1 + ty, x2 + tx, y2 + ty, x + tx, y + ty))
                last_ctrl = (x2, y2)
                cx, cy = x, y
            last_cmd = cmd
        elif cmd in ("Q", "q"):
            rel = cmd == "q"
            while is_num(i):
                qx, qy, x, y = next_f(), next_f(), next_f(), next_f()
                if rel:
                    qx += cx; qy += cy; x += cx; y += cy
                # Elevate quadratic Bézier to cubic Bézier
                x1 = cx + (2.0 / 3.0) * (qx - cx)
                y1 = cy + (2.0 / 3.0) * (qy - cy)
                x2 = x + (2.0 / 3.0) * (qx - x)
                y2 = y + (2.0 / 3.0) * (qy - y)
                cmds.append(("C", x1 + tx, y1 + ty, x2 + tx, y2 + ty, x + tx, y + ty))
                last_ctrl = (qx, qy)
                cx, cy = x, y
            last_cmd = cmd
        elif cmd in ("Z", "z"):
            cmds.append(("Z",))
            cx, cy = sx, sy
            last_ctrl = None
            last_cmd = cmd
        else:
            break
    return cmds


def add_path_shape(slide, cmds: list[tuple], fill_rgb: tuple[int, int, int] | None,
                   stroke_rgb: tuple[int, int, int] | None, stroke_w: float,
                   opacity: float, shape_id: int, name: str,
                   vx: float, vy: float, scale_emu: float) -> bool:
    pts_x: list[float] = []
    pts_y: list[float] = []
    for c in cmds:
        op = c[0]
        if op in ("M", "L"):
            pts_x.append(c[1]); pts_y.append(c[2])
        elif op == "C":
            pts_x.extend([c[1], c[3], c[5]])
            pts_y.extend([c[2], c[4], c[6]])
    if not pts_x:
        return False

    min_x, max_x = min(pts_x), max(pts_x)
    min_y, max_y = min(pts_y), max(pts_y)
    bw = max(max_x - min_x, 1e-3)
    bh = max(max_y - min_y, 1e-3)
    # Skip microscopic degenerate specks
    if bw < 0.35 and bh < 0.35:
        return False

    def loc(px: float, py: float) -> tuple[int, int]:
        lx = int(round((px - min_x) / bw * PATH_EXTENT))
        ly = int(round((py - min_y) / bh * PATH_EXTENT))
        return lx, ly

    parts: list[str] = []
    for c in cmds:
        op = c[0]
        if op == "M":
            x, y = loc(c[1], c[2])
            parts.append(f'<a:moveTo><a:pt x="{x}" y="{y}"/></a:moveTo>')
        elif op == "L":
            x, y = loc(c[1], c[2])
            parts.append(f'<a:lnTo><a:pt x="{x}" y="{y}"/></a:lnTo>')
        elif op == "C":
            x1, y1 = loc(c[1], c[2])
            x2, y2 = loc(c[3], c[4])
            x3, y3 = loc(c[5], c[6])
            parts.append(
                f'<a:cubicBezTo><a:pt x="{x1}" y="{y1}"/>'
                f'<a:pt x="{x2}" y="{y2}"/><a:pt x="{x3}" y="{y3}"/></a:cubicBezTo>'
            )
        elif op == "Z":
            parts.append("<a:close/>")

    alpha_val = max(0, min(100000, int(round(opacity * 100000))))
    alpha_tag = f'<a:alpha val="{alpha_val}"/>' if alpha_val < 100000 else ""
    if fill_rgb is not None:
        fh = f"{fill_rgb[0]:02X}{fill_rgb[1]:02X}{fill_rgb[2]:02X}"
        fill_xml = f'<a:solidFill><a:srgbClr val="{fh}">{alpha_tag}</a:srgbClr></a:solidFill>'
    else:
        fill_xml = "<a:noFill/>"

    if stroke_rgb is not None and stroke_w > 0:
        sh = f"{stroke_rgb[0]:02X}{stroke_rgb[1]:02X}{stroke_rgb[2]:02X}"
        sw_emu = max(3175, int(round(stroke_w * scale_emu)))
        ln_xml = f'<a:ln w="{sw_emu}"><a:solidFill><a:srgbClr val="{sh}">{alpha_tag}</a:srgbClr></a:solidFill></a:ln>'
    else:
        ln_xml = "<a:ln><a:noFill/></a:ln>"

    off_x = int(round((min_x - vx) * scale_emu))
    off_y = int(round((min_y - vy) * scale_emu))
    ext_x = max(1, int(round(bw * scale_emu)))
    ext_y = max(1, int(round(bh * scale_emu)))

    xml = (
        f'<p:sp {nsdecls("a", "p")}>'
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{off_x}" y="{off_y}"/><a:ext cx="{ext_x}" cy="{ext_y}"/></a:xfrm>'
        f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
        f'<a:pathLst><a:path w="{PATH_EXTENT}" h="{PATH_EXTENT}">{"".join(parts)}</a:path></a:pathLst>'
        f'</a:custGeom>{fill_xml}{ln_xml}'
        f'</p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
        f'</p:sp>'
    )
    slide.shapes._spTree.insert_element_before(parse_xml(xml), "p:extLst")
    return True


def has_cjk(s: str) -> bool:
    return any("\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" for ch in s)


def add_text_box(slide, el: ET.Element, vx: float, vy: float, scale_emu: float) -> bool:
    text = (el.text or "").strip()
    if not text:
        return False
    fsize_svg = float(el.get("font-size", "14"))
    fill_rgb = parse_color(el.get("fill", "#111111")) or (17, 17, 17)
    bold = str(el.get("font-weight", "normal")).lower() in ("bold", "600", "700", "800", "900")
    anchor = str(el.get("text-anchor", "start")).lower()
    font_family = el.get("font-family") or ("Microsoft YaHei" if has_cjk(text) else "Arial")

    rot = 0.0
    tf_attr = el.get("transform", "")
    rm = ROTATE_RE.search(tf_attr)
    if rm:
        rot = float(rm.group(1))

    bbox_attr = el.get("data-bbox")
    if bbox_attr:
        bx, by, bw, bh = [float(v) for v in bbox_attr.split(",")]
        left = int(round((bx - vx) * scale_emu))
        top = int(round((by - vy) * scale_emu))
        width = max(int(round(bw * scale_emu * 1.06)), int(round(fsize_svg * scale_emu * 1.5)))
        height = max(int(round(bh * scale_emu * 1.15)), int(round(fsize_svg * scale_emu * 1.25)))
    else:
        x = float(el.get("x", "0"))
        y = float(el.get("y", "0"))
        est_w = max(fsize_svg * 2.0, fsize_svg * len(text) * (0.95 if has_cjk(text) else 0.62))
        est_h = fsize_svg * 1.35
        if anchor == "middle":
            x -= est_w / 2.0
        elif anchor == "end":
            x -= est_w
        left = int(round((x - vx) * scale_emu))
        top = int(round((y - fsize_svg * 0.92 - vy) * scale_emu))
        width = int(round(est_w * scale_emu))
        height = int(round(est_h * scale_emu))

    tb = slide.shapes.add_textbox(left, top, width, height)
    if rot:
        tb.rotation = rot
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = ALIGN_MAP.get(anchor, PP_ALIGN.LEFT)
    run = p.add_run()
    run.text = text
    pt_by_h = max(4.5, (fsize_svg * scale_emu) / EMU_PER_PT * 0.88)
    if bbox_attr:
        bx, by, bw, bh = [float(v) for v in bbox_attr.split(",")]
        em_units = sum(1.0 if has_cjk(ch) else (0.35 if ch in " ilI1.,:;!|/()-'" else 0.58) for ch in text)
        pt_by_w = (bw * scale_emu / EMU_PER_PT) / max(em_units, 1.0) * 1.04
        pt_size = max(4.5, min(pt_by_h, pt_by_w))
    else:
        pt_size = pt_by_h
    run.font.size = Pt(pt_size)
    run.font.bold = bold
    run.font.name = font_family
    run.font.color.rgb = RGBColor(*fill_rgb)
    # Explicitly set East Asian font (<a:ea>) so PowerPoint renders Chinese cleanly
    rPr = run._r.get_or_add_rPr()
    ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", "Microsoft YaHei" if has_cjk(text) else font_family)
    return True


def convert_svg_to_pptx(svg_path: str, out_pptx: str, slide_width_in: float = 13.333) -> tuple[int, int]:
    tree = ET.parse(svg_path)
    root = tree.getroot()
    vx, vy, vw, vh = parse_viewbox(root)

    prs = Presentation()
    slide_w_emu = int(round(slide_width_in * EMU_PER_IN))
    slide_h_emu = int(round(slide_w_emu * (vh / vw)))
    prs.slide_width = slide_w_emu
    prs.slide_height = slide_h_emu
    scale_emu = slide_w_emu / vw

    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout

    shape_id = 100
    n_shapes = 0
    n_texts = 0

    def walk(node: ET.Element, parent_tx: float = 0.0, parent_ty: float = 0.0) -> None:
        nonlocal shape_id, n_shapes, n_texts
        tx, ty = parse_translate(node.get("transform"))
        cur_tx, cur_ty = parent_tx + tx, parent_ty + ty
        tag = node.tag.split("}")[-1]
        if tag == "path":
            d = node.get("d", "")
            if d:
                cmds = parse_svg_path(d, cur_tx, cur_ty)
                fill_rgb = parse_color(node.get("fill", "#000000"))
                stroke_rgb = parse_color(node.get("stroke"))
                stroke_w = float(node.get("stroke-width", "1")) if stroke_rgb else 0.0
                opacity = float(node.get("opacity", node.get("fill-opacity", "1")))
                name = node.get("id") or f"shape_{shape_id}"
                if add_path_shape(slide, cmds, fill_rgb, stroke_rgb, stroke_w, opacity,
                                  shape_id, name, vx, vy, scale_emu):
                    shape_id += 1
                    n_shapes += 1
        elif tag == "text":
            if add_text_box(slide, node, vx, vy, scale_emu):
                n_texts += 1
        else:
            for child in node:
                walk(child, cur_tx, cur_ty)

    for child in root:
        walk(child)

    out = Path(out_pptx)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"saved {out} ({n_shapes} vector shapes + {n_texts} editable text boxes)")
    return n_shapes, n_texts


def main() -> int:
    ap = argparse.ArgumentParser(description="Convert Master SVG to native editable PPTX.")
    ap.add_argument("svg")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--width-in", type=float, default=13.333)
    args = ap.parse_args()
    convert_svg_to_pptx(args.svg, args.out, slide_width_in=args.width_in)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
