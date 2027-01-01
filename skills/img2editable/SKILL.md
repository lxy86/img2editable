---
name: img2editable
description: Local, free, offline image-to-editable-PPTX / Master SVG / Adobe Illustrator skill (inspired by yrui-cmd/cell_su7). Turns diagrams, architecture charts, infographics, and scientific figures (PNG/JPG/WebP) into clean VTracer Bézier vector shapes + real editable CJK/Latin PowerPoint text boxes, with compound-path holes preserved, exact back-to-front paint order, optional Windows PowerPoint live playback (insert/reveal/drag), and Illustrator export — zero paid API keys. Use whenever the user asks for 图片转PPT / 图片转可编辑矢量 / 科研图转PPT / 架构图转PPT / 转AI / 可编辑文字.
---

# img2editable — Image → Editable PPTX / Master SVG / AI (100% Local & Free)

`original image -> offline CJK/Latin OCR text-manifest.json (v1.0) -> clean text removal (or model-cleaned image) -> VTracer spline SVG -> live text restoration (master.svg) -> native editable PPTX (with compound holes & real text boxes) -> optional PowerPoint playback / Illustrator export`

## Quick Workflow

1. **Inspect the input image** and pick a preset:
   - Flat architecture diagram / flowchart / poster / infographic: `--preset flat`
   - Dense Nature / Science multi-panel scientific figure: `--preset scientific`
   - Photo / heavy gradient: `--preset photo` (note posterization honestly)
2. **Run one-shot conversion**:
   ```powershell
   python scripts/run.py --input-image diagram.png -o out --preset flat --compare
python scripts/batch.py --input-dir diagrams/ -o out/ --preset flat
   ```
   Outputs:
   - `out/text-manifest.json` (`schema_version: "1.0"` — edit any label and re-run with `--text-manifest`)
   - `out/text-manifest_overlay.png` (visual verification of OCR boxes)
   - `out/cleaned.png` (text-removed image)
   - `out/raw.svg` (pure vector geometry)
   - `out/master.svg` (vector geometry + live `<text>` layer)
   - `out/result.pptx` (native PowerPoint shapes + real editable text boxes)
   - `out/check/side_by_side.png` (Original | PowerPoint Render | Diff Heatmap)
3. **Optional high-precision refinement**:
   - Pass an image-editing model's text-removed image via `--cleaned-image model_cleaned.png --text-manifest out/text-manifest.json`.
   - Correct any OCR label in `out/text-manifest.json` and re-run with `--text-manifest out/text-manifest.json`.
4. **Live PowerPoint playback (Windows)** or **Illustrator**:
   - Insert into active PowerPoint: `--application ppt --mode insert`
   - Layer-by-layer reveal: `--application ppt --mode reveal`
   - Quick tracing (快速描摹): `--application ppt --mode drag`
   - Adobe Illustrator (`.ai` + `.png`): `--application ai`

## Rules
- Text stays **real editable `<text>` / PowerPoint TextBoxes**, never jagged outlined shapes.
- Compound paths keep holes intact inside a single `<a:custGeom>` shape.
- Source paint order (back-to-front) and exact source aspect ratio are preserved.
- Report actual `SSIM` / `mean_abs_diff` and any visible differences honestly.
