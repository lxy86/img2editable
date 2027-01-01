# img2editable

<p align="center">
  <b>Rebuild static scientific figures, architecture diagrams, and flowcharts as natively editable PowerPoint (<code>.pptx</code>) / Master SVG / Adobe Illustrator (<code>.ai</code>) files</b><br/>
  100% local & offline · Free, no API key · Smooth Bézier vector shapes · <b>Truly editable English & Chinese text boxes</b>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white" alt="Python 3.10+"/>
  <img src="https://img.shields.io/badge/License-MIT-22C55E" alt="MIT License"/>
  <img src="https://img.shields.io/badge/Vector_Engine-VTracer_Spline-F97316" alt="VTracer"/>
  <img src="https://img.shields.io/badge/OCR-RapidOCR_Offline-2563EB" alt="RapidOCR"/>
  <img src="https://img.shields.io/badge/Skill-Claude_%2F_Antigravity-8B5CF6" alt="AI Skill"/>
</p>

<p align="center"><a href="README.md">简体中文</a> | English</p>

---

## Results (rendered in real PowerPoint 16.0)

### 1. Chinese technical architecture diagram (`--preset flat`)

> **213 smooth spline vector shapes + 89 natively editable English/Chinese text boxes (SSIM = 0.7645)** — card borders, icons, arrows, color bands, and every line of text can be selected and edited directly in PowerPoint.

![Architecture Diagram Comparison](assets/arch_comparison.png)

### 2. Nature multi-panel scientific figure (`--preset scientific`)

> **SSIM = 0.8594 | 100 natively editable English text boxes** — flowcharts, bubble plots, legends, color bars, and panel labels all stay crisp and editable.

![Nature Multi-Panel Figure Comparison](assets/nature_comparison.png)

### 3. Four-stage pipeline breakdown

> Offline OCR text extraction → adaptive background inpainting (no smearing on cards) → VTracer spline vectorization → live text re-injection into a native editable PPTX.

![Four-Stage Pipeline Breakdown](assets/pipeline_stages.png)

---

## How it works

The architecture is inspired by the open-source project [yrui-cmd/cell_su7](https://github.com/yrui-cmd/cell_su7) (MIT), reimplementing its cloud-based paid path tracing and manual text transcription as a **fully local, offline, free pipeline**:

```mermaid
flowchart LR
    A["Input image<br/>PNG / JPG / WebP"] --> B["RapidOCR offline<br/>extract_text_manifest.py"]
    B --> C["text-manifest.json<br/>cell_su7 v1.0 spec"]
    A --> D["Adaptive background<br/>text removal<br/>remove_text.py"]
    C --> D
    D --> E["VTracer Rust spline<br/>vectorization<br/>vectorize_local.py"]
    E --> F["raw.svg<br/>pure vector geometry"]
    F --> G["Live text re-injection<br/>merge_live_text.py"]
    C --> G
    G --> H["master.svg<br/>vectors + editable text"]
    H --> I["Native OOXML generation<br/>svg_to_pptx.py"]
    I --> J["result.pptx<br/>compound paths + live text boxes"]
    J --> K["PowerPoint demo<br/>insert / reveal / drag"]
    H --> L["Illustrator export<br/>.ai / .png"]
```

### Key features

- **Text stays truly editable (never traced into jagged blobs)**: offline `RapidOCR` detects English/Chinese text with bounding boxes, color, font size, boldness, and rotation, emitting a standard `text-manifest.json` (v1.0). Hand-tweak any entry and re-run in seconds.
- **Seamless text removal on card backgrounds**: uniform regions are filled precisely from border medians (zero Telea blur halos); complex textures automatically fall back to Telea inpainting. You can also pass `--cleaned-image` from an image-editing model.
- **VTracer spline vectors + compound-path holes**: vs. traditional k-means contour tracing, flat diagrams need **10× fewer shapes** with smoother edges; compound-path holes and strict back-to-front draw order are preserved.
- **Adaptive anti-overflow typesetting**: PPTX generation constrains font size by the original `source_bbox` width and height, and writes the East Asian typeface explicitly (`<a:ea typeface="Microsoft YaHei"/>`), so Chinese text never wraps or overflows its card.
- **Live PowerPoint demo & comparison scoring**: built-in PowerPoint COM background rendering for side-by-side scoring (no LibreOffice / `pdftoppm` needed), plus `insert` / `reveal` (layer-by-layer) / `drag` (fast tracing) demo modes.

---

## Installation

### Option 1: Skill package (Claude / Antigravity)

Use the prebuilt Skill package in this repo:

- [`dist/img2editable.skill`](dist/img2editable.skill)

### Option 2: Windows one-click installer

```powershell
git clone https://github.com/lxy86/img2editable.git
cd img2editable
powershell -ExecutionPolicy Bypass -File install.ps1
```

### Option 3: Manual Python dependencies

```bash
pip install -r requirements.txt
pytest -q tests
```

---

## Usage

### 1. One-click conversion + PowerPoint render comparison

```powershell
# Flat architecture diagrams / flowcharts / infographics (flat preset recommended)
python skills/img2editable/scripts/run.py `
  --input-image architecture.png -o out --preset flat --compare

# Nature / Science multi-panel figures (scientific preset recommended)
python skills/img2editable/scripts/run.py `
  --input-image figure.webp -o out --preset scientific --compare
```

The output directory `out/` contains:

| File | Description |
|---|---|
| `result.pptx` | **Natively editable PowerPoint file** (freeform vector shapes + live text boxes) |
| `master.svg` | Master SVG with a live `<text>` layer (opens in Illustrator / Inkscape) |
| `text-manifest.json` | Text manifest (cell_su7 v1.0 spec; hand-edit and re-run) |
| `text-manifest_overlay.png` | OCR detection-box overlay for verification |
| `cleaned.png` | Clean background image with text removed |
| `check/side_by_side.png` | Original \| PowerPoint render \| error heatmap comparison |

### 2. Live PowerPoint demo / Illustrator export

```powershell
# Insert into the currently open PowerPoint (new slide; existing slides untouched)
python skills/img2editable/scripts/run.py --input-image diagram.png -o out --application ppt --mode insert

# Layer-by-layer reveal, or fast drag tracing
python skills/img2editable/scripts/run.py --input-image diagram.png -o out --application ppt --mode drag

# Export to Adobe Illustrator (.ai + .png)
python skills/img2editable/scripts/run.py --input-image diagram.png -o out --application ai
```

### 3. Batch conversion

```bash
python skills/img2editable/scripts/batch.py --input-dir diagrams/ -o out/ --preset flat
```

Per-image output subdirectories; one failure never stops the batch, and results are summarized in `out/batch-summary.json`. Exit codes: 0 = all succeeded, 1 = partial success, 2 = all failed. Use `--recursive` to scan subdirectories, and pass extra run.py arguments after `--`.

### 4. Fix OCR text, or bring your own cleaned image

If a few small characters are misread, edit the corresponding entries in `out/text-manifest.json` and re-run:

```powershell
python skills/img2editable/scripts/run.py `
  --input-image diagram.png `
  --text-manifest out/text-manifest.json `
  -o out --preset flat --compare
```

If an image-editing model already produced a cleaner text-free image, pass it directly:

```powershell
python skills/img2editable/scripts/run.py `
  --input-image diagram.png `
  --cleaned-image model_cleaned.png `
  --text-manifest out/text-manifest.json `
  -o out --preset scientific
```

---

## Compared with cell_su7

| Aspect | [yrui-cmd/cell_su7](https://github.com/yrui-cmd/cell_su7) | **img2editable** (this repo) |
|---|---|---|
| Path vectorization | Paid cloud API (~¥1/image, upload required) | **Local VTracer spline engine** (free, offline, zero upload) |
| Text manifest | Hand/model-written `text-manifest.json` v1.0 | **Offline RapidOCR auto-generates v1.0** (hand-tweaks still supported) |
| Background text removal | External image-editing model | **Local adaptive fill + Telea** (`--cleaned-image` also supported) |
| PPT output | Native OOXML compound paths + live text boxes | Same, plus width/height-adaptive font sizing |
| Demo & export | PowerPoint demo + Illustrator JSX | PowerPoint `insert`/`reveal`/`drag` + Illustrator JSX |

---

## License & acknowledgements

- License: [MIT License](LICENSE)
- Acknowledgements: the multi-stage architecture and `text-manifest.json` v1.0 spec are inspired by [yrui-cmd/cell_su7](https://github.com/yrui-cmd/cell_su7) (MIT); the entire local pipeline is an independent implementation.
