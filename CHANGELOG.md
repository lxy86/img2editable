# Changelog

## v0.2.0 — 2027-01-01

- **Batch conversion CLI** (`skills/img2editable/scripts/batch.py`): convert a
  whole directory with `--input-dir`, per-image progress, failures never stop
  the batch, machine-readable `batch-summary.json`, graded exit codes
  (0 = all ok, 1 = partial, 2 = nothing converted / bad arguments).
  `--recursive` scans subdirectories; extra `run.py` args pass through after `--`.
- **Friendly bad-image errors**: empty files, unsupported extensions and
  corrupt/misnamed images are detected up front and reported in plain words
  instead of a pipeline traceback.
- **Tests**: new `tests/test_batch.py` (3 tests: partial-failure continuation,
  exit codes, image sniffing) alongside the existing end-to-end pipeline test.
- Conversion quality claims unchanged from v0.1.0 (measured: Chinese
  architecture diagram 213 spline shapes + 89 editable text boxes,
  SSIM 0.7645; Nature multi-panel figure 100 editable text boxes, SSIM 0.8594).

## v0.1.0 — 2026-12-19

- First public release: offline OCR + VTracer spline vectorization,
  editable PPTX / Master SVG / Illustrator export, Claude Skill package.
