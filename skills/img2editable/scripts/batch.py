#!/usr/bin/env python3
"""Batch-convert a directory of diagrams with the img2editable pipeline.

Each image runs through run.py in its own output subfolder. A failure on
one image never stops the batch; results land in batch-summary.json.

Exit codes: 0 = all converted, 1 = partial success, 2 = nothing converted
(or bad arguments / empty input directory).
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
MAGIC = (
    b"\x89PNG\r\n\x1a\n",  # PNG
    b"\xff\xd8\xff",  # JPEG
    b"BM",  # BMP
)


def looks_like_image(path: Path) -> str | None:
    """Return a friendly error string, or None if the file looks usable."""
    if not path.is_file():
        return "file not found"
    if path.suffix.lower() not in IMAGE_EXTS:
        return f"unsupported extension {path.suffix!r} (expected png/jpg/webp/bmp)"
    try:
        head = path.read_bytes()[:16]
    except OSError as e:
        return f"cannot read file: {e}"
    if not head:
        return "file is empty"
    if head.startswith(MAGIC):
        return None
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return None
    return "file header is not a recognised image (corrupt or misnamed file?)"


def convert_one(image: Path, out_dir: Path, preset: str, runner: Path,
                extra: list[str]) -> dict:
    started = time.time()
    err = looks_like_image(image)
    if err:
        return {"input": str(image), "status": "skipped", "error": err,
                "seconds": 0.0}
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [sys.executable, str(runner), "--input-image", str(image),
           "--output-root", str(out_dir), "--preset", preset,
           "--application", "none", *extra]
    r = subprocess.run(cmd, capture_output=True, text=True)
    seconds = round(time.time() - started, 2)
    pptx = out_dir / "result.pptx"
    if r.returncode == 0 and pptx.exists():
        return {"input": str(image), "status": "ok",
                "output": str(pptx), "seconds": seconds}
    tail = (r.stderr or r.stdout or "").strip().splitlines()
    return {"input": str(image), "status": "failed",
            "error": tail[-1] if tail else f"pipeline exited {r.returncode}",
            "seconds": seconds}


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Batch-convert diagrams to editable PPTX/SVG.")
    ap.add_argument("--input-dir", required=True,
                    help="Directory containing PNG/JPG/WebP/BMP images")
    ap.add_argument("--output-root", "-o", required=True,
                    help="Output directory (one subfolder per image)")
    ap.add_argument("--preset", choices=["flat", "scientific", "photo"],
                    default="flat")
    ap.add_argument("--recursive", action="store_true",
                    help="Also scan subdirectories")
    ap.add_argument("--runner", default=str(HERE / "run.py"),
                    help="Pipeline entry point (default: run.py beside this file)")
    ap.add_argument("extra", nargs=argparse.REMAINDER,
                    help="Extra args passed to run.py after --")
    args = ap.parse_args(argv)
    extra = args.extra[1:] if args.extra[:1] == ["--"] else args.extra

    in_dir = Path(args.input_dir)
    if not in_dir.is_dir():
        print(f"error: input directory not found: {in_dir}", file=sys.stderr)
        return 2
    pattern = "**/*" if args.recursive else "*"
    images = sorted(p for p in in_dir.glob(pattern)
                    if p.is_file() and p.suffix.lower() in IMAGE_EXTS)
    if not images:
        print(f"error: no images (png/jpg/webp/bmp) in {in_dir}",
              file=sys.stderr)
        return 2

    out_root = Path(args.output_root)
    out_root.mkdir(parents=True, exist_ok=True)
    results = []
    for i, image in enumerate(images, 1):
        print(f"[{i}/{len(images)}] {image.name} ...", flush=True)
        res = convert_one(image, out_root / image.stem, args.preset,
                          Path(args.runner), extra)
        mark = {"ok": "done", "failed": "FAILED", "skipped": "skipped"}[res["status"]]
        detail = res.get("error", f"{res['seconds']}s")
        print(f"    {mark}: {detail}", flush=True)
        results.append(res)

    ok = sum(r["status"] == "ok" for r in results)
    summary = {"total": len(results), "ok": ok,
               "failed": sum(r["status"] == "failed" for r in results),
               "skipped": sum(r["status"] == "skipped" for r in results),
               "results": results}
    (out_root / "batch-summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"batch done: {ok}/{len(results)} converted; "
          f"summary: {out_root / 'batch-summary.json'}")
    if ok == len(results):
        return 0
    return 1 if ok else 2


if __name__ == "__main__":
    raise SystemExit(main())
