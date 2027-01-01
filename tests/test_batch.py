import json
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent.parent / "skills" / "img2editable" / "scripts"
sys.path.insert(0, str(SCRIPTS))

import batch

PNG_HEAD = b"\x89PNG\r\n\x1a\n" + b"\x00" * 32

STUB_RUNNER = """
import argparse
from pathlib import Path
ap = argparse.ArgumentParser()
ap.add_argument("--input-image", required=True)
ap.add_argument("--output-root", required=True)
ap.add_argument("--preset", default="flat")
ap.add_argument("--application", default="none")
a, _ = ap.parse_known_args()
if "boom" in a.input_image:
    raise SystemExit("stub pipeline failure")
out = Path(a.output_root); out.mkdir(parents=True, exist_ok=True)
(out / "result.pptx").write_bytes(b"PK stub")
print("done")
"""


def _setup(tmp_path):
    in_dir = tmp_path / "in"; in_dir.mkdir()
    (in_dir / "good.png").write_bytes(PNG_HEAD)
    (in_dir / "boom.png").write_bytes(PNG_HEAD)
    (in_dir / "corrupt.png").write_bytes(b"not an image at all")
    (in_dir / "notes.txt").write_text("ignored")
    runner = tmp_path / "stub_run.py"; runner.write_text(STUB_RUNNER)
    return in_dir, runner


def test_batch_partial_failure_continues(tmp_path):
    in_dir, runner = _setup(tmp_path)
    out = tmp_path / "out"
    rc = batch.main(["--input-dir", str(in_dir), "-o", str(out),
                     "--runner", str(runner)])
    assert rc == 1  # partial success
    summary = json.loads((out / "batch-summary.json").read_text())
    assert summary["total"] == 3
    assert summary["ok"] == 1 and summary["failed"] == 1
    assert summary["skipped"] == 1
    assert (out / "good" / "result.pptx").exists()
    by_name = {Path(r["input"]).name: r for r in summary["results"]}
    assert "not a recognised image" in by_name["corrupt.png"]["error"]


def test_batch_empty_dir_exit_2(tmp_path):
    empty = tmp_path / "empty"; empty.mkdir()
    assert batch.main(["--input-dir", str(empty),
                       "-o", str(tmp_path / "o")]) == 2
    assert batch.main(["--input-dir", str(tmp_path / "nope"),
                       "-o", str(tmp_path / "o")]) == 2


def test_looks_like_image(tmp_path):
    p = tmp_path / "x.png"; p.write_bytes(b"")
    assert batch.looks_like_image(p) == "file is empty"
    p.write_bytes(PNG_HEAD)
    assert batch.looks_like_image(p) is None
    q = tmp_path / "x.gif"; q.write_bytes(PNG_HEAD)
    assert "unsupported extension" in batch.looks_like_image(q)
