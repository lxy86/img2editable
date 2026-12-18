import json
import sys
from pathlib import Path

import cv2
import numpy as np
from pptx import Presentation

SCRIPTS = Path(__file__).resolve().parent.parent / "skills" / "img2editable" / "scripts"
sys.path.insert(0, str(SCRIPTS))

import merge_live_text
import remove_text
import svg_to_pptx
import vectorize_local


def test_end_to_end_vector_and_editable_text(tmp_path):
    img = np.full((220, 420, 3), 255, np.uint8)
    cv2.rectangle(img, (20, 20), (400, 200), (210, 120, 40), 3)
    cv2.circle(img, (75, 110), 32, (60, 140, 220), -1)
    cv2.circle(img, (75, 110), 14, (255, 255, 255), -1)  # compound hole
    cv2.putText(img, "Editable Title", (130, 100), cv2.FONT_HERSHEY_SIMPLEX, 0.9, (20, 20, 20), 2)

    img_p = tmp_path / "card.png"
    cv2.imwrite(str(img_p), img)

    manifest = {
        "schema_version": "1.0",
        "source_canvas": {"width": 420, "height": 220},
        "text_elements": [
            {
                "id": "label-1",
                "content": "Editable Title",
                "source_bbox": [128, 72, 220, 34],
                "x": 128,
                "y": 100,
                "coordinate_space": "pixels",
                "font_size": 24,
                "font_size_space": "pixels",
                "font_family": "Arial",
                "font_weight": "bold",
                "fill": "#141414",
                "text_anchor": "start",
                "rotation": 0,
                "paint_order": 9001,
            }
        ],
    }
    man_p = tmp_path / "text-manifest.json"
    man_p.write_text(json.dumps(manifest), encoding="utf-8")

    cleaned_p = tmp_path / "cleaned.png"
    remove_text.remove_text_from_image(str(img_p), str(man_p), str(cleaned_p))
    assert cleaned_p.exists()

    raw_svg = tmp_path / "raw.svg"
    n_paths = vectorize_local.vectorize_image(str(cleaned_p), str(raw_svg), preset="flat")
    assert n_paths > 0

    master_svg = tmp_path / "master.svg"
    added = merge_live_text.merge_text(str(raw_svg), str(man_p), str(master_svg))
    assert added == 1

    out_pptx = tmp_path / "result.pptx"
    n_shapes, n_texts = svg_to_pptx.convert_svg_to_pptx(str(master_svg), str(out_pptx))
    assert n_shapes > 0 and n_texts == 1

    prs = Presentation(str(out_pptx))
    xml = prs.slides[0].shapes._spTree.xml
    assert "<a:custGeom>" in xml
    assert "Editable Title" in xml
