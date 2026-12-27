#!/usr/bin/env python3
"""Audit an image-reconstructed PPTX for basic structural issues."""

from __future__ import annotations
import argparse
import json
import re
import zipfile
from pathlib import Path

from pptx import Presentation
from check_text_outline import check as check_text_outline


def parse_args():
    p = argparse.ArgumentParser()
    p.add_argument("pptx")
    p.add_argument("--expected-slides", type=int, default=None)
    p.add_argument("--required-text-file", default=None)
    p.add_argument("--report", default="audit.json")
    p.add_argument("--allow-off-canvas", action="store_true")
    p.add_argument("--allow-text-outline", action="store_true",
                   help="原图需要描边且经过目视核实后使用，报告仍保留明细")
    return p.parse_args()


def main():
    args = parse_args()
    path = Path(args.pptx)
    if not path.exists():
        raise SystemExit(f"PPTX not found: {path}")

    prs = Presentation(str(path))
    slide_count = len(prs.slides)
    text_runs = 0
    text_shapes = 0
    all_text = []
    off_canvas = []

    sw, sh = prs.slide_width, prs.slide_height

    for si, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text
                if text.strip():
                    text_shapes += 1
                    all_text.append(text)
                    for para in shape.text_frame.paragraphs:
                        text_runs += len(para.runs)
            # All normal shapes should stay inside slide canvas.
            left, top = shape.left, shape.top
            right, bottom = left + shape.width, top + shape.height
            if (left < 0 or top < 0 or right > sw + 1000 or bottom > sh + 1000):
                off_canvas.append({
                    "slide": si,
                    "shape": shape.name,
                    "left": left, "top": top,
                    "right": right, "bottom": bottom,
                })

    required = []
    if args.required_text_file:
        required = [
            line.strip() for line in Path(args.required_text_file).read_text(encoding="utf-8").splitlines()
            if line.strip() and not line.strip().startswith("#")
        ]
    text_blob = "\n".join(all_text)
    missing = [item for item in required if item not in text_blob]

    with zipfile.ZipFile(path) as z:
        typography = check_text_outline(z, None)
        # A ZIP may include empty directory entries as well as actual media.
        media = [entry.filename for entry in z.infolist()
                 if entry.filename.startswith("ppt/media/") and not entry.is_dir()]
        zero_byte_media = [n for n in media if z.getinfo(n).file_size == 0]

    issues = []
    if typography["status"] != "pass" and not args.allow_text_outline:
        affected = [s["slide"] for s in typography["slides"]
                    if s["outlined"] or s["defaults"] or s["paragraph_ends"]]
        issues.append(f"请检查文字轮廓，涉及页码 {affected}。有意保留时用 --allow-text-outline 并记录理由。")
    if args.expected_slides is not None and slide_count != args.expected_slides:
        issues.append(f"expected {args.expected_slides} slides, found {slide_count}")
    if zero_byte_media:
        issues.append(f"zero-byte media: {zero_byte_media}")
    if missing:
        issues.append(f"missing required text: {missing}")
    if off_canvas and not args.allow_off_canvas:
        issues.append(f"off-canvas shapes: {len(off_canvas)}")

    report = {
        "pptx": str(path.resolve()),
        "status": "fail" if issues else "pass",
        "slide_count": slide_count,
        "native_text_shapes": text_shapes,
        "native_text_runs": text_runs,
        "media_count": len(media),
        "text_outline_audit": typography,
        "text_outline_exception": args.allow_text_outline,
        "scope": "结构与显式文字轮廓。字体替换及实际显示效果需要另行验证。",
        "zero_byte_media": zero_byte_media,
        "missing_required_text": missing,
        "off_canvas_shapes": off_canvas,
        "issues": issues,
    }
    Path(args.report).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    summary = {k:v for k,v in report.items() if k != "text_outline_audit"}
    summary["outlined_runs"] = sum(s["outlined"] for s in typography["slides"])
    summary["style_risks"] = typography["style_risks"]
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if issues:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
