#!/usr/bin/env python3
"""Render every PDF page and generate a bounded page-by-page QA report."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
from datetime import datetime, timezone
from pathlib import Path

import pdfplumber
from PIL import Image, ImageDraw, ImageFont


ERROR_PATTERNS = (
    "Error! Reference source not found.",
    "错误！未找到引用源。",
    "Error! Bookmark not defined.",
    "错误！未定义书签。",
)
MANUAL_PAGE_STATUSES = ("pass", "intentional_blank", "issue", "not_applicable")


def sha256(path: Path) -> str:
    value = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            value.update(chunk)
    return value.hexdigest()


def page_review(page, number: int) -> dict:
    text = page.extract_text() or ""
    chars = page.chars
    width, height = float(page.width), float(page.height)
    out_of_bounds = [
        char
        for char in chars
        if float(char.get("x0", 0)) < -0.5
        or float(char.get("x1", 0)) > width + 0.5
        or float(char.get("top", 0)) < -0.5
        or float(char.get("bottom", 0)) > height + 0.5
    ]
    out_of_bounds_images = [
        image
        for image in page.images
        if float(image.get("x0", 0)) < -0.5
        or float(image.get("x1", 0)) > width + 0.5
        or float(image.get("top", 0)) < -0.5
        or float(image.get("bottom", 0)) > height + 0.5
    ]
    errors = [pattern for pattern in ERROR_PATTERNS if pattern in text]
    redactions_or_placeholders = sorted(
        set(
            re.findall(
                r"(?:\[\[(?:REF|FN|EN):?[^\]]*\]\]|TODO|TBD|待补充|待删除)",
                text,
                flags=re.I,
            )
        )
    )
    occupied_top = min((float(char["top"]) for char in chars), default=None)
    occupied_bottom = max((float(char["bottom"]) for char in chars), default=None)
    flags = []
    if errors:
        flags.append("broken_field_text")
    if out_of_bounds:
        flags.append("out_of_bounds_glyph")
    if out_of_bounds_images:
        flags.append("out_of_bounds_image")
    if redactions_or_placeholders:
        flags.append("placeholder")
    if not chars and not page.images:
        flags.append("blank_page")
    elif len(text.strip()) < 30 and not page.images:
        flags.append("near_blank_page")
    if width > height:
        flags.append("landscape")
    if hasattr(page, "crop"):
        top_band = page.crop((0, 0, width, height * 0.12)).extract_text() or ""
        bottom_band = (
            page.crop((0, height * 0.88, width, height)).extract_text() or ""
        )
    else:  # lightweight regression doubles
        top_band = ""
        bottom_band = ""
    page_number_candidates = re.findall(
        r"(?m)^\s*(?:第\s*)?[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩivxlcdm\d]+\s*(?:页)?\s*$",
        bottom_band,
        flags=re.I,
    )
    equation_numbers = re.findall(
        r"[（(]\s*\d+\s*[-－—]\s*\d+\s*[）)]", text
    )
    focus_reasons = []
    if re.search(r"续\s*上\s*表", text):
        focus_reasons.append("continuation_table")
    if equation_numbers:
        focus_reasons.append("equation_number")
    if re.search(r"(?:图|表)\s*\d+\s*[-－—]\s*\d+[^\n]{0,80}\s*$", text):
        focus_reasons.append("caption_near_page_end")
    if number > 2 and not page_number_candidates:
        focus_reasons.append("page_number_not_detected")
    if number == 1:
        focus_reasons.append("front_matter")
    if number > 1 and len(text.strip()) < 120:
        focus_reasons.append("sparse_page")
    return {
        "page": number,
        "width_pt": round(width, 2),
        "height_pt": round(height, 2),
        "text_characters": len(text),
        "glyphs": len(chars),
        "images": len(page.images),
        "occupied_top_pt": None if occupied_top is None else round(occupied_top, 2),
        "occupied_bottom_pt": None if occupied_bottom is None else round(occupied_bottom, 2),
        "out_of_bounds_glyphs": len(out_of_bounds),
        "out_of_bounds_images": len(out_of_bounds_images),
        "top_band_text": top_band.strip()[:300],
        "bottom_band_text": bottom_band.strip()[:300],
        "page_number_candidates": page_number_candidates,
        "equation_number_candidates": equation_numbers,
        "broken_field_text": errors,
        "placeholders": redactions_or_placeholders,
        "flags": flags,
        "focus_reasons": focus_reasons,
        "status": "review" if flags else "automated_pass",
    }


def make_contact_sheets(images: list[Path], outdir: Path) -> list[Path]:
    sheets: list[Path] = []
    for start in range(0, len(images), 4):
        chunk = images[start : start + 4]
        opened = [Image.open(path).convert("RGB") for path in chunk]
        thumb_width = 900
        thumbs = []
        for image in opened:
            height = round(image.height * thumb_width / image.width)
            thumbs.append(image.resize((thumb_width, height)))
        label_height = 44
        cell_height = max(image.height for image in thumbs) + label_height
        sheet = Image.new("RGB", (thumb_width * 2, cell_height * 2), "white")
        draw = ImageDraw.Draw(sheet)
        for offset, image in enumerate(thumbs):
            row, column = divmod(offset, 2)
            x, y = column * thumb_width, row * cell_height
            sheet.paste(image, (x, y + label_height))
            page_no = start + offset + 1
            draw.text((x + 12, y + 10), f"Page {page_no}", fill="black")
        target = outdir / f"contact-{start + 1:03d}-{start + len(chunk):03d}.png"
        sheet.save(target, optimize=True)
        sheets.append(target)
        for image in opened:
            image.close()
    return sheets


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("pdf", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--resolution", type=int, default=160)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    pages_dir = args.output_dir / "pages"
    sheets_dir = args.output_dir / "contact-sheets"
    pages_dir.mkdir(exist_ok=True)
    sheets_dir.mkdir(exist_ok=True)
    reviews = []
    images = []
    with pdfplumber.open(args.pdf) as pdf:
        for number, page in enumerate(pdf.pages, start=1):
            review = page_review(page, number)
            target = pages_dir / f"page-{number:03d}.png"
            page.to_image(resolution=args.resolution, antialias=True).save(
                target, format="PNG"
            )
            review["image"] = str(target.resolve())
            review["image_sha256"] = sha256(target)
            reviews.append(review)
            images.append(target)
    sheets = make_contact_sheets(images, sheets_dir)
    summary = {
        "pages": len(reviews),
        "automated_pass": sum(item["status"] == "automated_pass" for item in reviews),
        "review": sum(item["status"] == "review" for item in reviews),
        "flag_counts": {},
        "focus_counts": {},
        "manual_review_pages": sorted(
            {
                item["page"]
                for item in reviews
                if item["status"] == "review" or item["focus_reasons"]
            }
        ),
    }
    for item in reviews:
        for flag in item["flags"]:
            summary["flag_counts"][flag] = summary["flag_counts"].get(flag, 0) + 1
        for reason in item["focus_reasons"]:
            summary["focus_counts"][reason] = (
                summary["focus_counts"].get(reason, 0) + 1
            )
    report = {
        "schema_version": "1.2",
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(
            timespec="seconds"
        ),
        "pdf": str(args.pdf.resolve()),
        "pdf_sha256": sha256(args.pdf),
        "resolution_dpi": args.resolution,
        "summary": summary,
        "pages": reviews,
        "contact_sheets": [str(path.resolve()) for path in sheets],
        "manual_visual_status": "pending",
    }
    json_path = args.output_dir / "visual-qa.json"
    json_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    manual_template = {
        "schema_version": "1.0",
        "pdf": report["pdf"],
        "pdf_sha256": report["pdf_sha256"],
        "reviewer": "",
        "reviewed_at": "",
        "overall_status": "pending",
        "allowed_page_statuses": list(MANUAL_PAGE_STATUSES),
        "pages": [
            {
                "page": item["page"],
                "image_sha256": item["image_sha256"],
                "status": "pending",
                "notes": "",
            }
            for item in reviews
        ],
    }
    (args.output_dir / "manual-review.json").write_text(
        json.dumps(manual_template, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    md = [
        "# PDF 逐页视觉验收",
        "",
        f"- PDF：`{report['pdf']}`",
        f"- PDF SHA-256：`{report['pdf_sha256']}`",
        f"- 页数：{summary['pages']}",
        f"- 自动通过：{summary['automated_pass']}",
        f"- 需人工目视：{summary['review']}",
        f"- 标志：`{json.dumps(summary['flag_counts'], ensure_ascii=False)}`",
        f"- 重点页原因：`{json.dumps(summary['focus_counts'], ensure_ascii=False)}`",
        f"- 人工复核页：`{summary['manual_review_pages']}`",
        "- 人工验收：填写 `manual-review.json`；所有页面必须逐页给出结论，且文件哈希必须与本 PDF 一致。",
        "",
        "| 页 | 状态 | 文本字符 | 图像 | 标志 | 重点原因 |",
        "|---:|---|---:|---:|---|---|",
    ]
    for item in reviews:
        md.append(
            f"| {item['page']} | {item['status']} | {item['text_characters']} | "
            f"{item['images']} | {', '.join(item['flags']) or '—'} | "
            f"{', '.join(item['focus_reasons']) or '—'} |"
        )
    (args.output_dir / "visual-qa.md").write_text("\n".join(md) + "\n", "utf-8")
    print(json.dumps(summary, ensure_ascii=False))
    print(json_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
