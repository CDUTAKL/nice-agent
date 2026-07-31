#!/usr/bin/env python3
"""Apply a narrow allowlist of reversible CDUT formatting repairs to a copy."""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import shutil
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

from lxml import etree


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
Q = lambda name: f"{{{W}}}{name}"
CIRCLED_CLASS = "\u2460-\u2473\u3251-\u325f\u32b1-\u32bf"
CIRCLED_ASCII_RANGE_RE = re.compile(
    rf"([{CIRCLED_CLASS}])\s*-\s*([{CIRCLED_CLASS}])"
)
CIRCLED_EN_RANGE_RE = re.compile(
    rf"([{CIRCLED_CLASS}])–([{CIRCLED_CLASS}])"
)


def digest(path: Path) -> str:
    value = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            value.update(chunk)
    return value.hexdigest()


def ensure(parent: etree._Element, name: str, first: bool = False) -> etree._Element:
    child = parent.find(f"w:{name}", namespaces=NS)
    if child is None:
        child = etree.Element(Q(name))
        parent.insert(0, child) if first else parent.append(child)
    return child


def patch_document(data: bytes, changes: list[dict]) -> bytes:
    root = etree.fromstring(data)
    for index, paragraph in enumerate(root.xpath(".//w:body//w:p", namespaces=NS), start=1):
        runs = paragraph.xpath(".//w:r", namespaces=NS)
        for run_index, run in enumerate(runs):
            vert_align = run.find("./w:rPr/w:vertAlign", namespaces=NS)
            if vert_align is None or vert_align.get(Q("val")) != "superscript":
                continue
            for text_node in run.xpath("./w:t", namespaces=NS):
                before_text = text_node.text or ""
                after_text = CIRCLED_ASCII_RANGE_RE.sub(r"\1–\2", before_text)
                if before_text.strip() == "-" and 0 < run_index < len(runs) - 1:
                    previous_run = runs[run_index - 1]
                    next_run = runs[run_index + 1]
                    previous_vert = previous_run.find(
                        "./w:rPr/w:vertAlign", namespaces=NS
                    )
                    next_vert = next_run.find(
                        "./w:rPr/w:vertAlign", namespaces=NS
                    )
                    previous_text = "".join(
                        previous_run.xpath("./w:t/text()", namespaces=NS)
                    ).rstrip()
                    next_text = "".join(
                        next_run.xpath("./w:t/text()", namespaces=NS)
                    ).lstrip()
                    if (
                        previous_vert is not None
                        and previous_vert.get(Q("val")) == "superscript"
                        and next_vert is not None
                        and next_vert.get(Q("val")) == "superscript"
                        and previous_text
                        and next_text
                        and re.fullmatch(rf".*[{CIRCLED_CLASS}]", previous_text)
                        and re.match(rf"[{CIRCLED_CLASS}]", next_text)
                    ):
                        after_text = before_text.replace("-", "–")
                if after_text == before_text:
                    continue
                text_node.text = after_text
                changes.append(
                    {
                        "rule": "REPAIR-CIRCLED-CITATION-RANGE-DASH",
                        "part": "word/document.xml",
                        "paragraph": index,
                        "before": before_text,
                        "after": after_text,
                        "codepoints": {
                            "before_dash": "U+002D",
                            "after_dash": "U+2013",
                        },
                    }
                )
        for run in list(paragraph.xpath("./w:r", namespaces=NS)):
            run_text = "".join(run.xpath("./w:t/text()", namespaces=NS))
            match = CIRCLED_EN_RANGE_RE.fullmatch(run_text)
            if not match:
                continue
            parent = run.getparent()
            position = parent.index(run)
            for offset, value in enumerate(
                (match.group(1), "–", match.group(2))
            ):
                clone = copy.deepcopy(run)
                text_nodes = clone.xpath("./w:t", namespaces=NS)
                if not text_nodes:
                    continue
                text_nodes[0].text = value
                for extra in text_nodes[1:]:
                    extra.getparent().remove(extra)
                if value == "–":
                    rpr = ensure(clone, "rPr", first=True)
                    width = ensure(rpr, "w")
                    width.set(Q("val"), "50")
                parent.insert(position + offset, clone)
            parent.remove(run)
            changes.append(
                {
                    "rule": "REPAIR-CIRCLED-CITATION-DASH-WIDTH",
                    "part": "word/document.xml",
                    "paragraph": index,
                    "text": run_text,
                    "dash_width_percent": 50,
                }
            )
        for run in paragraph.xpath("./w:r", namespaces=NS):
            run_text = "".join(run.xpath("./w:t/text()", namespaces=NS))
            if run_text.strip() != "–":
                continue
            vert_align = run.find("./w:rPr/w:vertAlign", namespaces=NS)
            if vert_align is None or vert_align.get(Q("val")) != "superscript":
                continue
            rpr = ensure(run, "rPr", first=True)
            width = ensure(rpr, "w")
            if width.get(Q("val")) != "50":
                width.set(Q("val"), "50")
                changes.append(
                    {
                        "rule": "REPAIR-CIRCLED-CITATION-DASH-WIDTH",
                        "part": "word/document.xml",
                        "paragraph": index,
                        "text": "–",
                        "dash_width_percent": 50,
                    }
                )
        text = "".join(paragraph.xpath(".//w:t/text()", namespaces=NS)).strip()
        instruction = " ".join(paragraph.xpath(".//w:instrText/text()", namespaces=NS))
        caption = bool(
            re.search(r"\bSEQ\b", instruction, re.I)
            and re.match(r"^\s*(?:图|表)\s*\d+\s*[-－—]\s*\d+", text)
        )
        if caption:
            ppr = ensure(paragraph, "pPr", first=True)
            jc = ensure(ppr, "jc")
            spacing = ensure(ppr, "spacing")
            before = spacing.get(Q("before"))
            after = spacing.get(Q("after"))
            align = jc.get(Q("val"))
            jc.set(Q("val"), "center")
            spacing.set(Q("before"), "60")
            spacing.set(Q("after"), "60")
            spacing.set(Q("line"), "240")
            spacing.set(Q("lineRule"), "auto")
            for run in paragraph.xpath(".//w:r", namespaces=NS):
                rpr = ensure(run, "rPr", first=True)
                fonts = ensure(rpr, "rFonts")
                fonts.set(Q("ascii"), "Times New Roman")
                fonts.set(Q("hAnsi"), "Times New Roman")
                fonts.set(Q("eastAsia"), "黑体")
                size = ensure(rpr, "sz")
                size_cs = ensure(rpr, "szCs")
                size.set(Q("val"), "21")
                size_cs.set(Q("val"), "21")
            changes.append(
                {
                    "rule": "REPAIR-CAPTION-FORMAT",
                    "part": "word/document.xml",
                    "paragraph": index,
                    "text": text[:80],
                    "before": {"alignment": align, "before": before, "after": after},
                    "after": {
                        "alignment": "center",
                        "before_twips": 60,
                        "after_twips": 60,
                        "line": "single",
                        "font": "黑体/Times New Roman",
                        "size_pt": 10.5,
                    },
                }
            )

    for index, table in enumerate(root.xpath(".//w:body//w:tbl", namespaces=NS), start=1):
        rows = table.xpath("./w:tr", namespaces=NS)
        if len(rows) < 15:
            continue
        first_row = rows[0]
        trpr = ensure(first_row, "trPr", first=True)
        if trpr.find("w:tblHeader", namespaces=NS) is None:
            trpr.append(etree.Element(Q("tblHeader")))
            changes.append(
                {
                    "rule": "REPAIR-TABLE-REPEAT-HEADER",
                    "part": "word/document.xml",
                    "table": index,
                    "before": False,
                    "after": True,
                }
            )
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def patch_settings(data: bytes, changes: list[dict]) -> bytes:
    root = etree.fromstring(data)
    node = root.find("w:updateFields", namespaces=NS)
    before = None if node is None else node.get(Q("val"))
    if node is None:
        node = etree.Element(Q("updateFields"))
        root.append(node)
    node.set(Q("val"), "true")
    if before != "true":
        changes.append(
            {
                "rule": "REPAIR-DEFERRED-FIELD-UPDATE",
                "part": "word/settings.xml",
                "before": before,
                "after": "true",
            }
        )
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def repair(source: Path, output: Path, report: Path) -> None:
    if source.resolve() == output.resolve():
        raise ValueError("Output must differ from source.")
    source_hash = digest(source)
    changes: list[dict] = []
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="cdut-repair-") as temp_name:
        temp = Path(temp_name) / output.name
        with zipfile.ZipFile(source) as incoming, zipfile.ZipFile(
            temp, "w", zipfile.ZIP_DEFLATED
        ) as outgoing:
            for item in incoming.infolist():
                data = incoming.read(item.filename)
                if item.filename == "word/document.xml":
                    data = patch_document(data, changes)
                elif item.filename == "word/settings.xml":
                    data = patch_settings(data, changes)
                outgoing.writestr(item, data)
        shutil.copy2(temp, output)
    payload = {
        "schema_version": "1.0",
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(
            timespec="seconds"
        ),
        "source": str(source.resolve()),
        "source_sha256_before": source_hash,
        "source_sha256_after": digest(source),
        "source_unchanged": digest(source) == source_hash,
        "output": str(output.resolve()),
        "output_sha256": digest(output),
        "policy": {
            "protected": [
                "cover/declaration/signature content",
                "citation text and reference entries",
                "figure/table/equation numbering",
                "section breaks and headers/footers",
            ],
            "allowlist": [
                "caption formatting when backed by a SEQ field",
                "repeat first row of long tables (15+ rows)",
                "request Word field update on open",
                "replace U+002D with U+2013 only inside superscript circled-number ranges",
                "isolate U+2013 and set 50% horizontal scale to preserve pagination",
            ],
        },
        "changes": changes,
    }
    report.parent.mkdir(parents=True, exist_ok=True)
    report.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", "utf-8")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("docx", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    repair(args.docx, args.output, args.report)
    print(f"Repaired copy: {args.output}")
    print(f"Change log: {args.report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
