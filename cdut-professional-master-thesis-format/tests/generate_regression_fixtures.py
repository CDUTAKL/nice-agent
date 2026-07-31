#!/usr/bin/env python3
"""Generate synthetic, non-identifying DOCX regression fixtures."""

from __future__ import annotations

import argparse
import json
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def add_field(paragraph, instruction: str, result: str) -> None:
    begin = OxmlElement("w:r")
    begin_char = OxmlElement("w:fldChar")
    begin_char.set(qn("w:fldCharType"), "begin")
    begin.append(begin_char)
    code = OxmlElement("w:r")
    code_text = OxmlElement("w:instrText")
    code_text.set(qn("xml:space"), "preserve")
    code_text.text = instruction
    code.append(code_text)
    separate = OxmlElement("w:r")
    separate_char = OxmlElement("w:fldChar")
    separate_char.set(qn("w:fldCharType"), "separate")
    separate.append(separate_char)
    visible = OxmlElement("w:r")
    visible_text = OxmlElement("w:t")
    visible_text.text = result
    visible.append(visible_text)
    end = OxmlElement("w:r")
    end_char = OxmlElement("w:fldChar")
    end_char.set(qn("w:fldCharType"), "end")
    end.append(end_char)
    for node in (begin, code, separate, visible, end):
        paragraph._p.append(node)


def add_split_field(
    paragraph, instruction_parts: list[str], result_parts: list[str]
) -> None:
    begin = OxmlElement("w:r")
    begin_char = OxmlElement("w:fldChar")
    begin_char.set(qn("w:fldCharType"), "begin")
    begin.append(begin_char)
    paragraph._p.append(begin)
    for value in instruction_parts:
        code = OxmlElement("w:r")
        code_text = OxmlElement("w:instrText")
        code_text.set(qn("xml:space"), "preserve")
        code_text.text = value
        code.append(code_text)
        paragraph._p.append(code)
    separate = OxmlElement("w:r")
    separate_char = OxmlElement("w:fldChar")
    separate_char.set(qn("w:fldCharType"), "separate")
    separate.append(separate_char)
    paragraph._p.append(separate)
    for value in result_parts:
        visible = OxmlElement("w:r")
        visible_text = OxmlElement("w:t")
        visible_text.text = value
        visible.append(visible_text)
        paragraph._p.append(visible)
    end = OxmlElement("w:r")
    end_char = OxmlElement("w:fldChar")
    end_char.set(qn("w:fldCharType"), "end")
    end.append(end_char)
    paragraph._p.append(end)


def add_footnotes_part(path: Path, footnotes: dict[int, str]) -> None:
    body = "".join(
        f'<w:footnote w:id="{number}"><w:p><w:r><w:t>{text}</w:t>'
        f"</w:r></w:p></w:footnote>"
        for number, text in footnotes.items()
    )
    payload = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:footnotes xmlns:w="'
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        '"><w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p/></w:footnote>'
        f"{body}</w:footnotes>"
    ).encode("utf-8")
    with tempfile.TemporaryDirectory(prefix="cdut-fixture-") as temp_name:
        rebuilt = Path(temp_name) / path.name
        with zipfile.ZipFile(path) as source:
            package = {
                item.filename: source.read(item.filename)
                for item in source.infolist()
            }

        content_types = ET.fromstring(package["[Content_Types].xml"])
        ct_namespace = "http://schemas.openxmlformats.org/package/2006/content-types"
        if not any(
            node.get("PartName") == "/word/footnotes.xml"
            for node in content_types
        ):
            ET.SubElement(
                content_types,
                f"{{{ct_namespace}}}Override",
                {
                    "PartName": "/word/footnotes.xml",
                    "ContentType": (
                        "application/vnd.openxmlformats-officedocument."
                        "wordprocessingml.footnotes+xml"
                    ),
                },
            )
        package["[Content_Types].xml"] = ET.tostring(
            content_types, encoding="utf-8", xml_declaration=True
        )

        rel_name = "word/_rels/document.xml.rels"
        relationships = ET.fromstring(package[rel_name])
        rel_namespace = (
            "http://schemas.openxmlformats.org/package/2006/relationships"
        )
        if not any(
            (node.get("Type") or "").endswith("/footnotes")
            for node in relationships
        ):
            ET.SubElement(
                relationships,
                f"{{{rel_namespace}}}Relationship",
                {
                    "Id": "rIdFootnotesRegression",
                    "Type": (
                        "http://schemas.openxmlformats.org/officeDocument/"
                        "2006/relationships/footnotes"
                    ),
                    "Target": "footnotes.xml",
                },
            )
        package[rel_name] = ET.tostring(
            relationships, encoding="utf-8", xml_declaration=True
        )
        package["word/footnotes.xml"] = payload

        with zipfile.ZipFile(rebuilt, "w", zipfile.ZIP_DEFLATED) as target:
            for name, data in package.items():
                target.writestr(name, data)
        rebuilt.replace(path)


def build(path: Path) -> None:
    doc = Document()
    doc.add_heading("第 1 章 合成回归样本", level=1)
    p = doc.add_paragraph("正文组合引用")
    r = p.add_run("[1-3,5]")
    r.font.superscript = True
    doc.add_paragraph("如图 1-1、表 1-1 和公式（1-1）所示。")

    caption = doc.add_paragraph()
    caption.add_run("图 ")
    add_field(caption, " SEQ 图 \\r 1 \\* ARABIC ", "1")
    caption.add_run("-1 合成示意图")

    table_caption = doc.add_paragraph()
    table_caption.add_run("表 ")
    add_field(table_caption, " SEQ 表 \\r 1 \\* ARABIC ", "1")
    table_caption.add_run("-1 合成数据")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "字段"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "A"
    table.cell(1, 1).text = "1"

    formula = doc.add_table(rows=1, cols=3)
    center = formula.cell(0, 1).paragraphs[0]
    math = OxmlElement("m:oMath")
    math_run = OxmlElement("m:r")
    math_text = OxmlElement("m:t")
    math_text.text = "y=x+1"
    math_run.append(math_text)
    math.append(math_run)
    center._p.append(math)
    formula.cell(0, 2).text = "（1-1）"

    zotero = doc.add_paragraph()
    zotero_payload = {
        "citationItems": [
            {
                "id": 101,
                "itemData": {
                    "title": "Synthetic title",
                    "author": [{"family": "Tester"}],
                    "issued": {"date-parts": [[2024]]},
                },
            }
        ]
    }
    add_field(
        zotero,
        " ADDIN ZOTERO_ITEM CSL_CITATION " + json.dumps(zotero_payload),
        "[1]",
    )
    endnote = doc.add_paragraph()
    add_field(
        endnote,
        " ADDIN EN.CITE <EndNote><Cite><RecNum>22</RecNum>"
        "<record><rec-number>22</rec-number><titles><title>EndNote synthetic</title>"
        "</titles><dates><year>2023</year></dates></record></Cite></EndNote>",
        "[2]",
    )

    doc.add_heading("参考文献", level=1)
    for number in range(1, 6):
        doc.add_paragraph(
            f"[{number}] Tester A. Synthetic reference {number}[J]. "
            f"Test Journal, 2024, 1(1): {number}-{number + 1}. "
            f"DOI:10.5555/synthetic.{number}."
        )
    doc.save(path)


def add_superscript_run(paragraph, text: str):
    run = paragraph.add_run(text)
    run.font.superscript = True
    return run


def build_citation_runs(path: Path) -> None:
    doc = Document()
    same = doc.add_paragraph("同一 run：")
    add_superscript_run(same, "①-③")
    split = doc.add_paragraph("跨 run：")
    add_superscript_run(split, "④")
    add_superscript_run(split, "-")
    add_superscript_run(split, "⑥")
    valid = doc.add_paragraph("正确范围：")
    add_superscript_run(valid, "⑦–⑨")
    doc.save(path)


def add_grid(doc: Document, header: tuple[str, ...], rows: int = 2):
    table = doc.add_table(rows=rows, cols=len(header))
    for column, value in enumerate(header):
        table.cell(0, column).text = value
    for row in range(1, rows):
        for column in range(len(header)):
            table.cell(row, column).text = f"{row}-{column + 1}"
    return table


def build_table_missing_continuation(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("表 1-1 合成跨页表")
    add_grid(doc, ("字段", "值"))
    doc.add_paragraph("跨页后的正文间隔")
    add_grid(doc, ("字段", "值"))
    doc.save(path)


def build_table_valid_continuation(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("表 1-1 合成跨页表")
    add_grid(doc, ("字段", "值"))
    doc.add_paragraph("续上表")
    add_grid(doc, ("字段", "值"))
    doc.save(path)


def build_table_continuation_mismatch(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("表 1-1 列数异常样本")
    add_grid(doc, ("字段", "值"))
    doc.add_paragraph("续上表")
    add_grid(doc, ("字段", "值", "单位"))

    doc.add_paragraph("表 1-2 表头异常样本")
    add_grid(doc, ("名称", "数值"))
    doc.add_paragraph("续上表")
    add_grid(doc, ("名称", "单位"))
    doc.save(path)


def build_long_table(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("表 1-1 合成长表")
    add_grid(doc, ("字段", "值"), rows=16)
    doc.save(path)


def add_omml(paragraph, expression: str) -> None:
    math_para = OxmlElement("m:oMathPara")
    math = OxmlElement("m:oMath")
    math_run = OxmlElement("m:r")
    math_text = OxmlElement("m:t")
    math_text.text = expression
    math_run.append(math_text)
    math.append(math_run)
    math_para.append(math)
    paragraph._p.append(math_para)


def build_formulas(path: Path) -> None:
    doc = Document()
    doc.add_heading("第 1 章 公式回归样本", level=1)
    omml = doc.add_paragraph()
    omml.paragraph_format.tab_stops.add_tab_stop(
        15_000_000, WD_TAB_ALIGNMENT.RIGHT
    )
    add_omml(omml, "y=x+1")
    omml.add_run("\t（1-1）")

    embedded = doc.add_paragraph()
    embedded._p.append(OxmlElement("w:object"))
    embedded.add_run("\t（1-2）")
    embedded.paragraph_format.tab_stops.add_tab_stop(
        15_000_000, WD_TAB_ALIGNMENT.RIGHT
    )

    missing_number = doc.add_paragraph()
    add_omml(missing_number, "z=x^2")
    doc.save(path)


def add_numbered_omml(doc: Document, expression: str, number: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.tab_stops.add_tab_stop(
        15_000_000, WD_TAB_ALIGNMENT.RIGHT
    )
    add_omml(paragraph, expression)
    paragraph.add_run(f"\t（{number}）")


def build_formula_numbering_errors(path: Path) -> None:
    doc = Document()
    doc.add_heading("第 1 章 公式编号异常样本", level=1)
    add_numbered_omml(doc, "a=b", "1-1")
    add_numbered_omml(doc, "c=d", "1-1")
    add_numbered_omml(doc, "e=f", "1-3")
    doc.save(path)


def build_citation_locations(path: Path) -> None:
    doc = Document()
    figure = doc.add_paragraph("图 1-1 含引用的图题")
    add_superscript_run(figure, "[1]")
    table = doc.add_paragraph("表 1-1 含引用的表题")
    add_superscript_run(table, "[2]")
    anchor = doc.add_paragraph("含脚注引用的正文")
    footnote_run = anchor.add_run()
    footnote_reference = OxmlElement("w:footnoteReference")
    footnote_reference.set(qn("w:id"), "1")
    footnote_run._r.append(footnote_reference)
    doc.add_heading("参考文献", level=1)
    for number in range(1, 4):
        doc.add_paragraph(
            f"[{number}] Tester A. Location reference {number}[J]. "
            f"Test Journal, 2024, 1(1): {number}-{number + 1}."
        )
    doc.save(path)
    add_footnotes_part(path, {1: "脚注中的顺序编码引用[3]。"})


def build_field_variants(path: Path) -> None:
    doc = Document()
    zotero = doc.add_paragraph()
    payload = {
        "citationItems": [
            {
                "id": 101,
                "uris": ["http://zotero.org/users/local/items/AAAA1111"],
                "itemData": {
                    "title": "Synthetic first",
                    "author": [{"family": "Tester"}],
                    "issued": {"date-parts": [[2024]]},
                },
            },
            {
                "id": 102,
                "citation-key": "tester2025",
                "itemData": {
                    "title": "Synthetic second",
                    "author": [{"literal": "Test Group"}],
                    "issued": {"date-parts": [[2025]]},
                },
            },
        ]
    }
    instruction = " ADDIN ZOTERO_ITEM CSL_CITATION " + json.dumps(payload)
    midpoint = len(instruction) // 2
    add_split_field(
        zotero,
        [instruction[:midpoint], instruction[midpoint:]],
        ["[1", ",2]"],
    )
    endnote = doc.add_paragraph()
    endnote_instruction = (
        " ADDIN EN.CITE <EndNote><Cite><RecNum>22</RecNum>"
        "<record><rec-number>22</rec-number><titles><title>EndNote synthetic</title>"
        "</titles><contributors><authors><author>Tester, A.</author></authors>"
        "</contributors><dates><year>2023</year></dates></record></Cite></EndNote>"
    )
    add_split_field(
        endnote,
        [endnote_instruction[:80], endnote_instruction[80:]],
        ["[", "3]"],
    )
    word = doc.add_paragraph()
    add_field(word, " CITATION WordKey \\l 2052 ", "[4]")
    malformed = doc.add_paragraph()
    add_field(
        malformed,
        ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationItems": [',
        "[5]",
    )
    doc.save(path)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--outdir", type=Path, required=True)
    args = parser.parse_args()
    args.outdir.mkdir(parents=True, exist_ok=True)
    build(args.outdir / "synthetic_full_closure.docx")
    build_citation_runs(args.outdir / "synthetic_citation_runs.docx")
    build_table_missing_continuation(
        args.outdir / "synthetic_table_missing_continuation.docx"
    )
    build_table_valid_continuation(
        args.outdir / "synthetic_table_valid_continuation.docx"
    )
    build_table_continuation_mismatch(
        args.outdir / "synthetic_table_continuation_mismatch.docx"
    )
    build_long_table(args.outdir / "synthetic_long_table.docx")
    build_formulas(args.outdir / "synthetic_formulas.docx")
    build_formula_numbering_errors(
        args.outdir / "synthetic_formula_numbering_errors.docx"
    )
    build_citation_locations(
        args.outdir / "synthetic_citation_locations.docx"
    )
    build_field_variants(args.outdir / "synthetic_field_variants.docx")
    for fixture in sorted(args.outdir.glob("synthetic_*.docx")):
        print(fixture)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
