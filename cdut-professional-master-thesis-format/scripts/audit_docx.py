#!/usr/bin/env python3
"""Read-only auditor for the CDUT professional master's DOCX template."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from pagination_flags import inspect_flags
from typography import inspect_source, source_review, source_summary
from citation_audit import audit_citations
from crossref_audit import audit_crossrefs, caption_kind, _is_equation_target


SEVERITY_ORDER = {"blocker": 0, "major": 1, "minor": 2, "advisory": 3}
ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
FONT_ALIASES = {
    "宋体": {"宋体", "SimSun", "NSimSun"},
    "黑体": {"黑体", "SimHei"},
    "楷体": {"楷体", "楷体_GB2312", "KaiTi", "KaiTi_GB2312"},
    "Times New Roman": {"Times New Roman"},
}
BACK_MATTER_HEADINGS = {
    "结论",
    "致谢",
    "参考文献",
    "在读期间发表的学术论文与研究成果",
    "附录",
}


@dataclass
class Finding:
    code: str
    severity: str
    category: str
    message: str
    location: str
    expected: Any = None
    actual: Any = None
    fixability: str = "manual"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def normalized(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def preview(text: str, limit: int = 34) -> str:
    value = re.sub(r"\s+", " ", text or "").strip()
    return value if len(value) <= limit else value[: limit - 1] + "…"


def cm(value: Any) -> float | None:
    if value is None:
        return None
    return round(float(value.cm), 3)


def points(value: Any) -> float | None:
    if value is None:
        return None
    return round(float(value.pt), 3)


def close(actual: float | None, expected: float, tolerance: float) -> bool:
    return actual is not None and abs(actual - expected) <= tolerance


def style_chain(style: Any) -> Iterable[Any]:
    seen: set[int] = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        yield style
        style = style.base_style


def rpr_font(rpr: Any, key: str) -> str | None:
    if rpr is None or rpr.rFonts is None:
        return None
    return rpr.rFonts.get(qn(f"w:{key}"))


def effective_run_font(run: Any, paragraph: Any, script: str) -> str | None:
    key = "eastAsia" if script == "east_asia" else "ascii"
    direct = rpr_font(run._element.rPr, key)
    if direct:
        return direct
    for style in style_chain(run.style):
        value = rpr_font(style._element.rPr, key)
        if value:
            return value
        if script == "latin" and style.font.name:
            return style.font.name
    for style in style_chain(paragraph.style):
        value = rpr_font(style._element.rPr, key)
        if value:
            return value
        if script == "latin" and style.font.name:
            return style.font.name
    return None


def effective_run_size(run: Any, paragraph: Any) -> float | None:
    if run.font.size is not None:
        return points(run.font.size)
    for style in style_chain(run.style):
        if style.font.size is not None:
            return points(style.font.size)
    for style in style_chain(paragraph.style):
        if style.font.size is not None:
            return points(style.font.size)
    return None


def effective_run_bold(run: Any, paragraph: Any) -> bool | None:
    if run.bold is not None:
        return bool(run.bold)
    for style in style_chain(run.style):
        if style.font.bold is not None:
            return bool(style.font.bold)
    for style in style_chain(paragraph.style):
        if style.font.bold is not None:
            return bool(style.font.bold)
    return None


def effective_para_value(paragraph: Any, attr: str) -> Any:
    value = getattr(paragraph.paragraph_format, attr)
    if value is not None:
        return value
    for style in style_chain(paragraph.style):
        value = getattr(style.paragraph_format, attr)
        if value is not None:
            return value
    return None


def font_matches(actual: str, expected: str) -> bool:
    return actual.casefold() in {value.casefold() for value in FONT_ALIASES.get(expected, {expected})}


def paragraph_kind(text: str, paragraph: Paragraph | None = None) -> str | None:
    compact = normalized(text)
    if compact == "摘要":
        return "abstract_zh_heading"
    if compact.casefold() == "abstract":
        return "abstract_en_heading"
    if compact == "目录":
        return "toc_heading"
    if re.match(r"^第\s*\d+\s*章(?:\s|$)", text.strip()):
        return "heading1"
    if compact in BACK_MATTER_HEADINGS or re.fullmatch(r"附录[A-Z]?", compact):
        return "heading1"
    if re.match(r"^\d+\.\d+\.\d+\.\d+(?:\s|$)", text.strip()):
        return "heading4"
    if re.match(r"^\d+\.\d+\.\d+(?:\s|$)", text.strip()):
        return "heading3"
    if re.match(r"^\d+\.\d+(?:\s|$)", text.strip()):
        return "heading2"
    if re.match(r"^(图|表)\s*\d+\s*[-－—]\s*\d+", text.strip()):
        if paragraph is not None:
            return "caption" if caption_kind(paragraph, text) else None
        return "caption" if re.match(r"^[图表]\s*\d+\s*[-－—]\s*\d+\s+\S", text.strip()) and "。" not in text else None
    if compact == "续上表":
        return "continuation_label"
    return None


def iter_block_items(document: Any) -> Iterable[Paragraph | Table]:
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def row_text(row: Any) -> tuple[str, ...]:
    return tuple(normalized(cell.text) for cell in row.cells)


def first_row_repeats(table: Table) -> bool:
    if not table.rows:
        return False
    tr_pr = table.rows[0]._tr.trPr
    return tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None


class Auditor:
    def __init__(self, source: Path, rules: dict[str, Any]):
        self.source = source
        self.rules = rules
        self.findings: list[Finding] = []
        self.checks = 0
        self.stats: dict[str, Any] = {}
        self.doc = Document(str(source))
        self.page_tolerance = rules["tolerance"]["page_cm"]
        self.pt_tolerance = rules["tolerance"]["paragraph_pt"]
        self.line_tolerance = rules["tolerance"]["line_multiple"]

    def add(
        self,
        code: str,
        severity: str,
        category: str,
        message: str,
        location: str,
        expected: Any = None,
        actual: Any = None,
        fixability: str = "manual",
    ) -> None:
        self.findings.append(
            Finding(code, severity, category, message, location, expected, actual, fixability)
        )

    def check_value(
        self,
        ok: bool,
        code: str,
        severity: str,
        category: str,
        message: str,
        location: str,
        expected: Any,
        actual: Any,
        fixability: str = "manual",
    ) -> None:
        self.checks += 1
        if not ok:
            self.add(
                code,
                severity,
                category,
                message,
                location,
                expected,
                actual,
                fixability,
            )

    def audit_sections(self) -> None:
        expected = self.rules["document"]
        self.stats["sections"] = len(self.doc.sections)
        for index, section in enumerate(self.doc.sections, start=1):
            loc = f"分节 {index}"
            self.check_value(
                close(cm(section.page_width), expected["page_width_cm"], self.page_tolerance),
                "PAGE-001",
                "blocker",
                "页面",
                "纸张宽度不是 A4。",
                loc,
                expected["page_width_cm"],
                cm(section.page_width),
                "safe",
            )
            self.check_value(
                close(cm(section.page_height), expected["page_height_cm"], self.page_tolerance),
                "PAGE-002",
                "blocker",
                "页面",
                "纸张高度不是 A4。",
                loc,
                expected["page_height_cm"],
                cm(section.page_height),
                "safe",
            )
            margins = (
                expected["cover_margins_cm"]
                if index == 1
                else expected["normal_margins_cm"]
            )
            for key, attr, label in (
                ("top", "top_margin", "上页边距"),
                ("bottom", "bottom_margin", "下页边距"),
                ("left", "left_margin", "左页边距"),
                ("right", "right_margin", "右页边距"),
            ):
                actual = cm(getattr(section, attr))
                severity = "advisory" if index == 1 and key in {"top", "bottom"} else "major"
                self.check_value(
                    close(actual, margins[key], self.page_tolerance),
                    f"PAGE-MARGIN-{key.upper()}",
                    severity,
                    "页面",
                    f"{label}与模板规则不一致。",
                    loc,
                    margins[key],
                    actual,
                    "review" if index == 1 else "safe",
                )
            for key, attr, label in (
                ("header_distance_cm", "header_distance", "页眉距边界"),
                ("footer_distance_cm", "footer_distance", "页脚距边界"),
            ):
                actual = cm(getattr(section, attr))
                self.check_value(
                    close(actual, expected[key], self.page_tolerance),
                    f"PAGE-{key.upper()}",
                    "major",
                    "页眉页脚",
                    f"{label}与模板规则不一致。",
                    loc,
                    expected[key],
                    actual,
                    "safe",
                )

            pg_num = section._sectPr.find(qn("w:pgNumType"))
            if pg_num is not None:
                self.stats.setdefault("page_number_sections", []).append(
                    {
                        "section": index,
                        "format": pg_num.get(qn("w:fmt")),
                        "start": pg_num.get(qn("w:start")),
                    }
                )

        odd_even = bool(self.doc.settings.odd_and_even_pages_header_footer)
        self.stats["different_odd_even_headers"] = odd_even
        self.check_value(
            odd_even is expected["different_odd_even_headers"],
            "HEADER-001",
            "major",
            "页眉页脚",
            "未启用奇偶页不同。",
            "文档设置",
            expected["different_odd_even_headers"],
            odd_even,
            "safe",
        )

    def find_anchor(self, anchor: dict[str, Any], paragraphs: list[Any]) -> bool:
        for paragraph in paragraphs:
            text = paragraph.text.strip()
            compact = normalized(text)
            if any(compact == normalized(value) for value in anchor.get("patterns", [])):
                return True
            if anchor.get("regex") and re.search(anchor["regex"], text):
                return True
        return False

    def audit_structure(self) -> None:
        paragraphs = self.doc.paragraphs
        nonempty = [p for p in paragraphs if p.text.strip()]
        self.stats["paragraphs"] = len(paragraphs)
        self.stats["nonempty_paragraphs"] = len(nonempty)
        self.stats["tables"] = len(self.doc.tables)
        self.stats["inline_shapes"] = len(self.doc.inline_shapes)

        for anchor in self.rules["required_anchors"]:
            found = self.find_anchor(anchor, nonempty)
            self.check_value(
                found,
                anchor["id"],
                "blocker",
                "结构",
                f"未识别到必要部分：{anchor['label']}。",
                "全文",
                anchor["label"],
                "未找到",
                "manual",
            )

    def audit_paragraph_format(
        self, index: int, paragraph: Any, kind: str, rule: dict[str, Any]
    ) -> None:
        loc = f"段落 {index}「{preview(paragraph.text)}」"
        alignment = effective_para_value(paragraph, "alignment")
        if rule.get("alignment") and alignment is not None:
            expected_alignment = ALIGNMENTS[rule["alignment"]]
            self.check_value(
                alignment == expected_alignment,
                f"PARA-{kind.upper()}-ALIGN",
                "major" if kind.startswith("heading") else "minor",
                "段落",
                f"{kind} 对齐方式不符合规则。",
                loc,
                rule["alignment"],
                str(alignment),
                "safe",
            )

        for key, attr, label in (
            ("space_before_pt", "space_before", "段前"),
            ("space_after_pt", "space_after", "段后"),
            ("first_line_pt", "first_line_indent", "首行缩进"),
        ):
            if key not in rule:
                continue
            actual = points(effective_para_value(paragraph, attr))
            if actual is None:
                continue
            self.check_value(
                close(actual, rule[key], self.pt_tolerance),
                f"PARA-{kind.upper()}-{key.upper()}",
                "major" if kind.startswith("heading") else "minor",
                "段落",
                f"{kind} 的{label}不符合规则。",
                loc,
                rule[key],
                actual,
                "safe",
            )

        if "line_spacing" in rule:
            actual_spacing = effective_para_value(paragraph, "line_spacing")
            # Multiple line spacing is stored as float. Exact/at-least spacing is
            # a Length subclass of int and must not be compared with a multiplier.
            if isinstance(actual_spacing, float):
                actual = float(actual_spacing)
                self.check_value(
                    abs(actual - rule["line_spacing"]) <= self.line_tolerance,
                    f"PARA-{kind.upper()}-LINE",
                    "major" if kind.startswith("heading") else "minor",
                    "段落",
                    f"{kind} 的行距倍数不符合规则。",
                    loc,
                    rule["line_spacing"],
                    round(actual, 3),
                    "safe",
                )

    def audit_run_format(
        self, index: int, paragraph: Any, kind: str, rule: dict[str, Any]
    ) -> None:
        runs = [run for run in paragraph.runs if run.text and not run.text.isspace()]
        if not runs:
            return
        loc = f"段落 {index}「{preview(paragraph.text)}」"

        sizes = {
            value
            for run in runs
            if (value := effective_run_size(run, paragraph)) is not None
        }
        if rule.get("size_pt") is not None and sizes:
            wrong = sorted(
                value for value in sizes if abs(value - rule["size_pt"]) > self.pt_tolerance
            )
            self.check_value(
                not wrong,
                f"FONT-{kind.upper()}-SIZE",
                "major" if kind.startswith("heading") else "minor",
                "字体",
                f"{kind} 存在不符合规则的字号。",
                loc,
                rule["size_pt"],
                sorted(sizes),
                "safe",
            )

        if "bold" in rule:
            bold_values = {
                value
                for run in runs
                if (value := effective_run_bold(run, paragraph)) is not None
            }
            if bold_values:
                self.check_value(
                    bold_values == {rule["bold"]},
                    f"FONT-{kind.upper()}-BOLD",
                    "major" if kind.startswith("heading") else "minor",
                    "字体",
                    f"{kind} 的加粗属性不一致。",
                    loc,
                    rule["bold"],
                    sorted(bold_values),
                    "safe",
                )

        fonts = rule.get("fonts", {})
        expected_east = fonts.get("east_asia")
        if expected_east:
            actual_east = {
                font
                for run in runs
                if re.search(r"[\u3400-\u9fff]", run.text)
                and (font := effective_run_font(run, paragraph, "east_asia"))
            }
            if actual_east:
                self.check_value(
                    all(font_matches(font, expected_east) for font in actual_east),
                    f"FONT-{kind.upper()}-CJK",
                    "major" if kind.startswith("heading") else "minor",
                    "字体",
                    f"{kind} 的中文字体不符合规则。",
                    loc,
                    expected_east,
                    sorted(actual_east),
                    "safe",
                )

        expected_latin = fonts.get("latin")
        if expected_latin:
            actual_latin = {
                font
                for run in runs
                if re.search(r"[A-Za-z0-9]", run.text)
                and (font := effective_run_font(run, paragraph, "latin"))
            }
            if actual_latin:
                self.check_value(
                    all(font_matches(font, expected_latin) for font in actual_latin),
                    f"FONT-{kind.upper()}-LATIN",
                    "major" if kind.startswith("heading") else "minor",
                    "字体",
                    f"{kind} 的西文、数字字体不符合规则。",
                    loc,
                    expected_latin,
                    sorted(actual_latin),
                    "safe",
                )

    def audit_paragraphs(self) -> None:
        semantic_rules = self.rules["semantic_rules"]
        counts: Counter[str] = Counter()
        in_body = False
        in_references = False

        for index, paragraph in enumerate(self.doc.paragraphs, start=1):
            text = paragraph.text.strip()
            if not text:
                continue
            compact = normalized(text)
            kind = paragraph_kind(text, paragraph)
            style_name = (paragraph.style.name or "").casefold()
            is_toc_entry = (
                kind != "toc_heading"
                and (
                    style_name.startswith("toc")
                    or style_name.startswith("目录")
                    or "toc " in style_name
                )
            )
            if is_toc_entry:
                continue

            if re.match(r"^第\s*1\s*章", text):
                in_body = True
            if compact == "参考文献":
                in_references = True
                in_body = False
            elif kind == "heading1" and in_references and compact != "参考文献":
                in_references = False

            if in_references and kind is None:
                kind = "reference_entry"
            elif (
                in_body
                and kind is None
                and len(compact) >= 15
                and not re.match(r"^(注|数据来源|图片来源)[:：]", text)
                and not re.search(r"[（(]\s*\d+\s*[-－—]\s*\d+\s*[）)]\s*$", text)
            ):
                kind = "body"

            if kind not in semantic_rules:
                continue
            counts[kind] += 1
            self.audit_paragraph_format(index, paragraph, kind, semantic_rules[kind])
            self.audit_run_format(index, paragraph, kind, semantic_rules[kind])

        self.stats["semantic_paragraphs"] = dict(counts)

    def audit_formulas(self) -> None:
        rule = self.rules["formula"]
        number_re = re.compile(rule["number_pattern"])
        current_chapter: int | None = None
        formula_stats: list[dict[str, Any]] = []
        numbers_by_chapter: dict[int, list[int]] = {}
        formula_paragraphs: list[tuple[str, Paragraph]] = []
        body_paragraph = 0
        table_index = 0
        for block in iter_block_items(self.doc):
            if isinstance(block, Paragraph):
                body_paragraph += 1
                formula_paragraphs.append((f"段落 {body_paragraph}", block))
                continue
            table_index += 1
            seen_cells: set[Any] = set()
            for row_index, row in enumerate(block.rows, start=1):
                row_paragraphs: list[tuple[int, int, Paragraph]] = []
                for column_index, cell in enumerate(row.cells, start=1):
                    if cell._tc in seen_cells:
                        continue
                    seen_cells.add(cell._tc)
                    for paragraph_index, paragraph in enumerate(
                        cell.paragraphs, start=1
                    ):
                        row_paragraphs.append(
                            (column_index, paragraph_index, paragraph)
                        )
                # 参数配置列也可能使用独立数学对象。仅当本行其余单元格为空时，
                # 才将未编号的数学对象视作单独一行的公式，继续检查缺号。
                numbered = []
                for item in row_paragraphs:
                    para = item[2]
                    content = para.text.strip()
                    match = number_re.search(content)
                    if match and _is_equation_target(para, content, match):
                        numbered.append(item)
                selected = numbered or [
                    item for item in row_paragraphs
                    if ("<m:oMathPara" in item[2]._p.xml or "<w:object" in item[2]._p.xml)
                    and not any(p.text.strip() for col, _, p in row_paragraphs if col != item[0])
                ]
                for column_index, paragraph_index, paragraph in selected:
                    formula_paragraphs.append(
                        (
                            f"表格 {table_index} 第{row_index}行第{column_index}列"
                            f"段落{paragraph_index}",
                            paragraph,
                        )
                    )

        for index, (location, paragraph) in enumerate(formula_paragraphs, start=1):
            text = paragraph.text.strip()
            style_name = (paragraph.style.name or "").casefold()
            toc_entry = style_name.startswith("toc") or style_name.startswith("目录")
            chapter_match = re.match(r"^第\s*(\d+)\s*章(?:\s|$)", text)
            if chapter_match and not toc_entry:
                current_chapter = int(chapter_match.group(1))

            xml = paragraph._p.xml
            has_math_para = "<m:oMathPara" in xml
            has_math = "<m:oMath" in xml
            has_object = "<w:object" in xml
            number_match = number_re.search(text)
            if number_match and not _is_equation_target(paragraph, text, number_match):
                number_match = None
            is_display_formula = bool(has_math_para or has_object or number_match)
            if not is_display_formula:
                continue

            kind = (
                "omml"
                if has_math
                else "embedded_object"
                if has_object
                else "text"
            )
            loc = f"{location}「{preview(text)}」"
            number = None
            if number_match:
                number = {
                    "chapter": int(number_match.group(1)),
                    "sequence": int(number_match.group(2)),
                }
                numbers_by_chapter.setdefault(number["chapter"], []).append(
                    number["sequence"]
                )
                if (
                    rule["number_must_match_current_chapter"]
                    and current_chapter is not None
                ):
                    self.check_value(
                        number["chapter"] == current_chapter,
                        "FORMULA-CHAPTER",
                        "major",
                        "公式",
                        "公式编号的章号与当前章不一致。",
                        loc,
                        current_chapter,
                        number["chapter"],
                        "review",
                    )
            else:
                self.add(
                    "FORMULA-NUMBER",
                    "minor",
                    "公式",
                    "独立公式未检测到按章编号。",
                    loc,
                    "段尾 (章号-序号)",
                    "未找到",
                    "review",
                )

            alignment = effective_para_value(paragraph, "alignment")
            right_tabs = paragraph._p.xpath(
                "./w:pPr/w:tabs/w:tab[@w:val='right']"
            )
            self.check_value(
                alignment == WD_ALIGN_PARAGRAPH.RIGHT or bool(right_tabs),
                "FORMULA-NUMBER-ALIGN",
                "major",
                "公式",
                "公式编号未通过右对齐段落或右对齐制表位定位。",
                loc,
                "公式编号右端对齐",
                str(alignment) if alignment is not None else "无显式对齐",
                "review",
            )

            raw_spacing = None
            line_rule = None
            if paragraph._p.pPr is not None and paragraph._p.pPr.spacing is not None:
                spacing = paragraph._p.pPr.spacing
                raw_spacing = spacing.get(qn("w:line"))
                line_rule = spacing.get(qn("w:lineRule"))
            if raw_spacing is not None and line_rule in {"atLeast", "exact"}:
                actual_pt = int(raw_spacing) / 20
                self.check_value(
                    actual_pt >= rule["minimum_line_spacing_pt"],
                    "FORMULA-LINE",
                    "major",
                    "公式",
                    "公式段落的最小/固定行距不足，可能裁切上下标。",
                    loc,
                    f">={rule['minimum_line_spacing_pt']} pt",
                    f"{actual_pt:g} pt ({line_rule})",
                    "safe",
                )
            else:
                self.add(
                    "FORMULA-LINE-REVIEW",
                    "advisory",
                    "公式",
                    "无法从段落 XML 确认至少 18 pt 行距，需检查公式是否完整显示。",
                    loc,
                    f">={rule['minimum_line_spacing_pt']} pt",
                    {"line": raw_spacing, "line_rule": line_rule},
                    "review",
                )

            actual_latin_fonts = {
                font
                for run in paragraph.runs
                if re.search(r"[A-Za-z0-9]", run.text)
                and (font := effective_run_font(run, paragraph, "latin"))
            }
            if actual_latin_fonts:
                self.check_value(
                    all(
                        font_matches(font, rule["latin_font"])
                        for font in actual_latin_fonts
                    ),
                    "FORMULA-LATIN-FONT",
                    "minor",
                    "公式",
                    "文本公式中的字母或数字未统一使用 Times New Roman。",
                    loc,
                    rule["latin_font"],
                    sorted(actual_latin_fonts),
                    "safe",
                )

            nonblack_runs = []
            allowed_colors = {
                value.casefold() for value in rule["allowed_text_colors"]
            }
            for run in paragraph.runs:
                rgb = run.font.color.rgb
                if rgb is None:
                    continue
                value = str(rgb)
                if value.casefold() not in allowed_colors:
                    nonblack_runs.append(
                        {"text": preview(run.text, 12), "color": value}
                    )
            if nonblack_runs:
                self.add(
                    "FORMULA-COLOR",
                    "minor",
                    "公式",
                    "公式中存在非黑色字符，可能是编辑痕迹。",
                    loc,
                    rule["allowed_text_colors"],
                    nonblack_runs,
                    "safe",
                )

            formula_stats.append(
                {
                    "paragraph": index,
                    "location": location,
                    "type": kind,
                    "number": number,
                    "current_chapter": current_chapter,
                }
            )

        for chapter, sequences in sorted(numbers_by_chapter.items()):
            counts = Counter(sequences)
            duplicates = sorted(number for number, count in counts.items() if count > 1)
            if duplicates:
                self.add(
                    "FORMULA-NUMBER-DUPLICATE",
                    "major",
                    "公式",
                    f"第 {chapter} 章存在重复公式编号。",
                    f"第 {chapter} 章",
                    "编号唯一",
                    duplicates,
                    "review",
                )
            unique = sorted(counts)
            if unique:
                expected = list(
                    range(rule["number_sequence_starts_at"], unique[-1] + 1)
                )
                missing = sorted(set(expected) - set(unique))
                if unique[0] != rule["number_sequence_starts_at"] or missing:
                    self.add(
                        "FORMULA-NUMBER-SEQUENCE",
                        "minor",
                        "公式",
                        f"第 {chapter} 章公式编号未从 1 连续排列。",
                        f"第 {chapter} 章",
                        expected,
                        unique,
                        "review",
                    )

        self.stats["formulas"] = formula_stats

    def audit_tables(self) -> None:
        rule = self.rules["table"]
        label = normalized(rule["continuation_label"])
        table_stats: list[dict[str, Any]] = []
        paragraphs_since_table: list[Paragraph] = []
        previous_table: dict[str, Any] | None = None
        continuation_count = 0
        table_index = 0

        for block in iter_block_items(self.doc):
            if isinstance(block, Paragraph):
                if block.text.strip():
                    paragraphs_since_table.append(block)
                continue

            table_index += 1
            current_header = row_text(block.rows[0]) if block.rows else tuple()
            columns = len(block.columns)
            repeat_header = first_row_repeats(block)
            between_texts = [
                paragraph.text.strip() for paragraph in paragraphs_since_table
            ]
            explicit_label = next(
                (
                    paragraph
                    for paragraph in paragraphs_since_table
                    if normalized(paragraph.text) == label
                ),
                None,
            )
            new_caption = any(
                re.match(r"^表\s*\d+\s*[-－—]\s*\d+", paragraph.text.strip())
                for paragraph in paragraphs_since_table
            )
            same_header = bool(
                previous_table
                and current_header
                and current_header == previous_table["header"]
            )
            likely_continuation = bool(
                previous_table and same_header and not new_caption
            )
            loc = f"表格 {table_index}"

            if explicit_label is not None:
                continuation_count += 1
                self.check_value(
                    previous_table is not None,
                    "TABLE-CONTINUATION-ORPHAN",
                    "major",
                    "表格",
                    "“续上表”之后的表格没有可对应的前表。",
                    loc,
                    "存在前表",
                    "存在" if previous_table else "不存在",
                    "review",
                )
                if previous_table is not None:
                    self.check_value(
                        not rule["continuation_must_match_column_count"]
                        or columns == previous_table["columns"],
                        "TABLE-CONTINUATION-COLUMNS",
                        "major",
                        "表格",
                        "续表与前表列数不一致。",
                        loc,
                        previous_table["columns"],
                        columns,
                        "review",
                    )
                    self.check_value(
                        not rule["continuation_must_repeat_header"]
                        or current_header == previous_table["header"],
                        "TABLE-CONTINUATION-HEADER",
                        "major",
                        "表格",
                        "续表未重复前表表头，或表头内容不一致。",
                        loc,
                        list(previous_table["header"]),
                        list(current_header),
                        "review",
                    )
            elif likely_continuation:
                self.add(
                    "TABLE-CONTINUATION-LABEL",
                    "major",
                    "表格",
                    "检测到疑似拆分续表，但第二段前缺少“续上表”。",
                    loc,
                    rule["continuation_label"],
                    between_texts,
                    "review",
                )

            if len(block.rows) >= rule["long_table_row_threshold"] and explicit_label is None:
                self.add(
                    "TABLE-CROSSPAGE-REVIEW",
                    "advisory",
                    "表格",
                    "该长表可能跨页，需在 Word/PDF 中确认第二页是否标注“续上表”。",
                    loc,
                    rule["continuation_label"],
                    f"{len(block.rows)} 行",
                    "manual",
                )
                if not repeat_header:
                    self.add(
                        "TABLE-HEADER-REPEAT",
                        "minor",
                        "表格",
                        "可能跨页的单表未设置 Word 重复标题行。",
                        loc,
                        "首行启用重复标题行",
                        False,
                        "safe",
                    )

            current_info = {
                "index": table_index,
                "rows": len(block.rows),
                "columns": columns,
                "header": current_header,
                "repeat_header": repeat_header,
                "continuation": explicit_label is not None,
            }
            table_stats.append(
                {
                    **current_info,
                    "header": list(current_header),
                }
            )
            previous_table = current_info
            paragraphs_since_table = []

        self.stats["table_audit"] = {
            "tables": table_stats,
            "continuations": continuation_count,
        }

    def audit_package(self) -> None:
        comments = 0
        insertions = 0
        deletions = 0
        red_text = 0
        field_text: list[str] = []
        structure_counts = {
            "text_boxes": 0,
            "floating_drawings": 0,
            "inline_drawings": 0,
            "omml_math": 0,
            "ole_objects": 0,
            "footnotes": 0,
            "endnotes": 0,
            "header_parts": 0,
            "footer_parts": 0,
            "document_protection": 0,
        }

        with zipfile.ZipFile(self.source) as archive:
            names = set(archive.namelist())
            if "word/comments.xml" in names:
                data = archive.read("word/comments.xml").decode("utf-8", errors="ignore")
                comments = len(re.findall(r"<w:comment\b", data))

            for name in names:
                if not name.startswith("word/") or not name.endswith(".xml"):
                    continue
                data = archive.read(name).decode("utf-8", errors="ignore")
                structure_counts["text_boxes"] += len(
                    re.findall(r"<w:txbxContent\b", data)
                )
                structure_counts["floating_drawings"] += len(
                    re.findall(r"<wp:anchor\b", data)
                )
                structure_counts["inline_drawings"] += len(
                    re.findall(r"<wp:inline\b", data)
                )
                structure_counts["omml_math"] += len(re.findall(r"<m:oMath\b", data))
                structure_counts["ole_objects"] += len(
                    re.findall(r"<(?:o:OLEObject|w:object)\b", data)
                )
                structure_counts["document_protection"] += len(
                    re.findall(r"<w:documentProtection\b", data)
                )
                if name.startswith("word/header"):
                    structure_counts["header_parts"] += 1
                if name.startswith("word/footer"):
                    structure_counts["footer_parts"] += 1
                if name == "word/footnotes.xml":
                    structure_counts["footnotes"] += len(
                        re.findall(r'<w:footnote\b(?![^>]*w:id="(?:-1|0)")', data)
                    )
                if name == "word/endnotes.xml":
                    structure_counts["endnotes"] += len(
                        re.findall(r'<w:endnote\b(?![^>]*w:id="(?:-1|0)")', data)
                    )
                insertions += len(re.findall(r"<w:ins\b", data))
                deletions += len(re.findall(r"<w:del\b", data))
                red_text += len(
                    re.findall(r'<w:color[^>]+w:val="(?:FF0000|F00|RED)"', data, re.I)
                )
                field_text.extend(
                    re.findall(r"<w:instrText[^>]*>(.*?)</w:instrText>", data, re.S)
                )

        joined_fields = " ".join(field_text)
        toc_fields = len(re.findall(r"\bTOC\b", joined_fields, re.I))
        page_fields = len(re.findall(r"\bPAGE\b", joined_fields, re.I))
        styleref_fields = len(re.findall(r"\bSTYLEREF\b", joined_fields, re.I))
        self.stats["package"] = {
            "comments": comments,
            "tracked_insertions": insertions,
            "tracked_deletions": deletions,
            "red_text_markers": red_text,
            "toc_fields": toc_fields,
            "page_fields": page_fields,
            "styleref_fields": styleref_fields,
            **structure_counts,
        }

        self.check_value(
            toc_fields > 0,
            "TOC-001",
            "major",
            "目录",
            "未检测到自动目录 TOC 域。",
            "DOCX 域代码",
            "至少 1 个 TOC 域",
            toc_fields,
            "review",
        )
        if comments:
            self.add(
                "CLEAN-001",
                "minor",
                "清理",
                "文档仍含批注；正式提交版通常应清除。",
                "DOCX 包",
                0,
                comments,
                "review",
            )
        if insertions or deletions:
            self.add(
                "CLEAN-002",
                "major",
                "清理",
                "文档仍含修订痕迹。",
                "DOCX 包",
                0,
                {"insertions": insertions, "deletions": deletions},
                "review",
            )
        if red_text:
            self.add(
                "CLEAN-003",
                "minor",
                "清理",
                "检测到红色文字标记，可能是模板提示或待删除内容。",
                "DOCX 包",
                0,
                red_text,
                "review",
            )
        if structure_counts["text_boxes"] or structure_counts["floating_drawings"]:
            self.add(
                "STRUCTURE-VISUAL-001",
                "advisory",
                "复杂对象",
                "检测到文本框或浮动对象；其内容和位置必须在 Word/PDF 中目视确认。",
                "DOCX 包",
                "逐页视觉验收",
                {
                    "text_boxes": structure_counts["text_boxes"],
                    "floating_drawings": structure_counts["floating_drawings"],
                },
                "manual",
            )
        if structure_counts["document_protection"]:
            self.add(
                "STRUCTURE-PROTECT-001",
                "major",
                "文档保护",
                "文档启用了保护设置，可能阻止域更新或安全修复。",
                "DOCX 包",
                0,
                structure_counts["document_protection"],
                "review",
            )

    def audit_citation_reference_closure(self) -> None:
        result = audit_citations(
            self.doc,
            self.source,
            self.rules["citation_reference"],
        )
        self.checks += int(result["checks"])
        for finding in result["findings"]:
            self.add(
                finding["code"],
                finding["severity"],
                finding["category"],
                finding["message"],
                finding["location"],
                finding.get("expected"),
                finding.get("actual"),
                finding.get("fixability", "review"),
            )
        self.stats["citation_reference"] = result["stats"]

    def audit_cross_reference_closure(self) -> None:
        result = audit_crossrefs(self.doc, self.source)
        self.checks += int(result["checks"])
        for finding in result["findings"]:
            self.add(
                finding["code"],
                finding["severity"],
                finding["category"],
                finding["message"],
                finding["location"],
                finding.get("expected"),
                finding.get("actual"),
                finding.get("fixability", "review"),
            )
        self.stats["cross_references"] = result["stats"]

    def run(self) -> None:
        self.audit_sections()
        self.audit_structure()
        self.audit_paragraphs()
        self.audit_formulas()
        self.audit_tables()
        self.audit_cross_reference_closure()
        self.audit_citation_reference_closure()
        self.audit_package()
        self.findings.sort(
            key=lambda item: (SEVERITY_ORDER[item.severity], item.code, item.location)
        )


def markdown_report(report: dict[str, Any]) -> str:
    counts = report["summary"]["findings_by_severity"]
    lines = [
        "# 成都理工大学专业硕士论文格式审计报告",
        "",
        f"- 审计时间：{report['generated_at']}",
        f"- 输入文件：`{report['source']['path']}`",
        f"- SHA-256：`{report['source']['sha256_before']}`",
        f"- 只读完整性：{'通过' if report['source']['unchanged'] else '失败'}",
        f"- 已执行检查：{report['summary']['checks']}",
        (
            "- 问题统计："
            f"blocker {counts.get('blocker', 0)}，"
            f"major {counts.get('major', 0)}，"
            f"minor {counts.get('minor', 0)}，"
            f"advisory {counts.get('advisory', 0)}"
        ),
        "",
        "## 结论",
        "",
    ]
    if "pagination_flags" in report:
        lines[-2:] = ["## 分页属性（人工复核）", "",
            "|范围|段落|两项直接出现|与下段同页开启|段中不分页开启|同时开启|两项任一开启|段前分页|取消行号|四项去重|",
            "|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|"]
        for group, stats in report["pagination_flags"]["summary"].items():
            keys = ("段落","直接出现","keepNext","keepLines","同时开启","任一开启","pageBreakBefore","suppressLineNumbers","黑方块相关")
            lines.append("|" + group + "|" + "|".join(str(stats[k]) for k in keys) + "|")
        lines.extend(["", "关闭值不计入开启。按段落样式链及文档默认值解析，未模拟表格条件样式。请检查长段、图题和表格是否发生异常跨页。详见 JSON 的 pagination_flags。", "", "## 结论", ""])
    if 'typography_summary' in report.get('pagination_flags',{}):
        lines[-2:]=['## 跨平台排版核对','']+['- '+t for t in report['pagination_flags']['typography_summary']]+['','## 结论','']
    if 'pdf' in report.get('pagination_flags',{}):
        current = report['pagination_flags']['pdf']
        lines[-2:] = ['', '## 导出分页', '',
                      f"物理页数 {len(current['records'])}，全白页 {current['blank']}，已定位图表与公式编号 {len(current['objects'])} 个。"]
        if 'pdf_compare' in report['pagination_flags']:
            lines.append('与基准比较的结果见 JSON 中的 pdf_compare。页脚无法唯一定位时须人工复核。')
        lines.extend(['','## 结论',''])
    if counts.get("blocker", 0):
        lines.append("存在阻断性结构或页面问题，当前不宜进入提交阶段。")
    elif counts.get("major", 0):
        lines.append("未发现阻断性问题，但存在主要格式问题，需要修复并重新审计。")
    else:
        lines.append("结构化检查未发现阻断性或主要问题，但仍须完成 Word/PDF 人工验收门。")

    lines.extend(
        [
            "",
            "## 发现的问题",
            "",
            "| 严重程度 | 规则 | 类别 | 位置 | 问题 | 期望 | 实际 | 可修复性 |",
            "|---|---|---|---|---|---|---|---|",
        ]
    )
    if not report["findings"]:
        lines.append("| - | - | - | - | 未发现结构化问题 | - | - | - |")
    for item in report["findings"]:
        values = [
            item["severity"],
            item["code"],
            item["category"],
            item["location"],
            item["message"],
            json.dumps(item["expected"], ensure_ascii=False),
            json.dumps(item["actual"], ensure_ascii=False),
            item["fixability"],
        ]
        escaped = [str(value).replace("|", "\\|").replace("\n", " ") for value in values]
        lines.append("| " + " | ".join(escaped) + " |")

    citation = report["stats"].get("citation_reference")
    if citation:
        lines.extend(
            [
                "",
                "## 正文引用—文献列表闭环",
                "",
                (
                    "- 正文引用制式："
                    + (
                        "、".join(citation["detected_citation_systems"])
                        if citation["detected_citation_systems"]
                        else "未识别"
                    )
                ),
                (
                    "- 参考文献制式："
                    + (
                        "、".join(citation["detected_reference_systems"])
                        if citation["detected_reference_systems"]
                        else "未识别"
                    )
                ),
                "- 引用域/来源：" + json.dumps(
                    citation["field_systems"], ensure_ascii=False
                ),
                (
                    "- 模板示例模式："
                    + ("是" if citation["template_example_mode"] else "否")
                ),
                "",
                "### 引用出现与解析",
                "",
                "| 制式 | 原始标记 | 解析键 | 来源 | 位置 | 显示位置 |",
                "|---|---|---|---|---|---|",
            ]
        )
        citations = citation["citations"]
        if not citations:
            lines.append("| - | - | - | - | 未识别到正文引用 | - |")
        for item in citations:
            values = [
                item["system"],
                item["raw"],
                json.dumps(item["keys"], ensure_ascii=False),
                item["source_kind"],
                item["location"],
                item["position"],
            ]
            escaped = [
                str(value).replace("|", "\\|").replace("\n", " ")
                for value in values
            ]
            lines.append("| " + " | ".join(escaped) + " |")

        unused_numeric = set(
            citation["mapping"].get("unused_numeric_references", [])
        )
        unused_author_locations = {
            value[2]
            for value in citation["mapping"].get(
                "unused_author_year_references", []
            )
            if len(value) >= 3
        }
        lines.extend(
            [
                "",
                "### 参考文献条目映射",
                "",
                "| 条目标识 | 作者 | 年份 | 文献类型 | 题名 | 引用状态 | 位置 |",
                "|---|---|---|---|---|---|---|",
            ]
        )
        references = citation["references"]
        if not references:
            lines.append("| - | - | - | - | 未识别到参考文献条目 | - | - |")
        for item in references:
            identifier = (
                f"[{item['number']}]"
                if item["number"] is not None
                else f"{item['author_key'] or '?'}，{item['year'] or '?'}"
            )
            unused = (
                item["number"] in unused_numeric
                if item["number"] is not None
                else item["location"] in unused_author_locations
            )
            values = [
                identifier,
                item["authors"] or "",
                item["year"] or "",
                item["type_marker"] or "缺失",
                item["title"] or "无法解析",
                "未引用" if unused else "已匹配",
                item["location"],
            ]
            escaped = [
                str(value).replace("|", "\\|").replace("\n", " ")
                for value in values
            ]
            lines.append("| " + " | ".join(escaped) + " |")

    lines.extend(["", "## 文档结构摘要", "", "```json"])
    lines.append(json.dumps(report["stats"], ensure_ascii=False, indent=2))
    lines.extend(["```", "", "## 必须人工完成的验收门", ""])
    for gate in report["manual_gates"]:
        lines.append(f"- {gate}")
    lines.extend(
        [
            "",
            "本报告只读取 DOCX 结构与格式属性，不等同于最终 Word/PDF 视觉验收。",
            "",
        ]
    )
    return "\n".join(lines)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read-only audit of a CDUT professional master's thesis DOCX."
    )
    parser.add_argument("docx", type=Path, help="Input thesis DOCX")
    parser.add_argument(
        "--output-dir",
        type=Path,
        required=True,
        help="Directory for Markdown and JSON reports",
    )
    parser.add_argument(
        "--rules",
        type=Path,
        help="Override audit-rules.json",
    )
    parser.add_argument(
        "--fail-on",
        choices=["none", "blocker", "major", "minor"],
        default="none",
        help="Return exit code 2 when this severity or a higher severity is present",
    )
    parser.add_argument("--strict-markers", action="store_true",
                        help="Project rule: fail on non-heading pagination marks or unresolved table styles")
    parser.add_argument('--pdf', type=Path, help='当前 Word 或 WPS 导出文件')
    parser.add_argument('--reference-pdf', type=Path, help='可选的同稿基准 PDF')
    args = parser.parse_args()
    if args.reference_pdf and not args.pdf:
        parser.error('--reference-pdf 需要同时提供 --pdf')
    return args


def main() -> int:
    args = parse_args()
    source = args.docx.resolve()
    if not source.is_file() or source.suffix.casefold() != ".docx":
        print(f"error: input must be an existing .docx file: {source}", file=sys.stderr)
        return 1
    if not zipfile.is_zipfile(source):
        print(f"error: input is not a valid DOCX package: {source}", file=sys.stderr)
        return 1

    skill_dir = Path(__file__).resolve().parent.parent
    rules_path = (args.rules or skill_dir / "references" / "audit-rules.json").resolve()
    rules = json.loads(rules_path.read_text(encoding="utf-8"))
    citation_rules_path = rules_path.parent / "citation-rules.json"
    if not citation_rules_path.is_file():
        citation_rules_path = skill_dir / "references" / "citation-rules.json"
    rules["citation_reference"] = json.loads(
        citation_rules_path.read_text(encoding="utf-8")
    )
    before = sha256(source)

    auditor = Auditor(source, rules)
    auditor.run()
    flags = inspect_flags(source)
    typography=inspect_source(source)
    flags['typography']=typography
    flags['typography_summary']=source_summary(typography)
    if source_review(typography):
        auditor.add('PROJECT-TYPOGRAPHY','advisory','跨平台排版','分节及字符设置需按模板复核。',
                    'pagination_flags.typography','核对实际显示与模板',str(source_review(typography)),'manual')
    if args.pdf:
        from printed_pages import scan_pdf, compare_pdf
        rendered = scan_pdf(args.pdf)
        flags['pdf'] = rendered
        flags['pdf_sha256'] = sha256(args.pdf)
        def finding(key, observed, level='advisory'):
            auditor.add('PROJECT-PDF-'+key, level, '导出分页', '按物理页及页脚分别核实分页。',
                        '详见 pagination_flags.pdf 与 pdf_compare', '无异常或差异', str(observed), 'manual')
        from render_probe import scan_render, compare_render, font_evidence, render_summary, render_review
        probe=scan_render(args.pdf,rendered,typography)
        probe['font_evidence']=font_evidence(probe,typography,flags['layout']['math_font'])
        flags['render']=probe
        if rendered['blank']:
            finding('BLANK', rendered['blank'], 'blocker')
        if args.reference_pdf:
            flags['reference_sha256'] = sha256(args.reference_pdf)
            baseline=scan_pdf(args.reference_pdf)
            delta = compare_pdf(baseline,rendered)
            reference=scan_render(args.reference_pdf,baseline,typography)
            flags['render_delta']=compare_render(reference,probe)
            flags['pdf_compare'] = delta
            if delta['physical_count'] != delta['reference_count']:
                finding('COUNT', [delta['reference_count'],delta['physical_count']], 'blocker')
            for key in ('baseline_blank','printed_sequence_changed','moved','low_tables','header_changes',
                        'uncertain','missing_headers','toc_changes','toc_unmatched'):
                if delta[key]:
                    finding(key.upper(),delta[key])
        flags['typography_summary']+=render_summary(flags)
        if render_review(flags):
            finding('RENDER',render_review(flags))
    markers = flags["marker_check"]
    if not markers["clear"]:
        auditor.add("PROJECT-MARKERS", "blocker" if args.strict_markers else "advisory",
                    "项目排版偏好", "复核非标题段落的分页标记及表格条件样式。此项为项目约定。",
                    "详见 pagination_flags.details 中的 markers",
                    "非标题标记为零，表格样式无未决项",
                    f"涉及 {markers['count']} 段，待核表格序号 {markers['review_tables']}", "manual")

    after = sha256(source)
    unchanged = before == after
    if not unchanged:
        auditor.add(
            "INTEGRITY-001",
            "blocker",
            "完整性",
            "输入文件在审计过程中发生变化。",
            "源文件",
            before,
            after,
            "manual",
        )

    severity_counts = Counter(item.severity for item in auditor.findings)
    report = {
        "schema_version": "1.0",
        "skill_version": rules["skill_version"],
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
        "source": {
            "path": str(source),
            "sha256_before": before,
            "sha256_after": after,
            "unchanged": unchanged,
        },
        "template": rules["template"],
        "summary": {
            "checks": auditor.checks,
            "findings": len(auditor.findings),
            "findings_by_severity": dict(severity_counts),
        },
        "pagination_flags": flags,
        "stats": auditor.stats,
        "findings": [asdict(item) for item in auditor.findings],
        "manual_gates": rules["manual_gates"],
    }

    args.output_dir.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r"[^\w.-]+", "_", source.stem, flags=re.UNICODE).strip("_")
    json_path = args.output_dir / f"{stem}_audit.json"
    md_path = args.output_dir / f"{stem}_audit.md"
    json_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    md_path.write_text(markdown_report(report), encoding="utf-8")
    if args.pdf:
        from render_probe import detail_report
        (args.output_dir / (stem+'_objects.md')).write_text(detail_report(flags),encoding='utf-8-sig')

    print(f"Markdown report: {md_path}")
    print(f"JSON report: {json_path}")
    print(f"Input unchanged: {unchanged}")
    print(
        "Findings: "
        + ", ".join(
            f"{severity}={severity_counts.get(severity, 0)}"
            for severity in ("blocker", "major", "minor", "advisory")
        )
    )

    if args.strict_markers and not markers["clear"]:
        return 2
    if args.fail_on != "none":
        threshold = SEVERITY_ORDER[args.fail_on]
        if any(SEVERITY_ORDER[item.severity] <= threshold for item in auditor.findings):
            return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
