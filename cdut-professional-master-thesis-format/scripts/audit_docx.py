#!/usr/bin/env python3
"""Read-only auditor for the CDUT professional master's DOCX template."""

from __future__ import annotations

import argparse
import os
import audit_evidence as evidence
import table_checks
from table_groups import build_groups
from school22 import index as school_index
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

from lxml import etree as ET
import equation_checks as equations
from word_properties import (
    style_chain, effective_para_value, indent_chars, iter_content_paragraphs,
    is_toc_entry, is_protected_run, value as property_value, body_paragraphs,
)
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
    basis: str = evidence.REVIEW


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


def rpr_font(rpr: Any, key: str) -> str | None:
    if rpr is None or rpr.rFonts is None:
        return None
    return rpr.rFonts.get(qn(f"w:{key}"))


def run_default(p, key, attribute="val"):
    root = p.part.package.main_document_part.styles.element
    node = root.find("/".join(qn("w:"+k) for k in ("docDefaults","rPrDefault","rPr",key)))
    if node is not None:
        return node.get(qn("w:"+attribute))
    return None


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
    return run_default(paragraph, "rFonts", key)


def effective_run_size(run: Any, paragraph: Any) -> float | None:
    if run.font.size is not None:
        return points(run.font.size)
    for style in style_chain(run.style):
        if style.font.size is not None:
            return points(style.font.size)
    for style in style_chain(paragraph.style):
        if style.font.size is not None:
            return points(style.font.size)
    v = run_default(paragraph, "sz")
    return int(v)/2 if v and v.isdecimal() else None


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


def font_matches(actual: str, expected: str) -> bool:
    # 只合并同族别名。混有非同族字体时仍须核验，不以列表中出现目标字体判通过。
    aliases = {v.casefold() for v in FONT_ALIASES.get(expected, {expected})}
    faces = {v.strip().casefold() for v in re.split(r"[;；]", actual) if v.strip()}
    return bool(faces) and faces <= aliases


def is_formula_paragraph(p):
    t = p.text.strip()
    m = re.search(r"[（(]\s*(\d+)\s*[-－—]\s*(\d+)\s*[）)]\s*$", t)
    return bool(p._p.xpath('.//m:oMathPara') or
                (m and _is_equation_target(p,t,m)) or
                (not t and p._p.xpath('.//m:oMath|.//w:object')))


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
    return table_checks.first_row_repeats(table)


class Auditor:
    def __init__(self, source: Path, rules: dict[str, Any]):
        self.source = source
        self.rules = rules
        self.findings: list[Finding] = []
        self.checks = 0
        self.stats: dict[str, Any] = {}
        self.doc = Document(str(source))
        self.table_groups, self.subtitles = build_groups(self.doc)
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
        origin = evidence.basis(code, severity)
        if origin == evidence.EXAMPLE:
            severity, fixability = 'advisory', 'review'
        if origin in (evidence.RECOMMENDED, evidence.PREFERENCE) and fixability=='safe':
            fixability = 'review'
        self.findings.append(
            Finding(code, severity, category, message, location, expected, actual, fixability, origin)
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
        footer_defined = False
        for index, section in enumerate(self.doc.sections, start=1):
            # 未显式覆盖的页脚会沿用上节。封面与题名页均无页脚时，零距离仅保留作示例差异。
            footer_defined = footer_defined or bool(section._sectPr.xpath('./w:footerReference'))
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
                    "advisory" if index<=2 and not footer_defined and key=="footer_distance_cm"
                    and actual==0 else "major",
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
        paragraphs = list(iter_content_paragraphs(self.doc))
        nonempty = [p for p in paragraphs if p.text.strip() and not is_toc_entry(p)]
        toc = school_index(self.source)['toc']
        self.stats['toc_index'] = dict(count=len(toc), nested=sum(not t['editable'] for t in toc),
                                       deviations=sum(t['problem'] for t in toc), entries=toc)
        if not toc:
            self.add('TOC-UNMEASURED','advisory','目录','未识别可核验条目。请更新目录并复核样式。','目录')
        for entry in toc:
            self.check_value(not entry['problem'],'TOC-ENTRY-LINE','minor','目录',
                             '目录有效行距需为 1.25 倍。控件内仅检查。',str(entry['paragraph']),
                             ['300','auto'],[entry['line'],entry['rule']],'review')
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
        if alignment is None and property_value(paragraph, 'jc'):
            self.add('ALIGN-UNKNOWN', 'advisory', '段落', '对齐标识未知，需查看实际方向。',
                     loc,rule.get('alignment'),property_value(paragraph,'jc'))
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

        want = rule.get("first_line_chars")
        if want is None and "first_line_pt" in rule:
            want = rule["first_line_pt"] / rule.get("size_pt", 12)
        if want is not None:
            got = indent_chars(paragraph, font_pt=rule.get("size_pt",12))
            self.check_value(abs((got or 0)-want) <= 0.05, f"PARA-{kind.upper()}-INDENT-CHARS",
                             "advisory" if got is None and kind=="reference_entry" else "minor", "段落", "首行缩进与要求不符，负值为悬挂缩进。", loc,
                             want, got if got is not None else "未声明或依赖列表", "review")
        if "line_spacing" in rule:
            actual_spacing = effective_para_value(paragraph, "line_spacing")
            # Multiple line spacing is stored as float. Exact/at-least spacing is
            # a Length subclass of int and must not be compared with a multiplier.
            if actual_spacing is not None and not isinstance(actual_spacing, float):
                self.add(f"PARA-{kind.upper()}-LINE-TYPE", "minor", "段落",
                         "磅值行距与要求的倍数行距不同，公式混排需核对显示。",
                         loc, rule['line_spacing'], dict(pt=actual_spacing.pt,
                             rule=property_value(paragraph,'spacing','lineRule')), "review")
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
        runs = [run for run in paragraph.runs if run.text and not run.text.isspace()
                and not run._r.xpath('.//w:vertAlign|.//w:footnoteReference|.//w:commentReference')]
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

        for index, node in body_paragraphs(self.doc.element.body):
            paragraph = Paragraph(node, self.doc._body)
            text = paragraph.text.strip()
            if not text:
                continue
            compact = normalized(text)
            kind = paragraph_kind(text, paragraph)
            style_name = (paragraph.style.name or "").casefold()
            toc_candidate = (
                kind != "toc_heading"
                and (
                    style_name.startswith("toc")
                    or style_name.startswith("目录")
                    or "toc " in style_name
                )
            )
            if toc_candidate or is_toc_entry(paragraph):
                continue

            if node in self.subtitles:
                counts["table_subtitle"] += 1
                continue
            if is_formula_paragraph(paragraph):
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
                and (len(compact) >= 15 or compact.endswith(("。","！","？")))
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
        displays: list[equations.Display] = []
        body_paragraph = 0
        table_index = 0
        offsets = {}
        for block in iter_block_items(self.doc):
            if isinstance(block, Paragraph):
                body_paragraph += 1
                displays.append(equations.Display(block, f"段落 {body_paragraph}"))
                continue
            table_index += 1
            displays.extend(equations.table_displays(block, table_index))

        for index, display in enumerate(displays, start=1):
            paragraph, location = display.body, display.location
            number_p = display.number_paragraph or paragraph
            text = number_p.text.strip()
            style_name = (paragraph.style.name or "").casefold()
            toc_entry = is_toc_entry(paragraph) or style_name.startswith(("toc","目录"))
            if toc_entry:
                continue
            chapter_match = re.match(r"^第\s*(\d+)\s*章(?:\s|$)", text)
            if chapter_match and display.table_index is None:
                current_chapter = int(chapter_match.group(1))

            has_math_para = bool(paragraph._p.xpath('.//m:oMathPara'))
            has_math = has_math_para or bool(paragraph._p.xpath('.//m:oMath'))
            has_object = equations.has_formula_object(paragraph._p)
            number_match = number_re.search(text)
            if number_match and not _is_equation_target(number_p, text, number_match):
                number_match = None
            if not (display.table_index or has_math_para or has_object or number_match
                    or (has_math and not text)):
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
                    "独立公式未检测到按章编号或缺少括号。",
                    display.number_location or loc,
                    "段尾 (章号-序号)",
                    preview(text) if display.number_paragraph is not None else "未找到",
                    "review",
                )

            number_location = display.number_location or (location if number_match else None)
            if number_match:
                alignment = effective_para_value(number_p, "alignment")
                right_tabs = (list(equations.active_right_tabs(number_p))
                              if number_p._p.xpath('.//w:r/w:tab') else [])
                self.check_value(
                    alignment == WD_ALIGN_PARAGRAPH.RIGHT or bool(right_tabs),
                    "FORMULA-NUMBER-ALIGN", "major", "公式",
                    "公式编号未通过右对齐段落或右对齐制表位定位。",
                    number_location, "公式编号右端对齐",
                    str(alignment) if alignment is not None else "无显式对齐", "review",
                )

            # 三格布局中，中格行距直接决定公式可见性，右格行距仅影响编号。
            # 同一段中同时存放公式和编号时只查一次。
            parts = [(paragraph, location, "算式")]
            if number_p is not paragraph:
                parts.append((number_p, number_location, "编号"))
            for p, part_loc, label in parts:
                setting = equations.spacing(p)
                raw, line_rule = setting["line"], setting["line_rule"]
                if raw is not None and raw.lstrip("-").isdecimal() and line_rule in {"atLeast", "exact"}:
                    actual_pt = int(raw) / 20
                    self.check_value(
                        actual_pt >= rule["minimum_line_spacing_pt"], "FORMULA-LINE", "advisory", "公式",
                        f"{label}行距低于模板建议值，请按导出件核对可见性。",
                        part_loc, f">={rule['minimum_line_spacing_pt']} pt",
                        f"{actual_pt:g} pt ({line_rule})", "review",
                    )
                else:
                    self.add(
                        "FORMULA-LINE-REVIEW", "advisory", "公式",
                        f"{label}未确认最小行距，请核对导出件是否完整显示。",
                        part_loc, f">={rule['minimum_line_spacing_pt']} pt", setting, "review",
                    )
                # 普通文字与数字使用西文字体规则，数学编辑器内部的字体单独记录。
                fonts = {
                    font for run in p.runs if re.search(r"[A-Za-z0-9]", run.text)
                    and (font := effective_run_font(run, p, "latin"))
                }
                if fonts:
                    self.check_value(
                        all(font_matches(font, rule["latin_font"]) for font in fonts),
                        "FORMULA-LATIN-FONT", "minor", "公式",
                        "文本公式中的字母或数字未统一使用 Times New Roman。",
                        part_loc, rule["latin_font"], sorted(fonts), "review",
                    )
                colors = {c.casefold() for c in rule["allowed_text_colors"]}
                nonblack = [dict(text=preview(r.text, 12), color=str(r.font.color.rgb))
                            for r in p.runs if r.font.color.rgb is not None
                            and str(r.font.color.rgb).casefold() not in colors]
                if nonblack:
                    self.add("FORMULA-COLOR", "minor", "公式",
                             "公式中存在非黑色字符，可能是编辑痕迹。", part_loc,
                             rule["allowed_text_colors"], nonblack, "review")

            math = equations.inspect_math(display) if has_math else {}
            if math:
                equations.report_math(self, loc, math)
            body_alignment = equations.body_alignment(paragraph)
            if display.body_column == 2 and display.number_column == 3:
                self.check_value(
                    body_alignment in (None, "center", "centerGroup"),
                    "FORMULA-CENTER-ALIGN", "advisory", "公式",
                    "三格公式的算式未采用居中对齐。请结合版面复核。",
                    location, "居中", body_alignment, "review",
                )
            offset = display.center_offset_pt
            if offset is not None and abs(offset) > 1:
                offsets.setdefault(offset, []).append(location)
            formula_stats.append(
                {
                    "paragraph": index, "location": location, "type": kind,
                    "number": number, "current_chapter": current_chapter,
                    "number_location": number_location, "table_index": display.table_index,
                    "row": display.row, "body_column": display.body_column,
                    "number_column": display.number_column,
                    "leader": equations.leader_hint(number_p) if number else None,
                    "body_spacing": equations.spacing(paragraph),
                    "number_spacing": equations.spacing(number_p) if number_location else None,
                    "body_alignment": body_alignment, "center_offset_pt": offset, "math": math,
                }
            )

        # 侧栏不等宽会使中格偏离表格几何中心。汇总同一偏移，避免每式反复报警。
        for offset, locations in offsets.items():
            self.add("FORMULA-CENTER-OFFSET", "advisory", "公式",
                     "公式中格与表格中心有偏移。请结合表格位置与段落对齐核对版心。",
                     locations[0], "表格中格中心偏移量（左负右正，磅）",
                     {"offset_pt": offset, "count": len(locations)}, "review")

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
        paired = {b["index"]: (key, spec) for key, spec in self.table_groups.items() for b in spec["bodies"]}
        details = []
        layouts = []
        for key, spec in self.table_groups.items():
            self.check_value(not spec["punctuation"], "TABLE-TITLE-PUNCT", "minor", "表格",
                             "表名中含标点，核对能否将单位、条件移至表头或表注。", key,
                             "表名不用标点", spec["punctuation"], "review")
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
            if equations.is_equation_table(block):
                layouts.append(table_index)
                paragraphs_since_table = []
                previous_table = None
                continue
            if table_index in paired:
                key, spec = paired[table_index]
                detail = table_checks.inspect_table(block, table_index, spec["content_width_pt"])
                detail["label"] = key
                details.append(detail)
                self.add_table_reviews(detail["findings"], key)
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
                and not any(p._p in self.subtitles for p in paragraphs_since_table)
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
                        "advisory",
                        "表格",
                        "可能跨页的单表未设置 Word 重复标题行。",
                        loc,
                        "确实跨页时重复表头",
                        False,
                        "review",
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

        self.add_table_reviews(table_checks.header_weight_findings(details))
        gaps = [k for k,v in self.table_groups.items() if v["no_gap"]]
        if gaps:
            self.add("TABLE-SPACING-AFTER", "advisory", "表格",
                     "表或表注直接接正文，两段之间未见额外段距。批注与示例有差异，结合实页复核。",
                     "表后间隔", "按批注空一行，核对等效留白", gaps, "review")
        self.stats["table_audit"] = {
            "tables": table_stats, "continuations": continuation_count,
            "equation_layouts": layouts, "details": details,
            "groups": {k: dict(indices=[b["index"] for b in r["bodies"]],
                               next_kind=r["next_kind"], note=r["note"], spacing_pt=r["spacing_pt"],
                               punctuation=r["punctuation"]) for k,r in self.table_groups.items()},
        }

    def add_table_reviews(self, items, label=""):
        for item in items:
            self.add(item["code"], "advisory", "表格", item["message"],
                     (label + " " + item["location"]).strip(),
                     item["expected"], item["actual"], "review")

    def audit_table_pages(self, path, probe):
        from table_render import inspect_table_pages
        objects = probe["objects"]
        review = inspect_table_pages(path, self.table_groups, objects)
        probe["table_pages"] = review["tables"]
        self.add_table_reviews(review["findings"])
        for key, result in review["tables"].items():
            obj = objects.get(key)
            # 有跨页证据时保留原提示。只在每一块均定位成功时补齐标题和表尾。
            if obj and result["status"] == "same_page" and obj["status"] != "separated" and obj.get("last_row") != "next_page":
                obj.update(status="same_page", last_row="same_page", body_count=len(result["bodies"]))
        gaps = {k:r["gap"]["delta_pt"] for k,r in review["tables"].items()
                if r.get("gap",{}).get("review")}
        if gaps:
            self.add("TABLE-PDF-GAP", "advisory", "表格", "表后间距偏紧，核对表注末行或底线与正文位置。",
                     "实页测量", "按模板批注和示例分别核对，单位为磅", gaps, "review")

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
                if name == "word/settings.xml":
                    # Word 即使关闭了文档保护也可能保留节点和散列。实际开关是 enforcement。
                    settings = ET.fromstring(archive.read(name))
                    for protection in settings.findall(qn("w:documentProtection")):
                        switch = protection.get(qn("w:enforcement"), "0").lower()
                        if switch in {"true", "on", "1"}:
                            structure_counts["document_protection"] += 1
                        elif switch not in {"false", "off", "0"}:
                            self.add("PROTECTION-UNKNOWN","advisory","文档保护",
                                     "文档保护开关未知，请人工核实。",name,"布尔值",switch)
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
        if 'numeric_content' in report['pagination_flags']:
            from numeric_content import describe
            lines.extend(['', '### 同稿数值与符号', ''])
            content = report['pagination_flags']['numeric_content']
            lines.extend('- ' + text for text in describe(content))
            if not content['reference_count'] or not content['current_count']:
                lines.append('- 至少一侧没有可核对的数值或符号，须人工核验，不能认定两稿一致。')
            lines.append('- 扫描页、转曲文字、混合图文及仅改变字符基线的上下标须核对原页。')
        lines.extend(['','## 结论',''])
    lines[-2:] = evidence.object_summary(report) + lines[-2:]
    if report["stats"].get("reference_document"):
        lines.append("当前正在核验已登记的空白模板。批注、示例文字和两套文献示例保留在报告中，不作论文违规判定。")
    if counts.get("blocker", 0):
        lines.append("存在阻断性结构或页面问题，当前不宜进入提交阶段。")
    elif counts.get("major", 0):
        lines.append("未发现阻断性问题，但存在主要格式问题，需要修复并重新审计。")
    else:
        lines.append("结构化检查未发现阻断性或主要问题，但仍须完成 Word/PDF 人工验收门。")

    lines.extend(evidence.markdown(report.get('stats',{})))
    lines.extend(
        [
            "",
            "## 发现的问题",
            "",
            "| 严重程度 | 依据 | 规则 | 类别 | 位置 | 问题 | 期望 | 实际 | 可修复性 |",
            "|---|---|---|---|---|---|---|---|---|",
        ]
    )
    if not report["findings"]:
        lines.append("| - | - | - | - | - | 未发现通用检查问题 | - | - | - |")
    for item in report["findings"]:
        values = [
            item["severity"],
            item.get("basis",evidence.REVIEW),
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
            ("本报告核对 DOCX 结构、格式属性及所提供的 PDF 文本与页面证据。"
             if 'pdf' in report.get('pagination_flags', {}) else
             "本报告只读取 DOCX 结构与格式属性，尚未核对同稿 PDF。")
            + "最终版式仍须在 Word 和实际导出页中逐页核验。",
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
    parser.add_argument('--template', type=Path, help='已核验的本地 2023-09-05 学校模板，启用 42 项专项')
    parser.add_argument('--pdf', type=Path, help='当前 Word 或 WPS 导出文件')
    parser.add_argument('--reference-pdf', type=Path, help='可选的同稿基准 PDF，核对分页、数值与符号')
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
    supplied = args.template or os.environ.get('CDUT_TEMPLATE')
    template = Path(supplied).expanduser() if supplied else skill_dir/'assets/cdut-professional-master-20230905.docx'
    if supplied or template.exists():
        try:
            auditor.stats['school42'] = evidence.school_evidence(source, template, args.pdf)
        except (FileNotFoundError, ValueError) as exc:
            print(f'专项检查未完成，{exc}',file=sys.stderr)
            return 1
    else:
        auditor.stats['school42'] = {'enabled':False,'reason':'未提供学校模板，仅运行通用检查'}
    # 只有原始文件指纹才进入模板自检模式，不能因论文保留了示例文字就免于常规检查。
    from template42 import TEMPLATE_HASHES
    auditor.stats['reference_document'] = before in TEMPLATE_HASHES
    if auditor.stats['reference_document']:
        for finding in auditor.findings:
            if finding.code in ('CLEAN-001','CLEAN-002','CLEAN-003','REF-MIXED-SYSTEM','REF-NO-CITATIONS',
                                 'FORMULA-COLOR','PARA-REFERENCE_ENTRY-ALIGN','REF-ONLINE-URL'):
                finding.basis, finding.severity, finding.fixability = evidence.EXAMPLE, 'advisory', 'review'
    flags = inspect_flags(source)
    typography=inspect_source(source)
    flags['typography']=typography
    flags['typography_summary']=source_summary(typography)
    if source_review(typography):
        auditor.add('PROJECT-TYPOGRAPHY','advisory','跨平台排版','分节及字符设置需按模板复核。',
                    'pagination_flags.typography','核对实际显示与模板',str(source_review(typography)),'manual')
    if args.pdf:
        from printed_pages import scan_pdf, compare_pdf
        numeric_pages = [] if args.reference_pdf else None
        rendered = scan_pdf(args.pdf, numeric_pages=numeric_pages)
        flags['pdf'] = rendered
        flags['pdf_sha256'] = sha256(args.pdf)
        def finding(key, observed, level='advisory'):
            auditor.add('PROJECT-PDF-'+key, level, '导出分页', '按物理页及页脚分别核实分页。',
                        '详见 pagination_flags.pdf 与 pdf_compare', '无异常或差异', str(observed), 'manual')
        # 页数、字形和印刷效果相同仍可能复制出空格，另查字体的文本映射。
        from copy_layer import inspect as inspect_digits
        flags['digit_map']=inspect_digits(args.pdf)
        if flags['digit_map']:
            auditor.add('PDF-DIGIT-MAP','major','数字复制','字体数字字形被映射为空格，需在独立 PDF 中恢复映射并核对像素。',
                        'pagination_flags.digit_map','无数字映射为空格',str(flags['digit_map']),'manual')
        from section_probe import inspect_pages
        sections = flags['sections_probe'] = inspect_pages(args.docx,args.pdf,rendered)
        headers = evidence.rendered_headers(rendered['records'], sections['chapters'],
                                            school_index(source)['titles'])
        auditor.stats['rendered_headers']=headers
        if headers['example_pages']:
            auditor.add('HEADER-LONG-EXAMPLE','advisory','页眉页脚',
                        '偶页使用模板中的另一种校名。请对照批注和当届通知，不自动改写。',
                        str(headers['example_pages']),headers['expected'],headers['example'],'review')
        if headers['errors']:
            auditor.add('HEADER-PDF-CHECK','advisory','页眉页脚','按印刷页码复核奇偶方向、页眉与页码识别。',
                        '实页',None,headers['errors'],'review')
        if sections['numeric_headers']:
            finding('HEADER-NUMERIC',sections['numeric_headers'],'major')
        if sections['risks']:
            finding('SECTION',sections['risks'])
        from render_probe import scan_render, compare_render, font_evidence, render_summary, render_review
        probe=scan_render(args.pdf,rendered,typography)
        probe['font_evidence']=font_evidence(probe,typography,flags['layout']['math_font'])
        auditor.audit_table_pages(args.pdf, probe)
        from equation_pages import review_displays
        review_displays(auditor, probe)
        from render_probe import recount
        recount(probe)
        flags['render']=probe
        if rendered['blank']:
            finding('BLANK', rendered['blank'], 'blocker')
        if args.reference_pdf:
            flags['reference_sha256'] = sha256(args.reference_pdf)
            import numeric_content
            reference_pages = []
            baseline = scan_pdf(args.reference_pdf, numeric_pages=reference_pages)
            content = flags['numeric_content'] = numeric_content.compare(
                numeric_content.extract(reference_pages, baseline['records']),
                numeric_content.extract(numeric_pages, rendered['records']))
            if content['count']:
                auditor.add('INTEGRITY-PDF-NUMERIC', 'blocker', '同稿内容核对',
                            '两份 PDF 的正文数值或符号不一致。逐页核对文字映射、表格与公式，禁止自动改写。',
                            'pagination_flags.numeric_content.changes', 0, content['count'], 'manual')
            if content['reference_unreadable'] or content['current_unreadable']:
                auditor.add('PDF-NUMERIC-REVIEW', 'advisory', '同稿内容核对',
                            '部分正文文本层缺失或含替代字符，需对照实际导出页。',
                            'pagination_flags.numeric_content', '可提取正文',
                            [content['reference_unreadable'], content['current_unreadable']], 'manual')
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

    auditor.findings.sort(key=lambda item: (SEVERITY_ORDER[item.severity], item.code, item.location))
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
            "findings_by_basis": dict(Counter(i.basis for i in auditor.findings)),
        },
        "pagination_flags": flags,
        "stats": auditor.stats,
        "findings": [asdict(item) for item in auditor.findings],
        "manual_gates": rules["manual_gates"],
    }

    args.output_dir.mkdir(parents=True, exist_ok=True)
    stem = evidence.report_stem(source)
    json_path = args.output_dir / f"{stem}_audit.json"
    md_path = args.output_dir / f"{stem}_audit.md"
    reports = {json_path: json.dumps(report, ensure_ascii=False, indent=2) + "\n",
               md_path: markdown_report(report)}
    if args.pdf:
        from render_probe import detail_report
        reports[args.output_dir/(stem+'_objects.md')]='\ufeff'+detail_report(flags)
    try:
        evidence.write_reports(reports, [source,args.pdf,args.reference_pdf,template,rules_path,citation_rules_path])
    except (OSError, ValueError) as exc:
        print(f'报告写入失败，{exc}',file=sys.stderr)
        return 1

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
