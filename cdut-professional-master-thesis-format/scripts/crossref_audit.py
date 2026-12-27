#!/usr/bin/env python3
"""Audit figure, table, and equation numbering and cross-reference closure."""

from __future__ import annotations

import re
import zipfile
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Iterable

from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree


LABEL_RE = re.compile(r"(?P<kind>图|表)\s*(?P<chapter>\d+)\s*[-－—]\s*(?P<seq>\d+)")
EQUATION_RE = re.compile(r"[（(]\s*(?P<chapter>\d+)\s*[-－—]\s*(?P<seq>\d+)\s*[）)]")
MENTION_PREFIX = re.compile(r"(?:见|如|由|根据|参见|所示|中的|中|为|和|与|、|及|至|~|～)?\s*$")
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


@dataclass
class Target:
    kind: str
    label: str
    chapter: int
    sequence: int
    location: str
    source_kind: str
    target_type: str


@dataclass
class Mention:
    kind: str
    label: str
    chapter: int
    sequence: int
    location: str
    source_kind: str


def _blocks(document: Any) -> Iterable[Paragraph | Table]:
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def _paragraphs_in_table(table: Table) -> Iterable[tuple[Paragraph, str]]:
    seen: set[Any] = set()
    for row_no, row in enumerate(table.rows, start=1):
        for col_no, cell in enumerate(row.cells, start=1):
            if cell._tc in seen:
                continue
            seen.add(cell._tc)
            for paragraph in cell.paragraphs:
                yield paragraph, f"第{row_no}行第{col_no}列"


def _label(kind: str, chapter: int, sequence: int) -> str:
    return f"{kind}{chapter}-{sequence}"


def _is_centered(paragraph: Paragraph) -> bool:
    """只读取居中证据。start/end 等逻辑对齐在部分 python-docx 版本中没有枚举值。"""
    node = paragraph._p
    style = paragraph.style
    seen: set[str] = set()
    while node is not None:
        alignment = node.find(qn("w:pPr") + "/" + qn("w:jc"))
        if alignment is not None:
            return alignment.get(qn("w:val")) == "center"
        if style is None or style.style_id in seen:
            break
        seen.add(style.style_id)
        node = style._element
        style = style.base_style
    return False


def _next_to_object(paragraph: Paragraph, kind: str) -> bool:
    """图题在图下、表题在表上。跨过书签等标记，但不能跨越另一段正文。"""
    neighbor = paragraph._p
    markers = {qn("w:" + stem + edge) for stem in ("bookmark", "commentRange") for edge in ("Start", "End")}
    while True:
        neighbor = neighbor.getprevious() if kind == "图" else neighbor.getnext()
        if neighbor is None:
            return False
        if neighbor.tag not in markers:
            break
    if kind == "表":
        return neighbor.tag == qn("w:tbl")
    return neighbor.tag == qn("w:p") and any(
        neighbor.find(".//" + qn(name)) is not None for name in ("w:drawing", "w:pict")
    )


def _is_caption(paragraph: Paragraph, text: str, match: re.Match[str]) -> bool:
    """先判断编号指向题注还是正文，再交给排版检查器核对标点与间隔。"""
    if text[:match.start()].strip() not in {"", "续", "续上"}:
        return False
    tail = text[match.end():]
    style = (paragraph.style.name or "").casefold()
    if "caption" in style or "题注" in style or re.search(r"\bSEQ\b", paragraph._p.xml, re.I):
        return True
    if not tail.strip() or re.match(
        r"\s*(?:中(?:[，,、的所给可显列]|\s|$)|的|所示|显示|表明|给出|列出|展示|说明|"
        r"可见|反映|可以看出|是|为|(?:与|及|和|、|至)\s*[图表]\s*\d|[（(][a-zA-Z][）)])", tail
    ):
        return False
    # 居中或紧靠对应图表的题注，即便末尾误带句号也要保留。
    if _is_centered(paragraph) or _next_to_object(paragraph, match.group("kind")):
        return True
    return tail[:1].isspace() and not re.search(r"[。；;！？!?]", tail)


def caption_kind(paragraph: Paragraph, text: str) -> str | None:
    match = LABEL_RE.search(text)
    return match.group("kind") if match and _is_caption(paragraph, text, match) else None


def _is_equation_target(paragraph: Paragraph, text: str, match: re.Match[str]) -> bool:
    """只识别独立编号与行末陈列式。行内数学对象也可与正文引用共存。"""
    before = text[:match.start()].strip()
    if text[match.end():].strip(" \t。.,，;；") or re.search(r"(?:式|见|由|如|按|根据|参照|代入|及|与|、|至)$", before):
        return False
    if not before:
        return True
    xml = paragraph._p.xml
    return bool("<m:oMathPara" in xml or "<w:object" in xml
                or re.search(r"[=≈≤≥∑∫]", before) or "\t" in text[:match.start()]
                or ("<m:oMath" in xml and not re.search(r"[一-龥]", before)))


def _field_inventory(source: Path) -> dict[str, Any]:
    bookmark_names: set[str] = set()
    ref_names: list[str] = []
    broken_word_refs: list[str] = []
    with zipfile.ZipFile(source) as archive:
        for part in archive.namelist():
            if not part.startswith("word/") or not part.endswith(".xml"):
                continue
            root = etree.fromstring(archive.read(part))
            bookmark_names.update(
                value
                for value in root.xpath(".//w:bookmarkStart/@w:name", namespaces=NS)
                if value
            )
            instructions = root.xpath(".//w:instrText/text()", namespaces=NS)
            instructions.extend(root.xpath(".//w:fldSimple/@w:instr", namespaces=NS))
            for instruction in instructions:
                match = re.search(r"\b(?:REF|PAGEREF)\s+([^\s\\]+)", instruction, re.I)
                if match:
                    ref_names.append(match.group(1))
            visible = "".join(root.xpath(".//w:t/text()", namespaces=NS))
            if "Error! Reference source not found." in visible or "错误！未找到引用源。" in visible:
                broken_word_refs.append(part)
    missing = sorted(set(ref_names) - bookmark_names)
    return {
        "bookmarks": len(bookmark_names),
        "ref_fields": len(ref_names),
        "ref_targets_missing": missing,
        "visible_broken_reference_parts": sorted(set(broken_word_refs)),
    }


def audit_crossrefs(document: Any, source: Path) -> dict[str, Any]:
    targets: list[Target] = []
    mentions: list[Mention] = []
    checks = 0

    def scan(paragraph: Paragraph, location: str, source_kind: str) -> None:
        nonlocal checks
        text = paragraph.text.strip()
        if not text:
            return
        for match in LABEL_RE.finditer(text):
            checks += 1
            kind = match.group("kind")
            chapter, sequence = int(match.group("chapter")), int(match.group("seq"))
            item = (kind, _label(kind, chapter, sequence), chapter, sequence, location, source_kind)
            if _is_caption(paragraph, text, match):
                targets.append(Target(*item, "caption"))
            else:
                mentions.append(Mention(*item))
        for match in EQUATION_RE.finditer(text):
            checks += 1
            chapter, sequence = int(match.group("chapter")), int(match.group("seq"))
            item = ("公式", _label("", chapter, sequence), chapter, sequence, location, source_kind)
            if _is_equation_target(paragraph, text, match):
                targets.append(Target(*item, "equation"))
            else:
                mentions.append(Mention(*item))

    table_no = 0
    paragraph_no = 0
    in_references = False
    for block in _blocks(document):
        if isinstance(block, Paragraph):
            paragraph_no += 1
            text = block.text.strip()
            if re.sub(r"\s+", "", text) == "参考文献":
                in_references = True
            elif in_references and re.sub(r"\s+", "", text) in {"致谢", "附录"}:
                in_references = False
            if not in_references:
                scan(block, f"段落 {paragraph_no}", "body")
        else:
            table_no += 1
            for paragraph, cell_location in _paragraphs_in_table(block):
                scan(paragraph, f"表格 {table_no} {cell_location}", "table_cell")

    target_map: dict[tuple[str, int, int], list[Target]] = defaultdict(list)
    mention_map: dict[tuple[str, int, int], list[Mention]] = defaultdict(list)
    for item in targets:
        target_map[(item.kind, item.chapter, item.sequence)].append(item)
    for item in mentions:
        mention_map[(item.kind, item.chapter, item.sequence)].append(item)

    findings: list[dict[str, Any]] = []

    def add(code: str, severity: str, message: str, location: str, expected: Any, actual: Any) -> None:
        findings.append(
            {
                "code": code,
                "severity": severity,
                "category": "图表公式交叉引用",
                "message": message,
                "location": location,
                "expected": expected,
                "actual": actual,
                "fixability": "review",
            }
        )

    for key, items in sorted(target_map.items()):
        if len(items) > 1:
            add(
                "XREF-TARGET-DUPLICATE",
                "major",
                f"{items[0].label} 存在重复目标。",
                "；".join(item.location for item in items),
                "目标编号唯一",
                len(items),
            )
        if key not in mention_map:
            if items[0].kind == "公式":
                # 模板只要求分章编号和位置，未要求每个公式都按号回引。
                add("XREF-EQUATION-CONTEXT", "advisory",
                    f"{items[0].label} 未找到显式式号引用，请核对上下文是否已引出或解释。",
                    items[0].location, "查看公式前后文", 0)
                continue
            add(
                "XREF-TARGET-UNMENTIONED",
                "minor",
                f"{items[0].label} 存在，但正文未识别到对应提及。",
                items[0].location,
                "至少一处正文交叉引用",
                0,
            )
    for key, items in sorted(mention_map.items()):
        if key not in target_map:
            add(
                "XREF-MENTION-MISSING-TARGET",
                "major",
                f"正文提及 {items[0].label}，但未找到对应目标。",
                items[0].location,
                "存在对应图题、表题或公式编号",
                None,
            )

    for kind in ("图", "表", "公式"):
        by_chapter: dict[int, list[int]] = defaultdict(list)
        for item in targets:
            if item.kind == kind:
                by_chapter[item.chapter].append(item.sequence)
        for chapter, values in sorted(by_chapter.items()):
            unique = sorted(set(values))
            if not unique:
                continue
            expected = list(range(1, unique[-1] + 1))
            missing = sorted(set(expected) - set(unique))
            if missing:
                add(
                    "XREF-TARGET-NUMBER-GAP",
                    "minor",
                    f"第 {chapter} 章{kind}编号存在跳号。",
                    f"第 {chapter} 章",
                    expected,
                    unique,
                )

    field_stats = _field_inventory(source)
    if field_stats["ref_targets_missing"]:
        add(
            "XREF-WORD-REF-MISSING-BOOKMARK",
            "blocker",
            "Word REF/PAGEREF 域引用了不存在的书签。",
            "DOCX 域",
            "所有 REF/PAGEREF 均能解析",
            field_stats["ref_targets_missing"],
        )
    if field_stats["visible_broken_reference_parts"]:
        add(
            "XREF-WORD-VISIBLE-ERROR",
            "blocker",
            "文档中存在可见的“未找到引用源”错误。",
            "DOCX 域结果",
            "无引用错误",
            field_stats["visible_broken_reference_parts"],
        )

    counts = Counter(item.kind for item in targets)
    mention_counts = Counter(item.kind for item in mentions)
    stats = {
        "targets_by_kind": dict(counts),
        "mentions_by_kind": dict(mention_counts),
        "targets": [asdict(item) for item in targets],
        "mentions": [asdict(item) for item in mentions],
        "word_fields": field_stats,
        "closure": {
            "unmentioned_targets": sum(1 for key in target_map if key not in mention_map),
            "missing_targets": sum(1 for key in mention_map if key not in target_map),
            "duplicate_targets": sum(1 for items in target_map.values() if len(items) > 1),
        },
    }
    return {"checks": checks + len(target_map) + len(mention_map), "findings": findings, "stats": stats}
