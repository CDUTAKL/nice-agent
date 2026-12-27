"""Citation-to-reference closure and conservative GB/T 7714-2015 checks."""

from __future__ import annotations

import html
import re
import zipfile
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Iterable

from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from field_parser import parse_fields
from crossref_audit import caption_kind

# 卷后允许省略期号，页码范围和带字母的文章编号均可作为定位信息。
# 仅查文献主体，避免把 DOI、网址或时间戳当成卷页。
def has_journal_locator(text: str) -> bool:
    core = re.split(r"(?i)\bdoi\s*[:：]|https?://", text, maxsplit=1)[0]
    return bool(re.search(
        r"(?<![\d.])\d{1,4}\s*(?:[（(]\s*[A-Za-z]?\d+\s*[）)])?\s*[:：]\s*"
        r"(?:[A-Za-z]{0,8}\d+[A-Za-z]?)(?:\s*[-–—]\s*[A-Za-z]?\d+)?(?=\s|[.,，。;；\[]|$)", core))



FULLWIDTH_DIGITS = str.maketrans("０１２３４５６７８９", "0123456789")
CIRCLED_VALUES = {
    **{chr(0x2460 + index): index + 1 for index in range(20)},
    **{chr(0x3251 + index): index + 21 for index in range(15)},
    **{chr(0x32B1 + index): index + 36 for index in range(15)},
}
CIRCLED_CLASS = "\u2460-\u2473\u3251-\u325f\u32b1-\u32bf"
CIRCLED_CLUSTER_RE = re.compile(
    rf"[{CIRCLED_CLASS}](?:\s*[-–—－~～]\s*[{CIRCLED_CLASS}])?"
    rf"(?:\s*[,，、;；]\s*[{CIRCLED_CLASS}]"
    rf"(?:\s*[-–—－~～]\s*[{CIRCLED_CLASS}])?)*"
)
BACK_HEADINGS = {
    "结论",
    "致谢",
    "在读期间发表的学术论文与研究成果",
    "附录",
}


@dataclass
class ReferenceEntry:
    location: str
    raw: str
    system: str
    number: int | None
    authors: str | None
    author_key: str | None
    year: str | None
    title: str | None
    type_marker: str | None
    doi: str | None
    url: str | None


@dataclass
class CitationOccurrence:
    system: str
    raw: str
    keys: list[Any]
    location: str
    source_kind: str
    position: str


def compact(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def one_line(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def short(text: str, limit: int = 42) -> str:
    value = one_line(text)
    return value if len(value) <= limit else value[: limit - 1] + "…"


def canonical_author(value: str | None) -> str | None:
    if not value:
        return None
    text = re.sub(r"(主编|编著|等|et\s+al\.?)", "", value, flags=re.I).strip()
    first = re.split(r"[,，;；]", text)[0].strip()
    if re.search(r"[\u3400-\u9fff]", first):
        return re.sub(r"[^\u3400-\u9fff]", "", first) or None
    token = re.split(r"\s+", first)[0]
    key = re.sub(r"[^A-Za-z'-]", "", token).casefold()
    return key or None


def canonical_title(value: str | None) -> str | None:
    if not value:
        return None
    key = re.sub(r"[^0-9A-Za-z\u3400-\u9fff]", "", value).casefold()
    return key or None


def iter_block_items(document: Any) -> Iterable[Paragraph | Table]:
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def style_chain(style: Any) -> Iterable[Any]:
    seen: set[int] = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        yield style
        style = style.base_style


def run_superscript(run: Any) -> bool | None:
    rpr = run._r.rPr
    if rpr is not None:
        value = rpr.find(qn("w:vertAlign"))
        if value is not None:
            return value.get(qn("w:val")) == "superscript"
    for style in style_chain(run.style):
        rpr = style._element.rPr
        if rpr is None:
            continue
        value = rpr.find(qn("w:vertAlign"))
        if value is not None:
            return value.get(qn("w:val")) == "superscript"
    return None


def _visible_runs(paragraph: Paragraph) -> list[Any]:
    # paragraph.runs 在某些版本里不含超链接中的文字，直接用它定位会偏移。
    if not hasattr(paragraph, "iter_inner_content"):
        return paragraph.runs
    return [
        run for chunk in paragraph.iter_inner_content()
        for run in (chunk.runs if hasattr(chunk, "runs") else [chunk])
    ]


def _citation_field_ranges(paragraph: Paragraph) -> list[tuple[int, int]]:
    """按结果在本段中的实际坐标保护 Word、Zotero 或 EndNote 的真引文。"""
    if paragraph._p.find(".//" + qn("w:fldChar")) is None:
        return []
    cursor = 0
    instructions: list[list[str]] = []
    starts: list[int | None] = []
    ranges = []
    for run in _visible_runs(paragraph):
        for elem in run._r:
            if elem.tag == qn("w:instrText") and instructions:
                instructions[-1].append(elem.text or "")
            elif elem.tag == qn("w:fldChar"):
                mark = elem.get(qn("w:fldCharType"))
                if mark == "begin":
                    instructions.append([])
                    starts.append(None)
                elif mark == "separate" and instructions:
                    if re.search(r"\b(?:CITATION|CSL_CITATION|EN\.CITE)\b",
                                 "".join(instructions[-1]), re.I):
                        starts[-1] = cursor
                elif mark == "end" and instructions:
                    instructions.pop()
                    start = starts.pop()
                    if start is not None:
                        ranges.append((start, cursor))
        cursor += len(run.text)
    return ranges if cursor == len(paragraph.text) else []


_DATA_PREFIX = re.compile(
    r"(?:张量|大小|维度|尺寸|形状|向量|矩阵|数组|索引|下标|窗口(?:长度|宽度)?|序列|区间|范围|"
    r"取值|定义域|值域|置信区间|坐标|取值域|\b(?:shape|dimensions?|tensor|matrix|"
    r"vector|interval|range|window|bounds|indices|array|size|domain))"
    r"\s*(?:为|是|取|在|从|设为|设置为|表示为|\bis|\bof)?\s*[:：]?\s*$", re.I
)
_CITATION_PREFIX = re.compile(r"(?:文献|引用|引文|参考|\brefs?\.?|\breferences?)\s*[:：]?\s*$", re.I)


def _exclude_reason(
    text: str, match: re.Match[str], position: str, fields: list[tuple[int, int]],
) -> str | None:
    """仅使用紧邻候选的语境。相同段内的数学量和引文必须分别处理。"""
    prefix = text[max(0, match.start() - 48):match.start()]
    if _CITATION_PREFIX.search(prefix) or any(
        start <= match.start() and match.end() <= end for start, end in fields
    ):
        return None
    circled = match.group()[0] in CIRCLED_VALUES
    if circled and re.search(r"(?:步骤|工序|序号|编号)\s*[:：]?\s*$", prefix):
        return "明确标作步骤或编号的圈号"
    if position in {"superscript", "mixed"}:
        return None
    if circled:
        return "普通圈号，未识别到上标、引文域或引用提示词"
    raw = match.group().translate(FULLWIDTH_DIGITS)
    sequence = bool(re.search("[,，、;；]", raw))
    # 数据区间含零很常见。若为明确的文献 [0,1]，仍交给原有解析器提示错误。
    if sequence and re.search(r"(?<!\d)0(?!\d)", raw):
        return "含零的数值序列"
    if re.search(r"[=＝∈∉⊆⊂≈≔≤≥]\s*$", prefix):
        return "数学表达式右侧"
    if _DATA_PREFIX.search(prefix) and (sequence or re.search(r"[-–—－]", raw)):
        return "区间或张量等数值语境"
    if re.search(r"(?:索引|下标)\s*[:：]?\s*$", prefix):
        return "明确标作索引或下标"
    if re.search(r"(?<![A-Za-z0-9_])[A-Za-z]$", prefix) and (
        sequence or re.match(r"\s*[=＝≈≤≥]", text[match.end():])
    ):
        return "单字母变量的下标"
    return None


def citation_position(paragraph: Paragraph, start: int, end: int) -> str:
    cursor = 0
    states: list[bool | None] = []
    runs = _visible_runs(paragraph)
    reconstructed = "".join(run.text for run in runs)
    if reconstructed != paragraph.text:
        return "unknown"
    for run in runs:
        run_start = cursor
        run_end = cursor + len(run.text)
        cursor = run_end
        if run_end <= start or run_start >= end:
            continue
        if run.text.strip():
            states.append(run_superscript(run))
    if not states or all(value is None for value in states):
        return "plain_or_inherited"
    known = [value for value in states if value is not None]
    if known and all(known) and len(known) == len(states):
        return "superscript"
    if known and any(known):
        return "mixed"
    return "plain"


def expand_numeric_cluster(inner: str, rules: dict[str, Any]) -> tuple[list[int], list[str]]:
    normalized = inner.translate(FULLWIDTH_DIGITS)
    pieces = re.split(r"[,，、;；]", normalized)
    numbers: list[int] = []
    errors: list[str] = []
    for piece in pieces:
        token = piece.strip()
        if not token:
            continue
        range_match = re.fullmatch(r"(\d+)\s*[-–—－]\s*(\d+)", token)
        if range_match:
            start, end = map(int, range_match.groups())
            if (
                start < 1
                or end < start
                or end > rules["max_reference_number"]
                or end - start + 1 > rules["max_range_span"]
            ):
                errors.append(token)
                continue
            numbers.extend(range(start, end + 1))
            continue
        if token.isdigit():
            number = int(token)
            if 1 <= number <= rules["max_reference_number"]:
                numbers.append(number)
            else:
                errors.append(token)
            continue
        errors.append(token)
    return numbers, errors


def expand_circled_cluster(value: str) -> tuple[list[int], list[str]]:
    numbers: list[int] = []
    errors: list[str] = []
    for token in re.split(r"[,，、;；]", value):
        token = token.strip()
        if not token:
            continue
        parts = re.split(r"\s*[-–—－~～]\s*", token)
        if len(parts) == 1 and parts[0] in CIRCLED_VALUES:
            numbers.append(CIRCLED_VALUES[parts[0]])
        elif (
            len(parts) == 2
            and parts[0] in CIRCLED_VALUES
            and parts[1] in CIRCLED_VALUES
            and CIRCLED_VALUES[parts[1]] >= CIRCLED_VALUES[parts[0]]
        ):
            numbers.extend(
                range(CIRCLED_VALUES[parts[0]], CIRCLED_VALUES[parts[1]] + 1)
            )
        else:
            errors.append(token)
    return numbers, errors


def reference_section(
    document: Any, rules: dict[str, Any]
) -> tuple[list[tuple[int, Paragraph, str]], list[str], bool]:
    list_rules = rules["reference_list"]
    in_references = False
    current_system: str | None = None
    explicit_markers: list[str] = []
    raw_entries: list[tuple[int, Paragraph, str]] = []
    unparsed: list[str] = []

    author_marker = compact(list_rules["example_author_year_marker"])
    numeric_marker = compact(list_rules["example_numeric_marker"])
    stop_headings = {compact(value) for value in list_rules["stop_headings"]}

    for index, paragraph in enumerate(document.paragraphs, start=1):
        text = paragraph.text.strip()
        value = compact(text)
        if not in_references:
            if value == compact(list_rules["heading"]):
                in_references = True
            continue
        if value in stop_headings:
            break
        if not text:
            continue
        if author_marker in value:
            current_system = "author_year"
            explicit_markers.append(current_system)
            continue
        if numeric_marker in value:
            current_system = "numeric"
            explicit_markers.append(current_system)
            continue
        numeric_match = re.match(list_rules["numeric_entry_pattern"], text)
        inferred = "numeric" if numeric_match else None
        if inferred is None and re.search(r"(?:18|19|20)\d{2}", text):
            inferred = "author_year"
        system = current_system or inferred
        if system:
            raw_entries.append((index, paragraph, system))
        else:
            unparsed.append(f"段落 {index}「{short(text)}」")

    template_examples = {"numeric", "author_year"}.issubset(set(explicit_markers))
    return raw_entries, unparsed, template_examples


def parse_reference(
    index: int,
    paragraph: Paragraph,
    system: str,
    rules: dict[str, Any],
) -> ReferenceEntry:
    text = one_line(paragraph.text)
    body = text
    number = None
    numeric_match = re.match(rules["reference_list"]["numeric_entry_pattern"], text)
    if numeric_match:
        number = int(numeric_match.group(1))
        body = numeric_match.group(2).strip()

    type_match = re.search(rules["gbt7714"]["type_pattern"], body, re.I)
    type_marker = type_match.group(1).upper() if type_match else None
    year_match = re.search(rules["gbt7714"]["year_pattern"], body)
    year = None
    if year_match:
        raw_year = year_match.group(0)
        year = raw_year if re.fullmatch(r"\d{4}[a-z]", raw_year, re.I) else raw_year[:4]

    authors = None
    title = None
    if system == "author_year" and year_match:
        authors = body[: year_match.start()].rstrip(" ,，.")
        title_start = year_match.end()
        title_part = body[title_start:].lstrip(" ,，.")
        if type_match:
            absolute_type_start = type_match.start()
            title_absolute_start = len(body) - len(title_part)
            title = body[title_absolute_start:absolute_type_start].strip(" .")
    else:
        first_period = body.find(".")
        if first_period > 0:
            authors = body[:first_period].strip()
            if type_match and type_match.start() > first_period:
                title = body[first_period + 1 : type_match.start()].strip()

    doi_match = re.search(rules["gbt7714"]["doi_pattern"], body, re.I)
    url_match = re.search(rules["gbt7714"]["url_pattern"], body, re.I)
    return ReferenceEntry(
        location=f"参考文献段落 {index}",
        raw=text,
        system=system,
        number=number,
        authors=authors or None,
        author_key=canonical_author(authors),
        year=year,
        title=title or None,
        type_marker=type_marker,
        doi=doi_match.group(0) if doi_match else None,
        url=url_match.group(0).rstrip(".,") if url_match else None,
    )


def extract_field_systems(source: Path) -> dict[str, int]:
    return parse_fields(source)["field_counts"]


def footnote_texts(source: Path) -> list[tuple[str, str]]:
    output: list[tuple[str, str]] = []
    with zipfile.ZipFile(source) as archive:
        if "word/footnotes.xml" not in archive.namelist():
            return output
        data = archive.read("word/footnotes.xml").decode("utf-8", errors="ignore")
    for match in re.finditer(
        r'<w:footnote[^>]+w:id="([^"]+)"[^>]*>(.*?)</w:footnote>', data, re.S
    ):
        footnote_id, xml = match.groups()
        if footnote_id in {"-1", "0"}:
            continue
        texts = re.findall(r"<w:t[^>]*>(.*?)</w:t>", xml, re.S)
        value = html.unescape("".join(texts)).strip()
        if value:
            output.append((footnote_id, value))
    return output


def author_year_candidates(text: str, year_pattern: str) -> list[tuple[str, str, str]]:
    candidates: list[tuple[str, str, str]] = []
    seen: set[tuple[str, str, str]] = set()
    parenthetical = re.compile(r"[（(]([^()（）]{1,120})[）)]")
    pair = re.compile(
        rf"([A-Z][A-Za-z' -]*(?:et\s+al\.?)?|[\u3400-\u9fff]{{2,12}}(?:等)?)"
        rf"\s*[,，]\s*({year_pattern})",
        re.I,
    )
    for group in parenthetical.finditer(text):
        for match in pair.finditer(group.group(1)):
            author = one_line(match.group(1)).strip(" ;；")
            year = match.group(2)
            raw = match.group(0)
            key = (author, year, raw)
            if key not in seen:
                seen.add(key)
                candidates.append(key)

    narrative = re.compile(
        rf"([A-Z][A-Za-z'-]+(?:\s+et\s+al\.?)?|[\u3400-\u9fff]{{2,8}}(?:等)?)"
        rf"\s*[（(]\s*({year_pattern})\s*[）)]",
        re.I,
    )
    for match in narrative.finditer(text):
        author, year = match.group(1), match.group(2)
        raw = match.group(0)
        key = (author, year, raw)
        if key not in seen:
            seen.add(key)
            candidates.append(key)
    return candidates


def audit_citations(
    document: Any,
    source: Path,
    rules: dict[str, Any],
) -> dict[str, Any]:
    findings: list[dict[str, Any]] = []
    checks = 0
    severity = rules["severity"]

    def add(
        code: str,
        level: str,
        message: str,
        location: str,
        expected: Any = None,
        actual: Any = None,
        fixability: str = "review",
    ) -> None:
        findings.append(
            {
                "code": code,
                "severity": level,
                "category": "引用与参考文献",
                "message": message,
                "location": location,
                "expected": expected,
                "actual": actual,
                "fixability": fixability,
            }
        )

    def check(
        ok: bool,
        code: str,
        level: str,
        message: str,
        location: str,
        expected: Any,
        actual: Any,
        fixability: str = "review",
    ) -> None:
        nonlocal checks
        checks += 1
        if not ok:
            add(code, level, message, location, expected, actual, fixability)

    raw_entries, unparsed, template_examples = reference_section(document, rules)
    references = [
        parse_reference(index, paragraph, system, rules)
        for index, paragraph, system in raw_entries
    ]
    if not references:
        add(
            "REF-LIST-EMPTY",
            "blocker",
            "未识别到参考文献条目。",
            "参考文献",
            "至少 1 条",
            0,
            "manual",
        )
    if unparsed:
        add(
            "REF-UNPARSED",
            severity["unparsed_entry"],
            "参考文献区域存在无法解析为文献条目的段落。",
            "参考文献",
            "每段对应一条可识别文献",
            unparsed,
        )

    list_systems = sorted({entry.system for entry in references})
    if len(list_systems) > 1:
        add(
            "REF-MIXED-SYSTEM",
            "advisory" if template_examples else severity["mixed_system"],
            "参考文献列表同时使用顺序编码制和著者—出版年制。"
            + ("模板中为两组示例。" if template_examples else "正式论文必须统一。"),
            "参考文献",
            "单一制式",
            list_systems,
            "manual",
        )

    numeric_refs = [entry for entry in references if entry.system == "numeric"]
    author_refs = [entry for entry in references if entry.system == "author_year"]
    numeric_map: dict[int, ReferenceEntry] = {}
    number_counts: Counter[int] = Counter(
        entry.number for entry in numeric_refs if entry.number is not None
    )
    duplicates = sorted(number for number, count in number_counts.items() if count > 1)
    if duplicates:
        add(
            "REF-NUMBER-DUPLICATE",
            severity["duplicate_reference"],
            "参考文献列表存在重复编号。",
            "参考文献",
            "编号唯一",
            duplicates,
        )
    for entry in numeric_refs:
        if entry.number is not None and entry.number not in numeric_map:
            numeric_map[entry.number] = entry
    if numeric_map:
        actual_numbers = sorted(numeric_map)
        expected_numbers = list(range(1, actual_numbers[-1] + 1))
        check(
            actual_numbers == expected_numbers,
            "REF-NUMBER-GAP",
            severity["number_gap"],
            "顺序编码制参考文献编号存在跳号或未从 1 开始。",
            "参考文献",
            expected_numbers,
            actual_numbers,
        )

    author_map: dict[tuple[str, str], list[ReferenceEntry]] = defaultdict(list)
    for entry in author_refs:
        if entry.author_key and entry.year:
            author_map[(entry.author_key, entry.year.casefold())].append(entry)

    title_map: dict[str, list[ReferenceEntry]] = defaultdict(list)
    doi_map: dict[str, list[ReferenceEntry]] = defaultdict(list)
    for entry in references:
        title_key = canonical_title(entry.title)
        if title_key:
            title_map[title_key].append(entry)
        if entry.doi:
            doi_map[entry.doi.casefold()].append(entry)
    duplicate_entries = []
    for key, entries in title_map.items():
        if len(entries) > 1 and len(key) >= 8:
            duplicate_entries.append([entry.location for entry in entries])
    for key, entries in doi_map.items():
        if len(entries) > 1:
            duplicate_entries.append([entry.location for entry in entries])
    if duplicate_entries:
        add(
            "REF-ENTRY-DUPLICATE",
            severity["duplicate_reference"],
            "检测到题名或 DOI 重复的参考文献条目。",
            "参考文献",
            "条目唯一",
            duplicate_entries,
        )

    type_pattern = re.compile(rules["gbt7714"]["type_pattern"], re.I)
    allowed_types = {value.upper() for value in rules["gbt7714"]["allowed_types"]}
    for entry in references:
        location = entry.location
        check(
            bool(entry.authors),
            "REF-FIELD-AUTHOR",
            severity["field_missing"],
            "参考文献缺少或无法解析主要责任者。",
            location,
            "作者/机构作者",
            entry.authors,
        )
        check(
            bool(entry.title),
            "REF-FIELD-TITLE",
            severity["field_missing"],
            "参考文献缺少或无法解析题名。",
            location,
            "题名",
            entry.title,
        )
        check(
            bool(entry.year),
            "REF-FIELD-YEAR",
            severity["field_missing"],
            "参考文献缺少年份。",
            location,
            "出版年",
            entry.year,
        )
        check(
            bool(entry.type_marker),
            "REF-FIELD-TYPE",
            severity["field_missing"],
            "参考文献缺少文献类型标识。",
            location,
            sorted(allowed_types),
            entry.type_marker,
        )
        if entry.type_marker:
            check(
                entry.type_marker in allowed_types,
                "REF-TYPE-UNKNOWN",
                severity["field_missing"],
                "文献类型标识不在已配置的 GB/T 7714—2015 类型集合中。",
                location,
                sorted(allowed_types),
                entry.type_marker,
            )

        raw = entry.raw
        marker_match = type_pattern.search(raw)
        after_marker = raw[marker_match.end() :] if marker_match else ""
        base_type = entry.type_marker.split("/")[0] if entry.type_marker else None
        if base_type == "J":
            check(
                has_journal_locator(after_marker),
                "REF-JOURNAL-VOLUME-PAGES",
                severity["field_missing"],
                "未识别期刊卷页或文章编号，请核查原刊著录。",
                location,
                "卷（如有期号则列期号）及页码或文章编号",
                after_marker,
            )
        elif base_type == "M" and "//" not in raw:
            check(
                bool(re.search(r"[^.,，。]+:\s*[^.,，。]+", after_marker)),
                "REF-MONOGRAPH-PUBLICATION",
                severity["field_missing"],
                "专著缺少可识别的出版地和出版社。",
                location,
                "出版地: 出版社",
                after_marker,
            )
        elif base_type == "D":
            check(
                bool(re.search(r"[^.,，。]+:\s*[^.,，。]+", after_marker)),
                "REF-THESIS-INSTITUTION",
                severity["field_missing"],
                "学位论文缺少可识别的保存地和学位授予单位。",
                location,
                "保存地: 单位",
                after_marker,
            )
        elif entry.type_marker == "N":
            check(
                bool(re.search(r"\d{4}-\d{2}-\d{2}\s*\(\s*\d+\s*\)", raw)),
                "REF-NEWSPAPER-DATE-PAGE",
                severity["field_missing"],
                "报纸文献缺少完整日期或版次。",
                location,
                "YYYY-MM-DD(版次)",
                raw,
            )
        elif base_type == "P":
            check(
                bool(re.search(r"\b[A-Z]?\d[\d.]{4,}\b", raw, re.I)),
                "REF-PATENT-NUMBER",
                severity["field_missing"],
                "专利文献缺少可识别的专利号。",
                location,
                "专利号",
                raw,
            )

        if entry.type_marker and entry.type_marker.endswith(
            rules["gbt7714"]["online_suffix"]
        ):
            valid_url = bool(
                entry.url
                and re.match(r"^https?://[^/\s.]+\.[^\s]+$", entry.url, re.I)
            )
            check(
                valid_url,
                "REF-ONLINE-URL",
                severity["field_missing"],
                "在线文献缺少完整、连续且可识别的 URL。",
                location,
                "URL",
                entry.url,
            )
            check(
                bool(re.search(rules["gbt7714"]["access_date_pattern"], raw)),
                "REF-ONLINE-ACCESS-DATE",
                severity["field_missing"],
                "在线文献缺少访问日期。",
                location,
                "[YYYY-MM-DD]",
                raw,
            )

        if re.search(r"\bdoi\b|10\.\d{3,}", raw, re.I):
            check(
                bool(entry.doi),
                "REF-DOI-FORMAT",
                severity["field_missing"],
                "DOI 存在但基本语法无法识别。",
                location,
                "10.xxxx/...",
                raw,
            )

        if re.search(r"[\u3400-\u9fff]", raw) and re.search(r"[，。；：]", raw):
            add(
                "REF-PUNCTUATION",
                "minor",
                "参考文献使用了全角著录标点，需与所选 GB/T 样式统一。",
                location,
                "统一的著录标点",
                sorted(set(re.findall(r"[，。；：]", raw))),
                "safe",
            )

        author_text = entry.authors or ""
        separators = re.findall(r"[,，]", author_text)
        if len(separators) >= 3 and not re.search(r"\b等\b|et\s+al\.?", author_text, re.I):
            add(
                "REF-AUTHOR-TRUNCATION",
                "minor",
                "作者超过 3 人但未检测到“等”或“et al.”。",
                location,
                "前三名作者后使用等/et al.",
                author_text,
            )
        if not re.search(r"[\u3400-\u9fff]", author_text) and re.search(
            r"\band\b", author_text, re.I
        ):
            add(
                "REF-AUTHOR-ENGLISH-STYLE",
                "minor",
                "英文作者列表使用 and，需核对是否符合统一的 GB/T 作者格式。",
                location,
                "姓和首字母格式统一",
                author_text,
            )

    numeric_pattern = re.compile(rules["numeric"]["cluster_pattern"])
    year_pattern = rules["author_year"]["year_pattern"]
    occurrences: list[CitationOccurrence] = []
    cluster_errors: list[dict[str, Any]] = []
    duplicate_clusters: list[dict[str, Any]] = []

    exclusions: list[dict[str, str]] = []

    def scan_paragraph(paragraph: Paragraph, location: str, source_kind: str) -> None:
        text = paragraph.text
        # 方括号和圈码按实际出现次序合并，避免同段混排时凭空产生首引顺序异常。
        candidates = list(numeric_pattern.finditer(text)) + list(CIRCLED_CLUSTER_RE.finditer(text))
        fields = _citation_field_ranges(paragraph) if candidates else []
        for match in sorted(candidates, key=lambda m: m.start()):
            position = citation_position(paragraph, match.start(), match.end())
            reason = _exclude_reason(text, match, position, fields)
            if reason:
                exclusions.append({"location": location, "raw": match.group(), "reason": reason})
                continue
            if match.re is CIRCLED_CLUSTER_RE:
                numbers, errors = expand_circled_cluster(match.group())
            else:
                numbers, errors = expand_numeric_cluster(match.group(1), rules["numeric"])
            if not numbers:
                continue
            occurrences.append(
                CitationOccurrence("numeric", match.group(), numbers, location, source_kind, position)
            )
            if errors:
                cluster_errors.append(
                    {"location": location, "raw": match.group(), "tokens": errors}
                )
            if len(numbers) != len(set(numbers)):
                duplicate_clusters.append(
                    {"location": location, "raw": match.group(), "numbers": numbers}
                )
        for author, year, raw in author_year_candidates(text, year_pattern):
            author_key = canonical_author(author)
            if not author_key:
                continue
            occurrences.append(
                CitationOccurrence(
                    "author_year",
                    raw,
                    [[author_key, year.casefold()]],
                    location,
                    source_kind,
                    "not_applicable",
                )
            )

    in_references = False
    stop_headings = {compact(value) for value in rules["reference_list"]["stop_headings"]}
    table_counter = 0
    for block in iter_block_items(document):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            value = compact(text)
            if value == compact(rules["reference_list"]["heading"]):
                in_references = True
                continue
            if in_references and value in stop_headings:
                in_references = False
            if in_references or not text:
                continue
            source_kind = {"图": "figure_caption", "表": "table_caption"}.get(
                caption_kind(block, text), "body"
            )
            scan_paragraph(
                block,
                f"正文「{short(text)}」",
                source_kind,
            )
        else:
            table_counter += 1
            if in_references:
                continue
            seen_cells: set[Any] = set()
            for row_index, row in enumerate(block.rows, start=1):
                for column_index, cell in enumerate(row.cells, start=1):
                    if cell._tc in seen_cells:
                        continue
                    seen_cells.add(cell._tc)
                    for paragraph in cell.paragraphs:
                        if paragraph.text.strip():
                            scan_paragraph(
                                paragraph,
                                f"表格 {table_counter} 第{row_index}行第{column_index}列",
                                "table",
                            )

    for footnote_id, text in footnote_texts(source):
        for match in numeric_pattern.finditer(text):
            reason = _exclude_reason(text, match, "unknown", [])
            if reason:
                exclusions.append({"location": f"脚注 {footnote_id}", "raw": match.group(), "reason": reason})
                continue
            numbers, errors = expand_numeric_cluster(match.group(1), rules["numeric"])
            if numbers:
                occurrences.append(
                    CitationOccurrence(
                        "numeric",
                        match.group(0),
                        numbers,
                        f"脚注 {footnote_id}",
                        "footnote",
                        "unknown",
                    )
                )
            if errors:
                cluster_errors.append(
                    {
                        "location": f"脚注 {footnote_id}",
                        "raw": match.group(0),
                        "tokens": errors,
                    }
                )
        for author, year, raw in author_year_candidates(text, year_pattern):
            author_key = canonical_author(author)
            if author_key:
                occurrences.append(
                    CitationOccurrence(
                        "author_year",
                        raw,
                        [[author_key, year.casefold()]],
                        f"脚注 {footnote_id}",
                        "footnote",
                        "not_applicable",
                    )
                )

    if cluster_errors:
        add(
            "CIT-CLUSTER-PARSE",
            "minor",
            "部分组合引用或范围引用无法完整解析。",
            "正文/图表/脚注",
            "如 [1-3]、[1,3,5]",
            cluster_errors,
        )
    if duplicate_clusters:
        add(
            "CIT-CLUSTER-DUPLICATE",
            "minor",
            "同一引用标记内存在重复编号。",
            "正文/图表/脚注",
            "编号不重复",
            duplicate_clusters,
            "safe",
        )
    wrong_circled_dashes = [
        item
        for item in occurrences
        if item.system == "numeric"
        and "-" in item.raw
        and any(char in CIRCLED_VALUES for char in item.raw)
    ]
    for item in wrong_circled_dashes:
        add(
            "CIT-RANGE-WRONG-HYPHEN",
            "advisory",
            "项目排版建议：圈码范围可使用半字线，是否调整需结合实际版面。",
            item.location,
            "①–③（U+2013）",
            item.raw + "（U+002D）",
            "review",
        )

    occurrence_systems = sorted({item.system for item in occurrences})
    if len(occurrence_systems) > 1:
        add(
            "CIT-MIXED-SYSTEM",
            severity["mixed_system"],
            "正文同时出现顺序编码引用和著者—出版年引用。",
            "正文/图表/脚注",
            "单一引用制式",
            occurrence_systems,
        )

    numeric_occurrences = [item for item in occurrences if item.system == "numeric"]
    author_occurrences = [item for item in occurrences if item.system == "author_year"]
    cited_numbers: set[int] = set()
    first_seen: list[int] = []
    seen_numbers: set[int] = set()
    for occurrence in numeric_occurrences:
        for number in occurrence.keys:
            cited_numbers.add(number)
            if number not in seen_numbers:
                seen_numbers.add(number)
                first_seen.append(number)
    missing_numbers = sorted(cited_numbers - set(numeric_map))
    if missing_numbers:
        add(
            "CIT-MISSING-REFERENCE",
            severity["missing_reference"],
            "正文引用编号在参考文献列表中不存在。",
            "正文/图表/脚注",
            "每个引用编号均有列表条目",
            missing_numbers,
        )
    if first_seen:
        expected_first = list(
            range(rules["numeric"]["first_citation_starts_at"], len(first_seen) + 1)
        )
        check(
            first_seen == expected_first,
            "CIT-FIRST-ORDER",
            "major",
            "顺序编码引用的首次出现次序不是 1、2、3……。",
            "全文首次引用顺序",
            expected_first,
            first_seen,
        )

    position_issues = [
        {
            "location": item.location,
            "raw": item.raw,
            "position": item.position,
            "source": item.source_kind,
        }
        for item in numeric_occurrences
        if item.source_kind != "footnote"
        and item.position != rules["numeric"]["citation_position"]
    ]
    if position_issues:
        add(
            "CIT-POSITION",
            "advisory",
            "数字引用未全部以上标呈现或格式无法确定，请按所选引文样式复核。",
            "正文/图表/表格",
            rules["numeric"]["citation_position"],
            position_issues,
            "review",
        )

    cited_author_keys: set[tuple[str, str]] = set()
    missing_author_keys: list[list[str]] = []
    for occurrence in author_occurrences:
        for key_value in occurrence.keys:
            key = (key_value[0], key_value[1])
            cited_author_keys.add(key)
            if key not in author_map:
                missing_author_keys.append([key[0], key[1], occurrence.location])
    if missing_author_keys:
        add(
            "CIT-AUTHOR-YEAR-MISSING",
            severity["missing_reference"],
            "著者—出版年引用无法在参考文献列表中匹配。",
            "正文/图表/脚注",
            "作者和年份均匹配",
            missing_author_keys,
        )

    unused_numeric = sorted(set(numeric_map) - cited_numbers)
    unused_author = [
        [key[0], key[1], entries[0].location]
        for key, entries in author_map.items()
        if key not in cited_author_keys
    ]
    if references and not occurrences:
        add(
            "REF-NO-CITATIONS",
            "advisory" if template_examples else "major",
            "参考文献列表存在，但正文、图表和脚注中未识别到引用。"
            + ("模板示例模式下仅作提示。" if template_examples else ""),
            "全文",
            "至少一处正文引用",
            0,
        )
    else:
        if unused_numeric:
            add(
                "REF-UNUSED-NUMERIC",
                "advisory" if template_examples else severity["unused_reference"],
                "顺序编码制列表中存在未被正文、图表或脚注引用的条目。",
                "参考文献",
                "每条均被引用",
                unused_numeric,
            )
        if unused_author:
            add(
                "REF-UNUSED-AUTHOR-YEAR",
                "advisory" if template_examples else severity["unused_reference"],
                "著者—出版年制列表中存在未被正文、图表或脚注引用的条目。",
                "参考文献",
                "每条均被引用",
                unused_author,
            )

    if numeric_occurrences and not numeric_refs:
        add(
            "CIT-NUMERIC-LIST-MISMATCH",
            severity["mixed_system"],
            "正文使用顺序编码引用，但参考文献列表未识别为顺序编码制。",
            "全文",
            "正文与列表制式一致",
            {"citations": "numeric", "list": list_systems},
        )
    if author_occurrences and not author_refs:
        add(
            "CIT-AUTHOR-LIST-MISMATCH",
            severity["mixed_system"],
            "正文使用著者—出版年引用，但参考文献列表未识别为著者—出版年制。",
            "全文",
            "正文与列表制式一致",
            {"citations": "author_year", "list": list_systems},
        )

    field_details = parse_fields(source)
    field_systems = field_details["field_counts"]
    managers = {
        key.split("_")[0]
        for key, count in field_systems.items()
        if count
        and key.startswith(("zotero_", "endnote_", "word_", "mendeley_"))
    }
    if len(managers) > 1:
        add(
            "CIT-FIELD-MANAGER-MIXED",
            "major",
            "文档同时包含多个文献管理系统的引用域。",
            "DOCX 域代码",
            "单一文献管理系统",
            sorted(managers),
        )
    if field_details["unparsed_citation_fields"]:
        add(
            "CIT-FIELD-PAYLOAD-UNPARSED",
            "major",
            "检测到 Zotero、EndNote 或 CSL 引文域，但其项目级载荷未能完整解析。",
            "DOCX 引文域",
            "每个引文域可提取项目标识或引文键",
            len(field_details["unparsed_citation_fields"]),
        )

    source_counts = Counter(item.source_kind for item in occurrences)
    stats = {
        "template_example_mode": template_examples,
        "detected_citation_systems": occurrence_systems,
        "detected_reference_systems": list_systems,
        "field_systems": field_systems or {"plain_text": 1},
        "field_details": field_details,
        "citation_counts_by_source": dict(source_counts),
        "citations": [asdict(item) for item in occurrences],
        "context_exclusions": exclusions,
        "references": [asdict(item) for item in references],
        "mapping": {
            "missing_numeric_references": missing_numbers,
            "unused_numeric_references": unused_numeric,
            "missing_author_year_references": missing_author_keys,
            "unused_author_year_references": unused_author,
            "first_seen_numeric_order": first_seen,
        },
        "metadata_verification": "not_performed",
    }
    add(
        "REF-METADATA-UNVERIFIED",
        severity["metadata_unverified"],
        "当前仅检查 DOCX 内的著录结构，尚未联网或通过文献库核验题名、作者、年份、来源和 DOI 的真实性。",
        "参考文献",
        "重要文献元数据经权威来源核验",
        "未核验",
        "manual",
    )
    return {"checks": checks, "findings": findings, "stats": stats}
