#!/usr/bin/env python3
"""Apply a narrow allowlist of reversible CDUT formatting repairs to a copy."""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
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


# 只改写可确认的正文节点。不能依赖章节所在页或固定节号，也不能在缺少
# 正文起点的片段中猜测哪些区域是封面、声明或签字页。
CHAPTER = re.compile(r"^第\s*(?:1|一)\s*章(?:\s|$)")
CAPTION = re.compile(r"^[图表]\s*\d+\s*[-－—]\s*\d+\s+[^。！？；]+$")
PROTECTED = re.compile(r"签名|签字|独创性声明|原创性声明|版权使用授权|学位论文授权")
SKIP_TAGS = {Q(name) for name in (
    "ins", "del", "moveFrom", "moveTo", "sdt", "drawing", "object", "pict",
    "hyperlink", "fldSimple", "delInstrText", "txbxContent", "subDoc",
    "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
)} | {"{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath",
     "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara"}


MOVE_MARKERS = {Q(f"{kind}Range{end}"): (kind, end) for kind in ("moveFrom", "moveTo")
                for end in ("Start", "End")}


def protected(block: etree._Element) -> bool:
    return any(
        item.tag in SKIP_TAGS or (isinstance(item.tag, str) and item.tag.endswith("Change"))
        for item in block.iter()
    )


def text_of(block: etree._Element) -> str:
    return "".join(block.xpath(".//w:t/text()", namespaces=NS)).strip()


def citation_token(run: etree._Element) -> str:
    # 不跨越书签、换行、公式或域边界拆分 run，避免丢失隐藏对象。
    if run.tag != Q("r") or any(child.tag not in (Q("rPr"), Q("t")) for child in run):
        return ""
    if run.findtext("w:t", namespaces=NS) is None or len(run.findall(Q("t"))) != 1:
        return ""
    if run.find("w:rPr/w:vertAlign[@w:val='superscript']", namespaces=NS) is None:
        return ""
    return run.findtext("w:t", namespaces=NS) or ""


def patch_citations(paragraph, index, changes, narrow):
    # 默认保留普通圈号。启用后也只接受整个上标恰好为圈号范围，
    # 或三个紧邻的独立上标 run 各承载一个端点/连接号的情况。
    nodes = list(paragraph)
    tokens = [citation_token(r) for r in nodes]
    for j, (run, text) in enumerate(zip(nodes, tokens)):
        single = CIRCLED_ASCII_RANGE_RE.fullmatch(text) or CIRCLED_EN_RANGE_RE.fullmatch(text)
        split = (
            text in ("-", "–") and 0 < j < len(nodes) - 1
            and re.fullmatch(f"[{CIRCLED_CLASS}]", tokens[j-1])
            and re.fullmatch(f"[{CIRCLED_CLASS}]", tokens[j+1])
        )
        if not (single or split):
            continue
        # 段首列表与明确的步骤、序号即使被设成上标也不能视为文献。
        start = j if single else j - 1
        prefix = "".join(text_of(n) for n in nodes[:start] if n.tag == Q("r"))
        if not prefix or re.search(r"(?:步骤|序号|编号|标号|选项|工序|阶段)[：:]?$", prefix):
            continue
        if "-" in text:
            replacement = text.replace("-", "–")
            run.find(Q("t")).text = replacement
            changes.append({
                "rule": "REPAIR-CIRCLED-CITATION-RANGE-DASH",
                "part": "word/document.xml", "paragraph": index,
                "before": text, "after": replacement,
                "codepoints": {"before_dash": "U+002D", "after_dash": "U+2013"},
            })
        if not narrow:
            continue
        # 分离字宽属性时保留端点及原有空格。跨 run 只需调整中间连接号。
        if single:
            pieces = run.find(Q("t")).text.partition("–")
            for piece in pieces:
                clone = copy.deepcopy(run)
                node = clone.find(Q("t"))
                node.text = piece
                if piece.strip() != piece:
                    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                run.addprevious(clone)
                if piece == "–":
                    middle = clone
            paragraph.remove(run)
        else:
            middle = run
        properties = middle.find(Q("rPr"))
        width = properties.find(Q("w"))
        if width is None:
            width = etree.Element(Q("w"))
            # w:w 在 vertAlign/字号之前，按 WordprocessingML 的属性次序插入。
            later = {"kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr",
                     "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang"}
            properties.insert(next((i for i, n in enumerate(properties)
                                    if etree.QName(n).localname in later), len(properties)), width)
        if single or width.get(Q("val")) != "50":
            width.set(Q("val"), "50")
            changes.append({
                "rule": "REPAIR-CIRCLED-CITATION-DASH-WIDTH",
                "part": "word/document.xml", "paragraph": index,
                "text": text, "dash_width_percent": 50,
            })


def seq_text_runs(paragraph):
    """限定单个、配对完整的 SEQ 域。只返回域外的普通 run，不改域代码和缓存结果。"""
    plain = []
    state = "before"
    instruction = []
    for run in paragraph.findall(Q("r")):
        marker = run.find(Q("fldChar"))
        if marker is not None:
            step = (state, marker.get(Q("fldCharType")))
            state = {
                ("before", "begin"): "code",
                ("code", "separate"): "result",
                ("result", "end"): "after",
            }.get(step)
            if not state:
                return []
        elif state == "code":
            instruction.extend(run.xpath("./w:instrText/text()", namespaces=NS))
        elif state in ("before", "after") and run.find(Q("t")) is not None:
            plain.append(run)
    if state != "after" or not re.match(r"^\s*SEQ\s+", "".join(instruction), re.I):
        return []
    return plain


def patch_caption(paragraph, text, index, changes):
    runs = seq_text_runs(paragraph)
    if not runs:
        return
    before_xml = etree.tostring(paragraph)
    ppr = ensure(paragraph, "pPr", first=True)
    spacing = ensure(ppr, "spacing")
    jc = ensure(ppr, "jc")
    before = {"alignment": jc.get(Q("val")), "before": spacing.get(Q("before")),
              "after": spacing.get(Q("after"))}
    jc.set(Q("val"), "center")
    for key, val in (("before", "60"), ("after", "60"), ("line", "240"), ("lineRule", "auto")):
        spacing.set(Q(key), val)
    for run in runs:
        rpr = ensure(run, "rPr", first=True)
        fonts = ensure(rpr, "rFonts")
        for name, face in (("ascii", "Times New Roman"), ("hAnsi", "Times New Roman"), ("eastAsia", "黑体")):
            fonts.set(Q(name), face)
        for name in ("sz", "szCs"):
            ensure(rpr, name).set(Q("val"), "21")
    if etree.tostring(paragraph) != before_xml:
        changes.append({
            "rule": "REPAIR-CAPTION-FORMAT", "part": "word/document.xml",
            "paragraph": index, "text": text[:80], "before": before,
            "after": {"alignment": "center", "before_twips": 60, "after_twips": 60,
                      "line": "single", "font": "黑体/Times New Roman", "size_pt": 10.5},
        })


def patch_table(table, index, changes):
    rows = table.findall(Q("tr"))
    if len(rows) < 15 or table.xpath(".//w:vMerge|.//w:gridSpan|.//w:hMerge|.//w:tbl", namespaces=NS):
        return
    cells = rows[0].findall(Q("tc"))
    if len(cells) < 2 or not all(text_of(cell) for cell in cells):
        return
    trpr = ensure(rows[0], "trPr", first=True)
    # 已明确关闭重复标题的用户设置也要保留。
    if trpr.find(Q("tblHeader")) is None:
        trpr.append(etree.Element(Q("tblHeader")))
        changes.append({"rule": "REPAIR-TABLE-REPEAT-HEADER", "part": "word/document.xml",
                        "table": index, "before": False, "after": True})


def patch_document(data: bytes, changes: list[dict], *, normalize_circled_ranges=False,
                   circled_dash_width=False, repeat_long_headers=False) -> bytes:
    root = etree.fromstring(data)
    count = len(changes)
    body = root.find(Q("body"))
    if body is None:
        return data
    paragraphs = {p: n for n, p in enumerate(body.iter(Q("p")), 1)}
    tables = {t: n for n, t in enumerate(body.iter(Q("tbl")), 1)}
    active = False
    depth = 0
    moved = set()
    caption_for_table = False
    for block in body:
        # Word 的复杂域（例如目录）可能横跨多个段落，检查段首和段尾的嵌套层数。
        inside = bool(depth or moved)
        # 修订范围标记可以在段落内，也可以与段落平级，按修订编号跟踪。
        for marker in block.iter(*MOVE_MARKERS):
            kind, end = MOVE_MARKERS[marker.tag]
            key = (kind, marker.get(Q("id")))
            if end == "Start":
                moved.add(key)
            else:
                moved.discard(key)
        markers = list(block.iter(Q("fldChar")))
        for marker in markers:
            kind = marker.get(Q("fldCharType"))
            if kind == "begin":
                depth += 1
            elif kind == "end":
                depth -= 1
                if depth < 0:
                    raise ValueError("Unmatched field end in document body.")
        preceded_by_title = caption_for_table
        caption_for_table = False
        if inside or depth or moved or protected(block):
            continue
        text = text_of(block)
        compact = re.sub(r"\s+", "", text)
        if not compact or PROTECTED.search(compact):
            continue
        if block.tag == Q("tbl"):
            if active and repeat_long_headers and preceded_by_title and not markers:
                patch_table(block, tables[block], changes)
            continue
        if block.tag != Q("p"):
            continue
        style = block.find("w:pPr/w:pStyle", namespaces=NS)
        if (style is not None and style.get(Q("val"), "").lower().startswith(("toc", "目录"))) or block.find(".//w:tab", namespaces=NS) is not None:
            continue
        if CHAPTER.match(text) and not markers:
            active = True
            continue
        if compact in {"参考文献", "致谢", "在读期间发表的学术论文与研究成果", "附录"}:
            break
        if not active:
            continue
        if CAPTION.fullmatch(text):
            caption_for_table = text.startswith("表")
            patch_caption(block, text, paragraphs[block], changes)
        elif (normalize_circled_ranges or circled_dash_width) and not markers and block.find(".//w:instrText", namespaces=NS) is None:
            patch_citations(block, paragraphs[block], changes, circled_dash_width)
    if depth:
        raise ValueError("Unclosed field in document body.")
    if len(changes) == count:
        return data
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def patch_settings(data: bytes, changes: list[dict]) -> bytes:
    root = etree.fromstring(data)
    node = root.find(Q("updateFields"))
    before = None if node is None else node.get(Q("val"))
    if node is not None and before in (None, "true", "1", "on"):
        return data
    ensure(root, "updateFields").set(Q("val"), "true")
    changes.append({"rule": "REPAIR-DEFERRED-FIELD-UPDATE", "part": "word/settings.xml",
                    "before": before, "after": "true"})
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def validate_paths(source: Path, output: Path, report: Path) -> None:
    if not source.is_file():
        raise ValueError("Input must be a file.")
    paths = (source, output, report)
    for i, left in enumerate(paths):
        for right in paths[i+1:]:
            if (left.resolve() == right.resolve()
                or (left.exists() and right.exists() and left.samefile(right))):
                raise ValueError("Input, output and report must refer to distinct files.")
    for target in (output, report):
        if target.exists() or target.is_symlink():
            raise FileExistsError(f"Refusing to overwrite {target}")


def repair(source: Path, output: Path, report: Path, *, normalize_circled_ranges=False,
           circled_dash_width=False, repeat_long_headers=False, update_fields=False) -> None:
    validate_paths(source, output, report)
    source_hash = digest(source)
    from template42 import TEMPLATE_HASHES
    if source_hash in TEMPLATE_HASHES:
        raise ValueError("学校模板仅用于对照，不可作为待修论文")
    options = dict(normalize_circled_ranges=normalize_circled_ranges or circled_dash_width,
                   circled_dash_width=circled_dash_width, repeat_long_headers=repeat_long_headers)
    changes = []
    with tempfile.TemporaryDirectory(prefix="cdut-repair-") as temp_name:
        temp = Path(temp_name) / "candidate.docx"
        with zipfile.ZipFile(source) as incoming, zipfile.ZipFile(temp, "w") as outgoing:
            if len(incoming.namelist()) != len(set(incoming.namelist())):
                raise ValueError("Duplicate DOCX package part.")
            if "word/document.xml" not in incoming.namelist():
                raise ValueError("Main Word document part is missing.")
            for item in incoming.infolist():
                data = incoming.read(item)
                if item.filename == "word/document.xml":
                    data = patch_document(data, changes, **options)
                elif item.filename == "word/settings.xml" and update_fields:
                    data = patch_settings(data, changes)
                outgoing.writestr(item, data)

        # 预检与落盘之间也可能出现同名文件。独占新建两个目标，不覆盖其他
        # 进程写下的文件。异常时只回滚本次亲自创建且仍是同一文件的目标。
        created = []
        try:
            for target in (output, report):
                target.parent.mkdir(parents=True, exist_ok=True)
            with output.open("xb") as dest, temp.open("rb") as src:
                created.append((output, os.fstat(dest.fileno())))
                shutil.copyfileobj(src, dest)
            output_hash = digest(temp)
            after = digest(source)
            if after != source_hash or digest(output) != output_hash:
                raise RuntimeError("Source or repaired copy changed during repair.")
            payload = {
                "schema_version": "1.1",
                "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
                "source": str(source.resolve()), "source_sha256_before": source_hash,
                "source_sha256_after": after, "source_unchanged": after == source_hash,
                "output": str(output.resolve()), "output_sha256": output_hash,
                "policy": {
                    "protected": ["front matter, declarations, signatures", "field codes and results",
                                  "revisions, references, equations, headers and footers"],
                    "allowlist": ["SEQ caption layout and plain text outside fields"],
                    "opt_in": dict(**options, update_fields=update_fields),
                },
                "changes": changes,
            }
            with report.open("x", encoding="utf-8") as log:
                created.append((report, os.fstat(log.fileno())))
                json.dump(payload, log, ensure_ascii=False, indent=2)
                log.write("\n")
            if digest(source) != source_hash or digest(output) != output_hash:
                raise RuntimeError("File changed while writing the repair report.")
        except BaseException:
            for target, stat in reversed(created):
                if target.exists() and os.path.samestat(stat, target.lstat()):
                    target.unlink()
            raise


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("docx", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--normalize-circled-ranges", action="store_true",
                        help="Normalize confirmed superscript circled-number ranges in body paragraphs.")
    parser.add_argument("--circled-dash-width", action="store_true",
                        help="Also set the confirmed range dash to 50%% width. Implies normalization.")
    parser.add_argument("--repeat-long-headers", action="store_true",
                        help="Mark the first row of eligible captioned 15+ row tables for repetition.")
    parser.add_argument("--update-fields", action="store_true",
                        help="Ask Word to update fields when opening the output.")
    args = parser.parse_args()
    repair(args.docx, args.output, args.report,
           normalize_circled_ranges=args.normalize_circled_ranges,
           circled_dash_width=args.circled_dash_width,
           repeat_long_headers=args.repeat_long_headers, update_fields=args.update_fields)
    print(f"Repaired copy: {args.output}")
    print(f"Change log: {args.report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
