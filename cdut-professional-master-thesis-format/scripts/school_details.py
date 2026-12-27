"""专项审查的只读定位工具。优先读取有效属性，无法判定的对象保留待核。"""
import re

from docx.oxml import parse_xml
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml import etree as E

import audit_docx as au

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MARKERS = {W + name for name in (
    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
    "proofErr", "permStart", "permEnd",
)}


def adjacent(node, forward=False):
    """批注范围及书签可能是表格的兄弟，不能直接拿来当 w:p 做 XPath。"""
    while True:
        node = node.getnext() if forward else node.getprevious()
        if node is None or node.tag not in MARKERS:
            return node


def properties(p):
    if p._p.pPr is not None:
        yield p._p.pPr
    for style in au.style_chain(p.style):
        if style.element.pPr is not None:
            yield style.element.pPr


def keyword_spacing(p, side):
    """按继承顺序取段距。磅值接近一行也不等同于显式的行单位。"""
    key = side + "Lines"
    for pp in properties(p):
        spacing = pp.find(W + "spacing")
        if spacing is None:
            continue
        if spacing.get(W + side + "Autospacing") in {"1", "true", "on"}:
            return "自动段距"
        if spacing.get(W + key) is not None:
            return spacing.get(W + key)
        if spacing.get(W + side) is not None:
            return "磅值段距，核对实际行高"
    return "未确定"


def check_keywords(p, k, loc, note):
    text = p.text.strip()
    parts = re.split("[:：]", text, 1)
    sep, other = ("；", ";") if k == 14 else (";", "；")
    words = parts[1] if len(parts) == 2 else ""
    terms = [s.strip() for s in words.split(sep)]
    if not all(terms) or other in words or re.search(r"[.。,，、；;：:!?！？]$", words):
        note(k, loc, "关键词分隔或结尾", sep, "核对空词、分隔符和末尾标点")
    if k == 14 and not 3 <= sum(map(bool, terms)) <= 5:
        note(k, loc, "关键词数", "3–5", sum(map(bool, terms)))
    # 标签和内容可能在同一个 run，不能将整个段落统一加粗。
    prefix = re.match(r"^\s*(?:关键词|keywords)\s*[:：]", p.text, re.I)
    if prefix and "".join(r.text for r in p.runs) == p.text:
        offset = 0
        for run in p.runs:
            bold = au.effective_run_bold(run, p)
            split = max(0, prefix.end() - offset)
            if run.text[:split].strip() and not bold:
                note(k, loc, "关键词标签", "加粗", "未确认加粗")
                break
            if run.text[split:].strip() and bold:
                note(k, loc, "关键词正文", "常规", "加粗")
                break
            offset += len(run.text)


def check_toc(p, loc, note):
    """同一位置的显式制表位可能清除样式中的旧值。"""
    tabs = {}
    level = None
    for pp in properties(p):
        for tab in pp.findall(W + "tabs/" + W + "tab"):
            tabs.setdefault(tab.get(W + "pos"), tab)
    if not any(tab.get(W + "val") == "right" and tab.get(W + "leader") not in {None, "none"}
               for tab in tabs.values()):
        note(19, loc, "右制表位", "页码右对齐并有前导符", "未确认")
    for style in au.style_chain(p.style):
        match = re.fullmatch(r"(?:toc|目录)\s*(\d+)", style.name or "", re.I)
        if match:
            level = int(match[1])
            break
    if level and level > 3:
        note(19, loc, "目录层级", "最多三级", level)
    elif level:
        left = au.indent_chars(p, kind="left", font_pt=12)
        if left is not None and abs(left - (level - 1) * 2) > .05:
            note(19, loc, "目录左缩进（字符）", (level - 1) * 2, left)
    right = au.indent_chars(p, kind="right", font_pt=12)
    if right is not None and abs(right) > .05:
        note(19, loc, "目录右缩进（字符）", 0, right)
    if not p._p.xpath('.//w:r/w:tab'):
        note(19, loc, "页码制表位", "右对齐及前导符", "未见制表符")


def check_borders(table, loc, note):
    """按物理边位置区分外框、内横线。未解析的条件样式不得推断为合格。"""
    rows = table._tbl.findall(W + "tr")
    seen = set()
    edges = set()

    def inspect(borders, row=None):
        if borders is None:
            return
        for edge in borders:
            if not isinstance(edge.tag, str) or edge.get(W + "val") in {"nil", "none"}:
                continue
            side = E.QName(edge).localname
            vertical = side in {"left", "right", "start", "end", "insideV"}
            if not vertical and side not in {"top", "bottom", "insideH"}:
                continue
            outer = ((side == "top" and row in {None, 0}) or
                     (side == "bottom" and row in {None, len(rows)-1}))
            if outer:
                edges.add(side)
            label = side if row is None else f"第{row+1}行 {side}"
            if vertical:
                if "vertical" not in seen:
                    note(24, loc, "表格样式建议", "优先三线表", "含竖线，结合用途确认")
                    seen.add("vertical")
                continue
            expected = "12" if outer else "4"
            raw = edge.get(W + "sz")
            key = (label, raw, expected)
            if raw != expected and key not in seen:
                seen.add(key)
                note(24, loc, label + " 线宽（磅）", int(expected)/8,
                     int(raw)/8 if raw and raw.isdecimal() else "待核")

    inspect(table._tbl.tblPr.find(W + "tblBorders"))
    for index, row in enumerate(rows):
        for cell in row.findall(W + "tc"):
            inspect(cell.find(W + "tcPr/" + W + "tcBorders"), index)
    if not {"top", "bottom"} <= edges:
        note(24, loc, "表格外框", "核对上下边框", "直接设置不完整，另核表格样式")


def check_footnotes(doc, archive, check, note):
    if "word/footnotes.xml" not in archive.namelist():
        return
    actual = set()
    for foot in parse_xml(archive.read("word/footnotes.xml")).iter(W + "footnote"):
        if foot.get(W + "type", "normal") != "normal":
            continue
        fid = foot.get(W + "id", "")
        if not fid or fid.startswith("-"):
            continue
        actual.add(fid)
        for p in foot.iter(W + "p"):
            check(Paragraph(p, doc._body), "脚注" + fid, 23, editable=False)
    if not actual:
        return
    # 节设置优先；整篇文档的默认值仅用于无本节覆盖的情况。
    path = W + "footnotePr/" + W + "numRestart"
    default = doc.settings.element.find(path)
    ids = set()
    section = 1
    checked = set()
    for child in doc.element.body:
        ids.update(ref.get(W + "id") for ref in child.iter(W + "footnoteReference"))
        sect = child if child.tag == W + "sectPr" else child.find(W + "pPr/" + W + "sectPr")
        if sect is None:
            continue
        if ids & actual:
            checked.update(ids)
            restart = sect.find(path)
            if restart is None:
                restart = default
            val = restart.get(W + "val") if restart is not None else None
            if val != "eachPage":
                note(23, f"第{section}节脚注", "重新编号", "逐页", val or "未确认逐页设置")
        section += 1
        ids.clear()
    if actual - checked:
        note(23, "脚注", "引用定位", "确认所在节", "未定位脚注引用")


def page_results(p):
    """只检查 PAGE 域的缓存结果，域指令、开关和相邻文字不按页码处理。"""
    def is_page(code):
        return re.match(r"^\s*PAGE\b", code or "", re.I)

    for field in p._p.iter(W + "fldSimple"):
        if next(field.iterancestors(W + "p"), None) is not p._p or fallback_copy(field):
            continue
        if is_page(field.get(W + "instr")):
            yield [Run(r, p) for r in field.iter(W + "r")]
    stack = []
    for el in p._p.iter(W + "r"):
        if next(el.iterancestors(W + "p"), None) is not p._p or fallback_copy(el):
            continue
        for node in el:
            if node.tag == W + "fldChar":
                typ = node.get(W + "fldCharType")
                if typ == "begin":
                    stack.append(["", None])
                elif stack and typ == "separate":
                    stack[-1][1] = []
                elif stack and typ == "end":
                    code, results = stack.pop()
                    if is_page(code):
                        yield results or []
            elif stack and node.tag == W + "instrText":
                stack[-1][0] += node.text or ""
            elif stack and stack[-1][1] is not None and node.tag == W + "t":
                stack[-1][1].append(Run(el, p))


def check_footers(doc, archive, rows, note):
    for name in archive.namelist():
        if not re.fullmatch(r"word/footer\d+\.xml", name):
            continue
        for node in parse_xml(archive.read(name)).iter(W + "p"):
            p = Paragraph(node, doc._body)
            for results in page_results(p):
                rows[0]["对象数"] += 1
                rows[0]["定位"].append(name)
                if not results:
                    note(0, name, "页码域", "有缓存值", "需更新后核对")
                alignment = au.effective_para_value(p, "alignment")
                if alignment is not None and alignment != au.ALIGNMENTS["center"]:
                    note(0, name, "页码位置", "居中", "需结合制表位或文本框核对")
                for r in results:
                    size = au.effective_run_size(r, p)
                    face = au.effective_run_font(r, p, "latin")
                    if size != 9 or not face or not au.font_matches(face, "Times New Roman"):
                        note(0, name, "页码域", "Times New Roman 9磅", [face or "待核", size])
                        break


def english_spacing(text):
    """检查英文标点后紧跟单词的情况，先屏蔽地址、缩写、版本号等内部句点。"""
    cleaned = re.sub(
        r"(?:https?://|www\.)\S+|[\w.+-]+@[\w.-]+|\b(?:[A-Za-z]\.){2,}"
        r"|\b(?:[A-Za-z0-9-]+\.)+(?:com|edu|org|cn|net|gov|io)\b"
        r"|\b\d{1,3}(?:,\d{3})+\b|\b\d+(?:\.\d+)+\b",
        " ", text, flags=re.I)
    return bool(re.search(r"[,;:!?](?=[A-Za-z])|[a-zA-Z]\.(?=[A-Za-z])", cleaned))


def field_paragraphs(doc):
    """复杂域可跨段。中间缓存行可能完全没有域标签，仍属于只读内容。"""
    depth = 0
    guarded = set()
    for p in au.iter_content_paragraphs(doc):
        if depth:
            guarded.add(p._p)
        for marker in p._p.iter(W + "fldChar"):
            if next(marker.iterancestors(W + "p"), None) is not p._p:
                continue
            guarded.add(p._p)
            kind = marker.get(W + "fldCharType")
            if kind == "begin":
                depth += 1
            elif kind == "end":
                depth = max(0, depth-1)
    return guarded


def fallback_copy(node):
    """同一页码在新旧文本框各有一份时，仅计算有 PAGE 域的首选分支。"""
    ns = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    for fallback in node.iterancestors(ns + "Fallback"):
        for choice in fallback.getparent().findall(ns + "Choice"):
            instructions = [e.text or "" for e in choice.iter(W + "instrText")]
            instructions += [e.get(W + "instr", "") for e in choice.iter(W + "fldSimple")]
            if any(re.match(r"^\s*PAGE\b", s, re.I) for s in instructions):
                return True
    return False
