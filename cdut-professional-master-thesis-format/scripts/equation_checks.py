"""独立公式的结构检查。保留源位置；字符与间距候选需要在实际排印页复核。"""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
import re

from docx.oxml.ns import nsmap
from docx.text.paragraph import Paragraph
from word_properties import value

W = '{' + nsmap['w'] + '}'
M = '{' + nsmap['m'] + '}'
# 宽松样式只用于定位与算式相邻的疑似编号。是否合规仍按规则库判断。
_LABEL = re.compile(r'(?:(?:\.{3,}|…+|⋯+|·{3,})\s*)?[（(]?\s*\d+\s*[-－—]\s*\d+\s*[）)]?')
_FUNCTION = re.compile(r'(?<![A-Za-z])(?:max|min|log|ln|exp|sin|cos|tan|lim)(?![A-Za-z])')
_OPERATOR = re.compile(r'[＝=≈≤≥∑∫]')
_FULLWIDTH = re.compile(r'[＝＋，－＊／＜＞]')


@dataclass
class Display:
    body: Paragraph
    location: str
    number_paragraph: Paragraph | None = None
    number_location: str | None = None
    table_index: int | None = None
    row: int | None = None
    body_column: int | None = None
    number_column: int | None = None
    center_offset_pt: float | None = None


def has_formula_object(node):
    """保留早期无 ProgID 的兼容对象；已知的图表、工作表等不按公式计。"""
    for obj in node.iter(W+'object'):
        ids = [v for child in obj.iter() if (v := child.get('ProgID'))]
        if not ids or any(re.search(r'equation|mathtype|mathcad', v, re.I) for v in ids):
            return True
    return False


def _pairs(table):
    """按行找算式，再找编号。含解释列、参数名、数据列的行没有独立公式的布局。"""
    rows = table.findall(W+'tr')
    if not rows:
        return []
    result = []
    for row_no, row in enumerate(rows, 1):
        cells = row.findall(W+'tc')
        entries = []
        for col, cell in enumerate(cells, 1):
            for n, p in enumerate(cell.findall(W+'p'), 1):
                text = ''.join(x.text or '' for x in p.iter(W+'t')).strip()
                math = (p.find('.//'+M+'oMath') is not None
                        or p.find('.//'+M+'oMathPara') is not None or has_formula_object(p))
                if text or math:
                    entries.append((col, n, p, text, math))
        if not 1 <= len(entries) <= 2:
            return []
        body = entries[0]
        label = entries[1] if len(entries) == 2 else None
        if label and (label[4] or not _LABEL.fullmatch(label[3])):
            return []
        if body[4]:
            # 常规三格布局中的算式正文只含 OMML；同段时允许附带编号。
            if body[3] and not _LABEL.fullmatch(body[3]):
                return []
            if not label and not body[3] and body[2].find('.//'+M+'oMathPara') is None:
                # 单个数据格里的行内变量或计量单位不应被要求加公式号。
                if len(cells) != 3 or body[0] != 2:
                    return []
        elif not (label and _OPERATOR.search(body[3]) and not re.search('[一-龥]', body[3])):
            return []
        if not label and body[3]:
            label = body
        result.append((row_no, body, label))
    return result


def is_equation_table(tbl):
    """接收 python-docx 的 Table 或 w:tbl 节点。分表中的个别数学值不改变表的分类。"""
    return bool(_pairs(getattr(tbl, '_tbl', tbl)))


def table_displays(table, index):
    pairs = _pairs(table._tbl)
    if not pairs:
        return
    widths = [c.get(W+'w', '') for c in table._tbl.findall(W+'tblGrid/'+W+'gridCol')]
    for row, body, label in pairs:
        def location(item):
            return f'表格 {index} 第{row}行第{item[0]}列段落{item[1]}'

        # 这是表格网格中心差，只有表格对齐版心且格内居中时才等于算式理论偏移。
        offset = None
        if (len(widths) == 3 and body[0] == 2 and all(w.isdecimal() for w in widths)
                and len(body[2].getparent().getparent().findall(W+'tc')) == 3):
            offset = (int(widths[0]) - int(widths[-1])) / 40
        p = Paragraph(body[2], table)
        number = (p if label is body else Paragraph(label[2], table)) if label else None
        yield Display(p, location(body), number, location(label) if label else None, index, row,
                      body[0], label[0] if label else None, offset)


def spacing(paragraph):
    """允许行距值和类型分别由段落直接格式、样式链或默认样式提供。"""
    return dict(line=value(paragraph, 'spacing', 'line'),
                line_rule=value(paragraph, 'spacing', 'lineRule', 'auto'))


def body_alignment(p):
    # 独立公式段可用 m:jc 明确设置对齐，优先于外层段落的 w:jc。
    centers = p._p.xpath('.//m:oMathParaPr/m:jc/@m:val')
    return centers[0] if centers else value(p, 'jc')


def _attr(node, path, default=None):
    child = node.find(path)
    return child.get(M+'val', default) if child is not None else default


def _script_level(node):
    for a in node.iterancestors():
        if a.tag in (M+'sub', M+'sup'):
            return 'sub' if a.tag == M+'sub' else 'sup'
        if a.tag == M+'oMath':
            break
    return 'base'


def _runs(node):
    for run in node.iter(M+'r'):
        text = ''.join(t.text or '' for t in run.iter(M+'t'))
        style = _attr(run, M+'rPr/'+M+'sty')
        normal = _attr(run, M+'rPr/'+M+'nor', '1') if run.find(M+'rPr/'+M+'nor') is not None else '0'
        if normal not in ('0', 'false', 'off'):
            style = 'p'
        yield run, text, style, _script_level(run)


def _gaps(run, text):
    """只看函数或符号与左定界符之间，跳过求和上下限占位。"""
    for match in re.finditer(r'(?:[\u200b\u3000\u2000-\u2003]| {2,})(?=[（(\[{]|$)', text):
        after = run.getnext()
        if match.end() == len(text):
            if after is None or not (after.tag == M+'d' or
                                     (after.tag == M+'r' and re.match(r'[（(\[{]', ''.join(after.itertext())))):
                continue
        before = text[:match.start()]
        prev = run.getprevious()
        if not before and prev is not None:
            before = ''.join(t.text or '' for t in prev.iter(M+'t'))
        token = re.search(r'([a-zA-Zα-ωΑ-Ω]+)$', before)
        if token:
            yield dict(after=token[1], character='U+%04X' % ord(match[0][0]))


def _symbols(node):
    """仅比较同位置的单个标识符，避免把下标、运算符、正文单位当主变量。"""
    out = defaultdict(set)
    for run, text, style, level in _runs(node):
        if not re.fullmatch(r'[A-Za-zα-ωΑ-Ωℓ]', text):
            continue
        face = _attr(run, M+'rPr/'+M+'scr', 'roman')
        if text == 'ℓ':
            face = 'script'
        out[('l' if text == 'ℓ' else text, level)].add((face, style in ('b', 'bi')))
    return out


def _nearby_symbols(display):
    source = display.body._p
    if display.table_index is not None:
        source = next(source.iterancestors(W+'tbl'))
    uses = _symbols(display.body._p)
    changes = set()
    # 邻近释义只查花体、粗细和易混的层号。不同章节的同名变量可能另有定义。
    for backwards in (True, False):
        node = source
        for depth in range(2):
            node = node.getprevious() if backwards else node.getnext()
            if node is None or node.tag != W+'p':
                break
            local = _symbols(node)
            for key in uses.keys() & local.keys():
                symbol, level = key
                if len(uses[key]) != 1:
                    continue
                face, bold = next(iter(uses[key]))
                for other, other_bold in local[key]:
                    if {face, other} == {'roman', 'script'}:
                        changes.add((symbol, level, '花体或普通字形'))
                    elif depth == 0 and bold != other_bold and face == other and level == 'base':
                        changes.add((symbol, level, '粗细'))
    return [dict(symbol=s, level=l, field=f) for s,l,f in sorted(changes)]


def inspect_math(display):
    """收集可解释证据。默认数学字体对数字的排法依赖渲染器，不推定其一定为斜体。"""
    root = display.body._p
    fonts, fullwidth, colors = Counter(), Counter(), Counter()
    unstyled_numbers = set()
    gaps, operators, digits, missing, side = [], set(), set(), [], []
    for run, text, style, level in _runs(root):
        rf = run.find(W+'rPr/'+W+'rFonts')
        if rf is not None and rf.get(W+'ascii'):
            fonts[rf.get(W+'ascii')] += 1
        color = run.find(W+'rPr/'+W+'color')
        if color is not None:
            rgb = color.get(W+'val', '').lower()
            if rgb and rgb not in ('000000', 'auto'):
                colors[rgb] += 1
        fullwidth.update(_FULLWIDTH.findall(text))
        if style not in ('p', 'b'):
            operators.update(_FUNCTION.findall(text))
        italic = run.find(W+'rPr/'+W+'i')
        if style in ('i', 'bi') or (italic is not None and italic.get(W+'val', '1') not in ('0','off','false')):
            digits.update(re.findall(r'\d+(?:\.\d+)?', text))
        elif style is None and italic is None:
            unstyled_numbers.update(re.findall(r'\d+(?:\.\d+)?', text))
        if level == 'base':
            gaps.extend(_gaps(run, text))
    for typ, required in [('sSub', ('sub',)), ('sSup', ('sup',)), ('sSubSup', ('sub','sup'))]:
        for node in root.iter(M+typ):
            for part in ('e', *required):
                target = node.find(M+part)
                if target is None or not ''.join(t.text or '' for t in target.iter(M+'t')).strip(' \u200b'):
                    missing.append(typ+'/'+part)
    for op in root.iter(M+'nary'):
        symbol = _attr(op, M+'naryPr/'+M+'chr')
        if symbol in ('∑', '∏') and _attr(op, M+'naryPr/'+M+'limLoc') == 'subSup':
            side.append(symbol)
    # 缺省数字字形由公式引擎决定。仅合并到已有全角符号的提示中，避免普遍报警。
    return dict(fonts=dict(fonts), colors=dict(colors), fullwidth=dict(fullwidth), gap_candidates=gaps,
                digits_to_verify=sorted(unstyled_numbers) if fullwidth else [],
                functions_to_review=sorted(operators), italic_numbers=sorted(digits),
                empty_scripts=missing, side_limits=side, nearby_differences=_nearby_symbols(display))


def report_math(auditor, location, record):
    """同一算式、同一类信号合并。所有提示都需要结合数学含义或实页判断。"""
    style = {k:record[k] for k in ('fullwidth', 'functions_to_review', 'italic_numbers', 'digits_to_verify', 'colors') if record[k]}
    script = {k:record[k] for k in ('side_limits', 'empty_scripts') if record[k]}
    for key, signal, message in (
        ('STYLE', style, '按所列证据复核数学符号、函数名正体、数字字形或颜色。'),
        ('SCRIPT', script, '核对上下标内容及独立求和或连乘式的限位。'),
        ('GAP', record['gap_candidates'], '函数与括号间有特殊空白，请查看导出间距。'),
        ('CONTEXT', record['nearby_differences'], '对照相邻释义，确认同名符号是否应统一字形。'),
    ):
        auditor.check_value(not signal, 'FORMULA-MATH-'+key, 'advisory', '公式',
                            message, location, '结合公式定义与实际排印复核', signal, 'review')


def active_right_tabs(paragraph):
    """按制表位置合并继承层。子样式的 clear 也覆盖基样式的右制表位。"""
    from word_properties import layers
    seen = set()
    for pr in layers(paragraph):
        if pr is None:
            continue
        for tab in reversed(pr.findall(W+'tabs/'+W+'tab')):
            pos = tab.get(W+'pos')
            if pos is None or pos in seen:
                continue
            seen.add(pos)
            if tab.get(W+'val') == 'right':
                yield tab


def leader_hint(paragraph):
    """排除公式内部作为省略运算的数学字符，只有编号前的文字和实际制表符作为线索。"""
    if re.search(r'(?:\.{3,}|…+|⋯+|·{3,})\s*(?:[（(]\s*\d+\s*[-－—]\s*\d+\s*[）)])?\s*$', paragraph.text):
        return 'text'
    if paragraph._p.xpath('.//w:r/w:tab') and any(
            tab.get(W+'leader') in ('dot','middleDot') for tab in active_right_tabs(paragraph)):
        return 'tab'
    return 'unconfirmed'
