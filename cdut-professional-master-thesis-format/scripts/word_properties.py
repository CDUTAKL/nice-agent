"""把 Word 的逻辑对齐、字符单位与样式继承解析成审计值，绝不改写 XML。"""
import re
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Twips
from docx.text.paragraph import Paragraph

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def style_chain(style):
    # python-docx 每次读取 base_style 都可能返回新包装器，不能用包装器的 id 检测循环。
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style
        style = style.base_style


def layers(p):
    yield p._p.find(W+'pPr')
    for style in style_chain(p.style):
        yield style.element.find(W+'pPr')
    yield p.part.package.main_document_part.styles.element.find(W+'docDefaults/'+W+'pPrDefault/'+W+'pPr')


def value(p, name, attr='val', default=None):
    for pr in layers(p):
        node = pr.find(W+name) if pr is not None else None
        if node is not None:
            if W+attr in node.attrib:
                return node.get(W+attr)
            if name == 'bidi':
                return '1'
    return default


def effective_para_value(paragraph, attr):
    if attr == 'alignment':
        raw = value(paragraph, 'jc')
        if raw in ('start','end'):
            rtl = value(paragraph, 'bidi', default='0').lower() not in ('0','false','off')
            raw = 'right' if (raw == 'end') != rtl else 'left'
        if raw:
            try:
                return WD_ALIGN_PARAGRAPH.from_xml(raw)
            except ValueError:
                # 不认识的枚举应转人工核查，不能猜成左对齐。
                return None
        return None
    if attr == 'outline_level':
        raw = value(paragraph,'outlineLvl')
        return int(raw) if raw and raw.isdecimal() else None
    if attr == 'line_spacing':
        # 行距与行距类型可以分开覆盖。例如段落只有 line，父样式才有 lineRule。
        raw = value(paragraph,'spacing','line')
        if raw is None:
            return None
        rule = value(paragraph,'spacing','lineRule','auto')
        return int(raw)/240 if rule=='auto' else Twips(int(raw))
    for obj in [paragraph, *style_chain(paragraph.style)]:
        actual = getattr(obj.paragraph_format, attr)
        if actual is not None:
            return actual
    if attr in ('space_before','space_after'):
        v = value(paragraph,'spacing',attr.split('_')[1])
        return Twips(int(v)) if v is not None else None
    return None


def indent_chars(p, kind='first', font_pt=12):
    """缩进以百分之一字符为优先单位。同一层有字符值和磅值时，只读字符值。"""
    names = {'first': ('hanging','firstLine'), 'left': ('start','left'),
             'right': ('end','right')}[kind]
    for pr in layers(p):
        ind = pr.find(W+'ind') if pr is not None else None
        if ind is None:
            continue
        for suffix, factor in [('Chars',100),('',20*font_pt)]:
            for key in names:
                v = ind.get(W+key+suffix)
                if v is not None:
                    return (-1 if key=='hanging' else 1)*int(v)/factor
    return None


def body_paragraphs(body):
    """返回 XML 节点和顶层段号。内容控件使用独立字符串编号，防止回写时误用。"""
    direct = nested = 0
    for node in body:
        if node.tag == W+'p':
            direct += 1
            yield direct, node
        elif node.tag in (W+'sdt', W+'customXml'):
            for p in node.iter(W+'p'):
                if any(a.tag in (W+'tbl',W+'txbxContent',W+'del',W+'moveFrom',W+'sdtPr')
                       for a in p.iterancestors()):
                    continue
                nested += 1
                yield f'控件-{nested}', p


def iter_content_paragraphs(doc):
    for _, p in body_paragraphs(doc.element.body):
        yield Paragraph(p,doc._body)


def is_toc_entry(p):
    for style in style_chain(p.style):
        for s in (style.name, style.style_id):
            if re.fullmatch(r'(?:toc|目录)\s*\d+', s or '', re.I):
                return True
    return False


def is_protected_run(run):
    # 复杂域的结果是普通 w:r。遇到域和修订时整段保留，避免拆开域或改动缓存。
    r = run._r
    if r.getparent().tag != W+'p':
        return True
    return bool(r.xpath('ancestor::w:sdt|ancestor::w:hyperlink|ancestor::w:txbxContent|'
                        'ancestor::w:p[.//w:ins or .//w:del or .//w:moveFrom or .//w:moveTo '
                        'or .//w:fldChar or .//w:instrText or .//w:fldSimple or .//w:rPrChange]'))


def protected_blocks(body):
    """供修订器使用。跟踪跨段复杂域和移动修订，不能只检查当前段里是否有标记。"""
    keep = set()
    depth = 0
    moving = set()
    avoid = {W+k for k in ('ins','del','moveFrom','moveTo','sdt','customXml','drawing',
                             'object','pict','hyperlink','fldSimple','instrText','footnoteReference',
                             'txbxContent','subDoc','delInstrText','permStart','permEnd')}
    for block in body:
        if depth or moving:
            keep.add(block)
        for node in block.iter():
            tag = node.tag
            if not isinstance(tag, str):
                continue
            if tag==W+'fldChar':
                keep.add(block)
                kind = node.get(W+'fldCharType')
                if kind=='begin':
                    depth+=1
                elif kind=='end':
                    depth=max(0,depth-1)
            elif tag.startswith((W+'moveFromRange', W+'moveToRange')):
                keep.add(block)
                key=(tag.split('Range')[0], node.get(W+'id'))
                if tag.endswith('Start'):
                    moving.add(key)
                else:
                    moving.discard(key)
            elif tag in avoid or tag.endswith(('Change','}oMath','}oMathPara')):
                keep.add(block)
    return keep
