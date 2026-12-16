"""只读检查正文与表内段落。解析段落样式链，显式关闭优先于继承。"""
import re
import zipfile
from collections import Counter
from lxml import etree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


# 这四项会触发段落左侧的分页标记。孤行控制另计，不能混入。
MARKS = ('keepNext','keepLines','pageBreakBefore','suppressLineNumbers')


def inspect_flags(source):
    with zipfile.ZipFile(source) as archive:
        settings = (ET.fromstring(archive.read('word/settings.xml'))
                    if 'word/settings.xml' in archive.namelist() else ET.Element('settings'))
        body = ET.fromstring(archive.read('word/document.xml')).find(W+'body')
        styles = (ET.fromstring(archive.read('word/styles.xml'))
                  if 'word/styles.xml' in archive.namelist() else ET.Element('styles'))
    by_id = {s.get(W+'styleId'): s for s in styles.findall(W+'style')
             if s.get(W+'type') == 'paragraph'}
    default = next((i for i,s in by_id.items() if s.get(W+'default') in ('1','true','on')), None)
    defaults = styles.find(W+'docDefaults/'+W+'pPrDefault')
    tables = {t:i for i,t in enumerate(body.iter(W+'tbl'),1)}
    counts = {k:Counter() for k in ('标题候选','非标题','表格','合计')}
    body_ids = {p:i for i,p in enumerate(body.findall(W+'p'))}
    rows = []
    affected = []
    # 表格样式可能按行或列有不同设置。无法确定适用范围时交给 Word 复核。
    table_styles = {a.get(W+'styleId'):a for a in styles.findall(W+'style')
                    if a.get(W+'type')=='table'}
    default_table = next((k for k,v in table_styles.items() if v.get(W+'default') in ('1','true','on')),None)
    uncertain = []
    for tbl,num in tables.items():
        name = tbl.find(W+'tblPr/'+W+'tblStyle')
        key = name.get(W+'val') if name is not None else default_table
        seen = set()
        while key in table_styles and key not in seen:
            seen.add(key)
            s = table_styles[key]
            if any(node.tag in {W+tag for tag in MARKS} and node.get(W+'val','1') in ('1','true','on')
                   for node in s.iter()):
                uncertain.append(num)
                break
            parent = s.find(W+'basedOn')
            key = None if parent is None else parent.get(W+'val')
    for i,p in enumerate(body.iter(W+'p'),1):
        if any(a.tag in (W+'txbxContent',W+'del') for a in p.iterancestors()):
            continue
        table = next(p.iterancestors(W+'tbl'),None)
        sid = p.find(W+'pPr/'+W+'pStyle')
        key = default if sid is None else sid.get(W+'val')
        chain = {'direct':p}
        while key in by_id and 'style:'+key not in chain:
            style = by_id[key]
            chain['style:'+key] = style
            parent = style.find(W+'basedOn')
            key = parent.get(W+'val') if parent is not None else None
        if defaults is not None:
            chain['defaults'] = defaults
        def lookup(tag):
            for origin,obj in chain.items():
                field = obj.find(W+'pPr/'+W+tag)
                if field is not None:
                    return origin,field.get(W+'val','1')
            return None,None
        level = lookup('outlineLvl')[1]
        heading = level in tuple('012345678') or (level is None and any(
            re.match(r'^(heading|标题)\s*[1-9]$', n.get(W+'val',''), re.I)
            for obj in chain.values() for n in obj.findall(W+'name')))
        group = '表格' if table is not None else ('标题候选' if heading else '非标题')
        values = {tag:lookup(tag) for tag in MARKS+('widowControl',)}
        enabled = {tag for tag,(_,v) in values.items() if v in ('1','true','on')}
        keep = enabled & {'keepNext','keepLines'}
        direct = any(values[k][0]=='direct' for k in ('keepNext','keepLines'))
        marks = sorted(enabled.intersection(MARKS))
        if marks and group!='标题候选':
            affected.append(i)
        for k in (group,'合计'):
            c = counts[k]
            c['黑方块相关'] += bool(marks)
            c['段落'] += 1
            c['直接出现'] += direct
            c['任一开启'] += bool(keep)
            c['同时开启'] += len(keep)==2
            for tag,(origin,val) in values.items():
                c[tag] += tag in enabled
                c[tag+'直接关闭'] += origin=='direct' and val in ('0','false','off')
                c[tag+'继承开启'] += origin!='direct' and tag in enabled
        if direct or enabled or heading:
            rows.append(dict(index=i,body_index=body_ids.get(p),table=tables.get(table),group=group,
                             text=''.join(n.text or '' for n in p.iter(W+'t'))[:50],
                             properties=values,enabled=sorted(enabled),markers=marks))
    # 重新编号与奇偶页眉组合存在平台差异，必须以实际导出页为准。
    odd = settings.find(W+'evenAndOddHeaders')
    math = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
    font = settings.find(math+'mathPr/'+math+'mathFont')
    restarts = []
    for i,section in enumerate(body.iter(W+'sectPr'),1):
        pg = section.find(W+'pgNumType')
        if pg is None or pg.get(W+'start') is None:
            continue
        kind = section.find(W+'type')
        restarts.append(dict(section=i, start=pg.get(W+'start'), format=pg.get(W+'fmt','decimal'),
                             break_type=kind.get(W+'val') if kind is not None else 'nextPage'))
    layout = dict(even_odd=odd is not None and odd.get(W+'val','1') in ('1','true','on'),
                  numbering_restarts=restarts,
                  math_font=font.get(math+'val') if font is not None else None,
                  manual_breaks=sum(b.get(W+'type')=='page' for b in body.iter(W+'br')))
    return dict(summary=counts,details=rows,layout=layout,
                marker_check=dict(count=len(affected),indices=affected,review_tables=uncertain,
                                  clear=not affected and not uncertain))
