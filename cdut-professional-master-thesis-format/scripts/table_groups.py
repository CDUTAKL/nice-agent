"""按主表题组织相邻的分表、表注和下一段，保留各表的原始序号。

返回的行列从 1 计数。公式布局表、未配对的表和跨节情况分开处理。
"""
import re

from equation_checks import is_equation_table
from docx.text.paragraph import Paragraph
from crossref_audit import caption_kind, LABEL_RE
from word_properties import effective_para_value, value

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SUB = re.compile(r'^[（(][a-zA-Z][）)]\s*\S')
NOTE = re.compile(r'^(?:表?注(?:\s*\d+)?|数据来源|资料来源)\s*[:：]')
TITLE_PUNCT = re.compile(r'[，。、；：！？（）【】“”‘’《》,;:!?()\[\]]|\.$')


def visible_text(node):
    return ''.join(n.text or '' for n in node.iter(W+'t')).strip()


def is_subtitle(text):
    return bool(SUB.match(text)) and not text.endswith(('。', '！', '？'))


def _cols(table, index):
    widths = [int(n.get(W+'w', '0'))/20 for n in table.findall(W+'tblGrid/'+W+'gridCol')]
    headers = 0
    cells, merges, active = [], [], {}
    for ri, tr in enumerate(table.findall(W+'tr'), 1):
        flag = tr.find(W+'trPr/'+W+'tblHeader')
        if ri == headers+1 and flag is not None and flag.get(W+'val','1').lower() not in ('0','false','off'):
            headers += 1
        row = []
        before = tr.find(W+'trPr/'+W+'gridBefore')
        if before is not None:
            row = ['']*min(len(widths), int(before.get(W+'val','0')))
        for tc in tr.findall(W+'tc'):
            col = len(row)+1
            span = tc.find(W+'tcPr/'+W+'gridSpan')
            n = max(1,min(len(widths),int(span.get(W+'val','1')))) if span is not None else 1
            vm = tc.find(W+'tcPr/'+W+'vMerge')
            if vm is None:
                active.pop(col, None)
            elif vm.get(W+'val') == 'restart':
                active[col] = [ri,col,1]
                merges.append(active[col])
            elif col in active and sum(active[col][::2]) == ri:
                active[col][2] += 1
            row.extend([visible_text(tc)]+['']*(n-1))
        cells.append(row)
    return dict(index=index, grid_pt=widths, rows=len(cells), header_rows=max(1,headers),
                cells=cells, vmerges=[m for m in merges if m[2]>1])


def _section_widths(body):
    # 分节属性出现在该节末尾。倒序遍历才能取得表格所在节的纸宽和页边距。
    widths = {}
    width = None
    for node in reversed(list(body)):
        sec = node if node.tag == W+'sectPr' else node.find(W+'pPr/'+W+'sectPr')
        if sec is not None:
            size, mar = sec.find(W+'pgSz'), sec.find(W+'pgMar')
            width = None
            if size is not None and mar is not None:
                try:
                    total = int(size.get(W+'w'))
                    margins = sum(int(mar.get(W+k)) for k in ('left','right'))
                    gutter = int(mar.get(W+'gutter','0'))
                    cols = sec.find(W+'cols')
                    if cols is None or cols.get(W+'num','1') == '1':
                        width = (total-margins-gutter)/20
                except (TypeError,ValueError):
                    pass
        if node.tag == W+'tbl':
            widths[node]=width
    return widths


def _known_spacing(p, side):
    # 有段前行数、继承段距、自动间距时不按零间距处理。
    if value(p,'spacing',side+'Autospacing','0') not in ('0','false','off'):
        return None
    raw=value(p,'spacing',side+'Lines')
    if raw is not None:
        return 0 if raw=='0' else None
    n=effective_para_value(p,'space_'+side)
    return None if n is None else round(n.pt,2)


def build_groups(doc):
    body=doc.element.body
    widths=_section_widths(body)
    order={t._tbl:i for i,t in enumerate(doc.tables,1)}
    nodes=[n for n in body if n.tag in (W+'tbl',W+'p',W+'sdt',W+'altChunk')]
    groups, subtitles={}, set()
    for pos,n in enumerate(nodes):
        if n.tag!=W+'p':
            continue
        text=visible_text(n)
        match=LABEL_RE.match(text)
        if not match or match['kind']!='表' or caption_kind(Paragraph(n,doc._body), text)!='表':
            continue
        key='表'+match['chapter']+'-'+match['seq']
        start=pos+1
        bodies=[]
        while start<len(nodes):
            sub=nodes[start]
            has_sub=sub.tag==W+'p' and is_subtitle(visible_text(sub))
            if bodies and not has_sub:
                break
            at=start+int(has_sub)
            if at>=len(nodes) or nodes[at] not in order or is_equation_table(nodes[at]):
                break
            if has_sub:
                subtitles.add(sub)
            table=nodes[at]
            data=_cols(table,order[table])
            if has_sub:
                data['subtitle']=visible_text(sub)
            bodies.append(data)
            start=at+1
        if not bodies:
            continue
        notes=[]
        while start<len(nodes) and nodes[start].tag==W+'p' and NOTE.match(visible_text(nodes[start])):
            notes.append(nodes[start])
            start+=1
        kind='other'
        after=0
        before=None
        following=''
        if start<len(nodes) and nodes[start].tag==W+'p':
            p=Paragraph(nodes[start],doc._body)
            following=visible_text(nodes[start])
            if not following:
                kind='blank' if not nodes[start].xpath('.//w:drawing|.//m:oMath|.//w:pict') else 'other'
            elif effective_para_value(p,'outline_level') in range(9) or re.match(r'^(?:第.{1,6}章|\d+(?:\.\d+)+\s)',following):
                kind='heading'
            elif not caption_kind(p,following) and not following.startswith('续上表'):
                kind='body'
                before=_known_spacing(p,'before')
                if notes:
                    after=_known_spacing(Paragraph(notes[-1],doc._body),'after')
        groups[key]=dict(caption=text, bodies=bodies, note=bool(notes),
                         content_width_pt=widths[table], next_kind=kind, next_text=following,
                         spacing_pt=[after,before], no_gap=kind=='body' and before==after==0,
                         punctuation=TITLE_PUNCT.findall(text[match.end():]))
    return groups,subtitles
