"""把分节、页码、真实印迹与邻近的手动分页一起报告。物理页从 1 起算。"""
import re
import zipfile
from lxml import etree as ET
import pymupdf as fitz
from school22 import back_title

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def compact(text):
    return re.sub(r'\s+', '', text)


def structure(src):
    sections, fields, breaks = [], [], []
    with zipfile.ZipFile(src) as z:
        settings = ET.fromstring(z.read('word/settings.xml'))
        odd = settings.find(W+'evenAndOddHeaders')
        native = odd is not None and odd.get(W+'val', '1').lower() not in ('false','off','0')
        for name in sorted(z.namelist()):
            if not re.fullmatch(r'word/header\d+\.xml',name):
                continue
            header = ET.fromstring(z.read(name))
            code = ' '.join(i.text or '' for i in header.iter(W+'instrText'))
            code += ' '+' '.join(i.get(W+'instr','') for i in header.iter(W+'fldSimple'))
            if re.search(r'\bIF\b',code,re.I) and re.search(r'\bPAGE\b',code,re.I):
                fields.append(name)
        body = ET.fromstring(z.read('word/document.xml')).find(W+'body')
        start = 0
        first_heading = None
        for num, item in enumerate(body):
            if any(i.get(W+'type')=='page' for i in item.iter(W+'br')):
                breaks.append([num,compact(''.join(i.text or '' for i in item.iter(W+'t')))[:36]])
            text=compact(''.join(i.text or '' for i in item.iter(W+'t')))
            if first_heading is None and re.match('^第[一1]章',text) and not re.search(r'\d$',text):
                first_heading=dict(block=num,section=len(sections)+1,
                                   page_break_before=any(x.get(W+'val','1') not in ('0','false','off') for x in item.findall(W+'pPr/'+W+'pageBreakBefore')))
            sec = item if item.tag==W+'sectPr' else item.find(W+'pPr/'+W+'sectPr')
            if sec is None:
                continue
            def attr(key,prop,default=None):
                node = sec.find(W+key)
                return node.get(W+prop,default) if node is not None else default
            sections.append(dict(section=len(sections)+1,first_block=start,end_block=num,
                                 kind=attr('type','val','nextPage'),fmt=attr('pgNumType','fmt'),
                                 restart=attr('pgNumType','start'),
                                 header_types=[v.get(W+'type') for v in sec.findall(W+'headerReference')]))
            start = num+1
    return dict(body_heading=first_heading,native=native,conditional_headers=fields,sections=sections,manual_breaks=breaks)


def inspect_pages(src,pdf,scan):
    info=structure(src)
    starts, sparse, headers, risks = {}, [], [], []
    with fitz.open(pdf) as doc:
        for page,row in zip(doc,scan['records']):
            i=page.number+1
            label=row['printed']
            if label and re.fullmatch(r'\d+',row['header']):
                headers.append(i)
            if not label or not label.isdecimal():
                continue
            rect=fitz.Rect(0,60,page.rect.width,page.rect.height-72)
            text=compact(page.get_text(clip=rect))
            # 排除普通句内的章号引用。续行标题允许换行。
            title=page.get_text(clip=rect).strip().splitlines()
            m=re.match(r'^(第[一二三四五六七八九十0-9]+章)',text)
            head=None
            for j in range(1,min(4,len(title))+1):
                head=back_title(''.join(title[:j]))
                if head:
                    break
            if title and m and not re.search(r'[。；，]',title[0]):
                head=m[1]
            if head:
                starts.setdefault(head,dict(page=i,printed=label))
            ink=[fitz.Rect(box)&rect for kind,box in page.get_bboxlog()
                 if kind.startswith(('fill','stroke')) and fitz.Rect(box).get_area()<.95*rect.get_area()]
            boxes=[box for box in ink if not box.is_empty]
            if not boxes:
                sparse.append([i,'无正文印迹'])
            elif max(v.y1 for v in boxes)-min(v.y0 for v in boxes)<120 and re.search(r'[（(]\d+-\d+[）)]',text):
                sparse.append([i,'疑似孤式'])
    if headers:risks.append('数字页眉')
    if info['conditional_headers']:risks.append('条件页眉须双端验算')
    if sparse:risks.append('检查孤式、空页及相邻硬分页')
    first=starts.get('第1章') or starts.get('第一章')
    if first and first['printed']!='1':risks.append('第一章印刷页码非1')
    if not first:risks.append('第一章未定位')
    if first:
        sequence=scan['records'][first['page']-1:]
        info['number_errors']=[r['physical'] for j,r in enumerate(sequence,1) if r['printed']!=str(j)]
        info['repeat_headers']=[b['physical'] for a,b in zip(sequence,sequence[1:])
                                if not b['header'] or a['header']==b['header']]
        if info['number_errors']:risks.append('正文页码断序')
        if info['repeat_headers']:risks.append('相邻页眉重复或缺失')
        if info['body_heading']:
            sec=info['sections'][info['body_heading']['section']-1]
            info['body_heading'].update(first,kind=sec['kind'],restart=sec['restart'])
            if sec['restart']!='1':risks.append('正文节未显式重启页码')
    info.update(chapters=starts,sparse=sparse,numeric_headers=headers,risks=risks)
    return info
