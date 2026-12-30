"""从 PDF 页脚、目录和图表题注提取定位信息，单独识别物理空白页。"""
import re
from collections import defaultdict
import pymupdf as fitz


def scan_pdf(path, *, numeric_pages=None):
    # 物理页从 1 起算。印刷页码直接读页脚，不按固定页差推断。
    blank, records, toc, head = [], [], {}, {}
    objects = defaultdict(list)
    with fitz.open(path) as doc:
        for num, page in enumerate(doc, 1):
            width, height = page.rect.width, page.rect.height
            lines = [(line['bbox'], ''.join(span['text'] for span in line['spans']).strip())
                     for block in page.get_text('dict', flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)['blocks']
                     for line in block.get('lines', [])]
            lines = [(box,s) for box,s in lines if s]
            if not lines:
                # 纯图片页、扫描稿和矢量图不依赖可提取文字。非全白页不能当成补白。
                ratio, color = page.get_pixmap(dpi=72, alpha=False).color_topusage()
                if ratio==1 and color==bytes([255,255,255]):
                    blank.append(num)
            labels = [s for (x,y,u,v),s in lines if (y+v)/2>height-65
                      and abs((x+u)/2-width/2)<width*.15 and re.fullmatch(r'[ivxlcdmIVXLCDM]+|[0-9]+',s)]
            label = labels[0] if len(labels)==1 else None
            header = ''.join(re.sub(r'\s+','',s) for (x,y,u,v),s in lines if (y+v)/2<60)
            records.append(dict(physical=num, printed=label, header=header))
            if numeric_pages is not None:
                # 在既有逐页扫描中复用文本层。此临时列表只供数值核查，不在 JSON 留存正文。
                body = [s for (x, y, u, v), s in lines if 63 <= (y + v) / 2 <= height - 58
                        and not (s == label and (y + v) / 2 > height - 65 and abs((x + u) / 2 - width / 2) < width * .15)]
                numeric_pages.append('\n'.join(body))
            if label and label.isdecimal():
                head.setdefault(label,header)
            for (x,y,u,v),s in lines:
                if (y+v)/2<62 or (y+v)/2>height-65:
                    continue
                entry = re.fullmatch(r'(.+?)\s*\.{4,}\s*(\d+|[ivxlcdmIVXLCDM]+)',s)
                if entry:
                    # WPS 会把标题的前半部分单独输出，如“摘”和“要”或章号和章名。
                    left = sorted((a, text) for (a,b,c,d),text in lines
                                  if c <= x and abs((b+d-y-v)/2)<2.5 and x-c<80)
                    title = ''.join(t for _,t in left)+entry.group(1)
                    toc[re.sub(r'\s+','',title)]=entry.group(2)
                    continue
                cap = re.match(r'^([图表])\s*(\d+-\d+)(?:$|\s{2,})',s)
                eq = re.fullmatch(r'[（(](\d+-\d+)[)）]',s)
                key = None
                if cap and (x>width*.193 or len(s)<=7):
                    key=cap.group(1)+cap.group(2)
                if eq and x>width*.73:
                    key='式'+eq.group(1)
                if key:
                    objects[key].append(dict(physical=num,printed=label,top=round(y,1)))
    return dict(blank=blank,records=records,objects=dict(objects),toc=toc,headers=head)


def compare_pdf(base,current):
    def changed(key):
        a,b=base[key],current[key]
        return [[k,v,b[k]] for k,v in a.items() if k in b and v!=b[k]]
    moved, uncertain, low = [], [], []
    for k in sorted(set(base['objects'])|set(current['objects'])):
        a,b = [p['objects'].get(k,[]) for p in (base,current)]
        if len(a)!=1 or len(b)!=1 or not a[0]['printed'] or not b[0]['printed']:
            uncertain.append(k)
            continue
        if a[0]['printed']!=b[0]['printed']:
            moved.append([k,a[0]['printed'],b[0]['printed']])
        # 本模板为 A4。仅将接近页底的表题作为线索，是否跨页由 Word 表格范围核实。
        if k.startswith('表') and b[0]['top']>675:
            low.append([k,b[0]['physical']])
    return dict(physical_count=len(current['records']),reference_count=len(base['records']),
                blank=current['blank'],baseline_blank=base['blank'],moved=moved,
                uncertain=uncertain,low_tables=low,toc_changes=changed('toc'),
                toc_unmatched=sorted(set(base['toc'])^set(current['toc'])),
                header_changes=changed('headers'),missing_headers=sorted(set(base['headers'])-set(current['headers'])),
                printed_sequence_changed=[p['printed'] for p in base['records'] if p['physical'] not in base['blank']]!=
                                         [p['printed'] for p in current['records'] if p['physical'] not in current['blank']])
