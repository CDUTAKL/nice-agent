"""将 PDF 中可见的墨迹、对象及字体与 Word 声明分开记录。单位为磅。"""
from collections import Counter, defaultdict
import re
import unicodedata
import pymupdf as fitz
from typography import CJK, source_summary

# PDF 嵌入子集前缀随导出而变，同一字体不能因此被报成两种字体。
def face(name):
    return re.sub(r'^[A-Z]{6}\+', '', name)


def clean(text):
    return re.sub(r'[^a-z0-9\u3400-\u9fff]','',unicodedata.normalize('NFKC',text).lower())


def _page(p, label):
    lines,fonts = [],defaultdict(Counter)
    for block in p.get_text('dict',flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)['blocks']:
        for line in block.get('lines',[]):
            spans = line['spans']
            txt = ''.join(x['text'] for x in spans).strip()
            if not txt:
                continue
            lines.append((line['bbox'],txt,spans))
            for s in spans:
                name=face(s['font'])
                script = 'math' if 'math' in name.lower() else ('chinese' if CJK.search(s['text']) else 'other')
                fonts[script][name]+=len(s['text'].strip())
    return dict(physical=p.number+1,printed=label,fonts=dict(fonts),lines=lines,ink=p.get_bboxlog(),
                width=p.rect.width,height=p.rect.height)


def _figure(page, top, spec, bound=0):
    # 对内嵌位图使用图像框。矢量 SVG 可能被 Word 拆为大量路径，核查路径群的实际覆盖范围。
    bottom = top if top is not None else page['height']-65
    for kind,(x,y,u,v) in page['ink']:
        if kind=='fill-image' and v-y>18 and u-x>38 and y>=bound-3 and v<=bottom+5 and bottom-v<42:
            return 'bitmap'
    h = max((v for u,v in spec.get('sizes_pt',[])),default=240)
    edges = [(x,y,u,v) for kind,(x,y,u,v) in page['ink'] if kind.endswith('path')
             and max(bound,bottom-h-24,60)<=y<v<=bottom+4 and u>x and v-y>1]
    if edges:
        w=max(e[2] for e in edges)-min(e[0] for e in edges)
        height=max(e[3] for e in edges)-min(e[1] for e in edges)
        if (len(edges)>=6 or any(u-x>80 and v-y>35 for x,y,u,v in edges)) and w>55 and height>min(.45*h,60) and bottom-max(e[3] for e in edges)<40:
            return 'vector'
    return None


def footprint(page,nxt,top,spec,bound,kind):
    """测量可见印迹；缺少对应证据时不以源尺寸推算实际高度。"""
    sizes=spec.get('sizes_pt',[])
    h=max((v for u,v in sizes),default=240)
    boxes=[]
    for tag,b in page['ink']:
        x,y,u,v=b
        if kind=='bitmap' and tag=='fill-image' and v-y>18 and u-x>38 and y>=bound-3 and -5<=top-v<42:
            boxes.append(b)
        elif kind=='vector' and tag.endswith('path') and max(bound,top-h-24,60)<=y<v<=top+4 and u>x and v-y>1:
            boxes.append(b)
    def union(items):
        if items:
            return [round(fn(b[i] for b in items),2) for i,fn in enumerate((min,min,max,max))]
    caption=[b for b,txt,_ in page['lines'] if abs(b[1]-top)<2]
    note=[]
    expected=clean(spec.get('caption',''))
    consumed=''.join(clean(t) for b,t,_ in page['lines'] if abs(b[1]-top)<2)
    end=max((b[3] for b in caption),default=top)
    for b,txt,sp in sorted(page['lines'],key=lambda r:r[0][1]):
        if b[1]<=top+2:continue
        if b[1]-end>12:break
        if not note and expected and consumed!=expected and clean(txt) and (consumed+clean(txt)) in expected:
            caption.append(b)
            consumed+=clean(txt)
        elif re.match(r'^\s*(?:图)?注\s*[：:]',txt) or (note and b[1]-end<6 and max(i['size'] for i in sp)<=11 and not re.match('^[图表]',txt)):
            note.append(b)
        else:break
        end=b[3]
    next_note=bool(nxt and any(60<b[1]<125 and re.match(r'^(图)?注\s*[：:]',txt) for b,txt,_ in nxt['lines']))
    total=union(boxes+caption+note) if boxes and caption else None
    return dict(image=union(boxes),caption=union(caption),note=union(note),source_pt=sizes,
                height_pt=round(total[3]-total[1],2) if total else None,
                review=not total or next_note or bool(note) or bool(expected and expected!=consumed),
                possible_next_note=next_note)


def _match(page,cells,lo,hi):
    # 合并单元格和多行表头的 PDF 阅读顺序可能不同，按不同单元格的内容取证。
    candidates = {clean(c) for c in cells if clean(c)}
    if not candidates:
        return False
    text = ''.join(clean(t) for (_,y,_,v),t,_ in page['lines'] if lo<=(y+v)/2<=hi)
    return sum(c in text for c in candidates)>=max(1,len(candidates)*.6)


def _table(page,nxt,top,spec):
    first = spec.get('first',[])
    last = spec.get('last',[])
    end = page['height']-60
    # 表头字形映射偶有缺失。必须同时匹配顶线、部分表头和下一行，
    # 不以单独一条横线或远处的同名表头推断对象所在页。
    def starts(p,y):
        if _match(p,first,y+9,min(y+85,p['height']-60)):
            return True
        border=any(kind.endswith('path') and y+7<b<y+40 and u-x>60 and v-b<3
                   for kind,(x,b,u,v) in p['ink'])
        return border and any(_match(p,[cell],y+9,y+55) for cell in first) and _match(
            p,spec.get('second',[]),y+9,min(y+100,p['height']-55))
    start = starts(page,top)
    status = 'same_page' if start else 'unresolved'
    if not start and nxt and starts(nxt,55):
        status = 'separated'
    tail = 'unresolved'
    if _match(page,last,top+9,end):
        tail = 'same_page'
    elif nxt and _match(nxt,last,58,nxt['height']-60):
        tail = 'next_page'
    return dict(status=status,last_row=tail)


def _ink_band(pix, mask, scale, lower_neighbor):
    """仅在正文截界处排除与算式明显分离、触底的下一行短残片。原始边界另存。"""
    width = pix.stride
    rows = [mask[i:i+width] for i in range(0, len(mask), width)]
    dark = [i for i, row in enumerate(rows) if 1 in row]
    if not dark:
        return None
    first, last = dark[0], dark[-1]
    trimmed = False
    if lower_neighbor and last >= len(rows)-2:
        for above, below in reversed(list(zip(dark, dark[1:]))):
            if (last-below+1)/scale > 5:
                break
            if (below-above-1)/scale >= 5.5 and (above-first+1)/scale >= 7:
                last, trimmed = above, True
                break
    xs = [x for x, col in enumerate(zip(*rows[first:last+1])) if any(col)]
    spaces = [round((v-u-1)/scale, 2) for u,v in zip(xs, xs[1:]) if (v-u-1)/scale >= 10]
    return ((pix.y+first)/scale, (pix.y+last+1)/scale,
            (pix.x+(xs[0]+xs[-1]+1)/2)/scale, spaces, trimmed)


def _equation(p, page, key, top):
    # 用右侧编号确定纵向中心。去掉编号本身、上下正文与页眉页脚。
    numbers=[b for b,t,_ in page['lines'] if abs(b[1]-top)<1.5 and
             re.fullmatch(r'[（(]'+re.escape(key[1:])+r'[）)]',t)]
    if len(numbers)!=1:
        return dict(status='unresolved',risks=['编号定位不唯一'])
    x,y,u,v=numbers[0]
    center=(y+v)/2
    left,right=page['width']*.115,x-5
    lo,hi=max(0,center-46),min(page['height'],center+46)
    for (a,b,c,d),txt,spans in page['lines']:
        if c<=left or a>=right:
            continue
        # 含行内公式的正文行框可能高达 45 pt，用普通文字本身确定邻界。
        for span in spans:
            if not (CJK.search(span['text']) or len(span['text'])>40 or
                    re.fullmatch(r'[（(]\d+-\d+[)）]',span['text'])):
                continue
            _,sy,_,ey=span['bbox']
            mid=(sy+ey)/2
            if mid<center-10:
                lo=max(lo,mid+span['size']*.55)
            if mid>center+10:
                hi=min(hi,mid-span['size']*.55)
    ink=[]
    for kind,(a,b,c,d) in page['ink']:
        if (kind in ('fill-text','stroke-text','fill-path','stroke-path') and
                a>=left-1 and c<=right+1 and lo<(b+d)/2<hi and 0<d-b<80 and c>a):
            ink.append((a,b,c,d))
    if not ink or lo>=hi:
        return dict(status='unresolved',risks=['无可定位公式墨迹'])
    # 只合并离编号中心最近的文字与相邻上下标、根号、分式和求和符号。
    parts=[]
    for a,b,c,d in sorted(ink,key=lambda r:r[1]):
        if not parts or b>parts[-1][3]+5.0:
            parts.append([a,b,c,d])
        else:
            group=parts[-1]
            group[0]=min(group[0],a)
            group[2]=max(group[2],c)
            group[3]=max(group[3],d)
    a,b,c,d=min(parts,key=lambda r:max(0,r[1]-center,center-r[3]))
    if b>center+8 or d<center-8:
        return dict(status='unresolved',risks=['公式与编号错位或内容缺失'])
    # 字体的行框含额外留白。以 288 dpi 重绘灰度墨迹，量取实际高度，
    # 独立对照内容流的绘制范围，发现被裁剪、遮挡或触及裁切边缘的上下端。
    scale=4
    clip=fitz.Rect(max(left,a-1),max(lo,b-1),min(right,c+1),min(hi,d+1))
    if clip.is_empty:
        return dict(status='unresolved',risks=['可测区域为空'])
    pix=p.get_pixmap(matrix=fitz.Matrix(scale,scale),clip=clip,colorspace=fitz.csGRAY,alpha=False,annots=False)
    pixels=pix.samples
    mask=pixels.translate(bytes([1]*200+[0]*56))
    band=_ink_band(pix,mask,scale,hi<center+46 and clip.y1>=hi-.1)
    if not band:
        return dict(status='unresolved',risks=['绘制区域全白'])
    start,end,middle,spaces,trimmed=band
    raw_end=d
    if trimmed:
        d=end
    risks=[]
    for gap,where in [(start-b,'上'),(d-end,'下')]:
        if gap>2.6:
            risks.append(where+'缘墨迹短于绘制范围')
    if start<=lo+.35 or end>=hi-.35:
        risks.append('触及相邻内容或测量边界')
    names=sorted({face(s['font']) for _,_,spans in page['lines'] for s in spans
                  if a-2<=s['bbox'][0]<right and start-1<=(s['bbox'][1]+s['bbox'][3])/2<=end+1})
    return dict(status='review' if risks else 'measured',height_pt=round(end-start,2),
                ink_pt=[round(start,2),round(end,2)],draw_pt=[round(b,2),round(d,2)],
                fonts=names,risks=risks,neighbor_trimmed=trimmed,raw_draw_bottom_pt=round(raw_end,2),
                number_right_pt=round(u,3),ink_center_from_page_pt=round(middle-page['width']/2,2),
                wide_gaps_pt=spaces)


def scan_render(path,scan,source):
    # 单空格、半角连字符变体或 PDF 导出拆行有时令题注解析失败。
    # 此时只按 Word 中的完整题注补定位，禁止拿正文中的引用冒充题注。
    recovered=defaultdict(list)
    absent={clean(v['caption']):k for k,v in source['objects'].items()
            if k not in scan['objects'] and v.get('caption')}
    if absent:
        with fitz.open(path) as doc:
            for i,p in enumerate(doc):
                for block in p.get_text('dict',flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)['blocks']:
                    for line in block.get('lines',[]):
                        k=absent.get(clean(''.join(s['text'] for s in line['spans'])))
                        if k:
                            recovered[k].append(dict(physical=i+1,printed=scan['records'][i]['printed'],
                                                     top=round(line['bbox'][1],1)))
    by_page=defaultdict(list)
    result={}
    for key in sorted(set(scan['objects'])|set(source['objects'])|set(source['equations'])):
        loc=scan['objects'].get(key,recovered.get(key,[]))
        if len(loc)!=1:
            result[key]=dict(status='unresolved',reason='未提取或定位不唯一')
        else:
            by_page[loc[0]['physical']].append((key,loc[0]))
    fonts=[]
    with fitz.open(path) as doc:
        def get(num):
            if 1<=num<=len(doc):
                return _page(doc[num-1],scan['records'][num-1]['printed'])
        prev,cur=None,get(1)
        for num in range(1,len(doc)+1):
            nxt=get(num+1)
            fonts.append({k:cur[k] for k in ('physical','printed','fonts')})
            last_fig=0
            for key,loc in sorted(by_page[num],key=lambda pair:pair[1]['top']):
                top=loc['top']
                spec=source['objects'].get(key,{})
                if key.startswith('式'):
                    row=_equation(doc[num-1],cur,key,top)
                    if prev and top<135:
                        tail=sorted((b[1],b[0],t) for b,t,_ in prev['lines']
                                    if prev['height']-160<b[1]<prev['height']-65 and CJK.search(t))
                        row['previous_page_tail']=''.join(t for _,_,t in tail)[-90:]
                elif key.startswith('表'):
                    row=_table(cur,nxt,top,spec)
                else:
                    kind=_figure(cur,top,spec,last_fig)
                    row=dict(status='same_page' if kind else 'unresolved',evidence=kind)
                    if not kind and prev and top<160 and _figure(prev,None,spec):
                        row['status']='separated'
                    row["footprint"]=footprint(cur,nxt,top,spec,last_fig,kind)
                    last_fig=top
                result[key]=dict(loc,**row)
            prev,cur=cur,nxt
    probe=dict(objects=result,fonts=fonts,formula_scope='右侧带章序编号的独立公式，未含行内公式')
    recount(probe)
    return probe


def recount(probe):
    result=probe['objects']
    counts={k:Counter(v['status'] for key,v in result.items() if key.startswith(k)) for k in '图表式'}
    issues=[]
    for key,row in result.items():
        if row['status'] not in ('same_page','measured'):
            issues.append([key,row['status']])
        if row.get('last_row') in ('next_page','unresolved'):
            issues.append([key,'tail_'+row['last_row']])
    probe.update(counts=counts,issues=issues)


def compare_render(base,current):
    # 用页脚配对，避免目录补白把全部正文错开一页。重复页码不参与自动归因。
    def unique(doc):
        pages=defaultdict(list)
        for row in doc['fonts']:
            if row['printed']:
                pages[row['printed']].append(row)
        return {k:v[0]['fonts'] for k,v in pages.items() if len(v)==1}
    a,b=unique(base),unique(current)
    fonts=[]
    for label,x in a.items():
        if label not in b:
            continue
        for cat in ('chinese','math','other'):
            left=sorted(x.get(cat,{}))
            right=sorted(b[label].get(cat,{}))
            if left!=right:
                fonts.append(dict(printed=label,script=cat,reference=left,current=right))
    equations=[]
    for key,item in base['objects'].items():
        other=current['objects'].get(key,{})
        if 'height_pt' in item and 'height_pt' in other:
            h,j=item['height_pt'],other['height_pt']
            equations.append(dict(key=key,reference_pt=h,current_pt=j,delta_pt=round(j-h,2),
                                  reference_fonts=item['fonts'],current_fonts=other['fonts'],
                                  review=abs(j-h)>=max(3,h*.25)))
    return dict(font_changes=fonts,paired_pages=len(a.keys()&b.keys()),equations=equations)


def font_evidence(render,source,default_math):
    """分开报告声明和输出。PDF 字体名或字形编码不同只能说明渲染有差异。"""
    families=Counter()
    for p in render['fonts']:
        families.update(p['fonts'].get('chinese',{}))
    math=Counter()
    for key,item in render['objects'].items():
        if key.startswith('式'):
            math.update(item.get('fonts',[]))
    declared=sorted({r['face'] for r in source['fonts'] if r['axis']=='eastAsia'
                     and not r['math'] and r['face']})
    aliases={'宋体':'simsun','黑体':'simhei','楷体':'kaiti','仿宋':'fangsong'}
    def normal(name):
        return re.sub(r'[\s_-]','',name).lower()
    def present(name, pool):
        return any(normal(n) in (normal(name),aliases.get(name)) for n in pool)
    absent=[name for name in declared if not present(name,families)]
    return dict(chinese_declared=declared,chinese_observed=families,unmatched=absent,
                math_default=default_math,equation_font_counts=math,
                math_default_not_observed=bool(default_math and math and not present(default_math,math)))


def render_review(info):
    r=info['render']
    findings=[]
    if r['issues']:
        reasons={'tail_next_page':'表尾移至下一页','tail_unresolved':'表尾待确认','separated':'疑似题注分离',
                 'unresolved':'未能可靠定位','review':'上下边界待复核'}
        findings.extend(k+' '+reasons.get(v,v) for k,v in r['issues'])
    if not r['objects']:
        findings.append('未定位编号对象，请核实扫描件或编号方式')
    if r['font_evidence']['unmatched'] or r['font_evidence']['math_default_not_observed']:
        findings.append('部分声明字体未在对应区域匹配，核对实际渲染与字体别名')
    delta=info.get('render_delta',{})
    if delta.get('font_changes'):
        findings.append('按印刷页核对字体差异，详见 render_delta.font_changes')
    changes=[e['key'] for e in delta.get('equations',[]) if e['review']]
    if changes:
        findings.append('公式高度变化较大，请目测 '+'、'.join(changes))
    return findings


def render_summary(info):
    r=info['render']
    f=r['font_evidence']
    return ['中文区域字体 '+'、'.join(f['chinese_observed']),
            '编号公式区域字体 '+'、'.join(f['equation_font_counts']),
            '图表及公式测量 '+str({k:dict(v) for k,v in r['counts'].items()}),
            '公式高度按可见墨迹计，单位为磅。高度差本身不能证明截断。']+render_review(info)


def detail_report(info):
    """输出与 JSON 一一对应的中文对象清单，便于在 Windows 只看重点位置。"""
    render=info['render']
    sources=info['typography']
    delta=info.get('render_delta',{})
    def order(k):
        return [k[0]]+[int(s) for s in re.findall(r'\d+',k)]
    status={'same_page':'同页','separated':'疑似分离','unresolved':'需复核',
            'measured':'已测量','review':'需复核','next_page':'下一页'}
    out=['# 排版与对象复核清单','','## 字体、网格和兼容模式','']
    out.extend('- '+line for line in source_summary(sources))
    evidence=render['font_evidence']
    out.extend(['','中文字体声明为 '+ '、'.join(evidence['chinese_declared'])+'。PDF 中文区域检测到 '+
                '、'.join(evidence['chinese_observed'])+'。','',
                '公式默认字体为 '+str(evidence['math_default'] or '未指定')+'。实测字体见下表。PDF 字体名不同可能与字体别名、混排或替代有关。',
                '','## 需要复核的项目',''])
    out.extend('- '+s for s in (render_review(info) or ['对象位置和公式边界未触发自动提示。']))
    out.extend(['','## 图题及表题','','物理页从文件第 1 张起算。表尾单列，表头同页仍可能发生拆表。',
                '','|编号|物理页|页脚|图或表头|表尾|识别依据|','|---|---:|---:|---|---|---|'])
    eq=[]
    refs={e['key']:e for e in delta.get('equations',[])}
    for k in sorted(render['objects'],key=order):
        item=render['objects'][k]
        tag=status.get(item['status'],'需复核')
        prefix=f"|{k}|{item.get('physical','—')}|{item.get('printed') or '—'}|"
        if k.startswith('式'):
            ref=refs.get(k,{})
            note='、'.join(item.get('risks',[])) or item.get('reason',tag)
            if ref.get('review'):
                note+='，高度差需复核'
            eq.append(prefix+f"{item.get('height_pt','—')}|{ref.get('reference_pt','—')}|"+
                      f"{ref.get('delta_pt','—')}|{note}|"+'、'.join(item.get('fonts',[]))+'|')
        else:
            reason={'bitmap':'位图','vector':'矢量路径'}.get(item.get('evidence'),
                                                    '单元格文字' if k.startswith('表') else '需复核')
            out.append(prefix+f"{tag}|{status.get(item.get('last_row'),'—')}|{reason}|")
    out.extend(['','## 编号公式','','高度为 288 dpi 下的可见墨迹高度，单位为磅。差值为当前减基准。行内公式不包含在这张表中。',
                '','|编号|物理页|页脚|当前|基准|差值|检查|当前区域字体|','|---|---:|---:|---:|---:|---:|---|---|',*eq])
    return '\n'.join(out)+'\n'
