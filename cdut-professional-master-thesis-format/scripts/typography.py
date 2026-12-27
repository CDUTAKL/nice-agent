"""只读解析排版来源。所有索引从 1 开始，数值保留 Word 原始单位。"""
from collections import Counter, defaultdict
import re
from zipfile import ZipFile
from lxml import etree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
CJK = re.compile(r'[\u3400-\u9fff\uf900-\ufaff]')
CAP = re.compile(r'^(图|表)\s*(\d+[-－–]\d+)(?=\s|$)')
PARA = ('snapToGrid','autoSpaceDE','autoSpaceDN','kinsoku','overflowPunct',
        'topLinePunct','wordWrap','textAlignment','adjustRightInd')
RUN = ('spacing','w','position','kern','snapToGrid')


def _value(node, key, default=None):
    return default if node is None else node.get(W+key, default)


def _attrs(node):
    return {} if node is None else {ET.QName(k).localname:v for k,v in node.attrib.items()}


def _theme(theme, token, lang):
    # 东亚主题字体可能使用语言对应的补充映射。未指定语言时不猜测具体中文字体。
    if not token.startswith(('major','minor')):
        return None
    group = theme.find('.//'+A+token[:5]+'Font')
    if group is None:
        return None
    east = token.lower().endswith('eastasia')
    node = group.find(A+('ea' if east else 'latin'))
    if node is not None and node.get('typeface'):
        return node.get('typeface')
    script = {'zh-cn':'Hans','zh-sg':'Hans','zh-hans':'Hans','zh-hant':'Hant',
              'zh-tw':'Hant','zh-hk':'Hant','ja-jp':'Jpan','ko-kr':'Hang'}.get(lang.lower())
    if east and script:
        for item in group.findall(A+'font'):
            if item.get('script') == script:
                return item.get('typeface')
    return None


def _chain(styles, key, notes):
    seen = set()
    while key:
        if key in seen or key not in styles:
            notes.add(('样式循环 ' if key in seen else '样式缺失 ')+key)
            break
        seen.add(key)
        yield 'style:'+key, styles[key]
        key = _value(styles[key].find(W+'basedOn'),'val')


def _props(chain, keys):
    out = {}
    for name, props in chain:
        if props is None:
            continue
        for key in keys:
            node = props.find(W+key)
            if node is not None and key not in out:
                out[key] = [_value(node,'val','1'),name]
    return out


def _font(chain, axis, theme, lang):
    for name, prop in chain:
        if prop is None:
            continue
        fonts = prop.find(W+'rFonts')
        token = _value(fonts,axis+'Theme')
        face = _value(fonts,axis)
        if token or face:
            return dict(source=name, face=_theme(theme,token,lang) if token else face,
                        theme=token, literal=face)
    return dict(source='implicit',face=None,theme=None,literal=None)


def _text(node):
    return ''.join(x.text or '' for x in node.iter(W+'t')).strip()


def _objects(body):
    # 仅以相邻图形或真实表格为配对依据，排除正文、目录和编号公式使用的表格。
    nodes = [n for n in body if n.tag in (W+'p',W+'tbl') and
             (_text(n) or n.tag==W+'tbl' or n.find('.//'+W+'drawing') is not None)]
    objects, equations = {}, {}
    for i, item in enumerate(nodes):
        text = _text(item)
        if item.find('.//'+M+'oMath') is not None:
            match = re.search(r'[（(]\s*(\d+-\d+)\s*[）)]$',text)
            if match:
                row = item.find(W+'tr/'+W+'trPr/'+W+'trHeight')
                equations['式'+match[1]] = dict(row=_attrs(row))
        if item.tag!=W+'p':
            continue
        match = CAP.match(text)
        if not match:
            continue
        key = match[1]+re.sub('[-－–]','-',match[2])
        if key.startswith('图') and i:
            shapes = nodes[i-1].findall('.//'+WP+'extent')
            if shapes:
                objects[key] = dict(sizes_pt=[[round(int(s.get(a,'0'))/12700,2) for a in ('cx','cy')]
                                              for s in shapes])
        elif key.startswith('表'):
            # 分表共用主表号，首行取第一块，末行取最后一块。
            from table_groups import is_subtitle
            from equation_checks import is_equation_table
            j=i+1
            rows=[]
            while j<len(nodes):
                has_sub=nodes[j].tag==W+'p' and is_subtitle(_text(nodes[j]))
                if rows and not has_sub:
                    break
                j+=int(has_sub)
                if j>=len(nodes) or nodes[j].tag!=W+'tbl' or is_equation_table(nodes[j]):
                    break
                rows.extend(nodes[j].findall(W+'tr'))
                j+=1
            if rows:
                def cells(row):
                    return [_text(c) for c in row.findall(W+'tc') if _text(c)]
                objects[key] = dict(first=cells(rows[0]),second=cells(rows[1]) if len(rows)>1 else [],last=cells(rows[-1]),rows=len(rows))
        if key in objects:
            objects[key]['caption']=text
    return objects,equations


def inspect_source(path):
    with ZipFile(path) as z:
        def read(name):
            key = 'word/'+name+'.xml'
            if key not in z.namelist():
                return ET.Element('empty')
            return ET.fromstring(z.read(key),parser=ET.XMLParser(resolve_entities=False,no_network=True))
        body = read('document').find(W+'body')
        settings,styles,theme = map(read,('settings','styles','theme/theme1'))
        embedded = sorted(n for n in z.namelist() if n.startswith('word/fonts/'))
    index = {_value(s,'styleId'):s for s in styles.findall(W+'style')}
    defaults = {_value(s,'type'):k for k,s in index.items() if _value(s,'default') in ('true','1','on')}
    def base(key):
        return styles.find(W+'docDefaults/'+W+key+'Default/'+W+key)
    language = _value(settings.find(W+'themeFontLang'),'eastAsia','')
    compat = settings.find(W+'compat')
    modes = [_value(s,'val') for s in settings.iter(W+'compatSetting') if _value(s,'name')=='compatibilityMode']
    options = {} if compat is None else {ET.QName(n).localname:_value(n,'val','1') for n in compat
                                        if isinstance(n.tag,str) and n.tag!=W+'compatSetting'}
    notes = set()
    if None in modes:
        modes = [x or 'unknown' for x in modes]
    if len(set(modes))>1:
        notes.add('兼容模式声明冲突')
    sections = []
    for j,sec in enumerate(body.iter(W+'sectPr'),1):
        sections.append(dict(section=j,grid=_attrs(sec.find(W+'docGrid')),
                             size=_attrs(sec.find(W+'pgSz')),margins=_attrs(sec.find(W+'pgMar'))))
    grids = {tuple(sorted(s['grid'].items())) for s in sections}
    fonts, layout, run_formats = defaultdict(list),defaultdict(list),defaultdict(list)
    section, exact = 1,[]
    for i,p in enumerate(body.iter(W+'p'),1):
        if any(n.tag in (W+'del', W+'txbxContent') for n in p.iterancestors()):
            continue
        pstyle = _value(p.find(W+'pPr/'+W+'pStyle'),'val',defaults.get('paragraph'))
        paragraph = list(_chain(index,pstyle,notes))
        chains = [('direct',p.find(W+'pPr'))]+[(k,s.find(W+'pPr')) for k,s in paragraph]+[('default',base('pPr'))]
        vals = _props(chains,PARA)
        for key in PARA:
            value,origin = vals.get(key,['implicit','implicit'])
            layout[section,key,value,origin].append(i)
        if p.find('.//'+M+'oMath') is not None:
            for origin,prop in chains:
                sp = prop.find(W+'spacing') if prop is not None else None
                if _value(sp,'lineRule') is not None:
                    if _value(sp,'lineRule')=='exact':
                        exact.append(dict(paragraph=i,origin=origin,line_twips=_value(sp,'line')))
                    break
        table = next(p.iterancestors(W+'tbl'),None)
        tid = (_value(table.find(W+'tblPr/'+W+'tblStyle'),'val',defaults.get('table'))
               if table is not None else None)
        for run in p.iter():
            if run.tag not in (W+'r', M+'r') or next(run.iterancestors(W+'p'),None) is not p:
                continue
            text = ''.join(n.text or '' for n in run if n.tag in (W+'t',M+'t')).strip()
            if not text:
                continue
            prop = run.find(W+'rPr')
            char = _value(prop.find(W+'rStyle'),'val') if prop is not None else None
            levels = list(_chain(index,char,notes))+paragraph+list(_chain(index,tid,notes))
            chain = [('direct',prop)]+[(k,s.find(W+'rPr')) for k,s in levels]+[('default',base('rPr'))]
            for key,(v,origin) in _props(chain,RUN).items():
                run_formats[key,v,origin].append(i)
            axes = []
            if CJK.search(text):
                axes.append('eastAsia')
            if re.search('[A-Za-z0-9]',text):
                axes.append('ascii')
            if re.search('[\u00c0-\u024f\u0370-\u03ff]',text):
                axes.append('hAnsi')
            lang = next((_value(v.find(W+'lang'),'eastAsia') for _,v in chain
                         if v is not None and _value(v.find(W+'lang'),'eastAsia')),language)
            for axis in axes:
                result = _font(chain,axis,theme,lang)
                fonts[axis,run.tag==M+'r',*result.values()].append(i)
        if p.find(W+'pPr/'+W+'sectPr') is not None:
            section += 1
    def grouped(mapping,keys):
        return [dict(zip(keys,k),count=len(v),paragraphs=sorted(set(v))) for k,v in mapping.items()]
    font_rows = grouped(fonts,['axis','math','source','face','theme','literal'])
    unresolved = sorted({i for row in font_rows if not row['face'] and row['axis']=='eastAsia'
                         for i in row['paragraphs']})
    objects,eq = _objects(body)
    return dict(compatibility=dict(modes=modes,options=options),embedded=embedded,
                sections=sections,grid_variants=len(grids),math_fixed_spacing=exact,
                punctuation=_value(settings.find(W+'characterSpacingControl'),'val','implicit'),
                paragraph_format=grouped(layout,['section','key','value','source']),
                run_format=grouped(run_formats,['key','value','source']),fonts=font_rows,
                east_asia_unresolved=unresolved,style_notes=sorted(notes),
                objects=objects,equations=eq)


def source_review(data):
    """这些是需要比对的来源差异，并非学校格式违规。保留具体段号以便复核。"""
    findings = []
    if len(data['compatibility']['modes'])!=1:
        findings.append('兼容模式缺失或重复，请在 Word 中核实')
    elif data['compatibility']['modes'][0] not in ('15','16'):
        findings.append('兼容模式 '+data['compatibility']['modes'][0]+'，在副本比较转换前后分页')
    if data['grid_variants']>1:
        findings.append('分节网格有差异，分开核对封面和正文')
    if data['east_asia_unresolved']:
        findings.append('中文字体未解析的段落 '+str(len(data['east_asia_unresolved'])))
    if data['style_notes']:
        findings.extend(data['style_notes'])
    if data['math_fixed_spacing']:
        findings.append('公式所在段使用固定行距 '+str(len(data['math_fixed_spacing']))+' 处')
    for item in data['run_format']:
        default={'spacing':'0','w':'100','position':'0'}.get(item['key'])
        if default is not None and item['value']!=default:
            key=item['key']
            value=item['value']
            if value.lstrip('-').isdigit() and len(value)<10:
                value=(value+'%') if key=='w' else str(int(value)/(20 if key=='spacing' else 2))+' 磅'
            label={'spacing':'字符间距','w':'字符缩放','position':'基线偏移'}[key]
            findings.append(label+' '+value+'，涉及 '+str(len(item['paragraphs']))+' 段')
    return findings


def source_summary(data):
    grid = defaultdict(list)
    for sec in data['sections']:
        cfg=sec['grid']
        pitch=cfg.get('linePitch','')
        val=(str(int(pitch)/20)+' 磅') if pitch.isdigit() and len(pitch)<10 else '未指定'
        desc=cfg.get('type','未指定')+'，行跨度 '+val+'，字符间距原值 '+cfg.get('charSpace','未指定')
        grid[desc].append(str(sec['section']))
    modes='、'.join(data['compatibility']['modes']) or '未指定'
    lines=['兼容模式 '+modes+'，标点压缩设置 '+data['punctuation'],
           '未解析中文字体的段落共 '+str(len(data['east_asia_unresolved']))+' 段']
    for desc,nums in grid.items():
        lines.append('第 '+'、'.join(nums)+' 节的网格为 '+desc)
    labels={'snapToGrid':'对齐到网格','autoSpaceDE':'中西文自动间距','autoSpaceDN':'中文与数字自动间距',
            'kinsoku':'中文行首行尾控制','overflowPunct':'标点溢出边界','wordWrap':'西文单词内换行'}
    for key,title in labels.items():
        counts=Counter()
        for row in data['paragraph_format']:
            if row['key']==key:
                val=row['value']
                label='未显式指定' if val=='implicit' else ('开启' if val in ('true','on','1') else '关闭')
                counts[label]+=row['count']
        lines.append(title+'，'+'，'.join(k+' '+str(v)+' 段' for k,v in counts.items()))
    return lines+source_review(data)
