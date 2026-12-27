"""校规补充审计。批注 ID 从零开始，修订只写入经过定位的副本。"""
from pathlib import Path
import zipfile, io, os, re, hashlib
from lxml import etree as E
from docx import Document
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from docx.text.run import Run
import school_details as sd
from equation_checks import is_equation_table, leader_hint, table_displays
from table_groups import build_groups, TITLE_PUNCT
from word_properties import protected_blocks
import audit_docx as au

BASE=Path(__file__).resolve().parents[1]
TEMPLATE_SHA='8ecbda2ce5c8eb9f7f2a9120db1c64fde7d49c2655cd8595d705634a82e6cb4b'
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

TEMPLATE_HASHES = frozenset({
    TEMPLATE_SHA,
    "1776d9087fd3afbb5156cadf0c3cf4394c6ab03a318600eac5be653b645ef4fd",
})


def rules(template_path=None):
    """只从用户本地的已核实原件取批注。显式指定了版本时不回退到别的文件。"""
    selected = template_path if template_path is not None else os.environ.get('CDUT_TEMPLATE')
    path = (Path(selected).expanduser() if selected is not None
            else BASE / 'assets/cdut-professional-master-20230905.docx')
    if not path.is_file():
        raise FileNotFoundError('找不到学校模板，请指定本地模板文件或设置 CDUT_TEMPLATE')
    source = path.read_bytes()
    if hashlib.sha256(source).hexdigest() not in TEMPLATE_HASHES:
        raise ValueError('学校模板版本不匹配，请使用已验证的原始模板')
    with zipfile.ZipFile(io.BytesIO(source)) as z:
        notes = E.fromstring(z.read('word/comments.xml'))
    data={int(n.get(W+'id')):dict(批注=''.join(n.itertext()),对象数=0,提示=[]) for n in notes}
    if set(data)!=set(range(42)):
        raise ValueError('批注不完整')
    return data

# 各类段落的字号、倍数行距、段前段后。封面和域内部的差异只报告。
SIZE=[9,14,14,14,14,14,22,16,14,14,14,15,15,12,12,15,15,12,12,18,18,15,12,9,10.5,9,None,14,None,10.5,9,12,None,10.5,18,12,18,12,18,18,10.5,18]
BACK={'结论':34,'致谢':36,'参考文献':38,'在读期间发表的学术论文与研究成果':39,'附录':41}
def role(p,i,rows,section):
    t=p.text.strip()
    c=au.normalized(t)
    if section>=6 and au.is_formula_paragraph(p):return 'formula'
    if not c:return None
    if au.is_toc_entry(p) and c!='目录':return 'toc'
    if section<=1:
        if c.startswith(('分类号','UDC','学校代码','学号','密级')):return 1 if section==0 else 5
        if c.startswith('答辩委员会主席'):return 3 if section==0 else 9
        if re.fullmatch(r'[0-9×Xx_〇零一二三四五六七八九十年月]+',c) and '月' in c:return 4 if section==0 else 10
        if c=='专业学位硕士学位论文':return None
        if section==0:return 2
        if c.startswith('作者姓名'):return 7
        if c.startswith(('指导','申请','论文提交','学位授予','类别','答辩日期')):return 8
        # 短题名和长姓名都很常见；身份由扉页中的先后关系确定。
        if c=='论文题目':return 6
        return 7 if rows==6 else 6
    if section in (2,):return None
    if c=='摘要':return 12
    if c.lower()=='abstract':return 16
    if c=='目录':return 19
    if section==3:return 14 if c.startswith('关键词') else (11 if rows=='start' else 13)
    if section==4:return 18 if c.lower().startswith('keywords') else (15 if rows=='start' else 17)
    if section==5:return 'toc'
    if re.match(r'^[（(][a-z][)）]',t) and au.effective_para_value(p,'alignment')==au.ALIGNMENTS['center']:
        return 'subfigure'
    if c in BACK:return BACK[c]
    if c.startswith('附录') and len(c)<=3:return 41
    lvl=au.effective_para_value(p,'outline_level')
    kind=au.paragraph_kind(t,p)
    if kind=='caption':return 24 if c.startswith('表') else 29
    if kind=='continuation_label':return 33
    if kind and kind.startswith('heading'):return [20,21,27,31][int(kind[-1])-1]
    if lvl in (0,1,2,3):return [20,21,27,31][lvl]
    if re.match(r'^(注|数据来源|图片来源)[:：]',c):return 30 if rows==29 or c.startswith('图片') else 25
    return {34:35,36:37,38:'ref',39:40,41:'appendix'}.get(rows,22)

def inspect(src,pdf=None,output=None,*,template_path=None):
    data=rules(template_path)
    if output and (Path(output).exists() or Path(output).is_symlink()):
        raise FileExistsError('修订输出已存在，请使用新的副本路径')
    if output and sha(src) in TEMPLATE_HASHES:
        raise ValueError('学校模板只用于核对，不能作为修复对象')
    changes=[]
    doc=Document(src)
    groups, subtitles=build_groups(doc)
    no_leader=[]
    guarded=(sd.field_paragraphs(doc) | protected_blocks(doc.element.body)) if output else set()
    for row in data.values():
        row['定位']=[]
    def located(k,loc):
        data[k]['对象数']+=1
        data[k]['定位'].append(loc)

    def note(k,loc,key,want,got):
        data[k]['提示'].append([loc,key,want,got])
    def check(p,n,tag,*,editable=True):
        special={'toc':(19,12),'cell':(24,10.5),'ref':(38,10.5),'appendix':(41,10.5)}
        k,sz=special[tag] if tag in special else (tag,SIZE[tag])
        located(k,n)
        t=p.text.strip()
        head=tag in (6,11,19,20,21,24,27,29,33,34,36,38,39,41)
        cn='楷体' if k==31 else '黑体' if head else '宋体'
        if k in (14,18):
            sd.check_keywords(p,k,n,note)
        if k in (4,10) and not re.fullmatch(r'[0-9]{4}年(?:0?[1-9]|1[0-2])月',au.normalized(t)):
            note(k,n,'日期','用阿拉伯数字填写年月','占位符或年月格式待核')
        if k==17 and sd.english_spacing(t):note(k,n,'英文标点后空格','半角空格','疑似缺失')
        if tag in (24,29) and ((tag==24 and TITLE_PUNCT.search(t)) or not re.match(r'^[图表]\s*\d+[-－—]\d+(?:　|  )(?=\S)[^。，；：！？、,;:!?]+(?<!\.)$',t)):
            note(k,n,'编号空格或标点','1 汉字空格或 2 半角空格，题名无标点','复核')
        if tag in (20,21,27,31) and re.match(r'^(第\s*\d+\s*章|\d+\.)',t):
            pat=r'^第\s*\d+\s*章(?:　|  )\S' if k==20 else r'^\d+(?:\.\d+)+ \S'
            if not re.match(pat,t):note(k,n,'标题间隔','按批注','复核')
        if tag in (12,19,34,36,41) and len(au.normalized(t))==2 and not re.fullmatch(r'\S(?:　|  )\S',t):
            note(k,n,'标题间隔','全角或两个半角空格','复核')
        if tag in (12,16,20,21,27,31,34,36,38,39,41):
            lvl=au.effective_para_value(p,'outline_level')
            target={21:1,27:2,31:3}.get(k,0)
            if lvl is not None and lvl!=target:note(k,n,'大纲级别',target+1,lvl+1)
        # 只对有充分上下文的段落进行局部修复，不对封面、脚注、引用或公式做推断。
        allow = bool(output and editable and p._p not in guarded and (
            tag in (11,12,13,14,15,16,17,18,19,20,21,27,31,34,36,39,41,'toc','cell',24,29,25,30)
            or (tag in (22,35,37) and len(t)>=15)))
        if tag=='toc' and not au.is_toc_entry(p):
            allow=False
        if tag in (24,29) and not n.endswith('相邻'):
            allow=False
        if allow and p._p.xpath('.//w:fldChar|.//w:instrText|.//w:fldSimple|.//w:ins|.//w:del|'
                                './/w:moveFrom|.//w:moveTo|.//w:hyperlink|.//m:oMath|.//w:drawing|'
                                './/w:object|.//w:sdt|.//w:rPrChange|.//w:pPrChange'):
            allow=False
        if tag in (14,18):
            for side in ('before','after'):
                actual=sd.keyword_spacing(p,side)
                if actual!='100':
                    prop=side+'Lines'
                    note(k,n,prop,'1 行',actual)
                    if allow and actual.isdecimal():
                        spacing=p._p.get_or_add_pPr().get_or_add_spacing()
                        spacing.set(W+prop,'100')
                        changes.append([n,prop,actual,'100'])
        if tag!='cell':
            line=1.5 if k==21 else 1.25 if tag in (13,17,22,27,31,35,37,'ref','toc',40,'appendix') else 1.
            before,after={12:(18,18),16:(18,18),19:(24,18),21:(18,12),27:(12,9),31:(12,6),24:(3,3),29:(3,3),33:(3,3)}.get(tag,(12,3) if tag in (20,34,36,38,39,41) else (0,0))
            for prop,want in [('line_spacing',line),('space_before',before),('space_after',after)]:
                if tag in (14,18,40,'appendix') and prop!='line_spacing':continue
                actual=au.effective_para_value(p,prop)
                if actual is None:continue
                multi=prop=='line_spacing'
                if multi and not isinstance(actual,float):
                    if not (p._p.xpath('.//m:oMath') and actual.pt>=18 and au.property_value(p,'spacing','lineRule')=='atLeast'):
                        note(k,n,prop,want,'磅值行距')
                    continue
                got=actual if multi else actual.pt
                if abs(got-want)>(.5/240 if multi else .5):
                    note(k,n,prop,want,got)
                    if allow and tag in (12,14,16,18,19,20,21,24,25,27,29,30,31,34,36,38,39,41) and not p._p.xpath('.//w:br'):
                        setattr(p.paragraph_format,prop,float(want) if multi else Pt(want))
                        changes.append([n,prop,got,want])
        if tag not in ('cell',33,40,'appendix'):
            want=2 if tag in (13,17,22,25,30,35,37) else -1 if tag=='ref' else 14 if tag in (3,9) else 0
            ind=au.indent_chars(p,font_pt=sz)
            if ind is not None and abs(ind-want)>.06:
                note(k,n,'首行缩进（字符）',want,ind)
            align=au.effective_para_value(p,'alignment')
            expected='center' if tag in (4,6,7,10,11,12,15,16,19,20,24,29,34,36,38,39,41) else 'left' if tag in ('ref',23) else 'justify'
            if align is not None and align!=au.ALIGNMENTS[expected]:
                note(k,n,'对齐',expected,str(align))
                if allow and (expected=='center' or tag=='toc'):
                    p.alignment=au.ALIGNMENTS[expected];changes.append([n,'对齐',str(align),expected])
        if tag=='toc':
            sd.check_toc(p,n,note)
        for el in p._p.xpath('.//w:r'):
            # 文本框内的子段另有样式和语义，不应借用外层正文的角色。
            if next(el.iterancestors(W+'p'),None) is not p._p:
                continue
            run=Run(el,p)
            if not run.text.strip() or el.xpath('ancestor::m:oMath|ancestor::w:del|.//w:vertAlign|.//w:drawing'):continue
            ok=allow and not au.is_protected_run(run)
            actual=au.effective_run_size(run,p)
            if actual is not None and abs(actual-sz)>.25:
                note(k,n,'字号',sz,actual)
                if ok:
                    run.font.size=Pt(sz);changes.append([n,'字号',actual,sz])
            bold=au.effective_run_bold(run,p)
            if tag in (1,2,3,4,5,6,8,9,10,11,12,15,16,19,20,21,27,31,34,36,38,39,41):
                want=tag not in (1,5,8,9,10,27)
                if bool(bold)!=want:
                    note(k,n,'加粗（示例，需复核）' if tag==27 else '加粗',want,bool(bold))
                    if ok and tag!=27:run.bold=want;changes.append([n,'加粗',bool(bold),want])
            for script,pat,face in [('east_asia','[一-鿿]',cn),('latin','[a-zA-Z0-9]','Times New Roman')]:
                if not re.search(pat,run.text):continue
                got=au.effective_run_font(run,p,script)
                if got and not au.font_matches(got,face):
                    note(k,n,'字体',face,got)
                    if ok:
                        fonts=el.get_or_add_rPr().get_or_add_rFonts()
                        for key in (['eastAsia'] if script=='east_asia' else ['ascii','hAnsi']):
                            fonts.attrib.pop(W+key+'Theme',None);fonts.set(W+key,face)
                        changes.append([n,'字体',got,face])
    sec=0
    last='start'
    back=None
    chars=0
    # 保持段号和 doc.paragraphs 严格一一对应，嵌套目录另编号，只读。
    ps=doc.paragraphs
    anchors={}
    previous=None
    for j,para in enumerate(ps,1):
        key=au.normalized(para.text).lower()
        if not key or au.is_toc_entry(para):
            continue
        if key in ('摘要','abstract','目录') and key not in anchors:
            anchors[key]=j
            if key!='目录' and previous is not None:
                prior=au.normalized(ps[previous-1].text).lower()
                # 摘要前没有独立题名的文档中，最近一段可能仍是签名日期、版权声明或关键词。
                date=re.fullmatch(r'[\d×Xx_〇零一二三四五六七八九十年月日./－-]+',prior)
                if (not date and len(prior)<=300 and not prior.endswith(('。','；','：'))
                        and not any(stop in prior for stop in ('声明','授权','签字','签名','关键词','keywords','摘要','abstract','日期'))):
                    anchors[key+'题名']=previous
        previous=j
    seen=0
    start=None
    for i,p in enumerate(ps,1):
        c=au.normalized(p.text)
        if c.startswith('分类号') and sec<2:
            seen+=1
            sec=min(1,seen-1)
        if c in ('独创性声明','学位论文版权使用授权书','学位论文使用授权书') and sec<3:
            sec=2
        for key,number in [('摘要',3),('abstract',4),('目录',5)]:
            if i in (anchors.get(key+'题名'),anchors.get(key)):
                sec=number
                last='start'
        if re.match(r'^第(?:1|一)章',c) and not au.is_toc_entry(p) and '\t' not in p.text:
            sec=6
            if start is None:
                start=p._p
        if p._p in subtitles:
            located(24, f'段{i}分表题')
            continue
        tag=role(p,i,last if sec<6 or last==29 else back,sec)
        if tag=='subfigure':
            located(32,f'段{i}')
            if not re.match(r'^[（(][a-z][)）]\s*\S',p.text.strip()):
                note(32,f'段{i}','分图名','字母标号后附分图名','未见分图名')
            continue
        if tag=='formula':
            located(28,f'段{i}')
            if re.search(r'[（(]\d+-\d+[）)]\s*$',p.text) and leader_hint(p)=='unconfirmed':
                no_leader.append(f'段{i}')
            continue
        if tag is not None:
            label=f'段{i}'
            prev=sd.adjacent(p._p)
            nxt=sd.adjacent(p._p,forward=True)
            if (tag==29 and prev is not None and prev.find('.//'+W+'drawing') is not None) or (tag==24 and nxt is not None and nxt.tag==W+'tbl'):
                label+='相邻'
            check(p,label,tag)
            last=tag
            if tag in BACK.values():
                back=tag
            if sec>=6 and back is None:
                chars+=len(c)
    for index,p in enumerate(au.iter_content_paragraphs(doc),1):
        if p._p.getparent() is not doc.element.body and au.is_toc_entry(p):
            check(p,f'内容控件目录{index}','toc',editable=False)
    if chars<30000:
        note(20,'正文估计','非空白字符，不含表格，需 Word 计数',30000,chars)
    # 封面及声明表格不能套用正文三线表，也不允许作为自动改写目标。
    tables=set(start.itersiblings(tag=W+'tbl')) if start is not None else set()
    for i,tbl in enumerate(doc.tables,1):
        if tbl._tbl not in tables:
            continue
        if is_equation_table(tbl):
            for display in table_displays(tbl,i):
                located(28,display.location)
                label=display.number_paragraph
                if label is not None and leader_hint(label)=='unconfirmed':
                    no_leader.append(display.location)
            continue
        for j,el in enumerate(tbl._tbl.xpath('./w:tr/w:tc/w:p'),1):
            p=Paragraph(el,tbl)
            if p.text.strip() and not au.is_formula_paragraph(p):
                check(p,f'表对象{i}段{j}','cell',editable=tbl._tbl not in guarded)
        sd.check_borders(tbl,f'表对象{i}',note)
    if no_leader:
        note(28,no_leader[0],"点引线待核","批注使用点引线，示例以空白分隔，不自动插入",
             dict(count=len(no_leader),locations=no_leader))
    for label, spec in groups.items():
        if spec["next_kind"] == "body":
            located(25,label+"后")
            if spec["no_gap"]:
                note(25,label+"后","间隔待核","批注空一行，示例直接接正文","未见额外段距")
    with zipfile.ZipFile(src) as z:
        sd.check_footnotes(doc,z,check,note)
        sd.check_footers(doc,z,data,note)
        if output:
            with zipfile.ZipFile(output,'x') as dst:
                for part in z.infolist():
                    blob=doc.part.blob if changes and part.filename=='word/document.xml' else z.read(part)
                    dst.writestr(part,blob)
    if pdf:
        import pymupdf
        with pymupdf.open(pdf) as pages:
            for p in pages:
                located(26,f'物理页{p.number+1}')
                boxes=[box for typ,box in p.get_bboxlog() if typ in ('fill-text','fill-image','stroke-path','fill-path') and 64<box[3]<p.rect.height-68 and box[1]<p.rect.height-70]
                gap=p.rect.height-72-max((b[3] for b in boxes),default=72)
                if gap>54 and p.number>=9:note(26,f'物理页{p.number+1}','页底余量','章末等另判，54磅仅作筛查',round(gap,1))
                for block in p.get_text('dict',flags=0)['blocks']:
                    for line in block['lines']:
                        for s in line['spans']:
                            if s['bbox'][1]>p.rect.height-68 and re.fullmatch(r'[ivxlIVXL]+|[0-9]+',s['text'].strip()):
                                if abs(s['size']-9)>.2 or 'timesnewroman' not in s['font'].lower().replace(' ',''):
                                    note(0,f'物理页{p.number+1}','页码实测','Times New Roman 9磅',[s['font'],round(s['size'],2)])
    for k,r in data.items():
        r['状态']='有差异待核' if r['提示'] else '自动项未见异常，复核余项' if r['对象数'] else '未定位，确认适用性'
    return data,changes
