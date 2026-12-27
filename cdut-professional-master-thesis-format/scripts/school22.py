"""学校层。按标题与样式定位，不依赖项目页码、章数或模板示例节号。"""
from pathlib import Path
import re, unicodedata, json, zipfile, collections
from lxml import etree as ET

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
from word_properties import body_paragraphs
SCHOOL='成都理工大学硕士学位论文'
LONG_SCHOOL='成都理工大学专业学位硕士学位论文'
def clean(s):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',s or ''))

def page_number(s):
    s=clean(s).upper()
    if not s:return None
    if s.isdecimal():return int(s)
    if not re.fullmatch('M{0,3}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})',s):
        return None
    values=[dict(I=1,V=5,X=10,L=50,C=100,D=500,M=1000)[c] for c in s]
    return sum(-v if v<n else v for v,n in zip(values,values[1:]+[0]))

def header_error(number,header,expected=None):
    h=clean(header)
    if not h and not number and not expected:return ''
    if not h or h.isdecimal() or re.search(r'\b(IF|PAGE|MOD)\b',header or '',re.I):
        return 'HEADER-001 缺失、数字或域代码'
    n=page_number(number)
    if not n:return '页脚缺失或异常'
    if (n%2==0)!=(h in (SCHOOL,LONG_SCHOOL)):return 'HEADER-001 校名或奇偶方向不符'
    if n%2 and expected and h!=clean(expected):return 'HEADER-001 奇页章名不符'
    if re.fullmatch(r'(.{2,})\1',h):return 'HEADER-001 重复页眉'
    return ''

BACK_TITLES = frozenset(('结论','致谢','参考文献','在读期间发表的学术论文与研究成果','附录'))


def back_title(text):
    t=clean(text)
    return t if t in BACK_TITLES or re.fullmatch(r'附录[A-Z]',t) else None


def index(src):
    with zipfile.ZipFile(src) as z:
        root=ET.fromstring(z.read('word/document.xml'))
        styles=ET.fromstring(z.read('word/styles.xml'))
    ids={r.get(W+'styleId'):r for r in styles.findall(W+'style')}
    default=styles.find('.//'+W+'pPrDefault/'+W+'pPr')
    duplicates=[];titles={};toc=[];dots=[]
    for j,p in body_paragraphs(root.find(W+'body')):
        text=clean(''.join(x.text or '' for x in p.iter(W+'t')))
        if not text:continue
        sid=p.find(W+'pPr/'+W+'pStyle')
        sid=sid.get(W+'val') if sid is not None else None
        seq=[];names=[]
        while sid in ids and sid not in seq:
            seq.append(sid)
            name=ids[sid].find(W+'name')
            names.append(clean(name.get(W+'val')) if name is not None else '')
            parent=ids[sid].find(W+'basedOn')
            sid=parent.get(W+'val') if parent is not None else None
        if any(re.fullmatch(r'(?:toc|目录)\d+',s,re.I) for s in names+seq):
            layers=[('direct',p.find(W+'pPr'))]+[(v,ids[v].find(W+'pPr')) for v in seq]+[('default',default)]
            attrs={}
            for origin,pr in layers:
                if pr is None:continue
                sp=pr.find(W+'spacing')
                if sp is None:continue
                for key in ('line','lineRule'):
                    if sp.get(W+key):attrs.setdefault(key,[sp.get(W+key),origin])
            val,source=attrs.get('line',[None,None])
            rule=attrs.get('lineRule',['auto'])[0]
            toc.append(dict(paragraph=j,editable=isinstance(j,int),chain=seq,attrs=attrs,source=source,line=val,rule=rule,
                            problem=val!='300' or rule!='auto'))
            continue
        m=re.match(r'^(第[一二三四五六七八九十0-9]+章)',text)
        key=m[1] if m else back_title(text)
        if key and len(text)<90 and not re.search(r'\.{3}|[。，；：]',text) and p.find('.//'+W+'hyperlink') is None:
            if key in titles:duplicates.append([j,key,text])
            titles.setdefault(key,text)
    for n,b in enumerate(root.findall(W+'body/'+W+'tbl'),1):
        t=''.join(v.text or '' for v in b.iter(W+'t'))
        if re.search(r'[（(]\d+-\d+[）)]\s*$',t) and b.xpath('.//*[local-name()="oMath"]'):
            if not re.search(r'\.{3}|…',t) and not any(u.get(W+'leader')=='dot' for u in b.iter(W+'tab')):
                dots.append(n)
    return dict(duplicates=duplicates,titles=titles,toc=toc,missing_dot_candidates=dots)

def expected_titles(chapters,titles):
    return {v['page']:titles[k] for k,v in chapters.items() if k in titles}

def evidence(i,s,rows,profile,problems,info,objects):
    if not rows[i]['对象数']:return '未定位对象，须核实适用性'
    if i==0 and '页眉' in s:return f'逐页异常 {len(problems)}，见quality.json；横线与字体另核'
    if i==19 and not profile['toc']:return '未识别到目录条目，请核对域与样式，不判通过'
    if i==19 and '行距' in s:return '目录继承链见school22.json，偏差行数 '+str(sum(v['problem'] for v in profile['toc']))
    if i==26:return '稀疏页 '+str(info['sparse'])
    if i==28:return '公式测量见对应的 *_audit.json，未检出点线的表序 '+str(profile['missing_dot_candidates'])+'；示例差异须人工判读'
    if i in (24,25,29,30,32,33):
        prefix='表' if i in (24,25,33) else '图'
        return '对象页位见sections.json；'+prefix+'定位数 '+str(sum(n.startswith(prefix) for n in objects))+'，图内和续页另核'
    return '待人工核对，不继承父项通过'
