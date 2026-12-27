"""核对 Word 的 Identity-H 字体。只改新 PDF 的数字映射，不改绘制指令。"""
from pathlib import Path
import collections, hashlib, json, re, tempfile
import pymupdf as pdf

def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()

def cmap_patch(raw, digits):
    """只接受 Word 的单字符或显式数组形式。连续范围和未知表示不猜测。"""
    hits = {}
    def patch(line):
        codes = re.findall(rb'<([0-9A-Fa-f]{4})>', line)
        if not codes or b'<0020>' not in line:
            return line
        start = int(codes[0], 16)
        if len(codes)==2 and re.fullmatch(rb'\s*<\w{4}>\s*<0020>\s*',line):
            skip = 1
        elif b'[' in line and b']' in line and len(codes)>2 and int(codes[1],16)-start+1==len(codes)-2:
            skip = 2
        else:
            return line
        i = -1
        def replace(m):
            nonlocal i
            i += 1
            gid = start + i - skip
            if i>=skip and m[0]==b'<0020>' and gid in digits:
                hits[gid] = digits[gid]
                return ('<%04X>' % ord(digits[gid])).encode()
            return m[0]
        return re.sub(rb'<[0-9a-fA-F]{4}>', replace, line)
    return b''.join(patch(x) for x in raw.splitlines(True)),hits

def scan(doc):
    patches, findings = {}, []
    fonts = {x[0]:x for p in doc for x in p.get_fonts(full=True) if x[0]}
    for ref,(x,ext,kind,name,*_) in fonts.items():
        if kind!='Type0' or ext!='ttf' or doc.xref_get_key(x,'Encoding')[1]!='/Identity-H':
            continue
        typ,arr=doc.xref_get_key(x,'DescendantFonts')
        if typ=='xref':
            arr=doc.xref_object(int(arr.split()[0]))
        sub=re.fullmatch(r'\[\s*(\d+) 0 R\s*\]',arr)
        if not sub or doc.xref_get_key(int(sub[1]),'CIDToGIDMap')[1]!='/Identity':
            continue
        typ,value=doc.xref_get_key(x,'ToUnicode')
        if typ!='xref':
            continue
        key=int(value.split()[0])
        raw=doc.xref_stream(key)
        if not raw or b'<0020>' not in raw:
            continue
        font=pdf.Font(fontbuffer=doc.extract_font(ref)[3])
        # 直接使用当前子集的字体表，禁止假定某个固定字形号恒等于数字 5。
        gids=collections.defaultdict(list)
        for cp in font.valid_codepoints():
            gid=font.has_glyph(cp)
            if gid:
                gids[gid].append(cp)
        digits={g:chr(c[0]) for g,c in gids.items() if len(c)==1 and 48<=c[0]<=57}
        data,hits=cmap_patch(raw,digits)
        if key in patches and patches[key]!=data:
            raise ValueError('共享映射存在冲突')
        patches[key]=data
        if hits:
            findings.append(dict(font=name,stream=key,digits=hits))
    return findings,{i:s for i,s in patches.items() if doc.xref_stream(i)!=s}

def inspect(path):
    with pdf.open(path) as doc:
        return scan(doc)[0]

def repair(source,target):
    source,target=Path(source),Path(target)
    before=sha(source)
    with pdf.open(source) as doc, tempfile.TemporaryDirectory(dir=target.parent) as tmp:
        if doc.is_repaired or doc.is_encrypted or doc.get_sigflags()>0 or target.exists():
            raise ValueError('拒绝损坏、加密、已签名文件或覆盖输出')
        findings,patches=scan(doc)
        if not findings:
            raise ValueError('没有可确定的数字映射错误')
        for x,data in patches.items():
            doc.update_stream(x,data)
        new=Path(tmp)/'new.pdf'
        doc.save(new)
        with pdf.open(source) as orig,pdf.open(new) as result:
            if len(orig)!=len(result) or scan(result)[0]:
                raise ValueError('页数或映射回验失败')
            for i,(a,b) in enumerate(zip(orig,result),1):
                if a.rect!=b.rect or a.read_contents()!=b.read_contents() or a.get_pixmap(dpi=144).digest!=b.get_pixmap(dpi=144).digest:
                    raise ValueError('修复影响版面，第%d页'%i)
        if before!=sha(source):
            raise ValueError('输入已变化')
        with target.open('xb') as out:
            out.write(new.read_bytes())
        return dict(source=before,result=sha(target),pages=len(doc),changes=findings)

if __name__=='__main__':
    import argparse
    p=argparse.ArgumentParser()
    p.add_argument('pdf',type=Path)
    p.add_argument('--output',type=Path)
    p.add_argument('--report',type=Path)
    a=p.parse_args()
    if a.report and (a.report.exists() or a.report==a.output):
        p.error('报告必须使用新的独立文件名')
    data=json.dumps(repair(a.pdf,a.output) if a.output else inspect(a.pdf),ensure_ascii=False)
    if a.report:
        with a.report.open('x',encoding='utf8') as fp:
            fp.write(data)
    else:
        print(data)
