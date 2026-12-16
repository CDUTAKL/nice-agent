"""Compare Mac PDF with actual Word output, with bounded local repair."""
import argparse, bisect, json, os, re, shutil, tempfile, zipfile
from pathlib import Path
from collections import Counter
from lxml import etree as ET
import fitz

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def clean(t):
    return re.sub(r'[^a-z0-9\u4e00-\u9fff]', '', t.lower())

def read_pdf(path):
    with fitz.open(path) as d:
        pages, fonts, sizes = [], set(), []
        for p in d:
            r = p.rect
            pages.append(clean(p.get_text(clip=fitz.Rect(0, 63, r.width, r.height-58))))
            fonts.update(f[3].split('+')[-1] for f in p.get_fonts() if f[3])
            sizes.append([round(r.width), round(r.height)])
        return pages, sorted(fonts), sizes

def anchors(root):
    result = {}
    for i,p in enumerate(root.findall(W+'body/'+W+'p')):
        text = clean(''.join(t.text or '' for t in p.iter(W+'t')))
        for j in sorted(set(list(range(0,len(text)-15,32))+[len(text)-16])):
            if j>=0:
                result[i,j]=text[j:j+16]
    return result

def locate(pages, keys):
    ends, s = [], ''
    for page in pages:
        s += page
        ends.append(len(s))
    hits = {}
    for k, phrase in keys.items():
        idx = s.find(phrase)
        if idx>=0 and s.find(phrase,idx+1)<0:
            hits[k]=bisect.bisect_right(ends,idx+15)+1
    return hits

def compare(base, current, keys, ref):
    cur = locate(current[0], keys)
    diff = [[ref[k],cur[k],*k,keys[k]] for k in ref if k in cur and ref[k]!=cur[k]]
    missing = sorted(set(ref)-set(cur))
    sizes = [i for i,(a,b) in enumerate(zip(base[2],current[2]),1)
             if any(abs(x-y)>1 for x,y in zip(a,b))]
    return dict(pages=len(current[0]),target=len(base[0]),moved=diff,
                matched=len(ref)-len(missing),missing=missing,size_changes=sizes,
                fonts=current[1],reference_fonts=base[1],
                no_anchor_pages=sorted(set(range(1,len(base[0])+1))-set(ref.values())),
                page_offsets=[len(t) for t in current[0]])

def export(src,dest):
    from win32com.client import DispatchEx
    app=DispatchEx('Word.Application')
    links=None
    doc=None
    try:
        app.Visible=False
        app.DisplayAlerts=0
        app.AutomationSecurity=3
        links=app.Options.UpdateLinksAtOpen
        app.Options.UpdateLinksAtOpen=False
        doc=app.Documents.Open(str(src.resolve()),ReadOnly=True,AddToRecentFiles=False,
                               ConfirmConversions=False,Visible=False)
        doc.Repaginate()
        doc.ExportAsFixedFormat(str(dest.resolve()),17,OpenAfterExport=False)
    finally:
        try:
            if doc is not None:
                doc.Close(0)
        finally:
            try:
                if links is not None:
                    app.Options.UpdateLinksAtOpen=links
            finally:
                app.Quit(0)

def patch(src,dest,changes):
    with zipfile.ZipFile(src) as z:
        root=ET.fromstring(z.read('word/document.xml'))
        ps=root.findall(W+'body/'+W+'p')
        for i,delta in changes.items():
            p=ps[i]
            runs=p.findall(W+'r')
            if (len(''.join(p.itertext()))<60 or not runs or
                any(c.tag not in (W+'pPr',W+'r') for c in p) or
                any(c.tag not in (W+'rPr',W+'t') for r in runs for c in r) or
                any(p.find('.//'+W+t) is not None for t in
                    ('sectPr','pageBreakBefore','numPr','outlineLvl','keepNext','rStyle','vertAlign')) or
                any(n.get(W+'val') not in ('Normal','正文','a','1body') for n in p.iter(W+'pStyle'))):
                return False
            for r in runs:
                pr=r.find(W+'rPr')
                if pr is None or pr.find(W+'spacing') is not None:
                    return False
                pos=next((j for j,c in enumerate(pr) if ET.QName(c).localname in
                          'w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split()),len(pr))
                pr.insert(pos,ET.Element(W+'spacing',{W+'val':str(delta)}))
        with zipfile.ZipFile(dest,'w') as out:
            for name in z.namelist():
                out.writestr(name, ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
                             if name=='word/document.xml' else z.read(name),compress_type=zipfile.ZIP_DEFLATED)
    return True

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('docx',type=Path)
    ap.add_argument('baseline',type=Path)
    ap.add_argument('--word-pdf',type=Path)
    ap.add_argument('--repair',action='store_true')
    ap.add_argument('--out',required=True,type=Path)
    args=ap.parse_args()
    if (args.repair and args.word_pdf) or (not args.word_pdf and os.name!='nt'):
        ap.error('Repair requires live Windows Word. Offline comparison requires --word-pdf.')
    out=args.out
    out.mkdir(parents=True,exist_ok=False)
    src=args.docx
    with zipfile.ZipFile(src) as z:
        root=ET.fromstring(z.read('word/document.xml'))
    keys=anchors(root)
    base=read_pdf(args.baseline)
    ref=locate(base[0],keys)
    def inspect(pdf):
        return compare(base,read_pdf(pdf),keys,ref)
    def report(name,obj):
        (out/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf8')
    win=args.word_pdf or out/'word-before.pdf'
    if not args.word_pdf:
        export(src,win)
    old=inspect(win)
    report('before.json',old)
    print('Reference, Word, matched, moved, first [Mac page, Word page, paragraph, offset, text]:',
          old['target'],old['pages'],old['matched'],len(old['moved']),old['moved'][:1])
    if old['moved']:
        page,actual,*_=old['moved'][0]
        for path,num,label in [(args.baseline,page,'mac'),(win,actual,'word')]:
            with fitz.open(path) as d:
                for j in range(max(0,num-2),min(len(d),num+1)):
                    d[j].get_pixmap(matrix=fitz.Matrix(1.5,1.5)).save(str(out/f'{label}-{j+1}.png'))
    if not args.repair:
        return
    changes={}
    attempts=0
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        doc=Path(tmp)/'trial.docx'
        pdf=doc.with_suffix('.pdf')
        while (old['target']<=old['pages']<=old['target']+1 and old['moved'] and attempts<24 and
               not old['size_changes'] and old['matched']>=0.9*max(len(ref),100)):
            page,actual,index,*_=old['moved'][0]
            if actual<=page or page<9:
                break
            choices=sorted({i for (i,j),n in ref.items() if n in (page,page-1) and n>=9 and i<=index and i not in changes},reverse=True)
            accepted=False
            for i in choices[:8]:
                for step in (-1,-2,-4):
                    trial={**changes,i:step}
                    if attempts>=24 or not patch(src,doc,trial):
                        continue
                    attempts+=1
                    pdf.unlink(missing_ok=True)
                    export(doc,pdf)
                    new=inspect(pdf)
                    moved=lambda v:{(row[2],row[3]) for row in v['moved']}
                    if (old['target']<=new['pages']<=old['pages'] and not new['size_changes']
                        and set(map(tuple,new['missing']))<=set(map(tuple,old['missing']))
                        and moved(new)<moved(old)):
                        old,changes,accepted=new,trial,True
                        shutil.copyfile(doc,out/'candidate.docx')
                        shutil.copyfile(pdf,out/'candidate.pdf')
                        break
                if accepted:
                    break
            if not accepted:
                break
    report('after.json',dict(old,changes_twips=changes,attempts=attempts))
    print('Candidate changes (paragraph:twips)',changes,'pages',old['pages'],'moved',len(old['moved']))
if __name__=='__main__':
    main()
