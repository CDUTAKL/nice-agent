"""Compare Mac PDF with actual Word output, with bounded local repair."""
import argparse, bisect, json, os, re, shutil, tempfile, zipfile
from pathlib import Path
from collections import Counter
from lxml import etree as ET
import fitz, hashlib
import numeric_content
from printed_pages import scan_pdf, compare_pdf
from typography import inspect_source, source_summary
from render_probe import detail_report, scan_render, compare_render, font_evidence, render_summary
from guards import page_stats, reject, summary, release_check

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

def word_pagination(doc):
    """使用 Word 的物理页号。末端退一字符，排除段末或单元格结束标记。"""
    def pages(r):
        return [doc.Range(pos,pos).Information(3)
                for pos in (r.Start,max(r.Start,r.End-1))]
    tables = []
    for i in range(1,doc.Tables.Count+1):
        t = doc.Tables.Item(i)
        start,end = pages(t.Range)
        row = dict(table=i,start=start,end=end,split_rows=[])
        if start != end:
            try:
                for j in range(1,t.Rows.Count+1):
                    a,b = pages(t.Rows.Item(j).Range)
                    if a != b:
                        row['split_rows'].append([j,a,b])
            except Exception as exc:
                # 纵向合并等情况可能禁止 Word 逐行访问，明确标记，不能当作通过。
                row['manual_review'] = str(exc)
        tables.append(row)
    toc = []
    for i in range(1,doc.TablesOfContents.Count+1):
        toc.append(doc.TablesOfContents.Item(i).Range.Text.splitlines())
    return dict(physical_pages=doc.ComputeStatistics(2),tables=tables,toc=toc)


def export(src,dest,layout_report=None):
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
        if layout_report is not None:
            layout_report.write_text(json.dumps(dict(word_pagination(doc),word_version=str(app.Version),compatibility_mode=doc.CompatibilityMode),ensure_ascii=False,indent=2),encoding='utf8')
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

def patch(src,dest,changes,flags=None):
    from pagination_flags import inspect_flags
    if flags is None:
        flags=inspect_flags(src)
    rows={r['body_index']:r for r in flags['details'] if r['body_index'] is not None}
    with zipfile.ZipFile(src) as z:
        root=ET.fromstring(z.read('word/document.xml'))
        ps=root.findall(W+'body/'+W+'p')
        for i,delta in changes.items():
            p=ps[i]
            row=rows.get(i,{})
            text=''.join(t.text or '' for t in p.iter(W+'t')).strip()
            if (row.get('group')=='标题候选' or re.match(r'^(图|表|续表|注|附录|关键词|参考文献|第.{1,6}章|[（(]\d+[）)]|\[\d+\])',text)
                or set(row.get('enabled',())) & {'keepNext','pageBreakBefore'}
                or delta not in ('release',-1,-2,-4)):
                return False
            runs=p.findall(W+'r')
            if (len(''.join(p.itertext()))<60 or not runs or
                any(c.tag not in (W+'pPr',W+'r') for c in p) or
                any(c.tag not in (W+'rPr',W+'t') for r in runs for c in r) or
                any(p.find('.//'+W+t) is not None for t in
                    ('sectPr','numPr','outlineLvl','rStyle','vertAlign','pPrChange','rPrChange')) or
                any(n.get(W+'val') not in ('Normal','正文','a','1body') for n in p.iter(W+'pStyle'))):
                return False
            if delta=='release':
                # 只试解除普通正文显式开启的段中不分页，不改样式或相邻绑定。
                field=p.find(W+'pPr/'+W+'keepLines')
                if field is None or 'keepLines' not in row.get('enabled',[]) or not text.endswith(('。','！','？','.')):
                    return False
                field.set(W+'val','0')
                continue
            if 'keepLines' in row.get('enabled',[]):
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
    ap.add_argument('--body-start',type=int,default=10,help='First physical body page (1-based)')
    ap.add_argument('--expected-pages',type=int,help='Required physical page count, independent of baseline')
    ap.add_argument('--strict',action='store_true',help='Exit 2 on failure including numeric differences, or 3 for unresolved review')
    ap.add_argument('--repair',action='store_true')
    ap.add_argument('--out',required=True,type=Path)
    args=ap.parse_args()
    if args.expected_pages is not None and args.expected_pages<1:
        ap.error('Invalid expected page count')
    if args.body_start<1:
        ap.error('Invalid body start')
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
    baseline_gaps=page_stats(args.baseline)
    reference_pages = []
    base_scan = scan_pdf(args.baseline, numeric_pages=reference_pages)
    reference_numbers = numeric_content.extract(reference_pages, base_scan['records'])
    def sha(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()
    source_hash,baseline_hash=sha(src),sha(args.baseline)
    source=inspect_source(src)
    base_objects=scan_render(args.baseline,base_scan,source)
    def inspect(pdf, document):
        current=read_pdf(pdf)
        data=compare(base,current,keys,ref)
        current_pages = []
        current_scan = scan_pdf(pdf, numeric_pages=current_pages)
        numbers = numeric_content.extract(current_pages, current_scan['records'])
        data['numeric_content'] = numeric_content.compare(reference_numbers, numbers)
        data['paper']=compare_pdf(base_scan,current_scan)
        data['reference_map']=base_scan['records']
        data['current_map']=current_scan['records']
        actual=source if document==src else inspect_source(document)
        actual_render=scan_render(pdf,current_scan,actual)
        actual_render['font_evidence']=font_evidence(actual_render,actual,flags['layout']['math_font'])
        data.update(typography=actual,render=actual_render,render_delta=compare_render(base_objects,actual_render))
        gaps=page_stats(pdf)
        data.update(baseline_sha256=baseline_hash, pdf_sha256=sha(pdf),
                    page_text_diff=[i+1 for i in range(max(len(base[0]),len(current[0])))
                                    if base[0][i:i+1]!=current[0][i:i+1]],
                    text_digest=hashlib.sha256(''.join(current[0]).encode()).hexdigest(),
                    bottom_gaps_pt=gaps,extra_gaps=[i for i,(a,b) in enumerate(zip(baseline_gaps,gaps),1) if b-a>18],
                    reference_only_fonts=sorted(set(base[1])-set(current[1])))
        return data
    def report(name,obj):
        (out/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf8')
    from pagination_flags import inspect_flags
    flags=inspect_flags(src)
    report('pagination_flags.json',flags)
    win=args.word_pdf or out/'word-before.pdf'
    if not args.word_pdf:
        export(src,win,out/'word-layout.json')
    report('reference-render.json',base_objects)
    old=inspect(win,src)
    live=None if args.word_pdf else json.loads((out/'word-layout.json').read_text(encoding='utf8'))
    def evaluate(info,live,document,flags):
        info['docx_sha256']=sha(document)
        if sha(src)!=source_hash or sha(args.baseline)!=baseline_hash:
            raise RuntimeError('Source or baseline changed during verification')
        info['marker_check']=flags['marker_check']
        info['typography_summary']=source_summary(info['typography'])+render_summary(info)
        info['release']=release_check(info,live,info['marker_check'],args.expected_pages)
    def finish(info):
        gate=info['release']
        print(gate['status'],*gate['failures'])
        if args.strict:
            return 2 if gate['failures'] else (3 if gate['review'] else 0)
        return 0
    evaluate(old,live,src,flags)
    report('before.json',old)
    (out/'objects.md').write_text(detail_report(old),encoding='utf-8-sig')
    (out/'review.txt').write_text(summary(old,live),encoding='utf-8-sig')
    print('Reference, Word, matched, moved, first [Mac page, Word page, paragraph, offset, text]:',
          old['target'],old['pages'],old['matched'],len(old['moved']),old['moved'][:1])
    # 文字锚点无变化时仍保留首处数值差异的图证。新增或删除不伪造另一侧位置。
    previews = set()
    if old['moved'] or old['page_text_diff']:
        if old['moved']:
            page,actual,*_=old['moved'][0]
        else:
            first=old['page_text_diff'][0]
            page,actual=min(first,old['target']),min(first,old['pages'])
        previews.update([(args.baseline,page,'mac'), (win,actual,'word')])
    if old['numeric_content']['count']:
        first_change = old['numeric_content']['changes'][0]
        for side, path, label in [('reference', args.baseline, 'mac'), ('current', win, 'word')]:
            if first_change[side]:
                previews.add((path, first_change[side]['physical'], label))
    for path, num, label in previews:
        with fitz.open(path) as d:
            for j in range(max(0,num-2),min(len(d),num+1)):
                d[j].get_pixmap(matrix=fitz.Matrix(1.5,1.5)).save(str(out/f'{label}-{j+1}.png'))
    if not args.repair:
        return finish(old)
    changes={}
    history=[]
    attempts=0
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        doc=Path(tmp)/'trial.docx'
        pdf=doc.with_suffix('.pdf')
        # 先查明内容差异，再试排。不能用改变字距来掩盖基准与导出件的数值不符。
        while (not old['numeric_content']['count'] and not old["paper"]["blank"] and not old["paper"]["baseline_blank"] and
               args.expected_pages in (None,old['target']) and live['physical_pages']==old['pages'] and old['target']<=old['pages']<=old['target']+1 and old['moved'] and attempts<24 and
               not old['size_changes'] and old['matched']>=0.9*max(len(ref),100)):
            page,actual,index,*_=old['moved'][0]
            if actual<=page or page<args.body_start:
                break
            choices=sorted({i for (i,j),n in ref.items() if n in (page,page-1) and n>=args.body_start and i<=index and i not in changes},reverse=True)
            accepted=False
            for step in ('release',-1,-2,-4):
                for i in choices[:8]:
                    trial={**changes,i:step}
                    if attempts>=24 or not patch(src,doc,trial,flags):
                        continue
                    attempts+=1
                    pdf.unlink(missing_ok=True)
                    export(doc,pdf,Path(tmp)/'layout.json')
                    new=inspect(pdf,doc)
                    actual_layout=json.loads((Path(tmp)/'layout.json').read_text(encoding='utf8'))
                    reasons=reject(old,new,live,actual_layout)
                    history.append(dict(index=i,step=step,reasons=reasons))
                    if not reasons:
                        next_flags=inspect_flags(doc)
                        evaluate(new,actual_layout,doc,next_flags)
                        if set(next_flags['marker_check']['indices'])-set(old['marker_check']['indices']):
                            reasons.append('新增非标题段落分页标记')
                        if not reasons:
                            report('candidate-flags.json',next_flags)
                    if not reasons:
                        live=actual_layout
                        old,changes,accepted=new,trial,True
                        shutil.copyfile(Path(tmp)/'layout.json',out/'candidate-layout.json')
                        shutil.copyfile(doc,out/'candidate.docx')
                        shutil.copyfile(pdf,out/'candidate.pdf')
                        break
                if accepted:
                    break
            if not accepted:
                break
    (out/'objects-after.md').write_text(detail_report(old),encoding='utf-8-sig')
    report('after.json',dict(old,changes_twips={i:v for i,v in changes.items() if v!='release'},
                              released=[i for i,v in changes.items() if v=='release'],attempts=attempts,history=history))
    (out/'result.txt').write_text(('候选副本须人工复核' if changes else '未生成候选副本，保留原稿')+'\n'+summary(old,live),encoding='utf-8-sig')
    print('Candidate changes (paragraph:twips)',changes,'pages',old['pages'],'moved',len(old['moved']))
    return finish(old)
if __name__=='__main__':
    raise SystemExit(main())
