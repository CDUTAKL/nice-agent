from layout import *
import unittest

class TestPages(unittest.TestCase):
    def test_insert(self):
        pages=[f'start{i:08d}end' for i in range(96)]
        keys=dict(enumerate(pages))
        b=locate(pages,keys)
        changed=pages[:40]+['']+pages[40:]
        self.assertEqual(locate(changed,keys)[40],42)
        self.assertEqual(b[40],41)
        self.assertNotIn(0,locate(pages+pages,keys))
    def test_real_pdf(self):
        with tempfile.TemporaryDirectory() as t:
            f=Path(t)/'中文 test.pdf'
            with fitz.open() as pdf:
                pdf.new_page().insert_text((100,120),'Text123')
                pdf.save(f)
            self.assertEqual(read_pdf(f)[0],['text123'])
if __name__=='__main__':
    unittest.main()

def test_word_report():
    from types import SimpleNamespace as Obj
    def collection(*items):
        return Obj(Count=len(items), Item=lambda i:items[i-1])
    def span(start,end):
        return Obj(Range=Obj(Start=start,End=end))
    t=span(0,20)
    t.Rows=collection(span(0,10),span(10,15),span(15,20))
    doc=Obj(Tables=collection(t),TablesOfContents=collection(Obj(Range=Obj(Text='标题\t1\r'))),
            Range=lambda a,b:Obj(Information=lambda code:1+int(a>=10)+int(a>=12)),
            ComputeStatistics=lambda code:3)
    data=word_pagination(doc)
    assert data['tables'][0]['split_rows']==[[2,2,3]]
    assert data['toc']==[['标题\t1']]


def test_reject_regression():
    from copy import deepcopy
    from guards import reject
    info=dict(target=96,pages=97,size_changes=[],missing=[],fonts=[],text_digest='same',
              extra_gaps=[],moved=[[12,13,1,1],[13,14,2,2]])
    improved=dict(info,pages=96,moved=[])
    word=dict(physical_pages=96,toc=[],tables=[dict(table=1,start=2,end=2,split_rows=[])])
    assert not reject(info,improved,word,word)
    for key,value in [('extra_gaps',[25]),('fonts',['other']),('text_digest','changed'),
                      ('missing',[[1,1]]),('moved',[[12,14,1,1]]),('pages',95)]:
        assert reject(info,dict(improved,**{key:value}),word,word)
    trial=deepcopy(word)
    trial['tables'][0].update(end=3,split_rows=[[3,2,3]])
    assert reject(info,improved,word,trial)
    assert reject(info,improved,word,dict(word,toc=['changed']))


def test_protection(tmp_path):
    from docx import Document
    doc=Document()
    for prefix in ['这是普通正文','图 3-1','[25]','标题','受保护的段落']:
        p=doc.add_paragraph(prefix+'正文内容较长。'*20)
        p.paragraph_format.keep_together=True
    doc.paragraphs[3].style='Heading 1'
    doc.paragraphs[4].paragraph_format.keep_with_next=True
    src=tmp_path/'in.docx'
    dest=tmp_path/'out.docx'
    doc.save(src)
    original=src.read_bytes()
    assert patch(src,dest,{0:'release'})
    assert Document(dest).paragraphs[0].paragraph_format.keep_together is False
    for i in range(1,5):
        assert not patch(src,dest,{i:'release'})
    assert src.read_bytes()==original


def test_page_gate_requires_live_word_and_checks_count():
    from guards import release_check
    markers=dict(count=0,review_tables=[])
    info=dict(target=96,pages=96,size_changes=[],matched=120,missing=[],moved=[],extra_gaps=[])
    live=dict(physical_pages=96,tables=[])
    assert release_check(info,None,markers,96)['review']
    assert not release_check(info,live,markers,96)['failures']
    assert release_check(info,dict(live,physical_pages=97),markers,96)['failures']
    both97=dict(info,target=97,pages=97)
    assert release_check(both97,dict(live,physical_pages=97),markers,96)['failures']
    assert release_check(dict(info,pages=97),None,markers,96)['failures']
    assert release_check(dict(info,moved=[[10,11,20,2,'正文']]),live,markers,96)['failures']
    assert release_check(info,live,dict(markers,count=1),96)['failures']
    assert release_check(info,live,dict(markers,review_tables=[1]),96)['review']


def test_blank_and_printed_alignment(tmp_path):
    # 对照版插入白页，同时把公式提前。比较物理页会误认为公式没有移动。
    def sample(name, blank, formula):
        path=tmp_path/name
        with fitz.open() as d:
            if blank:
                d.new_page()
            for n in [1,2]:
                page=d.new_page()
                page.insert_text((291,790),str(n))
                if n==formula:
                    page.insert_text((486,120),'(3-6)')
            d.save(path)
        return scan_pdf(path)
    a=sample('ref.pdf',False,2)
    b=sample('word.pdf',True,1)
    delta=compare_pdf(a,b)
    assert delta['blank']==[1]
    assert not delta['printed_sequence_changed']
    assert delta['moved']==[['式3-6','2','1']]
    assert not compare_pdf(a,a)['moved']


def test_vector_page_is_not_blank(tmp_path):
    path=tmp_path/'drawing.pdf'
    with fitz.open() as d:
        d.new_page().draw_line((50,50),(100,100))
        d.save(path)
    assert scan_pdf(path)['blank']==[]


def test_blank_gate_even_when_counts_match():
    info=dict(target=96,pages=96,size_changes=[],matched=120,missing=[],moved=[],extra_gaps=[],
              paper={'blank':[10]})
    verdict=release_check(info,dict(physical_pages=96,tables=[]),dict(count=0,review_tables=[]),96)
    assert verdict['failures']
