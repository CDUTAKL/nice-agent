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
