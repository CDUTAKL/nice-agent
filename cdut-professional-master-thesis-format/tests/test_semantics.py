"""No thesis material is stored in these synthetic examples."""
import unittest, sys, tempfile, json
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
from audit_docx import paragraph_kind
from citation_audit import has_journal_locator
from crossref_audit import audit_crossrefs

class Semantics(unittest.TestCase):
    def test_titles_and_prose(self):
        doc=Document()
        for s in ['图2-2  分组结果','表1-1　结果','图 3-2 合成图']:
            self.assertEqual(paragraph_kind(s,doc.add_paragraph(s)), 'caption')
        for s in ['图2-2显示不同工况的差异。','表 1-1 中，均值为零。','图1-1(a)给出预测结果']:
            self.assertIsNone(paragraph_kind(s,doc.add_paragraph(s)))
    def test_journal(self):
        for s in ['2024, 66: 123456.', '2018, 7(11): eabc1234.', '2016, 9: 12–18.','2020, 45(03): 108-111.']:
            self.assertTrue(has_journal_locator(s))
        for s in ['2024, 66.', 'DOI: 10.1234/12:123', '期刊名, 2020, 5(3): .']:
            self.assertFalse(has_journal_locator(s))
        allowed=json.loads((ROOT/'references/citation-rules.json').read_text())['gbt7714']['allowed_types']
        self.assertTrue({'DS','DS/OL'}.issubset(allowed))
    def test_mentions_and_targets(self):
        doc=Document()
        p=doc.add_paragraph('见式（1-1）。')
        p._p.append(OxmlElement('m:oMath'))
        doc.add_paragraph('（1-1）')
        doc.add_paragraph('（1-2）')
        doc.add_paragraph('（1-2）')
        doc.add_paragraph('见式（1-3）。')
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'test.docx'
            doc.save(path)
            res=audit_crossrefs(doc,path)
            self.assertEqual(res['stats']['closure'],dict(duplicate_targets=1,missing_targets=1,unmentioned_targets=1))
            self.assertTrue(any(x['code']=='XREF-EQUATION-CONTEXT' and x['severity']=='advisory' for x in res['findings']))

    def test_table_parameter_and_missing_display_number(self):
        import subprocess
        doc=Document()
        doc.add_heading("第 1 章 测试",level=1)
        for separate in [False,True]:
            table=doc.add_table(rows=1,cols=3)
            if not separate:
                table.cell(0,0).text="配置"
                table.cell(0,2).text="0.01"
            table.cell(0,1).paragraphs[0]._p.append(OxmlElement("m:oMathPara"))
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/"param.docx"
            doc.save(path)
            subprocess.run([sys.executable, str(ROOT/"scripts/audit_docx.py"),str(path),"--output-dir",folder],
                           capture_output=True)
            report=json.loads((Path(folder)/"param_audit.json").read_text())
            missing=[x for x in report["findings"] if x["code"]=="FORMULA-NUMBER"]
            self.assertEqual(len(missing),1)
            self.assertIn("表格 2 ",missing[0]["location"])
