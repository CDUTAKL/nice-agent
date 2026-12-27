"""检查判据、路径安全以及总控实际使用的命令行，而不只检查函数能否导入。"""
from pathlib import Path
import json
import os
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE=Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE/'scripts'))
import audit_docx as au
import audit_evidence as ae
from word_properties import protected_blocks
from template42 import TEMPLATE_SHA, inspect, sha
from verify_templates import verify_record


class Evidence(unittest.TestCase):
    def setUp(self):
        folder=tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder=Path(folder.name)
        self.src=self.folder/'样稿.docx'
        doc=Document()
        doc.add_paragraph('第1章  引言')
        doc.add_paragraph('这是一个独立测试样本。')
        doc.save(self.src)

    def run_audit(self,*args):
        env=dict(os.environ,PYTHONUTF8='1')
        env.pop('CDUT_TEMPLATE',None)
        return subprocess.run([sys.executable,'-B',str(BASE/'scripts/audit_docx.py'),str(self.src),
                               '--output-dir',str(self.folder),*args],capture_output=True,env=env,encoding='utf8')

    def test_rendered_header_evidence(self):
        from school22 import LONG_SCHOOL, SCHOOL
        report=ae.rendered_headers([dict(printed=None,header=''),
                                    dict(printed='ii',header=LONG_SCHOOL),
                                    dict(printed='1',header=LONG_SCHOOL),
                                    dict(printed='2',header=SCHOOL)])
        self.assertEqual(report['example_pages'],[2])
        self.assertEqual([x['page'] for x in report['errors']],[3])
        self.assertEqual(ae.basis('HEADER-LONG-EXAMPLE','advisory'),ae.EXAMPLE)

    def test_basis(self):
        for code,want in [('FONT-HEADING1-SIZE',ae.REQUIRED),('FONT-HEADING3-BOLD',ae.EXAMPLE),
                          ('PROJECT-MARKERS',ae.PREFERENCE),('CIT-POSITION',ae.PREFERENCE),
                          ('CIT-RANGE-WRONG-HYPHEN',ae.PREFERENCE),('FORMULA-LINE',ae.RECOMMENDED),
                          ('TABLE-CROSSPAGE-REVIEW',ae.RECOMMENDED),('FUTURE-UNVERIFIED',ae.REVIEW)]:
            self.assertEqual(ae.basis(code,'major'),want)
        self.assertEqual(ae.comment_basis(24,'第1行 bottom 线宽（磅）'),ae.RECOMMENDED)
        self.assertEqual(ae.comment_basis(26,'页底余量'),ae.RECOMMENDED)
        self.assertEqual(ae.comment_basis(33,'字体'),ae.EXAMPLE)

    def test_doc_defaults_and_header(self):
        d=Document()
        p=d.sections[0].header.paragraphs[0]
        r=p.add_run("7")
        d.styles.element.xpath('./w:docDefaults/w:rPrDefault/w:rPr/w:sz')[0].set(qn('w:val'),'18')
        self.assertEqual(au.effective_run_size(r,p),9)
        self.assertIsNone(au.effective_para_value(p,'outline_level'))

    def test_report_aliases(self):
        link=self.folder/'样稿_audit.md'
        try:
            os.link(self.src,link)
        except OSError:
            self.skipTest('当前卷不支持硬链接')
        digest=sha(self.src)
        result=self.run_audit()
        self.assertEqual(result.returncode,1)
        self.assertIn('重名',result.stderr)
        self.assertFalse((self.folder/'样稿_audit.json').exists())
        self.assertEqual(digest,sha(self.src))

    def test_no_unverified_template_fallback(self):
        result=self.run_audit('--template',str(self.src))
        self.assertEqual(result.returncode,1)
        self.assertIn('模板版本不匹配',result.stderr)
        self.assertFalse((self.folder/'样稿_audit.json').exists())

    def test_no_coverage_is_not_pass(self):
        result=self.run_audit()
        self.assertEqual(result.returncode,0,result.stderr)
        r=json.loads((self.folder/'样稿_audit.json').read_bytes())
        self.assertTrue(any(i['code']=='TOC-UNMEASURED' for i in r['findings']))
        self.assertEqual(r['stats']['toc_index']['count'],0)
        self.assertFalse(r['stats']['reference_document'])
        self.assertTrue(r['summary']['findings_by_basis'])
        self.assertEqual(r['stats']['school42']['enabled'],(BASE/'assets/cdut-professional-master-20230905.docx').exists())
        self.assertNotIn('"批注":',json.dumps(r,ensure_ascii=False))

    def test_spanning_fields(self):
        d=Document()
        def fld(kind):
            x=OxmlElement('w:fldChar')
            x.set(qn('w:fldCharType'),kind)
            d.add_paragraph().add_run()._r.append(x)
        fld('begin')
        d.add_paragraph('第一章')
        fld('end')
        d.add_paragraph('正文')
        guarded=protected_blocks(d.element.body)
        self.assertEqual([p._p in guarded for p in d.paragraphs],[True,True,True,False])

    def test_local_reference_when_available(self):
        # 公开版没有内置模板时走上面的无模板路径。若提供了外部模板，必须实际执行专项。
        path=os.environ.get('CDUT_TEMPLATE')
        default=BASE/'assets/cdut-professional-master-20230905.docx'
        if not path and not default.exists():
            self.assertIn('未执行 42 项', ''.join(ae.markdown({})))
            return
        self.src=Path(path) if path else default
        result=self.run_audit('--template',str(self.src))
        self.assertEqual(result.returncode,0,result.stderr)
        report=json.loads(next(self.folder.glob('*_audit.json')).read_bytes())
        self.assertTrue(report['stats']['reference_document'])
        verify_record(report,sha(self.src))
        with self.assertRaisesRegex(ValueError,'模板'):
            inspect(self.src,output=self.folder/'禁止改写.docx',template_path=self.src)

    def test_report_name_with_parentheses_and_chinese(self):
        self.src=self.src.rename(self.folder/'论文 模板(1).docx')
        result=self.run_audit()
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertTrue((self.folder/(ae.report_stem(self.src)+'_audit.json')).is_file())

    def test_appendix_starts_own_header_scope(self):
        import school22
        d=Document()
        for name in ['参考文献','附录按序排列','致  谢','在读期间发表的学术论文与研究成果','附  录']:
            d.add_paragraph(name)
        d.save(self.src)
        titles=school22.index(self.src)['titles']
        self.assertEqual(titles['附录'],'附录')
        self.assertEqual(len(titles),4)
        mapping={'参考文献':{'page':1},'附录':{'page':3}}
        records=[dict(printed='21',header='参考文献'),dict(printed='22',header=school22.SCHOOL),
                 dict(printed='23',header='附录')]
        self.assertFalse(ae.rendered_headers(records,mapping,titles)['errors'])
        records[-1]['header']='参考文献'
        self.assertEqual(len(ae.rendered_headers(records,mapping,titles)['errors']),1)

    def test_pdf_back_matter_breaks(self):
        import pymupdf
        path=self.folder/'章节定位.pdf'
        with pymupdf.open() as pdf:
            for i,text in enumerate(('第1章  引言','参考文献','附  录'),1):
                page=pdf.new_page(width=595,height=842)
                page.insert_text((55,92),text,fontname='china-s')
                page.insert_text((296,785),str(i),fontsize=9)
            pdf.save(path)
        result=self.run_audit('--pdf',str(path))
        self.assertEqual(result.returncode,0,result.stderr)
        report=json.loads((self.folder/'样稿_audit.json').read_bytes())
        chapters=report['pagination_flags']['sections_probe']['chapters']
        self.assertEqual(chapters['附录']['page'],3)
        self.assertEqual(chapters['参考文献']['page'],2)
