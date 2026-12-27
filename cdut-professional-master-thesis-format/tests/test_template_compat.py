"""这些最小样本不含真实模板或论文，可在公开仓库直接运行。"""
from pathlib import Path
import json
import sys
import unittest
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import audit_docx as au
import school22


def element(parent, name, **attrs):
    node = OxmlElement("w:" + name)
    for key, value in attrs.items():
        node.set(qn("w:" + key), value)
    parent.append(node)
    return node


class Compatibility(unittest.TestCase):
    def setUp(self):
        workspace = TemporaryDirectory()
        self.addCleanup(workspace.cleanup)
        self.path = Path(workspace.name) / "sample.docx"
        self.d = Document()

    def audit(self):
        self.d.save(self.path)
        rules = json.loads((ROOT / "references/audit-rules.json").read_text("utf8"))
        return au.Auditor(self.path, rules)

    def test_direction(self):
        for val, rtl, expected in [('start', False, 'left'),('end', False, 'right'),
                                    ('end', True, 'left'),('start', True, 'right')]:
            p = self.d.add_paragraph('X')
            pr = p._p.get_or_add_pPr()
            element(pr,'jc',val=val)
            element(pr,'bidi',val=str(int(rtl)))
            self.assertEqual(au.effective_para_value(p,'alignment'),au.ALIGNMENTS[expected])
        p = self.d.add_paragraph("第1章  测试")
        element(p._p.get_or_add_pPr(),'jc',val='future')
        a = self.audit()
        a.audit_paragraphs()
        self.assertTrue(any(i.code=='ALIGN-UNKNOWN' for i in a.findings))

    def test_font_family(self):
        for family, expected in [('宋体;SimSun','宋体'),('黑体;SimHei','黑体'),('KaiTi;楷体','楷体')]:
            self.assertTrue(au.font_matches(family,expected))
        self.assertFalse(au.font_matches('黑体;SimSun','宋体'))

    def test_characters(self):
        style = self.d.styles.add_style('Inherited',WD_STYLE_TYPE.PARAGRAPH)
        element(style.element.get_or_add_pPr(),'ind',firstLineChars='200')
        self.d.add_paragraph('第1章  测试')
        for n in (1,2,3):
            p = self.d.add_paragraph("用于确认有效正文缩进单位的一段独立文字。",style=style)
            if n != 2:
                element(p._p.get_or_add_pPr(),'ind',firstLineChars=str(n*100), firstLine='480')
            self.assertEqual(au.indent_chars(p),n)
        p = self.d.add_paragraph("用于检查固定行距和样式继承的另一段文字。",style=style)
        p.paragraph_format.line_spacing=Pt(12)
        a=self.audit()
        a.audit_paragraphs()
        self.assertEqual(sum(i.code=='PARA-BODY-INDENT-CHARS' for i in a.findings),2)
        self.assertTrue(any(i.code=='PARA-BODY-LINE-TYPE' for i in a.findings))
        p=self.d.add_paragraph()
        element(p._p.get_or_add_pPr(),'ind',hangingChars='100')
        self.assertEqual(au.indent_chars(p),-1)

    def test_protection(self):
        node=element(self.d.settings.element,'documentProtection',enforcement='0')
        for value,expected in [('0',False),('off',False),('true',True)]:
            node.set(qn('w:enforcement'),value)
            a=self.audit()
            a.audit_package()
            self.assertEqual(any(i.code=='STRUCTURE-PROTECT-001' for i in a.findings),expected)

    def test_nested_toc(self):
        self.d.add_paragraph('目  录')
        style=self.d.styles.add_style('toc 1',WD_STYLE_TYPE.PARAGRAPH)
        style.paragraph_format.line_spacing=1.25
        p=self.d.add_paragraph('引言\t1',style=style)
        sdt=OxmlElement('w:sdt')
        p._p.addprevious(sdt)
        element(sdt,'sdtContent').append(p._p)
        self.d.add_paragraph('第1章  引言')
        self.d.save(self.path)
        result=school22.index(self.path)
        self.assertEqual(len(result['toc']),1)
        self.assertFalse(result['toc'][0]['problem'])
        self.assertFalse(result['toc'][0]['editable'])
        self.assertEqual(len(list(au.iter_content_paragraphs(self.d))),3)
        p.paragraph_format.line_spacing=1.5
        self.d.save(self.path)
        self.assertTrue(school22.index(self.path)['toc'][0]['problem'])
        self.assertFalse(school22.header_error('ii','成都理工大学专业学位硕士学位论文'))
        self.assertTrue(school22.header_error('i','成都理工大学专业学位硕士学位论文'))
