from pathlib import Path
import sys
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from pagination_flags import inspect_flags

def test_override_and_inheritance(tmp_path):
    d = Document()
    s = d.styles.add_style('Parent', WD_STYLE_TYPE.PARAGRAPH)
    s.paragraph_format.keep_with_next = True
    child = d.styles.add_style('Child', WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = s
    d.add_paragraph('Inherited', child)
    d.add_paragraph('Disabled', child).paragraph_format.keep_with_next = False
    p = d.add_table(1,1).cell(0,0).paragraphs[0]
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = True
    file = tmp_path/'a.docx'
    d.save(file)
    result = inspect_flags(file)['summary']
    assert result['非标题']['keepNext继承开启'] == 1
    assert result['非标题']['keepNext直接关闭'] == 1
    assert result['表格']['同时开启'] == 1
    assert result['合计']['任一开启'] == 2


def test_only_headings_exempt(tmp_path):
    from docx.oxml import OxmlElement
    d = Document()
    d.add_heading('标题',1).paragraph_format.keep_with_next = True
    d.add_paragraph('孤行控制').paragraph_format.widow_control = True
    d.add_paragraph('强制分页').paragraph_format.page_break_before = True
    p = d.add_paragraph('取消行号')
    p._p.get_or_add_pPr().append(OxmlElement('w:suppressLineNumbers'))
    p = d.add_table(1,1).cell(0,0).paragraphs[0]
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = True
    file = tmp_path/'marks.docx'
    d.save(file)
    check = inspect_flags(file)['marker_check']
    assert check['indices']==[3,4,5] and check['count']==3 and not check['clear']
    p.paragraph_format.keep_together = p.paragraph_format.keep_with_next = False
    d.paragraphs[2].paragraph_format.page_break_before = False
    d.paragraphs[3]._p.remove(d.paragraphs[3]._p.pPr)
    d.save(file)
    assert inspect_flags(file)['marker_check']['clear']


def test_table_style_needs_review(tmp_path):
    d = Document()
    d.add_table(1,1).style='Table Grid'
    d.styles['Table Grid'].paragraph_format.keep_together=True
    file=tmp_path/'table.docx'
    d.save(file)
    check=inspect_flags(file)['marker_check']
    assert not check['clear'] and check['review_tables']==[1]


def test_section_restart_and_explicit_break_are_separate(tmp_path):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    d = Document()
    d.settings.odd_and_even_pages_header_footer = True
    d.add_page_break()
    num = OxmlElement('w:pgNumType')
    num.set(qn('w:start'), '0')
    d.sections[-1]._sectPr.append(num)
    f = tmp_path/'restart.docx'
    d.save(f)
    check = inspect_flags(f)
    assert check['layout']['even_odd']
    assert check['layout']['numbering_restarts'][0]['start']=='0'
    assert check['layout']['manual_breaks']==1
    assert check['marker_check']['count']==0
