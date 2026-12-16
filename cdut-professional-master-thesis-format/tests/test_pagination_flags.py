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
