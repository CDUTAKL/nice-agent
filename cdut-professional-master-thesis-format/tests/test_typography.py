import sys
from pathlib import Path
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from typography import inspect_source,source_review


def test_inherited_east_asia_and_direct_override(tmp_path):
    d=Document()
    parent=d.styles.add_style('Parent',WD_STYLE_TYPE.PARAGRAPH)
    parent._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'宋体')
    s=d.styles.add_style('Child',WD_STYLE_TYPE.PARAGRAPH)
    s.base_style=parent
    p=d.add_paragraph('继承',s)
    run=p.add_run('直接')
    prop=run._element.get_or_add_rPr()
    prop.get_or_add_rFonts().set(qn('w:eastAsia'),'黑体')
    size=OxmlElement('w:w')
    size.set(qn('w:val'),'90')
    prop.append(size)
    for tag in ['snapToGrid','autoSpaceDE','autoSpaceDN','overflowPunct']:
        x=OxmlElement('w:'+tag)
        x.set(qn('w:val'),'0')
        p._p.get_or_add_pPr().append(x)
    file=tmp_path/'font.docx'
    d.save(file)
    data=inspect_source(file)
    assert {s['face'] for s in data['fonts']}=={'宋体','黑体'}
    assert not data['east_asia_unresolved']
    assert len([s for s in data['paragraph_format'] if s['source']=='direct' and s['value']=='0'])==4
    assert any('字符缩放 90%' in s for s in source_review(data))
    assert data['compatibility']['modes']


def test_theme_fallback_and_cycle(tmp_path):
    d=Document()
    p=d.add_paragraph()
    fonts=p.add_run('中文')._element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn('w:eastAsiaTheme'),'minorEastAsia')
    fonts.set(qn('w:eastAsia'),'Literal')
    el=OxmlElement('w:lang')
    el.set(qn('w:eastAsia'),'zh-CN')
    fonts.getparent().append(el)
    s=d.styles.add_style('Loop',WD_STYLE_TYPE.PARAGRAPH)
    s.base_style=s
    p.style=s
    path=tmp_path/'theme.docx'
    d.save(path)
    source=inspect_source(path)
    assert source['fonts'][0]['theme']=='minorEastAsia'
    assert source['fonts'][0]['face'] not in (None,'Literal')
    assert source['style_notes']
