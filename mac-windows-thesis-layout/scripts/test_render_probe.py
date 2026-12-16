"""合成文档只测试定位和裁切边界，不带实际论文数据。"""
from pathlib import Path
import sys

import pymupdf as fitz
import pytest

sys.path.insert(0,str(Path(__file__).resolve().parent))
from printed_pages import scan_pdf
from render_probe import scan_render,compare_render,font_evidence


def _scan(path,doc,spec,locations):
    doc.save(path)
    doc.close()
    scan=scan_pdf(path)
    scan['objects'].update(locations)
    return scan_render(path,scan,dict(objects=spec,equations={}))


def test_figure_and_caption_on_different_pages(tmp_path):
    d=fitz.open()
    p=d.new_page()
    pix=fitz.Pixmap(fitz.csRGB,fitz.IRect(0,0,100,60),False)
    pix.clear_with(120)
    p.insert_image((100,515,500,755),pixmap=pix)
    d.new_page().insert_text((200,90),'caption')
    r=_scan(tmp_path/'figure.pdf',d,{'图1-1':{'sizes_pt':[[400,240]]}},
            {'图1-1':[dict(physical=2,printed='2',top=80)]})
    assert r['issues']==[['图1-1','separated']]


def test_table_header_and_tail_separately(tmp_path):
    d=fitz.open()
    d.new_page().insert_text((130,753),'Table 1-2')
    p=d.new_page()
    p.insert_text((100,90),'time category')
    p.insert_text((100,111),'last 595')
    r=_scan(tmp_path/'table.pdf',d,{'表1-2':dict(first=['time','category'],last=['last','595'])},
            {'表1-2':[dict(physical=1,printed='1',top=742)]})
    assert r['objects']['表1-2']['status']=='separated'
    assert r['objects']['表1-2']['last_row']=='next_page'


def formula(path,clip):
    d=fitz.open()
    p=d.new_page()
    p.insert_text((205,300),'SUM = 3',fontsize=22)
    # 仅给公式内容增加裁切路径，字号和编号均不变。
    if clip:
        ref=p.get_contents()[0]
        y,h=(0,552) if clip=='top' else (549,293)
        d.update_stream(ref, f'q 0 {y} 595 {h} re W n\n'.encode()+d.xref_stream(ref)+b'\nQ')
    p.insert_text((490,295),'(2-1)')
    p.insert_text((290,788),'1')
    return _scan(path,d,{},{})


@pytest.mark.parametrize('side,word',[('top','上缘'),('bottom','下缘')])
def test_clip_while_number_and_font_are_unchanged(tmp_path,side,word):
    base=formula(tmp_path/'plain.pdf',None)
    test=formula(tmp_path/'clipped.pdf',side)
    assert not base['issues']
    assert any(word in issue for issue in test['objects']['式2-1']['risks'])
    change=compare_render(base,test)
    assert change['equations'][0]['delta_pt']<0
    assert change['equations'][0]['review']
    assert font_evidence(test,{'fonts':[]},'Cambria Math')['math_default_not_observed']


def test_unreadable_is_not_passed(tmp_path):
    d=fitz.open()
    d.new_page()
    r=_scan(tmp_path/'bad.pdf',d,{'图1-1':{}},{})
    assert r['issues']==[['图1-1','unresolved']]
