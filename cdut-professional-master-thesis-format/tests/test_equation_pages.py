"""只用合成字符与像素检验墨迹测量、引导语匹配及未决状态。"""
from pathlib import Path
import sys
from types import SimpleNamespace

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'scripts'))
from equation_checks import leader_hint, active_right_tabs
from equation_pages import review_displays
from render_probe import _ink_band, recount


def test_dot_leader_inheritance_and_clear():
    d = Document()
    d.styles['Normal'].paragraph_format.tab_stops.add_tab_stop(Pt(120), WD_TAB_ALIGNMENT.RIGHT,
                                                              WD_TAB_LEADER.DOTS)
    p = d.add_paragraph('(1-2)')
    assert leader_hint(p) == 'unconfirmed'
    p.text = 'x\t(1-2)'
    assert leader_hint(p) == 'tab'
    p.paragraph_format.tab_stops.add_tab_stop(Pt(120), WD_TAB_ALIGNMENT.CLEAR)
    assert not list(active_right_tabs(p))
    assert leader_hint(p) == 'unconfirmed'
    p.text = 'x……(1-2)'
    assert leader_hint(p) == 'text'


def test_band_gaps_and_boundary():
    pix = SimpleNamespace(x=10, y=2, stride=16)
    line = bytes([1,1]+[0]*12+[1,1])
    fragment = bytes([0]*15+[1])
    mask = line*12+bytes(16*6)+fragment*3
    assert _ink_band(pix,mask,1,True) == (2,14,18,[12],True)
    assert _ink_band(pix,mask,1,False) == (2,23,18,[12],False)
    assert not _ink_band(pix,mask+fragment*4,1,True)[-1]
    assert not _ink_band(pix,line*12+bytes(16*2)+fragment,1,True)[-1]
    assert _ink_band(pix,bytes(16*20),1,True) is None


def test_paired_lead_and_unresolved():
    doc = Document()
    doc.add_paragraph('相应的控制方程为')
    doc.add_table(rows=1, cols=3)
    doc.add_paragraph('上一行已经结束。')
    doc.add_table(rows=1, cols=3)
    findings = []
    def add(*args):
        findings.append(args)
    rows = [dict(table_index=i, row=1, number=dict(chapter=2,sequence=i)) for i in range(1,4)]
    rows += [dict(location='missing')]
    auditor = SimpleNamespace(doc=doc, stats=dict(formulas=rows), add=add)
    probe = dict(objects={'式2-1':dict(previous_page_tail='前文相应的控制方程为',ink_pt=[88,108]),
                          '式2-2':dict(previous_page_tail='上一行已经结束',ink_pt=[88,108])})
    review_displays(auditor, probe)
    assert probe['display_review']['leads'] == ['式2-1']
    assert probe['display_review']['pending'] == ['式2-3','missing']
    assert len(findings)==1 and findings[0][0]=='FORMULA-PDF-LEAD'
    assert 'previous_page_tail' not in probe['objects']['式2-1']


def test_recount_after_recovery():
    row = dict(status='unresolved',last_row='unresolved')
    probe = dict(objects={'表1-2':row})
    recount(probe)
    assert len(probe['issues']) == 2
    row.update(status='same_page',last_row='same_page')
    recount(probe)
    assert not probe['issues'] and probe['counts']['表'] == {'same_page':1}
