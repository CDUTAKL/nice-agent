"""用内存创建的简表验证原页与 Word 网格的对应关系。"""
from pathlib import Path
import sys

import pytest

fitz = pytest.importorskip('pymupdf')
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'scripts'))
from table_render import inspect_table_pages


def _table(page, y, index, wrap=False, merged=False, notes=False):
    def text(x, dy, s, size=10):
        page.insert_text((x, y+dy), s, fontsize=size, fontname='china-s' if not s.isascii() else 'helv')

    # 表头用分段线，下横线用填充窄矩形，底线用描边。
    for x in (25, 105):
        page.draw_line((x, y), (x+80, y), width=1.5)
    page.draw_rect((25, y+29.7, 185, y+30.3), color=None, fill=(0, 0, 0))
    page.draw_line((25, y+66), (185, y+66), width=1.5)
    if wrap:
        text(35, 11, '累计能')
        text(35, 24, '量')
        text(110, 11, 'Rate/')
        text(110, 24, '%')
    else:
        text(35, 15, '累计能量')
        text(110, 15, 'Rate/%')
    text(35, 42, 'Zone')
    if not merged:
        text(35, 60, 'Area')
    text(110, 42, str(index+20))
    text(110, 60, str(index+10))
    if notes:
        text(25, 76, '注', 9)
        text(35, 76, ': values', 9)
        text(25, 91, 'Paragraph text', 12)
    return dict(index=index, rows=3, grid_pt=[80, 80], header_rows=1,
                vmerges=[(2, 1, 2)] if merged else [],
                cells=[['累计能量', 'Rate/%'], ['Zone', str(index+20)],
                       ['Zone' if merged else 'Area', str(index+10)]])


def _run(path, bodies, width=160, **options):
    return inspect_table_pages(path, {'表1-1':dict(bodies=bodies, content_width_pt=width, **options)},
                               {'表1-1':dict(physical=1, top=20, status='unresolved')})


def test_pdf_table_measures_subtables_wrap_alignment_and_note_gap(tmp_path):
    path = tmp_path/'sub.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        bodies = [_table(page, 44, 1, wrap=True), _table(page, 142, 2, merged=True, notes=True)]
        doc.save(path)
    report = _run(path, bodies, width=158, note=True, next_kind='body', next_text='Paragraph text')
    table = report['tables']['表1-1']
    assert table['status'] == 'same_page'
    one, two = table['bodies']
    assert [x['last'] for x in one['breaks']] == ['量', '%']
    assert one['mean_row_pt'] == 22
    assert one['data_pitch_pt'] == [18]
    assert two['merged_offsets'] == [dict(row=2, column=1, delta_pt=-9)]
    assert table['gap']['delta_pt'] == 15 and table['gap']['review']
    assert {x['code'] for x in report['findings']} == {
        'TABLE-PDF-WRAP', 'TABLE-PDF-MERGE', 'TABLE-PDF-WIDTH'}


def test_pdf_table_sufficient_space_and_missing_evidence(tmp_path):
    path = tmp_path/'single.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        body = _table(page, 44, 1)
        page.insert_text((25, 148), 'Following paragraph', fontsize=12)
        doc.save(path)
    report = _run(path, [body], next_kind='body', next_text='Following paragraph')
    assert not report['findings']
    assert not report['tables']['表1-1']['gap']['review']
    assert _run(path, [body, body])['tables']['表1-1']['status'] == 'unresolved'
    body['cells'][-1] = ['Different', '9999']
    assert _run(path, [body])['tables']['表1-1']['status'] == 'unresolved'
    assert _run(None, [body])['status'] == 'unavailable'
    assert _run(tmp_path/'missing.pdf', [body])['status'] == 'unavailable'


def test_numeric_fragment_needs_column_corroboration(tmp_path):
    path = tmp_path/'numbers.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        for y in (40, 60, 140):
            page.draw_line((25, y), (185, y), width=1)
        for y, a, b in [(54, 'Total', 'Count'), (75, '1', '57.'), (86, '', '1'),
                        (108, '2', '9'), (129, '12', '3')]:
            if a:
                page.insert_text((34, y), a, fontsize=10)
            page.insert_text((115, y), b, fontsize=10)
        doc.save(path)
    body = dict(index=3, rows=4, grid_pt=[80, 80], header_rows=1,
                cells=[['Total', 'Count'], ['1', '57.1'], ['2', '9'], ['12', '3']])
    report = _run(path, [body], next_kind='heading')
    assert len(report['findings']) == 1
    issue = report['findings'][0]
    assert issue['code'] == 'TABLE-PDF-WRAP'
    assert issue['actual']['column'] == 2 and issue['actual']['source'] == '57.1'
    assert report['tables']['表1-1']['gap']['status'] == 'not_applicable'


def test_partial_table_repeating_last_row_is_not_marked_complete(tmp_path):
    path = tmp_path/'split.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        body = _table(page, 44, 1, wrap=True)
        doc.save(path)
    # 表头有两行，第一张实页恰好显示三行加一处折行，且最后一组数据在后页重复。
    body['cells'].append(body['cells'][-1])
    body['rows'] += 1
    report = _run(path, [body])
    assert report['tables']['表1-1']['status'] == 'unresolved'


@pytest.mark.parametrize("height, expected", [(11, True), (17, False), (29, True)])
def test_pdf_row_density_relative_to_font_size(tmp_path, height, expected):
    path = tmp_path/'density.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        for row in (0, 1, 3):
            y = 40 + row * height
            page.draw_line((25, y), (185, y), width=1)
        cells = [['Load', 'Time'], ['10', '08'], ['11', '09']]
        for row, (load, time) in enumerate(cells):
            y = 40 + row * height + 9
            page.insert_text((30, y), load, fontsize=10)
            page.insert_text((110, y), time, fontsize=10)
        doc.save(path)
    report = _run(path, [dict(index=1, grid_pt=[80, 80], header_rows=1, cells=cells)])
    assert report['tables']['表1-1']['bodies'][0]['mean_row_pt'] == height
    assert bool([i for i in report['findings'] if i['code'] == 'TABLE-PDF-DENSITY']) == expected
