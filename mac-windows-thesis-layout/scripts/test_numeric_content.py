"""合成的双端 PDF，不需要 Word、学校模板或实际稿件。"""
import json
import os
from pathlib import Path
import subprocess
import sys

import fitz
import pytest
from docx import Document

from guards import reject, release_check


def test_precise_content_rejects_real_pdf_changes(tmp_path):
    base = 'Load correlation coefficient = -0.85. Energy = 10.25 kWh.'
    doc = Document()
    doc.add_paragraph(base)
    source = tmp_path / '稿件.docx'
    doc.save(source)
    for name, text in [('base', base), ('changed', base.replace('-', '+').replace('10.25', '102.5'))]:
        with fitz.open() as pdf:
            page = pdf.new_page()
            page.insert_text((72, 110), text)
            page.insert_text((290, 815), '1')
            pdf.save(tmp_path / (name + '.pdf'))
    out = tmp_path / 'report'
    run = subprocess.run([sys.executable, '-B', str(Path(__file__).with_name('layout.py')),
                          str(source), str(tmp_path / 'base.pdf'), '--word-pdf',
                          str(tmp_path / 'changed.pdf'), '--out', str(out), '--strict'],
                         capture_output=True, encoding='utf8', env=dict(os.environ, PYTHONUTF8='1'))
    assert run.returncode == 2, (run.stdout, run.stderr)
    data = json.loads((out / 'before.json').read_bytes())
    # 旧锚点会保留相同的 085、1025，精确核对仍须找到两处不同。
    assert data['page_text_diff'] == [] and not data['moved']
    delta = data['numeric_content']
    assert delta['count'] == 2
    assert [(d['reference']['value'], d['current']['value']) for d in delta['changes']] == [
        ('-0.85', '+0.85'), ('10.25kWh', '102.5kWh')]
    assert all(d['reference']['printed'] == '1' for d in delta['changes'])
    assert delta['reference_digest'] != delta['current_digest']
    assert '数值' in ' '.join(data['release']['failures'])
    assert '+0.85' in (out / 'review.txt').read_text(encoding='utf-8-sig')
    for name in ('mac-1.png', 'word-1.png'):
        assert (out / name).is_file()


@pytest.mark.parametrize(('before', 'after'), [
    ('负荷 -0.85', '负荷 +0.85'), ('10.25 kWh', '102.5 kWh'),
    ('1.5e-4', '1.5e+4'), ('6.7%', '6.7‰'), ('5%', '5'),
    ('4±0.2', '4+0.2'), ('p≤0.05', 'p<0.05'), ('0.05 < p', '0.05 > p'),
    ('1 mW', '1 MW'), ('能量(kWh)', '能量(kW)'), ('5 kWh/15 min', '5 kWh/15 s'),
    ('5 m²', '5 m³'), ('10 25', '1025'), ('1.25', '1.26'),
])
def test_number_and_unit_changes(before, after):
    from numeric_content import compare, extract
    result = compare(extract([before]), extract([after]))
    assert result['count'] > 0, result
    assert result['current_digest'] != result['reference_digest']


def test_reflow_is_not_a_numeric_change():
    from numeric_content import compare, extract
    ref = extract(['A ≤ −０．８５\n10.25 kWh/15 min', 'B 2.0E−3 ± 5％'])
    cur = extract(['A < =\n- 0.85', '10.25\nkWh / 15 min\nB 2.0e-3', '±\n5 %'])
    delta = compare(ref, cur)
    assert delta['count'] == 0
    assert delta['reference_digest'] == delta['current_digest']


def test_physical_locations_and_content_only_alignment():
    from numeric_content import compare, extract
    a = extract(['标题 12', '样本 8 -0.85 4 5'])
    b = extract(['标题 12', '样本 8', '改动\n+0.85 4 5 9'])
    delta = compare(a, b)
    assert delta['count'] == 2
    change, added = delta['changes']
    assert change['reference']['physical'] == 2
    assert change['current']['physical'] == 3 and change['current']['line'] == 2
    assert added['reference'] is None and added['current']['value'] == '9'
    assert compare(b, a)['changes'][-1]['current'] is None


def test_repair_must_not_change_content_or_claim_unreadable_page():
    from numeric_content import compare, extract
    old = dict(target=3, pages=3, size_changes=[], matched=120, missing=[], fonts=[],
               text_digest='same', extra_gaps=[], moved=[[1, 2, 1, 0]])
    word = dict(physical_pages=3, toc=[], tables=[])
    ref = extract(['-0.85'])
    old['numeric_content'] = compare(ref, ref)
    new = dict(old, moved=[], numeric_content=compare(ref, extract(['+0.85'])))
    assert any('数值' in r for r in reject(old, new, word, word))
    blank = extract(['', '10.25'])
    no_text = dict(old, moved=[], numeric_content=compare(blank, blank))
    gate = release_check(no_text, word, dict(count=0, review_tables=[]))
    assert not gate['failures'] and any('文本层' in r for r in gate['review'])


@pytest.mark.parametrize(('before', 'after'), [
    ('80%CI', '80 % CI'),
    ('负荷 2.0 × 10⁻³ MW', '负荷 2.0 × 10^-3 MW'),
    ('10.25 kW·h', '10 . 25 kWh'),
    ('单位 10 m²', '单位 10 m^2'),
])
def test_typographical_variants(before, after):
    from numeric_content import compare, extract
    assert not compare(extract([before]), extract([after]))['changes']


def test_exponent_signs_and_split_unit_positions():
    from numeric_content import compare, extract
    a = extract(['10⁺³ kW'])
    b = extract(['10⁻³ kW'])
    assert compare(a, b)['count'] == 1
    a = extract(['数量 54', 'kWh'])
    b = extract(['数量 54 kW'])
    item = compare(a, b)['changes'][0]
    assert item['reference']['physical'] == 1
    assert item['reference']['end_physical'] == 2
    assert item['current']['physical'] == 1


def test_no_numeric_evidence_cannot_be_reported_as_passed():
    info = dict(target=3, pages=3, size_changes=[], matched=120, missing=[], moved=[], extra_gaps=[])
    gate = release_check(info, dict(physical_pages=3, tables=[]), dict(count=0, review_tables=[]))
    assert any('数值' in r for r in gate['review'])


@pytest.mark.parametrize(('before', 'after'), [
    ('H₁', 'H₂'), ('H⁽¹⁾', 'H⁽²⁾'), ('q=e₍ₖ₎', 'q=e₍ⱼ₎'),
    ('Hᵢ', 'Hⱼ'), ('H¹', 'H₁'), ('H¹', 'H1'), ('Hⁿ', 'H'),
    ('⁽¹⁾', '⁽²⁾'), ('₍ₖ₎', '₍ⱼ₎'), ('×10⁻³', '×10⁺³'),
    ('×10⁻³', '÷10⁻³'), ('×10⁻³', '×10⁻⁴'),
])
def test_standalone_indices_preserve_role_and_value(before, after):
    from numeric_content import compare, extract
    result = compare(extract([before]), extract([after]))
    assert result['count'] == 1
    assert result['reference_digest'] != result['current_digest']


@pytest.mark.parametrize(('before', 'after'), [
    ('H₁', 'H_1'), ('H₁', 'H_{1}'), ('H⁽¹⁾', 'H ^ (1)'),
    ('q=e₍ₖ₎', 'q = e_{(k)}'), ('q=e₍ₖ₎', 'q=e_(k)'),
    ('H⁽¹⁾', 'H\n⁽ ¹ ⁾'), ('×10⁻³', '× 10 ^ {−3}'),
])
def test_index_typography_preserves_equivalent_content(before, after):
    from numeric_content import compare, extract
    result = compare(extract([before]), extract([after]))
    assert not result['changes'] and result['reference_digest'] == result['current_digest']


def test_index_changes_report_original_glyphs_and_pages():
    from numeric_content import compare, describe, extract
    result = compare(extract(['标题', 'q=e₍ₖ₎']), extract(['q=e₍ⱼ₎']))
    item = result['changes'][0]
    assert item['reference']['physical'] == 2 and item['current']['physical'] == 1
    report = '\n'.join(describe(result))
    assert 'e₍ₖ₎' in report and 'e₍ⱼ₎' in report
