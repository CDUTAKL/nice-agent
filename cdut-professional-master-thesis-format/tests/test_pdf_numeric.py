"""对同版论文的导出结果核对数值，模板和用户稿件均不进入测试。"""
import json
import os
from pathlib import Path
import subprocess
import sys

from docx import Document
import pymupdf
import pytest

ROOT = Path(__file__).resolve().parents[1]


def _make_pdf(path, pages):
    with pymupdf.open() as pdf:
        for n, lines in enumerate(pages, 1):
            page = pdf.new_page()
            page.insert_text((90, 35), 'Header 8')
            for line, text in enumerate(lines):
                page.insert_text((90, 144 + line * 24), text)
            page.insert_text((293, 814), str(n))
        pdf.save(path)


@pytest.mark.parametrize(('variant', 'count'), [('same', 0), ('reflow', 0), ('changed', 2), ('index', 1)])
def test_pdf_audit_content_evidence(tmp_path, variant, count):
    doc = Document()
    doc.add_paragraph('Load = -0.85. Energy = 10.25 kWh.')
    source = tmp_path / 'source.docx'
    doc.save(source)
    base, current = tmp_path / 'reference.pdf', tmp_path / 'candidate.pdf'
    initial = [['Records 40'], ['Load = -0.85. Energy = 10.25 kWh.']]
    if variant == 'index':
        # Helvetica 内置了这两个 Unicode 上标，公开回归无需系统数学字体。
        initial = [['Records 40'], ['H¹']]
    _make_pdf(base, initial)
    pages = {'same': initial, 'reflow': [['Records 40', 'Load = -0.85.'], ['Energy =', '10.25', 'kWh.']],
             'changed': [['Records 40', 'Load = +0.85.'], ['Energy = 102.5 kWh.']]}
    pages['index'] = [['Records 40', 'H²'], ['Explanation']]
    _make_pdf(current, pages[variant])
    originals = [p.read_bytes() for p in (source, base, current)]
    env = dict(os.environ, PYTHONUTF8='1')
    env.pop('CDUT_TEMPLATE', None)
    result = subprocess.run([sys.executable, '-B', str(ROOT / 'scripts/audit_docx.py'), str(source),
                             '--pdf', str(current), '--reference-pdf', str(base),
                             '--output-dir', str(tmp_path), '--fail-on', 'blocker'],
                            capture_output=True, env=env, encoding='utf8')
    # 合成件缺封面等结构。单看总退出码会把无关的格式错误误记成数值检出的证据。
    assert result.returncode in (0, 2), result.stderr
    report = json.loads((tmp_path / 'source_audit.json').read_bytes())
    markdown = (tmp_path / 'source_audit.md').read_text(encoding='utf8')
    delta = report['pagination_flags']['numeric_content']
    assert delta['count'] == count and '同稿数值与符号' in markdown
    assert '只读取 DOCX' not in markdown and 'PDF 文本与页面证据' in markdown
    assert '转曲文字' in markdown and '改变字符基线' in markdown
    rows = [r for r in report['findings'] if r['code'] == 'INTEGRITY-PDF-NUMERIC']
    assert len(rows) == int(bool(count))
    if count:
        assert result.returncode == 2
        assert rows[0]['severity'] == 'blocker' and rows[0]['basis'] == '文件与引用完整性'
        assert rows[0]['fixability'] == 'manual' and rows[0]['actual'] == count
        change = delta['changes'][0]
        assert change['reference']['physical'] == 2 and change['current']['physical'] == 1
        if variant == 'index':
            assert 'H¹' in markdown and 'H²' in markdown
            assert change['reference']['value'] == 'H^1' and change['current']['value'] == 'H^2'
        else:
            assert '-0.85' in markdown and '+0.85' in markdown and '102.5kWh' in markdown
    assert originals == [p.read_bytes() for p in (source, base, current)]


def test_numeric_module_is_shared_when_both_skills_are_available():
    peer = ROOT.parent / 'mac-windows-thesis-layout'
    if peer.is_dir():
        assert (ROOT / 'scripts/numeric_content.py').read_bytes() == (peer / 'scripts/numeric_content.py').read_bytes()
    version = json.loads((ROOT / 'references/audit-rules.json').read_bytes())['skill_version']
    for skill in [ROOT] + ([peer] if peer.is_dir() else []):
        metadata = (skill / 'SKILL.md').read_text(encoding='utf8').split('---')[1]
        assert f'  version: "{version}"' in metadata
