"""总控必须把同稿证据送到格式报告，不能只凭页数或命令退出码验收。"""
import json
import os
from pathlib import Path
import subprocess
import sys

from docx import Document
import pymupdf
import pytest

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT.parent / 'cdut-professional-master-thesis-format'
sys.path.insert(0, str(ROOT / 'scripts'))
import orchestrate as app


def make_pdf(target, text):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        if text:
            page.insert_text((80, 120), text)
        else:
            # 只有矢量线条的页面可见非空，内容不能由空文本推断。
            page.draw_line((100, 180), (200, 190))
        page.insert_text((290, 811), '1')
        pdf.save(target)


@pytest.fixture
def files(tmp_path):
    doc = Document()
    doc.add_paragraph('Sample -0.85 and 10.25 kWh')
    doc.save(tmp_path / 'paper.docx')
    make_pdf(tmp_path / 'base.pdf', 'Sample -0.85 and 10.25 kWh')
    make_pdf(tmp_path / 'current.pdf', 'Sample +0.85 and 102.5 kWh')
    return tmp_path


def call(folder, mode, *extra, ok=True):
    env = dict(os.environ, PYTHONUTF8='1')
    env.pop('CDUT_TEMPLATE', None)
    run = subprocess.run([sys.executable, '-B', str(ROOT / 'scripts/orchestrate.py'),
                          mode, str(folder / 'paper.docx'), '--output-dir', str(folder / 'out'),
                          '--engine-root', str(ENGINE), *extra], capture_output=True,
                         encoding='utf8', env=env)
    if ok:
        assert run.returncode == 0, (run.stdout, run.stderr)
        return app.load_manifest(folder / 'out/run-manifest.json')
    assert run.returncode != 0, run.stdout
    return run.stderr


def pair(folder):
    return ['--pdf', str(folder / 'current.pdf'), '--baseline-pdf', str(folder / 'base.pdf')]


def test_previous_draft_only_uses_page_counts(files):
    report = call(files, 'verify', *pair(files))
    assert report['page_count_comparison']['status'] == 'within_tolerance'
    assert 'same_document_comparison' not in report
    assert 'source_audit_json' not in report['artifacts']


def test_explicit_check_blocks_numeric_changes_and_keeps_manual_review(files):
    args = ['--same-document', *pair(files)]
    report = call(files, 'verify', *args)
    assert report['same_document_comparison']['count'] == 2
    assert report['page_count_comparison']['status'] == 'within_tolerance'
    assert 'same_document_numeric_changes' in report['release_gate']['reasons']
    assert report['release_gate']['status'] == 'release_blocked'
    markdown = Path(report['artifacts']['source_audit_markdown']).read_text(encoding='utf8')
    assert '102.5kWh' in markdown and '只读取 DOCX' not in markdown
    # 人工标注属于用户，变更它不能触发自动覆盖。
    review = files / 'out/visual-qa/manual-review.json'
    note = app.load_json(review)
    note['reviewer'] = 'review in progress'
    review.write_text(json.dumps(note), encoding='utf8')
    resumed = call(files, 'verify', *args, '--resume')
    assert app.load_json(review) == note
    assert resumed['stages'][-1]['status'] == 'reused'
    # 真正换稿时，机器生成新的复核表，原记录单独保留。
    make_pdf(files / 'current.pdf', 'Sample - 0.85 and 10.25 kWh')
    checked = call(files, 'verify', *args, '--resume')
    assert app.load_json(Path(checked['stages'][-1]['preserved_manual_review'])) == note
    assert app.load_json(review)['reviewer'] != note['reviewer']
    assert checked['same_document_comparison']['status'] == 'matched'
    assert checked['inspection_host']['system']


def test_resume_rechecks_both_inputs_even_when_filenames_are_unchanged(files):
    args = ['--same-document', *pair(files)]
    doc = call(files, 'audit', *args)
    first = doc['stages'][-1]
    assert len(first['inputs']) >= 3
    assert doc['same_document_comparison']['count'] == 2
    same = call(files, 'audit', *args, '--resume')
    assert same['stages'][-1]['status'] == 'reused'
    make_pdf(files / 'current.pdf', 'Sample - 0.85 and 10.25kWh')
    current = call(files, 'audit', *args, '--resume')
    assert current['stages'][-1]['status'] == 'completed'
    assert current['same_document_comparison']['status'] == 'matched'
    make_pdf(files / 'base.pdf', 'Sample -0.85 and 10.26 kWh')
    changed = call(files, 'audit', *args, '--resume')
    assert changed['stages'][-1]['status'] == 'completed'
    assert changed['same_document_comparison']['count'] == 1
    assert changed['same_document_comparison']['reference_sha256'] == app.digest(files / 'base.pdf')


@pytest.mark.parametrize('text', ['', 'No measurable values'])
def test_no_text_or_no_numbers_remains_pending(files, text):
    make_pdf(files / 'base.pdf', text)
    make_pdf(files / 'current.pdf', text)
    manifest = call(files, 'audit', '--same-document', *pair(files))
    result = manifest['same_document_comparison']
    assert result['status'] == 'review_required'
    assert 'no_numeric_tokens' in result['reasons']
    if not text:
        assert 'unreadable_pdf_text' in result['reasons']
    # 合成件本身缺少封面等必要章节。另用干净的统计模拟其他条件已满足时的判定。
    gate = app.evaluate_release_gate({'summary': {}}, same_document=result,
                                     visual_confirmation={'valid': True})
    assert gate['status'] == 'review_required'


def test_missing_or_invalid_evidence_cannot_pass(files):
    paths = [files / n for n in ('paper.docx', 'current.pdf', 'base.pdf')]
    for invalid in [{}, {'source': None}, {'pagination_flags': None},
                    {'pagination_flags': {'numeric_content': {'count': 0}}}]:
        result = app.same_document_evidence(invalid, *paths)
        gate = app.evaluate_release_gate({'summary': {}}, same_document=result)
        assert gate['status'] == 'release_blocked'
    assert app.evaluate_release_gate({}, same_document={'status': 'matched'})['status'] == 'release_blocked'


def test_explicit_mode_requires_current_and_reference(files):
    assert '--baseline-pdf' in call(files, 'audit', '--same-document', ok=False)
    assert '--pdf' in call(files, 'audit', '--same-document', '--baseline-pdf', str(files / 'base.pdf'), ok=False)
    assert not (files / 'out/run-manifest.json').exists()


@pytest.mark.parametrize('mode', ['finalize', 'full'])
def test_generated_pdf_is_checked_after_word_export(files, mode, monkeypatch):
    # 只替代 COM 生产步骤。其余审计、核对、页面渲染和报告均使用实际代码。
    monkeypatch.delenv('CDUT_TEMPLATE', raising=False)
    monkeypatch.setattr(app, 'word_process_ids', lambda: [])
    monkeypatch.setattr(app, 'word_com_available', lambda: True)
    monkeypatch.setattr(app, 'powershell_executable', lambda: 'pwsh')
    run = app.run_stage

    def fake_word(manifest, path, name, command, outputs, **kwargs):
        if name != 'word-finalize':
            return run(manifest, path, name, command, outputs, **kwargs)
        working = Path(command[command.index('-InputDocx') + 1])
        outputs[0].write_bytes(working.read_bytes())
        outputs[1].write_bytes((files / 'current.pdf').read_bytes())
        outputs[2].write_text('{"status":"completed"}', encoding='utf8')

    monkeypatch.setattr(app, 'run_stage', fake_word)
    argv = ['orchestrate.py', mode, str(files / 'paper.docx'), '--authorize-word',
            '--same-document', '--baseline-pdf', str(files / 'base.pdf'),
            '--output-dir', str(files / 'out'), '--engine-root', str(ENGINE)]
    if mode == 'full':
        argv.append('--authorize-repair')
    monkeypatch.setattr(sys, 'argv', argv)
    assert app.main() == 0
    report = app.load_manifest(files / 'out/run-manifest.json')
    cmd = next(row['command'] for row in report['stages'] if row['name'] == 'audit-finalized')
    assert Path(cmd[cmd.index('--pdf') + 1]) == (files / 'out/paper.finalized.pdf').resolve()
    assert Path(cmd[cmd.index('--reference-pdf') + 1]) == (files / 'base.pdf').resolve()
    assert report['same_document_comparison']['count'] == 2
    assert 'same_document_numeric_changes' in report['release_gate']['reasons']


def test_copy_and_missing_opt_in_cannot_certify_a_second_export(files):
    (files / 'current.pdf').write_bytes((files / 'base.pdf').read_bytes())
    report = call(files, 'audit', '--same-document', *pair(files))
    assert report['same_document_comparison']['status'] == 'review_required'
    assert 'identical_pdf_bytes' in report['same_document_comparison']['reasons']
    assert '--same-document' in call(files, 'audit', '--resume', *pair(files), ok=False)
    assert '--pdf' in call(files, 'finalize', '--authorize-word', '--same-document',
                           *pair(files), ok=False)
    target = files / 'out/paper.finalized.pdf'
    target.write_bytes((files / 'base.pdf').read_bytes())
    assert '--baseline-pdf' in call(files, 'finalize', '--authorize-word', '--same-document',
                                    '--baseline-pdf', str(target), ok=False)
