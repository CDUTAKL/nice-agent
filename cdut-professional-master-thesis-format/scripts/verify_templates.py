"""在本机只读回归两个已知版本，不上传 DOCX，也不打印文件路径、论文内容或批注原文。"""
from pathlib import Path
import argparse
import json
import os
import subprocess
import sys
import tempfile

from template42 import TEMPLATE_HASHES, TEMPLATE_SHA, rules, sha
from safe_repair import repair


def require(ok, why):
    # 不用 assert，避免 python -O 关闭验证。
    if not ok:
        raise ValueError(why)


def verify_record(report, digest):
    stats = report['stats']
    src = report['source']
    require(src['unchanged'] and src['sha256_after']==src['sha256_before']==digest,'源文件被改变')
    require(stats['sections']==14, '模板分节识别失败')
    toc = stats['toc_index']
    expected = 23 if digest==TEMPLATE_SHA else 0
    require((toc['count'],toc['nested'],toc['deviations'])==(23,expected,0), '目录覆盖不正确')
    special = stats['school42']
    rows = special['rows']
    require(special['enabled'] and [r['id'] for r in rows]==list(range(42)), '缺少批注记录')
    require(rows[6]['locations']==['段25'] and rows[7]['locations']==['段26'],'题名作者混淆')
    require(rows[19]['objects']==24, '目录标题或条目缺失')
    require(rows[28]['objects']==1 and rows[33]['objects']==1, '公式或续表定位错误')
    require(all(not rows[k]['findings'] for k in (6,7,19,22,33)), '关键对象存在非预期差异')
    # 两份校方原件都保留空白分隔。要求命中此冲突且仅以人工复核呈现。
    hints = rows[28]['findings']
    require(len(hints)==1 and hints[0]['field']=='点引线待核'
            and hints[0]['basis']=='人工复核'
            and hints[0]['actual']==dict(count=1,locations=rows[28]['locations']),
            '示例公式的点引线冲突未被正确记录')
    require(special['unlocated']==[26], '无 PDF 时应仅保留第 26 项未定位')
    checks=report['findings']
    require(not any(i['code'] in ('STRUCTURE-PROTECT-001','ALIGN-UNKNOWN') for i in checks),
            '保护或逻辑对齐值误判')
    require(all(i.get('basis') for i in checks),'报告漏标依据')
    require(not any(i['severity'] in ('blocker','major') for i in checks),'模板出现未解释的高等级提示')
    # 不能通过跳过某类检查让误报数变为零。保留真实的 0.75 磅表线和参考文献样式冲突。
    require(any('线宽' in f['field'] and f['actual']==.75 and f['expected']==.5 for f in rows[24]['findings']),
            '实测表线差异丢失')
    require(any(f['field']=='对齐' and f['expected']=='left' for f in rows[38]['findings']),
            '参考文献对齐差异丢失')
    return dict(sha256=digest, sections=stats['sections'],toc=toc['count'], nested=toc['nested'],
                title=rows[6]['locations'], author=rows[7]['locations'], rules=len(rows),
                unlocated=special['unlocated'], checks=report['summary']['checks'],
                severity=report['summary']['findings_by_severity'],
                special= {str(r['id']): len(r['findings']) for r in rows if r['findings']})


def run(files, repeats):
    originals = {sha(p):p for p in files}
    require(len(files)==2 and set(originals)==TEMPLATE_HASHES,'需要两个不同的已核验原始模板')
    require(repeats>=2,'需要至少两轮')
    notes=[rules(p) for p in files]
    require(notes[0]==notes[1], '两版 42 项批注不一致')
    output = []
    with tempfile.TemporaryDirectory() as tmp:
        for digest, src in sorted(originals.items()):
            baseline = None
            # 交替使用命令行和环境变量，确保总控子进程也能选中指定版本。
            for i in range(repeats):
                directory = Path(tmp)/digest[:8]/str(i)
                args=[sys.executable,'-B',str(Path(__file__).with_name('audit_docx.py')),
                      str(src),'--output-dir',str(directory),'--fail-on','major']
                env=dict(os.environ,PYTHONUTF8='1')
                env.pop('CDUT_TEMPLATE',None)
                if i%2:
                    env['CDUT_TEMPLATE']=str(src)
                else:
                    args.extend(['--template',str(src)])
                step=subprocess.run(args,env=env,capture_output=True,encoding='utf8')
                require(step.returncode==0, f'完整审计失败，第 {i+1} 轮，退出码 {step.returncode}。请单独运行 audit_docx.py 核对')
                report = json.loads(next(directory.glob('*_audit.json')).read_bytes())
                md = next(directory.glob('*_audit.md')).read_text(encoding='utf8')
                require('依据与覆盖情况' in md and '42 项专项' in md,'Markdown 证据缺失')
                summary=verify_record(report,digest)
                require(report['stats']['school42']['sha256']==digest,'实际调用了错误的模板')
                report.pop('generated_at')
                if baseline is None:
                    baseline = report
                require(report==baseline, '重复审计结果不稳定')
                require(sha(src)==digest,'原件哈希变化')
            target=directory/'refused.docx'
            log=directory/'refused.json'
            try:
                repair(src,target,log)
            except ValueError as exc:
                require('模板' in str(exc),'未按模板保护规则拒绝')
            else:
                raise ValueError('未拒绝将模板作为待修稿')
            require(not target.exists() and not log.exists() and sha(src)==digest,'保护失败')
            output.append(summary)
    return dict(rounds_per_template=repeats, unchanged=True, stable=True, matching_comments=True,
                repair_refused=True, templates=output)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('templates',type=Path,nargs=2)
    parser.add_argument('--repeat',type=int,default=3)
    args=parser.parse_args()
    print(json.dumps(run(args.templates,args.repeat),ensure_ascii=False,indent=2))
