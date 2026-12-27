"""让读者知道判断依据。严重度衡量影响，不代表校规出处或修复权限。"""
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

REQUIRED = '学校明确要求'
RECOMMENDED = '建议与经验预警'
EXAMPLE = '模板示例'
PREFERENCE = '项目偏好'
REVIEW = '人工复核'
INTEGRITY = '文件与引用完整性'


def report_stem(source):
    """同一输出标识供独立 CLI 和双端总控共享，文件名可含括号、空格和中文。"""
    return re.sub(r"[^\w.-]+", "_", Path(source).stem, flags=re.UNICODE).strip("_") or "document"


def basis(code, severity):
    if code in {'PROJECT-MARKERS','CIT-POSITION','CIT-RANGE-WRONG-HYPHEN'}:
        return PREFERENCE
    if severity == 'advisory' and code.startswith(('TABLE-', 'FORMULA-')):
        return RECOMMENDED
    if code.startswith(('FORMULA-LINE','PROJECT-','TABLE-CROSSPAGE','TABLE-HEADER-REPEAT',
                        'XREF-TARGET-UNMENTIONED','XREF-EQUATION-CONTEXT')):
        return RECOMMENDED
    if (code in {'HEADER-LONG-EXAMPLE','FONT-HEADING3-BOLD','FONT-BODY-BOLD','FONT-CAPTION-BOLD'}
            or 'CONTINUATION_LABEL' in code
            or (severity=='advisory' and code.startswith('PAGE-'))):
        return EXAMPLE
    if code.startswith(('INTEGRITY-','STRUCTURE-PROTECT','PDF-DIGIT','CLEAN-','XREF-')):
        return INTEGRITY
    if code.startswith(('REF-','CIT-')):
        return REVIEW if severity=='advisory' else INTEGRITY
    if code in {'HEADER-PDF-CHECK','ALIGN-UNKNOWN','PROTECTION-UNKNOWN','STRUCTURE-VISUAL-001','TOC-UNMEASURED'}:
        return REVIEW
    if code.startswith(('PAGE-','HEADER-','STRUCT-','PARA-','FONT-','TOC-','FORMULA-','TABLE-')):
        return REQUIRED
    return REVIEW


def comment_basis(number, key):
    if key in ('beforeLines','afterLines','日期','重新编号') or '非空白字符' in key:
        return REVIEW
    if number==26 or key in {'页底余量','字数估计','正文非空白字符'}:
        return RECOMMENDED
    if number==24 and any(k in key for k in ('线宽','边框','线型','三线','横线','竖线','外框','样式建议')):
        return RECOMMENDED
    if number==28 and '行距' in key:
        return RECOMMENDED
    if number==33 or (number==27 and key=='加粗') or (number==41 and key!='标题间隔'):
        return EXAMPLE
    if any(k in key for k in ('待核','域','占位','位置','字数','候选','推断')):
        return REVIEW
    return REQUIRED


def school_evidence(source, template, pdf=None):
    """仅抄录测量结果，报告不复制学校批注原文。没有定位到的条目绝不计作通过。"""
    from template42 import inspect, sha
    start = sha(template)
    rows, changes = inspect(source, pdf=pdf, template_path=template)
    if changes or start!=sha(template):
        raise ValueError('专项只读检查期间出现改动，结果无效')
    checks = []
    for number, record in sorted(rows.items()):
        findings = []
        for loc, key, target, measured in record['提示']:
            findings.append(dict(location=loc, field=key, expected=target, actual=measured,
                                 basis=comment_basis(number,key)))
        checks.append(dict(id=number, objects=record['对象数'], status=record['状态'],
                           locations=record.get('定位',[]), findings=findings))
    return dict(enabled=True, sha256=start, rows=checks,
                unlocated=[r['id'] for r in checks if not r['objects']],
                differences=sum(len(r['findings']) for r in checks))


def rendered_headers(records, chapters=None, titles=None):
    from school22 import clean, LONG_SCHOOL, SCHOOL, header_error, expected_titles
    expected=expected_titles(chapters or {}, titles or {})
    current=None
    long_names = []
    anomalies = []
    for physical, record in enumerate(records, 1):
        current=expected.get(physical,current)
        number, header = record.get('printed'),record.get('header') or ''
        if not number and not header:
            continue
        error=header_error(number,header,current)
        if error:
            anomalies.append(dict(page=physical,printed=number,error=error))
        elif clean(header)==LONG_SCHOOL:
            long_names.append(physical)
    return dict(example_pages=long_names, errors=anomalies, expected=SCHOOL, example=LONG_SCHOOL)


def markdown(stats):
    toc = stats.get('toc_index', {})
    parts=['','## 依据与覆盖情况','',
           '学校明确要求、建议与经验预警、模板示例、项目偏好分列。文件完整性与待核项单列，严重度不代表学校要求。',
           f"目录条目 {toc.get('count',0)} 条，其中控件内 {toc.get('nested',0)} 条。"]
    if 'rendered_headers' in stats:
        headers=stats['rendered_headers']
        parts.append(f"偶页出现长校名的物理页 {headers['example_pages']}。校名与页码异常候选 {len(headers['errors'])} 处。奇页章名及补白页仍须核实。")
    extra=stats.get('school42',{})
    if not extra.get('enabled'):
        return parts+['未执行 42 项专项。提供已核验的模板后重新运行，不能据此判定符合学校格式。']
    parts += [f"另列 42 项专项记录，差异或复核提示 {extra['differences']} 条。可能与通用检查重叠，未重复计入严重度。未定位项须核实适用性。",
              '', '|批注编号|对象数|提示数|核查状态|','|---|---:|---:|---|']
    for row in extra['rows']:
        parts.append(f"|{row['id']}|{row['objects']}|{len(row['findings'])}|{row['status']}|")
    parts += ['', '详细位置、依据、预期值及实测值见 JSON 的 `stats.school42.rows`。']
    return parts


def write_reports(reports, inputs):
    """先整体检查路径，再原子替换旧报告。避免经符号链接、硬链接或重名覆盖原文件。"""
    existing = [Path(path) for path in inputs if path]
    for dest in reports:
        if dest.is_symlink() or (dest.exists() and not dest.is_file()):
            raise ValueError('报告目标必须是普通文件')
        for other in existing:
            if dest.resolve()==other.resolve() or (dest.exists() and other.exists() and dest.samefile(other)):
                raise ValueError('报告与输入文件或其他报告重名')
        existing.append(dest)
    for path, text in reports.items():
        with NamedTemporaryFile('w', encoding='utf8', dir=path.parent, delete=False) as f:
            tmp = Path(f.name)
            try:
                f.write(text)
                f.close()
                os.replace(tmp,path)
            finally:
                tmp.unlink(missing_ok=True)


def object_summary(report):
    """不同表体可共享一个表号。同一条证据可出现在通用检查、学校批注、实页复核中。"""
    stats = report.get('stats', {})
    formulas = stats.get('formulas') or []
    tables = stats.get('table_audit') or {}
    if not formulas and not tables:
        return []
    render = report.get('pagination_flags', {}).get('render', {})
    pages = render.get('table_pages', {})
    groups = tables.get('groups', {})
    split = [k for k, r in groups.items() if len(r['indices']) > 1]
    locations = sum(f.get('body_column') is not None and f.get('number_column') is not None
                    and f['body_column'] != f['number_column'] for f in formulas)
    gaps = [len((f.get('math') or {}).get('gap_candidates', [])) for f in formulas]
    lines = ['## 公式和表格复核', '',
             f"- 独立公式 {len(formulas)} 式，其中原生数学公式 {sum(f.get('type')=='omml' for f in formulas)} 式，本体与编号分列 {locations} 式。",
             f"- 函数间隙候选共 {sum(gaps)} 处，涉及 {sum(bool(n) for n in gaps)} 式。"
             "行距按本体和编号分别核对。中格偏移量以表格中心为基准。",
             f"- 数据表共 {len(tables.get('tables', []))} 个表体，绑定 {len(groups)} 个主表号。多个表体共用表号的有 "
             + ('、'.join(split) if split else '0 组') + '。']
    leaders = sum(f.get('leader') == 'unconfirmed' for f in formulas)
    if leaders:
        lines.append(f'- {leaders} 式未识别编号前的点引线。模板示例与批注不同，不自动增补。')
    if render:
        review = render.get('display_review', {})
        lines.extend([f"- 实页定位 {review.get('measured', 0)} 式，引导语跨页候选 "
                      + ('、'.join(review.get('leads', [])) or '0 处') + '。实际墨迹中心以纸面中心为基准，须另核版心。',
                      f"- 整组表体在同页定位 {sum(r['status']=='same_page' for r in pages.values())} 组，"
                      f"表后间距可测 {sum(r.get('gap',{}).get('status')=='measured' for r in pages.values())} 组。"])
    else:
        lines.append('- 未核对同稿 PDF。字形裁切、视觉间距、换行和跨页均待确认。')
    return lines + ['- 同一位置的结构、批注和实页记录相互补充，不能相加作为错误数。详见 JSON 的 stats.formulas、stats.table_audit 和 pagination_flags.render。', '']
