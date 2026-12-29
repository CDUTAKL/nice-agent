"""对照 Word 实测与 PDF 页面，给出复核线索和候选副本拒绝原因。"""
import re
import fitz
from numeric_content import describe


def page_stats(path):
    result = []
    with fitz.open(path) as pdf:
        for page in pdf:
            area = fitz.Rect(0, 63, page.rect.width, page.rect.height - 58)
            # 图像、矢量图和文字一起判断，避免将整页插图误判成空白页。
            boxes = [fitz.Rect(b) & area for kind, b in page.get_bboxlog()
                     if kind in ('fill-text','stroke-text','fill-image','stroke-path','fill-path')]
            visible = [b for b in boxes if not b.is_empty and b.get_area() < .99*area.get_area()]
            result.append(round(area.y1 - max((b.y1 for b in visible), default=area.y0), 1))
    return result


def risks(report):
    flags = set()
    for row in report['tables']:
        i = row['table']
        if row['start'] != row['end']:
            flags.add((i,'跨页',row['end']-row['start']))
        for j, a, b in row['split_rows']:
            flags.add((i,'拆行',j))
        if 'manual_review' in row:
            flags.add((i,'未判定',0))
    return flags


def reject(old, new, before, after):
    reasons = []
    if any(item not in old.get('render',{}).get('issues',[]) for item in new.get('render',{}).get('issues',[])):
        reasons.append('新增图表分离、表尾移页或公式风险')
    def changed_equations(info):
        return {e['key'] for e in info.get('render_delta',{}).get('equations',[]) if e['review']}
    if changed_equations(new)-changed_equations(old):
        reasons.append('新增公式高度异常')
    for key in ('blank','moved','header_changes','missing_headers','toc_changes','toc_unmatched','low_tables','uncertain'):
        if any(item not in old.get('paper',{}).get(key,[]) for item in new.get('paper',{}).get(key,[])):
            reasons.append('新出现的分页差异 '+key)
    if new.get('paper',{}).get('printed_sequence_changed') and not old.get('paper',{}).get('printed_sequence_changed'):
        reasons.append('页脚编号顺序变化')
    if not old['target'] <= new['pages'] <= old['pages'] or new['size_changes']:
        reasons.append('页数或纸张异常')
    if after['physical_pages'] != new['pages']:
        reasons.append('Word 与导出页数不一致')
    if len(before['tables']) != len(after['tables']) or risks(after)-risks(before):
        reasons.append('新增跨页表、拆行或未核实表格')
    if before['toc'] != after['toc']:
        reasons.append('目录发生变化')
    if old['fonts'] != new['fonts']:
        reasons.append('字体集合变化')
    if old['text_digest'] != new['text_digest']:
        reasons.append('正文文本变化，需核对域和换行')
    if old.get('numeric_content', {}).get('current_digest') != new.get('numeric_content', {}).get('current_digest'):
        reasons.append('试排前后正文数值或符号变化')
    if set(map(tuple,new['missing']))-set(map(tuple,old['missing'])):
        reasons.append('新增定位缺失')
    a,b = [{tuple(row[2:4]):abs(row[1]-row[0]) for row in x['moved']} for x in (old,new)]
    if not b.keys() < a.keys() or any(distance > a.get(key,0) for key,distance in b.items()):
        reasons.append('偏移位置未减少或距离增加')
    if set(new['extra_gaps'])-set(old['extra_gaps']):
        reasons.append('新增明显页底空白')
    return reasons


def summary(info, live):
    mode = 'Windows Word 实机' if live else '离线 PDF 比较'
    lines = [mode, f"基准 {info['target']} 页，对照 {info['pages']} 页",
             f"定位成功 {info['matched']}，偏移 {len(info['moved'])}，缺失 {len(info['missing'])}",
             '页底空白较基准增加超过 18 磅的物理页 '+str(info['extra_gaps']),
             '没有唯一正文定位的基准页 '+str(info['no_anchor_pages']),
             '纸张尺寸变化页 '+str(info['size_changes']),
             '仅出现在基准 PDF 的字体 '+str(info['reference_only_fonts']),
             '请核对目录页码、题注、公式和图表。空白差值为提示，章末及矢量图需目测。']
    if live:
        lines.append('Word 表格复核项（表序号、类型、跨度或行号）'+str(sorted(risks(live))))
        if live['physical_pages'] != info['pages']:
            lines.append('警告：Word 与 PDF 页数不同。')
    if 'typography_summary' in info:
        lines.extend(t for t in info['typography_summary'] if t not in info.get('release',{}).get('review',[]))
        lines.append('逐项清单见 objects.md，修订后另查 objects-after.md。')
    if 'paper' in info:
        delta=info['paper']
        lines += ['基准与对照的全白物理页 '+str([delta['baseline_blank'],delta['blank']]),
                  '图表公式印刷页变化（编号、原页、现页）'+str(delta['moved']),
                  '目录项页码变化 '+str(delta['toc_changes']),
                  '页底表题及所在物理页 '+str(delta['low_tables'])]
        if delta['blank']:
            lines.append('先核对分节、重新编号和奇偶页眉。全白页存在时暂停自动压缩段距。')
    if 'numeric_content' in info:
        lines.extend(describe(info['numeric_content']))
    if 'release' in info:
        gate=info['release']
        lines.insert(0,'跨平台分页检查　'+gate['status'])
        lines += gate['failures'] + gate['review']
        lines.append('按宽松匹配规则检出的逐页差异（数值与符号另列） '+str(info['page_text_diff']))
        lines.append('DOCX SHA-256 '+info['docx_sha256'])
    return '\n'.join(lines)


def release_check(info,live,markers,expected=None):
    """独立记录 Word、两份 PDF 与项目目标，防止只比较两个相同的错误页数。"""
    target = expected if expected is not None else info['target']
    failures, review = [], []
    content = info.get('numeric_content')
    if not content:
        review.append('缺少同稿数值核对记录，需重新比较两份 PDF')
    else:
        if content['count']:
            failures.append(f"正文数值或符号存在 {content['count']} 处差异，先对照原页与导出页核实文本层及公式")
        if content['reference_unreadable'] or content['current_unreadable']:
            review.append('部分正文文本层不可完整提取，需逐页核对数字和符号')
    paper=info.get('paper',{})
    if paper.get('blank') or paper.get('baseline_blank'):
        failures.append('存在全白物理页，请核实分节及页码重启')
    if paper.get('printed_sequence_changed'):
        review.append('页脚编号序列变化，请复核重新编号位置和页码识别')
    for key,desc in [('moved','图表公式移页'),('uncertain','题注或公式定位不唯一'),
                     ('low_tables','表题接近页末，检查是否拆表'),('header_changes','页眉变化'),
                     ('missing_headers','缺失页脚定位'),('toc_changes','目录页码变化'),('toc_unmatched','目录项不匹配')]:
        if paper.get(key):
            review.append(desc+' '+str(paper[key]))
    if 'render' in info:
        from render_probe import render_review
        from typography import source_review
        review.extend(source_review(info['typography'])+render_review(info))
        if live and str(live.get('compatibility_mode','')) not in info['typography']['compatibility']['modes']:
            review.append('Word 实际兼容模式与源文件声明不一致或缺失')
    if markers['count']:
        failures.append(f"非标题段落存在分页标记，共 {markers['count']} 段")
    if markers['review_tables']:
        review.append('需核查表格条件样式 '+str(markers['review_tables']))
    if info['target']!=target or info['pages']!=target:
        failures.append(f"要求 {target} 页，基准 {info['target']} 页，对照 {info['pages']} 页")
    if live is None:
        review.append('缺少 Windows 桌面 Word 实机报告')
    else:
        if live['physical_pages']!=target or live['physical_pages']!=info['pages']:
            failures.append(f"Word 实际为 {live['physical_pages']} 页，需核对导出页数及目标页数")
        if risks(live):
            review.append('需复核跨页表格、拆行或合并单元格')
    if info['size_changes']:
        failures.append('纸张尺寸变化')
    if info['moved']:
        failures.append('首处可定位的文字偏移（基准页、对照页、正文段序号、字符位置、短句）'+str(info['moved'][0]))
    if info['missing'] or info['matched'] < 100:
        review.append('正文定位不足或存在缺失')
    if info['extra_gaps']:
        review.append('需检查新增页底空白')
    if info.get('page_text_diff'):
        review.append('归一化逐页文本存在差异，请核对目录、段落和公式')
    if info.get('no_anchor_pages'):
        review.append('部分基准页无唯一文字定位，需目测')
    return dict(expected=target,failures=failures,review=review,
                status='未通过' if failures else ('待复核' if review else '自动检查通过，仍需逐页复核'))
