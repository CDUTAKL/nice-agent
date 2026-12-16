"""对照 Word 实测与 PDF 页面，给出复核线索和候选副本拒绝原因。"""
import re
import fitz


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
    return '\n'.join(lines)
