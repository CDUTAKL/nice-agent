"""将独立式的结构线索与同稿 PDF 对照。未知状态不能作为已通过。"""
import re
from collections import Counter


def chinese(text):
    return ''.join(re.findall(r'[\u3400-\u9fff]', text))


def _lead(table, tail):
    prev = table._tbl.getprevious()
    if prev is None or not prev.tag.endswith('}p'):
        return False
    text = ''.join(prev.xpath('.//w:t/text()')).strip()
    # 上页须以同一段实词结尾。完整结束的句子、过短的词组均不作引导语推断。
    words = chinese(text)
    return (len(words) >= 4 and not re.search(r'[。！？.!?]$', text)
            and chinese(tail).endswith(words[-9:]))


def _key(row):
    n = row.get('number')
    return f"式{n['chapter']}-{n['sequence']}" if n else None


def review_displays(auditor, probe):
    rows = auditor.stats.get('formulas', [])
    counts = Counter(map(_key, rows))
    summary = dict(measured=0, leads=[], pending=[], gap_checks={})
    tables = auditor.doc.tables
    for row in rows:
        key = _key(row)
        obj = probe['objects'].get(key, {})
        if not key or counts[key] > 1 or 'ink_pt' not in obj:
            summary['pending'].append(row.get('location', key))
            continue
        summary['measured'] += 1
        idx = row.get('table_index')
        if idx and row.get('row') == 1 and _lead(tables[idx-1], obj.get('previous_page_tail', '')):
            summary['leads'].append(key)
            auditor.add('FORMULA-PDF-LEAD', 'advisory', '公式',
                        '引导语与公式分处相邻两页。结合上下文复核。',
                        key, '核对引导语和公式的分页', obj.get('physical'), 'review')
        count = len((row.get('math') or {}).get('gap_candidates', []))
        if count:
            # 等数量也不能证明每个间隙都来自同一个数学对象，保留纵向投影数据供人工定位。
            summary['gap_checks'][key] = dict(structural=count, visible_pt=obj.get('wide_gaps_pt', []))
    for obj in probe['objects'].values():
        obj.pop('previous_page_tail', None)
    probe['display_review'] = summary
