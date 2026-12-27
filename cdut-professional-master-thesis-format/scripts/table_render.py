"""把同一稿 DOCX 的列网格和表头、末行内容同实际 PDF 表区配对。仅测量，不改稿。"""
from statistics import median
import re
import unicodedata


def _norm(text):
    # 保留百分号、斜线及小数点。删除这些符号会把孤立的单位行误作空行。
    return ''.join(unicodedata.normalize('NFKC', text).split()).replace('−', '-')


def _rules(page):
    """识别描边和填充窄矩形。Word 有时按单元格分别绘制同一条横线。"""
    pieces = []
    for path in page.get_drawings():
        for segment in path['items']:
            if segment[0] == 'l' and path.get('color') is not None:
                (_, (left, y), (right, bottom)) = segment
                if abs(y - bottom) > .3:
                    continue
            elif segment[0] == 're':
                left, y, right, bottom = segment[1]
                if bottom - y > 3:
                    continue
                y = (y + bottom) / 2
            else:
                continue
            if abs(right-left) >= 4:
                pieces.append((round(y, 2), min(left, right), max(left, right)))
    combined = []
    for y, left, right in sorted(pieces):
        if combined and y == combined[-1][0] and left <= combined[-1][2] + 1:
            combined[-1][2] = max(right, combined[-1][2])
        else:
            combined.append([y, left, right])
    return combined


def _texts(page):
    return sorted((s['origin'][1], s['bbox'][0], s['bbox'][2], s['size'], _norm(s['text']))
                  for block in page.get_text('dict', flags=0)['blocks']
                  for line in block.get('lines', []) for s in line['spans'] if s['text'].strip())


def _lines(spans):
    """按基线归并一行里独立绘制的中西文片段，保留不同文字的实际坐标。"""
    grouped = []
    for span in spans:
        if not grouped or span[0] - grouped[-1][0][0] > 1.6:
            grouped.append([])
        grouped[-1].append(span)
    return [(min(row, key=lambda x: x[1])[0], ''.join(s[-1] for s in sorted(row, key=lambda x: x[1])))
            for row in grouped]


def _columns(spans, left, widths):
    out = []
    for width in widths:
        right = left + width
        out.append(_lines(s for s in spans if left <= (s[1]+s[2])/2 < right))
        left = right
    return out


def _match(cells, spans, columns):
    # 单看文字阅读顺序会漏掉分行标题，单看列又可能漏掉跨列标题。两项并用。
    words = {_norm(cell) for cell in cells if cell.strip()}
    texts = [''.join(s[-1] for s in spans)] + [''.join(t for _, t in c) for c in columns]
    return bool(words) and sum(any(word in text for text in texts) for word in words) >= .6 * len(words)


def _locate(body, rules, spans, floor, ceiling):
    grid = body.get('grid_pt', [])
    rows = body.get('cells', [])
    if not grid or min(grid) <= 0 or len(rows) < 2:
        return None
    width = sum(grid)
    # 只接收可用源网格可靠定位列边界的横线。自适应表格若重排过大则留给人工核对。
    lines = [(y, x, end) for y, x, end in rules
             if floor < y < ceiling and abs(end-x-width) <= max(3, .035*width)]
    if len(lines) < 2 or lines[0][0]-floor > 90:
        return None
    top, left, right = lines[0]
    widths = [w * (right-left)/width for w in grid]
    header_n = max(1, int(body.get('header_rows') or 1))
    header = [c for row in rows[:header_n] for c in row]
    for bottom, x, end in lines[1:]:
        if abs(x-left) > 2 or abs(end-right) > 2:
            continue
        area = [s for s in spans if top < s[0] < bottom and left <= (s[1]+s[2])/2 <= right]
        if len(_lines(area)) < len(rows):
            continue
        # 要求在首尾附近同时命中。分组表可能有多条粗线，不能遇到第一条就结束。
        start = [s for s in area if s[0] < top+max(50, header_n*30)]
        tail = [s for s in area if s[0] > bottom-45]
        if not (_match(header, start, _columns(start, left, widths))
                and _match(rows[-1], tail, _columns(tail, left, widths))):
            continue
        # 表尾数字可能与前面的行相同。至少一列须从第一条数据连续匹配到末条，
        # 避免误取分组线，或者把转页前的部分内容认成整表。
        data = rows[header_n:]
        columns = _columns(area, left, widths)
        if not any(_complete_column(data, j, c) for j, c in enumerate(columns)):
            continue
        return (left, top, right, bottom), widths, area, lines[1][0]
    return None


def _complete_column(rows, index, column):
    if not rows or any(index >= len(r) for r in rows):
        return False
    data = [_norm(r[index]) for r in rows]
    return (bool(data[-1]) and sum(bool(t) for t in data) >= len(rows)/2
            and ''.join(t for _, t in column).endswith(''.join(data)))


def _header_breaks(lines, originals):
    """只有相邻行确实可以拼回同一个源单元格时才提示，排除上下两层独立标题。"""
    for i, (y, last) in enumerate(lines[1:], 1):
        if re.fullmatch(r'/?[%‰]|/|[\u3400-\u9fff]', last):
            kind = '表头尾行孤字或符号'
        elif re.fullmatch(r'[0-9]', last):
            kind = '表头数字断行'
        elif lines[i-1][1].endswith('/') and re.fullmatch(r'[a-zA-ZμΩ°℃]+', last):
            kind = '表头单位断行'
        else:
            continue
        for j in range(i-1, max(-1, i-4), -1):
            word = ''.join(t for _, t in lines[j:i+1])
            if word in originals:
                yield dict(source=word, last=last, baseline_pt=round(y, 2), kind=kind)
                break


def _number_breaks(lines, cells):
    # 相邻数据行的 1 和 2 可能恰好组成第三行的 12。逐格映射，整列不匹配时放弃判断。
    if ''.join(t for _, t in lines) != ''.join(cells):
        return
    pos = 0
    for word in cells:
        start = pos
        text = ''
        while pos < len(lines) and len(text) < len(word):
            text += lines[pos][1]
            pos += 1
        if text != word:
            return
        if pos-start > 1 and re.fullmatch(r'[+\-]?\d+(?:\.\d+)?%?', word):
            y, last = lines[pos-1]
            yield dict(source=word, last=last, baseline_pt=round(y, 2), kind='数字断行')


def _row_pitches(rows, columns, header_end):
    """以完整单行列作纵向标尺。只有文字和行数均对应时才记录逐行基线距离。"""
    anchors = []
    for j, column in enumerate(columns):
        data = [(y, text) for y, text in column if y >= header_end]
        if len(data) != len(rows) or any(j >= len(r) for r in rows):
            continue
        if [_norm(r[j]) for r in rows] == [t for _, t in data]:
            anchors.append([y for y, _ in data])
    lines = [median(ys) for ys in zip(*anchors)]
    return [round(b-a, 2) for a, b in zip(lines, lines[1:])]


def _merged_offsets(body, columns):
    """同一参照列中每行须有唯一的一条基线，避免把换行或合并格推测成数据行。"""
    offsets = []
    for row, col, count in body.get('vmerges', []):
        if row <= max(1, body.get('header_rows') or 1) or col > len(columns):
            continue
        cells = body['cells']
        if row+count-1 > len(cells) or col > len(cells[row-1]):
            continue
        label = _norm(cells[row-1][col-1])
        ys = [y for y, txt in columns[col-1] if txt == label]
        if len(ys) != 1:
            continue
        references = []
        for k, column in enumerate(columns):
            if k == col-1 or any(len(r) != len(columns) for r in cells[row-1:row-1+count]):
                continue
            wanted = [_norm(r[k]) for r in cells[row-1:row-1+count]]
            matches = [i for i in range(len(column)-count+1)
                       if [t for _,t in column[i:i+count]] == wanted]
            if len(matches) == 1:
                pos = matches[0]
                references.append((column[pos][0]+column[pos+count-1][0])/2)
        if references and max(references)-min(references) < 2:
            offsets.append(dict(row=row, column=col, delta_pt=round(ys[0]-median(references), 2)))
    return offsets


def _gap(spec, spans, bottom, ceiling):
    if spec.get('next_kind') != 'body':
        return dict(status='not_applicable')
    # 正文段落以前缀匹配，跳过脚注、图形、页脚以及其他页的同一段。
    prefix = _norm(spec.get('next_text') or '')[:8]
    if not prefix:
        return dict(status='unresolved', reason='缺少后续正文锚点')
    after = [s for s in spans if bottom < s[0] < ceiling]
    # 独立上标引文可能比正文基线高数磅，不能把它当成单独一行。
    lines = _lines(s for s in after if not re.fullmatch(r'\[[0-9,–-]+\]', s[-1]))
    for i, (y, text) in enumerate(lines):
        if not text.startswith(prefix):
            continue
        if bool(i) != bool(spec.get('note')):
            break
        if i and not re.match(r'^(表?注|数据来源|资料来源|来源)', lines[0][1]):
            break
        source = lines[i-1][0] if i else bottom
        size = max(s[3] for s in after if abs(s[0]-y) < 1.7)
        return dict(status='measured', from_anchor='note_baseline' if i else 'bottom_rule',
                    to_anchor='body_baseline', delta_pt=round(y-source, 2),
                    review=y-source < 1.75*size)
    return dict(status='unresolved', reason='后续正文或表注未在本页可靠定位')


def _measure(key, spec, entry, page, ceiling, findings):
    spans = _texts(page)
    rules = _rules(page)
    floor = entry['top']
    bodies = []
    for body in spec.get('bodies', []):
        match = _locate(body, rules, spans, floor, ceiling)
        if match is None:
            return dict(status='unresolved', bodies=bodies, reason='表区横线、列宽与表头或末行证据不完整')
        (left, top, right, bottom), widths, area, header_end = match
        floor = bottom
        n = len(body['cells'])
        k = max(1, body.get('header_rows') or 1)
        columns = _columns(area, left, widths)
        item = dict(index=body['index'], rect_pt=[round(x, 2) for x in (left, top, right, bottom)],
                    height_pt=round(bottom-top, 2), mean_row_pt=round((bottom-top)/n, 2),
                    data_pitch_pt=_row_pitches(body['cells'][k:], columns, header_end),
                    breaks=[], merged_offsets=_merged_offsets(body, columns))
        bodies.append(item)
        location = f"{key} 表对象{body['index']} PDF第{entry['physical']}页"

        def warn(code, msg, actual, expected):
            findings.append(dict(code='TABLE-PDF-'+code, location=location, message=msg,
                                 actual=actual, expected=expected))
        headers = {_norm(c) for row in body['cells'][:k] for c in row}
        for j, lines in enumerate(columns, 1):
            breaks = list(_header_breaks([(y, t) for y, t in lines if y < header_end], headers))
            if all(len(row) == len(columns) for row in body['cells'][k:]):
                cells = [_norm(row[j-1]) for row in body['cells'][k:]]
                breaks.extend(_number_breaks([(y, t) for y, t in lines if y >= header_end], cells))
            for issue in breaks:
                issue.update(column=j)
                item['breaks'].append(issue)
                warn('WRAP', f"第{j}列{issue['kind']}，请核对列宽与分行。",
                     issue, '保留完整词组、数字与单位')
        for offset in item['merged_offsets']:
            if abs(offset['delta_pt']) > 3:
                warn('MERGE', '合并格基线偏离相邻行中心，复核垂直对齐和空段。',
                     offset, '按分组和对齐方式核对')
        limit = spec.get('content_width_pt')
        if limit and right-left > limit + .75:
            warn('WIDTH', '实页横线宽于版心，请核对表格网格及实际左右边界。',
                 round(right-left, 2), round(limit, 2))
        # 按实页字号归一化。多行内容只量取，不以平均行高判断过松。
        size = median(s[3] for s in area)
        if item['mean_row_pt'] < size*1.2 or (
                item['mean_row_pt'] > size*2.6 and max(map(len, columns)) <= n):
            density = '偏紧' if item['mean_row_pt'] < size*1.2 else '偏松'
            warn('DENSITY', f'表内行距{density}，请对照同类表格复核。', item['mean_row_pt'],
                 '结合实页字号与换行判断，单位为磅')
    if not bodies:
        return dict(status='unresolved', bodies=[], reason='无可绑定的数据表体')
    return dict(status='same_page', bodies=bodies, gap=_gap(spec, spans, floor, ceiling))


def inspect_table_pages(pdf_path, tables, objects):
    """实测与文稿配对的表区。未定位对象不覆盖原有的跨页预警。"""
    report = dict(tables={}, findings=[])
    if not pdf_path:
        return dict(report, status='unavailable', reason='未提供同稿 PDF')
    try:
        import pymupdf
    except ImportError:
        return dict(report, status='unavailable', reason='缺少 PyMuPDF')
    try:
        pdf = pymupdf.open(pdf_path)
    except (RuntimeError, OSError, ValueError) as exc:
        return dict(report, status='unavailable', reason=str(exc))
    with pdf:
        if not tables:
            return dict(report, status='unavailable', reason='无配对数据表')
        report['status'] = 'measured'
        for key, spec in tables.items():
            entry = objects.get(key, {})
            number, top = entry.get('physical'), entry.get('top')
            result = dict(status='unresolved', reason='未定位表题')
            if (isinstance(number, int) and 1 <= number <= len(pdf)
                    and isinstance(top, (int, float))):
                try:
                    page = pdf[number-1]
                    ceiling = min((o['top'] for k, o in objects.items()
                                   if k.startswith('表') and o.get('physical') == number
                                   and isinstance(o.get('top'), (int, float)) and o['top'] > top),
                                  default=page.rect.height)
                    result = _measure(key, spec, entry, page, ceiling, report['findings'])
                except (RuntimeError, ValueError, OSError) as exc:
                    result = dict(status='unresolved', reason=str(exc))
            if result['status'] == 'unresolved':
                report['status'] = 'review'
            result.update(physical=number, printed=entry.get('printed'))
            report['tables'][key] = result
    return report
