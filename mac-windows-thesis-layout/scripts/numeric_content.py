"""从正文文本层独立核对数字与符号。两款技能可分别安装，保持此文件同步。"""
from bisect import bisect_right
from difflib import SequenceMatcher
from hashlib import sha256
from itertools import zip_longest
import re
import unicodedata

# 只折叠全角 ASCII 与等价字形。整段做 NFKC 会把 ²、① 和普通 2、1 混为一谈。
_EQUIVALENT = {n: n - 0xFEE0 for n in range(0xFF01, 0xFF5F)}
_EQUIVALENT.update(str.maketrans({
    '−': '-', '﹣': '-', '‐': '-', '‑': '-', '﹢': '+', '﹪': '%',
    '≦': '≤', '≧': '≥', 'µ': 'μ', '℃': '°C', '㎜': 'mm', '㎏': 'kg',
    '㎾': 'kW', '⋅': '·', '\u00ad': None, '\u200b': None, '\ufeff': None,
}))

# 保留单位的大小写。长单位先匹配，避免把 kWh 分成 kW、h 或把 min 认作 m。
# 明确支持论文常见的电量、功率、时间和 SI 单位，不将正文英文单词当作单位。
# 上标只按幂处理，10⁻³ 可与 10^-3 对齐，不能误判成 103。
_SUPERSCRIPT = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+-')
_POWER = r'(?:\s*(?:[⁺⁻]?[⁰¹²³⁴⁵⁶⁷⁸⁹]+|\^\s*(?:\{\s*[+-]?\s*\d+\s*\}|[+-]?\s*\d+)))'
# 只对明确的 Unicode 上下标做兼容转换。先记录上、下位置，避免 H₁、H¹ 和 H1 碰撞。
_SUPER = '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ᵃᵇᶜᵈᵉᶠᵍʰⁱʲᵏˡᵐⁿᵒᵖʳˢᵗᵘᵛʷˣʸᶻᴬᴮᴰᴱᴳᴴᴵᴶᴷᴸᴹᴺᴼᴾᴿᵀᵁⱽᵂᵅᵝᵞᵟᵋᵠᵡ'
_SUB = '₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓₔₕₖₗₘₙₚₛₜᵢⱼᵣᵤᵥᵦᵧᵨᵩᵪ'
_LETTER = r'[A-Za-zΑ-Ωα-ω]'
_ATOM = rf'(?:[+-]?\s*(?:\d+|{_LETTER}))'
_PAYLOAD = rf'(?:\(\s*{_ATOM}\s*\)|{_ATOM})'
_INDEX = (rf'(?P<base>(?<!{_LETTER}){_LETTER}\s*)?'
          rf'(?P<index>[{_SUPER}](?:\s*[{_SUPER}])*|[{_SUB}](?:\s*[{_SUB}])*'
          rf'|[_^]\s*(?:\{{\s*{_PAYLOAD}\s*\}}|{_PAYLOAD}))')
_BASE = (r'(?:[μnumkMGT]?W(?:\s*(?:·\s*)?h)?|[μnumkMGT]?(?:Hz|Pa|J|V|A|Ω|F|g|m|s)'
         r'|[μmk]?A\s*h|[mk]?V[Aa]|min|h|dB|°\s*[CF]|K|mol|rad|rpm|p\.u\.'
         r'|千瓦时|千瓦|兆瓦时|兆瓦|毫秒|分钟|小时|秒|天|元)'
         rf'{_POWER}?(?![A-Za-z])')
_UNIT = rf'{_BASE}(?:\s*[/·]\s*(?:\d+\s*)?{_BASE})*'
_TOKEN = re.compile(
    rf'(?P<number>(?:[+±-]\s*)?(?:\d+(?:(?:\.|[ \t]+\.[ \t]*)\d+)?|\.\d+)'
    rf'(?:[eE]\s*[+-]?\s*\d+|{_POWER})?)'
    rf'(?:\s*(?P<unit>[%‰‱]|{_UNIT}))?'
    rf'|(?P<operator>[<>!]\s*=|[≤≥<>=≠≈≃∝±%‰‱×÷])'
    rf'|{_INDEX}'
    rf'|(?P<label>(?<![A-Za-z]){_UNIT})')
_COMPARISONS = {'<=': '≤', '>=': '≥', '!=': '≠'}


def _value(match):
    """保留原来的有效位数，不用浮点转换或容差吞掉差异。"""
    text = ''.join(match.group().split())
    if match['operator']:
        return _COMPARISONS.get(text, text)
    if match['index']:
        raw = ''.join(match['index'].split())
        if raw[0] in '_^':
            marker, value = raw[0], raw[1:].strip('{}')
        else:
            marker = '_' if raw[0] in _SUB else '^'
            value = unicodedata.normalize('NFKC', raw).translate(_EQUIVALENT)
        return (match['base'] or '').strip() + marker + value
    if match['number']:
        text = text.replace('E', 'e', 1)
    text = re.sub(r'[⁺⁻]?[⁰¹²³⁴⁵⁶⁷⁸⁹]+', lambda m: '^' + m.group().translate(_SUPERSCRIPT), text)
    return text.replace('W·h', 'Wh').replace('^{', '^').replace('}', '')


def extract(pages, records=None):
    """页间插入换行，允许负号和单位随正文跨行，避免把相邻表格的数字拼起来。"""
    starts, lines, values, positions, unreadable = [], [], [], [], []
    offset = 0
    for i, page in enumerate(pages, 1):
        page = page.translate(_EQUIVALENT)
        if not page.strip() or '\ufffd' in page:
            unreadable.append(i)
        starts.append(offset)
        lines.append(page)
        offset += len(page) + 1
    text = '\n'.join(lines)
    linebreaks = [m.start() for m in re.finditer('\n', text)]
    def locate(offset):
        page = bisect_right(starts, offset) - 1
        line = 1 + bisect_right(linebreaks, offset) - bisect_right(linebreaks, starts[page] - 1)
        return dict(physical=page + 1, line=line, printed=records[page]['printed'] if records else None)

    for m in _TOKEN.finditer(text):
        value = _value(m)
        values.append(value)
        pos = locate(m.start())
        if m['index']:
            pos['original'] = ''.join(m.group().split())
        if '\n' in m.group():
            # 单位可能换到下一物理页，同一项的起止都要能找回。
            pos.update({'end_' + k: v for k, v in locate(m.end() - 1).items()})
        positions.append(dict(pos, value=value))
    # 以词元为边界，不把 [1, 23] 和 [12, 3] 混为相同的摘要。页码和换行不入摘要。
    return dict(values=values, positions=positions, unreadable=unreadable,
                digest=sha256('\n'.join(values).encode('utf-8')).hexdigest())


def compare(reference, current):
    """整篇按顺序对齐，差异再映射回各自物理页。没有对应值的一侧不猜页码。"""
    a, b = reference['values'], current['values']
    changes = []
    if a != b:
        # 先剔除首尾一致的部分，避免一个变动干扰后续成千上万的重复值。
        lo, hi = 0, 0
        limit = min(len(a), len(b))
        while lo < limit and a[lo] == b[lo]:
            lo += 1
        while hi < limit - lo and a[-1-hi] == b[-1-hi]:
            hi += 1
        matcher = SequenceMatcher(None, a[lo:len(a)-hi], b[lo:len(b)-hi])
        for op, i, j, k, l in matcher.get_opcodes():
            if op == 'equal':
                continue
            before = reference['positions'][lo+i:lo+j]
            after = current['positions'][lo+k:lo+l]
            for left, right in zip_longest(before, after):
                if left and right and left['value'] == right['value']:
                    continue
                changes.append(dict(reference=left, current=right))
    return dict(reference_digest=reference['digest'], current_digest=current['digest'],
                reference_count=len(a), current_count=len(b), changes=changes, count=len(changes),
                reference_unreadable=reference['unreadable'], current_unreadable=current['unreadable'])


def describe(delta, limit=10):
    """只摘录差异词元。报告不复制整段论文，也不把文本层读数当成字形实测。"""
    def item(position):
        if position is None:
            return '无对应项'
        label = f"物理页 {position['physical']} 第 {position['line']} 行"
        if 'end_physical' in position:
            label += f"至物理页 {position['end_physical']} 第 {position['end_line']} 行"
        return f"{label} {position.get('original', position['value'])}"
    lines = [f"数值与符号核查，基准 {delta['reference_count']} 项，对照 {delta['current_count']} 项，"
             f"文本层差异 {delta['count']} 处。行号按正文提取顺序计。"]
    if delta['reference_unreadable'] or delta['current_unreadable']:
        lines.append(f"正文文本层缺失或含替代字符，基准页 {delta['reference_unreadable']}，"
                     f"对照页 {delta['current_unreadable']}，须核对实页。")
    for change in delta['changes'][:limit]:
        lines.append(f"基准{item(change['reference'])} → 对照{item(change['current'])}")
    if delta['count'] > limit:
        lines.append('以上仅列前几处，完整记录见 JSON 中的 numeric_content.changes。')
    return lines
