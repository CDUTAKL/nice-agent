"""按 Word 物理网格复核数据表。这里只报告直接格式和静态风险，实际墨迹以导出页为准。"""
from collections import Counter
from statistics import median

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _int(node, key="val", default=0):
    try:
        return int(node.get(W + key, default)) if node is not None else default
    except (ValueError, TypeError):
        return default


def _on(node):
    return node is not None and node.get(W + "val", "1").lower() in {"1", "true", "on"}


def _row_header(row):
    return _on(row.find(W + "trPr/" + W + "tblHeader"))


def first_row_repeats(table):
    row = table._tbl.find(W + "tr")
    return row is not None and _row_header(row)


def _columns(row, count):
    """按网格列定位原始格。row.cells 会重复展开合并格、丢失延续格的边线。"""
    start = max(0, _int(row.find(W + "trPr/" + W + "gridBefore")))
    for cell in row.findall(W + "tc"):
        span = max(1, _int(cell.find(W + "tcPr/" + W + "gridSpan")))
        # 表内跨度可能损坏，不能据其无界展开网格。
        yield cell, range(start, min(start + span, count))
        start += span


def _borders(parent, prop):
    if parent is None:
        return {}
    rules = parent.find(W + prop)
    if rules is None:
        return {}
    return {el.tag[len(W):]: el for el in rules if isinstance(el.tag, str) and el.tag.startswith(W)}


def _visible(edge):
    return edge is not None and edge.get(W + "val") not in (None, "nil", "none")


def _finding(code, location, message, expected, actual):
    return dict(code=code, location=location, message=message, expected=expected, actual=actual)


def _headers(rows):
    return [i for i, row in enumerate(rows, 1) if _row_header(row)]


def _header_end(rows):
    # 若表头没有开启转页重复，先以第一行估计；跨列又跨行的多级表头另作判断。
    end = 1
    while end < len(rows) and _row_header(rows[end - 1]) and _row_header(rows[end]):
        end += 1
    if end < len(rows) and rows[0].xpath("./w:tc/w:tcPr/w:gridSpan"):
        while end < len(rows):
            merges = rows[end].xpath("./w:tc/w:tcPr/w:vMerge")
            if not any(el.get(W + "val", "continue") == "continue" for el in merges):
                break
            end += 1
    return end


def border_evidence(table, location):
    """相邻格可能都写有同一条线。按边界及网格列合并，保留有冲突的不同线宽。"""
    rows = table._tbl.findall(W + "tr")
    count = len(table._tbl.findall(W + "tblGrid/" + W + "gridCol"))
    if len(rows) < 2 or not count:
        return {"findings": [], "boundaries": [], "status": "unresolved"}
    defaults = _borders(table._tbl.tblPr, "tblBorders")
    vertical = False
    # 每条边按其相邻单元格的显式上/下边线处理，再回退到表级设置。
    lines = [{} for _ in range(len(rows) + 1)]
    merged = [set() for _ in lines]
    for i, row in enumerate(rows):
        for cell, cols in _columns(row, count):
            borders = _borders(cell.find(W + "tcPr"), "tcBorders")
            # 单元格显式取消竖线时，不能再从表级 insideV 补回。只考察跨列合并格的左右端。
            for side, alias, outer in (("left", "start", cols.start == 0),
                                       ("right", "end", cols.stop == count)):
                fallback = defaults.get(alias, defaults.get(side)) if outer else defaults.get("insideV")
                vertical |= _visible(borders.get(alias, borders.get(side, fallback)))
            vm = cell.find(W + "tcPr/" + W + "vMerge")
            if vm is not None and vm.get(W + "val", "continue") == "continue":
                merged[i].update(cols)
            for side, boundary in (("top", i), ("bottom", i + 1)):
                if side not in borders:
                    continue
                edge = borders[side]
                for col in cols:
                    sizes = lines[boundary].setdefault(col, set())
                    if _visible(edge):
                        sizes.add(_int(edge, "sz", -1))
    findings, boundaries = [], []

    def warn(code, msg, want, got):
        findings.append(_finding("TABLE-BORDER-" + code, location, msg, want, got))

    if vertical:
        warn("VERTICAL", "三线表竖线", "优先三线表", "含竖线，结合用途确认")
    header_end = _header_end(rows)
    if not any(lines) and defaults.keys().isdisjoint({"top", "bottom", "insideH"}):
        # 条件样式可能提供整套边框。没有直接声明时只留一次待核，不能推断实际缺线。
        warn("UNRESOLVED", "表格边框待核", "核对表格样式或实际导出页", "无直接横线设置")
        return {"findings": findings, "boundaries": [], "header_end": header_end, "status": "unresolved"}
    # 断续表头常对应多块分表，单独核对每组最后一行的下边线。
    header_edges = {header_end}
    for i in _headers(rows):
        if header_end < i < len(rows) and not _row_header(rows[i]):
            header_edges.add(i)
    for i, line in enumerate(lines):
        side = "top" if i == 0 else "bottom" if i == len(rows) else "insideH"
        edge = defaults.get(side)
        fallback = {_int(edge, "sz", -1)} if _visible(edge) else set()
        label = {0: "顶线", len(rows): "底线"}.get(i, f"第{i}行下横线")
        if i in header_edges and i < len(rows):
            label = f"第{i}行表头下横线"
        missing, widths = [], set()
        for col in range(count):
            if col in merged[i]:
                continue
            values = line.get(col, fallback)
            if not values:
                missing.append(col + 1)
            widths.update(values)
        required = i in (0, len(rows)) or i in header_edges
        if required and missing:
            warn("PARTIAL" if widths else "MISSING", label + "边框覆盖",
                 "各有效网格列均有边线，另核条件样式", {"未确认列": missing})
        expected = 4 if side == "insideH" else 12
        for size in sorted(widths - {expected}):
            warn("WIDTH", label + " 线宽（磅）", expected / 8, size / 8 if size >= 0 else "待核")
        if widths:
            boundaries.append({"after_row": i, "widths_pt": [s / 8 for s in sorted(widths) if s >= 0],
                               "missing_columns": missing})
    # 多级表头的分组线和少量数据分组线都可能合理，只提示近乎逐行画线的表。
    data_lines = [b["after_row"] for b in boundaries
                  if header_end < b["after_row"] < len(rows) and not b["missing_columns"]]
    if len(data_lines) >= 3 and len(data_lines) >= .8 * (len(rows) - header_end - 1):
        warn("DENSE", "数据区横线过密", "核实是否需要逐行分隔", data_lines)
    return {"findings": findings, "boundaries": boundaries, "header_end": header_end,
            "status": "direct_format"}


def _text_paragraph(p):
    # 公式、域、图形、换行及对象占位都不能按空段处理。
    if any(s.strip() for s in p.itertext() if s):
        return True
    return bool(p.xpath(".//m:oMath|.//w:drawing|.//w:pict|.//w:object|.//w:br|.//w:fldChar|.//w:fldSimple"))


def _bold(row):
    flags = [_on(run.find(W + "rPr/" + W + "b")) for run in row.xpath("./w:tc/w:p/w:r[w:t]")
             if any(s.strip() for s in run.xpath("./w:t/text()"))]
    if not flags:
        return None
    if sum(flags) >= .8 * len(flags):
        return True
    if not any(flags):
        return False
    return None


def _spacing(table, rows):
    """行高、段距、自动行距的原始量纲不同。分开汇总，避免把固定值当成倍数。"""
    heights = [_int(h) / 20 for r in rows for h in r.xpath("./w:trPr/w:trHeight") if _int(h) > 0]
    specs = table._tbl.xpath("./w:tr/w:tc/w:p/w:pPr/w:spacing")
    auto = [_int(s, "line") / 240 for s in specs
            if s.get(W + "lineRule", "auto") == "auto" and _int(s, "line") > 0]
    pads = [(_int(s, "before") + _int(s, "after")) / 20 for s in specs
            if all(s.get(W + k) is not None for k in ("before", "after"))
            and not any(s.get(W + k) for k in ("beforeLines", "afterLines"))]
    return {"row_height_pt": median(heights) if heights else None,
            "auto_multiple": round(median(auto), 3) if auto else None,
            "paragraph_padding_pt": median(pads) if pads else None}


def inspect_table(table, index, content_width_pt=None):
    """输入正文数据表和一基表序，返回不含个人内容的直接格式记录。"""
    loc = f"表格 {index}"
    rows = table._tbl.findall(W + "tr")
    headers = _headers(rows)
    grid = table._tbl.findall(W + "tblGrid/" + W + "gridCol")
    widths = [_int(el, "w") for el in grid]
    width = sum(widths) / 20 if widths and min(widths) > 0 else None
    evidence = border_evidence(table, loc)
    findings = evidence.pop("findings")
    result = dict(index=index, rows=len(rows), grid_width_pt=width, header_rows=headers,
                  header_bold=None, cell_spacing=_spacing(table, rows), borders=evidence,
                  findings=findings, merged_cells=[])
    if len(rows) < 2:
        return result

    def warn(code, message, want, got, at=loc):
        findings.append(_finding("TABLE-" + code, at, message, want, got))

    if width and content_width_pt and width > content_width_pt + .5:
        warn("GRID-WIDTH", "网格总宽超过版心，自动调整表还需核对导出页。",
             round(content_width_pt, 2), width)
    if headers and headers != list(range(1, len(headers) + 1)):
        warn("HEADER-GROUP", "重复标题行未从首行连续设置，分表重排时复核。",
             "从首行起连续设置", headers)
    result["header_bold"] = _bold(rows[0])
    for ri in headers:
        weight = _bold(rows[ri - 1])
        if weight is not None and result["header_bold"] is not None and weight != result["header_bold"]:
            warn("HEADER-WEIGHT", "分组表头加粗设置与首行不同，核对表格样式后确认。",
                 result["header_bold"], weight, f"{loc} 第{ri}行")
    for i, row in enumerate(rows, 1):
        height = row.find(W + "trPr/" + W + "trHeight")
        if height is not None and height.get(W + "hRule") == "exact":
            # 最小行高允许随内容增大。只有固定行高小于本行明确声明的文字字号时才提示。
            font = max((_int(sz) / 2 for sz in row.xpath("./w:tc/w:p/w:r[w:t]/w:rPr/w:sz")), default=0)
            exact = _int(height) / 20
            if 0 < exact < font:
                warn("SPACING-EXACT", "固定行高小于本行文字字号，核实裁切风险。",
                     f"容纳 {font:g} 磅文字", exact, f"{loc} 第{i}行")
        for cell, cols in _columns(row, len(grid)):
            vm = cell.find(W + "tcPr/" + W + "vMerge")
            if vm is None or vm.get(W + "val") != "restart":
                continue
            ps = cell.findall(W + "p")
            align = cell.find(W + "tcPr/" + W + "vAlign")
            alignment = align.get(W + "val") if align is not None else None
            trailing = 0
            for p in reversed(ps):
                if _text_paragraph(p):
                    break
                trailing += 1
            where = f"{loc} 第{i}行第{cols.start + 1}列"
            result["merged_cells"].append(dict(row=i, column=cols.start + 1, valign=alignment,
                                               trailing_empty=trailing))
            if 0 < trailing < len(ps) and cell.find(W + "tbl") is None:
                warn("MERGE-EMPTY", "纵向合并格尾部有空段，核对文字是否向上偏移。",
                     "正文末尾无多余空段", {"空段数": trailing, "垂直对齐": alignment}, where)
            if alignment == "bottom":
                warn("MERGE-VALIGN", "纵向合并格底部对齐，核对同组行中的文字位置。",
                     "垂直居中或顶部对齐", alignment, where)
    sp = result["cell_spacing"]
    # 以下为视觉筛查值，不将模板示例行高设为硬性标准。
    if sp["auto_multiple"] and sp["auto_multiple"] < .9:
        warn("SPACING-TIGHT", "表内自动行距偏紧，检查上下标和多级表头。",
             "复核实际字形间隙", sp["auto_multiple"])
    if (sp["row_height_pt"] or 0) >= 30 or (sp["paragraph_padding_pt"] or 0) >= 18:
        warn("SPACING-LOOSE", "行高或段间距较大，多行说明按实际内容复核。",
             "复核单行数据留白", sp)
    return result


def header_weight_findings(records):
    """多数表一致时才提示少数差异。无直接加粗并不能排除样式继承。"""
    candidates = [r for r in records if r.get("header_bold") is not None]
    if len(candidates) < 4:
        return []
    common, count = Counter(r["header_bold"] for r in candidates).most_common(1)[0]
    if count < .75 * len(candidates):
        return []
    return [_finding("TABLE-HEADER-WEIGHT", r.get("label") or f"表格 {r['index']}",
                     "首行显式加粗设置与多数表格不同，核对继承样式和表头用途。",
                     common, r["header_bold"]) for r in candidates if r["header_bold"] != common]
