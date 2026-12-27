"""数据表结构的单因素回归。合成表只依赖 python-docx，不读取模板或用户文档。"""
import json
from pathlib import Path
import sys

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import table_checks as tc
from school_details import check_borders


def put(parent, name, **attrs):
    node = OxmlElement("w:" + name)
    for key, val in attrs.items():
        node.set(qn("w:" + key), str(val))
    parent.append(node)
    return node


def cell_edge(cell, side, width):
    props = cell._tc.get_or_add_tcPr()
    edges = props.find(qn("w:tcBorders"))
    if edges is None:
        edges = put(props, "tcBorders")
    return put(edges, side, val="single", sz=width)


def clean():
    tbl = Document().add_table(6, 2)
    put(tbl.rows[0]._tr.get_or_add_trPr(), "tblHeader")
    for col in (0, 1):
        cell_edge(tbl.cell(0, col), "top", 12)
        cell_edge(tbl.cell(0, col), "bottom", 4)
        cell_edge(tbl.cell(-1, col), "bottom", 12)
    return tbl


def findings(tbl):
    return [e["code"] for e in tc.inspect_table(tbl, 1)["findings"]]


def test_control_and_table_style_unresolved():
    tbl = clean()
    before = tbl._tbl.xml
    assert not findings(tbl)
    assert before == tbl._tbl.xml
    assert findings(Document().add_table(3, 3)) == ["TABLE-BORDER-UNRESOLVED"]
    assert not findings(Document().add_table(1, 3))


@pytest.mark.parametrize("flag,expected", [("0", False), ("off", False), ("false", False),
                                           ("1", True), ("on", True), ("true", True)])
def test_explicit_boolean(flag, expected):
    tbl = clean()
    tbl.rows[0]._tr.trPr.find(qn("w:tblHeader")).set(qn("w:val"), flag)
    assert tc.first_row_repeats(tbl) == expected
    assert tc.inspect_table(tbl, 3)["header_rows"] == ([1] if expected else [])


@pytest.mark.parametrize("case,code", [("top", "PARTIAL"), ("header", "MISSING"),
                                       ("many", "DENSE"), ("wide", "WIDTH")])
def test_border_coverage_and_shared_template_evidence(case, code):
    tbl = clean()
    if case == "top":
        edge = tbl.cell(0, 1)._tc.tcPr.xpath("./w:tcBorders/w:top")[0]
        edge.getparent().remove(edge)
    if case in ("header", "wide"):
        for col in (0, 1):
            edge = tbl.cell(0, col)._tc.tcPr.xpath("./w:tcBorders/w:bottom")[0]
            if case == "header":
                edge.getparent().remove(edge)
            else:
                edge.set(qn("w:sz"), "8")
    if case == "many":
        for i in range(1, 5):
            for col in (0, 1):
                cell_edge(tbl.cell(i, col), "bottom", 4)
    assert findings(tbl) == ["TABLE-BORDER-" + code]
    notes = []
    check_borders(tbl, "表对象1", lambda *x: notes.append(x))
    assert len(notes) == 1 and notes[0][0] == 24


def test_shared_boundary_checked_once_and_partial_merged_header():
    tbl = clean()
    for col in (0, 1):
        cell_edge(tbl.cell(2, col), "bottom", 12)
        cell_edge(tbl.cell(3, col), "top", 12)
    assert findings(tbl) == ["TABLE-BORDER-WIDTH"]
    assert tc.inspect_table(tbl, 1)["findings"][0]["actual"] == 1.5

    # 两行表头，首列纵向合并，右列标题横跨两格。只有第二行下方要求通栏。
    tbl = Document().add_table(6, 3)
    tbl.cell(0, 0).merge(tbl.cell(1, 0))
    tbl.cell(0, 1).merge(tbl.cell(0, 2))
    for i in (0, 1):
        put(tbl.rows[i]._tr.get_or_add_trPr(), "tblHeader")
    defaults = put(tbl._tbl.tblPr, "tblBorders")
    for edge in ("top", "bottom"):
        put(defaults, edge, val="single", sz=12)
    cell_edge(tbl.cell(0, 1), "bottom", 4)
    for col in range(3):
        cell_edge(tbl.cell(2, col), "top", 4)
    assert not findings(tbl)


def test_vmerge_and_grid_and_spacing():
    tbl = clean()
    cell = tbl.cell(1, 0).merge(tbl.cell(2, 0))
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    cell.text = "示例"
    cell.add_paragraph()
    assert findings(tbl) == ["TABLE-MERGE-EMPTY"]
    cell.paragraphs[-1].add_run("说明")
    assert not findings(tbl)
    for col in tbl.columns:
        col.width = Pt(100)
    for row in tbl.rows:
        row.height = Pt(32)
    record = tc.inspect_table(tbl, 2, content_width_pt=198)
    assert [e["code"] for e in record["findings"]] == ["TABLE-GRID-WIDTH", "TABLE-SPACING-LOOSE"]
    assert record["grid_width_pt"] == 200
    assert record["merged_cells"] == [dict(row=2, column=1, valign="center", trailing_empty=0)]
    json.dumps(record)


def test_disjoint_headers_and_tight_spacing():
    tbl = clean()
    put(tbl.rows[3]._tr.get_or_add_trPr(), "tblHeader")
    tbl.cell(0, 0).paragraphs[0].add_run("甲").bold = True
    tbl.cell(3, 0).text = "乙"
    for col in (0, 1):
        cell_edge(tbl.cell(3, col), "bottom", 4)
    for r in tbl.rows:
        for c in r.cells:
            c.paragraphs[0].paragraph_format.line_spacing = .85
    assert findings(tbl) == ["TABLE-HEADER-GROUP", "TABLE-HEADER-WEIGHT", "TABLE-SPACING-TIGHT"]


def test_report_only_consistent_majority_and_explicit_cell_override():
    tbl = clean()
    base = put(tbl._tbl.tblPr, "tblBorders")
    put(base, "insideH", val="single", sz=4)
    for i in range(1, len(tbl.rows)-1):
        for col in (0, 1):
            edge = cell_edge(tbl.cell(i, col), "bottom", 4)
            edge.set(qn("w:val"), "nil")
    assert not findings(tbl)
    records = []
    for i in range(4):
        tbl.cell(0, 0).text = "甲"
        tbl.cell(0, 0).paragraphs[0].runs[0].bold = bool(i)
        records.append(tc.inspect_table(tbl, i+1))
    assert not tc.header_weight_findings(records[:2])
    assert [r["location"] for r in tc.header_weight_findings(records)] == ["表格 1"]


def test_exact_height_smaller_than_text_but_allow_at_least():
    tbl = clean()
    tbl.cell(2, 0).paragraphs[0].add_run("字").font.size = Pt(10.5)
    height = put(tbl.rows[2]._tr.get_or_add_trPr(), "trHeight", hRule="atLeast", val=100)
    assert not findings(tbl)
    height.set(qn("w:hRule"), "exact")
    assert findings(tbl) == ["TABLE-SPACING-EXACT"]


def test_suppressed_vertical_border_and_merged_object_tail():
    tbl = clean()
    style = put(tbl._tbl.tblPr, "tblBorders")
    put(style, "insideV", val="single", sz=4)
    assert findings(tbl) == ["TABLE-BORDER-VERTICAL"]
    for i in range(6):
        for col, side in ((0, "right"), (1, "left")):
            cell_edge(tbl.cell(i, col), side, 4).set(qn("w:val"), "nil")
    cell = tbl.cell(1, 0).merge(tbl.cell(2, 0))
    cell.text = "分组"
    cell.add_paragraph()._p.append(OxmlElement("m:oMath"))
    assert not findings(tbl)


def test_general_audit_uses_grid_even_without_template(tmp_path):
    from audit_docx import Auditor

    doc = Document()
    doc.add_paragraph("第1章  绪论")
    doc.add_paragraph("表1-1  分组结果")
    tbl = doc.add_table(16, 2)
    tbl.cell(0, 0).text = "类别"
    tbl.cell(0, 1).text = "读数"
    put(tbl.rows[0]._tr.get_or_add_trPr(), "tblHeader", val="0")
    cell_edge(tbl.cell(0, 0), "top", 12)
    for col in (0, 1):
        cell_edge(tbl.cell(-1, col), "bottom", 12)
    source = tmp_path / "test.docx"
    doc.save(source)
    rules = Path(__file__).resolve().parents[1] / "references" / "audit-rules.json"
    audit = Auditor(source, json.loads(rules.read_text(encoding="utf-8")))
    audit.audit_tables()
    codes = {finding.code for finding in audit.findings}
    assert {"TABLE-BORDER-PARTIAL", "TABLE-BORDER-MISSING", "TABLE-HEADER-REPEAT"} <= codes
    assert all(f.severity == "advisory" and f.fixability != "safe" for f in audit.findings)
    assert audit.stats["table_audit"]["details"][0]["label"] == "表1-1"
