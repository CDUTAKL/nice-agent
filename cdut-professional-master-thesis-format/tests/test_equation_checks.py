"""独立公式的结构测试。所有材料在临时目录中合成。"""
import json
from pathlib import Path
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import pytest

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE/'scripts'))
from audit_docx import Auditor
from equation_checks import is_equation_table


def node(parent, tag, val=None):
    el = OxmlElement("m:" + tag)
    if val is not None:
        el.set(qn("m:val"), val)
    parent.append(el)
    return el


def run(parent, text, sty=None):
    r = node(parent, "r")
    if sty:
        node(node(r, "rPr"), "sty", sty)
    node(r, "t").text = text
    return r


def setup_formula(label="(1-1)", separate=True):
    doc = Document()
    doc.add_heading("第1章  示例", level=1)
    table = doc.add_table(rows=1, cols=3)
    body, number = [c.paragraphs[0] for c in table.rows[0].cells[1:]]
    body.alignment = WD_ALIGN_PARAGRAPH.CENTER
    number.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    number.add_run(label)
    for p in (body, number):
        p.paragraph_format.line_spacing = Pt(18)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    root = node(body._p, "oMathPara") if separate else body._p
    return doc, body, number, node(root, "oMath")


def audit(doc, tmp_path):
    path = tmp_path/"test.docx"
    doc.save(path)
    before = path.read_bytes()
    auditor = Auditor(path, json.loads((BASE/"references/audit-rules.json").read_text(encoding="utf-8")))
    auditor.audit_formulas()
    assert path.read_bytes() == before
    return auditor.stats["formulas"], {item.code:item for item in auditor.findings}


@pytest.mark.parametrize("column", (2, 3))
@pytest.mark.parametrize("single", (True, False))
def test_independent_line_checks(tmp_path, column, single):
    doc, body, number, root = setup_formula()
    run(root, "x+y")
    p = body if column == 2 else number
    if single:
        p.paragraph_format.line_spacing = 1.0
    else:
        p.paragraph_format.line_spacing = Pt(6)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    (record,), flags = audit(doc, tmp_path)
    assert record["type"] == "omml"
    assert "第2列" in record["location"] and "第3列" in record["number_location"]
    code = "FORMULA-LINE-REVIEW" if single else "FORMULA-LINE"
    assert f"第{column}列" in flags[code].location
    assert flags[code].severity == "advisory"
    assert record["number"] == {"chapter":1, "sequence":1}


@pytest.mark.parametrize("label", ("", "1-1", "（1-1"))
def test_bad_number_never_hides_body(tmp_path, label):
    doc, body, number, root = setup_formula(label, separate=False)
    run(root, "x=2")
    assert is_equation_table(doc.tables[0])
    assert is_equation_table(doc.tables[0]._tbl)
    (record,), flags = audit(doc, tmp_path)
    assert record["number"] is None
    assert "FORMULA-NUMBER" in flags
    assert "FORMULA-NUMBER-ALIGN" not in flags


def test_inline_symbols_and_table_parameters_do_not_become_displays(tmp_path):
    doc = Document()
    run(node(doc.add_paragraph("定义变量")._p, "oMath"), "t")
    table = doc.add_table(1, 3)
    table.cell(0,0).text = "参数"
    run(node(node(table.cell(0,1).paragraphs[0]._p, "oMathPara"), "oMath"), "t=0")
    table.cell(0,2).text = "0.21"
    assert not is_equation_table(table)
    assert not audit(doc, tmp_path)[0]


def test_separate_number_alignment_and_center_geometry(tmp_path):
    doc, body, number, root = setup_formula()
    run(root, "x=1")
    body.alignment = number.alignment = WD_ALIGN_PARAGRAPH.LEFT
    table = doc.tables[0]
    table.columns[0].width = Pt(20)
    table.columns[2].width = Pt(32)
    (record,), flags = audit(doc, tmp_path)
    assert record["center_offset_pt"] == -6
    assert flags["FORMULA-CENTER-OFFSET"].actual["count"] == 1
    assert "第3列" in flags["FORMULA-NUMBER-ALIGN"].location
    assert "第2列" in flags["FORMULA-CENTER-ALIGN"].location


def test_math_styles_and_superscript_limits(tmp_path):
    doc, body, number, root = setup_formula()
    run(root, "＝max(")
    run(root, "4", "i")
    op = node(root, "nary")
    props = node(op, "naryPr")
    node(props, "chr", "∑")
    node(props, "limLoc", "subSup")
    sub = node(root, "sSub")
    run(node(sub, "e"), "x")
    node(sub, "sub")
    (record,), flags = audit(doc, tmp_path)
    assert flags["FORMULA-MATH-STYLE"].actual["functions_to_review"] == ["max"]
    assert record["math"]["italic_numbers"] == ["4"]
    assert record["math"]["fullwidth"] == {"＝": 1}
    assert flags["FORMULA-MATH-SCRIPT"].actual == {"empty_scripts":["sSub/sub"], "side_limits":["∑"]}


def test_special_space_before_delimiter_only(tmp_path):
    doc, body, number, root = setup_formula()
    run(root, "log", "p")
    run(root, "\u200b")
    run(node(node(root, "d"), "e"), "z")
    op = node(root, "nary")
    run(node(op, "sup"), "\u200b")
    run(node(op, "e"), "x")
    (record,), flags = audit(doc, tmp_path)
    assert flags["FORMULA-MATH-GAP"].actual == [{"after":"log", "character":"U+200B"}]
    assert "FORMULA-MATH-STYLE" not in flags


def test_only_adjacent_symbol_discrepancies(tmp_path):
    doc, body, number, root = setup_formula()
    run(root, "h", "bi")
    p = doc.add_paragraph("其中")
    run(node(p._p, "oMath"), "h")
    (record,), flags = audit(doc, tmp_path)
    assert record["math"]["nearby_differences"] == [{"symbol":"h", "level":"base", "field":"粗细"}]
    assert flags["FORMULA-MATH-CONTEXT"].fixability == "review"


def test_implicit_digit_glyphs_are_hints_not_confirmed_italics(tmp_path):
    doc, body, number, root = setup_formula()
    r = run(root, "y＝3.14")
    pr = OxmlElement("w:rPr")
    font = OxmlElement("w:rFonts")
    font.set(qn("w:ascii"), "Cambria Math")
    pr.append(font)
    r.insert(0, pr)
    (record,), flags = audit(doc, tmp_path)
    assert record["math"]["fonts"] == {"Cambria Math":1}
    assert "FORMULA-LATIN-FONT" not in flags
    assert record["math"]["digits_to_verify"] == ["3.14"]
    assert not record["math"]["italic_numbers"]


def test_spacing_inherited_by_body_and_number(tmp_path):
    doc, body, number, root = setup_formula()
    run(root, "u=1")
    for p in (body, number):
        p.paragraph_format.line_spacing = None
    pf = doc.styles["Normal"].paragraph_format
    pf.line_spacing = Pt(18)
    pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    (record,), flags = audit(doc, tmp_path)
    assert record["body_spacing"] == record["number_spacing"] == {"line":"360","line_rule":"atLeast"}
    assert not any(code.startswith("FORMULA-LINE") for code in flags)


def test_embedded_spreadsheet_is_not_an_equation(tmp_path):
    doc = Document()
    o = OxmlElement("w:object")
    x = OxmlElement("w:control")
    x.set("ProgID", "Excel.Sheet.12")
    o.append(x)
    doc.add_paragraph()._p.append(o)
    assert audit(doc, tmp_path)[0] == []
    x.set("ProgID", "Equation.3")
    (record,), flags = audit(doc, tmp_path)
    assert record["type"] == "embedded_object"
    assert "FORMULA-NUMBER" in flags
