"""用合成文档检查主表题、分表、表注与相邻对象的归属。"""
import json
from pathlib import Path
import sys

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from audit_docx import Auditor
from table_groups import build_groups
import template42
import typography


def centered(doc, text):
    p = doc.add_paragraph(text)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return p


def data_table(doc, value="3"):
    tbl = doc.add_table(2, 2)
    for row, values in zip(tbl.rows, (("名称", "读数"), ("甲", value))):
        for cell, text in zip(row.cells, values):
            cell.text = text
    return tbl


def example():
    doc = Document()
    doc.add_paragraph("第1章  绪论")
    centered(doc, "表1-1  测量结果")
    data_table(doc)
    return doc


def test_subtables_keep_absolute_indices_and_true_outer_rows():
    doc = Document()
    doc.add_table(1, 1)  # 不带题名的前置表也占一个物理表序号。
    centered(doc, "表1-1  分组结果")
    a = centered(doc, "(a) 第一组")
    data_table(doc, "11")
    b = centered(doc, "（b）第二组")
    data_table(doc, "23")
    centered(doc, "(c) 待核图名")
    doc.add_paragraph().add_run()._r.append(OxmlElement("w:drawing"))
    centered(doc, "图1-1  观测图")
    groups, subs = build_groups(doc)
    assert subs == {a._p, b._p}
    assert list(groups) == ["表1-1"]
    assert [(t["index"], t["subtitle"]) for t in groups["表1-1"]["bodies"]] == [
        (2, a.text), (3, b.text)]
    objects, _ = typography._objects(doc.element.body)
    assert objects["表1-1"]["rows"] == 4
    assert objects["表1-1"]["first"] == ["名称", "读数"]
    assert objects["表1-1"]["last"] == ["甲", "23"]


@pytest.mark.parametrize("separator", ["(a) 结果如下。", "图1-2  采样示意", "另见表1-1。", ""])
def test_unrelated_text_and_images_stop_grouping(separator):
    doc = example()
    p = centered(doc, separator)
    if not separator:
        p.add_run()._r.append(OxmlElement("w:drawing"))
    data_table(doc)
    groups, subs = build_groups(doc)
    assert not subs
    assert [t["index"] for t in groups["表1-1"]["bodies"]] == [1]


def test_equation_layout_cannot_claim_subtitle():
    doc = example()
    centered(doc, "(b) 说明")
    layout = doc.add_table(1, 2)
    layout.cell(0, 0).paragraphs[0]._p.append(OxmlElement("m:oMath"))
    layout.cell(0, 1).text = "（1-1）"
    groups, subs = build_groups(doc)
    assert len(groups["表1-1"]["bodies"]) == 1
    assert not subs


@pytest.mark.parametrize("after,before", [(0, 0), (6, 0), (0, 12)])
def test_spacing_uses_final_note_and_inherited_body_format(after, before):
    doc = example()
    doc.add_paragraph("注：单位为秒").paragraph_format.space_after = Pt(8)
    doc.add_paragraph("表注2：按组汇总")
    doc.add_paragraph("资料来源：模拟数据").paragraph_format.space_after = Pt(after)
    doc.styles["Normal"].paragraph_format.space_before = Pt(before)
    doc.add_paragraph("不同组的结果如下。")
    spec = build_groups(doc)[0]["表1-1"]
    assert spec["note"] and spec["next_kind"] == "body"
    assert spec["spacing_pt"] == [after, before]
    assert spec["no_gap"] == (after == before == 0)


@pytest.mark.parametrize("name,value", [("beforeLines", "100"), ("beforeAutospacing", "1")])
def test_non_pt_spacing_is_not_zero(name, value):
    doc = example()
    p = doc.add_paragraph("后续正文")
    p.paragraph_format.space_before = Pt(0)
    p._p.pPr.spacing.set(qn("w:" + name), value)
    spec = build_groups(doc)[0]["表1-1"]
    assert spec["spacing_pt"] == [0, None]
    assert not spec["no_gap"]


@pytest.mark.parametrize("text,kind", [("", "blank"), ("1.2 分析", "heading"),
                                       ("图1-2  采样示意", "other"), ("续上表", "other")])
def test_spacing_only_checked_before_body(text, kind):
    doc = example()
    centered(doc, text).paragraph_format.space_before = Pt(0)
    spec = build_groups(doc)[0]["表1-1"]
    assert spec["next_kind"] == kind and not spec["no_gap"]


def test_groups_use_their_own_section_width_and_merge_coordinates():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Pt(520)
    section.left_margin = section.right_margin = Pt(50)
    centered(doc, "表1-1  第一组")
    tbl = doc.add_table(3, 3)
    tbl.cell(0, 0).merge(tbl.cell(0, 1)).text = "合计"
    tbl.cell(0, 2).merge(tbl.cell(2, 2)).text = "分类"
    doc.add_section().page_width = Pt(650)
    centered(doc, "表1-2  第二组")
    data_table(doc)
    groups, _ = build_groups(doc)
    assert [g["content_width_pt"] for g in groups.values()] == [420, 550]
    body = groups["表1-1"]["bodies"][0]
    assert body["cells"][0] == ["合计", "", "分类"]
    assert body["vmerges"] == [[1, 3, 3]]


def test_caption_subtable_and_gap_linkage_in_both_reports(tmp_path, monkeypatch):
    doc = Document()
    doc.add_paragraph("第1章  绪论")
    centered(doc, "表1-1  测量结果（秒）")
    for sub in ["(a) 第一组", "（b）第二组"]:
        centered(doc, sub)
        data_table(doc)
    doc.add_paragraph("数据来源：合成样例").paragraph_format.space_after = Pt(0)
    doc.add_paragraph("两组均记录了时长。").paragraph_format.space_before = Pt(0)
    doc.add_paragraph().add_run()._r.append(OxmlElement("w:drawing"))
    centered(doc, "(a) 示意图")
    centered(doc, "图1-1  采样示意")
    centered(doc, "表1-2  0.50 分位数")
    data_table(doc)
    src = tmp_path / "groups.docx"
    doc.save(src)
    before = src.read_bytes()
    audit = Auditor(src, json.loads((ROOT / "references/audit-rules.json").read_text(encoding="utf-8")))
    audit.audit_paragraphs()
    audit.audit_tables()
    assert audit.stats["semantic_paragraphs"]["table_subtitle"] == 2
    assert audit.stats["table_audit"]["groups"]["表1-1"]["indices"] == [1, 2]
    assert not any(f.code == "TABLE-CONTINUATION-LABEL" for f in audit.findings)
    assert [f.location for f in audit.findings if f.code == "TABLE-TITLE-PUNCT"] == ["表1-1"]
    assert [f.actual for f in audit.findings if f.code == "TABLE-SPACING-AFTER"] == [["表1-1"]]

    # 模拟空报告容器，不依赖学校原件。两个分表题归入表格项，只有一个真实分图名。
    monkeypatch.setattr(template42, "rules", lambda *_: {
        k: {"批注": "", "对象数": 0, "提示": []} for k in range(42)})
    rows, _ = template42.inspect(src)
    assert sum("分表题" in t for t in rows[24]["定位"]) == 2
    assert rows[32]["对象数"] == 1
    assert len([h for h in rows[24]["提示"] if h[1] == "编号空格或标点"]) == 1
    assert [h[0] for h in rows[25]["提示"] if h[1] == "间隔待核"] == ["表1-1后"]
    assert src.read_bytes() == before
