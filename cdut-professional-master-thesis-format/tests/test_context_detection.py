"""仅用合成文本验证数值、引文和题注的上下文。"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from citation_audit import audit_citations
from crossref_audit import audit_crossrefs, caption_kind
from generate_regression_fixtures import add_footnotes_part, add_field


def audit(doc, tmp_path, *, footnote=None):
    doc.add_heading("参考文献", 1)
    doc.add_paragraph("[1] 张三. 合成方法[J]. 合成学报, 2024, 2(1): 1-5.")
    src = tmp_path / "sample.docx"
    doc.save(src)
    if footnote:
        add_footnotes_part(src, {1: footnote})
    rules = json.loads((ROOT / "references/citation-rules.json").read_text("utf8"))
    return audit_citations(Document(src), src, rules)


def test_numeric_data_and_step_numbers_are_not_references(tmp_path):
    doc = Document()
    doc.add_paragraph("特征张量维度为 [96, 10, 7]。区间为 [1, 4]，概率 p ∈ [0,1]。")
    doc.add_paragraph("向量 x = [1, 2, 3]，张量 X[5,6]，序列的取值范围是［１，９］。")
    doc.add_paragraph("①导入数据。②选择参数。参考步骤①–②。")
    doc.add_paragraph("本节给出样本窗口。").add_run("[1]").font.superscript = True
    doc.add_table(1, 1).cell(0, 0).text = "shape: [32, 64]"
    result = audit(doc, tmp_path, footnote="范围 [1,3]，相关模型见文献[1]。")
    assert [item["raw"] for item in result["stats"]["citations"]] == ["[1]", "[1]"]
    assert not any(f["code"].startswith("CIT-") for f in result["findings"])
    exclusions = result["stats"]["context_exclusions"]
    assert {x["raw"] for x in exclusions} >= {"[96, 10, 7]", "①", "②", "[0,1]"}
    assert all(x["reason"] and x["location"] for x in exclusions)


def test_real_numeric_references_keep_order_and_missing_numbers(tmp_path):
    doc = Document()
    doc.add_paragraph("本文参考文献[1,2]，采用前人的方法[3-5]，另见文献⑥。")
    doc.add_paragraph("模型中的时间窗口").add_run("[7,8]").font.superscript = True
    p = doc.add_paragraph("补充说明")
    for part in ["⑨", "-", "⑩"]:
        p.add_run(part).font.superscript = True
    result = audit(doc, tmp_path)
    assert result["stats"]["mapping"]["first_seen_numeric_order"] == list(range(1, 11))
    assert result["stats"]["mapping"]["missing_numeric_references"] == list(range(2, 11))
    findings = {f["code"]: f for f in result["findings"]}
    for key in ["CIT-POSITION", "CIT-RANGE-WRONG-HYPHEN"]:
        assert findings[key]["severity"] == "advisory"
        assert findings[key]["fixability"] == "review"


def test_same_paragraph_field_results_and_numeric_syntax(tmp_path):
    doc = Document()
    p = doc.add_paragraph("区间 [2,4]，定义域 ")
    add_field(p, " CITATION Example ", "[1,2]")
    p.add_run("，取值区间 [2,3]。")
    result = audit(doc, tmp_path)
    assert [item["raw"] for item in result["stats"]["citations"]] == ["[1,2]"]


def test_caption_with_punctuation_survives_while_mentions_do_not(tmp_path):
    doc = Document()
    title = doc.add_paragraph("图1-1  预测结果。")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    assert caption_kind(title, title.text) == "图"
    caption = doc.add_paragraph("表1-1　评估误差；")
    doc.add_table(1, 1)
    assert caption_kind(caption, caption.text) == "表"
    for text in ["图1-1 显示了预测结果。", "图1-1 中的曲线", "表1-1 给出了参数", "表1-1 的结果表明"]:
        prose = doc.add_paragraph(text)
        assert caption_kind(prose, text) is None
    source = tmp_path / "captions.docx"
    doc.save(source)
    assert audit_crossrefs(doc, source)["stats"]["closure"] == {
        "duplicate_targets": 0, "missing_targets": 0, "unmentioned_targets": 0,
    }


def test_caption_with_logical_alignment_and_centered_subfigure_title():
    doc = Document()
    p = doc.add_paragraph("图1-1显示结果。")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "start")
    p._p.get_or_add_pPr().append(jc)
    assert caption_kind(p, p.text) is None
    p = doc.add_paragraph("图1-2负荷分布")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "end")
    p._p.get_or_add_pPr().append(jc)
    assert caption_kind(p, p.text) is None
    style = doc.styles.add_style("synthetic centered", 1)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph("图1-3  负荷分布！", style)
    assert caption_kind(p, p.text) == "图"


def test_step_markers_and_math_indexes_do_not_mask_real_references(tmp_path):
    doc = Document()
    doc.add_paragraph("算法步骤").add_run("②-③").font.superscript = True
    doc.add_paragraph("张量 X 的形状是 [4, 10]。数组索引 [3]，x[2] = 0，窗口长度取 [4,8]。")
    doc.add_paragraph("时序模型[1]，参见文献①。")
    doc.add_paragraph("取值范围").add_run("[1]").font.superscript = True
    result = audit(doc, tmp_path)
    assert [item["raw"] for item in result["stats"]["citations"]] == ["[1]", "①", "[1]"]


def test_joint_figure_references_are_not_caption_titles():
    doc = Document()
    for text in ("图1-1 与图1-3 对比", "表1-1 为实验结果", "图1-1 是结构示意图", "图1-1 和表1-2 表明"):
        p = doc.add_paragraph(text)
        assert caption_kind(p, text) is None
    p = doc.add_paragraph("图1-1  中国地形图")
    assert caption_kind(p, p.text) == "图"
