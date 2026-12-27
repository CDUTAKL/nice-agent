"""学校专项规则的合成回归。独立于未随公开仓库分发的学校原件。"""
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import template42 as school


def element(tag, **attrs):
    node = OxmlElement("w:" + tag)
    for name, value in attrs.items():
        node.set(qn("w:" + name), str(value))
    return node


@pytest.fixture
def check(tmp_path, monkeypatch):
    # 只模拟没有个人信息的空白报告容器。真实文件读取、版本拒绝另测。
    def empty(*args, **kwargs):
        return {k: {"批注": "", "对象数": 0, "提示": []} for k in range(42)}

    monkeypatch.setattr(school, "rules", empty)

    def run(doc, repair=False):
        src = tmp_path / "source.docx"
        doc.save(src)
        before = src.read_bytes()
        output = tmp_path / "result.docx" if repair else None
        rows, changes = school.inspect(src, output=output)
        assert src.read_bytes() == before
        return rows, changes
    return run


def test_template_selection_rejects_unknown_or_missing(monkeypatch, tmp_path):
    other = tmp_path / "other.docx"
    Document().save(other)
    monkeypatch.setenv("CDUT_TEMPLATE", str(other))
    with pytest.raises(ValueError, match="模板"):
        school.rules()
    with pytest.raises(FileNotFoundError, match="模板"):
        school.rules(tmp_path / "missing.docx")


def test_identity_position_and_protected_front_matter(check):
    doc = Document()
    doc.add_paragraph("分类号")
    doc.add_paragraph("分类号")
    doc.add_paragraph("专业学位硕士学位论文")
    doc.add_paragraph("论文题目").runs[0].font.size = Pt(22)
    doc.add_paragraph("某个很长的作者姓名").runs[0].font.size = Pt(16)
    doc.add_paragraph("独创性声明")
    doc.add_table(1, 1).cell(0, 0).paragraphs[0].add_run("作者签名").font.size = Pt(26)
    doc.add_paragraph("学位论文版权使用授权书")
    doc.add_paragraph("学位论文作者签名").runs[0].font.size = Pt(30)
    doc.add_paragraph("第1章  引言")
    rows, changes = check(doc, True)
    assert rows[6]["对象数"] == rows[7]["对象数"] == 1
    assert not [i for k in (6, 7) for i in rows[k]["提示"] if i[1] == "字号"]
    assert not any(i[1] == "字号" and i[2] in (26, 30) for i in changes)


def test_continuation_and_formula_separate_from_body(check):
    doc = Document()
    doc.add_paragraph("第1章  引言")
    cont = doc.add_paragraph("续上表")
    cont.paragraph_format.space_before = cont.paragraph_format.space_after = Pt(3)
    r = cont.runs[0]
    r.font.size = Pt(10.5)
    r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体;SimHei")
    eq = doc.add_paragraph("x = p + q + z + e + a + b + c （1-1）")
    eq.runs[0].font.size = Pt(16)
    eq.paragraph_format.line_spacing = Pt(18)
    rows, changes = check(doc, True)
    assert not [i for i in rows[33]["提示"] if i[1] in ("字体", "space_before", "space_after")]
    assert rows[22]["对象数"] == 0
    assert rows[28]["对象数"] >= 1
    assert all(i[0] not in ("段2", "段3") for i in changes)


@pytest.mark.parametrize("inverted", [False, True])
@pytest.mark.parametrize("cells", [False, True])
def test_width_by_cell_and_table_position(check, inverted, cells):
    doc = Document()
    doc.add_paragraph("第1章  引言")
    doc.add_paragraph("表1-1  结果")
    table = doc.add_table(2, 1)
    table._tbl.addprevious(element("commentRangeEnd", id="3"))
    outer, inner = (4, 12) if inverted else (12, 4)
    if cells:
        for i in (0, 1):
            border = element("tcBorders")
            border.append(element("top", val="single", sz=outer if not i else inner))
            border.append(element("bottom", val="single", sz=inner if not i else outer))
            table.cell(i, 0)._tc.get_or_add_tcPr().append(border)
    else:
        border = element("tblBorders")
        for side, size in (("top", outer), ("insideH", inner), ("bottom", outer)):
            border.append(element(side, val="single", sz=size))
        table._tbl.tblPr.append(border)
    rows, _ = check(doc)
    warnings = [i for i in rows[24]["提示"] if "线宽" in i[1]]
    assert bool(warnings) == inverted


def test_keywords_spacing_caption_and_achievements(check):
    doc = Document()
    doc.add_paragraph("中文题目")
    doc.add_paragraph("摘  要")
    doc.add_paragraph("关键词：甲；；乙；丙")
    doc.add_paragraph("Title")
    doc.add_paragraph("Abstract")
    doc.add_paragraph("Keywords: x; y,")
    doc.add_paragraph("第1章  引言")
    doc.add_paragraph("1.1  概述")
    doc.add_paragraph("图1-1   结果")
    doc.add_paragraph("图1-2  预测结果。").alignment = 1
    doc.add_paragraph("在读期间发表的学术论文与研究成果")
    doc.add_paragraph("成果条目").paragraph_format.line_spacing = 1.5
    rows, _ = check(doc)
    for k in (14, 18):
        assert any("关键词分隔" in i[1] for i in rows[k]["提示"])
    assert any("标题间隔" in i[1] for i in rows[21]["提示"])
    assert len([i for i in rows[29]["提示"] if "编号空格" in i[1]]) == 2
    assert any(i[1] == "line_spacing" for i in rows[40]["提示"])


def test_inherited_keyword_spacing_and_scripted_indent(check):
    doc = Document()
    doc.add_paragraph("题目")
    doc.add_paragraph("摘  要")
    style = doc.styles.add_style("keyword", WD_STYLE_TYPE.PARAGRAPH)
    style.element.get_or_add_pPr().append(element("spacing", beforeLines=100, afterLines=100))
    p = doc.add_paragraph(style="keyword")
    p.add_run("关键词：").bold = True
    p.add_run("甲；乙；丙").bold = False
    doc.add_paragraph("第1章  引言")
    for count in (100, 200, 300):
        p = doc.add_paragraph("正文示例一段文字")
        p._p.get_or_add_pPr().append(element("ind", firstLineChars=count))
    rows, _ = check(doc)
    assert not [i for i in rows[14]["提示"] if i[1] in ("beforeLines", "afterLines")]
    assert [i[3] for i in rows[22]["提示"] if "缩进" in i[1]] == [1, 3]


def test_field_results_and_nested_toc_are_read_only(check):
    doc = Document()
    doc.add_paragraph("目  录")
    doc.styles.add_style("toc 1", WD_STYLE_TYPE.PARAGRAPH)
    toc = doc.add_paragraph("条目\t1", style="toc 1")
    toc.runs[0].font.size = Pt(26)
    sdt, content = element("sdt"), element("sdtContent")
    toc._p.addprevious(sdt)
    sdt.append(content)
    content.append(toc._p)
    doc.add_paragraph("第1章  引言")
    p = doc.add_paragraph("这是一段自动生成的交叉引用不应由格式调整覆盖")
    p.add_run()._r.append(element("fldChar", fldCharType="begin"))
    p.add_run()._r.append(element("fldChar", fldCharType="separate"))
    p.add_run("值").font.size = Pt(27)
    p.add_run()._r.append(element("fldChar", fldCharType="end"))
    rows, changes = check(doc, True)
    assert rows[19]["对象数"] == 2
    assert not any(i[1] == "字号" and i[2] in (26, 27) for i in changes)


def test_footer_style_inheritance_and_cached_page_value(check):
    doc = Document()
    doc.add_paragraph("第1章  引言")
    p = doc.sections[0].footer.paragraphs[0]
    p.style.font.size = Pt(9)
    p.style.font.name = "Times New Roman"
    p.alignment = 1
    p.add_run()._r.append(element("fldChar", fldCharType="begin"))
    code = element("instrText")
    code.text = r" PAGE \* MERGEFORMAT "
    p.add_run()._r.append(code)
    p.add_run()._r.append(element("fldChar", fldCharType="separate"))
    p.add_run("1")
    p.add_run()._r.append(element("fldChar", fldCharType="end"))
    rows, _ = check(doc)
    assert rows[0]["对象数"] == 1 and not rows[0]["提示"]
    p.runs[-2].font.size = Pt(15)
    rows, changes = check(doc, True)
    assert any(i[1] == "页码域" for i in rows[0]["提示"])
    assert not any(i[1] == "页码域" for i in changes)


def test_date_placeholder_and_english_sentence_punctuation(check):
    doc = Document()
    doc.add_paragraph("分类号")
    doc.add_paragraph("××××年××月")
    doc.add_paragraph("分类号")
    doc.add_paragraph("二〇二五年五月")
    doc.add_paragraph("2025年12月")
    doc.add_paragraph("Title")
    doc.add_paragraph("Abstract")
    doc.add_paragraph("A test, e.g., examples from the U.S. use 0.01 at www.example.org.")
    doc.add_paragraph("One example.The next.")
    doc.add_paragraph("Next,another.")
    rows, changes = check(doc, True)
    assert len([i for k in (4, 10) for i in rows[k]["提示"] if "日期" in i[1]]) == 2
    assert [i[0] for i in rows[17]["提示"] if i[1] == "英文标点后空格"] == ["段9", "段10"]
    assert not any(i[0] in ("段2", "段4", "段5") for i in changes)


def test_illustration_subtitle_and_math_are_not_plain_body(check):
    doc = Document()
    doc.add_paragraph("第1章  引言")
    p = doc.add_paragraph("(a) 分图标题")
    p.alignment = 1
    p.runs[0].font.size = Pt(10.5)
    doc.add_paragraph("(b) 这是另一个较长的分图标题不能当作正文处理").alignment = 1
    doc.add_paragraph("(c) 这是普通正文中的分项说明，仍然作为正文检查。")
    rows, changes = check(doc, True)
    assert rows[32]["对象数"] == 2
    assert rows[22]["对象数"] == 1
    assert not [i for i in changes if i[0] in ("段2", "段3")]


def test_long_toc_field_preserves_middle_cached_paragraph(check):
    doc = Document()
    doc.add_paragraph("目  录")
    doc.styles.add_style("toc 1", WD_STYLE_TYPE.PARAGRAPH)
    first = doc.add_paragraph(style="toc 1")
    first.add_run()._r.append(element("fldChar", fldCharType="begin"))
    code = element("instrText")
    code.text = r' TOC \o "1-3" '
    first.add_run()._r.append(code)
    first.add_run()._r.append(element("fldChar", fldCharType="separate"))
    first.add_run("第1章  标题\t1")
    middle = doc.add_paragraph("第2章  标题\t2", style="toc 1")
    middle.runs[0].font.size = Pt(30)
    last = doc.add_paragraph("第3章  标题\t3", style="toc 1")
    last.add_run()._r.append(element("fldChar", fldCharType="end"))
    doc.add_paragraph("第1章  标题")
    p = doc.add_paragraph("这是一段长度超过十五个中文字符的正文示例。")
    p.runs[0].font.size = Pt(30)
    rows, changes = check(doc, True)
    assert rows[19]["对象数"] == 4
    assert [i[0] for i in changes if i[1] == "字号" and i[2] == 30] == ["段6"]


@pytest.mark.parametrize("override", [False, True])
def test_footnote_section_overrides_document_default(check, override):
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
    doc = Document()
    p = doc.add_paragraph("第1章  引言")
    p.add_run()._r.append(element("footnoteReference", id=1))
    root = element("footnotes")
    foot = element("footnote", id=1)
    root.append(foot)
    para = element("p")
    para.add_r().text = "示例脚注"
    foot.append(para)
    part = Part(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, ET.tostring(root), doc.part.package)
    doc.part.relate_to(part, RT.FOOTNOTES)
    settings = doc.settings.element.find(qn("w:footnotePr"))
    if settings is None:
        settings = element("footnotePr")
        doc.settings.element.append(settings)
    settings.append(element("numRestart", val="eachPage"))
    if override:
        local = element("footnotePr")
        local.append(element("numRestart", val="continuous"))
        doc.sections[0]._sectPr.append(local)
    rows, changes = check(doc, True)
    assert bool([i for i in rows[23]["提示"] if i[1] == "重新编号"]) == override
    assert not any(i[0].startswith("脚注") for i in changes)


def test_page_field_alternate_representation_counts_once(check):
    doc = Document()
    doc.add_paragraph("第1章  引言")
    p = doc.sections[0].footer.paragraphs[0]
    p.style.font.size = Pt(9)
    p.style.font.name = "Times New Roman"
    ns = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    alternate = ET.SubElement(p._p, ns + "AlternateContent")
    for mode in ("Choice", "Fallback"):
        child = ET.SubElement(alternate, ns + mode)
        cached = element("p")
        child.append(cached)
        cached.get_or_add_pPr().append(element("pStyle", val=p.style.style_id))
        cached.get_or_add_pPr().append(element("jc", val="center"))
        field = element("fldSimple", instr=r" PAGE \* MERGEFORMAT ")
        cached.append(field)
        run = element("r")
        field.append(run)
        run.text = "2"
    rows, _ = check(doc)
    assert rows[0]["对象数"] == 1
    assert not rows[0]["提示"]


def test_tertiary_bold_and_appendix_are_report_only(check):
    doc = Document()
    doc.add_paragraph("第1章  引言")
    doc.add_paragraph("1.1.1 研究内容").runs[0].bold = True
    doc.add_paragraph("附  录")
    doc.add_paragraph("附录正文的示意文字适合单独核对而不应按标题修订。").runs[0].font.size = Pt(24)
    rows, changes = check(doc, True)
    assert any("加粗" in i[1] for i in rows[27]["提示"])
    assert not [i for i in changes if i[0] == "段2" and i[1] == "加粗"]
    assert not [i for i in changes if i[0] == "段4"]
    assert rows[41]["定位"] == ["段3", "段4"]
    assert not [i for i in rows[41]["提示"] if i[0] == "段4" and i[1] in ("对齐", "首行缩进（字符）")]


def test_missing_title_does_not_change_signature_date(check):
    doc = Document()
    doc.add_paragraph("独创性声明")
    doc.add_paragraph("作者签名")
    doc.add_paragraph("2025 年 6 月 1 日").runs[0].font.size = Pt(26)
    doc.add_paragraph("摘  要")
    doc.add_paragraph("中文摘要文字")
    doc.add_paragraph("关键词：甲；乙；丙")
    doc.add_paragraph("Abstract")
    rows, changes = check(doc, True)
    assert not rows[11]["对象数"] and not rows[15]["对象数"]
    assert not [i for i in changes if i[0] == "段3"]


def test_template_not_a_repair_target(monkeypatch, tmp_path):
    src, output = tmp_path / "input.docx", tmp_path / "output.docx"
    Document().save(src)
    monkeypatch.setattr(school, "rules", lambda *a: {})
    monkeypatch.setattr(school, "TEMPLATE_HASHES", {school.sha(src)})
    with pytest.raises(ValueError, match="模板"):
        school.inspect(src, output=output)
    assert not output.exists()


def test_plain_toc_line_and_drawing_anchors_stay_safe(check):
    doc = Document()
    doc.add_paragraph("目  录")
    doc.add_paragraph("这是一行不明确的文本").runs[0].font.size = Pt(24)
    doc.add_paragraph("第1章  引言")
    p = doc.add_paragraph("正文主要章节的正常段落文字长度现在足够触发一般修改。")
    p.runs[0].font.size = Pt(24)
    p.add_run()._r.append(element("drawing"))
    rows, changes = check(doc, True)
    assert [i for i in changes if i[0] in ("段2", "段4")] == []
