"""安全修复回归仅使用临时合成文件，不读写任何真实论文。"""
from __future__ import annotations

import json
import os
import sys
import unittest
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import safe_repair as repair


def add_superscript(p, value="①-③"):
    run = p.add_run(value)
    run.font.superscript = True
    return run


def field(p, kind):
    el = OxmlElement("w:fldChar")
    el.set(qn("w:fldCharType"), kind)
    p.add_run()._r.append(el)


def instruction(p, text):
    el = OxmlElement("w:instrText")
    el.text = text
    p.add_run()._r.append(el)


def patch_body(doc, **options):
    changes = []
    data = repair.patch_document(doc.part.blob, changes, **options)
    return etree.fromstring(data), changes


class SafePaths(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.source = self.folder / "original.docx"
        self.out = self.folder / "copy.docx"
        self.log = self.folder / "report.json"
        Document().save(self.source)
        self.original = self.source.read_bytes()

    def test_report_cannot_alias_source_or_new_output(self):
        for output, report in [(self.source, self.log), (self.out, self.source),
                               (self.out, self.out), (self.out, self.folder / "sub/../copy.docx")]:
            with self.subTest(output=output, report=report):
                with self.assertRaises((OSError, ValueError)):
                    repair.repair(self.source, output, report)
                self.assertEqual(self.source.read_bytes(), self.original)
                self.assertFalse(self.out.exists())

    def test_existing_targets_and_hardlinks_are_not_overwritten(self):
        for target in [self.out, self.log]:
            for hardlink in [False, True]:
                with self.subTest(target=target, hardlink=hardlink):
                    if hardlink:
                        os.link(self.source, target)
                    else:
                        target.write_bytes(b"preserve")
                    before = target.read_bytes()
                    with self.assertRaises((OSError, ValueError)):
                        repair.repair(self.source, self.out, self.log)
                    self.assertEqual(target.read_bytes(), before)
                    self.assertEqual(self.source.read_bytes(), self.original)
                    target.unlink()

    def test_dangling_link_does_not_create_missing_target(self):
        other = self.folder / "not-created"
        try:
            self.log.symlink_to(other)
        except OSError as err:
            self.skipTest(f"symlink unavailable on this device: {err}")
        with self.assertRaises((OSError, ValueError)):
            repair.repair(self.source, self.out, self.log)
        self.assertFalse(other.exists())
        self.assertFalse(self.out.exists())

    def test_concurrent_source_change_stops_publication(self):
        original = repair.patch_document

        def change(data, changes, **options):
            self.source.write_bytes(self.original + b"another writer")
            return original(data, changes, **options)

        with patch.object(repair, "patch_document", side_effect=change):
            with self.assertRaises((OSError, RuntimeError, ValueError)):
                repair.repair(self.source, self.out, self.log)
        self.assertFalse(self.out.exists())
        self.assertFalse(self.log.exists())

    def test_valid_report_and_settings_opt_in(self):
        repair.repair(self.source, self.out, self.log)
        payload = json.loads(self.log.read_text(encoding="utf8"))
        self.assertTrue(payload["source_unchanged"])
        self.assertEqual(payload["source_sha256_after"], repair.digest(self.source))
        self.assertEqual(payload["output_sha256"], repair.digest(self.out))
        with zipfile.ZipFile(self.source) as a, zipfile.ZipFile(self.out) as b:
            for n in a.namelist():
                self.assertEqual(a.read(n), b.read(n))
        updated = self.folder / "update.docx"
        repair.repair(self.source, updated, self.folder / "update.json", update_fields=True)
        with zipfile.ZipFile(updated) as z:
            settings = etree.fromstring(z.read("word/settings.xml"))
            self.assertEqual(settings.find(qn("w:updateFields")).get(qn("w:val")), "true")


class SafeContent(unittest.TestCase):
    def test_front_back_matter_and_ordinary_numbers_are_protected(self):
        doc = Document()
        for label in ("封面", "独创性声明", "作者签名", "摘  要"):
            add_superscript(doc.add_paragraph(label))
        doc.add_paragraph("第1章  引言")
        doc.add_paragraph("①–③")
        doc.add_paragraph("①-③")
        add_superscript(doc.add_paragraph())
        add_superscript(doc.add_paragraph("参考步骤"))
        add_superscript(doc.add_paragraph("另一处签名："))
        add_superscript(doc.add_paragraph("单位"), "–")
        for value in ("④", "-", "⑥"):
            run = doc.paragraphs[-1].add_run(value)
            run.font.superscript = value != "-"
        doc.add_heading("参考文献", level=1)
        add_superscript(doc.add_paragraph("参考条目"))
        _, changes = patch_body(doc, circled_dash_width=True)
        self.assertEqual(changes, [])

    def test_fragment_without_chapter_remains_untouched(self):
        doc = Document()
        add_superscript(doc.add_paragraph("未识别区域"))
        _, changes = patch_body(doc, circled_dash_width=True)
        self.assertFalse(changes)

    def test_change_only_confirmed_citations(self):
        doc = Document()
        doc.add_paragraph("第1章  引言")
        add_superscript(doc.add_paragraph("文献"))
        p = doc.add_paragraph("前人研究")
        for s in ["④", "-", "⑥"]:
            add_superscript(p, s)
        add_superscript(doc.add_paragraph("普通上标"), "步骤①-③")
        tree, changes = patch_body(doc, normalize_circled_ranges=True)
        self.assertEqual(len(changes), 2)
        self.assertFalse(list(tree.iter(qn("w:w"))))
        text = "".join(n.text or "" for n in tree.iter(qn("w:t")))
        self.assertIn("文献①–③", text)
        self.assertIn("前人研究④–⑥", text)
        self.assertIn("步骤①-③", text)

    def test_revisions_math_and_field_results_including_multiple_paragraphs(self):
        doc = Document()
        doc.add_heading("第1章  样例", level=1)
        for wrapper in ["w:ins", "w:del", "w:moveTo", "w:fldSimple", "m:oMath"]:
            p = doc.add_paragraph("文献")
            el = OxmlElement(wrapper)
            p._p.append(el)
            el.append(add_superscript(p)._r)
        # 修订范围可以与段落平级，必须连同范围内的普通段落一起跳过。
        for tag in ("moveFrom", "moveTo"):
            start = OxmlElement(f"w:{tag}RangeStart")
            end = OxmlElement(f"w:{tag}RangeEnd")
            for marker in (start, end):
                marker.set(qn("w:id"), "5")
            p = doc.add_paragraph("文献")
            add_superscript(p)
            p._p.addprevious(start)
            p._p.addnext(end)
        p = doc.add_paragraph()
        field(p, "begin")
        instruction(p, " ADDIN ZOTERO_ITEM CSL_CITATION ")
        field(p, "separate")
        add_superscript(doc.add_paragraph("文献"))
        field(doc.add_paragraph(), "end")
        _, changes = patch_body(doc, circled_dash_width=True)
        self.assertFalse(changes)

    def test_seq_caption_protects_field_codes_and_result(self):
        doc = Document()
        doc.add_heading("第1章  样例", level=1)
        p = doc.add_paragraph("图 ")
        field(p, "begin")
        instruction(p, " SEQ 图 ")
        field(p, "separate")
        p.add_run("1")
        field(p, "end")
        p.add_run("-1  示例")
        tree, changes = patch_body(doc)
        self.assertEqual([c["rule"] for c in changes], ["REPAIR-CAPTION-FORMAT"])
        runs = tree.find(qn("w:body")).findall(qn("w:p"))[1].findall(qn("w:r"))
        self.assertTrue(all(r.find(qn("w:rPr")) is None for r in runs[1:-1]))

    def test_long_table_policy_does_not_promote_layout_or_front_matter(self):
        doc = Document()
        doc.add_paragraph("表1-1  封面")
        doc.add_table(16, 2)
        doc.add_paragraph("第1章  引言")
        doc.add_table(16, 2)
        doc.add_paragraph("表1-1  合并表头")
        tbl = doc.add_table(16, 2)
        tbl.cell(0, 0).merge(tbl.cell(0, 1))
        _, changes = patch_body(doc, repeat_long_headers=True)
        self.assertFalse(changes)
