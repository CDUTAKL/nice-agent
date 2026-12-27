from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from docx import Document


ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

from citation_audit import expand_circled_cluster, expand_numeric_cluster
from field_parser import parse_fields
from safe_repair import CIRCLED_ASCII_RANGE_RE
from visual_qa import page_review


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


def generate_fixtures(temp: Path) -> None:
    subprocess.run(
        [
            sys.executable,
            str(ROOT / "tests" / "generate_regression_fixtures.py"),
            "--outdir",
            str(temp),
        ],
        check=True,
    )


def audit_fixture(fixture: Path, out: Path) -> dict:
    subprocess.run(
        [
            sys.executable,
            str(SCRIPTS / "audit_docx.py"),
            str(fixture),
            "--output-dir",
            str(out),
            "--fail-on",
            "none",
        ],
        check=True,
    )
    report_path = next(out.glob("*_audit.json"))
    return json.loads(report_path.read_text(encoding="utf-8"))


def finding_codes(report: dict) -> list[str]:
    return [item["code"] for item in report["findings"]]


class SkillDocumentRegressionTests(unittest.TestCase):
    def test_utf8_and_cross_run_rule_are_current(self) -> None:
        text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        interface = (ROOT / "agents" / "openai.yaml").read_text(encoding="utf-8")
        for mojibake in ("鈥", "鈹", "锟", "\ufffd"):
            self.assertNotIn(mojibake, text)
            self.assertNotIn(mojibake, interface)
        self.assertIn("成都理工大学专业硕士论文格式", interface)
        self.assertIn("same-run and adjacent cross-run ranges", text)
        self.assertNotIn(
            "only when both endpoints are circled numerals in the same superscript run",
            text,
        )

    def test_fixture_provenance_is_explicit(self) -> None:
        manifest = json.loads(
            (ROOT / "tests" / "fixture_manifest.json").read_text(encoding="utf-8")
        )
        self.assertFalse(manifest["privacy"]["contains_real_thesis_text"])
        self.assertEqual(
            manifest["privacy"]["source_scan"][
                "documents_with_zotero_endnote_or_mendeley_fields"
            ],
            0,
        )

    def test_all_generated_docx_packages_open(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            fixtures = sorted(temp.glob("synthetic_*.docx"))
            self.assertGreaterEqual(len(fixtures), 10)
            for fixture in fixtures:
                with zipfile.ZipFile(fixture) as archive:
                    self.assertIsNone(archive.testzip(), fixture.name)
                Document(fixture)


class VisualQARegressionTests(unittest.TestCase):
    class FakePage:
        width = 595
        height = 842
        images = []
        chars = [
            {"x0": 10, "x1": 20, "top": 10, "bottom": 20}
        ]

        def extract_text(self):
            return "续上表，公式编号（2-3）"

    def test_continuation_and_equation_pages_become_focus_pages(self) -> None:
        review = page_review(self.FakePage(), 4)
        self.assertIn("continuation_table", review["focus_reasons"])
        self.assertIn("equation_number", review["focus_reasons"])


class CitationParserTests(unittest.TestCase):
    def test_numeric_combinations(self) -> None:
        rules = {"max_reference_number": 999, "max_range_span": 100}
        self.assertEqual(expand_numeric_cluster("1-3", rules), ([1, 2, 3], []))
        self.assertEqual(expand_numeric_cluster("1,3,5", rules), ([1, 3, 5], []))
        self.assertEqual(expand_numeric_cluster("１－３，５", rules), ([1, 2, 3, 5], []))
        self.assertEqual(expand_circled_cluster("\u2460-\u2462"), ([1, 2, 3], []))
        self.assertEqual(
            expand_circled_cluster("\u3251,\u3253"), ([21, 23], [])
        )
        self.assertEqual(
            CIRCLED_ASCII_RANGE_RE.sub(r"\1–\2", "\u2460-\u2462"),
            "\u2460–\u2462",
        )


class FullFixtureTests(unittest.TestCase):
    def test_fields_and_closure(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            fixture = temp / "synthetic_full_closure.docx"
            fields = parse_fields(fixture)
            self.assertEqual(fields["field_counts"]["zotero_citation"], 1)
            self.assertEqual(fields["field_counts"]["endnote_citation"], 1)
            self.assertFalse(fields["unparsed_citation_fields"])

            out = temp / "audit"
            report = audit_fixture(fixture, out)
            citation = report["stats"]["citation_reference"]
            self.assertEqual(
                citation["mapping"]["missing_numeric_references"], []
            )
            crossrefs = report["stats"]["cross_references"]
            self.assertEqual(crossrefs["closure"]["missing_targets"], 0)
            self.assertEqual(crossrefs["closure"]["duplicate_targets"], 0)


class CitationRepairRegressionTests(unittest.TestCase):
    def test_same_and_cross_run_ranges_are_repaired(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            source = temp / "synthetic_citation_runs.docx"
            # 片段单独交给修复器时缺少正文锚点，不能排除封面或声明。
            # 先明确它位于第一章内，再分别验证默认保护和显式启用的效果。
            doc = Document(source)
            doc.add_heading("第1章  合成测试", level=1)
            doc._element.body.insert(0, doc.paragraphs[-1]._p)
            doc.save(source)
            subprocess.run(
                [sys.executable, str(SCRIPTS / "safe_repair.py"), str(source),
                 "--output", str(temp / "default.docx"),
                 "--report", str(temp / "default.json")],
                check=True,
            )
            default = json.loads((temp / "default.json").read_text(encoding="utf-8"))
            self.assertEqual(default["changes"], [])
            with zipfile.ZipFile(source) as before, zipfile.ZipFile(temp / "default.docx") as after:
                self.assertEqual(before.read("word/document.xml"), after.read("word/document.xml"))
            repaired = temp / "repaired.docx"
            log = temp / "repair.json"
            subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS / "safe_repair.py"),
                    str(source),
                    "--output",
                    str(repaired),
                    "--report",
                    str(log),
                    "--circled-dash-width",
                ],
                check=True,
            )
            payload = json.loads(log.read_text(encoding="utf-8"))
            dash_changes = [
                item
                for item in payload["changes"]
                if item["rule"] == "REPAIR-CIRCLED-CITATION-RANGE-DASH"
            ]
            self.assertEqual(len(dash_changes), 2)
            with zipfile.ZipFile(repaired) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
            text = "".join(root.xpath(".//w:body//w:t/text()", namespaces=NS))
            self.assertIn("①–③", text)
            self.assertIn("④–⑥", text)
            dash_runs = root.xpath(
                ".//w:r[w:t='–' and w:rPr/w:vertAlign[@w:val='superscript']]",
                namespaces=NS,
            )
            self.assertEqual(len(dash_runs), 3)
            self.assertTrue(
                all(
                    run.xpath("./w:rPr/w:w[@w:val='50']", namespaces=NS)
                    for run in dash_runs
                )
            )


class TableRegressionTests(unittest.TestCase):
    def test_missing_and_valid_continuation_labels(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            missing = audit_fixture(
                temp / "synthetic_table_missing_continuation.docx",
                temp / "missing-audit",
            )
            valid = audit_fixture(
                temp / "synthetic_table_valid_continuation.docx",
                temp / "valid-audit",
            )
            self.assertIn("TABLE-CONTINUATION-LABEL", finding_codes(missing))
            self.assertNotIn("TABLE-CONTINUATION-LABEL", finding_codes(valid))
            self.assertNotIn("TABLE-CONTINUATION-COLUMNS", finding_codes(valid))
            self.assertNotIn("TABLE-CONTINUATION-HEADER", finding_codes(valid))

    def test_continuation_column_and_header_mismatches(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            report = audit_fixture(
                temp / "synthetic_table_continuation_mismatch.docx",
                temp / "mismatch-audit",
            )
            codes = finding_codes(report)
            self.assertIn("TABLE-CONTINUATION-COLUMNS", codes)
            self.assertIn("TABLE-CONTINUATION-HEADER", codes)

    def test_long_table_repair_repeats_header(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            source = temp / "synthetic_long_table.docx"
            # 片段单独交给修复器时缺少正文锚点，不能排除封面或声明。
            # 先明确它位于第一章内，再分别验证默认保护和显式启用的效果。
            doc = Document(source)
            doc.add_heading("第1章  合成测试", level=1)
            doc._element.body.insert(0, doc.paragraphs[-1]._p)
            doc.save(source)
            subprocess.run(
                [sys.executable, str(SCRIPTS / "safe_repair.py"), str(source),
                 "--output", str(temp / "default.docx"),
                 "--report", str(temp / "default.json")],
                check=True,
            )
            default = json.loads((temp / "default.json").read_text(encoding="utf-8"))
            self.assertEqual(default["changes"], [])
            with zipfile.ZipFile(source) as before, zipfile.ZipFile(temp / "default.docx") as after:
                self.assertEqual(before.read("word/document.xml"), after.read("word/document.xml"))
            repaired = temp / "long-table-repaired.docx"
            log = temp / "long-table-repair.json"
            subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS / "safe_repair.py"),
                    str(source),
                    "--output",
                    str(repaired),
                    "--report",
                    str(log),
                    "--repeat-long-headers",
                ],
                check=True,
            )
            payload = json.loads(log.read_text(encoding="utf-8"))
            self.assertTrue(
                any(
                    item["rule"] == "REPAIR-TABLE-REPEAT-HEADER"
                    for item in payload["changes"]
                )
            )
            with zipfile.ZipFile(repaired) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
            self.assertEqual(
                len(
                    root.xpath(
                        ".//w:tbl[1]/w:tr[1]/w:trPr/w:tblHeader",
                        namespaces=NS,
                    )
                ),
                1,
            )


class FormulaRegressionTests(unittest.TestCase):
    def test_omml_embedded_object_and_missing_number(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            report = audit_fixture(
                temp / "synthetic_formulas.docx", temp / "formula-audit"
            )
            formula_types = {
                item["type"] for item in report["stats"]["formulas"]
            }
            self.assertIn("omml", formula_types)
            self.assertIn("embedded_object", formula_types)
            self.assertIn("FORMULA-NUMBER", finding_codes(report))
            package = report["stats"]["package"]
            self.assertGreaterEqual(package["omml_math"], 1)
            self.assertGreaterEqual(package["ole_objects"], 1)

    def test_duplicate_and_skipped_numbers(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            report = audit_fixture(
                temp / "synthetic_formula_numbering_errors.docx",
                temp / "formula-numbering-audit",
            )
            codes = finding_codes(report)
            self.assertIn("FORMULA-NUMBER-DUPLICATE", codes)
            self.assertIn("FORMULA-NUMBER-SEQUENCE", codes)


class CitationLocationRegressionTests(unittest.TestCase):
    def test_figure_table_caption_and_footnote_sources(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            report = audit_fixture(
                temp / "synthetic_citation_locations.docx",
                temp / "citation-location-audit",
            )
            citation = report["stats"]["citation_reference"]
            counts = citation["citation_counts_by_source"]
            self.assertEqual(counts["figure_caption"], 1)
            self.assertEqual(counts["table_caption"], 1)
            self.assertEqual(counts["footnote"], 1)
            self.assertEqual(
                citation["mapping"]["missing_numeric_references"], []
            )
            self.assertEqual(
                citation["mapping"]["unused_numeric_references"], []
            )
            self.assertEqual(report["stats"]["package"]["footnotes"], 1)


class FieldParserRegressionTests(unittest.TestCase):
    def test_zotero_endnote_word_and_malformed_fields(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            generate_fixtures(temp)
            parsed = parse_fields(temp / "synthetic_field_variants.docx")
            self.assertEqual(parsed["field_counts"]["zotero_citation"], 2)
            self.assertEqual(parsed["field_counts"]["endnote_citation"], 1)
            self.assertEqual(parsed["field_counts"]["word_citation"], 1)
            zotero = next(
                item
                for item in parsed["fields"]
                if item["manager"] == "zotero"
                and item["parse_status"] == "parsed"
            )
            self.assertEqual(zotero["item_ids"], ["101", "102"])
            self.assertIn("tester2025", zotero["citation_keys"])
            self.assertEqual(zotero["result_text"], "[1,2]")
            endnote = next(
                item
                for item in parsed["fields"]
                if item["manager"] == "endnote"
            )
            self.assertIn("Tester, A.", endnote["authors"])
            self.assertEqual(endnote["result_text"], "[3]")
            self.assertEqual(len(parsed["unparsed_citation_fields"]), 1)


if __name__ == "__main__":
    unittest.main()
