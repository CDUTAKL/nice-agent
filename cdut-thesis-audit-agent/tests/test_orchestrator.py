from __future__ import annotations

import importlib.util
import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "orchestrate.py"


def discover_test_engine() -> Path:
    candidates = [
        ROOT.parent / "cdut-professional-master-thesis-format",
        Path.home()
        / ".codex"
        / "skills"
        / "cdut-professional-master-thesis-format",
    ]
    for candidate in candidates:
        if (
            candidate / "tests" / "generate_regression_fixtures.py"
        ).is_file():
            return candidate
    raise FileNotFoundError("CDUT thesis format test engine not found")


ENGINE = discover_test_engine()
SPEC = importlib.util.spec_from_file_location("cdut_orchestrator", SCRIPT)
assert SPEC and SPEC.loader
ORCHESTRATOR = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(ORCHESTRATOR)


class OrchestratorTests(unittest.TestCase):
    def make_fixture(self, temp: Path) -> Path:
        subprocess.run(
            [
                sys.executable,
                str(ENGINE / "tests" / "generate_regression_fixtures.py"),
                "--outdir",
                str(temp),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        return temp / "synthetic_full_closure.docx"

    def run_cli(
        self, mode: str, source: Path, output: Path, *extra: str
    ) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [
                sys.executable,
                str(SCRIPT),
                mode,
                str(source),
                "--output-dir",
                str(output),
                "--engine-root",
                str(ENGINE),
                *extra,
            ],
            capture_output=True,
            text=True,
        )

    def test_audit_separates_execution_from_release_gate(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            output = temp / "run"
            result = self.run_cli(
                "audit", source, output, "--metadata", "offline"
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            manifest = json.loads(
                (output / "run-manifest.json").read_text(encoding="utf-8")
            )
            self.assertEqual(manifest["execution_status"], "completed")
            self.assertEqual(
                manifest["release_gate"]["status"], "release_blocked"
            )
            self.assertIn(
                "blocker_findings_present",
                manifest["release_gate"]["reasons"],
            )
            self.assertTrue(manifest["source_unchanged"])
            self.assertEqual(manifest["preflight"]["status"], "passed")
            self.assertTrue(
                Path(manifest["artifacts"]["metadata_report"]).is_file()
            )

    def test_repair_is_denied_without_gate(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            result = self.run_cli("repair", source, temp / "run")
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("--authorize-repair", result.stderr)
            self.assertFalse((temp / "run" / "run-manifest.json").exists())

    def test_online_metadata_is_denied_without_gate(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            result = self.run_cli(
                "audit", source, temp / "run", "--metadata", "online"
            )
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("--authorize-online-metadata", result.stderr)

    def test_repair_success_creates_diff_and_preserves_counts(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            output = temp / "run"
            result = self.run_cli(
                "repair", source, output, "--authorize-repair"
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            manifest = json.loads(
                (output / "run-manifest.json").read_text(encoding="utf-8")
            )
            comparison = json.loads(
                Path(manifest["artifacts"]["repair_audit_diff"]).read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(comparison["status"], "no_regression")
            self.assertFalse(
                any(
                    item["unexpected_decrease"]
                    for item in comparison["invariants"].values()
                )
            )
            self.assertTrue(manifest["source_unchanged"])

    def test_resume_reuses_matching_completed_stage(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            output = temp / "run"
            first = self.run_cli("audit", source, output)
            self.assertEqual(first.returncode, 0, first.stderr)
            second = self.run_cli("audit", source, output, "--resume")
            self.assertEqual(second.returncode, 0, second.stderr)
            manifest = json.loads(
                (output / "run-manifest.json").read_text(encoding="utf-8")
            )
            self.assertEqual(manifest["stages"][-1]["status"], "reused")
            self.assertEqual(manifest["attempt"], 2)

    def test_resume_does_not_reuse_modified_artifact(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            output = temp / "run"
            first = self.run_cli("audit", source, output)
            self.assertEqual(first.returncode, 0, first.stderr)
            report = next((output / "audit-source").glob("*_audit.md"))
            report.write_text("modified", encoding="utf-8")
            second = self.run_cli("audit", source, output, "--resume")
            self.assertEqual(second.returncode, 0, second.stderr)
            manifest = json.loads(
                (output / "run-manifest.json").read_text(encoding="utf-8")
            )
            self.assertEqual(manifest["stages"][-1]["status"], "completed")

    def test_resume_rejects_changed_source(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            output = temp / "run"
            first = self.run_cli("audit", source, output)
            self.assertEqual(first.returncode, 0, first.stderr)
            with source.open("ab") as stream:
                stream.write(b"changed")
            second = self.run_cli("audit", source, output, "--resume")
            self.assertNotEqual(second.returncode, 0)
            self.assertIn("source hash differs", second.stderr)

    def test_preflight_reports_missing_engine_dependencies(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            source = self.make_fixture(temp)
            fake_engine = temp / "engine"
            fake_engine.mkdir()
            report = ORCHESTRATOR.dependency_preflight(
                fake_engine, temp / "out", "audit", source, None
            )
            self.assertEqual(report["status"], "failed")
            self.assertIn(
                "engine_script:audit_docx.py", report["failed_required"]
            )

    def test_stage_detects_missing_output(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            manifest = {"stages": [], "attempt": 1}
            manifest_path = temp / "manifest.json"
            with self.assertRaises(RuntimeError):
                ORCHESTRATOR.run_stage(
                    manifest,
                    manifest_path,
                    "missing-output",
                    [sys.executable, "-c", "print('ok')"],
                    [temp / "not-created.txt"],
                    inputs=[],
                    engine_fingerprint="engine",
                    resume=False,
                    rerun_stages=set(),
                )
            self.assertEqual(manifest["stages"][-1]["status"], "failed")
            self.assertTrue(
                manifest["stages"][-1]["tries"][-1]["missing_outputs"]
            )

    def test_word_stage_timeout_is_recorded(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            manifest = {"stages": [], "attempt": 1}
            with self.assertRaises(RuntimeError):
                ORCHESTRATOR.run_stage(
                    manifest,
                    temp / "manifest.json",
                    "word-finalize",
                    [
                        sys.executable,
                        "-c",
                        "import time; time.sleep(2)",
                    ],
                    [],
                    inputs=[],
                    engine_fingerprint="engine",
                    resume=False,
                    rerun_stages=set(),
                    timeout_seconds=0.1,
                )
            self.assertTrue(
                manifest["stages"][-1]["tries"][-1]["timed_out"]
            )

    def test_release_gate_requires_visual_confirmation(self) -> None:
        clean_report = {
            "summary": {
                "findings_by_severity": {
                    "blocker": 0,
                    "major": 0,
                    "minor": 0,
                    "advisory": 0,
                }
            }
        }
        pending = ORCHESTRATOR.evaluate_release_gate(
            clean_report,
            visual_report={"summary": {"review": 0}},
            visual_confirmation={"valid": False},
            require_visual=True,
        )
        self.assertEqual(pending["status"], "review_required")
        confirmed = ORCHESTRATOR.evaluate_release_gate(
            clean_report,
            visual_report={"summary": {"review": 0}},
            visual_confirmation={"valid": True},
            require_visual=True,
        )
        self.assertEqual(confirmed["status"], "release_ready")

    def test_visual_hard_defect_blocks_even_after_manual_confirmation(self) -> None:
        clean_report = {
            "summary": {
                "findings_by_severity": {
                    "blocker": 0,
                    "major": 0,
                    "minor": 0,
                    "advisory": 0,
                }
            }
        }
        gate = ORCHESTRATOR.evaluate_release_gate(
            clean_report,
            visual_report={
                "summary": {
                    "review": 1,
                    "flag_counts": {"broken_field_text": 1},
                }
            },
            visual_confirmation={"valid": True},
            require_visual=True,
        )
        self.assertEqual(gate["status"], "release_blocked")
        self.assertIn("visual_blocking_defect", gate["reasons"])

    def test_manifest_integrity_rejects_manual_tampering(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            path = Path(temp_name) / "manifest.json"
            payload = {"schema_version": "test", "stages": []}
            ORCHESTRATOR.write_manifest(path, payload)
            loaded = ORCHESTRATOR.load_manifest(path)
            self.assertEqual(loaded["schema_version"], "test")
            loaded["schema_version"] = "tampered"
            path.write_text(json.dumps(loaded), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "integrity"):
                ORCHESTRATOR.load_manifest(path)

    def test_utf8_content_check_flags_mojibake(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            clean = temp / "clean.md"
            damaged = temp / "damaged.md"
            clean.write_text("①–③ 引用源未找到", encoding="utf-8")
            damaged.write_text("鈥 damaged", encoding="utf-8")
            self.assertTrue(ORCHESTRATOR.utf8_content_check([clean])["ok"])
            self.assertFalse(ORCHESTRATOR.utf8_content_check([damaged])["ok"])

    def test_visual_review_is_bound_to_pdf_and_every_page(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            pdf = temp / "paper.pdf"
            pdf.write_bytes(b"%PDF-test")
            pdf_hash = hashlib.sha256(pdf.read_bytes()).hexdigest()
            report = {
                "pdf_sha256": pdf_hash,
                "pages": [
                    {"page": 1, "image_sha256": "image-1"},
                    {"page": 2, "image_sha256": "image-2"},
                ],
            }
            review = {
                "pdf_sha256": pdf_hash,
                "reviewer": "reviewer",
                "reviewed_at": "2026-07-30T12:00:00+08:00",
                "overall_status": "pass",
                "pages": [
                    {
                        "page": 1,
                        "image_sha256": "image-1",
                        "status": "pass",
                    },
                    {
                        "page": 2,
                        "image_sha256": "image-2",
                        "status": "intentional_blank",
                    },
                ],
            }
            path = temp / "review.json"
            path.write_text(json.dumps(review), encoding="utf-8")
            validation = ORCHESTRATOR.validate_visual_review(report, path, pdf)
            self.assertTrue(validation["valid"], validation["reasons"])
            review["pdf_sha256"] = "stale"
            path.write_text(json.dumps(review), encoding="utf-8")
            stale = ORCHESTRATOR.validate_visual_review(report, path, pdf)
            self.assertFalse(stale["valid"])
            self.assertIn("manual_review_pdf_hash_mismatch", stale["reasons"])

    def test_audit_diff_blocks_structural_decrease(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            temp = Path(temp_name)
            base_stats = {
                "citation_reference": {
                    "citations": [{"x": 1}],
                    "references": [{"x": 1}],
                    "field_details": {"fields": [{"x": 1}]},
                },
                "cross_references": {
                    "targets_by_kind": {"图": 1, "表": 1, "公式": 1},
                    "word_fields": {"bookmarks": 1, "ref_fields": 1},
                },
                "formulas": [{"x": 1}],
                "tables": 1,
                "inline_shapes": 1,
            }
            before = {
                "summary": {"findings_by_severity": {}},
                "findings": [],
                "stats": base_stats,
            }
            after = json.loads(json.dumps(before))
            after["stats"]["citation_reference"]["references"] = []
            before_path = temp / "before.json"
            after_path = temp / "after.json"
            before_path.write_text(json.dumps(before), encoding="utf-8")
            after_path.write_text(json.dumps(after), encoding="utf-8")
            comparison = ORCHESTRATOR.compare_audits(
                before_path, after_path, temp / "diff.json"
            )
            self.assertEqual(comparison["status"], "regression_detected")
            self.assertIn("references", comparison["regressions"])


if __name__ == "__main__":
    unittest.main()
