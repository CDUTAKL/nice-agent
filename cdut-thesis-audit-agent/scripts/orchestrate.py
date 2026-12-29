#!/usr/bin/env python3
"""Run a resumable, release-gated CDUT thesis delivery state machine."""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


ENGINE_NAME = "cdut-professional-master-thesis-format"
REQUIRED_ENGINE_SCRIPTS = (
    "audit_docx.py",
    "safe_repair.py",
    "metadata_verify.py",
    "finalize_with_word.ps1",
    "visual_qa.py",
)
PAIRED_AUDIT_SCRIPTS = (
    "numeric_content.py",
    "printed_pages.py",
    "render_probe.py",
    "audit_evidence.py",
)
SEVERITIES = ("blocker", "major", "minor", "advisory")
MIN_FREE_BYTES = 500 * 1024 * 1024
SUSPICIOUS_TEXT_MARKERS = ("�", "鈥", "銆", "锟斤拷")
ACCEPTED_PAGE_REVIEW_STATUSES = {
    "pass",
    "intentional_blank",
    "issue",
    "not_applicable",
}


def now() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def digest(path: Path) -> str:
    value = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            value.update(chunk)
    return value.hexdigest()


def path_fingerprint(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {"path": str(path.resolve()), "exists": False}
    if path.is_file():
        return {
            "path": str(path.resolve()),
            "exists": True,
            "kind": "file",
            "size": path.stat().st_size,
            "sha256": digest(path),
        }
    files = sorted(item for item in path.rglob("*") if item.is_file())
    aggregate = hashlib.sha256()
    total = 0
    for item in files:
        relative = item.relative_to(path).as_posix()
        item_hash = digest(item)
        size = item.stat().st_size
        total += size
        aggregate.update(relative.encode("utf-8"))
        aggregate.update(item_hash.encode("ascii"))
    return {
        "path": str(path.resolve()),
        "exists": True,
        "kind": "directory",
        "files": len(files),
        "size": total,
        "sha256": aggregate.hexdigest(),
    }


def command_fingerprint(
    command: list[str], inputs: list[Path], engine_fingerprint: str
) -> str:
    payload = {
        "command": command,
        "inputs": [path_fingerprint(path) for path in inputs],
        "engine": engine_fingerprint,
    }
    return hashlib.sha256(
        json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
    ).hexdigest()


def discover_engine(explicit: Path | None) -> Path:
    candidates: list[Path] = []
    if explicit:
        candidates.append(explicit)
    codex_home = os.environ.get("CODEX_HOME")
    if codex_home:
        candidates.append(Path(codex_home) / "skills" / ENGINE_NAME)
    candidates.append(Path.home() / ".codex" / "skills" / ENGINE_NAME)
    for candidate in candidates:
        if (candidate / "scripts" / "audit_docx.py").is_file():
            return candidate.resolve()
    raise FileNotFoundError(
        f"Cannot locate {ENGINE_NAME}; pass --engine-root explicitly."
    )


def engine_release_fingerprint(engine: Path) -> str:
    files = [
        engine / "SKILL.md",
        engine / "references" / "audit-rules.json",
        engine / "references" / "citation-rules.json",
        *(engine / "scripts" / name for name in REQUIRED_ENGINE_SCRIPTS),
    ]
    value = hashlib.sha256()
    for path in files:
        value.update(str(path.relative_to(engine)).encode("utf-8"))
        value.update(digest(path).encode("ascii") if path.is_file() else b"missing")
    return value.hexdigest()


def manifest_integrity(payload: dict[str, Any]) -> str:
    unsigned = dict(payload)
    unsigned.pop("manifest_integrity_sha256", None)
    return hashlib.sha256(
        json.dumps(
            unsigned, ensure_ascii=False, sort_keys=True, separators=(",", ":")
        ).encode("utf-8")
    ).hexdigest()


def write_manifest(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload["manifest_integrity_sha256"] = manifest_integrity(payload)
    temporary = path.with_suffix(".json.tmp")
    temporary.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    temporary.replace(path)


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def load_manifest(path: Path) -> dict[str, Any]:
    payload = load_json(path)
    recorded = payload.get("manifest_integrity_sha256")
    if not recorded or recorded != manifest_integrity(payload):
        raise ValueError("manifest integrity check failed")
    return payload


def utf8_content_check(paths: list[Path]) -> dict[str, Any]:
    failures: list[dict[str, Any]] = []
    checked = 0
    for path in paths:
        if not path.is_file():
            continue
        checked += 1
        try:
            text = path.read_text(encoding="utf-8")
        except UnicodeDecodeError as exc:
            failures.append({"path": str(path), "reason": f"invalid_utf8:{exc}"})
            continue
        markers = [marker for marker in SUSPICIOUS_TEXT_MARKERS if marker in text]
        if markers:
            failures.append(
                {"path": str(path), "reason": "suspicious_mojibake", "markers": markers}
            )
        if path.suffix.casefold() == ".json":
            try:
                json.loads(text)
            except json.JSONDecodeError as exc:
                failures.append({"path": str(path), "reason": f"invalid_json:{exc}"})
    return {"ok": not failures, "checked": checked, "failures": failures}


def powershell_executable() -> str | None:
    return shutil.which("powershell.exe") or shutil.which("powershell")


def word_process_ids() -> list[int]:
    powershell = powershell_executable()
    if not powershell:
        return []
    result = subprocess.run(
        [
            powershell,
            "-NoProfile",
            "-Command",
            "Get-Process WINWORD -ErrorAction SilentlyContinue | "
            "Select-Object -ExpandProperty Id",
        ],
        text=True,
        capture_output=True,
    )
    output: list[int] = []
    for line in result.stdout.splitlines():
        try:
            output.append(int(line.strip()))
        except ValueError:
            continue
    return sorted(output)


def word_com_available() -> bool:
    powershell = powershell_executable()
    if not powershell:
        return False
    result = subprocess.run(
        [
            powershell,
            "-NoProfile",
            "-Command",
            "$t=[type]::GetTypeFromProgID('Word.Application'); "
            "if ($null -eq $t) { exit 2 }",
        ],
        capture_output=True,
        text=True,
    )
    return result.returncode == 0


def dependency_preflight(
    engine: Path, output: Path, mode: str, source: Path, pdf: Path | None,
    *, same_document: bool = False,
) -> dict[str, Any]:
    checks: list[dict[str, Any]] = []

    def add(name: str, ok: bool, detail: Any, required: bool = True) -> None:
        checks.append(
            {"name": name, "ok": ok, "required": required, "detail": detail}
        )

    add(
        "python_version",
        sys.version_info >= (3, 10),
        sys.version.split()[0],
    )
    required_modules = {"docx", "lxml"}
    if mode in {"verify", "full"}:
        required_modules.update({"pdfplumber", "PIL"})
    if same_document:
        required_modules.update({"pymupdf", "pdfplumber"})
    for module in sorted(required_modules):
        add(
            f"python_module:{module}",
            importlib.util.find_spec(module) is not None,
            "available" if importlib.util.find_spec(module) else "missing",
        )
    add("source_docx", source.is_file(), str(source))
    if mode == "verify":
        add("input_pdf", bool(pdf and pdf.is_file()), str(pdf) if pdf else None)
    scripts = REQUIRED_ENGINE_SCRIPTS + (PAIRED_AUDIT_SCRIPTS if same_document else ())
    for name in scripts:
        add(
            f"engine_script:{name}",
            (engine / "scripts" / name).is_file(),
            str(engine / "scripts" / name),
        )
    engine_skill = engine / "SKILL.md"
    add("engine_skill", engine_skill.is_file(), str(engine_skill))
    content_paths = [
        engine_skill,
        engine / "references" / "audit-rules.json",
        engine / "references" / "citation-rules.json",
        *(engine / "references").glob("*.md"),
    ]
    content_check = utf8_content_check(content_paths)
    add("engine_utf8_content", content_check["ok"], content_check)
    engine_identity = {
        "skill_sha256": digest(engine_skill) if engine_skill.is_file() else None,
        "audit_rules_sha256": (
            digest(engine / "references" / "audit-rules.json")
            if (engine / "references" / "audit-rules.json").is_file()
            else None
        ),
        "citation_rules_sha256": (
            digest(engine / "references" / "citation-rules.json")
            if (engine / "references" / "citation-rules.json").is_file()
            else None
        ),
    }
    output.mkdir(parents=True, exist_ok=True)
    writable = False
    try:
        with tempfile.NamedTemporaryFile(dir=output, prefix=".write-test-", delete=True):
            writable = True
    except OSError:
        writable = False
    add("output_writable", writable, str(output))
    disk = shutil.disk_usage(output)
    add(
        "free_disk_space",
        disk.free >= MIN_FREE_BYTES,
        {"free_bytes": disk.free, "minimum_bytes": MIN_FREE_BYTES},
    )
    if mode in {"finalize", "full"}:
        powershell = powershell_executable()
        add("powershell", powershell is not None, powershell)
        add("microsoft_word_com", word_com_available(), "Word.Application")
        existing = word_process_ids()
        add(
            "word_not_already_running",
            not existing,
            {"existing_winword_pids": existing},
            required=False,
        )
    failed_required = [
        item["name"] for item in checks if item["required"] and not item["ok"]
    ]
    return {
        "status": "passed" if not failed_required else "failed",
        "checks": checks,
        "failed_required": failed_required,
        "engine_identity": engine_identity,
    }


def latest_audit_json(directory: Path) -> Path:
    reports = sorted(directory.glob("*_audit.json"))
    if not reports:
        raise FileNotFoundError(f"No audit JSON found in {directory}")
    return reports[-1]


def severity_counts(report: dict[str, Any]) -> dict[str, int]:
    raw = report.get("summary", {}).get("findings_by_severity", {})
    return {level: int(raw.get(level, 0)) for level in SEVERITIES}


def report_metrics(report: dict[str, Any]) -> dict[str, Any]:
    stats = report.get("stats", {})
    citation = stats.get("citation_reference", {})
    cross = stats.get("cross_references", {})
    fields = citation.get("field_details", {}).get("fields", [])
    targets = cross.get("targets_by_kind", {})
    package = stats.get("package", {})
    return {
        "severity": severity_counts(report),
        "citations": len(citation.get("citations", [])),
        "references": len(citation.get("references", [])),
        "figures": int(targets.get("图", 0)),
        "tables": int(targets.get("表", 0)),
        "equations": int(targets.get("公式", 0)),
        "formula_records": len(stats.get("formulas", [])),
        "word_tables": int(stats.get("tables", 0)),
        "inline_shapes": int(stats.get("inline_shapes", 0)),
        "bookmarks": int(cross.get("word_fields", {}).get("bookmarks", 0)),
        "ref_fields": int(cross.get("word_fields", {}).get("ref_fields", 0)),
        "all_fields": len(fields),
        "text_boxes": int(package.get("text_boxes", 0)),
        "floating_drawings": int(package.get("floating_drawings", 0)),
        "inline_drawings": int(package.get("inline_drawings", 0)),
        "omml_math": int(package.get("omml_math", 0)),
        "ole_objects": int(package.get("ole_objects", 0)),
        "footnotes": int(package.get("footnotes", 0)),
        "endnotes": int(package.get("endnotes", 0)),
        "header_parts": int(package.get("header_parts", 0)),
        "footer_parts": int(package.get("footer_parts", 0)),
    }


def finding_identity(item: dict[str, Any]) -> str:
    payload = {
        "code": item.get("code"),
        "severity": item.get("severity"),
        "location": item.get("location"),
        "message": item.get("message"),
    }
    return json.dumps(payload, ensure_ascii=False, sort_keys=True)


def compare_audits(
    before_path: Path, after_path: Path, output_path: Path
) -> dict[str, Any]:
    before = load_json(before_path)
    after = load_json(after_path)
    before_metrics = report_metrics(before)
    after_metrics = report_metrics(after)
    before_findings = Counter(
        finding_identity(item) for item in before.get("findings", [])
    )
    after_findings = Counter(
        finding_identity(item) for item in after.get("findings", [])
    )
    new_findings = sorted((after_findings - before_findings).elements())
    resolved_findings = sorted((before_findings - after_findings).elements())
    invariants = {}
    for key in (
        "citations",
        "references",
        "figures",
        "tables",
        "equations",
        "formula_records",
        "word_tables",
        "inline_shapes",
        "bookmarks",
        "ref_fields",
        "all_fields",
        "text_boxes",
        "floating_drawings",
        "inline_drawings",
        "omml_math",
        "ole_objects",
        "footnotes",
        "endnotes",
        "header_parts",
        "footer_parts",
    ):
        before_value = before_metrics[key]
        after_value = after_metrics[key]
        invariants[key] = {
            "before": before_value,
            "after": after_value,
            "delta": after_value - before_value,
            "unexpected_decrease": after_value < before_value,
        }
    severity_delta = {
        level: after_metrics["severity"][level] - before_metrics["severity"][level]
        for level in SEVERITIES
    }
    regressions = [
        key for key, item in invariants.items() if item["unexpected_decrease"]
    ]
    if severity_delta["blocker"] > 0:
        regressions.append("blocker_increased")
    if severity_delta["major"] > 0:
        regressions.append("major_increased")
    result = {
        "schema_version": "1.0",
        "before": str(before_path.resolve()),
        "after": str(after_path.resolve()),
        "severity_before": before_metrics["severity"],
        "severity_after": after_metrics["severity"],
        "severity_delta": severity_delta,
        "new_findings": [json.loads(value) for value in new_findings],
        "resolved_findings": [json.loads(value) for value in resolved_findings],
        "invariants": invariants,
        "regressions": sorted(set(regressions)),
        "status": "regression_detected" if regressions else "no_regression",
    }
    output_path.write_text(
        json.dumps(result, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return result


def pdf_page_count(path: Path) -> int:
    import pdfplumber

    with pdfplumber.open(path) as pdf:
        return len(pdf.pages)


def compare_page_counts(
    baseline_pdf: Path | None, final_pdf: Path | None, tolerance: int
) -> dict[str, Any]:
    if baseline_pdf is None or final_pdf is None:
        return {"status": "unavailable"}
    before = pdf_page_count(baseline_pdf)
    after = pdf_page_count(final_pdf)
    delta = after - before
    return {
        "status": "review_required" if abs(delta) > tolerance else "within_tolerance",
        "baseline_pdf": str(baseline_pdf.resolve()),
        "final_pdf": str(final_pdf.resolve()),
        "before": before,
        "after": after,
        "delta": delta,
        "tolerance": tolerance,
    }


def build_artifact_inventory(
    artifacts: dict[str, Any], output_path: Path
) -> dict[str, Any]:
    entries = {}
    for name, raw_path in sorted(artifacts.items()):
        path = Path(raw_path)
        entries[name] = path_fingerprint(path)
    payload = {
        "schema_version": "1.0",
        "generated_at": now(),
        "artifacts": entries,
    }
    payload["inventory_sha256"] = hashlib.sha256(
        json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
    ).hexdigest()
    output_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return payload


def validate_visual_review(
    visual_report: dict[str, Any] | None,
    review_path: Path | None,
    pdf: Path | None,
) -> dict[str, Any]:
    result: dict[str, Any] = {
        "status": "pending",
        "valid": False,
        "reasons": [],
        "review_file": str(review_path.resolve()) if review_path else None,
    }
    if visual_report is None or pdf is None:
        result["reasons"].append("visual_report_or_pdf_missing")
        return result
    if review_path is None or not review_path.is_file():
        result["reasons"].append("manual_review_file_missing")
        return result
    try:
        review = load_json(review_path)
    except (OSError, json.JSONDecodeError) as exc:
        result["reasons"].append(f"manual_review_file_invalid:{exc}")
        return result
    current_pdf_hash = digest(pdf)
    result["pdf_sha256"] = current_pdf_hash
    if review.get("pdf_sha256") != current_pdf_hash:
        result["reasons"].append("manual_review_pdf_hash_mismatch")
    if visual_report.get("pdf_sha256") != current_pdf_hash:
        result["reasons"].append("visual_report_pdf_hash_mismatch")
    reviewer = str(review.get("reviewer", "")).strip()
    reviewed_at = str(review.get("reviewed_at", "")).strip()
    if not reviewer:
        result["reasons"].append("manual_review_reviewer_missing")
    if not reviewed_at:
        result["reasons"].append("manual_review_timestamp_missing")
    expected = {
        int(item["page"]): item.get("image_sha256")
        for item in visual_report.get("pages", [])
    }
    received: dict[int, dict[str, Any]] = {}
    for item in review.get("pages", []):
        try:
            number = int(item.get("page"))
        except (TypeError, ValueError):
            result["reasons"].append("manual_review_invalid_page_number")
            continue
        if number in received:
            result["reasons"].append(f"manual_review_duplicate_page:{number}")
        received[number] = item
    if set(received) != set(expected):
        result["reasons"].append("manual_review_page_set_mismatch")
    issue_pages: list[int] = []
    for number, image_hash in expected.items():
        item = received.get(number, {})
        status = item.get("status")
        if status not in ACCEPTED_PAGE_REVIEW_STATUSES:
            result["reasons"].append(f"manual_review_page_pending:{number}")
        if item.get("image_sha256") != image_hash:
            result["reasons"].append(f"manual_review_page_image_mismatch:{number}")
        if status == "issue":
            issue_pages.append(number)
    if review.get("overall_status") != "pass":
        result["reasons"].append("manual_review_overall_not_pass")
    if issue_pages:
        result["reasons"].append("manual_review_has_issue_pages")
    result["reviewer"] = reviewer or None
    result["reviewed_at"] = reviewed_at or None
    result["issue_pages"] = issue_pages
    result["valid"] = not result["reasons"]
    result["status"] = "confirmed" if result["valid"] else "pending"
    return result


def same_document_evidence(
    report: dict[str, Any], source: Path, current_pdf: Path, baseline_pdf: Path
) -> dict[str, Any]:
    """核对报告绑定的三份输入。只判断可提取的数值，不声称双端版式相同。"""
    source_hash, current_hash, ref_hash = map(digest, (source, current_pdf, baseline_pdf))
    result = dict(source_sha256=source_hash, pdf_sha256=current_hash,
                  reference_sha256=ref_hash, scope="numeric_content_from_pdf_text",
                  status="invalid_evidence", reasons=["missing_or_stale_evidence"])
    origin = report.get("source", {})
    flags = report.get("pagination_flags", {})
    if not isinstance(origin, dict) or not isinstance(flags, dict):
        return result
    content = flags.get("numeric_content")
    # 旧引擎、报告错配和不完整证据不得在数字缺位时被默认折算成零差异。
    if (origin.get("sha256_before") != source_hash or origin.get("sha256_after") != source_hash
            or origin.get("unchanged") is not True or flags.get("pdf_sha256") != current_hash
            or flags.get("reference_sha256") != ref_hash or not isinstance(content, dict)):
        return result
    if (any(type(content.get(k)) is not int or content[k] < 0
            for k in ("count", "current_count", "reference_count"))
            or any(not isinstance(content.get(k), list)
                   for k in ("changes", "reference_unreadable", "current_unreadable"))
            or any(not isinstance(content.get(k), str) or len(content[k]) != 64
                   or any(ch not in "0123456789abcdef" for ch in content[k])
                   for k in ("reference_digest", "current_digest"))
            or len(content["changes"]) != content["count"]
            or (content["count"] == 0 and (content["current_count"] != content["reference_count"]
                                         or content["current_digest"] != content["reference_digest"]))):
        return result
    reasons = []
    if content["reference_unreadable"] or content["current_unreadable"]:
        reasons.append("unreadable_pdf_text")
    if not content["reference_count"] or not content["current_count"]:
        reasons.append("no_numeric_tokens")
    if current_hash == ref_hash:
        reasons.append("identical_pdf_bytes")
    status = "review_required" if reasons else "matched"
    if content["count"]:
        status = "different"
        reasons.append("numeric_changes")
    school = report.get("stats", {}).get("school42", {})
    # 缺省的模板和字体证据留空。审计所在系统不能反推出该 PDF 来自哪个版本的 Word。
    result.update(status=status, reasons=reasons, count=content["count"],
                  template_applied=school.get("enabled") is True,
                  template_sha256=school.get("sha256"),
                  fonts=flags.get("render", {}).get("font_evidence"),
                  reference_unreadable=content["reference_unreadable"],
                  current_unreadable=content["current_unreadable"],
                  reference_count=content["reference_count"], current_count=content["current_count"],
                  first_change=content["changes"][0] if content["count"] else None,
                  evidence="pagination_flags.numeric_content")
    return result


def evaluate_release_gate(
    audit_report: dict[str, Any] | None,
    *,
    audit_diff: dict[str, Any] | None = None,
    visual_report: dict[str, Any] | None = None,
    visual_confirmation: dict[str, Any] | None = None,
    require_visual: bool = False,
    page_comparison: dict[str, Any] | None = None,
    same_document: dict[str, Any] | None = None,
) -> dict[str, Any]:
    reasons: list[str] = []
    counts = severity_counts(audit_report or {})
    if audit_report is None:
        reasons.append("document_audit_not_run")
    if counts["blocker"]:
        reasons.append("blocker_findings_present")
    elif counts["major"]:
        reasons.append("major_findings_require_review")
    if audit_diff and audit_diff.get("regressions"):
        reasons.append("repair_or_finalize_regression")
    if audit_diff and audit_diff.get("new_findings"):
        reasons.append("new_findings_require_review")
    if page_comparison and page_comparison.get("status") == "review_required":
        reasons.append("page_count_changed_beyond_tolerance")
    if same_document is not None:
        state = same_document.get("status")
        if state == "different":
            reasons.append("same_document_numeric_changes")
        elif state == "review_required":
            reasons.append("same_document_review_required")
        elif state != "matched" or same_document.get("count") != 0 or not same_document.get("current_count"):
            reasons.append("same_document_invalid_evidence")
    if require_visual:
        if visual_report is None:
            reasons.append("visual_qa_not_run")
        elif any(
            visual_report.get("summary", {}).get("flag_counts", {}).get(flag, 0)
            for flag in (
                "broken_field_text",
                "placeholder",
                "out_of_bounds_glyph",
                "out_of_bounds_image",
            )
        ):
            reasons.append("visual_blocking_defect")
        elif (
            visual_report.get("summary", {}).get("review", 0)
            and (not visual_confirmation or not visual_confirmation.get("valid"))
        ):
            reasons.append("visual_pages_require_review")
        if not visual_confirmation or not visual_confirmation.get("valid"):
            reasons.append("manual_visual_review_pending")
    if (
        "blocker_findings_present" in reasons
        or "repair_or_finalize_regression" in reasons
        or "visual_blocking_defect" in reasons
        or "same_document_numeric_changes" in reasons
        or "same_document_invalid_evidence" in reasons
    ):
        status = "release_blocked"
    elif reasons:
        status = "review_required"
    else:
        status = "release_ready"
    return {
        "status": status,
        "reasons": reasons,
        "severity": counts,
        "manual_visual_confirmation": visual_confirmation,
    }


def matching_completed_stage(
    manifest: dict[str, Any],
    name: str,
    input_fingerprint: str,
    outputs: list[Path],
) -> dict[str, Any] | None:
    for stage in reversed(manifest.get("stages", [])):
        if (
            stage.get("name") == name
            and stage.get("status") in {"completed", "reused"}
            and stage.get("input_fingerprint") == input_fingerprint
        ):
            current = [path_fingerprint(path) for path in outputs]
            if current == stage.get("output_fingerprints"):
                return stage
    return None


def run_stage(
    manifest: dict[str, Any],
    manifest_path: Path,
    name: str,
    command: list[str],
    outputs: list[Path],
    *,
    inputs: list[Path],
    engine_fingerprint: str,
    resume: bool,
    rerun_stages: set[str],
    timeout_seconds: int | None = None,
    retries: int = 0,
) -> dict[str, Any]:
    input_hash = command_fingerprint(command, inputs, engine_fingerprint)
    if resume and name not in rerun_stages:
        prior = matching_completed_stage(manifest, name, input_hash, outputs)
        if prior is not None:
            reused = {
                "name": name,
                "status": "reused",
                "started_at": now(),
                "finished_at": now(),
                "input_fingerprint": input_hash,
                "outputs": [str(path.resolve()) for path in outputs],
                "output_fingerprints": prior["output_fingerprints"],
                "reused_from_attempt": prior.get("attempt"),
            }
            manifest["stages"].append(reused)
            write_manifest(manifest_path, manifest)
            return reused

    stage = {
        "name": name,
        "status": "running",
        "started_at": now(),
        "command": command,
        "inputs": [str(path.resolve()) for path in inputs],
        "input_fingerprint": input_hash,
        "outputs": [str(path.resolve()) for path in outputs],
        "attempt": manifest.get("attempt", 1),
        "tries": [],
    }
    # 换了文件或主动重渲染时保留已填写的复核表，旧表不能作为新 PDF 的审核结论。
    if name == "visual-qa":
        review = manifest_path.parent / "visual-qa" / "manual-review.json"
        if review.is_file():
            backup = manifest_path.parent / f"manual-review-preserved-{uuid.uuid4().hex}.json"
            with backup.open("xb") as handle:
                handle.write(review.read_bytes())
            stage["preserved_manual_review"] = str(backup.resolve())
    manifest["stages"].append(stage)
    write_manifest(manifest_path, manifest)
    for try_index in range(retries + 1):
        started = now()
        try:
            result = subprocess.run(
                command,
                text=True,
                capture_output=True,
                timeout=timeout_seconds,
            )
            returncode = result.returncode
            stdout = result.stdout
            stderr = result.stderr
            timed_out = False
        except subprocess.TimeoutExpired as exc:
            returncode = 124
            stdout = (exc.stdout or "") if isinstance(exc.stdout, str) else ""
            stderr = (exc.stderr or "") if isinstance(exc.stderr, str) else ""
            timed_out = True
        missing = [str(path) for path in outputs if not path.exists()]
        partial = [str(path) for path in outputs if path.exists()]
        stage["tries"].append(
            {
                "try": try_index + 1,
                "started_at": started,
                "finished_at": now(),
                "returncode": returncode,
                "timed_out": timed_out,
                "missing_outputs": missing,
                "partial_outputs": partial if missing else [],
                "stdout_tail": stdout[-4000:],
                "stderr_tail": stderr[-4000:],
            }
        )
        if returncode == 0 and not missing:
            stage["status"] = "completed"
            stage["finished_at"] = now()
            stage["returncode"] = 0
            stage["output_fingerprints"] = [
                path_fingerprint(path) for path in outputs
            ]
            write_manifest(manifest_path, manifest)
            return stage
        if try_index < retries:
            time.sleep(min(2**try_index, 5))
    stage["status"] = "failed"
    stage["finished_at"] = now()
    stage["returncode"] = stage["tries"][-1]["returncode"]
    stage["output_fingerprints"] = [
        path_fingerprint(path) for path in outputs
    ]
    write_manifest(manifest_path, manifest)
    raise RuntimeError(
        f"Stage {name} failed after {len(stage['tries'])} attempt(s)."
    )


def parser_definition() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "mode", choices=["audit", "repair", "finalize", "verify", "full"]
    )
    parser.add_argument("docx", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--pdf", type=Path)
    parser.add_argument("--baseline-pdf", type=Path)
    parser.add_argument("--same-document", action="store_true",
                        help="Compare numeric content of two PDF exports of the same DOCX")
    parser.add_argument("--page-count-tolerance", type=int, default=0)
    parser.add_argument("--engine-root", type=Path)
    parser.add_argument(
        "--metadata", choices=["none", "offline", "online"], default="none"
    )
    parser.add_argument("--authorize-repair", action="store_true")
    parser.add_argument("--authorize-word", action="store_true")
    parser.add_argument("--authorize-online-metadata", action="store_true")
    parser.add_argument("--confirm-visual-review", action="store_true")
    parser.add_argument("--visual-review-file", type=Path)
    parser.add_argument("--resume", action="store_true")
    parser.add_argument("--rerun-stage", action="append", default=[])
    parser.add_argument("--word-timeout", type=int, default=300)
    parser.add_argument("--word-retries", type=int, default=1)
    parser.add_argument("--mailto")
    return parser


def validate_arguments(
    parser: argparse.ArgumentParser, args: argparse.Namespace
) -> None:
    if args.mode in {"repair", "full"} and not args.authorize_repair:
        parser.error("repair/full requires --authorize-repair")
    if args.mode in {"finalize", "full"} and not args.authorize_word:
        parser.error("finalize/full requires --authorize-word")
    if args.metadata == "online" and not args.authorize_online_metadata:
        parser.error("online metadata requires --authorize-online-metadata")
    if args.mode == "verify" and args.pdf is None:
        parser.error("verify requires --pdf")
    if args.same_document:
        if args.mode == "repair":
            parser.error("use audit or verify on the repaired file and its two PDF exports")
        if not args.baseline_pdf or not args.baseline_pdf.is_file():
            parser.error("--same-document requires an existing --baseline-pdf")
        if args.mode in {"audit", "verify"}:
            if not args.pdf or not args.pdf.is_file():
                parser.error("--same-document requires an existing --pdf for audit or verify")
        else:
            # Word 模式只能比较本轮实际导出的 PDF，避免误用另一个版本的预览件。
            if args.pdf:
                parser.error("finalize/full compare the generated PDF, omit --pdf")
            target = args.output_dir / f"{args.docx.resolve().stem}.finalized.pdf"
            # Word 先写临时副本再替换成品，两个路径都不能与基准相同。
            for path in (target, Path(str(target) + ".partial.pdf")):
                if (path.resolve() == args.baseline_pdf.resolve()
                        or (path.exists() and path.samefile(args.baseline_pdf))):
                    parser.error("--baseline-pdf cannot be the Word output path")
    if args.word_timeout < 30:
        parser.error("--word-timeout must be at least 30 seconds")
    if args.word_retries < 0 or args.word_retries > 3:
        parser.error("--word-retries must be between 0 and 3")
    if args.page_count_tolerance < 0:
        parser.error("--page-count-tolerance cannot be negative")
    if args.confirm_visual_review and args.visual_review_file is None:
        parser.error(
            "--confirm-visual-review no longer opens the release gate; "
            "provide --visual-review-file with a complete page-by-page review"
        )


def main() -> int:
    parser = parser_definition()
    args = parser.parse_args()
    validate_arguments(parser, args)
    source = args.docx.resolve()
    if source.suffix.casefold() != ".docx" or not source.is_file():
        parser.error("docx must be an existing .docx file")
    engine = discover_engine(args.engine_root)
    scripts = engine / "scripts"
    output = args.output_dir.resolve()
    manifest_path = output / "run-manifest.json"
    source_hash = digest(source)
    engine_fingerprint = engine_release_fingerprint(engine)

    if args.resume:
        if not manifest_path.is_file():
            parser.error("--resume requires an existing run-manifest.json")
        manifest = load_manifest(manifest_path)
        if manifest.get("source") != str(source):
            parser.error("resume source path differs from manifest")
        if manifest.get("source_sha256_before") != source_hash:
            parser.error("resume source hash differs from manifest")
        if manifest.get("engine_fingerprint") != engine_fingerprint:
            parser.error("resume engine version differs from manifest")
        if manifest.get("same_document_mode") and not args.same_document:
            parser.error("resume requires --same-document to keep the requested content check")
        manifest["attempt"] = int(manifest.get("attempt", 1)) + 1
        manifest["resumed_at"] = now()
        manifest.pop("error", None)
        manifest.setdefault("authorization", {})["manual_visual_review"] = bool(
            args.visual_review_file
        )
        manifest["authorization"]["visual_review_file"] = (
            str(args.visual_review_file.resolve()) if args.visual_review_file else None
        )
    else:
        manifest = {
            "schema_version": "3.0",
            "run_id": str(uuid.uuid4()),
            "agent": "cdut-thesis-audit-orchestrator",
            "mode": args.mode,
            "attempt": 1,
            "started_at": now(),
            "source": str(source),
            "source_sha256_before": source_hash,
            "engine_root": str(engine),
            "engine_fingerprint": engine_fingerprint,
            "authorization": {
                "repair": args.authorize_repair,
                "word": args.authorize_word,
                "online_metadata": args.authorize_online_metadata,
                "manual_visual_review": bool(args.visual_review_file),
                "visual_review_file": (
                    str(args.visual_review_file.resolve())
                    if args.visual_review_file
                    else None
                ),
            },
            "stages": [],
            "artifacts": {},
        }
    manifest["same_document_mode"] = args.same_document
    manifest["inspection_host"] = {
        "system": platform.system(),
        "release": platform.release(),
        "python": platform.python_version(),
    }
    # 恢复中断任务时不能展示上一轮的比较结论或放行状态。
    for field in ("same_document_comparison", "page_count_comparison", "release_gate"):
        manifest.pop(field, None)
    manifest["execution_status"] = "running"
    output.mkdir(parents=True, exist_ok=True)
    write_manifest(manifest_path, manifest)
    rerun_stages = set(args.rerun_stage)
    preflight = dependency_preflight(
        engine,
        output,
        args.mode,
        source,
        args.pdf.resolve() if args.pdf else None,
        same_document=args.same_document,
    )
    manifest["preflight"] = preflight
    write_manifest(manifest_path, manifest)
    if preflight["status"] == "failed":
        manifest["execution_status"] = "failed"
        manifest["release_gate"] = {
            "status": "release_blocked",
            "reasons": ["dependency_preflight_failed"],
        }
        manifest["finished_at"] = now()
        manifest["source_sha256_after"] = digest(source)
        manifest["source_unchanged"] = (
            manifest["source_sha256_after"] == source_hash
        )
        write_manifest(manifest_path, manifest)
        print(f"Run manifest: {manifest_path}")
        return 1

    stem = source.stem
    working_docx = source
    source_audit: Path | None = None
    latest_audit: Path | None = None
    latest_diff: dict[str, Any] | None = None
    produced_pdf: Path | None = None
    visual_report: dict[str, Any] | None = None
    visual_confirmation: dict[str, Any] | None = None
    page_comparison: dict[str, Any] | None = None

    def audit_stage(name: str, document: Path, pdf: Path | None = None) -> Path:
        directory = output / name
        command = [sys.executable, str(scripts / "audit_docx.py"), str(document),
                   "--output-dir", str(directory), "--fail-on", "none"]
        inputs = [document]
        if args.same_document and pdf is not None:
            base = args.baseline_pdf.resolve()
            command.extend(["--pdf", str(pdf), "--reference-pdf", str(base)])
            # 只让使用成对 PDF 的审计步骤失效。换基准时不应重新生成 Word 或覆盖人工记录。
            inputs.extend([pdf, base, *(scripts / helper for helper in PAIRED_AUDIT_SCRIPTS)])
            template = os.environ.get("CDUT_TEMPLATE")
            inputs.append(Path(template).expanduser() if template
                          else engine / "assets" / "cdut-professional-master-20230905.docx")
        run_stage(manifest, manifest_path, name, command, [directory],
                  inputs=inputs, engine_fingerprint=engine_fingerprint, resume=args.resume,
                  rerun_stages=rerun_stages)
        return latest_audit_json(directory)

    try:
        if args.mode in {"audit", "repair", "full"} or (args.mode == "verify" and args.same_document):
            source_audit = audit_stage("audit-source", source, args.pdf.resolve() if args.pdf else None)
            latest_audit = source_audit
            manifest["artifacts"]["source_audit_json"] = str(
                source_audit.resolve()
            )
            manifest["artifacts"]["source_audit_markdown"] = str(
                source_audit.with_suffix(".md").resolve()
            )
            if args.metadata != "none":
                metadata_path = output / f"metadata-{args.metadata}.json"
                command = [
                    sys.executable,
                    str(scripts / "metadata_verify.py"),
                    str(source_audit),
                    "--output",
                    str(metadata_path),
                ]
                if args.metadata == "online":
                    command.append("--online")
                    if args.mailto:
                        command.extend(["--mailto", args.mailto])
                run_stage(
                    manifest,
                    manifest_path,
                    f"metadata-{args.metadata}",
                    command,
                    [metadata_path],
                    inputs=[source_audit],
                    engine_fingerprint=engine_fingerprint,
                    resume=args.resume,
                    rerun_stages=rerun_stages,
                )
                manifest["artifacts"]["metadata_report"] = str(
                    metadata_path.resolve()
                )

        if args.mode in {"repair", "full"}:
            repaired = output / f"{stem}.repaired.docx"
            repair_log = output / "repair-log.json"
            run_stage(
                manifest,
                manifest_path,
                "repair-copy",
                [
                    sys.executable,
                    str(scripts / "safe_repair.py"),
                    str(source),
                    "--output",
                    str(repaired),
                    "--report",
                    str(repair_log),
                ],
                [repaired, repair_log],
                inputs=[source],
                engine_fingerprint=engine_fingerprint,
                resume=args.resume,
                rerun_stages=rerun_stages,
            )
            working_docx = repaired
            manifest["artifacts"]["repaired_docx"] = str(repaired.resolve())
            manifest["artifacts"]["repair_log"] = str(repair_log.resolve())
            repaired_audit = audit_stage("audit-repaired", repaired)
            latest_audit = repaired_audit
            manifest["artifacts"]["repaired_audit_json"] = str(
                repaired_audit.resolve()
            )
            repair_diff_path = output / "repair-audit-diff.json"
            latest_diff = compare_audits(
                source_audit, repaired_audit, repair_diff_path
            )
            manifest["artifacts"]["repair_audit_diff"] = str(
                repair_diff_path.resolve()
            )

        if args.mode in {"finalize", "full"}:
            finalized = output / f"{stem}.finalized.docx"
            produced_pdf = output / f"{stem}.finalized.pdf"
            word_status = output / "word-finalize-status.json"
            word_pids_before = word_process_ids()
            try:
                run_stage(
                    manifest,
                    manifest_path,
                    "word-finalize",
                    [
                        powershell_executable() or "powershell.exe",
                        "-NoProfile",
                        "-ExecutionPolicy",
                        "Bypass",
                        "-File",
                        str(scripts / "finalize_with_word.ps1"),
                        "-InputDocx",
                        str(working_docx),
                        "-OutputDocx",
                        str(finalized),
                        "-OutputPdf",
                        str(produced_pdf),
                        "-StatusJson",
                        str(word_status),
                        "-TimeoutSeconds",
                        str(args.word_timeout),
                    ],
                    [finalized, produced_pdf, word_status],
                    inputs=[working_docx],
                    engine_fingerprint=engine_fingerprint,
                    resume=args.resume,
                    rerun_stages=rerun_stages,
                    timeout_seconds=args.word_timeout + 45,
                    retries=args.word_retries,
                )
            finally:
                word_pids_after = word_process_ids()
                manifest["word_process_audit"] = {
                    "before": word_pids_before,
                    "after": word_pids_after,
                    "new_residual_pids": sorted(
                        set(word_pids_after) - set(word_pids_before)
                    ),
                    "automatic_termination_attempted": False,
                }
                write_manifest(manifest_path, manifest)
            manifest["artifacts"]["finalized_docx"] = str(finalized.resolve())
            manifest["artifacts"]["pdf"] = str(produced_pdf.resolve())
            manifest["artifacts"]["word_status"] = str(word_status.resolve())
            final_audit = audit_stage("audit-finalized", finalized, produced_pdf)
            latest_audit = final_audit
            manifest["artifacts"]["finalized_audit_json"] = str(
                final_audit.resolve()
            )
            manifest["artifacts"]["finalized_audit_markdown"] = str(
                final_audit.with_suffix(".md").resolve()
            )
            comparison_base = (
                latest_audit_json(output / "audit-repaired")
                if (output / "audit-repaired").is_dir()
                else source_audit
            )
            if comparison_base:
                final_diff_path = output / "finalized-audit-diff.json"
                latest_diff = compare_audits(
                    comparison_base, final_audit, final_diff_path
                )
                manifest["artifacts"]["finalized_audit_diff"] = str(
                    final_diff_path.resolve()
                )
            page_comparison = compare_page_counts(
                args.baseline_pdf.resolve() if args.baseline_pdf else None,
                produced_pdf,
                args.page_count_tolerance,
            )
            manifest["page_count_comparison"] = page_comparison

        if args.mode in {"verify", "full"}:
            pdf = args.pdf.resolve() if args.mode == "verify" else produced_pdf
            if pdf is None or not pdf.is_file():
                raise FileNotFoundError("PDF required for verify stage")
            qa_dir = output / "visual-qa"
            qa_json = qa_dir / "visual-qa.json"
            run_stage(
                manifest,
                manifest_path,
                "visual-qa",
                [
                    sys.executable,
                    str(scripts / "visual_qa.py"),
                    str(pdf),
                    "--output-dir",
                    str(qa_dir),
                ],
                # 人工填写的复核单独立于自动渲染结果，编辑这份表不能触发整批重绘。
                [qa_json, qa_dir / "visual-qa.md", qa_dir / "pages", qa_dir / "contact-sheets"],
                inputs=[pdf],
                engine_fingerprint=engine_fingerprint,
                resume=args.resume,
                rerun_stages=rerun_stages,
            )
            visual_report = load_json(qa_json)
            visual_confirmation = validate_visual_review(
                visual_report,
                args.visual_review_file.resolve() if args.visual_review_file else None,
                pdf,
            )
            manifest["visual_confirmation"] = visual_confirmation
            manifest["artifacts"]["visual_qa"] = str(qa_dir.resolve())
            manifest["artifacts"]["visual_qa_json"] = str(qa_json.resolve())
            if args.mode == "verify":
                page_comparison = compare_page_counts(
                    args.baseline_pdf.resolve() if args.baseline_pdf else None,
                    pdf,
                    args.page_count_tolerance,
                )
                manifest["page_count_comparison"] = page_comparison

        latest_report = load_json(latest_audit) if latest_audit else None
        if args.same_document:
            checked = produced_pdf if produced_pdf is not None else args.pdf.resolve()
            document = finalized if produced_pdf is not None else source
            manifest["same_document_comparison"] = same_document_evidence(
                latest_report or {}, document, checked, args.baseline_pdf.resolve())
            if page_comparison is None:
                page_comparison = compare_page_counts(args.baseline_pdf.resolve(), checked,
                                                      args.page_count_tolerance)
                manifest["page_count_comparison"] = page_comparison
        release_gate = evaluate_release_gate(
            latest_report,
            audit_diff=latest_diff,
            visual_report=visual_report,
            visual_confirmation=visual_confirmation,
            require_visual=True,
            page_comparison=page_comparison,
            same_document=manifest.get("same_document_comparison"),
        )
        manifest["release_gate"] = release_gate
        manifest["execution_status"] = "completed"
        inventory_path = output / "artifact-inventory.json"
        manifest["artifact_inventory"] = build_artifact_inventory(
            manifest["artifacts"], inventory_path
        )
        manifest["artifacts"]["artifact_inventory"] = str(inventory_path.resolve())
        return_code = 0
    except Exception as exc:
        manifest["execution_status"] = "failed"
        manifest["error"] = str(exc)
        manifest["release_gate"] = {
            "status": "release_blocked",
            "reasons": ["execution_failed"],
        }
        return_code = 1
    finally:
        manifest["finished_at"] = now()
        manifest["source_sha256_after"] = digest(source)
        manifest["source_unchanged"] = (
            manifest["source_sha256_after"] == source_hash
        )
        if not manifest["source_unchanged"]:
            manifest["execution_status"] = "failed"
            manifest["release_gate"] = {
                "status": "release_blocked",
                "reasons": ["source_hash_changed"],
            }
            return_code = 1
        write_manifest(manifest_path, manifest)
        print(f"Run manifest: {manifest_path}")
        print(
            json.dumps(
                {
                    "execution_status": manifest.get("execution_status"),
                    "release_status": manifest.get("release_gate", {}).get(
                        "status"
                    ),
                    "source_unchanged": manifest.get("source_unchanged"),
                },
                ensure_ascii=False,
            )
        )
    return return_code


if __name__ == "__main__":
    raise SystemExit(main())
