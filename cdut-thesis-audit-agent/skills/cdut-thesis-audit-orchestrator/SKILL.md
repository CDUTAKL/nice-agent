---
name: cdut-thesis-audit-orchestrator
description: Orchestrate end-to-end Chengdu University of Technology professional-master thesis delivery using the installed CDUT format engine. Use when the user asks for a full thesis audit, submission-readiness workflow, gated repair, Word field refresh, PDF export, visual QA, or a consolidated delivery package rather than an isolated formatting check.
---

# CDUT Thesis Audit Orchestrator

Use `cdut-professional-master-thesis-format` as the rule engine. Keep this skill limited to sequencing, authorization gates, provenance, and delivery.

## Select a stage

- Default to `audit`.
- Use `repair` only after explicit authorization in the current conversation.
- Use `finalize` only after explicit authorization to automate Microsoft Word.
- Use `verify` only with an existing PDF or one produced by `finalize`.
- Use `full` only when repair and Word automation are both authorized.

## Run the state machine

Resolve the plugin root from this skill directory, then run:

```powershell
python ../../scripts/orchestrate.py audit THESIS.docx --output-dir OUTPUT
```

Add `--metadata offline` when a structural metadata report is useful. Use `--metadata online --authorize-online-metadata` only after the user explicitly accepts sending bibliography metadata to an external service.

For mutation stages, pass the matching gate:

```powershell
python ../../scripts/orchestrate.py repair THESIS.docx --output-dir OUTPUT --authorize-repair
python ../../scripts/orchestrate.py finalize THESIS.docx --output-dir OUTPUT --authorize-word
python ../../scripts/orchestrate.py full THESIS.docx --output-dir OUTPUT --authorize-repair --authorize-word
```

Use `--engine-root PATH` only when the installed `cdut-professional-master-thesis-format` skill cannot be discovered automatically.

Resume an interrupted run only when the source and engine fingerprints still match:

```powershell
python ../../scripts/orchestrate.py audit THESIS.docx --output-dir OUTPUT --resume
python ../../scripts/orchestrate.py audit THESIS.docx --output-dir OUTPUT --resume --rerun-stage audit-source
```

## Check two exports of one content revision

For separate drafts, use `--baseline-pdf ORIGINAL.pdf` alone for a page count comparison in `verify`, `finalize`, or `full`. Enable `--same-document` only when the exports represent the same content. For example, to check a Windows PDF against a Mac export, run the following command.

```powershell
python ../../scripts/orchestrate.py verify THESIS.docx --same-document --pdf WINDOWS.pdf --baseline-pdf MAC.pdf --output-dir OUTPUT
```

Use the same PDF arguments for `audit` to omit page rendering. In authorized `finalize` and `full` runs, supply only `--same-document --baseline-pdf MAC.pdf` alongside the normal authorization flags so the audit consumes the freshly exported PDF. For `repair`, check the repaired document separately after exporting it.

Repeat the paired arguments when resuming, including when submitting a manual review. Inspect `same_document_comparison` in the run manifest and `pagination_flags.numeric_content` in the audit JSON. Replacing either PDF invalidates its paired audit even when the path is unchanged. Review `inspection_host` as the audit machine only. Record the actual export application and Word version separately if known.

A numeric mismatch or stale evidence blocks release. Identical PDF bytes, unreadable text or a missing numeric sample require manual investigation. A match covers extractable numbers and symbols only. Inspect scans, outlined text, baseline shifts, formulas and reflow on the rendered pages.

## Confirm visual review

The visual-QA stage creates `manual-review.json`. Inspect every page, complete each status, reviewer and timestamp, and set `overall_status` to `pass` only when justified. For a paired review, resume with the original arguments and the completed file.

```powershell
python ../../scripts/orchestrate.py verify THESIS.docx --same-document --pdf WINDOWS.pdf --baseline-pdf MAC.pdf --output-dir OUTPUT --resume --visual-review-file OUTPUT/visual-qa/manual-review.json
```

The review file is accepted only when its PDF hash, page set, and rendered-page image hashes match the current visual-QA report. `--confirm-visual-review` alone is deliberately insufficient.

## Enforce release gates

1. Preserve and recheck the source SHA-256.
2. Never overwrite the source.
3. Treat a failed or blocked stage as terminal for dependent stages.
4. Do not infer repair, Word, or network authorization from a request to audit.
5. Review blocker and major findings before proposing repair.
6. Distinguish `execution_status` from `release_gate.status`.
7. Treat structural count decreases, new blocker/major findings, or excessive page-count change as release gates.
8. Do not claim visual verification unless every page has a valid manual result bound to the current PDF hash.
9. Treat broken-field text, placeholders, and out-of-bounds page content as visual release blockers.
10. Verify `manifest_integrity_sha256` before resuming; reject a manually changed manifest.
11. Deliver `run-manifest.json` and `artifact-inventory.json` with every completed run.

## Deliver

Summarize:

- source hash and whether it remained unchanged;
- dependency preflight status and engine fingerprint;
- completed, skipped, blocked, and failed stages;
- execution status separately from release status;
- blocker/major/minor/advisory counts from the latest audit;
- repair/finalization regressions, structural count deltas, and page-count comparison;
- repaired DOCX, finalized DOCX, PDF, audit reports, Word status report, visual-QA directory, artifact inventory, and repair log when produced;
- manual checks still required.

Do not describe a run as submission-ready when any required stage is blocked, failed, or unreviewed.
