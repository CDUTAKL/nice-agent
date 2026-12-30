---
name: cdut-professional-master-thesis-format
metadata:
  version: "0.7.0"
description: Audit, compare, repair, or verify Chengdu University of Technology professional master's thesis DOCX files against the 2023-09-05 school template. Use for CDUT thesis formatting and citation checks involving the cover, declarations, abstracts, TOC, headings, body text, sections, headers, page numbering, figures, tables, equations, footnotes, in-text citations, GB/T 7714-2015 references, appendices, or submission-ready DOCX/PDF output.
---

# CDUT Professional Master Thesis Format

## 0.7.0 核对流程

需要对比同一稿件的双端导出件时，把当前 PDF 交给 `--pdf`，另一份交给 `--reference-pdf`，查看 Markdown 的“同稿数值与符号”和 JSON 的 `pagination_flags.numeric_content.changes`。正文数值、符号或常用单位有差异时，按文件完整性问题暂停送审，先检查两边实页。禁止根据提取文本自动修改论文数字。没有同稿基准 PDF 时不作一致性结论。

核对公式和表格时先读取 [十项检查与复核边界](references/verification.md)。提供同稿 PDF 时使用 `--pdf`，分别核对结构与墨迹。分开记录公式本体、编号、主表号及分表。保留待复核项，不按经验阈值自动调整格式。

先读 [证据来源、双模板验证及修订开关](references/verification.md)。学校明确要求、建议与经验预警、模板示例、项目偏好分开报告。默认只读。自动执行结果与 Word 人工验收分列。

公开包不附带学校模板或批注库。优先通过 `--template` 或 `CDUT_TEMPLATE` 指定已授权的本地原件。

Use the 2023-09-05 school template as the formatting authority. If `assets/cdut-professional-master-20230905.docx` is absent, locate the authorized original DOCX, verify its version and read its comments. Disclose if no original is available. Use the extracted rules and deterministic scripts before making formatting judgments.

## Select the mode

- **Inspect**: summarize structure without judging compliance.
- **Audit**: run read-only checks and produce Markdown plus JSON reports. Use by default.
- **Repair**: run `scripts/safe_repair.py` on a copy. Its allowlist is deliberately narrow; review the JSON change log.
- **Finalize**: run `scripts/finalize_with_word.ps1` when Microsoft Word is available to update all stories, TOC, lists, pagination, and export PDF.
- **Verify**: run `scripts/visual_qa.py` on the Word-exported PDF, inspect every page image, and record manual judgments.

## Audit workflow

1. Confirm the input is a `.docx` file and preserve its SHA-256 hash.
2. Read `references/format-rules.md` when a reader-facing explanation of a rule is needed.
3. Read `references/exceptions-and-conflicts.md` before resolving template inconsistencies.
4. Read `references/citation-audit.md` when interpreting citation/reference findings.
5. Run:

   ```powershell
   python scripts/audit_docx.py THESIS.docx --output-dir OUTPUT_DIR --fail-on blocker
   ```

6. Review blocker and major findings first.
7. Review the citation-to-reference mapping, unused list entries, field-system inventory, and GB/T field warnings separately from layout findings.
8. State that actual TOC page numbers, odd/even headers, page breaks, table continuation, and visual clipping remain unverified until Word/PDF rendering is completed.
9. Confirm the input hash did not change.

## Cross-reference and field workflow

1. Distinguish caption titles from sentences starting with figure/table numbers. Treat isolated display numbers as targets and inline references as mentions. Review equations without explicit mentions in context as advisory items. Never auto-format explanatory prose as captions.
2. Run closure checks for figures, tables, and equations, including duplicate targets, missing targets, unmentioned targets, and numbering gaps.
3. Inventory bookmarks plus REF/PAGEREF fields. A missing bookmark or visible “reference source not found” is a release blocker.
4. Parse Word, Zotero, EndNote, and CSL fields at field level with `scripts/field_parser.py`; retain field code, cached result, item identifiers, citation keys, titles, authors, years, and parse status.
5. Recognize bracketed and circled superscript numeric citations. Circled ①–㊿ are mapped to reference numbers 1–50.
6. Treat superscript placement and circled-range typography as project preferences. Use explicit repair switches only for verified citations. When explicitly enabled, check same-run and adjacent cross-run ranges. Change only a confirmed superscript citation. Review tensor dimensions, intervals and circled steps separately.
7. Use `scripts/metadata_verify.py` in offline mode by default. `--online` sends reference metadata to Crossref and requires explicit privacy approval.

## Safe repair and release workflow

1. Run `scripts/safe_repair.py INPUT --output COPY --report LOG`.
2. Reject any proposed change outside the report’s allowlist.
3. Run Microsoft Word finalization on the repaired copy, never on the source.
4. Audit the finalized DOCX again.
5. Run `scripts/visual_qa.py FINAL.pdf --output-dir QA`.
6. Inspect all page images. Fill the generated `manual-review.json` for every page, including reviewer, timestamp, page status, and notes where needed. Keep its PDF and page-image hashes unchanged.
7. Confirm blank pages, table continuations, equation visibility, headers/footers, page numbers, and trailing pages.
8. Deliver the finalized copy, PDF, audit report, visual-QA report, manual review, Word status report, artifact inventory, and repair log together.

## Interpretation rules

- Do not rely only on Word style names. Combine text anchors, outline levels, numbering patterns, section position, direct formatting, inherited formatting, and field codes.
- Report an uncertain semantic match as advisory; do not treat it as compliant.
- Treat school or graduate-school notices newer than 2023-09-05 as higher authority than the bundled template.
- Never silently resolve a conflict listed in `references/exceptions-and-conflicts.md`.
- Separate formatting findings from academic-content judgments.
- Do not claim full submission readiness from structural DOCX inspection alone.

## Safety

- Never overwrite the source thesis.
- Never alter the bundled reference template.
- Protect cover, declaration, authorization, and signature regions from automatic repair.
- Preserve fields, bookmarks, equations, captions, references, tracked changes, and section breaks.
- Require explicit user authorization before any future repair workflow.

## Resources

- `references/format-rules.md`: complete reader-facing format extraction.
- `references/audit-rules.json`: machine-readable version-bound rules.
- `references/citation-rules.json`: machine-readable citation and GB/T 7714-2015 audit rules.
- `references/citation-audit.md`: citation detection, matching, and confidence boundaries.
- `references/document-structure.md`: semantic recognition and report conventions.
- `references/exceptions-and-conflicts.md`: template conflicts requiring human confirmation.
- `assets/cdut-professional-master-20230905.docx`: local authorized reference template.
- `scripts/audit_docx.py`: read-only auditor, including formula layout/numbering and continuation-table checks.
- `scripts/citation_audit.py`: in-text citation to reference-list closure and conservative GB/T field auditor.
- `scripts/crossref_audit.py`: figure/table/equation target-to-mention closure and Word REF/bookmark audit.
- `scripts/field_parser.py`: field-level Zotero, EndNote, CSL, and Word citation parsing.
- `scripts/metadata_verify.py`: privacy-gated Crossref metadata verifier.
- `scripts/finalize_with_word.ps1`: bounded Word field update and PDF export.
- `scripts/visual_qa.py`: page rendering plus page-by-page automated QA manifest.
- `scripts/safe_repair.py`: copy-only allowlisted repair with JSON change log.
- `tests/fixture_manifest.json`: privacy and provenance declaration for regression fixtures; do not describe schema-faithful synthetic fields as real anonymized samples.
- `tests/`: synthetic, non-identifying regression fixtures and unit tests for citation locations, continuation tables, formulas, and multi-run Word/Zotero/EndNote fields.

## 段落分页属性复核
检查 pagination_flags 的 summary 和 details（跨平台工具输出 pagination_flags.json）。区分直接设置、显式关闭和样式继承。检查 keepNext 连续绑定、keepLines 长段、pageBreakBefore 及 widowControl。按标题候选、非标题、表格定位，核对题注、公式、续表和目录实际分页。仅统计正文及表内段落的直接设置、段落样式链与文档默认值，不模拟表格条件样式或渲染器默认值。不得按标记数量认定违规或批量删除。

## 项目送审检查

本项目要求仅各级标题保留段落左侧黑方块。这个要求属于项目约定，不能据此判定其他论文违反学校规定。检查 keepNext、keepLines、pageBreakBefore、suppressLineNumbers 四项，排除显式关闭及单独的孤行控制。按段去重，表内公式、题注、插图段及正文均纳入。以 marker_check.indices 对应 details.index 定位，markers 列出触发项。检查标题候选是否确为标题。表格样式存在无法静态判断的条件时查看 review_tables 并在 Word 中核实。禁止仅隐藏编辑标记或通过批量取消段落约束强行凑页。每次保存、刷新目录和修订后都须重新检查最终 DOCX。
项目明确要求严格分页时才使用 `--strict-markers --fail-on blocker`。这属于项目偏好。未指定时只提示。跨平台页数另用 mac-windows-thesis-layout 检查，未获 Windows 实页证据时标为待核验。

### 按导出结果核查分页

在原有审计命令上增加 `--pdf word.pdf --reference-pdf mac.pdf`。PDF 比较需安装 PyMuPDF 1.24 以上版本。仅有 DOCX 时查看 JSON 的 `pagination_flags.layout`，核对奇偶页眉、分节重编号、手动分页和公式默认字体。静态配置不能证明实际页数或实际替代字体。

先核对全白物理页，再按实际页脚复核目录、页眉、图表和公式。电子送审稿的空白页或两端页数不一致记为阻断，双面印刷留白按项目另行确认。若页脚缺失、目录拆行、编号重复或表题靠近页末，须对照画面与原表。检查人工分页符前后两页、题注和首行是否同页。禁止为消除黑方块而关闭所有标题的分页控制。

### 排版来源和对象核对

- `typography` 逐段记录中文、英文和扩展西文字体的声明来源，检查直接格式、字符样式、段落样式、表格基本样式、默认值及主题语言映射。条件表格样式、系统字体回退、文本框和脚注需另核。段号从 1 起算。不要把字体别名差异直接判为错字或缺字。
- 对照 `sections`、`paragraph_format`、`run_format` 和 `compatibility` 判断网格、标点、自动中西文间距、缩放及字距的来源。`implicit` 表示未取得显式值。网格行距和字距均用 1/20 磅，字符缩放用百分比。兼容模式、封面和正文网格有差异时先核对模板，只在副本中试改。
- 对照 PDF 时查看 `render.font_evidence` 和 `render_delta`。根据印刷页和公式编号配对。转换为轮廓的文字无法读取字体名称。图题匹配上一幅位图或矢量路径，表题匹配表头和表尾。表尾移到下一页时检查续表，表头在同页不能证明整表完整。跨页多面板、复杂矢量图、重复表头和隐藏字形均需人工复核。
- 按右侧编号定位独立公式，按 288 dpi 灰度渲染测量墨迹高度，单位为磅。上下边缘短于原绘制范围超过 2.6 磅、触及邻界或定位失败时提示。相对基准高度差同时达到 3 磅和 25% 时复核。阈值为排查经验值，不能据此认定学校违规。行内公式只筛查固定行距等结构风险。若源文件本身缺字或已将公式截断后转成图片，须回看原始公式。
- 报告只输出定位证据。禁止用统一固定行距、批量改兼容模式、缩小插图或恢复非标题分页标记来消除提示。将当前 Word 同源的导出结果用于验收，旧版本 PDF 仅作回测。
审计命令指定 `--pdf` 后另存 `*_objects.md`，结合 JSON 的 `pagination_flags` 查看详情。仅处理 DOCX 时执行静态检查，不推断实际渲染结果。
