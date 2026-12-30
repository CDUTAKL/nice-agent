# nice-agent

[四库统一版本清单](VERSIONS.md) · [EVCS 主仓库（私有）](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/tree/main)

成都理工大学专业学位硕士论文格式审计与定稿门禁工具。

仓库提供以下工具。

- `cdut-professional-master-thesis-format`：底层论文格式 Skill，负责 DOCX 结构、引用、参考文献、图表、公式、域和 PDF 视觉检查。
- `cdut-thesis-audit-agent`：总控插件，负责依赖预检、授权门禁、阶段恢复、修复前后差异、Word 定稿和发布判定。

- `mac-windows-thesis-layout` 提供跨平台分页检查。

## 格式技能 v0.7.0

[本版核验说明](cdut-professional-master-thesis-format/references/verification.md) · [下载 v0.7.0 公开工具包](https://github.com/CDUTAKL/nice-agent/releases/download/v0.7.0/cdut-format-public-v0.7.0.zip) · [使用指南与校验值](https://github.com/CDUTAKL/nice-agent/releases/tag/v0.7.0)

分页定位与同稿数值核对分别执行。跨平台工具用 `--strict`，格式审计用 `--pdf 当前.pdf --reference-pdf 基准.pdf --fail-on blocker`。两端数字、正负号、小数点、比较符、百分号或常用单位不一致时，报告给出两边的物理页和提取行。数据存在疑点时先核对实页，暂停自动试排。

独立式按本体和编号分别检查。分表按主表号归组，逐列检查表线，合并相邻行对同一条边界的重复声明。传入同稿 PDF 后可复核宽间隙、跨页、表头换行、合并格偏移及表后间距。只提供 DOCX 时保留实页待核状态。

## 隐私与授权

本仓库不包含：

- 真实论文或脱敏前样本；
- Word/PDF 审计产物；
- 微信临时文件；
- 真实 Zotero/EndNote 文献元数据；
- 成都理工大学论文模板 DOCX。

格式技能 0.7.0 支持 [双模板回归与 42 项检查](cdut-professional-master-thesis-format/references/verification.md)。公开包不含模板、批注库或真实稿件。可以设置 `CDUT_TEMPLATE` 或使用 `--template` 选择本地已授权原件，也可将其放在以下位置。

```text
cdut-professional-master-thesis-format/assets/cdut-professional-master-20230905.docx
```

规则文件绑定 2023-09-05 模板版本。若学校发布更新要求，应先复核规则再使用发布门禁。

## 本地安装

将底层 Skill 复制到：

```text
%USERPROFILE%\.codex\skills\cdut-professional-master-thesis-format
```

将插件复制到：

```text
%USERPROFILE%\plugins\cdut-thesis-audit-agent
```

插件当前版本见 `cdut-thesis-audit-agent/.codex-plugin/plugin.json`。

## 验证

安装 Python 依赖：

```powershell
python -m pip install -r requirements.txt "pytest>=8,<10"
```

运行测试：

```powershell
python -m pytest -q cdut-professional-master-thesis-format/tests
python -m pytest -q cdut-thesis-audit-agent/tests
python -m pytest -q mac-windows-thesis-layout/scripts
```

默认只读审计：

```powershell
python cdut-thesis-audit-agent/scripts/orchestrate.py audit THESIS.docx `
  --output-dir audit-output `
  --engine-root cdut-professional-master-thesis-format
```

### 同一稿件的双端导出核对

比较不同修订稿时，单独传入 `--baseline-pdf` 仍只核对页数。确认两份 PDF 来自同一内容版本后，再显式启用 `--same-document`。以下示例在仓库根目录执行，`THESIS.docx` 是待查文档，`MAC.pdf` 和 `WINDOWS.pdf` 是两端实际导出件。

```powershell
python cdut-thesis-audit-agent/scripts/orchestrate.py verify THESIS.docx `
  --same-document --baseline-pdf MAC.pdf --pdf WINDOWS.pdf `
  --output-dir audit-paired --engine-root cdut-professional-master-thesis-format
```

只做结构和双端数值检查时可改用 `audit`。`finalize` 和 `full` 在取得相应授权后以新导出的 PDF 为准，只需传 `--same-document --baseline-pdf MAC.pdf`。使用 `--resume` 时应带回原核对参数。基准或当前 PDF 替换后重新审计，原有逐页签核只对对应文件有效。

查看 `run-manifest.json` 中的 `same_document_comparison` 和 `release_gate`。数值不符或证据与输入不匹配时暂停交付。无正文文本层、没有可核对数值或两侧实际使用相同 PDF 字节时保留人工复核。即使 `matched`，结论也只覆盖可提取的数值与符号。扫描页、转曲字、普通字符基线变化和版式仍须核对实际页面。检查机的系统记录不代表导出端的 Word 版本。

修复、Word 自动化和在线元数据核验分别需要显式授权参数。程序始终对副本操作，不应覆盖论文源文件。

## 当前边界

- Zotero/EndNote 解析已有结构逼真的合成域回归测试，但真实动态域样本需在后续实际使用文献管理器后脱敏补充。
- 自动页面分析不能代替人工逐页目视验收；发布门禁要求绑定最终 PDF 哈希的完整逐页记录。
- 在线文献元数据核验会向外部服务发送书目信息，默认关闭。
