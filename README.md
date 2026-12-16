# nice-agent

[四库统一版本清单](VERSIONS.md) · [EVCS 主仓库（私有）](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/tree/main)

成都理工大学专业学位硕士论文格式审计与定稿门禁工具。

仓库包含两部分：

- `cdut-professional-master-thesis-format`：底层论文格式 Skill，负责 DOCX 结构、引用、参考文献、图表、公式、域和 PDF 视觉检查。
- `cdut-thesis-audit-agent`：总控插件，负责依赖预检、授权门禁、阶段恢复、修复前后差异、Word 定稿和发布判定。

## 隐私与授权

本仓库不包含：

- 真实论文或脱敏前样本；
- Word/PDF 审计产物；
- 微信临时文件；
- 真实 Zotero/EndNote 文献元数据；
- 成都理工大学论文模板 DOCX。

学校模板未随仓库发布。合法取得模板后，将其放置为：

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
pip install -r requirements.txt
```

运行测试：

```powershell
python -m unittest discover -s cdut-professional-master-thesis-format/tests -p "test_*.py"
python -m unittest discover -s cdut-thesis-audit-agent/tests -p "test_*.py"
```

默认只读审计：

```powershell
python cdut-thesis-audit-agent/scripts/orchestrate.py audit THESIS.docx `
  --output-dir audit-output `
  --engine-root cdut-professional-master-thesis-format
```

修复、Word 自动化和在线元数据核验分别需要显式授权参数。程序始终对副本操作，不应覆盖论文源文件。

## 当前边界

- Zotero/EndNote 解析已有结构逼真的合成域回归测试，但真实动态域样本需在后续实际使用文献管理器后脱敏补充。
- 自动页面分析不能代替人工逐页目视验收；发布门禁要求绑定最终 PDF 哈希的完整逐页记录。
- 在线文献元数据核验会向外部服务发送书目信息，默认关闭。
