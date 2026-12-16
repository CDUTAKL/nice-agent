# 论文工具统一版本清单

2026-12-17 · 四库均使用 main。下表固定本次代码提交，之后的导航和清单提交不改变代码。点击仓库名查看最新 main，点击短编号查看本次版本。

| 仓库 | 权限 | 代码提交 | 内容 |
|---|---|---|---|
| [EVCS-StationGraph-EventResidual](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/tree/main) | 私有 | [a41d863](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/commit/a41d8638c374528e9f70fe2b3f6580f06a104b08) | 预测模型、P123/P4 研究脚本、19 个技能和双平台安装包 |
| [nice-agent](https://github.com/CDUTAKL/nice-agent/tree/main) | 公开 | [196e8cd](https://github.com/CDUTAKL/nice-agent/commit/196e8cdb232ace497cfd8a18c5b797e85b975b32) | 学校格式审查、Mac 与 Windows 分页检查 |
| [drawio-skills](https://github.com/CDUTAKL/drawio-skills/tree/main) | 公开 | [ed06039](https://github.com/CDUTAKL/drawio-skills/commit/ed06039db38e6ba76445ab126a860677f9d5cb09) | 2.8.1 学术绘图、校准与导出质量检查 |
| [research-workflow-kit](https://github.com/CDUTAKL/research-workflow-kit/tree/main) | 公开 | [63d4ceb](https://github.com/CDUTAKL/research-workflow-kit/commit/63d4ceb723cb9a58fd89380fa1ef08b3d5cc6e11) | 科研流程、证据核查、增量审计与盲审 |

## Windows 和 Mac 使用同一版本

使用有权访问私有库的账号打开 [EVCS 技能总控](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/blob/main/论文技能总控.md)，下载 [完整包](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/raw/refs/heads/main/downloads/thesis-skills.zip)。解压后双击 Install-Windows.cmd 或 Install-Mac.command。无需重复安装其他仓库中的同名技能。学校模板仅随私有安装包分发。

本次 ZIP 的 SHA-256 为 `b556d06ffb29ddbc67c6194313fed7be6f2a83f490a9b6935449f1bd35b30666`。

若看不到私有库，请先在浏览器核对登录账号，再在本地仓库执行 `git remote -v`。GitHub Desktop 的登录和本地克隆目录可独立于浏览器。不同仓库的 main 有各自的提交历史。

本次更新核对非标题分页标记、全白物理页、页脚重编号、目录与图表公式移页。遇到全白页时暂停自动压缩，单独检查分节。缺少 Word 实机记录时保留待复核状态。

新增东亚字体继承、实际渲染字体、分节网格、中文间距与兼容模式检查。图题、表头、表尾和独立公式上下边界的检查结果见逐项清单。
