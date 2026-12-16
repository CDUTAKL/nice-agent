# 论文工具统一版本清单

2026-12-16 · 四库均使用 main。下表固定本次代码提交，之后的导航和清单提交不改变代码。点击仓库名查看最新 main，点击短编号查看本次版本。

| 仓库 | 权限 | 代码提交 | 内容 |
|---|---|---|---|
| [EVCS-StationGraph-EventResidual](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/tree/main) | 私有 | [2bf6554](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/commit/2bf6554d92be72e4f439e6e91c165c3d932ac6c1) | 预测模型、P123/P4 研究脚本、19 个技能和双平台安装包 |
| [nice-agent](https://github.com/CDUTAKL/nice-agent/tree/main) | 公开 | [7f4c093](https://github.com/CDUTAKL/nice-agent/commit/7f4c0933ecc263f1a92937938398ddb59efc95f7) | 学校格式审查、Mac 与 Windows 分页检查 |
| [drawio-skills](https://github.com/CDUTAKL/drawio-skills/tree/main) | 公开 | [ed06039](https://github.com/CDUTAKL/drawio-skills/commit/ed06039db38e6ba76445ab126a860677f9d5cb09) | 2.8.1 学术绘图、校准与导出质量检查 |
| [research-workflow-kit](https://github.com/CDUTAKL/research-workflow-kit/tree/main) | 公开 | [63d4ceb](https://github.com/CDUTAKL/research-workflow-kit/commit/63d4ceb723cb9a58fd89380fa1ef08b3d5cc6e11) | 科研流程、证据核查、增量审计与盲审 |

## Windows 和 Mac 使用同一版本

使用有权访问私有库的账号打开 [EVCS 技能总控](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/blob/main/论文技能总控.md)，下载 [完整包](https://github.com/CDUTAKL/EVCS-StationGraph-EventResidual/raw/refs/heads/main/downloads/thesis-skills.zip)。解压后双击 Install-Windows.cmd 或 Install-Mac.command。无需重复安装其他仓库中的同名技能。学校模板仅随私有安装包分发。

本次 ZIP 的 SHA-256 为 `f09d7acecbc1081500fce1e5e36bd5e63dd913902755a647110d9909c7c258d4`。

若看不到私有库，请先在浏览器核对登录账号，再在本地仓库执行 `git remote -v`。GitHub Desktop 的登录和本地克隆目录可独立于浏览器。不同仓库的 main 有各自的提交历史。

本次更新检查非标题段落的四项分页属性，并核对目标页数、Windows Word 重排页数和两端导出页数。缺少 Word 实机记录时保留待复核状态。
