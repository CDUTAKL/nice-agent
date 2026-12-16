---
name: mac-windows-thesis-layout
description: 比对 Mac WPS 基准 PDF 和 Windows 桌面 Microsoft Word 的论文分页，定位 96 页变 97 页、字体替换、换行及图表漂移，生成可撤销的局部修订副本。在用户要求跨平台论文排版、分页核验或格式修订时使用。
---

# Mac 与 Windows 学位论文分页复核
快捷入口：解压到可写目录，将送审稿副本命名为 thesis.docx，将同版 Mac PDF 命名为 mac.pdf，放在 Windows.cmd 旁。双击该脚本，先看检查报告，确认修订时选 Y。需 Python 3.12 和 Microsoft Word。

使用同一版 DOCX 与 Mac 最终 PDF。文件须来自可信来源。Windows 使用桌面 Word，不用第三方渲染器代替。先关闭原稿，检查 A4、默认打印机、Word 兼容模式和字体替换。使用 Python 3.11/3.12，先在本技能目录运行以下命令。输出目录每次换新名称。
```powershell
py -3.12 -m pip install -r requirements.txt
py -3.12 scripts/layout.py "送审稿.docx" "Mac基准.pdf" --out 检查01
```
已有 Windows Word 导出的 PDF 时可在任一系统加 --word-pdf "Windows.pdf" 离线比较。Mac 使用 python3。仅查阅时止于此。以物理页编号为准。before.json 的 moved 每行依次为基准页、Word 页、零起算的正文段落索引、归一化字符位置及定位短句。先对照首处前后的 mac、word PNG，判断哪一段换行、哪一张表跨页。检查 fonts 与 reference_fonts，PDF 字体名差异只作线索。先处理缺失字体后重新导出。核实两篇文本相同。字段刷新导致的目录变化、节设置或纸型错误须先单独处理。

## 授权修订
核对校规允许微调字符间距后，在 Windows 运行
```powershell
py -3.12 scripts/layout.py "送审稿.docx" "Mac基准.pdf" --repair --out 修订01
```
默认保护前九个物理页。若正文起始页不同，使用 --body-start 指定从 1 开始的物理页。匹配率不足九成、纸张尺寸明显不同、页数差超出 0 至 +1 或首处偏移在前置页时不自动改。最多 24 次 Word 实测。先对附近普通长段落试解除直接开启的段中不分页，再尝试字距收紧 0.05、0.10、0.20 磅。表格、图、公式、交叉引用、分节和显式标题跳过。每次要求偏移锚点严格减少，无新增失配或页数恶化。失败保留原稿并定位需手调的对象。仅存在改善时输出 candidate.docx、candidate.pdf。after.json 记录变动段落和字距（1/20 磅）。不覆盖原稿。

## 验收
锚点按正文汉字及字母数字匹配，页眉页脚被裁去，图片、公式及无锚点页不能靠此判定。逐页检查 no_anchor_pages、missing、表格续页、公式编号、图题、最后一行与页脚。调用 cdut-professional-master-thesis-format 审核副本，复核变动段落是否符合学校要求。若更新目录及域，另存后重新导出再比对。报告页数、首处偏移、未解决项与 Word 版本，仍有问题时标记候选稿。禁止单靠页数判为一致。不要把论文传到 GitHub。

## 段落分页属性复核
检查 pagination_flags 的 summary 和 details（跨平台工具输出 pagination_flags.json）。区分直接设置、显式关闭和样式继承。检查 keepNext 连续绑定、keepLines 长段、pageBreakBefore 及 widowControl。按标题候选、非标题、表格定位，核对题注、公式、续表和目录实际分页。仅统计正文及表内段落的直接设置、段落样式链与文档默认值，不模拟表格条件样式或渲染器默认值。不得按标记数量认定违规或批量删除。

## Word 实际分页
Windows 实机检查时打开 word-layout.json 查看实际物理页数、表格起止页、跨页行和目录原文。将目录所列页码与正文印刷页码逐项比对。合并行无法读取时查 manual_review。若生成候选稿，另查 candidate-layout.json，对照两份报告检查拆表、公式、题注及目录。离线 PDF 模式不生成 Word 实机报告。其他软件渲染结果不得当成 Word 验收结果。

## 读懂复核结果

Windows.cmd 先输出 review.txt 和 before.json。选择 Y 后另建修订目录，读取 result.txt 和 after.json 的 history。release 表示试解除段中不分页，负数表示以 1/20 磅为单位的字距调整。段落位置使用从零开始的 body_index，与 pagination_flags.json 对应。只对显式 keepLines 的普通长段试解除，保留与下段同页的段落、继承的限制、表格和复杂对象。

页底额外空白超过 18 磅只是一条复核线索。候选出现新的空白提示、正文归一化文本变化、目录变化、字体集合变化、拆表拆行或锚点指标恶化时放弃该候选。自动修订不负责更新域、补字体、改公式或缩图。始终检查原稿与候选的目录、参考文献首尾、跨页表格、图片及公式。存在候选并不代表交付验收通过。

## 项目送审检查

本项目要求仅各级标题保留段落左侧黑方块。这个要求属于项目约定，不能据此判定其他论文违反学校规定。检查 keepNext、keepLines、pageBreakBefore、suppressLineNumbers 四项，排除显式关闭及单独的孤行控制。按段去重，表内公式、题注、插图段及正文均纳入。以 marker_check.indices 对应 details.index 定位，markers 列出触发项。检查标题候选是否确为标题。表格样式存在无法静态判断的条件时查看 review_tables 并在 Word 中核实。禁止仅隐藏编辑标记或通过批量取消段落约束强行凑页。每次保存、刷新目录和修订后都须重新检查最终 DOCX。
本项目在上述命令中加 --expected-pages 96 --strict。Windows.cmd 默认 96 页，可交互输入其他目标或在同目录的 target-pages.txt 写入正整数。对照 review.txt、before.json 和实机 word-layout.json。若尝试修订，再检查 result.txt、after.json 和 candidate-flags.json。检查 DOCX 与两份 PDF 的 SHA-256，确认同一稿件，Word 重排物理页数、导出页数与基准必须分别符合目标。先查 page_text_diff 和 moved，归一化文本差异需人工区分字体、页眉、目录和实际换行。页数不符即使没有正文偏移也判未通过。严格模式返回 2 表示未通过，3 表示待复核，0 仅代表自动检查通过，仍需逐页核对。离线比较无法代替实机验证。历史文档属性中的页数只作记录。

### 区分补白与正文重排

1. `before.json` 的 `reference_map` 与 `current_map` 列出每张物理页的页脚和页眉。`paper` 按印刷页码核对图表、公式与目录，另列全白物理页。扫描页与纯矢量页需看实际渲染。目录项、页脚或题注提取不唯一时人工复核。
2. 先看 `pagination_flags.json` 的 `layout`。目录结束且正文章节重新从 1 编号时，检查上一节末页奇偶性、分节类型和章标题段前分页。发现全白页便暂停自动压缩，先解决分节。若用连续分节加显式分页，须核实第一章页脚、目录链接、章首页和下一页的页眉。禁止把某份论文的起始页码直接套用到其他文件。
3. 区分物理页偏移与印刷页变化。核对公式引导句、表题与表尾，结合 Word 实机表格范围判断跨页。仅比较 PDF 不能替代在 Windows 端重排。对照同一 DOCX 的哈希和两端导出结果，复查数学字体与图片尺寸。
