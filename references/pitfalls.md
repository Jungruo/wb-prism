# Prism 11 脚本接口与多工程合并踩坑清单（本机实测）

## 1. `.pzc` 命令行与编码
- 命令行必须 `"<prism.exe>" @"<script.pzc>"`（`@` 在引号外）。`"@..."` 只会启动主界面不跑脚本。
- `.pzc` 必须 **CRLF + UTF-8 无 BOM**；纯 LF 会被当空脚本跑完且日志写 `COMPLETE! No Errors.`。
- `.pzc` 内路径必须纯英文反斜杠路径（不能中文路径、不能正斜杠 `/` 混入）。所有读写都在 `C:\Users\Public\Documents\prism_skill_work` 暂存目录内完成，最后用 Python 复制成品到用户中文目录。
- 已有 Prism 运行时脚本可能被转发给已有实例：只以脚本末尾写出的 `finished.txt` 完成标记判断完成；脚本末尾只写 `Close` 关闭自己打开的文件，禁止 `Exit`。
- 执行器对本次新增的进程 PID（与 baseline 差集）做清理，不碰用户原有的 Prism PID。

## 2. 结果导出与统计解析陷阱
- **懒重算**：必须 `GoTo R 1` 之后再 `RecalcAll`（激活结果页才刷新缓存）。
- **结果页多子视图（Prism 11 重要）**：One-way ANOVA 的总结果和多重比较在同一个结果页的不同标签页。模板若保存时停在 Multiple comparisons 页，`GoTo R 1` 后 `ExportTable` 会导出多重比较而不是总表！
  - 必须显式：`GoTo V1` → `ExportTable`（ANOVA 总表）→ `GoTo V2` → `ExportTable`（Dunnett 多重比较表）。
- **ANOVA 摘要解析**：总表下方有 Brown-Forsythe / Bartlett's 方差齐性检验（也含 `P value` 行），解析时只截取 `ANOVA summary` 区段且不重复覆盖，避免把方差齐性检验 P 值覆盖掉主 ANOVA P 值。
- **t 检验结果**：`ExportTable` 导出的 t 检验表包含 `Unpaired t test` 段（`P value`、`P value summary`）和下方 `F test to compare variances`（也有 `P value`）——解析 t 检验 `P value` 时取主检验段第一个出现的值（脚本 `parse_ttest_result` 已处理）。

## 3. 配色 NC(12) 与导出参数
- `NC(12)` 是用户自定义配色，不在 Prism 11 内置配色列表里，调用 `ApplyColorScheme "NC(12)"` 会报 `Invalid name of the color scheme!` 中止脚本。默认不传 `--color-scheme`（模板图形对象已内嵌 `NC(12)` 颜色）。
- 默认最终**只交付 `.prism` 工程文件**（用户自己改图导出）；预览 PNG 只生成在暂存目录供 AI 用 `ViewImage` 核验星号与数据，绝不放进最终交付目录。
- `SetAxisLimits` 拒绝字面值 `0`，0 基线保留模板默认（不传 `--y-min`）。

## 4. 统计模板选择与多工作表合并（本 Skill 核心实现）
- **2 组不配对 t 检验模板（`assets/family_ttest.prism`）**：
  - 模板表内有 7 个 `<YColumn>` 容量，但分析只选中了 Column A 和 Column B 两个数据集，图上星号括号只连 A、B 两柱。
  - 运行时只填前 2 组数据、把 C–G 列值和标题**置空保留列节点（clear）**——实测 Prism 只画 2 根柱，t 检验正常计算 A vs B，结果与星号一致。
  - 建模板时已在 t-test Options 里取消勾选默认的 `Graph CI of difference between means (Estimation Plot)`，避免多生成估计图。参数 `analysisClass = T_TESTS_AND_NONPARAMETRIC`，`experimentalDesign = UNPAIRED_T_TEST`（Student 普通等方差 t 检验，`Two-tailed`）。
- **3–7 组 ANOVA 模板（`assets/family_anova.prism`）**：同理保留全部 7 列节点、多余尾列置空，Dunnett 只针对非空组比较，图上无多余空列括号。
- **为什么不能手改合并 `.prism` 的 `fenID` 或用普通 ZIP 覆盖合并**：`.prism` 内部对象通过 `fenID` 整数与 GUID 双重索引，手工 ZIP 合并会产生重复 `fenID`（导致 `GoTo G 2` 报 `No such sheet!`）或修改后卡在打开阶段。
- **最终采用 Prism 原生 `File → Merge...`（菜单命令 ID 111）顺序合并（仅多 Sheet 时需要）**：
  - **批量生成优化**：所有 Sheet 的单家族 `part_i.prism` 先由**同一个** Prism 会话生成——在一个 `.pzc` 中顺序执行 `SetPath "<part_i>" → Open "prepared.pzfx" → GoTo R 1 → RecalcAll → ExportTable → GoTo G 1 → ExportPNG → Save "part.prism"`，再切到下一个 part 目录；脚本末尾必须先 `SetPath` 回工作根目录再写 `finished.txt`。实测同一会话可连续 `Open/Save` 多个工程且各自独立，避免每个 Sheet 启动一次 Prism（5 表由 5 次启动降为 1 次）。
  - **单 Sheet 跳过 Merge**：只有 1 个 part 时它本身就是完整工程，直接进入标题规范化与最终保存，总会话数 2 次（批量生成 + 最终保存）；多 Sheet 时总会话数 3 次（批量生成 + 原生合并 + 最终保存）。
  - 宿主取 `part_1.prism` 副本，用 `scripts/win32_gui_merge.py` 打开 GUI Prism，依次对每个后续 `part_i.prism` 发 `WM_COMMAND 111` 并在 Merge 文件框里用**剪贴板真实 `Ctrl+V` 粘贴单个文件路径 + 回车**（注意：不能用 `SetWindowTextW` 写文件名框，Windows 文件框只认键盘真实输入/剪贴板；一次只能 Merge 一个文件，多选只会合第一个、其余另开窗口！）。
  - 用 `WM_COMMAND` 104 保存宿主后退出该 GUI 进程。
  - 合并后 Prism 自动把导入表的标题加 `Copy of ` 前缀；脚本随后在 `.prism` 的 JSON 里（`data/sheets/*/sheet.json` 的 `title` 及 `document.json` 的 `sheetAttributesMap` 标题字段，不动 `fenID`）把表名、图名、分析名统一改回精确 Sheet 名，再交给 Prism `Open` + 各结果页 `RecalcAll` + `Save` 重存一遍，保证干净原生且命名准确。

## 5. GUI 非阻塞操作铁律
- 绝不向 Prism 窗口发不带超时的同步 `SendMessageW`（跨线程消息若被中途强杀会让 Prism 主线程永久死锁 `Not Responding`）；所有消息读取用 `SendMessageTimeoutW(SMTO_ABORTIFHUNG)`。
- 所有坐标点击前调用 `SetProcessDPIAware()` 并重新获取实时窗口/按钮矩形（Windows 文件对话框的子控件句柄每次弹出都会变化）。
