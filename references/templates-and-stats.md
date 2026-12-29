# 模板与多表工程合并说明

## 1. 内置模板清单（均内置 `NC(12)` 配色与统一新格式星号）
- `assets/family_ttest.prism`：**1 数据表（7 YColumn 容量）+ 1 柱状图 + 1 个 Unpaired t test 分析**（分析绑定 A、B 两列）。
  - `parameters.json`：`analysisClass="T_TESTS_AND_NONPARAMETRIC"`，`experimentalDesign="UNPAIRED_T_TEST"`，`pValueTailType="P_VALUE_TWO_TAILED"`。
  - 星号格式：`Format Pairwise Comparisons` 中 `Plot` 选第 3 个短横线样式、`Thickness=1/2 pt`、黑色实线、`Asterisks size=9`、`Distance from line to label=0.15 cm`。
- `assets/family_anova.prism`：**1 数据表 + 1 柱状图 + 1 个 One-way ANOVA (Dunnett, Control vs Column A) 分析** + 同款格式动态星号。
- 纯绘图模板 `default_bar_template.pzfx` 与 `multi_sheet_template.pzfx` 无内置统计（`Results` 下只有 `New Analysis...`）。

## 2. 为什么只交付 `.prism`
用户需要在 Prism 里自行打开工程微调图形再导出图片。本 Skill 的所有模式只把最终 `.prism` 复制到输出目录（每次独立时间戳子文件夹，互不覆盖）；核验用的预览 PNG 和统计文本只留在后台暂存目录，通过 stdout JSON 的路径字段提供给 AI 做 `ViewImage` 检查与数值汇报。

## 3. 对照组换位与 2 组 t 检验说明
- 2 组数据时把用户指定的对照组放在 Column A（组 A）、另一组放在 Column B（组 B），t 检验计算 `组A vs 组B`（结果表 `Mean of group A/B` 对应列名有标明，AI 汇报时按列名对应均值，不混顺序）。图上星号表示两组间差异显著性，对照组排在最左。
- 3～7 组时 Dunnett 以 Column A 为对照（放置指定对照组），图上显示各组相对对照组的比较括号和星号。

## 4. 扩展限制与维护提示
- 组数上限为每表 7 组（单表统计支持 2～7 组；Excel 多表统计每个 Sheet 支持 2～7 组且工作表数量受原生 Merge 时长影响，建议 ≤10～15 张，太多时可分批并先告知耗时）。
- `plot-excel` 纯绘图默认模板限制 8 张 Sheet；如需更多纯绘图 Sheet，可用 `DuplicateFamily` 扩充多表模板或分多个工程。
- `plot-excel --stats` 的多 Sheet 工程使用 GUI 原生 Merge（单 Sheet 自动跳过 Merge）；执行期间若用户自己打开别的 Prism 窗口并操作可能干扰焦点；脚本已对宿主窗口句柄精确定位和消息定向发送，仍建议运行期间不手动操作桌面。
- 多 Sheet 的单表 part 在同一个 Prism 会话内批量生成，单 Sheet 共 2 次会话、多 Sheet 共 3 次会话（批量生成 + 原生合并 + 最终保存），具体会话数见输出 JSON 的 `pipeline` 字段。

## 5. 纯标准库解析说明
- `.xlsx`：标准库 `zipfile` + XML 读取共享字符串/内联字符串/缓存公式值，不依赖 openpyxl。
- `.prism`：`zipfile` 读取 `document.json` 与 `analyses/*/parameters.json` 做模板预检（ANOVA 校验 `ONE_WAY_ANOVA`+`DUNNET`、t 检验校验 `T_TESTS_AND_NONPARAMETRIC`+`UNPAIRED_T_TEST`），修改 `sheet.json` 中的纯文本 `title` 字段前均已实测不影响 Prism 打开和重算。
