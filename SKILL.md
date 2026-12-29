---
name: wb-prism
description: 'Western blot 从 ImageJ 灰度定量到 GraphPad Prism 统计作图的端到端技能。复用固定 ImageJ 1.53e 线性谷底线背景扣除流程完成 WB 条带定量与内参归一化，按用户确认的泳道分组整理成“一列一组”的绘图数据，再自动生成带 t 检验或 One-way ANOVA + Dunnett 动态星号的 Prism 11 工程。适用于“WB 定量后直接出 Prism 图”“WB 结果整理并做统计”“从 WB 图片到柱状散点图”等需求。'
description_zh: "WB 灰度定量 + 分组整理 + Prism 统计作图一体化（ImageJ 1.53e → Excel → Prism 11）"
agent_created: true
---

# WB 定量 → 分组整理 → Prism 统计作图（一体化）

## 定位
本技能把原 `wb-densitometry` 与 `prism-plot` 串成一条流水线，原有两个技能保持不动。固定分工：

1. **ImageJ 1.53e**：按已验证的固定算法测 Net IntDen、内参归一化，输出 WB 结果 Excel/CSV/方法学报告。
2. **`scripts/wb_to_prism.py`**：按用户确认的分组，把“一行一个泳道”的 WB 结果整理成“一列一个组（列内为重复）”的绘图用 Excel，并调用 Prism 流程出图。
3. **Prism 11**：单 Sheet 时 2 次会话、多 Sheet 时 3 次会话，生成带统计星号的原生 `.prism` 工程。

**禁止**把 WB 原始汇总表直接交给 `prism_plot.py plot-excel --stats`：WB 表是一行一个泳道、多列指标，直接画会把指标当组、把泳道当重复。必须经过 `wb_to_prism.py` 整理。

## 硬性规则

1. **WB 算法固定**：只允许改图片路径、泳道名、ROI 坐标、蛋白名/内参名、输出目录；不得改 `ij_densitometry.js` 的积分/背景扣除公式。
2. **ROI 先预览再正式跑**：除用户明确说“不用确认直接跑”，必须先 `--preview` 展示 ROI 预览图，用户确认后才正式定量。
3. **分组必须由用户确认**：WB 跑完后，AI 读取汇总表，列出“泳道 → 建议组名”和候选对照组，用提问工具让用户确认或修改。**不得默认第一列/第一组为对照组，不得擅自按泳道名猜分组。**
4. **默认作图指标**：`内参归一化比值`（目的蛋白 Net IntDen / 内参 Net IntDen）。用户明确要参考泳道相对值时用 `--metric relative`，或 `--column` 指定列。
5. **对照组强制门禁**：统计必须知道对照组；2 组做普通不配对双尾 t 检验，3–7 组做 One-way ANOVA + Dunnett；每组至少 2 个重复；组数不足 2 或超过 7 直接报错说明。
6. **交付物**：WB 结果 Excel + 绘图整理 Excel + `.prism` 工程 + 方法学报告 `.md`。最终 `.prism` 只保留一个，预览 PNG 仅用于 AI 核验，不放进交付目录。
7. **原始图像只读**：不移动、重命名、删除用户原图或原始结果。任务结束按用户习惯询问是否清理暂存目录，只给清单和命令模板，不自行删除。

## 资源位置
`<SKILL_DIR>` 为本 `SKILL.md` 所在目录（本机通常为 `C:\Users\<用户名>\.workbuddy-ai\skills\wb-prism`）。

| 文件 | 用途 |
|---|---|
| `scripts/run_wb.py` | WB 定量主驱动（`--preview` 画 ROI 预览；正式模式出 Excel/CSV/报告），需 Python 带 numpy + Pillow |
| `scripts/ij_densitometry.js` | 固定 ImageJ 批处理脚本，由 `run_wb.py` 调用 |
| `scripts/wb_to_prism.py` | WB 结果 → 分组整理 Excel → Prism 工程（纯标准库，自动调用同目录 `prism_plot.py`） |
| `scripts/prism_plot.py`、`scripts/win32_gui_merge.py` | Prism 11 原生模板出图与多表原生合并（纯标准库） |
| `assets/family_ttest.prism`、`assets/family_anova.prism` | 2 组 t 检验 / 3–7 组 ANOVA+Dunnett 模板（内嵌 NC(12) 配色与动态星号） |
| `references/methods_and_parameters.md` | WB 固定算法、job.json 字段、ROI 定位经验 |
| `references/pitfalls.md`、`references/templates-and-stats.md` | Prism 脚本/合并踩坑与模板说明 |

环境：ImageJ 1.53e 默认 `D:\ImageJ`；Prism 11 默认 `C:\Graphpad prism 11\prism.exe`；暂存目录 `C:\Users\Public\Documents\wb_ij_jobs` 与 `C:\Users\Public\Documents\prism_skill_work`。Python：WB 阶段优先用带 numpy/Pillow 的解释器（如 `py -3` 或本机 Python 3.7）；`wb_to_prism.py` 与 `prism_plot.py` 为纯标准库，3.7–3.13 均可。

## 标准流程

### 第 1 步：确认 WB 输入与 ROI
1. 只读确认目的蛋白图、内参图、曝光标签、泳道从左到右名称、分子量范围。
2. 写 `job.json`（字段见 `references/methods_and_parameters.md`），`output_dir` 指向本次实验目录，例如 `<实验目录>/output`。
3. 先预览：
   ```powershell
   & "<PYTHON_WB>" "<SKILL_DIR>\scripts\run_wb.py" --config "<job.json>" --preview
   ```
   用 `present_files` 展示 `ROI预览_*.png`，根据反馈调整 ROI，直到用户确认。

### 第 2 步：正式 WB 定量
```powershell
& "<PYTHON_WB>" "<SKILL_DIR>\scripts\run_wb.py" --config "<job.json>"
```
输出目录会得到：`<蛋白>_WB灰度分析_结果.xlsx`、`_汇总.csv`、`_方法学与结果.md`、`ImageJ原生Results/`。检查饱和像素比例与多曝光线性，按原 WB 技能规则汇报。

### 第 3 步：确认分组（必做）
读取 `*_汇总.csv` 的泳道与归一化列，向用户展示一张简表（泳道、所选指标值、建议组名），并确认：

- 每个泳道属于哪个组（组名可自定义，如 Control、DrugA、DrugB）；
- 哪个组是对照组；
- 多张目的蛋白曝光图时用哪个 `label`（如 `1.5S` 或 `2S`）；
- Y 轴标题是否需要指定（默认 `<目的蛋白> / <内参>`）。

确认后写分组 JSON，例如：
```json
{
  "control_group": "Control",
  "groups": {
    "泳道1": "Control", "泳道2": "Control", "泳道3": "Control",
    "泳道4": "DrugA", "泳道5": "DrugA",
    "泳道6": "DrugB", "泳道7": "DrugB"
  }
}
```
也支持与泳道顺序一致的列表：`{"control_group":"Control","groups":["Control","Control","DrugA","DrugA"]}`。

### 第 4 步：一键整理并出 Prism 图
```powershell
& "<PYTHON>" "<SKILL_DIR>\scripts\wb_to_prism.py" ^
  --wb-results "<实验目录>\output\<蛋白>_WB灰度分析_结果.xlsx" ^
  --grouping "<实验目录>\output\分组映射.json" ^
  --target-label "1.5S" ^
  --protein-name "SERCA2a" --control-name "β-actin" ^
  --output "<实验目录>\output"
```
常用可选参数：
- `--metric normalized`（默认，内参归一化）或 `--metric relative`（以参考泳道为 1）；或 `--column "2S/内参(归一化)"` 精确指定。
- `--y-title "..."` 覆盖默认 Y 轴标题。
- `--sheet-name "WB_plot"` 覆盖 Prism 表/图名（默认 `WB_<target-label>`）。
- `--skip-prism` 只整理分组 Excel，不出 Prism。
- `--prism-exe`、`--timeout` 透传给 Prism 流程。

脚本会在 `--output` 下新建时间戳文件夹，放入：WB 原始 Excel/CSV/报告副本、`*_Prism整理表.xlsx`（第一列对照组）、`*_分组映射.json`、`<蛋白>_WB灰度分析.prism`、`*_manifest.json`。

### 第 5 步：QC 与交付（不可省）
1. 用 `ViewImage` 查看 `manifest` 的 `preview_pngs_for_qc`。
2. 核对：柱数与组名一致、对照组在最左、每组散点数等于重复数、括号星号/`ns` 与 `prism_manifest.sheets_stats[0].stats` 完全一致。
3. 核对 `groups` 中各组均值/重复数与图上散点一致；重复数不等时确认空位没有画成 0。
4. 用 `present_files` 交付：WB 结果 Excel、`*_Prism整理表.xlsx`、`.prism`、方法学报告 `.md`。汇报分析类型、对照组、主要显著性结果和任何警告（如重复数不等、默认选了第一张曝光图）。

## 分组/指标选择细节
- 默认 `normalized` 会在表头中找含“内参”和“归一化”且不含“相对值”的列，例如 `1.5S/内参(归一化)`。有多列时必须用 `--target-label` 或 `--column` 指定，否则默认第一列并在 `warnings` 提示。
- `relative` 找含“相对值”的列（要求 WB 配置提供了 `control_image`）。
- 组列顺序：对照组强制第一列，其余按首次出现顺序。组内按泳道顺序；各组重复数不等时短组末尾留空，Prism 按实际 n 计算。
- 限制：统计模式 2–7 组、每组 ≥2 个重复；1 组、>7 组或单重复组会报错，需调整分组或改用纯绘图流程（本技能未封装纯绘图入口，可显式调用 `prism_plot.py plot-excel`，但需自行准备一列一组的表）。
