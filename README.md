# wb-prism

一个用于 **WorkBuddy AI** 的用户级技能（Skill）：把 Western blot（WB）从 **ImageJ 灰度定量** 到 **分组数据整理** 再到 **GraphPad Prism 统计作图** 串成一条完整流水线。

它合并了原 `wb-densitometry`（WB 定量）与 `prism-plot`（Prism 作图）的能力，但以独立新技能的形式存在，原有两个技能可继续单独使用。

## 功能特点

- **固定 ImageJ 1.53e 定量流程**：原图反相 → 矩形 ROI → 上下边缘各 3 行均值作线性插值基线扣除局部背景 → 净积分光密度（Net IntDen）→ 目的蛋白 / 内参归一化。
- **先预览后定量**：先出带 ROI 框、泳道名和坐标的 `ROI预览_*.png`，用户确认位置后再正式跑 ImageJ。
- **分组由用户确认**：WB 跑完后列出“泳道 → 建议组名”和候选对照组，由用户确认或修改；不擅自猜分组、不默认第一组为对照。
- **自动整理成 Prism 可用的表**：把“一行一个泳道”的 WB 汇总表转成“一列一个组（列内是重复）”的绘图用 Excel；对照组强制放第一列。
- **默认使用内参归一化比值**：`目的蛋白 Net IntDen / 内参 Net IntDen`；也支持参考泳道相对值或指定任意数值列。
- **自动统计与动态星号**：2 组做普通不配对双尾 t 检验；3–7 组做 One-way ANOVA + Dunnett；图上由 Prism 原生绘制 `ns / * / ** / *** / ****`。
- **一次交付完整结果**：WB 结果 Excel、绘图整理 Excel、`.prism` 工程、方法学报告 `.md`、分组映射与 manifest。
- **纯标准库桥接与 Prism 流程**：`wb_to_prism.py` 与 `prism_plot.py` 不依赖 openpyxl / matplotlib / pywin32；只有 WB 预览/定量阶段需要 numpy + Pillow。

## 环境要求

- **Windows + WorkBuddy AI**。
- **ImageJ 1.x**：目录内需有 `ij.jar`（验证版本 1.53e）；默认自动查找 `D:\ImageJ`，也可在 `job.json` 中配置 `"imagej_home"` 或设置环境变量 `WB_IMAGEJ_HOME`。
- **GraphPad Prism 11**：默认 `C:\Graphpad prism 11\prism.exe`，也可传 `--prism-exe`。
- **Python**：
  - WB 预览/定量阶段：Python 3.7+，需 `numpy` 与 `Pillow`。
  - `wb_to_prism.py` / `prism_plot.py`：纯标准库，Python 3.7–3.13 均可。

## 安装方法（恢复/迁移到任意电脑）

本仓库根目录即为完整的技能文件夹内容（包含 `SKILL.md`）。

1. 下载本仓库（GitHub 页面点击 **Code → Download ZIP**，然后解压）。
2. 把整个 `wb-prism` 文件夹放到你的 WorkBuddy 用户技能目录：
   ```
   C:/Users/<你的用户名>/.workbuddy-ai/skills/wb-prism/
   ```
   确保文件路径为：
   ```
   C:/Users/<你的用户名>/.workbuddy-ai/skills/wb-prism/SKILL.md
   ```
3. 重启 WorkBuddy AI 使其加载技能。

## 使用方式

在 WorkBuddy 中新建任务对话，直接发送，例如：

> 用 wb-prism 技能帮我做 WB 定量并直接出 Prism 图。图片在 `D:/你的目录`，目的蛋白 SERCA2a，内参 β-actin，分子量范围 xxx–xxx kDa。先画 ROI 预览图给我确认，跑完后列泳道和分组让我确认。

### 流程拆解

1. **ROI 预览**（先确认位置）：
   ```powershell
   & "<PYTHON_WB>" "<SKILL_DIR>\scripts\run_wb.py" --config "<job.json>" --preview
   ```
2. **正式 WB 定量**：
   ```powershell
   & "<PYTHON_WB>" "<SKILL_DIR>\scripts\run_wb.py" --config "<job.json>"
   ```
   输出 `*_结果.xlsx`、`*_汇总.csv`、`*_方法学与结果.md` 与 `ImageJ原生Results/`。
3. **用户确认分组后写分组 JSON**（示例）：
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
4. **整理并生成 Prism 图**：
   ```powershell
   & "<PYTHON>" "<SKILL_DIR>\scripts\wb_to_prism.py" ^
     --wb-results "<实验目录>\output\<蛋白>_WB灰度分析_结果.xlsx" ^
     --grouping "<实验目录>\output\分组映射.json" ^
     --target-label "1.5S" ^
     --protein-name "SERCA2a" --control-name "β-actin" ^
     --output "<实验目录>\output"
   ```

`wb_to_prism.py` 常用参数：

| 参数 | 说明 |
|---|---|
| `--metric normalized` | 默认：内参归一化比值（目的蛋白 / 内参） |
| `--metric relative` | 以参考泳道为 1 的相对值 |
| `--column "..."` | 直接指定 WB 汇总表中的数值列 |
| `--target-label "1.5S"` | 多张目的蛋白曝光图时指定 label |
| `--protein-name` / `--control-name` | 用于生成默认 Y 轴标题 `<蛋白> / <内参>` |
| `--y-title "..."` | 显式指定 Y 轴标题 |
| `--skip-prism` | 只整理分组 Excel，不生成 Prism |
| `--output "..."` | 交付根目录 |

## 交付物

每次运行在 `--output` 下新建时间戳文件夹，包含：

- `<蛋白>_WB灰度分析_结果.xlsx`（WB 原始汇总副本）
- `<蛋白>_WB灰度分析_Prism整理表.xlsx`（一列一组，对照组第一列）
- `<蛋白>_WB灰度分析.prism`（带统计与星号的原生 Prism 工程）
- `<蛋白>_WB灰度分析_方法学与结果.md`（中英文方法学段落与结果）
- `<蛋白>_WB灰度分析_分组映射.json`、`*_manifest.json`

## 限制

- 统计模式支持 2–7 组，每组至少 2 个重复；1 组、>7 组或单重复组会报错。
- 各组重复数可以不等，短组末尾留空，Prism 按实际 n 计算。
- 多张目的蛋白曝光图时，每次作图需通过 `--target-label` 或 `--column` 指定其中一列；当前一次运行生成一张图。

## 仓库结构

```
wb-prism/
├── SKILL.md                          # WorkBuddy 技能入口与端到端 SOP
├── scripts/
│   ├── run_wb.py                     # WB 预览与 ImageJ 定量驱动（numpy + Pillow）
│   ├── ij_densitometry.js            # 固定 ImageJ 批处理脚本
│   ├── wb_to_prism.py                # WB 结果 → 分组整理 Excel → Prism 工程
│   ├── prism_plot.py                 # Prism 11 原生模板出图执行器
│   └── win32_gui_merge.py            # Prism 原生 Merge 非阻塞 GUI 驱动
├── assets/                           # Prism 原生模板
├── references/
│   ├── methods_and_parameters.md     # WB 固定算法、job.json 字段、ROI 经验
│   ├── pitfalls.md                   # Prism 脚本与合并踩坑清单
│   └── templates-and-stats.md        # Prism 模板与统计说明
├── examples/
│   └── grouping.example.json         # 分组 JSON 示例
├── THIRD_PARTY_NOTICES.txt           # 第三方声明（含 MIT 许可文本）
├── LICENSE
└── README.md
```

## 相关技能

- `wb-densitometry`：只做 ImageJ WB 定量，不生成 Prism 图。
- `prism-plot`：只做 Prism 统计作图，输入需是一列一组的数据表。

## License

**PolyForm Noncommercial License 1.0.0** — 允许用于科研、教学、个人等非商业用途（可自由使用、修改、分发）；**禁止商业用途**。详见 `LICENSE` 文件。

本技能中的 Prism 作图部分参考了 MIT 许可的 `Achuan-2/prism-plot`，原始 MIT 许可文本与本地改造说明见 `THIRD_PARTY_NOTICES.txt`。
