# WB 灰度定量固定方法参数与配置参考

## 1. 运行环境要求
- ImageJ：需 ImageJ 1.x（验证版本为 **ImageJ 1.53e**），文件夹内包含 `ij.jar`。`run_wb.py` 按顺序查找：`job.json` 中的 `"imagej_home"` → 环境变量 `WB_IMAGEJ_HOME` → `D:\ImageJ` → 其他常见路径。有自带 `jre\bin\java.exe` 就用自带的，否则回退到系统 PATH 中的 `java`。
- Python：Python 3（3.7+ 均可），需已安装 `numpy` 和 `Pillow`（不依赖 `openpyxl`/`matplotlib`，脚本已内置纯标准库 `.xlsx` 写出器）。优先用 PATH 中的 `python`，或 `py -3`。
- ImageJ 脚本：同目录下 `ij_densitometry.js`（Nashorn 批处理脚本，算法固定，不要修改其积分/背景逻辑）。

## 2. 固定算法（用户已确认复用）
1. 只读打开 8-bit 灰度 TIFF（白底黑带，像素亮度 255 = 纯白无信号）。重置标尺为单位像素（`Area` 以像素计）。
2. 原生反相 `ImageProcessor.invert()`：暗度 `D = 255 - I`。
3. 每个泳道一个矩形 ROI `[x, y, w, h]`（`ImagePlus.setRoi(x, y, w, h)`，覆盖像素 `[x, x+w)` × `[y, y+h)`）。
4. **线性谷底线背景扣除**：取 ROI 内最上方 3 行平均暗度 `mT`、最下方 3 行平均暗度 `mB`，第 `yy` 行（0 起）的基线暗度为 `mT + (mB - mT) * yy / (h - 1)`。
   **Net IntDen** = 逐行求和 `row_mean_darkness * w - w * baseline(y)`（即 ImageJ `getStatistics()` 的原生积分减去基线）。
5. **内参归一化**：每张目的蛋白曝光图 `目标 Net IntDen ÷ 内参 Net IntDen`。
6. 原生导出：`ImageJ原生Results_<label>.csv`（由 ImageJ `ResultsTable.saveAs` 直接生成，含 Area、Mean、IntDen（未扣背景）和 NetIntDen_LinearBG 列）。

## 3. 为什么必须走 run_wb.py（踩坑记录）
- **不要加 `-Djava.awt.headless=true`**：经典 ImageJ 1.53e 打开图像时会初始化 AWT 菜单栏，headless 下直接抛 `HeadlessException`；`-batch` 本身 + 脚本内不调 `show()` 就是完全离屏无窗口的。
- **不要在宏 `open("C:/...")` 里传正斜杠盘符路径**：会被当 URL 报 `unknown protocol: c` 并卡隐藏对话框。`run_wb.py` 用 Java API `Opener.openTiff` + 纯英文暂存目录完全规避。
- **Java 8 中文路径编码**：本机系统默认 GBK，直接传中文路径会乱码。`run_wb.py` 把所有输入 TIFF 以只读复制方式放进纯 ASCII 暂存目录 `C:\Users\Public\Documents\wb_ij_jobs\job_...`（命名为 `img_0.tif` 等），`ij_config.json` 也是 ASCII 路径，永不出现中文路径问题。
- 脚本末尾有 `finally { java.lang.System.exit(0); }` 且 Python 侧有 90 秒 `timeout`，保证批处理不会挂死或留孤儿 Java 进程。

## 4. job.json 配置格式（每次任务唯一需要写的东西）
```json
{
  "protein_name": "SERCA2a",
  "control_name": "β-actin",
  "lane_names": ["泳道1", "泳道2", "泳道3"],
  "reference_lane": "泳道1",
  "target_images": [
    {"path": "D:/.../ATP2A2-1.5S.Tif", "label": "1.5S"},
    {"path": "D:/.../ATP2A2-2S.Tif", "label": "2S"}
  ],
  "control_image": {"path": "D:/.../actin-12s.Tif", "label": "12S"},
  "target_rois": [[348, 483, 89, 118], [445, 477, 95, 121], [548, 475, 94, 120]],
  "target_rois_by_label": {
    "2S": [[348, 483, 89, 118], [445, 477, 95, 121], [548, 475, 94, 120]]
  },
  "control_rois": [[272, 476, 101, 78], [379, 470, 97, 78], [482, 466, 100, 78]],
  "output_dir": "C:/.../output_dir"
}
```
说明：
- `target_rois` 为 `[x, y, 宽w, 高h]` 列表，顺序对应 `lane_names`。
- 多张目的蛋白曝光图默认共用 `target_rois`；如果某张图位置略偏，用可选键 `target_rois_by_label` 对特定 `label` 单独指定。
- **上下半膜（目的带与内参）分开成像时，膜在成像仪上的位置可能不同**（例如实测内参膜曾整体左移 55–60 px），因此 `control_rois` 必须在内参原图上重新测量定位，默认套用 `target_rois` 只在确认两膜完全对齐时才能用。
- `target_images` 只有 1 张也可以；`control_image` / `control_rois` 可省略则不做归一化只输出积分灰度。

## 5. 泳道 ROI 定位经验（供每次新任务选框参考）
- 先确认 Marker 预染带（白光 `-m` 图）与 ECL 图的配准关系（常零像素偏移，但应做一次互相关验证），换算 80–115 kDa 或其他目标分子量区间，注意膜倾斜（可从膜上下裁切边拟合斜率校正）。
- 框高度取相邻非特异带与目标带之间的自然波谷（线性谷底线背景法要求上下沿落在谷底上，积分最准）。
- 框宽度覆盖条带全部左右边缘再加约 8 px 余量（避免切掉边缘），但不要越过泳道间隙中心与相邻泳道重叠。
- 每次正式积分前必须先生成预览图给用户确认位置（用户明确重视这一步）。
