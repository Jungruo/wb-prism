# -*- coding: utf-8 -*-
"""
Reusable WB densitometry runner wrapping fixed ImageJ 1.53e script (ij_densitometry.js).
Compatible with Python 3.7 (numpy + Pillow only).

Usage:
  python run_wb.py --config job.json --preview   # draw ROI preview overlays only (no ImageJ run)
  python run_wb.py --config job.json             # run ImageJ 1.53e batch and export deliverables

Only ROI positions ([x, y, w, h]) and input/output paths change between tasks.
Algorithm is fixed and identical to the validated SERCA2a/ATP2A2 analysis.
"""
from __future__ import print_function
import argparse
import csv
import glob
import io
import json
import os
import shutil
import subprocess
import sys
import time
import zipfile
from xml.sax.saxutils import escape

import numpy as np
from PIL import Image, ImageDraw, ImageFont

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
IJ_JS_SRC = os.path.join(SCRIPT_DIR, "ij_densitometry.js")
STAGING_ROOT = r"C:\Users\Public\Documents\wb_ij_jobs"


def ensure_dir(p):
    if p and not os.path.isdir(p):
        os.makedirs(p)


def resolve_job(cfg):
    lanes_n = None
    t_rois = cfg["target_rois"]
    lanes_n = len(t_rois)
    lane_names = cfg.get("lane_names") or [u"泳道%d" % (i + 1) for i in range(lanes_n)]
    if len(lane_names) != lanes_n:
        raise ValueError("lane_names count (%d) must equal number of ROIs (%d)" % (len(lane_names), lanes_n))

    out_dir = cfg["output_dir"]
    images = []
    override = cfg.get("target_rois_by_label") or {}
    for k, t in enumerate(cfg["target_images"]):
        label = t["label"]
        rois = override.get(label, t_rois)
        images.append({
            "src": None,
            "orig_path": t["path"],
            "tag": "Target_%d" % k,
            "label": label,
            "kind": "target",
            "rois": [[int(v) for v in r] for r in rois],
            "lane_names": lane_names,
        })
    c_img = cfg.get("control_image")
    if c_img:
        c_rois = cfg.get("control_rois") or t_rois
        images.append({
            "src": None,
            "orig_path": c_img["path"],
            "tag": "Control_0",
            "label": c_img.get("label", u"内参"),
            "kind": "control",
            "rois": [[int(v) for v in r] for r in c_rois],
            "lane_names": lane_names,
        })
    return out_dir, images


def get_font(size):
    for p in [r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"]:
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()


def draw_preview(out_dir, images, lane_names):
    prev_dir = os.path.join(out_dir, u"ROI预览图")
    ensure_dir(prev_dir)
    saved = []
    f_title = get_font(20)
    f_small = get_font(15)
    for im_info in images:
        arr = np.array(Image.open(im_info["orig_path"]))
        if arr.ndim == 3:
            arr = arr[:, :, 0]
        # Display stretch for visibility on copy only (original untouched)
        lo, hi = float(np.percentile(arr, 1)), float(np.percentile(arr, 99.5))
        if hi <= lo:
            lo, hi = float(arr.min()), float(arr.max())
        norm = np.clip((arr.astype(np.float64) - lo) / max(hi - lo, 1) * 255.0, 0, 255).astype(np.uint8)
        im = Image.fromarray(norm).convert("RGB")
        # crop loosely around ROIs + margin so detail is large
        xs = [r[0] for r in im_info["rois"]] + [r[0] + r[2] for r in im_info["rois"]]
        ys = [r[1] for r in im_info["rois"]] + [r[1] + r[3] for r in im_info["rois"]]
        x0 = max(0, min(xs) - 110)
        x1 = min(im.width, max(xs) + 50)
        y0 = max(0, min(ys) - 90)
        y1 = min(im.height, max(ys) + 50)
        crop = im.crop((x0, y0, x1, y1))
        canvas = Image.new("RGB", (crop.width, crop.height + 90), (255, 255, 255))
        canvas.paste(crop, (0, 70))
        dr = ImageDraw.Draw(canvas)
        title = u"%s（%s） ROI 预览 — 请确认框位置" % (im_info["label"], os.path.basename(im_info["orig_path"]))
        dr.text((8, 10), title, fill=(0, 0, 0), font=f_title)
        colors = [(0, 105, 225), (0, 155, 85), (200, 80, 0)]
        for i, r in enumerate(im_info["rois"]):
            rx, ry, rw, rh = r
            col = (0, 105, 225) if im_info["kind"] == "target" else (0, 155, 85)
            bx0, by0, bx1, by1 = rx - x0, ry - y0 + 70, rx + rw - x0, ry + rh - y0 + 70
            dr.rectangle([bx0, by0, bx1, by1], outline=col, width=3)
            cxm = (bx0 + bx1) / 2.0
            dr.text((cxm - 24, 45), lane_names[i], fill=(20, 20, 20), font=f_small)
            # ROI text below box on two compact lines to avoid overlap
            dr.text((cxm - 26, by1 + 4), u"%d,%d" % (rx, ry), fill=(90, 90, 90), font=f_small)
            dr.text((cxm - 24, by1 + 21), u"%d×%d" % (rw, rh), fill=(90, 90, 90), font=f_small)
        fn = u"ROI预览_%s.png" % im_info["label"].replace(u"/", u"_")
        fp = os.path.join(prev_dir, fn)
        canvas.save(fp)
        saved.append(fp)
    return saved


def quantify_saturation(arr, box):
    x, y, w, h = box
    roi = arr[y:y + h, x:x + w]
    return float(np.mean(roi <= 0.0)) * 100.0, int(roi.min())


# ---------- Minimal XLSX writer (stdlib only) ----------
def col_letter(idx0):
    s, n = u"", idx0 + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


STYLES_XML = u'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>
</styleSheet>'''


def sheet_xml(rows, widths=None):
    out = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           u'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
    if widths:
        out.append(u'<cols>')
        for i, w in enumerate(widths):
            out.append(u'<col min="%d" max="%d" width="%.1f" customWidth="1"/>' % (i + 1, i + 1, w))
        out.append(u'</cols>')
    out.append(u'<sheetData>')
    for r_i, row in enumerate(rows):
        out.append(u'<row r="%d">' % (r_i + 1))
        for c_i, val in enumerate(row):
            if val is None or val == u"":
                continue
            ref = u"%s%d" % (col_letter(c_i), r_i + 1)
            st = u' s="1"' if r_i == 0 else u''
            if isinstance(val, (int, float)):
                out.append(u'<c r="%s"%s><v>%.6f</v></c>' % (ref, st, float(val)))
            else:
                out.append(u'<c r="%s" t="inlineStr"%s><is><t>%s</t></is></c>' % (ref, st, escape(str(val))))
        out.append(u'</row>')
    out.append(u'</sheetData></worksheet>')
    return "".join(out).encode("utf-8")


def write_xlsx(path, sheets):
    ct = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          u'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
          u'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          u'<Default Extension="xml" ContentType="application/xml"/>',
          u'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
          u'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    wb = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          u'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>']
    rels = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            u'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i, (name, _, _) in enumerate(sheets):
        ct.append(u'<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % (i + 1))
        wb.append(u'<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(name[:28]), i + 1, i + 1))
        rels.append(u'<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i + 1, i + 1))
    ct.append(u'</Types>')
    wb.append(u'</sheets></workbook>')
    rels.append(u'<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' % (len(sheets) + 1))
    rels.append(u'</Relationships>')
    root_rels = u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(ct).encode("utf-8"))
        z.writestr("_rels/.rels", root_rels.encode("utf-8"))
        z.writestr("xl/workbook.xml", "".join(wb).encode("utf-8"))
        z.writestr("xl/_rels/workbook.xml.rels", "".join(rels).encode("utf-8"))
        z.writestr("xl/styles.xml", STYLES_XML.encode("utf-8"))
        for i, (_, rows, widths) in enumerate(sheets):
            z.writestr("xl/worksheets/sheet%d.xml" % (i + 1), sheet_xml(rows, widths))


def find_imagej(imagej_home=None):
    """Locate ImageJ installation folder containing ij.jar. Returns (java_exe, ij_jar)."""
    cands = []
    if imagej_home:
        cands.append(imagej_home)
    env_home = os.environ.get("WB_IMAGEJ_HOME")
    if env_home:
        cands.append(env_home)
    cands.append(r"D:\ImageJ")  # default used on owner's machine
    for p in [r"C:\ImageJ", r"C:\Program Files\ImageJ",
              os.path.expanduser(r"~\ImageJ"), os.path.expanduser(r"~\Desktop\ImageJ"),
              os.path.expanduser(r"~\Downloads\ImageJ")]:
        cands.append(p)
    for pattern in [r"D:\*ImageJ*", r"C:\*ImageJ*", r"C:\Program Files\*ImageJ*", r"C:\Program Files (x86)\*ImageJ*"]:
        try:
            cands.extend(sorted(glob.glob(pattern)))
        except Exception:
            pass

    seen = set()
    for home in cands:
        if not home:
            continue
        home_norm = os.path.normpath(home)
        if home_norm.lower() in seen:
            continue
        seen.add(home_norm.lower())
        jar = os.path.join(home_norm, "ij.jar")
        if os.path.isfile(jar):
            jre_java = os.path.join(home_norm, "jre", "bin", "java.exe")
            if os.path.isfile(jre_java):
                return jre_java, jar
            sys_java = shutil.which("java")
            if sys_java:
                return sys_java, jar
    raise RuntimeError(
        u"未找到 ImageJ（含 ij.jar）。请先安装 ImageJ 1.53e（或兼容的 ImageJ 1.x），"
        u"或在 job.json 中添加 \"imagej_home\": \"你的ImageJ文件夹路径\"，"
        u"或设置环境变量 WB_IMAGEJ_HOME。"
    )


def run_imagej(images, imagej_home=None):
    ij_java, ij_jar = find_imagej(imagej_home)
    ensure_dir(STAGING_ROOT)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    staging = os.path.join(STAGING_ROOT, u"job_%s_%d" % (stamp, os.getpid()))
    ensure_dir(staging)

    shutil.copyfile(IJ_JS_SRC, os.path.join(staging, "ij_densitometry.js"))
    ij_cfg_images = []
    for idx, im_info in enumerate(images):
        src_name = "img_%d.tif" % idx
        shutil.copyfile(im_info["orig_path"], os.path.join(staging, src_name))
        ij_cfg_images.append({
            "src": src_name,
            "tag": im_info["tag"],
            "label": im_info["label"],
            "rois": im_info["rois"],
            "lane_names": im_info["lane_names"],
        })
    with io.open(os.path.join(staging, "ij_config.json"), "w", encoding="utf-8") as f:
        f.write(json.dumps({"images": ij_cfg_images}, ensure_ascii=False))

    cmd = [
        ij_java, "-Dfile.encoding=UTF-8", "-Dsun.jnu.encoding=UTF-8",
        "-jar", ij_jar, "-batch", os.path.join(staging, "ij_densitometry.js")
    ]
    stdout_p = os.path.join(staging, "java_stdout.txt")
    stderr_p = os.path.join(staging, "java_stderr.txt")
    with open(stdout_p, "wb") as fo, open(stderr_p, "wb") as fe:
        p = subprocess.Popen(cmd, cwd=staging, stdout=fo, stderr=fe)
        try:
            p.wait(timeout=90)
        except subprocess.TimeoutExpired:
            p.kill()
            raise RuntimeError("ImageJ batch timed out after 90s; staging dir: " + staging)

    done_p = os.path.join(staging, "DONE.txt")
    err_p = os.path.join(staging, "ERROR.txt")
    if not os.path.exists(done_p):
        err_txt = io.open(err_p, encoding="utf-8").read() if os.path.exists(err_p) else "No DONE.txt produced"
        raise RuntimeError("ImageJ failed: " + err_txt + " (staging: %s)" % staging)

    with io.open(done_p, encoding="utf-8") as f:
        done_txt = f.read().strip()
    ij_version = done_txt.replace("ALL_DONE with ImageJ", "").strip()

    ij_out_dir = os.path.join(staging, "ij_out")
    results = {}
    native_files = []
    for im_info in images:
        tag = im_info["tag"]
        det_p = os.path.join(ij_out_dir, tag + "_IJ_detail.csv")
        with io.open(det_p, "r", encoding="utf-8") as f:
            results[tag] = list(csv.DictReader(f))
        src_rt = os.path.join(ij_out_dir, tag + "_native_ResultsTable.csv")
        native_files.append((src_rt, u"ImageJ原生Results_%s.csv" % im_info["label"]))
    return staging, ij_version, results, native_files


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", required=True)
    ap.add_argument("--preview", action="store_true")
    args = ap.parse_args()

    with io.open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    out_dir, images = resolve_job(cfg)
    ensure_dir(out_dir)

    for im_info in images:
        if not os.path.exists(im_info["orig_path"]):
            raise RuntimeError("Input image not found: " + im_info["orig_path"])

    if args.preview:
        saved = draw_preview(out_dir, images, images[0]["lane_names"])
        print(json.dumps({"preview_files": saved}, ensure_ascii=False, indent=2))
        return

    staging, ij_version, results, native_files = run_imagej(images, cfg.get("imagej_home"))

    # Copy native Results CSVs produced by ImageJ directly
    nat_dir = os.path.join(out_dir, u"ImageJ原生Results")
    ensure_dir(nat_dir)
    for src_p, dst_name in native_files:
        shutil.copyfile(src_p, os.path.join(nat_dir, dst_name))

    protein = cfg.get("protein_name", u"目的蛋白")
    ctrl_name = cfg.get("control_name", u"β-actin")
    lane_names = images[0]["lane_names"]
    n_lanes = len(lane_names)
    t_imgs = [im for im in images if im["kind"] == "target"]
    c_img = [im for im in images if im["kind"] == "control"][0] if any(im["kind"] == "control" for im in images) else None

    t_net = {}
    for im in t_imgs:
        rows = results[im["tag"]]
        t_net[im["label"]] = [float(rows[i]["Net_IntDen_LinearValleyBG"]) for i in range(n_lanes)]
    c_net = [float(results[c_img["tag"]][i]["Net_IntDen_LinearValleyBG"]) for i in range(n_lanes)] if c_img else None

    primary_label = t_imgs[0]["label"]
    norm = {}
    if c_net is not None:
        for im in t_imgs:
            lbl = im["label"]
            norm[lbl] = [t_net[lbl][i] / c_net[i] for i in range(n_lanes)]
    ref_lane = cfg.get("reference_lane")
    ref_idx = lane_names.index(ref_lane) if (ref_lane and ref_lane in lane_names) else 0
    rel_primary = [norm[primary_label][i] / norm[primary_label][ref_idx] for i in range(n_lanes)] if c_net is not None else []

    # Summary headers & rows
    sum_headers = [u"泳道"]
    for im in t_imgs:
        sum_headers.append(u"%s积分灰度(Net IntDen)" % im["label"])
    if c_net is not None:
        sum_headers.append(u"内参(%s)积分灰度(Net IntDen)" % c_img["label"])
        for im in t_imgs:
            sum_headers.append(u"%s/内参(归一化)" % im["label"])
        sum_headers.append(u"相对值(%s/内参, 以%s为1)" % (primary_label, lane_names[ref_idx]))

    sum_rows = [sum_headers]
    for i in range(n_lanes):
        row = [lane_names[i]]
        for im in t_imgs:
            row.append(round(t_net[im["label"]][i], 2))
        if c_net is not None:
            row.append(round(c_net[i], 2))
            for im in t_imgs:
                row.append(round(norm[im["label"]][i], 4))
            row.append(round(rel_primary[i], 4))
        sum_rows.append(row)

    # Detail sheet
    det_headers = [u"图像标签", u"泳道", u"X", u"Y", u"宽(px)", u"高(px)", u"未扣背景IntDen", u"平均反相亮度", u"上沿背景", u"下沿背景", u"Net IntDen", u"原图亮度=0像素占比(%)"]
    det_rows = [det_headers]
    for im in images:
        arr = np.array(Image.open(im["orig_path"])).astype(np.float64)
        for i, r in enumerate(results[im["tag"]]):
            box = im["rois"][i]
            zpct, _ = quantify_saturation(arr, box)
            det_rows.append([
                im["label"], lane_names[i], int(r["X"]), int(r["Y"]), int(r["Width"]), int(r["Height"]),
                float(r["IntDen_Raw"]), float(r["Mean_Inverted"]), float(r["BG_Top3rows"]), float(r["BG_Bot3rows"]),
                float(r["Net_IntDen_LinearValleyBG"]), round(zpct, 3)
            ])

    base_name = u"%s_WB灰度分析" % protein
    write_xlsx(os.path.join(out_dir, base_name + u"_结果.xlsx"), [
        (u"汇总与归一化", sum_rows, [12] + [22] * (len(sum_headers) - 1)),
        (u"ROI与背景明细", det_rows, [12, 10, 8, 8, 8, 8, 16, 14, 12, 12, 16, 22]),
    ])

    with io.open(os.path.join(out_dir, base_name + u"_汇总.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        for r in sum_rows:
            w.writerow(r)

    # Methods report
    md_path = os.path.join(out_dir, base_name + u"_方法学与结果.md")
    cn_method = (
        u"采用 ImageJ 软件（版本 %s，美国国立卫生研究院，National Institutes of Health, NIH, USA）对化学发光条带图像进行灰度定量分析。"
        u"将原始 8-bit 灰度图反相（Invert），使条带信号强度与黑度成正比；在目的蛋白 %s 条带及内参 %s 条带处按泳道分别绘制矩形感兴趣区域（ROI）。"
        u"以各 ROI 上、下边缘各 3 行像素的平均强度作线性插值作为局部背景基线，对基线以上信号进行积分，得到扣除局部背景后的净积分光密度"
        u"（Net Integrated Density, Net IntDen）。以 %s 的 Net IntDen 与 %s 的 Net IntDen 之比计算归一化蛋白表达水平。"
        % (ij_version, protein, ctrl_name, protein, ctrl_name)
    )
    en_method = (
        u"Band densitometry was performed using ImageJ software (version %s, National Institutes of Health, Bethesda, MD, USA). "
        u"Original 8-bit grayscale TIFF images were inverted so that signal intensity increased with band darkness. "
        u"Rectangular regions of interest (ROIs) were drawn individually over each lane around the target %s band and the loading control %s band. "
        u"Local background was subtracted by linear interpolation between the mean intensities of the three rows at the top and bottom edges of each ROI, "
        u"and background-subtracted integrated density (Net Integrated Density, Net IntDen) was calculated by summing signal intensities above this baseline. "
        u"Normalized protein levels were calculated as the ratio of %s Net IntDen to %s Net IntDen."
        % (ij_version, protein, ctrl_name, protein, ctrl_name)
    )
    lines = [
        u"# %s WB 灰度定量分析报告（ImageJ %s）" % (protein, ij_version),
        u"",
        u"- 运行方式：ImageJ 官方批处理（`java -jar ij.jar -batch`），全部灰度值由 ImageJ 原生 `getStatistics` 测得。",
        u"- 原生 Results 表位置：`ImageJ原生Results/` 子目录（由 ImageJ `ResultsTable.saveAs` 直接输出）。",
        u"- 本次任务暂存目录（含配置与运行日志）：`%s`" % staging,
        u"",
        u"## 汇总结果",
        u"",
        u"| " + u" | ".join(sum_headers) + u" |",
        u"|" + u"---|" * len(sum_headers),
    ]
    for r in sum_rows[1:]:
        lines.append(u"| " + u" | ".join(str(x) for x in r) + u" |")
    lines += [u"", u"## 方法学表述（可直接用于论文/汇报）", u"", u"### 中文", u"", u"> " + cn_method, u"", u"### English", u"", u"> " + en_method]
    with io.open(md_path, "w", encoding="utf-8") as f:
        f.write(u"\n".join(lines) + u"\n")

    summary_out = {
        "imagej_version": ij_version,
        "xlsx": os.path.join(out_dir, base_name + u"_结果.xlsx"),
        "csv": os.path.join(out_dir, base_name + u"_汇总.csv"),
        "report": md_path,
        "native_dir": nat_dir,
        "staging_dir": staging,
        "summary_rows": sum_rows,
    }
    print(json.dumps(summary_out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
