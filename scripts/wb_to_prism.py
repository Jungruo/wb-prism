# -*- coding: utf-8 -*-
"""Bridge WB densitometry results -> group-column Excel -> Prism project with stats.

Typical use (after the user has confirmed lane -> group mapping):
  python wb_to_prism.py --wb-results "<...>_WB灰度分析_结果.xlsx" ^
      --grouping "<...>_分组映射.json" --output "<...>/output"

Grouping JSON (two accepted forms):
  {"control_group": "Control", "groups": ["Control", "Control", "Drug", "Drug"]}
  {"control_group": "Control", "groups": {"泳道1": "Control", "泳道2": "Control", ...}}

Pure standard library; reuses prism_plot.py in the same scripts folder for Prism generation.
"""
from __future__ import print_function

import argparse
import csv
import io
import json
import math
import os
import shutil
import subprocess
import sys
import time
import uuid
import zipfile
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
import prism_plot as pp  # noqa: E402  (same skill, pure stdlib)

DEFAULT_STAGE_ROOT = r"C:\Users\Public\Documents\prism_skill_work"


# ---------------------------------------------------------------------------
# Minimal single-sheet XLSX writer (stdlib only)
# ---------------------------------------------------------------------------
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
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                out.append(u'<c r="%s"%s><v>%s</v></c>' % (ref, st, format(float(val), ".10g")))
            else:
                out.append(u'<c r="%s" t="inlineStr"%s><is><t>%s</t></is></c>' % (ref, st, escape(str(val))))
        out.append(u'</row>')
    out.append(u'</sheetData></worksheet>')
    return "".join(out).encode("utf-8")


def write_xlsx(path, sheet_name, rows, widths=None):
    ct = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          u'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
          u'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          u'<Default Extension="xml" ContentType="application/xml"/>',
          u'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
          u'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
          u'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
          u'</Types>']
    wb = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          u'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>',
          u'<sheet name="%s" sheetId="1" r:id="rId1"/>' % escape(sheet_name[:28]),
          u'</sheets></workbook>']
    rels = [u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            u'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            u'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>',
            u'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
            u'</Relationships>']
    root_rels = u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    with zipfile.ZipFile(str(path), "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(ct).encode("utf-8"))
        z.writestr("_rels/.rels", root_rels.encode("utf-8"))
        z.writestr("xl/workbook.xml", "".join(wb).encode("utf-8"))
        z.writestr("xl/_rels/workbook.xml.rels", "".join(rels).encode("utf-8"))
        z.writestr("xl/styles.xml", STYLES_XML.encode("utf-8"))
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml(rows, widths))


# ---------------------------------------------------------------------------
# WB result parsing / grouping
# ---------------------------------------------------------------------------
def sanitize_sheet_name(name):
    s = str(name or "").strip()
    for ch in "[]:*?/\\":
        s = s.replace(ch, "_")
    s = s.strip("'")
    if not s:
        s = "WB_plot"
    return s[:28]


def wb_base_name(path):
    stem = Path(path).stem
    for suffix in ("_结果", "_汇总"):
        if stem.endswith(suffix):
            return stem[:-len(suffix)]
    return stem


def load_wb_matrix(path):
    p = Path(path)
    if not p.is_file():
        raise ValueError("找不到 WB 结果文件: %s" % p)
    suffix = p.suffix.lower()
    if suffix == ".xlsx":
        sheets = pp.read_xlsx_all(p)
        if not sheets:
            raise ValueError("WB 结果 Excel 中没有工作表: %s" % p)
        chosen = None
        for name, mat in sheets:
            if u"汇总" in name or u"归一化" in name:
                chosen = (name, mat)
                break
        if chosen is None:
            chosen = sheets[0]
        sheet_name, matrix = chosen
        matrix = [list(r) for r in matrix]
    elif suffix in (".csv", ".tsv"):
        raw = p.read_bytes()
        text = raw.decode("utf-8-sig")
        delim = "\t" if suffix == ".tsv" else ","
        matrix = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        sheet_name = "csv"
    else:
        raise ValueError("仅支持 WB 汇总 .xlsx / .csv，当前: %s" % p)
    while matrix and all(v is None or str(v).strip() == "" for v in matrix[-1]):
        matrix.pop()
    if len(matrix) < 2:
        raise ValueError("WB 结果表缺少数据行: %s" % p)
    width = max(len(r) for r in matrix)
    matrix = [r + [None] * (width - len(r)) for r in matrix]
    headers = [str(v).strip() if v is not None else "" for v in matrix[0]]
    if not headers or not headers[0]:
        raise ValueError("WB 结果表第一列表头为空")
    lanes = []
    rows = []
    for r_idx, row in enumerate(matrix[1:], 2):
        lane = str(row[0]).strip() if row[0] is not None else ""
        if not lane:
            if all(v is None or str(v).strip() == "" for v in row):
                continue
            raise ValueError("WB 结果表第 %d 行缺少泳道名" % r_idx)
        lanes.append(lane)
        rows.append(row)
    if not lanes:
        raise ValueError("WB 结果表没有有效泳道行")
    if len(set(lanes)) != len(lanes):
        raise ValueError("WB 结果表泳道名有重复，无法可靠分组: %r" % lanes)
    return sheet_name, headers, lanes, rows


def choose_value_column(headers, metric, column=None, target_label=None):
    candidates = headers[1:]
    if column:
        if column not in candidates:
            raise ValueError("--column 指定的列不存在: %r；可用列: %s" % (column, candidates))
        return column, []
    warnings = []
    if metric == "normalized":
        cands = [h for h in candidates if u"内参" in h and u"归一化" in h and u"相对值" not in h]
        if target_label:
            cands = [h for h in cands if h.startswith(target_label + "/") or h.startswith(target_label + u"／")]
        if not cands:
            raise ValueError("找不到%s的内参归一化列；可用列: %s" % (
                ("目标 %r " % target_label) if target_label else "", candidates))
        if len(cands) > 1 and not target_label:
            warnings.append("检测到多个目的蛋白曝光图的归一化列，默认使用第一列 %r；可用 --target-label 或 --column 指定。" % cands[0])
        return cands[0], warnings
    if metric == "relative":
        cands = [h for h in candidates if u"相对值" in h]
        if target_label:
            cands = [h for h in cands if target_label in h]
        if not cands:
            raise ValueError("找不到相对值列（WB 是否未提供 control_image / 未做归一化？）；可用列: %s" % candidates)
        if len(cands) > 1 and not target_label:
            warnings.append("检测到多个相对值列，默认使用第一列 %r。" % cands[0])
        return cands[0], warnings
    raise ValueError("未知 metric: %s" % metric)


def load_grouping(path, lanes, control_override=None):
    p = Path(path)
    if not p.is_file():
        raise ValueError("找不到分组文件: %s" % p)
    data = json.loads(p.read_text(encoding="utf-8-sig"))
    raw = data.get("groups", data.get("lane_groups"))
    if raw is None:
        raise ValueError("分组 JSON 必须包含 groups 或 lane_groups 字段")
    if isinstance(raw, list):
        if len(raw) != len(lanes):
            raise ValueError("groups 列表长度 %d 与泳道数 %d 不一致" % (len(raw), len(lanes)))
        mapping = {lane: str(g).strip() for lane, g in zip(lanes, raw)}
    elif isinstance(raw, dict):
        missing = [x for x in lanes if x not in raw]
        if missing:
            raise ValueError("groups 字典缺少这些泳道: %s" % missing)
        extra = [k for k in raw if k not in lanes]
        if extra:
            raise ValueError("groups 字典包含结果表中不存在的泳道: %s" % extra)
        mapping = {lane: str(raw[lane]).strip() for lane in lanes}
    else:
        raise ValueError("groups 必须是列表或 {泳道: 组名} 字典")
    for lane, g in mapping.items():
        if not g:
            raise ValueError("泳道 %r 的组名为空" % lane)
    ctrl = (control_override or data.get("control_group") or data.get("control") or "").strip()
    if not ctrl:
        raise ValueError("必须指定对照组：在分组 JSON 写 control_group，或传 --control-group")
    return mapping, ctrl


def build_group_table(headers, lanes, rows, value_col, mapping, ctrl):
    col_idx = headers.index(value_col)
    warnings = []
    by_group = {}
    group_order = []
    for lane, row in zip(lanes, rows):
        val = row[col_idx]
        if val is None or str(val).strip() == "":
            raise ValueError("泳道 %r 在列 %r 的数值为空" % (lane, value_col))
        try:
            fval = float(val)
        except (TypeError, ValueError):
            raise ValueError("泳道 %r 在列 %r 不是数值: %r" % (lane, value_col, val))
        if not math.isfinite(fval):
            raise ValueError("泳道 %r 在列 %r 含 NaN/Inf" % (lane, value_col))
        g = mapping[lane]
        if g not in by_group:
            by_group[g] = []
            group_order.append(g)
        by_group[g].append((lane, fval))

    if ctrl not in by_group:
        raise ValueError("对照组 %r 不在已分组组名中；可用组: %s" % (ctrl, group_order))
    if len(group_order) < 2:
        raise ValueError("至少需要 2 个组才能做统计；当前只有: %s" % group_order)
    if len(group_order) > 7:
        raise ValueError("统计模式最多支持 7 个组；当前有 %d 个: %s" % (len(group_order), group_order))
    for g in group_order:
        if len(by_group[g]) < 2:
            raise ValueError("组 %r 只有 %d 个重复（泳道 %s）；t 检验/ANOVA 至少需要每组 2 个重复" % (
                g, len(by_group[g]), [x[0] for x in by_group[g]]))
    counts = {g: len(by_group[g]) for g in group_order}
    if len(set(counts.values())) > 1:
        warnings.append("各组重复数不等: %s；Prism 会按实际 n 计算，缺失位置留空。" % counts)

    column_order = [ctrl] + [g for g in group_order if g != ctrl]
    max_n = max(len(by_group[g]) for g in column_order)
    table_rows = []
    for i in range(max_n):
        row = []
        for g in column_order:
            vals = by_group[g]
            row.append(vals[i][1] if i < len(vals) else None)
        table_rows.append(row)

    stats = {}
    for g in column_order:
        vals = [x[1] for x in by_group[g]]
        n = len(vals)
        mean = sum(vals) / n
        sd = math.sqrt(sum((v - mean) ** 2 for v in vals) / (n - 1)) if n > 1 else 0.0
        sem = sd / math.sqrt(n)
        stats[g] = {
            "lanes": [x[0] for x in by_group[g]],
            "n": n,
            "mean": round(mean, 6),
            "sd": round(sd, 6),
            "sem": round(sem, 6),
            "values": [round(v, 6) for v in vals],
        }
    return column_order, table_rows, stats, warnings


def copy_if_exists(src, dst_dir):
    p = Path(src)
    if p.is_file():
        dst = Path(dst_dir) / p.name
        shutil.copy2(str(p), str(dst))
        return str(dst)
    return None


def main():
    ap = argparse.ArgumentParser(description="WB 结果 -> 分组整理表 -> Prism 带统计工程")
    ap.add_argument("--wb-results", required=True, help="WB 汇总结果 .xlsx 或 .csv")
    ap.add_argument("--grouping", required=True, help="分组 JSON（用户确认后写入）")
    ap.add_argument("--control-group", default=None, help="可选：覆盖分组 JSON 中的对照组")
    ap.add_argument("--metric", choices=("normalized", "relative"), default="normalized",
                    help="作图指标：normalized=目的蛋白/内参(默认)，relative=以参考泳道为1的相对值")
    ap.add_argument("--column", default=None, help="直接指定 WB 结果表中的数值列名（优先于 --metric）")
    ap.add_argument("--target-label", default=None, help="多个目的蛋白曝光图时指定 label，例如 1.5S")
    ap.add_argument("--sheet-name", default=None, help="Prism 表/图名称（默认 WB_<target> 或 WB_plot）")
    ap.add_argument("--protein-name", default=None, help="目的蛋白名（用于默认 Y 轴标题）")
    ap.add_argument("--control-name", default=None, help="内参名（用于默认 Y 轴标题，例如 β-actin）")
    ap.add_argument("--y-title", default=None, help="Prism Y 轴标题（显式指定时优先）")
    ap.add_argument("--output", default=None, help="交付根目录（默认 ./wb_prism_output）")
    ap.add_argument("--skip-prism", action="store_true", help="只生成分组整理 Excel，不调用 Prism")
    ap.add_argument("--prism-exe", default=None)
    ap.add_argument("--timeout", type=float, default=300.0)
    args = ap.parse_args()

    wb_path = Path(args.wb_results).resolve()
    wb_sheet, headers, lanes, rows = load_wb_matrix(wb_path)
    value_col, warnings = choose_value_column(headers, args.metric, args.column, args.target_label)
    mapping, ctrl = load_grouping(args.grouping, lanes, args.control_group)
    column_order, table_rows, group_stats, more_warnings = build_group_table(
        headers, lanes, rows, value_col, mapping, ctrl)
    warnings.extend(more_warnings)

    if args.sheet_name:
        sheet_name = sanitize_sheet_name(args.sheet_name)
    elif args.target_label:
        sheet_name = sanitize_sheet_name("WB_" + args.target_label)
    else:
        sheet_name = "WB_plot"

    stem = wb_base_name(wb_path)
    out_root = Path(args.output).resolve() if args.output else Path.cwd() / "wb_prism_output"
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]
    run_dir = out_root / ("%s_%s" % (pp.sanitize_filename(stem), stamp))
    run_dir.mkdir(parents=True, exist_ok=False)

    # 1) Plot-ready Excel: first column = control group, one column per group, one row per replicate
    plot_xlsx = run_dir / ("%s_Prism整理表.xlsx" % stem)
    xlsx_rows = [column_order] + table_rows
    write_xlsx(str(plot_xlsx), sheet_name, xlsx_rows, [18] + [16] * (len(column_order) - 1))

    # 2) Copy WB deliverables next to the new files so the user gets one clean folder
    wb_dir = wb_path.parent
    wb_excel = copy_if_exists(wb_path if wb_path.suffix.lower() == ".xlsx" else (wb_dir / (stem + u"_结果.xlsx")), run_dir)
    wb_csv = copy_if_exists(wb_path if wb_path.suffix.lower() == ".csv" else (wb_dir / (stem + u"_汇总.csv")), run_dir)
    report_md = copy_if_exists(wb_dir / (stem + u"_方法学与结果.md"), run_dir)

    resolved_grouping = {
        "control_group": ctrl,
        "groups": mapping,
        "column_order": column_order,
        "value_column": value_col,
        "metric": args.metric,
        "target_label": args.target_label,
        "sheet_name": sheet_name,
    }
    grouping_copy = run_dir / ("%s_分组映射.json" % stem)
    grouping_copy.write_text(json.dumps(resolved_grouping, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3) Prism project with stats (single-sheet Excel -> 2 or 3 Prism sessions)
    prism_manifest = None
    dest_prism = None
    previews = []
    y_title_used = args.y_title
    if not args.skip_prism:
        stage_out = Path(DEFAULT_STAGE_ROOT) / "wb_prism_outputs" / ("run-" + uuid.uuid4().hex[:8])
        stage_out.mkdir(parents=True, exist_ok=False)
        y_title = args.y_title
        if not y_title:
            protein = (args.protein_name or "").strip()
            control = (args.control_name or "").strip()
            if protein and control:
                y_title = ("Relative %s / %s" % (protein, control)) if args.metric == "relative" else ("%s / %s" % (protein, control))
            elif args.metric == "relative":
                y_title = "Relative protein expression"
            else:
                y_title = "Protein / loading control"
        y_title_used = y_title
        cmd = [sys.executable, str(SCRIPT_DIR / "prism_plot.py"), "plot-excel",
               "--excel", str(plot_xlsx), "--stats", "--control-group", ctrl,
               "--y-title", y_title, "--output", str(stage_out), "--timeout", str(args.timeout)]
        if args.prism_exe:
            cmd += ["--prism-exe", args.prism_exe]
        proc = subprocess.run(cmd, cwd=str(SCRIPT_DIR), stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                              universal_newlines=True, encoding="utf-8", errors="replace")
        if proc.returncode != 0:
            raise RuntimeError("Prism 生成失败（exit %d）：%s\n%s" % (
                proc.returncode, (proc.stderr or "")[-1200:], (proc.stdout or "")[-1200:]))
        try:
            prism_manifest = json.loads(proc.stdout)
        except Exception as exc:
            raise RuntimeError("无法解析 prism_plot 输出 JSON: %s\nSTDOUT: %s" % (exc, proc.stdout[:1500]))
        src_prism = Path(prism_manifest["project_prism"])
        dest_prism = run_dir / ("%s.prism" % stem)
        shutil.copy2(str(src_prism), str(dest_prism))
        previews = prism_manifest.get("preview_pngs_for_qc", [])

    manifest = {
        "status": "ok_preview_pending_visual_check" if prism_manifest else "ok_data_ready",
        "wb_results": str(wb_path),
        "wb_sheet_used": wb_sheet,
        "wb_excel": wb_excel,
        "wb_csv": wb_csv,
        "report_md": report_md,
        "plot_ready_xlsx": str(plot_xlsx),
        "grouping_json": str(grouping_copy),
        "value_column": value_col,
        "metric": args.metric,
        "target_label": args.target_label,
        "protein_name": args.protein_name,
        "control_name": args.control_name,
        "y_title": y_title_used,
        "control_group": ctrl,
        "column_order": column_order,
        "groups": group_stats,
        "warnings": warnings,
        "project_prism": str(dest_prism) if dest_prism else None,
        "preview_pngs_for_qc": previews,
        "prism_manifest": prism_manifest,
    }
    manifest_path = run_dir / ("%s_manifest.json" % stem)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
