#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""GraphPad Prism native template plotting on Prism 11 (.pzc scripts + native .prism deliverables).

Modes (ALL deliver ONLY a native .prism project file into the final output folder):
  plot        : pure plotting single dataset
  plot-excel  : one Excel file -> ONE .prism project (each Sheet its own table/graph/analysis).
                Without --stats: pure plotting; with --stats: per-sheet 2 groups -> unpaired t test,
                3..7 groups -> One-way ANOVA + Dunnett, with native Pairwise Comparisons stars.
  plot-anova  : single dataset significance mode (alias: plot-stats); 2 groups -> unpaired t test,
                3..7 groups -> One-way ANOVA + Dunnett. --control-group REQUIRED (control gate).

Python 3.7-3.13, standard library only (native Merge uses internal win32_gui_merge helper).
"""
from __future__ import print_function

import argparse
import csv
import hashlib
import io
import json
import math
import os
import random
import shutil
import subprocess
import sys
import time
import uuid
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

NS = "http://graphpad.com/prism/Prism.htm"
DT_NS = "urn:schemas-microsoft-com:datatypes"
DEFAULT_STAGE_ROOT = r"C:\Users\Public\Documents\prism_skill_work"

ASSETS_DIR = Path(__file__).resolve().parent.parent / "assets"
DEFAULT_ASSET_TEMPLATE = ASSETS_DIR / "default_bar_template.pzfx"
MULTI_SHEET_ASSET = ASSETS_DIR / "multi_sheet_template.pzfx"
FAMILY_ANOVA = ASSETS_DIR / "family_anova.prism"
FAMILY_TTEST = ASSETS_DIR / "family_ttest.prism"

PRESETS = {
    "column-scatter": ("column", "Column scatter plot.pzt"),
    "box-whisker": ("column", "Box and whiskers graph.pzt"),
    "scatter-bars": ("column", "Scatter plot with bars.pzt"),
    "xy-line": ("xy", "Spaghetti plot.pzt"),
}

VALID_STARS = ("ns", "*", "**", "***", "****")


def tag(name):
    return "{%s}%s" % (NS, name)


def find_prism(explicit=None):
    preferred = explicit or os.environ.get("PRISM_EXE")
    if preferred:
        p = Path(preferred).resolve()
        if not p.is_file():
            raise ValueError("Prism 可执行文件不存在: %s" % p)
        return p
    candidates = [Path(r"C:\Graphpad prism 11\prism.exe")]
    for drive in ("C", "D", "E"):
        root = Path("%s:\\" % drive)
        if root.is_dir():
            try:
                for sub in root.iterdir():
                    if sub.is_dir() and "prism" in sub.name.lower():
                        direct = sub / "prism.exe"
                        if direct.is_file():
                            candidates.append(direct)
            except Exception:
                pass
    for env_key, fallback in (("ProgramFiles", r"C:\Program Files"), ("ProgramFiles(x86)", r"C:\Program Files (x86)")):
        base = Path(os.environ.get(env_key, fallback)) / "GraphPad"
        if base.is_dir():
            for pattern in ("*/prism.exe", "prism.exe"):
                candidates.extend(base.glob(pattern))
    for p in candidates:
        if p.is_file():
            return p.resolve()
    raise ValueError("未自动找到 prism.exe，请用 --prism-exe 指定或设置环境变量 PRISM_EXE")


# ---------------------------------------------------------------------------
# Input loading
# ---------------------------------------------------------------------------

def read_text(path):
    raw = Path(path).read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    raise ValueError("无法解码文本文件: %s" % path)


def parse_number(value, row_idx, col_idx):
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool):
        raise ValueError("第 %d 行第 %d 列是布尔值" % (row_idx, col_idx))
    try:
        fval = float(value)
    except (TypeError, ValueError):
        raise ValueError("第 %d 行第 %d 列不是数值: %r" % (row_idx, col_idx, value))
    if not math.isfinite(fval):
        raise ValueError("第 %d 行第 %d 列含 NaN/Inf；缺失值请留空" % (row_idx, col_idx))
    return str(value).strip()


def col_letters_to_index(ref):
    letters = ""
    for ch in ref:
        if ch.isalpha():
            letters += ch.upper()
        else:
            break
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def read_xlsx_all(path):
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel_doc = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    def m(t):
        return "{%s}%s" % (ns_main, t)

    with zipfile.ZipFile(str(path)) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sroot.findall(m("si")):
                shared.append("".join(t.text or "" for t in si.iter(m("t"))))
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rels = {}
        for rel in rels_root:
            target = rel.get("Target")
            if target.startswith("/"):
                target = target.lstrip("/")
            elif not target.startswith("xl/"):
                target = "xl/" + target
            rels[rel.get("Id")] = target

        sheets = [(sh.get("name"), rels.get(sh.get("{%s}id" % ns_rel_doc))) for sh in wb.iter(m("sheet"))]
        out = []
        for name, target in sheets:
            ws_root = ET.fromstring(zf.read(target))
            matrix = []
            for row in ws_root.iter(m("row")):
                cells = {}
                for c in row.findall(m("c")):
                    ref = c.get("r", "")
                    cidx = col_letters_to_index(ref)
                    ctype = c.get("t")
                    fnode = c.find(m("f"))
                    vnode = c.find(m("v"))
                    if ctype == "s" and vnode is not None:
                        val = shared[int(vnode.text)]
                    elif ctype == "inlineStr":
                        isnode = c.find(m("is"))
                        val = "".join(t.text or "" for t in isnode.iter(m("t"))) if isnode is not None else ""
                    elif vnode is not None:
                        val = vnode.text
                    else:
                        val = None
                    if fnode is not None and val is None:
                        raise ValueError("工作表 %s 公式单元格 %s 无缓存值，请用 Excel 重算保存" % (name, ref))
                    cells[cidx] = val
                matrix.append([cells.get(i) for i in range(max(cells.keys()) + 1)] if cells else [])
            used = max((i + 1 for r in matrix for i, v in enumerate(r) if v is not None and str(v).strip() != ""), default=0)
            out.append((name, [r[:used] for r in matrix]))
        return out


def read_xlsx_stdlib(path, sheet=None):
    sheets = read_xlsx_all(path)
    if sheet:
        matches = [s for s in sheets if s[0] == sheet]
        if not matches:
            raise ValueError("找不到工作表 %r；可用: %s" % (sheet, [s[0] for s in sheets]))
        return matches[0][1]
    return sheets[0][1]


def matrix_to_data(matrix, label=""):
    while matrix and all(v is None or (isinstance(v, str) and not v.strip()) for v in matrix[-1]):
        matrix.pop()
    prefix = ("工作表 %s: " % label) if label else ""
    if len(matrix) < 2:
        raise ValueError(prefix + "需要表头和至少一行数据")
    headers = [str(v).strip() if v is not None else "" for v in matrix[0]]
    if not all(headers) or len(set(headers)) != len(headers):
        raise ValueError(prefix + "表头必须非空且不能重复: %r" % headers)
    rows = []
    for r_idx, row in enumerate(matrix[1:], 2):
        if len(row) < len(headers):
            row = list(row) + [None] * (len(headers) - len(row))
        if len(row) != len(headers):
            raise ValueError(prefix + "第 %d 行长度与表头不一致" % r_idx)
        rows.append([parse_number(v, r_idx, c + 1) for c, v in enumerate(row)])
    return headers, rows


def load_data(path, sheet=None):
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".json":
        payload = json.loads(read_text(path))
        matrix = [payload["columns"]] + list(payload["rows"])
    elif suffix in (".csv", ".tsv", ".txt"):
        content = read_text(path)
        delim = "\t" if suffix == ".tsv" else "," if suffix == ".csv" else csv.Sniffer().sniff(content[:8192], delimiters=",\t;").delimiter
        matrix = list(csv.reader(io.StringIO(content), delimiter=delim))
    elif suffix == ".xlsx":
        matrix = read_xlsx_stdlib(path, sheet=sheet)
    else:
        raise ValueError("输入支持 .csv / .tsv / .txt / .json / .xlsx；当前: %s" % suffix)
    return matrix_to_data(matrix)


# ---------------------------------------------------------------------------
# PZFX data preparation
# ---------------------------------------------------------------------------

def parse_pzfx(path):
    raw = Path(path).read_bytes()
    seen = []
    for event, item in ET.iterparse(io.BytesIO(raw), events=("start-ns",)):
        if item not in seen:
            seen.append(item)
    for prefix, uri in seen:
        if prefix != "xml":
            try:
                ET.register_namespace(prefix if prefix is not None else "", uri)
            except ValueError:
                pass
    try:
        ET.register_namespace("dt", DT_NS)
    except Exception:
        pass
    return ET.ElementTree(ET.fromstring(raw))


def get_tables(tree):
    root = tree.getroot()
    tables_by_id = {t.get("ID"): t for t in root.findall(tag("Table"))}
    seq = root.find(tag("TableSequence"))
    if seq is not None:
        ordered = [tables_by_id[ref.get("ID")] for ref in seq if ref.get("ID") in tables_by_id]
        if ordered:
            return ordered
    return list(tables_by_id.values())


def inspect_pzfx(path):
    tree = parse_pzfx(path)
    out = []
    for idx, t in enumerate(get_tables(tree), 1):
        cols = t.findall(tag("YColumn"))
        out.append({
            "table_index": idx, "id": t.get("ID"), "title": t.findtext(tag("Title")) or "",
            "table_type": t.get("TableType"), "y_columns": len(cols),
            "col_titles": [(c.findtext(tag("Title")) or "") for c in cols[:12]],
        })
    return out


def replace_column_values(column, values, title):
    tnode = column.find(tag("Title"))
    if tnode is None:
        tnode = ET.Element(tag("Title"))
        column.insert(0, tnode)
    tnode.clear()
    tnode.text = title
    subcols = column.findall(tag("Subcolumn"))
    if len(subcols) != 1:
        raise ValueError("YColumn 需为单一 Subcolumn 格式")
    sc = subcols[0]
    for child in list(sc):
        sc.remove(child)
    for v in values:
        d = ET.SubElement(sc, tag("d"))
        d.text = v


def fill_table_clear_excess(table, headers, rows, table_title):
    t_title = table.find(tag("Title"))
    if t_title is None:
        t_title = ET.Element(tag("Title"))
        table.insert(0, t_title)
    t_title.clear()
    t_title.text = table_title
    ycols = table.findall(tag("YColumn"))
    if len(headers) > len(ycols):
        raise ValueError("有 %d 组数据，模板该表容量仅 %d 列（上限 %d 组）" % (len(headers), len(ycols), len(ycols)))
    for i, col in enumerate(ycols):
        subcols = col.findall(tag("Subcolumn"))
        sc = subcols[0]
        for ch in list(sc):
            sc.remove(ch)
        ct = col.find(tag("Title"))
        if i < len(headers):
            ct.text = headers[i]
            for v in (r[i] for r in rows):
                d = ET.SubElement(sc, tag("d"))
                d.text = v
        else:
            ct.text = ""


def prepare_project(template_pzfx, dest_pzfx, headers, rows, layout, table_index, excess_columns="drop", keep_titles=False, table_title="Input data"):
    tree = parse_pzfx(template_pzfx)
    tables = get_tables(tree)
    if table_index is None:
        table_index = 1 if len(tables) == 1 else None
        if table_index is None:
            raise ValueError("模板有多张数据表，请用 --table-index 指定")
    if not 1 <= table_index <= len(tables):
        raise ValueError("--table-index=%d 超出范围（共 %d 张表）" % (table_index, len(tables)))
    table = tables[table_index - 1]
    if table_title:
        t_title = table.find(tag("Title"))
        t_title.clear()
        t_title.text = table_title
    ycols = table.findall(tag("YColumn"))
    offset = 1 if layout == "xy" else 0
    ndatasets = len(headers) - offset
    if ndatasets < 1 or ndatasets > len(ycols):
        raise ValueError("输入组数 %d 超出模板容量（1..%d）" % (ndatasets, len(ycols)))

    if layout == "xy":
        xcol = table.find(tag("XColumn"))
        replace_column_values(xcol, [r[0] for r in rows], headers[0])
    for i, col in enumerate(ycols):
        if i < ndatasets:
            vals = [r[i + offset] for r in rows]
            replace_column_values(col, vals, headers[i + offset] if not keep_titles else (col.findtext(tag("Title")) or ""))
        else:
            if excess_columns == "drop":
                table.remove(col)
            else:
                replace_column_values(col, [], "")
    for note in list(table.findall(tag("FloatingNote"))):
        table.remove(note)
    tree.write(str(dest_pzfx), encoding="utf-8", xml_declaration=True)
    return {"table_index": table_index, "groups": ndatasets}


# ---------------------------------------------------------------------------
# PZC execution & helpers
# ---------------------------------------------------------------------------

def quoted(value):
    s = str(value)
    if any(ch in s for ch in ('"', "\n", "\r", "\0")):
        raise ValueError("Prism 脚本参数含非法字符: %r" % s)
    return '"%s"' % s.replace("%", "%%")


def write_pzc(path, lines):
    Path(path).write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))


def completion_lines():
    return ['OpenOutput "finished.txt"', 'WText "done"', "CloseOutput"]


def list_prism_pids():
    try:
        out = subprocess.check_output(["tasklist", "/FI", "IMAGENAME eq prism.exe", "/FO", "CSV", "/NH"], stderr=subprocess.DEVNULL)
    except Exception:
        return set()
    pids = set()
    for row in csv.reader(io.StringIO(out.decode("gbk", errors="replace"))):
        if len(row) >= 2 and row[0].lower().startswith("prism"):
            try:
                pids.add(int(row[1]))
            except ValueError:
                pass
    return pids


def run_prism_script(prism_exe, script_path, stage_dir, timeout=120.0):
    marker = Path(stage_dir) / "finished.txt"
    log_path = Path(script_path).with_suffix(".log")
    if marker.exists():
        marker.unlink()
    baseline_pids = list_prism_pids()
    startup = subprocess.STARTUPINFO()
    startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    startup.wShowWindow = 0

    proc = subprocess.Popen('"%s" @"%s"' % (str(prism_exe), str(script_path)), cwd=str(stage_dir), startupinfo=startup)
    started = time.monotonic()
    completed = False
    early_error = False
    while time.monotonic() - started < timeout:
        if marker.is_file():
            try:
                if "done" in marker.read_text(encoding="utf-8-sig", errors="replace").lower():
                    completed = True
                    break
            except (PermissionError, OSError):
                pass
        if log_path.is_file():
            try:
                lb = log_path.read_bytes()
            except (PermissionError, OSError):
                lb = b""
            if b"PROBLEM!" in lb or b"Unknown Command" in lb or b"Failed" in lb or b"Invalid name" in lb:
                early_error = True
                break
        time.sleep(0.25)

    grace_deadline = time.monotonic() + (8.0 if completed else 0.0)
    while proc.poll() is None and time.monotonic() < grace_deadline:
        time.sleep(0.25)

    log_text = ""
    if log_path.is_file():
        for _ in range(20):
            try:
                log_text = log_path.read_bytes().decode("utf-8", errors="replace").strip()[:2000]
                break
            except (PermissionError, OSError):
                time.sleep(0.25)

    new_pids = list_prism_pids() - baseline_pids
    if new_pids:
        if completed:
            for npid in sorted(new_pids):
                subprocess.call(["taskkill", "/PID", str(npid)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(2.0)
            for npid in sorted(list_prism_pids() & new_pids):
                subprocess.call(["taskkill", "/PID", str(npid), "/T", "/F"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        else:
            for npid in sorted(new_pids):
                subprocess.call(["taskkill", "/PID", str(npid), "/T", "/F"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(1.0)

    if not completed:
        reason = "脚本执行报错（已在 .log 中检测到错误）" if early_error else "超时未收到完成标记"
        raise RuntimeError("Prism %s。日志：%s（暂存目录：%s）" % (reason, log_text, stage_dir))
    return {"seconds": round(time.monotonic() - started, 2), "script_log": log_text}


def read_text_any(path):
    raw = Path(path).read_bytes()
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            return raw.decode("utf-16")
        except UnicodeDecodeError:
            return raw.decode("gb18030", errors="replace")


def verify_prism_zip(path, expect_data=None, expect_graphs=None, expect_analyses=None):
    if not zipfile.is_zipfile(str(path)):
        raise RuntimeError("不是有效的 .prism 原生工程: %s" % path)
    with zipfile.ZipFile(str(path)) as z:
        doc = json.loads(z.read("document.json"))
        s = doc.get("sheets", {})
        if expect_data is not None and len(s.get("data", [])) != expect_data:
            raise RuntimeError(".prism 数据表数量 %d 与期望 %d 不符" % (len(s.get("data", [])), expect_data))
        if expect_graphs is not None and len(s.get("graphs", [])) != expect_graphs:
            raise RuntimeError(".prism 图表数量与期望不符")
        if expect_analyses is not None and len(s.get("analyses", [])) != expect_analyses:
            raise RuntimeError(".prism 分析数量 %d 与期望 %d 不符" % (len(s.get("analyses", [])), expect_analyses))
        return doc


def sha256_file(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def ensure_pzfx_template(template, prism_exe, stage_root, timeout):
    template = Path(template).resolve()
    if not template.is_file():
        raise ValueError("模板文件不存在: %s" % template)
    if template.suffix.lower() == ".pzfx":
        return template
    cache_dir = Path(stage_root) / "template_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    cached = cache_dir / (sha256_file(template)[:24] + ".pzfx")
    if cached.is_file() and cached.stat().st_size > 0:
        return cached
    conv_dir = Path(stage_root) / ("convert-" + uuid.uuid4().hex[:8])
    conv_dir.mkdir(parents=True, exist_ok=True)
    staged = conv_dir / ("source_template" + template.suffix.lower())
    shutil.copy2(str(template), str(staged))
    script = conv_dir / "convert.pzc"
    lines = ['SetPath "%s"' % str(conv_dir), 'Open "%s"' % staged.name, 'Save "converted.pzfx"', *completion_lines(), "Close"]
    write_pzc(script, lines)
    run_prism_script(prism_exe, str(script), str(conv_dir), timeout)
    if not (conv_dir / "converted.pzfx").is_file():
        raise RuntimeError("模板转 .pzfx 失败")
    shutil.copy2(str(conv_dir / "converted.pzfx"), str(cached))
    return cached


def sanitize_filename(name):
    s = "".join("_" if ch in '\\/:*?"<>|\r\n\t' else ch for ch in str(name)).strip()
    return s or "Data"


def reorder_with_control(headers, rows, control_name):
    ctrl = control_name.strip()
    if ctrl not in headers:
        raise ValueError("指定对照组 %r 不在列名中！可选组名: %s" % (ctrl, ", ".join(headers)))
    ci = headers.index(ctrl)
    order = [ci] + [i for i in range(len(headers)) if i != ci]
    return [headers[i] for i in order], [[r[i] for i in order] for r in rows]


# ---------------------------------------------------------------------------
# Statistical result parsers & verification
# ---------------------------------------------------------------------------

def parse_dunnett_table(text):
    comparisons = []
    in_mc = False
    for raw in text.replace("\r", "").split("\n"):
        cells = [c.strip() for c in raw.split("\t")]
        while cells and cells[-1] == "":
            cells.pop()
        if not cells:
            continue
        first = cells[0]
        if "multiple comparisons test" in first.lower():
            in_mc = True
            continue
        if in_mc:
            if first in ("Test details", "Data summary", "ANOVA summary") or first.startswith("Number of"):
                in_mc = False
                continue
            if " vs. " in first and len(cells) >= 6:
                comparisons.append({
                    "comparison": first, "mean_diff": cells[1], "ci_95": cells[2],
                    "summary": cells[4], "adjusted_p": cells[5],
                })
    return comparisons


def parse_anova_summary(text):
    out = {}
    in_section = False
    stop_keys = ("Brown-Forsythe", "Bartlett", "ANOVA table", "Data summary", "Welch")
    for raw in text.replace("\r", "").split("\n"):
        cells = [c.strip() for c in raw.split("\t") if c.strip() != ""]
        if not cells:
            continue
        if cells[0] == "ANOVA summary":
            in_section = True
            continue
        if in_section and any(cells[0].startswith(k) for k in stop_keys):
            break
        if in_section and len(cells) >= 2 and cells[0] in ("F", "P value", "P value summary", "R squared") and cells[0] not in out:
            out[cells[0]] = cells[1]
    return out


def parse_ttest_result(text):
    """Parse unpaired t test ExportTable output; never overwrite P value with F test below it."""
    out = {}
    in_main = False
    for raw in text.replace("\r", "").split("\n"):
        cells = [c.strip() for c in raw.split("\t") if c.strip() != ""]
        if not cells:
            continue
        c0 = cells[0]
        if c0 in ("Group A", "Group B") and len(cells) >= 2:
            out[c0] = cells[1]
        if c0.startswith("Unpaired t test") or c0 == "t test":
            in_main = True
            out["test"] = c0
            continue
        if in_main and (c0.startswith("F test") or c0.startswith("Data analyzed") or c0.startswith("How large")):
            # Keep reading means/CI after 'How large' but stop overwriting P value keys by checking keys
            if c0.startswith("F test") or c0.startswith("Data analyzed"):
                in_main = False
            continue
        if len(cells) >= 2:
            if c0 == "P value" and "P value" not in out:
                out["P value"] = cells[1]
            elif c0 == "P value summary" and "P value summary" not in out:
                out["P value summary"] = cells[1]
            elif c0 == "t, df":
                out["t, df"] = cells[1]
            elif c0 in ("Mean of group A", "Mean of group B"):
                out[c0] = cells[1]
            elif c0.startswith("Difference between means"):
                out["mean_diff"] = cells[1]
            elif c0 == "95% confidence interval" and "ci_95" not in out:
                out["ci_95"] = cells[1]
    if out.get("P value summary") not in VALID_STARS:
        raise RuntimeError("t 检验结果中未解析到有效星号汇总: %s" % out)
    return out


def verify_dunnett_against_control(comps, control_name, n_groups):
    if not comps:
        raise RuntimeError("Dunnett 比较表为空")
    wrong = [c["comparison"] for c in comps if not c["comparison"].startswith(control_name + " vs.")]
    if wrong:
        raise RuntimeError("Dunnett 比较对象与对照组 %s 不一致: %s" % (control_name, wrong))
    if len(comps) != n_groups - 1:
        raise RuntimeError("Dunnett 比较数量 %d 与预期 %d 不符" % (len(comps), n_groups - 1))
    for c in comps:
        if c["summary"] not in VALID_STARS or "error" in c["adjusted_p"].lower():
            raise RuntimeError("Dunnett 结果含无效项: %s" % c)


def inspect_family_prism_template(template, kind):
    p = Path(template)
    if p.suffix.lower() != ".prism" or not zipfile.is_zipfile(str(p)):
        return {"checked": False}
    with zipfile.ZipFile(str(p)) as z:
        doc = json.loads(z.read("document.json"))
        analyses = doc.get("sheets", {}).get("analyses", [])
        if len(analyses) != 1:
            raise ValueError("单家族统计模板应恰含 1 个分析，实际 %d 个" % len(analyses))
        aj = json.loads(z.read("analyses/%s/parameters.json" % analyses[0]))
        content = aj.get("content", {})
        cls = aj.get("analysisClass")
        ed = content.get("experimentalDesign")
        if kind == "anova":
            pt = content.get("postTests", {}).get("pairwiseTests", {})
            tn = pt.get("multipleComparisons", {}).get("statistical", {}).get("test")
            if cls != "ONE_WAY_ANOVA" or ed != "ORDINARY_ANOVA" or tn != "DUNNET":
                raise ValueError("ANOVA 模板参数不符: %s %s %s" % (cls, ed, tn))
        else:
            if cls != "T_TESTS_AND_NONPARAMETRIC" or ed != "UNPAIRED_T_TEST":
                raise ValueError("t 检验模板参数不符: %s %s" % (cls, ed))
    return {"checked": True, "kind": kind, "analysisClass": cls, "experimentalDesign": ed}


def add_axis_title_commands(lines, args):
    if getattr(args, "color_scheme", None):
        lines.append("ApplyColorScheme %s" % quoted(args.color_scheme))
    for cmd, attr in (("SetGraphTitle", "title"), ("SetAxisTitle X", "x_title"), ("SetAxisTitle Y", "y_title")):
        val = getattr(args, attr, None)
        if val:
            lines.append("%s %s" % (cmd, quoted(val)))


# ---------------------------------------------------------------------------
# Pure single-dataset plot (delivers ONLY .prism)
# ---------------------------------------------------------------------------

def plot_command(args):
    prism_exe = find_prism(args.prism_exe)
    stage_root = Path(args.stage_root or DEFAULT_STAGE_ROOT)
    stage_root.mkdir(parents=True, exist_ok=True)

    if args.demo_random:
        headers, rows = __import__("prism_plot") if False else None
        rng = random.Random(args.seed if args.seed is not None else 42)
        headers = ["Group%d" % (i + 1) for i in range(args.demo_groups)]
        rows = [[str(round(rng.uniform(0.4, 1.2), 3)) for _ in range(args.demo_groups)] for _ in range(args.demo_reps)]
        out_base = "pure-demo"
    else:
        headers, rows = load_data(args.input, args.sheet)
        out_base = Path(args.input).stem

    tpl = Path(args.template).resolve() if args.template else DEFAULT_ASSET_TEMPLATE.resolve()
    using_def = not bool(args.template)
    tpl_pzfx = ensure_pzfx_template(tpl, prism_exe, stage_root, args.timeout)
    table_index = args.table_index or (2 if using_def else 1)
    graph_index = args.graph_index if args.graph_index is not None else (2 if using_def else 1)

    work = Path(stage_root) / ("plot-" + uuid.uuid4().hex[:8])
    work.mkdir(parents=True, exist_ok=False)
    prepare_project(tpl_pzfx, work / "prepared.pzfx", headers, rows, args.layout, table_index,
                    excess_columns=args.excess_columns, table_title=args.table_title)
    lines = ['SetPath "%s"' % str(work), 'Open "prepared.pzfx"']
    if not args.no_recalc:
        lines.append("RecalcAll")
    lines.append("GoTo G %d" % graph_index)
    add_axis_title_commands(lines, args)
    for axis in ("x", "y"):
        for bound, kw in (("min", "Bottom"), ("max", "Top")):
            v = getattr(args, "%s_%s" % (axis, bound), None)
            if v is not None and v != 0:
                lines.append("SetAxisLimits %s %s %s" % (axis.upper(), kw, str(float(v))))
        iv = getattr(args, "%s_interval" % axis, None)
        if iv is not None:
            lines.append("SetAxisLimits %s Interval %s" % (axis.upper(), str(float(iv))))
    lines += ['ExportPNG "preview.png" 200', 'Save "final.prism"'] + completion_lines() + ["Close"]
    script = work / "plot.pzc"
    write_pzc(script, lines)

    out_dir = Path(args.output).resolve() if args.output else Path.cwd() / "prism_output"
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]
    out_run = out_dir / ("%s_%s" % (sanitize_filename(out_base), stamp))
    out_run.mkdir(parents=True, exist_ok=False)

    manifest = {"status": "preparing", "mode": "pure_plot", "script": str(script)}
    exec_info = run_prism_script(prism_exe, str(script), str(work), args.timeout)
    manifest["execution"] = exec_info
    proj = work / "final.prism"
    verify_prism_zip(proj)
    dest = out_run / ("%s.prism" % sanitize_filename(out_base))
    shutil.copy2(str(proj), str(dest))
    manifest["status"] = "ok_preview_pending_visual_check"
    manifest["project_prism"] = str(dest)
    manifest["png_preview_for_qc"] = str(work / "preview.png")
    manifest["qc_note"] = "最终交付物目录中只包含 .prism；请用 ViewImage 查看 stage 中的 preview.png 核对后只交付 .prism。"
    (work / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


# ---------------------------------------------------------------------------
# Pure Excel multi-sheet (delivers ONE .prism per Excel)
# ---------------------------------------------------------------------------

def plot_excel_pure_command(prism_exe, excel_path, chosen, args, stage_root):
    using_bundled = not bool(args.template)
    raw_template = Path(args.template).resolve() if args.template else MULTI_SHEET_ASSET.resolve()
    first_table_1based = args.first_table or (2 if using_bundled else 1)
    tpl_pzfx = ensure_pzfx_template(raw_template, prism_exe, stage_root, args.timeout)
    tree = parse_pzfx(str(tpl_pzfx))
    tables = get_tables(tree)
    if first_table_1based + len(chosen) - 1 > len(tables):
        raise ValueError("纯绘图多表模板容量最多 8 张工作表，当前需要 %d 张" % len(chosen))

    work = Path(stage_root) / ("excel-pure-" + uuid.uuid4().hex[:8])
    work.mkdir(parents=True, exist_ok=False)
    prepared = []
    for idx, (sname, mat) in enumerate(chosen):
        headers, rows = matrix_to_data(list(mat), label=sname)
        t_idx = first_table_1based + idx
        fill_table_clear_excess(tables[t_idx - 1], headers, rows, sname)
        prepared.append({"sheet_name": sname, "graph_index": t_idx})
    tree.write(str(work / "prepared.pzfx"), encoding="utf-8", xml_declaration=True)

    lines = ['SetPath "%s"' % str(work), 'Open "prepared.pzfx"', "RecalcAll"]
    for item in prepared:
        g = item["graph_index"]
        lines.append("GoTo G %d" % g)
        if args.color_scheme:
            lines.append("ApplyColorScheme %s" % quoted(args.color_scheme))
        if args.y_title:
            lines.append("SetAxisTitle Y %s" % quoted(args.y_title))
        lines.append('ExportPNG "prev_%d.png" 180' % g)
    lines += ['Save "combined.prism"'] + completion_lines() + ["Close"]
    script = work / "excel_pure.pzc"
    write_pzc(script, lines)
    exec_info = run_prism_script(prism_exe, str(script), str(work), args.timeout)

    proj = work / "combined.prism"
    verify_prism_zip(proj)
    out_dir = Path(args.output).resolve() if args.output else Path.cwd() / "prism_output"
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]
    out_run = out_dir / ("%s_%s" % (sanitize_filename(excel_path.stem), stamp))
    out_run.mkdir(parents=True, exist_ok=False)
    dest = out_run / ("%s.prism" % sanitize_filename(excel_path.stem))
    shutil.copy2(str(proj), str(dest))

    manifest = {
        "status": "ok_preview_pending_visual_check", "mode": "excel_pure", "project_prism": str(dest),
        "preview_pngs_for_qc": [str(work / ("prev_%d.png" % item["graph_index"])) for item in prepared],
        "sheet_order": [item["sheet_name"] for item in prepared], "execution": exec_info,
        "qc_note": "交付目录中只有 1 个 .prism；请先用 ViewImage 查看 stage 中的 preview 图核对柱数和组名。",
    }
    (work / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


# ---------------------------------------------------------------------------
# Excel multi-sheet WITH statistics -> ONE .prism per Excel (native Merge)
# ---------------------------------------------------------------------------

def parse_control_map(map_str):
    out = {}
    if map_str:
        for chunk in map_str.split(";"):
            chunk = chunk.strip()
            if chunk:
                if "=" not in chunk:
                    raise ValueError("--control-map 格式应为 'SheetA=Ctrl1;SheetB=Ctrl2'")
                k, v = chunk.split("=", 1)
                out[k.strip()] = v.strip()
    return out


def prepare_family_part(master_pzfx_cache, kind, headers, rows, ctrl, sheet_title,
                        work_root, index, y_title=None):
    """Prepare one single-family .pzfx and its Prism script lines (no Prism launch yet)."""
    part_dir = Path(work_root) / ("part_%d" % index)
    part_dir.mkdir(parents=True, exist_ok=True)
    reordered_headers, reordered_rows = reorder_with_control(headers, rows, ctrl)
    n_groups = len(reordered_headers)

    prepare_project(master_pzfx_cache[kind], part_dir / "prepared.pzfx", reordered_headers, reordered_rows,
                    "column", 1, excess_columns="clear", table_title=sheet_title)

    lines = ['SetPath "%s"' % str(part_dir), 'Open "prepared.pzfx"', "GoTo R 1", "RecalcAll"]
    if kind == "anova":
        lines += ["GoTo V1", 'ExportTable "res.txt"', "GoTo V2", 'ExportTable "comp.txt"']
    else:
        lines += ['ExportTable "res.txt"']
    lines.append("GoTo G 1")
    if y_title:
        lines.append("SetAxisTitle Y %s" % quoted(y_title))
    lines += ['ExportPNG "part_preview.png" 200', 'Save "part.prism"']

    return {
        "part_prism": str(part_dir / "part.prism"), "part_dir": str(part_dir),
        "preview_png": str(part_dir / "part_preview.png"),
        "control_group": ctrl, "kind": kind, "sheet_title": sheet_title,
        "reordered_headers": reordered_headers, "n_groups": n_groups, "lines": lines,
    }


def finalize_family_part(part, exec_info=None):
    """Parse stats and verify one part after the shared Prism batch has completed."""
    part_dir = Path(part["part_dir"])
    sheet_title = part["sheet_title"]
    kind = part["kind"]
    ctrl = part["control_group"]
    n_groups = part["n_groups"]
    reordered_headers = part["reordered_headers"]

    res_path = part_dir / "res.txt"
    if not res_path.is_file():
        raise RuntimeError("工作表 %s 未生成统计结果（Prism 脚本可能提前中止，暂存目录：%s）" % (sheet_title, part_dir))
    res_txt = read_text_any(res_path)
    if "Error" in res_txt:
        raise RuntimeError("工作表 %s 统计结果包含 Error: %s" % (sheet_title, res_txt[:400]))

    if kind == "anova":
        anova_summary = parse_anova_summary(res_txt)
        comp_txt = read_text_any(part_dir / "comp.txt")
        comps = parse_dunnett_table(comp_txt)
        verify_dunnett_against_control(comps, ctrl, n_groups)
        stats = {"kind": "anova", "anova_summary": anova_summary, "comparisons": comps}
    else:
        tsum = parse_ttest_result(res_txt)
        # t-test compares Column A (control) vs Column B; check group labels present
        stats = {"kind": "ttest", "t_test_summary": tsum, "control_column": "A",
                 "other_group": ctrl and [h for h in reordered_headers if h != ctrl]}

    proj = part_dir / "part.prism"
    if not proj.is_file():
        raise RuntimeError("工作表 %s 未生成 Prism 工程（暂存目录：%s）" % (sheet_title, part_dir))
    verify_prism_zip(proj, expect_data=1, expect_graphs=1, expect_analyses=1)
    part.pop("lines", None)
    part["stats"] = stats
    if exec_info is not None:
        part["exec"] = exec_info
    return part


def run_family_parts_batch(prism_exe, master_pzfx_cache, jobs, work_root, y_title=None,
                           timeout=120.0, start_index=1):
    """Build all single-family parts in ONE headless Prism session (one Open/Save per sheet)."""
    parts = []
    lines = []
    for offset, job in enumerate(jobs):
        part = prepare_family_part(master_pzfx_cache, job["kind"], job["headers"], job["rows"],
                                   job["ctrl"], job["sheet_title"], work_root,
                                   start_index + offset, y_title=y_title)
        lines.extend(part["lines"])
        parts.append(part)
    lines += ['SetPath "%s"' % str(work_root)] + completion_lines() + ["Close"]

    pzc = Path(work_root) / "build_parts.pzc"
    write_pzc(pzc, lines)
    exec_info = run_prism_script(prism_exe, str(pzc), str(work_root), timeout)
    for part in parts:
        finalize_family_part(part, exec_info)
    return parts, exec_info


def run_single_family_part(prism_exe, master_pzfx_cache, kind, headers, rows, ctrl, sheet_title,
                           work_root, index, y_title=None, timeout=120.0):
    """Compatibility wrapper: build one part through the same batch pipeline."""
    jobs = [{"kind": kind, "headers": headers, "rows": rows, "ctrl": ctrl, "sheet_title": sheet_title}]
    parts, _ = run_family_parts_batch(prism_exe, master_pzfx_cache, jobs, work_root,
                                      y_title=y_title, timeout=timeout, start_index=index)
    return parts[0]


def rename_merged_prism_sheets(host_prism, final_names, out_path, sheet_kinds):
    with zipfile.ZipFile(str(host_prism), "r") as zin:
        entries = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
    doc = json.loads(entries["document.json"].decode("utf-8"))
    s = doc.get("sheets", {})
    data_uids = s.get("data", [])
    graph_uids = s.get("graphs", [])
    ana_uids = s.get("analyses", [])
    if len(data_uids) != len(final_names) or len(graph_uids) != len(final_names):
        raise RuntimeError("原生 Merge 后表/图数量 %d/%d 与期望 %d 不符" % (len(data_uids), len(graph_uids), len(final_names)))
    attrs = doc.get("sheetAttributesMap", {})
    for i, name in enumerate(final_names):
        du = data_uids[i]
        sj = json.loads(entries["data/sheets/%s/sheet.json" % du].decode("utf-8"))
        sj["title"] = name
        entries["data/sheets/%s/sheet.json" % du] = json.dumps(sj, ensure_ascii=False).encode("utf-8")
        if du in attrs:
            attrs[du]["title"] = name

        gu = graph_uids[i]
        gj = json.loads(entries["graphs/%s/sheet.json" % gu].decode("utf-8"))
        gj["title"] = name
        entries["graphs/%s/sheet.json" % gu] = json.dumps(gj, ensure_ascii=False).encode("utf-8")
        if gu in attrs:
            attrs[gu]["title"] = name

        if i < len(ana_uids):
            au = ana_uids[i]
            aname = ("Unpaired t test of %s" % name) if sheet_kinds[i] == "ttest" else ("Ordinary one-way ANOVA of %s" % name)
            aj = json.loads(entries["analyses/%s/sheet.json" % au].decode("utf-8"))
            aj["title"] = aname
            entries["analyses/%s/sheet.json" % au] = json.dumps(aj, ensure_ascii=False).encode("utf-8")
            if au in attrs:
                attrs[au]["title"] = aname

    doc["sheetAttributesMap"] = attrs
    entries["document.json"] = json.dumps(doc, ensure_ascii=False).encode("utf-8")
    with zipfile.ZipFile(str(out_path), "w", zipfile.ZIP_DEFLATED) as zout:
        for n, b in entries.items():
            zout.writestr(n, b)


def plot_excel_stats_command(prism_exe, excel_path, chosen, args, stage_root):
    ctrl_map = parse_control_map(getattr(args, "control_map", None))
    global_ctrl = (args.control_group or "").strip()

    # Control gate: EVERY sheet must have an explicit control group
    resolved_ctrls = []
    missing_info = []
    sheet_data = []
    for sname, mat in chosen:
        headers, rows = matrix_to_data(list(mat), label=sname)
        ctrl = ctrl_map.get(sname, global_ctrl)
        if not ctrl or ctrl not in headers:
            missing_info.append({"sheet": sname, "requested_control": ctrl or None, "available_groups": headers})
        else:
            resolved_ctrls.append(ctrl)
        n_groups = len(headers)
        kind = "ttest" if n_groups == 2 else ("anova" if 3 <= n_groups <= 7 else None)
        if kind is None:
            raise ValueError("工作表 %s 有 %d 组数据：统计模式只支持 2 组（不配对 t 检验）或 3–7 组（One-way ANOVA + Dunnett）" % (sname, n_groups))
        sheet_data.append((sname, headers, rows, kind))

    if missing_info:
        raise ValueError("对照组门禁：以下工作表未明确指定有效对照组，请先询问用户这些表各自的对照组后再运行：%s"
                         % json.dumps(missing_info, ensure_ascii=False))

    # Cache family .pzfx working masters once
    a_pzfx = ensure_pzfx_template(FAMILY_ANOVA, prism_exe, stage_root, args.timeout)
    t_pzfx = ensure_pzfx_template(FAMILY_TTEST, prism_exe, stage_root, args.timeout)
    master_cache = {"anova": a_pzfx, "ttest": t_pzfx}
    inspect_family_prism_template(FAMILY_ANOVA, "anova")
    inspect_family_prism_template(FAMILY_TTEST, "ttest")

    # 1. Build all single-family parts in ONE headless Prism session (one Open/Save per sheet).
    root_work = Path(stage_root) / ("excel-stats-" + uuid.uuid4().hex[:8])
    root_work.mkdir(parents=True, exist_ok=False)
    jobs = [{"kind": kind, "headers": headers, "rows": rows, "ctrl": ctrl, "sheet_title": sname}
            for (sname, headers, rows, kind), ctrl in zip(sheet_data, resolved_ctrls)]
    parts, build_exec = run_family_parts_batch(prism_exe, master_cache, jobs, root_work,
                                               y_title=args.y_title, timeout=args.timeout)
    sheet_kinds = [job["kind"] for job in jobs]
    final_names = [s[0] for s in sheet_data]

    # 2. Native GUI Merge only when there are multiple sheets; one sheet is already a complete project.
    merge_session = 0
    if len(parts) == 1:
        merge_source = Path(parts[0]["part_prism"])
    else:
        import win32_gui_merge as wgm
        mdir = root_work / "native_merge"
        mdir.mkdir(exist_ok=True)
        host_file = mdir / "host_merged.prism"
        shutil.copy2(parts[0]["part_prism"], str(host_file))
        staged_parts = []
        for i, p in enumerate(parts[1:], 2):
            sp = mdir / ("merge_in_%d.prism" % i)
            shutil.copy2(p["part_prism"], str(sp))
            staged_parts.append(str(sp))

        pid, host_hwnd = wgm.open_host_project(prism_exe, str(host_file))
        try:
            for sp in staged_parts:
                wgm.merge_one_file(pid, host_hwnd, sp)
            wgm.save_and_close_host(pid, host_hwnd)
        except Exception as exc:
            subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True)
            raise RuntimeError("原生 Merge 过程失败: %s" % exc)

        verify_prism_zip(host_file, expect_data=len(chosen), expect_graphs=len(chosen), expect_analyses=len(chosen))
        merge_session = 1
        merge_source = host_file

    # 3. Clean up 'Copy of ' prefixes: set exact Sheet names on data/graph/analysis titles via JSON metadata
    renamed = root_work / "renamed_merged.prism"
    rename_merged_prism_sheets(merge_source, final_names, renamed, sheet_kinds)

    # 4. Final Prism recalc & normalization pass + stage preview PNGs for AI QC
    final_stage = root_work / "final_save"
    final_stage.mkdir(exist_ok=True)
    shutil.copy2(str(renamed), str(final_stage / "final_src.prism"))
    S = len(chosen)
    lines = ['SetPath "%s"' % str(final_stage), 'Open "final_src.prism"']
    for r in range(1, S + 1):
        lines += ["GoTo R %d" % r, "RecalcAll"]
    for g in range(1, S + 1):
        lines += ["GoTo G %d" % g, 'ExportPNG "final_prev_%d.png" 200' % g]
    lines += ['Save "final_project.prism"'] + completion_lines() + ["Close"]
    fpzc = final_stage / "final.pzc"
    write_pzc(fpzc, lines)
    final_exec = run_prism_script(prism_exe, str(fpzc), str(final_stage), args.timeout)

    final_proj_stage = final_stage / "final_project.prism"
    verify_prism_zip(final_proj_stage, expect_data=S, expect_graphs=S, expect_analyses=S)

    out_dir = Path(args.output).resolve() if args.output else Path.cwd() / "prism_output"
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]
    out_run = out_dir / ("%s_%s" % (sanitize_filename(excel_path.stem), stamp))
    out_run.mkdir(parents=True, exist_ok=False)
    dest = out_run / ("%s.prism" % sanitize_filename(excel_path.stem))
    shutil.copy2(str(final_proj_stage), str(dest))

    sheet_stats_summary = []
    for i, part in enumerate(parts):
        entry = {
            "sheet_name": final_names[i], "analysis_type": ("unpaired t test" if part["kind"] == "ttest" else "One-way ANOVA + Dunnett"),
            "control_group": part["control_group"], "graph_number_in_prism": i + 1,
            "preview_png_for_qc": part["preview_png"],
            "stats": part["stats"],
        }
        sheet_stats_summary.append(entry)

    manifest = {
        "status": "ok_preview_pending_visual_check", "mode": "excel_stats", "prism_exe": str(prism_exe),
        "project_prism": str(dest), "sheet_order": final_names,
        "preview_pngs_for_qc": [str(final_stage / ("final_prev_%d.png" % g)) for g in range(1, S + 1)],
        "sheets_stats": sheet_stats_summary, "build_exec": build_exec, "final_exec": final_exec,
        "pipeline": {"part_build_sessions": 1, "native_merge_sessions": merge_session,
                     "final_save_sessions": 1, "total_prism_sessions": 2 + merge_session},
        "qc_note": "最终输出目录中只有这一个 .prism 工程。请先用 ViewImage 查看 preview_pngs_for_qc 中的图，逐一核对各图星号/ns 与 stats 中结果一致后再交付。",
    }
    (root_work / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


def plot_excel_command(args):
    prism_exe = find_prism(args.prism_exe)
    excel_path = Path(args.excel).resolve()
    if not excel_path.is_file() or excel_path.suffix.lower() != ".xlsx":
        raise ValueError("plot-excel 需要存在的 .xlsx 文件: %s" % excel_path)

    all_sheets = read_xlsx_all(excel_path)
    if args.sheets:
        missing = [s for s in args.sheets if s not in [x[0] for x in all_sheets]]
        if missing:
            raise ValueError("Excel 中找不到指定工作表: %s" % missing)
        chosen = [(s, m) for s in args.sheets for (n, m) in all_sheets if n == s]
    else:
        chosen = [(name, m) for name, m in all_sheets
                  if any(any(v is not None and str(v).strip() != "" for v in r) for r in m)]
    if not chosen:
        raise ValueError("Excel 中没有非空工作表")

    stage_root = Path(args.stage_root or DEFAULT_STAGE_ROOT)
    stage_root.mkdir(parents=True, exist_ok=True)
    if getattr(args, "stats", False):
        plot_excel_stats_command(prism_exe, excel_path, chosen, args, stage_root)
    else:
        plot_excel_pure_command(prism_exe, excel_path, chosen, args, stage_root)


# ---------------------------------------------------------------------------
# Single dataset significance mode (2 groups -> t test, 3..7 -> ANOVA Dunnett)
# ---------------------------------------------------------------------------

def plot_anova_command(args):
    if not args.control_group or not str(args.control_group).strip():
        raise ValueError("对照组门禁：必须指定 --control-group（请先向用户确认对照组）")

    prism_exe = find_prism(args.prism_exe)
    stage_root = Path(args.stage_root or DEFAULT_STAGE_ROOT)
    stage_root.mkdir(parents=True, exist_ok=True)

    headers, rows = load_data(args.input, args.sheet)
    out_base = Path(args.input).stem
    ctrl = args.control_group.strip()
    reordered_headers, reordered_rows = reorder_with_control(headers, rows, ctrl)
    n_groups = len(reordered_headers)

    if n_groups == 2:
        kind = "ttest"
        method_desc = "Unpaired t test (ordinary, two-tailed)"
    elif 3 <= n_groups <= 7:
        kind = "anova"
        method_desc = "One-way ANOVA + Dunnett (control vs all)"
    else:
        raise ValueError("当前组数 %d 不支持：仅支持 2 组（不配对 t 检验）或 3–7 组（One-way ANOVA）" % n_groups)

    tpl = Path(args.template).resolve() if args.template else (FAMILY_TTEST if kind == "ttest" else FAMILY_ANOVA).resolve()
    tpl_pzfx = ensure_pzfx_template(tpl, prism_exe, stage_root, args.timeout)
    table_index = args.table_index or 1
    graph_index = args.graph_index if args.graph_index is not None else 1

    work = Path(stage_root) / ("stats-single-" + uuid.uuid4().hex[:8])
    work.mkdir(parents=True, exist_ok=False)
    prepare_project(tpl_pzfx, work / "prepared.pzfx", reordered_headers, reordered_rows, "column", table_index,
                    excess_columns="clear", table_title=args.table_title or "Input data")

    anova_sheet = args.anova_sheet or 1
    lines = ['SetPath "%s"' % str(work), 'Open "prepared.pzfx"', "GoTo R %d" % anova_sheet, "RecalcAll"]
    if kind == "anova":
        lines += ["GoTo V1", 'ExportTable "anova_summary.txt"', "GoTo %s" % (args.comp_view or "V2"), 'ExportTable "comp_details.txt"']
    else:
        lines += ['ExportTable "test_result.txt"']
    lines.append("GoTo G %d" % graph_index)
    add_axis_title_commands(lines, args)
    lines += ['ExportPNG "preview.png" 200', 'Save "output.prism"'] + completion_lines() + ["Close"]

    script = work / "run.pzc"
    write_pzc(script, lines)
    exec_info = run_prism_script(prism_exe, str(script), str(work), args.timeout)

    manifest = {
        "status": "ok_preview_pending_visual_check", "analysis_method": method_desc,
        "control_group": ctrl, "original_column_order": headers, "chart_column_order": reordered_headers,
        "prism_exe": str(prism_exe), "execution": exec_info,
    }

    if kind == "anova":
        anova_txt = read_text_any(work / "anova_summary.txt")
        if "Error" in anova_txt:
            raise RuntimeError("ANOVA 总结果含 Error")
        anova_summary = parse_anova_summary(anova_txt)
        comp_txt = read_text_any(work / "comp_details.txt")
        comps = parse_dunnett_table(comp_txt)
        verify_dunnett_against_control(comps, ctrl, n_groups)
        manifest["anova_summary"] = anova_summary
        manifest["comparisons"] = comps
    else:
        t_txt = read_text_any(work / "test_result.txt")
        if "Error" in t_txt:
            raise RuntimeError("t 检验结果含 Error: %s" % t_txt[:400])
        manifest["t_test_result"] = parse_ttest_result(t_txt)

    proj = work / "output.prism"
    verify_prism_zip(proj, expect_data=1, expect_graphs=1, expect_analyses=1)
    out_dir = Path(args.output).resolve() if args.output else Path.cwd() / "prism_stats_output"
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]
    out_run = out_dir / ("%s_%s" % (sanitize_filename(out_base), stamp))
    out_run.mkdir(parents=True, exist_ok=False)
    dest = out_run / ("%s.prism" % sanitize_filename(out_base))
    shutil.copy2(str(proj), str(dest))

    manifest["project_prism"] = str(dest)
    manifest["png_preview_for_qc"] = str(work / "preview.png")
    manifest["qc_note"] = "交付目录中只有这一个 .prism 文件；请先用 ViewImage 查看 png_preview_for_qc 核对图上星号/ns 与上面统计摘要一致，再仅交付 .prism。"
    (work / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def build_parser():
    p = argparse.ArgumentParser(description="GraphPad Prism 原生自动出图（Prism 11：仅交付 .prism；支持统计动态星号）")
    sub = p.add_subparsers(dest="command")

    sub.add_parser("doctor", help="只读检查 Prism 路径").add_argument("--prism-exe")
    it = sub.add_parser("inspect-template")
    it.add_argument("--template", required=True)

    pl = sub.add_parser("plot", help="纯绘图（单表），最终只输出 .prism")
    pl.add_argument("--input")
    pl.add_argument("--sheet")
    pl.add_argument("--demo-random", action="store_true")
    pl.add_argument("--demo-groups", type=int, default=5)
    pl.add_argument("--demo-reps", type=int, default=4)
    pl.add_argument("--seed", type=int)
    pl.add_argument("--layout", choices=("column", "xy"), default="column")
    pl.add_argument("--template")
    pl.add_argument("--table-index", type=int)
    pl.add_argument("--graph-index", type=int, default=None)
    pl.add_argument("--excess-columns", choices=("drop", "clear"), default="drop")
    pl.add_argument("--table-title", default="Input data")
    pl.add_argument("--no-recalc", action="store_true")
    pl.add_argument("--color-scheme", default=None)
    pl.add_argument("--title")
    pl.add_argument("--x-title")
    pl.add_argument("--y-title")
    pl.add_argument("--x-min", type=float)
    pl.add_argument("--x-max", type=float)
    pl.add_argument("--x-interval", type=float)
    pl.add_argument("--y-min", type=float)
    pl.add_argument("--y-max", type=float)
    pl.add_argument("--y-interval", type=float)
    pl.add_argument("--prism-exe")
    pl.add_argument("--output")
    pl.add_argument("--stage-root", default=DEFAULT_STAGE_ROOT)
    pl.add_argument("--timeout", type=float, default=120.0)

    for name, help_text, is_anova in (
        ("plot-excel", "一个 Excel -> 一个 .prism 工程（每 Sheet 一张表+图，支持 --stats 各自带统计）", False),
    ):
        pe = sub.add_parser(name, help=help_text)
        pe.add_argument("--excel", required=True)
        pe.add_argument("--sheets", nargs="+")
        pe.add_argument("--template")
        pe.add_argument("--first-table", type=int)
        pe.add_argument("--color-scheme", default=None)
        pe.add_argument("--y-title")
        pe.add_argument("--stats", action="store_true", help="开启统计模式：每 Sheet 2 组做不配对 t 检验，3–7 组做 One-way ANOVA + Dunnett，合并到同一个 .prism")
        pe.add_argument("--control-group", help="统计模式：所有（或默认）工作表的对照组名称；未指定每张表的控制组则报错拒绝运行")
        pe.add_argument("--control-map", help="可选：按工作表分别指定对照组，格式 'SheetA=Ctrl1;SheetB=Ctrl2'")
        pe.add_argument("--prism-exe")
        pe.add_argument("--output")
        pe.add_argument("--stage-root", default=DEFAULT_STAGE_ROOT)
        pe.add_argument("--timeout", type=float, default=120.0)

    for name in ("plot-anova", "plot-stats"):
        pa = sub.add_parser(name, help="统计显著性模式：2组→不配对 t 检验；3–7组→One-way ANOVA + Dunnett；最终只输出 .prism")
        pa.add_argument("--input", required=False)
        pa.add_argument("--sheet")
        pa.add_argument("--control-group", required=True, help="【必填】对照组名称（先问用户确认后传入）")
        pa.add_argument("--template", help="可选：覆盖对应组数的内置模板")
        pa.add_argument("--table-index", type=int)
        pa.add_argument("--graph-index", type=int)
        pa.add_argument("--table-title")
        pa.add_argument("--anova-sheet", type=int, default=1)
        pa.add_argument("--comp-view", default="V2")
        pa.add_argument("--color-scheme", default=None)
        pa.add_argument("--title")
        pa.add_argument("--x-title")
        pa.add_argument("--y-title")
        pa.add_argument("--prism-exe")
        pa.add_argument("--output")
        pa.add_argument("--stage-root", default=DEFAULT_STAGE_ROOT)
        pa.add_argument("--timeout", type=float, default=120.0)
    return p


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    if not args.command:
        parser.print_help()
        return 1
    try:
        if args.command == "doctor":
            exe = find_prism(args.prism_exe)
            print(json.dumps({"prism_exe": str(exe), "prism_dir": str(exe.resolve().parent)}, ensure_ascii=False, indent=2))
            return 0
        if args.command == "inspect-template":
            print(json.dumps(inspect_pzfx(Path(args.template).resolve()), ensure_ascii=False, indent=2))
            return 0
        if args.command == "plot":
            plot_command(args)
            return 0
        if args.command == "plot-excel":
            plot_excel_command(args)
            return 0
        if args.command in ("plot-anova", "plot-stats"):
            plot_anova_command(args)
            return 0
        raise ValueError("未知命令: %s" % args.command)
    except (ValueError, RuntimeError, OSError, ET.ParseError, subprocess.SubprocessError) as e:
        print(str(e), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
