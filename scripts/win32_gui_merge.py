# -*- coding: utf-8 -*-
"""Non-blocking Win32 + clipboard helpers used ONLY to drive Prism's native File -> Merge.

Never uses synchronous SendMessage to Prism windows (all message reads use SendMessageTimeoutW),
and uses physical mouse events + real clipboard Ctrl+V input for standard Windows file dialogs.
"""
from __future__ import print_function

import ctypes
import ctypes.wintypes as wt
import subprocess
import time

user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32
gdi32 = ctypes.windll.gdi32

try:
    user32.SetProcessDPIAware()
except Exception:
    pass

kernel32.GlobalAlloc.argtypes = [wt.UINT, ctypes.c_size_t]
kernel32.GlobalAlloc.restype = ctypes.c_void_p
kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
user32.OpenClipboard.argtypes = [ctypes.c_void_p]
user32.SetClipboardData.argtypes = [wt.UINT, ctypes.c_void_p]

SMTO_ABORTIFHUNG = 0x0002


def as_int(h):
    return h if isinstance(h, int) else int(h.value)


def safe_text(hwnd, timeout_ms=400):
    hwnd = as_int(hwnd)
    res = ctypes.c_size_t(0)
    ln = ctypes.c_size_t(0)
    ok = user32.SendMessageTimeoutW(ctypes.c_void_p(hwnd), 0x000E, 0, 0, SMTO_ABORTIFHUNG, timeout_ms, ctypes.byref(ln))
    n = min(int(ln.value) + 1, 512) if ok else 128
    buf = ctypes.create_unicode_buffer(max(n, 64))
    ok = user32.SendMessageTimeoutW(ctypes.c_void_p(hwnd), 0x000D, ctypes.c_size_t(len(buf)), ctypes.byref(buf), SMTO_ABORTIFHUNG, timeout_ms, ctypes.byref(res))
    return buf.value if ok else ""


def enum_windows(pid=None):
    out = []
    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, wt.HWND, wt.LPARAM)

    def cb(h, lp):
        if not user32.IsWindowVisible(h):
            return True
        wp = wt.DWORD()
        user32.GetWindowThreadProcessId(h, ctypes.byref(wp))
        if pid is not None and wp.value != pid:
            return True
        c = ctypes.create_unicode_buffer(64)
        user32.GetClassNameW(h, c, 64)
        r = wt.RECT()
        user32.GetWindowRect(h, ctypes.byref(r))
        out.append((as_int(h), c.value, safe_text(h), (r.left, r.top, r.right, r.bottom)))
        return True

    user32.EnumWindows(WNDENUMPROC(cb), 0)
    return out


def enum_children(hwnd):
    hwnd = as_int(hwnd)
    out = []
    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, wt.HWND, wt.LPARAM)

    def cb(h, lp):
        c = ctypes.create_unicode_buffer(64)
        user32.GetClassNameW(h, c, 64)
        r = wt.RECT()
        user32.GetWindowRect(h, ctypes.byref(r))
        cid = user32.GetDlgCtrlID(h)
        out.append((as_int(h), c.value, safe_text(h), cid, (r.left, r.top, r.right, r.bottom)))
        return True

    user32.EnumChildWindows(ctypes.c_void_p(hwnd), WNDENUMPROC(cb), 0)
    return out


def visible_children(hwnd):
    return [k for k in enum_children(hwnd) if user32.IsWindowVisible(ctypes.c_void_p(k[0]))]


def bring_front(hwnd):
    hwnd = as_int(hwnd)
    user32.SetWindowPos(ctypes.c_void_p(hwnd), ctypes.c_void_p(0), 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010 | 0x4000)
    time.sleep(0.25)
    user32.SetForegroundWindow(ctypes.c_void_p(hwnd))
    time.sleep(0.35)


def click_xy(x, y):
    user32.SetCursorPos(int(x), int(y))
    time.sleep(0.08)
    user32.mouse_event(0x0002, 0, 0, 0, 0)
    time.sleep(0.04)
    user32.mouse_event(0x0004, 0, 0, 0, 0)
    time.sleep(0.35)


def set_clipboard(text):
    data = (text + "\0").encode("utf-16-le")
    h = kernel32.GlobalAlloc(0x0042, len(data))
    p = kernel32.GlobalLock(h)
    ctypes.memmove(p, data, len(data))
    kernel32.GlobalUnlock(h)
    for _ in range(30):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.1)
    user32.EmptyClipboard()
    ok = user32.SetClipboardData(13, h)
    user32.CloseClipboard()
    if not ok:
        raise RuntimeError("无法写入剪贴板")


def paste_text(text):
    set_clipboard(text)
    user32.keybd_event(0x11, 0, 0, 0)
    time.sleep(0.05)
    user32.keybd_event(0x56, 0, 0, 0)
    time.sleep(0.08)
    user32.keybd_event(0x56, 0, 2, 0)
    user32.keybd_event(0x11, 0, 2, 0)
    time.sleep(0.35)


def press_enter():
    user32.keybd_event(0x0D, 0, 0, 0)
    time.sleep(0.08)
    user32.keybd_event(0x0D, 0, 2, 0)


def enter_path_in_dialog(dlg, file_path):
    bring_front(dlg)
    eds = [k for k in visible_children(dlg) if k[1] == "Edit"]
    if not eds:
        raise RuntimeError("文件对话框中未找到文件名输入框")
    # Choose bottom-most edit (filename field, not search box)
    eds.sort(key=lambda k: k[4][1])
    r = eds[-1][4]
    click_xy((r[0] + r[2]) // 2, (r[1] + r[3]) // 2)
    time.sleep(0.2)
    user32.keybd_event(0x11, 0, 0, 0)
    user32.keybd_event(0x41, 0, 0, 0)
    user32.keybd_event(0x41, 0, 2, 0)
    user32.keybd_event(0x11, 0, 2, 0)
    paste_text(file_path)
    time.sleep(0.3)
    press_enter()


def find_merge_dialog(pid, host_hwnd=None):
    for h, cls, title, r in enum_windows(pid):
        if cls == "#32770" and title == "Merge":
            if host_hwnd is None or as_int(user32.GetWindow(ctypes.c_void_p(h), 4)) == as_int(host_hwnd) or True:
                return h
    return None


def open_host_project(exe_path, host_file, timeout_open=25.0):
    """Launch a fresh Prism GUI and open host_file via Ctrl+O + clipboard paste."""
    import shutil
    from pathlib import Path
    work_dir = Path(host_file).parent
    p = subprocess.Popen([str(exe_path)])
    pid = p.pid
    time.sleep(12.0)
    # Cancel Welcome dialog if present
    for h, cls, title, r in enum_windows(pid):
        if cls == "#32770":
            for ch, c2, t2, cid, r2 in visible_children(h):
                if c2 == "Button" and t2 == "Cancel":
                    click_xy((r2[0] + r2[2]) // 2, (r2[1] + r2[3]) // 2)
                    time.sleep(1.5)
                    break

    mains = [w for w in enum_windows(pid) if w[1] == "IPMainClass11"]
    if not mains:
        raise RuntimeError("Prism GUI 启动后未找到主窗口")
    any_main = mains[0][0]
    bring_front(any_main)
    user32.PostMessageW(ctypes.c_void_p(any_main), 0x0111, 102, 0)  # File -> Open
    time.sleep(2.5)
    dlg = None
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        dlgs = [w[0] for w in enum_windows(pid) if w[1] == "#32770"]
        if dlgs:
            dlg = dlgs[0]
            break
        time.sleep(0.3)
    if not dlg:
        raise RuntimeError("未弹出 Open 文件对话框")
    enter_path_in_dialog(dlg, str(host_file))
    # Wait for document window title to contain host stem
    stem = Path(host_file).stem
    deadline = time.monotonic() + timeout_open
    host_hwnd = None
    while time.monotonic() < deadline:
        for h, cls, title, r in enum_windows(pid):
            if cls == "IPMainClass11" and stem in title:
                host_hwnd = h
                break
        if host_hwnd:
            break
        time.sleep(0.5)
    if not host_hwnd:
        raise RuntimeError("通过 Open 打开宿主工程超时（未识别到标题含 %s 的窗口）" % stem)
    time.sleep(2.0)
    return pid, host_hwnd


def merge_one_file(pid, host_hwnd, part_file):
    """Invoke File -> Merge (WM_COMMAND 111) on host window for a single file path."""
    bring_front(host_hwnd)
    user32.PostMessageW(ctypes.c_void_p(as_int(host_hwnd)), 0x0111, 111, 0)
    mdlg = None
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        mdlg = find_merge_dialog(pid)
        if mdlg:
            break
        time.sleep(0.3)
    if not mdlg:
        raise RuntimeError("未弹出 Merge 对话框")
    enter_path_in_dialog(mdlg, str(part_file))
    # Wait for Merge dialog to close; handle simple confirmation popups if any
    deadline = time.monotonic() + 45
    while time.monotonic() < deadline:
        if not (user32.IsWindow(ctypes.c_void_p(mdlg)) and user32.IsWindowVisible(ctypes.c_void_p(mdlg))):
            break
        time.sleep(0.5)
    if user32.IsWindowVisible(ctypes.c_void_p(mdlg)):
        raise RuntimeError("Merge 对话框未关闭（路径可能未被接受）: %s" % part_file)
    # Handle any follow-up message boxes (e.g. merge options with OK button)
    time.sleep(2.0)
    for h, cls, title, r in enum_windows(pid):
        if cls == "#32770":
            kids = visible_children(h)
            okbs = [k for k in kids if k[1] == "Button" and (k[3] == 1 or k[2] in ("OK", "确定", "是(&Y)", "Yes"))]
            if okbs and title not in ("Merge",):
                k = okbs[0]
                click_xy((k[4][0] + k[4][2]) // 2, (k[4][1] + k[4][3]) // 2)
                time.sleep(1.5)
    time.sleep(2.0)


def save_and_close_host(pid, host_hwnd):
    bring_front(host_hwnd)
    user32.PostMessageW(ctypes.c_void_p(as_int(host_hwnd)), 0x0111, 104, 0)  # Save
    time.sleep(6.0)
    # Close all document windows cleanly; force-close only leftover test process at end if needed
    user32.PostMessageW(ctypes.c_void_p(as_int(host_hwnd)), 0x0111, 110, 0)  # Exit
    time.sleep(5.0)
    # Handle any remaining save-confirm dialogs for our process
    for h, cls, title, r in enum_windows(pid):
        if cls == "#32770":
            for k in visible_children(h):
                if k[1] == "Button" and k[2] in ("是(&Y)", "是", "Yes", "OK", "确定"):
                    click_xy((k[4][0] + k[4][2]) // 2, (k[4][1] + k[4][3]) // 2)
                    time.sleep(2.0)
    subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True)
    time.sleep(1.5)
