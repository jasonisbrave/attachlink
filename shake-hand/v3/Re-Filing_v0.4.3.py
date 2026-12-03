# -*- coding: utf-8 -*-
"""Re-Filing — 审计底稿链接归集

扫描 → 预览 → 复制 → ZIP 部件级改写 → 校验 → 清单；归档操作记录留痕在 附件/_history。
"""

# ---------- 基础工具与 UI 底层 ----------
import base64
import ctypes
import hashlib
import zipfile
import shutil
import json
import getpass
import queue
import re
import subprocess
import threading
import webbrowser
from urllib.parse import urlparse, unquote, quote
import urllib.request
import os
import sys
import tempfile
import time
import uuid as _uuid
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, scrolledtext, simpledialog, ttk
from ctypes import wintypes

try:
    from PIL import Image, ImageDraw, ImageTk
except ImportError:
    Image = ImageDraw = ImageTk = None

try:
    import comtypes
    import comtypes.automation as auto
except ImportError:
    comtypes = auto = None

try:
    import pythoncom
    import win32com.client
    from win32com.shell import shell, shellcon
    COM_AVAILABLE = True
except ImportError:
    pythoncom = None
    win32com = None
    shell = shellcon = None
    COM_AVAILABLE = False

VERSION = "0.4.3"
CONTRACT_SCHEMA = 1  # 归档中介契约 v1 / RFjob schema 1
APP_NAME = "Re-Filing"
_RF_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0

# 扫描进度：单例操作，用模块级快照跨后台线程与 UI 轮询传递。
# 取消只在扫描期间挂 Event；其他调用 hash/遍历的代码不受影响。
_RF_SCAN = {"cancel": None, "done": False, "data": None,
            "changes": None, "error": "", "cancelled": False, "folder": "",
            "recovered": 0, "similar": 0, "remaining": [], "search_roots": []}
_RF_SCAN_PROGRESS = {"phase": "", "done": 0, "total": 0, "detail": "",
                     "target": "", "reason": "", "indeterminate": False}
# 手工指定后的补充搜索：独立进度快照，复用后台线程 + after 轮询，不占扫描进度窗
_RF_SUPP_PROGRESS = {"done": False, "msg": "", "files": 0, "hit": 0, "error": ""}
# 老格式 COM 读取会话：停止检测时可即时强杀本次新起的 Office 进程
_RF_LEGACY_STATE = {"pids": set(), "abort": None}


class RFScanCancelled(Exception):
    """用户在进度窗点了「停止检测」。"""


def rf_scan_tick(detail=None, phase=None, done=None, total=None, indeterminate=None,
                 target=None, reason=None):
    """报告扫描进度；已请求停止则抛 RFScanCancelled 中断当前扫描。"""
    cancel = _RF_SCAN.get("cancel")
    if cancel is not None and cancel.is_set():
        raise RFScanCancelled()
    p = _RF_SCAN_PROGRESS
    if phase is not None:
        p["phase"] = str(phase)
    if detail is not None:
        p["detail"] = str(detail)
    if done is not None:
        p["done"] = int(done)
    if total is not None:
        p["total"] = int(total)
    if indeterminate is not None:
        p["indeterminate"] = bool(indeterminate)
    if target is not None:
        p["target"] = str(target)
    if reason is not None:
        p["reason"] = str(reason)

# 发布页地址（更新链路用）。换仓库只改这一处。
RELEASE_PAGE_URL = "https://github.com/YehOlt/Re-Filing/releases"
_REPO_ROOT = RELEASE_PAGE_URL.rsplit("/releases", 1)[0]
README_URL = _REPO_ROOT + "/blob/main/README.md"
_API_ROOT = _REPO_ROOT.replace("github.com/", "api.github.com/repos/")
MANIFEST_API = _API_ROOT + "/contents/update.json?ref=main"
MANIFEST_RAW = _REPO_ROOT.replace(
    "github.com/", "raw.githubusercontent.com/") + "/refs/heads/main/update.json"
UPDATE_MAX_MANIFEST = 64 * 1024
UPDATE_MAX_EXE = 200 * 1024 * 1024
_PLACEHOLDER_SHA = "0" * 64


# ---------- 工作区矩形（最大化用） ----------
class _WorkArea(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]


# ---------- 应用图标 ----------
_ICON_PATH = {}
_ICON_KEEPALIVE = {}


def _render_app_icon(px):
    """蓝底圆角 + 白色双环链条。1024 画布超采样，小尺寸不毛边。"""
    size = 1024
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((24, 24, size - 24, size - 24), radius=224, fill="#2563EB")
    w = 62
    d.ellipse((176, 336, 560, 688), outline="#FFFFFF", width=w)
    d.ellipse((464, 336, 848, 688), outline="#FFFFFF", width=w)
    return img.resize((px, px), Image.LANCZOS)


def _app_icon_path():
    if "ico" in _ICON_PATH:
        return _ICON_PATH["ico"]
    path = None
    try:
        fd, path = tempfile.mkstemp(suffix=".ico", prefix="ReFiling_")
        os.close(fd)
        _render_app_icon(256).save(
            path, format="ICO",
            sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    except Exception:
        path = None
    _ICON_PATH["ico"] = path
    return path


def _set_window_icon(win):
    path = _app_icon_path()
    if not path:
        return
    try:
        win.iconbitmap(default=path)
    except Exception:
        pass


def _apply_taskbar_identity(root):
    """把无边框根窗口登记成任务栏窗口，并设上大小两号图标。

    overrideredirect 每次变化都会重建 HWND，扩展样式与图标随之丢失，
    所以最小化 / 还原之后都要再调一次。
    """
    if os.name != "nt":
        return
    try:
        user32 = ctypes.windll.user32
        user32.GetAncestor.restype = ctypes.c_void_p
        user32.GetAncestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]
        hwnd = user32.GetAncestor(ctypes.c_void_p(root.winfo_id()), 2)
        if not hwnd:
            return
        GWL_EXSTYLE = -20
        WS_EX_APPWINDOW = 0x00040000
        WS_EX_TOOLWINDOW = 0x00000080
        style = user32.GetWindowLongW(ctypes.c_void_p(hwnd), GWL_EXSTYLE)
        style = (style | WS_EX_APPWINDOW) & ~WS_EX_TOOLWINDOW
        user32.SetWindowLongW(ctypes.c_void_p(hwnd), GWL_EXSTYLE, style)
        img = _render_app_icon(32)
        hicon = ctypes.windll.user32.CreateIconIndirect  # 占位，实际用 PhotoImage 转 ico
        del hicon
        WM_SETICON, ICON_SMALL, ICON_BIG = 0x0080, 0, 1
        path = _app_icon_path()
        if not path:
            return
        LR_LOADFROMFILE, IMAGE_ICON = 0x0010, 1
        for which, px in ((ICON_SMALL, 16), (ICON_BIG, 32)):
            key = (path, px)
            handle = _ICON_KEEPALIVE.get(key)
            if handle is None:
                handle = user32.LoadImageW(None, path, IMAGE_ICON, px, px, LR_LOADFROMFILE)
                _ICON_KEEPALIVE[key] = handle
            if handle:
                user32.SendMessageW(ctypes.c_void_p(hwnd), WM_SETICON, which, handle)
    except Exception:
        pass


# ---------- 自绘滚动条 ----------
class _ZScrollbar(tk.Canvas):
    """水槽 + 滑块，无箭头按钮；颜色只认主题色板。"""

    def __init__(self, master, command=None, width=10, trough=None, thumb=None, **kw):
        super().__init__(master, width=width, highlightthickness=0, bd=0,
                         takefocus=0, bg=trough, **kw)
        self._command = command
        self._thumb_color = thumb
        self._first, self._last = 0.0, 1.0
        self._drag_first = None
        self._drag_y = 0
        self.bind("<Button-1>", self._press)
        self.bind("<B1-Motion>", self._drag)
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<Configure>", lambda _e: self._redraw())

    def set(self, first, last):
        self._first, self._last = float(first), float(last)
        self._redraw()

    def _thumb_geom(self):
        h = self.winfo_height()
        if h <= 0 or self._last - self._first >= 1.0:
            return None
        top = int(self._first * h)
        return top, max(int(self._last * h), top + 24)

    def _redraw(self):
        self.delete("all")
        geom = self._thumb_geom()
        if geom is None:
            return
        top, bottom = geom
        w = self.winfo_width()
        self.create_oval(1, top, w - 1, bottom, fill=self._thumb_color, outline="")

    def _moveto(self, fraction):
        if self._command:
            self._command("moveto", max(0.0, min(1.0, fraction)))

    def _press(self, e):
        geom = self._thumb_geom()
        if geom is not None and geom[0] <= e.y <= geom[1]:
            self._drag_first, self._drag_y = self._first, e.y
        else:
            h = self.winfo_height()
            if h > 0:
                span = self._last - self._first
                self._moveto(e.y / h - span / 2)

    def _drag(self, e):
        if self._drag_first is None:
            return
        h = self.winfo_height()
        if h > 0:
            self._moveto(self._drag_first + (e.y - self._drag_y) / h)

    def _release(self, _e):
        self._drag_first = None


def _ellipsis_middle(text, limit):
    """超长路径取中段截断：保住头尾（盘符与文件名），中间用 … 代替。"""
    text = str(text)
    if len(text) <= limit:
        return text
    half = max(4, (limit - 1) // 2)
    return text[:half] + "…" + text[-half:]


def _pick_cell(text, with_box=True):
    """链接显示文字 / 源文件名列左侧留出勾选框位置；自定义列整格可编辑，不留位。"""
    return ("   " if with_box else "") + str(text)


def _src_cell(text):
    """链接所在位置列留出勾选图标与层级缩进的位置，避免文字压在图标上。"""
    return "  " + str(text)




# ---------- 扫描引擎：索引 / 查找 / 扫描 ----------
import os, re, html, zipfile, hashlib, shutil, tempfile, time, threading
from urllib.parse import urlparse, unquote, quote
from xml.sax.saxutils import escape as xml_escape

OFFICE_EXT = {".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".pptm"}
OLD_EXT = {".doc", ".xls", ".xlsb", ".ppt"}
# 老格式只读读取：COM ProgID -> 打开方法标记（不另存、不改写原件）。
# 只读取超链接集合供查看，行统一标为 legacy，不可勾选、不归集。
LEGACY_READ_PROGID = {
    ".xls": "Excel.Application",
    ".xlsb": "Excel.Application",
    ".doc": "Word.Application",
}
SKIP_DIRS = {"_history"}
ARCHIVE_DIR = "附件"
COLLECTIBLE = {"ok", "renamed", "lan", "folder"}
LEGACY_READ_TIMEOUT = 20  # 单份老格式 COM 读取超时（秒），超时强杀本次进程


def rf_office_exe_name(prog_id):
    return "WINWORD.EXE" if prog_id == "Word.Application" else "EXCEL.EXE"


def rf_office_pids(name):
    """按进程名取当前 PID 集合（GBK 解码，避免中文系统输出报错）。"""
    try:
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq " + name, "/FO", "CSV", "/NH"],
            capture_output=True, encoding="gbk", errors="ignore",
            creationflags=_RF_NO_WINDOW, timeout=5).stdout or ""
    except Exception:
        return set()
    pids = set()
    for line in out.splitlines():
        cols = [c.strip('" ') for c in line.split('","')]
        if len(cols) >= 2 and cols[1].isdigit():
            pids.add(int(cols[1]))
    return pids


def rf_kill_pids(pids):
    """强杀指定 PID；只针对本次 DispatchEx 新起的进程。"""
    for pid in pids:
        try:
            subprocess.run(["taskkill", "/PID", str(pid), "/F", "/T"],
                           capture_output=True, creationflags=_RF_NO_WINDOW, timeout=5)
        except Exception:
            pass


class _LegacyWatchdog(threading.Thread):
    """看门狗：超时或用户点停止时强杀本次 COM 进程，解除模态框造成的卡死。"""

    def __init__(self, new_pids, done, aborted=None):
        super().__init__(daemon=True)
        self.new_pids = set(new_pids)
        self.done = done
        self.aborted = aborted or threading.Event()

    def run(self):
        deadline = time.monotonic() + LEGACY_READ_TIMEOUT
        while not self.done.is_set():
            if self.aborted.is_set():
                rf_kill_pids(self.new_pids)
                return
            if time.monotonic() >= deadline:
                rf_kill_pids(self.new_pids)
                return
            self.aborted.wait(0.1)
        # done 已置位：正常结束，交给调用方收尾，不误杀


def rf_legacy_hyperlinks(path, prog_id):
    """只读打开老格式，返回超链接列表 [{cell, disp, raw}]；失败抛异常。"""
    pythoncom.CoInitialize()
    app = doc = None
    opened = False
    out = []
    done = threading.Event()
    aborted = threading.Event()
    watchdog = None
    before_pids = rf_office_pids(rf_office_exe_name(prog_id))
    try:
        app = win32com.client.DispatchEx(prog_id)
        # 只对本次新起的进程装看门狗，绝不动用户自己开的 Office
        new_pids = rf_office_pids(rf_office_exe_name(prog_id)) - before_pids
        _RF_LEGACY_STATE.update({"pids": set(new_pids), "abort": aborted})
        if new_pids:
            watchdog = _LegacyWatchdog(new_pids, done, aborted)
            watchdog.start()
        for attr, val in (("Visible", False), ("DisplayAlerts", False)):
            try:
                setattr(app, attr, val)
            except Exception:
                pass
        if prog_id == "Excel.Application":
            try:
                app.AskToUpdateLinks = False
            except Exception:
                pass
            doc = app.Workbooks.Open(path, UpdateLinks=0, ReadOnly=True)
            opened = True
            for ws in doc.Worksheets:
                try:
                    links = ws.Hyperlinks
                except Exception:
                    links = []
                for hl in links:
                    try:
                        cell = str(hl.Range.Address or "").replace("$", "")
                    except Exception:
                        cell = ""
                    try:
                        disp = str(hl.TextToDisplay or "")
                    except Exception:
                        disp = ""
                    try:
                        raw = str(hl.Address or "")
                    except Exception:
                        raw = ""
                    out.append({"cell": cell, "disp": disp, "raw": raw,
                                "sheet": ws.Name})
                # HYPERLINK() 公式不在 Hyperlinks 集合里，直接解析 UsedRange 的公式数组
                try:
                    used = ws.UsedRange
                    first_row, first_col = used.Row, used.Column
                    grid = used.Formula
                    if not isinstance(grid, tuple):
                        grid = ((grid,),)
                    for ri, row in enumerate(grid):
                        if not isinstance(row, tuple):
                            row = (row,)
                        for ci, value in enumerate(row):
                            formula = str(value or "")
                            if "HYPERLINK" not in formula.upper():
                                continue
                            paths = re.findall(r'"([^"<>]*)"', formula)
                            if not paths:
                                continue
                            raw = paths[0]
                            disp = paths[1] if len(paths) > 1 else ""
                            try:
                                ref = str(ws.Cells.Item(first_row + ri,
                                                        first_col + ci).Address or "").replace("$", "")
                            except Exception:
                                ref = ""
                            out.append({"cell": ref, "disp": disp, "raw": raw,
                                        "sheet": ws.Name})
                except Exception:
                    pass
        else:
            doc = app.Documents.Open(path, ReadOnly=True, AddToRecentFiles=False)
            opened = True
            for hl in doc.Hyperlinks:
                try:
                    disp = str(hl.TextToDisplay or "")
                except Exception:
                    disp = ""
                try:
                    raw = str(hl.Address or "")
                except Exception:
                    raw = ""
                out.append({"cell": "", "disp": disp, "raw": raw, "sheet": "正文"})
        return out
    finally:
        done.set()  # 正常/异常结束都撤销看门狗，避免误杀
        _RF_LEGACY_STATE.update({"pids": set(), "abort": None})
        try:
            if opened and doc is not None:
                doc.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()
        # Quit 可能因模态框失效；补一道：只清本次新起的进程
        try:
            leftover = rf_office_pids(rf_office_exe_name(prog_id)) - before_pids
            if leftover:
                rf_kill_pids(leftover)
                # 强杀后句柄可能延迟释放，留一小段缓冲再交还控制权，
                # 避免紧接着改写同一目录底稿时被 Windows 拒绝替换。
                time.sleep(0.3)
        except Exception:
            pass


def rf_scan_legacy(path, folder, idx):
    """老格式只读扫描：读出链接并标记仅查看，不归集、不改写。"""
    ext = os.path.splitext(path)[1].lower()
    prog_id = LEGACY_READ_PROGID.get(ext)
    fname = os.path.basename(path)
    if not prog_id:
        return [rf_skip_row(fname, "老格式 · 跳过", path, ext)]
    if not COM_AVAILABLE:
        return [rf_skip_row(fname, "老格式 · 跳过（本机缺少 Office 读取组件）", path, ext)]
    try:
        links = rf_legacy_hyperlinks(path, prog_id)
    except Exception:
        return [rf_skip_row(fname, "老格式 · 读取失败（文件可能已损坏或被占用）", path, ext)]
    rows = []
    doc_dir = os.path.dirname(path)
    for seq, link in enumerate(links, 1):
        raw = link.get("raw") or ""
        if not raw:
            continue
        resolved = rf_resolve_target(raw, doc_dir,
                                     lambda p: rf_exists_cached(p, idx, any_path=True))
        if not resolved:
            continue
        local, uri, lan, fragment = resolved
        disp = link.get("disp") or os.path.basename(local.rstrip("\\/")) or "未命名"
        sheet = link.get("sheet") or ""
        cell = link.get("cell") or ""
        where = (sheet + ("!" + cell if cell else "")) if sheet else "第 %d 处" % seq
        rows.append(dict(
            src=where, ref_key="%s#legacy%d" % (fname, seq),
            sheet=sheet, cell=cell,
            display=disp, attach=os.path.basename(local.rstrip("\\/")) or "未命名",
            keep="—", custom="", final="—", refs="—",
            status="老格式 · 仅查看（不归集）", state="legacy",
            target="—", check=False, picked=False,
            path=path, hash="", origin=local, local=local, raw=raw,
            expr=None, uri=uri, lan=lan, fragment=fragment,
            rels_part=None, part="", rid=None, disp_anchor=None,
            found="", kind="legacy",
        ))
    if not rows:
        return [rf_skip_row(fname, "老格式 · 未发现可识别的超链接", path, ext)]
    return rows


# ---------- Excel 占用检测与精确关闭（COM） ----------
_OBJID_NATIVEOM = -16
_IID_IDISPATCH = comtypes.GUID("{00020400-0000-0000-C000-000000000046}") if comtypes else None
_oleacc = ctypes.windll.oleacc if sys.platform == "win32" else None
_user32 = ctypes.windll.user32 if sys.platform == "win32" else None
if _oleacc and comtypes:
    _oleacc.AccessibleObjectFromWindow.argtypes = [
        wintypes.HWND, wintypes.DWORD, ctypes.POINTER(comtypes.GUID),
        ctypes.POINTER(ctypes.c_void_p)]
    _oleacc.AccessibleObjectFromWindow.restype = ctypes.HRESULT


def rf_excel_lock_file(path):
    """Office 打开文档时会在同目录留下 ~$ 锁文件；仅作快速预判。"""
    d, n = os.path.split(os.path.abspath(path))
    return os.path.join(d, "~$" + n)


def rf_excel_doc_windows():
    """枚举 EXCEL.EXE 的 EXCEL7 文档窗口，供 COM 取 Application。"""
    if not _user32:
        return []
    cb = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    tops = []

    def top_cb(hwnd, _lp):
        buf = ctypes.create_unicode_buffer(64)
        _user32.GetClassNameW(hwnd, buf, 64)
        if buf.value != "XLMAIN":
            return True
        tops.append(hwnd)
        return True

    _user32.EnumWindows(cb(top_cb), 0)
    docs = []

    def child_cb(hwnd, _lp):
        buf = ctypes.create_unicode_buffer(64)
        _user32.GetClassNameW(hwnd, buf, 64)
        if buf.value == "EXCEL7":
            docs.append(hwnd)
        return True

    for top in tops:
        _user32.EnumChildWindows(top, cb(child_cb), 0)
    return docs


def rf_excel_app(hwnd):
    """从 EXCEL7 窗口取 Excel Application 动态对象，失败返回 None。"""
    if not (_oleacc and comtypes):
        return None
    out = ctypes.c_void_p()
    hr = _oleacc.AccessibleObjectFromWindow(
        hwnd, wintypes.DWORD(_OBJID_NATIVEOM),
        ctypes.byref(_IID_IDISPATCH), ctypes.byref(out))
    if hr != 0 or not out.value:
        return None
    try:
        unk = ctypes.cast(out, ctypes.POINTER(comtypes.IUnknown))
        disp = unk.QueryInterface(auto.IDispatch)
        dispid = disp.GetIDsOfNames("Application")[0]
        return disp.Invoke(dispid, _invkind=auto.DISPATCH_PROPERTYGET)
    except Exception:
        return None


def rf_excel_open_docs():
    """返回 {normcase路径: (Application, workbook)}，只列真实打开的文档。"""
    found = {}
    for hwnd in rf_excel_doc_windows():
        app = rf_excel_app(hwnd)
        if app is None:
            continue
        try:
            count = app.Workbooks.Count
        except Exception:
            continue
        for i in range(1, count + 1):
            try:
                wb = app.Workbooks.Item(i)
                full = wb.FullName
            except Exception:
                continue
            if full:
                found[os.path.normcase(os.path.abspath(full))] = (app, wb)
    return found


def rf_excel_close_doc(path):
    """关闭指定底稿（SaveChanges=False），不动其它工作簿。返回是否成功。"""
    docs = rf_excel_open_docs()
    item = docs.get(os.path.normcase(os.path.abspath(path)))
    if item is None:
        return False
    _app, wb = item
    try:
        wb.Close(SaveChanges=False)
        return True
    except Exception:
        return False


def rf_doc_locked(path):
    """底稿是否被 Excel 打开：锁文件预判 + COM 精确核对。"""
    if not os.path.isfile(rf_excel_lock_file(path)):
        return False
    if not comtypes:
        return True
    try:
        return os.path.normcase(os.path.abspath(path)) in rf_excel_open_docs()
    except Exception:
        return True


def rf_sha256(path):
    h = hashlib.sha256()
    n = 0
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
            n += 1
            if n % 4 == 0:
                rf_scan_tick(detail=os.path.basename(path))
    return h.hexdigest()


def rf_xml_pattern(text):
    """把普通文本转成可匹配 XML 数值实体/转义实体的正则。"""
    parts = []
    for ch in text:
        cp = ord(ch)
        forms = [re.escape(ch), "&#%d;" % cp, "&#x%X;" % cp, "&#x%x;" % cp]
        if ch == "&":
            forms.append("&amp;")
        elif ch == "<":
            forms.append("&lt;")
        elif ch == ">":
            forms.append("&gt;")
        elif ch == '"':
            forms.append("&quot;")
        parts.append("(?:" + "|".join(dict.fromkeys(forms)) + ")")
    return "".join(parts)


def rf_part_text(z, name, decode_entities=False):
    txt = z.read(name).decode("utf-8", "replace")
    return html.unescape(txt) if decode_entities else txt


def rf_rels_part_for(part):
    d = os.path.dirname(part)
    base = os.path.basename(part)
    return (d + "/_rels/" if d else "_rels/") + base + ".rels"


def rf_rels_target_map(z):
    mp = {}
    for name in z.namelist():
        if not name.endswith(".rels"):
            continue
        txt = rf_part_text(z, name, True)
        for m in re.finditer(r"<Relationship\b([^>]*?)/?>", txt):
            attrs = m.group(1)
            typ = re.search(r'Type=["\']([^"\']+)', attrs)
            rid = re.search(r'Id=["\']([^"\']+)', attrs)
            tgt = re.search(r'Target=["\']([^"\']+)', attrs)
            if typ and rid and tgt and typ.group(1).rstrip("/").endswith("/hyperlink"):
                mp[(name, rid.group(1))] = tgt.group(1)
    return mp


def rf_sheet_name_map(z):
    """从 xl/workbook.xml + rels 建立「工作表部件名 → 真实表名」映射。
    例：sheet4 → 审定表。用于把 sheet4!AA9 显示成 审定表!AA9。"""
    names = set(z.namelist())
    if "xl/workbook.xml" not in names:
        return {}
    try:
        wb = rf_part_text(z, "xl/workbook.xml", True)
        rels_name = "xl/_rels/workbook.xml.rels"
        rid_target = {}
        if rels_name in names:
            rels = rf_part_text(z, rels_name, True)
            for m in re.finditer(r"<Relationship\b([^>]*?)/?>", rels):
                attrs = m.group(1)
                rid = re.search(r'Id=["\']([^"\']+)', attrs)
                tgt = re.search(r'Target=["\']([^"\']+)', attrs)
                typ = re.search(r'Type=["\']([^"\']+)', attrs)
                if rid and tgt and (not typ or typ.group(1).rstrip("/").endswith("/worksheet")):
                    rid_target[rid.group(1)] = tgt.group(1).lstrip("/")
        out = {}
        for m in re.finditer(r"<sheet\b([^>]*?)/?>", wb):
            attrs = m.group(1)
            name = re.search(r'name=["\']([^"\']+)', attrs)
            rid = re.search(r'r:id=["\']([^"\']+)', attrs)
            if not name:
                continue
            target = rid_target.get(rid.group(1), "") if rid else ""
            part = os.path.basename(target)
            if part.lower().endswith(".xml"):
                out[os.path.splitext(part)[0]] = html.unescape(name.group(1))
        return out
    except Exception:
        return {}


def rf_near_ref(txt, pos):
    head = txt[max(0, pos - 320):pos]
    cells = re.findall(r'<c\b[^>]*\br="([A-Z]+\d+)"', head)
    return cells[-1] if cells else ""


def rf_hyperlinks_from_xml(txt):
    out = []
    for m in re.finditer(r"<(w:hyperlink|hyperlink)\b([^>]*)>(.*?)</\1>", txt, re.S):
        attrs, inner = m.group(2), m.group(3)
        rid = re.search(r'r:id=["\']([^"\']+)', attrs)
        anchor = re.search(r'(?:w:anchor|location)=["\']([^"\']+)', attrs)
        ref = re.search(r'\bref=["\']([^"\']+)', attrs)
        disp = " ".join(re.findall(r"<(?:w:|a:)?t\b[^>]*>(.*?)</(?:w:|a:)?t>", inner, re.S))
        disp = re.sub(r"<[^>]+>", "", disp).strip()
        out.append({"rid": rid.group(1) if rid else None, "disp": disp,
                    "kind": "internal" if anchor else ("rel" if rid else "skip"),
                    "raw": None, "ref": ref.group(1) if ref else "",
                    "disp_anchor": {"kind": "wrel", "rid": rid.group(1)} if rid else None})
    for m in re.finditer(r"<(w:hyperlink|hyperlink)\b([^>]*?)/>", txt):
        attrs = m.group(2)
        rid = re.search(r'r:id=["\']([^"\']+)', attrs)
        anchor = re.search(r'(?:w:anchor|location)=["\']([^"\']+)', attrs)
        ref = re.search(r'\bref=["\']([^"\']+)', attrs)
        disp = re.search(r'\bdisplay=["\']([^"\']+)', attrs)
        out.append({"rid": rid.group(1) if rid else None,
                    "disp": html.unescape(disp.group(1)) if disp else "",
                    "kind": "internal" if anchor else ("rel" if rid else "skip"),
                    "raw": None, "ref": ref.group(1) if ref else "",
                    "disp_anchor": {"kind": "xrel", "ref": ref.group(1)} if ref.group(1) else None})
    for m in re.finditer(r"<a:hlinkClick\b([^>]*?)/>", txt):
        rid = re.search(r'r:id=["\']([^"\']+)', m.group(1))
        if not rid:
            continue
        tail = txt[m.end():m.end() + 500]
        dt = re.search(r"<a:t\b[^>]*>(.*?)</a:t>", tail, re.S)
        disp = re.sub(r"<[^>]+>", "", dt.group(1)).strip() if dt else ""
        out.append({"rid": rid.group(1), "disp": disp, "kind": "rel",
                    "raw": None, "ref": "",
                    "disp_anchor": {"kind": "prel", "rid": rid.group(1)}})
    for m in re.finditer(r'HYPERLINK\s+"([^"]+)"', txt, re.I):
        tail = txt[m.end():m.end() + 600]
        sep = re.search(r'w:fldCharType=["\']separate["\'][^>]*/?>(.*?)<w:t\b[^>]*>(.*?)</w:t>', tail, re.S)
        disp = re.sub(r"<[^>]+>", "", sep.group(2)).strip() if sep else ""
        out.append({"rid": None, "disp": disp, "kind": "field",
                    "raw": m.group(1), "ref": rf_near_ref(txt, m.start()),
                    "disp_anchor": {"kind": "field", "raw": m.group(1)}})
    for m in re.finditer(r'HYPERLINK\(\s*([^<>]*?)\s*,\s*"([^"<>]*)"\s*\)', txt, re.I):
        expr, disp = m.group(1), m.group(2)
        raw = "".join(re.findall(r'"([^"<>]*)"', expr))
        if not raw:
            continue
        out.append({"rid": None, "disp": disp, "kind": "formula",
                    "raw": raw, "expr": expr, "ref": rf_near_ref(txt, m.start()),
                    "disp_anchor": {"kind": "formula", "whole": m.group(0)}})
    for m in re.finditer(r'HYPERLINK\(\s*"([^"<>]*)"\s*\)', txt, re.I):
        raw = m.group(1)
        if not raw:
            continue
        out.append({"rid": None, "disp": "", "kind": "formula",
                    "raw": raw, "expr": '"%s"' % raw,
                    "ref": rf_near_ref(txt, m.start()),
                    "disp_anchor": {"kind": "formula"}})
    return out


def rf_resolve_target(raw, doc_dir, exists=None):
    """返回 (本地路径, URI风格, 局域网, 跨文件片段)。"""
    exists = exists or os.path.exists
    s = (raw or "").strip()
    if not s or s.startswith("#"):
        return None
    low = s.lower()
    if low.startswith(("http://", "https://", "mailto:", "ftp:")):
        return None
    uri = low.startswith("file:")
    lan = False
    if low.startswith("file:///"):
        u = urlparse(s)
        p = unquote(u.path).lstrip("/")
        if re.match(r"^[A-Za-z]:", p):
            local = p
        elif u.netloc:
            local = "\\\\" + u.netloc + p.replace("/", "\\")
            lan = True
        else:
            return None
    elif low.startswith("file://"):
        u = urlparse(s)
        p = unquote(u.path).lstrip("/")
        local = "\\\\" + u.netloc + "\\" + p.replace("/", "\\")
        lan = True
    elif s.startswith("//"):
        local = "\\\\" + s[2:].replace("/", "\\")
        lan = True
    elif s.startswith("\\\\"):
        local = s
        lan = True
    elif "%" in s:
        # 可移植占位符路径（%USERPROFILE% 等）：先展开，展开成功且为
        # 绝对路径按绝对路径处理；展不开才回退相对底稿目录。
        exp = rf_resolve_path(s)
        if exp and exp != s and os.path.isabs(exp):
            local = exp
        else:
            local = os.path.join(doc_dir, s)
    elif re.match(r"^[A-Za-z]:[\\/]", s):
        local = s
    else:
        local = os.path.join(doc_dir, s)
    local = os.path.normpath(local)
    fragment = False
    if not exists(local) and "#" in s:
        head = s.split("#", 1)[0].strip()
        if head:
            cand = os.path.normpath(os.path.join(doc_dir, head) if not os.path.isabs(head) else head)
            if exists(cand):
                local, fragment = cand, True
    if not exists(local) and "%" in local:
        dec = os.path.normpath(unquote(local))
        if exists(dec):
            local = dec
    return local, uri, lan, fragment


def rf_in_archive(path, root):
    # 只认底稿根目录下那一个归档夹；外部路径里恰好有同名「附件」目录不算，
    # 否则 OneDrive\附件 这类链接会被误判成"已归档、不重复复制"。
    if not rf_under_root(path, root):
        return False
    try:
        rel = os.path.relpath(path, root)
    except ValueError:
        return False
    parts = rel.split(os.sep)
    return bool(parts) and parts[0] == ARCHIVE_DIR


def rf_under_root(path, root):
    try:
        return os.path.commonpath([os.path.abspath(path), os.path.abspath(root)]) == os.path.abspath(root)
    except ValueError:
        return False


def rf_path_roots():
    """本机可移植路径根：OneDrive 优先于用户目录。"""
    out = []
    if os.name != "nt":
        return out
    seen = set()

    def add(token, root):
        if not root or not os.path.isdir(root):
            return
        key = os.path.normcase(os.path.abspath(root))
        if key in seen:
            return
        seen.add(key)
        out.append((token, key))

    for name in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        add("%OneDrive%", os.environ.get(name, "").strip())
    try:
        import winreg
        base = r"Software\Microsoft\OneDrive\Accounts"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base) as key:
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(key, i)
                except OSError:
                    break
                i += 1
                try:
                    with winreg.OpenKey(key, sub) as sk:
                        val, _ = winreg.QueryValueEx(sk, "UserFolder")
                    add("%OneDrive%", val)
                except OSError:
                    pass
    except Exception:
        pass
    add("%USERPROFILE%", os.environ.get("USERPROFILE", "").strip())
    return out


def rf_store_path(path):
    """把本机绝对路径转成跨机可展开的占位符路径。"""
    if not path or os.name != "nt" or "%" in path:
        return path
    p = os.path.abspath(path)
    pn = os.path.normcase(p)
    best = None
    for token, root in rf_path_roots():
        try:
            if os.path.commonpath([pn, root]) != root:
                continue
            if best is None or len(root) > len(best[0]):
                best = (root, token)
        except (OSError, ValueError):
            continue
    if best is None:
        return path
    rel = os.path.relpath(p, best[0])
    return best[1] if rel in (".", "") else best[1] + os.sep + rel


def rf_resolve_path(stored):
    """展开占位符；变量缺失时保留原占位符，交给 hash 找回兜底。"""
    if not stored:
        return ""
    if os.name != "nt":
        return stored
    p = os.path.expandvars(stored)
    if "%" in p:
        for token, root in rf_path_roots():
            p = re.sub(re.escape(token), lambda _m: root, p, flags=re.I)
    return p if "%" not in p else stored


def rf_walk_files(roots, include_archive=False):
    seen = set()
    for root in roots:
        if not root or not os.path.isdir(root):
            continue
        for r, dirs, names in os.walk(root):
            dirs[:] = [d for d in dirs if d not in SKIP_DIRS and (include_archive or d != ARCHIVE_DIR)]
            for n in names:
                full = os.path.join(r, n)
                key = os.path.normcase(os.path.abspath(full))
                if key not in seen:
                    seen.add(key)
                    rf_scan_tick(detail=n)
                    yield full


def rf_build_index(root, include_archive=True):
    """整次扫描只遍历一次所选文件夹，后续断链查找全部走这里的缓存。"""
    idx = {"all": [], "by_name": {}, "digests": {}, "hashes": {}, "exists": {}}
    oplog = os.path.join(root or "", ARCHIVE_DIR, "_history", OPLOG_FILE)
    if os.path.isfile(oplog):
        try:
            with open(oplog, encoding="utf-8-sig") as f:
                idx["digests"] = rf_digest_map_from_oplog(f.read())
        except (OSError, ValueError):
            pass
    for full in rf_walk_files([root], include_archive=include_archive):
        idx["all"].append(full)
        idx["by_name"].setdefault(os.path.basename(full).lower(), []).append(full)
    return idx


def rf_hash_cached(path, idx):
    key = os.path.normcase(os.path.abspath(path))
    cache = idx["hashes"]
    if key not in cache:
        try:
            cache[key] = rf_sha256(path)
        except OSError:
            cache[key] = ""
    return cache[key]


def rf_exists_cached(path, idx, is_dir=False, any_path=False):
    key = (os.path.normcase(os.path.abspath(path)), "any" if any_path else is_dir)
    cache = idx["exists"]
    if key not in cache:
        probe = os.path.exists if any_path else (os.path.isdir if is_dir else os.path.isfile)
        if str(path).startswith("\\\\") or str(path).startswith("//"):
            box = []
            done = threading.Event()
            def work():
                try:
                    box.append(bool(probe(path)))
                except OSError:
                    box.append(False)
                finally:
                    done.set()
            start_bg(work)
            done.wait(0.6)
            cache[key] = bool(box) and box[0]
        else:
            try:
                cache[key] = bool(probe(path))
            except OSError:
                cache[key] = False
    return cache[key]


def rf_find_by_index(idx, name, digest=""):
    """按内容标记找回；有 digest 时只认 hash 一致，不用同名冒充找回。"""
    base = os.path.basename(name)
    candidates = idx["by_name"].get(base.lower(), [])
    if digest:
        rf_scan_tick(phase="按内容找回源文件", indeterminate=True)
        for full in candidates:
            rf_scan_tick(detail=os.path.basename(full))
            if rf_hash_cached(full, idx) == digest:
                return full
        for full in idx["all"]:
            rf_scan_tick(detail=os.path.basename(full))
            if rf_hash_cached(full, idx) == digest:
                return full
        rf_scan_tick(indeterminate=False)
        return None
    return candidates[0] if candidates else None


def rf_sheet_name(sheet_map, part):
    """把工作表部件名（sheet4）翻成真实表名（审定表）；查不到就回退部件名。"""
    key = os.path.splitext(os.path.basename(part or ""))[0]
    return (sheet_map or {}).get(key, key)


def rf_location_label(path, part, ref, seq, sheet_map=None):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".docx", ".docm"):
        return "正文" + ("!" + ref if ref else "")
    if ext in (".xlsx", ".xlsm"):
        sheet = rf_sheet_name(sheet_map, part)
        return sheet + ("!" + ref if ref else " · %d" % seq)
    return "第 %d 张" % seq


def rf_cell_ref(fname, row):
    """底稿位置：底稿!工作表!单元格（Word 为 底稿!正文!定位）；缺信息时退回 src 或 ref_key。"""
    src = str(row.get("src") or "").strip()
    if src and src != "—":
        return "%s!%s" % (fname, src)
    sheet = str(row.get("sheet") or "").strip()
    cell = str(row.get("cell") or "").strip()
    if sheet and cell:
        return "%s!%s!%s" % (fname, sheet, cell)
    if sheet:
        return "%s!%s" % (fname, sheet)
    return str(row.get("ref_key") or "—")


def rf_row_actionable(row):
    """行是否开放勾选与命名：可归集行照旧，已归档行也开放（用于改归档名）。"""
    return bool(row.get("check", False)) or row.get("state") == "archived"


def rf_error_explain(exc, action):
    """把异常原文翻成白话原因与下一步动作。"""
    text = str(exc)
    low = text.lower()
    if (isinstance(exc, PermissionError) or "permission" in low
            or "被占用" in text or "另一个程序" in text):
        return ("底稿或附件正被 Excel 等其他程序占用，程序无法写入。",
                "1. 保存并关闭相关底稿；" + '\n' + "2. 再点一次「%s」。" % action)
    if isinstance(exc, FileNotFoundError) or "不存在" in text or "no such file" in low:
        return ("要读写的文件不在原位置，或本机无法访问该路径。",
                "1. 确认文件还在原位置；" + '\n' + "2. 重新选择源文件后再点「%s」。" % action)
    return ("操作未能完成，程序已停止写入；之前已写好的底稿不会被继续修改。",
            "查看处理日志了解详情，或重试一次「%s」。" % action)


def rf_show_error(parent, action, exc, context=""):
    """弹窗给人看：结论 / 白话原因 / 下一步 / 可复制的技术信息。"""
    if not isinstance(exc, BaseException):
        exc = RuntimeError(str(exc))
    reason, steps = rf_error_explain(exc, action)
    lines = [action + "未能完成", "", reason, "", steps]
    if context:
        lines += ["", context]
    lines += ["", "技术信息：%s: %s" % (type(exc).__name__, str(exc))]
    rf_notice(parent, '\n'.join(lines), kind="error")


# 提示类弹窗配色（与界面主题一致），供自绘提示复用
_NOTE_LIGHT = {"BG": "#F8FAFC", "TXT": "#111111", "DIM": "#555555", "LINE": "#DDDDDD",
               "INFO": "#2563EB", "WARN": "#D97706", "ERROR": "#CC2222"}


def rf_notice(parent, message, kind="info", title=None):
    """自绘只读提示窗（info/warning/error），替代系统原生消息框。"""
    kind = kind if kind in ("info", "warning", "error") else "info"
    color = {"info": _NOTE_LIGHT["INFO"], "warning": _NOTE_LIGHT["WARN"],
             "error": _NOTE_LIGHT["ERROR"]}[kind]
    symbol = {"info": "i", "warning": "!", "error": "×"}[kind]
    root = parent if parent is not None else tk._default_root
    win = tk.Toplevel(root)
    win.title(title or APP_NAME)
    win.configure(bg=_NOTE_LIGHT["BG"])
    win.transient(root)
    win.resizable(False, False)
    box = tk.Frame(win, bg=_NOTE_LIGHT["BG"], highlightbackground=_NOTE_LIGHT["LINE"],
                   highlightthickness=1)
    box.pack(fill="both", expand=True, padx=12, pady=12)
    head = tk.Frame(box, bg=_NOTE_LIGHT["BG"])
    head.pack(fill="x", padx=16, pady=(14, 8))
    icon = tk.Label(head, text=symbol, bg=color, fg="#FFFFFF",
                    font=("Segoe UI", 14, "bold"), width=2, height=1)
    icon.pack(side="left", padx=(0, 12))
    tk.Label(head, text=title or APP_NAME, bg=_NOTE_LIGHT["BG"],
             fg=_NOTE_LIGHT["TXT"], font=("Segoe UI", 11, "bold"),
             anchor="w").pack(side="left", fill="x", expand=True)
    tk.Label(box, text=message, bg=_NOTE_LIGHT["BG"], fg=_NOTE_LIGHT["TXT"],
             font=("Segoe UI", 10), anchor="w", justify="left",
             wraplength=620).pack(fill="x", padx=16, pady=(0, 12))
    tk.Frame(box, bg=_NOTE_LIGHT["LINE"], height=1).pack(fill="x", padx=16)
    bf = tk.Frame(box, bg=_NOTE_LIGHT["BG"])
    bf.pack(fill="x", padx=16, pady=(8, 12))
    btn = tk.Button(bf, text="确定", width=10, default="active",
                    bg="#FFFFFF", fg=_NOTE_LIGHT["TXT"], relief="solid",
                    highlightbackground=color, highlightthickness=1,
                    command=win.destroy)
    btn.pack(side="right")
    btn.focus_force()
    win.bind("<Return>", lambda _e: win.destroy())
    win.bind("<Escape>", lambda _e: win.destroy())
    win.protocol("WM_DELETE_WINDOW", win.destroy)
    win.update_idletasks()
    px = root.winfo_rootx() + root.winfo_width() // 2
    py = root.winfo_rooty() + root.winfo_height() // 2
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    win.geometry("+%d+%d" % (max(0, min(px - w // 2, sw - w)),
                             max(0, min(py - h // 2, sh - h))))
    win.grab_set()
    win.lift()
    root.wait_window(win)


def rf_replace_with_retry(src, dst, attempts=3, delay=0.15):
    """替换文件；句柄短暂占用时重试，避免把瞬时占用误报成写入失败。"""
    last = None
    for i in range(max(1, attempts)):
        try:
            os.replace(src, dst)
            return
        except OSError as exc:
            code = getattr(exc, "winerror", None)
            if i == attempts - 1 or code not in (None, 5, 32, 33):
                raise
            last = exc
            time.sleep(delay)
    if last is not None:
        raise last


def rf_repair_busy_guard(fn):
    """同一底稿的修复/重指不并发；重复触发只提示，不重复写文件。"""
    def wrapper(self, fname, row, path, win, *args, **kwargs):
        try:
            doc_path = self._doc_path_for(fname)
        except Exception:
            doc_path = None
        key = os.path.normcase(os.path.abspath(doc_path)) if doc_path else None
        busy = getattr(self, "_repair_busy", None)
        if busy is None:
            busy = self._repair_busy = set()
        if key and key in busy:
            rf_notice(win, "正在处理同一份底稿，请稍候再试。", kind="info")
            return None
        if key:
            busy.add(key)
        try:
            return fn(self, fname, row, path, win, *args, **kwargs)
        finally:
            if key:
                busy.discard(key)
    return wrapper


def rf_status_text(state):
    return {"ok": "可归集 · 勾选后复制", "renamed": "断链 · 已改名，待重指",
            "broken": "断链 · 待重指",
            "folder": "文件夹 · 名称不可改", "lan": "局域网 · 仅复制",
            "archived": "已在归集目录 · 不处理", "off": "范围外 · 默认不勾选",
            "subdir": "子目录底稿 · 默认不处理", "invalid": "格式异常 · 已跳过"}.get(state, state)


def rf_skip_row(fname, status, path, ext):
    return dict(src="—", display="—", attach=fname, keep="—", custom="", final="—",
                refs="—", status=status, state="invalid" if ext in OFFICE_EXT else "off",
                target="—", check=False, path=path, hash="", origin="", raw="",
                rels_part=None, part="", rid=None, kind="skip", found="")


def rf_is_root_doc(path, folder):
    """底稿文件是否直接位于所选文件夹顶层（子目录与附件夹均不属于）。"""
    try:
        return os.path.normcase(os.path.abspath(os.path.dirname(path))) == \
               os.path.normcase(os.path.abspath(folder))
    except (OSError, ValueError):
        return False


def rf_scan_folder(folder, scan_sub=True):
    result = []
    files = []
    for root, dirs, names in os.walk(folder):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS and d != ARCHIVE_DIR]
        if not scan_sub:
            dirs[:] = []
        for n in names:
            ext = os.path.splitext(n)[1].lower()
            if ext in OFFICE_EXT or ext in OLD_EXT:
                files.append(os.path.join(root, n))
    rf_scan_tick(phase="建立文件索引", done=0, total=0)
    idx = rf_build_index(folder)
    ordered = sorted(files)
    rf_scan_tick(phase="解析底稿", done=0, total=len(ordered))
    for i, path in enumerate(ordered, 1):
        fname = os.path.basename(path)
        rf_scan_tick(phase="解析底稿", done=i, detail=fname, indeterminate=False)
        ext = os.path.splitext(fname)[1].lower()
        root_doc = rf_is_root_doc(path, folder)
        if ext in OLD_EXT:
            rows = rf_scan_legacy(path, folder, idx)
        elif not zipfile.is_zipfile(path):
            rows = [rf_skip_row(fname, "格式异常 · 跳过（不是有效的 Office 文件）", path, ext)]
        else:
            try:
                rows = rf_scan_one(path, folder, idx)
            except RFScanCancelled:
                raise
            except Exception:
                rows = [rf_skip_row(fname, "解析异常 · 跳过", path, ext)]
        if not root_doc:
            for r in rows:
                r["state"] = "subdir"
                r["status"] = rf_status_text("subdir")
                r["check"] = False
                r["picked"] = False
                r["target"] = "—"
                r["final"] = "—"
                r["refs"] = "—"
        result.append({"file": fname, "rows": rows, "path": path})
    rf_count_refs(result)
    return result


def rf_count_refs(data):
    counts = {}
    for f in data:
        for r in f["rows"]:
            if r.get("state") not in ("ok", "renamed", "lan"):
                continue
            key = r.get("hash") or os.path.normcase(os.path.abspath(r.get("origin") or r.get("local") or ""))
            if key:
                counts[key] = counts.get(key, 0) + 1
    for f in data:
        for r in f["rows"]:
            if r.get("state") not in ("ok", "renamed", "lan"):
                continue
            key = r.get("hash") or os.path.normcase(os.path.abspath(r.get("origin") or r.get("local") or ""))
            if key:
                r["refs"] = str(counts.get(key, 1))


def rf_scan_one(path, root_folder, index=None):
    rows = []
    doc_dir = os.path.dirname(path)
    idx = index if index is not None else rf_build_index(root_folder)
    digests = idx["digests"]
    with zipfile.ZipFile(path) as z:
        target_map = rf_rels_target_map(z)
        sheet_map = rf_sheet_name_map(z)
        for part in z.namelist():
            if not part.endswith(".xml") or part.endswith(".rels"):
                continue
            txt = rf_part_text(z, part, True)
            links = rf_hyperlinks_from_xml(txt)
            if not links:
                continue
            seq = 0
            for link in links:
                seq += 1
                raw = link.get("raw")
                rels_part = None
                if link["kind"] == "rel":
                    key = (rf_rels_part_for(part), link.get("rid"))
                    if key not in target_map:
                        continue
                    raw = target_map[key]
                    rels_part = key[0]
                if link["kind"] in ("internal", "skip") or not raw:
                    continue
                resolved = rf_resolve_target(
                    raw, doc_dir, lambda p: rf_exists_cached(p, idx, any_path=True))
                if not resolved:
                    continue
                local, uri, lan, fragment = resolved
                attach = os.path.basename(local.rstrip("\\/")) or "未命名"
                found = None
                status = ""
                if fragment and rf_exists_cached(local, idx):
                    state = "off"
                    status = "目标底稿 · 不复制"
                elif rf_exists_cached(local, idx, True):
                    state = "folder"
                    found = local
                elif rf_exists_cached(local, idx):
                    if rf_in_archive(local, root_folder):
                        state = "archived"
                    elif rf_under_root(local, root_folder) and os.path.splitext(local)[1].lower() in OFFICE_EXT | OLD_EXT:
                        state = "off"
                        status = "目标底稿 · 不复制"
                    else:
                        state = "lan" if lan else "ok"
                        found = local
                elif lan:
                    state = "lan"
                    if not found:
                        status = "局域网 · 当前不可访问"
                else:
                    digest = digests.get(os.path.basename(local).lower(), "")
                    found = rf_find_by_index(idx, os.path.basename(local), digest)
                    if found and rf_under_root(found, root_folder) and os.path.splitext(found)[1].lower() in OFFICE_EXT | OLD_EXT:
                        state = "off"
                        status = "目标底稿 · 不复制"
                        found = None
                    else:
                        state = "renamed" if found else "broken"
                check = state in COLLECTIBLE and (state != "lan" or bool(found))
                rows.append(dict(
                    src=rf_location_label(path, part, link.get("ref"), seq, sheet_map),
                    ref_key="%s#%d" % (os.path.basename(path), seq - 1),
                    sheet=rf_sheet_name(sheet_map, part), cell=link.get("ref") or "",
                    display=link.get("disp") or attach, attach=attach, keep="—", custom="", final="—",
                    refs="1", status=status or rf_status_text(state), state=state,
                    target="附件\\" + attach if check else "—",
                    check=check,
                    hash=rf_hash_cached(found, idx) if found and rf_exists_cached(found, idx) else "",
                    origin=found or local,
                    local=local, raw=raw, expr=link.get("expr"), uri=uri, lan=lan, fragment=fragment,
                    rels_part=rels_part, part=part, rid=link.get("rid"),
                    disp_anchor=link.get("disp_anchor"),
                    found=os.path.basename(found) if found else "", kind=link["kind"],
                ))
    return rows


def rf_make_target(raw, dst, doc_dir):
    """本地 Target 一律相对化（包括原 file URI），OOXML 用 / 分隔。"""
    rel = os.path.relpath(dst, doc_dir).replace("\\", "/")
    return rel


def rf_new_paths(rows, attach_dir, used=None, known=None):
    """规划最终归档名。used 为跨底稿共享的 {arch小写: 身份标识} 表（同批全局
    规划）；known 为 {arch小写: attachment_id}（auditlog 既有归属），供同 ID
    重跑复用自己上次的副本。不同 attachment_id 即使 hash 相同也不共享 arch；
    同 ID 可复用；standalone（无 ID）保持旧行为：磁盘同名同内容复用、异内容
    追加 _k 后缀另起 arch。"""
    if used is None:
        used = {}
    seen = {}
    name_used = used
    items = []
    for r in rows:
        if not r.get("_selected") or r.get("state") not in COLLECTIBLE:
            items.append(None)
            continue
        src = r.get("origin") or r.get("found") or ""
        if not src or not (os.path.isfile(src) or os.path.isdir(src)):
            items.append(None)
            continue
        is_dir = os.path.isdir(src)
        if is_dir:
            h = "dir:" + os.path.normcase(os.path.abspath(src))
            base = os.path.basename(src)
        else:
            try:
                h = rf_sha256(src)
            except OSError:
                items.append(None)
                continue
            base = os.path.basename(src)
        final = r.get("final", "—")
        wanted = final if (not is_dir and r.get("picked") and final and final != "—") else base
        aid = str(r.get("_aid") or "").strip()
        items.append((src, h, base, is_dir, wanted, aid))

    def _ident(h, aid):
        return aid if aid else ("hash:" + h)

    # 同一身份（同 attachment_id；standalone 同 hash）只落盘一份：
    # 组内任一显式自定义名优先，避免后续行的自定义名被丢弃。
    for it in items:
        if not it:
            continue
        _src, h, base, _is_dir, wanted, aid = it
        k = _ident(h, aid)
        if k in seen:
            if seen[k] == base and wanted != base:
                seen[k] = wanted
        else:
            seen[k] = wanted

    plan = []
    for it in items:
        if not it:
            plan.append(None)
            continue
        src, h, _base, is_dir, _wanted, aid = it
        ident = _ident(h, aid)
        arch = seen[ident]
        while True:
            key = arch.lower()
            owner = name_used.get(key)
            if owner is None:
                # 批次外（磁盘历史 / 以往批次）：standalone 同名同内容复用；
                # job 行仅当 auditlog 记录该 arch 归属同一 ID 才复用，
                # 归属他人或未知（异身份）不共享，让位另起 arch。
                dst_probe = os.path.join(attach_dir, arch)
                if os.path.isfile(dst_probe) and not is_dir:
                    try:
                        disk_h = rf_sha256(dst_probe)
                    except OSError:
                        disk_h = ""
                    if disk_h and disk_h != h:
                        owner = "disk:" + disk_h
                    elif disk_h and aid and (known or {}).get(key) != aid:
                        owner = "disk:foreign:" + str((known or {}).get(key) or "?")
                elif os.path.isdir(dst_probe) and is_dir:
                    owner = "disk:dir"
            if owner is None or owner == ident:
                name_used[key] = ident
                break
            stem, ext = os.path.splitext(arch)
            k2 = name_used.get(key + "#n", 0) + 1
            name_used[key + "#n"] = k2
            arch = "%s_%d%s" % (stem, k2, ext)
        dst = os.path.join(attach_dir, arch)
        plan.append((src, dst, arch, is_dir))
    return plan


OPLOG_FILE = "auditlog.jsonl"
ARCHIVIST_FILE = os.path.join(
    os.environ.get("USERPROFILE") or os.path.expanduser("~"),
    "Documents", APP_NAME, "archivist.json")


# ---------- 归档人与归档历史 ----------
def rf_archivist_name():
    """读取本机归档人姓名；全局配置，跨底稿项目共用。"""
    try:
        with open(ARCHIVIST_FILE, encoding="utf-8") as f:
            return str((json.load(f) or {}).get("name") or "").strip()
    except (OSError, ValueError, TypeError):
        return ""


def rf_archivist_save(name):
    """保存归档人姓名；空字符串表示清除，按钮回到「归档人」。"""
    name = (name or "").strip()
    os.makedirs(os.path.dirname(ARCHIVIST_FILE), exist_ok=True)
    with open(ARCHIVIST_FILE, "w", encoding="utf-8") as f:
        json.dump({"name": name}, f, ensure_ascii=False)
    return name


def rf_operator_label():
    """日志里的操作者：有归档人写「姓名（电脑用户名）」，否则仅电脑用户名。"""
    try:
        account = getpass.getuser() or ""
    except Exception:
        account = ""
    account = account or "未知用户"
    name = rf_archivist_name()
    if name and name != account:
        return "%s（%s）" % (name, account)
    return name or account


def rf_log_arch_key(arch):
    """从人话附件名里取出干净的附件名，用于按附件追踪版本。
    连接键口径与 AL 对齐：以 rec.arch 为准，多箭头 → 取末段、去（…）尾注、
    统一小写、保留 Windows 相对子路径（不取 basename）；arch_text 仅人话。"""
    s = str(arch or "").strip()
    if "→" in s:
        s = s.split("→")[-1].strip()
    s = re.sub(r"（[^）]*）\s*$", "", s).strip()
    s = s.replace("/", "\\")
    return s.lower()


# ---------- 共同锁 / 严格快照 / 契约 v1 审计 API ----------
LOCK_FILE = "RFsync.lock"
LOCK_WAIT_MAX = 10.0    # 等待上限（秒）
LOCK_STALE_AFTER = 60.0  # 超过视为陈旧

# 契约 v1：新记录 17 字段（旧 15 字段后追加 attachment_id、job_id），按此顺序写。
AUDIT_FIELDS = ["at", "tool", "by", "action", "ver", "created", "updated",
                "cell", "display", "arch", "arch_text", "src", "old", "new",
                "note", "attachment_id", "job_id"]
AUDIT_FIELDS_LEGACY = AUDIT_FIELDS[:15]


class RFSyncLockError(Exception):
    """共同锁获取/释放失败。"""


class RFAuditError(Exception):
    """auditlog 不可读 / 记录冲突，读写失败关闭。"""


class RFRecoveryFailed(RFAuditError):
    """回滚/恢复未完全成功：不得宣称 rolled_back/completed。"""


class RFParentChanged(RFAuditError):
    """提交锁内复核发现父版本被第三方改变：零写。"""


def _rf_aid_latest(records, aid):
    """某 attachment_id 当前的 (最大 ver, 最新内容 hash)；无记录返回 (0, "")。"""
    ver, h = 0, ""
    for r in records:
        if str(r.get("attachment_id") or "") != aid:
            continue
        try:
            v = int(r.get("ver", 0) or 0)
        except (TypeError, ValueError):
            v = 0
        hh = _audit_full_hash(r.get("new"))
        if v > ver:
            ver = v
        if hh:
            h = hh
    return ver, h


def _rf_rollback_all(backups, created):
    """恢复底稿 + 只删本次新建副本；任何一步失败记入明细返回，不忽略。"""
    problems = []
    for ap in rf_restore_backups(backups or {}):
        problems.append("底稿恢复失败：%s" % ap)
    for p in created or []:
        try:
            if os.path.isdir(p):
                shutil.rmtree(p)
            elif os.path.isfile(p):
                os.remove(p)
        except OSError as exc:
            problems.append("副本删除失败：%s（%s）" % (p, exc))
    return problems


# 仅测试调用的失败注入钩子：默认 None（关闭）。合同测试主要用 monkeypatch
# 替换 rf_copy_files / rf_replace_with_retry / rf_verify / rf_audit_append /
# rf_ledger_register；本钩子为内部补充点位。
_RF_FAIL_AT = None


def rf__inject(point):
    """内部失败注入点；默认关闭，仅供合同测试使用。"""
    if _RF_FAIL_AT and point in _RF_FAIL_AT:
        raise RuntimeError("RF 失败注入：%s" % point)


# ---------------------------------------------------------------- Win32 句柄锁
# 共同锁底层：CreateFileW(share=0) 独占句柄互斥。句柄随进程死亡由 OS 释放，
# 强杀持锁者后下一进程可直接打开复用文件（不按 60s mtime 强抢活锁）。
# owner token / 路径 / 公开 API / 重入语义不变。

_LOCK_HANDLES = {}       # token -> (handle, lock_path)，仅本进程持有的活锁
_LOCK_HANDLES_GUARD = threading.Lock()

if os.name == "nt":
    _k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _k32.CreateFileW.restype = wintypes.HANDLE
    _k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD,
                                 wintypes.DWORD, wintypes.LPVOID,
                                 wintypes.DWORD, wintypes.DWORD,
                                 wintypes.HANDLE]
    _GENERIC_RW_DELETE = 0x80000000 | 0x40000000 | 0x00010000
    _OPEN_ALWAYS = 4
    _FILE_BEGIN = 0
    _FILE_DISPOSITION_INFO = 4
    _ERR_SHARING_VIOLATION = 32
    _ERR_LOCK_VIOLATION = 33
    _ERR_ACCESS_DENIED = 5
    _INVALID_HANDLE = ctypes.c_void_p(-1).value

    class _FileDispositionInfo(ctypes.Structure):
        _fields_ = [("DeleteFile", ctypes.c_ubyte)]

    def _win_read_all(handle):
        """从句柄读全部内容（失败返回 None）。"""
        if not _k32.SetFilePointer(handle, 0, None, _FILE_BEGIN):
            pass  # 偏移失败仍尝试读
        buf = ctypes.create_string_buffer(4096)
        got = wintypes.DWORD(0)
        if not _k32.ReadFile(handle, buf, 4096, ctypes.byref(got), None):
            return None
        return buf.raw[:got.value]

    def _win_write_token(handle, token):
        """句柄仍独占时重写 owner token 并截断到实际长度。"""
        data = token.encode("utf-8")
        _k32.SetFilePointer(handle, 0, None, _FILE_BEGIN)
        written = wintypes.DWORD(0)
        if not _k32.WriteFile(handle, data, len(data),
                              ctypes.byref(written), None) \
                or written.value != len(data):
            return False
        return bool(_k32.SetEndOfFile(handle))

    def _win_delete_close(handle):
        """在句柄仍独占下标记 delete-pending，再 CloseHandle 完成删除。
        绝不 CloseHandle 后 DeleteFile。返回是否成功标记删除。"""
        info = _FileDispositionInfo(1)
        ok = bool(_k32.SetFileInformationByHandle(
            handle, _FILE_DISPOSITION_INFO, ctypes.byref(info),
            ctypes.sizeof(info)))
        _k32.CloseHandle(handle)
        return ok


def rf_sync_lock_acquire(history_dir, timeout=LOCK_WAIT_MAX):
    """独占 history_dir\\RFsync.lock，成功返回 owner token，超时返回 None。
    Windows：CreateFileW(share=0) 持句柄互斥；活锁（sharing/lock violation）
    等待至超时失败关闭；无活句柄的陈旧内容文件直接打开复用并重写 token；
    本次等待中见过活句柄的进程，不复用他人遗留内容（等其干净释放后重建），
    避免旧 owner 退出后被等待者误当陈旧锁强抢。"""
    path = os.path.join(history_dir, LOCK_FILE)
    token = "%s|%d|%s" % (_uuid.uuid4().hex, os.getpid(),
                          time.strftime("%Y-%m-%dT%H:%M:%S"))
    try:
        os.makedirs(history_dir, exist_ok=True)
    except OSError:
        return None
    deadline = time.time() + max(0.0, float(timeout))
    if os.name == "nt":
        contended = False  # 本次 acquire 期间是否见过活句柄（sharing/lock violation）
        while True:
            handle = _k32.CreateFileW(path, _GENERIC_RW_DELETE, 0, None,
                                      _OPEN_ALWAYS, 0x80, None)
            if handle and handle != _INVALID_HANDLE:
                content = _win_read_all(handle)
                if content and contended:
                    # 他人刚释放句柄但文件内容仍是其 token：不接管，
                    # 继续等干净释放（delete）后重建，失败关闭。
                    _k32.CloseHandle(handle)
                else:
                    if not _win_write_token(handle, token):
                        _k32.CloseHandle(handle)
                        return None
                    with _LOCK_HANDLES_GUARD:
                        _LOCK_HANDLES[token] = (handle, path)
                    return token
            else:
                err = ctypes.get_last_error()
                if err in (_ERR_SHARING_VIOLATION, _ERR_LOCK_VIOLATION):
                    contended = True
                # delete-pending / 拒绝访问等：继续重试，最终 OPEN_ALWAYS
            if time.time() >= deadline:
                return None
            time.sleep(0.05)
    # 非 Windows 回退：独占创建文件（无句柄语义平台）
    while True:
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            try:
                os.write(fd, token.encode("utf-8"))
            finally:
                os.close(fd)
            return token
        except FileExistsError:
            try:
                with open(path, "rb") as f:
                    content = f.read()
                age = time.time() - os.path.getmtime(path)
            except OSError:
                content, age = None, 0
            if content is not None and age > LOCK_STALE_AFTER:
                try:
                    with open(path, "rb") as f:
                        again = f.read()
                    age2 = time.time() - os.path.getmtime(path)
                except OSError:
                    again, age2 = None, 0
                if again is not None and again == content \
                        and age2 > LOCK_STALE_AFTER:
                    try:
                        os.remove(path)
                    except OSError:
                        pass
                continue
            if time.time() >= deadline:
                return None
            time.sleep(0.05)
        except OSError:
            return None


def rf_sync_lock_release(history_dir, token):
    """只能释放自己的锁：token 必须对应本进程持有的活句柄；在句柄仍独占下
    delete-pending 再 CloseHandle 删除。旧 token / 他人锁一律无效果。"""
    if not token:
        return False
    with _LOCK_HANDLES_GUARD:
        entry = _LOCK_HANDLES.pop(str(token), None)
    if entry is None:
        return False  # 非本进程持有的 token：无效果
    handle, path = entry
    if os.name == "nt":
        try:
            content = _win_read_all(handle)
            if content is None or content.decode("utf-8", "ignore") != str(token):
                _k32.CloseHandle(handle)
                return False  # 内容已不是自己的 token：不删，如实失败
            return _win_delete_close(handle)
        except Exception:
            try:
                _k32.CloseHandle(handle)
            except Exception:
                pass
            return False
    # 非 Windows 回退
    try:
        with open(path, encoding="utf-8") as f:
            if f.read() != str(token):
                return False
        os.remove(path)
    except OSError:
        return False
    return True


_LOCK_HELD = {}          # normcase(lock路径) -> [token, depth, thread_ident]
_LOCK_HELD_GUARD = threading.Lock()


class rf_sync_lock(object):
    """上下文管理器封装：folder 级共同锁，超时抛 RFSyncLockError。
    双方所有 auditlog/ledger 写者都遵守；只包短元数据提交，不包大文件复制。
    同一线程可重入（外层持锁的批量提交内层追加不自我死锁）。"""

    def __init__(self, folder, timeout=LOCK_WAIT_MAX):
        self.history = os.path.join(folder, ARCHIVE_DIR, "_history")
        self.timeout = timeout
        self._key = os.path.normcase(os.path.abspath(
            os.path.join(self.history, LOCK_FILE)))
        self._token = None

    def __enter__(self):
        tid = threading.get_ident()
        with _LOCK_HELD_GUARD:
            held = _LOCK_HELD.get(self._key)
            if held and held[2] == tid:
                held[1] += 1
                self._token = None  # 重入层不持有 token
                return self
        token = rf_sync_lock_acquire(self.history, timeout=self.timeout)
        if not token:
            raise RFSyncLockError(
                "归档锁被占用超过 %d 秒，未写入任何内容。" % self.timeout)
        with _LOCK_HELD_GUARD:
            _LOCK_HELD[self._key] = [token, 1, tid]
        self._token = token
        return self

    def __exit__(self, exc_type, exc, tb):
        if self._token is None:
            with _LOCK_HELD_GUARD:
                held = _LOCK_HELD.get(self._key)
                if held:
                    held[1] -= 1
            return False
        token = None
        with _LOCK_HELD_GUARD:
            held = _LOCK_HELD.get(self._key)
            if held:
                held[1] -= 1
                if held[1] <= 0:
                    token = held[0]
                    del _LOCK_HELD[self._key]
        if token:
            rf_sync_lock_release(self.history, token)
        self._token = None
        return False


def rf_audit_path(folder):
    return os.path.join(folder, ARCHIVE_DIR, "_history", OPLOG_FILE)


def rf_audit_normalize(rec):
    """补齐 17 字段；旧 15 字段无 ID 的记录映射为 legacy:<规范化arch>。
    只改内存表示，不改写原行。"""
    out = {k: rec.get(k, "") for k in AUDIT_FIELDS}
    if not str(out.get("attachment_id") or "").strip():
        # 连接键只用规范化 rec.arch；arch 为空不造身份，arch_text 不参与。
        arch = rf_log_arch_key(str(rec.get("arch") or ""))
        if arch:
            out["attachment_id"] = "legacy:" + arch
    return out


def rf_audit_check_conflicts(records):
    """同 ID、同 ver、不同非空 new → 整组冲突，双方禁止自动写。"""
    seen = {}
    for rec in records:
        aid = str(rec.get("attachment_id") or "").strip()
        new = str(rec.get("new") or "").strip().lower()
        if not aid or not new:
            continue
        try:
            ver = int(rec.get("ver", 0) or 0)
        except (TypeError, ValueError):
            ver = 0
        key = (aid, ver)
        if key in seen and seen[key] != new:
            raise RFAuditError(
                "附件 %s 的 v%d 存在两个不同内容记录，冲突未解除前禁止读写。"
                % (aid, ver))
        seen.setdefault(key, new)


def rf_audit_load(folder):
    """读取 auditlog 并规范化。口径：坏行/非 dict 行跳过；整份不可读
    （非 UTF-8、I/O 错误）或同 ID 同 ver 异 hash 冲突 → 抛 RFAuditError
    （失败关闭，不静默当空）。文件不存在返回 []（真实的空历史）。"""
    path = rf_audit_path(folder)
    if not os.path.exists(path):
        return []
    try:
        with open(path, "rb") as f:
            blob = f.read()
        text = blob.decode("utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        raise RFAuditError("auditlog 整份不可读：%s" % exc)
    out = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            rec = json.loads(line)
        except ValueError:
            continue  # 坏行跳过
        if not isinstance(rec, dict):
            continue  # 非记录行跳过
        out.append(rf_audit_normalize(rec))
    # 无 ID 旧行收养（与 AL GroupAdopt 同语义）：同 arch 恰有一个真实身份
    # 且内容/哈希接续（legacy hash 与该身份任一记录 hash 一致，或缺失）时，
    # legacy 行在读取侧归入该身份（不改写原行）；多身份或 hash 冲突属歧义
    # 旧链，失败关闭；hash 缺失无法验证时不盲目收养，保留 legacy 身份。
    real_by_arch = {}
    for r in out:
        aid = str(r.get("attachment_id") or "")
        if aid and not aid.startswith("legacy:"):
            k = rf_log_arch_key(str(r.get("arch") or ""))
            if k:
                slot = real_by_arch.setdefault(k, {}).setdefault(aid, set())
                # 双端接续：new 与 old 都作为可接续证据（改名/换内容事件
                # old=A/new=B 后，持 A 的旧行下一轮 load 不得拒绝自己）。
                slot.add(_audit_full_hash(r.get("new")))
                slot.add(_audit_full_hash(r.get("old")))
    for r in out:
        aid = str(r.get("attachment_id") or "")
        if aid.startswith("legacy:"):
            cand = real_by_arch.get(aid[len("legacy:"):]) or {}
            if len(cand) > 1:
                raise RFAuditError(
                    "无 ID 旧行 %s 对应多个登记身份，歧义旧链失败关闭。" % aid)
            if len(cand) == 1:
                only_id, hashes = next(iter(cand.items()))
                lh = _audit_full_hash(r.get("new"))
                hashes.discard("")
                if lh and hashes and lh not in hashes:
                    raise RFAuditError(
                        "无 ID 旧行 %s 与该 arch 唯一身份 %s 内容 hash 不接续，"
                        "歧义旧链失败关闭。" % (aid, only_id))
                if lh and (lh in hashes or not hashes):
                    r["attachment_id"] = only_id
    rf_audit_check_conflicts(out)
    return out


def rf_audit_lookup_id(records, arch):
    """规范化 rec.arch → 唯一 attachment_id（不含 legacy）；查不到返回 ""，
    同 arch 多身份失败关闭。身份查找只用规范化 rec.arch：arch 为空跳过，
    arch_text 与箭头旧名不参与身份。新附件不得冒用 legacy ID。"""
    key = rf_log_arch_key(arch)
    if not key:
        return ""
    ids = set()
    for r in records:
        aid = str(r.get("attachment_id") or "").strip()
        if not aid or aid.startswith("legacy:"):
            continue
        k = rf_log_arch_key(str(r.get("arch") or ""))
        if k and k == key:
            ids.add(aid)
    if len(ids) > 1:
        raise RFAuditError(
            "附件名 %s 对应多个 attachment_id，无法唯一判定，已停止。" % key)
    return ids.pop() if ids else ""


def _audit_full_hash(text):
    """完整 64 位小写 SHA-256 才允许进入 new/old；占位符一律清空。"""
    h = str(text or "").strip().lower()
    return h if re.fullmatch(r"[0-9a-f]{64}", h) else ""


def _audit_build(records, rec):
    """对单条待写记录做幂等判定、身份接力、版本推导与冲突检查（纯计算，
    不写盘）。records 为当前已见记录（含本批已计算的）；返回规范化后的
    17 字段 dict，幂等跳过（同 (attachment_id,job_id,归档完成)）返回 None。
    冲突抛 RFAuditError。"""
    rec = dict(rec or {})
    action = str(rec.get("action") or "")
    arch_text = str(rec.get("arch_text") or rec.get("arch") or "")
    # 身份连接键只用规范化 rec.arch；arch 为空不做身份查找，
    # arch_text 仅人话展示，绝不参与身份。
    arch = rf_log_arch_key(str(rec.get("arch") or ""))
    aid = str(rec.get("attachment_id") or "").strip()
    if not aid:
        aid = (rf_audit_lookup_id(records, arch) if arch else "") \
            or _uuid.uuid4().hex
    job_id = str(rec.get("job_id") or "")
    group = [r for r in records
             if str(r.get("attachment_id") or "") == aid]
    if aid and not aid.startswith("legacy:") and arch:
        # 无 ID 旧行可由新 ID 收养（与 AL GroupAdopt 同语义）：同 arch 的
        # legacy 行仅在内容/哈希接续（hash 一致或缺失）时并入本组，
        # ver/created 沿旧链连续；hash 冲突不盲目合并。
        legacy_id = "legacy:" + arch
        # 双端接续：legacy hash 与该身份任一记录的 new 或 old 相等均可收养
        # （改名/换内容事件 old=A/new=B 后，持 A 的旧行仍可接续）。
        ghashes = {_audit_full_hash(r.get(k)) for r in group
                   for k in ("new", "old")} - {""}
        for r in records:
            if str(r.get("attachment_id") or "") == legacy_id \
                    and r not in group:
                lh = _audit_full_hash(r.get("new"))
                if lh and ghashes and lh not in ghashes:
                    # 写侧失败关闭：无 same/old 证据即拒绝，不先写后读失败。
                    raise RFAuditError(
                        "无 ID 旧行 %s 与该 arch 身份 %s 内容 hash 不接续"
                        "（new/old 均无证据），拒绝写入。" % (legacy_id, aid))
                group.append(r)
    if action == "归档完成" and job_id:
        for r in group:
            if str(r.get("action")) == "归档完成" and \
                    str(r.get("job_id") or "") == job_id:
                return None  # 幂等：重跑不重复写完成事件
    if action == "登记引用":
        # 同 src 多身份失败关闭（写侧）：该源文件已在其他真实身份下产生
        # 归档/更新等非登记历史时，拒绝再登记新身份；仅登记未归档的同 src
        # 重复登记不阻断（由 job 匹配层 cell/src 消歧）。src 展开
        # %USERPROFILE% 等占位符后比对。
        src_v = str(rec.get("src") or "").strip()
        if src_v:
            spx = os.path.expandvars(src_v)
            if os.path.isabs(spx):
                sk = os.path.normcase(os.path.abspath(spx))
                busy = set()
                for r in records:
                    raid = str(r.get("attachment_id") or "")
                    if not raid or raid.startswith("legacy:") or raid == aid:
                        continue
                    if str(r.get("action")) == "登记引用":
                        continue
                    rsp = str(r.get("src") or "").strip()
                    if not rsp:
                        continue
                    rspx = os.path.expandvars(rsp)
                    if not os.path.isabs(rspx):
                        continue
                    if os.path.normcase(os.path.abspath(rspx)) == sk:
                        busy.add(raid)
                if busy:
                    raise RFAuditError(
                        "源文件 %s 已在身份 %s 下归档，拒绝同 src 多身份登记。"
                        % (src_v, "、".join(sorted(busy))))
    prior_ver = 0
    created = ""
    updated = ""
    last_hash = ""
    for r in group:
        try:
            v = int(r.get("ver", 0) or 0)
        except (TypeError, ValueError):
            v = 0
        if v > prior_ver:
            prior_ver = v
        if not created and r.get("created"):
            created = str(r["created"])
        if r.get("updated"):
            updated = str(r["updated"])
        h = _audit_full_hash(r.get("new"))
        if h:
            last_hash = h
    new_hash = _audit_full_hash(rec.get("new"))
    old_hash = _audit_full_hash(rec.get("old"))
    content_change = bool(new_hash) and new_hash != last_hash
    explicit_ver = rec.get("ver")
    if explicit_ver not in (None, ""):
        try:
            ver = int(explicit_ver)
        except (TypeError, ValueError):
            ver = max(prior_ver, 1)
    else:
        ver = prior_ver + 1 if (prior_ver and content_change) \
            else max(prior_ver, 1)
    at = str(rec.get("at") or "") or time.strftime("%Y-%m-%dT%H:%M:%S")
    if not created:
        created = str(rec.get("created") or "") or at
    if content_change or not updated:
        updated = at
    out = {"at": at,
           "tool": str(rec.get("tool") or "Re-Filing v%s" % VERSION),
           "by": str(rec.get("by") or rf_operator_label()),
           "action": action,
           "ver": ver,
           "created": created,
           "updated": updated,
           "cell": str(rec.get("cell") or ""),
           "display": str(rec.get("display") or ""),
           "arch": arch,
           "arch_text": arch_text,
           "src": str(rec.get("src") or ""),
           "old": old_hash,
           "new": new_hash,
           "note": str(rec.get("note") or ""),
           "attachment_id": aid,
           "job_id": job_id}
    out = {k: out[k] for k in AUDIT_FIELDS}
    if out["new"]:
        for r in group:
            try:
                rv = int(r.get("ver", 0) or 0)
            except (TypeError, ValueError):
                rv = 0
            rh = _audit_full_hash(r.get("new"))
            if rv == ver and rh and rh != out["new"]:
                raise RFAuditError(
                    "附件 %s 的 v%d 已有不同内容记录，拒绝写入同版异 hash。"
                    % (aid, ver))
    return out


def rf_audit_append_many(folder, recs):
    """一批事件一次短锁内预检、计算、追加：多 item 必须全成功才留完成事件。

    锁内先严格快照 + 全批预检（幂等跳过、冲突零写），再一次性追加；
    追加中途失败把文件截回本次追加前大小（只移除本次残缺追加，不重写
    旧历史）。返回与 recs 对齐的列表：写入的 dict 或幂等跳过的 None。"""
    if not folder:
        raise RFAuditError("缺少项目目录，拒绝写入审计记录。")
    history = os.path.join(folder, ARCHIVE_DIR, "_history")
    path = os.path.join(history, OPLOG_FILE)
    with rf_sync_lock(folder):
        records = rf_audit_load(folder)  # 严格快照 + 冲突检查（失败零写）
        results = []
        pending = []
        for rec in recs or []:
            out = _audit_build(records, rec)
            results.append(out)
            if out is not None:
                records.append(out)  # 批内后续记录可见，冲突/版本连续
                pending.append(out)
        if pending:
            os.makedirs(history, exist_ok=True)
            existed = os.path.exists(path)
            size = os.path.getsize(path) if existed else 0
            # 合法 JSONL 无末尾换行时先补 CRLF，防新旧行粘连；截回时一并移除。
            need_sep = False
            if existed and size > 0:
                try:
                    with open(path, "rb") as f:
                        f.seek(-1, os.SEEK_END)
                        need_sep = f.read(1) not in (b"\n", b"\r")
                except OSError:
                    need_sep = False
            try:
                with open(path, "a", encoding="utf-8") as f:
                    if need_sep:
                        f.write("\r\n")
                    for out in pending:
                        f.write(json.dumps(out, ensure_ascii=False) + "\n")
                    f.flush()
                    os.fsync(f.fileno())
            except Exception:
                # 只截掉本次残缺追加，不重写旧历史。
                try:
                    if existed:
                        with open(path, "r+b") as f:
                            f.truncate(size)
                    elif os.path.exists(path):
                        os.remove(path)
                except OSError:
                    pass
                raise
    return results


def rf_audit_append(folder, rec):
    """单条追加（rf_audit_append_many 的 wrapper）：返回写入的 dict；
    同 (attachment_id, job_id, 归档完成) 幂等跳过返回 None；
    不可读 / 冲突抛 RFAuditError 且零写。"""
    return rf_audit_append_many(folder, [rec])[0]


def rf_op_log_state(path, arch):
    """从现有流水读同一附件的最近版本信息，返回 (ver, created, updated, last_hash)。"""
    ver = 0
    created = ""
    updated = ""
    last_hash = ""
    if not arch or not os.path.isfile(path):
        return ver, created, updated, last_hash
    try:
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    rec = json.loads(line)
                except ValueError:
                    continue
                if not isinstance(rec, dict):
                    continue
                if rf_log_arch_key(rec.get("arch", "")).lower() != arch:
                    continue
                h = str(rec.get("new") or "").strip()
                if h:
                    last_hash = h
                try:
                    v = int(rec.get("ver", 0) or 0)
                except (TypeError, ValueError):
                    v = 0
                if v > ver:
                    ver = v
                if not created and rec.get("created"):
                    created = str(rec["created"])
                if rec.get("updated"):
                    updated = str(rec["updated"])
                elif not updated and rec.get("at"):
                    updated = str(rec["at"])
    except OSError:
        pass
    return ver, created, updated, last_hash


def rf_op_log(folder, action, lines, when=None, attachment_id=None, job_id=""):
    """「标签：值」行 → 17 字段审计记录，走 rf_audit_append（共同锁 + 严格快照）。
    同一附件按事件顺序维护 ver / created / updated，内容变化才递增版本；
    改名等事件接力既有 attachment_id，不另起身份。"""
    if not folder:
        return None
    fields = {}
    for ln in lines or []:
        if "：" in ln:
            k, v = str(ln).split("：", 1)
            fields[k.strip()] = v.strip()
    arch_text = fields.get("附件名称", "")
    mark = fields.get("内容标记完整", "") or fields.get("内容标记", "")
    if "→" in mark:
        old_hash, new_hash = [x.strip() for x in mark.split("→", 1)]
    else:
        old_hash, new_hash = "", str(mark).strip()
    return rf_audit_append(folder, {
        "action": action, "at": when or "",
        "cell": fields.get("底稿位置", ""),
        "display": fields.get("显示名称", ""),
        "arch": rf_log_arch_key(arch_text).lower(), "arch_text": arch_text,
        "src": fields.get("源文件", ""),
        "old": old_hash, "new": new_hash,
        "note": fields.get("备注", ""),
        "attachment_id": attachment_id or "", "job_id": job_id or "",
    })


def rf_mask_hash(digest, n=16):
    return (str(digest)[:n] + "…") if digest else "（空）"


def rf_history_records(oplog_text):
    """解析 auditlog.jsonl，返回逐条记录（坏行跳过）。"""
    out = []
    for line in (oplog_text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            rec = json.loads(line)
        except ValueError:
            continue
        if isinstance(rec, dict):
            out.append(rec)
    return out


def rf_digest_map_from_oplog(oplog_text):
    """流水 → {附件小写名: 最近一条的 new 哈希}，改名旧名也指向同一哈希。"""
    out = {}
    for rec in rf_history_records(oplog_text):
        digest = str(rec.get("new") or "").strip().lower()
        if not digest:
            continue
        raw = re.sub(r"（[^）]*）\s*$", "", str(rec.get("arch") or "").strip())
        for name in (x.strip().lower() for x in raw.split("→") if x.strip()):
            if name:
                out[name] = digest
    return out


def rf_history_when(rec):
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2}):(\d{2})",
                 str(rec.get("at", "")))
    if m:
        return "%d年%d月%d日%d时%d分%d秒" % tuple(int(x) for x in m.groups())
    return str(rec.get("at", ""))


def rf_history_digest(oplog_text):
    """把 auditlog.jsonl 压成一句一条：中文时间 + 操作者 + 源文件变化。"""
    entries = []
    for rec in rf_history_records(oplog_text):
        when = rf_history_when(rec)
        action = str(rec.get("action", ""))
        tool = str(rec.get("tool") or "")
        try:
            ver_text = (" v%d" % int(rec["ver"])) if rec.get("ver") not in (None, "") else ""
        except (TypeError, ValueError):
            ver_text = ""
        actor = ("%s / 附件%s · " % (tool or "未知工具", ver_text.strip())) + \
            str(rec.get("by") or "未知用户") + " "
        cell = str(rec.get("cell", ""))
        shown = str(rec.get("display", ""))
        target = cell or shown or "该链接"
        src = str(rec.get("src", ""))
        attach = str(rec.get("arch", ""))
        old, new = str(rec.get("old", "")), str(rec.get("new", ""))
        if "→" in src:
            old_path, new_path = [x.strip() for x in src.split("→", 1)]
            old_dir, old_name = os.path.split(old_path)
            new_dir, new_name = os.path.split(new_path)
            if old_name != new_name:
                where = ("，位置从 %s 变更为 %s" % (old_dir, new_dir)) \
                    if old_dir != new_dir else ""
                verb = "更名为" if action == "源文件改名" else "变更为"
                entries.append("%s，%s将 %s 的源文件从 %s %s %s%s。" %
                               (when, actor, target, old_name, verb, new_name, where))
            else:
                entries.append("%s，%s将 %s 的源文件位置从 %s 变更为 %s（文件名 %s 未变）。" %
                               (when, actor, target, old_dir, new_dir, old_name))
        elif action in ("源文件内容已更新", "替换", "受控替换") and (old or new):
            entries.append("%s，%s将 %s 更替为 v%s（源文件路径未变）。" %
                           (when, actor, target, str(rec.get("ver", "?"))))
        elif action == "改名归档附件" and "→" in attach:
            old_a, new_a = [x.strip() for x in attach.split("→", 1)]
            entries.append("%s，%s将 %s 的附件名从 %s 改为 %s（底稿链接指向同步改，链接显示文字未改）。" %
                           (when, actor, target, old_a, new_a))
        elif src:
            try:
                vnum = int(rec.get("ver", 1) or 1)
            except (TypeError, ValueError):
                vnum = 1
            if vnum > 1 and action == "归集":
                entries.append("%s，%s将 %s 归档为 v%d（源文件 %s）。" %
                               (when, actor, target, vnum, os.path.basename(src)))
            else:
                entries.append("%s，%s为 %s 首次登记源文件 %s。" %
                               (when, actor, target, os.path.basename(src)))
        elif "→" in attach:
            old_a, new_a = [x.strip() for x in attach.split("→", 1)]
            if old_a in ("（无）", ""):
                entries.append("%s，%s为 %s 新建附件 %s。" % (when, actor, target, new_a))
            else:
                entries.append("%s，%s将 %s 的附件从 %s 变更为 %s。" %
                               (when, actor, target, old_a, new_a))
        else:
            entries.append("%s，%s处理了 %s 的附件。" % (when, actor, target))
    return "\n".join(reversed(entries)) if entries else "（尚无归档操作记录）"


def rf_history_raw(oplog_text):
    """把 auditlog.jsonl 渲染成人话全文，供「原始记录」页只读展示。
    每条记录的字段全部显示，含写入工具、版本与更替时间。"""
    blocks = []
    for rec in rf_history_records(oplog_text):
        when = str(rec.get("at", "")).replace("T", " ")
        action = str(rec.get("action", ""))
        ver = rec.get("ver")
        try:
            ver_text = ("v%d" % int(ver)) if ver not in (None, "") else "未记录"
        except (TypeError, ValueError):
            ver_text = str(ver)
        lines = ["%s　%s　%s" % (when, action, ver_text)]
        lines.append("　写入工具：%s" % str(rec.get("tool") or "未标注"))
        lines.append("　操作者：%s" % str(rec.get("by") or "未知用户"))
        for label, key in (("底稿位置", "cell"), ("显示名称", "display"),
                           ("附件名称", "arch"), ("源文件", "src")):
            v = str(rec.get(key, ""))
            if v:
                lines.append("　%s：%s" % (label, v))
        arch_text = str(rec.get("arch_text", "") or rec.get("arch", ""))
        if arch_text and arch_text != str(rec.get("arch", "")):
            lines = [ln.replace("　附件名称：" + str(rec.get("arch", "")),
                                "　附件名称：" + arch_text) for ln in lines]
        old, new = str(rec.get("old", "")), str(rec.get("new", ""))
        shown_old = rf_mask_hash(old) if old else ""
        shown_new = rf_mask_hash(new) if new else ""
        mark = ("%s → %s" % (shown_old, shown_new)) if shown_old and shown_new \
            else (shown_new or shown_old)
        lines.append("　内容标记：%s" % (mark or "（无）"))
        created = str(rec.get("created", "")).replace("T", " ")
        updated = str(rec.get("updated", "")).replace("T", " ")
        if created:
            lines.append("　首次登记：%s" % created)
        if updated:
            lines.append("　最近更替：%s" % updated)
        note = str(rec.get("note", ""))
        if note:
            lines.append("　备注：%s" % note)
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks)


def rf_verify_records(oplog_text):
    """把流水压成「附件小写名 → 最近一条记录」，改名前的记录并入新名。"""
    latest = {}
    alias = {}
    for rec in rf_history_records(oplog_text):
        raw = re.sub(r"（[^）]*）\s*$", "", str(rec.get("arch") or "").strip())
        parts = [x.strip() for x in raw.split("→") if x.strip()]
        if not parts:
            continue
        new_key = parts[-1].lower()
        if len(parts) > 1:
            old_key = parts[0].lower()
            if old_key and old_key != new_key:
                alias[old_key] = new_key
                if old_key in latest:
                    latest[new_key] = latest.pop(old_key)
        key = new_key
        seen = set()
        while key in alias and key not in seen:
            seen.add(key)
            key = alias[key]
        if key:
            latest[key] = rec
    return latest


def rf_verify_attach_files(folder):
    """附件夹下所有文件的小写名 → 路径，跳过 _history。"""
    out = {}
    attach = os.path.join(folder or "", ARCHIVE_DIR)
    if not os.path.isdir(attach):
        return out
    for r, dirs, names in os.walk(attach):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
        for n in names:
            out.setdefault(n.lower(), os.path.join(r, n))
    return out


def rf_history_verify(folder, oplog_text):
    """核对流水中记录的 new 哈希与附件夹实际文件哈希，返回逐附件结果。"""
    latest = rf_verify_records(oplog_text)
    files = rf_verify_attach_files(folder)
    rows = []
    for key, rec in latest.items():
        display = rf_log_arch_key(rec.get("arch_text") or rec.get("arch") or "") or key
        rec_hash = str(rec.get("new") or "").strip().lower()
        text_key = rf_log_arch_key(rec.get("arch_text") or "").lower()
        path = files.get(key) or files.get(text_key) or ""
        actual = ""
        if path:
            try:
                actual = rf_sha256(path)
            except OSError:
                actual = ""
        if not rec_hash:
            status = "无哈希记录"
        elif not path:
            status = "缺失"
        elif not actual:
            status = "读取失败"
        elif actual == rec_hash:
            status = "一致"
        else:
            status = "不一致"
        rows.append({"arch": display, "status": status, "ver": rec.get("ver", ""),
                     "recorded": rec_hash, "actual": actual, "path": path,
                     "at": str(rec.get("at") or ""), "cell": str(rec.get("cell") or ""),
                     "src": str(rec.get("src") or ""), "tool": str(rec.get("tool") or "")})
    known = {r["path"].lower() for r in rows if r["path"]} | set(latest)
    for key, path in files.items():
        if key in known:
            continue
        try:
            actual = rf_sha256(path)
        except OSError:
            actual = ""
        rows.append({"arch": os.path.basename(path), "status": "无记录", "ver": "",
                     "recorded": "", "actual": actual, "path": path,
                     "at": "", "cell": "", "src": "", "tool": ""})
    order = {"不一致": 0, "缺失": 1, "读取失败": 2, "无哈希记录": 3, "一致": 4, "无记录": 5}
    rows.sort(key=lambda r: (order.get(r["status"], 9), r["arch"].lower()))
    return rows


def rf_verify_advice(status):
    if status != "不一致":
        return ""
    return ("处理建议：附件副本与归档记录不符，说明附件夹内的文件被直接替换过。"
            "程序不在此处修复，请按原有流程处理："
            "改动若有意，先落到源文件，扫描后勾选「归集勾选」重同步；"
            "来源不明或改错了，用「强制重指」或「改选源文件」重指到正确文件。"
            "处理完成前该项会一直显示不一致。")


def rf_verify_report_text(folder, rows, when=None):
    """把 hash核验 结果渲染成可留证的纯文本报告：哈希一律完整 64 位，不截断。"""
    at = when or time.strftime("%Y-%m-%dT%H:%M:%S")
    counts = {}
    for row in rows:
        counts[row["status"]] = counts.get(row["status"], 0) + 1
    lines = [
        "Re-Filing hash 核验报告",
        "生成时间：%s" % at.replace("T", " "),
        "工具版本：Re-Filing v%s" % VERSION,
        "底稿文件夹：%s" % (folder or ""),
        "核验口径：归档操作流水（auditlog.jsonl）记录的 new 哈希 vs 附件夹内实际文件哈希",
        "汇总：共 %d 项；不一致 %d / 缺失 %d / 一致 %d / 其他 %d" % (
            len(rows), counts.get("不一致", 0), counts.get("缺失", 0),
            counts.get("一致", 0),
            len(rows) - counts.get("不一致", 0) - counts.get("缺失", 0)
            - counts.get("一致", 0)),
        "",
    ]
    for row in rows:
        lines.append("%s [%s] %s" % ("-" * 40, row["status"], row["arch"]))
        advice = rf_verify_advice(row["status"])
        if advice:
            lines.append("  " + advice)
        lines.extend([
            "  归档版本：%s" % (("v%s" % row["ver"]) if row["ver"] not in ("", None) else "未记录"),
            "  记录哈希（流水 new）：%s" % (row["recorded"] or "（空）"),
            "  实际哈希（附件文件）：%s" % (row["actual"] or "（空）"),
            "  文件路径：%s" % (row["path"] or "（附件夹未找到）"),
            "  流水时间：%s" % row["at"].replace("T", " "),
            "  底稿位置：%s" % (row["cell"] or "（未记录）"),
            "  源文件：%s" % (row["src"] or "（未记录）"),
            "  写入工具：%s" % (row["tool"] or "（未标注）"),
            "",
        ])
    return "\r\n".join(lines)


# ---------- 发布页与更新检查 ----------
def rf_version_tuple(text):
    m = re.search(r"(\d+)\.(\d+)\.(\d+)", str(text))
    return tuple(int(x) for x in m.groups()) if m else (0, 0, 0)


def rf_compare_versions(a, b):
    """1 表示 a 更新，-1 更旧，0 相同。"""
    ta, tb = rf_version_tuple(a), rf_version_tuple(b)
    return (ta > tb) - (ta < tb)


def rf_validate_manifest(m):
    if not isinstance(m, dict):
        raise ValueError("清单必须是 JSON 对象")
    if rf_version_tuple(m.get("version")) == (0, 0, 0):
        raise ValueError("清单 version 非法")
    exe = m.get("exe")
    if not isinstance(exe, str) or not exe.lower().endswith(".exe"):
        raise ValueError("清单 exe 必须以 .exe 结尾")
    if re.search(r"[\\/]", exe) or ".." in exe:
        raise ValueError("清单 exe 不得含路径分隔或 ..")
    if not re.search(r"[_-]v?(\d+\.\d+\.\d+)", exe, re.I):
        raise ValueError("清单 exe 文件名必须含版本号")
    sha = m.get("sha256")
    if not isinstance(sha, str) or not re.fullmatch(r"[0-9a-fA-F]{64}", sha):
        raise ValueError("清单 sha256 必须是 64 位十六进制")
    url = m.get("url")
    if not isinstance(url, str) or not url:
        raise ValueError("清单缺少 url")
    size = m.get("size")
    if size is not None and (isinstance(size, bool) or not isinstance(size, int) or size < 0):
        raise ValueError("清单 size 必须是非负整数")
    return m


def rf_manifest_draft(m):
    """占位清单只提示未发布，不进入下载流程。"""
    return bool(m.get("draft")) or \
        str(m.get("sha256", "")).lower() == _PLACEHOLDER_SHA or \
        m.get("size") in (0, None)


def rf_github_get(url, timeout=8, limit=None):
    req = urllib.request.Request(url, headers={"User-Agent": "Re-Filing/%s" % VERSION})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read(limit) if limit else resp.read()


def rf_fetch_manifest(url=None, timeout=8):
    """API contents 主路、raw 备胎；显式 url 时只打该地址。返回 (清单, 错误)。"""
    targets = [url] if url else [MANIFEST_API, MANIFEST_RAW]
    errors = []
    for target in targets:
        cap = UPDATE_MAX_MANIFEST * (2 if target == MANIFEST_API else 1)
        try:
            raw = rf_github_get(target, timeout, cap + 1)
            if len(raw) > cap:
                raise ValueError("清单异常大")
            m = json.loads(raw.decode("utf-8"))
            if isinstance(m, dict) and "version" not in m and "content" in m:
                m = json.loads(base64.b64decode(m["content"]))
            rf_validate_manifest(m)
            return m, None
        except Exception as exc:
            errors.append(str(exc))
    return None, "；".join(dict.fromkeys(errors))


def rf_download_verified_exe(manifest, dest_dir, on_progress=None, timeout=30):
    """下载到 .part，边下边验 MZ/大小，收尾验 SHA-256 后改回正式名。"""
    name = manifest["exe"]
    expected_sha = manifest["sha256"].lower()
    expected_size = manifest.get("size")
    part = os.path.join(dest_dir, name + ".part")
    final = os.path.join(dest_dir, name)
    url = manifest.get("url") or ""
    if not url:
        return None, "清单缺少下载地址"
    host = (urlparse(url).hostname or "").lower()
    if host not in ("127.0.0.1", "localhost") and not url.startswith("https://"):
        return None, "下载地址必须是 https"
    hasher = hashlib.sha256()
    state = {"n": 0, "head": b"", "err": None}

    def fail(reason):
        if state["err"] is None:
            state["err"] = reason

    try:
        os.makedirs(dest_dir, exist_ok=True)
        req = urllib.request.Request(url, headers={"User-Agent": "Re-Filing/%s" % VERSION})
        with urllib.request.urlopen(req, timeout=timeout) as resp, open(part, "wb") as out:
            while True:
                block = resp.read(256 * 1024)
                if not block:
                    break
                if state["err"]:
                    break
                if len(state["head"]) < 2:
                    state["head"] = (state["head"] + block[:2])[:2]
                    if state["head"] != b"MZ":
                        fail("下载内容不是 exe（缺少 MZ 魔数）")
                        break
                state["n"] += len(block)
                if state["n"] > UPDATE_MAX_EXE:
                    fail("文件超过大小上限")
                    break
                out.write(block)
                hasher.update(block)
                if on_progress:
                    on_progress(state["n"], expected_size or -1)
        if state["err"]:
            return None, state["err"]
        if expected_size is not None and state["n"] != expected_size:
            return None, "大小与清单不符（收到 %d，清单 %s）" % (state["n"], expected_size)
        if hasher.hexdigest() != expected_sha:
            return None, "SHA-256 校验不符"
        os.replace(part, final)
        return final, None
    except Exception as exc:
        return None, str(exc)
    finally:
        if os.path.exists(part):
            try:
                os.remove(part)
            except OSError:
                pass


def rf_updated_from_arg(argv=None):
    args = sys.argv[1:] if argv is None else argv
    for arg in args:
        if str(arg).startswith("--updated-from="):
            return str(arg).split("=", 1)[1]
    return ""


def rf_startup_folder_arg(argv=None):
    args = sys.argv[1:] if argv is None else argv
    for arg in args:
        text = str(arg)
        if text.startswith("--"):
            continue
        return text
    return ""


def rf_is_broad_folder(path):
    """底稿文件夹护栏：拒绝盘符根、系统顶层目录、用户目录与常见大目录。"""
    if not path:
        return False
    try:
        full = os.path.normcase(os.path.abspath(os.path.expanduser(str(path)))).rstrip("\\/")
        home = os.path.normcase(os.path.abspath(os.path.expanduser("~"))).rstrip("\\/")
    except Exception:
        return False
    drive, tail = os.path.splitdrive(full)
    parts = [p for p in tail.split("\\") if p]
    if not parts or full == home:
        return True
    # 用户目录层本身（C:\Users\<用户名>）一律拦；用户名带公司时也拦。
    # 只拦这一层，其下的具体文件夹（含 OneDrive 深层）放行。
    if len(parts) == 2 and parts[0].lower() in ("users", "用户"):
        return True
    if len(parts) == 1 and parts[0] in (
            "users", "用户", "program files", "program files (x86)",
            "programdata", "windows", "system volume information",
            "$recycle.bin", "recovery", "perflogs", "inetpub", "temp", "tmp"):
        return True
    base = parts[-1]
    if any(base.startswith(name) for name in (
            "onedrive", "dropbox", "google drive", "baidunetdisk", "百度网盘",
            "nutstore", "坚果云", "weiyun", "腾讯微云", "iclouddrive")):
        return True
    home_parts = [p for p in os.path.splitdrive(home)[1].split("\\") if p]
    if (len(parts) == len(home_parts) + 1 and full.startswith(home + os.sep)
            and base in ("desktop", "桌面", "documents", "文档", "downloads", "下载",
                         "pictures", "图片", "music", "音乐", "videos", "视频",
                         "appdata", "favorites", "收藏夹", "links", "searches")):
        return True
    for key in ("OneDrive", "OneDriveConsumer", "OneDriveBusiness",
                "DropBox", "Nutstore", "Baidunetdisk"):
        env_path = os.environ.get(key)
        if env_path:
            env_full = os.path.normcase(os.path.abspath(env_path)).rstrip("\\/")
            if full == env_full:
                return True
    return False


def rf_broad_folder_message(path):
    return ("「%s」属于盘符根 / 系统目录 / 云盘同步根等大目录。\n\n"
            "请重新选择具体的底稿文件夹。" % path)


def rf_is_archive_root(path):
    """末级目录名为「附件」时，它是归集输出目录，不能当底稿根目录。"""
    if not path:
        return False
    try:
        base = os.path.basename(os.path.normpath(
            os.path.abspath(os.path.expanduser(str(path))).rstrip("\\/")))
    except Exception:
        return False
    return base == ARCHIVE_DIR


def rf_archive_root_message(path):
    return ("「%s」是归集目录（附件），里面放的是底稿副本，不能当底稿文件夹。\n\n"
            "请选择归档后的「财报底稿」文件夹（通常是「附件」的上一级）。" % path)


def rf_launch_verified_exe(path, updated_from=""):
    try:
        args = [path]
        if updated_from:
            args.append("--updated-from=" + str(updated_from))
        subprocess.Popen(args, close_fds=True, creationflags=_RF_NO_WINDOW)
        return True, ""
    except Exception as exc:
        return False, str(exc)


# ---------- ZIP 改写 / 校验 / 同源修复 / 归集 ----------
def rf_backup_files(doc_paths, history_dir, manifest, root=None):
    """改写前真实备份：把每份待写底稿按字节复制进 _history\\backup-<时间戳>\\，
    逐份核对备份 SHA-256 与原文件一致；任何一份不一致即抛错中止（零改写）。
    返回 {底稿绝对路径: 备份路径}，供失败时按字节恢复。"""
    backups = {}
    paths = []
    for p in doc_paths or []:
        ap = os.path.abspath(p)
        if ap not in paths and os.path.isfile(ap):
            paths.append(ap)
    if not paths:
        return backups
    stamp = time.strftime("%Y%m%d-%H%M%S")
    bdir = os.path.join(history_dir, "backup-%s" % stamp)
    os.makedirs(bdir, exist_ok=True)
    for ap in paths:
        name = os.path.basename(ap)
        dst = os.path.join(bdir, name)
        k = 1
        while os.path.exists(dst):
            stem, ext = os.path.splitext(name)
            dst = os.path.join(bdir, "%s_%d%s" % (stem, k, ext))
            k += 1
        shutil.copy2(ap, dst)
        src_h = rf_sha256(ap)
        bak_h = rf_sha256(dst)
        if not src_h or src_h != bak_h:
            raise IOError("底稿备份校验失败（备份字节与原件不一致）：%s" % ap)
        backups[ap] = dst
    return backups


def rf_restore_backups(backups):
    """按备份把已改写的底稿恢复为改写前字节；返回未能恢复的清单。"""
    failed = []
    for ap, bak in (backups or {}).items():
        try:
            tmp = ap + ".rf_restore_tmp"
            shutil.copy2(bak, tmp)
            if rf_sha256(tmp) != rf_sha256(bak):
                raise IOError("恢复字节校验失败")
            rf_replace_with_retry(tmp, ap)
        except Exception:
            failed.append(ap)
    return failed


def rf_copy_files(plan, created=None):
    """附件先写临时文件，完整 hash 核对后落最终名。
    已存在同名文件：同内容跳过（幂等重跑不重复复制），异内容抛错（不覆盖）。
    created 传入列表时记录本批新建副本，供失败恢复时只删本 job 新建文件。"""
    copied = []
    for item in plan:
        if not item:
            continue
        src, dst, _arch, is_dir = item
        if is_dir:
            if os.path.exists(dst):
                continue
            shutil.copytree(src, dst)
            copied.append(dst)
            if created is not None:
                created.append(dst)
            continue
        want = rf_sha256(src)
        if os.path.exists(dst):
            have = rf_sha256(dst) if os.path.isfile(dst) else ""
            if have and have == want:
                continue  # 同内容复用
            raise IOError("归档目标已存在且内容不同，拒绝覆盖：%s" % dst)
        rf__inject("copy")
        tmp = dst + ".rf_copy_tmp"
        shutil.copy2(src, tmp)
        if rf_sha256(tmp) != want:
            try:
                os.remove(tmp)
            except OSError:
                pass
            raise IOError("附件副本 hash 核对失败：%s" % dst)
        rf_replace_with_retry(tmp, dst)
        copied.append(dst)
        if created is not None:
            created.append(dst)
    return copied


def rf_rewrite_rels(txt, changes, part=None):
    """按 (rels_part, rid) 精确替换 Target；part 给定后只应用该部件的条目，
    多 sheet 各自独立的 rId1 不串写。"""
    def repl(m):
        tag = m.group(0)
        for (rels_part, rid), newt in changes.items():
            if part is not None and rels_part != part:
                continue
            if re.search(r'\bId=["\']%s["\']' % re.escape(rid), tag):
                esc = xml_escape(newt)
                return re.sub(r'\bTarget=["\'][^"\']*["\']', 'Target="%s"' % esc, tag, count=1)
        return tag
    return re.sub(r"<Relationship\b[^>]*?/>", repl, txt)


def rf_rewrite_display(txt, items):
    """按扫描记录的锚点改写底稿里的链接显示文字，只动链接自身的文字节点。"""
    for anchor, new in items:
        if not anchor or not new:
            continue
        kind = anchor.get("kind")
        esc = xml_escape(new)
        if kind == "wrel":
            rid = anchor.get("rid", "")
            def repl_w(m):
                if not re.search(r'\br:id=["\']%s["\']' % re.escape(rid), m.group(1)):
                    return m.group(0)
                used = [False]
                def run(mm):
                    if not used[0]:
                        used[0] = True
                        return mm.group(1) + esc + mm.group(3)
                    return mm.group(1) + mm.group(3)
                return re.sub(r"(<w:t\b[^>]*>)(.*?)(</w:t>)", run, m.group(0), flags=re.S)
            txt = re.sub(r"<w:hyperlink\b([^>]*)>.*?</w:hyperlink>", repl_w, txt, flags=re.S)
        elif kind == "xrel":
            ref = anchor.get("ref", "")
            txt = re.sub(
                r'(<hyperlink\b[^>]*\bref=["\']%s["\'][^>]*\bdisplay=["\'])[^"\']*(["\'])' % re.escape(ref),
                lambda m: m.group(1) + esc + m.group(2), txt)
            def repl_c(m):
                return re.sub(r"(<t\b[^>]*>)(.*?)(</t>)",
                              lambda mm: mm.group(1) + esc + mm.group(3),
                              m.group(0), count=1, flags=re.S)
            txt = re.sub(r'<c r="%s"[^>]*>.*?</c>' % re.escape(ref), repl_c, txt, flags=re.S)
        elif kind == "prel":
            rid = anchor.get("rid", "")
            def repl_r(m):
                block = m.group(0)
                if not re.search(r'\br:id=["\']%s["\']' % re.escape(rid), block):
                    return block
                return re.sub(r"(<a:t\b[^>]*>)(.*?)(</a:t>)",
                              lambda mm: mm.group(1) + esc + mm.group(3),
                              block, count=1, flags=re.S)
            txt = re.sub(r"<a:r\b[^>]*>.*?</a:r>", repl_r, txt, flags=re.S)
        elif kind == "field":
            raw = anchor.get("raw", "")
            m = re.search(r'HYPERLINK\s+"' + rf_xml_pattern(raw) + r'"', txt, re.I)
            if m:
                tail = txt[m.end():m.end() + 800]
                sm = re.search(
                    r'(?:w:fldCharType=["\']separate["\'][^>]*/?>(?:(?!<w:t\b).)*?<w:t\b[^>]*>)(.*?)(</w:t>)',
                    tail, re.S)
                if sm:
                    s, e = m.end() + sm.start(1), m.end() + sm.end(1)
                    txt = txt[:s] + esc + txt[e:]
    return txt


def rf_rewrite_docs(doc_rows, plan_by_file, attach_dir, update_display=True):
    log = []
    for fname, rows in doc_rows.items():
        path = rows["path"]
        if not zipfile.is_zipfile(path):
            continue
        changes = {}
        formula_by_part = {}
        display_by_part = {}
        doc_dir = os.path.dirname(path)
        plan = plan_by_file.get(fname, [])
        for idx, r in enumerate(rows["rows"]):
            item = plan[idx] if idx < len(plan) else None
            if not item:
                continue
            src, dst, arch, is_dir = item
            newt = rf_make_target(r.get("raw"), dst, doc_dir)
            if r.get("kind") in ("formula", "field") and not newt.lower().startswith("file:"):
                newt = newt.replace("/", "\\")
            new_name = (arch if (not is_dir and arch != os.path.basename(src)) else "") \
                if update_display else ""
            anchor = r.get("disp_anchor") or {}
            if r.get("kind") in ("formula", "field"):
                old_expr = r.get("expr") if r.get("kind") == "formula" and r.get("expr") else r.get("raw")
                repl = '"%s"' % newt if r.get("kind") == "formula" else newt
                if r.get("kind") == "formula" and new_name and anchor.get("kind") == "formula" and anchor.get("whole"):
                    whole = anchor["whole"]
                    new_whole = "HYPERLINK(%s,\"%s\")" % (repl, new_name)
                    formula_by_part.setdefault(r.get("part"), []).append(("", "", whole, new_whole))
                else:
                    formula_by_part.setdefault(r.get("part"), []).append((old_expr, repl, "", ""))
                if r.get("kind") == "field" and new_name:
                    display_by_part.setdefault(r.get("part"), []).append((anchor, new_name))
            elif r.get("rels_part") and r.get("rid"):
                changes[(r["rels_part"], r["rid"])] = newt
                if new_name:
                    display_by_part.setdefault(r.get("part"), []).append((anchor, new_name))
        if not changes and not formula_by_part and not display_by_part:
            continue
        with zipfile.ZipFile(path, "r") as z:
            data = {n: z.read(n) for n in z.namelist()}
        out = {}
        for name, raw in data.items():
            is_rels = changes and any(name == rels_part for rels_part, _rid in changes)
            if not (is_rels or name in formula_by_part or name in display_by_part):
                out[name] = raw
                continue
            txt = raw.decode("utf-8")
            if name in display_by_part:
                txt = rf_rewrite_display(txt, display_by_part[name])
            if is_rels:
                txt = rf_rewrite_rels(txt, changes, part=name)
            if name in formula_by_part:
                for old, new, whole, new_whole in formula_by_part[name]:
                    if whole and new_whole:
                        txt = re.sub(rf_xml_pattern(whole), lambda _m: xml_escape(new_whole), txt)
                    elif old:
                        txt = re.sub(rf_xml_pattern(old), lambda _m: xml_escape(new), txt)
            out[name] = txt.encode("utf-8")
        tmp = path + ".rf_tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for n, b in out.items():
                z.writestr(n, b)
        rf_replace_with_retry(tmp, path)
        log.append({"file": fname, "changed": len(changes) + sum(len(v) for v in formula_by_part.values())})
    return log


def rf_verify(doc_rows, plan_by_file, attach_dir):
    """真实校验：重新读取实际底稿，逐锚点核对 (rels_part,rid) 的 Target、
    解析路径与归档副本实际 hash。返回 [(底稿, 问题描述)]。"""
    problems = []
    for fname, rows in doc_rows.items():
        plan = plan_by_file.get(fname, [])
        path = rows["path"]
        row_list = rows["rows"]
        expected = {}   # (rels_part, rid) -> (dst, hash)
        plain = []      # 无 rels 锚点的计划项：(dst, hash, is_dir)
        watch = []      # 无计划时的观察项：(rels_part, rid, hash)
        active = [item for item in plan if item]
        for idx, item in enumerate(plan):
            if not item:
                continue
            src, dst, _arch, is_dir = item
            row = row_list[idx] if idx < len(row_list) else {}
            want = "" if is_dir else (row.get("hash") or "")
            if not is_dir and not want and os.path.isfile(src):
                try:
                    want = rf_sha256(src)
                except OSError:
                    want = ""
            if row.get("rels_part") and row.get("rid"):
                expected[(row["rels_part"], row["rid"])] = (dst, want, is_dir)
            else:
                plain.append((dst, want, is_dir))
        if not active:
            # 无计划（如事后复验）：对勾选过的 rel 行核对实际 Target 与 hash。
            for row in row_list:
                if row.get("rels_part") and row.get("rid") and (
                        row.get("check") or row.get("state") in COLLECTIBLE
                        or row.get("state") == "archived"):
                    watch.append((row["rels_part"], row["rid"],
                                  str(row.get("hash") or "").lower()))
        if not active and not watch:
            continue
        if not zipfile.is_zipfile(path):
            problems.append((fname, "zip 损坏"))
            continue
        with zipfile.ZipFile(path) as z:
            bad = z.testzip()
            if bad:
                problems.append((fname, "部件损坏 " + bad))
            target_map = rf_rels_target_map(z)
        doc_dir = os.path.dirname(path)
        for (rels_part, rid), (dst, want, is_dir) in expected.items():
            raw = target_map.get((rels_part, rid))
            if raw is None:
                problems.append((fname, "关系缺失 %s %s" % (rels_part, rid)))
                continue
            resolved = rf_resolve_target(raw, doc_dir)
            local = resolved[0] if resolved else ""
            if os.path.normcase(os.path.normpath(local)) != \
                    os.path.normcase(os.path.normpath(dst)):
                problems.append((fname, "Target 指向错误 %s %s → %s"
                                 % (rels_part, rid, raw)))
                continue
            if not os.path.exists(dst):
                problems.append((fname, "归档目标缺失 " + os.path.basename(dst)))
                continue
            if not is_dir and want:
                try:
                    actual = rf_sha256(dst)
                except OSError:
                    actual = ""
                if actual != want:
                    problems.append((fname, "归档副本内容与源不一致 "
                                     + os.path.basename(dst)))
        for dst, want, is_dir in plain:
            if not os.path.exists(dst):
                problems.append((fname, "归档目标缺失 " + os.path.basename(dst)))
                continue
            if not is_dir and want:
                try:
                    actual = rf_sha256(dst)
                except OSError:
                    actual = ""
                if actual != want:
                    problems.append((fname, "归档副本内容与源不一致 "
                                     + os.path.basename(dst)))
        for rels_part, rid, want in watch:
            raw = target_map.get((rels_part, rid))
            if raw is None:
                problems.append((fname, "关系缺失 %s %s" % (rels_part, rid)))
                continue
            resolved = rf_resolve_target(raw, doc_dir)
            local = resolved[0] if resolved else ""
            if not local or not os.path.isfile(local):
                problems.append((fname, "链接目标不可达 %s %s → %s"
                                 % (rels_part, rid, raw)))
                continue
            if want:
                try:
                    actual = rf_sha256(local)
                except OSError:
                    actual = ""
                if actual != want:
                    problems.append((fname, "归档副本内容 hash 不符 %s"
                                     % os.path.basename(local)))
    return problems


# ---------- 同源判定与逐处修复 ----------
def rf_repair_source_key(row):
    """同源判定键：断链行按解析出的原始路径，已定位的按 found/origin。

    同一底稿内指向同一个源文件的多处链接（Ctrl+K rels 与 HYPERLINK()
    公式可能混用）归一化后落在这同一个键上，供批量重指一次性改写。
    """
    for key in ("local", "origin", "found"):
        v = row.get(key)
        if v and os.path.splitext(str(v))[1]:
            return os.path.normcase(os.path.abspath(str(v)))
    raw = row.get("raw")
    return os.path.normcase(str(raw)) if raw else ""


def rf_source_name_variants(row):
    """收集一行的所有可能源文件名：归档名、显示名、原始/台账路径的文件名。"""
    out = set()
    for key in ("attach", "display"):
        v = os.path.basename(str(row.get(key) or "").replace("/", os.sep)).casefold()
        if v:
            out.add(v)
    for key in ("ledger_path", "origin", "local", "raw"):
        v = str(row.get(key) or "").replace("/", os.sep)
        v = v.split("#", 1)[0].split("!", 1)[0]
        base = os.path.basename(v).casefold()
        if base and base not in (".", ".."):
            out.add(base)
    return out


def rf_same_source(a, b):
    """同源判定：路径键优先；路径写法不同时按源文件名补判。

    已归档行的路径键指向附件副本，断链行指向原始源路径；源文件改过名时
    两者文件名也可能不同。此时按所有可能的文件名做包含比对，逐处确认。
    """
    # 目标底稿(off)与文件夹(folder)不是源文件，任何情况下都不算同源
    if a.get("state") in ("off", "folder") or b.get("state") in ("off", "folder"):
        return False
    ka, kb = rf_repair_source_key(a), rf_repair_source_key(b)
    if ka and kb and ka == kb:
        return True
    da = str(a.get("ledger_hash") or a.get("hash") or "").casefold()
    db = str(b.get("ledger_hash") or b.get("hash") or "").casefold()
    if da and db and da != db:
        return False
    # 哈希相同即内容相同，无论文件名、目录是否一致，都按同一份处理。
    if da and db:
        return True
    # 哈希不足（至少一边为空）时，两边都指向外部源文件却在不同目录，
    # 同名也不是同源（甲公司/乙公司各一份明细账.xlsx）；归档行的源键落在
    # 附件副本上，与源文件目录天然不同但确实同源，故排除。
    if ka and kb and a.get("state") != "archived" and b.get("state") != "archived":
        if os.path.dirname(ka) != os.path.dirname(kb):
            return False
    na = os.path.basename(str(a.get("attach") or a.get("display") or "")).casefold()
    nb = os.path.basename(str(b.get("attach") or b.get("display") or "")).casefold()
    if na and na == nb:
        return True
    # 同源只看是否指向同一个源文件，与状态无关：可归集、断链、改名、已归档都参与。
    if not ({a.get("state"), b.get("state")} & {"archived", "broken", "renamed"}):
        return False
    sa = {os.path.splitext(x)[0] for x in rf_source_name_variants(a)}
    sb = {os.path.splitext(x)[0] for x in rf_source_name_variants(b)}
    sa = {x for x in sa if len(x) >= 2}
    sb = {x for x in sb if len(x) >= 2}
    return any(x in y or y in x for x in sa for y in sb)


def rf_repair_link(doc_path, row, new_path, root=None, siblings=None,
                   write_log=True, overwrite=False):
    """重指源文件：复制进附件夹，指定链接改成指向副本。

    siblings 中同源行默认一并重指；逐处确认时由调用方一次只传一行，并关闭
    内部留痕，最后统一汇总写入。overwrite 用于强制重指：同名附件内容不同也
    直接覆盖，不另起 _1 副本。外部源文件才写源记录，指向本项目附件夹时不留痕。
    """
    if not zipfile.is_zipfile(doc_path):
        raise ValueError("底稿不是有效的 Office 文件")
    new_path = os.path.abspath(new_path)
    if not os.path.exists(new_path):
        raise FileNotFoundError(new_path)
    doc_dir = os.path.dirname(doc_path)
    attach = os.path.join(doc_dir, ARCHIVE_DIR)
    os.makedirs(attach, exist_ok=True)
    history = os.path.join(attach, "_history")
    digest = rf_sha256(new_path) if os.path.isfile(new_path) else ""
    internal = rf_in_archive(new_path, doc_dir)
    fname = os.path.basename(doc_path)
    target_rows = []
    if siblings:
        for r in siblings:
            if r is row or rf_same_source(r, row):
                target_rows.append(r)
    if not target_rows:
        target_rows = [row]
    cells = "、".join(rf_cell_ref(fname, r) for r in target_rows)
    is_dir = os.path.isdir(new_path)
    base = os.path.basename(new_path.rstrip("\\/")) or "未命名"
    wanted = row.get("custom") or base
    stem, ext = os.path.splitext(wanted)
    if not ext and not is_dir:
        ext = os.path.splitext(base)[1]
        wanted = stem + ext
    arch, k = wanted, 1
    while True:
        dst = os.path.join(attach, arch)
        if not os.path.exists(dst):
            break
        if overwrite:
            break
        if not is_dir and os.path.isfile(dst) and rf_sha256(dst) == digest:
            break
        stem, ext = os.path.splitext(wanted)
        arch = ("%s_%d" % (stem, k)) if is_dir else ("%s_%d%s" % (stem, k, ext))
        k += 1
    same_path = (os.path.normcase(os.path.abspath(new_path)) ==
                 os.path.normcase(os.path.abspath(dst)))
    if not same_path and (overwrite or not os.path.exists(dst)):
        if is_dir:
            if os.path.isdir(dst):
                shutil.rmtree(dst)
            shutil.copytree(new_path, dst)
        else:
            shutil.copy2(new_path, dst)

    old_src = row.get("origin") or row.get("local") or ""
    old_hash = row.get("ledger_hash") or row.get("hash") or ""
    old_attach = row.get("attach") or ""
    arch_line = ("附件名称：%s" % old_attach
                 if arch == old_attach else
                 "附件名称：%s → %s" % (old_attach or "（无）", arch))
    if write_log:
        rf_op_log(doc_dir, "改选源文件", [
            "底稿位置：%s" % cells,
            "显示名称：%s" % (row.get("display") or ""),
            arch_line,
            "源文件：%s → %s" % (rf_store_path(old_src) or "（无）", rf_store_path(new_path)),
            "内容标记：%s → %s" % (rf_mask_hash(old_hash), rf_mask_hash(digest)),
            "内容标记完整：%s → %s" % (old_hash, digest),
        ])

    # 同一底稿内同源行统一生成一个新 Target
    newt = rf_make_target(row.get("raw"), dst, doc_dir)

    rel_changes = {}
    part_changes = {}
    for r in target_rows:
        kind = r.get("kind")
        part, raw = r.get("part"), r.get("raw")
        if kind == "rel" and r.get("rels_part") and r.get("rid"):
            t = newt
            rel_changes[(r["rels_part"], r["rid"])] = t
        elif kind in ("formula", "field") and part and raw:
            t = newt
            if not t.lower().startswith("file:"):
                t = t.replace("/", "\\")
            old_expr = r.get("expr") if kind == "formula" and r.get("expr") else raw
            repl = '"%s"' % t if kind == "formula" else t
            part_changes.setdefault(part, []).append((old_expr, repl))

    with zipfile.ZipFile(doc_path, "r") as z:
        data = {n: z.read(n) for n in z.namelist()}
    out = {}
    for name, b in data.items():
        rels_here = {k: v for k, v in rel_changes.items() if k[0] == name}
        formulas_here = part_changes.get(name)
        if not rels_here and not formulas_here:
            out[name] = b
            continue
        txt = b.decode("utf-8")
        if rels_here:
            txt = rf_rewrite_rels(txt, rels_here)
        if formulas_here:
            for old_expr, repl in formulas_here:
                txt = re.sub(rf_xml_pattern(old_expr),
                             lambda _m: xml_escape(repl), txt, count=1)
        out[name] = txt.encode("utf-8")
    tmp = doc_path + ".rf_tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in out.items():
            z.writestr(n, b)
    rf_replace_with_retry(tmp, doc_path)
    return {"history": "—" if internal else history, "arch": arch, "dst": dst,
            "digest": digest, "fixed": len(target_rows)}


# ---------- 归集执行 ----------
def rf_collect(folder, scan_result, picked_rows, job_id="", reg_lookup=None,
               parents=None, arch_aid=None, after_commit=None):
    """归集执行（契约 v1 §6/§7）：
    全局规划最终 arch → 真实备份全部待写底稿并核对字节 → 临时文件复制+hash
    核对 → 底稿改写 → 重新读取实际底稿逐锚点复核 Target/hash → 全部成功才
    追加审计记录（完成事件最后写）。任一环节失败：恢复已替换底稿、仅删除
    本次新建副本、保留备份，不假完成；恢复不完全报 RECOVERY_FAILED。
    job_id 非空时按合同任务写「归档完成」（带 attachment_id 接力与幂等）。
    parents：{attachment_id: (父ver, 父hash)}，提交锁内复核未变，否则
    PARENT_CHANGED 零写。arch_aid：{arch小写: attachment_id} 磁盘归属表。
    after_commit(manifest)：完成事件提交后在同一短锁事务内执行（ledger
    投影与完成事件收拢到同一事务）；其失败不回滚审计，经
    result["projection_error"] 上报 completed_projection_stale。
    formula/field 锚点本 Pass 无法逐锚点复核：选择时即拒绝
    LINK_KIND_UNSUPPORTED，不静默改写。"""
    attach = os.path.join(folder, ARCHIVE_DIR)
    os.makedirs(attach, exist_ok=True)
    history = os.path.join(attach, "_history")

    doc_rows = {}
    for f in scan_result:
        fname = f["file"]
        final_rows = []
        for idx, r in enumerate(f["rows"]):
            rr = dict(r)
            pick = picked_rows.get((fname, idx))
            rr["_selected"] = bool(pick)
            if pick:
                rr["picked"] = pick.get("picked", False)
                rr["final"] = pick.get("final", "—")
                rr["keep"] = pick.get("keep", "—")
                rr["custom"] = pick.get("custom", "")
            final_rows.append(rr)
        doc_rows[fname] = {"path": f["path"], "rows": final_rows}

    # LINK_KIND_UNSUPPORTED：公式/field 锚点本 Pass 拒绝处理（不静默改写）。
    for fname, d in doc_rows.items():
        for r in d["rows"]:
            if r.get("_selected") and r.get("kind") in ("formula", "field"):
                raise RFAuditError(
                    "LINK_KIND_UNSUPPORTED：%s 为 %s 锚点，本 Pass 无法逐锚点"
                    "复核，拒绝处理。" % (rf_cell_ref(fname, r), r.get("kind")))

    # 全局规划：跨底稿共享命名表，不同身份同名异内容（含磁盘历史）另起 arch。
    used_names = {}
    plan_by_file = {}
    manifest = []
    for fname, d in doc_rows.items():
        plan_by_file[fname] = rf_new_paths(d["rows"], attach, used_names,
                                           known=arch_aid)
        try:
            with zipfile.ZipFile(d["path"]) as _z:
                sheet_map = rf_sheet_name_map(_z)
        except Exception:
            sheet_map = {}
        for idx, item in enumerate(plan_by_file[fname]):
            if item:
                row = d["rows"][idx] if idx < len(d["rows"]) else {}
                manifest.append({"file": fname, "idx": idx, "src": item[0], "arch": item[2],
                                 "dst": item[1],
                                 "cell_ref": rf_cell_ref(fname, row),
                                 "sheet": row.get("sheet", ""), "cell": row.get("cell", ""),
                                 "display": row.get("display", ""),
                                 "final": row.get("final", "") or item[2],
                                 "is_dir": item[3],
                                 "sheets": sheet_map})

    def _result(problems, rewritten=None, copied=0, rolled_back=False):
        updates = {}
        if not problems and not rolled_back:
            for fname, plan in plan_by_file.items():
                for idx, item in enumerate(plan):
                    if item:
                        updates[(fname, idx)] = {"arch": item[2],
                                                 "status": "已归集 → " + item[2],
                                                 "ok": True}
        return {"attach": attach, "history": history,
                "manifest": [] if rolled_back else manifest,
                "rewritten": rewritten or [], "problems": problems,
                "copied": copied, "selected": len(manifest),
                "updates": updates, "rolled_back": rolled_back}

    # 1) 真实备份全部待写底稿（字节核对），失败即中止，零改写。
    doc_paths = [d["path"] for fname, d in doc_rows.items()
                 if any(plan_by_file.get(fname))]
    try:
        backups = rf_backup_files(doc_paths, history, manifest, folder)
    except Exception:
        raise

    # 2) 复制 → 改写 → 复核；失败恢复底稿、只删本次新建副本。
    created = []
    rewritten = []
    try:
        rf__inject("copy")
        for fname in doc_rows:
            made = rf_copy_files(plan_by_file[fname])
            if made:
                created.extend(made)
        rf__inject("rewrite")
        rewritten = rf_rewrite_docs(doc_rows, plan_by_file, attach)
        problems = rf_verify(doc_rows, plan_by_file, attach)
        if problems:
            raise RFAuditError("归档自校验未通过：%s" % (problems,))
    except Exception as exc:
        problems_rb = _rf_rollback_all(backups, created)
        if problems_rb:
            raise RFRecoveryFailed(
                "RECOVERY_FAILED：回滚未完全成功：%s（原始错误：%s）"
                % ("；".join(problems_rb), exc))
        if isinstance(exc, RFAuditError) and str(exc).startswith("归档自校验"):
            # 校验未通过：已回滚，按问题清单返回（UI 不得标已归档）。
            return _result(list(problems), rewritten=rewritten,
                           rolled_back=True)
        raise

    # 3) 完成事件最后写：一批事件一次短锁内预检、计算、追加；任一批次
    # 失败无任一新完成行，回滚底稿与副本，不假完成。
    projection_error = None
    try:
        batch = []
        for m in manifest:
            aid = ""
            if reg_lookup:
                aid = reg_lookup(m) or ""
            digest = "" if m.get("is_dir") else (
                rf_sha256(m["dst"]) if os.path.isfile(m["dst"]) else "")
            batch.append({
                "action": "归档完成" if job_id else "归集",
                "attachment_id": aid, "job_id": job_id,
                "cell": m.get("cell_ref", ""), "display": m.get("display", ""),
                "arch": m.get("arch", ""),
                "arch_text": ("（无）→ %s" % m["arch"]) if not job_id
                             else m.get("arch", ""),
                "src": rf_store_path(m.get("src", "")),
                "new": digest,
            })
        if batch or after_commit is not None:
            # 外层短锁内逐条经 rf_audit_append 提交（可重入锁不自我死锁）；
            # 任一条失败把 auditlog 截回本次提交前大小：整组回滚，无部分完成行。
            # after_commit（ledger 投影）与完成事件收拢到同一短锁事务；
            # 投影失败不回滚已提交审计，经 projection_error 上报 stale。
            apath = rf_audit_path(folder)
            with rf_sync_lock(folder):
                # 父版本复核：预检快照之后若有第三方改动（ver/hash 变化），
                # 零写拒绝，PARENT_CHANGED。
                if parents and batch:
                    cur_records = rf_audit_load(folder)
                    for paid, (pv, ph) in parents.items():
                        cv, ch = _rf_aid_latest(cur_records, paid)
                        if (cv, ch) != (pv, ph):
                            raise RFParentChanged(
                                "PARENT_CHANGED：附件 %s 的父版本在预检后已变化"
                                "（预检 v%s/%s，当前 v%s/%s），整组零写。"
                                % (paid, pv, (ph or "")[:12], cv, (ch or "")[:12]))
                if batch:
                    existed = os.path.exists(apath)
                    size = os.path.getsize(apath) if existed else 0
                    try:
                        for rec in batch:
                            rf_audit_append(folder, rec)
                    except Exception:
                        try:
                            if existed:
                                with open(apath, "r+b") as f:
                                    f.truncate(size)
                            elif os.path.exists(apath):
                                os.remove(apath)
                        except OSError as texc:
                            raise RFRecoveryFailed(
                                "RECOVERY_FAILED：auditlog 截回本次追加前大小失败：%s"
                                % texc)
                        raise
                if after_commit is not None:
                    try:
                        after_commit(manifest)
                    except Exception as exc:
                        projection_error = exc
    except Exception as exc:
        problems_rb = _rf_rollback_all(backups, created)
        if problems_rb:
            raise RFRecoveryFailed(
                "RECOVERY_FAILED：回滚未完全成功：%s（原始错误：%s）"
                % ("；".join(problems_rb), exc))
        raise
    out = _result([], rewritten=rewritten, copied=len(created))
    out["projection_error"] = projection_error
    return out


# ---------- 合同任务（RFjob schema 1）执行 ----------
def rf_job_run(folder, job_path):
    """执行一份不可变 RFjob，返回 result dict 并落 RFresult_<uuid>.json。

    只读预检（job 路径、历史交接、auditlog 快照、源 hash 与登记一致）全部
    通过后才进入执行；任一失败整个 job 停止、零写（除 result 报告）。
    完成事件最后写且幂等；ledger 只是投影：auditlog 已写而 ledger 失败时报
    completed_projection_stale，重跑只重建投影，不重复完成、不回滚日志。"""
    folder = os.path.abspath(str(folder))
    res = {"schema": CONTRACT_SCHEMA, "job_id": "", "status": "failed",
           "code": "", "detail": "", "items": [], "skipped": [],
           "problems": [], "projection": "ok", "finished_at": ""}

    def _finish(status, code="", detail=""):
        res["status"] = status
        res["code"] = code
        res["detail"] = detail
        res["finished_at"] = time.strftime("%Y-%m-%dT%H:%M:%S")
        jid = res["job_id"] or "unknown"
        try:
            hdir = os.path.join(folder, ARCHIVE_DIR, "_history")
            os.makedirs(hdir, exist_ok=True)
            rp = os.path.join(hdir, "RFresult_%s.json" % jid)
            tmp = rp + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(res, f, ensure_ascii=False, indent=2)
            os.replace(tmp, rp)
        except OSError:
            pass
        return res

    # ---- 只读预检：job 本身 ----
    try:
        with open(job_path, encoding="utf-8") as f:
            job = json.load(f)
    except (OSError, ValueError) as exc:
        return _finish("failed", "JOB_UNREADABLE", str(exc))
    if not isinstance(job, dict):
        return _finish("failed", "SCHEMA", "job 不是 JSON 对象")
    try:
        schema_ok = int(job.get("schema") or 0) == CONTRACT_SCHEMA
    except (TypeError, ValueError):
        schema_ok = False
    if not schema_ok:
        return _finish("failed", "SCHEMA", "仅支持 RFjob schema %d" % CONTRACT_SCHEMA)
    res["job_id"] = str(job.get("job_id") or "").strip()
    if not res["job_id"]:
        return _finish("failed", "SCHEMA", "job 缺少 job_id")
    root = os.path.abspath(str(job.get("root") or ""))
    if os.path.normcase(root) != os.path.normcase(folder):
        return _finish("failed", "ROOT_MISMATCH",
                       "job.root 与启动目录不一致：%s ≠ %s" % (root, folder))
    root_nc = os.path.normcase(root) + os.sep
    canonical = {"auditlog": os.path.join(root, ARCHIVE_DIR, "_history", OPLOG_FILE),
                 "ledger": os.path.join(root, ARCHIVE_DIR, "_history", LEDGER_FILE)}
    for key in ("auditlog", "ledger"):
        raw = str(job.get(key) or "")
        p = os.path.normcase(os.path.abspath(raw))
        if not p.startswith(root_nc):
            return _finish("failed", "PATH_OUTSIDE_ROOT",
                           "job.%s 指向 root 之外：%s" % (key, raw))
        if p != os.path.normcase(os.path.abspath(canonical[key])):
            return _finish("failed", "PATH_MISMATCH",
                           "job.%s 必须等于当前 root 的规范 _history 路径 %s：%s"
                           % (key, canonical[key], raw))
    if job.get("doc_map"):
        return _finish("failed", "DOC_MAP_UNSUPPORTED",
                       "本版未实现 doc_map 映射，拒绝静默忽略非空 doc_map。")

    # ---- 历史交接：缺 auditlog 一律要求先交接，不新建空日志冒充对接成功 ----
    if not os.path.isfile(rf_audit_path(folder)):
        return _finish(
            "failed", "HISTORY_HANDOFF_REQUIRED",
            "导出目录无 auditlog；需先完成历史交接（随件到达或字节级导入核对），"
            "不得新建空日志把旧引用当新 v1。")

    # ---- 严格快照：不可读 / 冲突失败关闭（零写） ----
    try:
        records = rf_audit_load(folder)
    except RFAuditError as exc:
        return _finish("failed", "AUDIT", str(exc))

    # ---- 登记索引：cell → src → arch 三级匹配；同 src / 同 cell 多身份
    # 失败关闭；arch 歧义只在不得不靠 arch 匹配时才失败（同 arch 不同 ID
    # 可由 cell/src 区分）。src 展开 %USERPROFILE% 等可移植路径后比对。
    by_arch = {}
    by_src = {}
    by_cell = {}
    ambiguous = set()
    for r in records:
        if str(r.get("action")) != "登记引用":
            continue
        aid = str(r.get("attachment_id") or "")
        if not aid or aid.startswith("legacy:"):
            continue
        k = rf_log_arch_key(str(r.get("arch") or r.get("arch_text") or ""))
        if k:
            if k in by_arch and str(by_arch[k].get("attachment_id")) != aid:
                ambiguous.add(k)
            by_arch[k] = r
        cv = str(r.get("cell") or "").strip()
        if cv:
            if cv in by_cell and \
                    str(by_cell[cv].get("attachment_id")) != aid:
                return _finish("failed", "AUDIT",
                               "同一单元格 %s 对应多个登记身份，失败关闭。" % cv)
            by_cell[cv] = r
        sp = str(r.get("src") or "").strip()
        if sp:
            spx = os.path.expandvars(sp)
            if os.path.isabs(spx):
                sk = os.path.normcase(os.path.abspath(spx))
                if sk in by_src and \
                        str(by_src[sk].get("attachment_id")) != aid:
                    return _finish("failed", "AUDIT",
                                   "同一源文件 %s 对应多个登记身份，失败关闭。" % sp)
                by_src[sk] = r
    job_ids = {str(x) for x in (job.get("attachment_ids") or [])}

    # ---- 预期完成集合：显式 attachment_ids 非空则用之；为空（AL 契约
    # 「全部登记」）则展开为 job 创建时已存在的非 legacy 登记引用 ID 集合。
    # 以 job 文件 mtime 为 cutoff，排除 job 创建后新增登记，避免旧 job
    # 吞掉新附件；登记记录无 at / 时间无法判定 → 失败关闭，不猜。
    # 同一集合同时用于无 picked 恢复判定与执行后的完成覆盖检查。
    expected = {x for x in job_ids if x}
    if not expected:
        try:
            # Windows 用 ctime（真实创建时间，utime 改不动）；job 契约上
            # 不可变，创建时间即下发时点。其它平台回退 mtime。
            cutoff = os.path.getctime(job_path) if os.name == "nt" \
                else os.path.getmtime(job_path)
        except OSError as exc:
            return _finish("failed", "JOB_UNREADABLE",
                           "无法读取 job 文件时间以划定登记 cutoff：%s" % exc)
        for r in records:
            if str(r.get("action")) != "登记引用":
                continue
            raid = str(r.get("attachment_id") or "").strip()
            if not raid or raid.startswith("legacy:"):
                continue
            at = str(r.get("at") or "").strip()
            try:
                ts = time.mktime(time.strptime(at, "%Y-%m-%dT%H:%M:%S"))
            except (TypeError, ValueError, OverflowError):
                return _finish(
                    "failed", "INCOMPLETE_JOB",
                    "登记记录 %s 缺少可判定的 at 时间，无法按 job 创建时间"
                    "划定预期集合，失败关闭。" % raid)
            csec = int(cutoff)
            if ts < csec:
                expected.add(raid)  # 严格早于 cutoff：纳入
            elif ts == csec:
                # 同秒无法判定先后：失败关闭零写，不猜、不误纳。
                return _finish(
                    "failed", "SNAPSHOT_AMBIGUOUS",
                    "登记记录 %s 的 at 与 job 创建时间同秒，无法判定先后，"
                    "空集合快照失败关闭零写；请用显式 attachment_ids 下发。"
                    % raid)
            # ts > csec：job 创建后新增登记，排除，不属于本 job。
    # 挑选过滤始终生效：显式 IDs 用显式集合；空集合（全部登记）用 cutoff
    # 过滤后的 expected——空快照时后续新增全部跳过，绝不复制/完成。
    id_filter = job_ids if job_ids else expected

    # 磁盘 arch 归属表（最新记录优先）：供同 ID 重跑复用自己副本，
    # 不同 ID 即使 hash 相同也不共享 arch。
    arch_aid = {}
    for r in records:
        aidr = str(r.get("attachment_id") or "")
        if not aidr or aidr.startswith("legacy:"):
            continue
        kr = rf_log_arch_key(str(r.get("arch") or r.get("arch_text") or ""))
        if kr:
            arch_aid[kr] = aidr

    # ---- 扫描与源 hash 预检（只读，不符整个 job 停止、零写） ----
    try:
        scan = rf_scan_folder(folder)
    except Exception as exc:
        return _finish("failed", "SCAN", str(exc))
    picked = {}
    skipped = []
    aid_by_row = {}
    parents = {}
    for f in scan:
        fname = f["file"]
        for idx, row in enumerate(f["rows"]):
            if not row.get("check"):
                continue
            if row.get("kind") in ("formula", "field"):
                # 公式/field 锚点本 Pass 无法逐锚点复核：拒绝，不静默改写。
                return _finish(
                    "failed", "LINK_KIND_UNSUPPORTED",
                    "%s %s 为 %s 锚点，本 Pass 拒绝处理。"
                    % (fname, rf_cell_ref(fname, row), row.get("kind")))
            src = row.get("origin") or row.get("found") or ""
            if row.get("state") == "folder" or (src and os.path.isdir(src)):
                skipped.append({"file": fname,
                                "cell": rf_cell_ref(fname, row),
                                "reason": "目录项跳过：合同任务不接目录引用，不写空 hash"})
                continue
            reg = None
            ck = rf_cell_ref(fname, row)
            if ck in by_cell:
                reg = by_cell[ck]
            if reg is None and src:
                reg = by_src.get(os.path.normcase(
                    os.path.abspath(os.path.expandvars(src))))
            if reg is None:
                ak = rf_log_arch_key(str(row.get("attach") or ""))
                if ak and ak in ambiguous:
                    # 只能靠歧义 arch 识别：失败关闭，不猜身份。
                    return _finish(
                        "failed", "AUDIT",
                        "同一 arch 对应多个登记身份且无法按单元格/源文件区分：%s"
                        % ak)
                if ak and ak in by_arch:
                    reg = by_arch[ak]
            if reg is None:
                # job 模式只执行已登记且可唯一识别的引用；未登记整个 job 停止。
                return _finish(
                    "failed", "REGISTRATION_REQUIRED",
                    "存在可执行但未登记（或无法唯一识别）的引用：%s %s；"
                    "job 模式不得现场生成新身份。" % (fname, rf_cell_ref(fname, row)))
            aid = str(reg.get("attachment_id") or "")
            if aid not in id_filter:
                skipped.append({"file": fname,
                                "cell": rf_cell_ref(fname, row),
                                "reason": "登记 ID 不属于本 job 的 attachment_ids，未处理"})
                continue
            if reg:
                want = _audit_full_hash(reg.get("new"))
                if want:
                    try:
                        cur = rf_sha256(src) if os.path.isfile(src) else ""
                    except OSError:
                        cur = ""
                    if cur != want:
                        return _finish(
                            "failed", "SOURCE_CHANGED",
                            "源文件当前 hash 与登记不符：%s；"
                            "本版返回 AttachLink 重新登记，不自动升版。" % src)
            # 先给 row 赋身份再规划：不同 ID 不共享 arch，同 ID 可复用。
            row["_aid"] = aid
            # 父版本锚定登记记录本身（M9）：预检时 auditlog 中该 ID 已有
            # 超出登记版本的后续版本 → 本 job 依据已过期，PARENT_CHANGED。
            try:
                rv = int(reg.get("ver", 0) or 0)
            except (TypeError, ValueError):
                rv = 0
            rh = _audit_full_hash(reg.get("new"))
            pv, ph = _rf_aid_latest(records, aid)
            if rh and (pv, ph) != (rv, rh):
                return _finish(
                    "failed", "PARENT_CHANGED",
                    "附件 %s 在预检前已有登记版本 v%d 之后的记录"
                    "（当前 v%d/%s），本 job 依据过期，整组零写。"
                    % (aid, rv, pv, (ph or "")[:12]))
            parents.setdefault(aid, (pv, ph))
            picked[(fname, idx)] = {"picked": False, "final": "—",
                                    "keep": "—", "custom": ""}
            aid_by_row[(fname, idx)] = aid
    res["skipped"] = skipped

    def _reg_lookup(m):
        return aid_by_row.get((m.get("file"), m.get("idx")), "")

    if not picked:
        # 无可归集项：完成判定按本 job 全部预期 attachment_id 集合——
        # 每个预期 ID 都必须已有归档完成事件才允许报 completed；
        # 只有部分完成事件（中断残留）→ INCOMPLETE_JOB。
        done_ids = {str(r.get("attachment_id") or "") for r in records
                    if str(r.get("action")) == "归档完成"
                    and str(r.get("job_id") or "") == res["job_id"]}
        missing = expected - done_ids
        if missing:
            return _finish(
                "failed", "INCOMPLETE_JOB",
                "无可归集项且本 job 完成事件未覆盖全部预期附件（缺 %s）："
                "疑似上次执行在底稿改写后、完成事件前中断；请按 _history "
                "备份核对恢复后重新下发任务，不得报 completed。"
                % "、".join(sorted(missing)))
        # completed_projection_stale 重跑：从 auditlog + 实际 Target 真实重建
        # ledger 投影（不重复完成事件、不用空 manifest 冒充）。
        try:
            rf_ledger_rebuild_from_audit(folder)
        except Exception as exc:
            res["projection"] = "stale"
            return _finish("completed_projection_stale", "LEDGER", str(exc))
        return _finish("completed")

    # ---- 执行：备份 → 复制 → 改写 → 复核 → 完成事件最后写；
    # ledger 投影与完成事件收拢到同一短锁事务（after_commit） ----
    def _after_commit(man):
        rf_ledger_register(folder, {"manifest": man})

    try:
        result = rf_collect(folder, scan, picked,
                            job_id=res["job_id"], reg_lookup=_reg_lookup,
                            parents=parents, arch_aid=arch_aid,
                            after_commit=_after_commit)
    except RFParentChanged as exc:
        return _finish("failed", "PARENT_CHANGED", str(exc))
    except RFRecoveryFailed as exc:
        return _finish("failed", "RECOVERY_FAILED", str(exc))
    except RFAuditError as exc:
        if str(exc).startswith("LINK_KIND_UNSUPPORTED"):
            return _finish("failed", "LINK_KIND_UNSUPPORTED", str(exc))
        return _finish("failed", "COLLECT", str(exc))
    except Exception as exc:
        return _finish("failed", "COLLECT", str(exc))
    res["problems"] = [list(p) for p in result.get("problems", [])]
    res["items"] = [{"file": m.get("file"), "arch": m.get("arch"),
                     "src": m.get("src"),
                     "attachment_id": _reg_lookup(m)}
                    for m in result.get("manifest", [])]
    if result.get("problems") or result.get("rolled_back"):
        return _finish("failed", "VERIFY",
                       "归档自校验未通过，已回滚底稿与副本，未写完成事件。")

    # ---- 完成覆盖核对：本 job 全部预期 attachment_id 都必须有完成事件
    # （本次新写 + 既往已有）；缺任何一个都不得报 completed ----
    if expected:
        covered = set(aid_by_row.values())
        covered |= {str(r.get("attachment_id") or "") for r in records
                    if str(r.get("action")) == "归档完成"
                    and str(r.get("job_id") or "") == res["job_id"]}
        missing = expected - covered
        if missing:
            return _finish(
                "failed", "INCOMPLETE_JOB",
                "本次执行后完成事件仍未覆盖全部预期附件（缺 %s）；"
                "已写事件幂等保留，补齐后重跑本 job。"
                % "、".join(sorted(missing)))

    # ---- ledger 投影：与完成事件同事务执行；失败不回滚日志，
    # 报 completed_projection_stale，重跑走真实投影重建 ----
    if result.get("projection_error") is not None:
        res["projection"] = "stale"
        return _finish("completed_projection_stale", "LEDGER",
                       str(result["projection_error"]))
    return _finish("completed")


# ---------- 台账与源文件跟踪：登记 / 变更检测 / 覆盖同步 ----------
LEDGER_FILE = "RFsource_ledger.json"
OLD_LEDGER_FILE = "Re-Filing_源文件记录.json"
LEDGER_SCHEMA = 2


def rf_ledger_dir(folder):
    return os.path.join(folder, ARCHIVE_DIR, "_history")


def rf_ledger_path(folder):
    return os.path.join(rf_ledger_dir(folder), LEDGER_FILE)


def rf_ledger_migrate(folder):
    """把旧版 附件/Re-Filing_源文件记录.json 搬进 _history/RFsource_ledger.json。
    旧 refs 为「底稿名#序号」，保留原样，扫描到真实单元格后再由 register 升级。"""
    old = os.path.join(folder, ARCHIVE_DIR, OLD_LEDGER_FILE)
    try:
        with open(old, encoding="utf-8") as f:
            data = json.load(f)
        if not (isinstance(data, dict) and isinstance(data.get("items"), list)):
            return None
    except (OSError, ValueError):
        return None
    data["schema"] = LEDGER_SCHEMA
    data.setdefault("docs", [])
    data.setdefault("created", data.get("created", ""))
    data["root"] = folder
    return data


def rf_ledger_load(folder, strict=False):
    """读取 ledger 投影。strict=True（写路径）时：文件存在但不可读/损坏
    抛 RFAuditError，不得把读取错误当空投影覆盖；文件不存在才返回空。"""
    path = rf_ledger_path(folder)
    if strict and os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError) as exc:
            raise RFAuditError("ledger 不可读，拒绝当作空投影覆盖：%s" % exc)
        if not (isinstance(data, dict) and isinstance(data.get("items"), list)):
            raise RFAuditError("ledger 结构损坏，拒绝当作空投影覆盖。")
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("items"), list):
            for it in data["items"]:
                p = it.get("path", "")
                if p and "%" not in p:
                    it["path"] = rf_store_path(p)
            data.setdefault("schema", LEDGER_SCHEMA)
            data.setdefault("docs", [])
            return data
    except (OSError, ValueError):
        pass
    migrated = rf_ledger_migrate(folder)
    if migrated is not None:
        return migrated
    return {"schema": LEDGER_SCHEMA, "created": "", "updated": "", "root": folder,
            "docs": [], "items": []}


def rf_ledger_save(folder, ledger):
    for it in ledger.get("items", []):
        p = it.get("path", "")
        if p and "%" not in p:
            it["path"] = rf_store_path(p)
    ledger["updated"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    ledger["root"] = folder
    ledger["schema"] = LEDGER_SCHEMA
    ledger.setdefault("docs", [])
    if not ledger.get("created"):
        ledger["created"] = ledger["updated"]
    path = rf_ledger_path(folder)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with rf_sync_lock(folder):  # ledger 写者同样遵守共同锁（短元数据提交）
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(ledger, f, ensure_ascii=False, indent=2)
        rf_replace_with_retry(tmp, path)
    return path


def rf_peek_link_paths(folder, scan_sub=True):
    """扫描前只读提取底稿超链接目标，用于推测工作文件夹；不建索引、不算 hash。"""
    paths = []
    if not folder or not os.path.isdir(folder):
        return paths
    for root, dirs, names in os.walk(folder):
        if not scan_sub and os.path.normcase(root) != os.path.normcase(folder):
            dirs[:] = []
            continue
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS and d != ARCHIVE_DIR]
        for n in names:
            if os.path.splitext(n)[1].lower() not in OFFICE_EXT | OLD_EXT:
                continue
            path = os.path.join(root, n)
            doc_dir = os.path.dirname(path)
            try:
                with zipfile.ZipFile(path) as z:
                    target_map = rf_rels_target_map(z)
                    for part in z.namelist():
                        if not part.endswith(".xml") or part.endswith(".rels"):
                            continue
                        txt = rf_part_text(z, part, True)
                        for link in rf_hyperlinks_from_xml(txt) or []:
                            raw = link.get("raw")
                            if link.get("kind") == "rel":
                                raw = target_map.get((rf_rels_part_for(part),
                                                      link.get("rid")))
                            if link.get("kind") in ("internal", "skip") or not raw:
                                continue
                            resolved = rf_resolve_target(raw, doc_dir)
                            if resolved:
                                paths.append(resolved[0])
            except (OSError, zipfile.BadZipFile, KeyError, ValueError):
                continue
    return paths


def rf_guess_work_folders(folder, scan_paths=None):
    """从台账路径与本次扫描发现的源路径推测工作文件夹候选（只读，不写盘）。

    候选来源（两条都算，能识别到就计入）：
      1) 源路径实际所在目录（不管带不带「公司」）——本机真实存在才算；
      2) 带「公司」路径的最上级公司目录（涵盖其下更深的公司子目录）。
    先过大目录护栏，再保父去子、平级全留、去重。
    scan_paths 为扫描时从底稿内部解析出的源路径，覆盖尚未归集进台账的文件。
    底稿根目录内的路径（含附件夹与其他底稿）不是外部源，不作为候选来源。
    """
    raw_paths = []
    try:
        ledger = rf_ledger_load(folder)
    except Exception:
        ledger = {}
    for it in ledger.get("items", []) or []:
        raw_paths.append(it.get("path", ""))
    for p in scan_paths or []:
        raw_paths.append(p)
    found = []
    for src in raw_paths:
        raw = rf_resolve_path(src)
        if not raw or "%" in raw or not os.path.isabs(raw):
            continue
        if rf_under_root(raw, folder):
            continue
        # 来源1：源路径实际所在目录
        parent = os.path.dirname(os.path.normpath(raw))
        if parent and os.path.isdir(parent) and not rf_is_broad_folder(parent):
            found.append(parent)
        # 来源2：带公司的路径取最上级公司目录
        parts = os.path.normpath(raw).split(os.sep)
        for i in range(1, len(parts)):
            if "公司" in parts[i]:
                cand = os.sep.join(parts[:i + 1])
                if os.path.isdir(cand) and not rf_is_broad_folder(cand):
                    found.append(cand)
                break
    # 先护栏后去重：保父去子、平级全留
    uniq, seen = [], set()
    for p in found:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            uniq.append(p)
    out = []
    for p in uniq:
        kp = os.path.normcase(os.path.abspath(p)) + os.sep
        if any(kp.startswith(os.path.normcase(os.path.abspath(q)) + os.sep)
               and os.path.normcase(os.path.abspath(q)) + os.sep != kp
               for q in uniq):
            continue  # p 被某个 q 涵盖，去掉子目录
        out.append(p)
    return sorted(out)


def rf_extra_roots_load(folder):
    """读取当前项目工作文件夹（补充搜索位置），只读。返回列表以兼容旧调用。"""
    try:
        data = rf_ledger_load(folder)
    except Exception:
        return []
    raw = data.get("extra_roots", []) or []
    if isinstance(raw, str):
        raw = [raw]
    for item in raw:
        if isinstance(item, str) and item.strip():
            p = os.path.normpath(item.strip())
            if os.path.isdir(p):
                return [p]
    return []


def _rf_extra_roots_save_impl(folder, roots):
    """用户主动指定当前项目工作文件夹时才写台账；扫描阶段不调用。只保留一个。

    大目录末级护栏：盘符根/系统目录/用户目录层/云盘同步根/桌面文档下载等
    一律拒绝；其下具体文件夹放行。
    """
    ledger = rf_ledger_load(folder)
    first = ""
    for raw in roots or []:
        if isinstance(raw, str) and raw.strip() and os.path.isdir(raw.strip()):
            p = os.path.normpath(raw.strip())
            if not rf_is_broad_folder(p):
                first = p
                break
    ledger["extra_roots"] = [first] if first else []
    rf_ledger_save(folder, ledger)
    return [first] if first else []


def rf_ledger_find_by_arch(folder, attach, fname=None, ledger=None):
    """按归档名（必要时再按引用底稿）从台账找回原始源路径与 hash。"""
    ledger = ledger if ledger is not None else rf_ledger_load(folder)
    hits = []
    for it in ledger.get("items", []):
        if os.path.normcase(os.path.basename(it.get("arch", ""))) == \
           os.path.normcase(os.path.basename(attach or "")):
            hits.append(it)
    if len(hits) > 1 and fname:
        narrowed = [it for it in hits
                    if any(str(ref).split("#")[0].split("!")[0] == fname
                           for ref in it.get("refs", []))]
        if narrowed:
            hits = narrowed
    if not hits:
        return None
    # 优先取路径仍存在的；否则取最近同步的一条
    alive = [it for it in hits if os.path.isfile(rf_resolve_path(it.get("path", "")))]
    return (alive or hits)[-1]


def _rf_ledger_forget_impl(folder, fname, row=None, arch=None, cell_ref=None):
    """源文件位于本项目附件夹时，清掉该单元格的外部源登记。"""
    ledger = rf_ledger_load(folder)
    cell_ref = cell_ref or (rf_cell_ref(fname, row) if row else "")
    arch = os.path.basename(str(arch or "").strip())
    cleared = set()
    for doc in ledger.get("docs", []):
        if fname and doc.get("file") != fname:
            continue
        for c in doc.get("cells", []):
            match = bool(cell_ref) and c.get("at") == cell_ref
            if not match and arch:
                match = os.path.basename(str(c.get("arch") or "")) == arch
            if not match:
                continue
            if c.get("source"):
                cleared.add(c["source"])
            c["source"] = ""
    if not cleared:
        return False
    live = {}
    for doc in ledger.get("docs", []):
        for c in doc.get("cells", []):
            if c.get("source"):
                live.setdefault(c["source"], []).append(c.get("at", ""))
    for it in list(ledger.get("items", [])):
        if it.get("key") not in cleared:
            continue
        it["refs"] = [r for r in it.get("refs", [])
                      if r in live.get(it.get("key"), [])]
        if not it.get("refs"):
            ledger["items"].remove(it)
    rf_ledger_save(folder, ledger)
    return True


def _rf_ledger_repoint_impl(folder, old_attach, fname, new_path, arch=None, row=None):
    """断链重指后同步台账：源路径与 hash 记外部源文件，arch 记附件副本名。
    台账没有对应条目时按新源文件新建一条；指向本项目附件夹时不记录。"""
    if rf_in_archive(new_path, folder):
        rf_ledger_forget(folder, fname, row=row,
                         arch=arch or os.path.basename(new_path))
        return False
    ledger = rf_ledger_load(folder)
    it = rf_ledger_find_by_arch(folder, old_attach, fname, ledger)
    digest, size, mtime = rf_file_sig(new_path)
    is_dir = os.path.isdir(new_path)
    cell_ref = rf_cell_ref(fname, row) if row else ""
    if it is None:
        key = ("dir:" + os.path.normcase(os.path.abspath(new_path))) if is_dir else digest
        it = next((x for x in ledger["items"] if x.get("key") == key), None)
        if it is None:
            it = {"key": key, "recorded": time.strftime("%Y-%m-%dT%H:%M:%S"), "refs": []}
            ledger["items"].append(it)
        ref = cell_ref or ("%s#重指" % fname if fname else "重指")
        if ref not in it.get("refs", []):
            it.setdefault("refs", []).append(ref)
    elif cell_ref and cell_ref not in it.get("refs", []):
        # 旧条目把「底稿名#序号」升级成规范位置
        stale = [r for r in it.get("refs", [])
                 if r.startswith(fname + "#") and "!" not in r]
        for r in stale:
            it["refs"].remove(r)
        it.setdefault("refs", []).append(cell_ref)
    it.update(path=new_path, hash=digest, size=size, mtime=mtime,
              arch=arch or os.path.basename(new_path),
              synced=time.strftime("%Y-%m-%dT%H:%M:%S"), status="active",
              kind="dir" if is_dir else "file")
    if digest:
        it["key"] = digest
    if cell_ref:
        doc = next((d for d in ledger["docs"] if d.get("file") == fname), None)
        if doc is None:
            doc = {"file": fname, "sheets": {}, "cells": []}
            ledger["docs"].append(doc)
        cell = next((c for c in doc["cells"] if c.get("at") == cell_ref), None)
        if cell is None:
            cell = {"at": cell_ref, "kind": "rel", "source": "",
                    "display": (row or {}).get("display", ""),
                    "arch": arch or os.path.basename(new_path)}
            doc["cells"].append(cell)
        cell["source"] = it.get("key", "")
        cell["arch"] = arch or os.path.basename(new_path)
    rf_ledger_save(folder, ledger)
    return True


def rf_ledger_arch_in_use(folder, arch, skip_cell=""):
    """判断归档名是否仍被台账引用，用于强制重指后安全删除旧附件。"""
    want = os.path.basename(str(arch or "")).casefold()
    if not want:
        return False
    ledger = rf_ledger_load(folder)
    for it in ledger.get("items", []):
        if os.path.basename(str(it.get("arch") or "")).casefold() == want and it.get("refs"):
            return True
    for doc in ledger.get("docs", []):
        for cell in doc.get("cells", []):
            at = str(cell.get("at") or "")
            if at and at == skip_cell:
                continue
            if os.path.basename(str(cell.get("arch") or "")).casefold() == want:
                return True
    return False


def _rf_ledger_force_repoint_impl(folder, fname, row, new_path, doc_path=None):
    """外部重指：新外部文件复制进附件，底稿 target 指向新副本，台账记外部路径。"""
    old_attach = str(row.get("attach") or "").strip()
    internal = rf_in_archive(new_path, folder)
    old_item = rf_ledger_find_by_arch(folder, old_attach, fname)
    old_path = rf_resolve_path(old_item.get("path", "")) if old_item else (row.get("origin") or "")
    old_hash = old_item.get("hash", "") if old_item else ""
    cell_ref = rf_cell_ref(fname, row)
    attach_dir = os.path.join(folder, ARCHIVE_DIR)
    if doc_path and os.path.isfile(doc_path):
        link_row = dict(row)
        link_row["custom"] = ""
        info = rf_repair_link(doc_path, link_row, new_path, folder,
                              siblings=[link_row], write_log=False, overwrite=True)
        arch, dst, digest = info["arch"], info["dst"], info["digest"]
        copied = True
    else:
        digest, size, mtime = rf_file_sig(new_path)
        arch = os.path.basename(old_attach or new_path)
        dst = os.path.join(attach_dir, arch)
        copied = False
        if not internal and arch and os.path.isfile(new_path):
            os.makedirs(attach_dir, exist_ok=True)
            if os.path.normcase(os.path.abspath(new_path)) != os.path.normcase(os.path.abspath(dst)):
                shutil.copy2(new_path, dst)
            copied = True
    rf_ledger_repoint(folder, old_attach, fname, new_path, arch=arch, row=row)
    deleted = ""
    old_file = os.path.join(attach_dir, old_attach) if old_attach else ""
    if (old_file and os.path.isfile(old_file) and
            os.path.normcase(os.path.abspath(old_file)) != os.path.normcase(os.path.abspath(dst)) and
            not rf_ledger_arch_in_use(folder, old_attach, skip_cell=cell_ref)):
        try:
            os.remove(old_file)
            deleted = old_file
        except OSError:
            deleted = ""
    arch_text = "%s → %s" % (old_attach or "（无）", arch) if old_attach != arch else "%s（覆盖）" % arch
    rf_op_log(folder, "重指源文件", [
        "底稿位置：%s" % cell_ref,
        "显示名称：%s" % (row.get("display") or ""),
        "附件名称：%s" % arch_text,
        "源文件：%s → %s" % (rf_store_path(old_path) or "（无）", rf_store_path(new_path)),
        "内容标记：%s → %s" % (rf_mask_hash(old_hash), rf_mask_hash(digest)),
        "内容标记完整：%s → %s" % (old_hash, digest),
    ])
    return {"digest": digest, "arch": arch, "dst": dst,
            "copied": copied, "deleted": deleted}


def rf_file_sig(path, idx=None):
    try:
        st = os.stat(path)
        digest = rf_hash_cached(path, idx) if idx is not None else rf_sha256(path)
        return digest, st.st_size, st.st_mtime
    except OSError:
        return "", 0, 0


def rf_ledger_index(folder, idx=None):
    """台账找回只用非附件候选，避免把归档副本误当源文件。"""
    valid = {os.path.normcase(p) for p in rf_walk_files([folder], include_archive=False)}
    if idx is None:
        idx = rf_build_index(folder, include_archive=False)
    else:
        idx = dict(idx)
        idx["all"] = [p for p in idx["all"] if os.path.normcase(p) in valid]
        idx["by_name"] = {}
        idx["hashes"] = {}
        for p in idx["all"]:
            idx["by_name"].setdefault(os.path.basename(p).lower(), []).append(p)
    return idx


def rf_find_portable(idx, path, key, size, old_hash, folder, extra_roots=None):
    """常用根目录按名字+大小找；额外位置按大小+hash 找，不要求同名。"""
    roots = []
    prof = os.environ.get("USERPROFILE", "").strip() if os.name == "nt" else ""
    for sub in ("Desktop", "Documents"):
        d = os.path.join(prof, sub) if prof else ""
        if d and os.path.isdir(d) and d not in roots:
            roots.append(d)
    for _token, root in rf_path_roots():
        # 整个用户目录（含 AppData 海量小文件）不做兜底递归；桌面/文档与
        # 云盘同步根已单列，覆盖实际项目文件夹，避免重复且极慢的全盘遍历。
        if _token == "%USERPROFILE%":
            continue
        if root not in roots:
            roots.append(root)
    base = os.path.basename(path).lower()
    extra = []
    seen = {os.path.normcase(r) for r in roots}
    for raw in extra_roots or []:
        if not isinstance(raw, str) or not raw.strip():
            continue
        d = os.path.normpath(raw.strip())
        k = os.path.normcase(d)
        if k not in seen and os.path.isdir(d):
            seen.add(k)
            extra.append(d)

    def hit(cand, require_name):
        if rf_in_archive(cand, folder):
            return False
        if require_name and os.path.basename(cand).lower() != base:
            return False
        if os.name == "nt":
            try:
                attrs = ctypes.windll.kernel32.GetFileAttributesW(cand)
                if attrs != -1 and (attrs & 0x00001000 or attrs & 0x00040000):
                    return False
            except Exception:
                pass
        try:
            if size and os.path.getsize(cand) != size:
                return False
        except OSError:
            return False
        digest = rf_hash_cached(cand, idx)
        return bool((key and digest == key) or (old_hash and digest == old_hash))

    # 额外位置（当前项目工作文件夹）范围小，优先扫，避免等桌面/OneDrive 全盘
    if extra:
        rf_scan_tick(phase="在补充位置查找改名后的源文件", indeterminate=True,
                     reason="原路径失效，正在用内容标记找回（只查找，不修改）")
        for cand in rf_walk_files(extra, include_archive=False):
            if hit(cand, False):
                return cand
    rf_scan_tick(phase="在常用目录查找改名后的源文件", indeterminate=True,
                 reason="补充位置未找到，扩大到常用目录继续找")
    for cand in rf_walk_files(roots, include_archive=False):
        if hit(cand, True):
            return cand
    return None


def rf_default_roots():
    """默认位置：桌面/文档 + 云盘同步根，不含整个用户目录（AppData 海量小文件）。"""
    roots = []
    prof = os.environ.get("USERPROFILE", "").strip() if os.name == "nt" else ""
    for sub in ("Desktop", "Documents"):
        d = os.path.join(prof, sub) if prof else ""
        if d and os.path.isdir(d) and d not in roots:
            roots.append(d)
    for _token, root in rf_path_roots():
        if _token == "%USERPROFILE%":
            continue
        if root not in roots:
            roots.append(root)
    return roots


def rf_recovery_index(folder, extra_roots=None, idx=None):
    """只为断链找回索引候选/手工位置（范围小、快）。

    默认大盘不再预建索引（30 万文件名太慢）；确有登记 hash 且候选没命中时，
    由 rf_search_default_by_hash 按需查。索引项仍是 (路径, is_default)，
    这里只放项目位置，is_default 恒为 False。
    """
    if idx is None:
        idx = rf_build_index(folder)
    extra, seen = [], set()
    for raw in extra_roots or []:
        if not isinstance(raw, str) or not raw.strip():
            continue
        d = os.path.normpath(raw.strip())
        k = os.path.normcase(d)
        if k not in seen and os.path.isdir(d):
            seen.add(k)
            extra.append(d)
    name_index = {}
    for cand in rf_walk_files(extra, include_archive=False):
        if rf_in_archive(cand, folder):
            continue
        name_index.setdefault(os.path.basename(cand).lower(), []).append((cand, False))
    return {"idx": idx, "names": name_index, "roots": list(extra)}


def rf_search_default_by_hash(folder, name, digest, idx=None, size=None):
    """按需在默认大盘查找：先按文件名粗筛，再校验 hash；只认登记 hash。

    不建全量索引，遍历时只处理同名文件，比预建 30 万文件名索引快得多。
    没有登记 hash 直接返回 None，避免同名误配。
    """
    if not digest:
        return None
    if idx is None:
        idx = rf_build_index(folder)
    low = name.lower()
    for cand in rf_walk_files(rf_default_roots(), include_archive=False):
        if os.path.basename(cand).lower() != low:
            continue
        if rf_in_archive(cand, folder):
            continue
        if size:
            try:
                if os.path.getsize(cand) != size:
                    continue
            except OSError:
                continue
        if rf_hash_cached(cand, idx) == digest:
            return cand
    return None


def rf_extend_recovery_index(search, folder, roots, known_roots=None, progress=None):
    """把手工新指定的位置并入已有找回索引；只遍历新增目录，不重建默认大盘。

    search 是扫描时建好的索引；known_roots 是它已覆盖的位置（自动候选 + 旧手工），
    完全相同的目录不重复扫。手工目录按项目位置计入，允许同名找回，与默认大盘
    只认登记 hash 的口径区分。progress(n) 可选，每遍历一个文件回调一次。
    """
    if not isinstance(search, dict) or "names" not in search:
        return rf_recovery_index(folder, roots), 0
    if "idx" not in search:
        search["idx"] = rf_build_index(folder)
    names = search["names"]
    seen = {os.path.normcase(r) for r in (known_roots or [])}
    added = []
    for raw in roots or []:
        if not isinstance(raw, str) or not raw.strip():
            continue
        d = os.path.normpath(raw.strip())
        k = os.path.normcase(d)
        if k in seen or not os.path.isdir(d):
            continue
        seen.add(k)
        added.append(d)
    count = 0
    for cand in rf_walk_files(added, include_archive=False):
        count += 1
        if progress is not None:
            progress(count)
        if rf_in_archive(cand, folder):
            continue
        names.setdefault(os.path.basename(cand).lower(), []).append((cand, False))
    return search, count


def rf_try_recover_row(folder, row, search, size=None):
    """尝试找回单条断链行。返回 "renamed"（已找回）/ "similar"（相近待校验）/ None。

    候选/手工位置：精确名命中即认（有登记 hash 则校验）；精确名没中、
    未登记 hash 时按名称相近命中只标「待校验」，不改行数据，由用户在主界面决定。
    默认大盘不预建索引，仅当候选没中且有登记 hash 时按需按名粗筛 + hash 校验。
    """
    name = row.get("attach") or os.path.basename(row.get("local") or "")
    if not name or name == "未命名":
        return None
    idx = search["idx"]
    digest = idx["digests"].get(name.lower(), "") or row.get("hash", "")
    low = name.lower()
    want_stem = os.path.splitext(name)[0]

    # 1) 候选/手工位置：精确名
    for cand, is_default in search["names"].get(low, []):
        if digest and rf_hash_cached(cand, idx) != digest:
            continue
        _apply_recovered(row, cand, idx, name)
        return "renamed"

    # 2) 候选/手工位置：相近名（仅未登记 hash），只标记不改数据
    if not digest and len(want_stem) >= 2:
        for key, entries in search["names"].items():
            stem = os.path.splitext(key)[0]
            if len(stem) < 2 or not (want_stem in stem or stem in want_stem):
                continue
            for cand, is_default in entries:
                row["found"] = os.path.basename(cand)
                row["similar_path"] = cand
                row["similar"] = True
                return "similar"

    # 3) 默认大盘：只在有登记 hash 时按需查，不建全量索引
    hit = rf_search_default_by_hash(folder, name, digest, idx, size=size)
    if hit:
        _apply_recovered(row, hit, idx, name)
        return "renamed"
    return None


def _apply_recovered(row, cand, idx, name):
    """确认找回：只用于精确命中且已校验的行。"""
    row["state"] = "renamed"
    row["status"] = rf_status_text("renamed")
    row["found"] = os.path.basename(cand)
    row.pop("similar", None)
    row.pop("similar_path", None)
    row["origin"] = cand
    row["hash"] = rf_hash_cached(cand, idx)
    row["check"] = True
    row["target"] = "附件\\" + name


def rf_recover_broken_rows(folder, data, extra_roots=None, idx=None):
    """扫描后对断链行用补充位置 + 默认位置找回一轮（只读，不改盘）。

    返回 (找回条数, 相近待校验条数, 剩余缺口)。缺口只收完全没找到的行，
    元素为 (底稿名, 行对象)，供弹窗列出「底稿名 · 单元格 → 链接里写的文件名」；
    相近待校验行不进缺口弹窗，只在处理结果表提示。
    """
    search = rf_recovery_index(folder, extra_roots, idx)
    recovered = 0
    similar = 0
    remaining = []
    for item in data:
        if isinstance(item, dict):
            fname, rows = item.get("file", ""), item.get("rows", [])
        else:
            fname, rows = item
        for row in rows:
            if row.get("state") != "broken":
                continue
            result = rf_try_recover_row(folder, row, search)
            if result == "renamed":
                recovered += 1
                continue
            if result == "similar":
                similar += 1
                continue
            remaining.append((fname, row))
    return recovered, similar, remaining


def rf_ledger_check(folder, idx=None, extra_roots=None):
    """只读检测台账条目的源文件变更，不写盘；额外位置仅用于内容未变的找回。"""
    ledger = rf_ledger_load(folder)
    items = ledger["items"]
    rf_scan_tick(phase="检测源文件变更", done=0, total=len(items), indeterminate=False,
                 detail="", target="", reason="")
    idx = rf_ledger_index(folder, idx)
    changes = []
    for i, it in enumerate(items, 1):
        rf_scan_tick(phase="检测源文件变更", done=i, indeterminate=False,
                     detail="", target="", reason="")
        path = rf_resolve_path(it.get("path", ""))
        key = it.get("key", "")
        old_hash = it.get("hash", "")
        is_dir = it.get("kind") == "dir"
        if path and os.path.exists(path):
            if is_dir:
                continue
            digest, size, mtime = rf_file_sig(path, idx)
            if digest and digest != old_hash:
                changes.append({"key": key, "kind": "replaced", "path": path,
                                "new_hash": digest, "size": size, "mtime": mtime,
                                "arch": it.get("arch", "")})
            continue
        found = None
        if is_dir:
            for c in idx["by_name"].get(os.path.basename(path).lower(), []):
                if os.path.isdir(c):
                    found = c
                    break
        else:
            if path:
                rf_scan_tick(target=os.path.basename(path),
                             reason="登记路径失效，正在用内容标记找回（只查找，不修改）")
            if key:
                found = rf_find_by_index(idx, path, key)
            if not found and old_hash and old_hash != key:
                found = rf_find_by_index(idx, path, old_hash)
            if not found and path:
                cands = idx["by_name"].get(os.path.basename(path).lower(), [])
                found = cands[0] if cands else None
            # 外部源文件常在扫描文件夹之外改名：按原目录同 hash 找回
            if not found and path:
                parent = os.path.dirname(path)
                if parent and os.path.isdir(parent):
                    rf_scan_tick(phase="在原目录查找改名后的源文件", indeterminate=True,
                                 reason="登记路径失效，正在原文件夹内按内容找回（只查找，不修改）")
                    for n in os.listdir(parent):
                        rf_scan_tick(detail=n)
                        cand = os.path.join(parent, n)
                        if not os.path.isfile(cand):
                            continue
                        if os.path.normcase(os.path.abspath(cand)) == \
                           os.path.normcase(os.path.abspath(path)):
                            continue
                        if rf_in_archive(cand, folder):
                            continue
                        digest = rf_hash_cached(cand, idx)
                        if (key and digest == key) or (old_hash and digest == old_hash):
                            found = cand
                            break
            if not found and path and it.get("size"):
                found = rf_find_portable(idx, path, key, it.get("size", 0), old_hash, folder,
                                         extra_roots=extra_roots)
        if not found:
            changes.append({"key": key, "kind": "missing", "path": path,
                            "arch": it.get("arch", "")})
            continue
        if is_dir:
            changes.append({"key": key, "kind": "renamed", "path": found,
                            "arch": it.get("arch", "")})
        else:
            digest, size, mtime = rf_file_sig(found, idx)
            old_name = os.path.basename(path)
            new_name = os.path.basename(found)
            kind = "renamed" if os.path.normcase(old_name) != os.path.normcase(new_name) \
                else "moved"
            changes.append({"key": key, "kind": kind, "path": found,
                            "new_hash": digest, "size": size, "mtime": mtime,
                            "arch": it.get("arch", "")})
    return ledger, changes


def rf_ledger_sync(folder, idx=None, extra_roots=None):
    """检测并应用变更：内容被替换的源文件覆盖附件副本（旧信息先留痕），改名更新路径。
    台账读-改-写在顶层共同锁内严格重读→合并→写，不覆盖并发新增。"""
    idx = rf_ledger_index(folder, idx)
    ledger, changes = rf_ledger_check(folder, idx, extra_roots=extra_roots)
    if not changes:
        return ledger, changes, []
    attach = os.path.join(folder, ARCHIVE_DIR)
    applied = []
    now = time.strftime("%Y-%m-%dT%H:%M:%S")
    with rf_sync_lock(folder):
        # 锁内严格重读最新投影再合并本次变更（check 快照可能已过期）。
        ledger = rf_ledger_load(folder, strict=True)
        by_key = {it.get("key"): it for it in ledger["items"]}
        for ch in changes:
            it = by_key.get(ch["key"])
            if it is None:
                continue
            kind = ch["kind"]
            cells = "、".join(it.get("refs", [])) or "—"
            if kind == "replaced":
                arch = it.get("arch", "")
                dst = os.path.join(attach, arch)
                old_hash = it.get("hash", "")
                new_hash = ch.get("new_hash", "")
                if arch and os.path.isfile(ch["path"]) and os.path.isfile(dst):
                    shutil.copy2(ch["path"], dst)
                    applied.append("替换：%s → 附件/%s（旧源文件已记录）" %
                                   (os.path.basename(ch["path"]), arch))
                    rf_op_log(folder, "源文件内容已更新", [
                        "底稿位置：%s" % cells,
                        "显示名称：%s" % arch,
                        "附件名称：%s（已用新内容替换）" % arch,
                        "源文件：%s" % rf_store_path(ch["path"]),
                        "内容标记：%s → %s" % (rf_mask_hash(old_hash), rf_mask_hash(new_hash)),
                        "内容标记完整：%s → %s" % (old_hash, new_hash),
                    ])
                it.update(path=ch["path"], hash=new_hash, size=ch["size"],
                          mtime=ch["mtime"], synced=now, status="active")
            elif kind in ("renamed", "moved"):
                before = it.get("path", "")
                old_hash = it.get("hash", "")
                it["path"] = ch["path"]
                if ch.get("new_hash"):
                    it.update(hash=ch["new_hash"], size=ch["size"], mtime=ch["mtime"])
                it.update(synced=now, status="active")
                new_hash = it.get("hash", "")
                hash_line = ("内容标记：%s" % rf_mask_hash(new_hash)) if new_hash == old_hash \
                    else ("内容标记：%s → %s" % (rf_mask_hash(old_hash), rf_mask_hash(new_hash)))
                hash_full = ("内容标记完整：%s" % new_hash) if new_hash == old_hash \
                    else ("内容标记完整：%s → %s" % (old_hash, new_hash))
                src_line = "源文件：%s → %s" % (rf_store_path(before) or "（无）",
                                             rf_store_path(ch["path"]))
                common = ["底稿位置：%s" % cells,
                          "显示名称：%s" % it.get("arch", ""),
                          "附件名称：%s" % it.get("arch", ""),
                          src_line, hash_line, hash_full]
                if kind == "moved":
                    applied.append("位置变更：%s → %s（历史外部信息已同步）" %
                                   (rf_store_path(before), rf_store_path(ch["path"])))
                    rf_op_log(folder, "源文件位置变更",
                              common)
                else:
                    applied.append("改名：%s → %s（历史外部信息已同步）" %
                                   (os.path.basename(before), os.path.basename(ch["path"])))
                    rf_op_log(folder, "源文件改名",
                              common)
            else:
                it["status"] = "missing"
                applied.append("外部源文件不存在：%s（附件副本保留，链接不受影响）" %
                               rf_resolve_path(it.get("path", "")))
        rf_ledger_save(folder, ledger)
    return ledger, changes, applied


def rf_ledger_row_status(folder, row, changes=None):
    """按台账判定一条已归集链接的当前状态，供清单显示外部源文件比对结果。

    返回 None 表示该行与台账无关（保留扫描判定）；否则返回
    (status, state, check) 三元组。state 恒为 archived；源文件有变动时
    check=True 开放勾选，供归集时同步，无变化仍不可勾选。
    """
    ledger = rf_ledger_load(folder)
    arch = os.path.basename(str(row.get("attach") or "").strip())
    if not arch:
        return None
    items = []
    for it in ledger["items"]:
        if os.path.basename(str(it.get("arch") or "")) == arch:
            items.append(it)
    if not items:
        return None
    it = items[0]
    ch = None
    for c in changes or []:
        if os.path.basename(str(c.get("arch") or "")) == arch:
            ch = c
            break
    kind = ch.get("kind") if ch else it.get("status", "")
    if kind == "replaced":
        return ("外部内容已更新 · 待归集同步", "archived", True)
    if kind == "renamed":
        return ("外部源文件已改名 → " + os.path.basename(ch.get("path", "")) +
                " · 待归集同步", "archived", True)
    if kind == "moved":
        folder_name = os.path.basename(os.path.dirname(ch.get("path", ""))) or "其他文件夹"
        return ("外部源文件已移动 → " + folder_name + " · 待归集同步", "archived", True)
    if kind == "missing":
        return ("外部源文件已删除 · 附件副本保留", "archived", False)
    if it.get("status") == "missing":
        return ("外部源文件已删除 · 附件副本保留", "archived", False)
    return ("已归档 · 外部源文件一致", "archived", False)


def verdict_pending(row):
    """该已归档行是否处于「源文件变动待同步」状态。"""
    return "待归集同步" in str(row.get("ledger_verdict", ""))


def row_tag(row):
    """表格行 tag：待同步独立成一种醒目色，其余沿用状态色。"""
    return "pending" if verdict_pending(row) else row.get("state", "ok")


def verdict_synced(row):
    """同步完成后把待同步文案换成已同步文案。"""
    text = str(row.get("ledger_verdict", ""))
    return text.replace("待归集同步", "已同步到附件")


# ---------- 共同锁顶层写者封装：ledger 读-改-写全程在锁内（内层 save 锁可重入） ----------
def rf_ledger_register(folder, collect_result, idx=None):
    with rf_sync_lock(folder):
        return _rf_ledger_register_impl(folder, collect_result, idx)


def rf_ledger_forget(folder, fname, row=None, arch=None, cell_ref=None):
    with rf_sync_lock(folder):
        return _rf_ledger_forget_impl(folder, fname, row=row, arch=arch,
                                      cell_ref=cell_ref)


def rf_ledger_repoint(folder, old_attach, fname, new_path, arch=None, row=None):
    with rf_sync_lock(folder):
        return _rf_ledger_repoint_impl(folder, old_attach, fname, new_path,
                                       arch=arch, row=row)


def rf_ledger_force_repoint(folder, fname, row, new_path, doc_path=None):
    with rf_sync_lock(folder):
        return _rf_ledger_force_repoint_impl(folder, fname, row, new_path,
                                             doc_path=doc_path)


def rf_extra_roots_save(folder, roots):
    with rf_sync_lock(folder):
        return _rf_extra_roots_save_impl(folder, roots)


def rf_ledger_rebuild_from_audit(folder):
    """真实投影重建：从 auditlog（唯一真相）+ 附件夹实际文件重建 ledger，
    不重复完成事件、不回滚日志。供 completed_projection_stale 重跑与
    崩溃恢复使用；空 manifest 的 register 不得代替本函数。

    每个 ID 按日志顺序合并其全部登记/完成/改名记录：arch/hash 取最新，
    docs/cells/refs/src 汇总所有出现过的关联，不丢多 cell 引用；附件
    枚举递归子目录。整个读-改-写在顶层共同锁内完成（内层锁重入）。"""
    now = time.strftime("%Y-%m-%dT%H:%M:%S")
    with rf_sync_lock(folder):
        records = rf_audit_load(folder)  # 锁内严格重读，不覆盖并发新增
        attach = os.path.join(folder, ARCHIVE_DIR)
        disk = {}
        if os.path.isdir(attach):
            for base, _dirs, names in os.walk(attach):
                if os.path.basename(base) == "_history":
                    continue
                for n in names:
                    p = os.path.join(base, n)
                    rel = os.path.relpath(p, attach)
                    disk.setdefault(n.casefold(), p)
                    disk.setdefault(rel.casefold(), p)
        # 按 ID 合并全部记录（顺序日志：后写覆盖 arch/hash，关联全保留）
        merged = {}   # aid -> {arch, hash, src, cells[], refs[]}
        order = []
        for r in records:
            aid = str(r.get("attachment_id") or "").strip()
            if not aid or aid.startswith("legacy:"):
                continue
            m = merged.get(aid)
            if m is None:
                m = {"arch": "", "hash": "", "src": "", "cells": [],
                     "created": str(r.get("created") or r.get("at") or now)}
                merged[aid] = m
                order.append(aid)
            arch = rf_log_arch_key(str(r.get("arch") or ""))
            if arch:
                m["arch"] = arch  # 最新为准（改名链末名）
            h = _audit_full_hash(r.get("new"))
            if h:
                m["hash"] = h
            sp = str(r.get("src") or "").strip()
            if sp:
                m["src"] = sp
            cell = str(r.get("cell") or "").strip()
            if cell and cell not in m["cells"]:
                m["cells"].append(cell)
            if not m["created"] and r.get("created"):
                m["created"] = str(r["created"])
        items = []
        docs = {}
        for aid in order:
            m = merged[aid]
            name = os.path.basename(m["arch"]) if m["arch"] else ""
            if not name:
                continue
            path = disk.get(m["arch"].casefold()) or disk.get(name.casefold(), "")
            actual = ""
            if path:
                try:
                    actual = rf_sha256(path)
                except OSError:
                    actual = ""
            # arch 保留相对子路径（子目录附件不得丢目录层级）：盘上命中取
            # 相对附件夹的实际路径，未命中沿用 auditlog 记录的相对 arch。
            if path:
                arch_rel = os.path.relpath(path, attach)
            else:
                arch_rel = m["arch"] or name
            it = {"key": actual or m["hash"] or ("arch:" + m["arch"]),
                  "recorded": m["created"] or now,
                  "refs": list(m["cells"]),
                  "path": m["src"],
                  "hash": actual or m["hash"],
                  "size": os.path.getsize(path) if path else 0,
                  "mtime": os.path.getmtime(path) if path else 0,
                  "synced": now,
                  "arch": arch_rel,
                  "kind": "file",
                  "status": "active" if path else "missing",
                  "attachment_id": aid}
            items.append(it)
            for cell in m["cells"]:
                fname = cell.split("!", 1)[0]
                doc = docs.setdefault(
                    fname, {"file": fname, "sheets": {}, "cells": []})
                if not any(c.get("at") == cell for c in doc["cells"]):
                    doc["cells"].append({"at": cell, "kind": "rel",
                                         "source": it["key"], "display": "",
                                         "arch": it["arch"]})
        ledger = {"schema": LEDGER_SCHEMA, "created": now, "updated": now,
                  "root": folder, "docs": list(docs.values()), "items": items}
        rf_ledger_save(folder, ledger)
    return ledger


def _rf_ledger_register_impl(folder, collect_result, idx=None):
    """归集后登记或更新台账条目（ledger 仅为投影；读取错误不得当空）。"""
    ledger = rf_ledger_load(folder, strict=True)
    idx = rf_ledger_index(folder, idx)
    now = time.strftime("%Y-%m-%dT%H:%M:%S")
    for entry in collect_result.get("manifest", []):
        src = entry.get("src", "")
        arch = entry.get("arch", "")
        fname = entry.get("file", "")
        # 规范化引用：优先 底稿!工作表!单元格，回退 底稿#序号
        ref = entry.get("cell_ref") or "%s#%s" % (fname, entry.get("idx", ""))
        if not src or not arch:
            continue
        if rf_in_archive(src, folder):
            rf_ledger_forget(folder, fname, arch=arch,
                             cell_ref=entry.get("cell_ref") or ref)
            continue
        doc = next((d for d in ledger["docs"] if d.get("file") == fname), None)
        if doc is None:
            doc = {"file": fname, "sheets": {}, "cells": []}
            ledger["docs"].append(doc)
        sheets = entry.get("sheets") or {}
        if sheets:
            doc["sheets"].update(sheets)
        cell_ref = entry.get("cell_ref") or ""
        if cell_ref and not any(c.get("at") == cell_ref for c in doc["cells"]):
            doc["cells"].append({"at": cell_ref, "kind": "rel",
                                 "source": "", "display": entry.get("display", ""),
                                 "arch": arch})
        is_dir = os.path.isdir(src)
        if is_dir:
            key = "dir:" + os.path.normcase(os.path.abspath(src))
            digest, size, mtime = "", 0, 0
        else:
            digest, size, mtime = rf_file_sig(src, idx)
            if not digest:
                continue
            key = digest
        it = None
        for existing in ledger["items"]:
            if os.path.normcase(os.path.abspath(rf_resolve_path(existing.get("path", "")))) == \
               os.path.normcase(os.path.abspath(src)):
                it = existing
                break
        if it is None:
            it = next((x for x in ledger["items"] if x.get("key") == key), None)
        if it is None:
            it = {"key": key, "recorded": now, "refs": []}
            ledger["items"].append(it)
        if ref not in it.get("refs", []):
            it.setdefault("refs", []).append(ref)
        it.update(path=src, hash=digest, size=size, mtime=mtime, synced=now,
                  arch=arch, kind="dir" if is_dir else "file", status="active")
        if cell_ref:
            for c in doc["cells"]:
                if c.get("at") == cell_ref:
                    c["source"] = it.get("key", "")
    rf_ledger_save(folder, ledger)
    return ledger


def rf_rename_archived(folder, rename_rows):
    """已归档附件改名：底稿链接 target 指向新名、附件副本重命名、台账 arch 同步。
    显示文字不动；多处同源引用同一个旧附件时只重命名一次、一起改指向。
    身份按 auditlog attachment_id 接续（不另起 ID）；物理改名 / 底稿改写 /
    ledger 任一步失败全部恢复，不得仍报成功；完成校验通过后才写改名事件，
    改名不换内容，ver/created 保持不变。
    rename_rows: [{fname, doc_path, row, new_name}]。返回统计与日志。"""
    attach_dir = os.path.join(folder, ARCHIVE_DIR)
    history = os.path.join(attach_dir, "_history")
    docs = {}
    for item in rename_rows:
        docs.setdefault(item["doc_path"], {"fname": item["fname"], "rows": []})
        docs[item["doc_path"]]["rows"].append(item)
    # 旧名 → 新名映射（同一旧附件取一个目标名）
    old_to_new = {}
    for item in rename_rows:
        old = os.path.basename(str(item["row"].get("attach") or ""))
        new = os.path.basename(str(item["new_name"]).strip())
        if old and new and new != old:
            old_to_new.setdefault(old, new)

    doc_rows = {}
    plan_by_file = {}
    touched = {}  # doc_path -> [(row, new_name)]，含自动纳入的同源行
    for doc_path, info in docs.items():
        fname = info["fname"]
        # 全量扫描：凡指向本次旧附件的已归档行都一起改（同源多处不必逐个勾选）
        scan = [r for r in rf_scan_one(doc_path, folder) if r.get("state") == "archived"]
        full_rows = []
        plan = []
        hits = []
        for rr in scan:
            local_attach = os.path.basename(str(rr.get("local") or rr.get("attach") or ""))
            new_name = old_to_new.get(os.path.basename(str(rr.get("attach") or local_attach)))
            if not new_name:
                continue
            old_path = os.path.join(attach_dir, os.path.basename(str(rr.get("attach") or local_attach)))
            dst = os.path.join(attach_dir, new_name)
            full_rows.append(rr)
            hits.append((rr, new_name))
            plan.append((old_path, dst, new_name, False))
        doc_rows[fname] = {"path": doc_path, "rows": full_rows}
        plan_by_file[fname] = plan
        touched[doc_path] = hits

    cells_by_old = {}
    for doc_path, hits in touched.items():
        fname = docs[doc_path]["fname"]
        for row, new_name in hits:
            old_attach = os.path.basename(str(row.get("attach") or ""))
            cells_by_old.setdefault(old_attach, []).append((fname, row, new_name))
    if not cells_by_old:
        return {"rewritten": [], "renamed": [], "cells": [],
                "history": history, "attach": attach_dir}

    # 严格快照：auditlog 不可读/冲突拒绝（零写）；按旧 arch 接续既有 ID。
    records = rf_audit_load(folder)
    aid_by_old = {old: (rf_audit_lookup_id(records, rf_log_arch_key(old)) or "")
                  for old in cells_by_old}

    # 改写前真实备份全部待写底稿（字节核对），备份失败即中止，零写。
    backups = rf_backup_files([d["path"] for d in doc_rows.values()],
                              history, [], folder)
    ledger_path = rf_ledger_path(folder)
    # 台账事务状态：只有本操作确实写过 ledger 才允许恢复；恢复只发生在
    # 同一共同锁内、以锁内写入前读到的最新字节为准；锁释放后绝不再按
    # 旧快照恢复/删除（物理操作前的旧快照不参与台账回滚）。
    ledger_tx = {"written": False, "restored": False,
                 "prev": None, "existed": False, "ours": None}

    renamed = []
    try:
        rewritten = rf_rewrite_docs(doc_rows, plan_by_file, attach_dir,
                                    update_display=False)

        # 物理附件重命名：同一旧附件只处理一次；目标已存在拒绝覆盖；
        # 失败抛错走整体恢复，不吞错。
        done = {}
        for old_attach, refs in cells_by_old.items():
            new_name = refs[0][2]
            old_path = os.path.join(attach_dir, old_attach)
            new_path = os.path.join(attach_dir, new_name)
            if old_attach in done:
                continue
            done[old_attach] = new_name
            if os.path.isfile(old_path) and \
                    os.path.normcase(old_path) != os.path.normcase(new_path):
                if os.path.exists(new_path):
                    raise IOError("改名目标已存在，拒绝覆盖：%s" % new_path)
                os.replace(old_path, new_path)
                renamed.append((old_attach, new_name))

        # 完成校验：新名副本真实存在、底稿 rels 不再指向旧名；不过即失败。
        vfails = []
        for old_attach, new_name in done.items():
            if not os.path.isfile(os.path.join(attach_dir, new_name)):
                vfails.append("改名后副本缺失：%s" % new_name)
        for fname, d in doc_rows.items():
            try:
                with zipfile.ZipFile(d["path"]) as z:
                    blob = b"".join(z.read(n) for n in z.namelist()
                                    if n.endswith(".rels"))
            except Exception as exc:
                vfails.append("底稿复读失败 %s：%s" % (fname, exc))
                continue
            text = blob.decode("utf-8", "ignore")
            for old_attach in done:
                if old_attach in text:
                    vfails.append("%s 仍指向旧名 %s" % (fname, old_attach))
        if vfails:
            raise IOError("改名完成校验未通过：%s" % "；".join(vfails))

        # 台账同步 + 改名事件：同一顶层共同锁内严格重读→合并→写（内层锁
        # 重入）；每条事件的 src/hash 逐旧附件从各自 ledger 条目 / audit
        # 记录取（不用 first_ledger 一刀切）；多条事件批量提交，任一追加
        # 失败截回本次追加前大小，不留部分改名事件。
        apath = rf_audit_path(folder)
        with rf_sync_lock(folder):
            # 预读一次（可能恰有并发写者在 load/save 之间落盘），随后合并
            # 前严格重读最新投影，在其上应用本次改名，不覆盖并发新增。
            rf_ledger_load(folder, strict=True)
            ledger = rf_ledger_load(folder, strict=True)
            event_recs = []
            for old_attach, refs in cells_by_old.items():
                new_name = refs[0][2]
                it = rf_ledger_find_by_arch(folder, old_attach, refs[0][0],
                                            ledger)
                src_now, src_hash = "", ""
                if it is not None:
                    src_now = rf_store_path(str(it.get("path", "")))
                    src_hash = _audit_full_hash(it.get("hash"))
                    it["arch"] = new_name
                    it["synced"] = time.strftime("%Y-%m-%dT%H:%M:%S")
                aid = aid_by_old.get(old_attach) or ""
                if aid and (not src_now or not src_hash):
                    # ledger 缺失时回退该 ID 自己的 audit 记录（逐附件）。
                    for r in records:
                        if str(r.get("attachment_id") or "") != aid:
                            continue
                        if not src_now and str(r.get("src") or "").strip():
                            src_now = str(r.get("src"))
                        hh = _audit_full_hash(r.get("new"))
                        if hh:
                            src_hash = hh
                for doc in ledger.get("docs", []):
                    for c in doc.get("cells", []):
                        if os.path.basename(str(c.get("arch") or "")) == old_attach:
                            c["arch"] = new_name
                new_path = os.path.join(attach_dir, new_name)
                digest = rf_sha256(new_path) if os.path.isfile(new_path) else ""
                cells = "、".join(rf_cell_ref(fn, row) for fn, row, _n in refs)
                event_recs.append({
                    "action": "改名归档附件",
                    "attachment_id": aid,
                    "cell": cells,
                    "display": refs[0][1].get("display") or "",
                    "arch": new_name,
                    "arch_text": "%s → %s" % (old_attach, new_name),
                    "src": src_now,
                    "old": digest or src_hash, "new": digest or src_hash,
                    "note": ""})
            existed = os.path.exists(apath)
            size = os.path.getsize(apath) if existed else 0

            def _ledger_restore_in_lock():
                """同一共同锁内把台账恢复到本事务写入前的字节/不存在状态。
                当前字节与本操作写出不同（非 compliant 并发写）→ 报
                RECOVERY_FAILED，绝不覆盖他人内容。"""
                cur = None
                if os.path.isfile(ledger_path):
                    with open(ledger_path, "rb") as f:
                        cur = f.read()
                if ledger_tx["ours"] is not None and cur != ledger_tx["ours"]:
                    raise RFRecoveryFailed(
                        "RECOVERY_FAILED：台账当前字节与本操作写出不一致"
                        "（存在非 compliant 并发写入），拒绝覆盖恢复。")
                if ledger_tx["existed"]:
                    tmp = ledger_path + ".rf_restore_tmp"
                    with open(tmp, "wb") as f:
                        f.write(ledger_tx["prev"])
                    rf_replace_with_retry(tmp, ledger_path)
                elif os.path.isfile(ledger_path):
                    os.remove(ledger_path)
                ledger_tx["restored"] = True

            # 台账写入：同一锁内、修改前读取最新字节/存在状态作为恢复基准。
            ledger_tx["existed"] = os.path.isfile(ledger_path)
            if ledger_tx["existed"]:
                with open(ledger_path, "rb") as f:
                    ledger_tx["prev"] = f.read()
            try:
                rf_ledger_save(folder, ledger)
                ledger_tx["written"] = True
                with open(ledger_path, "rb") as f:
                    ledger_tx["ours"] = f.read()
            except Exception:
                ledger_tx["written"] = True  # 可能已部分写出，按已写处理
                try:
                    with open(ledger_path, "rb") as f:
                        ledger_tx["ours"] = f.read()
                except OSError:
                    ledger_tx["ours"] = None
                _ledger_restore_in_lock()
                raise
            try:
                for rec in event_recs:
                    rf_audit_append(folder, rec)
            except Exception:
                try:
                    if existed:
                        with open(apath, "r+b") as f:
                            f.truncate(size)
                    elif os.path.exists(apath):
                        os.remove(apath)
                except OSError as texc:
                    raise RFRecoveryFailed(
                        "RECOVERY_FAILED：改名事件截回追加前大小失败：%s" % texc)
                # 审计失败：台账恢复也在同一锁内完成，不用锁外旧快照。
                _ledger_restore_in_lock()
                raise
    except Exception:
        # 任一步失败整体恢复：底稿按备份字节还原、物理改名逆序还原；
        # 台账只在本操作确实写过且尚未在同一锁内恢复时才需要处理——
        # 锁释放后不得再按旧字节恢复：若走到这里且台账已写未恢复，
        # 说明失败发生在锁外，如实报 RECOVERY_FAILED，不覆盖。
        problems = _rf_rollback_all(backups, [])
        for old_attach, new_name in reversed(renamed):
            try:
                np_ = os.path.join(attach_dir, new_name)
                op_ = os.path.join(attach_dir, old_attach)
                if os.path.isfile(np_) and not os.path.exists(op_):
                    os.replace(np_, op_)
            except OSError as exc:
                problems.append("附件名恢复失败：%s → %s（%s）"
                                % (new_name, old_attach, exc))
        if ledger_tx["written"] and not ledger_tx["restored"]:
            problems.append("台账已写但未能同事务恢复（锁外不按旧字节回滚）")
        if problems:
            raise RFRecoveryFailed(
                "RECOVERY_FAILED：改名失败且恢复未完全成功：%s"
                % "；".join(problems))
        raise
    return {"rewritten": rewritten, "renamed": renamed,
            "cells": [r for refs in cells_by_old.values() for r in refs],
            "history": history, "attach": attach_dir}


# ---------- 后台任务启动器：UI 回调只投递任务，不现场建线程 ----------
# 常驻 launcher 不碰 Tk、不持 Tcl 锁，避免建线程时与界面互锁。
_ORIGINAL_THREAD = threading.Thread
_BG_Q = queue.Queue()


def _bg_launcher():
    while True:
        item = _BG_Q.get()
        if item is None:
            return
        target, args, kwargs = item
        try:
            _ORIGINAL_THREAD(target=target, args=args, kwargs=kwargs,
                             daemon=True).start()
        except Exception:
            pass


_ORIGINAL_THREAD(target=_bg_launcher, daemon=True).start()


def start_bg(target, args=(), kwargs=None):
    """投递后台任务；UI 线程永不现场 Thread.start()。"""
    _BG_Q.put((target, args, kwargs or {}))


# ---------- UI 主程序 ----------
class RefilingApp:
    ROW_HEIGHT = 26
    TITLEBAR_H = 32
    WIN_BTN_W = 44
    BTN_H = 28
    BTN_R = 6
    BTN_PADX = 14
    BAR_W = 160
    BAR_H = 12
    EDGE = 5
    _EDGE_CURSORS = {"n": "size_ns", "s": "size_ns", "e": "size_we",
                     "w": "size_we", "ne": "size_ne_sw", "sw": "size_ne_sw",
                     "nw": "size_nw_se", "se": "size_nw_se"}

    def __init__(self, root):
        self.root = root
        self.FONT = self._pick_font()
        self._apply_theme()
        self.root.overrideredirect(True)
        self.root.title(f"{APP_NAME} v{VERSION}")
        w, h = 1080, 720
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        self.root.geometry("%dx%d+%d+%d" % (w, h, (sw - w) // 2, max(0, (sh - h) // 3)))
        self.root.state("normal")
        self.root.minsize(1080, 640)
        _set_window_icon(self.root)
        self.root.update_idletasks()
        _apply_taskbar_identity(self.root)

        self._restore_frameless = False
        self._maximized = False
        self._pre_max_geo = None
        self._pre_min_geo = None
        self._resize_zone = None
        self._activated = False
        self.root.bind("<Map>", self._on_root_map)
        self.root.bind("<Motion>", self._edge_motion)
        self.root.bind("<Button-1>", self._edge_press)
        self.root.bind("<B1-Motion>", self._edge_drag)
        self.root.bind("<ButtonRelease-1>", self._edge_release)

        self.folder_var = tk.StringVar()
        self.subdir_var = tk.BooleanVar(value=True)
        self.skip_web_var = tk.BooleanVar(value=True)
        self.keep_tip_var = tk.BooleanVar(value=True)
        self.link_type_var = tk.StringVar(value="全部文件链接")
        self.file_type_choices = ("docx", "xlsx", "pptx", "xlsm")
        self.file_type_on = {name: True for name in self.file_type_choices}

        self.scan_files = []

        self.log_visible = True
        self.preview_window = None
        self._repair_win = None
        self._repair_busy = set()
        self._same_source_policy = None
        self._pending_broken_filter = False
        self.tree = None
        self._row_state = {}
        self.log_notes = []

        self.setup_ui()

    # ---------- 基础 ----------
    def _pick_font(self):
        try:
            families = set(tkfont.families(self.root))
        except tk.TclError:
            families = set()
        for name in ("Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI"):
            if name in families:
                return name
        return "TkDefaultFont"

    def _apply_theme(self):
        self.BG = "#CECECE"
        self.SURFACE = "#F8FAFC"
        self.PANEL = "#DDDDDD"
        self.LINE = "#DDDDDD"
        self.BORDER = "#808080"
        self.HEAD_BG = "#D5DFE9"
        self.SEL_BG = "#DCE7F5"
        self.TXT = "#111111"
        self.TXT_DIM = "#555555"
        self.DANGER_FG = "#CC2222"
        self.INFO_FG = "#224488"
        self.WARN_FG = "#854F0B"
        self.OK_FG = "#3B6D11"
        self.ACCENT = "#2563EB"
        self.ACCENT_HOVER = "#1D4ED8"
        self.ACCENT_FG = "#FFFFFF"
        self.BTN_BG = "#DDDDDD"
        self.BTN_HOVER_BG = "#CFCFCF"
        self.BTN_BD = "#9A9A9A"
        self.BTN_BD_HOVER = "#6E6E6E"
        self.BTN_OFF_BG = "#CECECE"
        self.BTN_OFF_FG = "#888888"
        self.BTN_OFF_BD = "#AAAAAA"
        self.TITLE_HOVER = "#DCDCDC"
        self.CLOSE_HOVER = "#C42B1C"
        self.BAR_TROUGH = "#F8FAFC"
        self.BAR_EDGE = "#808080"
        self.BAR_FILL = "#2563EB"

    def _setup_style(self):
        style = ttk.Style(master=self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("LC.Treeview", background=self.SURFACE, foreground=self.TXT,
                        fieldbackground=self.SURFACE, bordercolor=self.BORDER,
                        lightcolor=self.SURFACE, darkcolor=self.BORDER,
                        rowheight=self.ROW_HEIGHT, font=(self.FONT, 9))
        style.map("LC.Treeview", background=[("selected", self.SEL_BG)],
                  foreground=[("selected", self.TXT)])
        style.configure("LC.Treeview.Heading", background=self.HEAD_BG,
                        foreground=self.TXT_DIM, relief="flat",
                        font=(self.FONT, 9, "bold"))
        style.map("LC.Treeview.Heading", background=[("active", "#CBD8E6")])
        style.configure("LC.Small.Treeview", background=self.SURFACE, foreground=self.TXT,
                        fieldbackground=self.SURFACE, bordercolor=self.BORDER,
                        lightcolor=self.SURFACE, darkcolor=self.BORDER,
                        rowheight=23, font=(self.FONT, 9))
        style.map("LC.Small.Treeview", background=[("selected", self.SEL_BG)],
                  foreground=[("selected", self.TXT)])
        style.configure("LC.Small.Treeview.Heading", background=self.HEAD_BG,
                        foreground=self.TXT_DIM, relief="flat",
                        font=(self.FONT, 9, "bold"))
        style.configure("LC.TEntry", fieldbackground=self.SURFACE,
                        bordercolor=self.BORDER, foreground=self.TXT,
                        lightcolor=self.BORDER, darkcolor=self.BORDER,
                        font=(self.FONT, 9), relief="flat", borderwidth=1,
                        padding=(5, 4))
        style.configure("LC.TCombobox", fieldbackground=self.SURFACE,
                        background=self.BTN_BG, foreground=self.TXT,
                        bordercolor=self.BORDER, arrowcolor=self.TXT_DIM,
                        font=(self.FONT, 9), padding=(4, 3))
        style.map("LC.TCombobox", fieldbackground=[("readonly", self.SURFACE)],
                  foreground=[("readonly", self.TXT)])
        style.configure("LC.Horizontal.TScrollbar", troughcolor=self.SURFACE,
                        background=self.BTN_BG, bordercolor=self.BORDER,
                        arrowcolor=self.TXT_DIM)
        style.map("LC.Horizontal.TScrollbar",
                  background=[("active", self.BTN_HOVER_BG),
                              ("pressed", self.BTN_BD_HOVER)])
        self.root.option_add("*TCombobox*Listbox.background", self.SURFACE)
        self.root.option_add("*TCombobox*Listbox.foreground", self.TXT)
        self.root.option_add("*TCombobox*Listbox.font", (self.FONT, 9))

    def _btn_font(self, bold=False):
        attr = "_btn_font_bold_cache" if bold else "_btn_font_cache"
        f = getattr(self, attr, None)
        if f is None:
            f = tkfont.nametofont("TkDefaultFont").copy()
            f.configure(family=self.FONT, size=9)
            if bold:
                f.configure(weight="bold")
            setattr(self, attr, f)
        return f

    def _note_font(self):
        f = getattr(self, "_note_font_cache", None)
        if f is None:
            f = tkfont.nametofont("TkDefaultFont").copy()
            f.configure(family=self.FONT, size=8)
            self._note_font_cache = f
        return f

    # ---------- 界面 ----------
    def setup_ui(self):
        tkfont.nametofont("TkDefaultFont").configure(family=self.FONT, size=9)
        self._setup_style()
        self._build_titlebar()
        self._build_toolbar()
        self._build_folder_bar()
        self._build_status_bar()
        self._build_log_panel()
        self._build_body()
        self.update_status()
        if self.log_notes:
            for msg in self.log_notes:
                self.log(msg)
            if not self.log_visible:
                self.toggle_log()

    def _build_titlebar(self):
        bar = tk.Frame(self.root, bg=self.BG, height=self.TITLEBAR_H)
        bar.pack(fill="x", side="top")
        bar.pack_propagate(False)
        self._title_label = tk.Label(bar, text=f"{APP_NAME} v{VERSION}", bg=self.BG,
                                     fg=self.TXT_DIM, anchor="center")
        self._title_label.place(relx=0.5, rely=0.5, anchor="center")
        for w in (bar, self._title_label):
            w.bind("<Button-1>", self._titlebar_press)
            w.bind("<B1-Motion>", self._titlebar_drag)
            w.bind("<Double-Button-1>", lambda _e: self._toggle_maximize())
        for i, (kind, cmd) in enumerate((("close", self.on_closing),
                                         ("max", self._toggle_maximize),
                                         ("min", self._minimize_window))):
            self._make_window_button(bar, kind, cmd).place(
                relx=1.0, x=-(i + 1) * self.WIN_BTN_W, y=0,
                width=self.WIN_BTN_W, height=self.TITLEBAR_H)
        tk.Frame(self.root, bg=self.LINE, height=1).pack(fill="x", side="top")

    def _make_window_button(self, parent, kind, command):
        hover_bg = self.CLOSE_HOVER if kind == "close" else self.TITLE_HOVER
        btn = tk.Button(parent, command=command, relief="flat", bd=0,
                        highlightthickness=0, takefocus=0, bg=self.BG,
                        activebackground=hover_bg)
        btn._img = self._symbol_image(kind, self.TXT_DIM, self.BG)
        btn._img_hover = self._symbol_image(
            kind, "#FFFFFF" if kind == "close" else self.TXT, hover_bg)
        btn.configure(image=btn._img)
        btn.bind("<Enter>", lambda _e: btn.configure(bg=hover_bg, image=btn._img_hover))
        btn.bind("<Leave>", lambda _e: btn.configure(bg=self.BG, image=btn._img))
        return btn

    @staticmethod
    def _symbol_image(kind, fg, bg):
        size, ss = 10, 4
        big = size * ss
        img = Image.new("RGB", (big, big), bg)
        d = ImageDraw.Draw(img)
        lo, hi = ss, big - ss - 1
        if kind == "min":
            d.line([(lo, big // 2), (hi, big // 2)], fill=fg, width=ss)
        elif kind == "max":
            d.rectangle([lo, lo, hi, hi], outline=fg, width=ss)
        else:
            d.line([(lo, lo), (hi, hi)], fill=fg, width=ss)
            d.line([(hi, lo), (lo, hi)], fill=fg, width=ss)
        return ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS))

    def _titlebar_press(self, e):
        self._drag_x, self._drag_y = e.x_root, e.y_root

    def _titlebar_drag(self, e):
        dx, dy = e.x_root - self._drag_x, e.y_root - self._drag_y
        if not (dx or dy):
            return
        if self._maximized:
            self._unmaximize()
            self.root.geometry("+%d+%d" % (e.x_root - self.root.winfo_width() // 2,
                                           e.y_root - self.TITLEBAR_H // 2))
        else:
            self.root.geometry("+%d+%d" % (self.root.winfo_x() + dx,
                                           self.root.winfo_y() + dy))
        self._drag_x, self._drag_y = e.x_root, e.y_root

    def _toggle_maximize(self):
        if self._maximized:
            self._unmaximize()
            return
        self._pre_max_geo = self.root.geometry()
        rect = _WorkArea()
        ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(rect), 0)
        self.root.geometry("%dx%d+%d+%d" % (rect.right - rect.left,
                                            rect.bottom - rect.top,
                                            rect.left, rect.top))
        self._maximized = True

    def _unmaximize(self):
        if self._pre_max_geo:
            self.root.geometry(self._pre_max_geo)
        self._maximized = False

    def _minimize_window(self):
        self._pre_min_geo = self.root.geometry()
        self.root.overrideredirect(False)
        _apply_taskbar_identity(self.root)
        self.root.iconify()
        self._restore_frameless = True

    def _on_root_map(self, e):
        if e.widget is not self.root:
            return
        if self.root.state() == "iconic":
            return
        _apply_taskbar_identity(self.root)
        if not self._activated:
            self._activated = True
            self.root.after(30, self._activate_window)
        if not self._restore_frameless:
            return
        self._restore_frameless = False
        if not self.root.overrideredirect():
            self.root.overrideredirect(True)
            _apply_taskbar_identity(self.root)
        if self._pre_min_geo:
            self.root.geometry(self._pre_min_geo)

    def _activate_window(self):
        if os.name != "nt":
            return
        try:
            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            user32.GetAncestor.restype = ctypes.c_void_p
            user32.GetAncestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]
            hwnd = user32.GetAncestor(ctypes.c_void_p(self.root.winfo_id()), 2)
            if not hwnd:
                return
            self.root.focus_force()
            user32.GetWindowThreadProcessId.restype = ctypes.c_uint32
            fg = user32.GetForegroundWindow()
            if fg == hwnd:
                return
            tid_fg = user32.GetWindowThreadProcessId(ctypes.c_void_p(fg), None)
            tid_me = kernel32.GetCurrentThreadId()
            attached = bool(tid_fg) and tid_fg != tid_me
            if attached:
                user32.AttachThreadInput(tid_me, tid_fg, True)
            try:
                user32.SetForegroundWindow(ctypes.c_void_p(hwnd))
            finally:
                if attached:
                    user32.AttachThreadInput(tid_me, tid_fg, False)
        except Exception:
            pass

    # ---------- 边缘缩放 ----------
    def _edge_hit(self, e):
        if e.widget is not self.root and not isinstance(e.widget, tk.Frame):
            return None
        ox, oy = self.root.winfo_rootx(), self.root.winfo_rooty()
        x, y = e.x_root - ox, e.y_root - oy
        w, h = self.root.winfo_width(), self.root.winfo_height()
        if y <= self.TITLEBAR_H:
            return None
        parts = []
        if x <= self.EDGE:
            parts.append("w")
        elif x >= w - self.EDGE:
            parts.append("e")
        if y >= h - self.EDGE:
            parts.append("s")
        elif y <= self.TITLEBAR_H + self.EDGE:
            parts.append("n")
        return "".join(parts) or None

    def _edge_motion(self, e):
        self.root.configure(cursor=self._EDGE_CURSORS.get(self._edge_hit(e) or "", ""))

    def _edge_press(self, e):
        zone = self._edge_hit(e)
        self._resize_zone = zone
        if zone:
            self._resize_x, self._resize_y = e.x_root, e.y_root
            self._resize_pos = (self.root.winfo_x(), self.root.winfo_y())
            self._resize_wh = (self.root.winfo_width(), self.root.winfo_height())

    def _edge_drag(self, e):
        zone = getattr(self, "_resize_zone", None)
        if not zone:
            return
        dx, dy = e.x_root - self._resize_x, e.y_root - self._resize_y
        x, y = self._resize_pos
        w, h = self._resize_wh
        if "e" in zone:
            w += dx
        if "w" in zone:
            w -= dx
            x += dx
        if "s" in zone:
            h += dy
        if "n" in zone:
            h -= dy
            y += dy
        min_w, min_h = 1080, 640
        if w < min_w:
            if "w" in zone:
                x -= min_w - w
            w = min_w
        if h < min_h:
            if "n" in zone:
                y -= min_h - h
            h = min_h
        self.root.geometry("%dx%d+%d+%d" % (w, h, x, y))

    def _edge_release(self, _e):
        self._resize_zone = None

    # ---------- 自绘控件 ----------
    @staticmethod
    def _aa_round_image(w, h, r, fill, border, master=None):
        s = 4
        img = Image.new("RGBA", (w * s, h * s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        if border and border != fill:
            d.rounded_rectangle([0, 0, w * s - 1, h * s - 1], radius=r * s, fill=border)
            d.rounded_rectangle([s, s, w * s - 1 - s, h * s - 1 - s],
                                radius=max(0, (r - 1) * s), fill=fill)
        else:
            d.rounded_rectangle([0, 0, w * s - 1, h * s - 1], radius=r * s, fill=fill)
        return ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS), master=master)

    def _check_icon(self, checked, disabled=False):
        s, size = 4, 16
        img = Image.new("RGBA", (size * s, size * s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        if disabled:
            d.rounded_rectangle([0, 0, size * s - 1, size * s - 1], radius=4 * s,
                                fill=self.BTN_OFF_BG, outline=self.BTN_OFF_BD, width=s)
        elif checked:
            d.rounded_rectangle([0, 0, size * s - 1, size * s - 1], radius=4 * s,
                                fill=self.ACCENT)
            d.line([(int(size * s * 0.24), int(size * s * 0.52)),
                    (int(size * s * 0.43), int(size * s * 0.72)),
                    (int(size * s * 0.76), int(size * s * 0.30))],
                   fill=self.ACCENT_FG, width=2 * s, joint="curve")
        else:
            d.rounded_rectangle([0, 0, size * s - 1, size * s - 1], radius=4 * s,
                                fill=self.SURFACE, outline=self.BORDER, width=s)
        master = self.root if isinstance(getattr(self, "root", None), tk.Misc) else None
        return ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS), master=master)

    def _check_image(self, checked, disabled=False):
        cache = "_check_icons_off" if disabled else "_check_icons"
        icons = getattr(self, cache, None)
        if icons is None:
            if disabled:
                icons = (self._check_icon(False, disabled=True),)
            else:
                icons = (self._check_icon(True), self._check_icon(False))
            setattr(self, cache, icons)
            _ICON_KEEPALIVE.setdefault("check", []).extend(icons)
        return icons[0] if disabled else (icons[0] if checked else icons[1])

    def _make_check(self, parent, text, var, command=None):
        holder = tk.Frame(parent, bg=parent.cget("bg"))
        cv = tk.Canvas(holder, width=16, height=16, bg=parent.cget("bg"),
                       highlightthickness=0, bd=0, cursor="hand2")
        cv.pack(side="left")
        lbl = tk.Label(holder, text=text, bg=parent.cget("bg"), fg=self.TXT, cursor="hand2")
        lbl.pack(side="left", padx=(6, 0))

        def repaint(*_a):
            try:
                cv.delete("all")
                cv._img = self._check_image(bool(var.get()))
                cv.create_image(0, 0, anchor="nw", image=cv._img)
            except tk.TclError:
                pass

        def toggle(_e=None):
            var.set(not var.get())
            if command is not None:
                command()
            repaint()

        for w in (cv, lbl):
            w.bind("<Button-1>", toggle)
        var.trace_add("write", repaint)
        repaint()
        return holder

    def _round_button(self, parent, text, command, kind="outline", bold=False):
        f = self._btn_font(bold)
        cv = tk.Canvas(parent, height=self.BTN_H, bg=parent.cget("bg"),
                       highlightthickness=0, bd=0, cursor="hand2")
        cv._br_kind = kind
        cv._br_text = text
        cv._br_cmd = command
        cv._br_enabled = True
        cv._br_hover = False

        def repaint():
            w = f.measure(cv._br_text) + self.BTN_PADX * 2
            cv.configure(width=w)
            cv.delete("all")
            if not cv._br_enabled:
                bg, fg, bd = self.BTN_OFF_BG, self.BTN_OFF_FG, self.BTN_OFF_BD
            elif kind == "accent":
                bg = self.ACCENT_HOVER if cv._br_hover else self.ACCENT
                fg, bd = self.ACCENT_FG, bg
            else:
                bg = self.BTN_HOVER_BG if cv._br_hover else self.BTN_BG
                fg = self.TXT
                bd = self.BTN_BD_HOVER if cv._br_hover else self.BTN_BD
            cv._br_img = self._aa_round_image(w, self.BTN_H, self.BTN_R, bg, bd, master=cv)
            cv.create_image(w // 2, self.BTN_H // 2, image=cv._br_img)
            cv.create_text(w // 2, self.BTN_H // 2, text=cv._br_text, fill=fg, font=f)

        cv._br_repaint = repaint
        cv.bind("<Enter>", lambda _e: (setattr(cv, "_br_hover", True), repaint()))
        cv.bind("<Leave>", lambda _e: (setattr(cv, "_br_hover", False), repaint()))
        cv.bind("<Button-1>", lambda _e: cv._br_enabled and command())
        repaint()
        return cv

    def _outline_btn(self, parent, text, command, bold=False):
        return self._round_button(parent, text, command, "outline", bold)

    def _accent_btn(self, parent, text, command):
        return self._round_button(parent, text, command, "accent", True)

    def _label(self, parent, text, fg=None, font=None):
        return tk.Label(parent, text=text, bg=parent.cget("bg"),
                        fg=fg or self.TXT_DIM, font=font)

    def _bind_tip(self, widget, text):
        """轻量悬停提示：停留片刻后弹出，离开即销毁。"""
        tip = {"win": None}

        def show(_e=None):
            if tip["win"] is not None:
                return
            try:
                x = widget.winfo_rootx()
                y = widget.winfo_rooty() + widget.winfo_height() + 2
            except tk.TclError:
                return
            w = tk.Toplevel(self.root)
            w.wm_overrideredirect(True)
            w.configure(bg="#2B2B2B")
            tk.Label(w, text=text, bg="#2B2B2B", fg="#FFFFFF",
                     font=self._note_font(), anchor="w", justify="left",
                     wraplength=360).pack(padx=8, pady=6)
            w.update_idletasks()
            w.geometry("+%d+%d" % (x, y))
            tip["win"] = w

        def hide(_e=None):
            if tip["win"] is not None:
                try:
                    tip["win"].destroy()
                except tk.TclError:
                    pass
                tip["win"] = None

        widget.bind("<Enter>", lambda _e: show())
        widget.bind("<Leave>", hide)

    # ---------- 工具条 ----------
    def _build_toolbar(self):
        bar = tk.Frame(self.root, bg=self.BG)
        bar.pack(fill="x", side="top")
        self.pick_btn = self._outline_btn(bar, "＋ 选择文件夹", self.select_folder, bold=True)
        self.pick_btn.pack(side="left", padx=(8, 2), pady=5)
        self.refresh_btn = self._outline_btn(bar, "刷新", self.refresh_folder)
        self.refresh_btn.pack(side="left", padx=2, pady=5)
        self.clear_btn = self._outline_btn(bar, "清空", self.clear_all)
        self.clear_btn.pack(side="left", padx=2, pady=5)
        tk.Frame(bar, bg=self.LINE, width=1).pack(side="left", fill="y", padx=8, pady=6)
        self.scan_btn = self._accent_btn(bar, "\u25b6  扫描链接", self.start_scan)
        self.scan_btn.pack(side="left", padx=2, pady=4)
        self.archivist_btn = self._outline_btn(bar, rf_archivist_name() or "归档人",
                                               self.on_archivist)
        self.archivist_btn.pack(side="left", padx=2, pady=4)
        self._bind_tip(self.archivist_btn,
                       "归档人真实姓名，可选；不指定时日志写电脑用户名。\n"
                       "指定后日志写「姓名（电脑用户名）」，所有底稿项目共用。")

        self.readme_btn = self._outline_btn(bar, "使用说明", self.on_readme)
        self.readme_btn.pack(side="right", padx=2, pady=5)
        self.update_btn = self._outline_btn(bar, "检查更新", self.check_for_update)
        self.update_btn.pack(side="right", padx=2, pady=5)
        self.settings_btn = self._outline_btn(bar, "设置", self.on_settings)
        self.settings_btn.pack(side="right", padx=(2, 8), pady=5)
        self.about_badge = self._make_badge(bar, "i", self.on_about)
        self.about_badge.pack(side="right", padx=(2, 6), pady=5)
        tk.Frame(self.root, bg=self.LINE, height=1).pack(fill="x", side="top")

    def _make_badge(self, parent, symbol, command):
        cv = tk.Canvas(parent, width=18, height=18, bg=parent.cget("bg"),
                       highlightthickness=0, bd=0, cursor="hand2")
        cv.create_oval(1, 1, 17, 17, outline=self.BORDER, fill=self.SURFACE)
        cv.create_text(9, 9, text=symbol, fill=self.TXT_DIM,
                       font=(self.FONT, 9, "bold"))
        cv.bind("<Button-1>", lambda _e: command())
        cv.bind("<Enter>", lambda _e: cv.configure(cursor="hand2"))
        return cv

    # ---------- 路径栏 ----------
    def _build_folder_bar(self):
        bar = tk.Frame(self.root, bg=self.PANEL)
        bar.pack(fill="x", side="top")
        self._label(bar, "底稿文件夹").pack(side="left", padx=(10, 6), pady=6)
        self.folder_entry = ttk.Entry(bar, textvariable=self.folder_var,
                                      style="LC.TEntry", state="readonly")
        self.folder_entry.pack(side="left", fill="x", expand=True, pady=6)
        self.history_btn = self._outline_btn(bar, "归档历史", self.open_history)
        self.history_btn.pack(side="left", padx=(6, 0), pady=6)
        self.open_btn = self._outline_btn(bar, "打开文件夹", self.open_folder)
        self.open_btn.pack(side="left", padx=(6, 10), pady=6)

        tk.Frame(self.root, bg=self.LINE, height=1).pack(fill="x", side="top")

    # ---------- 主体：参数 / 过滤 / 引导 ----------
    def _build_body(self):
        self.body = tk.Frame(self.root, bg=self.BG)
        self.body.pack(fill="both", expand=True, side="top")
        self.body.grid_propagate(False)
        self.body.columnconfigure(0, weight=1)
        self.body.rowconfigure(2, weight=1)
        self._build_param_bar()
        self._build_filter_bar()
        self._build_guide()

    def _build_param_bar(self):
        bar = tk.Frame(self.body, bg=self.BG)
        bar.grid(row=0, column=0, sticky="ew")

        self._make_check(bar, "显示子目录底稿（范围外）", self.subdir_var).pack(
            side="left", padx=(10, 10), pady=4)
        self._make_check(bar, "跳过网页/邮件链接", self.skip_web_var).pack(side="left")
        self._make_check(bar, "保留屏幕提示", self.keep_tip_var).pack(
            side="left", padx=(10, 8))

    def _build_filter_bar(self):
        bar = tk.Frame(self.body, bg=self.PANEL)
        bar.grid(row=1, column=0, sticky="ew")
        self._label(bar, "链接类型").pack(side="left", padx=(10, 4), pady=6)
        ttk.Combobox(bar, textvariable=self.link_type_var, style="LC.TCombobox",
                     state="readonly", width=10,
                     values=("全部文件链接", "仅外部附件", "仅文件夹链接",
                             "仅单元格链接", "仅断链")).pack(side="left")
        self._build_file_type_button(bar).pack(side="left", padx=(10, 0))
        self._label(bar, "归集目录").pack(side="left", padx=(10, 4))
        self.archive_link = tk.Label(bar, anchor="w", bg=self.PANEL,
                                     fg=self.INFO_FG, font=(self.FONT, 9, "underline"),
                                     cursor="hand2")
        self.archive_link.bind("<Button-1>", lambda _e: self.open_archive_dir())
        self.archive_link.pack(side="left", padx=(0, 10))
        tip_text = ("补充搜索位置 = 当前项目工作文件夹，用于找回被移动、或改名但内容未变的源文件；"
                    "范围越宽耗时越长，尽量填小；内容改了需手动重指。不选不影响运行。")
        pos_label = self._label(bar, "补充位置")
        pos_label.pack(side="left", padx=(4, 4))
        self._bind_tip(pos_label, tip_text)
        self.extra_root_link = tk.Label(bar, anchor="w", bg=self.PANEL,
                                        fg=self.INFO_FG, font=(self.FONT, 9, "underline"),
                                        cursor="hand2", text="未指定 · 点击设置")
        self.extra_root_link.bind("<Button-1>", lambda _e: self.pick_extra_root())
        self.extra_root_link.pack(side="left", padx=(0, 10))
        self._bind_tip(self.extra_root_link, tip_text)
        self._refresh_extra_root_link()

    # ---------- 文件类型：按钮 + 选择对话框 ----------
    def _build_file_type_button(self, parent):
        self._file_type_btn = self._outline_btn(
            parent, self._file_type_text(), self.open_file_type_dialog)
        return self._file_type_btn

    def _file_type_text(self):
        chosen = [n for n in self.file_type_choices if self.file_type_on[n]]
        total = len(self.file_type_choices)
        if not chosen:
            return "未选类型 ▾"
        if len(chosen) == total:
            return "全部类型 ▾"
        if len(chosen) <= 2:
            return " / ".join(chosen) + " ▾"
        return "已选 %d 项 ▾" % len(chosen)

    def _refresh_file_type_button(self):
        btn = getattr(self, "_file_type_btn", None)
        if btn is None:
            return
        btn._br_text = self._file_type_text()
        btn._br_repaint()

    def open_file_type_dialog(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("文件类型")
        dlg.transient(self.root)
        dlg.configure(bg=self.BG)
        dlg.resizable(False, False)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

        body = tk.Frame(dlg, bg=self.BG)
        body.pack(fill="both", expand=True, padx=18, pady=(14, 10))
        vars_ = {}
        for name in self.file_type_choices:
            var = tk.BooleanVar(value=self.file_type_on[name])
            vars_[name] = var
            self._make_check(body, name, var).pack(anchor="w", pady=4)

        tk.Frame(dlg, bg=self.LINE, height=1).pack(fill="x")
        foot = tk.Frame(dlg, bg=self.BG)
        foot.pack(fill="x", padx=18, pady=(10, 12))

        def apply_and_close():
            for name, var in vars_.items():
                self.file_type_on[name] = bool(var.get())
            self._refresh_file_type_button()
            dlg.destroy()

        self._outline_btn(foot, "取消", dlg.destroy).pack(side="right")
        self._accent_btn(foot, "确定", apply_and_close).pack(side="right", padx=(0, 8))

        dlg.update_idletasks()
        w = max(248, dlg.winfo_reqwidth())
        h = dlg.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 2
        dlg.geometry("%dx%d+%d+%d" % (w, h, x, y))
        dlg.grab_set()
        dlg.focus_force()

    def _build_guide(self):
        wrap = tk.Frame(self.body, bg=self.BG)
        wrap.grid(row=2, column=0, sticky="nsew", padx=8, pady=(4, 6))

        # 空态引导
        self.guide = tk.Frame(wrap, bg=self.SURFACE, highlightbackground="#C8C8C8",
                              highlightthickness=1)
        inner = tk.Frame(self.guide, bg=self.SURFACE)
        inner.place(relx=0.5, rely=0.5, anchor="center")

        self.guide_icon = tk.Label(inner, bg=self.SURFACE)
        self.guide_icon.pack()
        self._guide_img = self._make_guide_icon()
        self.guide_icon.configure(image=self._guide_img)
        self.guide_title = tk.Label(inner, text="尚未选择底稿文件夹", bg=self.SURFACE,
                                    fg=self.TXT_DIM, font=(self.FONT, 10))
        self.guide_title.pack(pady=(10, 4))
        self.guide_note = tk.Label(
            inner, text="扫描会跳过 _history 与归集目录；局域网源文件不可访问时默认不勾选",
            bg=self.SURFACE, fg="#8A8A8A", font=self._note_font())
        self.guide_note.pack()
        self.guide_btn = self._accent_btn(inner, "打开链接清单", self.open_preview)
        self.guide_btn.pack(pady=(14, 0))
        for w in (self.guide, inner, self.guide_icon, self.guide_title, self.guide_note):
            w.configure(cursor="hand2")
            w.bind("<Button-1>", lambda _e: self.open_preview())

        # 处理结果明细面板（扫描后替换空态引导）
        self.summary = tk.Frame(wrap, bg=self.SURFACE, highlightbackground="#C8C8C8",
                                highlightthickness=1)
        # 顶部标题行（先占上）
        s_top = tk.Frame(self.summary, bg=self.SURFACE)
        s_top.pack(fill="x", side="top", padx=12, pady=(7, 4))
        tk.Label(s_top, text="处理结果", bg=self.SURFACE, fg=self.TXT,
                 font=(self.FONT, 10, "bold")).pack(side="left")
        self.summary_time = tk.Label(s_top, text="—", bg=self.SURFACE,
                                     fg=self.TXT_DIM, font=self._note_font())
        self.summary_time.pack(side="left", padx=(10, 0))
        self.summary_demo = tk.Label(s_top, text="等待扫描", bg="#E8F0FE",
                                     fg=self.INFO_FG, font=self._note_font(), padx=6)
        self.summary_demo.pack(side="right")

        # 底部说明与入口（先占下，避免被 expand 的表格挤出）
        s_bottom = tk.Frame(self.summary, bg=self.SURFACE)
        s_bottom.pack(fill="x", side="bottom", padx=12, pady=(2, 8))
        self.summary_note = tk.Label(
            s_bottom, text="双击「断链」行可打开修复面板 · 归集结果将在此逐行更新",
            bg=self.SURFACE, fg="#8A8A8A", font=self._note_font())
        self.summary_note.pack(side="left")
        self.summary_btn = self._accent_btn(s_bottom, "打开链接清单", self.open_preview)
        self.summary_btn.pack(side="right")

        # 中间明细表（最后占满剩余空间）
        tbl = tk.Frame(self.summary, bg=self.SURFACE)
        tbl.pack(fill="both", expand=True, side="top", padx=12, pady=(0, 2))
        scols = ("loc", "display", "action", "status")
        self.summary_tree = ttk.Treeview(tbl, columns=scols, show="headings",
                                         selectmode="browse", style="LC.Small.Treeview",
                                         height=8)
        shead = {"loc": "链接所在位置", "display": "链接显示文字",
                 "action": "执行情况", "status": "状态"}
        swidth = {"loc": 232, "display": 156, "action": 268, "status": 118}
        for c in scols:
            self.summary_tree.heading(c, text=shead[c], anchor="w")
            self.summary_tree.column(c, width=swidth[c], anchor="w", minwidth=50,
                                     stretch=(c in ("loc", "action")))
        for state, fg in (("ok", self.TXT),
                          ("broken", self.DANGER_FG), ("renamed", self.INFO_FG),
                          ("lan", self.WARN_FG), ("folder", self.INFO_FG),
                          ("archived", "#8A8A8A"), ("invalid", "#8A8A8A"),
                          ("off", "#8A8A8A"), ("subdir", "#8A8A8A"),
                          ("pending", "#C2410C")):
            self.summary_tree.tag_configure(state, foreground=fg)
        syscroll = _ZScrollbar(tbl, command=self.summary_tree.yview,
                               trough=self.SURFACE, thumb=self.BORDER)
        self.summary_tree.configure(yscrollcommand=syscroll.set)
        self.summary_tree.pack(side="left", fill="both", expand=True)
        syscroll.pack(side="right", fill="y")
        self.summary_tree.bind("<Double-Button-1>", self._on_summary_double_click)
        self._summary_items = {}

        self.guide.pack(fill="both", expand=True)

    def show_summary(self, stats=None):
        self.guide.pack_forget()
        self.summary.pack(fill="both", expand=True)
        self.summary_time.configure(text=time.strftime("%Y-%m-%d %H:%M:%S"))
        rows = [r for _f, rs in self.scan_files for r in rs]
        self.summary_demo.configure(text="真实扫描 · %d 条链接" % len(rows))
        self._populate_summary()
        self._update_stats(stats)

    def _open_from_summary(self, broken_only=False):
        win = getattr(self, "preview_window", None)
        if win is not None:
            try:
                win.lift()
                win.focus_force()
                if broken_only and hasattr(self, "only_broken_var"):
                    self.only_broken_var.set(True)
                    self._apply_filter()
                self._pending_broken_filter = False
                return
            except tk.TclError:
                self.preview_window = None
        self._pending_broken_filter = broken_only
        self.open_preview()

    def _hint_text(self):
        return ("点行首勾选归集　·　要改附件名：勾选链接显示文字 / 源文件名前的方框，或键入自定义名称　·　"
                "只勾行首不选名字 = 不改附件名　·　已归档行：勾选并选了名字才改附件名，链接显示文字不变")

    # ---------- 处理结果明细表 ----------
    def _summary_action(self, row):
        state, final = row["state"], row["final"]
        target = str(row.get("target") or "")
        landed = target.replace("/", "\\").split("\\")[-1] if target not in ("", "—") else ""
        landed = landed or row["attach"]
        if row.get("repaired"):
            return "已修复并归集 → " + landed
        if state == "invalid":
            return row.get("status", "格式异常 · 跳过")
        if state == "archived":
            if str(row.get("status", "")).startswith("已归档 · 已改名"):
                return row["status"]
            return row.get("ledger_verdict") or "已在归集目录 · 不重复复制"
        if state == "lan":
            return "局域网 · 仅复制" if row.get("check") else "局域网 · 当前不可访问"
        if state == "broken":
            if row.get("similar"):
                return "断链 · 名称相近待校验：" + str(row.get("found") or "")
            return "断链 · 双击修复"
        if state == "renamed":
            base = "源文件已改名 → " + row.get("found", "同 hash 文件")
            return base + " · 附件名改为「%s」" % final if row.get("picked") else base
        if state == "off":
            return "范围外 · 跳过"
        if state == "subdir":
            return "范围外 · 子目录底稿，不归集"
        if state == "folder":
            return "文件夹 · 不改名称"
        # 状态文字兜底：status 可能被台账比对等路径改写，这里按文字识别局域网，
        # 避免将来出现 state 未标 lan 但状态文字含「局域网」的行时无法表述。
        if "局域网" in row["status"]:
            return "局域网 · 仅复制"
        if row.get("picked"):
            return "附件名改为「%s」" % final
        return "归集附件 → " + landed

    def _short_status(self, row):
        state = row["state"]
        if state == "invalid":
            return "格式异常"
        if state == "archived":
            verdict = row.get("ledger_verdict") or ""
            if verdict_pending(row):
                return "待同步"
            if verdict.startswith("外部内容已更新"):
                return "已同步"
            if verdict.startswith("外部源文件已改名"):
                return "已改名"
            if verdict.startswith("外部源文件已移动"):
                return "已移动"
            if verdict.startswith("外部源文件已删除"):
                return "外部已删"
            return "已归档"
        if state == "lan":
            return "局域网"
        if state == "folder":
            return "文件夹"
        if state == "ok":
            return "可归集"
        if state == "broken":
            return "断链"
        if state == "renamed":
            return "断链 · 源文件已改名"
        if state == "off":
            return "跳过"
        if state == "subdir":
            return "子目录"
        # 状态文字兜底：与 _summary_action 同理，不依赖 state 字段。
        if "局域网" in row["status"]:
            return "局域网"
        return "同名异内容"

    def _populate_summary(self):
        tree = self.summary_tree
        if tree is None:
            return
        for iid in tree.get_children():
            tree.delete(iid)
        self._summary_items = {}
        for fname, rows in self.scan_files:
            for row in rows:
                if row.get("state") == "legacy":
                    continue  # 老格式仅作只读查看提醒，不进处理结果表（不可归集）
                iid = tree.insert(
                    "", "end",
                    values=("%s · %s" % (fname, row["src"]), row["display"],
                            self._summary_action(row), self._short_status(row)),
                    tags=(row_tag(row),))
                self._summary_items[iid] = (fname, row)

    def _on_summary_double_click(self, event):
        tree = self.summary_tree
        if tree is None:
            return
        item = self._summary_items.get(tree.identify_row(event.y))
        if not item:
            return
        row = item[1]
        if row["state"] in ("broken", "renamed"):
            origin = row.get("origin") or ""
            prefill = origin if os.path.isfile(origin) else None
            self.open_repair_dialog(item[0], row, prefill)
        else:
            self.open_link_detail(item[0], row)

    def _detail_info(self, fname, row):
        """汇总一条链接的台账源文件、外部源文件、附件副本三方信息。"""
        scan_root = getattr(self, "_scan_folder", "")
        item = None
        if scan_root:
            try:
                item = rf_ledger_find_by_arch(scan_root, row.get("attach"), fname)
            except Exception:
                item = None
        src = rf_resolve_path((item or {}).get("path") or row.get("origin") or "")
        reg_hash = (item or {}).get("hash") or row.get("ledger_hash") or ""
        attach = os.path.basename(str(row.get("attach") or "").strip())
        arc = os.path.join(scan_root, ARCHIVE_DIR, attach) if scan_root and attach else ""

        def sha(p):
            if p and os.path.isfile(p):
                try:
                    return rf_sha256(p)
                except OSError:
                    return ""
            return ""

        return {"src": src, "reg_hash": reg_hash, "arc": arc,
                "src_hash": sha(src), "arc_hash": sha(arc),
                "src_exists": bool(src and os.path.isfile(src)),
                "arc_exists": bool(arc and os.path.isfile(arc))}

    def open_link_detail(self, fname, row):
        """非断链行双击：看 hash / 跳源文件 / 打开附件副本 / 强制重指。"""
        if getattr(self, "_detail_win", None) is not None:
            try:
                self._detail_win.lift()
                self._detail_win.focus_force()
                return
            except tk.TclError:
                self._detail_win = None
        info = self._detail_info(fname, row)
        win = tk.Toplevel(self.root)
        win.title("链接详情")
        win.configure(bg=self.BG)
        win.transient(self.root)
        win.resizable(False, False)
        win.bind("<Escape>", lambda _e: win.destroy())
        win.bind("<Destroy>", self._on_detail_destroyed, add="+")
        self._detail_win = win

        head = tk.Frame(win, bg=self.BG)
        head.pack(fill="x", padx=16, pady=(12, 6))
        tk.Label(head, text="链接详情", bg=self.BG, fg=self.TXT,
                 font=(self.FONT, 12, "bold")).pack(anchor="w")
        tk.Label(head, text="%s · %s" % (fname, row["src"]), bg=self.BG,
                 fg=self.TXT_DIM, font=self._note_font()).pack(anchor="w", pady=(2, 0))

        sec = tk.Frame(win, bg=self.SURFACE, highlightbackground="#D5D5D5",
                       highlightthickness=1)
        sec.pack(fill="x", padx=16, pady=(0, 8))
        same = info["src_hash"] and info["src_hash"] == info["reg_hash"]

        def short(h):
            return (h[:16] + "…") if h else "无"

        lines = [
            ("源文件", (os.path.basename(info["src"]) if info["src"] else "未登记") +
             ("" if info["src_exists"] else "  （已不存在）")),
            ("源文件夹", os.path.dirname(info["src"]) if info["src"] else "—"),
            ("登记 hash", short(info["reg_hash"])),
            ("外部当前 hash", short(info["src_hash"]) +
             ("  · 一致" if same else ("  · 已变化" if info["src_hash"] else ""))),
            ("附件副本", (os.path.basename(info["arc"]) if info["arc"] else "—") +
             ("" if info["arc_exists"] else "  （不存在）")),
            ("副本 hash", short(info["arc_hash"])),
        ]
        for k, v in lines:
            line = tk.Frame(sec, bg=self.SURFACE)
            line.pack(fill="x", padx=10, pady=2)
            tk.Label(line, text=k, bg=self.SURFACE, fg=self.TXT_DIM, width=14,
                     anchor="w", font=self._note_font()).pack(side="left")
            tk.Label(line, text=v, bg=self.SURFACE, fg=self.TXT, anchor="w",
                     font=self._note_font()).pack(side="left")

        foot = tk.Frame(win, bg=self.BG)
        foot.pack(fill="x", padx=16, pady=(2, 12))
        self._outline_btn(foot, "跳转源文件", lambda: self._detail_jump(info)).pack(side="left")
        self._outline_btn(foot, "打开附件副本", lambda: self._detail_open_arc(info)).pack(
            side="left", padx=6)
        self._outline_btn(foot, "关闭", win.destroy).pack(side="right")
        def force_repoint():
            win.destroy()
            self.open_repair_dialog(fname, row, mode="force")
        self._accent_btn(foot, "强制重指", force_repoint).pack(
            side="right", padx=(0, 8))

        tk.Label(win, text="强制重指：从源文件夹搜索结果中选定文件，或自选路径，"
                           "用新外部文件更新附件并改底稿 target 指向；显示文字不改，台账源记为外部路径",
                 bg=self.BG, fg=self.TXT_DIM, font=self._note_font()).pack(
                     fill="x", padx=16, pady=(0, 10))

        win.update_idletasks()
        w, h = max(620, win.winfo_reqwidth()), win.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 3
        win.geometry("%dx%d+%d+%d" % (w, h, x, y))
        win.grab_set()
        win.focus_force()

    def _on_detail_destroyed(self, event):
        if event.widget is getattr(self, "_detail_win", None):
            self._detail_win = None

    def _detail_jump(self, info):
        target = info["src"] if info["src_exists"] else os.path.dirname(info["src"])
        if not target or not os.path.exists(target):
            rf_notice(self._detail_win, "外部源文件不存在，无法跳转。", kind="info")
            return
        os.startfile(target if os.path.isdir(target) else os.path.dirname(target))
        self.log("[跳转源文件] " + info["src"])

    def _detail_open_arc(self, info):
        if not info["arc_exists"]:
            rf_notice(self._detail_win, "附件副本不存在。", kind="info")
            return
        os.startfile(info["arc"])
        self.log("[打开附件副本] " + info["arc"])

    def _update_stats(self, stats=None):
        if not hasattr(self, "stat_labels"):
            return
        if stats is None:
            rows = [r for _f, rs in self.scan_files for r in rs]
            similar_n = sum(1 for r in rows if r.get("similar"))
            stats = {
                "match": len(rows),
                "attach": len({r["attach"] for r in rows if r.get("check")}),
                # 断链与待校验互斥：待校验行 state 仍是 broken，从断链里扣除
                "broken": sum(1 for r in rows if r["state"] in ("broken", "renamed")
                              and not r.get("similar")),
                "similar": similar_n,
                "lan": sum(1 for r in rows if r["state"] == "lan"),
                "done": sum(1 for r in rows if r["state"] == "archived"),
            }
        for key, (lbl, label) in self.stat_labels.items():
            lbl.configure(text="%s %s" % (label, stats.get(key, "—")))

    # ---------- 断链修复 ----------
    def open_repair_dialog(self, fname, row, prefill=None, mode=None):
        force = mode == "force"
        if getattr(self, "_repair_win", None) is not None:
            try:
                self._repair_win.lift()
                self._repair_win.focus_force()
                return
            except tk.TclError:
                self._repair_win = None
        win = tk.Toplevel(self.root)
        win.title("强制重指源文件" if force else "断链修复")
        win.configure(bg=self.BG)
        win.transient(self.root)
        win.resizable(False, False)
        win.bind("<Escape>", lambda _e: win.destroy())
        win.bind("<Destroy>", self._on_repair_destroyed, add="+")
        self._repair_win = win

        head = tk.Frame(win, bg=self.BG)
        head.pack(fill="x", padx=16, pady=(12, 6))
        tk.Label(head, text="强制重指源文件" if force else "断链修复", bg=self.BG, fg=self.TXT,
                 font=(self.FONT, 12, "bold")).pack(anchor="w")
        tk.Label(head, text="%s · %s" % (fname, row["src"]), bg=self.BG,
                 fg=self.TXT_DIM, font=self._note_font()).pack(anchor="w", pady=(2, 0))

        # 归集后底稿链接改指向附件，row 里的 origin 已丢失原始源路径；
        # 从台账按归档名找回原始源文件与 hash，避免源文件夹被误显示为附件夹。
        scan_root = getattr(self, "_scan_folder", "")
        ledger_item = None
        if scan_root:
            try:
                ledger_item = rf_ledger_find_by_arch(scan_root, row.get("attach"), fname)
            except Exception:
                ledger_item = None
        if ledger_item:
            row["ledger_hash"] = ledger_item.get("hash", "")
            row["ledger_size"] = ledger_item.get("size", 0)
            row["ledger_path"] = rf_resolve_path(ledger_item.get("path", ""))
        origin_path = row.get("ledger_path") or row.get("origin") or ""
        origin_dir = os.path.dirname(origin_path) or scan_root
        origin_name = os.path.basename(origin_path) if origin_path else row.get("orig_attach", row["attach"])
        shown_hash = (row.get("ledger_hash") or row.get("hash") or "")

        info = tk.Frame(win, bg=self.SURFACE, highlightbackground="#D5D5D5",
                        highlightthickness=1)
        info.pack(fill="x", padx=16, pady=(0, 8))
        hash_txt = (shown_hash[:16] + "…") if shown_hash else "未登记"
        for k, v in (("源文件", origin_name),
                     ("链接显示文字", row["display"]),
                     ("登记 hash", hash_txt),
                     ("源文件夹", origin_dir)):
            line = tk.Frame(info, bg=self.SURFACE)
            line.pack(fill="x", padx=10, pady=2)
            tk.Label(line, text=k, bg=self.SURFACE, fg=self.TXT_DIM, width=12,
                     anchor="w", font=self._note_font()).pack(side="left")
            tk.Label(line, text=v, bg=self.SURFACE, fg=self.TXT, anchor="w",
                     font=self._note_font()).pack(side="left")

        # 方式一：按 hash 搜索源文件夹
        sec1 = tk.Frame(win, bg=self.SURFACE, highlightbackground="#D5D5D5",
                        highlightthickness=1)
        sec1.pack(fill="x", padx=16, pady=(2, 6))
        tk.Label(sec1, text="方式一　按 hash 自动搜索（源文件夹）",
                 bg=self.SURFACE, fg=self.INFO_FG, font=(self.FONT, 9, "bold"),
                 anchor="w").pack(fill="x", padx=10, pady=(6, 2))
        tk.Label(sec1, text="源文件夹取自台账登记，不可修改；双击可打开核对。要改指向请用方式二自选路径。\n"
                            "未登记 hash：先按文件名找回源文件并现场补全 hash；"
                            "找不到才降级为「文件名+大小」候选（标注未校验）",
                 bg=self.SURFACE, fg=self.TXT_DIM,
                 font=self._note_font(), anchor="w", justify="left").pack(fill="x", padx=10)
        scope1_var = tk.StringVar(value=origin_dir)
        r = tk.Frame(sec1, bg=self.SURFACE)
        r.pack(fill="x", padx=10, pady=2)
        tk.Label(r, text="源文件夹", bg=self.SURFACE, fg=self.TXT_DIM,
                 width=14, anchor="w", font=self._note_font()).pack(side="left")
        scope_entry = ttk.Entry(r, textvariable=scope1_var, style="LC.TEntry",
                                state="readonly")
        scope_entry.pack(side="left", padx=6, fill="x", expand=True)

        def open_scope_dir(_e=None):
            p = scope1_var.get()
            if p and os.path.isdir(p):
                os.startfile(p)
            return "break"

        scope_entry.bind("<Double-Button-1>", open_scope_dir)

        # 记住的额外搜索位置：用户主动保存才写台账，修复界面与扫描共用
        self._repair_extra_roots = rf_extra_roots_load(scan_root) if scan_root else []
        er = tk.Frame(sec1, bg=self.SURFACE)
        er.pack(fill="x", padx=10, pady=(2, 2))
        tk.Label(er, text="补充搜索位置", bg=self.SURFACE, fg=self.TXT_DIM,
                 font=(self.FONT, 9, "bold"), anchor="w").pack(fill="x")
        tk.Label(er, text="移动、或改名+移动但内容未变的文件可在这里找回；"
                         "范围越宽耗时越长，内容改了请用手动指定。",
                 bg=self.SURFACE, fg=self.TXT_DIM, font=self._note_font(),
                 anchor="w", justify="left", wraplength=608).pack(fill="x", pady=(2, 0))
        er_btn = tk.Frame(er, bg=self.SURFACE)
        er_btn.pack(fill="x", pady=(4, 0))
        er_var = tk.StringVar(value=(self._repair_extra_roots or ["（未指定 · 在主界面设置项目工作文件夹）"])[0])
        tk.Label(er_btn, textvariable=er_var, bg=self.SURFACE, fg=self.TXT,
                 font=self._note_font(), anchor="w", justify="left",
                 wraplength=500).pack(side="left", fill="x", expand=True)

        def change_extra():
            initial = (self._repair_extra_roots or [origin_dir])[0]
            if not os.path.isdir(initial):
                initial = origin_dir
            d = self._pick_work_folder(scan_root, initial)
            if not d:
                return
            if scan_root:
                saved = rf_extra_roots_save(scan_root, [d])
            else:
                saved = [d]
            self._repair_extra_roots = list(saved)
            er_var.set(saved[0] if saved else "（未指定）")
            self._refresh_extra_root_link()
            self.log("补充搜索位置改为：" + d +
                     "（仅移动/改名且内容未变；范围越宽耗时越长）")

        self._outline_btn(er_btn, "更改", change_extra).pack(side="right", padx=(6, 0))

        r2 = tk.Frame(sec1, bg=self.SURFACE)
        r2.pack(fill="x", padx=10, pady=(2, 4))
        res_tree = ttk.Treeview(sec1, columns=("source", "name", "size", "hit"),
                                show="headings", height=4, style="LC.Treeview",
                                selectmode="browse")
        for c, t, w in (("source", "来源", 108), ("name", "候选文件", 210),
                        ("size", "大小", 74), ("hit", "hash 比对", 118)):
            res_tree.heading(c, text=t, anchor="w")
            res_tree.column(c, width=w, anchor="w", minwidth=50)
        res_tree.tag_configure("hit", foreground=self.OK_FG)
        res_tree.tag_configure("uncheck", foreground=self.WARN_FG)
        res_tree.full_paths = {}
        res_tree.pack(fill="x", padx=10, pady=(2, 4))
        self._accent_btn(
            r2, "按 hash 搜索",
            lambda: self._repair_hash_search(res_tree, row, scope1_var.get(),
                                             self._repair_extra_roots)
        ).pack(side="left")

        # 方式二：手动指定
        sec2 = tk.Frame(win, bg=self.SURFACE, highlightbackground="#D5D5D5",
                        highlightthickness=1)
        sec2.pack(fill="x", padx=16, pady=(2, 6))
        tk.Label(sec2, text="方式二　自选路径（手动指定文件）", bg=self.SURFACE,
                 fg=self.INFO_FG, font=(self.FONT, 9, "bold"),
                 anchor="w").pack(fill="x", padx=10, pady=(6, 2))
        r3 = tk.Frame(sec2, bg=self.SURFACE)
        r3.pack(fill="x", padx=10, pady=(2, 8))
        path_var = tk.StringVar(value=(origin_path if origin_path and os.path.isfile(origin_path)
                                       else prefill) or "")
        ttk.Entry(r3, textvariable=path_var, style="LC.TEntry").pack(
            side="left", fill="x", expand=True)
        self._outline_btn(r3, "浏览…", lambda: self._pick_file(path_var, origin_dir)).pack(
            side="left", padx=6)

        def on_pick(_e):
            sel = res_tree.selection()
            if sel:
                path_var.set(res_tree.full_paths.get(sel[0], ""))
        res_tree.bind("<<TreeviewSelect>>", on_pick)

        foot = tk.Frame(win, bg=self.BG)
        foot.pack(fill="x", padx=16, pady=(4, 12))
        foot_note = ("重指把新外部文件复制进附件并改底稿 target 指向，显示文字不改；"
                     "台账源仍记外部路径，可从源文件夹搜索结果选或自选路径"
                     if force else
                     "修复只更新指向；附件随归集复制进「附件」夹，打包整个文件夹即完成归档")
        tk.Label(foot, text=foot_note,
                 bg=self.BG, fg=self.TXT_DIM, font=self._note_font()).pack(side="left")
        self._outline_btn(foot, "取消", win.destroy).pack(side="right")
        def apply_cmd():
            if force:
                self._apply_force_repoint(fname, row, path_var.get(), win)
            else:
                self._apply_repair(fname, row, path_var.get(), win)
        self._accent_btn(foot, "应用重指" if force else "应用修复", apply_cmd).pack(
            side="right", padx=(0, 8))

        win.update_idletasks()
        w, h = max(640, win.winfo_reqwidth()), win.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 3
        win.geometry("%dx%d+%d+%d" % (w, h, x, y))
        win.grab_set()
        win.focus_force()

        def auto_search():
            if win.winfo_exists():
                self._repair_hash_search(res_tree, row, scope1_var.get(),
                                         self._repair_extra_roots)
        win.after(80, auto_search)

    def _on_repair_destroyed(self, event):
        if event.widget is getattr(self, "_repair_win", None):
            self._repair_win = None

    def _pick_dir(self, var):
        current = var.get().strip()
        initial = current if os.path.isdir(current) else getattr(self, "_scan_folder", "")
        d = filedialog.askdirectory(title="选择搜索范围", initialdir=initial)
        if d:
            var.set(d)

    def _pick_file(self, var, initialdir=None):
        current = var.get().strip()
        d = os.path.dirname(current) if current else ""
        if d and os.path.isdir(d):
            initial = d
        elif initialdir and os.path.isdir(initialdir):
            initial = initialdir
        else:
            initial = getattr(self, "_scan_folder", "")
        f = filedialog.askopenfilename(title="选择要重指的文件", initialdir=initial)
        if f:
            var.set(f)

    def _doc_path_for(self, fname):
        for f in getattr(self, "_scan_data", []) or []:
            if f["file"] == fname:
                return f["path"]
        return None

    def _repair_hash_search(self, tree, row, scope1, extra_roots=None):
        for iid in tree.get_children():
            tree.delete(iid)
        tree.full_paths = {}
        digest = row.get("ledger_hash") or row.get("hash") or ""
        want = os.path.basename(row.get("attach") or "")
        want_stem = os.path.splitext(want)[0]
        scan_root = getattr(self, "_scan_folder", "")
        want_size = row.get("ledger_size") or 0
        exact = []
        similar = []
        scopes = [(scope1.strip(), "源文件夹")]
        for root in extra_roots or []:
            if root and root not in [s[0] for s in scopes]:
                scopes.append((root, "额外位置"))
        for root, source in scopes:
            if not root or not os.path.isdir(root):
                continue
            for full in rf_walk_files([root], include_archive=True):
                if not os.path.isfile(full):
                    continue
                if scan_root and rf_in_archive(full, scan_root):
                    continue
                name = os.path.basename(full)
                stem = os.path.splitext(name)[0]
                if source == "额外位置" and want_size:
                    try:
                        if os.path.getsize(full) != want_size:
                            continue
                    except OSError:
                        continue
                try:
                    h = rf_sha256(full)
                except OSError:
                    continue
                if digest and h == digest:
                    exact.append((source, full, "一致", "hit"))
                elif name == want:
                    exact.append((source, full, "同内容待校验" if digest else "同名候选", "uncheck"))
                elif not digest and len(want_stem) >= 2 and len(stem) >= 2 and (
                        want_stem in stem or stem in want_stem):
                    similar.append((source, full, "名称相近 · 待校验", "uncheck"))
        shown = exact[:12]
        if not shown:
            shown = similar[:12]
        if not shown:
            tree.insert("", "end", values=("—", "未找到候选", "—", "请手动指定"))
            return
        for source, full, hit, tag in shown:
            iid = tree.insert("", "end",
                              values=(source, os.path.basename(full),
                                      "%.0f KB" % (os.path.getsize(full) / 1024), hit),
                              tags=(tag,))
            tree.full_paths[iid] = full

    def _ask_same_source(self, parent, current, remaining, old_name, places, new_name):
        """同源单元格逐处确认：是/否 只管当前，全是/全否 从当前起含当前记住。"""
        result = {"value": "no"}
        dlg = tk.Toplevel(parent)
        dlg.title("同源单元格")
        dlg.configure(bg=self.BG)
        dlg.transient(parent)
        dlg.resizable(False, False)
        box = tk.Frame(dlg, bg=self.SURFACE, highlightbackground="#D5D5D5",
                       highlightthickness=1)
        box.pack(fill="both", expand=True, padx=12, pady=12)
        tk.Label(box,
                 text="当前：%s；剩余 %d 处（含当前）的源文件也指向「%s」：" %
                 (current, remaining, old_name),
                 bg=self.SURFACE, fg=self.TXT, font=(self.FONT, 10, "bold"),
                 anchor="w").pack(fill="x", padx=12, pady=(10, 4))
        tk.Label(box, text=places, bg=self.SURFACE, fg=self.TXT_DIM,
                 font=self._note_font(), justify="left", anchor="w").pack(
            fill="x", padx=12)
        tk.Label(box, text="本处是否修复为「%s」？" % new_name,
                 bg=self.SURFACE, fg=self.TXT, font=(self.FONT, 10),
                 anchor="w").pack(fill="x", padx=12, pady=(8, 2))
        tk.Label(box, text="「是/否」只决定当前这处；「全是/全否」从当前这处起（含当前）应用到后面所有位置。",
                 bg=self.SURFACE, fg=self.TXT_DIM, font=self._note_font(),
                 anchor="w").pack(fill="x", padx=12, pady=(2, 10))

        def finish(value):
            result["value"] = value
            dlg.destroy()

        bf = tk.Frame(box, bg=self.SURFACE)
        bf.pack(fill="x", padx=12, pady=(0, 12))
        self._outline_btn(bf, "全否", lambda: finish("none")).pack(side="left")
        self._outline_btn(bf, "否", lambda: finish("no")).pack(side="left", padx=6)
        self._accent_btn(bf, "全是", lambda: finish("all")).pack(side="right")
        self._outline_btn(bf, "是", lambda: finish("yes")).pack(side="right", padx=6)
        dlg.protocol("WM_DELETE_WINDOW", lambda: finish("no"))
        dlg.bind("<Escape>", lambda _e: finish("no"))
        # 模态窗显式定位，避免落到屏幕外或父窗口背后。
        dlg.update_idletasks()
        w, h = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        px = parent.winfo_rootx() + parent.winfo_width() // 2
        py = parent.winfo_rooty() + parent.winfo_height() // 2
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        x = max(0, min(px - w // 2, sw - w))
        y = max(0, min(py - h // 2, sh - h))
        dlg.geometry("%dx%d+%d+%d" % (w, h, x, y))
        dlg.grab_set()
        dlg.lift()
        dlg.focus_force()
        parent.wait_window(dlg)
        return result["value"]

    def _apply_same_source_flow(self, fname, row, path, win, tag, apply_one):
        """断链修复与强制重指共用：同源识别 + 逐处确认 + 逐行写入。

        apply_one(r) 写单行并返回 info；异常由本函数捕获并提示。
        返回 (主行 info, 同源行数, 已修行数, 旧源文件名)；主行失败返回 None。
        """
        scan_root = getattr(self, "_scan_folder", "")
        siblings = []
        for f, rows in self.scan_files:
            if f == fname:
                siblings = rows
                break
        if scan_root and siblings:
            for r in siblings:
                if r.get("ledger_hash") or r.get("ledger_path"):
                    continue
                try:
                    item = rf_ledger_find_by_arch(scan_root, r.get("attach"), fname)
                except Exception:
                    item = None
                if item:
                    r["ledger_hash"] = item.get("hash", "")
                    r["ledger_path"] = rf_resolve_path(item.get("path", ""))
                    r["ledger_size"] = item.get("size", 0)
        same_rows = [r for r in siblings
                     if r is row or rf_same_source(r, row)]
        others = [r for r in same_rows if r is not row]
        old_src = row.get("origin") or row.get("local") or ""
        old_name = os.path.basename(old_src or row.get("attach") or "") or "同一源文件"
    # 同源「全是/全否」策略只在本次修复的剩余位置生效，每次修复重新询问。
        self._same_source_policy = None
        try:
            info = apply_one(row)
        except Exception as exc:
            self.log("[" + tag + "] 失败：" + str(exc))
            rf_show_error(win, tag, exc, "底稿：" + fname)
            return None
        fixed = 1
        for idx, other in enumerate(others):
            remaining = len(others) - idx
            policy = getattr(self, "_same_source_policy", None)
            if policy is None:
                current = other.get("src") or "—"
                future = others[idx + 1:]
                places_lines = ["[当前] %s" % current]
                places_lines += ["· %s" % (r.get("src") or "—") for r in future[:8]]
                if len(future) > 8:
                    places_lines.append("… 另有 %d 处" % (len(future) - 8))
                choice = self._ask_same_source(win, current, remaining, old_name,
                                               "\n".join(places_lines),
                                               os.path.basename(path))
                if choice in ("all", "none"):
                    policy = choice == "all"
                    self._same_source_policy = policy
                else:
                    policy = choice == "yes"
            if not policy:
                continue
            try:
                apply_one(other)
                fixed += 1
            except Exception as exc:
                self.log("[" + tag + "] 同源修复失败：" + str(exc))
                rf_show_error(win, "同源修复", exc, "底稿：" + fname)
                break
        return info, len(same_rows), fixed, old_name

    @rf_repair_busy_guard
    def _apply_repair(self, fname, row, path, win):
        path = (path or "").strip()
        if not path or not os.path.exists(path):
            rf_notice(win, "请先选择磁盘上真实存在的文件。", kind="info")
            return
        doc_path = self._doc_path_for(fname)
        if not doc_path:
            rf_notice(win, "找不到对应底稿文件，无法修复。", kind="error")
            return
        tmp_path = doc_path + ".rf_tmp"
        if os.path.exists(tmp_path):
            self.log("[断链修复] 已接管上次未完成的临时文件：" + os.path.basename(tmp_path))
        if not self.ensure_docs_closed([doc_path], "修复"):
            return
        scan_root = getattr(self, "_scan_folder", "")
        shown_name = row.get("display") or ""
        old_attach_name = row.get("attach") or ""
        old_hash = row.get("ledger_hash") or row.get("hash") or ""
        old_src = row.get("origin") or row.get("local") or ""
        fixed_rows = []

        def finish_one(r, info):
            old_attach = r.get("attach", "")
            r.update(attach=info["arch"], final=info["arch"],
                     target="附件\\" + info["arch"], keep="—", picked=False,
                     custom="", refs="1", repaired=True,
                     status="已修复 · 已归集到附件", state="archived", check=False,
                     origin=path, found=info["arch"], hash=info["digest"])
            if scan_root:
                try:
                    rf_ledger_repoint(scan_root, old_attach, fname, path,
                                      arch=info["arch"], row=r)
                except Exception as exc:
                    self.log("[断链修复] 台账同步失败：" + str(exc))
            self._refresh_after_repair(r)
            fixed_rows.append(r)

        def apply_one(r):
            info = rf_repair_link(doc_path, r, path, scan_root,
                                  siblings=[r], write_log=False)
            finish_one(r, info)
            return info

        flow = self._apply_same_source_flow(fname, row, path, win, "断链修复", apply_one)
        if flow is None:
            return
        info, total, fixed, _old_name = flow

        if fixed_rows:
            doc_dir = os.path.dirname(doc_path)
            cells = "、".join(rf_cell_ref(fname, r) for r in fixed_rows)
            new_attach = info["arch"]
            arch_line = ("附件名称：%s" % old_attach_name
                         if new_attach == old_attach_name else
                         "附件名称：%s → %s" % (old_attach_name or "（无）", new_attach))
            rf_op_log(doc_dir, "改选源文件", [
                "底稿位置：%s" % cells,
                "显示名称：%s" % shown_name,
                arch_line,
                "源文件：%s → %s" % (rf_store_path(old_src) or "（无）",
                                     rf_store_path(path)),
                "内容标记：%s → %s" % (rf_mask_hash(old_hash),
                                     rf_mask_hash(info["digest"])),
                "内容标记完整：%s → %s" % (old_hash, info["digest"]),
            ])
        win.destroy()
        self.log("[断链修复] %s\n新源文件：附件\\%s\n已同步 %d/%d 处同源链接\n源文件：%s\n留痕：%s" %
                 (shown_name, info["arch"], fixed, total, path, info["history"]))

    @rf_repair_busy_guard
    def _apply_force_repoint(self, fname, row, path, win):
        path = (path or "").strip()
        if not path or not os.path.exists(path):
            rf_notice(win, "请先选择磁盘上真实存在的文件。", kind="info")
            return
        scan_root = getattr(self, "_scan_folder", "")
        if not scan_root:
            rf_notice(win, "尚未选择底稿文件夹，无法更新归档操作记录。", kind="info")
            return
        doc_path = self._doc_path_for(fname)
        if not doc_path:
            rf_notice(win, "找不到对应底稿文件，无法重指。", kind="error")
            return
        tmp_path = doc_path + ".rf_tmp"
        if os.path.exists(tmp_path):
            self.log("[强制重指] 已接管上次未完成的临时文件：" + os.path.basename(tmp_path))
        if not self.ensure_docs_closed([doc_path], "强制重指"):
            return

        def apply_one(r):
            info = rf_ledger_force_repoint(scan_root, fname, r, path,
                                           doc_path=doc_path)
            status = "源文件已重指"
            r.update(ledger_verdict=status, status=status, state="archived",
                     hash=info["digest"], ledger_hash=info["digest"], ledger_path=path,
                     attach=info["arch"], final=info["arch"], found=info["arch"],
                     target="附件\\" + info["arch"], origin=path, custom="",
                     repaired=True, check=False)
            self._refresh_after_repair(r)
            return info

        flow = self._apply_same_source_flow(fname, row, path, win,
                                            "强制重指源文件", apply_one)
        if flow is None:
            return
        info, total, fixed, _old_name = flow
        self.log("[强制重指源文件] %s\n新源文件：附件\\%s\n已同步 %d/%d 处同源链接\n源文件：%s" %
                 (row["display"], info["arch"], fixed, total, path))
        win.destroy()

    def _refresh_after_repair(self, row):
        # 底稿已写入完成，这里只刷新界面；控件可能已销毁，忽略 TclError。
        tree = getattr(self, "summary_tree", None)
        if tree is not None and tree.winfo_exists():
            for iid, (fname, r) in getattr(self, "_summary_items", {}).items():
                if r is row:
                    try:
                        tree.item(iid,
                                  values=("%s · %s" % (fname, row["src"]), row["display"],
                                          self._summary_action(row), self._short_status(row)),
                                  tags=(row_tag(row),))
                    except tk.TclError:
                        pass
        try:
            self._update_stats()
        except tk.TclError:
            pass
        ptree = self.tree
        if ptree is not None and ptree.winfo_exists():
            for iid, st in self._row_state.items():
                if st["kind"] == "row" and st["row"] is row:
                    st["disabled"] = not rf_row_actionable(row)
                    st["checked"] = bool(row.get("check", False))
                    try:
                        ptree.item(iid,
                                   values=(_src_cell(row["src"]), _pick_cell(row["display"]),
                                           _pick_cell(row["attach"]), _pick_cell(row["custom"], False),
                                           row["final"], row["status"], self._display_target(row)),
                                   tags=(row_tag(row),))
                    except tk.TclError:
                        pass
            self._repaint_checks()
            try:
                self.update_checked()
            except tk.TclError:
                pass

    def _make_guide_icon(self):
        size, s = 48, 4
        img = Image.new("RGBA", (size * s, size * s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle([0, 0, size * s - 1, size * s - 1], radius=12 * s,
                            fill="#E4EBF5")
        w = 3 * s
        d.ellipse([8 * s, 17 * s, 28 * s, 34 * s], outline=self.ACCENT, width=w)
        d.ellipse([20 * s, 17 * s, 40 * s, 34 * s], outline=self.ACCENT, width=w)
        return ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS), master=self.root)

    # ---------- 日志 ----------
    def _build_log_panel(self):
        self.log_panel = tk.Frame(self.root, bg=self.BG)
        self.log_panel.pack(fill="x", side="bottom")
        self.log_header = tk.Frame(self.log_panel, bg=self.BG, cursor="hand2")
        self.log_header.pack(fill="x", side="top")
        tk.Frame(self.log_header, bg=self.LINE, height=1).pack(fill="x", side="top")
        self.log_arrow = tk.Label(self.log_header,
                                  text=("\u25be  处理日志" if self.log_visible else "\u25b8  处理日志"),
                                  bg=self.BG, fg=self.TXT_DIM, anchor="w", cursor="hand2")
        self.log_arrow.pack(side="left", padx=10, pady=3)
        for w in (self.log_header, self.log_arrow):
            w.bind("<Button-1>", lambda _e: self.toggle_log())
        self.log_body = tk.Frame(self.log_panel, bg=self.BG)
        self.log_text = scrolledtext.ScrolledText(self.log_body, height=4, state="disabled",
                                                  relief="flat", borderwidth=0,
                                                  bg=self.SURFACE, fg=self.TXT,
                                                  font=(self.FONT, 9))
        self.log_text.pack(fill="both", expand=True, padx=8, pady=(4, 6))
        if self.log_visible:
            self.log_body.pack(fill="x", side="top")

    def toggle_log(self):
        if self.log_visible:
            self.log_body.pack_forget()
        else:
            self.log_body.pack(fill="x", side="top")
        self.log_visible = not self.log_visible
        self.log_arrow.configure(
            text=("\u25be  处理日志" if self.log_visible else "\u25b8  处理日志"))

    def log(self, message):
        if not hasattr(self, "log_text"):
            self.log_notes.append(message)
            return
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    # ---------- 状态栏 ----------
    def _build_status_bar(self):
        bar = tk.Frame(self.root, bg=self.BG)
        bar.pack(fill="x", side="bottom")
        tk.Frame(bar, bg=self.LINE, height=1).pack(fill="x", side="top")
        self.status_label = tk.Label(bar, text="待扫描", bg=self.BG, fg=self.DANGER_FG,
                                     anchor="w")
        self.status_label.pack(side="left", padx=10, pady=3)
        self.progress_canvas = tk.Canvas(bar, width=self.BAR_W, height=self.BAR_H,
                                         bg=self.BG, highlightthickness=0, bd=0)
        self.progress_canvas.pack(side="right", padx=10, pady=3)
        self.stats_frame = tk.Frame(bar, bg=self.BG)
        self.stats_frame.pack(side="right", padx=(0, 8))
        self.stat_labels = {}
        for i, (key, label, fg) in enumerate((
                ("match", "匹配", self.INFO_FG), ("attach", "源文件", self.INFO_FG),
                ("broken", "断链", self.DANGER_FG), ("similar", "待校验", "#C2410C"),
                ("lan", "局域网", self.WARN_FG), ("done", "已归集", self.OK_FG))):
            if i:
                tk.Label(self.stats_frame, text="·", bg=self.BG, fg=self.TXT_DIM,
                         font=self._note_font()).pack(side="left", padx=3)
            lbl = tk.Label(self.stats_frame, text="%s —" % label, bg=self.BG, fg=fg,
                           font=self._note_font())
            lbl.pack(side="left")
            self.stat_labels[key] = (lbl, label)
        bl, _ = self.stat_labels["broken"]
        bl.configure(cursor="hand2")
        bl.bind("<Button-1>", lambda _e: self._open_from_summary(True))
        self._draw_progress(0.0)

    def _draw_progress(self, ratio):
        cv = getattr(self, "progress_canvas", None)
        if cv is None:
            return
        pad = 1
        w, h = self.BAR_W - pad * 2, self.BAR_H - pad * 2
        try:
            cv.delete("all")
            cv.create_rectangle(pad, pad, pad + w, pad + h,
                                outline=self.BAR_EDGE, fill=self.BAR_TROUGH)
            ratio = max(0.0, min(1.0, ratio or 0.0))
            if ratio > 0:
                cv.create_rectangle(pad + 1, pad + 1, pad + 1 + int((w - 2) * ratio),
                                    pad + h - 1, outline="", fill=self.BAR_FILL)
        except tk.TclError:
            pass

    def update_status(self):
        if not hasattr(self, "status_label"):
            return
        self._refresh_archive_link()
        has_folder = bool(self.folder_var.get().strip())
        if has_folder:
            self.status_label.configure(text="已就绪", fg=self.INFO_FG)
        elif getattr(self, "_has_result", False):
            self.status_label.configure(text="已扫描", fg=self.INFO_FG)
        else:
            self.status_label.configure(text="待扫描", fg=self.DANGER_FG)

    # ---------- 动作 ----------
    def select_folder(self):
        if not getattr(self, "_folder_tip_shown", False):
            self._folder_tip_shown = True
            rf_notice(self.root, "选择「财报底稿」文件夹前，请确认鼎信诺已按以下设置：\n\n"
                "1. 系统配置 → 会计报表和实质性底稿：项目默认底稿格式设为 xlsx。\n"
                "   若未提前设置，第2步保存格式选「Office2007以上」即可。\n"
                "2. 底稿归档：勾选「保留 Excel 自带公式」，保存格式选「Office2007以上」。\n"
                "3. 选择归档好的「财报底稿」文件夹。\n\n"
                "点「确定」后继续选择文件夹。", kind="info")
        while True:
            path = filedialog.askdirectory(title="选择底稿文件夹", mustexist=True)
            if not path:
                return
            if rf_is_broad_folder(path):
                rf_notice(self.root, rf_broad_folder_message(path), kind="warning")
                continue
            if rf_is_archive_root(path):
                rf_notice(self.root, rf_archive_root_message(path), kind="warning")
                continue
            self.apply_startup_folder(path)
            return

    def apply_startup_folder(self, path):
        """命令行参数指定目录时，复用手选后的初始化流程，跳过选目录弹窗。"""
        norm = os.path.normpath(path)
        if rf_is_broad_folder(norm):
            rf_notice(self.root, rf_broad_folder_message(norm), kind="warning")
            return False
        if rf_is_archive_root(norm):
            rf_notice(self.root, rf_archive_root_message(norm), kind="warning")
            return False
        self.folder_var.set(norm)
        self.guide_title.configure(text="已选择：" + self.folder_var.get(), fg=self.TXT)
        self.guide_note.configure(
            text="点击「▶ 扫描链接」，或下方按钮直接打开清单")
        self.log("底稿文件夹：" + self.folder_var.get())
        self._auto_roots = []  # 候选在每次扫描前重算
        self._refresh_extra_root_link()
        self.update_status()
        return True

    def _refresh_extra_root_link(self):
        link = getattr(self, "extra_root_link", None)
        if link is None:
            return
        folder = getattr(self, "_scan_folder", "") or self.folder_var.get().strip()
        roots = rf_extra_roots_load(folder) if folder else []
        self._extra_root = roots
        self.extra_root_var = roots[0] if roots else ""
        auto = [x for x in (getattr(self, "_auto_roots", []) or []) if os.path.isdir(x)]
        if auto:
            label = "本次候选 %d 处 · 仅本次使用" % len(auto)
            if self.extra_root_var:
                label += "（另有手工位置：" + os.path.basename(self.extra_root_var) + "）"
            link.configure(text=label)
        else:
            link.configure(text=(self.extra_root_var or "未指定 · 点击设置"))

    def _offer_work_folder_before_scan(self, folder):
        """选好底稿文件夹后、扫描前，推测工作文件夹供本次搜索（默认全勾、不写台账）。

        自动候选每次重算，只存 self._auto_roots 内存；手工位置仍走台账单独维护。
        """
        self._auto_roots = []
        if not folder:
            return
        try:
            paths = rf_peek_link_paths(folder, self.subdir_var.get())
        except Exception:
            paths = []
        candidates = rf_guess_work_folders(folder, paths)
        if not candidates:
            return
        if len(candidates) == 1:
            c = candidates[0]
            yes = messagebox.askyesno(
                APP_NAME,
                "从底稿链接中推测出一个疑似工作文件夹：\n\n" + c +
                "\n\n这只是推测路径，可能不是真正的附件目录。是否用于本次搜索？\n"
                "（仅本次使用，不会保存设置；若不是实际文件夹，选「否」后在\n"
                "主界面「补充位置」手工指定真正的文件夹。）",
                parent=self.root)
            chosen = [c] if yes else []
        else:
            chosen = self._choose_work_folder_dialog(candidates, multi=True)
            if chosen == "__cancel__":
                chosen = []
            elif chosen is None:  # 手工指定交给主界面入口
                chosen = []
        chosen = [x for x in (chosen or []) if isinstance(x, str)]
        self._auto_roots = chosen
        self.log("本次扫描的自动候选位置：%s（仅本次使用，不保存）" %
                 ("、".join(chosen) if chosen else "未选择"))

    def _pick_work_folder(self, folder, initial=""):
        """从台账推测工作文件夹并让用户确认；无候选或选「否」则手工指定。

        返回选中的绝对路径；用户取消返回 None。
        """
        candidates = rf_guess_work_folders(folder) if folder else []
        chosen = None
        if len(candidates) == 1:
            c = candidates[0]
            if messagebox.askyesno(
                    APP_NAME,
                    "从台账源文件路径中推测出一个疑似工作文件夹：\n\n" + c +
                    "\n\n这只是推测路径，可能不是真正的附件目录。是否设为补充搜索位置？\n"
                    "（若不对或不全，选「否」后手工指定实际存放附件的文件夹。）",
                    parent=self.root):
                chosen = c
        elif len(candidates) > 1:
            chosen = self._choose_work_folder_dialog(candidates, multi=False)
            if chosen == "__cancel__":
                return None
        if chosen is not None:
            return os.path.normpath(chosen)

        start = initial or (candidates[0] if candidates else folder)
        if not start or not os.path.isdir(start):
            start = os.path.expanduser("~")
        d = filedialog.askdirectory(
            title="选择当前项目工作文件夹（补充搜索位置，可选）", initialdir=start)
        return os.path.normpath(d) if d else None

    def _choose_work_folder_dialog(self, candidates, multi=True):
        """多个候选对话框。multi=True 默认全勾可多选（本次搜索用），返回列表；
        multi=False 单选（手工指定入口用），返回单个路径。
        点「手工指定」返回 None，取消返回 "__cancel__"。
        """
        dlg = tk.Toplevel(self.root)
        dlg.title(APP_NAME + " · 选择工作文件夹")
        dlg.configure(bg=self.BG)
        dlg.transient(self.root)
        dlg.resizable(False, False)
        box = tk.Frame(dlg, bg=self.SURFACE, highlightbackground="#D5D5D5",
                       highlightthickness=1)
        box.pack(fill="both", expand=True, padx=12, pady=12)
        tk.Label(box, text="从台账或底稿链接中推测出以下疑似工作文件夹：",
                 bg=self.SURFACE, fg=self.TXT, font=(self.FONT, 10, "bold"),
                 anchor="w").pack(fill="x", padx=12, pady=(10, 4))
        if multi:
            segments = [
                ("这些位置从底稿链接与台账的源路径推测，用于找回断链附件，", False),
                ("建议全勾", True),
                ("；\n不对或不全，点「手工指定」补充。\n只用于本次搜索，不保存；范围越大越慢。", False),
            ]
        else:
            segments = [
                ("这些位置从底稿链接与台账的源路径推测，用于找回断链附件，", False),
                ("建议保留", True),
                ("；\n不对或不全，点「手工指定」补充。", False),
            ]
        hint_box = tk.Text(box, height=3 if multi else 2, bg=self.SURFACE,
                           fg=self.TXT_DIM, font=self._note_font(), relief="flat",
                           bd=0, highlightthickness=0, wrap="word", padx=0, pady=0,
                           cursor="arrow")
        bold_font = self._note_font().copy()
        bold_font.configure(weight="bold")
        hint_box.tag_configure("strong", font=bold_font, foreground=self.TXT_DIM)
        for text, strong in segments:
            hint_box.insert("end", text, ("strong",) if strong else ())
        hint_box.configure(state="disabled")
        hint_box.pack(fill="x", padx=12)
        vvars = []
        if multi:
            for c in candidates:
                v = tk.BooleanVar(value=True)  # 默认全勾
                vvars.append((c, v))
                tk.Checkbutton(box, text=c, variable=v, bg=self.SURFACE,
                               fg=self.TXT, anchor="w", justify="left",
                               font=self._note_font(), selectcolor=self.SURFACE,
                               activebackground=self.SURFACE).pack(fill="x", padx=16, pady=2)
        else:
            pick = tk.StringVar(value=candidates[0])
            for c in candidates:
                tk.Radiobutton(box, text=c, variable=pick, value=c, bg=self.SURFACE,
                               fg=self.TXT, anchor="w", justify="left",
                               font=self._note_font(), selectcolor=self.SURFACE,
                               activebackground=self.SURFACE).pack(fill="x", padx=16, pady=2)
        result = {"value": None}
        bf = tk.Frame(box, bg=self.SURFACE)
        bf.pack(fill="x", padx=12, pady=(10, 12))

        def finish(v):
            result["value"] = v
            dlg.destroy()

        self._outline_btn(bf, "手工指定", lambda: finish(None)).pack(side="left")
        self._outline_btn(bf, "取消", lambda: finish("__cancel__")).pack(side="left", padx=6)
        def confirm():
            if multi:
                finish([c for c, v in vvars if v.get()])
            else:
                finish(pick.get())
        self._accent_btn(bf, "确定", confirm).pack(side="right")
        dlg.protocol("WM_DELETE_WINDOW", lambda: finish("__cancel__"))
        dlg.bind("<Escape>", lambda _e: finish("__cancel__"))
        dlg.update_idletasks()
        w, h = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 3
        dlg.geometry("%dx%d+%d+%d" % (w, h, x, y))
        dlg.grab_set()
        dlg.focus_force()
        self.root.wait_window(dlg)
        return result["value"]

    def pick_extra_root(self):
        """主界面「补充位置」入口。

        推测出的候选与扫描前一致：默认全勾、只用于本次搜索、不写台账；
        点「手工指定」才打开目录框，仍只留一个并写台账（替换旧的）。
        """
        folder = getattr(self, "_scan_folder", "") or self.folder_var.get().strip()
        initial = self.extra_root_var if getattr(self, "extra_root_var", "") else folder
        candidates = []
        if folder and os.path.isdir(folder):
            try:
                paths = rf_peek_link_paths(folder, self.subdir_var.get())
            except Exception:
                paths = []
            candidates = rf_guess_work_folders(folder, paths)
        if candidates:
            if len(candidates) == 1:
                c = candidates[0]
                yes = messagebox.askyesno(
                    APP_NAME,
                    "从台账或底稿链接中推测出一个疑似工作文件夹：\n\n" + c +
                    "\n\n这只是推测路径，可能不是真正的附件目录。是否用于本次搜索？\n"
                    "（仅本次使用，不会保存设置；若不是实际文件夹，选「否」后手工指定。）",
                    parent=self.root)
                if yes:
                    self._auto_roots = [c]
                    self._refresh_extra_root_link()
                    self.log("本次搜索的候选位置：" + c + "（仅本次使用，不保存）")
                    return
            else:
                chosen = self._choose_work_folder_dialog(candidates, multi=True)
                if chosen == "__cancel__":
                    return
                if chosen is not None:
                    chosen = [x for x in chosen if isinstance(x, str)]
                    self._auto_roots = chosen
                    self._refresh_extra_root_link()
                    self.log("本次搜索的候选位置：%s（仅本次使用，不保存）" %
                             ("、".join(chosen) if chosen else "未选择"))
                    return
            # 单候选选「否」或多候选点「手工指定」：继续走目录框
        start = initial if initial and os.path.isdir(initial) else folder
        if not start or not os.path.isdir(start):
            start = os.path.expanduser("~")
        d = filedialog.askdirectory(
            title="选择当前项目工作文件夹（补充搜索位置，可选）", initialdir=start)
        if not d:
            return
        d = os.path.normpath(d)
        if folder and not os.path.isdir(folder):
            folder = ""
        if folder:
            roots = rf_extra_roots_save(folder, [d])
        else:
            roots = [d] if not rf_is_broad_folder(d) else []
        if not roots:
            return
        self._extra_root = roots
        self.extra_root_var = d
        self._refresh_extra_root_link()
        self.log("补充搜索位置改为：" + d + "（手工指定，替换原位置）")

    def open_archive_dir(self):
        root = self.folder_var.get().strip()
        if not root or not os.path.isdir(root):
            rf_notice(self.root, "请先选择底稿文件夹。", kind="info")
            return
        path = os.path.join(root, ARCHIVE_DIR)
        try:
            os.makedirs(path, exist_ok=True)
            os.startfile(path)
        except Exception as exc:
            self.log("[归集目录] 打开失败：" + str(exc))
            rf_show_error(self.root, "打开归集目录", exc)

    def _refresh_archive_link(self):
        if not hasattr(self, "archive_link"):
            return
        root = self.folder_var.get().strip()
        path = os.path.join(root, ARCHIVE_DIR) if root else ""
        self.archive_link.configure(
            text=path or "请先选择底稿文件夹（归集目录固定为根目录下的「附件」）")
        self.archive_link._archive_path = path

    def open_folder(self):
        path = self.folder_var.get().strip()
        if not path or not os.path.isdir(path):
            rf_notice(self.root, "尚未选择有效的底稿文件夹。", kind="info")
            return
        os.startfile(path)

    def refresh_folder(self):
        path = self.folder_var.get().strip()
        if not path or not os.path.isdir(path):
            rf_notice(self.root, "请先选择有效的底稿文件夹。", kind="info")
            return
        self.log("已刷新：" + path)
        self.start_scan()
    def clear_folder(self):
        self.scan_files = []
        self._scan_data = None
        self._scan_folder = None
        self._has_result = False
        if not self.folder_var.get():
            return
        self.folder_var.set("")
        self.guide_title.configure(text="尚未选择底稿文件夹", fg=self.TXT_DIM)
        self.guide_note.configure(
            text="扫描会跳过 _history 与归集目录；局域网源文件不可访问时默认不勾选")
        self.log("已移除底稿文件夹")
        self._refresh_extra_root_link()
        self.update_status()
    def clear_all(self):
        self.clear_folder()
        self.log("已清空参数")

    # ---------- 扫描控制与进度 ----------
    def start_scan(self):
        folder = self.folder_var.get().strip()
        if not folder or not os.path.isdir(folder):
            rf_notice(self.root, "请先选择有效的底稿文件夹。", kind="info")
            return
        if getattr(self, "_scanning", False):
            return
        self._scanning = True
        self._scan_stopping = False
        self.log("底稿文件夹：" + folder)
        self._offer_work_folder_before_scan(folder)
        # 本次搜索根 = 自动候选（默认全勾，不写台账） + 台账手工那一个，去重
        auto = [x for x in (getattr(self, "_auto_roots", []) or []) if os.path.isdir(x)]
        manual = rf_extra_roots_load(folder)
        merged, seen = [], set()
        for p in auto + manual:
            k = os.path.normcase(os.path.abspath(p))
            if k not in seen:
                seen.add(k)
                merged.append(p)
        self._scan_extra_roots = merged
        cancel = threading.Event()
        _RF_SCAN.update({"cancel": cancel, "done": False, "data": None,
                         "changes": None, "error": "", "cancelled": False,
                         "folder": folder, "roots": list(merged),
                         "rerun": False, "recovered": 0, "similar": 0, "remaining": [],
                         "search_roots": list(merged)})
        _RF_SCAN_PROGRESS.update({"phase": "准备扫描", "done": 0, "total": 0,
                                  "detail": "正在读取底稿文件夹…", "target": "",
                                  "reason": "", "indeterminate": False})
        self._open_scan_progress()
        scan_sub = self.subdir_var.get()

        def worker():
            try:
                data = rf_scan_folder(folder, scan_sub)
                _RF_SCAN["data"] = data
                if cancel.is_set():
                    raise RFScanCancelled()
                # D 规则：先找回一轮（候选 + 默认位置），再统计缺口
                rf_scan_tick(phase="在候选位置找回断链源文件", indeterminate=True,
                             reason="只查找，不改动任何文件")
                recovered, similar, remaining = rf_recover_broken_rows(
                    folder, data, extra_roots=_RF_SCAN.get("roots"))
                if cancel.is_set():
                    raise RFScanCancelled()
                _RF_SCAN["recovered"] = recovered
                _RF_SCAN["similar"] = similar
                _RF_SCAN["remaining"] = [(fn, {"cell": r.get("cell") or "",
                                                "attach": r.get("attach") or ""})
                                         for fn, r in remaining]
                # 保留行对象引用供「手工指定后再搜一轮」使用
                _RF_SCAN["remaining_rows"] = list(remaining)
                _RF_SCAN["search_index"] = rf_recovery_index(
                    folder, _RF_SCAN.get("roots"))
                _ledger, changes = rf_ledger_check(folder,
                                                   extra_roots=_RF_SCAN.get("roots"))
                _RF_SCAN["changes"] = changes
            except RFScanCancelled:
                _RF_SCAN["cancelled"] = True
            except Exception as exc:
                _RF_SCAN["error"] = str(exc)
            finally:
                _RF_SCAN["done"] = True

        start_bg(worker)
        self.root.after(80, self._poll_scan_progress)

    def _open_scan_progress(self):
        """进度窗：显示阶段/当前文件，可随时停止；停止只中断本次检测。"""
        win = tk.Toplevel(self.root)
        win.title(APP_NAME + " · 正在扫描")
        win.configure(bg=self.BG)
        win.transient(self.root)
        win.resizable(False, False)
        box = tk.Frame(win, bg=self.SURFACE, highlightbackground="#D5D5D5",
                       highlightthickness=1)
        box.pack(fill="both", expand=True, padx=12, pady=12)
        self._scan_phase_var = tk.StringVar(value="准备扫描")
        self._scan_target_var = tk.StringVar(value="")
        self._scan_reason_var = tk.StringVar(value="")
        self._scan_detail_var = tk.StringVar(value="正在读取底稿文件夹…")
        tk.Label(box, textvariable=self._scan_phase_var, bg=self.SURFACE, fg=self.TXT,
                 font=(self.FONT, 12, "bold"), anchor="w").pack(fill="x", padx=16, pady=(14, 6))
        tk.Label(box, textvariable=self._scan_target_var, bg=self.SURFACE, fg=self.TXT,
                 font=self._note_font(), anchor="w", justify="left", wraplength=628).pack(fill="x", padx=16)
        tk.Label(box, textvariable=self._scan_reason_var, bg=self.SURFACE, fg=self.TXT_DIM,
                 font=self._note_font(), anchor="w", justify="left", wraplength=628).pack(fill="x", padx=16, pady=(4, 0))
        tk.Label(box, textvariable=self._scan_detail_var, bg=self.SURFACE, fg=self.TXT_DIM,
                 font=self._note_font(), anchor="w", justify="left", wraplength=628).pack(fill="x", padx=16, pady=(4, 0))
        rf = tk.Frame(box, bg=self.SURFACE)
        rf.pack(fill="x", padx=16, pady=(8, 0))
        tk.Label(rf, text="补充搜索位置", bg=self.SURFACE, fg=self.TXT,
                 font=(self.FONT, 10, "bold"), anchor="w").pack(fill="x")
        tk.Label(rf, text="源文件被移动、或改名后内容未变时，在这个范围内找回；范围越宽耗时越长。内容改了找不到，需手动重指。",
                 bg=self.SURFACE, fg=self.TXT_DIM, font=self._note_font(),
                 anchor="w", justify="left", wraplength=628).pack(fill="x", pady=(2, 0))
        rr = tk.Frame(rf, bg=self.SURFACE)
        rr.pack(fill="x", pady=(4, 0))
        self._scan_root_var = tk.StringVar(value="（未指定 · 在主界面设置项目工作文件夹）")
        tk.Label(rr, textvariable=self._scan_root_var, bg=self.SURFACE, fg=self.TXT,
                 font=self._note_font(), anchor="w", justify="left",
                 wraplength=520).pack(side="left", fill="x", expand=True)
        self._outline_btn(rr, "更改", self._change_scan_root).pack(side="right", padx=(6, 0))
        self._refresh_scan_root()
        self._scan_bar = ttk.Progressbar(box, mode="determinate", maximum=100, value=0)
        self._scan_bar.pack(fill="x", padx=16, pady=(12, 4))
        self._scan_pct_var = tk.StringVar(value="0%")
        tk.Label(box, textvariable=self._scan_pct_var, bg=self.SURFACE, fg=self.TXT_DIM,
                 font=self._note_font(), anchor="e").pack(fill="x", padx=16)
        tk.Label(box, text="这一步只读：不改动附件、不写台账；可随时点「停止检测」退出。",
                 bg=self.SURFACE, fg=self.TXT_DIM, font=self._note_font(),
                 anchor="w", justify="left", wraplength=628).pack(fill="x", padx=16, pady=(6, 2))
        tk.Frame(box, bg=self.LINE, height=1).pack(fill="x", padx=16, pady=(6, 6))
        stop = self._outline_btn(box, "停止检测", self._stop_scan)
        stop.pack(side="right", padx=16, pady=(0, 12))
        self._scan_stop_btn = stop
        win.protocol("WM_DELETE_WINDOW", self._stop_scan)
        win.update_idletasks()
        px = self.root.winfo_rootx() + self.root.winfo_width() // 2
        py = self.root.winfo_rooty() + self.root.winfo_height() // 2
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = min(680, sw - 24), min(470, sh - 24)
        x = max(0, min(px - w // 2, sw - w))
        y = max(0, min(py - h // 2, sh - h))
        win.geometry("%dx%d+%d+%d" % (w, h, x, y))
        win.grab_set()
        win.lift()
        win.focus_force()
        self._scan_progress_win = win
        self._scan_bar_mode = "det"

    def _refresh_scan_root(self):
        var = getattr(self, "_scan_root_var", None)
        if var is None:
            return
        roots = getattr(self, "_scan_extra_roots", []) or []
        var.set(roots[0] if roots else "（未指定 · 点「更改」或在主界面设置项目工作文件夹）")

    def _change_scan_root(self):
        folder = getattr(self, "_scan_folder", "") or os.path.expanduser("~")
        initial = (getattr(self, "_scan_extra_roots", []) or [folder])[0]
        if not os.path.isdir(initial):
            initial = folder
        d = self._pick_work_folder(folder, initial)
        if not d:
            return
        roots = [d]
        self._scan_extra_roots = roots
        if _RF_SCAN.get("folder"):
            rf_extra_roots_save(_RF_SCAN["folder"], roots)
        _RF_SCAN["roots"] = list(roots)
        self._refresh_scan_root()
        self.log("补充搜索位置改为：" + d + "（仅移动/改名且内容未变；范围越宽耗时越长）")

    def _maybe_rerun_with_extra_roots(self):
        if _RF_SCAN.get("rerun"):
            return False
        folder = _RF_SCAN.get("folder", "")
        used = {os.path.normcase(r) for r in (_RF_SCAN.get("roots") or [])}
        added = [r for r in (getattr(self, "_scan_extra_roots", []) or [])
                 if os.path.normcase(r) not in used]
        if not added:
            return False
        if not any(ch.get("kind") == "missing" for ch in (_RF_SCAN.get("changes") or [])):
            return False
        roots = list(_RF_SCAN.get("roots") or []) + added
        _RF_SCAN.update({"rerun": True, "roots": roots, "done": False})
        _RF_SCAN_PROGRESS.update({"phase": "正在用新增位置重找…", "done": 0, "total": 0,
                                  "detail": "只找移动或改名但内容未变的源文件；内容改了请手动重指。",
                                  "target": "", "reason": "", "indeterminate": True})

        def rerun():
            try:
                _ledger, ch = rf_ledger_check(folder, extra_roots=roots)
                _RF_SCAN["changes"] = ch
            except RFScanCancelled:
                _RF_SCAN["cancelled"] = True
            except Exception as exc:
                _RF_SCAN["error"] = str(exc)
            finally:
                _RF_SCAN["done"] = True

        start_bg(rerun)
        self.root.after(80, self._poll_scan_progress)
        return True

    def _stop_scan(self):
        if getattr(self, "_scan_stopping", False):
            return
        self._scan_stopping = True
        cancel = _RF_SCAN.get("cancel")
        if cancel is not None:
            cancel.set()
        # 老格式 COM 可能正卡在模态框：立刻让看门狗强杀本次进程，不必等 20 秒
        aborted = _RF_LEGACY_STATE.get("abort")
        if aborted is not None:
            aborted.set()
        # 扫描可能刚好在点击瞬间结束并销毁进度窗；控件已失效时只记录请求即可。
        try:
            btn = getattr(self, "_scan_stop_btn", None)
            if btn is not None and getattr(btn, "_br_enabled", False):
                btn._br_enabled = False
                btn._br_repaint()
            self._scan_phase_var.set("正在停止…")
            self._scan_detail_var.set("已请求停止，正在退出当前查找。")
        except tk.TclError:
            pass
        self.log("已请求停止扫描：本次不改动附件。")

    def _poll_scan_progress(self):
        p = _RF_SCAN_PROGRESS
        phase = p.get("phase") or "正在扫描"
        done, total = p.get("done", 0), p.get("total", 0)
        self._scan_phase_var.set(phase + ("（%d/%d）" % (done, total) if total else ""))
        target = p.get("target") or ""
        reason = p.get("reason") or ""
        detail = p.get("detail") or ""
        self._scan_target_var.set(("正在找：" + target) if target else "")
        self._scan_reason_var.set(("原因：" + reason) if reason else "")
        self._scan_detail_var.set(detail if not detail or phase == "正在停止…"
                                  else ("正在检查：" + detail))
        if p.get("indeterminate"):
            if self._scan_bar_mode != "ind":
                self._scan_bar.configure(mode="indeterminate")
                self._scan_bar.start(12)
                self._scan_bar_mode = "ind"
            self._scan_pct_var.set("查找中…")
        else:
            if self._scan_bar_mode != "det":
                self._scan_bar.stop()
                self._scan_bar.configure(mode="determinate")
                self._scan_bar_mode = "det"
            pct = 0
            if total:
                ratio = min(1.0, done / float(total))
                pct = int(ratio * 40) if phase == "解析底稿" else int(40 + ratio * 60)
            self._scan_bar["value"] = pct
            self._scan_pct_var.set("%d%%" % pct)
        if not _RF_SCAN.get("done"):
            self.root.after(80, self._poll_scan_progress)
            return
        if self._maybe_rerun_with_extra_roots():
            return
        self._finish_scan()

    def _ask_missing_source_supplement(self, lines, similar=0):
        """自绘缺口弹窗：数字高亮 + 逐条清单 + 跳过/手工指定，返回是否手工指定。"""
        win = tk.Toplevel(self.root)
        win.title(APP_NAME + " · 补充搜索位置")
        win.configure(bg=self.BG)
        win.transient(self.root)
        win.resizable(False, False)
        box = tk.Frame(win, bg=self.SURFACE, highlightbackground=self.LINE,
                       highlightthickness=1)
        box.pack(fill="both", expand=True, padx=12, pady=12)
        pad = {"padx": 16, "fill": "x"}

        tk.Label(box, text="补充搜索位置", bg=self.SURFACE, fg=self.TXT,
                 font=(self.FONT, 12, "bold"), anchor="w").pack(**pad, pady=(14, 8))
        intro = tk.Frame(box, bg=self.SURFACE)
        intro.pack(**pad)
        tk.Label(intro, text="已在默认位置和候选位置中找回能找到的源文件。仍有 ",
                 bg=self.SURFACE, fg=self.TXT, font=self._note_font(),
                 anchor="w").pack(side="left")
        n = tk.Label(intro, text=str(len(lines)), bg="#FBE9CC", fg=self.WARN_FG,
                     font=(self.FONT, 11, "bold"), padx=6, pady=1)
        n.pack(side="left")
        tk.Label(intro, text=" 处链接没有找到对应源文件：", bg=self.SURFACE, fg=self.TXT,
                 font=self._note_font(), anchor="w").pack(side="left")
        if similar:
            tk.Label(box, text="另有 %d 处已找到名称相近文件，已标待校验，不在下方重复列出。"
                     % similar, bg=self.SURFACE, fg=self.TXT_DIM,
                     font=self._note_font(), anchor="w").pack(**pad, pady=(6, 0))

        lst = tk.Frame(box, bg="#F1F5F9", highlightbackground=self.LINE,
                       highlightthickness=1)
        lst.pack(**pad, pady=(10, 6))
        for s in lines[:12]:
            tk.Label(lst, text="· " + s, bg="#F1F5F9", fg=self.TXT,
                     font=self._note_font(), anchor="w", justify="left").pack(
                         fill="x", padx=10, pady=2)
        if len(lines) > 12:
            tk.Label(lst, text="· 等 %d 处" % len(lines), bg="#F1F5F9", fg=self.TXT_DIM,
                     font=self._note_font(), anchor="w").pack(fill="x", padx=10, pady=2)

        tk.Label(box, text="是否手工指定一个工作文件夹，再搜索一次？", bg=self.SURFACE,
                 fg=self.TXT, font=self._note_font(), anchor="w").pack(**pad, pady=(6, 6))
        bf = tk.Frame(box, bg=self.SURFACE)
        bf.pack(**pad, pady=(4, 6))
        result = {"value": False}

        def finish(v):
            result["value"] = bool(v)
            win.destroy()

        self._outline_btn(bf, "跳过", lambda: finish(False)).pack(side="left")
        self._accent_btn(bf, "手工指定", lambda: finish(True)).pack(side="right")
        tk.Label(box, text="跳过后这些行保持断链状态，可回主界面双击该行修复。",
                 bg=self.SURFACE, fg=self.TXT_DIM, font=self._note_font(),
                 anchor="w", justify="left").pack(**pad, pady=(6, 12))

        win.update_idletasks()
        px = self.root.winfo_rootx() + self.root.winfo_width() // 2
        py = self.root.winfo_rooty() + self.root.winfo_height() // 2
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = win.winfo_reqwidth(), win.winfo_reqheight()
        x = max(0, min(px - w // 2, sw - w))
        y = max(0, min(py - h // 2, sh - h))
        win.geometry("+%d+%d" % (x, y))
        win.grab_set()
        win.lift()
        win.focus_force()
        self.root.wait_window(win)
        return result["value"]

    def _offer_missing_source_supplement(self, state):
        """扫描后若有断链缺口：逐条列出并询问是否手工指定再搜一轮。

        跳过则保持断链状态，不自动改任何东西。手工指定只留一个（替换旧的），
        指定后用新位置对剩余断链行再找回一轮。
        """
        remaining_rows = state.get("remaining_rows") or []
        recovered = state.get("recovered") or 0
        similar = state.get("similar") or 0
        if recovered:
            self.log("本次在候选/默认位置找回断链源文件 %d 条（只做标记，未改盘）。" % recovered)
        if similar:
            self.log("候选位置发现 %d 条名称相近文件，仅标待校验、未自动改写；请在主界面核对后自行修复。" % similar)
        if not remaining_rows:
            if similar:
                self.log("这些相近待校验行已列入处理结果，不再要求补充搜索位置。")
            return

        folder = state.get("folder", "")
        lines = ["%s · %s → %s" % (fn, r.get("cell") or "（未知单元格）",
                                  r.get("attach") or "（未知文件）")
                 for fn, r in remaining_rows]
        answer = self._ask_missing_source_supplement(lines, similar=similar)
        if not answer:
            self.log("已跳过补充搜索：%d 处断链行保持断链状态。" % len(remaining_rows))
            return

        start = folder if folder and os.path.isdir(folder) else os.path.expanduser("~")
        d = filedialog.askdirectory(title="手工指定工作文件夹（补充搜索位置）",
                                    initialdir=start)
        if not d:
            return
        d = os.path.normpath(d)
        if rf_is_broad_folder(d):
            rf_notice(self.root, rf_broad_folder_message(d), kind="info")
            return
        roots = rf_extra_roots_save(folder, [d])  # 手工只留一个，替换旧的
        self._extra_root = roots
        self.extra_root_var = d
        self._refresh_extra_root_link()
        self.log("补充搜索位置改为：" + d + "（替换原手工位置）")

        # 只用新位置增量并入扫描时的索引，放后台线程并显示进度，避免界面无响应
        self._run_supplement_search(state, remaining_rows, d)

    def _open_supp_progress(self, root):
        """补充搜索进度窗：只显示进度，不提供停止（后台只读且很快）。"""
        win = tk.Toplevel(self.root)
        win.title(APP_NAME + " · 正在补充搜索")
        win.configure(bg=self.BG)
        win.transient(self.root)
        win.resizable(False, False)
        box = tk.Frame(win, bg=self.SURFACE, highlightbackground="#D5D5D5",
                       highlightthickness=1)
        box.pack(fill="both", expand=True, padx=12, pady=12)
        tk.Label(box, text="正在用新指定的位置查找断链源文件…", bg=self.SURFACE,
                 fg=self.TXT, font=(self.FONT, 12, "bold"), anchor="w").pack(
                     fill="x", padx=16, pady=(14, 6))
        tk.Label(box, text=root, bg=self.SURFACE, fg=self.TXT,
                 font=self._note_font(), anchor="w", justify="left",
                 wraplength=580).pack(fill="x", padx=16)
        self._supp_detail_var = tk.StringVar(value="准备查找…")
        tk.Label(box, textvariable=self._supp_detail_var, bg=self.SURFACE,
                 fg=self.TXT_DIM, font=self._note_font(), anchor="w",
                 justify="left", wraplength=580).pack(fill="x", padx=16, pady=(4, 0))
        self._supp_bar = ttk.Progressbar(box, mode="indeterminate", maximum=100)
        self._supp_bar.pack(fill="x", padx=16, pady=(12, 4))
        self._supp_bar.start(12)
        tk.Label(box, text="这一步只读：不改动附件、不写台账。", bg=self.SURFACE,
                 fg=self.TXT_DIM, font=self._note_font(), anchor="w",
                 justify="left").pack(fill="x", padx=16, pady=(6, 2))
        win.update_idletasks()
        px = self.root.winfo_rootx() + self.root.winfo_width() // 2
        py = self.root.winfo_rooty() + self.root.winfo_height() // 2
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = min(620, sw - 24), min(180, sh - 24)
        x = max(0, min(px - w // 2, sw - w))
        y = max(0, min(py - h // 2, sh - h))
        win.geometry("%dx%d+%d+%d" % (w, h, x, y))
        win.grab_set()
        win.lift()
        win.focus_force()
        self._supp_progress_win = win

    def _poll_supp_progress(self):
        p = _RF_SUPP_PROGRESS
        try:
            if getattr(self, "_supp_detail_var", None) is not None:
                self._supp_detail_var.set(p.get("msg") or "正在查找…")
        except tk.TclError:
            pass
        if not p.get("done"):
            self.root.after(80, self._poll_supp_progress)
            return
        try:
            self._supp_bar.stop()
            self._supp_progress_win.destroy()
        except (tk.TclError, AttributeError):
            pass
        self._supp_progress_win = None
        if p.get("error"):
            self.log("补充搜索失败：" + p["error"])
            rf_show_error(self.root, "补充搜索", p["error"])
            return
        hit = p.get("hit", 0)
        self.log("补充搜索后再找回 %d 条；其余保持断链。" % hit)
        self.show_summary()
        self.open_preview()

    def _run_supplement_search(self, state, remaining_rows, new_root):
        """后台增量搜索：只遍历新指定目录并入已有索引，不重建默认大盘。"""
        folder = state.get("folder", "")
        base = state.get("search_index")
        known = state.get("search_roots") or []
        _RF_SUPP_PROGRESS.update({"done": False, "msg": "准备查找…", "files": 0,
                                  "hit": 0, "error": ""})
        self._open_supp_progress(new_root)

        def tick(n):
            _RF_SUPP_PROGRESS["msg"] = "已查看 %d 个文件…" % n
            _RF_SUPP_PROGRESS["files"] = n

        def work():
            try:
                search, scanned = rf_extend_recovery_index(
                    base, folder, [new_root], known_roots=known, progress=tick)
                hit = 0
                similar = 0
                for _fn, row in remaining_rows:
                    result = rf_try_recover_row(folder, row, search)
                    if result == "renamed":
                        hit += 1
                    elif result == "similar":
                        similar += 1
                _RF_SUPP_PROGRESS["hit"] = hit
                _RF_SUPP_PROGRESS["msg"] = ("已查看 %d 个文件，找回 %d 条；相近待校验 %d 条。"
                                            % (scanned, hit, similar))
            except Exception as exc:
                _RF_SUPP_PROGRESS["error"] = str(exc)
            finally:
                _RF_SUPP_PROGRESS["done"] = True

        start_bg(work)
        self.root.after(80, self._poll_supp_progress)

    def _finish_scan(self):
        state = dict(_RF_SCAN)
        win = getattr(self, "_scan_progress_win", None)
        if win is not None:
            try:
                win.grab_release()
            except tk.TclError:
                pass
            win.destroy()
            self._scan_progress_win = None
        _RF_SCAN.update({"cancel": None, "done": False, "data": None,
                         "changes": None, "error": "", "cancelled": False, "folder": "",
                         "roots": [], "rerun": False, "recovered": 0, "similar": 0, "remaining": [],
                         "remaining_rows": [], "search_index": None, "search_roots": []})
        _RF_SCAN_PROGRESS.update({"phase": "", "done": 0, "total": 0, "detail": "",
                                  "target": "", "reason": "", "indeterminate": False})
        self._scanning = False
        self._scan_stopping = False
        folder = state.get("folder", "")
        if state.get("error"):
            self.log("扫描失败：" + state["error"])
            rf_show_error(self.root, "扫描", state["error"])
            return
        data = state.get("data")
        if data is None:
            self.log("已停止检测：本次只做了查找，没有改动附件和底稿。如需重新检测，请再次点击「扫描链接」。")
            return
        self.scan_files = [(f["file"], f["rows"]) for f in data]
        self._scan_data = data
        self._scan_folder = folder
        nfiles = len(data)
        nlinks = sum(len(f["rows"]) for f in data)
        _counts = {}
        for _f in data:
            for _r in _f["rows"]:
                _s = _r.get("state", "")
                _counts[_s] = _counts.get(_s, 0) + 1
        _ready = _counts.get("ok", 0) + _counts.get("lan", 0) + _counts.get("folder", 0)
        _broken = _counts.get("broken", 0) + _counts.get("renamed", 0)
        _keep = _counts.get("archived", 0)
        self.log("扫描完成：%d 份底稿，共 %d 条链接。可归集 %d · 断链 %d · 已归档 %d。" %
                 (nfiles, nlinks, _ready, _broken, _keep))
        if not nlinks:
            self.log("未发现可识别的本地链接。")
        if state.get("cancelled"):
            self.log("已停止源文件检测（未改动附件）：本次未比对外部源文件，可自行强制重指或忽略。")
        else:
            self._report_ledger_changes(folder, "扫描", changes=state.get("changes"))
        legacy_files = sorted({f["file"] for f in data
                               if any(r.get("state") == "legacy" for r in f["rows"])})
        if legacy_files:
            self.log("老格式底稿 %d 份，仅列出链接供查看，不归集、不改动原件。" % len(legacy_files))
            rf_notice(self.root, "检测到 %d 份老格式底稿（.xls/.xlsb/.doc）：\n%s\n\n"
                "这些底稿的链接已列出供查看，本次不归集、不改动原件。\n\n"
                "请回到鼎信诺重新导出底稿，再扫描一次：\n"
                "1. 系统配置 → 会计报表和实质性底稿：项目默认底稿格式设为 xlsx。\n"
                "   若未提前设置，第2步保存格式选「Office2007以上」即可。\n"
                "2. 底稿归档：勾选「保留 Excel 自带公式」，保存格式选「Office2007以上」。\n"
                "3. 用新导出的底稿替换旧文件后，重新扫描。\n\n"
                "点「确定」继续查看结果；老格式底稿保持跳过，不处理。"
                % (len(legacy_files), "\n".join("  · " + n for n in legacy_files[:8]) +
                   ("\n  · 等 %d 份" % len(legacy_files) if len(legacy_files) > 8 else "")), kind="info")
        # 断链缺口弹窗（逐条列出底稿·单元格→文件名，跳过/手工指定）
        self._offer_missing_source_supplement(state)
        self._has_result = True
        self.update_status()
        self.show_summary()
        self.open_preview()

    def _report_ledger_changes(self, folder, when, changes=None):
        # 扫描阶段只读检测，不写盘：真正同步放到用户点「归集勾选」之后
        if changes is None:
            try:
                _ledger, changes = rf_ledger_check(folder,
                                                   extra_roots=rf_extra_roots_load(folder))
            except Exception as exc:
                self.log("外部源文件检测失败：" + str(exc))
                return
        # 把台账比对结论写回清单行；源文件有变动的行开放勾选，供归集时同步
        marked = 0
        pending = 0
        for _fname, rows in self.scan_files:
            for row in rows:
                if row.get("state") != "archived":
                    continue
                verdict = rf_ledger_row_status(folder, row, changes)
                if verdict:
                    row["status"] = verdict[0]
                    row["ledger_verdict"] = verdict[0]
                    row["check"] = bool(verdict[2])
                    if verdict[2]:
                        pending += 1
                    marked += 1
        counts = {}
        for ch in changes:
            counts[ch["kind"]] = counts.get(ch["kind"], 0) + 1
        if marked:
            self.log("清单状态：%d 条已归集链接已标注外部源文件比对结果。" % marked)
        if not changes:
            self.log("外部源文件检测：%s未发现源文件变更。" % (when + "时"))
            return
        parts = []
        for kind, label in (("replaced", "内容已更新"), ("renamed", "源文件已改名"),
                            ("moved", "源文件已移动"), ("missing", "源文件已删除")):
            if counts.get(kind):
                parts.append("· %s %d 项" % (label, counts[kind]))
        suffix = ("以上变化仅做标记，未自动修改附件。" + "\n" +
                  "如需同步，请在清单中勾选后点击「归集勾选」。") if pending else \
                 "以上变化仅做标记，未自动修改附件。"
        self.log("外部源文件检测：" + when + "时，共 %d 项变化。\n%s\n%s" %
                 (sum(counts.values()), "\n".join(parts), suffix))

    # ---------- 设置 / 归档人 / 归档历史 ----------
    def on_settings(self):
        rf_notice(self.root, "设置面板将在后续版本接入。", kind="info")

    def on_archivist(self):
        """设置归档人真实姓名；留空恢复为未指定，按钮回到「归档人」。"""
        old = rf_archivist_name()
        value = simpledialog.askstring(
            APP_NAME,
            "归档人真实姓名（可选；留空则不指定）\n\n"
            "指定后日志写「姓名（电脑用户名）」，所有底稿项目共用。",
            initialvalue=old, parent=self.root)
        if value is None:
            return
        try:
            name = rf_archivist_save(value)
        except OSError as exc:
            rf_show_error(self.root, "保存归档人", exc)
            return
        self.archivist_btn._br_text = name or "归档人"
        self.archivist_btn._br_repaint()
        self.log("归档人：" + (name or "未指定（日志写电脑用户名）"))

    def prompt_archivist(self):
        """启动时若未指定归档人，建议填写一次；跳过则下次启动再问。"""
        if rf_archivist_name():
            return
        value = simpledialog.askstring(
            APP_NAME,
            "建议填写归档人真实姓名，便于日后追溯是谁操作的。\n\n"
            "可留空或取消跳过；不指定时日志写电脑用户名，\n"
            "之后也可以点工具条「归档人」随时指定。",
            parent=self.root)
        if not value or not value.strip():
            self.log("归档人未指定，本次日志写电脑用户名；可点工具条「归档人」指定。")
            return
        try:
            name = rf_archivist_save(value)
        except OSError as exc:
            self.log("[归档人] 保存失败：" + str(exc))
            return
        self.archivist_btn._br_text = name
        self.archivist_btn._br_repaint()
        self.log("归档人：" + name + "（日志将写「" + rf_operator_label() + "」）")

    def open_history(self):
        """只读查看当前底稿归档的人话操作记录与源文件更替过程。"""
        folder = (self.folder_var.get() or "").strip()
        history_dir = rf_ledger_dir(folder) if folder else ""
        oplog = os.path.join(history_dir, OPLOG_FILE) if history_dir else ""
        if not oplog or not os.path.exists(oplog):
            rf_notice(self.root, "当前底稿还没有归档操作记录。\n请先选择底稿文件夹，并完成一次归集或修复。", kind="info")
            return
        try:
            with open(oplog, encoding="utf-8") as f:
                text = f.read()
        except OSError as exc:
            rf_show_error(self.root, "读取操作记录", exc)
            return

        win = tk.Toplevel(self.root)
        win.title("归档历史 — " + os.path.basename(folder))
        win.configure(bg=self.BG)
        # 独立窗口：保留最大化按钮，便于把归档历史放大到全屏查看。
        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True, padx=8, pady=8)

        def add_tab(title, content, colored=False):
            page = tk.Frame(nb, bg=self.SURFACE)
            view = scrolledtext.ScrolledText(
                page, wrap="none", relief="flat", borderwidth=0,
                bg=self.SURFACE, fg=self.TXT, font=(self.FONT, 9),
                padx=10, pady=8)
            view.pack(fill="both", expand=True)
            if colored:
                view.tag_configure("stamp", foreground=self.INFO_FG,
                                   font=(self.FONT, 9, "bold"))
                view.tag_configure("changed", foreground=self.WARN_FG,
                                   font=(self.FONT, 9, "bold"))
                for line in content.splitlines():
                    s = line.strip()
                    if s.startswith("改的是："):
                        continue
                    if re.match(r"^\d{4}-\d{2}-\d{2} ", s):
                        view.insert("end", line + "\n", "stamp")
                    elif "→" in s:
                        view.insert("end", line + "\n", "changed")
                    else:
                        view.insert("end", line + "\n")
            else:
                view.insert("1.0", content)
            view.configure(state="disabled")
            nb.add(page, text=title)

        add_tab("操作记录", rf_history_digest(text))
        add_tab("原始记录", rf_history_raw(text) if text.strip() else "（空）", colored=True)

        def add_verify_tab():
            page = tk.Frame(nb, bg=self.SURFACE)
            nb.add(page, text="hash核验")

            bar = tk.Frame(page, bg=self.SURFACE)
            bar.pack(fill="x", padx=8, pady=(8, 4))
            self._label(bar, "流水记录哈希 vs 附件夹实际哈希；不一致即文件被改动。").pack(side="left")
            state_var = tk.StringVar(value="核对中…")
            tk.Label(bar, textvariable=state_var, bg=self.SURFACE, fg=self.INFO_FG,
                     font=(self.FONT, 9)).pack(side="right")

            box = tk.Frame(page, bg=self.SURFACE)
            box.pack(fill="both", expand=True, padx=8, pady=(0, 4))
            cols = ("arch", "status", "ver", "recorded", "actual", "at", "cell")
            tree = ttk.Treeview(box, columns=cols, show="headings", selectmode="browse",
                                style="LC.Small.Treeview")
            for key, title, width in (("arch", "附件名", 180), ("status", "结果", 72),
                                      ("ver", "版本", 48), ("recorded", "记录哈希", 148),
                                      ("actual", "实际哈希", 148), ("at", "登记时间", 132),
                                      ("cell", "底稿位置", 180)):
                tree.heading(key, text=title)
                tree.column(key, width=width, anchor="w", stretch=(key in ("arch", "cell")))
            vsb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
            hsb = ttk.Scrollbar(box, orient="horizontal", command=tree.xview)
            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
            tree.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")
            box.rowconfigure(0, weight=1)
            box.columnconfigure(0, weight=1)
            for tag, color in (("bad", self.DANGER_FG), ("missing", self.WARN_FG),
                               ("ok", self.OK_FG), ("none", self.TXT_DIM)):
                tree.tag_configure(tag, foreground=color)

            detail = scrolledtext.ScrolledText(
                page, wrap="word", height=7, relief="flat", borderwidth=0,
                bg=self.SURFACE, fg=self.TXT, font=(self.FONT, 9), padx=8, pady=5)
            detail.pack(fill="x", padx=8, pady=(0, 4))
            detail.configure(state="disabled")

            foot = tk.Frame(page, bg=self.SURFACE)
            foot.pack(fill="x", padx=8, pady=(0, 8))
            rows_by_id = {}
            current_rows = []

            def show_detail(_e=None):
                sel = tree.selection()
                detail.configure(state="normal")
                detail.delete("1.0", "end")
                row = rows_by_id.get(sel[0]) if sel else None
                if row:
                    parts = [
                        "附件：%s" % row["arch"],
                        "核验结果：%s" % row["status"],
                    ]
                    advice = rf_verify_advice(row["status"])
                    if advice:
                        parts.append(advice)
                    parts.extend([
                        "归档版本：%s" % (("v%s" % row["ver"]) if row["ver"] not in ("", None) else "未记录"),
                        "记录哈希（流水 new）：%s" % (row["recorded"] or "（空）"),
                        "实际哈希（附件文件）：%s" % (row["actual"] or "（空）"),
                        "文件路径：%s" % (row["path"] or "（附件夹未找到）"),
                        "流水时间：%s" % row["at"].replace("T", " "),
                        "底稿位置：%s" % (row["cell"] or "（未记录）"),
                        "源文件：%s" % (row["src"] or "（未记录）"),
                        "写入工具：%s" % (row["tool"] or "（未标注）"),
                    ])
                    detail.insert("end", "\n".join(parts))
                detail.configure(state="disabled")

            def copy_detail():
                content = detail.get("1.0", "end").strip()
                if not content:
                    return
                win.clipboard_clear()
                win.clipboard_append(content)
                self.log("已复制 hash核验 详情")

            def export_report():
                if not current_rows:
                    return
                default_name = "hash核验报告_%s.txt" % time.strftime("%Y%m%d_%H%M%S")
                path = filedialog.asksaveasfilename(
                    title="导出 hash核验报告", parent=win,
                    initialdir=history_dir or None, initialfile=default_name,
                    defaultextension=".txt", filetypes=[("文本文件", "*.txt")])
                if not path:
                    return
                try:
                    with open(path, "w", encoding="utf-8", newline="") as f:
                        f.write(rf_verify_report_text(folder, current_rows))
                    self.log("已导出 hash核验报告：" + path)
                except OSError as exc:
                    rf_show_error(win, "导出核验报告", exc)

            self._outline_btn(foot, "重新核对", lambda: run_verify(), bold=True).pack(side="left")
            self._outline_btn(foot, "复制详情", copy_detail).pack(side="left", padx=6)
            self._outline_btn(foot, "导出报告", export_report).pack(side="left", padx=6)
            tree.bind("<<TreeviewSelect>>", show_detail)

            def fill(rows):
                rows_by_id.clear()
                current_rows[:] = rows
                tree.delete(*tree.get_children())
                counts = {}
                for i, row in enumerate(rows):
                    iid = str(i)
                    rows_by_id[iid] = row
                    counts[row["status"]] = counts.get(row["status"], 0) + 1
                    tag = {"不一致": "bad", "缺失": "missing", "读取失败": "missing",
                           "一致": "ok"}.get(row["status"], "none")
                    ver = row["ver"]
                    tree.insert("", "end", iid=iid, tags=(tag,), values=(
                        row["arch"], row["status"],
                        ("v%s" % ver) if ver not in ("", None) else "",
                        rf_mask_hash(row["recorded"]), rf_mask_hash(row["actual"]),
                        row["at"].replace("T", " "), row["cell"]))
                state_var.set("共 %d 项：不一致 %d / 缺失 %d / 一致 %d / 其他 %d" % (
                    len(rows), counts.get("不一致", 0), counts.get("缺失", 0),
                    counts.get("一致", 0),
                    len(rows) - counts.get("不一致", 0) - counts.get("缺失", 0)
                    - counts.get("一致", 0)))
                if rows:
                    tree.selection_set("0")
                    tree.focus("0")
                show_detail()

            def run_verify():
                state_var.set("核对中…")
                result = {"rows": None, "error": ""}

                def work():
                    try:
                        result["rows"] = rf_history_verify(folder, text)
                    except Exception as exc:
                        result["error"] = str(exc)

                def poll():
                    if result["rows"] is None and not result["error"]:
                        try:
                            win.after(100, poll)
                        except tk.TclError:
                            return
                        return
                    if result["error"]:
                        state_var.set("核对失败：" + result["error"])
                        return
                    fill(result["rows"])

                start_bg(work)
                try:
                    win.after(100, poll)
                except tk.TclError:
                    pass

            run_verify()

        add_verify_tab()

        win.update_idletasks()
        w = max(560, min(980, self.root.winfo_width() - 40))
        h = max(420, min(660, self.root.winfo_height() - 40))
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 2
        win.geometry("%dx%d+%d+%d" % (w, h, max(0, x), max(0, y)))
        win.bind("<Escape>", lambda _e: win.destroy())
        self.log("已打开归档历史：" + history_dir)

    def on_about(self):
        rf_notice(self.root,
            f"{APP_NAME} v{VERSION}\n链接归集 · 审计底稿附件归档\n\n"
            "已实装扫描、清单、复制、改写与校验。\n"
            "归档操作记录留痕在 附件\\_history。",
            kind="info", title=f"关于 {APP_NAME}")

    def on_readme(self):
        webbrowser.open(README_URL)
        self.log("已打开使用说明：" + README_URL)

    # ---------- 更新检查 ----------
    def _ask_update_choice(self, latest):
        """三选一：直接下载 / 发布页 / 暂不更新。"""
        chosen = {"value": "skip"}
        dlg = tk.Toplevel(self.root)
        dlg.title("发现新版本")
        dlg.transient(self.root)
        dlg.resizable(False, False)
        dlg.configure(bg=self.BG)

        def close(choice):
            chosen["value"] = choice
            dlg.destroy()

        page = tk.Frame(dlg, bg=self.BG)
        page.pack(padx=20, pady=16, fill="x")
        tk.Label(page, text="发现新版本 %s（当前 v%s）" % (latest, VERSION),
                 bg=self.BG, fg=self.TXT, font=(self.FONT, 10, "bold")).pack(anchor="w")
        tk.Label(page, text="选择处理方式：", bg=self.BG, fg=self.TXT_DIM,
                 font=self._note_font()).pack(anchor="w", pady=(6, 12))
        row = tk.Frame(page, bg=self.BG)
        row.pack(fill="x")
        self._outline_btn(row, "发布页", lambda: close("page")).pack(side="left")
        self._accent_btn(row, "直接下载", lambda: close("download")).pack(
            side="left", padx=8)
        self._outline_btn(row, "暂不更新", lambda: close("skip")).pack(side="left")
        dlg.protocol("WM_DELETE_WINDOW", lambda: close("skip"))
        dlg.bind("<Escape>", lambda _e: close("skip"))
        dlg.update_idletasks()
        w, h = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 2
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        x, y = max(0, min(x, sw - w)), max(0, min(y, sh - h))
        dlg.geometry("%dx%d+%d+%d" % (w, h, x, y))
        dlg.grab_set()
        dlg.lift()
        dlg.focus_force()
        dlg.wait_window()
        return chosen["value"]

    def _handle_update_found(self, manifest, latest):
        if rf_manifest_draft(manifest):
            self.log("发现规划版本 %s，但该版本尚未发布。" % latest)
            rf_notice(self.root, "%s 尚未发布，暂不能下载。\n可前往发布页查看后续版本。" % latest, kind="info")
            return
        choice = self._ask_update_choice(latest)
        if choice == "download":
            self._download_and_launch(manifest, latest)
        elif choice == "page":
            target = manifest.get("page") or RELEASE_PAGE_URL
            webbrowser.open(target)
            self.log("已打开发布页：" + target)

    def silent_check_update(self):
        """启动时自动检查一次：无新版或失败只写日志，有新版照常三选一。"""
        self.check_for_update()

    def check_for_update(self):
        self.log("检查更新：正在获取版本清单… " + MANIFEST_API)
        box = queue.Queue()

        def worker():
            box.put(rf_fetch_manifest())

        start_bg(worker)

        def poll():
            try:
                manifest, err = box.get_nowait()
            except queue.Empty:
                self.root.after(100, poll)
                return
            if err:
                self.log("检查更新失败：%s｜主清单：%s｜备用：%s" % (err, MANIFEST_API, MANIFEST_RAW))
                return
            latest = manifest["version"]
            if rf_compare_versions(latest, VERSION) <= 0:
                self.log("当前已是最新版 v%s。" % VERSION)
                return
            self.log("发现新版本 %s（当前 v%s）。" % (latest, VERSION))
            self._handle_update_found(manifest, latest)

        self.root.after(100, poll)

    def _download_and_launch(self, manifest, latest):
        box = queue.Queue()
        exe_dir = os.path.dirname(os.path.abspath(
            sys.executable if getattr(sys, "frozen", False) else __file__))

        def worker():
            def progress(done, total):
                self.root.after(0, lambda: self.log(
                    "更新下载：%d 字节%s" % (done, ("/%d" % total) if total > 0 else "")))
            box.put(rf_download_verified_exe(manifest, exe_dir, on_progress=progress))

        start_bg(worker)

        def poll():
            try:
                path, err = box.get_nowait()
            except queue.Empty:
                self.root.after(100, poll)
                return
            if err:
                self.log("更新下载失败：%s｜下载地址：%s" % (err, manifest.get("url", "")))
                rf_show_error(self.root, "更新下载", err)
                return
            self.log("下载完成并通过校验：" + path)
            ok, err = rf_launch_verified_exe(path, updated_from=VERSION)
            if not ok:
                self.log("新版启动失败：%s｜文件：%s" % (err, path))
                rf_show_error(self.root, "启动新版", err)
                return
            self.log("已启动新版本 %s；旧版退出。" % latest)
            self.on_closing()

        self.root.after(100, poll)

    def on_closing(self):
        if self.preview_window is not None:
            try:
                self.preview_window.destroy()
            except tk.TclError:
                pass
        self.root.destroy()

    # ---------- 大窗口：链接归集清单 ----------
    def open_preview(self):
        if not getattr(self, "_scan_data", None):
            folder = self.folder_var.get().strip()
            if folder and os.path.isdir(folder):
                # 未扫描时直接扫描并打开，让「打开链接清单」按钮立即可用
                self.start_scan()
                return
            rf_notice(self.root, "请先选择底稿文件夹。", kind="info")
            return
        if self.preview_window is not None:
            try:
                self.preview_window.lift()
                self.preview_window.focus_force()
                return
            except tk.TclError:
                self.preview_window = None

        win = tk.Toplevel(self.root)
        win.title("链接归集清单")
        win.geometry("1160x733")
        win.minsize(1080, 600)
        win.configure(bg=self.BG)
        win.transient(self.root)
        self.preview_window = win
        win.bind("<Destroy>", self._on_preview_destroyed, add="+")
        win.bind("<Escape>", lambda _e: win.destroy())
        try:
            win.grab_set()
        except tk.TclError:
            win.update()
            try:
                win.grab_release()
            except tk.TclError:
                pass
            win.grab_set()

        # 摘要条
        info = tk.Frame(win, bg=self.BG)
        info.pack(fill="x", side="top")
        tk.Label(info, text="扫描", bg=self.BG, fg=self.TXT_DIM).pack(
            side="left", padx=(10, 6), pady=5)
        shown_path = self.folder_var.get().strip() or getattr(self, "_scan_folder", "")
        tk.Label(info, text=_ellipsis_middle(shown_path, 40),
                 bg=self.BG, fg=self.TXT, anchor="w").pack(side="left", pady=5)
        all_rows = [r for f in getattr(self, "_scan_data", []) for r in f["rows"]]
        unique = len({r.get("hash") for r in all_rows if r.get("hash")})
        lan = sum(1 for r in all_rows if r["state"] == "lan")
        tk.Label(info, text="匹配 %d 处 · 唯一源文件 %d 个" % (len(all_rows), unique),
                 bg=self.BG, fg=self.INFO_FG).pack(side="right", padx=(10, 10), pady=5)
        tk.Label(info, text="局域网源文件 %d 处 · 仅复制" % lan,
                 bg=self.BG, fg=self.WARN_FG).pack(side="right", pady=5)
        tk.Frame(win, bg=self.LINE, height=1).pack(fill="x", side="top")

        # 工具条
        bar = tk.Frame(win, bg=self.BG)
        bar.pack(fill="x", side="top")
        for text, cmd in (("全选", self.select_all), ("全不选", self.deselect_all),
                          ("全部展开", self.expand_all), ("全部折叠", self.collapse_all)):
            self._outline_btn(bar, text, cmd).pack(side="left", padx=(8, 2) if text == "全选" else 2,
                                                   pady=5)
        self._outline_btn(bar, "取消", win.destroy).pack(side="right", padx=(2, 8), pady=5)
        self.collect_btn = self._accent_btn(bar, "\u25b6  归集勾选", self.on_collect)
        self.collect_btn.pack(side="right", padx=2, pady=4)

        tk.Frame(win, bg=self.LINE, height=1).pack(fill="x", side="top")

        # 筛选行
        fbar = tk.Frame(win, bg=self.PANEL)
        fbar.pack(fill="x", side="top")
        self._label(fbar, "筛选").pack(side="left", padx=(10, 4), pady=4)
        self.list_filter_var = tk.StringVar()
        self.list_filter_var.trace_add("write", lambda *_a: self._apply_filter())
        self.filter_entry = ttk.Entry(fbar, textvariable=self.list_filter_var,
                                      style="LC.TEntry", width=18)
        self.filter_entry.pack(side="left", pady=4)
        self._outline_btn(fbar, "清除", self._clear_filter).pack(side="left", padx=4, pady=4)
        self.only_broken_var = tk.BooleanVar(value=False)
        self._make_check(fbar, "仅看断链", self.only_broken_var,
                         self._apply_filter).pack(side="left", padx=(4, 10))
        self.visible_label = self._label(fbar, "")
        self.visible_label.pack(side="left")
        tk.Frame(win, bg=self.LINE, height=1).pack(fill="x", side="top")

        # 操作提示条
        hint = tk.Frame(win, bg="#EDF3FB")
        hint.pack(fill="x", side="top")
        tk.Frame(hint, bg=self.ACCENT, width=3).pack(side="left", fill="y")
        self.hint_label = tk.Label(hint, text=self._hint_text(),
                                   bg="#EDF3FB", fg=self.INFO_FG, anchor="w",
                                   font=self._note_font())
        self.hint_label.pack(side="left", padx=8, pady=4)
        tk.Frame(win, bg="#C8C8C8", height=1).pack(fill="x", side="top")

        # 底部状态栏（先占底部）
        status = tk.Frame(win, bg=self.BG)
        status.pack(fill="x", side="bottom")
        tk.Frame(status, bg=self.LINE, height=1).pack(fill="x", side="top")
        self.checked_label = tk.Label(status, text="已选 0 项", bg=self.BG, fg=self.TXT,
                                      anchor="w")
        self.checked_label.pack(side="left", padx=10, pady=3)
        tk.Label(status, text="真实扫描 · 未勾选 = 不改名字", bg="#EDF3FB",
                 fg=self.INFO_FG, padx=6).pack(side="left", padx=(8, 0), pady=3)
        tk.Label(status, text="链接所在位置列：双击 / 右键跳转", bg=self.BG,
                 fg=self.INFO_FG, anchor="e").pack(side="right", padx=10, pady=3)

        # 表格
        table_frame = tk.Frame(win, bg=self.BG)
        table_frame.pack(fill="both", expand=True, padx=8, pady=6)
        cols = ("src", "display", "attach", "custom", "final",
                "status", "target")
        tree = ttk.Treeview(table_frame, columns=cols, show="tree headings",
                            selectmode="browse", style="LC.Treeview")
        headings = {"#0": "勾选", "src": "链接所在位置", "display": "链接显示文字",
                    "attach": "源文件名", "custom": "自定义附件名*",
                    "final": "统一后附件名", "status": "状态",
                    "target": "附件夹文件名"}
        widths = {"#0": 44, "src": 152, "display": 134, "attach": 134,
                  "custom": 138, "final": 138,
                  "status": 130, "target": 138}
        for col, text in headings.items():
            tree.heading(col, text=text, anchor="w" if col != "#0" else "center")
            tree.column(col, width=widths[col], anchor="w" if col != "#0" else "center",
                        minwidth=40, stretch=(col == "target"))
        tree.tag_configure("file", background=self.PANEL, foreground=self.TXT)
        tree.tag_configure("broken", foreground=self.DANGER_FG)
        tree.tag_configure("renamed", foreground=self.INFO_FG)
        tree.tag_configure("off", foreground="#8A8A8A")
        tree.tag_configure("folder", foreground=self.INFO_FG)
        tree.tag_configure("ok", foreground=self.TXT)
        tree.tag_configure("invalid", foreground="#8A8A8A")
        tree.tag_configure("archived", foreground="#8A8A8A")
        tree.tag_configure("subdir", foreground="#8A8A8A")
        tree.tag_configure("legacy", foreground="#8A8A8A")
        tree.tag_configure("pending", foreground="#C2410C")
        tree.tag_configure("lan", foreground=self.WARN_FG)

        yscroll = _ZScrollbar(table_frame, command=tree.yview,
                              trough=self.SURFACE, thumb=self.BORDER)
        xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview,
                                 style="LC.Horizontal.TScrollbar")
        tree.configure(
            yscrollcommand=lambda *a: (yscroll.set(*a), self._schedule_marks()),
            xscrollcommand=lambda *a: (xscroll.set(*a), self._schedule_marks()))
        tree.bind("<Configure>", lambda _e: self._schedule_marks())
        tree.bind("<<TreeviewOpen>>", lambda _e: self._schedule_marks())
        tree.bind("<<TreeviewClose>>", lambda _e: self._schedule_marks())
        self._pick_boxes = {}
        tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)
        self.tree = tree
        self._populate_rows()

        tree.bind("<Button-1>", self._on_tree_click)
        tree.bind("<Double-Button-1>", self._on_tree_double_click)
        tree.bind("<Button-3>", self._on_tree_right_click)
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - win.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - win.winfo_height()) // 2
        win.geometry("+%d+%d" % (max(0, min(x, sw - win.winfo_width())),
                                 max(0, min(y, sh - win.winfo_height()))))
        win.lift()
        self._apply_filter()
        if self._pending_broken_filter:
            self._pending_broken_filter = False
            self.only_broken_var.set(True)
            self._apply_filter()
        self.update_checked()

    def _on_preview_destroyed(self, event):
        if event.widget is not getattr(self, "preview_window", None):
            return
        self.preview_window = None
        self._pending_broken_filter = False
        self._has_result = False
        self.tree = None
        self._row_state = {}
        self._pick_boxes = {}

    def _populate_rows(self):
        tree = self.tree
        for iid in tree.get_children():
            tree.delete(iid)
        for cv in getattr(self, "_pick_boxes", {}).values():
            try:
                cv.destroy()
            except tk.TclError:
                pass
        self._pick_boxes = {}
        self._row_state = {}
        for fi, (fname, rows) in enumerate(self.scan_files):
            parent = tree.insert("", "end", text="", open=True,
                                 values=(fname, "", "", "", "",
                                         "%d 处" % len(rows), "", ""),
                                 tags=("file",))
            self._row_state[parent] = {"kind": "file", "children": [], "checked": False,
                                       "index": fi, "visible": True, "attached": True}
            for ri, row in enumerate(rows):
                disabled = not rf_row_actionable(row)
                row.setdefault("picked", False)
                iid = tree.insert(parent, "end", text="",
                                  values=(_src_cell(row["src"]), _pick_cell(row["display"]),
                                          _pick_cell(row["attach"]), _pick_cell(row["custom"], False),
                                          row["final"], row["status"], self._display_target(row)),
                                  tags=(row_tag(row),))
                self._row_state[iid] = {"kind": "row", "row": row, "checked": bool(row["check"]),
                                        "disabled": disabled, "parent": parent,
                                        "index": ri, "visible": True, "attached": True}
                self._row_state[parent]["children"].append(iid)
        # 父行勾选态 = 子行全选
        for iid, st in list(self._row_state.items()):
            if st["kind"] != "file":
                continue
            eff = [c for c in st["children"] if not self._row_state[c]["disabled"]]
            st["checked"] = bool(eff) and all(self._row_state[c]["checked"] for c in eff)
        self._repaint_checks()
        for iid, st in self._row_state.items():
            if st["kind"] == "row":
                self._update_pick_boxes(iid)
        self._schedule_marks()

    def _row_icon(self, iid):
        st = self._row_state.get(iid)
        if st is None:
            return self._check_image(False, disabled=True)
        if st["kind"] == "file":
            if not st["children"]:
                return self._check_image(False, disabled=True)
            all_off = all(self._row_state[c]["disabled"] for c in st["children"])
            if all_off:
                return self._check_image(False, disabled=True)
            return self._check_image(bool(st["checked"]))
        if st["disabled"]:
            return self._check_image(False, disabled=True)
        return self._check_image(bool(st["checked"]))

    def _repaint_checks(self):
        tree = self.tree
        if tree is None:
            return
        for iid in self._row_state:
            try:
                tree.item(iid, image=self._row_icon(iid))
            except tk.TclError:
                return

    def _on_tree_click(self, event):
        tree = self.tree
        if tree is None:
            return
        iid = tree.identify_row(event.y)
        if not iid:
            return
        col = tree.identify_column(event.x)
        # Tk 把格子最左侧几像素判给前一列，按实际 bbox 重判，整格都能命中
        for c in ("#0", "#1", "#2", "#3", "#4", "#5", "#6", "#7"):
            b = tree.bbox(iid, c)
            if b and b[0] <= event.x < b[0] + b[2]:
                col = c
                break
        st = self._row_state.get(iid)
        if st is None:
            return
        if col == "#0":
            self._toggle_row_check(iid)
            return
        if st["kind"] != "row":
            return
        tree.selection_set(iid)
        if st["disabled"]:
            return
        if col in ("#2", "#3"):
            kind = {"#2": "显示名称", "#3": "附件名称"}[col]
            if self._in_pick_box(iid, col, event.x):
                self._pick_name(iid, kind)
        elif col == "#4":
            self._begin_custom_edit(iid, col)
        return

    def _toggle_row_check(self, iid):
        st = self._row_state.get(iid)
        if st is None:
            return
        if st["kind"] == "file":
            eff = [c for c in st["children"]
                   if not self._row_state[c]["disabled"] and self._row_state[c]["visible"]]
            if not eff:
                return
            target = not st["checked"]
            for c in eff:
                self._row_state[c]["checked"] = target
            st["checked"] = target
        else:
            if st["disabled"]:
                return
            st["checked"] = not st["checked"]
            p = self._row_state.get(st["parent"])
            if p:
                eff = [c for c in p["children"] if not self._row_state[c]["disabled"]]
                p["checked"] = bool(eff) and all(self._row_state[c]["checked"] for c in eff)
        self._repaint_checks()
        self.update_checked()

    # ---------- 名称决议：三选一与自定义编辑 ----------
    def _compute_final(self, row):
        if row.get("state") == "folder" or not row.get("picked"):
            return "—"
        keep = row.get("keep")
        if keep == "自定义":
            custom = row["custom"].strip()
            if not custom:
                return "—"
            ext = os.path.splitext(row["attach"])[1]
            if not os.path.splitext(custom)[1] and ext:
                return custom + ext
            return custom
        if keep == "显示名称":
            disp = row["display"].strip()
            ext = os.path.splitext(row["attach"])[1]
            if not os.path.splitext(disp)[1] and ext:
                return disp + ext
            return disp
        if keep == "附件名称":
            return row["attach"]
        return "—"

    def _display_target(self, row):
        """归档文件名列：已定名时显示统一后的落盘名，否则保留扫描预览。"""
        final = row.get("final", "—")
        if final and final != "—" and row.get("state") in COLLECTIBLE:
            return "附件\\" + final
        # 已归档行扫描时 target 为「—」，显示当前附件名；选了新名则预览新名。
        if row.get("state") == "archived":
            name = final if final and final != "—" else row.get("attach", "")
            return ("附件\\" + name) if name else "—"
        return row.get("target", "—")

    def _refresh_row(self, iid):
        st = self._row_state[iid]
        row = st["row"]
        row["final"] = self._compute_final(row)
        self.tree.item(iid, values=(_src_cell(row["src"]), _pick_cell(row["display"]),
                                    _pick_cell(row["attach"]), _pick_cell(row["custom"], False),
                                    row["final"], row["status"], self._display_target(row)),
                       tags=(row_tag(row),))
        self._update_pick_boxes(iid)
        self.update_checked()

    PICK_COL = {"显示名称": "#2", "附件名称": "#3"}

    def _pick_name(self, iid, keep):
        row = self._row_state[iid]["row"]
        if row["state"] == "folder":
            rf_notice(self.preview_window, "链接指向文件夹，源文件名不可更改。", kind="info")
            return
        if row["custom"].strip():
            rf_notice(self.preview_window, "已键入自定义名称，请先清空再选链接显示文字 / 源文件名。", kind="info")
            return
        if row.get("picked") and row.get("keep") == keep:
            row["keep"] = "—"
            row["picked"] = False
        else:
            row["keep"] = keep
            row["picked"] = True
        self._refresh_row(iid)

    # 名称列左侧勾选框：Treeview 单元格不能放真控件，用小画布叠在格子左侧。
    def _in_pick_box(self, iid, col, x):
        bbox = self.tree.bbox(iid, col)
        return bool(bbox) and bbox[0] + 1 <= x < bbox[0] + 17

    def _update_pick_boxes(self, iid):
        boxes = getattr(self, "_pick_boxes", None)
        if boxes is None:
            return
        st = self._row_state.get(iid)
        if st is None or st["kind"] != "row":
            return
        row = st["row"]
        is_folder = row["state"] == "folder"
        has_custom = bool(row["custom"].strip())
        for kind, col in self.PICK_COL.items():
            key = (iid, kind)
            cv = boxes.get(key)
            if cv is None:
                cv = tk.Canvas(self.tree, width=16, height=16, bg=self.SURFACE,
                               highlightthickness=0, bd=0, cursor="hand2")
                cv.bind("<Button-1>", lambda _e, i=iid, k=kind: self._pick_name(i, k))
                boxes[key] = cv
            checked = bool(row.get("picked") and row.get("keep") == kind)
            cv.delete("all")
            cv._box_img = self._check_image(checked, disabled=is_folder or has_custom)
            cv.create_image(0, 0, anchor="nw", image=cv._box_img)
            cv.configure(cursor="arrow" if is_folder or has_custom else "hand2")
        self._schedule_marks()

    def _schedule_marks(self):
        tree = getattr(self, "tree", None)
        if tree is not None:
            tree.after_idle(self._reposition_pick_boxes)

    def _reposition_pick_boxes(self):
        tree = getattr(self, "tree", None)
        if tree is None:
            return
        for (iid, kind), cv in getattr(self, "_pick_boxes", {}).items():
            st = self._row_state.get(iid)
            if st is None or not st.get("visible", True) or not st.get("attached", True):
                cv.place_forget()
                continue
            bbox = tree.bbox(iid, self.PICK_COL.get(kind, "#3"))
            if not bbox:
                cv.place_forget()
                continue
            x, y, _w, h = bbox
            cv.place(x=x + 1, y=y + (h - 16) // 2)

    def _begin_custom_edit(self, iid, col):
        self._end_custom_edit(save=True)
        bbox = self.tree.bbox(iid, col)
        if not bbox:
            return
        row = self._row_state[iid]["row"]
        if row["state"] == "folder":
            rf_notice(self.preview_window, "链接指向文件夹，源文件名不可更改。", kind="info")
            return
        if row.get("picked") and row.get("keep") in ("显示名称", "附件名称"):
            rf_notice(self.preview_window, "已勾选链接显示文字 / 源文件名，请先取消再编辑自定义名称。", kind="info")
            return
        x, y, w, h = bbox
        entry = tk.Entry(self.tree, bg="#FFFFFF", fg=self.TXT,
                         insertbackground=self.TXT, relief="solid", borderwidth=1,
                         font=(self.FONT, 9), highlightthickness=1,
                         highlightcolor=self.ACCENT)
        entry.insert(0, row["custom"])
        entry.place(x=x + 2, y=y, width=max(20, w - 4), height=h)
        entry.focus_set()
        entry.selection_range(0, "end")
        editor = (entry, iid)
        self._custom_editor = editor
        entry.bind("<Return>", lambda _e, ed=editor: self._end_custom_edit(True, ed))
        entry.bind("<Escape>", lambda _e, ed=editor: self._end_custom_edit(False, ed))
        entry.bind("<FocusOut>", lambda _e, ed=editor: self._end_custom_edit(True, ed))

    def _end_custom_edit(self, save, editor=None):
        current = getattr(self, "_custom_editor", None)
        if editor is not None:
            if current is None or current[0] is not editor[0]:
                return
        elif not current:
            return
        else:
            editor = current
        entry, iid = editor
        self._custom_editor = None
        value = entry.get().strip()
        entry.destroy()
        if not save:
            return
        row = self._row_state[iid]["row"]
        row["custom"] = value
        if value:
            row["keep"] = "自定义"
            row["picked"] = True
        elif row.get("keep") == "自定义":
            row["keep"] = "—"
            row["picked"] = False
        self._refresh_row(iid)

    # ---------- 清单筛选 ----------
    def _clear_filter(self):
        self.list_filter_var.set("")
        self.only_broken_var.set(False)
        self._apply_filter()

    def _apply_filter(self):
        tree = self.tree
        if tree is None or not hasattr(self, "list_filter_var"):
            return
        self._end_custom_edit(save=True)
        kw = self.list_filter_var.get().strip().lower()
        only_broken = self.only_broken_var.get()
        for iid, st in self._row_state.items():
            if st["kind"] != "row":
                continue
            row = st["row"]
            hay = " ".join(str(row.get(k, "")) for k in
                           ("src", "display", "attach", "custom", "final", "status", "target")).lower()
            show = (not kw or kw in hay) and (
                not only_broken or row["state"] in ("broken", "renamed"))
            st["visible"] = show
        for iid, st in self._row_state.items():
            if st["kind"] == "file":
                kids = st["children"]
                fname = str(tree.item(iid, "values")[0]).lower()
                st["visible"] = (any(self._row_state[c]["visible"] for c in kids)
                                 or (bool(kw) and kw in fname))
                self._set_attached(iid, "", st["index"], st["visible"])
            else:
                p = self._row_state[st["parent"]]
                show = st["visible"] and p["visible"]
                self._set_attached(iid, st["parent"], st["index"], show)
        self._update_visible_label()
        self.update_checked()
        self._schedule_marks()

    def _set_attached(self, iid, parent, index, show):
        st = self._row_state[iid]
        try:
            if show and not st["attached"]:
                self.tree.reattach(iid, parent, index)
                st["attached"] = True
            elif not show and st["attached"]:
                self.tree.detach(iid)
                st["attached"] = False
        except tk.TclError:
            pass

    def _update_visible_label(self):
        label = getattr(self, "visible_label", None)
        if label is None:
            return
        rows = [st for st in self._row_state.values() if st["kind"] == "row"]
        vis = sum(1 for st in rows if st["visible"] and st["attached"])
        label.configure(text="显示 %d / %d 条" % (vis, len(rows)))

    # 跳转只在链接所在位置列（数据列 #1）触发：双击跳转、右键菜单同入口。
    # 链接显示文字 / 源文件名 / 自定义三列左侧有勾选框，跳转必须与它们隔开避免误触。
    def _in_column(self, iid, col, x):
        bbox = self.tree.bbox(iid, col)
        return bool(bbox) and bbox[0] <= x < bbox[0] + bbox[2]

    def _on_tree_double_click(self, event):
        tree = self.tree
        if tree is None:
            return
        iid = tree.identify_row(event.y)
        st = self._row_state.get(iid)
        if not st or st["kind"] != "row":
            return
        if not self._in_column(iid, "#1", event.x):
            return
        st = self._row_state[iid]
        row = st["row"]
        if row["state"] in ("broken", "renamed"):
            self._jump_to_source(iid)
        else:
            fname = tree.item(st["parent"], "values")[0]
            self.open_link_detail(fname, row)

    def _jump_to_source(self, iid):
        tree = self.tree
        st = self._row_state[iid]
        row = st["row"]
        fname = tree.item(st["parent"], "values")[0]
        if row["state"] in ("broken", "renamed"):
            origin = row.get("origin") or ""
            prefill = origin if os.path.exists(origin) else None
            self.open_repair_dialog(fname, row, prefill)
            return
        if row["state"] == "folder" and os.path.isdir(row.get("local", "")):
            os.startfile(row["local"])
            return
        doc_path = self._doc_path_for(fname)
        if doc_path and os.path.isfile(doc_path):
            try:
                os.startfile(doc_path)
            except OSError:
                os.startfile(os.path.dirname(doc_path))
            self.log("[跳转] " + doc_path)
    def _on_tree_right_click(self, event):
        tree = self.tree
        if tree is None:
            return
        iid = tree.identify_row(event.y)
        st = self._row_state.get(iid)
        if not st or st["kind"] != "row":
            return
        in_src = self._in_column(iid, "#1", event.x)
        in_attach = self._in_column(iid, "#3", event.x)
        if not in_src and not in_attach:
            return
        old = getattr(self, "_ctx_menu", None)
        if old is not None:
            old.destroy()
        menu = tk.Menu(tree, tearoff=0, bg=self.SURFACE, fg=self.TXT,
                       activebackground=self.ACCENT, activeforeground="#FFFFFF",
                       font=(self.FONT, 9))
        if in_src:
            menu.add_command(label="跳转到链接所在位置",
                             command=lambda: self._jump_to_source(iid))
        else:
            menu.add_command(label="改选源文件",
                             command=lambda: self._change_reference(iid))
        self._ctx_menu = menu
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _change_reference(self, iid):
        st = self._row_state.get(iid)
        if not st or st["kind"] != "row":
            return
        row = st["row"]
        if row["state"] == "folder":
            rf_notice(self.preview_window, "链接指向文件夹，源文件名不可更改。", kind="info")
            return
        fname = self.tree.item(st["parent"], "values")[0]
        origin = row.get("origin") or row.get("local") or ""
        initial = os.path.dirname(origin) if os.path.exists(origin) else getattr(self, "_scan_folder", "")
        path = filedialog.askopenfilename(title="改选源文件", initialdir=initial)
        if not path:
            return
        doc_path = self._doc_path_for(fname)
        if not doc_path:
            rf_notice(self.preview_window, "找不到对应底稿文件。", kind="error")
            return
        scan_root = getattr(self, "_scan_folder", "")
        if not self.ensure_docs_closed([doc_path], "改选源文件"):
            return
        shown_name = row.get("display") or ""
        old_attach_name = row.get("attach") or ""
        old_hash = row.get("ledger_hash") or row.get("hash") or ""
        old_src = row.get("origin") or row.get("local") or ""
        fixed_rows = []

        def apply_one(r):
            info = rf_repair_link(doc_path, r, path, scan_root,
                                  siblings=[r], write_log=False)
            old_attach = r.get("attach", "")
            name = info["arch"]
            r.update(attach=name, final=name, target="附件\\" + name,
                     keep="—", picked=False, custom="", refs="1", repaired=True,
                     status="已修复 · 已归集到附件", state="archived", check=False,
                     origin=path, found=name, local=path, hash=info["digest"])
            if scan_root:
                try:
                    rf_ledger_repoint(scan_root, old_attach, fname, path,
                                      arch=name, row=r)
                except Exception as exc:
                    self.log("[改选源文件] 台账同步失败：" + str(exc))
            self._refresh_after_repair(r)
            fixed_rows.append(r)
            return info

        flow = self._apply_same_source_flow(fname, row, path,
                                            self.preview_window,
                                            "改选源文件", apply_one)
        if flow is None:
            return
        info, total, fixed, _old_name = flow
        name = info["arch"]
        doc_dir = os.path.dirname(doc_path)
        arch_line = ("附件名称：%s" % old_attach_name
                     if name == old_attach_name else
                     "附件名称：%s → %s" % (old_attach_name or "（无）", name))
        rf_op_log(doc_dir, "改选源文件", [
            "底稿位置：%s" % "、".join(rf_cell_ref(fname, r) for r in fixed_rows),
            "显示名称：%s" % shown_name,
            arch_line,
            "源文件：%s → %s" % (rf_store_path(old_src) or "（无）",
                                 rf_store_path(path)),
            "内容标记：%s → %s" % (rf_mask_hash(old_hash),
                                 rf_mask_hash(info["digest"])),
            "内容标记完整：%s → %s" % (old_hash, info["digest"]),
        ])
        self.log("[改选源文件] %s\n新源文件：附件\\%s\n已同步 %d/%d 处同源链接\n源文件：%s\n留痕：%s" %
                 (name, info["arch"], fixed, total, path, info["history"]))
    def ensure_docs_closed(self, paths, action="归集"):
        """待写底稿被 Excel 打开时，给时间保存或按键直接关；返回是否可继续。

        参照 ADL 的等待窗形态：倒计时轮询 +「我已关闭 / 取消 / 直接关闭」。
        「直接关闭」二次确认后只关这些底稿（COM），不动用户其它工作簿。
        """
        paths = [p for p in dict.fromkeys(paths) if p and os.path.isfile(p)]
        locked = [p for p in paths if rf_doc_locked(p)]
        if not locked:
            return True
        result = {"value": False}

        if comtypes is None:
            if not messagebox.askokcancel(
                    APP_NAME,
                    "%s需要先改写以下底稿，但它们正被 Excel 打开：\n\n%s\n\n"
                    "请先保存并关闭后再继续。" %
                    (action, "\n".join("· " + os.path.basename(p) for p in locked)),
                    parent=self.root):
                self.log("%s已取消：底稿被 Excel 占用（缺少 COM 组件，无法协助关闭）。" % action)
                return False
            still = [p for p in locked if rf_doc_locked(p)]
            if still:
                rf_notice(self.root, "以下底稿仍被占用，未能继续：\n" +
                                       "\n".join("· " + os.path.basename(p) for p in still), kind="warning")
                return False
            return True

        dlg = tk.Toplevel(self.root)
        dlg.title("关闭底稿")
        dlg.transient(self.root)
        dlg.resizable(False, False)
        page = ttk.Frame(dlg, padding=(16, 12))
        page.pack(fill="both", expand=True)
        ttk.Label(page, text="%s需要先改写以下底稿，它们正被 Excel 打开：" % action,
                  wraplength=430, justify="left").pack(anchor="w")
        names = "\n".join("· " + os.path.basename(p) for p in locked)
        tk.Label(page, text=names, justify="left", anchor="w",
                 foreground="#8a6d00", font=("Consolas", 9)).pack(anchor="w", pady=(8, 0))
        ttk.Label(page, text="请先保存并关闭这些工作簿；也可点「直接关闭」由程序关闭（未保存的修改会丢失）。",
                  wraplength=430, justify="left").pack(anchor="w", pady=(8, 0))
        status = tk.Label(page, anchor="w", font=("Consolas", 9), foreground="#555555")
        status.pack(anchor="w", fill="x", pady=(10, 2))

        def finish(value):
            tid = timer["id"]
            if tid is not None:
                try:
                    dlg.after_cancel(tid)
                except tk.TclError:
                    pass
            result["value"] = value
            dlg.destroy()

        def direct_close():
            if not messagebox.askyesno(
                    "直接关闭底稿",
                    "将关闭以下底稿，未保存的修改会丢失：\n\n%s\n\n确认关闭？" % names,
                    parent=dlg):
                return
            closed = [os.path.basename(p) for p in locked if rf_excel_close_doc(p)]
            self.log("已协助关闭底稿：%s" % ("、".join(closed) if closed else "无"))
            left = [p for p in locked if rf_doc_locked(p)]
            if left:
                rf_notice(dlg, "以下底稿仍无法关闭，请手动处理后重试：\n" +
                                       "\n".join("· " + os.path.basename(p) for p in left), kind="warning")
                return
            finish(True)

        bf = ttk.Frame(page)
        bf.pack(fill="x", pady=(10, 0))
        ttk.Button(bf, text="直接关闭", width=12, command=direct_close).pack(side="right")
        ttk.Button(bf, text="我已关闭", width=10,
                   command=lambda: finish(not any(rf_doc_locked(p) for p in locked))).pack(
            side="right", padx=(0, 8))
        ttk.Button(bf, text="取消", width=8,
                   command=lambda: finish(False)).pack(side="right", padx=(0, 8))

        deadline = time.monotonic() + 60
        timer = {"id": None}

        def poll():
            if not any(rf_doc_locked(p) for p in locked):
                finish(True)
                return
            left = max(0, int(deadline - time.monotonic() + 0.999))
            status["text"] = "剩余 %d 秒 ｜ 底稿仍被 Excel 打开" % left
            if left <= 0:
                finish(False)
                return
            timer["id"] = dlg.after(500, poll)

        dlg.protocol("WM_DELETE_WINDOW", lambda: finish(False))
        dlg.update_idletasks()
        w, h = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 2
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        x, y = max(0, min(x, sw - w)), max(0, min(y, sh - h))
        dlg.geometry("%dx%d+%d+%d" % (w, h, x, y))
        dlg.grab_set()
        dlg.lift()
        dlg.focus_force()
        poll()
        self.root.wait_window(dlg)
        ok = result["value"]
        if not ok:
            self.log("%s已取消：底稿仍被 Excel 占用。" % action)
        return ok

    # ---------- 归集执行与结果表交互 ----------
    def _checked_rows(self):
        return [iid for iid, st in self._row_state.items()
                if st["kind"] == "row" and st["checked"] and not st["disabled"]
                and st.get("visible", True)]

    def update_checked(self):
        label = getattr(self, "checked_label", None)
        if label is None:
            return
        rows = self._checked_rows()
        n = len(rows)
        sync_n = sum(1 for iid in rows if verdict_pending(self._row_state[iid]["row"]))
        rename_only = sum(1 for iid in rows
                          if self._row_state[iid]["row"]["state"] == "archived"
                          and self._row_state[iid]["row"].get("picked"))
        parts = ["已选 %d 项" % n]
        if sync_n:
            parts.append("待同步 %d 项" % sync_n)
        if rename_only:
            parts.append("仅改名 %d 项" % rename_only)
        label.configure(text=" · ".join(parts))

    def select_all(self):
        for st in self._row_state.values():
            if st["kind"] == "row" and not st["disabled"] and st.get("visible", True):
                st["checked"] = True
        for st in self._row_state.values():
            if st["kind"] == "file":
                st["checked"] = any(self._row_state[c]["checked"] for c in st["children"])
        self._repaint_checks()
        self.update_checked()

    def deselect_all(self):
        for st in self._row_state.values():
            if st["kind"] == "row":
                st["checked"] = False
            else:
                st["checked"] = False
        self._repaint_checks()
        self.update_checked()

    def expand_all(self):
        if self.tree is None:
            return
        for iid, st in self._row_state.items():
            if st["kind"] == "file":
                self.tree.item(iid, open=True)

    def collapse_all(self):
        if self.tree is None:
            return
        for iid, st in self._row_state.items():
            if st["kind"] == "file":
                self.tree.item(iid, open=False)

    def on_collect(self):
        checked = self._checked_rows()
        if not checked:
            has_broken = any(r.get("state") in ("broken", "renamed")
                             for _fn, rows in self.scan_files for r in rows)
            tip = "当前未勾选任何链接。"
            if has_broken:
                tip += ("\n\n断链行需要先指定源文件：双击「链接所在位置」跳回主界面，\n"
                        "再双击该行打开修复面板。")
            tip += "\n\n若只需归集现有链接，请先勾选后再点「归集勾选」。"
            rf_notice(self.preview_window, tip, kind="info")
            return
        folder = getattr(self, "_scan_folder", None)
        data = getattr(self, "_scan_data", None)
        if not folder or not data:
            rf_notice(self.preview_window, "没有可归集的真实底稿。\n请先用「扫描链接」选择底稿文件夹。", kind="info")
            return
        # 勾选行分三类：已归档且选了新名→改名落盘；已归档待同步→覆盖副本；其余→归集复制。
        # 已归档行只勾选、没选名字 → 不做事，静默跳过。
        notice = ""
        sync_rows = []
        picked = {}
        rename_items = []
        for iid in checked:
            row = self._row_state[iid]["row"]
            where = None
            for fname, rows in self.scan_files:
                for idx, rr in enumerate(rows):
                    if rr is row:
                        where = (fname, idx)
                        break
                if where:
                    break
            if row.get("state") == "archived":
                final = row.get("final", "—")
                wants_rename = (row.get("picked", False) and final and final != "—"
                                and final != row.get("attach"))
                if wants_rename and where:
                    fname, _idx = where
                    doc_path = self._doc_path_for(fname)
                    if doc_path:
                        rename_items.append({"fname": fname, "doc_path": doc_path,
                                             "row": row, "new_name": final})
                    continue
                if verdict_pending(row):
                    sync_rows.append(row)
                continue
            if where:
                fname, idx = where
                picked[(fname, idx)] = {
                    "picked": row.get("picked", False),
                    "final": row.get("final", "—"),
                    "keep": row.get("keep", "—"),
                    "custom": row.get("custom", ""),
                }
        notes = []
        # 第一类：源文件有变动的已归档行——真正覆盖副本、写 history、更新台账
        if sync_rows:
            try:
                _ledger, _changes, applied = rf_ledger_sync(
                    folder, extra_roots=rf_extra_roots_load(folder))
                for line in applied:
                    self.log("源文件同步：" + line)
                for row in sync_rows:
                    row["status"] = row["ledger_verdict"] = verdict_synced(row)
                    row["check"] = False
                notes.append("同步外部更新 %d 项" % len(sync_rows))
            except Exception as exc:
                self.log("同步失败：" + str(exc))
                rf_show_error(self.preview_window, "同步", exc)
                return
        # 第二类：已归档行改名——底稿 target 改指向、附件副本重命名、台账与人话记录同步
        if rename_items:
            rename_docs = list(dict.fromkeys(it["doc_path"] for it in rename_items))
            if not self.ensure_docs_closed(rename_docs, "改名"):
                return
            try:
                rres = rf_rename_archived(folder, rename_items)
                for line in rres["rewritten"]:
                    self.log("改名改写：%s · %d 处" % (line["file"], line["changed"]))
                for old, new in rres["renamed"]:
                    self.log("附件改名：%s → %s" % (old, new))
                notes.append("附件改名 %d 项" % len(rename_items))
                # 界面同步：含自动纳入的同源行，清勾选、写回新归档名与状态
                for _fname, row, new_name in rres["cells"]:
                    row["attach"] = new_name
                    row["final"] = "—"
                    row["picked"] = False
                    row["keep"] = "—"
                    row["custom"] = ""
                    row["check"] = False
                    row["status"] = "已归档 · 已改名 → " + new_name
            except Exception as exc:
                self.log("改名失败：" + str(exc))
                rf_show_error(self.preview_window, "改名", exc)
                return
        # 第三类：普通归集行
        result = None
        if picked:
            doc_paths = []
            for f in data:
                if (f["file"], 0) in picked or any(k[0] == f["file"] for k in picked):
                    p = f.get("path") or os.path.join(folder, f["file"])
                    doc_paths.append(p)
            if not self.ensure_docs_closed(doc_paths, "归集"):
                return
            try:
                result = rf_collect(folder, data, picked)
                rf_ledger_register(folder, result)
            except Exception as exc:
                self.log("归集失败：" + str(exc))
                rf_show_error(self.preview_window, "归集", exc)
                return
            if result["selected"]:
                notes.append("新归集 %d 项" % result["selected"])
                self.log("归集完成：归集 %d 项，实际复制 %d 份，改写 %d 份底稿。" %
                         (result["selected"], result["copied"], len(result["rewritten"])))
                if result["problems"]:
                    notice = "\n校验发现 %d 处问题，详见处理日志。" % len(result["problems"])
                    self.log("校验发现 %d 处问题：" % len(result["problems"]))
                    for item in result["problems"]:
                        self.log("  " + str(item))
                    if result.get("rolled_back"):
                        self.log("已回滚：底稿恢复为改写前字节，本次新建副本已清除，"
                                 "相关行未标记为已归档。")
                else:
                    self.log("校验通过：底稿 ZIP 部件完好，归档目标存在。")
                for (fname, idx), upd in result["updates"].items():
                    for f in data:
                        if f["file"] == fname and idx < len(f["rows"]):
                            row = f["rows"][idx]
                            row["state"] = "archived"
                            row["attach"] = upd["arch"]
                            row["target"] = "附件\\" + upd["arch"]
                            row["ledger_verdict"] = "已归档 · 外部源文件一致"
                            row["status"] = "已归档 · 外部源文件一致"
                            row["check"] = False
                    for sfn, srows in self.scan_files:
                        if sfn == fname and idx < len(srows):
                            srow = srows[idx]
                            srow["state"] = "archived"
                            srow["attach"] = upd["arch"]
                            srow["target"] = "附件\\" + upd["arch"]
                            srow["ledger_verdict"] = "已归档 · 外部源文件一致"
                            srow["status"] = "已归档 · 外部源文件一致"
                            srow["check"] = False
                self.log("附件目录：" + result["attach"])
                self.log("留痕目录：" + result["history"])
            else:
                self.log("勾选链接中没有可归集的真实文件。")
        if not notes:
            # 已归档行只勾选、没选名字：按设计不执行任何操作，也不打扰用户。
            self.log("勾选行没有可执行操作（已归档行需先选新名才会改名）。")
            return
        # 归集/同步完成后回到主界面处理结果
        self.show_summary()
        win = self.preview_window
        self.preview_window = None
        if win is not None:
            try:
                win.destroy()
            except tk.TclError:
                pass
        _body = "处理完成"
        for _n in notes:
            _body += "\n· " + _n
        if any(_n.startswith("新归集 ") for _n in notes):
            _body += "\n底稿链接已更新，文件已写入「附件」文件夹。"
        elif any(_n.startswith("附件改名 ") for _n in notes):
            _body += "\n底稿链接已更新，附件副本已按新名称写入。"
        elif any(_n.startswith("同步外部更新 ") for _n in notes):
            _body += "\n附件副本与台账已按外部变化同步。"
        _body += "\n详细过程可在「归档历史」中查看。"
        _body += notice
        rf_notice(self.root, _body, kind="info")


# ---------- 程序入口 ----------
def rf_job_arg(argv=None):
    """解析 --job <路径> 或 --job=<路径>。"""
    args = sys.argv[1:] if argv is None else argv
    for i, a in enumerate(args):
        t = str(a)
        if t == "--job" and i + 1 < len(args):
            return str(args[i + 1])
        if t.startswith("--job="):
            return t.split("=", 1)[1]
    return ""


def main():
    argv = sys.argv[1:]
    # --version：只打印版本与契约 schema，退出 0（供 AttachLink 启动前探测）。
    if "--version" in argv:
        print("%s %s" % (APP_NAME, VERSION))
        print("contract-schema %d" % CONTRACT_SCHEMA)
        return
    # --job：无界面执行合同任务；目录参数与 job.root 不一致即拒绝。
    job_path = rf_job_arg(argv)
    if job_path:
        folder = ""
        skip_next = False
        for i, a in enumerate(argv):
            t = str(a)
            if skip_next:
                skip_next = False
                continue
            if t == "--job":
                skip_next = True
                continue
            if t.startswith("--"):
                continue
            folder = t
            break
        if not folder:
            try:
                with open(job_path, encoding="utf-8") as f:
                    folder = str((json.load(f) or {}).get("root") or "")
            except (OSError, ValueError):
                folder = ""
        if not folder:
            print("无法确定 job.root，任务未执行。")
            sys.exit(2)
        res = rf_job_run(folder, job_path)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        sys.exit(0 if res.get("status") == "completed" else 1)
    if Image is None:
        root = tk.Tk()
        root.withdraw()
        rf_notice(root, "缺少 Pillow 依赖，无法绘制界面。")
        return
    root = tk.Tk()
    app = RefilingApp(root)
    updated_from = rf_updated_from_arg()
    if updated_from:
        app.log("已由旧版 v%s 更新而来。" % updated_from)
    startup_folder = rf_startup_folder_arg()
    if startup_folder:
        if rf_is_broad_folder(startup_folder):
            app.apply_startup_folder(startup_folder)
        elif os.path.isdir(startup_folder):
            if app.apply_startup_folder(startup_folder):
                app.log("已按启动参数定位底稿文件夹。")
        else:
            rf_notice(root,
                "启动参数指定的底稿文件夹不存在：\n" + startup_folder +
                "\n\n请在界面中重新选择。", kind="warning")
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    root.after(600, app.silent_check_update)
    root.after(800, app.prompt_archivist)
    root.mainloop()


if __name__ == "__main__":
    main()
