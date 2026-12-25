import atexit
import base64
import datetime
import hashlib
import json
import os
import queue
import shutil
import signal
import subprocess
import sys
import threading
import time
import traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

if "--ppt-worker" in sys.argv:
    idx = sys.argv.index("--ppt-worker")
    src_ppt, dst_pdf = sys.argv[idx + 1], sys.argv[idx + 2]
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    pres = None
    try:
        try:
            ppt.WindowState = 2
        except Exception:
            pass
        pres = ppt.Presentations.Open(src_ppt, True, False, False)
        try:
            pres.ExportAsFixedFormat(dst_pdf, 2)
        except Exception:
            pres.SaveAs(dst_pdf, 32)
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        try:
            ppt.Quit()
        except Exception:
            pass
    sys.exit(0)

APP_TAG = "office-preview-service"
VERSION = "1.0.0"
CORE_PROCESS_NAME = "enhanced-kimi-windows-amd64.exe"
BASE_PORT = 17891
MAX_PORT = 17895
PORT_HEADER = "X-Office-Preview"
WORD_EXTS = {".doc", ".docx", ".docm", ".rtf"}
EXCEL_EXTS = {".xls", ".xlsx", ".xlsm"}
PPT_EXTS = {".ppt", ".pptx"}
ALL_EXTS = WORD_EXTS | EXCEL_EXTS | PPT_EXTS

DATA_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "EnhancedKimiDesktop", "office-preview")
CACHE_DIR = os.path.join(DATA_DIR, "cache")
SNAP_DIR = os.path.join(DATA_DIR, "snapshots")
LOG_PATH = os.path.join(DATA_DIR, "service.log")
PORT_FILE = os.path.join(DATA_DIR, "port.json")
PREWARM_WORD = os.environ.get("OFFICE_PREVIEW_PREWARM_WORD", "1") != "0"
NOWAIT_CORE = "--prewarm-now" in sys.argv

os.makedirs(CACHE_DIR, exist_ok=True)
os.makedirs(SNAP_DIR, exist_ok=True)


def log(msg):
    try:
        if os.path.exists(LOG_PATH) and os.path.getsize(LOG_PATH) > 2 * 1024 * 1024:
            with open(LOG_PATH, "w", encoding="utf-8") as f:
                f.write("")
        line = f"{time.strftime('%Y-%m-%d %H:%M:%S')} {msg}\n"
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line)
    except Exception:
        pass


def _list_processes_win32():
    import ctypes
    from ctypes import wintypes

    class PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD),
            ("cntUsage", wintypes.DWORD),
            ("th32ProcessID", wintypes.DWORD),
            ("th32DefaultHeapID", ctypes.c_size_t),
            ("th32ModuleID", wintypes.DWORD),
            ("cntThreads", wintypes.DWORD),
            ("th32ParentProcessID", wintypes.DWORD),
            ("pcPriClassBase", ctypes.c_long),
            ("dwFlags", wintypes.DWORD),
            ("szExeFile", wintypes.WCHAR * 260),
        ]

    k32 = ctypes.windll.kernel32
    snap = k32.CreateToolhelp32Snapshot(2, 0)
    invalid = wintypes.HANDLE(-1).value
    if not snap or snap == invalid:
        return []
    out = []
    try:
        pe = PROCESSENTRY32W()
        pe.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        if k32.Process32FirstW(snap, ctypes.byref(pe)):
            while True:
                out.append((int(pe.th32ProcessID), str(pe.szExeFile).lower()))
                if not k32.Process32NextW(snap, ctypes.byref(pe)):
                    break
    finally:
        k32.CloseHandle(snap)
    return out


_CORE_CACHE = {"ts": 0.0, "val": False}


def is_core_running():
    now = time.time()
    if now - _CORE_CACHE["ts"] < 3.0:
        return _CORE_CACHE["val"]
    try:
        val = any(name == CORE_PROCESS_NAME.lower() for _, name in _list_processes_win32())
        _CORE_CACHE["ts"] = now
        _CORE_CACHE["val"] = val
        return val
    except Exception:
        return False


def _pids_by_name(target_name):
    try:
        return {pid for pid, name in _list_processes_win32() if name == target_name.lower()}
    except Exception:
        return set()


def _kill_pids(pids, expect_name):
    for pid in pids:
        try:
            if pid in _pids_by_name(expect_name):
                subprocess.run(
                    ["taskkill", "/F", "/PID", str(pid)],
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=5,
                )
        except Exception:
            pass


def cleanup_old_cache():
    cutoff = time.time() - 5 * 86400
    try:
        for root in (CACHE_DIR, SNAP_DIR):
            for name in os.listdir(root):
                p = os.path.join(root, name)
                try:
                    if os.path.isdir(p) and os.path.getmtime(p) < cutoff:
                        shutil.rmtree(p, ignore_errors=True)
                except Exception:
                    pass
    except Exception:
        pass


def file_key(path):
    st = os.stat(path)
    raw = f"{os.path.abspath(path)}|{st.st_size}|{st.st_mtime_ns}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32], st.st_mtime_ns, st.st_size


def convert_ppt_via_child(snap_path, pdf_path, timeout=75):
    before_p = _pids_by_name("powerpnt.exe")
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    exe = pyw if os.path.exists(pyw) else sys.executable
    log_handle = open(os.path.join(DATA_DIR, "ppt-child.log"), "ab")
    try:
        proc = subprocess.Popen(
            [exe, os.path.abspath(__file__), "--ppt-worker", snap_path, pdf_path],
            stdout=log_handle, stderr=log_handle,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        try:
            rc = proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            try:
                proc.kill()
            except Exception:
                pass
            time.sleep(0.5)
            new_p = _pids_by_name("powerpnt.exe") - before_p
            _kill_pids(new_p, "powerpnt.exe")
            raise TimeoutError("PowerPoint 转换超时（75 秒无响应）")
        if rc != 0 or not os.path.exists(pdf_path) or os.path.getsize(pdf_path) == 0:
            raise RuntimeError(f"PowerPoint 导出失败（退出码 {rc}）")
    finally:
        log_handle.close()


class ComWorker:
    def __init__(self):
        self.q = queue.Queue()
        self.thread = threading.Thread(target=self._run, name="word-com-worker", daemon=True)
        self.word = None
        self.word_pid = None
        self.word_ready = False
        self.word_prewarm_ms = None
        self.word_phase = "idle"
        self.shutdown_done = False

    def start(self):
        self.thread.start()

    def _run(self):
        import pythoncom
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        try:
            while True:
                item = self.q.get()
                if item is None:
                    break
                fn, args, kwargs, box = item
                try:
                    box["result"] = fn(*args, **kwargs)
                except Exception as e:
                    box["error"] = f"{type(e).__name__}: {e}"
                    box["trace"] = traceback.format_exc(limit=5)
                    log(f"job error: {box['error']}\n{box['trace']}")
                finally:
                    box["done"].set()
        finally:
            self._quit_word()
            pythoncom.CoUninitialize()

    def submit(self, fn, *args, timeout=90, **kwargs):
        box = {"done": threading.Event()}
        self.q.put((fn, args, kwargs, box))
        if not box["done"].wait(timeout):
            raise TimeoutError("Word 转换超时（文件可能过大或受密码保护）")
        if "error" in box:
            raise RuntimeError(box["error"])
        return box.get("result")

    def _quit_word(self):
        app = self.word
        self.word = None
        self.word_ready = False
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        self.word = None

    def shutdown(self):
        if self.shutdown_done:
            return
        self.shutdown_done = True
        self.q.put(None)
        self.thread.join(timeout=12)
        if self.thread.is_alive() and self.word_pid:
            _kill_pids({self.word_pid}, "winword.exe")

    def ensure_word(self):
        if self.word is not None:
            try:
                _ = self.word.Version
                self.word_ready = True
                return True
            except Exception:
                log("Word COM instance lost, recreating")
                try:
                    self.word.Quit()
                except Exception:
                    pass
                self.word = None
        self.word_phase = "prewarming"
        t0 = time.time()
        import win32com.client
        before_pids = _pids_by_name("winword.exe")
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3
        try:
            app.Options.UpdateLinksAtOpen = False
            app.Options.SaveNormalPrompt = False
        except Exception:
            pass
        self.word = app
        self.word_pid = None
        new_word_pids = _pids_by_name("winword.exe") - before_pids
        if new_word_pids:
            self.word_pid = next(iter(new_word_pids))
        self.word_prewarm_ms = round((time.time() - t0) * 1000)
        self.word_ready = True
        self.word_phase = "ready"
        log(f"Word prewarmed in {self.word_prewarm_ms} ms, pid={self.word_pid}")
        return True

    def convert_word_to_pdf(self, src_path, key):
        out_dir = os.path.join(CACHE_DIR, key)
        os.makedirs(out_dir, exist_ok=True)
        pdf_path = os.path.join(out_dir, "preview.pdf")
        meta_path = os.path.join(out_dir, "meta.json")
        if os.path.exists(pdf_path) and os.path.exists(meta_path):
            try:
                import pymupdf
                with pymupdf.open(pdf_path) as pdf:
                    page_count = pdf.page_count
                return {"key": key, "pageCount": page_count, "fromCache": True}
            except Exception:
                pass
        snap_dir = os.path.join(SNAP_DIR, key)
        os.makedirs(snap_dir, exist_ok=True)
        snap_path = os.path.join(snap_dir, "source" + os.path.splitext(src_path)[1].lower())
        shutil.copyfile(src_path, snap_path)
        self.ensure_word()
        doc = None
        try:
            doc = self.word.Documents.Open(snap_path, False, True, False)
            doc.ExportAsFixedFormat(pdf_path, 17)
        finally:
            if doc is not None:
                try:
                    doc.Close(SaveChanges=False)
                except Exception:
                    pass
        import pymupdf
        with pymupdf.open(pdf_path) as pdf:
            page_count = pdf.page_count
        json.dump({"source": src_path, "key": key, "createdAt": time.time()}, open(meta_path, "w", encoding="utf-8"))
        log(f"converted word {src_path} -> {page_count} pages")
        return {"key": key, "pageCount": page_count, "fromCache": False}


def convert_ppt_to_pdf_cached(src_path, key):
    out_dir = os.path.join(CACHE_DIR, key)
    os.makedirs(out_dir, exist_ok=True)
    pdf_path = os.path.join(out_dir, "preview.pdf")
    meta_path = os.path.join(out_dir, "meta.json")
    if os.path.exists(pdf_path) and os.path.exists(meta_path):
        try:
            import pymupdf
            with pymupdf.open(pdf_path) as pdf:
                page_count = pdf.page_count
            return {"key": key, "pageCount": page_count, "fromCache": True}
        except Exception:
            pass
    snap_dir = os.path.join(SNAP_DIR, key)
    os.makedirs(snap_dir, exist_ok=True)
    snap_path = os.path.join(snap_dir, "source" + os.path.splitext(src_path)[1].lower())
    shutil.copyfile(src_path, snap_path)
    if os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
        except Exception:
            pass
    convert_ppt_via_child(snap_path, pdf_path)
    import pymupdf
    with pymupdf.open(pdf_path) as pdf:
        page_count = pdf.page_count
    json.dump({"source": src_path, "key": key, "createdAt": time.time()}, open(meta_path, "w", encoding="utf-8"))
    log(f"converted ppt {src_path} -> {page_count} pages")
    return {"key": key, "pageCount": page_count, "fromCache": False}


COM = ComWorker()


class XlsxStore:
    def __init__(self, max_items=4):
        self.max_items = max_items
        self.items = {}
        self.lock = threading.Lock()

    def get(self, path):
        import openpyxl
        key, mtime_ns, size = file_key(path)
        with self.lock:
            ent = self.items.get(key)
            if ent is not None:
                ent["ts"] = time.time()
                return ent
        wb_val = openpyxl.load_workbook(path, read_only=False, data_only=True, keep_links=False)
        wb_raw = openpyxl.load_workbook(path, read_only=False, data_only=False, keep_links=False)
        ent = {"wb_val": wb_val, "wb_raw": wb_raw, "ts": time.time(), "mtime_ns": mtime_ns, "size": size, "path": path}
        with self.lock:
            self.items[key] = ent
            if len(self.items) > self.max_items:
                oldest = sorted(self.items.items(), key=lambda kv: kv[1]["ts"])[: len(self.items) - self.max_items]
                for k, _ in oldest:
                    self.items.pop(k, None)
        return ent

    def invalidate(self, path):
        try:
            key, _, _ = file_key(path)
            with self.lock:
                self.items.pop(key, None)
        except Exception:
            pass


XLSX_STORE = XlsxStore()


def color_hex(c):
    if c is None:
        return None
    try:
        if c.type == "rgb" and isinstance(c.rgb, str):
            rgb = c.rgb
            if len(rgb) == 8:
                rgb = rgb[2:]
            if len(rgb) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in rgb):
                return "#" + rgb.upper()
        if c.type == "theme":
            if c.theme == 0:
                return "#FFFFFF"
            if c.theme == 1:
                return "#000000"
    except Exception:
        pass
    return None


def format_value(v, num_fmt=""):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, datetime.datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if num_fmt and "%" in num_fmt:
            decimals = 0
            if "." in num_fmt:
                frac = num_fmt.split(".")[1].split("%")[0]
                decimals = len([ch for ch in frac if ch in "0#"])
            return f"{v * 100:.{decimals}f}%"
        if isinstance(v, float):
            if num_fmt and "0.00" in num_fmt:
                return f"{v:.2f}"
            return f"{round(v, 6):g}"
        return str(v)
    return str(v)


def is_default_cell(cell):
    try:
        return (
            (cell.font is None or (not cell.font.bold and not cell.font.italic))
            and (cell.fill is None or cell.fill.fill_type is None)
            and (cell.border is None or not (cell.border.top.style or cell.border.bottom.style or cell.border.left.style or cell.border.right.style))
            and (cell.alignment is None or (cell.alignment.horizontal is None and not cell.alignment.wrap_text))
        )
    except Exception:
        return True


def extract_style(cell, style_cache, style_list):
    f = cell.font
    fill = cell.fill
    al = cell.alignment
    bd = cell.border
    fg = None
    if fill is not None and fill.fill_type == "solid":
        fg = color_hex(fill.fgColor)
    fc = color_hex(f.color) if f else None
    has_border = bool(bd and (bd.top.style or bd.bottom.style or bd.left.style or bd.right.style))
    bd_color = None
    if has_border and bd.top and bd.top.color:
        bd_color = color_hex(bd.top.color)
    nf = cell.number_format or ""
    fs_pt = f.size if f and f.size else None
    sig = (
        bool(f.bold) if f else False, bool(f.italic) if f else False,
        fs_pt, fc, fg, al.horizontal if al else None, al.vertical if al else None,
        bool(al.wrap_text) if al else False, has_border, bd_color,
    )
    idx = style_cache.get(sig)
    if idx is not None:
        return idx
    obj = {
        "b": sig[0], "i": sig[1],
        "fs": round(fs_pt * 4 / 3) if fs_pt else None,
        "fc": fc, "bg": fg, "ha": sig[5], "va": sig[6],
        "wrap": sig[7], "bd": has_border, "bdc": bd_color,
    }
    idx = len(style_list)
    style_cache[sig] = idx
    style_list.append(obj)
    return idx


def openpyxl_col_to_idx(letters):
    if not letters:
        return 0
    n = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def get_xlsx_meta(path):
    ent = XLSX_STORE.get(path)
    wb = ent["wb_val"]
    sheets = []
    for i, name in enumerate(wb.sheetnames):
        ws = wb[name]
        fp = ws.freeze_panes
        freeze_row = 0
        freeze_col = 0
        if isinstance(fp, str) and fp:
            col_letters = "".join(ch for ch in fp if ch.isalpha())
            row_digits = "".join(ch for ch in fp if ch.isdigit())
            freeze_col = openpyxl_col_to_idx(col_letters)
            freeze_row = int(row_digits) - 1 if row_digits else 0
        col_widths = {}
        for letter, dim in ws.column_dimensions.items():
            if dim.width and dim.hidden is not True and len(letter) <= 2:
                idx = openpyxl_col_to_idx(letter)
                if 1 <= idx <= 80:
                    col_widths[str(idx)] = int(dim.width * 7 + 5)
        max_row = min(ws.max_row or 0, 100000)
        max_col = min(ws.max_column or 0, 80)
        sheets.append({
            "index": i,
            "name": name,
            "maxRow": max_row,
            "maxCol": max_col,
            "hidden": ws.sheet_state != "visible",
            "freezeRow": freeze_row,
            "freezeCol": freeze_col,
            "hasCharts": bool(getattr(ws, "_charts", [])),
            "hasImages": bool(getattr(ws, "_images", [])),
            "colWidths": col_widths,
        })
    return {
        "ok": True, "mode": "xlsx",
        "name": os.path.basename(path), "path": os.path.abspath(path),
        "mtimeNs": ent["mtime_ns"], "size": ent["size"],
        "sheets": sheets,
    }


def get_xlsx_rows(path, sheet_index, start_row, max_rows):
    ent = XLSX_STORE.get(path)
    wb_val = ent["wb_val"]
    wb_raw = ent["wb_raw"]
    if sheet_index < 0 or sheet_index >= len(wb_val.sheetnames):
        raise ValueError("sheetIndex 超出范围")
    name = wb_val.sheetnames[sheet_index]
    ws = wb_val[name]
    ws_raw = wb_raw[name]
    max_col = min(ws.max_column or 0, 80)
    start_row = max(1, int(start_row))
    max_rows = min(max(1, int(max_rows)), 1000)
    end_row = min(ws.max_row or 0, start_row + max_rows - 1)

    merges = []
    for mr in ws.merged_cells.ranges:
        if mr.max_row < start_row or mr.min_row > end_row:
            continue
        if mr.max_col > max_col and mr.min_col > max_col:
            continue
        merges.append({
            "r": mr.min_row, "c": mr.min_col,
            "rs": min(mr.max_row, end_row) - mr.min_row + 1,
            "cs": min(mr.max_col, max_col) - mr.min_col + 1,
        })

    style_cache = {}
    style_list = [{}]
    rows_out = []
    for r in range(start_row, end_row + 1):
        rd = ws.row_dimensions.get(r)
        hidden = bool(rd.hidden) if rd is not None else False
        height = rd.height if rd is not None else None
        cells = []
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            raw_cell = ws_raw.cell(r, c)
            raw_v = cell.value
            formula = None
            if isinstance(raw_cell.value, str) and raw_cell.value.startswith("="):
                formula = raw_cell.value
            v = format_value(raw_v, cell.number_format or "")
            if not v and formula:
                v = formula
            s_idx = 0 if is_default_cell(cell) else extract_style(cell, style_cache, style_list)
            if v or s_idx != 0 or formula:
                item = {"c": c, "v": v, "s": s_idx}
                if formula:
                    item["f"] = formula
                cells.append(item)
        if cells or height is not None:
            rows_out.append({"r": r, "hidden": hidden, "h": height, "cells": cells})

    has_more = end_row < (ws.max_row or 0)
    return {
        "ok": True, "sheetIndex": sheet_index, "sheetName": name,
        "startRow": start_row, "nextRow": end_row + 1, "hasMore": has_more,
        "rows": rows_out, "merges": merges, "styles": style_list, "maxCol": max_col,
    }


CHART_VIS_CACHE = {}


def _chart_title(ch):
    try:
        ps = ch.title.tx.rich.p
        texts = []
        for p in ps:
            for r in (p.r or []):
                if r.t:
                    texts.append(r.t)
        return "".join(texts) or "图表"
    except Exception:
        return "图表"


def _parse_ref(ref_str, cur_sheet):
    import openpyxl.utils
    s = str(ref_str)
    if "!" in s:
        sh_part, rng_part = s.rsplit("!", 1)
        sh_part = sh_part.strip("'").replace("''", "'")
    else:
        sh_part, rng_part = cur_sheet, s
    rng_part = rng_part.replace("$", "")
    min_c, min_r, max_c, max_r = openpyxl.utils.range_boundaries(rng_part)
    return sh_part, min_c, min_r, max_c, max_r


def render_xlsx_visuals(path, sheet_index):
    import matplotlib
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.font_manager import FontProperties
    import io

    font_prop = None
    for font_path in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"):
        if os.path.exists(font_path):
            font_prop = FontProperties(fname=font_path)
            break
    matplotlib.rcParams["axes.unicode_minus"] = False

    key, _, _ = file_key(path)
    cache_key = (key, int(sheet_index))
    with _VIS_LOCK:
        if cache_key in CHART_VIS_CACHE:
            return CHART_VIS_CACHE[cache_key]

    ent = XLSX_STORE.get(path)
    wb_val = ent["wb_val"]
    wb_raw = ent["wb_raw"]
    name = wb_val.sheetnames[int(sheet_index)]
    ws = wb_val[name]
    ws_raw = wb_raw[name]

    visuals = []
    charts = list(getattr(ws, "_charts", []) or [])[:4]
    for ch in charts:
        try:
            kind = type(ch).__name__
            cats = []
            series_list = []
            for s in ch.series:
                try:
                    title = None
                    if s.tx and s.tx.strRef:
                        _, c1, r1, _, r2 = _parse_ref(s.tx.strRef.f, name)
                        t_sh = wb_val[s.tx.strRef.f.split("!")[0].strip("'")] if "!" in s.tx.strRef.f else ws
                        title = t_sh.cell(r1, c1).value
                    elif s.tx and s.tx.v:
                        title = s.tx.v
                    if s.cat:
                        ref = s.cat.strRef.f if s.cat.strRef else (s.cat.numRef.f if s.cat.numRef else None)
                        if ref:
                            sh_part, c1, r1, c2, r2 = _parse_ref(ref, name)
                            src_ws = wb_val[sh_part] if sh_part in wb_val.sheetnames else ws
                            vals = []
                            for rr in range(r1, r2 + 1):
                                for cc in range(c1, c2 + 1):
                                    v = src_ws.cell(rr, cc).value
                                    if v is not None:
                                        vals.append(str(v))
                            if vals and not cats:
                                cats = vals
                    vals = []
                    if s.val and s.val.numRef:
                        sh_part, c1, r1, c2, r2 = _parse_ref(s.val.numRef.f, name)
                        src_ws = wb_val[sh_part] if sh_part in wb_val.sheetnames else ws
                        for rr in range(r1, r2 + 1):
                            for cc in range(c1, c2 + 1):
                                v = src_ws.cell(rr, cc).value
                                if isinstance(v, (int, float)):
                                    vals.append(float(v))
                    if vals:
                        series_list.append((str(title or f"系列{len(series_list)+1}"), vals))
                except Exception:
                    continue
            if not series_list:
                continue
            fig = Figure(figsize=(7.2, 3.8), dpi=130, tight_layout=True)
            FigureCanvasAgg(fig)
            ax = fig.add_subplot(111)
            n = len(series_list)
            n_pts = max(len(vals) for _, vals in series_list)
            labels = cats[:n_pts] if len(cats) >= n_pts else [str(i + 1) for i in range(n_pts)]
            if kind == "PieChart":
                vals = series_list[0][1]
                pie_labels = labels[:len(vals)]
                textprops = {"fontproperties": font_prop, "fontsize": 9} if font_prop else {"fontsize": 9}
                ax.pie(vals, labels=pie_labels, autopct="%1.1f%%", startangle=90, textprops=textprops)
                ax.set_aspect("equal")
            elif kind == "LineChart":
                for title, vals in series_list:
                    ax.plot(range(1, len(vals) + 1), vals, marker="o", label=title)
                ax.set_xticks(range(1, len(labels) + 1))
                ax.set_xticklabels(labels, fontsize=8, fontproperties=font_prop)
                ax.legend(prop=font_prop, fontsize=8) if font_prop else ax.legend(fontsize=8)
                ax.grid(True, alpha=0.25)
            else:
                x = list(range(n_pts))
                group_w = min(0.8, 0.85 / max(n, 1))
                for idx_s, (title, vals) in enumerate(series_list):
                    offset = (idx_s - (n - 1) / 2) * group_w
                    positions = [x[i] + offset for i in range(min(len(vals), n_pts))]
                    ax.bar(positions, vals[:n_pts], width=group_w * 0.92, label=title)
                ax.set_xticks(x)
                ax.set_xticklabels(labels, fontsize=8, fontproperties=font_prop)
                ax.legend(prop=font_prop, fontsize=8) if font_prop else ax.legend(fontsize=8)
                ax.grid(True, axis="y", alpha=0.25)
            if font_prop:
                ax.set_title(_chart_title(ch), fontproperties=font_prop, fontsize=12)
            else:
                ax.set_title(_chart_title(ch), fontsize=12)
            buf = io.BytesIO()
            fig.savefig(buf, format="png")
            png_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
            visuals.append({"kind": "chart", "title": _chart_title(ch), "pngBase64": png_b64})
        except Exception as e:
            log(f"chart render err: {e}")

    images = list(getattr(ws, "_images", []) or [])[:4]
    for img in images:
        try:
            raw = img._data()
            mime = "image/png"
            if raw[:3] == b"\xff\xd8\xff":
                mime = "image/jpeg"
            visuals.append({"kind": "image", "title": "嵌入图片", "pngBase64": base64.b64encode(raw).decode("ascii")})
        except Exception:
            pass

    payload = {"ok": True, "sheetIndex": int(sheet_index), "visuals": visuals}
    with _VIS_LOCK:
        if len(CHART_VIS_CACHE) > 16:
            CHART_VIS_CACHE.clear()
        CHART_VIS_CACHE[cache_key] = payload
    return payload


_VIS_LOCK = threading.Lock()


PDF_DOC_CACHE = {}
PDF_DOC_LOCK = threading.Lock()


def render_pdf_page(key, page_num, zoom):
    if not key or any(ch not in "0123456789abcdef" for ch in key) or len(key) != 32:
        raise ValueError("无效的预览标识")
    pdf_path = os.path.join(CACHE_DIR, key, "preview.pdf")
    if not os.path.exists(pdf_path):
        raise FileNotFoundError("预览缓存不存在或已过期，请刷新重新转换")
    import pymupdf
    with PDF_DOC_LOCK:
        ent = PDF_DOC_CACHE.get(key)
        if ent is None or ent["mtime"] != os.path.getmtime(pdf_path):
            if ent is not None:
                try:
                    ent["doc"].close()
                except Exception:
                    pass
            PDF_DOC_CACHE.clear()
            doc = pymupdf.open(pdf_path)
            ent = {"doc": doc, "mtime": os.path.getmtime(pdf_path), "lock": threading.Lock()}
            PDF_DOC_CACHE[key] = ent
    with ent["lock"]:
        doc = ent["doc"]
        page_num = max(1, min(int(page_num), doc.page_count))
        zoom = max(0.5, min(float(zoom), 3.5))
        page = doc.load_page(page_num - 1)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        png = pix.tobytes("png")
        return {
            "ok": True, "page": page_num, "pageCount": doc.page_count,
            "pngBase64": base64.b64encode(png).decode("ascii"),
            "width": pix.width, "height": pix.height, "zoom": zoom,
        }


def resolve_office_path(raw):
    import re
    from urllib.parse import unquote
    s = str(raw or "").strip().strip('"').strip("'")
    if s.startswith("file://"):
        s = unquote(s[7:])
    elif "://" not in s:
        s = unquote(s)
    s = re.sub(r":\d+(?:-\d+)?$", "", s)
    if not s:
        raise ValueError("空路径")
    ext = os.path.splitext(s)[1].lower()
    if ext not in ALL_EXTS:
        raise ValueError("不是可预览的 Office 文件后缀：" + ext)
    s_norm = os.path.normpath(s.replace("/", "\\"))
    candidates = []
    if os.path.isabs(s_norm) or (len(s_norm) >= 2 and s_norm[1] == ":") or s_norm.startswith("\\\\"):
        candidates.append(os.path.abspath(s_norm))
    else:
        roots = []
        try:
            proj_file = os.path.join(os.path.expanduser("~"), ".kimi-code", "projects.json")
            if os.path.exists(proj_file):
                pdata = json.load(open(proj_file, encoding="utf-8")).get("projects", {})
                items = sorted(pdata.values(), key=lambda it: str(it.get("last_opened_at", "")), reverse=True)
                for it in items:
                    r = it.get("root")
                    if r and os.path.isdir(r) and r not in roots:
                        roots.append(r)
        except Exception:
            pass
        for r in roots[:8]:
            for base in (r, os.path.dirname(r.rstrip("\\/"))):
                if base:
                    cand = os.path.normpath(os.path.join(base, s_norm))
                    if cand not in candidates:
                        candidates.append(cand)
        if not candidates:
            candidates.append(os.path.abspath(s_norm))
    for c in candidates:
        if os.path.isfile(c):
            return c

    if not os.path.isabs(s_norm) and not s_norm.startswith("\\\\"):
        target_name = os.path.basename(s_norm).lower()
        roots_to_scan = []
        for r in roots[:4]:
            if r not in roots_to_scan:
                roots_to_scan.append(r)
        skip_dirs = {".git", "node_modules", "__pycache__", ".venv", "venv", "$recycle.bin", "appdata"}
        matches = []
        visited = 0
        for base_root in roots_to_scan:
            for dirpath, dirnames, filenames in os.walk(base_root):
                visited += 1
                if visited > 6000:
                    break
                rel_depth = os.path.relpath(dirpath, base_root).count(os.sep)
                dirnames[:] = [d for d in dirnames if d.lower() not in skip_dirs and not d.startswith(".git") and rel_depth < 6]
                if target_name in (f.lower() for f in filenames):
                    matches.append(os.path.join(dirpath, target_name))
                    break
            if matches or visited > 6000:
                break
        if matches:
            return matches[0]

    raise FileNotFoundError("找不到文件：" + (candidates[0] if candidates else s))


def pick_file_dialog():
    result = {"path": None}

    def _run():
        try:
            import win32ui
            import win32con
            filter_str = (
                "Office 文档 (*.docx;*.doc;*.xlsx;*.pptx)|*.docx;*.doc;*.docm;*.xlsx;*.xls;*.xlsm;*.pptx;*.ppt|"
                "Word 文档 (*.docx;*.doc)|*.docx;*.doc;*.docm|"
                "Excel 工作簿 (*.xlsx;*.xls)|*.xlsx;*.xls;*.xlsm|"
                "PowerPoint (*.pptx;*.ppt)|*.pptx;*.ppt||"
            )
            dlg = win32ui.CreateFileDialog(win32con.OFN_FILEMUSTEXIST, None, None, 0, filter_str)
            dlg.SetTitle("选择要预览的 Office 文件")
            if dlg.DoModal() == win32con.IDOK:
                result["path"] = dlg.GetPathName()
        except Exception as e:
            result["error"] = str(e)

    t = threading.Thread(target=_run, daemon=True)
    t.start()
    t.join(timeout=120)
    if result.get("error"):
        raise RuntimeError(result["error"])
    return result["path"]


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        pass

    def _send_json(self, obj, status=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try:
            self.wfile.write(data)
        except Exception:
            pass

    def _guard(self):
        if self.headers.get("Origin"):
            self._send_json({"ok": False, "error": "禁止跨站来源调用"}, 403)
            return False
        if self.headers.get(PORT_HEADER) != "1":
            self._send_json({"ok": False, "error": "缺少调用标识"}, 403)
            return False
        return True

    def _read_body(self):
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        if length > 1024 * 1024:
            raise ValueError("请求体过大")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def _validate_path(self, path, exts=ALL_EXTS):
        if not path or not isinstance(path, str):
            raise ValueError("缺少文件路径")
        p = os.path.abspath(os.path.expanduser(path.strip().strip('"')))
        if not os.path.isfile(p):
            raise FileNotFoundError("文件不存在：" + p)
        ext = os.path.splitext(p)[1].lower()
        if ext not in exts:
            raise ValueError("不支持的文件类型：" + ext)
        if os.path.getsize(p) > 300 * 1024 * 1024:
            raise ValueError("文件超过 300MB 上限")
        return p, ext

    def do_GET(self):
        u = urlparse(self.path)
        try:
            if u.path == "/health":
                self._send_json({"ok": True, "app": APP_TAG})
                return
            if not self._guard():
                return
            if u.path == "/api/status":
                self._send_json({
                    "ok": True, "app": APP_TAG, "version": VERSION,
                    "wordReady": COM.word_ready, "wordPhase": COM.word_phase,
                    "wordPrewarmMs": COM.word_prewarm_ms, "wordPid": COM.word_pid,
                    "coreRunning": is_core_running(), "prewarmEnabled": PREWARM_WORD,
                    "port": self.server.server_address[1],
                })
            elif u.path == "/api/stat":
                p = parse_qs(u.query).get("path", [""])[0]
                p = os.path.abspath(os.path.expanduser(p))
                if not os.path.isfile(p):
                    self._send_json({"ok": True, "exists": False})
                else:
                    st = os.stat(p)
                    self._send_json({"ok": True, "exists": True, "mtimeNs": st.st_mtime_ns, "size": st.st_size})
            elif u.path == "/api/pdf/page":
                qs = parse_qs(u.query)
                key = qs.get("key", [""])[0]
                page = int(qs.get("page", ["1"])[0])
                zoom = float(qs.get("zoom", ["1.4"])[0])
                self._send_json(render_pdf_page(key, page, zoom))
            else:
                self._send_json({"ok": False, "error": "未知接口"}, 404)
        except Exception as e:
            self._send_json({"ok": False, "error": f"{type(e).__name__}: {e}"}, 400)

    def do_POST(self):
        u = urlparse(self.path)
        if not self._guard():
            return
        try:
            body = self._read_body()
            if u.path == "/api/open":
                p, ext = self._validate_path(body.get("path"))
                force = bool(body.get("force"))
                if ext in EXCEL_EXTS:
                    if force:
                        XLSX_STORE.invalidate(p)
                    self._send_json(get_xlsx_meta(p))
                    return
                key, mtime_ns, size = file_key(p)
                if force:
                    ent_pdf = PDF_DOC_CACHE.pop(key, None)
                    if ent_pdf is not None:
                        try:
                            with ent_pdf["lock"]:
                                ent_pdf["doc"].close()
                        except Exception:
                            pass
                    for fname in ("preview.pdf", "meta.json"):
                        fp = os.path.join(CACHE_DIR, key, fname)
                        if os.path.exists(fp):
                            try:
                                os.remove(fp)
                            except Exception:
                                pass
                if ext in WORD_EXTS:
                    res = COM.submit(COM.convert_word_to_pdf, p, key, timeout=120)
                elif ext in PPT_EXTS:
                    res = convert_ppt_to_pdf_cached(p, key)
                else:
                    raise ValueError("不支持的文件类型：" + ext)
                self._send_json({
                    "ok": True, "mode": "pdf",
                    "name": os.path.basename(p), "path": p, "ext": ext,
                    "key": res["key"], "pageCount": res["pageCount"],
                    "fromCache": res["fromCache"], "mtimeNs": mtime_ns, "size": size,
                })
            elif u.path == "/api/xlsx/rows":
                p, _ = self._validate_path(body.get("path"), EXCEL_EXTS)
                self._send_json(get_xlsx_rows(p, int(body.get("sheetIndex", 0)), int(body.get("startRow", 1)), int(body.get("maxRows", 120))))
            elif u.path == "/api/xlsx/visuals":
                p, _ = self._validate_path(body.get("path"), EXCEL_EXTS)
                self._send_json(render_xlsx_visuals(p, int(body.get("sheetIndex", 0))))
            elif u.path == "/api/xlsx/invalidate":
                p, _ = self._validate_path(body.get("path"), EXCEL_EXTS)
                XLSX_STORE.invalidate(p)
                with _VIS_LOCK:
                    CHART_VIS_CACHE.clear()
                self._send_json({"ok": True})
            elif u.path == "/api/resolve-file":
                self._send_json({"ok": True, "path": resolve_office_path(body.get("path"))})
            elif u.path == "/api/pick-file":
                chosen = pick_file_dialog()
                self._send_json({"ok": True, "path": chosen})
            elif u.path == "/api/open-external":
                p, _ = self._validate_path(body.get("path"))
                os.startfile(p)
                self._send_json({"ok": True})
            elif u.path == "/api/shutdown":
                self._send_json({"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
            else:
                self._send_json({"ok": False, "error": "未知接口"}, 404)
        except TimeoutError as e:
            self._send_json({"ok": False, "error": str(e)}, 504)
        except Exception as e:
            self._send_json({"ok": False, "error": f"{type(e).__name__}: {e}"}, 400)


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = False
    request_queue_size = 64

    def _handle_request_noblock(self):
        try:
            request, client_address = self.get_request()
        except OSError:
            time.sleep(0.05)
            return
        if self.verify_request(request, client_address):
            try:
                self.process_request(request, client_address)
            except Exception:
                self.handle_error(request, client_address)
                self.shutdown_request(request)
            except BaseException:
                self.shutdown_request(request)
                raise




def bind_server():
    for port in range(BASE_PORT, MAX_PORT + 1):
        try:
            srv = Server(("127.0.0.1", port), Handler)
            json.dump({"port": port, "pid": os.getpid(), "version": VERSION}, open(PORT_FILE, "w", encoding="utf-8"))
            return srv
        except OSError:
            continue
    return None


def prewarm_loop():
    if not PREWARM_WORD:
        COM.word_phase = "disabled"
        return
    COM.word_phase = "waiting-core"
    while not NOWAIT_CORE:
        if is_core_running():
            break
        time.sleep(5)
    try:
        COM.submit(COM.ensure_word, timeout=60)
    except Exception as e:
        log(f"initial Word prewarm failed: {e}")
        COM.word_phase = "failed"
    while True:
        time.sleep(60)
        try:
            if COM.word_ready:
                COM.submit(COM.ensure_word, timeout=30)
        except Exception as e:
            log(f"Word keepalive check failed: {e}")



def main():
    cleanup_old_cache()
    srv = bind_server()
    if srv is None:
        log("all preview ports occupied by other apps, exit")
        sys.exit(1)
    COM.start()
    threading.Thread(target=prewarm_loop, name="prewarm", daemon=True).start()
    log(f"office preview service listening on 127.0.0.1:{srv.server_address[1]} pid={os.getpid()}")

    def _cleanup():
        try:
            srv.server_close()
        except Exception:
            pass
        COM.shutdown()

    atexit.register(_cleanup)
    for sig in (signal.SIGINT, signal.SIGTERM):
        try:
            signal.signal(sig, lambda s, f: threading.Thread(target=srv.shutdown, daemon=True).start())
        except Exception:
            pass
    try:
        srv.serve_forever(poll_interval=0.5)
    finally:
        _cleanup()
        log("service stopped")


if __name__ == "__main__":
    main()
