# -*- coding: utf-8 -*-
"""
Batch Print - نافذة طباعة PDF كاملة (مثل Foxit/Acrobat) + توزيع الملفات على عدة طابعات.
المتطلبات (للتشغيل من الكود): pip install pymupdf pywin32 pillow
"""
import collections
import json
import math
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time

from PIL import Image, ImageDraw

try:
    import pymupdf as fitz
except Exception:
    try:
        import fitz
    except Exception:
        fitz = None

try:
    import win32gui
    import win32print
    import win32ui
    from PIL import ImageWin
    HAS_WIN, WIN_ERR = True, ""
except Exception as _e:
    HAS_WIN, WIN_ERR = False, repr(_e)

try:
    import pythoncom
    import win32com.client as win32client
    HAS_COM = True
except Exception:
    HAS_COM = False

try:
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import filedialog, messagebox, ttk
    from PIL import ImageTk
except Exception:
    tk = None

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:
    HAS_DND = False

MM = 25.4
OFFICE = {".doc": "word", ".docx": "word", ".rtf": "word", ".xls": "excel", ".xlsx": "excel",
          ".xlsm": "excel", ".ppt": "ppt", ".pptx": "ppt", ".pps": "ppt", ".ppsx": "ppt"}
EXTS = {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".xps", ".epub"} | set(OFFICE)

SUBSETS = {"All pages in range": "all", "Odd pages only": "odd", "Even pages only": "even"}
ORIENTS = {"Auto portrait/landscape": "auto", "Portrait": "portrait", "Landscape": "landscape"}
WHATS = {"Document": False, "Document and markups": True}
ORDERS = {"Horizontal": "h", "Horizontal Reversed": "hr", "Vertical": "v", "Vertical Reversed": "vr"}
BOOKS = {"Both sides": "both", "Front side only": "front", "Back side only": "back"}
DPIS = {"Draft (150 dpi)": 150, "Normal (200 dpi)": 200, "High (300 dpi)": 300, "Very high (600 dpi)": 600}


# ====================================================================
#  المحرك: اختيار الصفحات + التخطيط (Scale / Tile / Multiple / Booklet)
# ====================================================================
class Geo:
    """الورقة بالبكسل: W,H = الورقة كاملة، (l,t,r,b) = المنطقة القابلة للطباعة."""
    def __init__(self, W, H, l, t, r, b, dpi):
        self.W, self.H, self.l, self.t, self.r, self.b, self.dpi = W, H, l, t, r, b, dpi


def preview_geo(landscape, dpi, paper=(210, 297), margin_mm=5):
    w, h = paper
    if landscape:
        w, h = h, w
    px = lambda mm: mm / MM * dpi
    return Geo(px(w), px(h), px(margin_mm), px(margin_mm), px(w - margin_mm), px(h - margin_mm), dpi)


def parse_pages(text, n):
    out = []
    for part in re.split(r"[,\s;،]+", text.strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not m:
            raise ValueError("Bad page range: " + part)
        a = int(m.group(1))
        b = int(m.group(2) or a)
        step = 1 if b >= a else -1
        for p in range(a, b + step, step):
            if 1 <= p <= n:
                out.append(p - 1)
    return out


def select_pages(S, n, cur):
    if S["range"] in ("view", "page"):
        pages = [cur] if 0 <= cur < n else []
    elif S["range"] == "pages":
        pages = parse_pages(S["pages_text"], n)
    else:
        pages = list(range(n))
    if S["subset"] == "odd":
        pages = [p for p in pages if (p + 1) % 2 == 1]
    elif S["subset"] == "even":
        pages = [p for p in pages if (p + 1) % 2 == 0]
    if S["reverse"]:
        pages.reverse()
    return pages


def decide_landscape(sizes, pages, S):
    if S["orient"] == "landscape":
        return True
    if S["orient"] == "portrait":
        return False
    if S["handling"] == "booklet":
        return True
    if not pages:
        return False
    ls = sum(1 for p in pages if sizes[p][0] > sizes[p][1])
    return ls * 2 > len(pages)


def fit_in(size, rect, f, autorotate):
    """يضع الصفحة داخل مستطيل بأكبر مقاس ممكن ومتوسطة."""
    x0, y0, x1, y1 = rect
    aw, ah = x1 - x0, y1 - y0
    w, h = size
    s0 = min(aw / (w * f), ah / (h * f))
    s1 = min(aw / (h * f), ah / (w * f))
    rot = 90 if (autorotate and s1 > s0 * 1.0001) else 0
    s = s1 if rot else s0
    pw, ph = (h, w) if rot else (w, h)
    sc = f * s
    W, H = pw * sc, ph * sc
    return dict(rot=rot, sc=sc, x=x0 + (aw - W) / 2, y=y0 + (ah - H) / 2, w=W, h=H, clip=None)


def layout_scale(size, geo, S):
    f = geo.dpi / 72.0
    aw, ah = geo.r - geo.l, geo.b - geo.t
    w, h = size
    rot = 0
    if S["autorotate"]:
        s0 = min(aw / (w * f), ah / (h * f))
        s1 = min(aw / (h * f), ah / (w * f))
        rot = 90 if s1 > s0 * 1.0001 else 0
    pw, ph = (h, w) if rot else (w, h)
    fit = min(aw / (pw * f), ah / (ph * f))
    mode = S["scale_mode"]
    if mode == "fit":
        s = fit
    elif mode == "reduce":
        s = min(1.0, fit)
    elif mode == "custom":
        s = max(0.01, S["custom_pct"] / 100.0)
    else:
        s = 1.0
    sc = f * s
    W, H = pw * sc, ph * sc
    if S["autocenter"]:
        x, y = geo.l + (aw - W) / 2, geo.t + (ah - H) / 2
    else:
        x, y = geo.l, geo.t
    return dict(rot=rot, sc=sc, x=x, y=y, w=W, h=H, clip=None)


def build_sheets(sizes, pages, geo, S):
    """يرجع قائمة أوراق؛ كل ورقة = قائمة وضعيات صفحات {page,rot,sc,x,y,w,h,clip}."""
    if not pages:
        return []
    f = geo.dpi / 72.0
    aw, ah = geo.r - geo.l, geo.b - geo.t
    sheets = []
    h = S["handling"]

    if h == "tile":
        sc = f * max(0.05, S["tile_pct"] / 100.0)
        ov = S["tile_overlap_mm"] / MM * geo.dpi
        stepx, stepy = max(1.0, aw - ov), max(1.0, ah - ov)
        for p in pages:
            w, hh = sizes[p]
            W, H = w * sc, hh * sc
            cols = max(1, math.ceil((W - ov) / stepx - 1e-9))
            rows = max(1, math.ceil((H - ov) / stepy - 1e-9))
            for r in range(rows):
                for c in range(cols):
                    x0, y0 = c * stepx, r * stepy
                    x1, y1 = min(W, x0 + aw), min(H, y0 + ah)
                    sheets.append([dict(page=p, rot=0, sc=sc, x=geo.l, y=geo.t,
                                        w=x1 - x0, h=y1 - y0,
                                        clip=(x0 / sc, y0 / sc, x1 / sc, y1 / sc))])
        return sheets

    if h == "multi":
        n = S["multi_n"]
        w0, h0 = sizes[pages[0]]

        def score(cr):
            c, r = cr
            cw, ch = aw / c, ah / r
            a = min(cw / (w0 * f), ch / (h0 * f))
            b = min(cw / (h0 * f), ch / (w0 * f)) if S["autorotate"] else 0
            return max(a, b)
        c, r = max([(c, n // c) for c in range(1, n + 1) if n % c == 0], key=score)
        cw, ch = aw / c, ah / r
        for i in range(0, len(pages), n):
            sh = []
            for k, p in enumerate(pages[i:i + n]):
                if S["multi_order"] in ("h", "hr"):
                    row, col = divmod(k, c)
                else:
                    col, row = divmod(k, r)
                if S["multi_order"] in ("hr", "vr"):
                    col = c - 1 - col
                rect = (geo.l + col * cw, geo.t + row * ch,
                        geo.l + (col + 1) * cw, geo.t + (row + 1) * ch)
                pl = fit_in(sizes[p], rect, f, S["autorotate"])
                pl["page"] = p
                sh.append(pl)
            sheets.append(sh)
        return sheets

    if h == "booklet":
        pad = list(pages)
        while len(pad) % 4:
            pad.append(None)
        n = len(pad)
        cells = [(geo.l, geo.t, geo.l + aw / 2, geo.b), (geo.l + aw / 2, geo.t, geo.r, geo.b)]

        def side(a, b):
            sh = []
            for cell, p in zip(cells, (a, b)):
                if p is None:
                    continue
                pl = fit_in(sizes[p], cell, f, S["autorotate"])
                pl["page"] = p
                sh.append(pl)
            return sh
        for k in range(n // 4):
            front = side(pad[n - 1 - 2 * k], pad[2 * k])
            back = side(pad[2 * k + 1], pad[n - 2 - 2 * k])
            if S["booklet_sub"] in ("both", "front"):
                sheets.append(front)
            if S["booklet_sub"] in ("both", "back"):
                sheets.append(back)
        return sheets

    for p in pages:
        pl = layout_scale(sizes[p], geo, S)
        pl["page"] = p
        sheets.append([pl])
    return sheets


# ====================================================================
#  الرسم (Rendering)
# ====================================================================
def render_page(page, sc, clip, markups):
    kw = {}
    if clip:
        kw["clip"] = fitz.Rect(*clip)
    pix = page.get_pixmap(matrix=fitz.Matrix(sc, sc), alpha=False, annots=markups, **kw)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def draw_marks(draw, x, y, w, h, dpi):
    off, ln = 3 / MM * dpi, 6 / MM * dpi
    wd = max(1, int(dpi / 150))
    for cx, cy, dx, dy in ((x, y, -1, -1), (x + w, y, 1, -1), (x, y + h, -1, 1), (x + w, y + h, 1, 1)):
        draw.line([(cx + dx * off, cy), (cx + dx * (off + ln), cy)], fill="black", width=wd)
        draw.line([(cx, cy + dy * off), (cx, cy + dy * (off + ln))], fill="black", width=wd)


def render_sheet(doc, sheet, geo, S, page_renderer=None):
    page_renderer = page_renderer or render_page
    img = Image.new("RGB", (max(1, int(geo.W)), max(1, int(geo.H))), "white")
    draw = ImageDraw.Draw(img)
    for pl in sheet:
        tile = page_renderer(doc[pl["page"]], pl["sc"], pl["clip"], S["markups"])
        if pl["rot"]:
            tile = tile.rotate(-90, expand=True)
        img.paste(tile, (int(round(pl["x"])), int(round(pl["y"]))))
        if S["handling"] == "multi" and S["multi_border"]:
            draw.rectangle([pl["x"], pl["y"], pl["x"] + pl["w"], pl["y"] + pl["h"]],
                           outline="black", width=max(1, int(geo.dpi / 150)))
        if S["bleed"]:
            draw_marks(draw, pl["x"], pl["y"], pl["w"], pl["h"], geo.dpi)
    if S["bw"]:     # أبيض وأسود 1-bit: أصغر حجم وأسرع إرسال
        img = img.convert("L").point(lambda v: 255 if v > 160 else 0).convert("1")
    elif S["gray"]:
        img = img.convert("L")
    return img


# ====================================================================
#  الطباعة على ويندوز
# ====================================================================
def _ps_names(cmd):
    out = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", cmd],
        capture_output=True, text=True, timeout=30, stdin=subprocess.DEVNULL,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return [l.strip() for l in out.stdout.splitlines() if l.strip()]


def _registry_names():
    import winreg
    names, i = [], 0
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                        r"SYSTEM\CurrentControlSet\Control\Print\Printers") as k:
        while True:
            try:
                names.append(winreg.EnumKey(k, i))
                i += 1
            except OSError:
                break
    return sorted(names)


def list_printers(notes=None):
    """يجرّب 4 طرق بالترتيب ويسجل نتيجة كل طريقة في notes."""
    notes = notes if notes is not None else []
    methods = (
        ("pywin32", lambda: sorted({r[0] for r in win32print.EnumPrinters(2 | 4, None, 4)})),
        ("PowerShell", lambda: _ps_names("Get-Printer | Select-Object -ExpandProperty Name")),
        ("CIM", lambda: _ps_names("Get-CimInstance Win32_Printer | Select-Object -ExpandProperty Name")),
        ("Registry", _registry_names),
    )
    for label, fn in methods:
        if label == "pywin32" and not HAS_WIN:
            notes.append("pywin32 not loaded: " + WIN_ERR)
            continue
        try:
            names = fn()
            notes.append("%s: %d" % (label, len(names)))
            if names:
                return names
        except Exception as e:
            notes.append("%s: %r" % (label, e))
    return []


def default_printer():
    try:
        return win32print.GetDefaultPrinter()
    except Exception:
        return ""


def get_devmode(printer):
    hp = win32print.OpenPrinter(printer)
    try:
        return win32print.GetPrinter(hp, 2)["pDevMode"]
    finally:
        win32print.ClosePrinter(hp)


def printer_geo(dc, want_dpi):
    pdx = dc.GetDeviceCaps(88)
    dpi = min(pdx, want_dpi)
    k = dpi / float(pdx)
    pw, ph = dc.GetDeviceCaps(110), dc.GetDeviceCaps(111)
    ox, oy = dc.GetDeviceCaps(112), dc.GetDeviceCaps(113)
    hr, vr = dc.GetDeviceCaps(8), dc.GetDeviceCaps(10)
    geo = Geo(pw * k, ph * k, ox * k, oy * k, (ox + hr) * k, (oy + vr) * k, dpi)
    return geo, (pw, ph, ox, oy)


class PrinterError(Exception):
    """مشكلة في الطابعة نفسها (مش في الملف)."""


def _dev(fn, *a):
    try:
        return fn(*a)
    except Exception as e:
        raise PrinterError(str(e))


BAD_PRINTER = 0x2 | 0x8 | 0x10 | 0x80 | 0x1000 | 0x40000 | 0x100000 | 0x400000
BAD_JOB = 0x2 | 0x20 | 0x40 | 0x200 | 0x400
DONE_JOB = 0x80 | 0x100 | 0x1000


def check_printer_ready(printer):
    try:
        hp = win32print.OpenPrinter(printer)
    except Exception as e:
        raise PrinterError("cannot open printer: %s" % e)
    try:
        info = win32print.GetPrinter(hp, 2)
    except Exception as e:
        raise PrinterError("cannot read printer status: %s" % e)
    finally:
        win32print.ClosePrinter(hp)
    if info.get("Attributes", 0) & 0x400:
        raise PrinterError("printer is set to 'Use printer offline'")
    if info.get("Status", 0) & BAD_PRINTER:
        raise PrinterError("printer reports a problem (offline / paper out / error), status=0x%x" % info["Status"])


def wait_job(printer, jid, stop, failover, grace=25):
    """يستنى لحد ما الطابعة تخلص الشغل فعلًا (مش بس الإرسال للـ spooler)."""
    if not jid:
        return
    hp = _dev(win32print.OpenPrinter, printer)
    try:
        bad_since = None
        while not (stop is not None and stop.is_set()):
            jobs = [j for j in win32print.EnumJobs(hp, 0, 500, 1) if j["JobId"] == jid]
            if not jobs:
                return
            st = jobs[0]["Status"]
            if st & DONE_JOB:
                return
            if st & BAD_JOB:
                bad_since = bad_since or time.time()
                if failover and time.time() - bad_since > grace:
                    try:
                        win32print.SetJob(hp, jid, 0, None, 5)   # delete job
                    except Exception:
                        pass
                    raise PrinterError("printer stopped (paper out / offline / error)")
            else:
                bad_since = None
            time.sleep(2)
    finally:
        win32print.ClosePrinter(hp)


def print_job(printer, path, S, dm_store, cur_page, pages=None, wait=False, stop=None, check=False):
    if check:
        check_printer_ready(printer)
    doc = fitz.open(path)
    dc = None
    try:
        n = doc.page_count
        sizes = [(doc[i].rect.width, doc[i].rect.height) for i in range(n)]
        if pages is None:
            pages = select_pages(S, n, cur_page)
        if not pages:
            raise ValueError("no pages selected")
        landscape = decide_landscape(sizes, pages, S)

        dm = dm_store.get(printer)
        if dm is None:
            dm = get_devmode(printer)
        dm.Orientation = 2 if landscape else 1
        dm.Fields |= 0x1
        dm.Duplex = 1
        if S["duplex"]:
            dm.Duplex = 3 if (S["flip"] == "short" or S["handling"] == "booklet") else 2
        dm.Fields |= 0x1000
        dm.Copies = 1
        dm.Fields |= 0x100
        if S["gray"] or S["bw"]:
            dm.Color = 1
            dm.Fields |= 0x800
        if S["paper_by_pdf"]:
            try:
                a, b = sorted(sizes[pages[0]])
                dm.PaperSize = 256
                dm.PaperWidth = int(a / 72 * 254)
                dm.PaperLength = int(b / 72 * 254)
                dm.Fields |= 0x2 | 0x4 | 0x8
            except Exception:
                pass

        hdc = _dev(win32gui.CreateDC, "WINSPOOL", printer, dm)
        dc = win32ui.CreateDCFromHandle(hdc)
        geo, (pw, ph, ox, oy) = printer_geo(dc, S["dpi"])
        sheets = build_sheets(sizes, pages, geo, S)
        if S["duplex"] and len(sheets) % 2:
            sheets.append([])
        copies = S["copies"]
        if S["collate"] or S["duplex"]:
            seq = sheets * copies
        else:
            seq = [s for s in sheets for _ in range(copies)]

        jid = _dev(dc.StartDoc, os.path.basename(path))
        prev, dib = None, None
        for sh in seq:
            if stop is not None and stop.is_set():
                break
            if sh is not prev:
                dib = ImageWin.Dib(render_sheet(doc, sh, geo, S))
                prev = sh
            _dev(dc.StartPage)
            dib.draw(dc.GetHandleOutput(), (-ox, -oy, pw - ox, ph - oy))
            _dev(dc.EndPage)
        _dev(dc.EndDoc)
    finally:
        try:
            if dc is not None:
                dc.DeleteDC()
        except Exception:
            pass
        doc.close()
    if wait:
        wait_job(printer, jid if isinstance(jid, int) and jid > 0 else None, stop, check)


def distribute(files, printers, mode):
    plan = {p: [] for p in printers}
    n = len(printers)
    if mode == "rr":
        for i, f in enumerate(files):
            plan[printers[i % n]].append(f)
    else:
        size, extra, start = len(files) // n, len(files) % n, 0
        for i, p in enumerate(printers):
            end = start + size + (1 if i < extra else 0)
            plan[p] = files[start:end]
            start = end
    return plan


def chunk_list(seq, parts):
    parts = max(1, parts)
    size, extra = divmod(len(seq), parts)
    out, start = [], 0
    for i in range(parts):
        end = start + size + (1 if i < extra else 0)
        out.append(seq[start:end])
        start = end
    return out


def convert_office(path, outdir):
    """يحوّل Word / Excel / PowerPoint إلى PDF عن طريق Microsoft Office."""
    kind = OFFICE[os.path.splitext(path)[1].lower()]
    src = os.path.abspath(path)
    out = os.path.join(outdir, "doc_%d.pdf" % int(time.time() * 1000))
    app = None
    try:
        if kind == "word":
            app = win32client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            d = app.Documents.Open(src, False, True)
            d.ExportAsFixedFormat(out, 17)
            d.Close(False)
        elif kind == "excel":
            app = win32client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            wb = app.Workbooks.Open(src, 0, True)
            wb.ExportAsFixedFormat(0, out)
            wb.Close(False)
        else:
            app = win32client.DispatchEx("PowerPoint.Application")
            p = app.Presentations.Open(src, -1, 0, 0)
            p.SaveAs(out, 32)
            p.Close()
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
    if not os.path.exists(out):
        raise RuntimeError("conversion produced no file")
    return out


class Runner:
    """يوزع الشغل على الطابعات: ثابت / ذكي (حسب السرعة) / مع نقل تلقائي لو طابعة وقفت."""

    def __init__(self, S, items, printers, cur, stop, emit, dm_store, print_fn=None, count_pages=None):
        self.S, self.items, self.printers, self.cur = S, items, printers, cur
        self.stop, self.emit, self.dm_store = stop, emit, dm_store
        self.print_fn = print_fn or print_job
        self.count_pages = count_pages or self._count_pages
        self.lock = threading.Lock()
        self.st = {"pending": 0, "alive": len(printers), "ok": 0, "fail": 0}
        self.rescue, self.shared = queue.Queue(), queue.Queue()

    @staticmethod
    def _count_pages(path):
        d = fitz.open(path)
        try:
            return d.page_count
        finally:
            d.close()

    @staticmethod
    def pages_label(pages):
        if not pages:
            return ""
        a, b = pages[0] + 1, pages[-1] + 1
        if len(pages) == abs(b - a) + 1:
            return " [p.%d-%d]" % (min(a, b), max(a, b))
        return " [%d pages]" % len(pages)

    @staticmethod
    def job(path, name, pages=None):
        return {"path": path, "name": name, "pages": pages, "tries": 0}

    def build(self):
        S, printers = self.S, self.printers
        n = len(printers)
        own = {p: [] for p in printers}
        split_pages = S["split"] == "pages" and n > 1
        if split_pages and S["handling"] == "booklet":
            self.emit("Note: a booklet can't be split by pages, so files are distributed whole.")
            split_pages = False
        if split_pages:
            per = S["multi_n"] if S["handling"] == "multi" else 1
            unit = max(1, per) * (2 if S["duplex"] else 1)
            for path, name in self.items:
                try:
                    pages = select_pages(S, self.count_pages(path), self.cur)
                except Exception as e:
                    self.emit("FAIL %s: %s" % (name, e))
                    continue
                if not pages:
                    self.emit("FAIL %s: no pages selected" % name)
                    continue
                groups = [pages[i:i + unit] for i in range(0, len(pages), unit)]
                if S["smart"]:
                    for part in chunk_list(groups, min(len(groups), n * 4)):
                        pg = [p for g in part for p in g]
                        if pg:
                            self.shared.put(self.job(path, name, pg))
                else:
                    parts = chunk_list(groups, n) if S["dist_mode"] == "chunk" else [groups[k::n] for k in range(n)]
                    for k, part in enumerate(parts):
                        pg = [p for g in part for p in g]
                        if pg:
                            own[printers[k]].append(self.job(path, name, pg))
        else:
            jobs = [self.job(p, nm) for p, nm in self.items]
            if S["smart"]:
                for j in jobs:
                    self.shared.put(j)
            else:
                own = distribute(jobs, printers, S["dist_mode"])
        self.st["pending"] = sum(len(v) for v in own.values()) + self.shared.qsize()
        return own

    def run(self):
        own = self.build()
        if self.st["pending"] == 0:
            return self.st
        threads = [threading.Thread(target=self.worker, args=(p, own[p]), daemon=True) for p in self.printers]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        self.emit("Summary: %d printed, %d failed" % (self.st["ok"], self.st["fail"]))
        return self.st

    def _fail(self, n=1):
        with self.lock:
            self.st["fail"] += n
            self.st["pending"] -= n

    def worker(self, printer, own):
        S, st = self.S, self.st
        items = collections.deque(own)
        wait = S["smart"] or S["failover"]
        done = 0
        tile = lambda txt: self.emit(("tile", printer, txt))

        def take():
            if items:
                return items.popleft()
            for qq in (self.rescue, self.shared):
                try:
                    return qq.get_nowait()
                except queue.Empty:
                    pass
            return None

        tile("waiting")
        while not self.stop.is_set():
            job = take()
            if job is None:
                if S["failover"]:
                    with self.lock:
                        pend = st["pending"]
                    if pend > 0:
                        time.sleep(0.5)
                        continue
                break
            label = job["name"] + self.pages_label(job["pages"])
            tile("printing...")
            try:
                self.print_fn(printer, job["path"], S, self.dm_store, self.cur, pages=job["pages"],
                              wait=wait, stop=self.stop, check=S["failover"])
                done += 1
                with self.lock:
                    st["ok"] += 1
                    st["pending"] -= 1
                self.emit("OK   %s -> %s" % (label, printer))
                tile("%d done" % done)
            except PrinterError as e:
                self.emit("PRINTER PROBLEM (%s): %s" % (printer, e))
                if not S["failover"]:
                    self._fail()
                    self.emit("FAIL %s -> %s" % (label, printer))
                    continue
                job["tries"] += 1
                moved = [job] + list(items)
                items.clear()
                with self.lock:
                    st["alive"] -= 1
                    alive = st["alive"]
                tile("stopped")
                if alive > 0:
                    for r in moved:
                        self.rescue.put(r)
                    self.emit("%d file(s) moved from %s to the other printers" % (len(moved), printer))
                else:
                    left = len(moved)
                    for qq in (self.rescue, self.shared):
                        while True:
                            try:
                                qq.get_nowait()
                                left += 1
                            except queue.Empty:
                                break
                    self._fail(left)
                    self.emit("All printers stopped: %d file(s) not printed" % left)
                return
            except Exception as e:
                self._fail()
                self.emit("FAIL %s -> %s: %s" % (label, printer, e))
        tile("%d done" % done if done else "idle")



CHOICES = {
    "subset": list(SUBSETS), "orient": list(ORIENTS), "what": list(WHATS), "multi_order": list(ORDERS),
    "booklet_sub": list(BOOKS), "dpi": list(DPIS), "range": ["view", "page", "all", "pages"],
    "handling": ["scale", "tile", "multi", "booklet"], "scale_mode": ["none", "fit", "reduce", "custom"],
    "flip": ["long", "short"], "split": ["files", "pages"], "dist_mode": ["rr", "chunk"],
    "multi_n": ["2", "4", "6", "9", "16"],
}


def settings_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "BatchPrinter", "settings.json")


def load_settings():
    try:
        with open(settings_path(), encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def save_settings(d):
    try:
        p = settings_path()
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def clean_saved(vars_):
    """يتخلص من أي قيمة محفوظة غير صالحة، ومن نطاق الصفحات المكتوب يدويًا."""
    out = {}
    for k, val in (vars_ or {}).items():
        if k == "pages_text":
            continue
        if k in CHOICES and val not in CHOICES[k]:
            continue
        if k == "range" and val == "pages":
            val = "all"
        out[k] = val
    return out

# ====================================================================
#  الواجهة
# ====================================================================
if tk is not None:
    BaseTk = TkinterDnD.Tk if HAS_DND else tk.Tk
    THEMES = {
        "White": dict(BG="#ffffff", FIELD="#ffffff", BORDER="#c4c4c4", BTN="#efefef", FG="#111111", FG2="#555555",
                      SEL="#000000", SELFG="#ffffff", CANVAS="#e6e6e6", TROUGH="#e3e3e3", ACTIVE="#dcdcdc",
                      PRESSED="#c9c9c9", TILE="#ffffff", TILEBORDER="#b5b5b5", TILESUB="#d0d0d0",
                      GO="#000000", GOACTIVE="#333333", DARK=0),
        "Black": dict(BG="#121212", FIELD="#262626", BORDER="#3d3d3d", BTN="#2d2d2d", FG="#ececec", FG2="#9aa0a6",
                      SEL="#2f6fdb", SELFG="#ffffff", CANVAS="#0a0a0a", TROUGH="#262626", ACTIVE="#3a3a3a",
                      PRESSED="#454545", TILE="#1e1e1e", TILEBORDER="#4a4a4a", TILESUB="#d0d0d0",
                      GO="#2f6fdb", GOACTIVE="#4b86ec", DARK=1),
    }
    SIZES = {"Small": 8, "Normal": 9, "Large": 11, "Extra large": 13}

    class IconBtn(tk.Canvas):
        """زرار أيقونة صغير مرسوم بالكود (لون الثيم / الترس)."""

        def __init__(self, master, kind, command, app):
            super().__init__(master, width=26, height=26, highlightthickness=0, cursor="hand2")
            self.kind, self.app, self.hover = kind, app, False
            self.bind("<Button-1>", lambda e: command())
            self.bind("<Enter>", lambda e: self._h(True))
            self.bind("<Leave>", lambda e: self._h(False))
            self.redraw()

        def _h(self, on):
            self.hover = on
            self.redraw()

        def redraw(self):
            P = self.app.pal
            fg, bg = P["FG"], (P["ACTIVE"] if self.hover else P["BG"])
            self.config(bg=bg)
            self.delete("all")
            if self.kind == "theme":
                self.create_oval(5, 5, 21, 21, outline=fg, width=2)
                self.create_arc(5, 5, 21, 21, start=90, extent=180, style="pieslice", fill=fg, outline=fg)
            else:
                pts = []
                for i in range(8):
                    for off, r in ((-17, 8.2), (-10, 11.5), (10, 11.5), (17, 8.2)):
                        ang = math.radians(i * 45 + off)
                        pts += [13 + r * math.cos(ang), 13 + r * math.sin(ang)]
                self.create_polygon(pts, fill=fg, outline=fg)
                self.create_oval(9.5, 9.5, 16.5, 16.5, fill=bg, outline=bg)

    class App(BaseTk):
        def __init__(self):
            super().__init__()
            self.title("Print")
            self.cfg = load_settings()
            self.theme = self.cfg.get("theme") if self.cfg.get("theme") in THEMES else "White"
            self.size_name = self.cfg.get("ui_size") if self.cfg.get("ui_size") in SIZES else "Normal"
            self.protocol("WM_DELETE_WINDOW", self.on_close)
            self.files, self.dm_store = [], {}
            self.q = queue.Queue()
            self.stop, self.running = None, False
            self.doc, self.sizes, self.cur, self.note = None, [], 1, ""
            self.photo, self._after = None, None
            self.sel = set(x for x in self.cfg.get("sel", []) if isinstance(x, str))
            self.tiles, self.printers, self._cols = {}, [], 0
            self.tile = 100
            self.f_bold = tkfont.Font(weight="bold", size=9)
            self.f_small = tkfont.Font(size=8)
            self.apply_theme()
            self._make_vars()
            self.defaults = {k: var.get() for k, var in self.v.items()}
            self._build()
            self._restore_vars()
            self._bind_keys()
            self.apply_scale(self.size_name)
            self.load_printers()
            self._restore_geometry()
            self.v["handling"].trace_add("write", lambda *a: self._show_handling())
            self._show_handling()
            for var in self.v.values():
                var.trace_add("write", lambda *a: self.schedule_preview())
            self.after(150, self._drain)
            self.schedule_preview()
            if HAS_DND:
                for w in (self, self.lb_files):
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._on_drop)
            if len(sys.argv) > 1:      # ملفات مسحوبة على أيقونة الـ exe
                self.add_paths(sys.argv[1:])
            problems = []
            if fitz is None:
                problems.append("PyMuPDF is missing")
            if not HAS_WIN:
                problems.append("pywin32 failed to load: " + WIN_ERR)
            if problems:
                self.log.insert("end", "; ".join(problems))
                messagebox.showwarning("Printing unavailable", "\n".join(problems))

        # ---------- الثيم (White / Black)
        def apply_theme(self, name=None):
            if name:
                self.theme = name
            P = self.pal = THEMES[self.theme]
            self.configure(bg=P["BG"])
            st = ttk.Style(self)
            st.theme_use("clam")
            st.configure(".", background=P["BG"], foreground=P["FG"], fieldbackground=P["FIELD"],
                         bordercolor=P["BORDER"], lightcolor=P["BORDER"], darkcolor=P["BORDER"],
                         troughcolor=P["TROUGH"], focuscolor=P["BG"], insertcolor=P["FG"])
            st.configure("TLabelframe", background=P["BG"], bordercolor=P["BORDER"],
                         lightcolor=P["BORDER"], darkcolor=P["BORDER"])
            st.configure("TLabelframe.Label", background=P["BG"], foreground=P["FG2"])
            st.configure("TButton", background=P["BTN"], foreground=P["FG"], bordercolor=P["BORDER"], padding=4)
            st.map("TButton", background=[("active", P["ACTIVE"]), ("pressed", P["PRESSED"])])
            st.configure("Go.TButton", background=P["GO"], foreground="#ffffff", bordercolor=P["GO"], padding=6)
            st.map("Go.TButton", background=[("active", P["GOACTIVE"]), ("disabled", "#8a8a8a")],
                   foreground=[("disabled", "#eeeeee")])
            for w in ("TCheckbutton", "TRadiobutton"):
                st.configure(w, background=P["BG"], foreground=P["FG"], indicatorcolor=P["FIELD"],
                             indicatorbackground=P["FIELD"])
                st.map(w, background=[("active", P["BG"])], indicatorcolor=[("selected", P["SEL"])],
                       indicatorbackground=[("selected", P["SEL"])])
            st.configure("TEntry", fieldbackground=P["FIELD"], foreground=P["FG"], insertcolor=P["FG"])
            st.configure("TSpinbox", fieldbackground=P["FIELD"], foreground=P["FG"], arrowcolor=P["FG"],
                         background=P["BTN"])
            st.configure("TCombobox", fieldbackground=P["FIELD"], background=P["BTN"], foreground=P["FG"],
                         arrowcolor=P["FG"], selectbackground=P["FIELD"], selectforeground=P["FG"])
            st.map("TCombobox", fieldbackground=[("readonly", P["FIELD"])], foreground=[("readonly", P["FG"])],
                   selectbackground=[("readonly", P["FIELD"])], selectforeground=[("readonly", P["FG"])])
            st.configure("Seg.Toolbutton", background=P["BTN"], foreground=P["FG"], bordercolor=P["BORDER"],
                         anchor="center", justify="center", padding=(4, 6), relief="flat")
            st.map("Seg.Toolbutton", background=[("selected", P["SEL"]), ("active", P["ACTIVE"])],
                   foreground=[("selected", P["SELFG"])])
            for k, val in (("*TCombobox*Listbox.background", P["FIELD"]), ("*TCombobox*Listbox.foreground", P["FG"]),
                           ("*TCombobox*Listbox.selectBackground", P["SEL"]),
                           ("*TCombobox*Listbox.selectForeground", P["SELFG"]),
                           ("*TCombobox*Listbox.font", "TkDefaultFont"),
                           ("*Listbox.background", P["FIELD"]), ("*Listbox.foreground", P["FG"]),
                           ("*Listbox.selectBackground", P["SEL"]), ("*Listbox.selectForeground", P["SELFG"]),
                           ("*Listbox.highlightThickness", 1), ("*Listbox.highlightBackground", P["BORDER"]),
                           ("*Listbox.highlightColor", P["BORDER"]), ("*Listbox.borderWidth", 0),
                           ("*Listbox.activeStyle", "none")):
                self.option_add(k, val)
            self._recolor()
            self._titlebar()

        def _walk(self, w):
            for c in w.winfo_children():
                yield c
                yield from self._walk(c)

        def _recolor(self):
            """يعيد تلوين العناصر الموجودة فعلًا عند تبديل الثيم."""
            if not hasattr(self, "log"):
                return
            P = self.pal
            for lb in (self.lb_files, self.log):
                lb.config(bg=P["FIELD"], fg=P["FG"], selectbackground=P["SEL"], selectforeground=P["SELFG"],
                          highlightbackground=P["BORDER"], highlightcolor=P["BORDER"])
            self.canvas.config(bg=P["CANVAS"])
            self.slider.config(bg=P["BG"], fg=P["FG"], troughcolor=P["TROUGH"], activebackground=P["SEL"])
            self.tile_area.config(bg=P["BG"])
            for b in getattr(self, "icons", []):
                b.redraw()
            for n in self.tiles:
                self.paint_tile(n)
            for w in self._walk(self):
                if w.winfo_class() == "TCombobox":
                    try:
                        pd = self.tk.call("ttk::combobox::PopdownWindow", str(w))
                        self.tk.call(str(pd) + ".f.l", "configure", "-background", P["FIELD"],
                                     "-foreground", P["FG"], "-selectbackground", P["SEL"],
                                     "-selectforeground", P["SELFG"])
                    except tk.TclError:
                        pass
            self.schedule_preview()

        def _titlebar(self):
            try:
                import ctypes
                self.update_idletasks()
                hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
                ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, 20, ctypes.byref(ctypes.c_int(self.pal["DARK"])), 4)
            except Exception:
                pass

        def _tip(self, w, text):
            tip = {"w": None}

            def show(e):
                hide(e)
                t = tk.Toplevel(w)
                t.wm_overrideredirect(True)
                t.geometry("+%d+%d" % (e.x_root + 12, e.y_root + 16))
                tk.Label(t, text=text, bg="#ffffe0", fg="#000000", relief="solid", borderwidth=1,
                         padx=4, pady=1).pack()
                tip["w"] = t

            def hide(e):
                if tip["w"] is not None:
                    try:
                        tip["w"].destroy()
                    except tk.TclError:
                        pass
                    tip["w"] = None
            w.bind("<Enter>", show, add="+")
            w.bind("<Leave>", hide, add="+")
            w.bind("<Button-1>", hide, add="+")

        def toggle_theme(self):
            new = "Black" if self.theme == "White" else "White"
            self.v_theme.set(new)
            self.set_theme(new)

        def open_settings(self):
            if getattr(self, "_dlg", None) is not None:
                try:
                    self._dlg.lift()
                    return
                except tk.TclError:
                    pass
            d = self._dlg = tk.Toplevel(self)
            d.title("Settings")
            d.configure(bg=self.pal["BG"])
            d.transient(self)
            d.resizable(False, False)

            def close():
                self._dlg = None
                d.destroy()
            d.protocol("WM_DELETE_WINDOW", close)
            f = ttk.Frame(d, padding=14)
            f.pack(fill="both", expand=True)
            ttk.Label(f, text="Theme").grid(row=0, column=0, sticky="w")
            tf = ttk.Frame(f)
            tf.grid(row=0, column=1, sticky="w", padx=10)
            for name in THEMES:
                ttk.Radiobutton(tf, text=name, variable=self.v_theme, value=name,
                                command=lambda: (self.set_theme(self.v_theme.get()),
                                                 d.configure(bg=self.pal["BG"]))).pack(side="left", padx=6)
            ttk.Label(f, text="UI size").grid(row=1, column=0, sticky="w", pady=(10, 0))
            sf = ttk.Frame(f)
            sf.grid(row=1, column=1, sticky="w", padx=10, pady=(10, 0))
            for name in SIZES:
                ttk.Radiobutton(sf, text=name, variable=self.v_size, value=name,
                                command=lambda: self.set_size(self.v_size.get())).pack(side="left", padx=6)
            ttk.Label(f, text="Your options are saved automatically in:").grid(
                row=2, column=0, columnspan=2, sticky="w", pady=(14, 0))
            ttk.Label(f, text=settings_path(), wraplength=420).grid(row=3, column=0, columnspan=2, sticky="w")
            bf = ttk.Frame(f)
            bf.grid(row=4, column=0, columnspan=2, sticky="e", pady=(14, 0))
            ttk.Button(bf, text="Open folder", command=self._open_settings_folder).pack(side="left", padx=4)
            ttk.Button(bf, text="Reset all settings", command=self.reset_settings).pack(side="left", padx=4)
            ttk.Button(bf, text="Close", command=close).pack(side="left", padx=4)

        def _open_settings_folder(self):
            try:
                folder = os.path.dirname(settings_path())
                os.makedirs(folder, exist_ok=True)
                os.startfile(folder)
            except Exception as e:
                messagebox.showinfo("Settings folder", str(e))

        def reset_settings(self):
            if not messagebox.askyesno("Reset settings", "Reset all options to their defaults?"):
                return
            for k, val in self.defaults.items():
                if k == "printer":
                    continue
                try:
                    self.v[k].set(val)
                except Exception:
                    pass
            self.sel = set()
            for n in self.tiles:
                self.paint_tile(n)
            self.v_theme.set("White")
            self.set_theme("White")
            self.set_size("Normal")
            self.save_now()

        def set_theme(self, name):
            self.apply_theme(name)
            self.save_now()

        # ---------- حفظ واسترجاع الإعدادات
        def collect_settings(self):
            vars_ = {}
            for k, var in self.v.items():
                try:
                    vars_[k] = var.get()
                except Exception:
                    pass
            return {"vars": vars_, "ui_size": self.size_name, "theme": self.theme,
                    "sel": sorted(self.sel), "geometry": self.geometry()}

        def save_now(self):
            try:
                save_settings(self.collect_settings())
            except Exception:
                pass

        def _restore_vars(self):
            for k, val in clean_saved(self.cfg.get("vars")).items():
                if k in self.v:
                    try:
                        self.v[k].set(val)
                    except Exception:
                        pass

        def _restore_geometry(self):
            m = re.fullmatch(r"(\d+)x(\d+)([+-]\d+)([+-]\d+)", self.cfg.get("geometry") or "")
            if not m:
                return
            w, h, x, y = (int(g) for g in m.groups())
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            if w < 700 or h < 450:
                return
            w, h = min(w, sw), min(h, sh - 40)
            x, y = max(0, min(x, sw - 150)), max(0, min(y, sh - 150))
            self.geometry("%dx%d+%d+%d" % (w, h, x, y))

        def on_close(self):
            self.save_now()
            self.destroy()

        def set_size(self, name):
            self.apply_scale(name)
            self.save_now()

        # ---------- التحكم في حجم الواجهة
        def apply_scale(self, name):
            sz = SIZES[name]
            self.size_name = name
            sc = sz / 9.0
            for fn in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont", "TkCaptionFont",
                       "TkSmallCaptionFont", "TkIconFont", "TkTooltipFont", "TkFixedFont"):
                try:
                    tkfont.nametofont(fn).configure(size=sz)
                except tk.TclError:
                    pass
            self.f_bold.configure(size=sz)
            self.f_small.configure(size=max(7, sz - 1))
            self.canvas.config(width=int(250 * sc), height=int(330 * sc))
            self._build_tiles()
            self.update_idletasks()
            w = min(self.winfo_reqwidth(), self.winfo_screenwidth() - 20)
            h = min(self.winfo_reqheight(), self.winfo_screenheight() - 70)
            self.geometry("%dx%d+10+10" % (w, h))
            self.v_size.set(name)
            self.schedule_preview()

        def _size_step(self, d):
            names = list(SIZES)
            i = max(0, min(len(names) - 1, names.index(self.size_name) + d))
            self.set_size(names[i])

        def _bind_keys(self):
            for k in ("<Control-equal>", "<Control-plus>", "<Control-KP_Add>"):
                self.bind(k, lambda e: self._size_step(1))
            for k in ("<Control-minus>", "<Control-KP_Subtract>"):
                self.bind(k, lambda e: self._size_step(-1))
            self.bind("<Control-0>", lambda e: self.set_size("Normal"))
            self.bind("<Control-MouseWheel>", lambda e: self._size_step(1 if e.delta > 0 else -1))

        # ---------- المتغيرات
        def _make_vars(self):
            S, B, I = tk.StringVar, tk.BooleanVar, tk.IntVar
            self.v_size = S(value=self.size_name)
            self.v_theme = S(value=self.theme)
            self.v = dict(
                printer=S(), copies=I(value=1), collate=B(value=True), gray=B(), bw=B(),
                dpi=S(value="Normal (200 dpi)"), bleed=B(),
                range=S(value="all"), pages_text=S(), subset=S(value="All pages in range"), reverse=B(),
                handling=S(value="scale"), scale_mode=S(value="fit"), custom_pct=S(value="100"),
                paper_by_pdf=B(), tile_pct=S(value="100"), tile_overlap=S(value="5"),
                multi_n=S(value="2"), multi_order=S(value="Horizontal"), multi_border=B(value=True),
                booklet_sub=S(value="Both sides"),
                duplex=B(value=True), flip=S(value="long"), autorotate=B(value=True),
                autocenter=B(value=True), orient=S(value="Auto portrait/landscape"),
                what=S(value="Document"),
                split=S(value="files"), dist_mode=S(value="rr"), smart=B(), failover=B())

        def settings(self):
            g = lambda k: self.v[k].get()

            def num(k, d):
                try:
                    return float(str(g(k)).replace(",", "."))
                except Exception:
                    return d
            try:
                copies = max(1, int(g("copies")))
            except Exception:
                copies = 1
            return dict(
                copies=copies, collate=g("collate"), gray=g("gray"), bw=g("bw"),
                dpi=DPIS.get(g("dpi"), 200), bleed=g("bleed"),
                range=g("range"), pages_text=g("pages_text"), subset=SUBSETS[g("subset")], reverse=g("reverse"),
                handling=g("handling"), scale_mode=g("scale_mode"), custom_pct=num("custom_pct", 100),
                paper_by_pdf=g("paper_by_pdf"), tile_pct=num("tile_pct", 100),
                tile_overlap_mm=max(0, num("tile_overlap", 5)),
                multi_n=int(num("multi_n", 2)), multi_order=ORDERS[g("multi_order")],
                multi_border=g("multi_border"), booklet_sub=BOOKS[g("booklet_sub")],
                duplex=g("duplex"), flip=g("flip"), autorotate=g("autorotate"), autocenter=g("autocenter"),
                orient=ORIENTS[g("orient")], markups=WHATS[g("what")],
                split=g("split"), dist_mode=g("dist_mode"), smart=g("smart"), failover=g("failover"))

        # ---------- البناء
        def _build(self):
            v = self.v
            self.columnconfigure(0, weight=1)
            self.rowconfigure(1, weight=1)

            top = ttk.LabelFrame(self)
            top.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 4))
            ttk.Label(top, text="Name:").grid(row=0, column=0, sticky="e", padx=4, pady=3)
            self.cb = ttk.Combobox(top, textvariable=v["printer"], state="readonly", width=40)
            self.cb.grid(row=0, column=1, sticky="w")
            ttk.Button(top, text="Properties", command=self.open_props).grid(row=0, column=2, padx=6)
            ttk.Button(top, text="Refresh", command=self.load_printers).grid(row=0, column=3)
            ttk.Checkbutton(top, text="Print as grayscale", variable=v["gray"]).grid(row=0, column=4, padx=10)
            ttk.Checkbutton(top, text="Black & white (fastest)", variable=v["bw"]).grid(row=0, column=5, padx=6)
            ttk.Checkbutton(top, text="Bleed Marks", variable=v["bleed"]).grid(row=0, column=6, padx=6)
            ttk.Label(top, text="Copies:").grid(row=1, column=0, sticky="e", padx=4, pady=3)
            ttk.Spinbox(top, from_=1, to=999, textvariable=v["copies"], width=6).grid(row=1, column=1, sticky="w")
            ttk.Checkbutton(top, text="Collate", variable=v["collate"]).grid(row=1, column=2)
            ttk.Label(top, text="Send as image:").grid(row=1, column=4, sticky="e", padx=4)
            ttk.Combobox(top, textvariable=v["dpi"], values=list(DPIS), state="readonly",
                         width=18).grid(row=1, column=5, sticky="w", padx=6)
            top.columnconfigure(7, weight=1)
            ib = ttk.Frame(top)
            ib.grid(row=0, column=7, rowspan=2, sticky="ne", padx=(0, 4), pady=2)
            b_theme = IconBtn(ib, "theme", self.toggle_theme, self)
            b_gear = IconBtn(ib, "gear", self.open_settings, self)
            b_theme.pack(side="left", padx=2)
            b_gear.pack(side="left", padx=2)
            self.icons = [b_theme, b_gear]
            self._tip(b_theme, "Switch white / black")
            self._tip(b_gear, "Settings")

            main = ttk.Frame(self)
            main.grid(row=1, column=0, sticky="nsew")
            main.rowconfigure(0, weight=1)
            main.columnconfigure(0, weight=2)
            main.columnconfigure(1, weight=1)
            main.columnconfigure(2, weight=1)

            # ---- المعاينة
            pv = ttk.LabelFrame(main, text="Preview")
            pv.grid(row=0, column=0, sticky="nsew", padx=(8, 4), pady=4)
            pv.rowconfigure(3, weight=1)
            pv.columnconfigure(1, weight=1)
            self.lb_zoom = ttk.Label(pv, text="Zoom:")
            self.lb_doc = ttk.Label(pv, text="Document:")
            self.lb_paper = ttk.Label(pv, text="Paper:")
            for i, w in enumerate((self.lb_zoom, self.lb_doc, self.lb_paper)):
                w.grid(row=i, column=0, columnspan=3, sticky="w", padx=6)
            self.canvas = tk.Canvas(pv, width=250, height=330, bg=self.pal["CANVAS"], highlightthickness=0)
            self.canvas.grid(row=3, column=0, columnspan=3, padx=6, pady=6, sticky="nsew")
            self.canvas.bind("<Configure>", lambda e: self.schedule_preview())
            ttk.Button(pv, text="<", width=3, command=lambda: self.step(-1)).grid(row=4, column=0)
            self.slider = tk.Scale(pv, from_=1, to=1, orient="horizontal", showvalue=0, bg=self.pal["BG"],
                                   fg=self.pal["FG"], troughcolor=self.pal["TROUGH"], highlightthickness=0, bd=0,
                                   activebackground=self.pal["SEL"], command=lambda x: self.set_page(int(float(x))))
            self.slider.grid(row=4, column=1, sticky="ew")
            ttk.Button(pv, text=">", width=3, command=lambda: self.step(1)).grid(row=4, column=2)
            self.lb_page = ttk.Label(pv, text="Page 0 of 0")
            self.lb_page.grid(row=5, column=0, columnspan=3, pady=(0, 6))

            # ---- العمود الأوسط
            mid = ttk.Frame(main)
            mid.grid(row=0, column=1, sticky="nsew", padx=4, pady=4)
            mid.columnconfigure(0, weight=1)

            rg = ttk.LabelFrame(mid, text="Print Range")
            rg.grid(row=0, column=0, sticky="ew")
            ttk.Radiobutton(rg, text="Current view", variable=v["range"], value="view").grid(row=0, column=0, sticky="w")
            ttk.Radiobutton(rg, text="Current page", variable=v["range"], value="page").grid(row=1, column=0, sticky="w")
            ttk.Radiobutton(rg, text="All pages", variable=v["range"], value="all").grid(row=2, column=0, sticky="w")
            ttk.Radiobutton(rg, text="Pages:", variable=v["range"], value="pages").grid(row=3, column=0, sticky="w")
            e = ttk.Entry(rg, textvariable=v["pages_text"], width=22)
            e.grid(row=3, column=1, sticky="w")
            e.bind("<KeyRelease>", lambda ev: v["range"].set("pages"))
            ttk.Label(rg, text="Sample: 1,5-9,12").grid(row=4, column=1, sticky="w")
            ttk.Label(rg, text="Subset:").grid(row=5, column=0, sticky="e", pady=3)
            ttk.Combobox(rg, textvariable=v["subset"], values=list(SUBSETS), state="readonly",
                         width=20).grid(row=5, column=1, sticky="w")
            ttk.Checkbutton(rg, text="Reverse pages", variable=v["reverse"]).grid(row=6, column=0, columnspan=2, sticky="w")

            ph = ttk.LabelFrame(mid, text="Print Handling")
            ph.grid(row=1, column=0, sticky="ew", pady=4)
            tb = ttk.Frame(ph)
            tb.grid(row=0, column=0, sticky="ew", pady=3, padx=2)
            for i, (t, val) in enumerate((("Scale", "scale"), ("Tile Large\nPages", "tile"),
                                          ("Multiple Pages\nPer Sheet", "multi"), ("Booklet", "booklet"))):
                ttk.Radiobutton(tb, text=t, variable=v["handling"], value=val, style="Seg.Toolbutton",
                                width=12).grid(row=0, column=i, padx=1, sticky="nsew")
            self.hf = ttk.Frame(ph)
            self.hf.grid(row=1, column=0, sticky="ew", padx=4, pady=4)
            self.panels = {}
            f = ttk.Frame(self.hf)
            for i, (t, val) in enumerate((("None", "none"), ("Fit to printer margins", "fit"),
                                          ("Reduce to printer margins", "reduce"), ("Custom scale", "custom"))):
                ttk.Radiobutton(f, text=t, variable=v["scale_mode"], value=val).grid(row=i, column=0, sticky="w")
            ttk.Entry(f, textvariable=v["custom_pct"], width=6).grid(row=3, column=1, sticky="w")
            ttk.Label(f, text="%").grid(row=3, column=2, sticky="w")
            ttk.Checkbutton(f, text="Choose paper source by PDF page size",
                            variable=v["paper_by_pdf"]).grid(row=4, column=0, columnspan=3, sticky="w")
            self.panels["scale"] = f
            f = ttk.Frame(self.hf)
            ttk.Label(f, text="Tile scale:").grid(row=0, column=0, sticky="e", pady=3)
            ttk.Entry(f, textvariable=v["tile_pct"], width=6).grid(row=0, column=1, sticky="w")
            ttk.Label(f, text="%").grid(row=0, column=2, sticky="w")
            ttk.Label(f, text="Overlap:").grid(row=1, column=0, sticky="e", pady=3)
            ttk.Entry(f, textvariable=v["tile_overlap"], width=6).grid(row=1, column=1, sticky="w")
            ttk.Label(f, text="mm").grid(row=1, column=2, sticky="w")
            self.panels["tile"] = f
            f = ttk.Frame(self.hf)
            ttk.Label(f, text="Pages per sheet:").grid(row=0, column=0, sticky="e", pady=3)
            ttk.Combobox(f, textvariable=v["multi_n"], values=["2", "4", "6", "9", "16"], state="readonly",
                         width=6).grid(row=0, column=1, sticky="w")
            ttk.Label(f, text="Page Order:").grid(row=1, column=0, sticky="e", pady=3)
            ttk.Combobox(f, textvariable=v["multi_order"], values=list(ORDERS), state="readonly",
                         width=20).grid(row=1, column=1, sticky="w")
            ttk.Checkbutton(f, text="Print Page Border", variable=v["multi_border"]).grid(row=2, column=0, columnspan=2, sticky="w")
            self.panels["multi"] = f
            f = ttk.Frame(self.hf)
            ttk.Label(f, text="Booklet subset:").grid(row=0, column=0, sticky="e", pady=3)
            ttk.Combobox(f, textvariable=v["booklet_sub"], values=list(BOOKS), state="readonly",
                         width=18).grid(row=0, column=1, sticky="w")
            ttk.Label(f, text="(duplex uses flip on short edge)").grid(row=1, column=0, columnspan=2, sticky="w")
            self.panels["booklet"] = f
            for p in self.panels.values():
                p.grid(row=0, column=0, sticky="w")

            # ---- العمود الأيمن
            rt = ttk.Frame(main)
            rt.grid(row=0, column=2, sticky="nsew", padx=(4, 8), pady=4)
            rt.columnconfigure(0, weight=1)

            fl = ttk.LabelFrame(rt, text="Files  (PDF, images, Word, Excel, PowerPoint)")
            fl.grid(row=0, column=0, sticky="ew")
            fl.columnconfigure(0, weight=1)
            self.lb_files = tk.Listbox(fl, height=5, exportselection=False)
            self.lb_files.grid(row=0, column=0, columnspan=4, sticky="ew", padx=4, pady=4)
            self.lb_files.bind("<<ListboxSelect>>", self._on_file_select)
            for i, (t, c) in enumerate((("Add Files", self.add_files), ("Add Folder", self.add_folder),
                                        ("Remove", self.remove_sel), ("Clear", self.clear))):
                ttk.Button(fl, text=t, command=c, width=10).grid(row=1, column=i, padx=2, pady=(0, 4))

            dp = ttk.LabelFrame(rt)
            dp.grid(row=1, column=0, sticky="ew", pady=4)
            ttk.Checkbutton(dp, text="Print on both sides of paper", variable=v["duplex"]).grid(row=0, column=0, sticky="w")
            ttk.Radiobutton(dp, text="Flip on long edge", variable=v["flip"], value="long").grid(row=1, column=0, sticky="w", padx=18)
            ttk.Radiobutton(dp, text="Flip on short edge", variable=v["flip"], value="short").grid(row=2, column=0, sticky="w", padx=18)
            ttk.Checkbutton(dp, text="Auto-Rotate", variable=v["autorotate"]).grid(row=3, column=0, sticky="w", padx=18)
            ttk.Checkbutton(dp, text="Auto-Center", variable=v["autocenter"]).grid(row=4, column=0, sticky="w")

            of = ttk.LabelFrame(rt, text="Orientation")
            of.grid(row=2, column=0, sticky="ew")
            ttk.Combobox(of, textvariable=v["orient"], values=list(ORIENTS), state="readonly",
                         width=26).grid(padx=6, pady=4, sticky="w")
            wf = ttk.LabelFrame(rt, text="Print What")
            wf.grid(row=3, column=0, sticky="ew", pady=4)
            ttk.Combobox(wf, textvariable=v["what"], values=list(WHATS), state="readonly",
                         width=26).grid(padx=6, pady=4, sticky="w")

            # ---- الطابعات (مربعات جنب بعض) + خيارات التوزيع
            pr = ttk.LabelFrame(self, text="Printers")
            pr.grid(row=2, column=0, sticky="ew", padx=8, pady=4)
            pr.columnconfigure(0, weight=1)
            h1 = ttk.Frame(pr)
            h1.grid(row=0, column=0, sticky="ew", padx=4, pady=(2, 0))
            ttk.Label(h1, text="Click printers to select them (none selected = use the printer in 'Name'). "
                               "Double-click = printer properties.").pack(side="left")
            ttk.Button(h1, text="Clear selection", command=self._clear_tiles).pack(side="right", padx=2)
            ttk.Button(h1, text="Select all printers", command=self._select_all_tiles).pack(side="right", padx=2)
            h2 = ttk.Frame(pr)
            h2.grid(row=1, column=0, sticky="ew", padx=4)
            ttk.Label(h2, text="Split by:").pack(side="left")
            ttk.Radiobutton(h2, text="Files", variable=v["split"], value="files").pack(side="left", padx=4)
            ttk.Radiobutton(h2, text="Pages of each file", variable=v["split"], value="pages").pack(side="left", padx=4)
            ttk.Label(h2, text="    Order:").pack(side="left")
            ttk.Radiobutton(h2, text="Round-robin", variable=v["dist_mode"], value="rr").pack(side="left", padx=4)
            ttk.Radiobutton(h2, text="Equal chunks", variable=v["dist_mode"], value="chunk").pack(side="left", padx=4)
            h3 = ttk.Frame(pr)
            h3.grid(row=2, column=0, sticky="ew", padx=4)
            ttk.Checkbutton(h3, text="Smart distribution (next file goes to the first free printer)",
                            variable=v["smart"]).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(h3, text="Auto-failover (if a printer stops, move its files to the others)",
                            variable=v["failover"]).pack(side="left")
            self.tile_area = tk.Frame(pr, bg=self.pal["BG"], height=30)
            self.tile_area.grid(row=3, column=0, sticky="ew", padx=4, pady=(4, 6))
            self.tile_area.bind("<Configure>", lambda e: self.relayout_tiles())

            # ---- أسفل: السجل + الأزرار
            bt = ttk.Frame(self)
            bt.grid(row=3, column=0, sticky="ew", padx=8, pady=(0, 8))
            bt.columnconfigure(0, weight=1)
            self.log = tk.Listbox(bt, height=4)
            self.log.grid(row=0, column=0, sticky="ew", padx=(0, 8))
            self.btn_print = ttk.Button(bt, text="OK  (Print)", style="Go.TButton", width=14, command=self.on_print)
            self.btn_print.grid(row=0, column=1, padx=4)
            ttk.Button(bt, text="Stop", width=8, command=self.on_stop).grid(row=0, column=2, padx=4)
            ttk.Button(bt, text="Close", width=8, command=self.on_close).grid(row=0, column=3, padx=4)

        def _show_handling(self):
            for k, p in self.panels.items():
                if k == self.v["handling"].get():
                    p.grid()
                else:
                    p.grid_remove()

        # ---------- الطابعات (مربعات)
        def load_printers(self):
            notes = []
            self.printers = list_printers(notes)
            self.cb["values"] = self.printers
            dp, cur = default_printer(), self.v["printer"].get()
            self.v["printer"].set(cur if cur in self.printers else
                                  (dp if dp in self.printers else (self.printers[0] if self.printers else "")))
            self.sel &= set(self.printers)
            self._build_tiles()
            self.log.insert("end", "Printers found: %d  [%s]" % (len(self.printers), " | ".join(notes)))
            if not self.printers:
                messagebox.showinfo("No printers found", "\n".join(notes))

        def _tile_text(self, n):
            t = self.tiles[n]
            shown = n if len(n) <= 24 else n[:23] + "…"
            return shown + ("   " + t["status"] if t["status"] else "")

        def _build_tiles(self):
            P = self.pal
            for t in self.tiles.values():
                t["f"].destroy()
            self.tiles = {}
            isz = max(14, int(16 * SIZES[self.size_name] / 9.0))
            for name in self.printers:
                f = tk.Frame(self.tile_area, bg=P["TILE"], cursor="hand2", highlightthickness=1,
                             highlightbackground=P["TILEBORDER"], highlightcolor=P["TILEBORDER"])
                cv = tk.Canvas(f, width=isz, height=int(isz * 0.75), bg=P["TILE"], highlightthickness=0)
                cv.pack(side="left", padx=(6, 3), pady=3)
                lb = tk.Label(f, text="", bg=P["TILE"], fg=P["FG"], padx=0, pady=2)
                lb.pack(side="left", padx=(0, 8))
                self.tiles[name] = dict(f=f, cv=cv, lb=lb, status="")
                lb.config(text=self._tile_text(name))
                for w in (f, cv, lb):
                    w.bind("<Button-1>", lambda e, n=name: self.toggle_tile(n))
                    w.bind("<Double-Button-1>", lambda e, n=name: self.open_props(n))
                    self._tip(w, name)
                self.paint_tile(name)
            self.relayout_tiles(force=True)

        def paint_tile(self, n):
            P = self.pal
            t = self.tiles[n]
            on = n in self.sel
            bg, fg = (P["SEL"], P["SELFG"]) if on else (P["TILE"], P["FG"])
            edge = P["SEL"] if on else P["TILEBORDER"]
            t["f"].config(bg=bg, highlightbackground=edge, highlightcolor=edge)
            t["lb"].config(bg=bg, fg=fg)
            cv = t["cv"]
            w, h = int(cv.cget("width")), int(cv.cget("height"))
            cv.config(bg=bg)
            cv.delete("all")
            cv.create_rectangle(w * 0.25, 0, w * 0.75, h * 0.4, outline=fg, fill=bg)
            cv.create_rectangle(0, h * 0.35, w - 1, h * 0.8, outline=fg, fill=fg)
            cv.create_rectangle(w * 0.2, h * 0.6, w * 0.8, h - 1, outline=fg, fill=bg)

        def set_tile_status(self, n, text):
            if n in self.tiles:
                self.tiles[n]["status"] = text
                self.tiles[n]["lb"].config(text=self._tile_text(n))
                self.relayout_tiles()

        def toggle_tile(self, n):
            if n in self.sel:
                self.sel.discard(n)
            else:
                self.sel.add(n)
            self.paint_tile(n)

        def _select_all_tiles(self):
            self.sel = set(self.printers)
            for n in self.tiles:
                self.paint_tile(n)

        def _clear_tiles(self):
            self.sel = set()
            for n in self.tiles:
                self.paint_tile(n)

        def relayout_tiles(self, force=False):
            """يرصّ أزرار الطابعات جنب بعض وينزل لسطر جديد لما العرض يخلص."""
            if getattr(self, "_laying", False):
                return
            names = [n for n in self.printers if n in self.tiles]
            if not names:
                self.tile_area.config(height=1)
                return
            self._laying = True
            try:
                W = self.tile_area.winfo_width()
                if W < 60:
                    return
                self.tile_area.update_idletasks()
                sizes = [(self.tiles[n]["f"].winfo_reqwidth(), self.tiles[n]["f"].winfo_reqheight()) for n in names]
                key = (W, tuple(sizes))
                if key == getattr(self, "_tw", None) and not force:
                    return
                self._tw = key
                gap, x, y, rowh = 6, 0, 0, 0
                for n, (w, h) in zip(names, sizes):
                    if x and x + w > W:
                        x, y, rowh = 0, y + rowh + gap, 0
                    self.tiles[n]["f"].place(x=x, y=y)
                    x += w + gap
                    rowh = max(rowh, h)
                self.tile_area.config(height=y + rowh + 2)
            finally:
                self._laying = False

        def open_props(self, printer=None):
            printer = printer or self.v["printer"].get()
            if not (HAS_WIN and printer):
                return
            try:
                hp = win32print.OpenPrinter(printer)
                try:
                    dm = self.dm_store.get(printer) or win32print.GetPrinter(hp, 2)["pDevMode"]
                    if win32print.DocumentProperties(self.winfo_id(), hp, printer, dm, dm, 8 | 2 | 4) == 1:
                        self.dm_store[printer] = dm
                finally:
                    win32print.ClosePrinter(hp)
            except Exception as e:
                messagebox.showerror("Properties", str(e))

        # ---------- ملفات
        def add_paths(self, paths):
            added = 0
            for p in paths:
                p = os.path.abspath(p)
                items = [os.path.join(p, n) for n in sorted(os.listdir(p))] if os.path.isdir(p) else [p]
                for f in items:
                    if (os.path.isfile(f) and os.path.splitext(f)[1].lower() in EXTS
                            and not os.path.basename(f).startswith("~$") and f not in self.files):
                        self.files.append(f)
                        added += 1
            if added:
                self._refresh_files()
            return added

        def _on_drop(self, event):
            self.add_paths(self.tk.splitlist(event.data))
            return event.action

        def add_files(self):
            pats = " ".join("*" + e for e in sorted(EXTS))
            self.add_paths(filedialog.askopenfilenames(filetypes=[("Supported files", pats)]))

        def add_folder(self):
            d = filedialog.askdirectory()
            if d:
                self.add_paths([d])

        def remove_sel(self):
            for i in reversed(self.lb_files.curselection()):
                del self.files[i]
            self._refresh_files()

        def clear(self):
            self.files = []
            self._refresh_files()

        def _refresh_files(self):
            self.lb_files.delete(0, "end")
            for f in self.files:
                self.lb_files.insert("end", os.path.basename(f))
            if self.files:
                self.lb_files.selection_set(0)
                self.load_doc(self.files[0])
            else:
                self.load_doc(None)

        def _on_file_select(self, ev):
            sel = self.lb_files.curselection()
            if sel and sel[0] < len(self.files):
                self.load_doc(self.files[sel[0]])

        def selected_file(self):
            sel = self.lb_files.curselection()
            return self.files[sel[0]] if sel else (self.files[0] if self.files else None)

        # ---------- المعاينة
        def load_doc(self, path):
            if self.doc:
                try:
                    self.doc.close()
                except Exception:
                    pass
            self.doc, self.sizes, self.cur, self.note = None, [], 1, ""
            if path and os.path.splitext(path)[1].lower() in OFFICE:
                self.note = "Office file: preview isn't available (it is converted to PDF when printing)"
            elif path and fitz:
                try:
                    self.doc = fitz.open(path)
                    self.sizes = [(self.doc[i].rect.width, self.doc[i].rect.height)
                                  for i in range(self.doc.page_count)]
                except Exception as e:
                    self.log.insert("end", "Cannot open %s: %s" % (os.path.basename(path), e))
            self.slider.config(from_=1, to=max(1, len(self.sizes)))
            self.slider.set(1)
            self.schedule_preview()

        def set_page(self, n):
            self.cur = n
            self.schedule_preview()

        def step(self, d):
            n = len(self.sizes)
            if n:
                self.slider.set(min(n, max(1, self.cur + d)))

        def schedule_preview(self):
            if self._after:
                self.after_cancel(self._after)
            self._after = self.after(120, self.refresh_preview)

        def refresh_preview(self):
            self._after = None
            S = self.settings()
            n = len(self.sizes)
            self.lb_page.config(text="Page %d of %d" % (min(self.cur, n) if n else 0, n))
            pages = []
            if self.doc and n:
                try:
                    pages = select_pages(S, n, min(self.cur, n) - 1)
                except ValueError:
                    pages = []
            land = decide_landscape(self.sizes, pages, S) if pages else False
            Wmm, Hmm = (297, 210) if land else (210, 297)
            cw, ch = max(120, self.canvas.winfo_width()), max(160, self.canvas.winfo_height())
            dpi = min((cw - 12) / (Wmm / MM), (ch - 12) / (Hmm / MM))
            geo = preview_geo(land, dpi)
            img, zoom = Image.new("RGB", (int(geo.W), int(geo.H)), "white"), ""
            if pages and self.doc:
                cur = min(self.cur, n) - 1
                for sh in build_sheets(self.sizes, pages, geo, S):
                    if any(p["page"] == cur for p in sh):
                        try:
                            img = render_sheet(self.doc, sh, geo, S).convert("RGB")
                        except Exception:
                            pass
                        pl = [p for p in sh if p["page"] == cur][0]
                        zoom = "%.2f%%" % (pl["sc"] / (dpi / 72.0) * 100)
                        break
            ImageDraw.Draw(img).rectangle([0, 0, img.width - 1, img.height - 1], outline="#444444")
            self.photo = ImageTk.PhotoImage(img)
            self.canvas.delete("all")
            self.canvas.create_image(cw // 2, ch // 2, image=self.photo)
            if self.note:
                self.canvas.create_text(cw // 2, ch // 2, text=self.note, fill=self.pal["FG"], width=cw - 40, justify="center")
            self.lb_zoom.config(text="Zoom:   " + zoom)
            if n:
                w, h = self.sizes[min(self.cur, n) - 1]
                self.lb_doc.config(text="Document:   %.1f x %.1f cm" % (w / 72 * 2.54, h / 72 * 2.54))
            else:
                self.lb_doc.config(text="Document:")
            self.lb_paper.config(text="Paper:   %.1f x %.1f cm" % (Wmm / 10, Hmm / 10))

        # ---------- الطباعة
        def on_print(self):
            if self.running:
                return
            if not (fitz and HAS_WIN):
                messagebox.showwarning("Print", "pymupdf / pywin32 not installed")
                return
            if not self.files:
                messagebox.showwarning("Print", "Add files first")
                return
            self.save_now()
            S = self.settings()
            files = list(self.files)
            if S["range"] in ("view", "page"):
                sf = self.selected_file()
                files = [sf] if sf else []
            printers = [p for p in self.printers if p in self.sel]
            if not printers and self.v["printer"].get():
                printers = [self.v["printer"].get()]
            if not printers:
                messagebox.showwarning("Print", "Choose a printer")
                return
            self.log.delete(0, "end")
            for n in list(self.tiles):
                self.set_tile_status(n, "")
            self.stop, self.running = threading.Event(), True
            self.btn_print.config(state="disabled")
            cur = min(self.cur, max(1, len(self.sizes))) - 1
            threading.Thread(target=self._run, args=(S, files, printers, cur, self.stop), daemon=True).start()

        def on_stop(self):
            if self.running and self.stop:
                self.stop.set()
                self.log.insert("end", "Stopping after the current file...")

        def _run(self, S, files, printers, cur, stop):
            tmp, com = None, False
            try:
                items = []
                for f in files:
                    if stop.is_set():
                        break
                    name, ext = os.path.basename(f), os.path.splitext(f)[1].lower()
                    if ext in OFFICE:
                        if not HAS_COM:
                            self.q.put("FAIL %s: Office conversion needs pywin32 (COM)" % name)
                            continue
                        if tmp is None:
                            tmp = tempfile.mkdtemp(prefix="bprint_")
                        if not com:
                            pythoncom.CoInitialize()
                            com = True
                        self.q.put("Converting %s ..." % name)
                        try:
                            items.append((convert_office(f, tmp), name))
                        except Exception as e:
                            self.q.put("FAIL convert %s: %s" % (name, e))
                    else:
                        items.append((f, name))
                if items and not stop.is_set():
                    Runner(S, items, printers, cur, stop, self.q.put, self.dm_store).run()
            except Exception as e:
                self.q.put("ERROR: %r" % (e,))
            finally:
                if com:
                    try:
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
                if tmp:
                    shutil.rmtree(tmp, ignore_errors=True)
                self.q.put("=== Stopped ===" if stop.is_set() else "=== Finished ===")
                self.q.put(("state", "idle"))

        def _drain(self):
            try:
                while True:
                    m = self.q.get_nowait()
                    if isinstance(m, tuple):
                        if m[0] == "tile" and m[1] in self.tiles:
                            self.set_tile_status(m[1], m[2])
                        elif m[0] == "state":
                            self.running = False
                            self.btn_print.config(state="normal")
                    else:
                        self.log.insert("end", m)
                        self.log.yview_moveto(1)
            except queue.Empty:
                pass
            self.after(150, self._drain)


if __name__ == "__main__":
    if tk is None:
        raise SystemExit("tkinter is required")
    App().mainloop()
