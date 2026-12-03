# -*- coding: utf-8 -*-
"""
Batch Print - نافذة طباعة PDF كاملة (مثل Foxit/Acrobat) + توزيع الملفات على عدة طابعات.
المتطلبات (للتشغيل من الكود): pip install pymupdf pywin32 pillow
"""
import math
import os
import queue
import re
import subprocess
import sys
import threading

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
    import tkinter as tk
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
EXTS = {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".xps", ".epub"}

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


def print_job(printer, path, S, dm_store, cur_page):
    doc = fitz.open(path)
    dc = None
    try:
        n = doc.page_count
        sizes = [(doc[i].rect.width, doc[i].rect.height) for i in range(n)]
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

        hdc = win32gui.CreateDC("WINSPOOL", printer, dm)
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

        dc.StartDoc(os.path.basename(path))
        prev, dib = None, None
        for sh in seq:
            if sh is not prev:
                dib = ImageWin.Dib(render_sheet(doc, sh, geo, S))
                prev = sh
            dc.StartPage()
            dib.draw(dc.GetHandleOutput(), (-ox, -oy, pw - ox, ph - oy))
            dc.EndPage()
        dc.EndDoc()
    finally:
        try:
            if dc is not None:
                dc.DeleteDC()
        except Exception:
            pass
        doc.close()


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


# ====================================================================
#  الواجهة
# ====================================================================
if tk is not None:
    BaseTk = TkinterDnD.Tk if HAS_DND else tk.Tk
    BG, PANEL, FIELD, BTN, BORDER = "#121212", "#1a1a1a", "#262626", "#2d2d2d", "#3d3d3d"
    FG, FG2, ACCENT = "#ececec", "#9aa0a6", "#2f6fdb"

    class App(BaseTk):
        PW, PH = 290, 400

        def __init__(self):
            super().__init__()
            self.title("Print")
            sh = self.winfo_screenheight()
            self.geometry("1200x%d" % min(800, sh - 70))
            self.minsize(1100, 640)
            self.apply_dark()
            self.files, self.dm_store = [], {}
            self.q = queue.Queue()
            self.active, self.lock = 0, threading.Lock()
            self.doc, self.sizes, self.cur = None, [], 1
            self.photo, self._after = None, None
            self._make_vars()
            self._build()
            self.load_printers()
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

        # ---------- الثيم الأسود
        def apply_dark(self):
            self.configure(bg=BG)
            st = ttk.Style(self)
            st.theme_use("clam")
            st.configure(".", background=BG, foreground=FG, fieldbackground=FIELD, bordercolor=BORDER,
                         lightcolor=BORDER, darkcolor=BORDER, troughcolor=FIELD, focuscolor=BG,
                         insertcolor=FG)
            st.configure("TLabelframe", background=BG, bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER)
            st.configure("TLabelframe.Label", background=BG, foreground=FG2)
            st.configure("TButton", background=BTN, foreground=FG, bordercolor=BORDER, padding=4)
            st.map("TButton", background=[("active", "#3a3a3a"), ("pressed", "#454545")])
            for w in ("TCheckbutton", "TRadiobutton"):
                st.configure(w, background=BG, foreground=FG, indicatorcolor=FIELD, indicatorbackground=FIELD)
                st.map(w, background=[("active", BG)], indicatorcolor=[("selected", ACCENT)])
            st.configure("TEntry", fieldbackground=FIELD, foreground=FG, insertcolor=FG)
            st.configure("TSpinbox", fieldbackground=FIELD, foreground=FG, arrowcolor=FG, background=BTN)
            st.configure("TCombobox", fieldbackground=FIELD, background=BTN, foreground=FG, arrowcolor=FG,
                         selectbackground=FIELD, selectforeground=FG)
            st.map("TCombobox", fieldbackground=[("readonly", FIELD)], foreground=[("readonly", FG)],
                   selectbackground=[("readonly", FIELD)], selectforeground=[("readonly", FG)])
            self.option_add("*TCombobox*Listbox.background", FIELD)
            self.option_add("*TCombobox*Listbox.foreground", FG)
            self.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
            self.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
            self.option_add("*Listbox.background", FIELD)
            self.option_add("*Listbox.foreground", FG)
            self.option_add("*Listbox.selectBackground", ACCENT)
            self.option_add("*Listbox.selectForeground", "#ffffff")
            self.option_add("*Listbox.highlightThickness", 0)
            self.option_add("*Listbox.relief", "flat")
            try:    # شريط العنوان الأسود في ويندوز 10/11
                import ctypes
                self.update_idletasks()
                hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
                ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(ctypes.c_int(1)), 4)
            except Exception:
                pass

        # ---------- المتغيرات
        def _make_vars(self):
            S, B, I = tk.StringVar, tk.BooleanVar, tk.IntVar
            self.v = dict(
                printer=S(), copies=I(value=1), collate=B(value=True), gray=B(), bw=B(), dpi=S(value="Normal (200 dpi)"), bleed=B(),
                range=S(value="all"), pages_text=S(), subset=S(value="All pages in range"), reverse=B(),
                handling=S(value="scale"), scale_mode=S(value="fit"), custom_pct=S(value="100"),
                paper_by_pdf=B(), tile_pct=S(value="100"), tile_overlap=S(value="5"),
                multi_n=S(value="2"), multi_order=S(value="Horizontal"), multi_border=B(value=True),
                booklet_sub=S(value="Both sides"),
                duplex=B(value=True), flip=S(value="long"), autorotate=B(value=True),
                autocenter=B(value=True), orient=S(value="Auto portrait/landscape"),
                what=S(value="Document"), dist=B(), dist_mode=S(value="rr"))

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
                copies=copies, collate=g("collate"), gray=g("gray"), bw=g("bw"), dpi=DPIS.get(g("dpi"), 200), bleed=g("bleed"),
                range=g("range"), pages_text=g("pages_text"), subset=SUBSETS[g("subset")], reverse=g("reverse"),
                handling=g("handling"), scale_mode=g("scale_mode"), custom_pct=num("custom_pct", 100),
                paper_by_pdf=g("paper_by_pdf"), tile_pct=num("tile_pct", 100),
                tile_overlap_mm=max(0, num("tile_overlap", 5)),
                multi_n=int(num("multi_n", 2)), multi_order=ORDERS[g("multi_order")],
                multi_border=g("multi_border"), booklet_sub=BOOKS[g("booklet_sub")],
                duplex=g("duplex"), flip=g("flip"), autorotate=g("autorotate"), autocenter=g("autocenter"),
                orient=ORIENTS[g("orient")], markups=WHATS[g("what")],
                dist=g("dist"), dist_mode=g("dist_mode"))

        # ---------- البناء
        def _build(self):
            v = self.v
            self.columnconfigure(1, weight=1)
            self.columnconfigure(2, weight=1)
            self.rowconfigure(1, weight=1)

            top = ttk.LabelFrame(self)
            top.grid(row=0, column=0, columnspan=3, sticky="ew", padx=8, pady=(8, 4))
            ttk.Label(top, text="Name:").grid(row=0, column=0, sticky="e", padx=4, pady=3)
            self.cb = ttk.Combobox(top, textvariable=v["printer"], state="readonly", width=44)
            self.cb.grid(row=0, column=1, sticky="w")
            ttk.Button(top, text="Properties", command=self.open_props).grid(row=0, column=2, padx=8)
            ttk.Button(top, text="Refresh", command=self.load_printers).grid(row=0, column=6, padx=4)
            ttk.Checkbutton(top, text="Print as grayscale", variable=v["gray"]).grid(row=0, column=3, padx=10)
            ttk.Checkbutton(top, text="Black & white (fastest)", variable=v["bw"]).grid(row=0, column=4, padx=10)
            ttk.Checkbutton(top, text="Bleed Marks", variable=v["bleed"]).grid(row=0, column=5, padx=10)
            ttk.Label(top, text="Copies:").grid(row=1, column=0, sticky="e", padx=4, pady=3)
            ttk.Spinbox(top, from_=1, to=999, textvariable=v["copies"], width=6).grid(row=1, column=1, sticky="w")
            ttk.Checkbutton(top, text="Collate", variable=v["collate"]).grid(row=1, column=2)
            ttk.Label(top, text="Send as image:").grid(row=1, column=3, sticky="e", padx=4)
            ttk.Combobox(top, textvariable=v["dpi"], values=list(DPIS), state="readonly",
                         width=18).grid(row=1, column=4, sticky="w", padx=10)

            # ---- المعاينة
            pv = ttk.LabelFrame(self, text="Preview")
            pv.grid(row=1, column=0, sticky="ns", padx=(8, 4), pady=4)
            self.lb_zoom = ttk.Label(pv, text="Zoom:")
            self.lb_doc = ttk.Label(pv, text="Document:")
            self.lb_paper = ttk.Label(pv, text="Paper:")
            for i, w in enumerate((self.lb_zoom, self.lb_doc, self.lb_paper)):
                w.grid(row=i, column=0, columnspan=3, sticky="w", padx=6)
            self.canvas = tk.Canvas(pv, width=self.PW, height=self.PH, bg="#0a0a0a", highlightthickness=0)
            self.canvas.grid(row=3, column=0, columnspan=3, padx=6, pady=6)
            ttk.Button(pv, text="<", width=3, command=lambda: self.step(-1)).grid(row=4, column=0)
            self.slider = tk.Scale(pv, from_=1, to=1, orient="horizontal", showvalue=0,
                                   bg=BG, fg=FG, troughcolor=FIELD, highlightthickness=0, bd=0,
                                   activebackground="#3a3a3a",
                                   command=lambda x: self.set_page(int(float(x))))
            self.slider.grid(row=4, column=1, sticky="ew")
            ttk.Button(pv, text=">", width=3, command=lambda: self.step(1)).grid(row=4, column=2)
            self.lb_page = ttk.Label(pv, text="Page 0 of 0")
            self.lb_page.grid(row=5, column=0, columnspan=3, pady=(0, 6))

            # ---- العمود الأوسط
            mid = ttk.Frame(self)
            mid.grid(row=1, column=1, sticky="nsew", padx=4, pady=4)
            mid.columnconfigure(0, weight=1)

            rg = ttk.LabelFrame(mid, text="Print Range")
            rg.grid(row=0, column=0, sticky="ew")
            ttk.Radiobutton(rg, text="Current view", variable=v["range"], value="view").grid(row=0, column=0, sticky="w")
            ttk.Radiobutton(rg, text="Current page", variable=v["range"], value="page").grid(row=1, column=0, sticky="w")
            ttk.Radiobutton(rg, text="All pages", variable=v["range"], value="all").grid(row=2, column=0, sticky="w")
            ttk.Radiobutton(rg, text="Pages:", variable=v["range"], value="pages").grid(row=3, column=0, sticky="w")
            e = ttk.Entry(rg, textvariable=v["pages_text"], width=24)
            e.grid(row=3, column=1, sticky="w")
            e.bind("<KeyRelease>", lambda ev: v["range"].set("pages"))
            ttk.Label(rg, text="Sample: 1,5-9,12").grid(row=4, column=1, sticky="w")
            ttk.Label(rg, text="Subset:").grid(row=5, column=0, sticky="e", pady=3)
            ttk.Combobox(rg, textvariable=v["subset"], values=list(SUBSETS), state="readonly",
                         width=22).grid(row=5, column=1, sticky="w")
            ttk.Checkbutton(rg, text="Reverse pages", variable=v["reverse"]).grid(row=6, column=0, columnspan=2, sticky="w")

            ph = ttk.LabelFrame(mid, text="Print Handling")
            ph.grid(row=1, column=0, sticky="ew", pady=4)
            tb = ttk.Frame(ph)
            tb.grid(row=0, column=0, sticky="ew", pady=3)
            for i, (t, val) in enumerate((("Scale", "scale"), ("Tile Large\nPages", "tile"),
                                          ("Multiple Pages\nPer Sheet", "multi"), ("Booklet", "booklet"))):
                tk.Radiobutton(tb, text=t, variable=v["handling"], value=val, indicatoron=0,
                               width=13, height=2, bg=BTN, fg=FG, selectcolor=ACCENT,
                               activebackground="#3a3a3a", activeforeground=FG, bd=0, relief="flat").grid(row=0, column=i, padx=1)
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

            ds = ttk.LabelFrame(mid, text="Distribute files across printers")
            ds.grid(row=2, column=0, sticky="ew")
            ttk.Checkbutton(ds, text="Split the file list over the selected printers",
                            variable=v["dist"]).grid(row=0, column=0, columnspan=2, sticky="w")
            ttk.Radiobutton(ds, text="Round-robin", variable=v["dist_mode"], value="rr").grid(row=1, column=0, sticky="w")
            ttk.Radiobutton(ds, text="Equal chunks", variable=v["dist_mode"], value="chunk").grid(row=1, column=1, sticky="w")
            self.lb_pr = tk.Listbox(ds, selectmode="multiple", exportselection=False, height=5)
            self.lb_pr.grid(row=2, column=0, columnspan=2, sticky="ew", padx=4, pady=4)
            self.lb_pr.bind("<Double-Button-1>", self._props_from_list)
            ds.columnconfigure(0, weight=1)
            ds.columnconfigure(1, weight=1)
            ttk.Button(ds, text="Select all printers",
                       command=self._select_all_printers).grid(row=3, column=0, padx=4, pady=(0, 4), sticky="ew")
            ttk.Button(ds, text="Clear selection",
                       command=lambda: self.lb_pr.selection_clear(0, "end")).grid(row=3, column=1, padx=4, pady=(0, 4), sticky="ew")

            # ---- العمود الأيمن
            rt = ttk.Frame(self)
            rt.grid(row=1, column=2, sticky="nsew", padx=(4, 8), pady=4)
            rt.columnconfigure(0, weight=1)
            rt.rowconfigure(4, weight=1)

            fl = ttk.LabelFrame(rt, text="Files")
            fl.grid(row=0, column=0, sticky="ew")
            fl.columnconfigure(0, weight=1)
            self.lb_files = tk.Listbox(fl, height=5, exportselection=False)
            self.lb_files.grid(row=0, column=0, columnspan=4, sticky="ew", padx=4, pady=4)
            self.lb_files.bind("<<ListboxSelect>>", self._on_file_select)
            for i, (t, c) in enumerate((("Add Files", self.add_files), ("Add Folder", self.add_folder),
                                        ("Remove", self.remove_sel), ("Clear", self.clear))):
                ttk.Button(fl, text=t, command=c, width=11).grid(row=1, column=i, padx=2, pady=(0, 4))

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

            lg = ttk.LabelFrame(rt, text="Log")
            lg.grid(row=4, column=0, sticky="nsew")
            lg.rowconfigure(0, weight=1)
            lg.columnconfigure(0, weight=1)
            self.log = tk.Listbox(lg, height=4)
            self.log.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)

            bt = ttk.Frame(self)
            bt.grid(row=2, column=0, columnspan=3, sticky="e", padx=8, pady=8)
            ttk.Button(bt, text="OK  (Print)", width=16, command=self.on_print).grid(row=0, column=0, padx=6)
            ttk.Button(bt, text="Cancel", width=12, command=self.destroy).grid(row=0, column=1)

        def _show_handling(self):
            for k, p in self.panels.items():
                if k == self.v["handling"].get():
                    p.grid()
                else:
                    p.grid_remove()

        # ---------- طابعات
        def load_printers(self):
            notes = []
            names = list_printers(notes)
            self.cb["values"] = names
            self.lb_pr.delete(0, "end")
            for n in names:
                self.lb_pr.insert("end", n)
            dp = default_printer()
            self.v["printer"].set(dp if dp in names else (names[0] if names else ""))
            self.log.insert("end", "Printers found: %d  [%s]" % (len(names), " | ".join(notes)))
            if not names:
                messagebox.showinfo("No printers found", "\n".join(notes))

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

        def _select_all_printers(self):
            self.lb_pr.selection_set(0, "end")
            self.v["dist"].set(True)

        def _props_from_list(self, ev):
            i = self.lb_pr.nearest(ev.y)
            if i >= 0:
                self.open_props(self.lb_pr.get(i))

        # ---------- ملفات
        def add_paths(self, paths):
            added = 0
            for p in paths:
                p = os.path.abspath(p)
                if os.path.isdir(p):
                    items = [os.path.join(p, n) for n in sorted(os.listdir(p))]
                else:
                    items = [p]
                for f in items:
                    if (os.path.isfile(f) and os.path.splitext(f)[1].lower() in EXTS
                            and f not in self.files):
                        self.files.append(f)
                        added += 1
            if added:
                self._refresh_files()
            return added

        def _on_drop(self, event):
            self.add_paths(self.tk.splitlist(event.data))
            return event.action

        def add_files(self):
            self.add_paths(filedialog.askopenfilenames(
                filetypes=[("PDF / Images", "*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff *.gif *.xps *.epub")]))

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
            self.doc, self.sizes, self.cur = None, [], 1
            if path and fitz:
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
            dpi = min((self.PW - 8) / (Wmm / MM), (self.PH - 8) / (Hmm / MM))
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
            ImageDraw.Draw(img).rectangle([0, 0, img.width - 1, img.height - 1], outline="#777777")
            self.photo = ImageTk.PhotoImage(img)
            self.canvas.delete("all")
            self.canvas.create_image(self.PW // 2, self.PH // 2, image=self.photo)
            self.lb_zoom.config(text="Zoom:   " + zoom)
            if n:
                w, h = self.sizes[min(self.cur, n) - 1]
                self.lb_doc.config(text="Document:   %.1f x %.1f cm" % (w / 72 * 2.54, h / 72 * 2.54))
            else:
                self.lb_doc.config(text="Document:")
            self.lb_paper.config(text="Paper:   %.1f x %.1f cm" % (Wmm / 10, Hmm / 10))

        # ---------- الطباعة
        def on_print(self):
            if not (fitz and HAS_WIN):
                messagebox.showwarning("Print", "pymupdf / pywin32 not installed")
                return
            if not self.files:
                messagebox.showwarning("Print", "Add files first")
                return
            S = self.settings()
            files = list(self.files)
            if S["range"] in ("view", "page"):
                files = [self.selected_file()]
            if S["dist"]:
                printers = [self.lb_pr.get(i) for i in self.lb_pr.curselection()]
            else:
                printers = [self.v["printer"].get()]
            printers = [p for p in printers if p]
            if not printers:
                messagebox.showwarning("Print", "Choose a printer")
                return
            plan = distribute(files, printers, S["dist_mode"])
            self.log.delete(0, "end")
            cur = min(self.cur, max(1, len(self.sizes))) - 1
            jobs = [(p, fs) for p, fs in plan.items() if fs]
            with self.lock:
                self.active = len(jobs)
            for p, fs in jobs:
                threading.Thread(target=self._worker, args=(p, fs, S, cur), daemon=True).start()

        def _worker(self, printer, files, S, cur):
            for f in files:
                try:
                    print_job(printer, f, S, self.dm_store, cur)
                    self.q.put("OK   %s -> %s" % (os.path.basename(f), printer))
                except Exception as e:
                    self.q.put("FAIL %s -> %s: %s" % (os.path.basename(f), printer, e))
            self.q.put("--- %s finished ---" % printer)
            with self.lock:
                self.active -= 1
                if self.active == 0:
                    self.q.put("=== All done ===")

        def _drain(self):
            while not self.q.empty():
                self.log.insert("end", self.q.get())
                self.log.yview_moveto(1)
            self.after(150, self._drain)


if __name__ == "__main__":
    if tk is None:
        raise SystemExit("tkinter is required")
    App().mainloop()
