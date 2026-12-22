# -*- coding: utf-8 -*-
"""
Batch Print - نافذة طباعة PDF كاملة (مثل Foxit/Acrobat) + توزيع الملفات على عدة طابعات.
المتطلبات (للتشغيل من الكود): pip install pymupdf pywin32 pillow
"""
import base64
import collections
import concurrent.futures as _futures
import ctypes
from decimal import ROUND_CEILING, ROUND_HALF_UP, Decimal, InvalidOperation
import inspect
import io
import json
import math
import os
import queue
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import wave
import zlib


def _fatal_report(tb):
    """Shows the error in a message box and writes error_log.txt next to the program."""
    try:
        here = os.path.dirname(os.path.abspath(sys.argv[0])) if sys.argv and sys.argv[0] else os.getcwd()
    except Exception:
        here = os.getcwd()
    for folder in (here, os.getcwd()):
        try:
            with open(os.path.join(folder, "error_log.txt"), "a", encoding="utf-8") as f:
                f.write("\n%s  FATAL\n%s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), tb))
            break
        except Exception:
            pass
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, tb[-1200:], "Batch Print - error", 0x10)
    except Exception:
        pass


def error_log_path():
    """ملف لوج الأخطاء: جنب الإعدادات في AppData، ولو مش مقدرين هناك يبقى جنب البرنامج."""
    try:
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
        p = os.path.join(base, "BatchPrinter", "error_log.txt")
        os.makedirs(os.path.dirname(p), exist_ok=True)
        return p
    except Exception:
        pass
    try:
        here = os.path.dirname(os.path.abspath(sys.argv[0])) if sys.argv and sys.argv[0] else os.getcwd()
    except Exception:
        here = os.getcwd()
    return os.path.join(here, "error_log.txt")


def log_error(where, detail=""):
    """سطر في اللوج: الوقت، المكان، والخطأ. بيتكتب دايمًا، ومش بيرمي غلطة لوحده."""
    try:
        stamp = time.strftime("%Y-%m-%d %H:%M:%S")
        body = "%s  %s\n%s\n\n" % (stamp, where, str(detail or "").rstrip())
    except Exception:
        return ""
    cands = []
    try:
        cands.append(error_log_path())
    except Exception:
        pass
    try:
        here = os.path.dirname(os.path.abspath(sys.argv[0])) if sys.argv and sys.argv[0] else os.getcwd()
        cands.append(os.path.join(here, "error_log.txt"))
    except Exception:
        pass
    for p in cands:
        try:
            if not p:
                continue
            os.makedirs(os.path.dirname(p), exist_ok=True)
            if os.path.exists(p) and os.path.getsize(p) > 400 * 1024:   # اللوج ما يكبرش بلا آخر
                try:
                    os.replace(p, p + ".old")
                except Exception:
                    pass
            with open(p, "a", encoding="utf-8") as f:
                f.write(body)
            return p
        except Exception:
            continue
    return ""


# ================== تشخيص الموت المفاجئ: البرنامج كان بيقفل لوحده من غير أي أثر
_ACTIONS = collections.deque(maxlen=60)      # آخر الحركات في الذاكرة، بتتكتب بس لو حصل موت
_CRASH_F = None                              # ملف اللوج مفتوح للكتابة الفورية


def _note_action(text):
    """يسجّل حركة واحدة في الذاكرة (مفيش أي كتابة على الديسك هنا)."""
    try:
        _ACTIONS.append("%s %s" % (time.strftime("%H:%M:%S"), str(text)[:90]))
    except Exception:
        pass


def _crash_dump(title, detail=""):
    """يكتب في error_log.txt: عنوان الموت، التفاصيل، وآخر ٦٠ حركة قبلها."""
    try:
        body = "%s  %s\n%s\nlast actions:\n  %s\n\n" % (
            time.strftime("%Y-%m-%d %H:%M:%S"), title, str(detail or "").rstrip(),
            "\n  ".join(list(_ACTIONS)) or "(none)")
    except Exception:
        return ""
    try:
        if _CRASH_F is not None:
            _CRASH_F.write(body)
            _CRASH_F.flush()
            return "open"
    except Exception:
        pass
    return log_error(title, str(detail or "") + "\nlast actions:\n  " + "\n  ".join(list(_ACTIONS)))


def _arm_crash_log():
    """يشغّل faulthandler + خطّافات الخيوط، ويكتب سطر إقلاع. من غير أي تغيير في السلوك."""
    global _CRASH_F
    try:
        p = error_log_path()
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
        except Exception:
            pass
        try:
            if os.path.exists(p) and os.path.getsize(p) > 400 * 1024:
                os.replace(p, p + ".old")
        except Exception:
            pass
        _CRASH_F = open(p, "a", encoding="utf-8", buffering=1)
    except Exception:
        _CRASH_F = None
    try:
        import faulthandler
        if _CRASH_F is not None:
            faulthandler.enable(file=_CRASH_F, all_threads=True)     # كراش في مكتبة C بيتكتب هنا
    except Exception:
        pass
    try:
        _crash_dump("===== start v%s | python %s | %s" % (VERSION, sys.version.split()[0], sys.executable))
    except Exception:
        pass

    def hook_main(exc, val, tb):
        try:
            _crash_dump("FATAL (main thread)",
                        "".join(traceback.format_exception(exc, val, tb)))
        except Exception:
            pass

    def hook_thread(args):
        try:
            _crash_dump("FATAL (thread %s)" % (getattr(args.thread, "name", "?"),),
                        "".join(traceback.format_exception(args.exc_type, args.exc_value,
                                                           args.exc_traceback)))
        except Exception:
            pass
    try:
        sys.excepthook = hook_main
        threading.excepthook = hook_thread
    except Exception:
        pass
    return _CRASH_F


try:
    from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont
except Exception:
    # محاولة تثبيت Pillow لوحدها قبل ما نقفل
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "pillow"],
                       capture_output=True, timeout=180)
    except Exception:
        pass
    try:
        from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont
    except Exception:
        _fatal_report("Pillow is not installed and could not be installed automatically.\n\n"
                      "Open cmd and run:\n    pip install pillow\n\n" + traceback.format_exc())
        raise SystemExit(1)

try:
    import pymupdf as fitz
except Exception:
    try:
        import fitz
    except Exception:
        fitz = None

try:
    import winsound
except Exception:
    winsound = None

try:
    import cv2
    import numpy as np
    HAS_CV = True
except Exception:
    HAS_CV = False

try:                          # القص اليدوي وحدود الورقة محتاجين numpy بس (من غير opencv)
    import numpy as np
    HAS_NP = True
except Exception:
    HAS_NP = False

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
    from tkinter import filedialog, messagebox, simpledialog, ttk
    from PIL import ImageTk
except Exception:
    tk = None

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:
    HAS_DND = False

# ================== نسخة البرنامج: مكان واحد بس، ولافتة النافذة بتتقري من هنا
VERSION = "262"

# اسم البرنامج اللي بيظهر في لافتة النافذة وفي نافذة تنبيه الورق.
# الرقم في VERSION فضل مكانه في الكود عشان نعرف نبني إيه، بس مش بيتعرض في اللافتة.
APP_NAME = u"مطبعة أسامة"


def app_version():
    """رقم النسخة اللي هو شغالها: من اسم الملف لو اسمه فيه رقم نسخة، وإلا الثابت اللي فوق."""
    try:                       # batch_print_v190.py -> 190 (لو غيّر اسم الملف، الثابت هو اللي يمشي)
        m = re.search(r"[_-]v(\d{1,4})\.py$", os.path.basename(os.path.abspath(__file__)), re.I)
        if m:
            return m.group(1)
    except Exception:
        pass
    return VERSION
# ==================


MM = 25.4
OFFICE = {".doc": "word", ".docx": "word", ".rtf": "word", ".xls": "excel", ".xlsx": "excel",
          ".xlsm": "excel", ".ppt": "ppt", ".pptx": "ppt", ".pps": "ppt", ".ppsx": "ppt"}
EXTS = {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".xps", ".epub"} | set(OFFICE)

SUBSETS = {"All pages in range": "all", "Odd pages only": "odd", "Even pages only": "even"}

# الإعدادات اللي لو ظبطها بإيده تبقى هي اللي تمشي: مفيش سمارت ولا تعلّم ولا افتراضي يغلبها.
# (الاسم هنا هو نفس اسم المتغير في v، واللي بيتحفظ في الإعدادات اسمه manual_keys)
MANUAL_KEYS = ("range", "pages_text", "subset", "copies", "orient", "handling", "scale_mode",
               "custom_pct", "duplex", "flip", "bind", "multi_n", "multi_order", "multi_border",
               "multi_gap", "booklet_sub", "reverse", "number", "gray", "dpi", "tray_split",
               "split", "autorotate", "autocenter", "enhance", "paper_by_pdf")
ORIENTS = {"Auto portrait/landscape": "auto", "Portrait": "portrait", "Landscape": "landscape"}
WHATS = {"Document": False, "Document and markups": True}
ORDERS = {"Horizontal": "h", "Horizontal Reversed": "hr", "Vertical": "v", "Vertical Reversed": "vr"}
BOOKS = {"Both sides": "both", "Front side only": "front", "Back side only": "back"}
DPIS = {"Draft (150 dpi)": 150, "Normal (200 dpi)": 200, "High (300 dpi)": 300, "Very high (600 dpi)": 600}
ENH_SAVE_DPI = 300        # دقة «حفظ نسخة» — أسرع وأخف من 360، والطباعة زي ما هي


def _tbl(val, table, default):
    """قيمة من قايمة اللوحة: لو اللي في اللوحة مش بالظبط زي الخيارات (حروف كبيرة/صغيرة،
    أو قيمة قديمة محفوظة) نرجّع الخيار الصح بدل ما الكود يقع."""
    s = str(val or "").strip()
    if s in table:
        return s
    low = s.lower()
    for k in table:
        if k.lower() == low:
            return k
    for k, v in table.items():
        if str(v).lower() == low:
            return k
    return default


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


_AR_DIGITS = dict((0x660 + i, str(i)) for i in range(10))     # ٠١٢٣٤٥٦٧٨٩
_FA_DIGITS = dict((0x6F0 + i, str(i)) for i in range(10))     # ۰۱۲۳۴۵۶۷۸۹


def parse_pages(text, n):
    """«120-278» أو «120-» أو «-278» أو «1,5-9,12» — بأرقام عربية كمان."""
    t = str(text or "").translate(_AR_DIGITS).translate(_FA_DIGITS).strip()
    out = []
    for part in re.split(r"[,;\s،]+", t):
        part = part.strip()
        if not part:
            continue
        part = (part.replace("\u2013", "-").replace("\u2014", "-")
                    .replace("\u2026", "-").replace("..", "-")
                    .replace("\u0625\u0644\u0649", "-").replace("\u0627\u0644\u0649", "-"))
        m = re.fullmatch(r"(\d*)-(\d*)", part)
        if m and (m.group(1) or m.group(2)):
            a = int(m.group(1)) if m.group(1) else 1
            b = int(m.group(2)) if m.group(2) else int(n)
        else:
            m = re.fullmatch(r"(\d+)", part)
            if not m:
                raise ValueError("Bad page range: " + part)
            a = b = int(m.group(1))
        step = 1 if b >= a else -1
        for p in range(a, b + step, step):
            if 1 <= p <= n:
                out.append(p - 1)
    return out


def range_guard(S):
    """لو خانة الصفحات فيها مدى والراديو واقف على All pages: المدى هو اللي يمشي.
    عشان ما يحصلش تاني إنه يكتب 120-278 ويطبع الملف كله."""
    try:
        if str((S or {}).get("range") or "") in ("view", "page", "pages"):
            return S                      # اختيار صريح منه: نسيبه زي ما هو
        txt = str((S or {}).get("pages_text") or "").strip()
        if not txt or not any(ch.isdigit() or ch in u"\u0660\u0661\u0662\u0663\u0664\u0665\u0666\u0667\u0668\u0669"
                              for ch in txt):
            return S
        out = dict(S)
        out["range"] = "pages"
        return out
    except Exception:
        return S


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
        # الفاصل بين السلايدات بالمليمتر (الافتراضي ٥ مم = نص سنتيمتر، و0 = لازقين في بعض). بنرتّب بمقاس السلايد نفسه
        # مش بمقاس الخلية، عشان الفواصل الكبيرة بين الصفوف تختفي.
        gap = max(0.0, S.get("multi_gap_mm", 5) or 0) / MM * geo.dpi
        cell = (0.0, 0.0, max(1.0, cw - gap), max(1.0, ch - gap))
        probe = [fit_in(sizes[p], cell, f, S["autorotate"]) for p in pages]
        mw = max(1.0, max(x["w"] for x in probe))
        mh = max(1.0, max(x["h"] for x in probe))
        px, py = mw + gap, mh + gap
        ox = geo.l + (aw - (c * px - gap)) / 2.0
        oy = geo.t + (ah - (r * py - gap)) / 2.0
        for i in range(0, len(pages), n):
            sh = []
            for k, p in enumerate(pages[i:i + n]):
                if S["multi_order"] in ("h", "hr"):
                    row, col = divmod(k, c)
                else:
                    col, row = divmod(k, r)
                if S["multi_order"] in ("hr", "vr"):
                    col = c - 1 - col
                x0 = ox + col * px
                y0 = oy + row * py
                pl = fit_in(sizes[p], (x0, y0, x0 + mw, y0 + mh), f, S["autorotate"])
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
        if str(S.get("bind", "left")).strip().lower() == "right":
            cells.reverse()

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


_AR = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def _font(size, bold=False):
    names = ("arialbd.ttf", "Arial Bold.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf") if bold \
        else ("arial.ttf", "Arial.ttf", "segoeui.ttf", "DejaVuSans.ttf")
    for name in names:
        try:
            return ImageFont.truetype(name, size)
        except Exception:
            pass
    try:
        return ImageFont.load_default(size)
    except Exception:
        return ImageFont.load_default()


PAGE_NUMBER_PT = 16      # حجم خط رقم الصفحة (بالنقطة) - كبير يبان


def doc_text_size(doc, pages=None, limit=3):
    """أشهر مقاس خط في الملف (بالنقطة) - عشان رقم الصفحة يطلع بنفس حجم الكلام المكتوب."""
    try:
        idxs = list(pages if pages is not None else range(len(doc)))[:limit]
    except Exception:
        idxs = []
    weight = {}
    for i in idxs:
        try:
            d = doc[int(i)].get_text("dict")
        except Exception:
            continue
        for b in d.get("blocks", []):
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    t = (sp.get("text") or "").strip()
                    if not t:
                        continue
                    try:
                        sz = round(float(sp.get("size") or 0), 1)
                    except Exception:
                        continue
                    if sz <= 0:
                        continue
                    weight[sz] = weight.get(sz, 0) + len(t)
    if not weight:
        return None
    return max(weight.items(), key=lambda kv: kv[1])[0]


_FONT_FILES = {}


def font_files():
    """خطوط المكنة: اسم العيلة -> مسار الملف (خطوط ويندوز + خطوط المستخدم). بتتقري مرة واحدة."""
    global _FONT_FILES
    if _FONT_FILES:
        return _FONT_FILES
    out = {}
    dirs = []
    try:
        win = os.environ.get("WINDIR") or os.environ.get("SystemRoot") or r"C:\Windows"
        _fd = os.path.join(win, "Fonts")
        dirs.append(_fd if os.path.isdir(_fd) else win)
    except Exception:
        pass
    try:
        la = os.environ.get("LOCALAPPDATA")
        if la:
            dirs.append(os.path.join(la, "Microsoft", "Windows", "Fonts"))
    except Exception:
        pass
    for root in dirs:
        try:
            base_depth = root.rstrip(os.sep).count(os.sep)
            seen = 0
            for dirpath, _dn, fns in os.walk(root):
                if dirpath.count(os.sep) - base_depth > 3:
                    continue
                for fn in fns:
                    seen += 1
                    if seen > 8000:      # حماية: مجلد خطوط ضخم ما يعلّقش أول فتحة
                        break
                    if not fn.lower().endswith((".ttf", ".otf", ".ttc")):
                        continue
                    p = os.path.join(dirpath, fn)
                    try:
                        fam = ImageFont.truetype(p, 12).getname()[0]
                    except Exception:
                        continue
                    if fam and fam not in out:
                        out[fam] = p
        except Exception:
            continue
    _FONT_FILES = out
    return out


def cert_default_font():
    """خط البداية لو التصميم ما لوش خط محفوظ: أول عيلة عربية معروفة، وبعدها أول خط في المكنة."""
    fams = font_files()
    for nm in ("Traditional Arabic", "Simplified Arabic", "Arial", "Times New Roman",
               "Segoe UI", "Tahoma", "Noto Naskh Arabic", "Noto Sans Arabic"):
        if nm in fams:
            return nm
    for nm in sorted(fams, key=lambda x: x.lower()):
        return nm
    return ""


def cert_font(family, size):
    """خط الشهادة بالحجم المطلوب. لو العيلة مش على المكنة نرجع لخط البرنامج الافتراضي."""
    size = max(4, int(round(float(size))))
    p = font_files().get(str(family or ""))
    if p:
        try:
            return ImageFont.truetype(p, size, layout_engine=ImageFont.Layout.RAQM)
        except Exception:
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return _font(size)


def _has_arabic(s):
    return any(u"\u0600" <= ch <= u"\u06ff" or u"\u0750" <= ch <= u"\u077f"
               or u"\ufb50" <= ch <= u"\ufdff" for ch in str(s or ""))


def cert_draw_text(d, xy, text, font, fill, anchor="mm"):
    """يكتب الاسم في المكان ده: عربي متشكّل ومن اليمين للشمال، ولاتيني عادي."""
    if _has_arabic(text):
        try:
            d.text(xy, text, font=font, fill=fill, anchor=anchor, direction="rtl", language="ar")
            return True
        except Exception:
            pass          # نسخة PIL من غير Raqm: نكتبها عادي أحسن من ما تطلعش
    try:
        d.text(xy, text, font=font, fill=fill, anchor=anchor)
        return True
    except Exception:
        return False


def cert_measure(d, text, font):
    try:
        l, t, r, b = d.textbbox((0, 0), text, font=font)
        return max(1, r - l), max(1, b - t)
    except Exception:
        return max(1, len(text) * 8), 12


def cert_fit(d, text, family, size, box_w, box_h, min_ratio=0.34):
    """أكبر حجم خط يخلي الاسم جوه المستطيل بالظبط. بيرجّع (الخط, الحجم, اتصغّر؟)."""
    size = float(size)

    def fits(sz):
        f = cert_font(family, sz)
        w, h = cert_measure(d, text, f)
        return w <= box_w and h <= box_h
    if fits(size):
        return cert_font(family, size), size, False
    lo, hi = max(4.0, size * min_ratio), size
    if fits(lo):
        for _ in range(22):
            mid = (lo + hi) / 2.0
            if fits(mid):
                lo = mid
            else:
                hi = mid
    sz = max(4.0, lo)
    return cert_font(family, sz), sz, True


def cert_target_path(path):
    """ملف الشهادات جنب التصميم: name_cert.pdf وبعدها _cert2 و_cert3... (زي عادة _enh)."""
    folder = os.path.dirname(os.path.abspath(path))
    stem = os.path.splitext(os.path.basename(path))[0]
    cand = os.path.join(folder, stem + "_cert.pdf")
    k = 2
    while os.path.exists(cand) and k < 1000:
        cand = os.path.join(folder, "%s_cert%d.pdf" % (stem, k))
        k += 1
    return cand


def cert_names(text):
    """الأسماء: اسم في كل سطر، والسطور الفاضية بتتشال."""
    out = []
    for ln in str(text or "").replace("\r", "\n").replace("\u2028", "\n").split("\n"):
        s = ln.strip()
        if s:
            out.append(s)
    return out


def cert_rect_norm(r):
    """مستطيل الماركر بنسب 0..1، مضمون إنه معقول."""
    try:
        x0, y0, x1, y1 = [float(v) for v in r]
        x0, x1 = sorted((max(0.0, min(1.0, x0)), max(0.0, min(1.0, x1))))
        y0, y1 = sorted((max(0.0, min(1.0, y0)), max(0.0, min(1.0, y1))))
        if x1 - x0 < 0.03 or y1 - y0 < 0.015:
            raise ValueError
        return [x0, y0, x1, y1]
    except Exception:
        return [0.18, 0.30, 0.82, 0.36]


def cert_colour(c):
    try:
        r, g, b = [int(max(0, min(255, float(v)))) for v in c]
        return (r, g, b)
    except Exception:
        return (31, 42, 68)


def draw_page_number(tile, number, sc, pt=None):
    """يكتب رقم الصفحة في منتصف أسفل الصفحة (sc = بكسل لكل point)."""
    try:
        pt = float(pt) if pt else float(PAGE_NUMBER_PT)
    except Exception:
        pt = float(PAGE_NUMBER_PT)
    pt = max(6.0, min(40.0, pt))
    d = ImageDraw.Draw(tile)
    font = _font(max(8, int(round(pt * sc))), bold=True)
    text = str(number)
    try:
        w = d.textlength(text, font=font)
    except Exception:
        w = len(text) * 6 * sc
    d.text(((tile.width - w) / 2, tile.height - int((pt + 22) * sc)), text, fill=(40, 40, 40), font=font)


PRICE_STAMP_PT = 12      # حجم خط السعر المطبوع على أول ورقة


def draw_price_box(img, text, geo):
    """مربع صغير بالسعر في أعلى يمين أول ورقة (geo.dpi = بكسل لكل بوصة). بيرجّع الصورة."""
    if img.mode != "RGB":
        img = img.convert("RGB")       # الرمادي بيرجّع صورة mode L ومش بتقبل ألوان
    d = ImageDraw.Draw(img)
    k = geo.dpi / 72.0
    font = _font(max(9, int(PRICE_STAMP_PT * k)))
    pad_x, pad_y = max(6, int(5 * k)), max(3, int(2 * k))
    try:
        l, t, r, b = d.textbbox((0, 0), text, font=font)
        tw, th, ty = r - l, b - t, t
    except Exception:
        tw, th, ty = len(text) * 6 * k, PRICE_STAMP_PT * k, 0
    bw, bh = tw + 2 * pad_x, th + 2 * pad_y
    inset = max(4, int(10 / 25.4 * geo.dpi))    # بعيد 1 سم عن الحرف عشان ما يتقصّش
    x0 = max(geo.l, geo.r - bw - inset)
    y0 = geo.t + inset
    d.rectangle([x0, y0, x0 + bw, y0 + bh], fill=(255, 255, 255),
                outline=(70, 70, 70), width=max(1, int(geo.dpi / 300)))
    d.text((x0 + pad_x, y0 + pad_y - ty), text, fill=(30, 30, 30), font=font)
    return img


def price_for(path, S):
    """سعر الملف من خريطة الأسعار اللي حسبتها نافذة حساب السعر (يقبل اختلاف المسار/الامتداد)."""
    m = S.get("price_map") or {}
    if not m:
        return None
    if path in m:
        return m[path]
    base = os.path.basename(path)
    for k, v in m.items():
        if os.path.basename(k) == base:
            return v
    stem = os.path.splitext(base)[0]
    for k, v in m.items():
        if os.path.splitext(os.path.basename(k))[0] == stem:
            return v
    return None


def detect_numbered(doc):
    """'yes' لو الملف مترقّم، 'no' لو مش مترقّم، 'unknown' لو مفيش طبقة نص (صور/سكانر)."""
    n = doc.page_count
    if n == 0:
        return "unknown"
    idx = list(range(n)) if n <= 8 else sorted({round(i * (n - 1) / 7) for i in range(8)})
    sampled = with_text = 0
    offsets = collections.Counter()
    for i in idx:
        try:
            page = doc[i]
            words = page.get_text("words")
        except Exception:
            continue
        sampled += 1
        if not words:
            continue
        with_text += 1
        H = page.rect.height
        band = " ".join(w[4] for w in words if w[3] < H * 0.10 or w[1] > H * 0.88).translate(_AR)
        vals = {int(x) for x in re.findall(r"(?<!\d)\d{1,4}(?!\d)", band)}
        for off in {v - (i + 1) for v in vals}:
            offsets[off] += 1
    if sampled == 0 or with_text * 2 < sampled:
        return "unknown"
    best = max((c for off, c in offsets.items() if -5 <= off <= 2000), default=0)
    need = with_text if with_text <= 2 else max(2, math.ceil(with_text * 0.5))
    return "yes" if best >= need else "no"


def page_is_scan(page):
    """صفحة متصورة/ممسوحة: صورة واحدة بتغطي معظم الصفحة."""
    try:
        area = page.rect.width * page.rect.height
        for info in page.get_image_info():
            b = fitz.Rect(info["bbox"]) & page.rect
            if area > 0 and (b.width * b.height) / area >= 0.7:
                return True
    except Exception:
        pass
    return False


_GAIN = [min(255, int(21675 / max(i, 85))) for i in range(256)]   # 85*255 / لون الورقة
_X3 = [min(255, i * 3) for i in range(256)]


# إعدادات التحسين الافتراضية: صفحة سكان عادية تطلع منها ورقة بيضا والكلام غامق وواضح.
# كل قيمة ليها شريط في نافذة التحسين، فتقدر ترجّع أي واحدة للشكل القديم بإيدك.
ENH_VER = 2
ENH_CH = ("RGB", "R", "G", "B")
# إعدادات مستويات جاهزة: (الاسم، أسود، جاما، أبيض) — بتتحط على القناة المختارة
ENH_PRESETS = (("زي الأصل", 0, 1.0, 255), ("فاتح", 20, 1.15, 235), ("غامق", 55, 0.85, 220),
               ("حبر تقيل", 75, 0.75, 210), ("تباين عالي", 60, 1.30, 200))
ENH_DEFAULT = dict(sharp=0, paper=0, gamma=0, despeckle=0, ink=0, crop=0, mode="color",
                   lv=[[0, 1.0, 255], [0, 1.0, 255], [0, 1.0, 255], [0, 1.0, 255]],
                   lv_out=[0, 255], ver=ENH_VER)


def _lv_norm(lv):
    """مستويات (أسود، جاما، أبيض) لأربع قنوات: RGB و R و G و B، بقيم مضمونة."""
    out = []
    src = lv if isinstance(lv, (list, tuple)) else []
    for i in range(4):
        t = src[i] if i < len(src) and isinstance(src[i], (list, tuple)) and len(src[i]) >= 3 else (0, 1.0, 255)
        try:
            b, g, w = float(t[0]), float(t[1]), float(t[2])
        except Exception:
            b, g, w = 0.0, 1.0, 255.0
        b = max(0.0, min(254.0, b))
        w = max(b + 1.0, min(255.0, w))
        g = max(0.10, min(9.99, g))
        out.append([round(b, 1), round(g, 3), round(w, 1)])
    return out


def _lv_out_norm(o):
    try:
        a, b = float(o[0]), float(o[1])
    except Exception:
        a, b = 0.0, 255.0
    return [max(0.0, min(255.0, a)), max(0.0, min(255.0, b))]


def _lv_is_id(b, g, w):
    return abs(b) < 0.01 and abs(g - 1.0) < 0.002 and abs(w - 255.0) < 0.01


def _lv_identity(lv, out):
    if _lv_out_norm(out) != [0.0, 255.0]:
        return False
    return all(_lv_is_id(*t) for t in _lv_norm(lv))


def _lv_lut(b, g, w, ob=0, ow=255):
    """جدول 256 زي فوتوشوب: أسود/جاما/أبيض، والجاما أقل من 1 بتغمّق النص وأكبر من 1 بتفتّحه."""
    x = np.arange(256, dtype=np.float32)
    b = max(0.0, min(254.0, float(b)))
    w = max(b + 1.0, min(255.0, float(w)))
    g = max(0.10, min(9.99, float(g)))
    y = np.clip((x - b) / (w - b), 0.0, 1.0) ** (1.0 / g)
    y = float(ob) + (float(ow) - float(ob)) * y
    return np.clip(y, 0, 255).astype(np.uint8)


def _lv_luts(lv, out):
    """3 جداول (R, G, B) أو (None, None, None) لو المستويات زي الأصل."""
    if not HAS_NP or _lv_identity(lv, out):
        return None, None, None
    lv, out = _lv_norm(lv), _lv_out_norm(out)
    ob, ow = out[0], out[1]
    base = _lv_lut(lv[0][0], lv[0][1], lv[0][2], ob, ow)
    luts = []
    for i in (1, 2, 3):
        b, g, w = lv[i]
        luts.append(base if _lv_is_id(b, g, w) else _lv_lut(b, g, w)[base])
    return luts[0], luts[1], luts[2]


def _enh_cfg_load(ec):
    """إعدادات التحسين المحفوظة. إعداد قديم (v257 وأقدم) بيتحوّل مرة واحدة للمعنى الجديد:
    كل شريط من 0 (من غير أي تغيير) لـ100، وبنفس التأثير اللي كان تقريبًا."""
    out = dict(ENH_DEFAULT)
    out["lv"] = _lv_norm(None)
    out["lv_out"] = [0, 255]
    out["mode"] = "color"
    out["ver"] = ENH_VER
    if not isinstance(ec, dict):
        return out

    def g(k, d=0.0):
        try:
            v = ec.get(k, d)
            return float(100.0 if v is True else (0.0 if v is False else v))
        except Exception:
            return float(d)

    def cl(v):
        return int(round(max(0.0, min(100.0, v))))
    if ec.get("ver") == ENH_VER:
        for k in ("sharp", "paper", "gamma", "despeckle", "ink", "crop"):
            out[k] = cl(g(k, ENH_DEFAULT[k]))
        out["lv"] = _lv_norm(ec.get("lv"))
        out["lv_out"] = _lv_out_norm(ec.get("lv_out"))
    else:      # v257: sharp 0..150، تفتيح الأرضية 200..255، التباين 80..220 (100 = محايد)
        out["sharp"] = cl(g("sharp", 85) * 1.2 / 1.8)
        out["paper"] = cl((g("paper", 246) - 200.0) / 55.0 * 100.0)
        out["gamma"] = cl((g("gamma", 135) - 100.0) / 120.0 * 100.0)
        out["despeckle"] = cl(g("despeckle", 50))
        out["ink"] = cl(g("ink", 30))
        out["crop"] = cl(g("crop", 100))
    return out


def _enh_p(p):
    """إعدادات التحسين. كل شريط من 0 (من غير أي تغيير في الصفحة) لأعلى قيمة مفيدة،
    والمستويات (أسود/جاما/أبيض + مخرج) بتيجي زي ما هي. بيرجّع 8 قيم."""
    p = p or {}

    def num(k, lo, hi):
        try:
            v = p.get(k, 0)
            if isinstance(v, bool):
                v = 100.0 if v else 0.0
            return max(lo, min(hi, float(v)))
        except Exception:
            return 0.0
    sharp = num("sharp", 0, 100) / 100.0 * 1.8      # قوة توضيح الحواف
    paper = num("paper", 0, 100) / 100.0            # قد إيه نشيل الظل ونبيّض الأرضية
    con = num("gamma", 0, 100) / 100.0              # قوة التباين
    spec = num("despeckle", 0, 100)                 # إزالة النقط
    ink = num("ink", 0, 100) / 100.0                # تخنين الحبر
    return sharp, paper, con, spec, ink, "color", _lv_norm(p.get("lv")), _lv_out_norm(p.get("lv_out"))


def _enhance_pil(img, p=None):
    """نسخة احتياطية (من غير OpenCV): نفس معنى الشرايين، وصفر = الصفحة زي ما هي."""
    sharp, paper, con, spec, ink, mode, lv, lv_out = _enh_p(p)
    src = img.convert("RGB")
    lut_r, lut_g, lut_b = _lv_luts(lv, lv_out)
    if (sharp < 0.02 and paper <= 0.001 and con <= 0.001 and spec <= 0
            and ink <= 0.02 and lut_r is None):
        return src                                  # صفر = الصفحة زي ما هي، بألوانها
    w, h = src.size
    out = src
    if paper > 0.001:
        sw, sh = max(8, w // 8), max(8, h // 8)
        small = out.convert("L").resize((sw, sh), Image.BILINEAR).filter(ImageFilter.MaxFilter(9))
        gain = small.filter(ImageFilter.GaussianBlur(3)).resize((w, h), Image.BICUBIC).point(_GAIN)
        cpu_yield()
        chans = []
        for ch in out.split():
            c = ImageChops.multiply(ch, gain).point(_X3)
            hist, acc, pv = c.histogram(), 0, 255
            for v in range(256):
                acc += hist[v]
                if acc >= w * h * 0.85:
                    pv = max(v, 100)
                    break
            kk = 255.0 / pv
            chans.append(c.point([min(255, int(i * kk)) for i in range(256)]))
            cpu_yield()
        out = Image.blend(out, Image.merge("RGB", chans), paper)
    if con > 0.001:
        black, white = 45.0 * con, 255.0 - 40.0 * con
        lut = [min(255, max(0, int(round(255.0 * min(1.0, max(0.0, (i - black) / (white - black)))
                                         ** (1.0 + 1.2 * con))))) for i in range(256)]
        out = out.point(lut * 3)
    if lut_r is not None:
        r, g, b = out.split()
        out = Image.merge("RGB", (r.point(list(lut_r)), g.point(list(lut_g)), b.point(list(lut_b))))
    if paper > 0.001:      # بياض الورقة بس (الألوان الفاتحة ما تتغيّرش)
        hi = int(255 - round(13 * paper))
        lum = out.convert("L").point([255 if i >= hi else 0 for i in range(256)])
        out = Image.composite(Image.new("RGB", out.size, "white"), out, lum)
    if spec > 0:
        out = out.filter(ImageFilter.MedianFilter(5 if spec > 55 else 3))
        cpu_yield()
    if ink > 0.02:
        out = Image.blend(out, out.filter(ImageFilter.MinFilter(3)), min(0.55, ink * 0.55))
        cpu_yield()
    if sharp > 0.02:
        out = out.filter(ImageFilter.UnsharpMask(radius=1.5, percent=int(60 + sharp * 55), threshold=2))
    return out                                     # ألوان زي ما هي


def _enhance_cv(img, dpi=None, p=None):
    """تحسين صور الموبايل بأسلوب السكانر الاحترافي:
    1) نقدّر إضاءة الورقة في كل نقطة (من نسخة مصغرة) ونشيل الظلال والإضاءة المش متساوية،
    2) نوازن لون الورقة (المصفر) مرة واحدة على الصفحة كلها من غير ما نبوّظ ألوان الصور والمربعات الغامقة،
    3) نضبط المستويات: الورقة أبيض صريح والحبر أغمق، 4) نوضّح حواف الحروف حسب دقة الصورة."""
    sharp, paper, con, spec, ink, mode, lv, lv_out = _enh_p(p)
    lut_r, lut_g, lut_b = _lv_luts(lv, lv_out)
    if (sharp < 0.02 and paper <= 0.001 and con <= 0.001 and spec <= 0
            and ink <= 0.02 and lut_r is None):
        return img.convert("RGB")          # صفر = الصفحة زي ما هي، بألوانها
    rgb = np.array(img.convert("RGB"))
    h, w = rgb.shape[:2]
    bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
    del rgb
    out = bgr
    if paper > 0.001:
        # ---- 1) إضاءة الورقة: خريطة واحدة من أفتح قناة (الورق) وبتتطبق على التلاتة بنفس
        #      النسبة، فالألوان ما تتغيّرش (مفيش قسمة لكل قناة لوحدها: دي كانت بتفلطّح الألوان)
        k = min(1.0, 900.0 / max(h, w))
        small = cv2.resize(bgr, (max(16, int(w * k)), max(16, int(h * k))), interpolation=cv2.INTER_AREA)
        gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
        p92 = float(np.percentile(gray, 92))
        if p92 < 100 or float(np.mean(gray > 0.85 * p92)) < 0.15:
            return img.convert("RGB")          # مفيش ورقة فاتحة واضحة (صورة غامقة): ما نلمسهاش
        ks = max(9, int(max(small.shape[:2]) * 0.03)) | 1
        se = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (ks, ks))
        mx = small.max(axis=2)                 # أفتح قناة = إضاءة الورق (مش لون الحبر)
        med = cv2.medianBlur(cv2.morphologyEx(mx, cv2.MORPH_CLOSE, se), ks | 1)
        bgl = cv2.GaussianBlur(med, (0, 0), ks / 2.5)
        paper_lvl = max(60.0, float(np.percentile(bgl, 92)))
        cand = (med < paper_lvl * 0.30).astype(np.uint8)
        _cn, lab, stats, _ = cv2.connectedComponentsWithStats(cand, connectivity=8)
        keep = np.zeros_like(cand)
        tiny = max(30, int(0.002 * cand.size))
        for i in range(1, _cn):
            if stats[i, cv2.CC_STAT_AREA] >= tiny:
                keep[lab == i] = 1
        hole = None
        if keep.any():       # الكتل الغامقة (صور/مربعات): إضاءتها من الورق حوالينها
            hole = cv2.dilate(keep, se) * 255
            if int(np.count_nonzero(hole)) < hole.size * 0.9:
                bgl = cv2.GaussianBlur(cv2.inpaint(bgl, hole, 5, cv2.INPAINT_TELEA), (0, 0), ks / 2.5)
            else:
                bgl[:] = int(paper_lvl)
                hole = None
        bgl = np.maximum(bgl, int(paper_lvl * 0.42))
        bgl = cv2.resize(bgl, (w, h), interpolation=cv2.INTER_CUBIC)
        gain = float(paper_lvl) / np.maximum(bgl.astype(np.float32), 1.0)
        # ---- 2) توازن أبيض عام: رقم واحد لكل قناة على الصفحة كلها (صفرة الورق تروح)،
        #      مش خريطة لكل قناة، عشان الألوان ما تتلخبطش
        wb = np.ones(3, dtype=np.float32)
        try:
            pm = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY) >= paper_lvl * 0.88
            if int(np.count_nonzero(pm)) > 0.05 * pm.size:
                for c in range(3):
                    v = float(np.percentile(small[:, :, c][pm], 90))
                    wb[c] = float(paper_lvl) / max(v, 1.0)
            wb = np.clip(wb, 0.70, 1.60)
        except Exception:
            wb[:] = 1.0
        corr = np.empty_like(bgr)
        for c in range(3):
            corr[:, :, c] = np.clip(bgr[:, :, c].astype(np.float32) * gain * wb[c], 0, 255).astype(np.uint8)
        if paper >= 0.999:
            out = corr
        else:      # الشريط بيحدد قد إيه نشيل الظل: 0 = الصفحة زي ما هي، 100 = تشيله كله
            out = np.clip(bgr.astype(np.float32) * (1.0 - paper)
                          + corr.astype(np.float32) * paper, 0, 255).astype(np.uint8)
        del corr, gain, bgl, small, gray, med, mx, bgr
    # ---- 3) التباين: نقطة سودة ونقطة بيضا حسب الشريط (0 = من غير أي تغيير)
    if con > 0.001:
        black = 45.0 * con
        white = 255.0 - 40.0 * con
        x = np.arange(256, dtype=np.float32)
        lut = (255.0 * np.clip((x - black) / (white - black), 0, 1)
               ** (1.0 + 1.2 * con)).astype(np.uint8)
        cv2.LUT(out, lut, dst=out)
        del x, lut
    # ---- 3a) المستويات: أسود/جاما/أبيض لكل قناة زي فوتوشوب، والمخرج كمان
    if lut_r is not None:
        _ch3 = cv2.split(out)
        cv2.LUT(_ch3[0], lut_b, dst=_ch3[0])
        cv2.LUT(_ch3[1], lut_g, dst=_ch3[1])
        cv2.LUT(_ch3[2], lut_r, dst=_ch3[2])
        out = cv2.merge(_ch3)
        del _ch3
    # ---- 3b) الورقة بيضا صريحة: بعد القسمة الأرضية بقت مستوية على بياض الورقة،
    #      فأي درجة قريبة من البياض ده بتبقى أبيض صريح (مفيش رمادي فاتح ولا كريمي فاضل).
    #      الحبر ما بيتأثرش: الأسود × أي حاجة = أسود، والحروف الغامقة تحت الحد بكتير.
    if paper > 0.001:      # بياض الورقة نفسه بس: البكسل اللي كل قنواته فاتحة، مش الألوان
        try:
            _hi = int(255 - round(13 * paper))
            _wm = np.min(out, axis=2) >= _hi
            out[_wm] = 255
            del _wm
        except Exception:
            pass
    if spec > 0:
        out = cv2.medianBlur(out, 5 if spec > 55 else 3)
    # ---- 4) الحبر: الحروف تتخن شوية (المناطق الغامقة تكبر) وتغمق أنصاف درجاتها.
    #      الورق الأبيض ما بيتأثرش، فالأرضية تفضل بيضا والحبر يبان أتقل.
    if ink > 0.02:
        try:
            _k3 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
            thick = cv2.erode(out, _k3, iterations=1)
            cv2.addWeighted(out, 1.0 - min(0.55, ink * 0.55), thick, min(0.55, ink * 0.55), 0, dst=out)
            del thick
            if ink > 0.5:      # حبر عالي: غمقة زيادة في أنصاف الدرجات، والأبيض يفضل أبيض
                xd = np.arange(256, dtype=np.float32)
                lut2 = np.clip(xd * (1.0 - (ink - 0.5) * 0.5 * (1.0 - xd / 255.0)), 0, 255).astype(np.uint8)
                cv2.LUT(out, lut2, dst=out)
        except Exception:
            pass
    # ---- 5) توضيح الحواف بقوة تناسب دقة الصورة
    est = float(dpi) if dpi else max(h, w) / 11.7
    sigma = float(np.clip(est / 200.0, 0.8, 3.0))
    if sharp > 0.02:
        soft = cv2.GaussianBlur(out, (0, 0), sigma)
        cv2.addWeighted(out, 1.0 + sharp, soft, -sharp, 0, dst=out)
        del soft
        if sharp > 0.5:    # حدة زيادة بنصف قطر صغير على الحروف نفسها بعد الحبر
            soft = cv2.GaussianBlur(out, (0, 0), 0.8)
            cv2.addWeighted(out, 1.0 + sharp * 0.45, soft, -sharp * 0.45, 0, dst=out)
            del soft
    if mode == "bw":
        g = cv2.cvtColor(out, cv2.COLOR_BGR2GRAY)
        _, b = cv2.threshold(g, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        out = cv2.cvtColor(b, cv2.COLOR_GRAY2BGR)
    cv2.cvtColor(out, cv2.COLOR_BGR2RGB, dst=out)
    return Image.fromarray(out)


def enhance_image(img, dpi=None, p=None):
    """تحسين الصور المتصورة: OpenCV لو موجود (أحسن بكتير)، وإلا النسخة الاحتياطية."""
    if HAS_CV:
        try:
            return _enhance_cv(img, dpi, p)
        except Exception:
            pass
    return _enhance_pil(img, p)


# ====================================================================
#  القص التلقائي وتعديل الميل لصور الموبايل (يحتاج opencv + numpy)
# ====================================================================
_FIX_CACHE = {}
_FIX_LOCK = threading.Lock()
_RATIOS = (297 / 210.0, 11 / 8.5)      # A4 و Letter: لو النسبة قريبة منهم نضبطها بالظبط


def _order_quad(pts):
    pts = np.array(pts, dtype="float32").reshape(4, 2)
    s, d = pts.sum(axis=1), pts[:, 1] - pts[:, 0]
    return np.array([pts[np.argmin(s)], pts[np.argmin(d)],
                     pts[np.argmax(s)], pts[np.argmax(d)]], dtype="float32")   # tl, tr, br, bl


def _quad_from_contour(cnt):
    hull = cv2.convexHull(cnt)
    peri = cv2.arcLength(hull, True)
    for eps in (0.01, 0.02, 0.03, 0.04, 0.06, 0.08):
        ap = cv2.approxPolyDP(hull, eps * peri, True)
        if len(ap) == 4:
            return _order_quad(ap)
        if len(ap) < 4:
            break
    return _order_quad(cv2.boxPoints(cv2.minAreaRect(hull)))


def _ink_mask(gray):
    return cv2.adaptiveThreshold(cv2.GaussianBlur(gray, (3, 3), 0), 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                                 cv2.THRESH_BINARY_INV, 25, 12)


def _text_mask(gray):
    """حبر الكلام بس: نشيل الكتل الكبيرة (أرضية المكتب، خلفية غامقة، كعب الكتاب)
    عشان «الحبر» اللي بنحميه ونقيسه يبقى الكلام، مش الخلفية."""
    ink = _ink_mask(gray)
    try:
        n, lab, stats, _ = cv2.connectedComponentsWithStats(ink, connectivity=8)
        big = max(80, int(0.004 * ink.size))
        out = np.zeros_like(ink)
        for i in range(1, n):
            if stats[i, cv2.CC_STAT_AREA] <= big:
                out[lab == i] = 255
        return out if np.count_nonzero(out) > 0 else ink
    except Exception:
        return ink


def _contains_ink(quad, ink):
    """نسبة الكلام الموجود جوه المستطيل (المستطيل الصح لازم يشمل الكتابة كلها تقريباً)."""
    total = int(np.count_nonzero(ink))
    if total < 30:
        return 1.0
    m = np.zeros(ink.shape, np.uint8)
    c = quad.mean(axis=0)
    cv2.fillConvexPoly(m, (c + (quad - c) * 1.03).astype("int32"), 255)
    return float(np.count_nonzero(cv2.bitwise_and(ink, m))) / total


def _ink_box(ink):
    """أول وآخر بكسل فيه حبر: (x0, y0, x1, y1) أو None لو الصفحة فاضية."""
    if ink is None:
        return None
    ys, xs = np.where(ink > 0)
    if not len(xs):
        return None
    return int(xs.min()), int(ys.min()), int(xs.max()), int(ys.max())


def _ink_stats(ink):
    """مكوّنات الحبر مرة واحدة: (label, مساحة كل مكوّن, المكوّنات اللي تتحسب, العدد)."""
    n, lab, st, _ = cv2.connectedComponentsWithStats((ink > 0).astype(np.uint8), connectivity=8)
    tot = st[:, cv2.CC_STAT_AREA].astype(np.int64)
    ok = np.array([i for i in range(1, n) if tot[i] >= 8], dtype=np.int64)
    return lab, tot, ok, n


def _quad_cuts(quad, shape, lab, tot, ok, nlab):
    """هل المستطيل بيقطع أي سطر/كلمة نصها جوه ونصها بره؟ (ده بالظبط «بيقص الكلام»)"""
    h, w = shape
    if not len(ok):
        return False
    m = np.zeros((h, w), np.uint8)
    cv2.fillConvexPoly(m, np.round(quad).astype("int32"), 255)
    sub = lab[m > 0]
    if not sub.size:
        return False
    ins = np.bincount(sub, minlength=nlab)
    v = ins[ok]
    return bool(np.any((v > 0) & (v < tot[ok])))


def _grow_quad(quad, shape, lab, tot, ok, nlab, tries=30):
    """نكبّر المستطيل لحد ما ما يقطعش كلام. لو مش ممكن: None (يعني من غير قص خالص)."""
    if not _quad_cuts(quad, shape, lab, tot, ok, nlab):
        return quad
    h, w = shape
    c = quad.mean(axis=0)
    q = quad.astype("float32").copy()
    for _ in range(tries):
        q = (c + (q - c) * 1.05).astype("float32")
        q[:, 0] = np.clip(q[:, 0], 0, w - 1)
        q[:, 1] = np.clip(q[:, 1], 0, h - 1)
        if not _quad_cuts(q, shape, lab, tot, ok, nlab):
            return q
        if (q[:, 0].min() <= 0.5 and q[:, 0].max() >= w - 1.5
                and q[:, 1].min() <= 0.5 and q[:, 1].max() >= h - 1.5):
            break
    return None


def _quad_has_box(quad, box, shape, pad=0):
    """المستطيل بيشمل صندوق الحبر كله؟ (الضلع نفسه بيتقاس بنفس النقاط اللي بتتقص)"""
    if box is None:
        return True
    h, w = shape
    m = np.zeros((h, w), np.uint8)
    cv2.fillConvexPoly(m, np.round(quad).astype("int32"), 255)
    x0, y0, x1, y1 = box
    x0 = max(0, x0 - pad); y0 = max(0, y0 - pad)
    x1 = min(w - 1, x1 + pad); y1 = min(h - 1, y1 + pad)
    pts = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
    return all(m[min(h - 1, max(0, int(y))), min(w - 1, max(0, int(x)))] for x, y in pts)


def _fit_quad_to_ink(quad, ink, shape, pad=3):
    """القص عمره ما يطلع من جوّه الكلام: لو المستطيل بيقص حبر نكبّره لحد ما يشيله كله.
    (الافتراض الغلط القديم: مستطيل بيغطي ٦٠٪ من الحبر كان يعتبر صح)"""
    box = _ink_box(ink)
    if box is None:
        return quad
    if _quad_has_box(quad, box, shape, pad):
        return quad
    c = quad.mean(axis=0)
    q = quad.astype("float32").copy()
    for _ in range(40):
        q = (c + (q - c) * 1.04).astype("float32")
        if _quad_has_box(q, box, shape, pad):
            break
    h, w = shape
    q[:, 0] = np.clip(q[:, 0], 0, w - 1)
    q[:, 1] = np.clip(q[:, 1], 0, h - 1)
    return q


def _edge_support(quad, edge, shape):
    """نسبة نقاط أضلاع المستطيل اللي عليها حافة حقيقية (الورقة الصح حوافها واضحة، والمستطيل الغلط لأ)."""
    h, w = shape
    hit = tot = 0
    for i in range(4):
        a, b = quad[i], quad[(i + 1) % 4]
        for t in np.linspace(0.04, 0.96, 40):
            x, y = a + (b - a) * t
            tot += 1
            if x < 4 or y < 4 or x > w - 5 or y > h - 5:       # الضلع على حدود الصورة (الورقة مقطوعة)
                hit += 1
                continue
            hit += 1 if edge[int(y), int(x)] else 0
    return hit / float(max(tot, 1))


def _quad_score(quad, shape, cnt_area, ink=None, edge=None, ist=None):
    h, w = shape
    qa = cv2.contourArea(quad)
    frac = qa / float(w * h)
    if frac < 0.18 or frac > 0.985:
        return 0.0
    for i in range(4):                       # زوايا قريبة من 90° (مع تسامح للمنظور)
        a, b, c = quad[i - 1], quad[i], quad[(i + 1) % 4]
        v1, v2 = a - b, c - b
        den = float(np.linalg.norm(v1) * np.linalg.norm(v2))
        if den < 1e-6:
            return 0.0
        ang = math.degrees(math.acos(max(-1.0, min(1.0, float(np.dot(v1, v2)) / den))))
        if not 55 <= ang <= 125:
            return 0.0
    score = (frac ** 0.5) * min(1.0, cnt_area / max(qa, 1.0))
    if edge is not None:
        score *= _edge_support(quad, edge, (h, w)) ** 2
    if ist is not None:
        if _quad_cuts(quad, (h, w), *ist):    # مستطيل بيقطع كلام = مستطيل غلط، مهما كان شكله
            return 0.0
    return score


def _content_quad(ink, shape):
    """خطة بديلة: لو حدود الورقة مش واضحة نقص حوالين الكتابة نفسها بهامش."""
    h, w = shape
    k = cv2.getStructuringElement(cv2.MORPH_RECT, (max(3, w // 60), max(3, w // 60)))
    m = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
    m = cv2.dilate(m, k)
    cs, _ = cv2.findContours(m, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    cs = [c for c in cs if cv2.contourArea(c) > 0.0004 * w * h]
    if not cs:
        return None
    (cx, cy), (rw, rh), ang = cv2.minAreaRect(np.concatenate(cs))
    if rw < 0.15 * w and rh < 0.15 * h:
        return None
    rw, rh = rw * 1.12 + 0.04 * min(w, h), rh * 1.12 + 0.04 * min(w, h)
    q = _order_quad(cv2.boxPoints(((cx, cy), (rw, rh), ang)))
    q[:, 0] = np.clip(q[:, 0], 0, w - 1)
    q[:, 1] = np.clip(q[:, 1], 0, h - 1)
    return q


def _find_paper_quad(bgr):
    """يدوّر على حدود الورقة داخل الصورة بعدة طرق ويرجع أحسن مستطيل (4 نقاط) أو None."""
    h, w = bgr.shape[:2]
    blur = cv2.GaussianBlur(bgr, (7, 7), 0)
    gray = cv2.cvtColor(blur, cv2.COLOR_BGR2GRAY)
    masks = []
    _, m = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)       # ورقة أفتح من الخلفية
    masks.append(m)
    bw = max(4, min(h, w) // 25)                                                  # ورقة مختلفة عن لون الحواف
    border = np.concatenate([blur[:bw].reshape(-1, 3), blur[-bw:].reshape(-1, 3),
                             blur[:, :bw].reshape(-1, 3), blur[:, -bw:].reshape(-1, 3)])
    bg = np.median(border, axis=0)
    dist = np.linalg.norm(blur.astype("float32") - bg.astype("float32"), axis=2)
    dist = np.clip(dist * 2, 0, 255).astype("uint8")
    _, m2 = cv2.threshold(dist, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    masks.append(m2)
    k = cv2.getStructuringElement(cv2.MORPH_RECT, (max(5, w // 35), max(5, w // 35)))
    cands = []
    for m in masks:
        m = cv2.morphologyEx(m, cv2.MORPH_CLOSE, k)
        m = cv2.morphologyEx(m, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)))
        cs, _ = cv2.findContours(m, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        cands += sorted(cs, key=cv2.contourArea, reverse=True)[:3]
    flat = cv2.createCLAHE(clipLimit=3.0, tileGridSize=(4, 4)).apply(gray)       # يظهر حواف الورقة الفاتحة
    for lo, hi, g in ((30, 110, gray), (12, 40, flat)):
        edges = cv2.Canny(g, lo, hi)
        edges = cv2.dilate(edges, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)), iterations=2)
        cs, _ = cv2.findContours(edges, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
        cands += sorted(cs, key=cv2.contourArea, reverse=True)[:5]
    ink = _text_mask(gray)
    ist = _ink_stats(ink)
    sob = cv2.GaussianBlur(gray, (5, 5), 0)
    mag = cv2.magnitude(cv2.Sobel(sob, cv2.CV_32F, 1, 0, ksize=3), cv2.Sobel(sob, cv2.CV_32F, 0, 1, ksize=3))
    edge = cv2.dilate((mag > 14).astype("uint8"), np.ones((7, 7), np.uint8))
    best, best_s = None, 0.0
    for c in cands:
        if cv2.contourArea(c) < 0.15 * w * h:
            continue
        q = _quad_from_contour(c)
        sc = _quad_score(q, (h, w), cv2.contourArea(c), ink, edge, ist)
        if sc > best_s:
            best, best_s = q, sc
    if best_s < 0.3:
        q = _content_quad(ink, (h, w))
        if q is not None and _quad_score(q, (h, w), cv2.contourArea(q), ink, None, ist) > 0:
            return q
    return best


def _estimate_skew(gray):
    """زاوية ميل سطور الكلام بالدرجات (0 لو مفيش ميل واضح)."""
    h, w = gray.shape
    ink = cv2.adaptiveThreshold(cv2.GaussianBlur(gray, (3, 3), 0), 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                                cv2.THRESH_BINARY_INV, 25, 12)
    if ink.mean() / 255.0 < 0.004:
        return 0.0

    def score(a):
        r = cv2.warpAffine(ink, cv2.getRotationMatrix2D((w / 2.0, h / 2.0), a, 1.0), (w, h))
        return float(r.sum(axis=1).astype("float64").var())
    best = max(np.arange(-10, 10.01, 1.0), key=score)
    best = max(np.arange(best - 1, best + 1.01, 0.2), key=score)
    if score(best) < score(0.0) * 1.04 or abs(best) < 0.4:
        return 0.0
    return float(best)


def _skew_quad(w, h, ang):
    """نفس مقاس الصورة لكن مايل بزاوية ang: الصورة كلها بتتعدل من غير ما نقص من الكلام (الأركان بتبقى بيضاء)."""
    a = math.radians(-ang)
    ca, sa = math.cos(a), math.sin(a)
    pts = [(-w / 2.0, -h / 2.0), (w / 2.0, -h / 2.0), (w / 2.0, h / 2.0), (-w / 2.0, h / 2.0)]
    return np.array([[w / 2.0 + x * ca - y * sa, h / 2.0 + x * sa + y * ca] for x, y in pts], dtype="float32")


def _refine_quad(gray, quad):
    """لو الكلام لسه مايل جوه المستطيل (مثلاً الورقة مقطوعة من الصورة) نلف المستطيل لحد ما يستقيم."""
    def residual(q):
        tl, tr, br, bl = q
        W = int(max(np.linalg.norm(tr - tl), np.linalg.norm(br - bl)))
        H = int(max(np.linalg.norm(bl - tl), np.linalg.norm(br - tr)))
        if W < 80 or H < 80:
            return 0.0
        dst = np.array([[0, 0], [W - 1, 0], [W - 1, H - 1], [0, H - 1]], dtype="float32")
        wimg = cv2.warpPerspective(gray, cv2.getPerspectiveTransform(q.astype("float32"), dst),
                                   (W, H), borderValue=255)
        return _estimate_skew(wimg)
    r0 = residual(quad)
    if abs(r0) < 0.6:
        return quad
    c = quad.mean(axis=0)
    best, best_r = quad, abs(r0)
    for sgn in (1.0, -1.0):
        t = math.radians(sgn * r0)
        rot = np.array([[math.cos(t), -math.sin(t)], [math.sin(t), math.cos(t)]], dtype="float32")
        q2 = ((quad - c) @ rot.T + c).astype("float32")
        r = abs(residual(q2))
        if r < best_r - 0.2:
            best, best_r = q2, r
    return best


def _is_flat_scan(bgr):
    """صفحة ممسوحة بالسكانر (الحواف نفس لون الورقة، مفيش خلفية): مفيش داعي للقص، تعديل الميل بس."""
    h, w = bgr.shape[:2]
    g = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    b = max(3, int(min(h, w) * 0.03))
    strip = np.concatenate([g[:b].ravel(), g[-b:].ravel(), g[:, :b].ravel(), g[:, -b:].ravel()])
    centre = g[h // 5:h - h // 5, w // 5:w - w // 5]
    paper = float(np.percentile(centre, 75))
    return float(np.median(strip)) >= paper - 6 and float(strip.std()) < 20 and paper > 170


def _detect_fix(bgr, pw, ph):
    """bgr = صورة مصغّرة للصفحة، pw/ph = مقاس الصفحة بالنقاط. يرجع dict(quad, size, kind) أو None."""
    h, w = bgr.shape[:2]
    quad = None if _is_flat_scan(bgr) else _find_paper_quad(bgr)
    kind = "crop"
    if quad is None:
        ang = _estimate_skew(cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY))
        if not ang:
            return None
        quad, kind = _skew_quad(w, h, ang), "straighten"
    else:
        c = quad.mean(axis=0)
        quad = c + (quad - c) * 0.994                 # نشيل خط ظل حافة الورقة
        _g = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
        quad = _refine_quad(_g, quad.astype("float32"))
        quad = _grow_quad(quad, (h, w), *_ink_stats(_text_mask(_g)))
        if quad is None:          # مستحيل نكبّره من غير ما يقطع كلام: من غير قص أحسن
            return None
    sx, sy = pw / float(w), ph / float(h)
    quad = (quad * np.array([sx, sy], dtype="float32")).astype("float32")
    tl, tr, br, bl = quad
    cw = (np.linalg.norm(tr - tl) + np.linalg.norm(br - bl)) / 2.0
    ch = (np.linalg.norm(bl - tl) + np.linalg.norm(br - tr)) / 2.0
    if cw < 20 or ch < 20:
        return None
    lo, hi = min(cw, ch), max(cw, ch)
    for r in _RATIOS:                                  # نسبة A4/Letter بالظبط لو قريبين
        if abs(hi / lo - r) / r < 0.05:
            lo = hi / r
            cw, ch = (hi, lo) if cw >= ch else (lo, hi)
            break
    return dict(quad=quad, size=(float(cw), float(ch)), kind=kind, pw=float(pw), ph=float(ph))


def scan_fix(doc, index):
    """يرجع تصحيح القص/الميل لصفحة متصورة (ويتخزّن) أو None."""
    if not (HAS_CV and fitz):
        return None
    try:
        name = getattr(doc, "name", "") or ""
        try:
            stamp = os.path.getmtime(name)
        except Exception:
            stamp = 0
        key = (name, stamp, index)
        with _FIX_LOCK:
            if key in _FIX_CACHE:
                return _FIX_CACHE[key]
        page = doc[index]
        fx = None
        if page_is_scan(page):
            r = page.rect
            sc = 800.0 / max(r.width, r.height, 1.0)
            pix = page.get_pixmap(matrix=fitz.Matrix(sc, sc), alpha=False)
            rgb = np.array(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
            fx = _detect_fix(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR), r.width, r.height)
        with _FIX_LOCK:
            if len(_FIX_CACHE) > 400:
                _FIX_CACHE.clear()
            _FIX_CACHE[key] = fx
        return fx
    except Exception:
        return None


def _crop_amount(fx, crop):
    """«قص الحواف»: 0 = من غير قص خالص، 100 = قص على حدود الورقة اللي اتلقطت،
    واللي بينهم بينوّس المستطيل بين الصفحة كلها والمستطيل الصح (عمره ما يزيد عن الصح)."""
    if not fx:
        return fx
    try:
        k = max(0.0, min(1.0, float(crop) / 100.0))
    except Exception:
        k = 1.0
    if k >= 0.999:
        return fx
    try:
        q = np.asarray(fx["quad"], dtype="float32")
        pw, ph = float(fx.get("pw") or 0.0), float(fx.get("ph") or 0.0)
        if pw <= 1 or ph <= 1 or q.shape != (4, 2):
            return fx
        page = np.array([[0, 0], [pw, 0], [pw, ph], [0, ph]], dtype="float32")
        q2 = (page + (q - page) * k).astype("float32")
        tl, tr, br, bl = q2
        cw = (np.linalg.norm(tr - tl) + np.linalg.norm(br - bl)) / 2.0
        ch = (np.linalg.norm(bl - tl) + np.linalg.norm(br - tr)) / 2.0
        if cw < 20 or ch < 20:
            return fx
        out = dict(fx)
        out["quad"] = q2
        out["size"] = (float(cw), float(ch))
        return out
    except Exception:
        return fx


def effective_sizes(doc, sizes, pages, S):
    """مقاسات الصفحات بعد القص (للصفحات المتصورة فقط ولو التحسين شغال)."""
    if not (S.get("enhance") and HAS_CV):
        return sizes
    out = list(sizes)
    for p in pages:
        if p is None:
            continue
        fx = _crop_amount(scan_fix(doc, p), S.get("enhance_crop", 100))
        if fx:
            out[p] = fx["size"]
    return out


def warp_page(img, fx, sc):
    """يقص الورقة من صورة الصفحة الكاملة ويعدّل المنظور لمستطيل مستقيم."""
    cw, ch = fx["size"]
    W, H = max(1, int(round(cw * sc))), max(1, int(round(ch * sc)))
    src = (fx["quad"] * sc).astype("float32")
    dst = np.array([[0, 0], [W - 1, 0], [W - 1, H - 1], [0, H - 1]], dtype="float32")
    M = cv2.getPerspectiveTransform(src, dst)
    arr = cv2.warpPerspective(np.array(img.convert("RGB")), M, (W, H),
                              flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_CONSTANT,
                              borderValue=(255, 255, 255))
    return Image.fromarray(arr)


def crop_norm(img, rc):
    """يقص مستطيل محدد بنسب (0..1) من الصورة."""
    try:
        w, h = img.size
        x0, y0, x1, y1 = [max(0.0, min(1.0, float(v))) for v in rc]
        if x1 - x0 < 0.02 or y1 - y0 < 0.02:
            return img
        a, b = int(x0 * w), int(y0 * h)
        c, d = max(a + 2, int(x1 * w)), max(b + 2, int(y1 * h))
        return img.crop((a, b, c, d))
    except Exception:
        return img


def _trim_paper(img, max_frac=0.28):
    """يشيل الحواف الغامقة (أرضية أو خلفية) اللي فاضلة حوالين الورقة بعد القص."""
    if not HAS_NP:
        return img
    try:
        arr = np.asarray(img.convert("L"), dtype=np.uint8)
        h, w = arr.shape
        if h < 40 or w < 40:
            return img
        centre = arr[h // 4:3 * h // 4, w // 4:3 * w // 4]
        paper = float(np.percentile(centre, 75))
        if paper < 110:
            return img
        dark = arr < max(55, paper * 0.62)
        rowf, colf = dark.mean(axis=1), dark.mean(axis=0)
        mt, ml = int(h * max_frac), int(w * max_frac)
        top = 0
        while top < mt and rowf[top] > 0.55:
            top += 1
        bot = h - 1
        while bot > h - 1 - mt and rowf[bot] > 0.55:
            bot -= 1
        left = 0
        while left < ml and colf[left] > 0.55:
            left += 1
        right = w - 1
        while right > w - 1 - ml and colf[right] > 0.55:
            right -= 1
        ib = _ink_box(_text_mask(arr))    # الحواف الغامقة تتشال، بس عمرها ما تدخل في الكلام
        if ib is not None:
            mg = max(2, int(min(h, w) * 0.006))
            top = min(top, max(0, ib[1] - mg))
            bot = max(bot, min(h - 1, ib[3] + mg))
            left = min(left, max(0, ib[0] - mg))
            right = max(right, min(w - 1, ib[2] + mg))
        if right - left < w * 0.55 or bot - top < h * 0.55:
            return img
        if (top, left, bot, right) == (0, 0, h - 1, w - 1):
            return img
        return img.crop((left, top, right + 1, bot + 1))
    except Exception:
        return img


def _straighten_page(img, max_deg=6.0):
    """يعدّل الميل اللي فاضل بعد القص (سطور الكلام هي اللي بتحدد الزاوية)."""
    if not HAS_CV:
        return img
    try:
        small = img.copy()
        small.thumbnail((900, 900), Image.BILINEAR)
        g = cv2.cvtColor(np.array(small.convert("RGB")), cv2.COLOR_RGB2GRAY)
        ang = _estimate_skew(g)
        if abs(ang) < 0.4 or abs(ang) > max_deg:
            return img

        def score(im):
            a = np.asarray(im.convert("L"), dtype=np.float32)
            return float(a.mean(axis=1).std())

        best_ang, best_sc = 0.0, score(small)
        for a in (ang, -ang):
            s = score(small.rotate(a, resample=Image.BICUBIC, expand=False, fillcolor="white"))
            if s > best_sc * 1.01:
                best_ang, best_sc = a, s
        if not best_ang:
            return img
        rot = img.rotate(best_ang, resample=Image.BICUBIC, expand=False, fillcolor="white")
        try:
            n0 = int(np.count_nonzero(_ink_mask(cv2.cvtColor(np.array(img.convert("RGB")),
                                                             cv2.COLOR_RGB2GRAY))))
            n1 = int(np.count_nonzero(_ink_mask(cv2.cvtColor(np.array(rot.convert("RGB")),
                                                             cv2.COLOR_RGB2GRAY))))
            if n1 < n0 - max(20, int(0.002 * n0)):    # اللف قص حبر: نلف على لوحة أكبر
                return img.rotate(best_ang, resample=Image.BICUBIC, expand=True, fillcolor="white")
        except Exception:
            pass
        return rot
    except Exception:
        return img


def enhanced_page_image(doc, index, sc, crop=0, rect=None, prm=None, after=True, ret_src=False):
    """صفحة واحدة بعد التحسين، بنفس ترتيب مسار الطباعة بالظبط:
    قص الورقة (warp)، شيل الحواف الغامقة، تعديل الميل، «قص أكتر»، التحديد اليدوي، وبعدين التحسين.
    نافذة التحسين و«حفظ نسخة» بيستعملوا الدالة دي، فاللي بيتحفظ زي اللي بيتطبع بالظبط."""
    img = render_page(doc[index], sc, None, False)
    if crop > 0:
        try:
            fx = _crop_amount(scan_fix(doc, index), crop)
            if fx:
                img = warp_page(img, fx, sc)
                img = _trim_paper(img)
                img = _straighten_page(img)
            elif page_is_scan(doc[index]):
                img = _trim_paper(img)           # الحواف الغامقة حتى لو القص التلقائي مش لاقي حدود
        except Exception:
            pass
    if rect:
        img = crop_norm(img, rect)               # التحديد اليدوي للصفحة دي
    src = img                                  # الصفحة قبل التحسين (للهيستوجرام والقطّارات)
    if after:
        img = enhance_image(img, dpi=sc * 72.0, p=prm)
    return (img, src) if ret_src else img


def enhanced_target_path(path):
    """اسم ملف النسخة المحسّنة جنب الأصل: name_enh.pdf، ولو موجود name_enh2.pdf وهكذا.
    الأصل ما بيتكتبش عليه أبدًا."""
    folder = os.path.dirname(os.path.abspath(path))
    stem = os.path.splitext(os.path.basename(path))[0]
    cand = os.path.join(folder, stem + "_enh.pdf")
    k = 2
    while os.path.exists(cand) and k < 1000:
        cand = os.path.join(folder, "%s_enh%d.pdf" % (stem, k))
        k += 1
    return cand


def bw_page(img):
    """(مش مستخدمة من v200: الخيار رجع رمادي) أسود وأبيض للورق والصور تفضل رمادي.

    الورقة بتتقسم مربعات، وكل مربع فيه نسبة كبيرة من الدرجات الوسطى
    يبقى ده صورة. مربعات الصور بتتحول رمادي، والباقي أبيض وأسود خالص.
    """
    g = img.convert("L")
    W, H = g.size
    block = max(8, int(round(W / 140.0)))
    bw, bh = max(1, W // block), max(1, H // block)
    if bw < 4 or bh < 4:
        return g.point(lambda v: 255 if v > 160 else 0).convert("1")
    mid = g.point(lambda v: 255 if 60 <= v <= 200 else 0).resize((bw, bh), Image.BOX)
    lum = g.resize((bw, bh), Image.BOX)
    mp, lp = mid.load(), lum.load()
    m = bytearray(bw * bh)
    for y in range(bh):
        row = y * bw
        for x in range(bw):
            if mp[x, y] > 76 and 30 <= lp[x, y] <= 235:
                m[row + x] = 1
    seen = bytearray(bw * bh)
    boxes = []
    min_area = max(6, int(bw * bh * 0.004))
    for y in range(bh):
        for x in range(bw):
            if not m[y * bw + x] or seen[y * bw + x]:
                continue
            stack = [(x, y)]
            seen[y * bw + x] = 1
            n = 0
            x0 = x1 = x
            y0 = y1 = y
            while stack:
                cx, cy = stack.pop()
                n += 1
                if cx < x0:
                    x0 = cx
                if cx > x1:
                    x1 = cx
                if cy < y0:
                    y0 = cy
                if cy > y1:
                    y1 = cy
                for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
                    if 0 <= nx < bw and 0 <= ny < bh:
                        j = ny * bw + nx
                        if m[j] and not seen[j]:
                            seen[j] = 1
                            stack.append((nx, ny))
            if n >= min_area:
                boxes.append((x0, y0, x1, y1))
    if not boxes:
        return g.point(lambda v: 255 if v > 160 else 0).convert("1")
    out = g.point(lambda v: 255 if v > 160 else 0)
    for x0, y0, x1, y1 in boxes:
        px0, py0 = max(0, (x0 - 1) * block), max(0, (y0 - 1) * block)
        px1, py1 = min(W, (x1 + 2) * block), min(H, (y1 + 2) * block)
        if px1 - px0 < 4 or py1 - py0 < 4:
            continue
        out.paste(g.crop((px0, py0, px1, py1)), (px0, py0))
    return out


SS_MAX = 3.0             # أقصى مضاعفة لرسم المعاينة قبل التنعيم (يعني حوالي ٢٥٠-٣٠٠ نقطة)
SS_MAX_MP = 40.0          # أقصى حجم للصورة الوسيطة (ميجابكسل) عشان الرام ما تتقلش


def _ss_factor(w, h, cap_mp=SS_MAX_MP, top=SS_MAX):
    """أكبر مضاعفة تخلي الصورة الوسيطة تحت الحد، ومش أقل من ١."""
    try:
        (w, h) = (max(1.0, float(w)), max(1.0, float(h)))
        f = math.sqrt((cap_mp * 1e6) / (w * h))
    except Exception:
        return 1.0
    return max(1.0, min(top, f))


# ====================================================================
#  الطباعة ما تقفلش الواجهة: كل مكنة بترسم ورقة، والقايمة لازم ترد في نفس الوقت
# ====================================================================
RENDER_MAX = max(1, min(3, (os.cpu_count() or 4) - 1))   # نسيب معالج فاضي للواجهة
_RENDER_SLOTS = threading.Semaphore(RENDER_MAX)


class _render_slot(object):
    """محدودية على رسم الصفحات في نفس اللحظة: مكنتين بيطبعوا ما يشغلوش كل المعالجات."""

    def __enter__(self):
        try:
            _RENDER_SLOTS.acquire()
        except Exception:
            pass
        return self

    def __exit__(self, *a):
        try:
            _RENDER_SLOTS.release()
        except Exception:
            pass
        return False


def cpu_yield():
    """نقطة تنفّس: الواجهة تاخد المعالج بين ورقة وورقة (٥ ثانية/٠ مش وقت حقيقي)."""
    try:
        time.sleep(0)
    except Exception:
        pass


# ====================================================================
#  لوج العمليات البطيئة: بدل ما نخمّن، أي عملية فوق ١٥٠ مللي بتتكتب بسطر واحد
# ====================================================================
SLOW_MS = 150.0        # أكتر من كده يبقى بطيء ويستاهل سطر في اللوج
SLOW_MAX = 60          # وبحد أقصى ٦٠ سطر، عشان اللوج ما يتقفلش لو حصل بطء كل شوية
_SLOW = {"n": 0, "lock": threading.Lock()}


PERF = {"rows": collections.deque(maxlen=20), "totals": {}, "lock": threading.Lock()}

PERF_KINDS = ("preview rough render", "preview render", "preview refresh", "print page",
              "print file", "enhance", "watch", "office convert")


def perf_kind(what):
    """نوع العملية من اسمها: أول نوع معروف يطابق أول الكلام."""
    w = (what or "").strip()
    for k in PERF_KINDS:
        if w.startswith(k):
            return k
    return (w.split(":")[0].split(" ")[0] if w else "other")


def perf_add(what, ms):
    """تسجيل عملية بطيئة: آخر ٢٠ (الأحدث الأول) + مجموع وعدد لكل نوع."""
    try:
        k = perf_kind(what)
        with PERF["lock"]:
            PERF["rows"].appendleft((time.time(), k, what, float(ms)))
            t = PERF["totals"].setdefault(k, [0, 0.0])
            t[0] += 1
            t[1] += float(ms)
    except Exception:
        pass


def perf_text(state, rows, totals, limit=20):
    """نص قسم الأداء: سطر الحالة، آخر العمليات البطيئة، والمجموع لكل نوع. (بايت نقي، يتختبر لوحده)"""
    out = []
    st = state or {}
    out.append("Now:  %s threads, %s printing, %s preview  ·  memory %s  ·  CPU %s"
               % (st.get("threads", "?"), st.get("printing", "?"), st.get("preview", "?"),
                  st.get("mem", "-"), st.get("cpu", "-")))
    out.append("")
    out.append("Slowest last %d (newest first):" % limit)
    if not rows:
        out.append("  nothing slow yet (nothing over %d ms)" % int(SLOW_MS))
    for (ts, kind, what, ms) in list(rows)[:limit]:
        try:
            when = time.strftime("%H:%M:%S", time.localtime(ts))
        except Exception:
            when = "--:--:--"
        extra = what[len(kind):].strip(" :-") if what.startswith(kind) else what
        out.append("  %s  %-20s %6.0f ms  %s" % (when, kind, ms, extra))
    out.append("")
    out.append("Totals:")
    if not totals:
        out.append("  nothing yet")
    for k in sorted(totals, key=lambda x: -totals[x][1]):
        n, tot = totals[k][0], totals[k][1]
        out.append("  %-22s %3d time(s)  %7.1f s total  %5.0f ms average"
                   % (k, n, tot / 1000.0, tot / float(n or 1)))
    return "\n".join(out)


def proc_state():
    """عدد الخيوط، والمشغول منها، وذاكرة البرنامج ونسبة المعالج — من غير أي عملية خارجية."""
    st = {"threads": 0, "printing": 0, "preview": 0, "mem": "-", "cpu": "-"}
    try:
        names = [t.name or "" for t in threading.enumerate()]
        st["threads"] = len(names)
        st["printing"] = sum(1 for n in names if n.startswith("print:"))
        st["preview"] = sum(1 for n in names if n.startswith("preview"))
    except Exception:
        pass
    try:                                  # ويندوز: ctypes مباشرة (مفيش PowerShell ولا أي عملية)
        import ctypes
        from ctypes import wintypes

        class PMC(ctypes.Structure):
            _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
                        ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
                        ("QuotaPagedPoolUsage", ctypes.c_size_t),
                        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                        ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                        ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]

        k32 = ctypes.windll.kernel32
        psapi = ctypes.windll.psapi
        h = k32.GetCurrentProcess()
        pmc = PMC()
        pmc.cb = ctypes.sizeof(PMC)
        if psapi.GetProcessMemoryInfo(h, ctypes.byref(pmc), pmc.cb):
            st["mem"] = "%d MB" % (pmc.WorkingSetSize // (1024 * 1024))
        kt, ut = wintypes.FILETIME(), wintypes.FILETIME()
        ct, ex = wintypes.FILETIME(), wintypes.FILETIME()
        if k32.GetProcessTimes(h, ctypes.byref(ct), ctypes.byref(ex), ctypes.byref(kt),
                               ctypes.byref(ut)):
            def secs(f):
                return (f.dwHighDateTime << 32 | f.dwLowDateTime) / 1e7
            used = secs(kt) + secs(ut)
            now = time.time()
            prev = proc_state.prev
            proc_state.prev = (now, used)
            if prev:
                dt, du = now - prev[0], used - prev[1]
                if dt > 0.2:
                    st["cpu"] = "%d%%" % max(0, min(999, int(du / dt * 100)))
    except Exception:
        pass
    if st["mem"] == "-":                  # لينكس/ماك: من غير أي عملية برضه
        try:
            import resource
            kb = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
            st["mem"] = "%d MB" % (kb // 1024)
        except Exception:
            pass
    return st


proc_state.prev = None


class slow_op(object):
    """يقيس عملية واحدة؛ لو خدت أكتر من ١٥٠ مللي، سطر واحد في اللوج باللي هي ووقتها."""

    def __init__(self, emit, what):
        self.emit, self.what, self.t0 = emit, what, time.perf_counter()

    def __enter__(self):
        return self

    def __exit__(self, *a):
        try:
            ms = (time.perf_counter() - self.t0) * 1000.0
            if ms >= SLOW_MS:
                log_it = False
                with _SLOW["lock"]:
                    if _SLOW["n"] < SLOW_MAX:
                        _SLOW["n"] += 1
                        log_it = True
                perf_add(self.what, ms)       # قسم الأداء بيقرا من هنا
                if log_it:
                    self.emit("SLOW  %s: %.0f ms" % (self.what, ms))
        except Exception:
            pass
        return False


def render_sheet(doc, sheet, geo, S, page_renderer=None, number=False, stats=None, num_pt=None,
                 ss=False):
    page_renderer = page_renderer or render_page
    img = Image.new("RGB", (max(1, int(geo.W)), max(1, int(geo.H))), "white")
    draw = ImageDraw.Draw(img)
    for pl in sheet:
        page = doc[pl["page"]]
        _crop = S.get("enhance_crop", 100)
        _crop = (100.0 if _crop is True else (0.0 if _crop is False else float(_crop or 0)))
        fx = _crop_amount(scan_fix(doc, pl["page"]), _crop) if (S.get("enhance") and _crop > 0) else None
        _ss = (_ss_factor(pl["w"], pl["h"])
               if (ss and S.get("enhance") and (fx or page_is_scan(page))) else 1.0)
        _sc = pl["sc"] * _ss   # المعاينة بترسم أعلى وتنعّم في الآخر، عشان التحسين يبقى زي الطباعة
        if fx:      # صورة موبايل: قص الورقة + تعديل الميل، وبعدين التحسين
            tile = warp_page(page_renderer(page, _sc, None, S["markups"]), fx, _sc)
            tile = _trim_paper(tile)                 # الحواف الغامقة الزايدة
            tile = _straighten_page(tile)            # الميل اللي فاضل
            if pl["clip"]:
                tile = tile.crop(tuple(int(round(v * _sc)) for v in pl["clip"]))
            if stats is not None:
                stats.setdefault("crop", set()).add(pl["page"])
        else:
            tile = page_renderer(page, _sc, pl["clip"], S["markups"])
            if S.get("enhance") and _crop > 0 and page_is_scan(page):
                tile = _trim_paper(tile)             # الحواف الغامقة حتى لو القص التلقائي مش لاقي حدود
        _rc = (S.get("enh_rects") or {}).get(pl["page"]) if S.get("enhance") else None
        if _rc:
            tile = crop_norm(tile, _rc)              # التحديد اليدوي للصفحة دي
        if S.get("enhance") and page_is_scan(page):
            tile = enhance_image(tile, dpi=_sc * 72.0, p=S.get("enh_params"))
            if stats is not None:
                stats.setdefault("enh", set()).add(pl["page"])
        if number and not pl["clip"]:
            draw_page_number(tile, pl["page"] + 1, _sc, num_pt)
        if _ss > 1.0:              # نرجّع الصفحة لمقاس الشاشة بتنعيم، بعد ما التحسين اتعمل على الأصل
            _tw, _th = tile.size
            tile = tile.resize((max(1, int(round(_tw / _ss))), max(1, int(round(_th / _ss)))),
                               Image.LANCZOS)
        if pl["rot"]:
            tile = tile.rotate(-90, expand=True)
        img.paste(tile, (int(round(pl["x"])), int(round(pl["y"]))))
        if S["handling"] == "multi" and S["multi_border"]:
            draw.rectangle([pl["x"], pl["y"], pl["x"] + pl["w"], pl["y"] + pl["h"]],
                           outline="black", width=max(1, int(geo.dpi / 150)))
        if S["bleed"]:
            draw_marks(draw, pl["x"], pl["y"], pl["w"], pl["h"], geo.dpi)
    return img


class _SheetPrep(object):
    """بيجهّز أوراق الأمر في الخلفية بالترتيب، والمكدس محدود: ورقتين قدام اللي بيتبعت."""

    def __init__(self, render, seq, depth=2):
        self.render = render
        self.seq = seq
        self.q = queue.Queue(maxsize=max(1, int(depth)))
        self.stop_ev = threading.Event()
        self.th = threading.Thread(target=self._run, daemon=True, name="print-prep")

    def start(self):
        self.th.start()
        return self

    def _run(self):
        prev_sh, prev_img = None, None
        for sh in self.seq:
            if self.stop_ev.is_set():
                return
            if sh is prev_sh and prev_img is not None:
                item = (sh, prev_img, None)
            else:
                img = None
                try:
                    img = self.render(sh)
                    item = (sh, img, None)
                except Exception as e:
                    item = (sh, None, e)
                prev_sh, prev_img = sh, img
            while not self.stop_ev.is_set():
                try:
                    self.q.put(item, timeout=0.2)
                    break
                except queue.Full:
                    continue

    def get(self):
        while True:
            try:
                return self.q.get(timeout=0.2)
            except queue.Empty:
                if not self.th.is_alive():
                    return (None, None, RuntimeError("page preparation stopped"))

    def stop(self):
        self.stop_ev.set()
        try:
            self.th.join(5.0)
        except Exception:
            pass


# ====================================================================
#  كاش رسم الورقة بين المكنات
#  لو أكتر من مكنة بتطبع نفس الملف بنفس الإعدادات، الورقة تترسم مرة واحدة
#  والباقي يستناها وياخد نفس الصورة بالظبط. مفيش أي فرق في اللي بيتبعت.
# ====================================================================
# كام دفعة شغالة على كل مكنة دلوقتي: العدّاد بتاع المكنة واحد، فلو أكتر من دفعة
# بتبعت لنفس المكنة في نفس الوقت، الأرقام الحية بترجع لأرقام الدرايفر (لكل أمر لوحده).
_PRN_ACTIVE = {}
_PRN_ACTIVE_LOCK = threading.Lock()


def _prn_active_add(printer):
    with _PRN_ACTIVE_LOCK:
        n = _PRN_ACTIVE.get(printer, 0) + 1
        _PRN_ACTIVE[printer] = n
        return n


def _prn_active_count(printer):
    with _PRN_ACTIVE_LOCK:
        return _PRN_ACTIVE.get(printer, 0)


def _prn_active_done(printer):
    with _PRN_ACTIVE_LOCK:
        n = max(0, _PRN_ACTIVE.get(printer, 1) - 1)
        if n:
            _PRN_ACTIVE[printer] = n
        else:
            _PRN_ACTIVE.pop(printer, None)
        return n


_SHEET_LOCK = threading.Lock()
_SHEET_CACHE = {}          # مفتاح -> {"ev", "img", "stats", "err", "users"}
_SHEET_MAX = 8             # سقف أمان: أقصى عدد أوراق محجوزة في الرام في نفس اللحظة


def _sheet_key(path, geo, sheet, S, number, num_pt):
    """مفتاح الرسم: كل حاجة بتأثر على بكسلات الورقة. لو أي حاجة مش متأكد منها، نرجّع None."""
    try:
        g = (round(float(geo.W), 3), round(float(geo.H), 3), round(float(geo.l), 3),
             round(float(geo.t), 3), round(float(geo.r), 3), round(float(geo.b), 3),
             round(float(geo.dpi), 3))
        er = S.get("enh_rects") or {}
        return (repr(sheet), repr(number), repr(num_pt), file_stamp(path), g,
                repr(S.get("handling")), repr(S.get("bleed")), repr(S.get("gray")),
                repr(S.get("markups")), repr(S.get("enhance")), repr(S.get("enhance_crop")),
                repr(sorted((S.get("enh_params") or {}).items())),
                repr(sorted((str(k), [round(float(x), 6) for x in v]) for k, v in er.items())))
    except Exception:
        return None


def sheet_image(doc, path, sheet, geo, S, number=False, stats=None, num_pt=None):
    """صورة الورقة زي ما هتتبعت للمكنة، بمرة رسم واحدة لو أكتر من مكنة بتطبع نفس الورقة."""
    key = _sheet_key(path, geo, sheet, S, number, num_pt)
    if key is None:                      # مش قادرين نضمن المفتاح: نرسم عادي زي الأول
        return render_sheet(doc, sheet, geo, S, number=number, stats=stats, num_pt=num_pt)
    with _SHEET_LOCK:
        ent = _SHEET_CACHE.get(key)
        owner = ent is None
        if owner:
            ent = {"ev": threading.Event(), "img": None, "stats": None, "err": None, "users": 1}
            _SHEET_CACHE[key] = ent
            while len(_SHEET_CACHE) > _SHEET_MAX:      # سقف أمان: الأقدم يخرج
                old = next((k for k in _SHEET_CACHE if k != key), None)
                if old is None:
                    break
                _SHEET_CACHE.pop(old, None)
        else:
            ent["users"] += 1
    if not owner:                        # مكنة تانية بترسم نفس الورقة: نستناها وناخد صورتها
        ent["ev"].wait(180.0)
        with _SHEET_LOCK:
            ent["users"] -= 1
            if ent["users"] <= 0:
                _SHEET_CACHE.pop(key, None)
        if ent["err"]:
            raise RuntimeError(ent["err"])
        if ent["img"] is None:
            return render_sheet(doc, sheet, geo, S, number=number, stats=stats, num_pt=num_pt)
        if stats is not None and ent["stats"]:
            for k, v in ent["stats"].items():
                stats.setdefault(k, set()).update(v)
        return ent["img"]
    try:
        st = {}
        img = render_sheet(doc, sheet, geo, S, number=number, stats=st, num_pt=num_pt)
        if stats is not None:
            for k, v in st.items():
                stats.setdefault(k, set()).update(v)
        ent["img"], ent["stats"] = img, st
        return img
    except Exception as e:
        ent["err"] = str(e)
        raise
    finally:
        ent["ev"].set()
        with _SHEET_LOCK:
            ent["users"] -= 1
            if ent["users"] <= 0:
                _SHEET_CACHE.pop(key, None)


# ====================================================================
#  كاش المعاينة: قراية الملف مرة واحدة + رسم الورقة مرة واحدة
# ====================================================================
PV_CACHE_MAX = 16          # عدد صور المعاينة اللي تتخزن في الرام (كل واحدة بحجم الكانفس)
PV_ZOOM_MIN, PV_ZOOM_MAX = 1.0, 4.0   # أقل وأكبر تكبير للمعاينة بعجلة الماوس (١ = على قد المكان)
PV_ZOOM_STEP = 1.1                    # خطوة كل ضغطة عجلة (١٠٪)
PV_ZOOM_READ = 1.4                    # دبل كليك على المعاينة: تكبير للقراية (١٤٠٪)
PV_CACHE_MB = 64                      # ميزانية صور المعاينة في الرام (ميجابايت): الأقدم يخرج الأول
KIND_MENU_CELL = 24                  # بكسل: خلية النوع في اللافته الصغيرة اللي بتفتح جنب الحرف
KIND_ORDER = ("doc", "slides", "booklet")   # ترتيب الخلايا في اللافته: T ثم S ثم B
KIND_COLORS = {"doc": "#2f6fb5", "slides": "#d97706", "booklet": "#6d28d9"}
KIND_LETTERS = {"doc": "T", "slides": "S", "booklet": "B"}


def file_stamp(path):
    """بصمة الملف على الديسك (وقت التعديل + الحجم): لو اتغيرت، الكاش بيتلغى."""
    try:
        st = os.stat(path)
        return (st.st_mtime_ns, st.st_size)
    except Exception:
        return None


def doc_stamp(doc):
    """بصمة ملف مفتوح في PyMuPDF (اسمه + وقت تعديله + عدد صفحاته). ملف في الرام = مفيش كاش."""
    try:
        name = getattr(doc, "name", "") or ""
    except Exception:
        name = ""
    if not name or not os.path.exists(name):
        return None
    try:
        n = doc.page_count
    except Exception:
        n = 0
    return (name, file_stamp(name), n)


def doc_sizes(doc):
    """مقاس كل صفحة بالنقط. بيتقري مرة واحدة لكل ملف (غالي في الملفات الكبيرة)."""
    return [(doc[i].rect.width, doc[i].rect.height) for i in range(doc.page_count)]


_READ_CACHE, _READ_LOCK = {}, threading.Lock()


def _cached_read(kind, doc, fn, *a):
    """قراية غالية من الملف (نوعه/لغته/مقاس خطه) مرة واحدة وبتتخزن."""
    key = None
    try:
        st = doc_stamp(doc)
        if st is not None:
            key = (kind, st) + tuple(a)
    except Exception:
        key = None
    if key is not None:
        with _READ_LOCK:
            if key in _READ_CACHE:
                return _READ_CACHE[key]
    val = fn(doc)
    if key is not None:
        with _READ_LOCK:
            if len(_READ_CACHE) > 400:
                _READ_CACHE.clear()
            _READ_CACHE[key] = val
    return val


def cached_kind(doc):
    """نوع الملف (سلايدات ولا مستند) - الحساب بيمشي على 8 صفحات، فبيتخزن."""
    return _cached_read("kind", doc, _doc_kind)


def cached_lang(doc):
    """لغة الملف (عربي ولا إنجليزي) - بتتقري من الكلام مرة واحدة وبتتخزن."""
    return _cached_read("lang", doc, _doc_lang)


def cached_text_size(doc, pages=None):
    """مقاس خط الكلام (لترقيم الصفحات) - نفس الملف ونفس الصفحات = نفس النتيجة من غير قراية."""
    try:
        idx = list(pages if pages is not None else range(min(doc.page_count, 3)))[:3]
    except Exception:
        idx = []
    key = None
    try:
        st = doc_stamp(doc)
        if st is not None:
            key = (st, tuple(idx))
    except Exception:
        key = None
    if key is not None:
        with _READ_LOCK:
            if key in _READ_CACHE:
                return _READ_CACHE[key]
    val = doc_text_size(doc, pages)
    if key is not None:
        with _READ_LOCK:
            if len(_READ_CACHE) > 400:
                _READ_CACHE.clear()
            _READ_CACHE[key] = val
    return val


def preview_render(doc, sizes, cur, S, cw, ch, num_pt=None, numbered=False, rough=False):
    """يرسم ورقة المعاينة اللي فيها الصفحة cur (بنفس منطق الطباعة) ويرجّع صورة + معلومات العرض.
    rough=True: نسخة سريعة أول ما تفتح الصفحة (من غير تحسين ولا تكبير زيادة) عشان تبان فورًا."""
    if rough:
        S = dict(S)
        S["enhance"] = False
    sizes = list(sizes or [])
    n = len(sizes)
    pages = []
    if doc is not None and n:
        try:
            pages = select_pages(S, n, min(cur, n) - 1)
        except ValueError:
            pages = []
        if not pages:
            # مفيش صفحة مختارة (مدى فاضي أو غلط): نعرض الصفحة الحالية بدل شاشة بيضة
            pages = [min(cur, n) - 1]
    eff = effective_sizes(doc, sizes, pages, S) if (pages and doc is not None) else sizes
    land = decide_landscape(eff, pages, S) if pages else False
    Wmm, Hmm = (297, 210) if land else (210, 297)
    cw, ch = max(120, int(cw)), max(160, int(ch))
    dpi = min((cw - 8) / (Wmm / MM), (ch - 8) / (Hmm / MM))
    geo = preview_geo(land, dpi)
    img, zoom = Image.new("RGB", (int(geo.W), int(geo.H)), "white"), ""
    err = False
    ci = min(cur, n) - 1 if n else -1
    # الصفحة اللي هترسم فعلاً: الحالية لو جوه المدى، وإلا أقرب صفحة في المدى
    shown = ci if (not pages or ci in pages) else min(pages, key=lambda p: (abs(p - ci), p))
    if pages and doc is not None:
        if numbered and num_pt is None:
            num_pt = cached_text_size(doc, pages)
        for sh in build_sheets(eff, pages, geo, S):
            hit = [p for p in sh if p["page"] == shown]
            if not hit:
                continue
            try:
                img = render_sheet(doc, sh, geo, S, number=numbered, num_pt=num_pt,
                                   ss=not rough).convert("RGB")
            except Exception:
                err = True
            zoom = "%.2f%%" % (hit[0]["sc"] / (dpi / 72.0) * 100)
            break
    ImageDraw.Draw(img).rectangle([0, 0, img.width - 1, img.height - 1], outline="#444444")
    return dict(img=img, zoom=zoom, Wmm=Wmm, Hmm=Hmm, size=(eff[shown] if 0 <= shown < n else None),
                err=err, page=(shown + 1), in_range=(shown == ci))


def pv_key(path, stamp, page, cw, ch, S):
    """مفتاح كاش المعاينة: الملف + بصمته + الصفحة + مقاس الكانفس + إعدادات اللوحة كلها."""
    try:
        sig = repr(sorted((k, repr(v)) for k, v in S.items()))
    except Exception:
        sig = ""
    return (path or "", stamp, int(page), int(cw), int(ch), sig)


# ====================================================================
#  الطباعة على ويندوز
# ====================================================================
def _ps_names(cmd):
    out = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", cmd],
        capture_output=True, text=True, timeout=8, stdin=subprocess.DEVNULL,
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


def _enum_pywin32():
    """أسماء المكن من ويندوز على طول (من غير PowerShell).
    EnumPrinters بيرجّع dicts في المستوى ٢ و٤ فيها pPrinterName — مش tuples.
    بنجرّب المستوى ٢ الأول لأنه الأشمل (بيشوف كل المكن اللي Get-Printer بيشوفه)،
    ولو فشل بنروح للمستوى ٤ اللي أسرع."""
    out = []
    seen = set()
    for lvl in (2, 4):
        try:
            rows = win32print.EnumPrinters(2 | 4, None, lvl) or []
        except Exception:
            rows = []
        for r in rows:
            try:
                if isinstance(r, dict):
                    nm = r.get("pPrinterName") or r.get("pName") or ""
                elif isinstance(r, (tuple, list)):
                    nm = r[2] if len(r) > 2 else (r[0] if r else "")     # (flags, وصف, اسم, تعليق)
                else:
                    nm = str(r)
            except Exception:
                continue
            nm = str(nm or "").strip()
            if not nm:
                continue
            key = nm.casefold()
            if key in seen:                 # نفس المكنة مرتين (حروف كبيرة/صغيرة): مرة واحدة
                continue
            seen.add(key)
            out.append(nm)
        if out:
            break
    return sorted(out)


def _hidden_key(name):
    """مفتاح مقارنة أسماء المكن: من غير فروق حروف كبيرة/صغيرة أو مسافات زيادة."""
    return " ".join(str(name or "").split()).casefold()


def hidden_set(names):
    """set من مفاتيح الأسماء المخفية (اللي شالها بإيده) للمقارنة الآمنة."""
    return set(_hidden_key(x) for x in (names or ()))


def list_printers(notes=None):
    """يجرّب 4 طرق بالترتيب ويسجل نتيجة كل طريقة في notes."""
    notes = notes if notes is not None else []
    methods = (
        ("pywin32", _enum_pywin32),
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


# ====================================================================
#  Properties: اللي اتغيّر بس هو اللي يتطبق على الباقي، وكل مكنة بتفضل على إعداداتها وقيمها هي
# ====================================================================
_DM_FIELDS = (("Orientation", 0x1), ("PaperSize", 0x2), ("PaperLength", 0x4), ("PaperWidth", 0x8),
              ("Scale", 0x10), ("Copies", 0x100), ("DefaultSource", 0x200), ("PrintQuality", 0x400),
              ("Color", 0x800), ("Duplex", 0x1000), ("YResolution", 0x2000), ("TTOption", 0x4000),
              ("Collate", 0x8000), ("MediaType", 0x1000000))


def dm_clone(dm):
    """نسخة مستقلة من إعدادات الدرايفر (كل مكنة ليها نسختها: مفيش مكنتين بيعدّلوا نفس الكائن)."""
    try:
        return dm.Clone()
    except Exception:
        import copy
        return copy.deepcopy(dm)


def dm_diff(before, after):
    """الحاجات اللي المستخدم غيّرها في نافذة Properties بس."""
    out = {}
    for name, _bit in _DM_FIELDS:
        try:
            a, b = getattr(after, name), getattr(before, name)
        except Exception:
            continue
        if a != b:
            out[name] = a
    try:
        if getattr(after, "FormName") != getattr(before, "FormName"):
            out["FormName"] = after.FormName
    except Exception:
        pass
    return out


def dm_apply(dm, changes, src_printer, dst_printer):
    """يطبّق التغييرات على إعدادات مكنة تانية. الدرج بيتطابق بالاسم (أرقام الأدراج بتختلف بين الموديلات).
    بيرجّع ملاحظات لو حاجة ماتطبقتش."""
    notes = []
    ch = dict(changes)
    if "DefaultSource" in ch:
        src_num = ch.pop("DefaultSource")
        src_name = next((n for num, n in printer_bins(src_printer) if num == src_num), "")
        dst = printer_bins(dst_printer)
        tgt = next((num for num, n in dst
                    if src_name and n.strip().lower() == src_name.strip().lower()), None)
        if tgt is None and 0 < int(src_num) < 256 and any(num == src_num for num, _n in dst):
            tgt = src_num                                  # درج قياسي موجود بنفس الرقم
        if tgt is not None:
            dm.DefaultSource = int(tgt)
            dm.Fields |= 0x200
        else:
            notes.append("tray '%s' not found on %s: left as is" % (src_name or src_num, dst_printer))
    for name, bit in _DM_FIELDS:
        if name in ch:
            try:
                setattr(dm, name, ch[name])
                dm.Fields |= bit
            except Exception:
                pass
    if "FormName" in ch:
        try:
            dm.FormName = ch["FormName"]
            dm.Fields |= 0x10000
        except Exception:
            pass
    return notes


# ====================================================================
#  درجات: أول ورقة من درج، وباقي الملف من درج تاني (نفس المكنة)
# ====================================================================
def printer_port(printer):
    """بورت المكنة زي ما ويندوز شايفه — محتاجينه عشان نسأل الدرايفر عن الدرجات."""
    try:
        hp = win32print.OpenPrinter(printer)
        try:
            return (win32print.GetPrinter(hp, 2).get("pPortName") or "").strip()
        finally:
            win32print.ClosePrinter(hp)
    except Exception:
        return ""


def printer_bins(printer):
    """[(رقم الدرج, اسمه)] من الدرايفر نفسه. فاضي لو مفيش ويندوز أو مفيش مكنة."""
    if not HAS_WIN or not printer:
        return []
    try:
        import win32con
        cb, cn = win32con.DC_BINS, win32con.DC_BINNAMES
    except Exception:
        cb, cn = 6, 12          # DC_BINS / DC_BINNAMES من wingdi.h
    try:
        port = printer_port(printer)
        nums = list(win32print.DeviceCapabilities(printer, port, cb) or [])
        try:
            names = list(win32print.DeviceCapabilities(printer, port, cn) or [])
        except Exception:
            names = []
        out = []
        for i, n in enumerate(nums):
            try:
                num = int(n)
            except Exception:
                continue
            nm = str(names[i]).strip() if i < len(names) else ""
            out.append((num, nm or ("Tray %d" % num)))
        return out
    except Exception:
        return []


def tray_cfg_ok(cfg):
    """الإعداد كامل: درج لأول ورقة ودرج للباقي."""
    try:
        return isinstance(cfg, dict) and cfg.get("first") is not None and cfg.get("rest") is not None
    except Exception:
        return False


def tray_plan(S, printer, bins=None):
    """(درج أول ورقة, درج باقي الملف) لو الزرار شغال والدرجين موجودين على المكنة دي.
    None معناها: اطبع عادي زي النسخة اللي قبلها."""
    if not S.get("tray_on"):
        return None
    cfg = S.get("tray_cfg") or {}
    if not tray_cfg_ok(cfg):
        return None
    try:
        a, b = int(cfg["first"]), int(cfg["rest"])
    except Exception:
        return None
    if bins is None:
        bins = [n for n, _nm in printer_bins(printer)]
    try:                                # نقبل أرقام أو (رقم, اسم)
        bins = [int(b[0]) if isinstance(b, (tuple, list)) else int(b) for b in (bins or [])]
    except Exception:
        return None
    if not bins:
        return None                     # مش قادرين نتأكد إن الدرج موجود: نطبع عادي
    if a not in bins or b not in bins:
        return None
    return a, b


def build_print_jobs(S, printer, sheets, copies, single=False, bins=None):
    """قايمة أوامر الطباعة لملف واحد، و(درج أول ورقة, درج الباقي) أو None.
    الزرار مقفول: أمر واحد بس، بنفس ترتيب seq القديم بالظبط."""
    tray = tray_plan(S, printer, bins)
    jobs = tray_job_plan(S, printer, sheets, copies, single=single, bins=bins)
    if jobs is None:
        if S["duplex"] and len(sheets) % 2:
            sheets.append([])
        if S["collate"] or S["duplex"]:
            seq = sheets * copies
        else:
            seq = [s for s in sheets for _ in range(copies)]
        return [dict(bin=None, sides=seq, duplex=bool(S["duplex"]), copy=0)], None
    for j in jobs:                  # الوش والظهر بتوع الأمر الواحد بيقفلوا على ورقة كاملة
        if j["duplex"] and len(j["sides"]) % 2:
            j["sides"].append([])
    return jobs, tray


def tray_job_plan(S, printer, sheets, copies, single=False, bins=None):
    """أوامر الطباعة بالترتيب لما الزرار شغال: أمر لأول ورقة، وأمر للباقي، لكل نسخة.
    كل أمر: dict(bin=, sides=[...], duplex=, copy=). None معناها اطبع عادي."""
    plan = tray_plan(S, printer, bins)
    if plan is None:
        return None
    first, rest = plan
    copies = max(1, int(copies or 1))
    if single or len(sheets) <= 1:       # ملف صفحة واحدة: أمر واحد بس
        return [dict(bin=first, sides=list(sheets), duplex=bool(S.get("duplex")), copy=1)]
    jobs = []
    for c in range(1, copies + 1):
        jobs.append(dict(bin=first, sides=[sheets[0]], duplex=False, copy=c))
        jobs.append(dict(bin=rest, sides=list(sheets[1:]), duplex=bool(S.get("duplex")), copy=c))
    return jobs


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
# حالات شغل الطابعة اللي تهم المستخدم (JOB_STATUS_*)
JOB_NOTES = ((0x40, "Paper out"), (0x20, "Offline"), (0x2, "Printer error"),
             (0x400, "Needs attention"), (0x200, "Printer blocked"))


# ====================================================================
#  عدّاد الورق من الماكينة نفسها (SNMP)
# ====================================================================
SNMP_OID_PAGES = "1.3.6.1.2.1.43.10.2.1.4.1.1"      # prtMarkerLifeCount


def _ber_len(n):
    if n < 0x80:
        return bytes([n])
    b = int(n).to_bytes((n.bit_length() + 7) // 8, "big")
    return bytes([0x80 | len(b)]) + b


def _ber_int(v):
    if v == 0:
        return b"\x02\x01\x00"
    b = int(v).to_bytes((int(v).bit_length() + 8) // 8, "big", signed=True)
    return b"\x02" + _ber_len(len(b)) + b


def _ber_oid(oid):
    parts = [int(x) for x in oid.split(".")]
    out = bytearray([40 * parts[0] + parts[1]])
    for p in parts[2:]:
        if p < 0x80:
            out.append(p)
        else:
            chunk = []
            while p:
                chunk.insert(0, p & 0x7F)
                p >>= 7
            for i in range(len(chunk) - 1):
                chunk[i] |= 0x80
            out.extend(chunk)
    return b"\x06" + _ber_len(len(out)) + bytes(out)


def _ber_seq(*items):
    body = b"".join(items)
    return b"\x30" + _ber_len(len(body)) + body


def _tlv(data, i):
    tag = data[i]
    i += 1
    l = data[i]
    i += 1
    if l & 0x80:
        n = l & 0x7F
        l = int.from_bytes(data[i:i + n], "big")
        i += n
    return tag, data[i:i + l], i + l


def snmp_pages(host, community="public", oid=SNMP_OID_PAGES, timeout=0.7):
    """عدد الورق الكلي اللي الماكينة طبعته من أول ما اشتغلت (أو None لو مش عارفين)."""
    try:
        req_id = int(time.time() * 1000) & 0x7FFFFFFF
        varbind = _ber_seq(_ber_oid(oid), b"\x05\x00")
        vbl = _ber_seq(varbind)
        fields = _ber_int(req_id) + _ber_int(0) + _ber_int(0) + vbl
        pdu = b"\xa0" + _ber_len(len(fields)) + fields
        comm = community.encode("utf-8")
        packet = _ber_seq(_ber_int(1), b"\x04" + _ber_len(len(comm)) + comm, pdu)
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            s.settimeout(timeout)
            s.sendto(packet, (host, 161))
            data = s.recvfrom(4096)[0]
        finally:
            s.close()
        _, body, _ = _tlv(data, 0)
        i = 0
        _, _, i = _tlv(body, i)                  # version
        _, _, i = _tlv(body, i)                  # community
        _, pdu_body, i = _tlv(body, i)           # PDU
        j = 0
        _, _, j = _tlv(pdu_body, j)              # request id
        _, err, j = _tlv(pdu_body, j)            # error status
        if err and err[0:1] not in (b"", b"\x00"):
            return None                          # المكنة ردّت بخطأ (مفيش زي الـ OID ده)
        _, _, j = _tlv(pdu_body, j)              # error index
        _, vb_list, j = _tlv(pdu_body, j)
        _, vb, _ = _tlv(vb_list, 0)
        m = 0
        _, _, m = _tlv(vb, m)                    # OID
        tag, val, m = _tlv(vb, m)                # القيمة
        if tag in (0x02, 0x41, 0x42, 0x43, 0x46) and val:
            return int.from_bytes(val, "big", signed=(tag == 0x02))
    except Exception:
        return None
    return None


SNMP_COMMUNITIES = ("public", "private", "")
SNMP_PAGE_OIDS = (
    "1.3.6.1.2.1.43.10.2.1.4.1.1",          # prtMarkerLifeCount (القياسي)
    "1.3.6.1.4.1.1347.42.2.1.1.1.1.1",      # Kyocera
    "1.3.6.1.4.1.367.3.2.1.2.19.5.1.1.4",   # Ricoh
    "1.3.6.1.4.1.11.2.3.9.4.2.1.4.1.2",     # HP
    "1.3.6.1.4.1.2435.2.3.9.4.2.1.4.1.2",   # Brother
)
_SNMP_OK = {}          # host -> (community, oid) اللي ردّوا
_SNMP_BAD = {}         # host -> وقت آخر مرة كل المحاولات فشلت
SNMP_BASE = {}         # printer -> عدّاد المكنة قبل ما نبدأ نطبع
PRINTER_IP = {}        # printer -> IP اتكتب بالإيد (للمنافذ اللي مش فيها IP زي WSD)


def snmp_pages_any(host, timeout=1.2, force=False):
    """نقرا عدّاد المكنة: بنفتكر الـ community والـ OID اللي ردّوا، وبندوّر عليهم لو أول مرة."""
    if not host:
        return None
    known = _SNMP_OK.get(host)
    if known:
        v = snmp_pages(host, community=known[0], oid=known[1], timeout=timeout)
        if v is not None:
            return v
    now = time.time()
    if not force and not known and now - _SNMP_BAD.get(host, 0) < 45:
        return None                              # جرّبنا قريب وفشل: مش نعيد كل ثانية
    tries = [(c, SNMP_PAGE_OIDS[0]) for c in SNMP_COMMUNITIES]
    for oid in SNMP_PAGE_OIDS[1:]:
        for c in SNMP_COMMUNITIES[:2]:
            tries.append((c, oid))
    for comm, oid in tries:
        v = snmp_pages(host, community=comm, oid=oid, timeout=(timeout if known else 0.45))
        if v is not None:
            _SNMP_OK[host] = (comm, oid)
            _SNMP_BAD.pop(host, None)
            return v
    _SNMP_BAD[host] = now
    return None


_SNMP_GATE = {"t": 0.0, "lock": threading.Lock()}


def snmp_shared(hosts, gap=3.0, timeout=0.6):
    """عدّاد المكن من الشبكة: طلب واحد كل ٣ ثواني على الأكثر لكل البرنامج، واحد ورا التاني،
    وبمهلة قصيرة. اللي مش دوره بيرجع فاضي على طول من غير أي انتظار."""
    out = {}
    hosts = [h for h in (hosts or ()) if h]
    if not hosts:
        return out
    with _SNMP_GATE["lock"]:
        now = time.time()
        if now - _SNMP_GATE["t"] < gap:
            return out                    # لسه بدري على الطلب اللي بعده
        _SNMP_GATE["t"] = now
    for h in hosts:                       # بالتسلسل: طابعة ورا التانية، مش كلهم مع بعض
        try:
            v = snmp_pages_any(h, timeout=timeout)
        except Exception:
            v = None
        if v is not None:
            out[h] = v
    return out


def wmi_pages(name):
    """عدّاد الورق اللي ويندوز نفسه شايفه للماكينة (WMI). بيشتغل على USB والشبكة."""
    if not HAS_WIN:
        return None
    esc = name.replace('"', '`"')
    ps = ('$p = Get-CimInstance Win32_Printer -Filter "Name=\'%s\'" -ErrorAction SilentlyContinue; '
          'if ($p) { $p.PagesPrinted }' % esc)
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                             capture_output=True, timeout=8,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        txt = (out.stdout or b"").decode("utf-8", "ignore").strip()
        if txt.isdigit():
            return int(txt)
    except Exception:
        return None
    return None


def port_ip(port):
    """عنوان IP المسجّل على المنفذ في ويندوز (بينفع حتى مع منافذ WSD)."""
    if not HAS_WIN or not port:
        return None
    ps = ('$p = Get-PrinterPort -Name \'%s\' -ErrorAction SilentlyContinue; '
          'if ($p) { $p.PrinterHostAddress }' % port.replace("'", "''"))
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                             capture_output=True, timeout=8,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        txt = (out.stdout or b"").decode("utf-8", "ignore").strip()
        m = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", txt)
        if m:
            return m.group(1)
    except Exception:
        return None
    return None


OID_SYSNAME = "1.3.6.1.2.1.1.5.0"          # اسم المكنة في الشبكة
OID_MODEL = "1.3.6.1.2.1.25.3.2.1.3.1"     # موديل المكنة
_DISCOVERED = None                          # {ip: اسم/موديل} لكل ماكينة بترد SNMP على الشبكة


def _snmp_get(host, oid, community="public", timeout=0.5):
    """طلب SNMP واحد؛ بيرجّع (نوع القيمة، البايتات)."""
    try:
        req_id = int(time.time() * 1000) & 0x7FFFFFFF
        varbind = _ber_seq(_ber_oid(oid), b"\x05\x00")
        vbl = _ber_seq(varbind)
        fields = _ber_int(req_id) + _ber_int(0) + _ber_int(0) + vbl
        pdu = b"\xa0" + _ber_len(len(fields)) + fields
        comm = community.encode("utf-8")
        packet = _ber_seq(_ber_int(1), b"\x04" + _ber_len(len(comm)) + comm, pdu)
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            s.settimeout(timeout)
            s.sendto(packet, (host, 161))
            data = s.recvfrom(4096)[0]
        finally:
            s.close()
        _, body, _ = _tlv(data, 0)
        i = 0
        _, _, i = _tlv(body, i)
        _, _, i = _tlv(body, i)
        _, pdu_body, i = _tlv(body, i)
        j = 0
        _, _, j = _tlv(pdu_body, j)
        _, _, j = _tlv(pdu_body, j)
        _, _, j = _tlv(pdu_body, j)
        _, vb_list, j = _tlv(pdu_body, j)
        _, vb, _ = _tlv(vb_list, 0)
        m = 0
        _, _, m = _tlv(vb, m)
        tag, val, m = _tlv(vb, m)
        return tag, val
    except Exception:
        return None, None


def snmp_str(host, oid, timeout=0.5):
    tag, val = _snmp_get(host, oid, timeout=timeout)
    if tag in (0x04, 0x0C, 0x13) and val:
        try:
            return val.decode("utf-8", "ignore").strip()
        except Exception:
            return ""
    return ""


def _lan_prefix():
    try:
        sk = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            sk.connect(("8.8.8.8", 80))
            ip = sk.getsockname()[0]
        finally:
            sk.close()
    except Exception:
        return None
    if not ip or ip.startswith("127."):
        return None
    return ip.rsplit(".", 1)[0]


def discover_printers(force=False):
    """بيدوّر على كل ماكينة بترد SNMP على الشبكة المحلية؛ النتيجة بتتحفظ للتشغيل كله."""
    global _DISCOVERED
    if _DISCOVERED is not None and not force:
        return _DISCOVERED
    found, pre = {}, _lan_prefix()
    if pre:
        hosts = ["%s.%d" % (pre, n) for n in range(1, 255)]

        def probe(h):
            d = snmp_str(h, OID_SYSNAME, timeout=0.35) or snmp_str(h, OID_MODEL, timeout=0.35)
            return h, d
        try:
            with _futures.ThreadPoolExecutor(max_workers=64) as ex:
                for h, d in ex.map(probe, hosts):
                    if d:
                        found[h] = d
        except Exception:
            pass
    _DISCOVERED = found
    return found


def _name_score(name, desc):
    a = re.findall(r"[a-z0-9]+", (name or "").lower())
    b = re.findall(r"[a-z0-9]+", (desc or "").lower())
    if not a or not b:
        return 0
    skip = {"printer", "the", "and", "for", "new", "copy", "office"}
    hit = 0
    for t in a:
        if t in skip or len(t) < 3:
            continue
        for u in b:
            if t == u or (len(t) >= 4 and (t in u or u in t)):
                hit += 1
                break
    return hit


def find_ip_for(name):
    """IP المكنة على الشبكة بمطابقة اسمها أو موديلها (للمنافذ اللي مش مكتوب فيها IP زي WSD)."""
    try:
        found = discover_printers()
    except Exception:
        return None
    if not found:
        return None
    scored = sorted(((_name_score(name, d), ip) for ip, d in found.items()), reverse=True)
    best_s, best = scored[0]
    if best_s < 1:
        return None
    if len(scored) > 1 and scored[1][0] == best_s:
        return None            # أكتر من ماكينة بنفس الدرجة: مش هنخمّن
    return best


def printer_host(name):
    """IP الماكينة من منفذها في ويندوز، أو None لو المنفذ مش شبكة."""
    try:
        manual = (PRINTER_IP.get(name) or "").strip()
    except Exception:
        manual = ""
    if re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", manual or ""):
        return manual
    try:
        h = win32print.OpenPrinter(name)
        try:
            info = win32print.GetPrinter(h, 2)
        finally:
            win32print.ClosePrinter(h)
        port = (info.get("pPortName") or "").strip()
    except Exception:
        return None
    if not port:
        return None
    m = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", port)
    if m:
        return m.group(1)
    ip = port_ip(port)                     # المنفذ مش فيه IP مكتوب: نسأل ويندوز
    if ip:
        return ip
    up = port.upper()
    if any(k in up for k in ("USB", "LPT", "COM", "PORTPROMPT", "FILE")):
        return None
    ip = find_ip_for(name)                 # منفذ شبكة (غالبًا WSD): ندوّر على المكنة في الشبكة
    if ip:
        try:
            PRINTER_IP[name] = ip
        except Exception:
            pass
        return ip
    if "WSD" in up or "\\" in up:
        return None
    try:
        return socket.gethostbyname(port)
    except Exception:
        return None


def job_note(status):
    for bit, txt in JOB_NOTES:
        if status & bit:
            return txt
    return ""


def enum_jobs(printer):
    """{رقم الشغل: بياناته} من طابور الطابعة (spooler)."""
    if not HAS_WIN:
        raise RuntimeError("pywin32 not available")
    hp = win32print.OpenPrinter(printer)
    try:
        return {j["JobId"]: j for j in win32print.EnumJobs(hp, 0, 500, 1)}
    finally:
        win32print.ClosePrinter(hp)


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


# ====================================================================
#  نقل أوامر الطباعة: مكنة فضلت أوفلاين ولسه فيها شغل ما خلصش
# ====================================================================
OFFLINE_GRACE_SEC = 120.0        # دقيقتين أوفلاين قبل ما شاشة النقل تظهر
OFFLINE_POLL_SEC = 5.0           # كل كام ثانية نسأل المكنة: إنت شغالة ولا أوفلاين؟
JOB_KEEP_SEC = 6 * 3600.0        # الشغل القديم ما يفضلش معلّق في الجدول للأبد
PRINTER_ATTRIBUTE_WORK_OFFLINE = 0x400
JOB_CONTROL_CANCEL = 2
JOB_CONTROL_PAUSE = 1
JOB_CONTROL_RESUME = 3


def printer_offline(printer):
    """حالة المكنة دلوقتي: True أوفلاين/فيها مشكلة، False شغالة، None مش قادرين نقراها."""
    if not HAS_WIN:
        return None
    hp = None
    try:
        hp = win32print.OpenPrinter(printer)
        info = win32print.GetPrinter(hp, 2)
    except Exception:
        return None
    finally:
        if hp is not None:
            try:
                win32print.ClosePrinter(hp)
            except Exception:
                pass
    try:
        if int(info.get("Attributes", 0) or 0) & PRINTER_ATTRIBUTE_WORK_OFFLINE:
            return True
        return bool(int(info.get("Status", 0) or 0) & BAD_PRINTER)
    except Exception:
        return None


def cancel_spool_job(printer, jid):
    """يطلب إلغاء أمر واحد من طابور مكنة (الأمر بس، مش المكنة). (تمّ؟, رسالة الخطأ)."""
    if not HAS_WIN:
        return False, "printing is not available on this system"
    hp = None
    try:
        hp = win32print.OpenPrinter(printer)
        win32print.SetJob(hp, int(jid), 0, None, JOB_CONTROL_CANCEL)
        return True, ""
    except Exception as e:
        return False, str(e)
    finally:
        if hp is not None:
            try:
                win32print.ClosePrinter(hp)
            except Exception:
                pass


def pause_spool_job(printer, jid, resume=False):
    """يوقف أمر في الطابور (أو يكمّله لو resume). (تمّ؟, رسالة الخطأ).

    الوقف ده بتاع الـ spooler نفسه، مش إعداد في الدرايفر: بيخلّي الأمر ما يتحركش
    لحد ما نعرف طبع منه كام ورقة قبل ما نلغيه.
    """
    if not HAS_WIN:
        return False, "printing is not available on this system"
    hp = None
    try:
        hp = win32print.OpenPrinter(printer)
        win32print.SetJob(hp, int(jid), 0, None,
                          JOB_CONTROL_RESUME if resume else JOB_CONTROL_PAUSE)
        return True, ""
    except Exception as e:
        return False, str(e)
    finally:
        if hp is not None:
            try:
                win32print.ClosePrinter(hp)
            except Exception:
                pass


def job_state(pages_printed=0, in_queue=True, ahead=False, counter_pages=None, driver_reliable=False):
    """حالة أمر في الطابور: "unstarted" (ما بدأش) / "started" (بدأ يطبع) / "unknown" (مش معروف).

    الورق المكرر أسوأ من ورقة ناقصة: أي أمر مش متأكدين إنه ما بدأش بيتعلّم للمراجعة اليدوية
    ومايتبعتش تاني لوحده.
    """
    try:
        pages_printed = int(pages_printed or 0)
    except Exception:
        pages_printed = 0
    if pages_printed > 0:
        return "started"
    if counter_pages is not None:
        try:
            if int(counter_pages) > 0:
                return "started"
        except Exception:
            counter_pages = None
    if not in_queue:
        return "unknown"          # مش في الطابور ومش متسجل إنه خلص: غالبًا اطبع أو اتمسح
    if ahead:
        return "unstarted"        # فيه أمر قبله لسه في الطابور: ماوصلش لدوره
    if counter_pages is not None:
        return "unstarted"        # عدّاد المكنة ما زادش: مفيش ورقة خرجت منها
    if driver_reliable:
        return "unstarted"        # الدرايفر بيحدّث عدد الصفحات وقال صفر
    return "unknown"


class JobTracker:
    """كل شغل البرنامج اللي اتبعت لمكنة ولسه ما خلصش طباعة.

    الشاشة بتسأل الجدول ده: إيه اللي لسه في الطابور، وإيه اللي بدأ يطبع فعلًا (ده مايتبعتش تاني)،
    وإيه اللي حالته مش معروفة (ده كمان للمراجعة اليدوية).
    الجدول مستقل عن قايمة الملفات: مسح القايمة (Clear) ما بيضيّعش الشغل المعلّق.
    """

    def __init__(self, clock=time.time):
        self.clock = clock
        self.lock = threading.RLock()
        self.jobs = collections.OrderedDict()      # (مكنة, رقم الأمر) -> بيانات الأمر
        self._off_since = {}                       # مكنة -> وقت ما اتشافت أوفلاين
        self._off_alerted = set()                  # مكنة: الشاشة اتطلبت مرة خلاص في الحكاية دي

    # ---- تسجيل الشغل
    def add(self, printer, jid, path, name, pages=None, copies=1, settings=None, orig=None,
            index=0, total=0, label=""):
        try:
            jid = int(jid)
        except Exception:
            return None
        job = dict(printer=printer, jid=jid, path=path, orig=orig or path, name=name, label=label,
                   pages=(list(pages) if pages else None), copies=int(copies or 1),
                   settings=(dict(settings) if isinstance(settings, dict) else None),
                   index=int(index or 0), total=int(total or 0), sent_at=self.clock(),
                   pages_printed=0, seen=False, completed=False, state="unstarted", note="",
                   review=False, action="")
        with self.lock:
            self.jobs[(printer, jid)] = job
        return job

    def update(self, printer, snap):
        """snap: {رقم الأمر: dict(in_queue=, pages_printed=, ahead=, counter_pages=, driver_reliable=)}
        بيراجع حالة كل أمر لسه ما خلصش على المكنة دي."""
        now = self.clock()
        with self.lock:
            for key in [k for k, j in self.jobs.items()
                        if k[0] == printer and not j["completed"] and now - j["sent_at"] > JOB_KEEP_SEC]:
                self.jobs.pop(key, None)           # شغل قديم قوي: مالوش لازمة في الشاشة
            for (p, jid), job in list(self.jobs.items()):
                if p != printer or job["completed"]:
                    continue
                if job.get("needs_send"):
                    continue          # اتلغى من المكنة ومستني يتبعت: حالته مش من الطابور ده
                d = snap.get(jid)
                if d is None:
                    continue
                if d.get("completed"):
                    job.update(completed=True, state="done")
                    continue
                job["seen"] = job["seen"] or bool(d.get("in_queue"))
                try:
                    job["pages_printed"] = max(int(job["pages_printed"] or 0),
                                               int(d.get("pages_printed") or 0))
                except Exception:
                    pass
                job["state"] = job_state(pages_printed=job["pages_printed"],
                                         in_queue=bool(d.get("in_queue", True)),
                                         ahead=bool(d.get("ahead")),
                                         counter_pages=d.get("counter_pages"),
                                         driver_reliable=bool(d.get("driver_reliable")))
                if job["state"] != "unstarted":
                    job["review"] = True           # بدأ يطبع أو مش معروف: مراجعة يدوية

    def complete(self, printer, jid, ok=True):
        with self.lock:
            job = self.jobs.get((printer, jid))
            if job is not None:
                job.update(completed=True, state="done" if ok else job["state"])

    def mark(self, printer, jids, **kw):
        with self.lock:
            for jid in jids or ():
                job = self.jobs.get((printer, jid))
                if job is not None:
                    job.update(kw)

    def pending(self, printer=None):
        """الأوامر اللي لسه ما خلصتش على المكنة (أو على كل المكن لو printer=None)."""
        out = []
        now = self.clock()
        with self.lock:
            for (p, _jid), job in list(self.jobs.items()):
                if job["completed"]:
                    continue
                if now - job["sent_at"] > JOB_KEEP_SEC:
                    continue                # شغل قديم قوي: مالوش لازمة في الشاشة
                if printer is None or p == printer:
                    out.append(dict(job))
        return out

    def offline_alert(self, printer, offline, now=None):
        """True أول مرة بس بعد ما المكنة تفضل أوفلاين دقيقتين، وبس لو فيه شغل معلّق عليها.
        رجوع المكنة للشغل بيصفّر الحكاية، وأي أوفلاين جديد بعد كده بيطلّع الشاشة تاني."""
        now = self.clock() if now is None else now
        with self.lock:
            if offline is None:                 # مش عارفين نقرا المكنة: مانعلنش حاجة
                return False
            if not offline:
                self._off_since.pop(printer, None)
                self._off_alerted.discard(printer)
                return False
            since = self._off_since.setdefault(printer, now)
            if now - since < OFFLINE_GRACE_SEC or printer in self._off_alerted:
                return False
            if not self.pending(printer):       # مفيش شغل معلّق: مفيش شاشة
                return False
            self._off_alerted.add(printer)
            return True

    def offline_for(self, printer):
        """المكنة أوفلاين من كام ثانية (0 لو شغالة أو مش عارفين)."""
        since = self._off_since.get(printer)
        return max(0.0, self.clock() - since) if since else 0.0


def fresh_job_states(printer, jobs, enum=None):
    """حالة كل أمر من طابور المكنة دلوقتي، مش من وقت ما شاشة النقل فتحت.

    يرجّع None لو مش قادرين نقرا الطابور (وساعتها ما بنعملش أي حاجة).
    """
    enum = enum or enum_jobs
    try:
        snap = enum(printer)
    except Exception:
        return None
    out = []
    for j in jobs:
        jj = dict(j)
        if jj.get("needs_send"):        # اتلغى خلاص من المكنة القديمة: حالته محفوظة زي ما هي
            jj.setdefault("state", "unstarted")
            out.append(jj)
            continue
        try:
            st = snap.get(int(j.get("jid")))
        except Exception:
            st = None
        if st is None:
            jj["state"] = "unknown"     # مش في الطابور: يا اطبع يا اتمسح - مش هنبعت نسخة
            jj["note"] = "gone from the queue"
            out.append(jj)
            continue
        try:
            pages = int(st.get("PagesPrinted", 0) or 0)
        except Exception:
            pages = 0
        try:
            jj["pages_printed"] = max(int(j.get("pages_printed") or 0), pages)
        except Exception:
            jj["pages_printed"] = pages
        jj["state"] = "started" if pages > 0 else "unstarted"
        out.append(jj)
    return out


def split_recovery(jobs):
    """يقسّم الأوامر: (اللي يتنقل، اللي محتاج بعث تاني، اللي للمراجعة اليدوية)."""
    go, resend, review = [], [], []
    for j in jobs:
        if j.get("needs_send"):
            resend.append(j)
        elif (j.get("state") or "unstarted") == "unstarted":
            go.append(j)
        else:
            review.append(j)
    return go, resend, review


def apply_transfer_outcomes(tracker, printer, target, jobs, outcomes, say=None):
    """يعلّم كل ملف بنتيجة النقل في جدول الشغل، ويكتب سطر لكل حالة.

    moved: اتنقل / sent_unconfirmed: اتبعت ولسه في طابور المكنة الجديدة /
    send_failed: اتلغى من الأولى وما اتبعتش (يتحفظ للمحاولة تاني) /
    cancel_failed: الإلغاء ما اتأكدش فما اتبعتش.
    """
    def _say(t):
        if say is not None:
            try:
                say(t)
            except Exception:
                pass

    moved, unsure, uncertain, unsent, stuck = [], [], [], [], []
    for j in jobs:
        o = (outcomes or {}).get(j.get("jid"))
        if o == "moved":
            moved.append(j)
        elif o == "sent_unconfirmed":
            unsure.append(j)
        elif o == "send_uncertain":
            uncertain.append(j)
        elif o == "send_failed":
            unsent.append(j)
        elif o == "cancel_failed":
            stuck.append(j)
    if tracker is not None and moved:
        tracker.mark(printer, [j["jid"] for j in moved], completed=True, action="moved")
        _say("TRANSFER: %d file(s) moved to %s" % (len(moved), target))
    if tracker is not None and unsure:
        tracker.mark(printer, [j["jid"] for j in unsure], completed=True, action="sent_unconfirmed")
        _say("TRANSFER: %d file(s) sent to %s but still waiting in its queue - check them"
             % (len(unsure), target))
    if tracker is not None and uncertain:
        # المكنة الجديدة يمكن تكون خدت الأمر: ما بيتعادش، وبيتعلم للمراجعة
        tracker.mark(printer, [j["jid"] for j in uncertain], completed=True, action="sent_uncertain",
                     review=True, note="the other printer took the job then failed")
        _say("TRANSFER: %d file(s) may have reached %s before the error - check them, not re-sent"
             % (len(uncertain), target))
    if tracker is not None and unsent:
        tracker.mark(printer, [j["jid"] for j in unsent], needs_send=True, action="cancelled_unsent",
                     note="cancelled on source, not sent")
        _say("TRANSFER: %d file(s) cancelled on %s but NOT sent to %s - kept for another try"
             % (len(unsent), printer, target))
    if tracker is not None and stuck:
        tracker.mark(printer, [j["jid"] for j in stuck], action="cancel_failed",
                     note="cancel not confirmed - not sent")
        _say("CANCEL: %d file(s) not confirmed as cancelled on %s - not sent, "
             "they may still print when it comes back" % (len(stuck), printer))
    return dict(moved=moved, unsure=unsure, uncertain=uncertain, unsent=unsent, stuck=stuck)


def toggle_pick(sel, i, ctrl):
    """اختيار الملفات: من غير Ctrl الملف لوحده، وبـ Ctrl يضيف أو يشيل من الاختيار."""
    if ctrl:
        s = set(sel or ())
        if i in s:
            s.discard(i)
        else:
            s.add(i)
        return s
    return {i}


class JobTransfer:
    """إلغاء أوامر البرنامج على مكنة واقفة، ونقلها لمكنة تانية.

    الترتيب الآمن: بنطلب إلغاء الأوامر على المكنة القديمة، وبنسأل طابورها لحد ما الأمر يخرج
    منه فعلًا، وبعد كده بس بنبعته للمكنة الجديدة. الأمر اللي إلغاؤه ما اتأكدش ما بيتبعتش خالص،
    عشان ما يبقاش نفس الملف في مكنتين. ولو البعث فشل بعد ما الإلغاء اتأكد، الشغل بيفضل محفوظ
    للمحاولة تاني بدل ما يضيع.
    """

    CANCEL_WAIT_SEC = 12.0       # استنى كام ثانية بعد طلب الإلغاء لحد ما الأمر يخرج من الطابور
    CANCEL_POLL_SEC = 0.35       # كل كام ثانية نسأل الطابور
    PAUSE_VERIFY_SEC = 2.0       # استنى كام ثانية لحد ما الطابور يقول إن الوقف اشتغل
    PAUSE_POLL_SEC = 0.25
    SEND_WAIT_SEC = 4.0          # بعد البعث: استنى الأمر يبان في طابور المكنة الجديدة
    SEND_POLL_SEC = 0.25
    JOB_PAUSED = 0x1             # الأمر متوقف في الطابور
    JOB_PRINTING = 0x10          # الأمر بقى بيطبع: الإلغاء مش مضمون
    JOB_DELETING = 0x4           # الإلغاء جاري: لسه بنستنى

    def __init__(self, tracker=None, print_fn=None, dm_store=None, cur=1, emit=None, stop=None,
                 enum=None, sleep=None, cancel_wait=None, send_wait=None, pause_verify=None):
        self.tracker, self.dm_store, self.cur, self.emit, self.stop = tracker, dm_store, cur, emit, stop
        self.print_fn = print_fn or print_job
        self.enum = enum or enum_jobs
        self.sleep = sleep or time.sleep
        self.cancel_wait = self.CANCEL_WAIT_SEC if cancel_wait is None else float(cancel_wait)
        self.send_wait = self.SEND_WAIT_SEC if send_wait is None else float(send_wait)
        self.pause_verify = self.PAUSE_VERIFY_SEC if pause_verify is None else float(pause_verify)
        try:
            _sig = inspect.signature(self.print_fn).parameters
            self.takes_progress = "progress" in _sig
            self.takes_orig = "orig_path" in _sig
            self.takes_emit = "emit" in _sig
        except (TypeError, ValueError):
            self.takes_progress = self.takes_orig = self.takes_emit = False

    def say(self, text):
        if self.emit is not None:
            try:
                self.emit(text)
            except Exception:
                pass

    def _queue(self, printer):
        """طابور المكنة دلوقتي، ولا None لو مش قادرين نقراه."""
        try:
            return self.enum(printer)
        except Exception:
            return None

    def _read(self, printer, jid):
        """حالة أمر في الطابور دلوقتي: (موجود؟, الصفحات أو None لو مش معروفة, الحالة). None لو مش قادرين نقرا."""
        q = self._queue(printer)
        if q is None:
            return None
        try:
            j = q.get(int(jid))
        except Exception:
            j = None
        if j is None:
            return (False, None, 0)
        pages = j.get("PagesPrinted")
        try:
            pages = None if pages is None else int(pages)
        except Exception:
            pages = None
        try:
            st = int(j.get("Status", 0) or 0)
        except Exception:
            st = 0
        return (True, pages, st)

    def _pause_verified(self, printer, jid, wait=None):
        """يتأكد إن الوقف اشتغل فعلًا: الأمر لسه في الطابور، حالته "متوقف"، والورق لسه صفر.

        True: الوقف متأكد. "printed": طلع منه ورق. False: الوقف مش متأكد (الدرايفر رفضه أو
        عدّاد الورق مش معروف). None: مش قادرين نقرا الطابور.
        """
        t0 = time.time()
        limit = self.pause_verify if wait is None else float(wait)
        while True:
            st = self._read(printer, jid)
            if st is None:
                return None
            found, pages, status = st
            if not found:
                return False             # مشي قبل ما نتأكد إنه وقف
            if pages is None:
                return False             # عدد الورق مش معروف: مش بنحسبه صفر
            if pages > 0:
                return "printed"
            if status & self.JOB_PAUSED:
                return True
            if time.time() - t0 >= limit:
                return False
            self.sleep(self.PAUSE_POLL_SEC)

    def _cancel_simple(self, printer, jobs, wait=None):
        """إلغاء من غير بعث (وضع "إلغاء بس"): بنطلب الإلغاء ونتابع الطابور."""
        done, failed, errors, why = [], [], [], {}
        left = []
        for j in jobs:
            jid = j.get("jid")
            ok, err = cancel_spool_job(printer, jid)
            if not ok:
                failed.append(j)
                errors.append(err)
                why[jid] = "request_failed"
                self.say("CANCEL: %s on %s: %s" % (j.get("name") or jid, printer, err))
            else:
                left.append(j)
        if not left:
            return dict(done=done, failed=failed, errors=errors, why=why)
        t0 = time.time()
        limit = self.cancel_wait if wait is None else float(wait)
        while left:
            queue_now = self._queue(printer)
            if queue_now is None:
                for j in left:
                    failed.append(j)
                    errors.append("unreadable")
                    why[j["jid"]] = "unreadable"
                left = []
                break
            still = []
            for j in left:
                try:
                    jj = queue_now.get(int(j["jid"]))
                except Exception:
                    jj = None
                if jj is None:
                    done.append(j)
                else:
                    still.append(j)
            left = still
            if not left:
                break
            if time.time() - t0 >= limit:
                for j in left:
                    failed.append(j)
                    errors.append("timeout")
                    why[j["jid"]] = "timeout"
                left = []
                break
            self.sleep(self.CANCEL_POLL_SEC)
        return dict(done=done, failed=failed, errors=errors, why=why)

    def cancel(self, printer, jobs, wait=None, strict=True):
        """يلغي الأوامر دي على المكنة، وبيرجّع اللي اتأكد إنه اتلغى بس.

        في وضع النقل (strict) بنقفل الباب لو مش متأكدين: بنوقف الأمر الأول، ونتأكد إن الوقف
        اشتغل فعلًا (الطابور شايفه متوقف والورق لسه صفر)، وبعد كده بنلغيه. الأمر اللي ما اتأكدش
        وقفه، أو عدّاد ورق مش معروف، أو مشي قبل ما نشوفه، ما بيتلغيش وما بيتبعتش، وبيتعلّم
        للمراجعة اليدوية. الإلغاء بيتأكد بس لما الأمر يخرج من الطابور بعد وقف متأكد.
        """
        if not strict:
            return self._cancel_simple(printer, jobs, wait)
        done, failed, errors, why = [], [], [], {}
        left = []
        for j in jobs:
            jid = j.get("jid")
            paused, _err = pause_spool_job(printer, jid)
            if not paused:                       # مش قادرين نوقفه: ما بنلغيش وما بنبعتش
                failed.append(j)
                errors.append("no_pause")
                why[jid] = "no_pause"
                continue
            chk = self._pause_verified(printer, jid)
            if chk is None:                      # مش قادرين نقرا الطابور
                pause_spool_job(printer, jid, resume=True)
                failed.append(j)
                errors.append("unreadable")
                why[jid] = "unreadable"
                continue
            if chk == "printed":                 # طلع منه ورق: يكمّل طبعه
                pause_spool_job(printer, jid, resume=True)
                failed.append(j)
                errors.append("printing")
                why[jid] = "printing"
                continue
            if chk is not True:                  # الوقف مش متأكد (أو الورق مش معروف)
                pause_spool_job(printer, jid, resume=True)
                failed.append(j)
                errors.append("not_paused")
                why[jid] = "not_paused"
                continue
            ok, err = cancel_spool_job(printer, jid)
            if not ok:
                pause_spool_job(printer, jid, resume=True)
                failed.append(j)
                errors.append(err)
                why[jid] = "request_failed"
                self.say("CANCEL: %s on %s: %s" % (j.get("name") or jid, printer, err))
                continue
            left.append(j)
        if not left:
            return dict(done=done, failed=failed, errors=errors, why=why)
        t0 = time.time()
        limit = self.cancel_wait if wait is None else float(wait)
        while left:
            queue_now = self._queue(printer)
            if queue_now is None:                # الطابور بقى مش مقروء: نرجّعهم يطبعوا
                for j in left:
                    pause_spool_job(printer, j["jid"], resume=True)
                    failed.append(j)
                    errors.append("unreadable")
                    why[j["jid"]] = "unreadable"
                left = []
                break
            still = []
            for j in left:
                jid = j.get("jid")
                try:
                    jj = queue_now.get(int(jid))
                except Exception:
                    jj = None
                if jj is None:                   # وقف متأكد + إلغاء اتطلب: خروجه = اتلغى
                    done.append(j)
                    continue
                pages = jj.get("PagesPrinted")
                try:
                    pages = None if pages is None else int(pages)
                except Exception:
                    pages = None
                try:
                    stt = int(jj.get("Status", 0) or 0)
                except Exception:
                    stt = 0
                if (pages is not None and pages > 0) or ((stt & self.JOB_PRINTING) and not (stt & self.JOB_DELETING)):
                    pause_spool_job(printer, jid, resume=True)
                    failed.append(j)
                    errors.append("printing")
                    why[jid] = "printing"
                    continue
                still.append(j)
            left = still
            if not left:
                break
            if time.time() - t0 >= limit:
                for j in left:
                    pause_spool_job(printer, j["jid"], resume=True)
                    failed.append(j)
                    errors.append("timeout")
                    why[j["jid"]] = "timeout"
                left = []
                break
            self.sleep(self.CANCEL_POLL_SEC)
        for j in failed:
            if why.get(j.get("jid")) != "request_failed":
                self.say("CANCEL: %s on %s: not confirmed (%s)"
                         % (j.get("name") or j.get("jid"), printer, why.get(j.get("jid"))))
        return dict(done=done, failed=failed, errors=errors, why=why)

    def _wait_seen(self, target, jid):
        """بعد البعث: الأمر بان في طابور المكنة الجديدة؟ ("ok" / "waiting" / "unreadable")."""
        t0 = time.time()
        while True:
            jobs = self._queue(target)
            if jobs is None:
                return "unreadable"        # البعث نفسه نجح: مانعلنش فشل
            try:
                j = jobs.get(int(jid))
            except Exception:
                j = None
            if j is None:
                return "ok"                # مش في الطابور: يا خلص بسرعة يا اتشال
            try:
                if int(j.get("PagesPrinted", 0) or 0) > 0:
                    return "ok"
            except Exception:
                pass
            if time.time() - t0 >= self.send_wait:
                return "waiting"
            self.sleep(self.SEND_POLL_SEC)

    def send(self, target, jobs):
        """يبعت نفس الأوامر للمكنة التانية: نفس الصفحات والنسخ ونفس الإعدادات."""
        done, failed, unconfirmed, uncertain, errors = [], [], [], [], []

        def _prog(job, d, seen):
            pl = d.get("plan") if isinstance(d, dict) else None
            if not pl:
                return
            if seen.get("jid") is None:
                seen["jid"] = pl.get("jid")
            if self.tracker is None:
                return
            try:      # الشغل الجديد كمان بيتسجل (لو المكنة الجديدة وقفت)
                self.tracker.add(target, pl.get("jid"), job["path"], job.get("name") or "",
                                 pages=job.get("pages"), copies=pl.get("copies") or job.get("copies") or 1,
                                 settings=job.get("settings"), orig=job.get("orig"),
                                 index=pl.get("file_i") or 0, total=pl.get("total") or 0,
                                 label=job.get("label") or "")
                # أمر اتنقل: مفيش مراقب على المكنة الجديدة، فمش معروف منه كام ورقة خرجت:
                # بيتعلّم للمراجعة اليدوية عشان ما يتبعتش تاني لوحده
                self.tracker.mark(target, [pl.get("jid")], state="unknown", review=True,
                                  note="transferred")
            except Exception:
                pass

        for j in jobs:
            kw, seen = {}, {}
            if self.takes_progress:
                kw["progress"] = lambda d, _j=j, _s=seen: _prog(_j, d, _s)
            if self.takes_orig:
                kw["orig_path"] = j.get("orig") or j.get("path")
            if self.takes_emit:
                kw["emit"] = self.emit
            try:      # فحص قبل أي إرسال: لو المكنة مش جاهزة، مافيش أمر اتخلق خالص
                check_printer_ready(target)
            except Exception as e:
                failed.append(j)          # مافيش أمر اتخلق: ينفع يتبعت تاني بأمان
                errors.append(str(e))
                self.say("TRANSFER: %s -> %s: printer not ready (%s) - nothing was sent"
                         % (j.get("name") or j.get("jid"), target, e))
                continue
            try:
                self.print_fn(target, j["path"], dict(j.get("settings") or {}), self.dm_store, self.cur,
                              pages=j.get("pages"), wait=False, stop=self.stop, check=False, **kw)
            except Exception as e:
                # خطأ وسط الإرسال: المكنة يمكن تكون خدت الأمر. ما بنعيدش البعت تلقائيًا
                # وما بنحسبهاش "ما اتبعتش": بتتعلم للمراجعة اليدوية
                errors.append(str(e))
                uncertain.append(j)
                self.say("TRANSFER: %s -> %s: failed while sending (%s) - it may have reached the "
                         "printer, not retried" % (j.get("name") or j.get("jid"), target, e))
                continue
            jid = seen.get("jid")
            st = "ok" if jid is None else self._wait_seen(target, jid)
            if st == "waiting":
                unconfirmed.append(j)
                self.say("TRANSFER: %s -> %s: accepted but still waiting in the queue"
                         % (j.get("name") or j.get("jid"), target))
            else:
                done.append(j)
        return dict(done=done, failed=failed, unconfirmed=unconfirmed, uncertain=uncertain,
                    errors=errors)

    def move(self, printer, target, jobs):
        """الأول إلغاء وتأكيد على المكنة القديمة، وبعد كده بعث للمكنة الجديدة.

        بيرجّع نتيجة كل ملف في outcomes[رقم الأمر]:
        moved / sent_unconfirmed / send_uncertain / send_failed / cancel_failed.
        """
        res = dict(outcomes={}, cancel=None, send=None)
        can = self.cancel(printer, jobs)
        res["cancel"] = can
        for j in can.get("failed") or []:
            res["outcomes"][j.get("jid")] = "cancel_failed"
        ok = can.get("done") or []
        if not ok:
            return res
        snd = self.send(target, ok)
        res["send"] = snd
        for j in snd.get("done") or []:
            res["outcomes"][j.get("jid")] = "moved"
        for j in snd.get("unconfirmed") or []:
            res["outcomes"][j.get("jid")] = "sent_unconfirmed"
        for j in snd.get("uncertain") or []:
            res["outcomes"][j.get("jid")] = "send_uncertain"
        for j in snd.get("failed") or []:
            res["outcomes"][j.get("jid")] = "send_failed"
        return res


SLIDE_AR_MIN, SLIDE_AR_MAX = 1.25, 1.90          # من 4:3 (1.33) لحد 16:9 (1.78) وزيادة شوية
LEARN_TOL = 0.06                                  # التعلم من المقاس: فرق مسموح 6% في العرض و6% في الطول
PAPER_LAND = ((420.0, 297.0), (355.6, 215.9), (297.0, 210.0), (279.4, 215.9),   # A3 / Legal / A4 / Letter
              (250.0, 176.0), (210.0, 148.0), (148.0, 105.0))                    # B5 / A5 / A6 (مللي)


def _paper_size(wmm, hmm):
    """ورقة طباعة عادية (A4 أو Letter) بالطول أو بالعرض؟ دي مستند مش سلايد."""
    for pw, ph in PAPER_LAND:
        if (abs(wmm - pw) <= 3.0 and abs(hmm - ph) <= 3.0) or \
           (abs(wmm - ph) <= 3.0 and abs(hmm - pw) <= 3.0):
            return True
    return False


IMG_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif"}


def _page_ink(page):
    """(نسبة الصفحة اللي فيها حاجة غير أبيض، أكبر حجم خط) — None لو مش عارفين."""
    cov = None
    try:
        pm = page.get_pixmap(dpi=36, colorspace=fitz.csGRAY)
        data = pm.samples
        if data:
            step = max(1, len(data) // 20000)
            dark = cnt = 0
            for i in range(0, len(data), step):
                cnt += 1
                if data[i] < 160:
                    dark += 1
            cov = (dark / float(cnt)) if cnt else None
    except Exception:
        cov = None
    big = 0.0
    try:
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    big = max(big, float(sp.get("size") or 0))
    except Exception:
        pass
    return cov, big


def _page_words(page):
    try:
        return len(page.get_text("words"))
    except Exception:
        return 0


def _page_is_slide(page):
    """قرار الصفحة الواحدة: المقاس + مقاس الورق + الشكل + كمية الكلام."""
    try:
        r = page.rect
        w, h = float(r.width), float(r.height)
        if not w or not h:
            return False
        wmm, hmm = w * 25.4 / 72.0, h * 25.4 / 72.0
        a = max(wmm, hmm) / min(wmm, hmm)
        score = 0
        if wmm > hmm:                                            # بالعرض
            score += 2
        elif (not _paper_size(wmm, hmm)) and SLIDE_AR_MIN <= a <= SLIDE_AR_MAX:
            score += 2
        elif _paper_size(wmm, hmm):                              # مقاس ورقة معروفة
            score -= 1
        if _page_words(page) > 0:                                # صفحة فيها نص (مش سكانر)
            cov, big = _page_ink(page)
            if (cov is not None and cov >= 0.35) or big >= 24:
                score += 2                                       # مليانة لون أو خط كبير
            if _page_words(page) <= 40:
                score += 1                                       # كلام قليل
        return score >= 2
    except Exception:
        return False


def _doc_kind(doc, name=""):
    """'slides' / 'doc' / 'unsure' — بكل الطرق: نوع الملف، الاسم، المقاس، الشكل، كمية الكلام."""
    try:
        n = doc.page_count
        if not n:
            return "doc"
        idx = list(range(n)) if n <= 8 else sorted({round(i * (n - 1) / 7) for i in range(8)})
        sl = dc = 0
        for i in idx:
            if _page_is_slide(doc[i]):
                sl += 1
            else:
                dc += 1
        tot = sl + dc
        if not tot:
            return "doc"
        share = sl / float(tot)
        if share >= 0.7:
            return "slides"
        if share > 0.3:
            return "unsure"
        return "doc"
    except Exception:
        return "doc"


def _doc_is_slides(doc):
    """سلايدات لو أغلب الصفحات بالعرض، أو نسبتها نسبة سلايد (4:3 لحد 16:9) ومش مقاس ورق."""
    try:
        n = doc.page_count
        if not n:
            return False
        idx = list(range(n)) if n <= 8 else sorted({round(i * (n - 1) / 7) for i in range(8)})
        sl = dc = 0
        for i in idx:
            r = doc[i].rect
            w, h = float(r.width), float(r.height)
            if not w or not h:
                continue
            wmm, hmm = w * 25.4 / 72.0, h * 25.4 / 72.0      # نقاط → مللي
            a = max(wmm, hmm) / min(wmm, hmm)
            if wmm > hmm:                                   # أي صفحة بالعرض = سلايد
                sl += 1
            elif (not _paper_size(wmm, hmm)) and SLIDE_AR_MIN <= a <= SLIDE_AR_MAX:
                sl += 1
            else:
                dc += 1
        return sl * 10 >= (sl + dc) * 7                       # 70% على الأقل
    except Exception:
        return False


AR_MIN, AR_MAX = "\u0600", "\u06ff"
AR_EXT_MIN, AR_EXT_MAX = "\u0750", "\u077f"
AR_PRES_MIN, AR_PRES_MAX = "\ufb50", "\ufdff"


def _text_is_arabic(txt):
    """عربي ولا إنجليزي: بيعد حروف كل لغة في الكلام."""
    ar = la = 0
    for ch in txt:
        o = ord(ch)
        if (0x0600 <= o <= 0x06FF) or (0x0750 <= o <= 0x077F) or (0xFB50 <= o <= 0xFDFF) or (0xFE70 <= o <= 0xFEFF):
            ar += 1
        elif ("a" <= ch.lower() <= "z"):
            la += 1
    if ar == 0 and la == 0:
        return None
    return ar > la


def _doc_lang(doc):
    """لغة الملف من الكلام اللي جواه: ar أو en، أو None لو مفيش كلام."""
    try:
        txt = []
        for i in range(min(doc.page_count, 8)):
            txt.append(doc[i].get_text("text") or "")
            if sum(len(t) for t in txt) > 6000:
                break
        txt = "".join(txt)
    except Exception:
        return None
    r = _text_is_arabic(txt)
    if r is None:
        return None
    return "ar" if r else "en"


def smart_settings(S, doc, path=""):
    """الطباعة الذكية: كل ملف بيتطبع بإعداداته بالظبط، والترتيب العربي/الإنجليزي بيتحدد من الملف نفسه.
    اللي هو ظابطه بإيده (S["manual"]) ما بيتلمسش هنا خالص — ده اختياره وهو اللي يمشي.
    السمارت بيكمّل بس الحاجات اللي هو مسابهاش على الافتراضي."""
    # البوكلت اللي بيتكتب لوحده من البادج B مش إعداد للطباعة كلها: كل ملف بيتقرر لوحده
    # حسب نوعه، حتى لو Smart مقفول. أما البوكلت اللي هو اختاره بإيده في اللوحة فيمشي على الدفعة كلها.
    _auto_booklet = (str(S.get("handling") or "") == "booklet"
                     and "handling" not in set(S.get("manual") or ()))
    if not S.get("smart") and not _auto_booklet:
        return S
    out = dict(S)
    man = set(S.get("manual") or ())
    # نوع اختاره بإيده للملف ده (T/S/B): ترتيب الورقة يتبع النوع للملف ده بس،
    # حتى لو عنده قفل يدوي على ترتيب الورقة من زمان. باقي الملفات والإعدادات العامة زي ما هي.
    try:
        _forced = bool((S.get("kind_map") or {}).get(path))
    except Exception:
        _forced = False
    try:                                   # اختيار الدفعة (٢/٤): للدفعة اللي اتسأل عليها بس
        _batch = bool(path and path in (S.get("batch_slide") or ()))
    except Exception:
        _batch = False
    _TYPE_LAYOUT = ("handling", "multi_n", "multi_order", "orient", "flip")

    def put(k, v):
        """القيمة الأوتوماتيك بتتحط بس لو هو ماظبطهاش بإيده (إلا ترتيب النوع لملف اختاره بإيده)."""
        if k not in man or (_forced and k in _TYPE_LAYOUT):
            out[k] = v

    put("reverse", False)
    put("scale_mode", "fit")
    put("autorotate", True)
    put("autocenter", True)
    put("duplex", True)
    try:
        _km = S.get("kind_map") or {}
        # نوع الملف اللي البرنامج عارفه فعلاً (بما فيه المقاس اللي اتعلمه) قبل التخمين الخام
        _kind = _km.get(path) or (S.get("kind_now") or {}).get(path) or cached_kind(doc)
    except Exception:
        _kind = cached_kind(doc)
    if _kind == "booklet":                  # بوكلت بإيده (B): تجليد يمين للعربي وشمال للإنجليزي
        try:
            _bl = str((S.get("kind_lang") or {}).get(path) or S.get("booklet_lang") or "ar")
        except Exception:
            _bl = "ar"
        put("handling", "booklet")
        put("bind", "right" if _bl == "ar" else "left")
        put("flip", "short")
        put("orient", "landscape")
    elif _kind == "slides":                 # نفس قاعدة التصنيف اللي في النافذة (+ اختياره اليدوي)
        if _batch:
            _forced = True                 # سلايدات الدفعة دي: اختياره الجديد يغلب القفل القديم
        # اختيار الدفعة (٢/٤) لسلايدات الدفعة دي بس؛ لو مفيش اختيار: الإعدادات العامة المحفوظة
        cfg = (S.get("batch_cfg") if _batch else None) or S.get("smart_slides") or {}
        try:
            n = int(cfg.get("n") or 4)
        except Exception:
            n = 4
        lang = cached_lang(doc) or cfg.get("lang") or "ar"
        put("handling", "multi")
        put("multi_n", n)
        put("multi_border", True)
        # الفاصل زي ما هو في اللوحة (يقدر يغيّره)، والافتراضي ٥ مللي (نص سنتيمتر) لو الإعداد مش موجود
        if "multi_gap" not in man:
            try:
                _g = S.get("multi_gap_mm")
                out["multi_gap_mm"] = 5.0 if _g in (None, "") else max(0.0, float(_g))
            except (TypeError, ValueError):
                out["multi_gap_mm"] = 5.0
        if n == 2:
            put("multi_order", "h")
            put("flip", "long")
            put("orient", "portrait")
        else:
            put("multi_order", "hr" if lang == "ar" else "h")
            put("flip", "short")
            put("orient", "landscape")
    else:
        put("handling", "scale")
        put("orient", "portrait")
        put("flip", "long")
    return out


def print_job(printer, path, S, dm_store, cur_page, pages=None, wait=False, stop=None, check=False,
              progress=None, orig_path=None, emit=None):
    if check:
        check_printer_ready(printer)
    _slow_emit = emit if emit is not None else (lambda _s: None)
    S = range_guard(S)          # أي طريق بيوصل هنا: المدى المكتوب في الخانة بيمشي
    doc = open_doc(path)
    # الملف المتحدّل (وورد/إكسل/بوربوينت) بيتطبع من PDF مؤقت باسم تاني، لكن اختياراته —
    # النوع T/S/B ولغة البوكلت ومستطيلات التحسين — متسجلة باسم الملف اللي هو شايفه في القايمة.
    _kp = orig_path or path
    S = smart_settings(S, doc, _kp)
    if S.get("enhance_files") is not None:      # التحسين لكل ملف لوحده
        S = dict(S)
        S["enhance"] = path in S["enhance_files"]          # التحسين نفسه متسجل بمسار الطباعة
        try:
            S["enh_rects"] = dict((S.get("enh_rect_map") or {}).get(_kp) or {})
        except Exception:
            S["enh_rects"] = {}
    dc = None
    try:
        n = doc.page_count
        sizes = [(doc[i].rect.width, doc[i].rect.height) for i in range(n)]
        if pages is None:
            pages = select_pages(S, n, cur_page)
        if not pages:
            raise ValueError("no pages selected")
        sizes = effective_sizes(doc, sizes, pages, S)
        landscape = decide_landscape(sizes, pages, S)
        info, stats, number = [], {}, False
        if getattr(doc, "is_encrypted", False):
            info.append("protected PDF unlocked")
        if S.get("number"):
            if doc.is_pdf:
                st_num = detect_numbered(doc)
                number = st_num != "yes"
                info.append("already numbered" if st_num == "yes" else
                            "numbers added" + (" (no text layer to check)" if st_num == "unknown" else ""))
            else:
                info.append("numbering skipped (not a PDF)")

        dm = dm_store.get(printer)
        if dm is None:
            dm = get_devmode(printer)
        _dm_saved = (dm.Orientation, dm.Duplex, dm.Copies, dm.Color, dm.PaperSize,
                     dm.PaperWidth, dm.PaperLength, dm.DefaultSource, dm.Fields)
        dm.Orientation = 2 if landscape else 1
        dm.Fields |= 0x1
        dm.Duplex = 1
        if S["duplex"]:
            dm.Duplex = 3 if (S["flip"] == "short" or S["handling"] == "booklet") else 2
        dm.Fields |= 0x1000
        dm.Copies = 1
        dm.Fields |= 0x100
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
        copies = S["copies"]
        jobs, tray = build_print_jobs(S, printer, sheets, copies, single=(len(pages) <= 1))
        if S.get("tray_on") and tray is None:
            info.append("tray not on this printer")
            _slow_emit("NOTE %s: الدرج المختار مش موجود على المكنة دي — اطبع من الدرج الافتراضي" % printer)
        seq = None if tray is not None else jobs[0]["sides"]

        price_text = None
        if S.get("price_stamp"):
            amt = price_for(_kp, S)
            if amt is None and str((S.get("kind_map") or {}).get(_kp) or "") == "booklet":
                amt = float(booklet_amount(S, S.get("copies") or 1))   # سعر ثابت للكتيب كله
            if amt is not None:
                price_text = "EGP " + fmt_money(amt)

        total = sum(len(j["sides"]) for j in jobs)
        together = bool(S["collate"] or S["duplex"]) if tray is None else True
        flat = None
        if tray is not None:
            flat = [(j["copy"], sheet_pages_label(sh)) for j in jobs for sh in j["sides"]]
        t_last = [0.0]

        def report(i, force=False):
            """يبلّغ التقرير الحي: نسخة كام / صفحة كام / وصلنا لورقة كام."""
            if progress is None:
                return
            now = time.time()
            if not force and now - t_last[0] < 0.15:
                return
            t_last[0] = now
            if i < total:
                if flat is not None:
                    cp, lbl = flat[i][0], flat[i][1]
                else:
                    cp, lbl = copy_position(i, len(sheets), copies, together)[0], sheet_pages_label(seq[i])
            else:
                cp, lbl = copies, ""
            try:
                progress(dict(file=os.path.basename(path), copy=cp, copies=copies, page=lbl, done=i, total=total))
            except Exception:
                pass

        num_pt = doc_text_size(doc, pages) if number else None
        prev, dib, sent, jid = None, None, 0, None
        report(0, force=True)
        for job in jobs:
            if stop is not None and stop.is_set():
                break
            jdc = dc
            if job["bin"] is not None:        # أمر جديد: نفس المقاس، بدرج الأمر ده
                try:
                    dm.DefaultSource = int(job["bin"])
                    dm.Fields |= 0x200
                    dm.Duplex = 1
                    if job["duplex"]:
                        dm.Duplex = 3 if (S["flip"] == "short" or S["handling"] == "booklet") else 2
                    dm.Fields |= 0x1000
                    jdc = win32ui.CreateDCFromHandle(
                        _dev(win32gui.CreateDC, "WINSPOOL", printer, dm))
                except PrinterError:
                    raise
                except Exception as e:
                    raise PrinterError("tray %s: %r" % (job["bin"], e))
            try:
                jid = _dev(jdc.StartDoc, os.path.basename(path))
                if progress is not None and isinstance(jid, int) and jid > 0:
                    try:     # خطة الشغل: بيستخدمها التقرير الحي عشان يعرف الماكينة طابعة نسخة كام وصفحة كام
                        _normal = job["bin"] is None
                        _job_pages = ((len(pages) * copies) if _normal
                                      else sum(len(sh) for sh in job["sides"]))
                        progress(dict(file=os.path.basename(path), plan=dict(
                            jid=jid, copies=(copies if _normal else 1), together=together,
                            n_sheets=(len(sheets) if _normal else max(1, len(job["sides"]))),
                            total=(total if _normal else len(job["sides"])),
                            pages=max(1, int(_job_pages or 0)),
                            labels=[sheet_pages_label(x) for x in job["sides"]])))
                    except Exception:
                        pass
                _prep_n = [0]

                def _render_one(sh, _geo=geo, _S=S, _stats=stats, _num=number, _npt=num_pt):
                    """رسم ورقة واحدة (بيتنادى من خيط التجهيز، والترتيب محفوظ بالطابور)."""
                    _prep_n[0] += 1
                    with _render_slot():     # مكنة واحدة أو اتنين بترسم في نفس الوقت، مش كلهم
                        with slow_op(_slow_emit, "render page %d" % _prep_n[0]):
                            return sheet_image(doc, path, sh, _geo, _S, number=_num, stats=_stats,
                                               num_pt=_npt)

                # الورق بيتجهّز في الخلفية وانت لسه بتبعت اللي قبله: المكنة ما تستناش.
                # الورقة الكبيرة (فوق ٨ ميجا) بنجهّز واحدة قدام بس، عشان الرام ما تتقلش.
                _sh_mb = (float(geo.W) * float(geo.H) * 3.0) / (1024.0 * 1024.0)
                prep = _SheetPrep(_render_one, job["sides"], depth=(1 if _sh_mb > 8.0 else 2)).start()
                try:
                    for sh in job["sides"]:
                        if stop is not None and stop.is_set():
                            break
                        _sh, img, err = prep.get()
                        if err is not None:
                            raise err
                        report(sent)
                        if sh is not prev:
                            if price_text and sent == 0:
                                img = draw_price_box(img.copy(), price_text, geo)   # نسخة: الصورة مشتركة
                            dib = ImageWin.Dib(img)
                            prev = sh
                        _dev(jdc.StartPage)
                        dib.draw(jdc.GetHandleOutput(), (-ox, -oy, pw - ox, ph - oy))
                        _dev(jdc.EndPage)
                        sent += 1
                        cpu_yield()          # بعد كل ورقة: الواجهة تلحق ترد على الدوسات
                finally:
                    prep.stop()
                _dev(jdc.EndDoc)
            finally:
                if jdc is not dc:
                    try:
                        jdc.DeleteDC()
                    except Exception:
                        pass
        report(sent, force=True)
    finally:
        try:
            if dc is not None:
                dc.DeleteDC()
        except Exception:
            pass
        try:                     # نرجّع إعدادات الدرايفر زي ما كانت (الدرج بيتغير لكل أمر)
            (dm.Orientation, dm.Duplex, dm.Copies, dm.Color, dm.PaperSize,
             dm.PaperWidth, dm.PaperLength, dm.DefaultSource, dm.Fields) = _dm_saved
        except Exception:
            pass
        doc.close()
    if wait:
        wait_job(printer, jid if isinstance(jid, int) and jid > 0 else None, stop, check)
    if stats.get("enh"):
        info.append("enhanced %d page(s)" % len(stats["enh"])
                    + (", auto-cropped/straightened %d" % len(stats["crop"]) if stats.get("crop") else ""))
    return ", ".join(info)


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


def split_balanced(weights, parts):
    """يقسم القايمة لقطع متصلة بنفس الترتيب، وكل قطعة قريبة من نفس الوزن (عدد الصفحات).
    بيرجّع أرقام الأجزاء لكل عنصر: 0..parts-1 ومتزايدة دايمًا (القطع متصلة، الأكوام مترتبة)."""
    parts = max(1, int(parts))
    w = [max(1.0, float(x or 1)) for x in weights]
    total = sum(w)
    out, cum = [], 0.0
    for x in w:
        k = int((cum + x / 2.0) / total * parts)     # نص العنصر هو اللي يحدد قطعته
        out.append(min(parts - 1, max(out[-1] if out else 0, k)))
        cum += x
    return out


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
    stem = os.path.splitext(os.path.basename(src))[0] or "document"
    out = os.path.join(outdir, stem + ".pdf")
    k = 2
    while os.path.exists(out):          # كل ملف ياخد اسمه الأصلي، ومن غير ما يغطي على غيره
        out = os.path.join(outdir, "%s_%d.pdf" % (stem, k))
        k += 1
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


# ================== محرك «أحمر»: أي لون غامق في الـ PDF يتحوّل لماجنتا صريح (pdf_red_v4)
# «غامق» = max(r,g,b) <= _DARK (تحت). النص والفيكتور بيتغيّر لونه من جوه، وصفحة السكان
# بتتصبغ بنفس اللون. اللون ماجنتا صريح، والأبيض يفضل أبيض.
MAGENTA_RGB = (255, 0, 255)      # ماجنتا صريح ١٠٠٪: R=255 G=0 B=255 (= CMYK 0 100 0 0)
_NUM = r"[-+]?(?:\d*\.\d+|\d+)"
_EPS = 0.02
_DARK = 0.40      # أي لون إضاءته أقل من كده بيتحول (مش الأسود الصريح بس)
_K_EPS = 0.001    # أي K أكبر من كده = اللون فيه أسود (بنتجنب ضوضاء الأرقام الصغيرة)

_RE_RGB = re.compile(r"(?<![\w.])(" + _NUM + r")\s+(" + _NUM + r")\s+(" + _NUM + r")\s+(rg|RG)(?![\w])")
_RE_CMYK = re.compile(r"(?<![\w.])(" + _NUM + r")\s+(" + _NUM + r")\s+(" + _NUM + r")\s+(" + _NUM + r")\s+(k|K)(?![\w])")
_RE_GRAY = re.compile(r"(?<![\w.])(" + _NUM + r")\s+(g|G)(?![\w])")


def _lum_rgb(r, g, b):
    """غامق = أغمق قناة فيه أقل من الحد. بيمسك الأسود والرمادي الغامق والأزرق الغامق،
    وبيسيب الألوان المتوسطة والفاتحة (أخضر، أحمر، رمادي فاتح) زي ما هي."""
    return max(r, g, b)


def _f(txt):
    try:
        return float(txt)
    except Exception:
        return 999.0


def _fix_stream(data):
    """يبدّل الأسود بماجنتا جوه محتوى الصفحة (ألوان التعبئة والخط).
    بنكتب اللون RGB دايمًا: البرنامج بيرسم الصفحة بنفسه قبل الطباعة، فاللي بيطلع على
    الورق هو 255 0 255 بالظبط. (لو كتبنا 0 1 0 0 k جوه ستريم CMYK البرنامج بيرسمها
    236 0 139 لأن بيتحوّل بـ ICC profile.)"""
    fill = "%g %g %g rg" % tuple(c / 255.0 for c in MAGENTA_RGB)
    stroke = "%g %g %g RG" % tuple(c / 255.0 for c in MAGENTA_RGB)
    s = data.decode("latin-1")

    def rgb_(m):
        if _lum_rgb(_f(m.group(1)), _f(m.group(2)), _f(m.group(3))) <= _DARK:
            return fill if m.group(4) == "rg" else stroke
        return m.group(0)

    def cmyk(m):
        c, mm, y, k = _f(m.group(1)), _f(m.group(2)), _f(m.group(3)), _f(m.group(4))
        if k > _K_EPS:                    # أي لون فيه أسود (K) بيتحول ماجنتا صريح
            return fill if m.group(5) == "k" else stroke
        return m.group(0)

    def gray(m):
        if _f(m.group(1)) <= _DARK:
            return fill if m.group(2) == "g" else stroke
        return m.group(0)

    s = _RE_RGB.sub(rgb_, s)
    s = _RE_CMYK.sub(cmyk, s)
    s = _RE_GRAY.sub(gray, s)
    return s.encode("latin-1")


def _tint_pixmap(pix):
    """صفحة سكان: الغامق يبقى ماجنتا، والأبيض يفضل أبيض، والبين بينهم درجات ماجنتا."""
    from PIL import Image
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).convert("L")
    tr, tg, tb = MAGENTA_RGB
    ramp_r = [round(255 - (255 - tr) * (255 - v) / 255.0) for v in range(256)]
    ramp_g = [round(255 - (255 - tg) * (255 - v) / 255.0) for v in range(256)]
    ramp_b = [round(255 - (255 - tb) * (255 - v) / 255.0) for v in range(256)]
    out = Image.merge("RGB", (img.point(ramp_r), img.point(ramp_g), img.point(ramp_b)))
    buf = io.BytesIO()
    out.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def _tint_page(out, doc, page):
    """صفحة سكان (أو صفحة فيها صور ومفيش حاجة اتغيّرت في الفيكتور): بنعيد رسمها
    وبنصبغها ماجنتا، وبنحطها مكان الصفحة في الملف الجديد."""
    dpi = 200
    try:
        imgs = page.get_images(full=True)
        if imgs:
            best = 0
            for im in imgs:
                try:
                    info = doc.extract_image(im[0])
                except Exception:
                    continue
                best = max(best, max(int(info.get("width") or 0), int(info.get("height") or 0)))
            if best:
                dpi = max(150, min(300, int(best / max(1.0, page.rect.width / 72.0))))
    except Exception:
        dpi = 200
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    newpage = out.new_page(width=page.rect.width, height=page.rect.height)
    newpage.insert_image(newpage.rect, stream=_tint_pixmap(pix))


def _default_ink(out, newpage):
    """صفحة مفيهاش ولا أمر لون خالص: الأسود الافتراضي بيتحول ماجنتا بإضافة اللون
    في أول الستريم. أي لون متحدد بعد كده بيفضل زي ما هو."""
    try:
        conts = newpage.get_contents()
        if not conts:
            return False
        xref = conts[0]
        raw = out.xref_stream(xref) or b""
        head = b"1 0 1 rg 1 0 1 RG\n"
        if raw.startswith(head):
            return False
        out.update_stream(xref, head + raw)
        return True
    except Exception:
        return False


def make_red(src, dst):
    """ياخد مسار PDF ويرجّع مسار نسخة PDF بالماجنتا. الأصل ما بيتغيّرش."""
    fitz = globals().get("fitz")      # نفس PyMuPDF اللي البرنامج شايله، من غير import تاني
    if fitz is None:
        import fitz
    doc = fitz.open(src)
    try:
        out = fitz.open()
        changed_pages = 0
        for page in doc:
            txt = (page.get_text() or "").strip()
            if txt:
                out.insert_pdf(doc, from_page=page.number, to_page=page.number)
                newpage = out[-1]
                did = False
                for xref in newpage.get_contents():
                    raw = out.xref_stream(xref)
                    if not raw:
                        continue
                    fixed = _fix_stream(raw)
                    if fixed != raw:
                        out.update_stream(xref, fixed)
                        did = True
                if not did:                      # مفيش حاجة اتغيّرت: نلحق الصفحة دي لوحدها
                    if page.get_images(full=True):
                        out.delete_page(out.page_count - 1)   # فيها صور: نعيد رسمها ونصبغها
                        _tint_page(out, doc, page)
                    else:
                        _default_ink(out, newpage)            # مفيهاش ولا أمر لون: الأسود الافتراضي
                changed_pages += 1
            else:
                _tint_page(out, doc, page)
                changed_pages += 1
        out.save(dst, garbage=3, deflate=True)
        out.close()
        return dst
    finally:
        doc.close()


def sheet_pages_label(sheet):
    """رقم (أو أرقام) الصفحات الأصلية اللي على الورقة دي."""
    pages = sorted({pl["page"] + 1 for pl in sheet}) if sheet else []
    if not pages:
        return "-"                       # ظهر ورقة فاضي (للطباعة على الوجهين)
    if len(pages) == 1:
        return str(pages[0])
    if pages[-1] - pages[0] + 1 == len(pages):
        return "%d-%d" % (pages[0], pages[-1])
    return ", ".join(str(x) for x in pages[:3]) + ("..." if len(pages) > 3 else "")


def copy_position(i, n_sheets, copies, together):
    """(رقم النسخة، رقم الورقة جوه النسخة) للورقة رقم i (بتبدأ من 0)."""
    if n_sheets <= 0 or copies <= 0:
        return 1, 0
    if together:                         # collate أو طباعة على الوجهين: نسخة كاملة ورا نسخة
        return min(copies, i // n_sheets + 1), i % n_sheets
    return i % copies + 1, i // copies   # من غير collate: كل ورقة بنسخها ورا بعض


def fmt_dur(sec):
    sec = max(0, int(sec))
    h, rem = divmod(sec, 3600)
    m, s_ = divmod(rem, 60)
    return "%d:%02d:%02d" % (h, m, s_) if h else "%02d:%02d" % (m, s_)


def short_text(text, n):
    text = str(text)
    return text if len(text) <= n else text[:max(1, n - 1)] + "…"


# طرق الطباعة للتسعير: (الاسم، عدد الصفحات على الورقة الواحدة)
PRICE_MODES = (("Single side", 1), ("Double sides", 2), ("2 slides", 4), ("4 slides", 8))
DEFAULT_BOOKLET_PRICE = "5"      # سعر البوكلت الافتراضي (جنيه للكتيب كله، مش للورقة)
TB_DEFAULT = ("number", "tray", "smart", "sizes", "crop", "merge", "price", "red")   # ترتيب زراير شريط الملفات


def _zip_name(info):
    """اسم الملف جوه الـ zip، مع تصليح العربي اللي بيتكتب بترميز الويندوز القديم."""
    n = info.filename
    if getattr(info, "flag_bits", 0) & 0x800:
        return n
    try:
        return n.encode("cp437").decode("cp1256")
    except Exception:
        return n


def unzip_files(zip_path):
    """يفك الملف المضغوط في مجلد مؤقت ويرجّع الملفات اللي البرنامج بيعرفها."""
    import zipfile
    try:
        st = os.stat(zip_path)
        base = os.path.join(tempfile.gettempdir(), "batch_print_zip",
                            "%s_%d_%d" % (os.path.splitext(os.path.basename(zip_path))[0],
                                          int(st.st_mtime), int(st.st_size)))
    except Exception:
        return []

    def scan():
        out = []
        for dp, _dn, fs in os.walk(base):
            for n in sorted(fs):
                if os.path.splitext(n)[1].lower() in EXTS and not n.startswith("~$"):
                    out.append(os.path.join(dp, n))
        return out

    if os.path.isdir(base):
        return scan()
    try:
        os.makedirs(base, exist_ok=True)
        with zipfile.ZipFile(zip_path) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                name = _zip_name(info).replace("\\", "/")
                parts = [x for x in name.split("/") if x not in ("", ".", "..")]
                if not parts:
                    continue
                dst = os.path.join(base, *parts)
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                with zf.open(info) as src_, open(dst, "wb") as fh:
                    shutil.copyfileobj(src_, fh)
    except Exception:
        return []
    return scan()


def parse_money(text):
    """يقرا مبلغ مكتوب بأي شكل: 0.5 / 0,5 / ٠٫٥ (أرقام عربي). يرجّع Decimal أو None لو مش مفهوم."""
    t = str(text or "").strip().translate(str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789"))
    t = t.replace("٫", ".").replace("٬", "").replace("،", ",").replace(" ", "")
    t = t.replace(",", ".") if ("," in t and "." not in t) else t.replace(",", "")
    if not re.fullmatch(r"\d+(\.\d+)?|\.\d+", t):
        return None
    try:
        d = Decimal(t)
    except InvalidOperation:
        return None
    return d if d <= 1000000 else None


def calc_price(pages, per_sheet, price, copies=1, whole=False):
    """عدد الأوراق والسعر بالقرش: الصفحات ÷ (صفحات الورقة الواحدة) × سعر الورقة × النسخ.
    whole=True يقرّب عدد الأوراق لأعلى لورقة كاملة."""
    sheets = Decimal(int(pages)) / Decimal(int(per_sheet))
    if whole:
        sheets = sheets.to_integral_value(rounding=ROUND_CEILING)
    sheets *= int(copies)
    return sheets, (sheets * price).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def booklet_flat(S):
    """سعر البوكلت الواحد: مبلغ ثابت مهما كان عدد صفحاته (من الإعداد، افتراضي ٥ جنيه)."""
    try:
        d = parse_money(str(S.get("booklet_price")))
    except Exception:
        d = None
    if d is None:
        d = parse_money(DEFAULT_BOOKLET_PRICE)
    return d


def booklet_amount(S, copies=1):
    """سعر الكتيب كله بالقرش: المبلغ الثابت × عدد النسخ (مش بيعتمد على الصفحات)."""
    try:
        cp = max(1, int(copies or 1))
    except Exception:
        cp = 1
    try:
        d = booklet_flat(S) * Decimal(cp)
    except Exception:
        d = Decimal(DEFAULT_BOOKLET_PRICE) * Decimal(cp)
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def auto_price(S, pages, mode=None, kind=None):
    """سعر تقديري لسطر السجل من آخر سعر ورقة حطيته، لما السعر مش محسوب في شاشة السعر."""
    try:
        if kind == "booklet":        # البوكلت مبلغ ثابت للكتيب كله، مهما كانت صفحاته
            try:
                _cp = int(S.get("copies") or 1)
            except Exception:
                _cp = 1
            return float(booklet_amount(S, _cp))
        price = parse_money(str(S.get("sheet_price") or ""))
        if price is None or not pages:
            return None
        idx = mode
        if not isinstance(idx, int) or not (0 <= idx < len(PRICE_MODES)):
            idx = 2 if kind == "slides" else 1
        div = PRICE_MODES[idx][1]
        copies = int(S.get("copies") or 1)
        return float(calc_price(pages, div, price, copies, True)[1])
    except Exception:
        return None


def fmt_money(amount):
    """السعر بيتقرّب لفوق لأقرب جنيه كامل، من غير كسور ومن غير مضاعفات."""
    try:
        d = Decimal(str(amount))
        if d <= 0:
            return "{:,.0f}".format(Decimal(0))
        d = d.to_integral_value(rounding=ROUND_CEILING)
    except Exception:
        return str(amount)
    return "{:,.0f}".format(d)


def fmt_sheets(sheets):
    return ("{:,.2f}".format(sheets)).rstrip("0").rstrip(".")


# ====================================================================
#  تنبيه الورق: نافذة كبيرة في نص الشاشة لما مكنة تحتاج ورق
#  نفس الرسم بيتنده على tk.Canvas جوه البرنامج، وعلى PIL في الاختبارات
# ====================================================================
PAPER_ALERT_SECS = 10.0          # مش مستخدمة: التنبيه مابيقفلش لوحده بعد حركة الماوس
PAPER_ALERT_POLL = 5.0           # كل كام ثانية نسأل ويندوز عن حالة المكن
PAPER_ALERT_TICK = 0.25          # سرعة متابعة الماوس
PAPER_ALERT_WMI_EVERY = 45.0     # المكن اللي الـ spooler مش بيقول عنها حاجة: نسأل WMI كل ٤٥ ثانية
PAPER_ALERT_QUERY_SECS = 8.0     # سؤال مكنة واحدة: لو عدّى الوقت ده نسيبها ونكمل (مكنة شبكة معلّقة)
PAPER_ALERT_SOUND_SECS = 5.0     # سكون بين كل مرة والتانية طالما النافذة مفتوحة
PRINTER_STATUS_PAPER_OUT = 0x00000010
JOB_STATUS_PAPEROUT = 0x00000040
PRINTER_STATUS_PAPER_JAM = 0x00000008     # 0x8: الورق محشور (MS-RPRN)
WMI_ERROR_NO_PAPER = 4                    # DetectedErrorState: مفيش ورق
WMI_ERROR_JAM = 8                         # DetectedErrorState: محشور
OID_HR_ERROR_STATE = "1.3.6.1.2.1.25.3.5.1.2.1"    # hrPrinterDetectedErrorState
SNMP_JAM_BIT = 0x04                       # بت ٥ = محشور (بت ٠ = أعلى بت في أول بايت)
SNMP_NO_PAPER_BIT = 0x40                  # بت ١ = مفيش ورق

PA_W, PA_H = 780, 560            # مقاس النافذة الأساسي

WHITE = "#FFFFFF"
INK = "#1E2733"
NAME_INK = "#161E29"
MUTED = "#7E8896"
AMBER = "#E89E2D"
SHELL_EDGE = "#D3DBE5"
TITLE_BG = "#F6F8FB"
TITLE_EDGE = "#E4E9F0"
PILL_BG = "#FFF4E4"
PILL_EDGE = "#F0CD96"
PILL_INK = "#B0741E"
NAME_BG = "#F1F5F9"
NAME_EDGE = "#DCE3EC"
JAM_RED = "#C0503F"              # خط النافذة وعنوانها لما الورق يحشر
JAM_INK = "#9E3B2E"

# الاسم اللي بيظهر لو المكنة من غير اسم
PA_UNKNOWN = "Printer"


# --------------------------------------------------------------------
#  هل المكنة محتاجة ورق؟ (من ويندوز نفسه، مش من البرنامج)
# --------------------------------------------------------------------
def printer_problem_now(printer):
    """'jam' (محشور) / 'paper' (محتاجة ورق) / False (تمام) / None (مش عارفين).
    قراية واحدة من الـ spooler للاتنين مع بعض."""
    if not HAS_WIN:
        return None
    hp = None
    try:
        hp = win32print.OpenPrinter(printer)
        info = win32print.GetPrinter(hp, 2)
        try:
            jobs = win32print.EnumJobs(hp, 0, 200, 1)
        except Exception:
            jobs = ()
    except Exception:
        return None
    finally:
        if hp is not None:
            try:
                win32print.ClosePrinter(hp)
            except Exception:
                pass
    try:
        st = int(info.get("Status", 0) or 0)
    except Exception:
        st = 0
    if st & PRINTER_STATUS_PAPER_JAM:          # الورق محشور
        return "jam"
    if st & PRINTER_STATUS_PAPER_OUT:          # الدرج فاضي
        return "paper"
    for j in jobs:
        try:
            if int(j.get("Status", 0) or 0) & JOB_STATUS_PAPEROUT:
                return "paper"
        except Exception:
            pass
    return False


def paper_out_now(printer):
    """True محتاجة ورق / False شغالة / None مش عارفين (زي الأول)."""
    v = printer_problem_now(printer)
    return None if v is None else bool(v)


def wmi_error_state(printer):
    """رقم DetectedErrorState من ويندوز (4 = مفيش ورق، 8 = محشور) أو None لو مقدرناش نسأل."""
    if not HAS_WIN:
        return None
    try:
        import win32com.client as wc
    except Exception:
        return None
    try:
        svc = wc.Dispatch("WbemScripting.SWbemLocator").ConnectServer(".", "root\\cimv2")
        name = str(printer).replace("\\", "\\\\").replace("'", "''")
        rows = svc.ExecQuery("SELECT DetectedErrorState FROM Win32_Printer WHERE Name = '%s'" % name)
        for r in rows:
            try:
                return int(r.DetectedErrorState)
            except Exception:
                return None
    except Exception:
        return None
    return None


def wmi_paper_out(printer):
    """زي الأول: True/False/None — من WMI."""
    v = wmi_error_state(printer)
    return None if v is None else (v == WMI_ERROR_NO_PAPER)


def _snmp_first_octet(val):
    """أول بايت من OCTET STRING (أعلى بت فيه = بت ٠، زي RFC 2790)."""
    try:
        b = bytearray(val or b"")
    except Exception:
        return None
    if not b:
        return None
    return b[0]


def snmp_problem(host, timeout=0.8):
    """'jam' / 'paper' / False / None — المكنة نفسها على الشبكة بتقول حالتها.
    ده بيشتغل حتى لو درايفر ويندوز مش بيبلّغ عن الحشر."""
    if not host:
        return None
    tag, val = _snmp_get(host, OID_HR_ERROR_STATE, timeout=timeout)
    if tag != 0x04 or not val:                 # 0x04 = OCTET STRING
        return None
    first = _snmp_first_octet(val)
    if first is None:
        return None
    if first & SNMP_JAM_BIT:
        return "jam"
    if first & SNMP_NO_PAPER_BIT:
        return "paper"
    return False


_HOST_CACHE = {}
_HOST_AT = {}
_HOST_TTL = 1800.0


def printer_ip_cached(name, ttl=_HOST_TTL):
    """IP المكنة مع كاش نص ساعة: printer_host بيسأل ويندوز وبيلف الشبكة، مش كل ٥ ثواني."""
    now = time.time()
    ip = _HOST_CACHE.get(name)
    if ip and now - _HOST_AT.get(name, 0.0) < ttl:
        return ip
    try:
        ip = printer_host(name)
    except Exception:
        ip = None
    _HOST_CACHE[name] = ip
    _HOST_AT[name] = now
    return ip


def problem_state_map(printers, slow_due=()):
    """{اسم المكنة: "jam"/"paper"/False/None}
    الـ spooler هو الطريق السريع. اللي الـ spooler ساكت عنه بنسأله WMI، وبعدين SNMP
    للمكن اللي ليها IP — والاتنين على التكتيلة البطيئة عشان ما نغرقش الشبكة."""
    out = {}
    for name in printers:
        st = printer_problem_now(name)
        if not st and name in slow_due:
            w = wmi_error_state(name)
            if w == WMI_ERROR_JAM:
                st = "jam"
            elif w == WMI_ERROR_NO_PAPER:
                st = "paper"
            if not st:
                ip = printer_ip_cached(name)
                if ip:
                    s = snmp_problem(ip)
                    if s:
                        st = s
        out[name] = st
    return out


def paper_state_map(printers, wmi_due=()):
    """زي الأول بالظبط: {اسم المكنة: True/False/None} — للكود القديم والاختبارات."""
    out = {}
    for n, v in problem_state_map(printers, wmi_due).items():
        out[n] = None if v is None else bool(v)
    return out


# --------------------------------------------------------------------
#  الرسم: نفس الشكل المعتمد، مرة على Tk ومرة على PIL
# --------------------------------------------------------------------
def _rr(cv, x0, y0, x1, y1, r, fill, outline=None, width=0.0):
    cv.rrect(x0, y0, x1, y1, r, fill, outline, width)


def draw_printer_art(cv, ox, oy, size, tray=0.85, surprise=0.0):
    """مكنة ليزر عادية من قدام، من غير وش. الدرج مسحوب لبره وفاضي."""
    k = size / 200.0

    def P(x, y):
        return ox + x * k, oy + y * k

    def poly(pts, fill, outline=None, width=0.0):
        cv.poly([P(x, y) for x, y in pts], fill, outline, width * k)

    def rr(x0, y0, x1, y1, r, fill, outline=None, width=0.0):
        a, b = P(x0, y0)
        c, d = P(x1, y1)
        cv.rrect(a, b, c, d, r * k, fill, outline, width * k)

    def ln(x0, y0, x1, y1, fill, width=1.0):
        a, b = P(x0, y0)
        c, d = P(x1, y1)
        cv.line(a, b, c, d, fill, width * k)

    def rc(x0, y0, x1, y1, fill):
        poly([(x0, y0), (x1, y0), (x1, y1), (x0, y1)], fill)

    e = 1 - (1 - max(0.0, min(1.0, tray))) ** 3          # ease out
    front_top = 118 + 26 * e

    # الوش العلوي
    poly([(56, 34), (144, 34), (158, 48), (42, 48)], "#E6EBF2", "#ACB7C5", 1.2)
    poly([(64, 37), (136, 37), (146, 45), (54, 45)], "#D6DDE7")

    # الجسم
    rr(42, 46, 158, 150, 9, "#F6F8FB", "#A6B2C1", 2.2)
    poly([(146, 48), (158, 48), (158, 148), (146, 148)], "#EEF2F7")

    # مخرج الورق
    rr(54, 58, 146, 74, 3, "#CED5DF", "#B4BECB", 1.2)
    rr(57, 61, 143, 71, 2, "#B8C1CE")
    ln(57, 61, 143, 61, "#96A1B0", 1.6)

    # لوحة التحكم
    rr(116, 82, 150, 100, 3, "#E7ECF3", "#BAC4D1", 1.2)
    rr(121, 86, 139, 95, 1.5, "#384452")
    led = AMBER if surprise > 0.3 else "#9EAAB9"
    cv.oval(*P(141.6, 88.1), *P(146.4, 92.9), led, None, 0)

    # شبكات + خط
    for i in range(3):
        ln(50, 84 + i * 5, 66, 84 + i * 5, "#D8DFE8", 2.0)
    ln(46, 106, 154, 106, "#E2E7EE", 1.4)

    # فتحة الدرج (غامقة، فيها ظل من فوق)
    rr(50, 118, 150, 148, 5, "#96A1B0", "#8490A0", 1.6)
    rc(52, 120, 148, 129, "#707E90")
    rc(52, 129, 148, 138, "#7C8A9C")
    rc(52, 138, 148, 147, "#8A97A8")
    rc(52, 119, 148, 123, "#606C7D")

    # الدرج المسحوب: أرضية فاضية + دليلين
    poly([(52, front_top - 12), (148, front_top - 12), (152, front_top + 2), (48, front_top + 2)], "#E9EEF5")
    poly([(52, front_top - 12), (56, front_top - 12), (52, front_top + 2), (48, front_top + 2)], "#CED6E0")
    poly([(144, front_top - 12), (148, front_top - 12), (152, front_top + 2), (148, front_top + 2)], "#CED6E0")
    rc(70, front_top - 11, 74, front_top + 1, "#A8B4C4")
    rc(126, front_top - 11, 130, front_top + 1, "#A8B4C4")
    ln(74, front_top + 1, 126, front_top + 1, "#C4CEDB", 1.6)

    # واجهة الدرج
    ln(50, front_top + 1.5, 150, front_top + 1.5, "#8491A2", 1.6)
    rr(50, front_top + 2, 150, front_top + 27, 3, "#F4F8FC", "#96A2B2", 1.6)
    poly([(52, front_top + 3), (148, front_top + 3), (148, front_top + 7), (52, front_top + 7)], "#D6DEE9")
    rr(86, front_top + 15, 114, front_top + 20, 2.5, "#ACB8C8")


def draw_jam_art(cv, ox, oy, size):
    """مكنة اتفتح وشها وإيد بتشيل ورقة متكوّمة — شكل مختلف باين من أول نظرة."""
    k = size / 200.0

    def P(x, y):
        return ox + x * k, oy + y * k

    def poly(pts, fill, outline=None, width=0.0):
        cv.poly([P(x, y) for x, y in pts], fill, outline, width * k)

    def rr(x0, y0, x1, y1, r, fill, outline=None, width=0.0):
        a, b = P(x0, y0)
        c, d = P(x1, y1)
        cv.rrect(a, b, c, d, r * k, fill, outline, width * k)

    def ln(x0, y0, x1, y1, fill, width=1.0):
        a, b = P(x0, y0)
        c, d = P(x1, y1)
        cv.line(a, b, c, d, fill, width * k)

    def ov(x0, y0, x1, y1, fill, outline=None, width=0.0):
        a, b = P(x0, y0)
        c, d = P(x1, y1)
        cv.oval(a, b, c, d, fill, outline, width * k)

    # مثلث تحذير على الشمال
    poly([(26, 10), (44, 42), (8, 42)], "#F7DCD6", JAM_RED, 1.6)
    rr(24.4, 19, 27.6, 31, 1.2, JAM_INK)
    rr(24.4, 33.6, 27.6, 36.6, 1.2, JAM_INK)

    # الوش العلوي
    poly([(56, 34), (144, 34), (158, 48), (42, 48)], "#E6EBF2", "#ACB7C5", 1.2)
    poly([(64, 37), (136, 37), (146, 45), (54, 45)], "#D6DDE7")

    # الجسم
    rr(42, 46, 158, 150, 9, "#F6F8FB", "#A6B2C1", 2.2)
    poly([(146, 48), (158, 48), (158, 148), (146, 148)], "#EEF2F7")

    # مخرج الورق
    rr(54, 58, 146, 74, 3, "#CED5DF", "#B4BECB", 1.2)
    rr(57, 61, 143, 71, 2, "#B8C1CE")
    ln(57, 61, 143, 61, "#96A1B0", 1.6)

    # لوحة التحكم + لمبة حمرا
    rr(116, 80, 150, 96, 3, "#E7ECF3", "#BAC4D1", 1.2)
    rr(121, 84, 139, 92, 1.5, "#384452")
    ov(141.4, 85.4, 146.6, 90.6, JAM_RED, None, 0)

    # الباب مفتوح وجوه المكنة باين
    rr(50, 98, 150, 148, 5, "#5A6674", "#46525F", 1.6)
    for i in range(3):
        ov(58 + i * 30, 105, 72 + i * 30, 113, "#8C98A6", "#76828F", 1.0)
        ov(58 + i * 30, 121, 72 + i * 30, 129, "#7C8896", "#68747F", 1.0)

    # الورقة المحشورة: متكوّمة وطالعة من الفتحة
    poly([(96, 142), (92, 120), (100, 106), (96, 90), (110, 80), (120, 88),
          (126, 76), (138, 84), (134, 100), (144, 110), (136, 124), (142, 142)],
         "#FBFCFE", "#C6D0DD", 1.2)
    ln(104, 112, 122, 98, "#D8E0EA", 1.4)
    ln(110, 128, 130, 114, "#D8E0EA", 1.4)
    ln(99, 96, 109, 104, "#D8E0EA", 1.4)

    # الباب اللي اتفتح ونزل لتحت
    poly([(48, 148), (152, 148), (160, 178), (40, 178)], "#EDF2F8", "#96A2B2", 1.6)
    poly([(48, 148), (152, 148), (153, 154), (47, 154)], "#D6DEE9")
    rr(92, 162, 108, 168, 3, "#ACB8C8")

    # الإيد: دراع + كف + صوابع شايلة الورقة
    poly([(158, 96), (200, 86), (200, 116), (158, 122)], "#E8C6A2", "#C9A17C", 1.2)
    rr(150, 92, 162, 124, 3, "#7E8FA6", "#6B7B92", 1.0)
    ov(128, 94, 156, 120, "#E8C6A2", "#C9A17C", 1.2)
    for i in range(4):
        rr(119 - i * 1.5, 96 + i * 6, 139 - i * 1.5, 100 + i * 6, 2, "#E8C6A2", "#C9A17C", 1.0)


def draw_card(cv, w, h, name, fonts, tray=0.85, countdown=None, hint=True, kind="paper", text=None):
    """نافذة التنبيه كاملة. cv = كانفس (Tk أو PIL)، w/h = مقاس النافذة بالبكسل.
    kind = "paper" (محتاجة ورق) أو "jam" (الورق محشور) — نفس الشكل بروح مختلفة."""
    s = w / float(PA_W)

    def S(v):
        return v * s

    jam = (kind == "jam")
    accent = JAM_RED if jam else AMBER

    # الإطار
    cv.rrect(0, 0, w - 1, h - 1, S(16), WHITE, SHELL_EDGE, max(1.0, S(1.5)))
    # شريط العنوان
    cv.rrect(S(1), S(1), w - S(1), S(52), S(15), TITLE_BG)
    cv.poly([(S(1), S(34)), (w - S(1), S(34)), (w - S(1), S(52)), (S(1), S(52))], TITLE_BG)
    cv.line(S(1), S(52), w - S(1), S(52), TITLE_EDGE, max(1.0, S(1)))
    cv.rrect(S(1), S(1), w - S(1), S(6), S(3), accent)

    cy = S(28)
    # أيقونة صغيرة على اليمين: ورقة أو مثلث تحذير
    ix0, iy0, ix1, iy1 = w - S(52), S(15), w - S(26), S(41)
    cv.rrect(ix0, iy0, ix1, iy1, S(6), PILL_BG, PILL_EDGE, max(1.0, S(1)))
    cx, cyy = (ix0 + ix1) / 2.0, (iy0 + iy1) / 2.0
    if jam:
        cv.poly([(cx, cyy - S(8.5)), (cx + S(9), cyy + S(6)), (cx - S(9), cyy + S(6))],
                "#F7DCD6", JAM_RED, max(1.0, S(1)))
        cv.rrect(cx - S(1.1), cyy - S(4), cx + S(1.1), cyy + S(1.5), S(0.8), JAM_INK)
        cv.rrect(cx - S(1.1), cyy + S(2.6), cx + S(1.1), cyy + S(4.6), S(0.8), JAM_INK)
    else:
        cv.rrect(cx - S(7), cyy - S(2), cx + S(7), cyy + S(6), S(2), "#BE8228")
        cv.poly([(cx - S(5), cyy - S(7)), (cx + S(5), cyy - S(7)),
                 (cx + S(5), cyy - S(1)), (cx - S(5), cyy - S(1))], "#BE8228")

    cv.text(w - S(62), cy, APP_NAME, S(17), "bold", "#4A5360", "e", rtl=True)
    tw = cv.textwidth(APP_NAME, S(17), "bold")
    pw = cv.textwidth("تنبيه", S(14), "bold")
    px1 = w - S(62) - tw - S(14)
    cv.rrect(px1 - pw - S(20), cy - S(12), px1, cy + S(12), S(11), PILL_BG, PILL_EDGE, max(1.0, S(1)))
    cv.text(px1 - S(10), cy + S(1), "تنبيه", S(14), "bold", PILL_INK, "e", rtl=True)

    # الرسم
    if jam:
        draw_jam_art(cv, w / 2.0 - S(140), S(46), S(280))
    else:
        draw_printer_art(cv, w / 2.0 - S(140), S(46), S(280), tray=tray)

    if jam:
        # الحشر: زي ما هو
        cv.text(w / 2.0, S(388), "الورق محشور", S(62), "bold", JAM_INK, "s", rtl=True)
        size = S(30)
        while size > S(15) and cv.textwidth(name, size, "bold") > w - S(120):
            size -= max(1.0, S(1))
        tw = cv.textwidth(name, size, "bold")
        pill_w = tw + S(52)
        y0 = S(400)
        cv.rrect(w / 2.0 - pill_w / 2.0, y0, w / 2.0 + pill_w / 2.0, y0 + S(52), S(26), NAME_BG,
                 NAME_EDGE, max(1.0, S(1.5)))
        cv.text(w / 2.0, y0 + S(26), name, size, "bold", NAME_INK, "center")
        if hint:
            cv.text(w / 2.0, S(488), "افتح المكنة وشيل الورق المحشور وكمّل الطباعة", S(20), "normal",
                    MUTED, "center", rtl=True)
            cv.text(w / 2.0, S(516), "تدوس على النافذة أو Esc عشان تقفلها", S(15), "normal", "#A6AEBA",
                    "center", rtl=True)
    else:
        # الورق: جملة واحدة بس على الشاشة — مفيش اسم مكنة ولا سطور ولا أرقام
        line = str(text or PAPER_DEFAULT_TEXT).strip() or PAPER_DEFAULT_TEXT
        size = S(62)
        while size > S(20) and cv.textwidth(line, size, "bold") > w - S(90):
            size -= max(1.0, S(2))
        cv.text(w / 2.0, S(420), line, size, "bold", INK, "center", rtl=True)

    if countdown is not None:
        rem = max(0.0, min(1.0, countdown))
        x0, x1 = S(40), w - S(40)
        yb, bh = h - S(16), S(6)
        cv.rrect(x0, yb, x1, yb + bh, bh / 2.0, "#EDF0F4")
        if rem > 0:
            cv.rrect(x0, yb, x0 + (x1 - x0) * rem, yb + bh, bh / 2.0, accent)


def layout_windows(n, screen_w, screen_h, gap=36, min_scale=0.55):
    """(مقاس النافذة، صفوف، عدد في الصف) — بتوسّع لو ينفع، وبتلف لصف تحت لو مفيش مكان."""
    if n <= 0:
        return (PA_W, PA_H), 1, 1
    avail_w = screen_w * 0.94
    avail_h = screen_h * 0.86
    per_row = max(1, int((avail_w + gap) // (PA_W * min_scale + gap)))
    per_row = min(per_row, n)
    rows = (n + per_row - 1) // per_row
    while rows > 1 and (PA_H * min_scale * rows + gap * (rows - 1)) > avail_h and per_row < n:
        per_row += 1
        rows = (n + per_row - 1) // per_row
    w = (avail_w - gap * (per_row - 1)) / float(per_row)
    h = w * (PA_H / float(PA_W))
    lim_h = (avail_h - gap * (rows - 1)) / float(rows)
    if h > lim_h:
        h = lim_h
        w = h * (PA_W / float(PA_H))
    w = min(w, PA_W * 1.0)
    h = w * (PA_H / float(PA_W))
    return (w, h), rows, per_row


# --------------------------------------------------------------------
#  كانفس Tk: نفس الرسم فوق tk.Canvas
# --------------------------------------------------------------------
def paper_font_family(root=None):
    """خط عربي موجود على الجهاز (ويندوز: Segoe UI، لينكس: Noto)."""
    try:
        fams = set(tkfont.families(root))
    except Exception:
        return "TkDefaultFont"
    for f in ("Segoe UI", "Tahoma", "Arial", "Noto Sans Arabic", "DejaVu Sans"):
        if f in fams:
            return f
    return "TkDefaultFont"


class TkCanvas(object):
    """المحوّل اللي بيرسم على tk.Canvas — نفس نداءات الرسم بتاعة PIL."""

    def __init__(self, cv, family):
        self.cv = cv
        self.family = family
        self._fonts = {}

    def _font(self, size, weight, rtl=False):
        key = (int(round(size)), weight, rtl)
        f = self._fonts.get(key)
        if f is None:
            f = tkfont.Font(root=self.cv, family=self.family, size=-max(1, int(round(size))),
                            weight=weight)
            self._fonts[key] = f
        return f

    def rrect(self, x0, y0, x1, y1, r, fill=None, outline=None, width=0):
        r = max(0.0, min(r, (x1 - x0) / 2.0, (y1 - y0) / 2.0))
        pts = [x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y1 - r, x1, y1,
               x1 - r, y1, x0 + r, y1, x0, y1, x0, y1 - r, x0, y0 + r, x0, y0]
        self.cv.create_polygon(pts, smooth=True, splinesteps=16, fill=fill,
                               outline=(outline or fill), width=max(0, int(round(width))))

    def poly(self, pts, fill=None, outline=None, width=0):
        flat = []
        for x, y in pts:
            flat.extend((x, y))
        self.cv.create_polygon(flat, fill=fill, outline=(outline or ""), width=max(0, int(round(width))))

    def line(self, x0, y0, x1, y1, fill=None, width=1):
        self.cv.create_line(x0, y0, x1, y1, fill=fill, width=max(1, int(round(width))))

    def oval(self, x0, y0, x1, y1, fill=None, outline=None, width=0):
        self.cv.create_oval(x0, y0, x1, y1, fill=fill, outline=(outline or fill),
                            width=max(0, int(round(width))))

    def text(self, x, y, s, size, weight="normal", fill="#000000", anchor="center", rtl=False):
        a = {"center": "center", "e": "e", "w": "w", "s": "s"}[anchor]
        self.cv.create_text(x, y, text=s, font=self._font(size, weight, rtl), fill=fill,
                            anchor=a, justify="right" if rtl else "left")

    def textwidth(self, s, size, weight="normal"):
        return self._font(size, weight).measure(s)


# --------------------------------------------------------------------
#  النوافذ: نافذة لكل مكنة، جنب بعض، من غير زرار قفل
# --------------------------------------------------------------------

def paper_alert_sync(alerts, states):
    """القرار كله في مكان واحد: مين يظهر، وإيه نوع تنبيهه، ومين يتقفل، ومين مسموح يرجع تاني.
    states = {اسم المكنة: "jam" / "paper" / True / False / None}"""
    states = states or {}
    items = []
    for n, v in states.items():
        kd = "jam" if v == "jam" else ("paper" if (v is True or v == "paper") else None)
        alerts.note(n, kd if kd else v)
        if kd:
            items.append((n, kd))
    alerts.sync(items)


PAPER_ALERT_VOICE_SECS = 8.0     # أقصى وقت نستناه لاسم المكنة يتقال

_ALERT_FILES = {}
_ALERT_SECS = {}
_ALERT_LOCK = threading.Lock()


def _has_arabic(s):
    return any(u"\u0600" <= ch <= u"\u06ff" for ch in str(s or ""))


def alert_wav_path(kind):
    """بيفكّ مقطع الصوت اللي جوه الملف ويكتبه على ملف مؤقت مرة واحدة، ويرجّع مساره."""
    p = _ALERT_FILES.get(kind)
    if p and os.path.exists(p):
        return p
    with _ALERT_LOCK:
        p = _ALERT_FILES.get(kind)
        if p and os.path.exists(p):
            return p
        blob = ALERT_WAV_B64.get(kind)
        if not blob:
            return None
        try:
            raw = zlib.decompress(base64.b64decode(blob))
        except Exception:
            return None
        try:
            folder = tempfile.mkdtemp(prefix="batch_printer_alert_")
        except Exception:
            folder = tempfile.gettempdir()
        p = os.path.join(folder, "alert_%s.wav" % kind)
        try:
            with open(p, "wb") as f:
                f.write(raw)
        except Exception:
            return None
        try:
            with wave.open(p, "rb") as w:
                _ALERT_SECS[kind] = float(w.getnframes()) / float(w.getframerate() or 1)
        except Exception:
            _ALERT_SECS[kind] = 0.0
        _ALERT_FILES[kind] = p
        return p


ALERT_CUSTOM_NAMES = ("paper_alert.wav", "alert_voice.wav", "alert_custom.wav")
JAM_CUSTOM_NAMES = ("paper_jam.wav", "jam_alert.wav", "alert_jam.wav")

# الجملة الافتراضية للحشر: نفس روح تنبيه الورق (المكنة بتتكلم عن نفسها)
ALERT_ROUNDS = 3          # التنبيه بيتقال ٣ مرات وبس، وبعدها يسكت ويقفل لوحده

# جملة تنبيه الورق الافتراضية: مفيش اسم مكنة ولا تفاصيل ولا أرقام — الجملة دي بس
PAPER_DEFAULT_TEXT = u"المكنة عايزة ورق"
JAM_DEFAULT_TEXT = u"الورق محشور جوه {printer}. افتحني وشيله. الطالب مستني."
JAM_DEFAULT_SOLO = u"الورق محشور جوايا. افتحني وشيله. الطالب مستني."


def jam_default_text(names):
    """جملة الحشر الافتراضية، ومعاها اسم المكنة لو عنده اسم."""
    nm = [str(n) for n in (names or []) if n]
    if not nm:
        return JAM_DEFAULT_SOLO
    return _fill_printer(JAM_DEFAULT_TEXT, nm)


def _app_dir():
    """فولدر البرنامج نفسه (الملف اللي هو شغّاله)."""
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.getcwd()


def custom_alert_wav(kind="paper"):
    """ملف صوت جاهز لجملته هو: جنب البرنامج، أو جنب ملف الإعدادات.
    لو موجود بنشغّله بدل الكلام الآلي — كده ينفع نحط صوت أحسن بعدين من غير كود.
    kind = "paper" (paper_alert.wav) أو "jam" (paper_jam.wav)."""
    names = JAM_CUSTOM_NAMES if kind == "jam" else ALERT_CUSTOM_NAMES
    for folder in (_app_dir(), os.path.dirname(settings_path())):
        for nm in names:
            try:
                p = os.path.join(folder, nm)
                if os.path.isfile(p):
                    return p
            except Exception:
                pass
    return None


LANG_ARABIC = 0x01            # البتات الأساسية لأي لغة عربية في أي LCID


def is_arabic_lcid(lcid):
    """أي عربي مش السعودية بس: مصر 0x0C01، السعودية 0x0401، وأي واحدة تانية."""
    try:
        return (int(lcid) & 0x3FF) == LANG_ARABIC
    except Exception:
        return False


def _lang_int(v):
    """رقم اللغة من قيمة توكن: «0C01» أو «409» (هيكس) أو رقم جاهز."""
    try:
        if isinstance(v, int):
            return v
        s = str(v or "").strip()
        if not s:
            return 0
        if s.lower().startswith("0x"):
            return int(s, 16)
        try:
            return int(s, 16)          # توكنات الصوت بتخزن اللغة هيكس كنص
        except ValueError:
            return int(s, 10)
    except Exception:
        return 0


def lang_tag(lang):
    """«0409» / «0C01» — شكل مقروء لرقم اللغة."""
    try:
        return "%04X" % int(lang)
    except Exception:
        return ""


def sapi_voice_list():
    """كل أصوات SAPI5 اللي البرنامج شايفها: [(الاسم، رقم اللغة)]."""
    out = []
    if not HAS_COM:
        return out
    com = False
    try:
        pythoncom.CoInitialize()
        com = True
    except Exception:
        pass
    try:
        v = win32client.Dispatch("SAPI.SpVoice")
        vs = v.GetVoices("", "")
        for i in range(int(vs.Count)):
            tok = vs.Item(i)
            try:
                nm = str(tok.GetDescription())
            except Exception:
                nm = ""
            try:
                lang = _lang_int(tok.GetAttribute("Language"))
            except Exception:
                lang = 0
            out.append((nm, lang))
    except Exception:
        pass
    finally:
        if com:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    return out


def _read_voice_tokens(hive, sub):
    """يقرأ أسماء الأصوات وأرقام لغتها من الريجستري. قراية بس، مش بيكتب حاجة."""
    out = []
    try:
        import winreg
    except Exception:
        return out
    for view in (getattr(winreg, "KEY_WOW64_64KEY", 0), 0):
        got = []
        try:
            root = winreg.OpenKey(hive, sub, 0, winreg.KEY_READ | view)
        except Exception:
            continue
        try:
            i = 0
            while True:
                try:
                    name = winreg.EnumKey(root, i)
                except OSError:
                    break
                i += 1
                try:
                    k = winreg.OpenKey(root, name)
                except Exception:
                    continue
                try:
                    try:
                        disp = str(winreg.QueryValueEx(k, "")[0] or name)
                    except Exception:
                        disp = name
                    lang = 0
                    try:
                        lang = _lang_int(winreg.QueryValueEx(k, "Language")[0])
                    except Exception:
                        lang = 0
                    if not lang:
                        try:
                            ak = winreg.OpenKey(k, "Attributes")
                            try:
                                lang = _lang_int(winreg.QueryValueEx(ak, "Language")[0])
                            finally:
                                try:
                                    winreg.CloseKey(ak)
                                except Exception:
                                    pass
                        except Exception:
                            lang = 0
                    got.append((disp, lang))
                finally:
                    try:
                        winreg.CloseKey(k)
                    except Exception:
                        pass
        finally:
            try:
                winreg.CloseKey(root)
            except Exception:
                pass
        if got:
            return got
        out = got
    return out


def onecore_voice_list():
    """أصوات OneCore (اللي بتنزل من Settings > Time & language > Speech)."""
    out = []
    try:
        import winreg
    except Exception:
        return out
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for nm, lang in _read_voice_tokens(hive, r"SOFTWARE\Microsoft\Speech_OneCore\Voices\Tokens"):
            if (nm, lang) not in out:
                out.append((nm, lang))
    return out


def sapi_registry_voices():
    """أصوات SAPI من الريجستري — بديل لو COM مش شايف حاجة."""
    out = []
    try:
        import winreg
    except Exception:
        return out
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for nm, lang in _read_voice_tokens(hive, r"SOFTWARE\Microsoft\Speech\Voices\Tokens"):
            if (nm, lang) not in out:
                out.append((nm, lang))
    return out


def voice_names(lst):
    """[(اسم، لغة)] → «Microsoft Zira Desktop [0409]، …»"""
    out = []
    for nm, lang in (lst or []):
        nm = str(nm or "").strip()
        if not nm:
            continue
        out.append("%s [%s]" % (nm, lang_tag(lang)) if lang else nm)
    return u"، ".join(out)


def alert_voice_info():
    """(في صوت؟ عربي؟ اسمه) + كل اللي البرنامج شايفه من SAPI و OneCore — من غير ما نغيّر حاجة."""
    info = dict(any=False, arabic=False, name="", sapi=[], onecore=[],
                ar_sapi="", ar_onecore="")
    sapi = sapi_voice_list()
    if not sapi:
        sapi = sapi_registry_voices()
    info["sapi"] = sapi
    info["any"] = bool(sapi)
    for nm, lang in sapi:
        if is_arabic_lcid(lang):
            info["arabic"] = True
            info["ar_sapi"] = nm
            info["name"] = nm
            break
    if not info["name"]:
        for nm, lang in sapi:
            if nm:
                info["name"] = nm
                break
    one = onecore_voice_list()
    info["onecore"] = one
    for nm, lang in one:
        if is_arabic_lcid(lang):
            info["ar_onecore"] = nm
            break
    return info


VOICE_INFO = None             # آخر نتيجة معروفة عن الأصوات
VOICE_INFO_AT = 0.0
VOICE_INFO_THREAD = None
VOICE_INFO_LOCK = threading.Lock()


def voice_info_cached(max_age=180.0):
    """آخر نتيجة محفوظة عن الأصوات — من غير أي شغل. None معناها لسه مفيش."""
    try:
        with VOICE_INFO_LOCK:
            if VOICE_INFO is not None and (time.time() - VOICE_INFO_AT) < max_age:
                return dict(VOICE_INFO)
    except Exception:
        pass
    return None


def voice_info_async(cb=None, max_age=180.0):
    """يرجّع اللي معروف على طول، ويحسب في الخلفية لو مفيش أو قديم.
    عمره ما بيوقف الواجهة: قراية الأصوات فيها COM وريجستري، ودي حاجة تتعمل بره خيط الواجهة."""
    global VOICE_INFO, VOICE_INFO_AT, VOICE_INFO_THREAD
    hit = voice_info_cached(max_age)
    try:
        with VOICE_INFO_LOCK:
            busy = VOICE_INFO_THREAD is not None and VOICE_INFO_THREAD.is_alive()
            start = (hit is None and not busy)

            def work():
                global VOICE_INFO, VOICE_INFO_AT
                info = None
                try:
                    info = alert_voice_info()
                except Exception:
                    info = None
                if info is not None:
                    try:
                        with VOICE_INFO_LOCK:
                            VOICE_INFO = info
                            VOICE_INFO_AT = time.time()
                    except Exception:
                        pass
                try:
                    if cb is not None:
                        cb(info)
                except Exception:
                    pass

            if start:
                th = threading.Thread(target=work, daemon=True, name="voice-info")
                VOICE_INFO_THREAD = th
                th.start()
    except Exception:
        pass
    return hit


def voice_info_here():
    """في خيط الواجهة: بيرجّع المحفوظ بس. في خيط تاني: مسموح يقرا بنفسه."""
    hit = voice_info_cached()
    if hit is not None:
        return hit
    try:
        if threading.current_thread() is not threading.main_thread():
            return alert_voice_info()
    except Exception:
        pass
    return None


def _fill_printer(text, names):
    """{printer} أو {اسم المكنة} في جملته يتحولوا لاسم المكنة الحقيقي."""
    s = str(text or "")
    nm = u"، ".join([str(n) for n in (names or []) if n])
    for k in ("{printer}", "{name}", "{المكنة}", "{اسم المكنة}", "{اسم_المكنة}"):
        if k in s:
            s = s.replace(k, nm)
    return re.sub(r"\s{2,}", " ", s).strip()


def make_sapi_voice():
    """(الصوت، عربي؟) من ويندوز نفسه — بيدوّر على أي صوت عربي، أي بلد.
    (None, False) لو مفيش صوت خالص."""
    if not HAS_COM:
        return None, False
    try:
        v = win32client.Dispatch("SAPI.SpVoice")
    except Exception:
        return None, False
    try:
        vs = v.GetVoices("", "")
        for i in range(int(vs.Count)):
            tok = vs.Item(i)
            try:
                lang = _lang_int(tok.GetAttribute("Language"))
            except Exception:
                lang = 0
            if is_arabic_lcid(lang):
                try:
                    v.Voice = tok
                    return v, True
                except Exception:
                    pass
    except Exception:
        pass
    return v, False


# ---------- كلام OneCore: الصوت العربي اللي بينزل من Settings > Time & language > Speech
OC_CACHE = {}                 # (النص، الصوت) -> مسار WAV جاهز
OC_DEAD = ""                  # لو فشل: السبب — وما نعيدش المحاولة في الجلسة
OC_LOCK = threading.Lock()

OC_PS1 = u'''param([string]$TextFile, [string]$OutFile, [string]$Voice)
$ErrorActionPreference = "Stop"
$txt = [System.IO.File]::ReadAllText($TextFile, [System.Text.Encoding]::UTF8)
Add-Type -AssemblyName System.Runtime.WindowsRuntime | Out-Null
$null = [Windows.Media.SpeechSynthesis.SpeechSynthesizer, Windows.Media.SpeechSynthesis, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime]
$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, $type) {
    $t = $asTask.MakeGenericMethod($type).Invoke($null, @($op))
    $t.Wait(-1) | Out-Null
    $t.Result
}
$synth = [Windows.Media.SpeechSynthesis.SpeechSynthesizer, Windows.Media.SpeechSynthesis, ContentType = WindowsRuntime]::new()
if ($Voice) {
    $v = [Windows.Media.SpeechSynthesis.SpeechSynthesizer]::AllVoices | Where-Object { $_.DisplayName -like ("*" + $Voice + "*") } | Select-Object -First 1
    if ($v -ne $null) { $synth.Voice = $v }
}
$stream = Await ($synth.SynthesizeTextToStreamAsync($txt)) ([Windows.Media.SpeechSynthesis.SpeechSynthesisStream])
$size = [uint32]$stream.Size
$reader = [Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime]::new($stream)
$null = Await ($reader.LoadAsync($size)) ([uint32])
$bytes = New-Object "byte[]" $size
$reader.ReadBytes($bytes)
[System.IO.File]::WriteAllBytes($OutFile, $bytes)
$reader.Dispose()
$stream.Dispose()
Write-Output "OK"
'''


def oc_cache_dir():
    d = os.path.join(tempfile.gettempdir(), "BatchPrinter_voices")
    try:
        if not os.path.isdir(d):
            os.makedirs(d, exist_ok=True)
    except Exception:
        return ""
    return d


def oc_script_path():
    """سكريبت PowerShell اللي بيستخدم WinRT — بيتكتب مرة واحدة في مجلد مؤقت."""
    d = oc_cache_dir()
    if not d:
        return ""
    p = os.path.join(d, "synth.ps1")
    try:
        if os.path.isfile(p) and os.path.getsize(p) > 200:
            return p
        with io.open(p, "w", encoding="utf-8-sig") as f:
            f.write(OC_PS1)
    except Exception:
        return ""
    return p


def oc_key(text, voice):
    s = (str(text or "") + "|" + str(voice or "")).encode("utf-8")
    try:
        import hashlib
        return hashlib.md5(s).hexdigest()[:16]
    except Exception:
        return "%08x" % (zlib.crc32(s) & 0xFFFFFFFF)


def _oc_trim(d):
    """ما نسيّبش ملفات صوت كتير في المجلد المؤقت."""
    try:
        fs = [os.path.join(d, f) for f in os.listdir(d) if f.startswith("v_") and f.endswith(".wav")]
        if len(fs) > 40:
            fs.sort(key=lambda p: os.path.getmtime(p))
            for p in fs[:-40]:
                try:
                    os.remove(p)
                except Exception:
                    pass
    except Exception:
        pass


def onecore_wav(text, voice=""):
    """يحوّل النص لملف WAV بصوت OneCore (نفس الصوت اللي في Settings > Speech).
    بيرجّع (المسار، سبب الفشل) — المسار فاضي معناها فشل، والسبب يتكتب في اللوج."""
    global OC_DEAD
    if OC_DEAD:
        return "", OC_DEAD
    txt = str(text or "").strip()
    if not txt:
        return "", "empty text"
    key = oc_key(txt, voice)
    hit = OC_CACHE.get(key)
    if hit and os.path.isfile(hit):
        return hit, ""
    d = oc_cache_dir()
    scr = oc_script_path()
    if not d or not scr:
        OC_DEAD = "no temp folder for the voice file"
        return "", OC_DEAD
    out = os.path.join(d, "v_%s.wav" % key)
    tf = os.path.join(d, "t_%s.txt" % key)
    try:
        with io.open(tf, "w", encoding="utf-8") as f:
            f.write(txt)
    except Exception as e:
        return "", "cannot write text: %s" % e
    cmd = ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
           "-File", scr, "-TextFile", tf, "-OutFile", out]
    if voice:
        cmd += ["-Voice", str(voice)]
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=30, stdin=subprocess.DEVNULL,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception as e:
        OC_DEAD = "powershell did not run: %s" % e
        return "", OC_DEAD
    err = (getattr(p, "stderr", b"") or b"").decode("utf-8", "replace").strip()
    if not os.path.isfile(out) or os.path.getsize(out) < 1000:
        why = (err.splitlines()[-1] if err else "exit %s" % getattr(p, "returncode", "?"))
        OC_DEAD = "WinRT speech failed: %s" % why[:200]
        return "", OC_DEAD
    try:
        with io.open(out, "rb") as f:
            if f.read(4) != b"RIFF":
                OC_DEAD = "WinRT speech: the file is not a WAV"
                return "", OC_DEAD
    except Exception:
        pass
    with OC_LOCK:
        OC_CACHE[key] = out
    _oc_trim(d)
    return out, ""


class PaperSound(object):
    """تنبيه الورق بالصوت: صفير، مقطع «أنا مكنة»، اسم المكنة بصوت ويندوز،
    ومقطع «حد يحطلي ورق. الطالب عايز يروح.» — وبعدها سكون ٥ ثواني، وهكذا.
    ولما الورق يحشر: نفس الصفير وجملة الحشر (اللي هو كتبها أو الافتراضية).
    كله في خيط لوحده: مش بيوقف الواجهة ولا طابور الطباعة."""

    def __init__(self):
        self._ev = None
        self._th = None
        self._lock = threading.Lock()
        self._names = []          # مكن الورق
        self._text = ""           # جملة الورق
        self._jam_names = []      # مكن الحشر
        self._jam_text = ""       # جملة الحشر
        self._groups = []         # [("paper", [أسماء])، ("jam", [أسماء])] — اللي بيتقال في المرة
        self._pv = None
        self._tried = False
        self._log = None          # دالة الكتابة في اللوج (البرنامج بيحددها)
        self._oc = ""             # صوت OneCore العربي (لو مفيش عربي في SAPI)
        self._oc_warm = {}        # جمل اتجهّز صوتها في الخلفية
        self._said_route = False
        self._rounds = 0          # كام مرة اتنطقت الجملة من ساعة ما التنبيه فتح
        self._max_rounds = ALERT_ROUNDS      # ٣ مرات وبس، مفيش لوب مفتوح
        self._done = None         # بتتنادى بعد آخر مرة (النوافذ تقفل لوحدها)

    # ---------- إعداد
    def set_done(self, fn):
        """اللي يتنادى بعد ما الجملة تتقال ٣ مرات — التنبيه يقفل لوحده."""
        self._done = fn

    def set_logger(self, fn):
        """البرنامج بيدّيه دالة تكتب في اللوج."""
        self._log = fn

    def _note(self, msg):
        """سطر واحد في اللوج: البرنامج قال إيه عن الصوت."""
        try:
            if self._log:
                self._log(str(msg))
        except Exception:
            pass

    def _route(self, info=None):
        """هيقرا إزاي: صوت عربي في SAPI، ولا OneCore، ولا مقاطع بس."""
        try:
            info = info or voice_info_here() or {}
        except Exception:
            info = {}
        if info.get("arabic"):
            self._oc = ""
            return "sapi"
        if info.get("ar_onecore"):
            self._oc = str(info["ar_onecore"])
            return "onecore"
        self._oc = ""
        return "clips"

    def _sapi_name(self, voice):
        try:
            return str(voice.Voice.GetDescription())
        except Exception:
            return "?"

    def _warm(self, text, names):
        """يجهّز صوت الجملة في الخلفية قبل ما تحتاجها — أول تنبيه ما يستناش التجهيز."""
        txt = str(text or "").strip()
        if not txt:
            return
        line = _fill_printer(txt, names)
        if not line or not _has_arabic(line):
            return
        if line in self._oc_warm:
            return
        self._oc_warm[line] = True

        def work():
            try:
                if not self._oc:
                    self._route()
                if not self._oc:
                    return
                onecore_wav(line, self._oc)
            except Exception:
                pass
            finally:
                self._oc_warm.pop(line, None)

        try:
            threading.Thread(target=work, daemon=True, name="voice-warm").start()
        except Exception:
            self._oc_warm.pop(line, None)

    def _rebuild(self):
        g = []
        if self._names or not self._jam_names:
            g.append(("paper", list(self._names)))
        if self._jam_names:
            g.append(("jam", list(self._jam_names)))
        self._groups = g

    def set_names(self, names):
        self._names = [str(n) for n in (names or []) if n]
        self._rebuild()

    def set_jam_names(self, names):
        self._jam_names = [str(n) for n in (names or []) if n]
        self._rebuild()

    def set_groups(self, groups):
        """[(نوع، [أسماء])] — النوع "paper" أو "jam". نافذتين مختلفين = جملتين في نفس المرة."""
        paper, jam = [], []
        for kd, ns in (groups or []):
            if kd == "jam":
                jam = [str(n) for n in (ns or []) if n]
            else:
                paper = [str(n) for n in (ns or []) if n]
        if (set(paper) - set(self._names)) or (set(jam) - set(self._jam_names)):
            self._rounds = 0          # مكنة جديدة دخلت التنبيه: ٣ مرات من الأول
        self._names, self._jam_names = paper, jam
        self._rebuild()

    def paper_text(self):
        """الجملة اللي هو كتبها لتنبيه الورق (فاضية = مفيش، يبقى الافتراضية)."""
        return str(getattr(self, "_text", "") or "").strip()

    def set_text(self, txt):
        """جملته هو. فاضية = التنبيه الأصلي بالمقاطع زي ما كان."""
        self._text = str(txt or "").strip()
        self._warm(self._text, self._names)

    def set_jam_text(self, txt):
        """جملة الحشر. فاضية = الجملة الافتراضية بنفس الروح."""
        self._jam_text = str(txt or "").strip()
        self._warm(self._jam_text, self._jam_names)

    def start(self):
        with self._lock:
            if self._th is not None and self._th.is_alive():
                return
            self._tried = False
            self._ev = threading.Event()
            self._th = threading.Thread(target=self._run, args=(self._ev,), daemon=True)
            self._th.start()

    def stop(self):
        with self._lock:
            ev, th = self._ev, self._th
            self._ev, self._th = None, None
        if ev is not None:
            try:
                ev.set()
            except Exception:
                pass
        if winsound is not None:            # نقطع أي صوت لسه شغال دلوقتي
            try:
                winsound.PlaySound(None, winsound.SND_PURGE)
            except Exception:
                pass

    # ---------- مقاطع
    def _play(self, kind, ev):
        """بيشغّل المقطع وبيستنى مدته، وبيسكت فورًا لو النافذة اتقفلت."""
        if winsound is None:
            return False
        p = alert_wav_path(kind)
        if not p:
            return False
        try:
            winsound.PlaySound(p, winsound.SND_FILENAME | winsound.SND_ASYNC | winsound.SND_NODEFAULT)
        except Exception:
            return False
        end = time.time() + max(0.2, _ALERT_SECS.get(kind, 1.0))
        while time.time() < end:
            if ev.is_set():
                try:
                    winsound.PlaySound(None, winsound.SND_PURGE)
                except Exception:
                    pass
                return True
            time.sleep(0.05)
        return True

    @staticmethod
    def _beep():
        if winsound is None:
            return
        try:
            winsound.Beep(1000, 160)
        except Exception:
            try:
                winsound.MessageBeep(winsound.MB_ICONHAND)
            except Exception:
                pass

    @staticmethod
    def _jam_beeps(ev=None):
        """تلات نغمات مختلفة عن صفيرة الورق: الحشر بيتعرف من غير كلام."""
        if winsound is None:
            return
        for f in (880, 660, 880):
            if ev is not None and ev.is_set():
                return
            try:
                winsound.Beep(f, 130)
            except Exception:
                try:
                    winsound.MessageBeep(winsound.MB_ICONHAND)
                except Exception:
                    pass
                return

    @staticmethod
    def _say(voice, text, ev, secs=None):
        """بينطق الكلام. False لو الصوت مش شغال (ساعتها بنكمّل بالمقاطع بس)."""
        try:
            voice.Speak("", 2)            # نفضّى أي كلام قديم لسه في الطابور
        except Exception:
            pass
        try:
            voice.Speak(text, 1)          # غير متزامن
        except Exception:
            return False
        end = time.time() + max(1.0, float(secs or PAPER_ALERT_VOICE_SECS))
        while time.time() < end and not ev.is_set():
            try:
                if voice.WaitUntilDone(200):
                    return True
            except Exception:
                time.sleep(0.2)
                return True
        return True

    def _say_oc(self, line, ev):
        """بينطق بصوت OneCore: بيجهّز WAV (مرة واحدة وبعد كده من الكاش) وبعدين بيشغّله."""
        if not self._oc:
            return False
        path, err = onecore_wav(line, self._oc)
        if not path:
            self._note("Sound: OneCore voice did not work (%s) - going back to the built-in clips" % err)
            self._oc = ""
            return False
        if ev.is_set():
            return True
        return self._play_file(path, ev)

    def _speak(self, voice, arabic, line, ev, secs=None):
        """ينطق سطر واحد: SAPI الأول، وبعده OneCore. False معناها مفيش صوت يقرا السطر ده."""
        if voice is not None and (arabic or not _has_arabic(line)):
            return self._say(voice, line, ev, secs)
        if self._oc and _has_arabic(line):
            return self._say_oc(line, ev)
        return False

    def _can_speak(self, voice, arabic, line):
        if voice is not None and (arabic or not _has_arabic(line)):
            return True
        return bool(self._oc and _has_arabic(line))

    def _play_file(self, path, ev):
        """بيشغّل ملف WAV من بره (صوته هو) وبيستنى مدته. False لو مقدرش."""
        if winsound is None or not path:
            return False
        try:
            winsound.PlaySound(path, winsound.SND_FILENAME | winsound.SND_ASYNC | winsound.SND_NODEFAULT)
        except Exception:
            return False
        secs = 0.0
        try:
            with wave.open(path, "rb") as w:
                secs = float(w.getnframes()) / float(w.getframerate() or 1)
        except Exception:
            secs = 0.0
        end = time.time() + max(0.4, min(120.0, secs or 5.0))
        while time.time() < end:
            if ev.is_set():
                try:
                    winsound.PlaySound(None, winsound.SND_PURGE)
                except Exception:
                    pass
                return True
            time.sleep(0.05)
        return True

    # ---------- جولات الصوت
    def _round_custom(self, ev, voice, arabic, text, names, kind="paper"):
        """جملته هو: ملف صوت جاهز لو موجود، وإلا كلام ويندوز، وإلا التنبيه الأصلي."""
        p = custom_alert_wav(kind)
        if p and self._play_file(p, ev):
            return True
        if ev.is_set():
            return True
        line = _fill_printer(text, names)
        if not line:
            return True
        if self._can_speak(voice, arabic, line):
            secs = min(40.0, 2.5 + len(line) / 11.0)     # على قد طول الجملة
            if self._speak(voice, arabic, line, ev, secs):
                return True
            return False                     # الصوت وقع: من هنا ورايح التنبيه الأصلي
        # مفيش صوت عربي على الجهاز: منقراهاش بالإنجليزي عشان ما تطلعش كلام مش مفهوم
        if kind == "jam":
            return self._jam_round(ev, voice, arabic, names)
        self._play("intro", ev)
        if ev.is_set():
            return True
        self._play("outro", ev)
        return True

    def _paper_round(self, ev, voice, arabic, names):
        """التنبيه الأصلي للورق: جملة واحدة بس — «المكنة عايزة ورق» (من غير اسم مكنة)."""
        line = PAPER_DEFAULT_TEXT
        if self._can_speak(voice, arabic, line):
            secs = min(40.0, 2.5 + len(line) / 11.0)
            if self._speak(voice, arabic, line, ev, secs):
                return True
        if ev.is_set():
            return True
        self._play("intro", ev)                  # مفيش صوت عربي: المقاطع
        if ev.is_set():
            return True
        self._play("outro", ev)
        return True

    def _jam_round(self, ev, voice, arabic, names):
        """الحشر: جملة واحدة بنفس الروح. من غير مقاطع الورق — دي بتقول «عايزة ورق» غلط."""
        p = custom_alert_wav("jam")          # paper_jam.wav لو حاطه بياخد مكان الكلام
        if p and self._play_file(p, ev):
            return True
        if ev.is_set():
            return True
        line = jam_default_text(names)
        if self._can_speak(voice, arabic, line):
            secs = min(40.0, 2.5 + len(line) / 11.0)
            if self._speak(voice, arabic, line, ev, secs):
                return True
            self._jam_beeps(ev)
            return False
        # مفيش صوت عربي: المكنة بتقول اسمها، وبعدها تلات نغمات
        self._play("intro", ev)
        if ev.is_set():
            return True
        nm = [n for n in (names or []) if n]
        if voice is not None and nm:
            if not arabic:
                nm = [n for n in nm if not _has_arabic(n)]
            if nm:
                self._say(voice, u"، ".join(nm), ev)
        if ev.is_set():
            return True
        self._jam_beeps(ev)
        return True

    def _one(self, ev, voice, arabic, kind, names):
        """جولة واحدة لنوع واحد (من غير الصفير: الصفير مرة واحدة في أول المرة)."""
        txt = (self._jam_text if kind == "jam" else self._text) or ""
        if str(txt).strip():
            return self._round_custom(ev, voice, arabic, str(txt).strip(), names, kind)
        if kind == "jam":
            return self._jam_round(ev, voice, arabic, names)
        return self._paper_round(ev, voice, arabic, names)

    def _round_all(self, ev, voice, arabic):
        """صفير واحد، وبعدها كل نوع مفتوح بيتقال مرة: ورق، وبعده حشر."""
        self._beep()
        if ev.is_set():
            return True
        ok = True
        for kind, names in (self._groups or [("paper", [])]):
            if ev.is_set():
                break
            try:
                r = self._one(ev, voice, arabic, kind, names)
            except Exception:
                r = True
            if r is False:
                ok = False
        return ok

    def _round(self, ev, voice, arabic, text=None, names=None):
        """جولة الورق لوحدها (زي الأول): صفير، وبعدها جملته أو «أنا مكنة» + الاسم + المقطع."""
        self._beep()
        if ev.is_set():
            return True
        txt = (self._text if text is None else text) or ""
        nm = list(self._names if names is None else names)
        if str(txt).strip():
            return self._round_custom(ev, voice, arabic, str(txt).strip(), nm, "paper")
        return self._paper_round(ev, voice, arabic, nm)

    def _preview_round(self, kind, ev, voice, arabic, txt, nm):
        """مرة واحدة بس، بنفس ترتيب التنبيه الحقيقي."""
        self._beep()
        if ev.is_set():
            return True
        if str(txt).strip():
            return self._round_custom(ev, voice, arabic, str(txt).strip(), nm, kind)
        if kind == "jam":
            return self._jam_round(ev, voice, arabic, nm)
        return self._paper_round(ev, voice, arabic, nm)

    def preview(self, text=None, names=None, kind="paper"):
        """يسمّع الجملة مرة واحدة بنفس طريقة التنبيه. بيرجّع:
        "empty" (مفيش جملة — للورق بس)، "file" (هيشغّل ملف الصوت)،
        "voice" (هيقراها ويندوز)، "no_arabic" (مفيش صوت عربي فهيشغّل التنبيه الأصلي)."""
        if text is None:
            txt = (self._jam_text if kind == "jam" else self._text)
        else:
            txt = text
        txt = str(txt or "").strip()
        nm = list(self._names if names is None else names)
        try:
            if self._pv is not None:
                self._pv.set()
        except Exception:
            pass
        ev = threading.Event()
        self._pv = ev
        res = "voice"
        if not txt and kind != "jam":
            res = "empty"
        elif custom_alert_wav(kind):
            res = "file"
        else:
            info = voice_info_cached()      # اللي معروف بس: مفيش قراية أصوات على خيط الواجهة
            if info is None:
                voice_info_async()          # نحسبها في الخلفية للمرة الجاية
                res = "voice"               # ما نقولش «مفيش صوت» واحنا لسه مش عارفين
            elif not info.get("any") and not info.get("ar_onecore"):
                res = "no_arabic"
            elif _has_arabic(txt) and not info.get("arabic") and not info.get("ar_onecore"):
                res = "no_arabic"

        def work():
            try:
                if HAS_COM:
                    pythoncom.CoInitialize()
            except Exception:
                pass
            voice, arabic = None, False
            try:
                try:
                    voice, arabic = make_sapi_voice()
                except Exception:
                    voice, arabic = None, False
                if not self._oc:
                    self._route()
                self._preview_round(kind, ev, voice, arabic, txt, nm)
            except Exception:
                pass
            finally:
                try:
                    if voice is not None:
                        voice.Speak("", 1 | 2)
                except Exception:
                    pass
                try:
                    if winsound is not None:
                        winsound.PlaySound(None, winsound.SND_PURGE)
                except Exception:
                    pass
                try:
                    if HAS_COM:
                        pythoncom.CoUninitialize()
                except Exception:
                    pass
        threading.Thread(target=work, daemon=True).start()
        return res

    def _run(self, ev):
        try:
            if HAS_COM:
                pythoncom.CoInitialize()
        except Exception:
            pass
        voice, arabic = None, False
        try:
            while not ev.is_set():
                if self._rounds >= self._max_rounds:      # الـ٣ مرات خلصوا: مفيش نطق تاني
                    break
                if voice is None and not self._tried:
                    self._tried = True
                    try:
                        voice, arabic = make_sapi_voice()
                    except Exception:
                        voice, arabic = None, False
                    if not self._said_route:
                        self._said_route = True
                        try:
                            if arabic:
                                self._note("Sound: Arabic SAPI voice \"%s\" - reading your sentence."
                                           % self._sapi_name(voice))
                            else:
                                r = self._route()
                                if r == "onecore":
                                    self._note("Sound: OneCore voice \"%s\" (Windows speech) - "
                                               "the sentence is made once as a WAV and then played."
                                               % self._oc)
                                else:
                                    self._note("Sound: no Arabic voice found (%s) - using the built-in clips."
                                               % (self._sapi_name(voice) if voice is not None else "no voice"))
                        except Exception:
                            pass
                t0 = time.time()
                try:
                    ok = self._round_all(ev, voice, arabic)
                except Exception:
                    ok = True
                self._rounds += 1
                if ok is False:
                    voice, arabic = None, False
                if self._rounds >= self._max_rounds:      # ٣ مرات خلصوا: نسكت ونقفل
                    break
                # الفاصل ٥ ثواني من أول المرة: لو الصوت نفسه أطول، بيكرر على طول من غير ما يركب على نفسه
                end = t0 + PAPER_ALERT_SOUND_SECS
                while time.time() < end and not ev.is_set():
                    time.sleep(0.1)
        finally:
            if voice is not None:                     # نسكّت أي كلام لسه شغال
                try:
                    voice.Speak("", 1 | 2)
                except Exception:
                    pass
            try:
                if winsound is not None:
                    winsound.PlaySound(None, winsound.SND_PURGE)
            except Exception:
                pass
            try:
                if HAS_COM:
                    pythoncom.CoUninitialize()
            except Exception:
                pass



def _force_visible(win):
    """لما البرنامج نفسه يكون مصغّر، Tk مش بيعرض النوافذ اللي جواه. بنجبرها من ويندوز نفسه."""
    try:
        win.update_idletasks()
    except Exception:
        pass
    if not HAS_WIN:
        return
    try:
        u = ctypes.windll.user32
        hwnd = int(win.winfo_id())
        desk = u.GetDesktopWindow()
        parent = u.GetParent(hwnd)
        h = parent if parent and parent != desk else hwnd
        u.ShowWindow(h, 5)                                     # SW_SHOW
        u.SetWindowPos(h, -1, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0040)   # TOPMOST, NOSIZE, NOMOVE, SHOWWINDOW
    except Exception:
        pass


class PaperAlerts(object):
    """بيفتح نافذة لكل مكنة محتاجة ورق، ويقفلها لوحدها أو بالكليك أو Esc."""

    def __init__(self, app):
        self.app = app
        self.wins = {}          # اسم المكنة -> {"win", "cv", "size"}
        self._after = None
        self.family = None
        self.dismissed = set()  # مكن اتقفل تنبيهه: مايرجعش يظهر غير لما الورق يبان تمام من جديد
        self._ok_runs = {}      # مكنة: كام قراية ورا بعض إن الورق تمام
        self._sound = PaperSound()
        self._esc = False

    def set_alert_text(self, txt):
        """جملة تنبيه الورق اللي هو كتبها (فاضية = الأصلي)."""
        try:
            self._sound.set_text(txt)
        except Exception:
            pass

    def set_jam_text(self, txt):
        """جملة تنبيه الحشر اللي هو كتبها (فاضية = الافتراضية)."""
        try:
            self._sound.set_jam_text(txt)
        except Exception:
            pass

    def preview_alert(self, txt=None, names=None, kind="paper"):
        """«اسمعها» في الإعدادات — للورق أو للحشر."""
        try:
            return self._sound.preview(txt, names, kind)
        except Exception:
            return "empty"

    # ---------- ويندوز
    def _screen(self):
        try:
            return self.app.winfo_screenwidth(), self.app.winfo_screenheight()
        except Exception:
            return 1920, 1080

    def _make(self, name, size, kind="paper"):
        w = tk.Toplevel(self.app)
        try:
            w.overrideredirect(True)
        except Exception:
            pass
        try:
            w.attributes("-topmost", True)
        except Exception:
            pass
        try:
            w.configure(bg=WHITE)
        except Exception:
            pass
        cv = tk.Canvas(w, highlightthickness=0, bd=0, bg=WHITE)
        cv.pack(fill="both", expand=True)
        self.wins[name] = {"win": w, "cv": cv, "size": size, "kind": kind}
        self._paint(name, size)
        self._bind_close(name, w, cv)
        return w

    def _bind_close(self, name, w, cv):
        """كليك في أي حتة في النافذة، أو Esc، بيقفلها — الطريقة دي مالهاش حالة تفشل."""
        def bye(_e=None):
            self.dismiss(name)
            return "break"
        for wid in (w, cv):
            for seq in ("<Button-1>", "<ButtonPress>", "<ButtonRelease-1>"):
                try:
                    wid.bind(seq, bye)
                except Exception:
                    pass
        for seq in ("<Escape>", "<Key-Escape>"):
            try:
                w.bind(seq, bye)
            except Exception:
                pass
        try:
            w.focus_force()          # عشان Esc توصلها حتى لو البرنامج نفسه مش قدام
        except Exception:
            pass

    def _esc_all(self, _e=None):
        self.close_all()

    def _bind_esc(self):
        if self._esc:
            return
        try:
            self.app.bind_all("<Escape>", self._esc_all, add="+")
            self._esc = True
        except Exception:
            pass

    def _unbind_esc(self):
        if not self._esc:
            return
        try:
            self.app.unbind_all("<Escape>")
        except Exception:
            pass
        self._esc = False

    def _changed(self):
        """بعد أي تغيير: الصوت وEsc على قد النوافذ المفتوحة."""
        if self.wins:
            self._bind_esc()
            groups = []
            for kd in ("paper", "jam"):
                ns = [n for n, d in self.wins.items() if (d.get("kind") or "paper") == kd]
                if ns:
                    groups.append((kd, ns))
            self._sound.set_groups(groups)
            self._sound.start()
        else:
            self._sound.stop()
            self._unbind_esc()
            if self._after is not None:
                try:
                    self.app.after_cancel(self._after)
                except Exception:
                    pass
                self._after = None

    def _paint(self, name, size):
        d = self.wins.get(name)
        if not d:
            return
        cv = d["cv"]
        w, h = int(round(size[0])), int(round(size[1]))
        try:
            cv.delete("all")
            cv.configure(width=w, height=h)
            if self.family is None:
                self.family = paper_font_family(self.app)
            kind = d.get("kind") or "paper"
            txt = None
            if kind != "jam":
                try:
                    txt = str(self._sound.paper_text() or "").strip()
                except Exception:
                    txt = ""
                txt = _fill_printer(txt, [name]) if txt else PAPER_DEFAULT_TEXT
            draw_card(TkCanvas(cv, self.family), w, h, name, None, kind=kind, text=txt)
        except Exception:
            pass

    def _kill(self, name):
        d = self.wins.pop(name, None)
        if d:
            try:
                d["win"].destroy()
            except Exception:
                pass

    def _place(self, names, size, rows, per_row, gap=36):
        w, h = size
        sw, sh = self._screen()
        total_h = rows * h + (rows - 1) * gap
        y0 = max(8, int((sh - total_h) / 2) - 20)
        for i, n in enumerate(names):
            r, c = divmod(i, per_row)
            count = min(per_row, len(names) - r * per_row)      # كل صف بيتوسّط لوحده
            row_w = count * w + (count - 1) * gap
            x = int(max(8, (sw - row_w) / 2) + c * (w + gap))
            y = int(y0 + r * (h + gap))
            d = self.wins.get(n)
            if not d:
                continue
            try:
                d["win"].geometry("%dx%d+%d+%d" % (int(round(w)), int(round(h)), x, y))
                d["win"].lift()
                d["win"].attributes("-topmost", True)
            except Exception:
                pass
            _force_visible(d["win"])

    # ---------- الواجهة اللي البرنامج بينادي عليها
    @staticmethod
    def _pairs(items):
        """[(اسم، نوع)] — بيقبل أسماء لوحدها (نوعها ورق) أو أزواج (اسم، نوع)."""
        out = []
        for it in (items or []):
            if isinstance(it, (tuple, list)):
                nm = it[0] if it else None
                kd = it[1] if len(it) > 1 else "paper"
            else:
                nm, kd = it, "paper"
            if nm:
                out.append((str(nm), "jam" if kd == "jam" else "paper"))
        return out

    def sync(self, items):
        """items = أسماء أو [(اسم، "paper"/"jam")]. نافذة واحدة لكل مكنة، بشكل اللي هي فيه."""
        pairs, seen = [], set()
        for nm, kd in self._pairs(items):
            if nm in seen or nm in self.dismissed:
                continue
            seen.add(nm)
            pairs.append((nm, kd))
        names = [n for n, _ in pairs]
        keep = set(names)
        for n in list(self.wins):
            if n not in keep:
                self._kill(n)
        if not names:
            self._changed()
            return
        size, rows, per_row = layout_windows(len(names), *self._screen())
        for n, kd in pairs:
            d = self.wins.get(n)
            if d is None:
                self._make(n, size, kd)
            elif d.get("size") != size or (d.get("kind") or "paper") != kd:
                d["size"] = size
                d["kind"] = kd
                self._paint(n, size)          # المقاس أو النوع اتغير: نعيد الرسم
        self._place(names, size, rows, per_row)
        self._changed()

    def note(self, name, state):
        """قراية حالة واحدة لكل مكنة. التنبيه ما يرجعش يظهر إلا لما الورق يبان تمام قرايتين ورا بعض،
        فأي قراية True أو مش معروفة بينهم بتصفّر العدّاد — يعني نفس حالة نقص الورق ما تعملش لوب."""
        if state is False:
            self._ok_runs[name] = self._ok_runs.get(name, 0) + 1
            if self._ok_runs[name] >= 2:
                self.dismissed.discard(name)
        else:
            self._ok_runs.pop(name, None)

    def touch(self):
        """حركة ماوس أو كليك: مفيش قفل تلقائي. التنبيه يفضل لحد ما يتقفل بإيده،
        أو لحد ما الورق يتحل (ساعتها بيتقفل لوحده)."""
        return

    def dismiss(self, name):
        """إغلاق بإيده: النافذة دي تتقفل، ومش ترجع تظهر لنفس حالة الورق."""
        self.dismissed.add(name)
        self._ok_runs.pop(name, None)
        self._kill(name)
        self._changed()

    def close_all(self):
        self._after = None
        for n in list(self.wins):
            self.dismissed.add(n)
            self._ok_runs.pop(n, None)
            self._kill(n)
        self._changed()

    def stop(self):
        if self._after is not None:
            try:
                self.app.after_cancel(self._after)
            except Exception:
                pass
            self._after = None
        self.close_all()


# --------------------------------------------------------------------
#  الخيط: بيراقب ويندوز والماوس
# --------------------------------------------------------------------
def cursor_pos():
    """مكان الماوس دلوقتي (x, y) أو None لو مقدرناش نقراه."""
    if not HAS_WIN:
        return None
    try:
        class POINT(ctypes.Structure):
            _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]
        p = POINT()
        if ctypes.windll.user32.GetCursorPos(ctypes.byref(p)):
            return (int(p.x), int(p.y))
    except Exception:
        pass
    try:                                   # بديل من pywin32 لو ctypes وقف
        x, y = win32gui.GetCursorPos()
        return (int(x), int(y))
    except Exception:
        pass
    return None


def input_idle_secs():
    """بقاله كام ثانية من غير أي حركة ماوس أو كيبورد على الجهاز كله (None لو مش عارفين)."""
    if not HAS_WIN:
        return None
    try:
        class LASTINPUTINFO(ctypes.Structure):
            _fields_ = [("cbSize", ctypes.c_uint), ("dwTime", ctypes.c_uint)]
        li = LASTINPUTINFO()
        li.cbSize = ctypes.sizeof(li)
        if not ctypes.windll.user32.GetLastInputInfo(ctypes.byref(li)):
            return None
        now = ctypes.windll.kernel32.GetTickCount() & 0xFFFFFFFF
        return max(0.0, ((now - li.dwTime) & 0xFFFFFFFF) / 1000.0)
    except Exception:
        return None


class InputWatch(threading.Thread):
    """خيط صغير لوحده بيحس بأي حركة ماوس أو كيبورد على الجهاز كله.
    منفصل عن خيط سؤال المكن، عشان مكنة بطيئة أو شبكة معلّقة ما توقفش اكتشاف الحركة."""

    def __init__(self, app):
        threading.Thread.__init__(self, daemon=True)
        self.app = app
        self.stop_ev = threading.Event()
        self._last = None
        self._posted = 0.0

    def stop(self):
        self.stop_ev.set()

    def run(self):
        while not self.stop_ev.is_set():
            try:
                act = False
                pt = cursor_pos()
                if pt is not None:
                    if self._last is not None and pt != self._last:
                        act = True
                    self._last = pt
                if not act:
                    idle = input_idle_secs()
                    if idle is not None and idle < 1.0:
                        act = True
                now = time.time()
                if act and now - self._posted >= 1.0:      # رسالة واحدة كل ثانية بالكتير
                    self._posted = now
                    self.app.q.put(("paper_touch",))
            except Exception:
                pass
            self.stop_ev.wait(PAPER_ALERT_TICK)


class PaperMonitor(threading.Thread):
    """بيسأل ويندوز كل شوية: مين محتاج ورق؟
    كل مكنة ليها خيط واحد ثابت (مش خيط جديد كل سؤال): مكنة معلّقة ما توقفش الباقي،
    والـ COM بيبدأ ويتشال في نفس الخيط اللي سأل — عشان ما يحصلش تحرير COM من خيط تاني."""

    def __init__(self, app):
        threading.Thread.__init__(self, daemon=True)
        self.app = app
        self.stop_ev = threading.Event()
        self._wmi_at = {}
        self._next = {}          # مكنة بطيئة (شبكة مقفولة): منسألهاش كل ٥ ثواني
        self._pending = {}       # مكنة -> {box, done}
        self._workers = {}       # مكنة -> (خيط ثابت, طابور طلبات)
        self._wlock = threading.Lock()

    def stop(self):
        self.stop_ev.set()
        with self._wlock:
            ws = list(self._workers.values())
            self._workers.clear()
        for th, q in ws:
            try:
                q.put_nowait(None)
            except Exception:
                pass

    @staticmethod
    def _worker(name, q):
        """خيط المكنة الواحدة: COM مرة واحدة في أوله، ويتشال في آخره على نفس الخيط."""
        try:
            if HAS_COM:
                pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            while True:
                try:
                    item = q.get()
                except Exception:
                    return
                if item is None:
                    return
                box, wmi = item
                try:
                    box["v"] = problem_state_map([name], (name,) if wmi else ())[name]
                except Exception:
                    box["v"] = None
                finally:
                    try:
                        box["done"].set()
                    except Exception:
                        pass
        finally:
            try:
                if HAS_COM:
                    pythoncom.CoUninitialize()
            except Exception:
                pass

    def _worker_for(self, name):
        """خيط المكنة لو موجود بيرجع، ولو مش موجود أو مات بيتعمل واحد جديد (مرة واحدة بس)."""
        with self._wlock:
            got = self._workers.get(name)
            if got is not None and got[0].is_alive():
                return got
            q = queue.Queue(maxsize=1)
            th = threading.Thread(target=self._worker, args=(name, q), daemon=True,
                                  name="paper:%s" % (str(name)[:16],))
            self._workers[name] = (th, q)
            th.start()
            return th, q

    def _start_due(self, now):
        names = [n for n in (getattr(self.app, "all_printers", None) or [])
                 if n and now >= self._next.get(n, 0.0) and n not in self._pending]
        for n in names:
            wmi = now - self._wmi_at.get(n, 0.0) >= PAPER_ALERT_WMI_EVERY
            if wmi:
                self._wmi_at[n] = now
            box = {"t0": now, "v": None, "done": threading.Event()}
            try:
                _th, q = self._worker_for(n)
                q.put_nowait((box, wmi))       # المكنة مشغولة بالسؤال اللي قبله: نسيب الدور ده
            except Exception:
                continue
            self._pending[n] = box

    def _collect(self, now):
        states = {}
        for n, box in list(self._pending.items()):
            if not box["done"].is_set():
                if now - box["t0"] > PAPER_ALERT_QUERY_SECS:     # مكنة بترد ببطء: نسيبها ونكمل
                    states[n] = None
                    del self._pending[n]
                    self._next[n] = now + 60.0
                continue
            states[n] = box.get("v")
            del self._pending[n]
        if states:
            self.app.q.put(("paper", states))

    def run(self):
        try:
            if HAS_COM:
                pythoncom.CoInitialize()
        except Exception:
            pass
        tick = 0
        every = max(1, int(round(PAPER_ALERT_POLL / PAPER_ALERT_TICK)))
        while not self.stop_ev.is_set():
            if tick % every == 0:
                try:
                    now = time.time()
                    self._collect(now)
                    self._start_due(now)
                except Exception:
                    pass
            tick += 1
            self.stop_ev.wait(PAPER_ALERT_TICK)


class PasswordNeeded(Exception):
    """ملف PDF محمي بكلمة سر لازم تتدخل (أو الكلمة اللي اتدخلت غلط)."""
    def __init__(self, path):
        super().__init__("%s is password-protected" % os.path.basename(path))
        self.path = path


_PW_LOCK = threading.Lock()
_PRN_LOCKS = {}


class Chip(tk.Canvas):
    """زر صغير بحواف مدورة، بيشتغل زي Button أو Checkbutton عادي."""

    def __init__(self, master, text="", command=None, variable=None, pal=None,
                 font=("Segoe UI", 8, "bold"), padx=10, pady=4, radius=7, **kw):
        import tkinter.font as _tkf
        self._pal = pal or {}
        self._text = text
        self._command = command
        self._var = variable
        self._font = font
        self._r = radius
        self._hover = False
        try:
            f = _tkf.Font(font=font)
            tw, lh = f.measure(text), f.metrics("linespace")
        except Exception:
            tw, lh = max(28, 7 * len(text)), 15
        w = tw + 2 * padx
        h = lh + 2 * pady
        tk.Canvas.__init__(self, master, width=w, height=h, highlightthickness=0, bd=0,
                           bg=self._pal.get("BG", "#222222"), **kw)
        if self._var is not None:
            try:
                self._var.trace_add("write", lambda *a: self.draw())
            except Exception:
                try:
                    self._var.trace("w", lambda *a: self.draw())
                except Exception:
                    pass
        self.bind("<Enter>", self._enter, add="+")
        self.bind("<Leave>", self._leave, add="+")
        self.bind("<Configure>", lambda e: self.draw(), add="+")
        # زرار عادي (مش toggle): الدوسة بتشغّل الأمر بتاعه
        if self._var is None and self._command is not None:
            self.bind("<ButtonRelease-1>", lambda e: (self.invoke(), "break")[1], add="+")
        self.draw()

    def _on(self):
        if self._var is None:
            return False
        try:
            return bool(self._var.get())
        except Exception:
            return False

    def _enter(self, e=None):
        self._hover = True
        self.draw()

    def _leave(self, e=None):
        self._hover = False
        self.draw()

    def invoke(self):
        if self._var is not None:
            try:
                self._var.set(not bool(self._var.get()))
            except Exception:
                pass
            self.draw()
            if self._command:
                self._command()
        elif self._command:
            self._command()

    def set_pal(self, pal):
        self._pal = pal
        self.draw()

    def _round(self, x1, y1, x2, y2, r, **kw):
        pts = (x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
               x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1)
        return self.create_polygon(pts, smooth=True, **kw)

    def draw(self):
        P = self._pal
        on = self._on()
        if on:
            bg, fg, edge = P.get("SEL", "#3a4a6b"), P.get("SELFG", "#ffffff"), P.get("SEL", "#3a4a6b")
        elif self._hover:
            bg, fg, edge = P.get("ACTIVE", "#333333"), P.get("FG", "#eeeeee"), P.get("TILEBORDER", "#555555")
        else:
            bg, fg, edge = P.get("TILE", "#2a2a2a"), P.get("FG", "#eeeeee"), P.get("TILEBORDER", "#555555")
        try:
            self.configure(bg=P.get("BG", "#222222"))
        except Exception:
            pass
        self.delete("all")
        try:
            w = self.winfo_width() if self.winfo_ismapped() else 0
            h = self.winfo_height() if self.winfo_ismapped() else 0
        except Exception:
            w = h = 0
        if w <= 1:
            w = int(self.cget("width"))
        if h <= 1:
            h = int(self.cget("height"))
        self._round(1, 1, w - 1, h - 1, self._r, fill=bg, outline=edge)
        self.create_text(w / 2.0, h / 2.0, text=self._text, fill=fg, font=self._font)


class GroupCard(tk.Canvas):
    """كارت جروب في اللافته: أيقونة فولدر + اسم الجروب + عدد الملفات، بحواف مدورة."""

    def __init__(self, master, name, count_text, pal, w=148, h=52,
                 on_click=None, on_menu=None, **kw):
        import tkinter.font as _tkf
        self._gname = name
        self._count = count_text
        self._pal = pal or {}
        self._click = on_click
        self._menu = on_menu
        self._hover = False
        self._sel = False
        self._cw = w
        self._ch = h
        try:
            self._fb = _tkf.Font(family="Segoe UI", size=12, weight="bold")
            self._fs = _tkf.Font(family="Segoe UI", size=10)
        except Exception:
            self._fb = self._fs = None
        tk.Canvas.__init__(self, master, width=w, height=h, highlightthickness=0,
                           bd=0, bg=self._pal.get("BG", "#222222"), cursor="hand2", **kw)
        self.bind("<Enter>", self._enter, add="+")
        self.bind("<Leave>", self._leave, add="+")
        if self._click is not None:
            self.bind("<Button-1>", lambda e: self._click(
            self._gname, bool(int(getattr(e, "state", 0) or 0) & 0x0004)), add="+")
        if self._menu is not None:
            self.bind("<Button-3>", lambda e: self._menu(self._gname, e), add="+")
        self.draw()

    def set_selected(self, on):
        """علامة إن الجروب ده متختار (Ctrl+كليك بيختار أكتر من جروب)."""
        on = bool(on)
        if on != self._sel:
            self._sel = on
            self.draw()

    def _enter(self, e=None):
        self._hover = True
        self.draw()

    def _leave(self, e=None):
        self._hover = False
        self.draw()

    def _round(self, x1, y1, x2, y2, r, **kw):
        pts = (x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
               x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1)
        return self.create_polygon(pts, smooth=True, **kw)

    def draw(self):
        P = self._pal
        self.delete("all")
        w, h = self._cw, self._ch
        if self._sel:
            bg, fg, edge = P.get("SEL", "#3f6cb4"), P.get("SELFG", "#ffffff"), P.get("SEL", "#3f6cb4")
        elif self._hover:
            bg, fg, edge = P.get("ACTIVE", "#464b54"), P.get("FG", "#eeeeee"), P.get("SEL", "#3f6cb4")
        else:
            bg, fg, edge = P.get("TILE", "#373b42"), P.get("FG", "#eeeeee"), P.get("TILEBORDER", "#5a606b")
        self._round(1, 1, w - 1, h - 1, 9, fill=bg, outline=edge)
        x, y, s = 12, 13, 17
        self.create_rectangle(x, y + 3, x + s, y + s - 2, outline=fg)
        self.create_rectangle(x, y + 1, x + int(s * 0.45), y + 3, outline=fg, fill=fg)
        self.create_text(w - 12, 18, text=self._gname, anchor="e", fill=fg, font=self._fb)
        self.create_text(w - 12, 37, text=self._count, anchor="e",
                         fill=P.get("FG2", "#a3a9b2"), font=self._fs)


def _printer_lock(name):
    with _PW_LOCK:
        return _PRN_LOCKS.setdefault(name, threading.Lock())
_PW_BY_FILE, _PW_KNOWN = {}, []


def _pw_key(path):
    return os.path.normcase(os.path.abspath(path))


def open_doc(path, password=None):
    """يفتح الملف ويفك حمايته.
    - قراءة فقط / ممنوع الطباعة أو النسخ (كلمة سر المالك بس): بيتفتح عادي ونطبعه طبيعي.
    - كلمة سر فتح: بتتجرب الكلمة المحفوظة للملف، وبعدين أي كلمة اتدخلت قبل كده لملفات تانية."""
    doc = fitz.open(path)
    if doc.needs_pass:
        with _PW_LOCK:
            cands = [password, _PW_BY_FILE.get(_pw_key(path))] + list(_PW_KNOWN)
        tried, ok = set(), None
        for pw in cands:
            if pw is None or pw in tried:
                continue
            tried.add(pw)
            try:
                good = doc.authenticate(pw)
            except Exception:
                good = 0
            if good:
                ok = pw
                break
        if ok is None:
            doc.close()
            raise PasswordNeeded(path)
        with _PW_LOCK:
            _PW_BY_FILE[_pw_key(path)] = ok
            if ok and ok not in _PW_KNOWN:
                _PW_KNOWN.append(ok)
    return doc


IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif"}
A4_PT = (595.28, 841.89)


def natural_key(path):
    """ترتيب زي ملفات ويندوز: 1 ثم 2 ثم 10 (مش 1 ثم 10 ثم 2)."""
    name = os.path.basename(path).casefold()
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", name)]


def _image_pages(path):
    """صفحات الصورة كـ RGB (الصور متعددة الإطارات TIFF/GIF بتطلع صفحة لكل إطار)، مع تصحيح اتجاه الموبايل."""
    from PIL import ImageSequence, ImageOps
    with Image.open(path) as im:
        n = getattr(im, "n_frames", 1) or 1
        frames = [f.copy() for f in ImageSequence.Iterator(im)] if n > 1 else [im.copy()]
    for fr in frames:
        try:
            fr = ImageOps.exif_transpose(fr)
        except Exception:
            pass
        if fr.mode in ("RGBA", "LA") or (fr.mode == "P" and "transparency" in fr.info):
            fr = fr.convert("RGBA")
            bg = Image.new("RGB", fr.size, "white")      # الشفاف يبقى أبيض مش أسود
            bg.paste(fr, mask=fr.split()[-1])
            fr = bg
        else:
            fr = fr.convert("RGB")
        yield fr


def merge_to_pdf(paths, dest, office_pdf=None, fit_a4=False, progress=None, stop=None):
    """يدمج (PDF / صور / Word / Excel / PowerPoint) في PDF واحد بنفس ترتيب القايمة. يرجّع عدد الصفحات."""
    if fitz is None:
        raise RuntimeError("PyMuPDF is required to merge files")
    out = fitz.open()
    try:
        total = len(paths)
        for i, path in enumerate(paths):
            if stop is not None and stop.is_set():
                raise RuntimeError("Merge cancelled")
            name, ext = os.path.basename(path), os.path.splitext(path)[1].lower()
            if progress:
                progress(i, total, name)
            if ext in OFFICE:
                if office_pdf is None:
                    raise RuntimeError("%s: Word / Excel / PowerPoint files need pywin32 + Microsoft Office" % name)
                path, ext = office_pdf(path), ".pdf"
            if ext in IMAGE_EXTS:
                for fr in _image_pages(path):
                    w, h = fr.size
                    buf = io.BytesIO()
                    fr.save(buf, "JPEG", quality=92)
                    if fit_a4:       # صفحة A4 والصورة جواها بهامش
                        pw, ph = A4_PT if h >= w else (A4_PT[1], A4_PT[0])
                        rect = fitz.Rect(18, 18, pw - 18, ph - 18)
                    else:            # الصفحة بنفس شكل الصورة (أنسب لخيار تحسين الجودة: قص + تعديل الميل)
                        k = A4_PT[1] / float(max(w, h))
                        pw, ph = w * k, h * k
                        rect = fitz.Rect(0, 0, pw, ph)
                    page = out.new_page(width=pw, height=ph)
                    page.insert_image(rect, stream=buf.getvalue(), keep_proportion=True)
            else:
                try:
                    src = open_doc(path)
                except PasswordNeeded:
                    raise ValueError("%s is password-protected: enter its password in the main Files list first" % name)
                try:
                    if not src.is_pdf:
                        src2 = fitz.open("pdf", src.convert_to_pdf())
                        src.close()
                        src = src2
                    out.insert_pdf(src)
                finally:
                    src.close()
        if out.page_count == 0:
            raise ValueError("Nothing to merge")
        pages = out.page_count
        out.save(dest, garbage=3, deflate=True)
        if progress:
            progress(total, total, "")
        return pages
    finally:
        out.close()


class ReportModel:
    """حالة التقرير الحي (من غير واجهة): صف لكل ماكينة، بتتحدث من أحداث الطباعة."""
    ACTIVE = ("waiting", "printing")

    def __init__(self, clock=time.time):
        self.clock = clock
        self.rows = collections.OrderedDict()
        self.t0 = self.t_end = None
        self.files_total = 0
        self.announced = False

    def reset(self, printers):
        self.rows = collections.OrderedDict()
        for p in printers:
            self.rows[p] = dict(state="waiting", file="", file_i=0, files=0, finished=0, fails=0, busy=False,
                                copy=0, copies=0, page="", done=0, total=0, sheets=0, t0=None, t1=None, err="",
                                sent_done=0, sent_total=0, src="send", phys_ok=False, phys_frac=0.0, phys_sheets=0,
                                phys_files=0, note="", last_note="")
        self.t0, self.t_end, self.files_total, self.announced = self.clock(), None, 0, False

    def apply(self, kind, printer, d=None):
        """يطبّق حدث ويرجّع قايمة أحداث للإشعارات: ("machine_done", p) / ("machine_failed", p) / ("all_done",)."""
        d = d or {}
        ev = []
        if kind == "plan":
            self.files_total = int(d.get("files", 0) or 0)
            return ev
        if kind == "recover":                     # المكنة وقفت: شاشة النقل بتظهر من برّه
            return ev + [("recover", printer, d.get("jobs") or [])]
        r = self.rows.get(printer)
        if r is None:
            return ev
        now = self.clock()
        if kind == "queue":
            r["files"] = int(d.get("files", 0) or 0)
        elif kind == "start":
            r.update(state="printing", busy=True, sent_done=0, sent_total=0)
            if not r["phys_ok"]:
                r.update(file=d.get("file", ""), file_i=int(d.get("index", 0) or 0),
                         copy=0, copies=0, page="", done=0, total=0)
            if r["t0"] is None:
                r["t0"] = now
        elif kind == "prog":
            r.update(state="printing", busy=True, sent_done=d.get("done", 0), sent_total=d.get("total", 0))
            if not r["phys_ok"]:      # قبل ما نعرف الأرقام الفعلية من طابور الطابعة: نعرض اللي اتبعت
                r.update(copy=d.get("copy", 0), copies=d.get("copies", 0), page=d.get("page", ""),
                         done=d.get("done", 0), total=d.get("total", 0))
            if r["t0"] is None:
                r["t0"] = now
        elif kind == "phys":
            r["note"] = d.get("note", "") or ""
            if r["note"] and r["note"] != r["last_note"]:
                ev.append(("machine_problem", printer, r["note"]))
            r["last_note"] = r["note"]
            if d.get("numbers"):
                r["src"] = d.get("src", "")
                r.update(state="printing", phys_ok=True, file=d["file"], file_i=d["file_i"], copy=d["copy"],
                         copies=d["copies"], page=d["page"], done=d["done"], total=d["total"],
                         phys_frac=d.get("frac", 0.0),
                         phys_sheets=d.get("printed_sheets", d.get("printed_all", 0)),
                         phys_files=d.get("files_done", 0))
                if r["t0"] is None:
                    r["t0"] = now
        elif kind == "note":                      # ملاحظة على صف المكنة من غير إشعار
            r["note"] = d.get("note", "") or ""
        elif kind == "ok":
            r["finished"] += 1
            r["sheets"] += r["sent_total"] or 0
            r["busy"] = False
            if not r["phys_ok"]:
                r.update(done=r["sent_total"], total=r["sent_total"], copy=r["copies"])
        elif kind == "cut":                       # الطباعة اتوقفت في نص الملف
            r["busy"] = False
        elif kind == "fail":
            r["fails"] += 1
            r["err"] = str(d.get("err", ""))
            r.update(busy=False, sent_done=0, sent_total=0)
            if not r["phys_ok"]:
                r.update(copy=0, copies=0, page="", done=0, total=0)
        elif kind == "end":
            r["t1"], r["busy"] = now, False
            if d.get("stopped") and r["phys_ok"] and r["phys_files"] < r["finished"]:
                r["finished"] = min(r["finished"], r["phys_files"])      # الطباعة اتوقفت قبل ما الماكينة تخلص
            if r["files"] == 0 and r["finished"] == 0 and r["fails"] == 0:
                r["state"] = "stopped" if d.get("stopped") else "idle"
            elif d.get("stopped") and r["finished"] + r["fails"] < r["files"]:
                r["state"] = "stopped"
            elif r["fails"] and not r["finished"]:
                r["state"] = "failed"
            elif r["fails"]:
                r["state"] = "partial"
            else:
                r["state"] = "done"
            r["note"] = ""
            if r["state"] in ("done", "partial"):
                ev.append(("machine_done", printer))
            elif r["state"] == "failed":
                ev.append(("machine_failed", printer))
        return ev + self._check_all_done()

    def drop(self, printer):
        """يشيل صف الماكينة من الجدول خالص."""
        self.rows.pop(printer, None)

    def finalize(self, stopped=False):
        """آخر التشغيل: أي صف لسه مستني يتقفل."""
        now = self.clock()
        for r in self.rows.values():
            if r["state"] in self.ACTIVE:
                r.update(state="stopped" if stopped else "idle", t1=now, busy=False)
        return self._check_all_done()

    def _check_all_done(self):
        if self.announced or not self.rows:
            return []
        if any(r["state"] in self.ACTIVE for r in self.rows.values()):
            return []
        self.t_end, self.announced = self.clock(), True
        return [("all_done",)]

    def active(self):
        return any(r["state"] in self.ACTIVE for r in self.rows.values())

    def row_frac(self, r):
        if r["state"] in ("done", "partial"):
            return 1.0
        if r["phys_ok"] and r["state"] == "printing":
            return max(0.0, min(0.99, r["phys_frac"]))
        files = r["files"] or (1 if r["state"] == "printing" else 0)
        if not files:
            return 0.0
        part = (r["sent_done"] / float(r["sent_total"])) if (r["busy"] and r["sent_total"]) else 0.0
        return max(0.0, min(1.0, (r["finished"] + r["fails"] + part) / files))

    def summary(self):
        rows = list(self.rows.values())
        files = sum(r["files"] for r in rows) or self.files_total
        weight = sum(r["files"] for r in rows)
        frac = (sum(self.row_frac(r) * r["files"] for r in rows) / weight) if weight else 0.0
        elapsed = ((self.t_end or self.clock()) - self.t0) if self.t0 else 0.0
        eta = elapsed * (1 - frac) / frac if (0.03 < frac < 1 and not self.announced) else None
        return dict(machines=len(rows), machines_done=sum(1 for r in rows if r["state"] not in self.ACTIVE),
                    files=files,
                    files_done=sum((r["phys_files"] if r["phys_ok"] and r["state"] == "printing" else r["finished"])
                                   + r["fails"] for r in rows),
                    fails=sum(r["fails"] for r in rows),
                    sheets=sum(max(r["sheets"], r["phys_sheets"]) if r["phys_ok"] else
                               r["sheets"] + (r["sent_done"] if r["busy"] else 0) for r in rows),
                    frac=frac, elapsed=elapsed, eta=eta)

    # ---- نصوص الخلايا
    STATUS = dict(waiting="Waiting", printing="Printing", done="Finished", failed="Failed",
                  stopped="Stopped", idle="No files")

    def status_text(self, r):
        if r["state"] == "printing" and r["note"]:
            return "! " + r["note"]
        if r["state"] == "partial":
            return "Finished (%d failed)" % r["fails"]
        return self.STATUS.get(r["state"], r["state"])

    @staticmethod
    def file_text(r):
        if not r["file"]:
            return "-"
        return r["file"] + ("   (%d/%d)" % (r["file_i"], r["files"]) if r["files"] > 1 else "")

    @staticmethod
    def copy_text(r):
        return "%d / %d" % (r["copy"], r["copies"]) if r["copies"] else "-"

    @staticmethod
    def sent_text(r):
        """اللي البرنامج بعته للمكنة."""
        if r["sent_total"]:
            return "%d / %d" % (r["sent_done"], r["sent_total"])
        if r["total"]:
            return "%d / %d" % (r["done"], r["total"])
        return "-"

    @staticmethod
    def printed_text(r):
        """اللي المكنة طبعته فعلًا. لو عدّادها مش متاح: تقدير من اللي اتبعت (بعلامة ≈)."""
        if not r["total"]:
            return "-"
        if r["phys_ok"] or r["state"] in ("done", "partial"):
            return "%d / %d" % (r["done"], r["total"])
        if r["state"] == "printing":
            return "\u2248 %d / %d" % (r["sent_done"], r["total"])
        return "-"

    def time_text(self, r):
        if r["t0"] is None:
            return "-"
        return fmt_dur((r["t1"] or self.clock()) - r["t0"])


class Runner:
    """يوزع الشغل على الطابعات: ثابت / ذكي (حسب السرعة) / مع نقل تلقائي لو طابعة وقفت."""

    def __init__(self, S, items, printers, cur, stop, emit, dm_store, print_fn=None, count_pages=None,
                 copies_by_path=None, mode_for=None, printed_mode=None, price_mode=None,
                 orig_by_path=None, tracker=None, recover_enabled=None):
        self.S, self.items, self.printers, self.cur = S, items, printers, cur
        self.stop, self.emit, self.dm_store = stop, emit, dm_store
        self._mode_for = mode_for              # دالة App اللي بتحدد نوع الطباعة لكل ملف
        self.printed_mode, self.price_mode = printed_mode, price_mode
        self.print_fn = print_fn or print_job
        self.count_pages = count_pages or self._count_pages
        self.lock = threading.Lock()
        self.ctxs = []                     # حالة كل مكنة: الخطط، المراقب، والأوامر اللي اتبعتت
        self.st = {"pending": 0, "alive": len(printers), "ok": 0, "fail": 0}
        self.rescue, self.shared = queue.Queue(), queue.Queue()
        self.done_by = {}
        self.copies_by_path = dict(copies_by_path or {})
        self.orig_by_path = dict(orig_by_path or {})   # مسار الطباعة (PDF مؤقت) -> مسار الملف اللي هو شايفه
        self.tracker = tracker                     # جدول الشغل المعلّق: شاشة نقل الأوامر بتقرا منه
        self.recover_enabled = recover_enabled     # الزرار شغّال؟ (دالة بترجّع True/False من غير Tk)
        try:
            _sig = inspect.signature(self.print_fn).parameters
            self.takes_progress = "progress" in _sig
            self.takes_orig = "orig_path" in _sig      # بيقبل مسار الملف الأصلي؟
            self.takes_emit = "emit" in _sig            # بيقبل مين يكتب سطر اللوج؟
        except (TypeError, ValueError):
            self.takes_progress = False
            self.takes_orig = False
            self.takes_emit = False

    def _orig(self, path):
        """مسار الملف الأصلي: الملف المتحدّل بيتطبع من PDF مؤقت باسم تاني،
        وكل حاجة بتتسجل باسم الملف اللي هو شايفه في القايمة."""
        try:
            return self.orig_by_path.get(path) or path
        except Exception:
            return path

    @staticmethod
    def _count_pages(path):
        d = open_doc(path)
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

    def job(self, path, name, pages=None):
        try:
            cp = int(self.copies_by_path.get(path) or 0)
        except Exception:
            cp = 0
        return {"path": path, "name": name, "pages": pages, "tries": 0, "copies": cp}

    def build(self):
        S, printers = self.S, self.printers
        n = len(printers)
        own = {p: [] for p in printers}
        if S["split"] == "all":      # كل طابعة تطبع نسخة كاملة من كل الملفات
            for p in printers:
                own[p] = [self.job(path, name) for path, name in self.items]
            self.st["pending"] = sum(len(v) for v in own.values())
            return own
        split_pages = S["split"] == "pages" and n > 1
        if split_pages and S["handling"] == "booklet":
            self.emit("Note: a booklet can't be split by pages, so files are distributed whole.")
            split_pages = False
        if split_pages:
            per = S["multi_n"] if S["handling"] == "multi" else 1
            unit = max(1, per) * (2 if S["duplex"] else 1)
            for path, name in self.items:
                if str((S.get("kind_map") or {}).get(path) or "") == "booklet":
                    k = min(range(n), key=lambda j: len(own[printers[j]]))   # البوكلت كله على مكنة واحدة
                    own[printers[k]].append(self.job(path, name))
                    self.emit("Note: a booklet can't be split by pages, so %s goes whole." % name)
                    continue
                try:
                    pages = select_pages(S, self.count_pages(path), self.cur)
                except Exception as e:
                    self.emit("FAIL %s: %s" % (name, e))
                    continue
                if not pages:
                    self.emit("FAIL %s: no pages selected" % name)
                    continue
                groups = [pages[i:i + unit] for i in range(0, len(pages), unit)]
                # التقسيم دايمًا بالتساوي على عدد المكن، مهما كانت الاختيارات:
                # 300 ورقة على 3 مكن = 1-100 / 101-200 / 201-300. مفيش تقسيم لحتت صغيرة.
                parts = chunk_list(groups, n)
                for k, part in enumerate(parts):
                    pg = [p for g in part for p in g]
                    if pg:
                        own[printers[k]].append(self.job(path, name, pg))
        else:
            jobs = [self.job(p, nm) for p, nm in self.items]
            if n > 1 and S["dist_mode"] == "chunk":
                # قطع متصلة بنفس ترتيب القايمة، متوازنة بعدد الصفحات. مفيش طابور مشترك (حتى مع Smart):
                # كل مكنة بتاخد حصتها من الأول، فمفيش حاجة بتستنى جوه البرنامج والأكوام مترتبة.
                wts = []
                for j in jobs:
                    try:
                        wts.append(len(j["pages"]) if j.get("pages") else
                                   len(select_pages(S, self.count_pages(j["path"]), self.cur)))
                    except Exception:
                        wts.append(1)
                for j, k in zip(jobs, split_balanced(wts, n)):
                    own[printers[k]].append(j)
            else:
                own = distribute(jobs, printers, S["dist_mode"])
        self.st["pending"] = sum(len(v) for v in own.values()) + self.shared.qsize()
        return own

    def run(self):
        """الإرسال بس: كل ملف بيتسلّم لطابور ويندوز، والمكنة ما تستناش حد يخلص طباعة."""
        try:
            # دفعة جديدة والمكن مشغولة بدفعة قبلها (لسه بتبعت): الدفعة الجديدة تتوزع على المكن الفاضية بس.
            # لو كل المكن مشغولة: نسيبها على الكل وهتستنى دورها.
            _free = [p for p in self.printers if not _printer_lock(p).locked()]
            if _free and len(_free) < len(self.printers):
                _busy = [p for p in self.printers if p not in _free]
                self.printers = _free
                self.st["alive"] = len(_free)
                self.emit("NOTE: الدفعة الجديدة اتوزعت على المكن الفاضية بس (%s). المشغولة بدفعة قبلها: %s"
                          % (", ".join(_free), ", ".join(_busy)))
        except Exception:
            pass
        own = self.build()
        self.emit(("rep", "plan", None, {"files": self.st["pending"]}))
        if self.st["pending"] == 0:
            return self.st
        self.ctxs = []
        threads = []
        for p in self.printers:
            ctx = dict(printer=p, plans=[], sent_all=threading.Event(), watcher=None, sent=[],
                       solo=(_prn_active_add(p) == 1))
            self.ctxs.append(ctx)
            threads.append(threading.Thread(target=self.worker, args=(p, own[p], ctx), daemon=True,
                                            name="print:%s" % p))
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        return self.st

    def finish(self):
        """بعد ما الأوراق كلها اتبعتت: نستنى المكنة تخلص طباعة فعلًا ونعلّم كل ملف في اللوج.
        بيتنادى بعد ما قفل المكنة بيتفكّ، عشان أمر تاني يبقى اتبعت على طول."""
        if not self.ctxs:
            return self.st
        threads = [threading.Thread(target=self._finish_one, args=(ctx,), daemon=True,
                                    name="wait:%s" % ctx["printer"]) for ctx in self.ctxs]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        self.emit("Summary: %d printed, %d failed" % (self.st["ok"], self.st["fail"]))
        return self.st

    def _finish_one(self, ctx):
        """مكنة واحدة: لكل أمر اتبعت، نستنى دوره في الطابور يخلص وبعدها نكتب OK ونعلّم الملف."""
        printer = ctx["printer"]
        try:
            for label, jid, info in ctx["sent"]:
                if jid is not None and not self.stop.is_set():
                    try:
                        wait_job(printer, jid, self.stop, False)
                    except Exception:
                        pass
                with self.lock:
                    self.st["ok"] += 1
                    self.st["pending"] -= 1
                self.done_by[printer] = self.done_by.get(printer, 0) + 1
                self.emit("OK   %s -> %s%s" % (label, printer, (" (" + info + ")") if info else ""))
                self.emit(("rep", "cut" if self.stop.is_set() else "ok", printer, {"file": label}))
                self.emit(("tile", printer, "%d done" % self.done_by[printer]))
        finally:
            if ctx["watcher"] is not None:
                ctx["watcher"].join()
            _prn_active_done(printer)
            self.emit(("rep", "end", printer, {"done": self.done_by.get(printer, 0),
                                               "stopped": self.stop.is_set()}))

    def _fail(self, n=1):
        with self.lock:
            self.st["fail"] += n
            self.st["pending"] -= n

    def worker(self, printer, own, ctx):
        # القفل على المكنة دي لوحدها: دفعة تانية بتبعت لمكنة تانية ما تستناش،
        # والترتيب على نفس المكنة بيفضل زي ما هو (اللي ياخد القفل الأول يبعت الأول).
        lk = _printer_lock(printer)
        lk.acquire()
        try:
            self._work(printer, own, ctx)
        finally:
            lk.release()
            ctx["sent_all"].set()                   # مفيش أوامر جديدة جاية على المكنة دي

    def _watch(self, printer, plans, sent_all, n_files, solo=True):
        """يراقب طابور الطابعة: كام ورقة اتطبعت فعلًا، ونحن في أنهي نسخة وصفحة، وفي مشكلة (ورق/أوفلاين)؟
        كل اللي هنا من win32print وSNMP بس: مفيش أي PowerShell في الطريق ده."""
        t0 = time.time()
        first_seen = {}
        seen = set()
        host, c0 = None, None
        try:                              # عنوان المكنة وعدّادها: مرة واحدة في أول الشغل وبعد كده محفوظين
            host = printer_host(printer) if solo else None
            if host:
                c0 = SNMP_BASE.get(printer)
                if c0 is None:
                    c0 = snmp_shared([host]).get(host)
                    if c0 is not None:
                        SNMP_BASE[printer] = c0
        except Exception:
            host, c0 = None, None
        idle_since = None                 # آخر مرة كان فيه شغل في الطابور
        last_count, stable_since = None, None
        logged_src = None                 # مصدر أرقام التقرير الحي: بنقوله مرة واحدة في اللوج
        last_off_check = 0.0              # آخر مرة سألنا المكنة: إنت شغالة ولا أوفلاين؟
        while not self.stop.is_set():
            with slow_op(self.emit, "watch %s" % printer):
                try:
                    jobs = enum_jobs(printer)
                except Exception:
                    return                 # مش قادرين نقرا الطابور: نكتفي بحالة الإرسال
                now = time.time()
                nq = len(jobs)             # فيه شغل في الطابور دلوقتي؟
                if nq:
                    idle_since = None
                elif idle_since is None:
                    idle_since = now
                snap = list(plans)
                done_all = total_all = files_done = left = 0
                pages_all = 0              # الصفحات اللي خرجت من كل الأوامر (الورق بيتحوّل لصفحات)
                pages_by_jid = {}
                note, cur = "", None
                info_by_jid = {}           # لكل أمر: لسه في الطابور؟ كام صفحة طلعت منه؟ قبله شغل؟
                head_jid = None            # أول أمر لسه ما خلصش: هو اللي ممكن يكون بيطبع دلوقتي
                for pl in snap:
                    j = jobs.get(pl["jid"])
                    if j is not None:
                        seen.add(pl["jid"])
                    if j is not None and not (j["Status"] & DONE_JOB):
                        p = max(0, min(int(j.get("PagesPrinted", 0) or 0), pl["total"]))
                        pp = max(0, min(int(j.get("PagesPrinted", 0) or 0),
                                        int(pl.get("pages") or pl["total"])))
                        pages_by_jid[pl["jid"]] = pp
                        left += 1
                        first_seen.setdefault(pl["jid"], now)
                        if cur is None:
                            # درايفر مابيحدّثش عدد الصفحات المطبوعة (فضل صفر وقت طويل): نرجع لأرقام الإرسال
                            cur = (pl, p, p == 0 and now - first_seen[pl["jid"]] > 25)
                        note = note or job_note(j["Status"])
                        info_by_jid[pl["jid"]] = dict(in_queue=True, pages_printed=p, completed=False,
                                                      ahead=head_jid is not None)
                    elif nq > 0 or (pl["jid"] not in seen and now - t0 < 10):
                        # يا إما الطابعة مشغولة بشغل تاني، يا إما الشغل لسه ماوصلش للطابور
                        left += 1
                        p = 0
                        pages_by_jid[pl["jid"]] = 0
                        info_by_jid[pl["jid"]] = dict(in_queue=True, pages_printed=0, completed=False,
                                                      ahead=head_jid is not None)
                    else:
                        p = pl["total"]
                        pages_by_jid[pl["jid"]] = int(pl.get("pages") or pl["total"])
                        files_done += 1
                        info_by_jid[pl["jid"]] = dict(in_queue=False, pages_printed=pl["total"], completed=True)
                    if pl["jid"] in info_by_jid and not info_by_jid[pl["jid"]]["completed"] and head_jid is None:
                        head_jid = pl["jid"]
                    done_all += p
                    total_all += pl["total"]
                    pages_all += pages_by_jid.get(pl["jid"], p)
                d = dict(left=left, note=note, numbers=False, src="send")
                # البلات بيتكلم ورق، والعدّاد/الدرايفر بيتكلموا صفحات: بنحوّل في مكان واحد
                _pages_all = sum(int(pl.get("pages") or pl["total"]) for pl in snap) or 0
                _sheets_all = sum(int(pl["total"] or 0) for pl in snap) or 0
                _ratio = (_pages_all / float(_sheets_all)) if _sheets_all else 1.0
                p_all, src_name = None, ""
                if snap and host and c0 is not None:      # عدّاد المكنة: طلب مشترك كل ٣ ثواني على الأكثر
                    c = snmp_shared([host]).get(host)
                    if c is not None and c >= c0:
                        p_all, src_name = c - c0, "printer"
                counter_map = None        # كام ورقة من كل أمر خرجت من المكنة (من عدّادها)
                if p_all is not None:
                    idx, base = 0, 0
                    while idx < len(snap) - 1 and p_all - base >= int(snap[idx].get("pages") or snap[idx]["total"]):
                        base += int(snap[idx].get("pages") or snap[idx]["total"])
                        idx += 1
                    pl = snap[idx]
                    pl_pages0 = int(pl.get("pages") or pl["total"])
                    p_pages = max(0, min(p_all - base, pl_pages0))          # صفحات الأمر الحالي
                    p = max(0, min(int(round(p_pages / _ratio)) if _ratio else p_pages, pl["total"]))
                    counter_map = {}
                    for k, plx in enumerate(snap):
                        counter_map[plx["jid"]] = (plx["total"] if k < idx else (p if k == idx else 0))
                    pl_pages = int(pl.get("pages") or pl["total"])
                    i = max(0, min(p, pl["total"] - 1))
                    est_pages = _pages_all + max(0, n_files - len(snap)) * (
                        _pages_all / float(len(snap)) if snap else 0)
                    d.update(numbers=True, src=src_name, file=pl["file"], file_i=pl["file_i"],
                             copies=pl["copies"],
                             copy=copy_position(i, pl["n_sheets"], pl["copies"], pl["together"])[0],
                             page=pl["labels"][i] if i < len(pl["labels"]) else "", done=p_pages,
                             total=pl_pages, frac=(p_all / est_pages) if est_pages else 0.0,
                             printed_all=p_all, printed_sheets=int(round(p_all / _ratio)) if _ratio else p_all,
                             files_done=idx)
                elif cur is not None and not cur[2]:          # مفيش عدّاد: أرقام الدرايفر
                    pl, p = cur[0], cur[1]
                    pp = pages_by_jid.get(pl["jid"], p)          # الصفحات الحقيقية للأمر الحالي
                    pl_pages = int(pl.get("pages") or pl["total"])
                    i = max(0, min(p, pl["total"] - 1))
                    est_pages = _pages_all + max(0, n_files - len(snap)) * (
                        _pages_all / float(len(snap)) if snap else 0)
                    d.update(numbers=True, file=pl["file"], file_i=pl["file_i"], copies=pl["copies"],
                             copy=copy_position(i, pl["n_sheets"], pl["copies"], pl["together"])[0],
                             page=pl["labels"][i] if i < len(pl["labels"]) else "", done=pp,
                             total=pl_pages, frac=(pages_all / est_pages) if est_pages else 0.0,
                             printed_all=pages_all,
                             printed_sheets=int(round(pages_all / _ratio)) if _ratio else pages_all,
                             files_done=files_done, src="driver")
                if self.tracker is not None and info_by_jid:
                    # الشغل اللي خلص بيتشال، والباقي بيتحدد: ما بدأش / بدأ يطبع / مش معروف
                    driver_reliable = not (cur is not None and cur[2])
                    for pl in snap:
                        info = info_by_jid.get(pl["jid"])
                        if info is None or info.get("completed"):
                            continue
                        info["driver_reliable"] = driver_reliable
                        info["counter_pages"] = (counter_map or {}).get(pl["jid"]) if counter_map else None
                    self.tracker.update(printer, info_by_jid)
                    if (self.recover_enabled is None or self.recover_enabled()) and now - last_off_check >= OFFLINE_POLL_SEC:
                        last_off_check = now
                        off = printer_offline(printer)
                        if not off and note:
                            off = True      # الطابور نفسه بيقول إن فيه مشكلة (أوفلاين/ورق/عطل)
                        if self.tracker.offline_alert(printer, off):
                            self.emit(("rep", "recover", printer, {"jobs": self.tracker.pending(printer)}))
                if not logged_src:
                    logged_src = d.get("src") or "send"
                    try:
                        _what = {"printer": "printer counter (SNMP) on %s" % (host or "?"),
                                 "driver": "driver job pages (spooler)",
                                 "send": ("sent numbers only - no printer IP/counter" if not host
                                          else "sent numbers only - counter unreadable")}.get(logged_src, logged_src)
                        self.emit("Live numbers for %s: %s" % (printer, _what))
                    except Exception:
                        pass
                self.emit(("rep", "phys", printer, d))
            # خلص بجد بس لما الطابور يفضل فاضي شوية والعدّاد يبقى واقف
            if p_all is not None:
                if last_count is not None and p_all != last_count:
                    stable_since = None
                elif stable_since is None:
                    stable_since = now
                last_count = p_all
            counter_done = (stable_since is not None and now - stable_since >= 5)
            queue_done = (idle_since is not None and now - idle_since >= 5)
            if solo and _prn_active_count(printer) > 1:
                # دفعة تانية على نفس المكنة: العدّاد واحد للاتنين، فمينفعش نحسب منه
                # ورق مين. نرجع لأرقام الدرايفر لكل أمر، زي الدفعة التانية بالظبط،
                # وبنقولها في اللوج عشان الرقم ما يتغيّرش من غير ما يبان.
                solo = False
                host, c0 = None, None
                p_all, src_name = None, ""
                self.emit("Live numbers for %s: driver job pages (another order is on the "
                          "same printer, so the counter can't say whose pages they are)" % printer)
            if (sent_all.is_set() and left == 0 and queue_done
                    and (p_all is None or counter_done)):
                return
            if now - t0 > 1800:            # ساعة ونص كفاية، مفيش شغل بياخد أكتر من كده
                return
            time.sleep(1.0)

    def _work(self, printer, own, ctx):
        S, st = self.S, self.st
        items = collections.deque(own)
        n_files = len(items)
        rep = lambda kind, **kw: self.emit(("rep", kind, printer, kw))
        rep("queue", files=n_files)
        # الانتظار جوه الطباعة للـ failover بس (لازم يعرف الأمر وقف قبل ما ينقله).
        # في الحالة العادية الاستنى بيحصل بعد الإرسال كله، عشان الأمر اللي بعده يتبعت على طول.
        wait = bool(S["failover"])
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
        try:                              # نقرا عدّاد المكنة قبل ما نبدأ، عشان الفرق يبقى صح
            _h = printer_host(printer) if ctx.get("solo", True) else None
            if _h:
                _v = snmp_shared([_h]).get(_h)
                if _v is not None:
                    SNMP_BASE[printer] = _v
        except Exception:
            pass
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
            S_job = S
            try:
                _c = int(job.get("copies") or 0)
            except Exception:
                _c = 0
            if _c > 0:
                S_job = dict(S)
                S_job["copies"] = _c
            try:            # السعر بيتحسب على نوع الطباعة اللي اتبعت بيه الملف
                if self._mode_for is not None:
                    _orig = self._orig(job["path"])          # الملف اللي هو شايفه، مش الـ PDF المؤقت
                    _m = self._mode_for(_orig, S_job)
                    if self.printed_mode is not None:
                        self.printed_mode[_orig] = _m
                    if self.price_mode is not None:
                        self.price_mode[_orig] = _m
            except Exception:
                pass
            tile("printing...")
            rep("start", file=label, index=done + 1)
            def on_prog(d, idx=done + 1):
                pl = d.pop("plan", None)
                if pl is not None:                 # خطة الملف: نبدأ نراقب الطابور
                    pl["file"], pl["file_i"] = d.get("file", ""), idx
                    ctx["plans"].append(pl)
                    if self.tracker is not None:
                        try:       # كل أمر بيتبعت بيتسجل: مين الملف، أنهي صفحات، وبأنهي إعدادات
                            self.tracker.add(printer, pl.get("jid"), job["path"], label,
                                             pages=job["pages"], copies=pl.get("copies") or 1,
                                             settings=S_job, orig=self._orig(job["path"]),
                                             index=idx, total=pl.get("total") or 0)
                        except Exception:
                            pass
                    if ctx["watcher"] is None and S.get("watch_spool", True) and HAS_WIN:
                        ctx["watcher"] = threading.Thread(
                            target=self._watch, args=(printer, ctx["plans"], ctx["sent_all"], n_files,
                                                      ctx.get("solo", True)), daemon=True)
                        ctx["watcher"].start()
                    return
                rep("prog", **d)
            kw = {"progress": on_prog} if self.takes_progress else {}
            if getattr(self, "takes_emit", False):
                kw["emit"] = self.emit            # أسطر البطء من جوه الطباعة
            if getattr(self, "takes_orig", False):
                kw["orig_path"] = self._orig(job["path"])   # اختياراته بتتقرا باسم الملف الأصلي
            try:
                with slow_op(self.emit, "print %s" % label):
                    info = self.print_fn(printer, job["path"], S_job, self.dm_store, self.cur,
                                         pages=job["pages"], wait=wait, stop=self.stop,
                                         check=S["failover"], **kw)
                done += 1
                _jid = None
                try:                      # آخر أمر اتبعت للملف ده: هو اللي بنستنى دوره
                    if ctx["plans"]:
                        _jid = ctx["plans"][-1].get("jid")
                except Exception:
                    _jid = None
                ctx["sent"].append((label, _jid, info))
            except PrinterError as e:
                self.emit("PRINTER PROBLEM (%s): %s" % (printer, e))
                if not S["failover"]:
                    rep("fail", file=label, err=str(e))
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
                rep("fail", file=label, err=str(e))
                self._fail()
                self.emit("FAIL %s -> %s: %s" % (label, printer, e))
        if not done:
            tile("idle")


CHOICES = {
    "subset": list(SUBSETS), "orient": list(ORIENTS), "what": list(WHATS), "multi_order": list(ORDERS),
    "booklet_sub": list(BOOKS), "dpi": list(DPIS), "range": ["view", "page", "all", "pages"],
    "handling": ["scale", "tile", "multi", "booklet"], "scale_mode": ["none", "fit", "reduce", "custom"],
    "flip": ["long", "short"], "bind": ["Left", "Right"], "split": ["files", "pages", "all"], "dist_mode": ["rr", "chunk"],
    "multi_n": ["2", "4", "6", "9", "16"],
}


def resource_path(name):
    """مسار ملف مرفق مع البرنامج (يشتغل من الكود ومن الـ exe المجمّع)."""
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, name)


_BUILTIN_SIZES = {
    "A3  (297 x 420 mm)": (297, 420), "A4  (210 x 297 mm)": (210, 297), "A5  (148 x 210 mm)": (148, 210),
    "A6  (105 x 148 mm)": (105, 148), "B5  (176 x 250 mm)": (176, 250), "Letter  (216 x 279 mm)": (215.9, 279.4),
    "Legal  (216 x 356 mm)": (215.9, 355.6),
}


def _sizes_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "BatchPrinter", "page_sizes.json")


def _load_custom_sizes():
    try:
        with open(_sizes_path(), encoding="utf-8") as f:
            d = json.load(f)
        return {str(k): (float(v[0]), float(v[1])) for k, v in d.items()}
    except Exception:
        return {}


def _save_custom_sizes(d):
    try:
        os.makedirs(os.path.dirname(_sizes_path()), exist_ok=True)
        with open(_sizes_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception:
        pass


def resize_pdf(src_path, dest, wh_mm):
    """كل صفحة تتحط في صفحة جديدة بالمقاس المطلوب، والمحتوى يتمطّط على المقاس بالظبط:
    العرض والطول كل واحد لوحده (من غير نسبة محفوظة)، فمافيش هامش أبيض حوالين المحتوى،
    ومافيش قص: أي حاجة كانت على حرف الصفحة الأصلية تفضل على حرف الصفحة الجديدة."""
    ext = os.path.splitext(src_path)[1].lower()
    if ext in (".png", ".jpg", ".jpeg"):
        im = fitz.open(src_path)
        src = fitz.open("pdf", im.convert_to_pdf())
        im.close()
    else:
        src = open_doc(src_path)
    out = fitz.open()
    try:
        # لو كل الصفحات أصلاً بالمقاس المطلوب: الناتج يبقى زي الأصل بالظبط (مافيش أي إعادة رسم)
        _tol = 1.7                       # ١٫٧ بوينت ≈ ٠٫٦ مم، نفس سماحية باقي البرنامج
        _same = src.page_count > 0
        for i in range(src.page_count):
            r = src[i].rect
            w, h = wh_mm[0] * 72 / 25.4, wh_mm[1] * 72 / 25.4
            if r.width > r.height:
                w, h = h, w
            if abs(float(r.width) - w) > _tol or abs(float(r.height) - h) > _tol:
                _same = False
                break
        if _same:
            if ext in (".pdf",) or getattr(src, "is_pdf", False):
                shutil.copyfile(src_path, dest)      # نسخة طبق الأصل (نفس البايتات)
                return
            out.insert_pdf(src)
            out.save(dest, garbage=3, deflate=True)
            return
        for i in range(src.page_count):
            r = src[i].rect
            w, h = wh_mm[0] * 72 / 25.4, wh_mm[1] * 72 / 25.4
            if r.width > r.height:
                w, h = h, w
            np_ = out.new_page(width=w, height=h)
            # keep_proportion=False: مطّ الصفحة على المقاس بالظبط (X و Y لوحدهم)، صفر هامش
            np_.show_pdf_page(np_.rect, src, i, keep_proportion=False)
        out.save(dest, garbage=3, deflate=True)
    finally:
        out.close()
        src.close()


def pdf_first_size_mm(path):
    """مقاس أول صفحة في الملف بالمليمتر، أو None لو مقدرناش نقراه."""
    try:
        d = open_doc(path)
    except Exception:
        return None
    try:
        if d.page_count < 1:
            return None
        r = d[0].rect
        w = float(r.width) * 25.4 / 72.0
        h = float(r.height) * 25.4 / 72.0
        return (w, h) if w > 0 and h > 0 else None
    except Exception:
        return None
    finally:
        try:
            d.close()
        except Exception:
            pass


def pdf_pages_match_mm(path, target):
    """كل صفحات الملف بالمقاس المطلوب؟ (بالميللي، والفرق المسموح ٠٫٦ مم، والعرض/الطول مسموحين)."""
    try:
        d = open_doc(path)
    except Exception:
        return False
    try:
        tw = float(target[0]) * 72.0 / 25.4
        th = float(target[1]) * 72.0 / 25.4
        tol = 1.7                       # ١٫٧ بوينت ≈ ٠٫٦ مم
        for i in range(d.page_count):
            r = d[i].rect
            w, h = float(r.width), float(r.height)
            same = (abs(w - tw) <= tol and abs(h - th) <= tol)
            turn = (abs(w - th) <= tol and abs(h - tw) <= tol)
            if not (same or turn):
                return False
        return True
    except Exception:
        return False
    finally:
        try:
            d.close()
        except Exception:
            pass


def replace_pdf_size(src_path, wh_mm):
    """يحط مقاس صفحات الملف جوه الملف الأصلي نفسه (استبدال، من غير نسخة).
    بنكتب في ملف مؤقت في نفس الفولدر، وبعد ما يخلص بنستبدل الأصلي في خطوة واحدة،
    فأي فشل في النص ما بيسيبش ملف أصلي مقطوع."""
    src_path = os.path.abspath(src_path)
    folder = os.path.dirname(src_path) or "."
    fd, tmp = tempfile.mkstemp(prefix=".bp_size_", suffix=".pdf", dir=folder)
    os.close(fd)
    try:
        resize_pdf(src_path, tmp, wh_mm)
        os.replace(tmp, src_path)
    except Exception:
        try:
            os.remove(tmp)
        except Exception:
            pass
        raise


def add_space_pdf(src_path, dest, pts, which="all"):
    """يزوّد مساحة بيضا حوالين الصفحات (الورقة بتكبر، والمحتوى زي ما هو). which: all / odd / even (برقم الصفحة)."""
    ext = os.path.splitext(src_path)[1].lower()
    if ext in (".png", ".jpg", ".jpeg"):
        im = fitz.open(src_path)
        src = fitz.open("pdf", im.convert_to_pdf())
        im.close()
    else:
        src = open_doc(src_path)
    out = fitz.open()
    try:
        for i in range(src.page_count):
            n = i + 1
            hit = which == "all" or (which == "odd" and n % 2 == 1) or (which == "even" and n % 2 == 0)
            if not hit:
                out.insert_pdf(src, from_page=i, to_page=i)
                continue
            r = src[i].rect
            L, R, T, B = pts["left"], pts["right"], pts["top"], pts["bottom"]
            np_ = out.new_page(width=r.width + L + R, height=r.height + T + B)
            np_.show_pdf_page(fitz.Rect(L, T, L + r.width, T + r.height), src, i)
        out.save(dest, garbage=3, deflate=True)
    finally:
        out.close()
        src.close()


SETTINGS_VER = 2          # إصدار شكل ملف الإعدادات: بيترفع لما الشكل يتغير
_KIND_FAIL_MAX = 20       # أقصى عدد أسطر فشل تعرف في اللوج في الجلسة الواحدة
_KIND_FAIL = {"n": 0, "lock": threading.Lock()}


def log_kind_fail(where, path, detail=""):
    """فشل التعرف على نوع ملف: سطر واحد في اللوج باسم الملف والسبب، وبحد أقصى في الجلسة."""
    try:
        with _KIND_FAIL["lock"]:
            if _KIND_FAIL["n"] >= _KIND_FAIL_MAX:
                return
            _KIND_FAIL["n"] += 1
        log_error("kind %s: %s" % (where, os.path.basename(str(path or ""))), detail)
    except Exception:
        pass


def settings_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "BatchPrinter", "settings.json")


SMART_LAYOUT_RECOVERY = "smart_layout_recovery_230"
SMART_LAYOUT_KEYS = frozenset(("handling", "multi_n", "multi_order", "orient"))


def _settings_atomic_bytes(path, data):
    """Write a complete file alongside its destination before replacing it."""
    fd, tmp = tempfile.mkstemp(prefix=".smart-layout-", dir=os.path.dirname(path))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        try:
            os.unlink(tmp)
        except FileNotFoundError:
            pass


def _recover_smart_layout(path, original, settings):
    """One-time, approved layout unlock. Keep the prior settings file for rollback."""
    if settings.get(SMART_LAYOUT_RECOVERY) is True:
        return settings
    manual = settings.get("manual_keys", [])
    if not isinstance(manual, list) or any(not isinstance(k, str) for k in manual):
        log_error("settings", "Smart layout recovery skipped: invalid manual_keys")
        return settings
    cleared = sorted(set(manual) & SMART_LAYOUT_KEYS)
    updated = dict(settings, **{SMART_LAYOUT_RECOVERY: True})
    if cleared:
        updated["manual_keys"] = [k for k in manual if k not in SMART_LAYOUT_KEYS]
    try:
        if cleared:
            backup = path + ".before-smart-layout-v230.bak"
            if not os.path.exists(backup):
                _settings_atomic_bytes(backup, original)
            else:
                with open(backup, "rb") as f:
                    if f.read() != original:
                        raise ValueError("previous Smart layout backup exists and differs")
        data = json.dumps(updated, ensure_ascii=False, indent=1).encode("utf-8")
        _settings_atomic_bytes(path, data)
    except Exception:
        log_error("settings", "Smart layout recovery not applied: " + traceback.format_exc())
        return settings
    if cleared:
        log_error("settings", "Smart layout returned to Smart for: " + ", ".join(cleared))
    return updated


def load_settings():
    """يقرا الإعدادات. لو الملف الأساسي باظ (قفل في نص الحفظ مثلًا) بيرجع للنسخة الاحتياطية
    بدل ما يرجّع إعدادات فاضية ويمسح اختياراته ونوع كل ملف.
    ولو الملف بإصدار قديم، بياخد نسخة احتياطية باسم فيه الإصدار قبل أي ترقية."""
    main = settings_path()
    got, used_bak = {}, False
    for p in (main, main + ".bak"):
        try:
            with open(p, "rb") as f:
                raw = f.read()
            d = json.loads(raw.decode("utf-8"))
        except Exception as e:
            if p == main:
                log_error("settings", "cannot read %s: %r" % (p, e))
            continue
        if isinstance(d, dict) and d:
            got, used_bak = d, (p != main)
            break
    if not got:
        return {SMART_LAYOUT_RECOVERY: True}   # fresh settings: no legacy flags to unlock
    if used_bak:
        log_error("settings", "main settings unreadable - using the backup")
    try:
        ver = int(got.get("ver") or 0)
    except Exception:
        ver = 0
    if ver < SETTINGS_VER:
        try:
            if os.path.exists(main) and os.path.getsize(main) > 2:
                shutil.copyfile(main, main + ".v%d.bak" % ver)
            log_error("settings", "upgrading settings v%d -> v%d (backup kept)"
                      % (ver, SETTINGS_VER))
        except Exception:
            pass
    return _recover_smart_layout(main, raw, got)


def save_settings(d):
    """حفظ آمن: الملف بيتكتب في ملف مؤقت وبيتفلش على الديسك، وبعدين بيتنقل مكانه مرة واحدة.
    لو البرنامج اتقفل أو وقع في نص الحفظ، ملف الإعدادات القديم يفضل سليم زي ما هو.
    وبيتكتب معاه رقم إصدار الشكل، عشان أي ترقية بعد كده تبقى معروفة."""
    try:
        p = settings_path()
        os.makedirs(os.path.dirname(p), exist_ok=True)
        try:
            d = dict(d)
            d["ver"] = SETTINGS_VER
        except Exception:
            pass
        tmp = p + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
            try:
                f.flush()
                os.fsync(f.fileno())
            except Exception:
                pass
        try:                     # نسخة احتياطية من الملف الشغال قبل ما نستبدله
            if os.path.exists(p) and os.path.getsize(p) > 2:
                shutil.copyfile(p, p + ".bak")
        except Exception:
            pass
        os.replace(tmp, p)       # استبدال ذرّي: الملف ما يتقطعش أبدًا
    except Exception:
        pass


_SAVE_STATE = {"pending": None, "busy": False, "lock": threading.Lock(), "io": threading.Lock()}


def save_settings_async(d):
    """يحفظ الإعدادات في خيط خلفي (الواجهة ما تستناش الديسك). لو جه حفظ تاني قبل ما الأول يخلص، آخر حالة بس هي اللي تتكتب."""
    st = _SAVE_STATE
    with st["lock"]:
        st["pending"] = d
        if st["busy"]:
            return
        st["busy"] = True

    def work():
        while True:
            with st["lock"]:
                data, st["pending"] = st["pending"], None
                if data is None:
                    st["busy"] = False
                    return
            try:
                with st["io"]:
                    save_settings(data)
            except Exception:
                pass
    threading.Thread(target=work, daemon=True, name="settings-save").start()


def save_settings_flush(d):
    """حفظ فوري ومتزامن (عند قفل البرنامج): يستنى أي كتابة شغالة ويكتب آخر حالة."""
    st = _SAVE_STATE
    with st["lock"]:
        st["pending"] = None
    with st["io"]:
        save_settings(d)


def _truthy(v):
    """قيمة محفوظة (بوليان/رقم/نص) تتحول True/False زي ما المستخدم قصد."""
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    return str(v or "").strip().lower() in ("1", "true", "yes", "on", "bw", "b&w", "b/w", "black",
                                            "black & white", "black&white", "mono")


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


# ---------- تنظيف الجهاز
def fmt_bytes(n):
    try:
        n = float(n)
    except Exception:
        return "-"
    if n < 1024:
        return "%d B" % int(n)
    for u in ("KB", "MB", "GB"):
        n /= 1024.0
        if n < 1024 or u == "GB":
            return "%.1f %s" % (n, u)
    return "-"


def size_of(paths):
    tot = 0
    for p in paths:
        try:
            if os.path.isdir(p):
                for root, _d, fs in os.walk(p):
                    for fn in fs:
                        try:
                            tot += os.path.getsize(os.path.join(root, fn))
                        except Exception:
                            pass
            else:
                tot += os.path.getsize(p)
        except Exception:
            pass
    return tot


def children_of(d, skip=()):
    """كل اللي جوه فولدر: ملفات ومجلدات، بأي عمر."""
    out = []
    try:
        for n in os.listdir(d):
            if any(n.lower().startswith(s) for s in skip):
                continue
            out.append(os.path.join(d, n))
    except Exception:
        pass
    return out


def bprint_dirs(exclude=None):
    """مجلدات التحويل المؤقتة اللي البرنامج بيعملها في Temp."""
    out = []
    try:
        base = tempfile.gettempdir()
        for n in os.listdir(base):
            p = os.path.join(base, n)
            if n.lower().startswith("bprint_") and os.path.isdir(p) and p != exclude:
                out.append(p)
    except Exception:
        pass
    return out


def old_files(folder, days, skip=()):
    """ملفات أقدم من كام يوم في فولدر واحد (من غير الفولدرات الفرعية)."""
    out, cut = [], time.time() - days * 86400
    try:
        for n in os.listdir(folder):
            if any(n.lower().startswith(s) for s in skip):
                continue
            p = os.path.join(folder, n)
            try:
                if os.path.isfile(p) and os.path.getmtime(p) < cut:
                    out.append(p)
            except Exception:
                pass
    except Exception:
        pass
    return out


def win_dir(*parts):
    return os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), *parts)


def sys_root():
    return os.environ.get("SystemDrive", "C:") + "\\"


def proc_running(names):
    """فيه برنامج شغال دلوقتي من الأسماء دي؟"""
    try:
        p = subprocess.run(["tasklist", "/FO", "CSV", "/NH"], capture_output=True, timeout=30,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        txt = (p.stdout or b"").decode("mbcs", "ignore").lower()
        return any(n.lower() in txt for n in names)
    except Exception:
        return False


def drive_roots():
    out = []
    for l in "CDEFGH":
        d = l + ":\\"
        if os.path.isdir(d):
            out.append(d)
    return out


def photoshop_temp():
    """ملفات السكراتش والتيمب اللي الفوتوشوب بيسيبها في روت الأقراص."""
    out = []
    for d in drive_roots():
        try:
            for n in os.listdir(d):
                ln = n.lower()
                if ln.startswith("photoshop temp") or ln.startswith("~pst"):
                    p = os.path.join(d, n)
                    if os.path.isfile(p):
                        out.append(p)
        except Exception:
            pass
    return out


def adobe_dirs():
    """كاش الفوتوشوب والبريدج والـ AutoRecover."""
    out = []
    adobe = os.path.join(os.environ.get("APPDATA") or "", "Adobe")
    try:
        for n in os.listdir(adobe):
            p = os.path.join(adobe, n)
            if not os.path.isdir(p):
                continue
            ln = n.lower()
            if ln.startswith("cameraraw") or ln.startswith("camera raw") or ln.startswith("bridge"):
                for sub in ("Cache", "Cache2"):
                    c = os.path.join(p, sub)
                    if os.path.isdir(c):
                        out.append(c)
            if ln.startswith("adobe photoshop"):
                for sub in ("AutoRecover", "Camera Raw", "Cache"):
                    c = os.path.join(p, sub)
                    if os.path.isdir(c):
                        out.append(c)
    except Exception:
        pass
    return out


def browser_dirs():
    """كاش المتصفحات بس، مش البروفايل ولا الباسوردات."""
    out = []
    local = os.environ.get("LOCALAPPDATA") or ""
    roam = os.environ.get("APPDATA") or ""
    for p in (os.path.join(local, "Google", "Chrome", "User Data"),
              os.path.join(local, "Microsoft", "Edge", "User Data"),
              os.path.join(local, "BraveSoftware", "Brave-Browser", "User Data")):
        if not os.path.isdir(p):
            continue
        for prof in ("Default", "Profile 1", "Profile 2", "Profile 3"):
            for sub in ("Cache", "Code Cache", "GPUCache"):
                d = os.path.join(p, prof, sub)
                if os.path.isdir(d):
                    out.append(d)
    c = os.path.join(local, "Microsoft", "Windows", "INetCache")
    if os.path.isdir(c):
        out.append(c)
    ff = os.path.join(roam, "Mozilla", "Firefox", "Profiles")
    if os.path.isdir(ff):
        try:
            for pr in os.listdir(ff):
                c2 = os.path.join(ff, pr, "cache2")
                if os.path.isdir(c2):
                    out.append(c2)
        except Exception:
            pass
    return out


def spool_files():
    """ملفات الشغل المعلّق في الطابعة."""
    out = []
    d = win_dir("System32", "spool", "PRINTERS")
    try:
        for n in os.listdir(d):
            p = os.path.join(d, n)
            if os.path.isfile(p):
                out.append(p)
    except Exception:
        pass
    return out


def remove_paths(paths):
    ok = bad = 0
    for p in paths:
        try:
            if os.path.isdir(p):
                shutil.rmtree(p, ignore_errors=False)
            else:
                os.remove(p)
            ok += 1
        except Exception:
            bad += 1
    return ok, bad


def is_admin():
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _svc(action, name="spooler"):
    try:
        p = subprocess.run([win_dir("System32", "sc.exe"), action, name],
                           capture_output=True, timeout=60,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return p.returncode == 0
    except Exception:
        return False


def _ps(cmd, timeout=300):
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                       capture_output=True, timeout=timeout,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return True
    except Exception:
        return False


def spool_clean():
    """يوقف خدمة الطباعة، يمسح المعلّق، يشغّلها تاني (وبيحاول يشغّلها كذا مرة)."""
    files = spool_files()
    if not files:
        return 0, "مفيش شغل معلّق في الطابعة"
    if not _svc("stop"):
        return 0, "مش قادر يوقف خدمة الطباعة (محتاج صلاحيات مدير)"
    time.sleep(1.2)
    ok, bad = remove_paths(files)
    started = False
    for _try in range(4):
        if _svc("start"):
            started = True
            break
        time.sleep(1.5)
    if not started:
        return ok, ("%d ملف اتمسح، %d فشل، بس خدمة الطباعة مش رجعت شغّالة. "
                    "الطابعة مش هتطبع كده. لازم تعمل ريستارت للجهاز، "
                    "أو تشغّلها بإيدك من services.msc (خدمة Print Spooler)."
                    % (ok, bad))
    return ok, "%d ملف اتمسح، %d فشل" % (ok, bad)


def run_elevated(action, logp="", timeout=600):
    """يفتح نسخة من البرنامج بصلاحيات مدير، يستنى لما تقفل، وبعدها نكمّل."""
    try:
        import ctypes
        from ctypes import wintypes
        script = os.path.abspath(sys.argv[0])
        if getattr(sys, "frozen", False):
            exe, params = script, '--cleanup %s "%s"' % (action, logp)
        else:
            exe, params = sys.executable, '"%s" --cleanup %s "%s"' % (script, action, logp)

        class SEI(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("fMask", ctypes.c_ulong),
                        ("hwnd", wintypes.HWND), ("lpVerb", wintypes.LPCWSTR),
                        ("lpFile", wintypes.LPCWSTR), ("lpParameters", wintypes.LPCWSTR),
                        ("lpDirectory", wintypes.LPCWSTR), ("nShow", ctypes.c_int),
                        ("hInstApp", wintypes.HINSTANCE), ("lpIDList", ctypes.c_void_p),
                        ("lpClass", wintypes.LPCWSTR), ("hkeyClass", wintypes.HKEY),
                        ("dwHotKey", wintypes.DWORD), ("hIcon", wintypes.HANDLE),
                        ("hProcess", wintypes.HANDLE)]

        sei = SEI()
        sei.cbSize = ctypes.sizeof(SEI)
        sei.fMask = 0x00000040
        sei.lpVerb = "runas"
        sei.lpFile = exe
        sei.lpParameters = params
        sei.nShow = 1
        if not ctypes.windll.shell32.ShellExecuteExW(ctypes.byref(sei)):
            return False
        h = sei.hProcess
        if h:
            ctypes.windll.kernel32.WaitForSingleObject(h, int(timeout * 1000))
            ctypes.windll.kernel32.CloseHandle(h)
        return True
    except Exception:
        return False


def cleanup_elevated(args):
    """بيتشغّل من النسخة اللي طلبت صلاحيات مدير، وبيكتب اللوج في ملف."""
    action = args[0] if args else ""
    logp = args[1] if len(args) > 1 else ""
    lines = []

    def say(s):
        lines.append(s)
        try:
            if logp:
                with io.open(logp, "a", encoding="utf-8") as f:
                    f.write(s + "\n")
        except Exception:
            pass

    def run(label, fn):
        say(label)
        try:
            for line in fn():
                say("   " + line)
        except Exception as e:
            say("   فشل: %s" % e)

    if action == "admin":
        def s_wtemp():
            ok, bad = remove_paths(children_of(win_dir("Temp")))
            return ["%d ملف اتمسح%s" % (ok, "" if not bad else "، %d فشل" % bad)]

        def s_prefetch():
            ok, bad = remove_paths(children_of(win_dir("Prefetch")))
            return ["%d ملف اتمسح%s" % (ok, "" if not bad else "، %d فشل" % bad)]

        def s_wer():
            base = os.path.join(os.environ.get("ProgramData", sys_root() + "ProgramData"),
                                "Microsoft", "Windows", "WER")
            out = []
            for sub in ("ReportQueue", "ReportArchive", "Temp"):
                d = os.path.join(base, sub)
                if os.path.isdir(d):
                    ok, bad = remove_paths(children_of(d))
                    out.append("%s: %d اتمسح%s" % (sub, ok, "" if not bad else "، %d فشل" % bad))
            return out or ["مفيش تقارير أعطال"]

        def s_dumps():
            fs = []
            d = win_dir("Minidump")
            if os.path.isdir(d):
                fs += [os.path.join(d, n) for n in os.listdir(d)]
            m = win_dir("MEMORY.DMP")
            if os.path.isfile(m):
                fs.append(m)
            if not fs:
                return ["مفيش dumps"]
            sz = size_of(fs)
            ok, bad = remove_paths(fs)
            return ["%d ملف اتمسح (%s)" % (ok, fmt_bytes(sz))]

        def s_cbs():
            ok, bad = remove_paths(children_of(win_dir("Logs", "CBS")))
            return ["%d لوج اتمسح%s" % (ok, "" if not bad else "، %d مقفول" % bad)]

        def s_wu():
            _svc("stop", "wuauserv")
            time.sleep(1.0)
            ok, bad = remove_paths(children_of(win_dir("SoftwareDistribution", "Download")))
            _svc("start", "wuauserv")
            return ["%d حاجة اتمسحت%s" % (ok, "" if not bad else "، %d فشل" % bad)]

        def s_do():
            return ["اتمسح" if _ps("Delete-DeliveryOptimizationCache -Force -ErrorAction SilentlyContinue")
                    else "فشل"]

        def s_bin():
            return ["اتمسحت" if _ps("Clear-RecycleBin -Force -ErrorAction SilentlyContinue")
                    else "فشل"]

        def s_wold():
            d = os.path.join(sys_root(), "Windows.old")
            if not os.path.isdir(d):
                return ["مفيش Windows.old"]
            sz = size_of([d])
            shutil.rmtree(d, ignore_errors=True)
            if os.path.isdir(d):
                return ["فيه %s بس مش اتمسح كله" % fmt_bytes(sz)]
            return ["اتمسح (%s)" % fmt_bytes(sz)]

        def s_spool():
            return [spool_clean()[1]]

        run("1) Temp بتاع ويندوز ...", s_wtemp)
        run("2) Prefetch ...", s_prefetch)
        run("3) تقارير الأعطال ...", s_wer)
        run("4) ملفات الـ dump ...", s_dumps)
        run("5) لوجات CBS ...", s_cbs)
        run("6) تحديثات ويندوز القديمة ...", s_wu)
        run("7) كاش Delivery Optimization ...", s_do)
        run("8) سلة المحذوفات ...", s_bin)
        run("9) Windows.old ...", s_wold)
        run("10) طابور الطباعة (الشغل المستني) ...", s_spool)

    if not logp:
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showinfo("Cleanup  (تنظيف)", "\n".join(lines) or "خلص")
            root.destroy()
        except Exception:
            print("\n".join(lines))


# ---------- سجل الطباعة: كل دفعة بتتسجل بالسعر بتاعها
def history_path():
    return os.path.join(os.path.dirname(settings_path()), "print_history.json")


def load_history():
    try:
        with open(history_path(), encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, list) else []
    except Exception:
        return []


def save_history(rows):
    try:
        p = history_path()
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            json.dump(rows[-6000:], f, ensure_ascii=False)
    except Exception:
        pass


def add_history(rows):
    """rows = [{ts, name, pages, price, printers}] — بترجع السجل كله بعد الإضافة."""
    if not rows:
        return load_history()
    hist = load_history()
    hist.extend(rows)
    save_history(hist)
    return hist


def hist_stamp(ts):
    try:
        t = time.localtime(ts)
        return time.strftime("%Y-%m-%d", t), time.strftime("%H:%M", t), time.strftime("%Y-%m-%d %H:%M", t)
    except Exception:
        return "", "", ""


def format_plan(S, own, printers, count_of, notes=()):
    """نص خطة التوزيع: كل طابعة هتاخد إيه وكام صفحة."""
    split = S["split"] == "pages" and len(printers) > 1 and S["handling"] != "booklet"
    if S["split"] == "all":
        lines = ["Every printer prints a FULL copy of every file     Copies per printer: %d" % S["copies"]]
    else:
        lines = ["Split by: %s     Order: %s     Copies: %d" % (
            "pages of each file" if split else "files",
            "equal chunks" if S["dist_mode"] == "chunk" else "round-robin", S["copies"])]
    lines += list(notes)
    _tc = S.get("tray_cfg") or {}
    if S.get("tray_on") and tray_cfg_ok(_tc):
        lines.append("أول ورقة من: %s     باقي الملف من: %s" % (
            _tc.get("first_name") or _tc.get("first"), _tc.get("rest_name") or _tc.get("rest")))
    lines.append("")
    grand = 0
    for p in printers:
        jobs, tot, unk, sub = own.get(p, []), 0, False, []
        for j in jobs:
            c = count_of(j)
            if c is None:
                unk = True
            else:
                tot += c
            sub.append("    %s%s%s" % (j["name"], Runner.pages_label(j["pages"]),
                                       "" if c is None else "   (%d page%s)" % (c, "" if c == 1 else "s")))
        grand += tot
        lines.append("%s   -   %d file%s, %d%s page%s" % (
            p, len(jobs), "" if len(jobs) == 1 else "s", tot, "+" if unk else "", "" if tot == 1 else "s"))
        lines += sub[:80]
        if len(sub) > 80:
            lines.append("    ... and %d more" % (len(sub) - 80))
        lines.append("")
    lines.append("Total: %d pages%s" % (grand, "" if S["copies"] == 1 else "  x %d copies" % S["copies"]))
    if S["split"] == "all":
        lines.append("(%d printer%s, each prints %d cop%s of the whole file)" % (
            len(printers), "" if len(printers) == 1 else "s", S["copies"], "y" if S["copies"] == 1 else "ies"))
    return "\n".join(lines)

# ====================================================================
#  الواجهة
# ====================================================================
def _mix(c1, c2, k):
    """لون في النص بين لونين: k=0 يرجّع c1، وk=1 يرجّع c2."""
    try:
        a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
        b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
        return "#%02x%02x%02x" % tuple(int(round(a[i] + (b[i] - a[i]) * k)) for i in range(3))
    except Exception:
        return c1


def sb_colors(P):
    """ألوان شريط تمرير قايمة الملفات: (الإبهام، الإطار، لون الهوفر) من ألوان الثيم نفسه.

    الثيم الأبيض بيرجّع الألوان اللي اتاختارت بالعين: #b0a894 على #e2dfd6، إطار #9d9583،
    وهوافر #9d9583. وأي ثيم تاني بيطلع بنفس النسبة بين لون المسار ولون النص التاني،
    مع ضمان إن الإبهام باين عن المسار في الفاتح والغامق — فمفيش ثيم يطلع فيه شريط مش باين.
    """
    t = P.get("TROUGH") or "#e2dfd6"
    f = P.get("FG2") or "#625e55"
    if (t, f) == ("#e2dfd6", "#625e55"):
        return "#b0a894", "#9d9583", "#9d9583"

    def luma(c):
        return 0.299 * int(c[1:3], 16) + 0.587 * int(c[3:5], 16) + 0.114 * int(c[5:7], 16)

    k = 0.45
    thumb = _mix(t, f, k)
    for k in (0.45, 0.55, 0.65, 0.75):
        thumb = _mix(t, f, k)
        if abs(luma(thumb) - luma(t)) >= 18:      # الإبهام ما يبقاش زي المسار
            break
    edge = _mix(t, f, min(0.95, k + 0.15))
    return thumb, edge, edge


if tk is not None:
    BaseTk = TkinterDnD.Tk if HAS_DND else tk.Tk
    THEMES = {
        # فاتح دافي (أوف-وايت)
        "White": dict(BG="#f4f2ec", FIELD="#fbfaf6", BORDER="#cdc9bd", BTN="#e8e5dd", FG="#26241f", FG2="#625e55",
                      SEL="#3d5a80", SELFG="#ffffff", CANVAS="#e3e0d7", TROUGH="#e2dfd6", ACTIVE="#ded9cd",
                      PRESSED="#cfc9bb", TILE="#fbfaf6", TILEBORDER="#c3beb0", TILESUB="#8d8778",
                      GO="#3d5a80", GOACTIVE="#4f6f9a", DARK=0),
        # رمادي محايد
        "Soft Gray": dict(BG="#eef0f3", FIELD="#f7f8fa", BORDER="#c2c7ce", BTN="#e3e6ea", FG="#1f2328", FG2="#545b65",
                          SEL="#40576f", SELFG="#ffffff", CANVAS="#dfe2e7", TROUGH="#dee1e6", ACTIVE="#d8dce1",
                          PRESSED="#c9ced5", TILE="#f7f8fa", TILEBORDER="#b7bcc4", TILESUB="#7b828c",
                          GO="#40576f", GOACTIVE="#566f8a", DARK=0),
        # ورق القراءة
        "Sepia": dict(BG="#f3ecdc", FIELD="#faf5e9", BORDER="#d2c5a8", BTN="#e9e0cc", FG="#3a3023", FG2="#6f604a",
                      SEL="#8a5a2b", SELFG="#ffffff", CANVAS="#e6dcc4", TROUGH="#e5dbc2", ACTIVE="#e0d5b9",
                      PRESSED="#d2c5a4", TILE="#faf5e9", TILEBORDER="#c4b591", TILESUB="#8b7a5c",
                      GO="#8a5a2b", GOACTIVE="#a06c38", DARK=0),
        # أخضر هادي
        "Soft Green": dict(BG="#eaf1ea", FIELD="#f5faf5", BORDER="#b9cdbb", BTN="#deeade", FG="#1c2b1f", FG2="#4b6550",
                           SEL="#2f6b45", SELFG="#ffffff", CANVAS="#dbe7dc", TROUGH="#dae6db", ACTIVE="#d4e2d5",
                           PRESSED="#c5d8c7", TILE="#f5faf5", TILEBORDER="#adc4b0", TILESUB="#6f8a74",
                           GO="#2f6b45", GOACTIVE="#3f8159", DARK=0),
        # داكن رمادي
        "Slate": dict(BG="#2c3036", FIELD="#373b42", BORDER="#4e535c", BTN="#3b3f47", FG="#dfe2e6", FG2="#a3a9b2",
                      SEL="#3f6cb4", SELFG="#ffffff", CANVAS="#212429", TROUGH="#373b42", ACTIVE="#464b54",
                      PRESSED="#535963", TILE="#373b42", TILEBORDER="#5a606b", TILESUB="#8b9098",
                      GO="#3f6cb4", GOACTIVE="#5580c8", DARK=1),
        # داكن أزرق
        "Midnight": dict(BG="#1b2333", FIELD="#232d40", BORDER="#3a4763", BTN="#28324a", FG="#d9e3f2", FG2="#93a4bf",
                         SEL="#2563eb", SELFG="#ffffff", CANVAS="#131a27", TROUGH="#232d40", ACTIVE="#2f3d5a",
                         PRESSED="#3a4a6b", TILE="#232d40", TILEBORDER="#46587a", TILESUB="#7d8ea8",
                         GO="#2563eb", GOACTIVE="#4a7df0", DARK=1),
        "Black": dict(BG="#17181a", FIELD="#232427", BORDER="#3d3e43", BTN="#2a2b2f", FG="#ececec", FG2="#9aa0a6",
                      SEL="#2f6fdb", SELFG="#ffffff", CANVAS="#0e0f10", TROUGH="#232427", ACTIVE="#34363a",
                      PRESSED="#404247", TILE="#1f2022", TILEBORDER="#4a4b50", TILESUB="#8b8d92",
                      GO="#2f6fdb", GOACTIVE="#4b86ec", DARK=1),
        # ---- ثيمات جديدة
        "Paper": dict(BG="#f7f5f0", FIELD="#ffffff", BORDER="#ddd8cc", BTN="#efebe2", FG="#1e1c18", FG2="#6b6558",
                      SEL="#b07d3a", SELFG="#ffffff", CANVAS="#e9e5da", TROUGH="#e6e1d5", ACTIVE="#e8e3d7",
                      PRESSED="#d9d2c1", TILE="#ffffff", TILEBORDER="#d5cec0", TILESUB="#8a8272",
                      GO="#b07d3a", GOACTIVE="#c4904a", DARK=0),
        "Ocean": dict(BG="#eef3f6", FIELD="#fbfdfe", BORDER="#c3d2da", BTN="#e2ecf1", FG="#14242e", FG2="#4e6673",
                      SEL="#0f6f8c", SELFG="#ffffff", CANVAS="#dfeaf0", TROUGH="#dde9ef", ACTIVE="#d8e6ee",
                      PRESSED="#c7dae4", TILE="#fbfdfe", TILEBORDER="#b7cbd6", TILESUB="#70899a",
                      GO="#0f6f8c", GOACTIVE="#1487a8", DARK=0),
        "Graphite": dict(BG="#f2f3f5", FIELD="#ffffff", BORDER="#d0d4d9", BTN="#e7eaee", FG="#14181d", FG2="#5a626d",
                         SEL="#2563eb", SELFG="#ffffff", CANVAS="#e4e7eb", TROUGH="#e3e6ea", ACTIVE="#dee2e7",
                         PRESSED="#cfd4da", TILE="#ffffff", TILEBORDER="#c6cbd2", TILESUB="#79828e",
                         GO="#2563eb", GOACTIVE="#3b7bf6", DARK=0),
        "Clay": dict(BG="#f6efea", FIELD="#fffaf7", BORDER="#dcc9bd", BTN="#efe1d7", FG="#2a1c14", FG2="#6d5647",
                     SEL="#a4552f", SELFG="#ffffff", CANVAS="#eae0d7", TROUGH="#e9dfd5", ACTIVE="#e7dbd0",
                     PRESSED="#d8c8ba", TILE="#fffaf7", TILEBORDER="#d2bfb0", TILESUB="#8c7466",
                     GO="#a4552f", GOACTIVE="#bb663a", DARK=0),
        "Forest": dict(BG="#1c2420", FIELD="#232d28", BORDER="#3a4a42", BTN="#26312b", FG="#e2ece5", FG2="#9db3a6",
                       SEL="#2f8f63", SELFG="#ffffff", CANVAS="#141a17", TROUGH="#232d28", ACTIVE="#2e3a33",
                       PRESSED="#3a4a42", TILE="#232d28", TILEBORDER="#45574d", TILESUB="#7d9086",
                       GO="#2f8f63", GOACTIVE="#3ba876", DARK=1),
        "Night": dict(BG="#1e1b2b", FIELD="#272338", BORDER="#403a5c", BTN="#2b2740", FG="#e8e4f5", FG2="#a49dc2",
                      SEL="#7c5cff", SELFG="#ffffff", CANVAS="#16131f", TROUGH="#272338", ACTIVE="#332e4b",
                      PRESSED="#403a5c", TILE="#272338", TILEBORDER="#4b4470", TILESUB="#8a83a8",
                      GO="#7c5cff", GOACTIVE="#9377ff", DARK=1),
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

    class ReportPanel(ttk.Frame):
        """الجدول الحي: صف لكل ماكينة فيه (نسخة كام / صفحة كام / ورقة كام / تقدم / وقت)."""
        COLORS = dict(waiting="#8a8f98", printing="#d98c00", done="#2f9e5f", partial="#d98c00",
                      failed="#d9534f", stopped="#8a8f98", idle="#8a8f98")
        BAR = dict(done="RepDone", partial="RepWarn", stopped="RepWarn", failed="RepErr")
        HEAD = (("", "center"), ("Printer", "w"), ("File", "w"), ("Copy", "center"), ("Sent", "center"),
                ("Printed", "center"), ("Progress", "w"), ("Status", "w"), ("Time", "e"))
        KEYS = ("dot", "name", "file", "copy", "page", "sheet", "box", "status", "time")

        def __init__(self, master, app):
            super().__init__(master)
            self.app, self.model, self.widgets, self.empty = app, ReportModel(), {}, None
            self._drop_timers, self._ran = {}, False
            self.columnconfigure(0, weight=1)
            self.rowconfigure(1, weight=1)
            top = ttk.Frame(self)
            top.grid(row=0, column=0, sticky="ew", padx=6, pady=(5, 2))
            top.columnconfigure(0, weight=1)
            self.lb_sum = ttk.Label(top, text="", font=app.f_bold)
            self.lb_sum.grid(row=0, column=0, sticky="w")
            self.bar_all = ttk.Progressbar(top, length=190, maximum=100, style="Rep.Horizontal.TProgressbar")
            self.bar_all.grid(row=0, column=1, padx=10)
            ttk.Checkbutton(top, text="Notify when a machine finishes",
                            variable=app.v["notify"]).grid(row=0, column=2)
            body = ttk.Frame(self)
            body.grid(row=1, column=0, sticky="nsew", padx=6, pady=(0, 4))
            body.rowconfigure(0, weight=1)
            body.columnconfigure(0, weight=1)
            self.cv = tk.Canvas(body, highlightthickness=0, bd=0, bg=app.pal["BG"], height=90)
            sb = ttk.Scrollbar(body, orient="vertical", command=self.cv.yview)
            self.cv.configure(yscrollcommand=sb.set)
            self.cv.grid(row=0, column=0, sticky="nsew")
            sb.grid(row=0, column=1, sticky="ns")
            self.inner = ttk.Frame(self.cv)
            self._win = self.cv.create_window((0, 0), window=self.inner, anchor="nw")
            self.inner.bind("<Configure>", lambda e: self.cv.configure(scrollregion=self.cv.bbox("all")))
            self.cv.bind("<Configure>", lambda e: self.cv.itemconfigure(self._win, width=e.width))
            for w in (self.cv, self.inner):
                w.bind("<MouseWheel>", self._wheel)
            self.inner.columnconfigure(2, weight=1)
            for c, (text, anchor) in enumerate(self.HEAD):
                ttk.Label(self.inner, text=text, font=app.f_bold, anchor=anchor).grid(
                    row=0, column=c, sticky="ew", padx=4, pady=(0, 2))
            ttk.Separator(self.inner, orient="horizontal").grid(row=1, column=0, columnspan=9, sticky="ew")
            self._show_empty()
            self._refresh_summary()

        def _wheel(self, e):
            self.cv.yview_scroll(-1 if e.delta > 0 else 1, "units")

        def _show_empty(self):
            self.empty = ttk.Label(self.inner, anchor="w", padding=(8, 0),
                                   text="Choose the printers and press OK (Print): every machine gets a live row here "
                                        "(copy / page / sheet / progress / time).")
            self.empty.grid(row=2, column=0, columnspan=9, sticky="ew", pady=10)

        def _cancel_drops(self):
            for t in self._drop_timers.values():
                try:
                    self.after_cancel(t)
                except Exception:
                    pass
            self._drop_timers = {}

        def _schedule_drops(self):
            """أي ماكينة خلصت صفها بيتشال من الجدول بعد دقيقتين."""
            for p, r in list(self.model.rows.items()):
                if r["state"] in self.model.ACTIVE or p in self._drop_timers:
                    continue
                self._drop_timers[p] = self.after(120000, lambda p=p: self._drop_row(p))

        def _drop_row(self, p):
            self._drop_timers.pop(p, None)
            w = self.widgets.pop(p, None)
            if w:
                for x in w["all"]:
                    x.destroy()
            self.model.drop(p)
            self._refresh_summary()

        def reset(self, printers):
            self._cancel_drops()
            self._ran = True
            for w in self.widgets.values():
                for x in w["all"]:
                    x.destroy()
            self.widgets = {}
            if self.empty is not None:
                self.empty.destroy()
                self.empty = None
            self.model.reset(printers)
            for i, p in enumerate(printers):
                self._make_row(i + 2, p)
            self.cv.yview_moveto(0)
            self.refresh()

        def _make_row(self, row, p):
            inner, w = self.inner, {}
            w["dot"] = ttk.Label(inner, text="●", anchor="center", width=2)
            w["name"] = ttk.Label(inner, text=short_text(self.app.aliases.get(p) or p, 24), anchor="w", width=22)
            w["file"] = ttk.Label(inner, anchor="w")
            w["copy"] = ttk.Label(inner, anchor="center", width=8)
            w["page"] = ttk.Label(inner, anchor="center", width=8)
            w["sheet"] = ttk.Label(inner, anchor="center", width=10)
            box = ttk.Frame(inner)
            w["bar"] = ttk.Progressbar(box, length=110, maximum=100, style="Rep.Horizontal.TProgressbar")
            w["pct"] = ttk.Label(box, anchor="e", width=5)
            w["bar"].pack(side="left")
            w["pct"].pack(side="left", padx=(6, 0))
            w["box"] = box
            w["status"] = ttk.Label(inner, anchor="w", width=18)
            w["time"] = ttk.Label(inner, anchor="e", width=8)
            for c, k in enumerate(self.KEYS):
                w[k].grid(row=row, column=c, sticky="ew", padx=4, pady=3)
            w["all"] = [w[k] for k in self.KEYS]
            w["style"] = "Rep"
            for x in w["all"] + [w["bar"], w["pct"]]:
                x.bind("<MouseWheel>", self._wheel)
            self.widgets[p] = w

        def _refresh_row(self, p):
            m, w, r = self.model, self.widgets.get(p), self.model.rows.get(p)
            if not w or r is None:
                return
            P = self.app.pal
            col = "#d9534f" if (r["state"] == "printing" and r["note"]) else self.COLORS.get(r["state"], "#8a8f98")
            frac = m.row_frac(r)
            w["dot"].configure(foreground=col)
            ftxt = m.file_text(r)
            if r["page"]:
                ftxt += "   " + str(r["page"])
            w["file"].configure(text=short_text(ftxt, 44))
            w["copy"].configure(text=m.copy_text(r))
            w["page"].configure(text=m.sent_text(r))
            w["sheet"].configure(text=m.printed_text(r))
            w["pct"].configure(text="%d%%" % int(round(frac * 100)))
            w["bar"].configure(value=frac * 100)
            style = self.BAR.get(r["state"], "Rep")
            if style != w["style"]:
                w["style"] = style
                w["bar"].configure(style=style + ".Horizontal.TProgressbar")
            lit = r["state"] in ("printing", "done", "partial", "failed")
            w["status"].configure(text=m.status_text(r), foreground=col if lit else P["FG2"])
            w["time"].configure(text=m.time_text(r))

        def _refresh_summary(self):
            m = self.model
            if not m.rows:
                self.lb_sum.configure(text="No machine is printing now" if self._ran else "No print job yet")
                self.bar_all.configure(value=0)
                return
            sm = m.summary()
            txt = "Machines %d / %d finished   •   Files %d / %d   •   Sheets printed %d   •   Elapsed %s" % (
                sm["machines_done"], sm["machines"], sm["files_done"], sm["files"], sm["sheets"],
                fmt_dur(sm["elapsed"]))
            if sm["fails"]:
                txt += "   •   %d failed" % sm["fails"]
            if sm["eta"] is not None:
                txt += "   •   about %s left" % fmt_dur(sm["eta"])
            srcs = sorted({r.get("src") for r in m.rows.values() if r.get("src")})
            if srcs:
                names = {"printer": "المكنة", "windows": "ويندوز", "driver": "الدرايفر", "send": "الإرسال"}
                txt += "   •   العدّاد: %s" % " / ".join(names.get(s, s) for s in srcs)
            self.lb_sum.configure(text=txt)
            self.bar_all.configure(value=sm["frac"] * 100,
                                   style=("RepDone" if (m.announced and not sm["fails"]) else "Rep") + ".Horizontal.TProgressbar")

        def refresh(self):
            for p in list(self.model.rows):
                self._refresh_row(p)
            self._refresh_summary()

        def handle(self, kind, printer, d, defer=False):
            events = self.model.apply(kind, printer, d)
            if not defer:
                self.flush([printer])
            return events

        def flush(self, names=None):
            """تحديث الجدول مرة واحدة بعد دفعة رسايل الطباعة (أرخص من صف لكل رسالة)."""
            try:
                for p in (names or ()):
                    if p in self.widgets:
                        self._refresh_row(p)
                self._refresh_summary()
                self._schedule_drops()
            except Exception:
                pass

        def finalize(self, stopped=False):
            events = self.model.finalize(stopped)
            self.refresh()
            self._schedule_drops()
            return events

        def tick(self):
            if self.model.active():
                self.refresh()

        def recolor(self):
            self.cv.configure(bg=self.app.pal["BG"])
            self.refresh()

    class RecoveryDialog(tk.Toplevel):
        """شاشة المكنة اللي وقفت: الشغل اللي اتبعت لها ولسه ما خلصش طباعة، وإيه اللي يتعمل فيه.

        اختيارين تحت بعض: «إلغاء بس» أو «نقل لمكنة تانية». القفل من X ما بيعملش حاجة:
        مفيش إلغاء ومفيش نقل، والشغل بيفضل في طابور نفس المكنة.
        """

        STATE_TEXT = {"unstarted": "لسه ما بدأش", "started": "بدأ يطبع - مراجعة يدوية",
                      "unknown": "مش معروف - مراجعة يدوية"}

        def __init__(self, app, printer, jobs, on_apply):
            super().__init__(app)
            P = app.pal
            self.app, self.printer, self.jobs, self.on_apply = app, printer, list(jobs), on_apply
            self.configure(bg=P["BG"])
            self.transient(app)
            self.resizable(False, False)
            self.title("نقل أوامر الطباعة")
            self.protocol("WM_DELETE_WINDOW", self.close)
            self.v_mode = tk.StringVar(value="cancel")
            self.v_target = tk.StringVar()
            f = ttk.Frame(self, padding=14)
            f.pack(fill="both", expand=True)
            f.columnconfigure(0, minsize=540, weight=1)
            name = app.aliases.get(printer) or printer
            tk.Label(f, text="المكنة \"%s\" واقفة من دقيقتين (أوفلاين أو فيها مشكلة)." % name, bg=P["BG"],
                     fg=P["FG"], font=app.f_bold, anchor="w", justify="left").grid(row=0, column=0, sticky="w")
            tk.Label(f, text="دي الشغل اللي اتبعت لها ولسه ما خلصش طباعة:", bg=P["BG"], fg=P["FG2"],
                     anchor="w", justify="left").grid(row=1, column=0, sticky="w", pady=(6, 4))
            self.tv = ttk.Treeview(f, columns=("file", "pages", "state"), show="headings",
                                   height=max(3, min(8, len(self.jobs))), selectmode="none")
            self.tv.heading("file", text="الملف", anchor="w")
            self.tv.heading("pages", text="الصفحات", anchor="w")
            self.tv.heading("state", text="الحالة", anchor="w")
            self.tv.column("file", width=250, anchor="w", stretch=False)
            self.tv.column("pages", width=90, anchor="w", stretch=False)
            self.tv.column("state", width=200, anchor="w", stretch=False)
            self.tv.tag_configure("review", foreground="#d98c00")
            self.tv.grid(row=2, column=0, sticky="ew")
            opts = ttk.Frame(f)
            opts.grid(row=3, column=0, sticky="w", pady=(12, 0))
            ttk.Radiobutton(opts, text="إلغاء بس", value="cancel", variable=self.v_mode,
                            command=self._sync_mode).pack(anchor="w")
            ttk.Radiobutton(opts, text="نقل لمكنة تانية", value="move", variable=self.v_mode,
                            command=self._sync_mode).pack(anchor="w", pady=(2, 0))
            row = ttk.Frame(f)
            row.grid(row=4, column=0, sticky="w", pady=(8, 0))
            ttk.Label(row, text="المكنة البديلة:").pack(side="left")
            others = [p for p in getattr(app, "printers", []) if p != printer]
            self.cb = ttk.Combobox(row, textvariable=self.v_target, values=others,
                                   state="readonly", width=30)
            self.cb.pack(side="left", padx=(8, 0))
            self.lb_sum = tk.Label(f, text="", bg=P["BG"], fg=P["FG"], anchor="w", justify="left",
                                   wraplength=520)
            self.lb_sum.grid(row=5, column=0, sticky="w", pady=(10, 0))
            tk.Label(f, text="الملف ما بيتنقلش غير لما الإلغاء على المكنة الأولى يتأكد، عشان ما يطبعش "
                             "مرتين. ولو الإلغاء ما اتأكدش، الأوامر ممكن تفضل في طابورها وتطبع لما ترجع.",
                     bg=P["BG"], fg=P["FG2"], anchor="w", justify="left",
                     wraplength=520).grid(row=6, column=0, sticky="w", pady=(6, 0))
            bf = ttk.Frame(f)
            bf.grid(row=7, column=0, sticky="e", pady=(14, 0))
            ttk.Button(bf, text="OK", command=self.ok).pack(side="left", padx=4)
            ttk.Button(bf, text="إغلاق", command=self.close).pack(side="left", padx=4)
            self.refresh(self.jobs)
            self._sync_mode()

        # ---- العرض
        def refresh(self, jobs=None):
            if jobs is not None:
                self.jobs = list(jobs)
            for iid in self.tv.get_children():
                self.tv.delete(iid)
            for j in self.jobs:
                state = j.get("state") or "unstarted"
                if j.get("needs_send"):
                    txt, tags = "اتلغى من الأولى - محتاج يتبعت", ()
                else:
                    txt = self.STATE_TEXT.get(state, state)
                    tags = () if state == "unstarted" else ("review",)
                self.tv.insert("", "end", values=(j.get("name") or os.path.basename(j.get("path") or ""),
                                                  (j.get("label") or "").strip(), txt), tags=tags)
            self._summary()

        def _summary(self):
            go, resend, rev = split_recovery(self.jobs)
            if self.v_mode.get() == "move":
                target = (self.v_target.get() or "").strip() or "المكنة البديلة"
                txt = "هيتلغى %d ملف على %s الأول، وبعد ما يتأكد الإلغاء يتبعتوا لـ %s" % (
                    len(go), self.printer, target)
                if resend:
                    txt += "   •   %d اتلغى خلاص ومستني يتبعت" % len(resend)
            else:
                txt = "هيتبعت طلب إلغاء لـ %d ملف على %s" % (len(go), self.printer)
                if resend:
                    txt += "   •   %d اتلغى خلاص ومحتاج يتنقل" % len(resend)
            if rev:
                txt += "   •   %d للمراجعة اليدوية (مش هيتعاد)" % len(rev)
            try:
                self.lb_sum.config(text=txt)
            except tk.TclError:
                pass

        def _sync_mode(self):
            try:
                self.cb.config(state="readonly" if self.v_mode.get() == "move" else "disabled")
            except tk.TclError:
                pass
            self._summary()

        # ---- الأزرار
        def close(self, *_):
            """X أو إغلاق: مفيش إلغاء ومفيش نقل، والشغل بيفضل في طابور نفس المكنة."""
            try:
                self.app.q.put("RECOVERY: closed - nothing cancelled, nothing moved")
            except Exception:
                pass
            try:
                self.app._recovery_wins.pop(self.printer, None)
            except Exception:
                pass
            try:
                self.destroy()
            except tk.TclError:
                pass

        def ok(self):
            mode = self.v_mode.get()
            target = (self.v_target.get() or "").strip()
            if mode == "move" and (not target or target == self.printer):
                messagebox.showwarning("نقل أوامر الطباعة", "اختار المكنة البديلة الأول.", parent=self)
                return
            jobs = list(self.jobs)
            try:
                self.app._recovery_wins.pop(self.printer, None)
            except Exception:
                pass
            try:
                self.destroy()
            except tk.TclError:
                pass
            self.on_apply(self.printer, mode, target, jobs)

    DRAIN_BUDGET = 0.012   # ثانية: أقصى وقت تقضيه الواجهة في قراءة رسايل الخلفية في المرة الواحدة
    DRAIN_MAX_MSGS = 400   # وأقصى عدد رسايل في المرة الواحدة

    class App(BaseTk):
        def __init__(self):
            super().__init__()
            self.title(APP_NAME)      # اسمه هو، من غير رقم نسخة (الرقم في VERSION جوه الكود)
            self._set_app_icon()
            self.cfg = load_settings()
            # اللي ظبطه بإيده في أي وقت: بيتحفظ مع الإعدادات، وهو اللي يمشي على أي حاجة أوتوماتيك
            self._manual = set(self.cfg.get("manual_keys") or ())
            self._auto = 0                 # البرنامج وهو بيكتب القيم: مش اختيار منه
            # تنبيه الورق: خيار محفوظ في الإعدادات، وبيبدأ شغله مع فتح البرنامج
            self.paper_alert = tk.BooleanVar(value=bool(self.cfg.get("paper_alert", True)))
            self._paper_wins = PaperAlerts(self)
            try:
                self._paper_wins._sound.set_logger(self._sound_log)
            except Exception:
                pass
            self._paper_mon = None
            self._paper_watch = None      # خيط حركة الماوس/الكيبورد (منفصل عن سؤال المكن)
            self._err_kinds = set()      # أنواع الأخطاء اللي اتقالت له في الجلسة دي: الإشعار مرة واحدة لكل نوع
            self._notice_win = None
            self.hidden_themes = set(t for t in (self.cfg.get("hidden_themes") or []) if t in THEMES)
            self.theme = self.cfg.get("theme") if self.cfg.get("theme") in THEMES else "White"
            if self.theme in self.hidden_themes:
                self.theme = next((t for t in THEMES if t not in self.hidden_themes), "White")
            self.size_name = "Small"      # مقاس الواجهة ثابت صغير، مفيش اختيار
            self.protocol("WM_DELETE_WINDOW", self.on_close)
            self.files, self.dm_store = [], {}
            self.q = queue.Queue()
            self.stop, self.running = None, False
            self._tracker = JobTracker()      # الشغل اللي اتبعت ولسه ما خلصش (شاشة نقل الأوامر)
            self._recovery_wins = {}          # شاشات النقل المفتوحة: مكنة -> شاشتها
            self._transfer_on = False         # زرار «نقل أوامر الطباعة» (بيتقرا من خيوط الطباعة)
            self.doc, self.sizes, self.cur, self.note, self.doc_path = None, [], 1, "", None
            self.photo, self._after = None, None
            # تكبير المعاينة بعجلة الماوس: ١ = الورقة على قد المكان، والعرض اللي كان ظاهر
            self._pv_zoom, self._pv_anchor, self._pv_shown = PV_ZOOM_MIN, None, (0, 0, 0.0, 0.0)
            self._pv_drag = None           # سحب الورقة بالإيد جوه المعاينة (وقت التكبير)
            self._sort_pending = False     # في تغيير نوع مستني الترتيب: الصف مايتحركش تحت إيده
            # لافته النوع (T/S/B) بقت مرسومة جوّه القايمة نفسها مش نافذة: حالتها في FileTable
            self.pages, self.num_cache, self.doc_path = {}, {}, None
            # كاش المعاينة: صور جاهزة + مقاسات الملفات + رسم الملف اللي جنبه في الخلفية
            self._pv_photo, self._pv_img, self._pv_meta = collections.OrderedDict(), collections.OrderedDict(), {}
            self._pv_lock = threading.Lock()
            self._pv_stamp, self._pv_src_used = None, None
            self._pv_jobs, self._pv_jobs_lock = collections.deque(), threading.Lock()
            self._pv_wake, self._pv_thread, self._pv_gen = threading.Event(), None, 0
            self._pv_view, self._pv_view_gen = None, 0      # الصفحة اللي على الشاشة: طلب واحد في الخلفية
            self._pv_rough = None                           # نسخة سريعة تسبق الرسم الحقيقي
            self._pv_key_now, self._pv_view_S = None, None  # مفتاح اللي معروض دلوقتي وإعداداته
            self._pv_last_pil = None                        # آخر صورة حقيقية: بديل فوري وقت الرسم
            self.tmpdir, self.office_pdf, self.office_state = None, {}, {}
            self.conv_lock = threading.Lock()
            self.v_group = tk.StringVar()
            self.sel = set(x for x in self.cfg.get("sel", []) if isinstance(x, str))
            g = self.cfg.get("groups")
            self.groups = {str(k): [x for x in v if isinstance(x, str)]
                           for k, v in (g.items() if isinstance(g, dict) else []) if isinstance(v, list)}
            self.prop_printer = str(self.cfg.get("prop_printer") or "")
            pi = self.cfg.get("printer_ip")
            if isinstance(pi, dict):
                for k, v in pi.items():
                    if isinstance(v, str) and v.strip():
                        PRINTER_IP[str(k)] = v.strip()
            self._copies_busy = False      # إحنا اللي بنغيّر خانة النسخ (تراجع/تحميل): مفيش توزيع
            self._copies_after = None      # مؤقت توزيع رقم النسخ بعد ما الكتابة تخلص
            fc = self.cfg.get("file_copies")
            self.file_copies = {}
            if isinstance(fc, dict):
                for k, v in fc.items():
                    try:
                        self.file_copies[str(k)] = max(1, min(999, int(v)))
                    except Exception:
                        pass
            fg = self.cfg.get("file_groups")
            self.file_groups = {str(k): [x for x in v if isinstance(x, str)]
                                for k, v in (fg.items() if isinstance(fg, dict) else {}) if isinstance(v, list)}
            self.tiles, self.printers, self._cols = {}, [], 0
            self._hover_tile = None
            self._toasts = []
            self.locked, self._pw_queue, self._pw_busy = set(), [], False
            self.sheet_price = tk.StringVar(value=str(self.cfg.get("sheet_price", "0.50")))
            # سعر البوكلت: مبلغ ثابت للكتيب كله مهما كان عدد صفحاته (٥ جنيه افتراضي، يتغيّر من نافذة السعر)
            self.booklet_price = tk.StringVar(value=str(self.cfg.get("booklet_price", DEFAULT_BOOKLET_PRICE)))
            # الإعدادات العامة المحفوظة للسلايدات (٢ ولا ٤ + الترتيب): اختيار الدفعة ما بيكتبش فيها خالص
            def _valid_slide(_d):
                return ({"n": str(_d.get("n")), "lang": str(_d.get("lang") or "ar")}
                        if isinstance(_d, dict) and str(_d.get("n")) in ("2", "4") else None)
            self._slide_last = _valid_slide(self.cfg.get("slide_last")) or _valid_slide(self.cfg.get("slide_cfg"))
            self._slide_cfg = dict(self._slide_last) if self._slide_last else None
            # اختيار ٢/٤ للدفعة الحالية بس (في الذاكرة، مش بيتحفظ): Clear أو قفل Smart بينهيه
            self._batch_cfg = None
            self._batch_asked = False       # اتسأل ٢ ولا ٤ للدفعة دي (حتى لو لغى)؟
            self._lang_cache = {}           # لغة ملفات السلايد (بتتحسب في الخلفية)
            self._asking_slide = False
            # البوكلت اليدوي (B): لكل ملف اختياره عربي/إنجليزي، وآخر اختيار هو الافتراضي للي بعده
            _bl = self.cfg.get("booklet_lang")
            self._booklet_lang = {str(k): v for k, v in _bl.items() if v in ("ar", "en")} \
                if isinstance(_bl, dict) else {}
            self._booklet_last = "en" if str(self.cfg.get("booklet_last")) == "en" else "ar"
            self._booklet_job_lang = None      # اختيار البوكلت للدفعة الحالية: بيتسأل مرة واحدة بس
            self.price_stamp = tk.BooleanVar(value=bool(self.cfg.get("price_stamp", False)))
            self.price_map = {}
            self.price_mode = {int(k) if str(k).isdigit() else k: v
                                for k, v in (self.cfg.get("price_mode") or {}).items()}
            self.kind_cache = {}
            self.kind_override = {str(k): v for k, v in (self.cfg.get("kind_override") or {}).items()
                                  if v in ("doc", "slides", "booklet")} \
                if isinstance(self.cfg.get("kind_override"), dict) else {}
            self.kind_learn = {str(k): v for k, v in (self.cfg.get("kind_learn") or {}).items()
                               if v in ("doc", "slides")} \
                if isinstance(self.cfg.get("kind_learn"), dict) else {}
            self._smart_off_by_user = False   # هو قفل Smart بإيده؟ (مانشغّلوش لوحده تاني)
            self.done_files = set(x for x in (self.cfg.get("done_files") or []) if isinstance(x, str))
            self.split_one = None             # ملف اتسحب على خانة Pages: وضع مؤقت للطباعة بس
            self.printed_mode = {int(k) if str(k).isdigit() else str(k): v
                                 for k, v in (self.cfg.get("printed_mode") or {}).items()} \
                if isinstance(self.cfg.get("printed_mode"), dict) else {}
                                            # نوع الطباعة اللي كل ملف اتبعت بيه فعلاً (لحساب السعر)
            self._price_win = None
            self.all_printers = []
            self.hidden = set(x for x in (self.cfg.get("hidden") or []) if isinstance(x, str))
            self.labels = {str(k): str(v) for k, v in (self.cfg.get("labels") or {}).items()} \
                if isinstance(self.cfg.get("labels"), dict) else {}
            self.aliases = {str(k): str(v) for k, v in (self.cfg.get("aliases") or {}).items()} \
                if isinstance(self.cfg.get("aliases"), dict) else {}
            self._renamable = {}
            self.enh_files = set(x for x in (self.cfg.get("enh_files") or []) if isinstance(x, str))
            self.cert_cfg = {}                    # تصميم الشهادة -> مكان الماركر والخط والحجم واللون
            try:
                for _k, _d in (self.cfg.get("cert_cfg") or {}).items():
                    if isinstance(_d, dict):
                        self.cert_cfg[str(_k)] = dict(rect=cert_rect_norm(_d.get("rect") or []),
                                                     font=str(_d.get("font") or ""),
                                                     size=float(_d.get("size") or 24),
                                                     color=list(cert_colour(_d.get("color"))))
            except Exception:
                self.cert_cfg = {}
            self.enh_rects = {}                   # ملف -> {رقم الصفحة: [x0,y0,x1,y1] بنسب}
            try:
                for _k, _d in (self.cfg.get("enh_rects") or {}).items():
                    if isinstance(_d, dict):
                        self.enh_rects[str(_k)] = {int(_p): [float(x) for x in _v]
                                                   for _p, _v in _d.items() if len(_v) == 4}
            except Exception:
                self.enh_rects = {}
            self.enh_cfg = _enh_cfg_load(self.cfg.get("enh_cfg"))
            self.tile = 100
            self.f_bold = tkfont.Font(weight="bold", size=9)
            self.f_small = tkfont.Font(size=8)
            self.apply_theme()
            self._make_vars()
            self.defaults = {k: var.get() for k, var in self.v.items()}
            self._build()
            self.after(400, self._restore_sashes)
            self.after(750, self._fix_v_split)
            self._setup_renaming()
            self._restore_vars()
            self._watch_manual()        # من هنا ورايح: كل تغيير بإيده بيتسجل
            self._sync_transfer_flag()
            try:
                self.v["transfer_jobs"].trace_add("write", lambda *a: self._sync_transfer_flag())
            except Exception:
                pass
            self._migrate_gap5()               # صفر قديم في الإعدادات المحفوظة -> ٥ مللي (مرة واحدة)
            try:      # البوكلت إعداد شغل مش إعداد دائم — إلا لو هو ظبطه بإيده، ساعتها يفضل زي ما هو
                if self.v["handling"].get() == "booklet" and "handling" not in self._manual:
                    self._set_auto("handling", "scale")
                    self._show_handling()
            except Exception:
                pass
            try:      # نقول في اللوج خط اسم الملف اللي اتختار — لو العربي لسه نقط، السطر ده يقول السبب
                self.log.insert("end", "File list font: %s\n" % (getattr(self.lb_files, "_namefont_family", "") or "default"))
            except Exception:
                pass
            self.after(900, self._sync_copy_rule)
            self._bind_keys()
            self.apply_scale(self.size_name)
            self.load_printers()
            self.after(1200, self._paper_boot)      # تنبيه الورق: المراقبة تبدأ مع فتح البرنامج
            self.after(1600, self._log_voices)      # الأصوات اللي على الجهاز: سطر في اللوج
            self._restore_geometry()
            self.v["handling"].trace_add("write", lambda *a: self._show_handling())
            self._show_handling()
            for var in self.v.values():
                var.trace_add("write", lambda *a: self.schedule_preview())
            try:      # خانة Copies بتحط الرقم لكل الملفات اللي في القايمة مرة واحدة
                self.v["copies"].trace_add("write", self._on_panel_copies)
            except Exception:
                pass
            try:
                self.v["smart"].trace_add("write", lambda *a: self._on_smart_changed())
            except Exception:
                pass
            self.after(150, self._drain)
            self.after(1000, self._tick_report)
            self.schedule_preview()
            if HAS_DND:
                for w in (self, self.lb_files):
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._on_drop)
                self._dnd_files_box()
            try:                       # دوسة مطولة: ترتيب أي زرار جوه خانته
                self._setup_movers()
            except Exception:
                pass
            if len(sys.argv) > 1:      # ملفات مسحوبة على أيقونة الـ exe
                self.add_paths(sys.argv[1:])
            problems = []
            if fitz is None:
                problems.append("PyMuPDF is missing")
            if not HAS_WIN:
                problems.append("pywin32 failed to load: " + WIN_ERR)
            if not HAS_CV:
                self.log.insert("end", "OpenCV/numpy missing: Enhance quality works without auto-crop/straighten")
            if problems:
                self.log.insert("end", "; ".join(problems))
                messagebox.showwarning("Printing unavailable", "\n".join(problems))

        # ---------- الأخطاء: لوج بيتكتب دايمًا، وإشعار صغير مرة واحدة لكل نوع
        def _err_log(self, where, detail=""):
            """بيكتب الخطأ في error_log.txt وفي شريط اللوج اللي تحت، ويرجّع مسار الملف."""
            path = log_error(where, detail)
            try:
                self.log.insert("end", "Error: %s  (%s)" % (where, os.path.basename(path) or "no log file"))
                self.log.yview_moveto(1)
            except Exception:
                pass
            return path

        def _notice(self, text, ms=9000):
            """إشعار صغير في الركن: مش نافذة، مش بيمنع أي شغل، وبيقفل لوحده أو بدوسة عليه."""
            try:
                old = getattr(self, "_notice_win", None)
                if old is not None:
                    try:
                        old.destroy()
                    except Exception:
                        pass
                self._notice_win = None
                bg = self.pal.get("FIELD", "#fbfaf6")
                fg = self.pal.get("FG", "#26241f")
                bd = self.pal.get("BORDER", "#cdc9bd")
                ac = self.pal.get("GO", "#3d5a80")
                w = tk.Toplevel(self)
                w.overrideredirect(True)
                try:
                    w.attributes("-topmost", True)
                except Exception:
                    pass
                card = tk.Frame(w, bg=bg, highlightbackground=bd, highlightthickness=1)
                card.pack(fill="both", expand=True)
                tk.Frame(card, bg=ac, width=4).pack(side="left", fill="y")
                lb = tk.Label(card, text=text, bg=bg, fg=fg, justify="right", anchor="e",
                              wraplength=380, padx=10, pady=8)
                lb.pack(side="left", fill="both", expand=True)
                w.update_idletasks()
                self.update_idletasks()
                x = self.winfo_rootx() + self.winfo_width() - w.winfo_reqwidth() - 24
                y = self.winfo_rooty() + self.winfo_height() - w.winfo_reqheight() - 24
                w.geometry("+%d+%d" % (max(0, x), max(0, y)))
                for wid in (w, card, lb):
                    wid.bind("<Button-1>", lambda e: self._notice_close())
                self._notice_win = w
                w.after(ms, self._notice_close)
            except Exception:
                pass

        def _notice_close(self):
            w = getattr(self, "_notice_win", None)
            self._notice_win = None
            try:
                if w is not None:
                    w.destroy()
            except Exception:
                pass

        def _notice_once(self, kind, text, ms=9000):
            """إشعار مرة واحدة بس لكل نوع خطأ في الجلسة. اللوج بيتكتب كل مرة برّه."""
            seen = getattr(self, "_err_kinds", None)
            if seen is None:
                seen = self._err_kinds = set()
            if kind in seen:
                return False
            seen.add(kind)
            self._notice(text, ms)
            return True

        def report_callback_exception(self, exc, val, tb):
            """أي غلطة جوه أي دوسة أو مؤقت: تتكتب في اللوج، وتظهر مرة واحدة لكل نوع."""
            try:
                frames = traceback.extract_tb(tb)
                place, fn = "", ""
                if frames:
                    last = frames[-1]
                    place = "%s:%d" % (os.path.basename(last.filename or "?"), last.lineno)
                    for fr in reversed(frames):
                        if fr.name and not fr.name.startswith("<"):
                            fn = fr.name
                            break
                kind = "%s in %s" % (getattr(exc, "__name__", str(exc)), fn or place or "?")
                text = "".join(traceback.format_exception(exc, val, tb))
                self._err_log("Tk callback: " + kind + (" at " + place if place else ""), text)
                msg = str(val).strip().replace("\n", " ")
                if len(msg) > 200:
                    msg = msg[:200] + "..."
                self._notice_once(kind, "حصل خطأ: %s\n%s\n\nالتفاصيل في error_log.txt" % (kind, msg or "-"))
            except Exception:
                pass

        # ---------- دوسة مطولة: ترتيب أي زرار/أيقونة جوه خانته
        def _setup_movers(self):
            """كل زرار أو أيقونة أو كارت جوه خانته: دوسة مطولة تشيله وتنزله قبل أو بعد اللي جنبه."""
            self._mv_reg, self._mv_def = {}, {}
            self._mv, self._mv_line, self._mv_after = None, None, None
            classes = (ttk.Button, tk.Button, ttk.Label, tk.Label,
                       ttk.Checkbutton, ttk.Radiobutton, ttk.LabelFrame)
            skip_classes = (tk.Canvas, tk.Listbox, tk.Text, tk.Entry, ttk.Entry, ttk.Combobox,
                            ttk.Spinbox, tk.Spinbox, ttk.Scale, tk.Scale, ttk.Treeview, ttk.Notebook)

            def walk(par):
                try:
                    kids = list(par.winfo_children())
                except Exception:
                    return
                mov = [k for k in kids if isinstance(k, classes) and not isinstance(k, skip_classes)]
                if len(mov) >= 2 and par is not getattr(self, "_tbar", None):
                    key = str(par)
                    self._mv_reg[key] = par
                    self._mv_def[key] = [str(k) for k in mov]
                    for k in mov:
                        self._bind_mover(k, par, key)
                for k in kids:
                    walk(k)
            try:
                walk(self)
            except Exception:
                pass
            self.after(300, self._apply_ui_order)

        def _bind_mover(self, w, par, key):
            try:
                w.bind("<Button-1>", lambda e, w=w, p=par, k=key: self._mv_press(w, p, k, e), add="+")
                w.bind("<B1-Motion>", lambda e, w=w, p=par, k=key: self._mv_motion(w, p, k, e), add="+")
                w.bind("<ButtonRelease-1>", lambda e, w=w, p=par, k=key: self._mv_release(w, p, k, e), add="+")
            except Exception:
                pass

        def _mv_cancel_timer(self):
            if getattr(self, "_mv_after", None):
                try:
                    self.after_cancel(self._mv_after)
                except Exception:
                    pass
                self._mv_after = None

        def _mv_press(self, w, par, key, e):
            self._mv_cancel_timer()
            var = None
            try:
                vn = w.cget("variable")
                if vn:
                    var = (vn, self.getvar(vn))
            except Exception:
                var = None
            self._mv = {"w": w, "par": par, "key": key, "x": e.x_root, "y": e.y_root,
                        "on": False, "var": var, "chip": None}
            self._mv_after = self.after(420, self._mv_start)
            return None

        def _mv_start(self):
            self._mv_after = None
            mv = getattr(self, "_mv", None)
            if not mv:
                return
            mv["on"] = True
            try:
                self.config(cursor="fleur")
            except Exception:
                pass
            try:
                txt = str(mv["w"].cget("text") or "")
            except Exception:
                txt = ""
            try:
                top = tk.Toplevel(self)
                top.overrideredirect(True)
                try:
                    top.attributes("-topmost", True)
                    top.attributes("-alpha", 0.92)
                except Exception:
                    pass
                tk.Label(top, text=(txt or "•••"), bg="#0f8c46", fg="#ffffff",
                         padx=10, pady=4, font=("Segoe UI", 9, "bold")).pack()
                top.geometry("+%d+%d" % (mv["x"] + 14, mv["y"] + 14))
                mv["chip"] = top
            except Exception:
                mv["chip"] = None

        def _mv_side(self, w):
            try:
                return str(w.pack_info().get("side", "top"))
            except Exception:
                return "top"

        def _mv_grid(self, par):
            try:
                return bool(par.grid_slaves())
            except Exception:
                return False

        def _mv_target(self, w, par, xr, yr):
            try:
                node = self.winfo_containing(xr, yr)
            except Exception:
                node = None
            seen = 0
            while node is not None and node is not par and seen < 8:
                if (getattr(node, "master", None) is par and node is not w
                        and node is not getattr(self, "_mv_line", None)):
                    return node
                node = getattr(node, "master", None)
                seen += 1
            return None

        def _mv_before(self, tgt, xr, yr):
            side = self._mv_side(tgt)
            try:
                cx = tgt.winfo_rootx() + tgt.winfo_width() // 2
                cy = tgt.winfo_rooty() + tgt.winfo_height() // 2
            except Exception:
                return True
            return (xr < cx) if side in ("left", "right") else (yr < cy)

        def _mv_line_kill(self):
            try:
                if getattr(self, "_mv_line", None) is not None:
                    self._mv_line.destroy()
            except Exception:
                pass
            self._mv_line = None

        def _mv_mark(self, w, par, xr, yr):
            tgt = self._mv_target(w, par, xr, yr)
            if tgt is None or self._mv_grid(par):
                self._mv_line_kill()
                return
            before = self._mv_before(tgt, xr, yr)
            side = self._mv_side(tgt)
            try:
                if getattr(self, "_mv_line", None) is None or not self._mv_line.winfo_exists():
                    self._mv_line = tk.Frame(par, bg="#0f8c46", bd=0, highlightthickness=0)
                self._mv_line.pack_forget()
                kw = {}
                if side in ("left", "right"):
                    self._mv_line.configure(width=4, height=1)
                    kw.update(side=side, fill="y", padx=1)
                else:
                    self._mv_line.configure(width=1, height=4)
                    kw.update(side=side, fill="x", pady=1)
                if before:
                    kw["before"] = tgt
                else:
                    kw["after"] = tgt
                self._mv_line.pack(**kw)
            except Exception:
                pass

        def _mv_motion(self, w, par, key, e):
            mv = getattr(self, "_mv", None)
            if not mv:
                return None
            if not mv.get("on"):
                if abs(e.x_root - mv["x"]) > 6 or abs(e.y_root - mv["y"]) > 6:
                    self._mv_cancel_timer()
                return None
            try:
                if mv.get("chip") is not None:
                    mv["chip"].geometry("+%d+%d" % (e.x_root + 14, e.y_root + 14))
            except Exception:
                pass
            self._mv_mark(w, par, e.x_root, e.y_root)
            return "break"

        def _mv_do_move(self, w, tgt, before):
            try:
                if self._mv_grid(w.master):
                    gi, ti = w.grid_info(), tgt.grid_info()
                    w.grid_configure(row=ti.get("row", 0), column=ti.get("column", 0))
                    tgt.grid_configure(row=gi.get("row", 0), column=gi.get("column", 0))
                    return True
                if before:
                    w.pack_configure(before=tgt)
                else:
                    w.pack_configure(after=tgt)
                return True
            except Exception:
                return False

        def _mv_release(self, w, par, key, e):
            self._mv_cancel_timer()
            mv, self._mv = getattr(self, "_mv", None), None
            if not mv or not mv.get("on"):
                return None
            try:
                self.config(cursor="")
            except Exception:
                pass
            self._mv_line_kill()
            try:
                if mv.get("chip") is not None:
                    mv["chip"].destroy()
            except Exception:
                pass
            tgt = self._mv_target(w, par, e.x_root, e.y_root)
            if tgt is not None and self._mv_do_move(w, tgt, self._mv_before(tgt, e.x_root, e.y_root)):
                self._save_ui_order()
            if mv.get("var"):
                try:
                    self.setvar(mv["var"][0], mv["var"][1])
                except Exception:
                    pass
            return "break"

        def _save_ui_order(self):
            out = {}
            for key, par in getattr(self, "_mv_reg", {}).items():
                try:
                    allowed = self._mv_def.get(key) or []
                    names = [str(c) for c in par.pack_slaves() if str(c) in allowed]
                    if names:
                        out[key] = names
                except Exception:
                    pass
            self.cfg["ui_order"] = out
            self.save_now()

        def _apply_ui_order(self):
            order = self.cfg.get("ui_order")
            if not isinstance(order, dict):
                return
            for key, names in order.items():
                par = getattr(self, "_mv_reg", {}).get(key)
                if par is None or not isinstance(names, list):
                    continue
                ws = []
                for n in names:
                    try:
                        c = self.nametowidget(n)
                    except Exception:
                        c = None
                    if c is not None and getattr(c, "master", None) is par:
                        ws.append(c)
                for i in range(len(ws) - 2, -1, -1):
                    try:
                        ws[i].pack_configure(before=ws[i + 1])
                    except Exception:
                        pass

        def reset_ui_order(self):
            """يرجّع ترتيب كل الزراير زي ما كانت أول مرة."""
            self.cfg.pop("ui_order", None)
            for key, names in getattr(self, "_mv_def", {}).items():
                par = getattr(self, "_mv_reg", {}).get(key)
                if par is None:
                    continue
                ws = []
                for n in names:
                    try:
                        c = self.nametowidget(n)
                    except Exception:
                        c = None
                    if c is not None and getattr(c, "master", None) is par:
                        ws.append(c)
                for i in range(len(ws) - 2, -1, -1):
                    try:
                        ws[i].pack_configure(before=ws[i + 1])
                    except Exception:
                        pass
            self.save_now()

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
            # شريط تمرير قايمة الملفات: إبهام باين، إطار رفيع، وأسهم في الطرفين
            sb_thumb, sb_edge, sb_hover = sb_colors(P)
            st.configure("List.Vertical.TScrollbar", background=sb_thumb, troughcolor=P["TROUGH"],
                         bordercolor=P["BORDER"], lightcolor=sb_edge, darkcolor=sb_edge,
                         arrowcolor=P["FG2"], arrowsize=16, gripcount=0)
            st.map("List.Vertical.TScrollbar", background=[("active", sb_hover)])
            st.configure("TLabelframe", background=P["BG"], bordercolor=P["BORDER"],
                         lightcolor=P["BORDER"], darkcolor=P["BORDER"])
            st.configure("TLabelframe.Label", background=P["BG"], foreground=P["FG2"])
            st.configure("TButton", background=P["BTN"], foreground=P["FG"], bordercolor=P["BORDER"], padding=4)
            st.map("TButton", background=[("active", P["ACTIVE"]), ("pressed", P["PRESSED"])])
            st.configure("Go.TButton", background=P["GO"], foreground="#ffffff", bordercolor=P["GO"], padding=6)
            st.map("Go.TButton", background=[("active", P["GOACTIVE"]), ("disabled", "#8a8a8a")],
                   foreground=[("disabled", "#eeeeee")])
            for nm, col in (("Rep", P["SEL"]), ("RepDone", "#2f9e5f"), ("RepWarn", "#d98c00"), ("RepErr", "#d9534f")):
                st.configure(nm + ".Horizontal.TProgressbar", troughcolor=P["TROUGH"], background=col,
                             bordercolor=P["BORDER"], lightcolor=col, darkcolor=col, thickness=12)
            st.configure("TNotebook", background=P["BG"], bordercolor=P["BORDER"],
                         lightcolor=P["BG"], darkcolor=P["BG"], tabmargins=(2, 4, 2, 0))
            st.configure("TNotebook.Tab", background=P["BTN"], foreground=P["FG"], padding=(14, 4),
                         bordercolor=P["BORDER"], lightcolor=P["BTN"], darkcolor=P["BTN"])
            st.map("TNotebook.Tab", background=[("selected", P["SEL"]), ("active", P["ACTIVE"])],
                   foreground=[("selected", P["SELFG"])], lightcolor=[("selected", P["SEL"])],
                   darkcolor=[("selected", P["SEL"])])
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
            st.configure("Mini.Toolbutton", background=P["BTN"], foreground=P["FG"], bordercolor=P["BORDER"],
                         anchor="center", justify="center", padding=(2, 3), relief="flat",
                         font=("Segoe UI", 8))
            st.map("Mini.Toolbutton", background=[("selected", P["SEL"]), ("active", P["ACTIVE"])],
                   foreground=[("selected", P["SELFG"])])
            # زراير شريط الملفات بنفس شكل مربعات الطابعات
            st.configure("Tile.Toolbutton", background=P["TILE"], foreground=P["FG"],
                         bordercolor=P["TILEBORDER"], lightcolor=P["TILE"], darkcolor=P["TILE"],
                         anchor="center", justify="center", padding=(12, 7), relief="flat",
                         borderwidth=1, font=("Segoe UI", 9, "bold"))
            st.map("Tile.Toolbutton",
                   background=[("selected", P["SEL"]), ("active", P["ACTIVE"])],
                   foreground=[("selected", P["SELFG"])],
                   bordercolor=[("selected", P["SEL"])],
                   lightcolor=[("selected", P["SEL"]), ("active", P["ACTIVE"])],
                   darkcolor=[("selected", P["SEL"]), ("active", P["ACTIVE"])])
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
            for pw in (getattr(self, "pw_v", None), getattr(self, "pw_main", None)):
                try:
                    if pw is not None:
                        pw.config(bg=P["BG"])
                except Exception:
                    pass
            if getattr(self, "report", None) is not None:
                self.report.recolor()
            if getattr(self, "logo_lb", None) is not None:
                self.logo_lb.config(bg=P["BG"])
            for b in getattr(self, "icons", []):
                b.redraw()
            for c in getattr(self, "chips", []):
                try:
                    c.set_pal(P)
                except Exception:
                    pass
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

        def theme_names(self):
            """الثيمات اللي لسه معاه (بعد اللي مسحها)."""
            names = [t for t in THEMES if t not in self.hidden_themes]
            return names or ["White"]

        def toggle_theme(self):
            names = self.theme_names()
            new = names[(names.index(self.theme) + 1) % len(names)] if self.theme in names else names[0]
            self.v_theme.set(new)
            self.set_theme(new)

        def _bind_esc_close(self, win, on_close=None):
            """أي شاشة منبثقة في البرنامج تتقفل بزرار Esc في الكيبورد."""
            def _esc(_e=None):
                try:
                    if on_close is not None:
                        on_close()
                    elif win.winfo_exists():
                        win.destroy()
                except Exception:
                    pass
                return "break"
            try:
                win.bind("<Escape>", _esc)
            except Exception:
                pass

        def open_settings(self):
            self._log_voices()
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

            def toggle_paper():
                self._paper_apply(bool(self.paper_alert.get()))
                self.save_now()
            d.protocol("WM_DELETE_WINDOW", close)
            self._bind_esc_close(d, close)
            f = ttk.Frame(d, padding=14)
            f.pack(fill="both", expand=True)
            ttk.Label(f, text="Print jobs").grid(row=0, column=0, sticky="nw")
            ttk.Checkbutton(f, text="نقل أوامر الطباعة", variable=self.v["transfer_jobs"],
                            command=self.save_now).grid(row=0, column=1, columnspan=2, sticky="w",
                                                         padx=10)
            ttk.Label(f, text="لو مكنة فضلت أوفلاين دقيقتين، تظهر شاشة فيها الشغل اللي لسه ما خلصش "
                              "طباعة: إلغاء بس، أو نقل لمكنة تانية.",
                      wraplength=420, foreground="#7a7a7a").grid(row=1, column=1, columnspan=2, sticky="w",
                                                                  padx=10, pady=(2, 0))
            ttk.Label(f, text="Paper alerts").grid(row=2, column=0, sticky="nw", pady=(12, 0))
            ttk.Checkbutton(f, text="تنبيه الورق (نافذة كبيرة)", variable=self.paper_alert,
                            command=toggle_paper).grid(row=2, column=1, columnspan=2, sticky="w",
                                                       padx=10, pady=(12, 0))
            ttk.Label(f, text="لو مكنة احتاجت ورق، نافذة كبيرة باسمها تظهر فوق أي برنامج تاني — حتى لو "
                              "برنامج الطباعة متصغّر، والطباعة جاية من برنامج غيره. بتختفي لوحدها أول ما تحط "
                              "ورق. لو محتاجة ورق تفضل على الشاشة لحد ما تقفلها بإيدك.",
                      wraplength=420, foreground="#7a7a7a").grid(row=3, column=1, columnspan=2, sticky="w",
                                                                  padx=10, pady=(2, 0))
            ttk.Label(f, text="كلام التنبيه").grid(row=4, column=0, sticky="nw", pady=(12, 0))
            ttk.Entry(f, textvariable=self.v_alert_text, width=42).grid(
                row=4, column=1, sticky="w", padx=10, pady=(12, 0))
            _vb = ttk.Frame(f)
            _vb.grid(row=4, column=2, sticky="w", pady=(12, 0))
            ttk.Button(_vb, text="اسمعها", command=self._test_alert_text).pack(side="left", padx=(0, 4))
            ttk.Button(_vb, text="رجّع الأصلي", command=self._reset_alert_text).pack(side="left")
            ttk.Label(f, text="كلام الحشر").grid(row=5, column=0, sticky="nw", pady=(10, 0))
            ttk.Entry(f, textvariable=self.v_jam_text, width=42).grid(
                row=5, column=1, sticky="w", padx=10, pady=(10, 0))
            _vj = ttk.Frame(f)
            _vj.grid(row=5, column=2, sticky="w", pady=(10, 0))
            _vj1 = ttk.Frame(_vj)
            _vj1.pack(side="top", fill="x")
            ttk.Button(_vj1, text="اسمعها", command=self._test_jam_text).pack(side="left", padx=(0, 4))
            ttk.Button(_vj1, text="رجّع الأصلي", command=self._reset_jam_text).pack(side="left")
            ttk.Label(f, text="اكتب جملتك زي ما تحب وهي اللي هتتقال في تنبيه الورق. سيبها فاضية عشان "
                              "يرجع للتنبيه الأصلي. لو عايز اسم المكنة جوه الجملة اكتب {printer}.",
                      wraplength=580, foreground="#7a7a7a").grid(row=6, column=0, columnspan=3, sticky="w",
                                                                  pady=(2, 0))
            ttk.Label(f, text="ونفس الحكاية لو الورق اتحشر: جملة لوحدها في خانة «كلام الحشر». سيبها فاضية "
                              "وهيقول: «الورق محشور جوه {printer}. افتحني وشيله. الطالب مستني.» ولو حطيت "
                              "ملف اسمه paper_jam.wav جنب البرنامج، ده اللي هيتشغّل بدل الكلام.",
                      wraplength=580, foreground="#7a7a7a").grid(row=7, column=0, columnspan=3, sticky="w",
                                                                  pady=(2, 0))
            self._voice_note_lbl = ttk.Label(f, text=self._voice_note(), wraplength=580,
                                             foreground="#7a7a7a")
            self._voice_note_lbl.grid(row=8, column=0, columnspan=3, sticky="w", pady=(2, 0))
            ttk.Label(f, text="Your options are saved automatically in:").grid(
                row=9, column=0, columnspan=2, sticky="w", pady=(14, 0))
            ttk.Label(f, text=settings_path(), wraplength=420).grid(row=10, column=0, columnspan=2, sticky="w")
            ttk.Label(f, text=u"الإصدار: v%s" % app_version(), foreground="#7a7a7a").grid(
                row=10, column=2, sticky="e")
            bf = ttk.Frame(f)
            bf.grid(row=11, column=0, columnspan=2, sticky="e", pady=(14, 0))
            ttk.Button(bf, text="Open folder", command=self._open_settings_folder).pack(side="left", padx=4)
            ttk.Button(bf, text="المقاسات المتعلّمة", command=self.open_learned).pack(side="left", padx=4)
            ttk.Button(bf, text="رجّع ترتيب الزراير", command=self.reset_ui_order).pack(side="left", padx=4)
            ttk.Button(bf, text="Reset all settings", command=self.reset_settings).pack(side="left", padx=4)
            ttk.Button(bf, text="Close", command=close).pack(side="left", padx=4)
            ttk.Label(f, text="Tip: right-click any button, checkbox or title to rename it.\n"
                              "Right-click a printer to rename it (the real name stays in the tooltip).",
                      wraplength=420).grid(row=10, column=0, columnspan=2, sticky="w", pady=(12, 0))

        def open_learned(self):
            """المقاسات اللي البرنامج اتعلمها من تصحيحاته: يشوفها، ينسخها، أو يمسحها."""
            try:
                if getattr(self, "_learned_win", None) is not None:
                    self._learned_win.lift()
                    return
            except Exception:
                pass
            w = tk.Toplevel(self)
            self._learned_win = w
            w.title("المقاسات المتعلّمة / Learned sizes")
            try:
                w.configure(bg=self.pal.get("BG", "#222222"))
                w.geometry("+%d+%d" % (self.winfo_rootx() + 160, self.winfo_rooty() + 160))
                w.transient(self)
            except Exception:
                pass

            def close():
                self._learned_win = None
                try:
                    w.destroy()
                except Exception:
                    pass
            w.protocol("WM_DELETE_WINDOW", close)
            try:
                self._bind_esc_close(w, close)
            except Exception:
                pass

            f = ttk.Frame(w, padding=12)
            f.pack(fill="both", expand=True)
            ttk.Label(f, text="المقاسات اللي اتعلمها من تصحيحك:").pack(anchor="w")
            lb = tk.Listbox(f, height=12, width=48, activestyle="dotbox", selectmode="extended",
                            bg=self.pal.get("BG", "#222222"), fg=self.pal.get("FG", "#eeeeee"),
                            selectbackground="#3b6ea5", exportselection=False)
            lb.pack(fill="both", expand=True, pady=(6, 6))

            def keys():
                try:
                    return sorted(self.kind_learn, key=lambda k: (self.kind_learn.get(k, ""), k))
                except Exception:
                    return []

            def fill():
                lb.delete(0, "end")
                ks = keys()
                for k in ks:
                    kind = self.kind_learn.get(k, "")
                    name = "مستند (T)" if kind == "doc" else "سلايد (S)"
                    try:
                        a, b = str(k).split("x")
                        kk = "%s × %s مم" % (a, b)
                    except Exception:
                        kk = str(k)
                    lb.insert("end", "%s   →   %s" % (kk, name))
                if not ks:
                    lb.insert("end", "(لسه مفيش — صحّح نوع ملف مرة واحدة وهيتعلم)")

            def copy_all():
                ks = keys()
                txt = "\n".join("%s\t%s" % (k, self.kind_learn.get(k, "")) for k in ks)
                try:
                    self.clipboard_clear()
                    self.clipboard_append(txt)
                except Exception:
                    pass
                messagebox.showinfo("المقاسات المتعلّمة",
                                    "اتنسخ %d مقاس. الصقه في أي حتة تحب تحتفظ بيها." % len(ks), parent=w)

            def del_one():
                """يمسح كل المختار (Ctrl+كليك يختار أكتر من واحد)."""
                sel = sorted(lb.curselection())
                ks = keys()
                if not sel or not ks:
                    return
                for i in sel:
                    if 0 <= i < len(ks):
                        self.kind_learn.pop(ks[i], None)
                self.save_now()
                fill()

            def del_all():
                if not keys():
                    return
                if not messagebox.askyesno("المقاسات المتعلّمة", "أمسح كل المقاسات اللي اتعلمها؟", parent=w):
                    return
                self.kind_learn.clear()
                self.save_now()
                fill()

            fill()
            bf = ttk.Frame(f)
            bf.pack(fill="x")
            ttk.Button(bf, text="نسخ القايمة", command=copy_all).pack(side="left", padx=3)
            ttk.Button(bf, text="امسح المختار", command=del_one).pack(side="left", padx=3)
            ttk.Button(bf, text="امسح الكل", command=del_all).pack(side="left", padx=3)
            ttk.Button(bf, text="قفل", command=close).pack(side="right", padx=3)
            ttk.Label(f, text="محفوظة في ملف الإعدادات:\n" + settings_path(),
                      wraplength=400).pack(anchor="w", pady=(8, 0))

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
            self._manual = set()                # إعادة الضبط: مفيش اختيار يدوي بعد كده
            for k, val in self.defaults.items():
                if k == "printer":
                    continue
                try:
                    self._set_auto(k, val)
                except Exception:
                    pass
            try:      # جملة التنبيه كمان ترجع للأصلي
                self.v_alert_text.set("")
            except Exception:
                pass
            self._booklet_job_lang = None      # إعادة الضبط = دفعة جديدة: سؤال البوكلت يتسأل تاني
            self.sel = set()
            self.hidden = set()
            self.labels.clear()
            self.aliases.clear()
            for i in getattr(self, "_renamable_tabs", {}).values():
                try:
                    i["nb"].tab(i["tab"], text=i["orig"])
                except Exception:
                    pass
            for i in self._renamable.values():
                i["w"].config(text=i["orig"])
                if i["width"] and i["w"].winfo_class() in ("TButton", "TCheckbutton", "TRadiobutton"):
                    try:
                        i["w"].config(width=i["width"])
                    except tk.TclError:
                        pass
            self.load_printers()
            self.paper_alert.set(True)          # تنبيه الورق: الافتراضي مفعّل
            self._paper_apply(True)
            self.hidden_themes.clear()
            self.v_theme.set("White")
            self.set_theme("White")
            self.set_size("Small")
            self.reset_ui_order()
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
            return {"vars": vars_, "gap5_done": bool(self.cfg.get("gap5_done")),
                    "ui_size": self.size_name, "theme": self.theme,
                    "hidden_themes": sorted(self.hidden_themes),
                    "sheet_price": self.sheet_price.get(), "price_stamp": bool(self.price_stamp.get()),
                    "booklet_price": self.booklet_price.get(),
                    "price_mode": dict(self.price_mode),
                    "printed_mode": dict(getattr(self, "printed_mode", {}) or {}),
                    "sash_main": self.cfg.get("sash_main"), "sash_v": self.cfg.get("sash_v"),
                    "slide_cfg": self._slide_cfg,
                    "slide_last": dict(self._slide_last) if getattr(self, "_slide_last", None) else None,
                    "sel": sorted(self.sel), "geometry": self.geometry(), "groups": self.groups,
                    "file_groups": self.file_groups, "prop_printer": self.prop_printer,
                    "hidden": sorted(self.hidden),
                    "labels": self.labels, "aliases": self.aliases,
                    "file_copies": dict(getattr(self, "file_copies", {})),
                    "enh_files": sorted(self.enh_files), "enh_cfg": dict(self.enh_cfg),
                    "cert_cfg": {str(k): dict(v) for k, v in self.cert_cfg.items()},
                    "enh_rects": {str(k): {str(p): [round(float(x), 4) for x in v] for p, v in d.items()}
                                  for k, d in self.enh_rects.items()},
                    "printer_ip": dict(PRINTER_IP),
                    "printer_order": (list(self.printers) if getattr(self, "printers", None)
                                      else self.cfg.get("printer_order")),
                    "ui_order": (self.cfg.get("ui_order") or {}),
                    "done_files": sorted(getattr(self, "done_files", ()) or ()),
                    "kind_override": dict(getattr(self, "kind_override", {}) or {}),
                    "booklet_lang": dict(getattr(self, "_booklet_lang", {}) or {}),
                    "booklet_last": str(getattr(self, "_booklet_last", "ar") or "ar"),
                    "kind_learn": dict(getattr(self, "kind_learn", {}) or {}),
                    "tb_order": (list(self._tb_order) if getattr(self, "_tb_order", None)
                                 else (self.cfg.get("tb_order") or list(TB_DEFAULT))),
                    "manual_keys": sorted(getattr(self, "_manual", ())),
                    SMART_LAYOUT_RECOVERY: self.cfg.get(SMART_LAYOUT_RECOVERY) is True,
                    "paper_alert": bool(self.paper_alert.get()),
                    "paper_alert_text": str(getattr(self, "v_alert_text", None).get()
                                            if getattr(self, "v_alert_text", None) is not None else
                                            (self.cfg.get("paper_alert_text") or "")).strip(),
                    "paper_jam_text": str(getattr(self, "v_jam_text", None).get()
                                          if getattr(self, "v_jam_text", None) is not None else
                                          (self.cfg.get("paper_jam_text") or "")).strip(),
                    "tray_cfg": dict(self.cfg.get("tray_cfg") or {})}

        def save_now(self, sync=False):
            """بتجمع الإعدادات هنا (آمن على الواجهة) والكتابة على الديسك في الخلفية. sync=True عند القفل."""
            try:
                data = self.collect_settings()
                if sync:
                    save_settings_flush(data)
                else:
                    save_settings_async(data)
            except Exception:
                pass

        def _restore_vars(self):
            self._migrate_bw_gray()
            try:      # جملة تنبيه الورق المحفوظة توصل للصوت على طول
                self._paper_wins.set_alert_text(self.alert_text())
                self.v_alert_text.trace_add("write", lambda *a: self._alert_text_changed())
            except Exception:
                pass
            try:      # ونفس الحكاية لجملة الحشر
                self._paper_wins.set_jam_text(self.jam_text())
                self.v_jam_text.trace_add("write", lambda *a: self._jam_text_changed())
            except Exception:
                pass
            for k, val in clean_saved(self.cfg.get("vars")).items():
                if k in self.v:
                    try:
                        self.v[k].set(val)
                    except Exception:
                        pass
            try:      # زرار الدرج: لو ظبطه بإيده بيفضل شغال، والطباعة بتقول إن الدرج مش موجود
                if (self.v["tray_split"].get() and not tray_cfg_ok(self.cfg.get("tray_cfg") or {})
                        and "tray_split" not in self._manual):
                    self._set_auto("tray_split", False)
            except Exception:
                pass

        def alert_text(self):
            """جملة تنبيه الورق اللي هو كتبها (فاضية = التنبيه الأصلي)."""
            try:
                return str(self.v_alert_text.get() or "").strip()
            except Exception:
                return str(self.cfg.get("paper_alert_text") or "").strip()

        def _alert_text_changed(self):
            """الجملة بتتحفظ لوحدها، وبتوصل للتنبيه من غير ما يقفل البرنامج."""
            try:
                txt = self.alert_text()
                self.cfg["paper_alert_text"] = txt
                self._paper_wins.set_alert_text(txt)
            except Exception:
                pass
            try:
                if getattr(self, "_alert_save_job", None):
                    self.after_cancel(self._alert_save_job)
            except Exception:
                pass
            try:
                self._alert_save_job = self.after(700, self.save_now)
            except Exception:
                pass

        def _voice_found_note(self):
            """جملة زيادة في رسالة «مفيش صوت عربي»: إيه اللي البرنامج لقاه فعلاً."""
            try:
                info = voice_info_cached()
                if info is None:
                    voice_info_async()
                    return ""
                txt = "\n\nاللي البرنامج شافه:\nSAPI: " + (voice_names(info.get("sapi")) or "مفيش")
                txt += "\nOneCore: " + (voice_names(info.get("onecore")) or "مفيش")
                if info.get("ar_onecore"):
                    txt += ("\n\nوفي صوت عربي في ويندوز اسمه %s، والبرنامج بيستخدمه."
                            % info["ar_onecore"])
                return txt
            except Exception:
                return ""

        def _sound_log(self, msg):
            """سطر من محرّك الصوت في اللوج — من خيط تاني، فالكتابة بتمر على الطابور."""
            try:
                self.q.put(("slow", str(msg)))
            except Exception:
                pass

        def _voices_line(self, info):
            """سطر واحد بكل صوت ولغته."""
            try:
                sapi = "; ".join("%s [%s]" % (n, lang_tag(l)) if l else str(n)
                                 for n, l in (info.get("sapi") or [])) or "none"
                one = "; ".join("%s [%s]" % (n, lang_tag(l)) if l else str(n)
                                for n, l in (info.get("onecore") or [])) or "none"
                ar = info.get("ar_sapi") or info.get("ar_onecore") or "none"
                return "Voices: SAPI %s | OneCore %s | Arabic: %s" % (sapi, one, ar)
            except Exception:
                return ""

        def _log_voices(self):
            """سطر الأصوات في اللوج. القراية نفسها في الخلفية — الواجهة ما بتستناهاش."""
            try:
                info = voice_info_async(lambda i: self.q.put(("voices", i)))
                if info is not None:
                    line = self._voices_line(info)
                    if line:
                        self.log.insert("end", line + "\n")
                        self.log.yview_moveto(1)
            except Exception:
                pass

        def _voice_note(self):
            """سطر بيقول له صوته هيتكلم إزاي، وبعده كل الأصوات اللي البرنامج شافها فعلاً."""
            try:
                p = custom_alert_wav()
                if p:
                    return "الصوت: ملف %s اللي جنب البرنامج (أحسن من أي كلام آلي)." % os.path.basename(p)
                info = voice_info_async(lambda i: self.q.put(("voices", i)))
                if info is None:
                    return ("الصوت: بسأل ويندوز على الأصوات دلوقتي... (لو لسه، اقفل الإعدادات وافتحها تاني)")
                if info.get("arabic"):
                    first = ("الصوت: %s — عربي، فهيقرا جملتك زي ما هي."
                             % (info.get("name") or "صوت ويندوز"))
                elif info.get("ar_onecore"):
                    first = ("الصوت: %s (صوت ويندوز العربي) — البرنامج بيحوّل جملتك لصوت مرة واحدة "
                             "وبعدها بيشغّلها، فأول جملة بتاخد ثانية زيادة." % info["ar_onecore"])
                elif info.get("any"):
                    first = ("مفيش صوت عربي على الجهاز (الموجود: %s)، فجملتك مش هتتقري وهيفضل "
                             "التنبيه الأصلي يشتغل. حط ملف اسمه paper_alert.wav جنب البرنامج وهيتشغّل بدل الكلام."
                             % (info.get("name") or "إنجليزي"))
                else:
                    first = ("الجهاز مفيهوش صوت ويندوز خالص، فهيفضل التنبيه الأصلي يشتغل. "
                             "حط ملف اسمه paper_alert.wav جنب البرنامج وهيتشغّل بدل الكلام.")
                return (first + "\n\nالأصوات اللي البرنامج شافها:\nSAPI: "
                        + (voice_names(info.get("sapi")) or "مفيش")
                        + "\nOneCore: " + (voice_names(info.get("onecore")) or "مفيش"))
            except Exception:
                return ""

        def _test_alert_text(self):
            """«اسمعها»: نفس اللي هيحصل وقت التنبيه، مرة واحدة."""
            try:
                txt = self.alert_text()
                self.cfg["paper_alert_text"] = txt
                self._paper_wins.set_alert_text(txt)
            except Exception:
                pass
            names = list(getattr(self, "sel", None) or []) or list(getattr(self, "printers", [])[:1])
            try:
                kind = self._paper_wins.preview_alert(txt, names)
            except Exception:
                kind = "empty"
            if kind == "empty":
                messagebox.showinfo("تنبيه الورق", "الجملة فاضية، فالتنبيه الأصلي هو اللي بيشتغل. "
                                                  "اكتب جملتك الأول وبعدين دوس اسمعها.", parent=getattr(self, "_dlg", None))
            elif kind == "no_arabic":
                messagebox.showinfo("تنبيه الورق",
                                    "مفيش صوت عربي على الجهاز، فالجملة مش هتتقري.\n\n"
                                    "اللي هتسمعه دلوقتي هو التنبيه الأصلي.\n"
                                    "لو عايز جملتك بصوت حلو: حط ملف اسمه paper_alert.wav جنب "
                                    "batch_printer.py وهيتشغّل بدل الكلام." + self._voice_found_note(),
                                    parent=getattr(self, "_dlg", None))

        def _reset_alert_text(self):
            """يرجّع التنبيه الأصلي."""
            try:
                self.v_alert_text.set("")
            except Exception:
                pass
            self._alert_text_changed()

        def jam_text(self):
            """جملة تنبيه الحشر اللي هو كتبها (فاضية = الافتراضية)."""
            try:
                return str(self.v_jam_text.get() or "").strip()
            except Exception:
                return str(self.cfg.get("paper_jam_text") or "").strip()

        def _jam_text_changed(self):
            """الجملة بتتحفظ لوحدها، وبتوصل للتنبيه من غير ما يقفل البرنامج."""
            try:
                txt = self.jam_text()
                self.cfg["paper_jam_text"] = txt
                self._paper_wins.set_jam_text(txt)
            except Exception:
                pass
            try:
                if getattr(self, "_jam_save_job", None):
                    self.after_cancel(self._jam_save_job)
            except Exception:
                pass
            try:
                self._jam_save_job = self.after(700, self.save_now)
            except Exception:
                pass

        def _test_jam_text(self):
            """«اسمعها» للحشر: نفس اللي هيحصل وقت الحشر، مرة واحدة."""
            try:
                txt = self.jam_text()
                self.cfg["paper_jam_text"] = txt
                self._paper_wins.set_jam_text(txt)
            except Exception:
                pass
            names = list(getattr(self, "sel", None) or []) or list(getattr(self, "printers", [])[:1])
            try:
                kind = self._paper_wins.preview_alert(txt, names, "jam")
            except Exception:
                kind = "voice"
            if kind == "no_arabic":
                messagebox.showinfo("تنبيه الحشر",
                                    "مفيش صوت عربي على الجهاز، فالجملة مش هتتقري.\n\n"
                                    "اللي هتسمعه دلوقتي هو اسم المكنة وتلات نغمات.\n"
                                    "لو عايز جملتك بصوت حلو: حط ملف اسمه paper_jam.wav جنب "
                                    "batch_printer.py وهيتشغّل بدل الكلام." + self._voice_found_note(),
                                    parent=getattr(self, "_dlg", None))

        def _reset_jam_text(self):
            """يرجّع جملة الحشر الافتراضية."""
            try:
                self.v_jam_text.set("")
            except Exception:
                pass
            self._jam_text_changed()

        def _migrate_bw_gray(self):
            """الأبيض والأسود اتشال من البرنامج: أي إعداد محفوظ كان مفعّل أسود وأبيض يرجع رمادي."""
            try:
                vs = self.cfg.get("vars")
                vs = dict(vs) if isinstance(vs, dict) else {}
                bw = False
                for k in ("bw", "print_bw", "bw_mode", "print_bw_mode"):
                    if k in vs:
                        _v = vs.pop(k)          # بنشيله الأول: or بتقصّر قبل ما تنفّذ اليمين
                        bw = bw or _truthy(_v)
                for k in ("bw", "print_bw", "bw_mode"):
                    if k in self.cfg:
                        _v = self.cfg.pop(k)
                        bw = bw or _truthy(_v)
                if bw:                     # الأبيض والأسود القديم: بقى ألوان زي الأصل
                    vs["gray"] = False
                    try:
                        self.v["gray"].set(False)
                    except Exception:
                        pass
                self.cfg["vars"] = vs
                ec = self.cfg.get("enh_cfg")
                if isinstance(ec, dict):
                    ec["mode"] = "color"             # مفيش رمادي خالص: النمط المحفوظ يبقى ألوان
                    self.cfg["enh_cfg"] = ec
                    if isinstance(self.enh_cfg, dict):
                        self.enh_cfg["mode"] = "color"
            except Exception:
                pass

        def _migrate_gap5(self):
            """مرة واحدة بس: إعداد محفوظ لسه على صفر (أو مش موجود) يتحوّل ٥ مللي ويتحفظ.
            بعد كده لو هو كتب 0 أو 3 بإيده، بيفضل زي ما هو."""
            try:
                if self.cfg.get("gap5_done"):
                    return
                cur = str(self.v["multi_gap"].get()).strip()
                try:
                    zero = abs(float(cur.replace(",", "."))) < 1e-9
                except Exception:
                    zero = (cur == "")
                if zero and "multi_gap" not in getattr(self, "_manual", ()):
                    self._set_auto("multi_gap", "5")
                self.cfg["gap5_done"] = True       # خلصت: مش هتتنفذ تاني
                vs = self.cfg.get("vars")
                if not isinstance(vs, dict):
                    vs = {}
                vs["multi_gap"] = self.v["multi_gap"].get()
                self.cfg["vars"] = vs
                save_settings(self.cfg)            # بنكتب الإعدادات زي ما هي + القيمة الجديدة
            except Exception:
                pass

        def _restore_geometry(self):
            self.minsize(900, 560)
            m = re.fullmatch(r"(\d+)x(\d+)([+-]\d+)([+-]\d+)", self.cfg.get("geometry") or "")
            if not m:
                try:
                    self.state("zoomed")       # أول تشغيل: النافذة كاملة عشان الجدول ياخد مساحته
                except tk.TclError:
                    pass
                return
            w, h, x, y = (int(g) for g in m.groups())
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            if w < 700 or h < 450:
                return
            w, h = min(w, sw), min(h, sh - 40)
            x, y = max(0, min(x, sw - 150)), max(0, min(y, sh - 150))
            self.geometry("%dx%d+%d+%d" % (w, h, x, y))

        # ---------- تنبيه الورق: نافذة كبيرة فوق أي برنامج
        def _paper_boot(self):
            """بيتنده مرة مع فتح البرنامج: لو الخيار مفعّل، المراقبة تبدأ فورًا."""
            try:
                if self.paper_alert.get():
                    self._paper_apply(True)
            except Exception:
                pass

        def _paper_apply(self, on):
            """تشغيل/إيقاف المراقبة — من الإعدادات أو من أول فتح."""
            try:
                if on:
                    if self._paper_mon is None or not self._paper_mon.is_alive():
                        self._paper_mon = PaperMonitor(self)
                        self._paper_mon.start()
                    if self._paper_watch is None or not self._paper_watch.is_alive():
                        self._paper_watch = InputWatch(self)
                        self._paper_watch.start()
                else:
                    if self._paper_mon is not None:
                        self._paper_mon.stop()
                        self._paper_mon = None
                    if self._paper_watch is not None:
                        self._paper_watch.stop()
                        self._paper_watch = None
                    self._paper_wins.stop()
            except Exception:
                pass

        def _paper_show(self, states):
            """states = {مكنة: True/False/None} — بنفتح ونقفل النوافذ على أساسها."""
            try:
                paper_alert_sync(self._paper_wins, states)
            except Exception:
                pass

        def _paper_stop(self):
            try:
                if self._paper_mon is not None:
                    self._paper_mon.stop()
                    self._paper_mon = None
            except Exception:
                pass
            try:
                if self._paper_watch is not None:
                    self._paper_watch.stop()
                    self._paper_watch = None
            except Exception:
                pass
            try:
                self._paper_wins.stop()
            except Exception:
                pass

        def _beat(self):
            """نبضة في اللوج كل ٥ دقايق + تسجيل آخر الحركات. لو البرنامج مات فجأة، آخر سطر بيقول آخر وقت كان عايش."""
            try:
                _note_action("heartbeat")
                if _CRASH_F is not None:
                    _CRASH_F.write("%s  alive | threads=%d | files=%d\n"
                                   % (time.strftime("%Y-%m-%d %H:%M:%S"), threading.active_count(),
                                      len(getattr(self, "files", []) or [])))
                    _CRASH_F.flush()
            except Exception:
                pass
            try:
                self.after(300000, self._beat)
            except Exception:
                pass

        def on_close(self):
            try:
                _crash_dump("closed normally (user closed the window)")
            except Exception:
                pass
            for _t in ("_sel_save",):
                try:
                    _v = getattr(self, _t, None)
                    if _v is not None:
                        self.after_cancel(_v)
                        setattr(self, _t, None)
                except Exception:
                    pass
            try:
                self._paper_stop()
            except Exception:
                pass
            self.save_now(sync=True)           # آخر حفظ قبل القفل: متزامن
            if self.tmpdir:
                shutil.rmtree(self.tmpdir, ignore_errors=True)
            self.destroy()

        def set_size(self, name=None):
            """مقاس الواجهة ثابت على Small — مفيش أي طريق يغيّره."""
            self.apply_scale("Small")
            self.save_now()

        # ---------- التحكم في حجم الواجهة
        def apply_scale(self, name=None):
            name = "Small"                 # ثابت: أي نداء بمقاس تاني يتطنّش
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
            self.canvas.config(width=int(220 * sc), height=int(250 * sc))
            self._build_tiles()
            threading.Thread(target=self._prime_counters, daemon=True).start()
            self.update_idletasks()
            w = min(self.winfo_reqwidth(), self.winfo_screenwidth() - 20)
            h = min(self.winfo_reqheight(), self.winfo_screenheight() - 70)
            self.geometry("%dx%d+10+10" % (w, h))
            self.v_size.set(name)
            self.schedule_preview()

        def _size_step(self, d):
            """مقاس الواجهة ثابت — الاختصارات دي مبقتش تغيّره."""
            return

        def _bind_keys(self):
            self.bind("<Delete>", self._on_delete_key)
            self.bind("<Control-z>", self._undo_last)      # رجوع خطوة لورا
            self.bind("<Control-Z>", self._undo_last)
            self.bind("<Up>", self._file_key_move)
            self.bind("<Down>", self._file_key_move)

        def _logo_fly(self, _e=None):
            """حركة اللوجو لما تدوس عليه: يكبر لآخره ويختفي، ويكبر تاني ويرجع مكانه."""
            src = getattr(self, "_logo_full", None)
            if src is None or getattr(self, "_logo_anim_on", False):
                return
            self._logo_anim_on = True
            base = 30.0
            key = self.pal["BG"]
            lb = getattr(self, "logo_lb", None)
            try:
                lx = lb.winfo_rootx() + lb.winfo_width() // 2
                ly = lb.winfo_rooty() + lb.winfo_height() // 2
            except Exception:
                lx, ly = self.winfo_rootx() + 60, self.winfo_rooty() + 30
            try:
                wx = self.winfo_rootx() + self.winfo_width() // 2
                wy = self.winfo_rooty() + self.winfo_height() // 2
            except Exception:
                wx, wy = lx, ly
            try:
                big = min(260.0, max(120.0, min(self.winfo_width(), self.winfo_height()) * 0.45))
            except Exception:
                big = 200.0
            top = big / base

            frames = []
            n1 = 16
            for i in range(n1):                       # يكبر لآخره وهو بيختفي
                p = i / float(n1 - 1)
                frames.append((1.0 + (top - 1.0) * p, 1.0 - p,
                               lx + (wx - lx) * p, ly + (wy - ly) * p, 16))
            n2 = 22
            for i in range(n2):                       # يرجع صغير ويكبر لآخره
                p = i / float(n2 - 1)
                frames.append((0.3 + (top - 0.3) * p, min(1.0, p * 2.2), wx, wy, 16))
            for i in range(6):                        # يثبت لحظة
                frames.append((top, 1.0, wx, wy, 20))
            n3 = 10
            for i in range(n3):                       # يرجع مكانه
                p = i / float(n3 - 1)
                frames.append((top - (top - 1.0) * p, 1.0,
                               wx + (lx - wx) * p, wy + (ly - wy) * p, 20))

            t = tk.Toplevel(self)
            t.overrideredirect(True)
            t.configure(bg=key)
            try:
                t.wm_attributes("-topmost", True)
            except Exception:
                pass
            try:
                t.wm_attributes("-transparentcolor", key)   # ويندوز: الخلفية شفافة
            except Exception:
                pass
            cv = tk.Canvas(t, width=8, height=8, bg=key, highlightthickness=0, bd=0)
            cv.pack()
            item = cv.create_image(0, 0, anchor="nw")
            keep = []
            idx = [0]

            def done():
                self._logo_anim_on = False
                try:
                    t.destroy()
                except Exception:
                    pass

            def draw():
                if idx[0] >= len(frames):
                    done()
                    return
                sc, al, cx, cy, delay = frames[idx[0]]
                idx[0] += 1
                sz = max(6, int(round(base * sc)))
                ph = src.resize((sz, sz), Image.LANCZOS)
                if al < 1.0:
                    a = ph.split()[3].point(lambda v, f=al: int(v * f))
                    ph.putalpha(a)
                canvas_img = Image.new("RGBA", (sz, sz), key)
                canvas_img.alpha_composite(ph)
                tkimg = ImageTk.PhotoImage(canvas_img)
                keep.append(tkimg)
                if len(keep) > 8:
                    del keep[:-8]
                try:
                    cv.config(width=sz, height=sz)
                    t.geometry("%dx%d+%d+%d" % (sz, sz, int(cx - sz / 2), int(cy - sz / 2)))
                    cv.itemconfig(item, image=tkimg)
                except Exception:
                    done()
                    return
                self.after(delay, draw)

            draw()

        def _set_app_icon(self):
            """أيقونة النافذة والشريط السفلي (app_icon.ico / logo.png لو موجودين)."""
            self._logo_img = self._logo_small = None
            try:
                logo = Image.open(resource_path("logo.png")).convert("RGBA")
                self._logo_full = logo.resize((160, 160), Image.LANCZOS)
                self._logo_img = ImageTk.PhotoImage(logo.resize((64, 64), Image.LANCZOS))
                self._logo_small = ImageTk.PhotoImage(logo.resize((30, 30), Image.LANCZOS))
            except Exception:
                pass
            try:
                self.iconbitmap(default=resource_path("app_icon.ico"))
            except Exception:
                if self._logo_img is not None:
                    try:
                        self.iconphoto(True, self._logo_img)
                    except Exception:
                        pass

        def _tick_report(self):
            try:
                self.report.tick()
            except Exception:
                pass
            self.after(1000, self._tick_report)

        def _report_event(self, ev):
            """إشعار لما ماكينة تخلص (أو تفشل) وإشعار أخير لما الكل يخلص."""
            m, kind = self.report.model, ev[0]
            if kind == "recover":
                self._open_recovery(ev[1], ev[2])
                return
            if kind == "machine_problem":
                name = self.aliases.get(ev[1]) or ev[1]
                self._toast("%s needs attention" % name, ev[2], "err")
            elif kind in ("machine_done", "machine_failed"):
                r = m.rows.get(ev[1])
                if r is None:            # ماكينة مش في الجدول: مفيش إشعار، ومفيش كسر للتقرير
                    return
                name = self.aliases.get(ev[1]) or ev[1]
                if kind == "machine_done":
                    txt = "%d file(s)   •   %d sheet(s)   •   %s" % (r["finished"], r["sheets"], m.time_text(r))
                    if r["fails"]:
                        txt += "   •   %d failed" % r["fails"]
                    self._toast("%s finished printing" % name, txt, "warn" if r["fails"] else "ok")
                else:
                    self._toast("%s: printing failed" % name, short_text(r["err"] or "Unknown error", 90), "err")
            elif kind == "all_done":
                sm = m.summary()
                stopped = bool(self.stop is not None and self.stop.is_set())
                if sm["machines"] == 1 and not stopped:
                    return            # ماكينة واحدة: إشعارها اتعرض فوق
                title = "Printing stopped" if stopped else "All printers finished"
                txt = "%d machine(s)   •   %d sheet(s)   •   %s" % (sm["machines"], sm["sheets"], fmt_dur(sm["elapsed"]))
                if sm["fails"]:
                    txt += "   •   %d failed" % sm["fails"]
                self._toast(title, txt, "warn" if (stopped or sm["fails"]) else "ok")

        def _toast(self, title, text, kind="ok"):
            """إشعار صغير في ركن الشاشة + صوت + وميض في شريط المهام لو البرنامج مش قدامك."""
            if not self.v["notify"].get():
                return
            try:
                if winsound is not None:
                    winsound.MessageBeep(winsound.MB_ICONHAND if kind == "err" else winsound.MB_ICONASTERISK)
            except Exception:
                pass
            self._flash_taskbar()
            try:
                P = self.pal
                accent = {"ok": "#2f9e5f", "warn": "#d98c00", "err": "#d9534f"}.get(kind, P["SEL"])
                icon = {"ok": "✔", "warn": "!", "err": "✖"}.get(kind, "i")
                t = tk.Toplevel(self)
                t.withdraw()
                t.overrideredirect(True)
                t.attributes("-topmost", True)
                edge = tk.Frame(t, bg=accent)
                edge.pack(fill="both", expand=True)
                body = tk.Frame(edge, bg=P["TILE"])
                body.pack(fill="both", expand=True, padx=(5, 1), pady=1)
                tk.Label(body, text=icon, bg=P["TILE"], fg=accent, font=("Segoe UI", 18, "bold")).grid(
                    row=0, column=0, rowspan=2, padx=(12, 8), pady=8)
                tk.Label(body, text=title, bg=P["TILE"], fg=P["FG"], font=self.f_bold, anchor="w").grid(
                    row=0, column=1, sticky="w", padx=(0, 16), pady=(8, 0))
                tk.Label(body, text=text, bg=P["TILE"], fg=P["FG2"], anchor="w").grid(
                    row=1, column=1, sticky="w", padx=(0, 16), pady=(0, 8))
                t.update_idletasks()
                w, h = t.winfo_reqwidth(), t.winfo_reqheight()
                sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
                self._toasts = [x for x in self._toasts if x.winfo_exists()]
                y = max(10, sh - h - 60 - len(self._toasts) * (h + 8))
                t.geometry("%dx%d+%d+%d" % (w, h, sw - w - 16, y))
                t.deiconify()
                self._toasts.append(t)

                def close(_e=None):
                    try:
                        t.destroy()
                    except tk.TclError:
                        pass
                for x in (t, edge, body) + tuple(body.winfo_children()):
                    x.bind("<Button-1>", close)
                t.after(9000, close)
            except tk.TclError:
                pass

        def _flash_taskbar(self):
            try:
                if self.focus_displayof() is not None:
                    return
            except (KeyError, tk.TclError):
                pass
            try:
                import ctypes

                class FLASHWINFO(ctypes.Structure):
                    _fields_ = [("cbSize", ctypes.c_uint), ("hwnd", ctypes.c_void_p), ("dwFlags", ctypes.c_uint),
                                ("uCount", ctypes.c_uint), ("dwTimeout", ctypes.c_uint)]
                user32 = ctypes.windll.user32
                hwnd = user32.GetParent(self.winfo_id()) or self.winfo_id()
                user32.FlashWindowEx(ctypes.byref(FLASHWINFO(ctypes.sizeof(FLASHWINFO), hwnd, 0x0F, 0, 0)))
            except Exception:
                pass

        # ---------- ملفات PDF محمية بكلمة سر
        def _ask_password(self, path, parent=None):
            """يسأل عن كلمة السر (3 محاولات). True لو الملف اتفتح (وبعدها بيتطبع طبيعي)."""
            parent = parent or self
            name = os.path.basename(path)
            msg = "This PDF is password-protected:\n%s\n\nEnter its password to open it and print it normally:" % name
            for _ in range(3):
                pw = simpledialog.askstring("Password required", msg, show="*", parent=parent)
                if pw is None:
                    return False
                try:
                    open_doc(path, password=pw).close()
                    return True
                except PasswordNeeded:
                    msg = "Wrong password for:\n%s\n\nTry again:" % name
                except Exception as e:
                    messagebox.showerror("Open", str(e), parent=parent)
                    return False
            return False

        def _process_passwords(self):
            if self._pw_busy:
                return
            self._pw_busy = True
            try:
                while self._pw_queue:
                    p = self._pw_queue.pop(0)
                    if p not in self.files:
                        continue
                    try:          # ممكن يتفتح لوحده بكلمة سر اتدخلت لملف تاني
                        open_doc(p).close()
                        ok = True
                    except PasswordNeeded:
                        ok = self._ask_password(p)
                    except Exception:
                        ok = False
                    if ok:
                        self.locked.discard(p)
                        self.pages.pop(p, None)
                        self._count_pages_async([p])
                        if p == self.doc_path:
                            self.load_doc(p)
                    else:
                        self.locked.add(p)
                        self.pages[p] = 0
                        self._refresh_row(p)
                        self._update_total()
            finally:
                self._pw_busy = False

        def _on_file_dblclick(self, event):
            i = self.lb_files.nearest(event.y)
            if 0 <= i < len(self.files) and self.files[i] in self.locked:
                self._pw_queue.append(self.files[i])
                self._process_passwords()

        def _file_key_move(self, event=None):
            """سهم فوق / تحت: ينقل الاختيار بين الملفات في القايمة (واللي تحته بيتحدّث زي ما بتدوس بالماوس)."""
            w = self.focus_get()
            if isinstance(w, (tk.Entry, tk.Text, ttk.Entry, ttk.Spinbox, ttk.Combobox)):
                return                      # المستخدم بيكتب في خانة تانية
            if isinstance(w, tk.Listbox) and w is not self.lb_files:
                return                      # على قايمة تانية (الطابعات مثلًا)
            up = (getattr(event, "keysym", "") or "").lower() == "up"
            in_files = (w is self.lb_files) or (w is getattr(self.lb_files, "cv", None))
            if not in_files:
                self.step(-1 if up else 1)      # في أي مكان تاني: الأسهم بتقلّب صفحة المعاينة
                return "break"
            if not self.files:
                return "break"
            try:
                sel = list(self.lb_files.curselection())
            except Exception:
                sel = []
            i = (sel[-1] + (-1 if up else 1)) if sel else 0
            i = max(0, min(i, len(self.files) - 1))
            try:
                self.lb_files.selection_clear(0, "end")
            except Exception:
                try:
                    self.lb_files.selection_clear()
                except Exception:
                    pass
            try:
                self.lb_files.selection_set(i)
            except Exception:
                pass
            try:
                self.lb_files.see(i)
            except Exception:
                pass
            try:
                self._on_file_select(None)
            except Exception:
                pass
            return "break"

        def _on_delete_key(self, event=None):
            """زرار Delete: يمسح الملفات المختارة من القايمة، أو الطابعة اللي الماوس عليها."""
            w = self.focus_get()
            if isinstance(w, (tk.Entry, tk.Text, tk.Listbox, ttk.Entry, ttk.Spinbox)):
                return      # المستخدم بيكتب أو بيمسح في خانة تانية
            try:
                sel = self.lb_files.curselection()
            except Exception:
                sel = ()
            try:
                in_list = w is self.lb_files.cv
            except Exception:
                in_list = False
            if sel and in_list:
                self.remove_sel()
                return "break"
            n = self._hover_tile
            if n and n in self.printers:
                self._hover_tile = None
                self._remove_printers([n])
                return "break"
            if sel:
                self.remove_sel()
                return "break"

        # ---------- المتغيرات
        def _make_vars(self):
            S, B, I = tk.StringVar, tk.BooleanVar, tk.IntVar
            self.v_size = S(value=self.size_name)
            self.v_theme = S(value=self.theme)
            self.v_alert_text = S(value=str(self.cfg.get("paper_alert_text") or ""))
            self.v_jam_text = S(value=str(self.cfg.get("paper_jam_text") or ""))
            self.v = dict(
                printer=S(), copies=I(value=1), collate=B(value=True), gray=B(), number=B(), enhance=B(),
                dpi=S(value="Normal (200 dpi)"),
                range=S(value="all"), pages_text=S(), subset=S(value="All pages in range"), reverse=B(),
                handling=S(value="scale"), scale_mode=S(value="fit"), custom_pct=S(value="100"),
                paper_by_pdf=B(value=False), tile_pct=S(value="100"), tile_overlap=S(value="5"),
                multi_n=S(value="2"), multi_order=S(value="Horizontal"), multi_border=B(value=True),
                multi_gap=S(value="5"), smart=B(),
                booklet_sub=S(value="Both sides"),
                duplex=B(value=True), flip=S(value="long"), bind=S(value="Left"), autorotate=B(value=True),
                tray_split=B(value=False),
                autocenter=B(value=True), orient=S(value="Auto portrait/landscape"),
                what=S(value="Document"),
                split=S(value="files"), dist_mode=S(value="chunk"), notify=B(value=True),
                transfer_jobs=B(value=False))

        def _enh_params(self):
            c = self.enh_cfg

            def n(k):
                try:
                    v = c.get(k, ENH_DEFAULT[k])
                    return float(100.0 if v is True else (0.0 if v is False else v))
                except Exception:
                    return float(ENH_DEFAULT[k])
            return dict(sharp=n("sharp"), paper=n("paper"), gamma=n("gamma"),
                        despeckle=n("despeckle"), ink=n("ink"), mode="color",
                        lv=_lv_norm(c.get("lv")), lv_out=_lv_out_norm(c.get("lv_out")))

        def _sync_enh(self):
            """الشيك بوكس الداخلي بيتبع الملف المختار: محسّن ولا لأ."""
            try:
                f = self.selected_file()
                self._set_auto("enhance", bool(f and f in self.enh_files))
            except Exception:
                pass

        def _set_auto(self, key, value):
            """البرنامج بيكتب القيمة دي بنفسه (سمارت/تعلّم/افتراضي): مش بتتسجل كاختيار منه."""
            self._auto += 1
            try:
                self.v[key].set(value)
            except Exception:
                pass
            finally:
                self._auto = max(0, self._auto - 1)

        def _mark_manual(self, k):
            """اتسجل إن ده اختيار بإيده: يفضل يمشي حتى لو السمارت عايز غير كده."""
            if getattr(self, "_auto", 0) or k not in MANUAL_KEYS:
                return
            try:
                self._manual.add(k)
            except Exception:
                pass

        def _watch_manual(self):
            """أي تغيير في إعداد من الإعدادات: لو بإيده يتسجل في _manual."""
            for k in MANUAL_KEYS:
                if k not in self.v:
                    continue
                try:
                    self.v[k].trace_add("write", lambda *a, kk=k: self._mark_manual(kk))
                except Exception:
                    pass

        def _pages_typed(self):
            """أي كتابة أو لزق في خانة الصفحات: الراديو يروح على Pages لوحده.
            كده مستحيل يكتب مدى ويطبع الملف كله."""
            try:
                txt = str(self.v["pages_text"].get() or "").strip()
            except Exception:
                return
            if not txt:
                return
            if not any(ch.isdigit() or u"\u0660" <= ch <= u"\u0669" for ch in txt):
                return
            try:
                if str(self.v["range"].get()) != "pages":
                    self.v["range"].set("pages")
            except Exception:
                pass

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
            return range_guard(dict(
                copies=copies, collate=g("collate"), gray=False, bw=False, number=g("number"), enhance=g("enhance"),   # bw دايماً False: الأبيض والأسود مابقاش موجود
                enhance_files=set(self.enh_files), enh_params=self._enh_params(),
                enh_rect_map=dict(self.enh_rects),
                enhance_crop=(100.0 if self.enh_cfg.get("crop") is True else
                              (0.0 if self.enh_cfg.get("crop") is False else float(self.enh_cfg.get("crop", 100) or 0))),
                dpi=DPIS.get(g("dpi"), 200), bleed=False,
                range=g("range"), pages_text=g("pages_text"),
                subset=SUBSETS[_tbl(g("subset"), SUBSETS, "All pages in range")], reverse=g("reverse"),
                handling=g("handling"),
                scale_mode=("fit" if g("scale_mode") == "reduce" else g("scale_mode")),
                custom_pct=num("custom_pct", 100),
                paper_by_pdf=False, tile_pct=num("tile_pct", 100),
                tile_overlap_mm=max(0, num("tile_overlap", 5)),
                multi_n=int(num("multi_n", 2)),
                multi_order=ORDERS[_tbl(g("multi_order"), ORDERS, "Horizontal")],
                multi_border=g("multi_border"), multi_gap_mm=max(0, num("multi_gap", 5)),
                booklet_sub=BOOKS[_tbl(g("booklet_sub"), BOOKS, "Both sides")],
                duplex=g("duplex"), flip=g("flip"),
                bind=("right" if str(g("bind")).strip().lower() == "right" else "left"),
                autorotate=g("autorotate"), autocenter=g("autocenter"),
                orient=ORIENTS[_tbl(g("orient"), ORIENTS, "Auto portrait/landscape")],
                markups=WHATS[_tbl(g("what"), WHATS, "Document")],
                split=g("split"), dist_mode="chunk", smart=g("smart"),
                manual=set(getattr(self, "_manual", ())),
                kind_map=dict(self.kind_override),
                kind_now=dict((f, self._kind_quick(f)) for f in self.files),
                kind_lang=dict(getattr(self, "_booklet_lang", {}) or {}),
                booklet_lang=str(getattr(self, "_booklet_last", "ar") or "ar"),
                smart_slides=self._slide_cfg, failover=False,
                batch_cfg=(dict(self._batch_cfg) if getattr(self, "_batch_cfg", None) else None),
                batch_slide=(set(self.files) if getattr(self, "_batch_cfg", None) else set()),
                price_stamp=bool(self.price_stamp.get()), price_map=dict(self.price_map),
                tray_on=bool(g("tray_split")), tray_cfg=dict(self.cfg.get("tray_cfg") or {}),
                sheet_price=self.sheet_price.get(), price_mode=dict(self.price_mode),
                booklet_price=self.booklet_price.get()))

        # ---------- حفظ مكان الفواصل اللي بيتسحب
        def _save_sashes(self, *_):
            try:
                self.cfg["sash_main"] = [list(self.pw_main.sash_coord(i))
                                         for i in range(max(0, len(self.pw_main.panes()) - 1))]
                self.cfg["sash_v"] = [list(self.pw_v.sash_coord(i))
                                      for i in range(max(0, len(self.pw_v.panes()) - 1))]
                self.save_now()
            except Exception:
                pass

        def _fix_v_split(self):
            """لو المكن أو التقرير الحي اتضغطوا، رجّع التقسيم: النص فوق، ٣٠٪ مكن، ٢٠٪ تقرير."""
            try:
                h = self.pw_v.winfo_height()
                if h < 320:
                    return
                try:
                    y0 = self.pw_v.sash_coord(0)[1]
                    y1 = self.pw_v.sash_coord(1)[1]
                except Exception:
                    y0, y1 = 0, 0
                if (y1 - y0) < 110 or (h - y1) < 230:
                    self.pw_v.sash_place(0, 0, int(h * 0.44))
                    self.pw_v.sash_place(1, 0, int(h * 0.62))
                    self.after(120, self._save_sashes)
                    self.after(200, self.relayout_tiles)
            except Exception:
                pass

        def _apply_layout(self, pv_pct, fl_pct, top_pct, pr_pct):
            """يحط نسب الحجم: عرض المعاينة، عرض الملفات، ارتفاع اللي فوق، ارتفاع المكن."""
            try:
                W = self.pw_main.winfo_width()
                H = self.pw_v.winfo_height()
            except Exception:
                return
            try:
                if W > 120:
                    self.pw_main.sash_place(0, int(W * pv_pct / 100.0), 0)
                    self.pw_main.sash_place(1, int(W * (100.0 - fl_pct) / 100.0), 0)
                if H > 200:
                    a = max(15.0, min(75.0, float(top_pct)))
                    b = max(10.0, min(60.0, float(pr_pct)))
                    if a + b > 88.0:
                        b = 88.0 - a
                    self.pw_v.sash_place(0, 0, int(H * a / 100.0))
                    self.pw_v.sash_place(1, 0, int(H * (a + b) / 100.0))
            except Exception:
                pass
            try:
                self.pw_v.update_idletasks()
                self.pw_main.update_idletasks()
            except Exception:
                pass
            try:
                self.after(120, self.relayout_tiles)
            except Exception:
                pass

        def _apply_saved_layout(self):
            pct = self.cfg.get("layout_pct")
            if isinstance(pct, (list, tuple)) and len(pct) == 4:
                try:
                    self._apply_layout(*[float(x) for x in pct])
                except Exception:
                    pass

        def layout_dialog(self):
            """نافذة صغيرة فيها سلايدر لكل قطعة في الواجهة."""
            P = self.pal
            cur = self.cfg.get("layout_pct")
            if not (isinstance(cur, (list, tuple)) and len(cur) == 4):
                cur = [34, 32, 50, 28]
            try:
                W = self.pw_main.winfo_width()
                if W > 120:
                    cur = list(cur)
                    cur[0] = round(100.0 * self.pw_main.sash_coord(0)[0] / W, 0)
                    cur[1] = round(100.0 * (W - self.pw_main.sash_coord(1)[0]) / W, 0)
            except Exception:
                pass
            w = tk.Toplevel(self)
            w.title("Layout / الحجم")
            try:
                w.configure(bg=P.get("BG", "#222222"))
                w.geometry("+%d+%d" % (self.winfo_rootx() + 140, self.winfo_rooty() + 140))
                w.transient(self)
                w.lift()
                w.attributes("-topmost", True)
                w.after(400, lambda: w.attributes("-topmost", False))
            except Exception:
                pass
            body = tk.Frame(w, bg=P.get("BG", "#222222"))
            body.pack(padx=14, pady=12, fill="both", expand=True)
            specs = (("عرض المعاينة", 0, 15, 65), ("عرض خانة الملفات", 1, 20, 70),
                     ("ارتفاع الجزء العلوي", 2, 20, 75), ("ارتفاع مساحة المكن", 3, 10, 60))
            scales = {}
            for label, idx, lo, hi in specs:
                tk.Label(body, text=label, bg=P.get("BG", "#222222"),
                         fg=P.get("FG", "#eeeeee"), anchor="w").grid(row=idx, column=0,
                                                                     sticky="w", pady=(6, 0))
                s = tk.Scale(body, from_=lo, to=hi, orient="horizontal", length=240,
                             bg=P.get("BG", "#222222"), fg=P.get("FG", "#eeeeee"),
                             troughcolor=P.get("TROUGH", "#333333"), highlightthickness=0, bd=0)
                s.set(int(cur[idx]) if idx < len(cur) else 30)
                s.grid(row=idx, column=1, sticky="ew", padx=(10, 0), pady=(6, 0))
                scales[idx] = s

            def _now(*_):
                self._apply_layout(scales[0].get(), scales[1].get(), scales[2].get(), scales[3].get())

            def _done(*_):
                _now()
                try:
                    self.cfg["layout_pct"] = [scales[0].get(), scales[1].get(),
                                              scales[2].get(), scales[3].get()]
                    self.save_now()
                except Exception:
                    pass

            for idx in scales:
                scales[idx].configure(command=lambda _v: _now())
            bar = tk.Frame(body, bg=P.get("BG", "#222222"))
            bar.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(12, 0))
            ttk.Button(bar, text="تم", width=10, command=lambda: (_done(), w.destroy())).pack(side="right")
            ttk.Button(bar, text="Reset", width=8,
                       command=lambda: [scales[0].set(34), scales[1].set(32), scales[2].set(50),
                                        scales[3].set(28), _done()]).pack(side="left")
            body.columnconfigure(1, weight=1)
            self._bind_esc_close(w, lambda: (_done(), w.destroy()))

        def _restore_sashes(self):
            try:
                for i, xy in enumerate(self.cfg.get("sash_main") or []):
                    self.pw_main.sash_place(i, int(xy[0]), int(xy[1]))
                for i, xy in enumerate(self.cfg.get("sash_v") or []):
                    self.pw_v.sash_place(i, int(xy[0]), int(xy[1]))
            except Exception:
                pass

        # ---------- البناء
        def _build(self):
            v = self.v
            self.columnconfigure(0, weight=1)
            self.rowconfigure(1, weight=1)
            self.pw_v = tk.PanedWindow(self, orient="vertical", sashwidth=5, bd=0, relief="flat",
                                       bg=self.pal["BG"], sashrelief="flat")
            self.pw_v.grid(row=1, column=0, sticky="nsew", padx=0, pady=(0, 2))
            self.pw_v.bind("<ButtonRelease-1>", lambda e: self.after(80, self._save_sashes))

            top = ttk.Frame(self)
            top.grid(row=0, column=0, sticky="ew", padx=8, pady=(2, 2))
            ttk.Label(top, text="Name:").grid(row=0, column=0, sticky="e", padx=4, pady=3)
            self.cb = ttk.Combobox(top, textvariable=v["printer"], state="readonly", width=40)
            try:
                v["printer"].trace_add("write", lambda *a: self._printer_var_changed())
            except Exception:
                pass
            self.cb.grid(row=0, column=1, sticky="w")
            ttk.Button(top, text="Properties", command=self.open_props).grid(row=0, column=2, padx=6)
            self.btn_refresh = ttk.Button(top, text="Refresh", command=self._refresh_all)
            self.btn_refresh.grid(row=0, column=3)
            try:                       # مفيش رمادي خالص: الصفحة بتطلع بألوانها
                v["gray"].set(False)
            except Exception:
                pass
            cc = ttk.Button(top, text="شهادة", command=self.open_certificate)
            cc.grid(row=0, column=4, padx=6)
            self._tip(cc, "شهادة: تصميم PDF + قايمة أسماء — صفحة لكل اسم، جنب التصميم")
            ce = ttk.Button(top, text="Enhance quality (تحسين جودة)", command=self.open_enhance)
            ce.grid(row=0, column=5, padx=6)
            self._tip(ce, "Scanner-style cleanup for photographed / scanned pages: auto-crop to the paper, "
                          "straighten tilt / perspective, white background, sharper text")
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
            if self._logo_small is not None:
                self.logo_lb = tk.Label(ib, image=self._logo_small, bg=self.pal["BG"], bd=0,
                                        cursor="hand2")
                self.logo_lb.pack(side="left", padx=(0, 8))
                self.logo_lb.bind("<Button-1>", self._logo_fly)
                self._tip(self.logo_lb, "Click the logo")
            b_theme.pack(side="left", padx=2)
            b_gear.pack(side="left", padx=2)
            self.icons = [b_theme, b_gear]
            self._tip(b_theme, "Switch theme")
            self._tip(b_gear, "Settings")

            main = tk.PanedWindow(self.pw_v, orient="horizontal", sashwidth=5, bd=0, relief="flat",
                                  bg=self.pal["BG"], sashrelief="flat")
            main.bind("<ButtonRelease-1>", lambda e: self.after(80, self._save_sashes))
            self.pw_main = main

            # ---- المعاينة
            pv = ttk.LabelFrame(main, text="Preview")
            main.add(pv, stretch="always", minsize=200, padx=2, pady=0)
            pv.rowconfigure(3, weight=1)
            pv.columnconfigure(1, weight=1)
            info = ttk.Frame(pv)
            info.grid(row=0, column=0, columnspan=3, sticky="ew", padx=6)
            self.lb_zoom = ttk.Label(info, text="Zoom:")
            self.lb_paper = ttk.Label(info, text="Paper:")
            self.lb_doc = ttk.Label(pv, text="Document:", wraplength=220, justify="left")
            self.lb_zoom.pack(side="left")
            self.lb_paper.pack(side="right")
            self.lb_doc.grid(row=1, column=0, columnspan=3, sticky="w", padx=6)
            nav = ttk.Frame(pv)
            nav.grid(row=3, column=0, sticky="ns", padx=(6, 2), pady=(2, 2))
            ttk.Button(nav, text="\u25b2", width=2, command=lambda: self.step(-1)).pack(side="top")
            self.slider = tk.Scale(nav, from_=1, to=1, orient="vertical", showvalue=0, bg=self.pal["BG"],
                                   fg=self.pal["FG"], troughcolor=self.pal["TROUGH"], highlightthickness=0, bd=0,
                                   activebackground=self.pal["SEL"], command=lambda x: self.set_page(int(float(x))))
            self.slider.pack(side="top", fill="y", expand=True, pady=2)
            ttk.Button(nav, text="\u25bc", width=2, command=lambda: self.step(1)).pack(side="top")
            self.canvas = tk.Canvas(pv, width=220, height=250, bg=self.pal["CANVAS"],
                                    highlightthickness=0, takefocus=1)
            self.canvas.grid(row=3, column=1, columnspan=2, padx=(2, 6), pady=(2, 2), sticky="nsew")
            self.canvas.bind("<Configure>", lambda e: self.schedule_preview())
            self.canvas.bind("<Up>", lambda e: (self.step(-1), "break")[1])
            self.canvas.bind("<Down>", lambda e: (self.step(1), "break")[1])
            self.canvas.bind("<MouseWheel>", self._pv_wheel)          # العجلة على المعاينة = تكبير
            self.canvas.bind("<Button-4>", lambda e: self._pv_wheel(e, 1))
            self.canvas.bind("<Button-5>", lambda e: self._pv_wheel(e, -1))
            self.canvas.bind("<Double-Button-1>", self._pv_dbl)   # دبل كليك: تكبير للقراية ورجوع
            self.canvas.bind("<ButtonPress-1>", self._pv_pan_start)     # سحب الورقة بالإيد
            self.canvas.bind("<B1-Motion>", self._pv_pan_move)
            self.canvas.bind("<ButtonRelease-1>", self._pv_pan_end)
            self.lb_page = ttk.Label(pv, text="Page 0 of 0")
            self.lb_page.grid(row=4, column=0, columnspan=3, pady=(0, 0))
            self.lb_num = ttk.Label(pv, text="")
            self.lb_num.grid(row=5, column=0, columnspan=3, pady=(0, 2))

            # ---- العمود الأوسط
            mid = ttk.Frame(main)
            main.add(mid, stretch="always", minsize=200, padx=2, pady=0)
            mid.columnconfigure(0, weight=1)

            rg = ttk.LabelFrame(mid, text="Print Range")
            rg.grid(row=0, column=0, sticky="ew")
            rg.columnconfigure(0, weight=1)
            rg.columnconfigure(1, weight=1)
            ttk.Radiobutton(rg, text="Current view", variable=v["range"], value="view").grid(row=0, column=0, sticky="w")
            ttk.Radiobutton(rg, text="Current page", variable=v["range"], value="page").grid(row=0, column=1, sticky="w")
            ttk.Radiobutton(rg, text="All pages", variable=v["range"], value="all").grid(row=1, column=0, sticky="w")
            pf = ttk.Frame(rg)
            pf.grid(row=1, column=1, sticky="w")
            ttk.Radiobutton(pf, text="Pages:", variable=v["range"], value="pages").pack(side="left")
            e = ttk.Entry(pf, textvariable=v["pages_text"], width=14)
            e.pack(side="left", padx=(2, 0))
            for _seq in ("<KeyRelease>", "<Return>", "<KP_Enter>", "<<Paste>>", "<FocusOut>", "<ButtonRelease-1>"):
                try:
                    e.bind(_seq, lambda ev: self._pages_typed())
                except Exception:
                    pass
            try:      # وأي تغيير في الخانة (لزق بالماوس كمان) بيحوّل الراديو على Pages
                v["pages_text"].trace_add("write", lambda *a: self._pages_typed())
            except Exception:
                pass
            ttk.Checkbutton(rg, text="Reverse pages", variable=v["reverse"]).grid(row=2, column=0, sticky="w")
            ttk.Label(rg, text="Sample: 1,5-9,12").grid(row=2, column=1, sticky="w")
            ttk.Label(rg, text="المدى على صفحات الملف نفسه: البوكلت و٢/٤ في الصفحة بيترتبوا بعده",
                      foreground="#7a7a7a", wraplength=230).grid(row=4, column=0, columnspan=2,
                                                                 sticky="w", pady=(2, 0))
            ttk.Label(rg, text="Subset:").grid(row=3, column=0, sticky="e", pady=3)
            ttk.Combobox(rg, textvariable=v["subset"], values=list(SUBSETS), state="readonly",
                         width=20).grid(row=3, column=1, sticky="w")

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
                                          ("Custom scale", "custom"))):
                ttk.Radiobutton(f, text=t, variable=v["scale_mode"], value=val).grid(row=i, column=0, sticky="w")
            ttk.Entry(f, textvariable=v["custom_pct"], width=6).grid(row=2, column=1, sticky="w")
            ttk.Label(f, text="%").grid(row=2, column=2, sticky="w")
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
            ttk.Label(f, text="Gap:").grid(row=2, column=0, sticky="e", pady=3)
            ttk.Entry(f, textvariable=v["multi_gap"], width=6).grid(row=2, column=1, sticky="w")
            ttk.Label(f, text="mm").grid(row=2, column=2, sticky="w")
            ttk.Checkbutton(f, text="Print Page Border", variable=v["multi_border"]).grid(row=3, column=0, columnspan=2, sticky="w")
            self.panels["multi"] = f
            f = ttk.Frame(self.hf)
            ttk.Label(f, text="Binding:").grid(row=0, column=0, sticky="e", pady=3)
            ttk.Combobox(f, textvariable=v["bind"], values=["Left", "Right"], state="readonly",
                         width=10).grid(row=0, column=1, sticky="w")
            ttk.Label(f, text="Booklet subset:").grid(row=1, column=0, sticky="e", pady=3)
            ttk.Combobox(f, textvariable=v["booklet_sub"], values=list(BOOKS), state="readonly",
                         width=18).grid(row=1, column=1, sticky="w")
            ttk.Label(f, text="(duplex uses flip on short edge)").grid(row=2, column=0, columnspan=2, sticky="w")
            self.panels["booklet"] = f
            for p in self.panels.values():
                p.grid(row=0, column=0, sticky="w")
            dpf = ttk.Frame(ph)
            dpf.grid(row=2, column=0, sticky="ew", padx=4, pady=(0, 4))
            d1 = ttk.Frame(dpf)
            d1.grid(row=0, column=0, sticky="w")
            ttk.Checkbutton(d1, text="Print on both sides", variable=v["duplex"]).pack(side="left")
            self.rb_flip_long = ttk.Radiobutton(d1, text="long edge", variable=v["flip"], value="long")
            self.rb_flip_long.pack(side="left", padx=(10, 0))
            self.rb_flip_short = ttk.Radiobutton(d1, text="short edge", variable=v["flip"], value="short")
            self.rb_flip_short.pack(side="left", padx=(6, 0))
            d2 = ttk.Frame(dpf)
            d2.grid(row=1, column=0, sticky="w", pady=(3, 0))
            ttk.Label(d2, text="Orientation:").pack(side="left")
            ttk.Combobox(d2, textvariable=v["orient"], values=list(ORIENTS), state="readonly",
                         width=14).pack(side="left", padx=(2, 12))
            ttk.Label(d2, text="Print what:").pack(side="left")
            ttk.Combobox(d2, textvariable=v["what"], values=list(WHATS), state="readonly",
                         width=16).pack(side="left", padx=(2, 0))

            # ---- العمود الأيمن
            rt = ttk.Frame(main)
            main.add(rt, stretch="always", minsize=240, padx=2, pady=0)
            rt.columnconfigure(0, weight=1)
            rt.rowconfigure(0, weight=1)

            fl = ttk.LabelFrame(rt, text="Files  (PDF, images, Word, Excel, PowerPoint)")
            fl.grid(row=0, column=0, sticky="nsew")
            fl.columnconfigure(0, weight=1)
            fl.rowconfigure(1, weight=1)
            tbar = ttk.Frame(fl)
            tbar.grid(row=0, column=0, columnspan=3, sticky="w", padx=4, pady=(2, 0))
            self.btn_groups = Chip(fl, text="Groups \u25be", pal=self.pal, padx=9, pady=4,
                                   command=self.toggle_file_groups)
            self.btn_groups.grid(row=0, column=3, sticky="e", padx=(0, 6), pady=(2, 0))
            self._tip(self.btn_groups, "جروبات ملفات: احفظ مجموعة PDFs باسم، ودوس عليها تنزل في اللسته على طول")
            self._tbar = tbar
            self._tb = {
                "number": Chip(tbar, text="#  Num", variable=v["number"], pal=self.pal),
                "smart": Chip(tbar, text="\u26a1 Smart", variable=v["smart"], pal=self.pal),
                "sizes": Chip(tbar, text="Sizes", pal=self.pal, command=self.open_sizes),
                "crop": Chip(tbar, text="Crop", pal=self.pal, command=self.open_margins),
                "merge": Chip(tbar, text="Merge", pal=self.pal, command=self.open_merge),
                "price": Chip(tbar, text="Price", pal=self.pal, command=self.open_price),
                "red": Chip(tbar, text="أحمر", pal=self.pal, command=self.red_convert),
                "tray": Chip(tbar, text="أول ورقة من درج", variable=v["tray_split"], pal=self.pal),
            }
            self._tip(self._tb["number"], "Add page numbers (bottom center) to files that are not numbered yet")
            self._tip(self._tb["smart"], "Smart print - شغّلها وإطفيها من هنا. وهي شغالة: السلايدات ٢ أو ٤ في الصفحة، "
                                         "والمستندات طول ووش وضهر، والكل بيطبع من دوسة Print واحدة")
            self._tip(self._tb["sizes"], "غيّر مقاس صفحات الملفات لمقاس تختاره (أو تضيف مقاس جديد) واحفظها كملفات جديدة")
            self._tip(self._tb["crop"], "زوّد مساحة فاضية حوالين الصفحات: فوق / تحت / شمال / يمين، لكل الصفحات أو الفردية أو الزوجية")
            self._tip(self._tb["merge"], "Merge PDF / Word / Excel / PowerPoint / photos into ONE PDF, ordered by file number (1, 2, 3 ...)")
            self._tip(self._tb["price"], "Price calculator: sheet price x pages (single / double sides / 2 slides / 4 slides) "
                                          "/ booklet = flat price per booklet")
            self._tip(self._tb["red"], "أحمر: يحوّل الأسود في الملفات المختارة (أو كل الملفات) لماجنتا صريح، "
                                       "ويحفظ نسخة <الاسم>_red.pdf جنب كل ملف ويضيفها للقايمة. الأصل ما بيتغيّرش")
            self._tip(self._tb["tray"], "أول ورقة من درج، وباقي الملف من درج تاني، على نفس المكنة. "
                                         "دوس بالزر اليمين عشان تختار الدرجات")
            try:
                self._tb["tray"].bind("<Button-3>", lambda e: self.open_trays())
            except Exception:
                pass
            try:                      # الزرار بيتصرف بنفسه: مش بيشتغل قبل ما الدرجات تتحدد
                self._tb["tray"].invoke = self._tray_click
            except Exception:
                pass
            _order = self.cfg.get("tb_order")
            if not isinstance(_order, list):
                _order = list(TB_DEFAULT)
            else:
                # الترتيب اللي ظبطه بنفسه بيفضل زي ما هو، وأي زرار جديد (زي «أحمر»)
                # يتحط في مكانه من ترتيب TB_DEFAULT من غير ما الترتيب المحفوظ يتلغي.
                _order = [k for k in _order if k in self._tb]
                _order = list(dict.fromkeys(_order))
                for _i, _k in enumerate(TB_DEFAULT):
                    if _k in _order:
                        continue
                    _pos = 0
                    for _j in range(_i - 1, -1, -1):
                        if TB_DEFAULT[_j] in _order:
                            _pos = _order.index(TB_DEFAULT[_j]) + 1
                            break
                    _order.insert(_pos, _k)
                if sorted(_order) != sorted(self._tb):
                    _order = list(TB_DEFAULT)
            self._tb_order = _order
            self.chips = [w for w in self._tb.values()] + [self.btn_groups]
            self._tb_pack()
            try:
                tbar.bind("<Configure>", lambda e: self._tb_pack())
            except Exception:
                pass
            for _k, _w in self._tb.items():
                # بنشيل ربط الزرار نفسه الأول، عشان السحب ميفتحش النافذة في نفس اللحظة
                try:
                    _w.unbind("<ButtonRelease-1>")
                except Exception:
                    pass
                _w.bind("<ButtonPress-1>", lambda e, k=_k: self._tb_press(k, e))
                _w.bind("<B1-Motion>", lambda e, k=_k: self._tb_drag(k, e))
                _w.bind("<ButtonRelease-1>", lambda e, k=_k: self._tb_release(k, e))
            lbf = ttk.Frame(fl)
            lbf.grid(row=1, column=0, columnspan=5, sticky="nsew", padx=4, pady=4)
            self._ft = True
            try:
                self.lb_files = FileTable(lbf, height=20)
                try:                      # سحب ملف على خانة Pages
                    self.lb_files._drop_check = self._over_split_pages
                    self.lb_files._on_drag_out = self._drop_on_pages
                    self.lb_files._on_done = self._toggle_done
                except Exception:
                    pass
            except Exception:
                self._ft = False
                self.lb_files = tk.Listbox(lbf, height=3, exportselection=False, selectmode="extended")
            if not self._ft:
                sbar = ttk.Scrollbar(lbf, orient="vertical", command=self.lb_files.yview)
                self.lb_files.config(yscrollcommand=sbar.set)
                sbar.pack(side="right", fill="y")
            self.lb_files.pack(side="left", fill="both", expand=True)
            try:
                self.lb_files._on_move = self._move_file
                self.lb_files._on_copy_change = self._on_copy_change
                self.lb_files._on_kind = self._kind_menu
                self.lb_files._on_kind_pick = self._set_kind      # اختيار T / S / B من اللافته
            except Exception:
                pass
            try:
                self.lb_files.cv.bind("<Delete>", self._on_delete_key)
                self.lb_files.cv.bind("<Up>", self._file_key_move)
                self.lb_files.cv.bind("<Down>", self._file_key_move)
            except Exception:
                pass
            self.lb_files.bind("<<ListboxSelect>>", self._on_file_select)
            self.lb_files.bind("<Double-Button-1>", self._on_file_dblclick)
            # زراير الملفات: كل الزراير تفضل جوه اللافته على أي عرض نافذة. لو المكان ضاق،
            # آخر زرار ينزل سطر جديد بدل ما يخرج بره اللافته ويختفي (Clear).
            self._fb = ttk.Frame(fl, height=28)
            self._fb.grid(row=2, column=0, columnspan=5, sticky="ew", padx=2, pady=(0, 4))
            try:
                self._fb.grid_propagate(False)    # عرضه من اللافته، مش من عرض الزراير
            except Exception:
                pass
            self._fb_btns = [
                ttk.Button(self._fb, text="Add Files", command=self.add_files, width=10),
                ttk.Button(self._fb, text="Add Folder", command=self.add_folder, width=10),
                ttk.Button(self._fb, text="Remove", command=self.remove_sel, width=10),
                ttk.Button(self._fb, text="Clear", command=self.clear, width=10),
            ]
            self._fb_sig = None
            self._fb.bind("<Configure>", self._flow_file_buttons)
            self.after(150, self._flow_file_buttons)
            self.lb_total = ttk.Label(fl, text="Total: 0 pages in 0 files")
            self.lb_total.grid(row=3, column=0, columnspan=5, sticky="w", padx=6, pady=(0, 4))
            # شريط الشغل في الخلفية: بيظهر لما نضيف ملفات أو نعدّ صفحات أو نحول Office
            self._busy_reasons, self._busy_txt = set(), ""
            self._printers_loading = False
            self._busy_on = False
            self._count_left = self._count_total = 0
            self._office_left = self._office_total = 0
            self._counting = set()
            self._busy_box = ttk.Frame(fl)
            self._busy_box.grid(row=4, column=0, columnspan=5, sticky="w", padx=6, pady=(0, 4))
            self._busy_lbl = ttk.Label(self._busy_box, text="")
            self._busy_lbl.pack(side="left", padx=(0, 8))
            self._busy_bar = ttk.Progressbar(self._busy_box, length=120, mode="indeterminate")
            self._busy_bar.pack(side="left")
            self._busy_box.grid_remove()

            v["autorotate"].set(True)      # شغالين دايمًا ومخفيين
            v["autocenter"].set(True)

            self.pw_v.add(main, stretch="always", minsize=240)

            # ---- الطابعات (مربعات جنب بعض) + خيارات التوزيع
            pr = ttk.LabelFrame(self.pw_v, text="Printers    (click = select one  ·  Ctrl+click = add / remove  ·  "
                                           "double-click = properties  ·  right-click = menu / Delete  ·  "
                                           "hover + Delete key = remove)")
            self.pw_v.add(pr, stretch="never", minsize=112, padx=2, pady=1)
            pr.columnconfigure(0, weight=1)
            h1 = ttk.Frame(pr)
            h1.grid(row=0, column=0, sticky="ew", padx=4, pady=(2, 0))
            ttk.Label(h1, text="Group:").pack(side="left")
            self.cb_group = ttk.Combobox(h1, textvariable=self.v_group, values=sorted(self.groups),
                                         state="readonly", width=22)
            self.cb_group.pack(side="left", padx=4)
            self.cb_group.bind("<<ComboboxSelected>>", lambda e: self._apply_group())
            ttk.Button(h1, text="Save selection as group", command=self._save_group).pack(side="left", padx=2)
            ttk.Button(h1, text="Delete group", command=self._delete_group).pack(side="left", padx=2)
            bt_props = ttk.Button(h1, text="\u2699  Printer settings", command=self.group_props)
            bt_props.pack(side="left", padx=(10, 2))
            bt_props.bind("<Button-3>", self._props_menu)
            self._tip(bt_props, "إعدادات الطابعة: بيسألك مرة واحدة إعدادات أي مكنة تفتح، وبعد كده بيفتح نفسها "
                                "على طول، وأي تعديل بيتطبق على كل المكن. (كليك يمين = تغيير المكنة)")
            ttk.Button(h1, text="Add printer...", command=self._add_printers).pack(side="right", padx=2)
            ttk.Button(h1, text="Clear selection", command=self._clear_tiles).pack(side="right", padx=2)
            ttk.Button(h1, text="Select all printers", command=self._select_all_tiles).pack(side="right", padx=2)
            h2 = ttk.Frame(pr)
            h2.grid(row=1, column=0, sticky="ew", padx=4, pady=(2, 0))
            ttk.Label(h2, text="Split by:").pack(side="left")
            ttk.Radiobutton(h2, text="Files (each file to one printer)", variable=v["split"], value="files").pack(side="left", padx=4)
            self.rb_split_pages = ttk.Radiobutton(h2, text="Pages (split each file across the printers)", variable=v["split"], value="pages")
            self.rb_split_pages.pack(side="left", padx=4)
            self._tip(self.rb_split_pages, "الخيار ده بيتقفل لما يبقى في القايمة أكتر من ملف، لأن تقسيم صفحات كل ملف مع مجموعة ملفات بيبوّظ الشغل.")
            self.rb_split_all = ttk.Radiobutton(h2, text="Full copy on every printer", variable=v["split"], value="all")
            try:      # لو رجع Files/Full copy بإيده: الوضع المؤقت بتاع Pages يتشال
                v["split"].trace_add("write", lambda *a: self._on_split_change())
            except Exception:
                pass
            self.rb_split_all.pack(side="left", padx=4)
            self._tip(self.rb_split_all, "كل مكنة تطبع نسخة كاملة من كل ملف. الخيار ده بيتقفل بس لما أعداد النسخ تختلف بين الملفات "
                                         "(واحد عايز ٢ وواحد ٣…)، عشان ميتطبعش عدد غلط على كل مكنة. لو كل الملفات نفس العدد — ١ أو ٢ أو ٣ — "
                                         "أو فيه ملف واحد بس، الخيار بيشتغل عادي.")
            ttk.Button(h2, text="Show distribution plan", command=self.show_plan).pack(side="right", padx=2)
            self.tile_area = tk.Frame(pr, bg=self.pal["BG"], height=30)
            self.tile_area.grid(row=2, column=0, sticky="ew", padx=2, pady=(1, 2))
            self.tile_area.bind("<Configure>", lambda e: self.relayout_tiles())

            # ---- أسفل: التقرير الحي (جدول) + السجل + الأزرار
            bt = ttk.Frame(self.pw_v)
            self.pw_v.add(bt, stretch="always", minsize=170, padx=2, pady=1)
            bt.columnconfigure(0, weight=1)
            bt.rowconfigure(0, weight=1)
            self.nb = ttk.Notebook(bt)
            self.nb.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
            self.report = ReportPanel(self.nb, self)
            self.nb.add(self.report, text="Live report")
            lg = ttk.Frame(self.nb)
            lg.columnconfigure(0, weight=1)
            lg.rowconfigure(0, weight=1)
            self.log = tk.Listbox(lg, height=4)
            lsb = ttk.Scrollbar(lg, orient="vertical", command=self.log.yview)
            self.log.configure(yscrollcommand=lsb.set)
            self.log.grid(row=0, column=0, sticky="nsew")
            lsb.grid(row=0, column=1, sticky="ns")
            self.nb.add(lg, text="Log")
            side = ttk.Frame(bt, width=132)
            side.grid(row=0, column=1, sticky="nsew")
            side.grid_propagate(False)
            self.btn_print = ttk.Button(side, text="OK  (Print)", style="Go.TButton", width=14, command=self.on_print)
            self.btn_print.pack(fill="x", pady=(2, 6))
            ttk.Button(side, text="Stop", width=14, command=self.on_stop).pack(fill="x", pady=2)
            ttk.Button(side, text="Performance", width=14, command=self.open_perf).pack(fill="x", pady=2)
            ttk.Button(side, text="Close", width=14, command=self.on_close).pack(fill="x", pady=2)

        # ---------- شريط زراير الملفات: سحب الزرار يمين وشمال
        def _tb_pack(self, force=False):
            """زراير الملفات: صف واحد، ولو المساحة ضيقة بيلفّوا على سطرين."""
            f = getattr(self, "_tbar", None)
            if f is None:
                return
            try:
                avail = f.winfo_width()
            except Exception:
                avail = 0
            if avail <= 1:
                avail = 460
            if not force and getattr(self, "_tb_last", None) is not None \
                    and abs(self._tb_last - avail) < 8:
                return
            self._tb_last = avail
            for k in self._tb_order:
                w = self._tb.get(k)
                if w is None:
                    continue
                try:
                    w.grid_forget()
                except Exception:
                    pass
                try:
                    w.pack_forget()
                except Exception:
                    pass
            items = [(k, self._tb.get(k)) for k in self._tb_order]
            items = [(k, w) for k, w in items if w is not None]
            if not items:
                return
            try:
                wmax = max(max(56, w.winfo_reqwidth()) for _, w in items)
            except Exception:
                wmax = 80
            gap = 4
            # سطرين بالكتير: نص الزراير فوق ونصهم تحت
            cols = max(1, (len(items) + 1) // 2)
            for c in range(4):
                try:
                    f.columnconfigure(c, weight=(1 if c < cols else 0),
                                      uniform=("tbg" if c < cols else ""))
                except Exception:
                    pass
            for i, (k, w) in enumerate(items):
                r, c = divmod(i, cols)
                w.grid(row=r, column=c, sticky="nsew", padx=gap // 2, pady=2)

        def _tb_press(self, k, e):
            self._tb_state = {"key": k, "x": e.x_root, "moved": False}
            return "break"

        def _tb_drag(self, k, e):
            st = getattr(self, "_tb_state", None)
            if not st or st.get("key") != k:
                return "break"
            if not st["moved"] and abs(e.x_root - st["x"]) < 8:
                return "break"
            st["moved"] = True
            self._tb_slide(k, e.x_root)
            return "break"

        def _tb_slide(self, k, x_root):
            try:
                x = x_root - self._tbar.winfo_rootx()
                order = list(self._tb_order)
                i = order.index(k)
                tgt, hit = i, False
                for j, key in enumerate(order):
                    w = self._tb[key]
                    if not w.winfo_ismapped():
                        continue
                    if w.winfo_x() <= x <= w.winfo_x() + w.winfo_width():
                        tgt, hit = j, True
                        break
                if not hit:
                    last, first = self._tb[order[-1]], self._tb[order[0]]
                    if x > last.winfo_x() + last.winfo_width():
                        tgt = len(order) - 1
                    elif x < first.winfo_x():
                        tgt = 0
                if tgt != i:
                    order.pop(i)
                    order.insert(tgt, k)
                    self._tb_order = order
                    self._tb_pack(force=True)
            except Exception:
                pass

        def _tb_release(self, k, e):
            st = getattr(self, "_tb_state", None)
            self._tb_state = None
            if st and st.get("key") == k:
                if st["moved"]:
                    try:
                        self.save_now()
                    except Exception:
                        pass
                else:
                    try:
                        self._tb[k].invoke()
                    except Exception:
                        pass
            return "break"


        def _show_handling(self):
            try:
                if self.v["handling"].get() == "booklet":
                    if not self.v["duplex"].get():
                        if "duplex" in getattr(self, "_manual", ()):
                            # هو قافل الوجهين بإيده: اختياره يمشي، بس البوكلت محتاج وجهين
                            self.log.insert("end", "Booklet: two-sided is off because you turned it off. "
                                                   "A booklet needs two-sided - turn it back on for a proper booklet.\n")
                            self.log.yview_moveto(1)
                        else:
                            self._set_auto("duplex", True)      # البوكلت من غير وجهين مفيش
                    if "flip" not in getattr(self, "_manual", ()):
                        self._set_auto("flip", "short")
                    self.rb_flip_long.state(["disabled"])
                    self.rb_flip_short.state(["disabled"])
                elif self.v["handling"].get() == "scale":
                    # تكست: البرنامج قاراها تكست، فالقَلب على الحرف الطويل — إلا لو هو اختار بنفسه
                    if "flip" not in getattr(self, "_manual", ()):
                        self._set_auto("flip", "long")
                    self.rb_flip_long.state(["!disabled"])
                    self.rb_flip_short.state(["disabled"])
                else:
                    self.rb_flip_long.state(["!disabled"])
                    self.rb_flip_short.state(["!disabled"])
            except Exception:
                pass
            for k, p in self.panels.items():
                if k == self.v["handling"].get():
                    p.grid()
                else:
                    p.grid_remove()

        # ---------- الطابعات (مربعات)
        def load_printers(self, wait=False):
            """يقرا المكن من ويندوز. القراية نفسها في الخلفية: أول ثانية في البرنامج ما تتعلقش،
            ولو ويندوز اتأخر (PowerShell مرفوض أو مكنة شبكة مش بترد) الشاشة تفضل شغالة والمكن يوصل لما يوصل."""
            if getattr(self, "_printers_loading", False) and not wait:
                return
            self._printers_loading = True

            def work():
                notes = []
                try:
                    names = list_printers(notes)
                except Exception as e:
                    names = []
                    notes.append("%r" % (e,))
                try:
                    dp = default_printer()
                except Exception:
                    dp = ""
                self.q.put(("printers", names, dp, notes))

            try:
                threading.Thread(target=work, daemon=True, name="printers").start()
            except Exception:                  # لو الخيط ما اشتغلش: الطريق القديم
                self._printers_loading = False
                self._apply_printers(list_printers([]), "", [])

        def _apply_printers(self, names, dp="", notes=()):
            """يرسم اللي الخلفية لقيته: المربعات والقايمة والمكنة المختارة (على خيط الواجهة)."""
            self._printers_loading = False
            notes = list(notes or ())
            self.all_printers = list(names or [])
            _hk = hidden_set(self.hidden)
            self.printers = [p for p in self.all_printers if _hidden_key(p) not in _hk]
            order = self.cfg.get("printer_order")
            if isinstance(order, list) and order:
                rank = {n: i for i, n in enumerate(order)}
                self.printers.sort(key=lambda n: rank.get(n, len(rank)))
            self.cb["values"] = self.printers
            cur = self.v["printer"].get()
            self._set_printer_var(cur if cur in self.printers else
                                  (dp if dp in self.printers else (self.printers[0] if self.printers else "")))
            self.sel &= set(self.printers)
            self._build_tiles()
            self.log.insert("end", "Printers found: %d (%d hidden)  [%s]" % (
                len(self.all_printers), len(self.all_printers) - len(self.printers), " | ".join(notes)))
            if not self.all_printers:
                messagebox.showinfo("No printers found", "\n".join(notes))
            elif not self.printers:
                self.log.insert("end", "Your printer list is empty - use 'Add printer...' to bring printers back")

        def _refresh_all(self):
            """زرار Refresh: يعيد رسم البرنامج من اللي في الذاكرة. مفيش أي كلام مع ويندوز هنا.

            مفيش list_printers، ولا PowerShell، ولا CIM، ولا الريجستري، ولا أي عملية بتتولد:
            المكن بيتقرا وقت التشغيل ومن نافذة "Add printer"، حتى لو المكنة جديدة.
            الزرار ده وظيفته يفكّ البرنامج لو علّق، فيعيد رسم كل حاجة من الحالة اللي في الذاكرة.
            """
            t0 = time.time()
            try:
                self.btn_refresh.state(["pressed"])      # الدوسة تبان على طول
                self.update_idletasks()
            except Exception:
                pass
            self._booklet_job_lang = None      # رجوع للافتراضي = دفعة جديدة: سؤال البوكلت يتسأل تاني
            try:
                self._apply_text_defaults()
            except Exception:
                pass
            try:
                self._clear_tiles()
            except Exception:
                pass
            self._repaint_all()                # القايمة والمربعات والمعاينة واللافتات، من الذاكرة
            try:
                self.after(140, lambda: self.btn_refresh.state(["!pressed"]))
            except Exception:
                pass
            try:
                self.log.insert("end", "Refreshed  %s  (%d ms)\n" % (
                    time.strftime("%H:%M:%S"), int(round((time.time() - t0) * 1000.0))))
                self.log.yview_moveto(1)
            except Exception:
                pass

        def _repaint_all(self):
            """إعادة رسم كل حاجة من اللي في الذاكرة: مفيش أي قراية من برّه ومفيش أي عملية."""
            for name in ("_apply_list", "_update_total", "_mark_pages_chip", "_sync_copy_rule"):
                fn = getattr(self, name, None)
                if fn is None:
                    continue
                try:
                    fn()
                except Exception:
                    pass
            tiles = list(getattr(self, "tiles", {}) or {})
            if tiles != list(getattr(self, "printers", []) or []):
                try:                      # المربعات مش مطابقة للمكن اللي في الذاكرة: تتبني من جديد
                    self._build_tiles()
                except Exception:
                    pass
            else:
                for n in tiles:
                    try:
                        self.paint_tile(n)
                    except Exception:
                        pass
                    try:
                        self.tiles[n]["lb"].config(text=self._tile_text(n))
                    except Exception:
                        pass
            try:
                self.refresh_preview()     # من كاش المعاينة اللي في الذاكرة
            except Exception:
                pass
            try:
                self.update_idletasks()
            except Exception:
                pass

        def _tile_text(self, n):
            t = self.tiles[n]
            disp = self.aliases.get(n) or n
            shown = disp if len(disp) <= 24 else disp[:23] + "…"
            return shown + ("   " + t["status"] if t["status"] else "")

        def _build_tiles(self):
            P = self.pal
            self._hover_tile = None
            for t in self.tiles.values():
                t["f"].destroy()
            self.tiles = {}
            isz = max(16, int(19 * SIZES[self.size_name] / 9.0))
            import tkinter.font as _tkf
            tfont = _tkf.nametofont("TkDefaultFont").copy()
            tfont.configure(size=abs(int(tfont.cget("size") or 9)), weight="bold")
            self._tile_font = tfont
            for name in self.printers:
                f = tk.Frame(self.tile_area, bg=P["TILE"], cursor="hand2", highlightthickness=1,
                             highlightbackground=P["TILEBORDER"], highlightcolor=P["TILEBORDER"])
                cv = tk.Canvas(f, width=isz, height=int(isz * 0.75), bg=P["TILE"], highlightthickness=0)
                cv.pack(side="left", padx=(7, 4), pady=5)
                lb = tk.Label(f, text="", bg=P["TILE"], fg=P["FG"], padx=0, pady=4, font=tfont)
                lb.pack(side="left", padx=(0, 10))
                self.tiles[name] = dict(f=f, cv=cv, lb=lb, status="")
                lb.config(text=self._tile_text(name))
                for w in (f, cv, lb):
                    w.bind("<Enter>", lambda e, n=name: setattr(self, "_hover_tile", n))
                    w.bind("<Leave>", lambda e: setattr(self, "_hover_tile", None))
                    w.bind("<Button-1>", lambda e, n=name: self._tile_press(e, n))
                    w.bind("<B1-Motion>", self._tile_motion)
                    w.bind("<ButtonRelease-1>", lambda e, n=name: self._tile_release(e, n))
                    w.bind("<Double-Button-1>", lambda e, n=name: self.open_props(n))
                    w.bind("<Button-3>", lambda e, n=name: self._tile_menu(e, n))
                    self._tip(w, name if name not in self.aliases else "%s   (%s)" % (self.aliases[name], name))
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
                if text:
                    self.after(4000, lambda n=n, text=text: self._expire_status(n, text))

        def _expire_status(self, n, text):
            """النص اللي جنب اسم المكنة يختفي لوحده بعد ثواني، ولو لسه في طباعة شغالة يستنى لحد ما تخلص."""
            t = self.tiles.get(n)
            if not t or t.get("status") != text:
                return
            if getattr(self, "_jobs", 0):
                self.after(2000, lambda: self._expire_status(n, text))
                return
            self.set_tile_status(n, "")

        # ---------- إعادة تسمية الزراير والخانات (كليك يمين)
        def _setup_renaming(self):
            skip = {self.lb_zoom, self.lb_doc, self.lb_paper, self.lb_page, self.lb_num, self.lb_total}
            self._renamable_tabs = {}
            classes = ("TButton", "TCheckbutton", "TRadiobutton", "TLabelframe", "TLabel",
                       "Button", "Checkbutton", "Radiobutton", "Label", "Labelframe")
            for w in self._walk(self):
                cls = w.winfo_class()
                if cls == "TNotebook":          # أسماء التابات
                    self._setup_tabs(w)
                    continue
                if cls not in classes or w in skip:
                    continue
                try:
                    if w.bind("<Button-3>"):     # عنده كليك يمين بتاعه (مكنة/ملف/جروب)
                        continue
                except Exception:
                    pass
                try:
                    text = str(w.cget("text"))
                except tk.TclError:
                    continue
                if not text.strip():
                    continue
                try:
                    width = int(w.cget("width") or 0)
                except Exception:
                    width = 0
                key = cls + ":" + text
                path = str(w)
                self._renamable[path] = dict(w=w, key=key, orig=text, width=width)
                if key in self.labels:
                    self._set_label(path, self.labels[key])
                w.bind("<Button-3>", lambda e, p=path: self._label_menu(e, p), add="+")

        def _setup_tabs(self, nb):
            try:
                for tab in nb.tabs():
                    cur = str(nb.tab(tab, "text"))
                    key = "TNotebook:" + cur
                    self._renamable_tabs[(str(nb), tab)] = dict(nb=nb, tab=tab, key=key, orig=cur)
                    if key in self.labels:
                        nb.tab(tab, text=self.labels[key])
            except Exception:
                pass
            try:
                nb.bind("<Button-3>", lambda e, n=nb: self._tab_menu(e, n), add="+")
            except Exception:
                pass

        def _tab_menu(self, e, nb):
            try:
                el = str(nb.identify(e.x, e.y))
                if not el.startswith("tab"):
                    return
                cur = str(nb.tab(el, "text"))
            except Exception:
                return
            info = self._renamable_tabs.get((str(nb), el))
            orig = info["orig"] if info else cur
            new = simpledialog.askstring("Rename", "New name (write it in Arabic or anything you like):",
                                         initialvalue=cur, parent=self)
            if new is None:
                return
            new = new.strip()
            if not new or new == orig:
                self.labels.pop("TNotebook:" + cur, None)
                self.labels.pop("TNotebook:" + orig, None)
                nb.tab(el, text=orig)
                if info:
                    info["key"] = "TNotebook:" + orig
            else:
                self.labels["TNotebook:" + orig] = new
                nb.tab(el, text=new)
                if info:
                    info["key"] = "TNotebook:" + orig
            self.save_now()

        def _set_label(self, path, text):
            info = self._renamable[path]
            w = info["w"]
            w.config(text=text)
            if info["width"] and w.winfo_class() in ("TButton", "TCheckbutton", "TRadiobutton"):
                try:
                    w.config(width=max(info["width"], len(text)))
                except tk.TclError:
                    pass

        def _label_menu(self, e, path):
            info = self._renamable.get(path)
            if not info:
                return
            m = tk.Menu(self, tearoff=0)
            m.add_command(label="Rename...", command=lambda: self._rename_label(path))
            if info["key"] in self.labels:
                m.add_command(label="Reset to original name", command=lambda: self._reset_label(path))
            try:
                m.tk_popup(e.x_root, e.y_root)
            finally:
                m.grab_release()

        def _rename_label(self, path):
            info = self._renamable[path]
            new = simpledialog.askstring("Rename", "New name (write it in Arabic or anything you like):",
                                         initialvalue=str(info["w"].cget("text")), parent=self)
            if new is None:
                return
            new = new.strip()
            if not new or new == info["orig"]:
                self._reset_label(path)
                return
            self.labels[info["key"]] = new
            for p, i in self._renamable.items():
                if i["key"] == info["key"]:
                    self._set_label(p, new)
            self.save_now()

        def _reset_label(self, path):
            key = self._renamable[path]["key"]
            self.labels.pop(key, None)
            for i in self._renamable.values():
                if i["key"] == key:
                    i["w"].config(text=i["orig"])
                    if i["width"] and i["w"].winfo_class() in ("TButton", "TCheckbutton", "TRadiobutton"):
                        try:
                            i["w"].config(width=i["width"])
                        except tk.TclError:
                            pass
            self.save_now()

        def _rename_printer(self, n):
            new = simpledialog.askstring("Rename printer", "Name to show for this printer:\n(%s)" % n,
                                         initialvalue=self.aliases.get(n, n), parent=self)
            if new is None:
                return
            new = new.strip()
            if not new or new == n:
                self.aliases.pop(n, None)
            else:
                self.aliases[n] = new
            self._build_tiles()
            self.save_now()

        def _reset_printer_name(self, n):
            self.aliases.pop(n, None)
            self._build_tiles()
            self.save_now()

        def _tile_menu(self, e, n):
            m = tk.Menu(self, tearoff=0)
            m.add_command(label="Select / unselect", command=lambda: self.toggle_tile(n))
            m.add_command(label="Properties...", command=lambda: self.open_props(n))
            m.add_command(label="Rename...", command=lambda: self._rename_printer(n))
            m.add_command(label="IP...", command=lambda: self._ask_printer_ip(n))
            if n in self.aliases:
                m.add_command(label="Reset name", command=lambda: self._reset_printer_name(n))
            m.add_separator()
            m.add_command(label="Delete", command=lambda: self._remove_printers([n]))
            try:
                m.tk_popup(e.x_root, e.y_root)
            finally:
                m.grab_release()

        def _reload_visible(self):
            _hk = hidden_set(self.hidden)
            self.printers = [p for p in self.all_printers if _hidden_key(p) not in _hk]
            self.cb["values"] = self.printers
            cur, dp = self.v["printer"].get(), default_printer()
            if cur not in self.printers:
                self._set_printer_var(dp if dp in self.printers else (self.printers[0] if self.printers else ""))
            self.sel &= set(self.printers)
            self._build_tiles()

        def _remove_printers(self, names):
            names = [n for n in names if n in self.printers]
            if not names:
                return
            self.hidden |= set(names)
            self._reload_visible()
            self.save_now()
            self.log.insert("end", "Removed from your list: " + ", ".join(names) + "   (bring back with 'Add printer...')")

        def _add_printers(self):
            _hk = hidden_set(self.hidden)
            avail = [p for p in self.all_printers if _hidden_key(p) in _hk]
            if not avail:
                messagebox.showinfo("Add printer", "Every installed printer is already in your list.")
                return
            P = self.pal
            d = tk.Toplevel(self)
            d.title("Add printers")
            d.configure(bg=P["BG"])
            d.transient(self)
            self._bind_esc_close(d)
            fr = ttk.Frame(d, padding=12)
            fr.pack(fill="both", expand=True)
            ttk.Label(fr, text="Pick the printers to bring back to your list:").pack(anchor="w")
            lb = tk.Listbox(fr, selectmode="extended", exportselection=False, width=46,
                            height=min(12, len(avail)))
            for p in avail:
                lb.insert("end", p)
            lb.pack(fill="both", expand=True, pady=8)

            def add(names):
                self.hidden -= set(names)
                self._reload_visible()
                self.save_now()
                d.destroy()
            bf = ttk.Frame(fr)
            bf.pack(anchor="e")
            ttk.Button(bf, text="Add selected", command=lambda: add([lb.get(i) for i in lb.curselection()])).pack(side="left", padx=3)
            ttk.Button(bf, text="Add all", command=lambda: add(avail)).pack(side="left", padx=3)
            ttk.Button(bf, text="Close", command=d.destroy).pack(side="left", padx=3)

        def _prime_counters(self):
            """يقرا عدّاد كل مكنة في الخلفية عشان يبقى عندنا أساس نقيس عليه."""
            for p in list(self.printers):
                try:
                    h = printer_host(p)
                    if h:
                        v = snmp_pages_any(h)
                        if v is not None:
                            SNMP_BASE[p] = v
                except Exception:
                    pass

        def toggle_tile(self, n):
            if n in self.sel:
                self.sel.discard(n)
            else:
                self.sel.add(n)
            self._sel_changed()

        def _sel_changed(self):
            """بعد أي تغيير في الاختيار: البطاقات تتحدّث، والاختيار يتسجل (بحفظ مؤجل للدوس السريع)."""
            for m in self.tiles:
                try:
                    self.paint_tile(m)
                except Exception:
                    pass
            try:
                old = getattr(self, "_sel_save", None)
                if old is not None:
                    self.after_cancel(old)
            except Exception:
                pass
            try:
                self._sel_save = self.after(400, self.save_now)
            except Exception:
                self._sel_save = None

        def _set_printer_var(self, val):
            """تغيير خانة الاسم من الكود نفسه (مش منه): ما نلمسش اختياره."""
            self._sel_sync = True
            try:
                self.v["printer"].set(val)
            finally:
                self._sel_sync = False

        def _printer_var_changed(self):
            """لو اختار مكنة من خانة الاسم بإيده: تبقى هي الاختيار، زي ما دوس على البطاقة."""
            if getattr(self, "_sel_sync", False):
                return
            try:
                p = self.v["printer"].get()
            except Exception:
                return
            if p and p in self.printers and self.sel != {p}:
                self.sel = {p}
                self._sel_changed()

        def pick_tile(self, n, ctrl=False):
            """دوسة عادية = تعلّم المكنة، ودوسة تانية على واحدة معلّمة = تشيلها.
            من غير Ctrl ومن غير تأكيد — والاختيار اللي بيعمله بإيده هو اللي بيسري."""
            if n in self.sel:
                self.sel.discard(n)
            else:
                self.sel.add(n)
            self._sel_changed()

        def _select_all_tiles(self):
            self.sel = set(self.printers)
            self._sel_changed()

        def _clear_tiles(self):
            self.sel = set()
            for n in self.tiles:
                if self.tiles[n].get("status"):
                    self.set_tile_status(n, "")
            self._sel_changed()

        # ---------- سحب المكنة لترتيبها
        def _tile_press(self, e, n):
            self._drag = {"n": n, "x": e.x_root, "y": e.y_root, "moved": False}

        def _tile_motion(self, e):
            d = getattr(self, "_drag", None)
            if not d:
                return
            if not d["moved"] and (abs(e.x_root - d["x"]) > 8 or abs(e.y_root - d["y"]) > 8):
                d["moved"] = True
                try:
                    self.tile_area.config(cursor="hand2")
                except Exception:
                    pass

        def _tile_release(self, e, n):
            d = getattr(self, "_drag", None)
            self._drag = None
            try:
                self.tile_area.config(cursor="")
            except Exception:
                pass
            if not d:
                return
            if not d["moved"]:
                self.focus_set()
                try:
                    ctrl = bool(int(getattr(e, "state", 0) or 0) & 0x0004)
                except Exception:
                    ctrl = False
                self.pick_tile(n, ctrl)
                return
            src = d["n"]
            if src not in self.printers or src not in self.tiles:
                return
            try:
                px = e.x_root - self.tile_area.winfo_rootx()
                py = e.y_root - self.tile_area.winfo_rooty()
            except Exception:
                return
            best, bd = None, None
            for m in self.printers:
                if m == src or m not in self.tiles:
                    continue
                fr = self.tiles[m]["f"]
                cx = fr.winfo_x() + fr.winfo_width() / 2.0
                cy = fr.winfo_y() + fr.winfo_height() / 2.0
                dist = (cx - px) ** 2 + (cy - py) ** 2
                if bd is None or dist < bd:
                    bd, best = dist, m
            if best is None:
                return
            self.printers.remove(src)
            self.printers.insert(self.printers.index(best), src)
            self.cb["values"] = self.printers
            self.cfg["printer_order"] = list(self.printers)
            self.save_now()
            self.relayout_tiles(force=True)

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
                gap, x, y, rowh = 10, 0, 0, 0
                for n, (w, h) in zip(names, sizes):
                    if x and x + w > W:
                        x, y, rowh = 0, y + rowh + gap, 0
                    self.tiles[n]["f"].place(x=x, y=y)
                    x += w + gap
                    rowh = max(rowh, h)
                self.tile_area.config(height=y + rowh + 2)
            finally:
                self._laying = False

        def _tray_click(self):
            """الزرار: تشغيل/إطفاء. لو الدرجات مش متحددة، بيفتح شاشة الدرجات وما بيشتغلش."""
            try:
                on = bool(self.v["tray_split"].get())
            except Exception:
                on = False
            if on:
                self.v["tray_split"].set(False)
            elif tray_cfg_ok(self.cfg.get("tray_cfg") or {}):
                self.v["tray_split"].set(True)
            else:
                self.open_trays(then_on=True)
            try:
                self._tb["tray"].draw()
            except Exception:
                pass
            self.save_now()

        def open_trays(self, then_on=False):
            """شاشة الدرجات: أول ورقة / باقي الملف، وكل واحدة ببروبرتيز ولستة درجات المكنة."""
            P = self.pal
            if not HAS_WIN:
                messagebox.showinfo("درجات", "اختيار الدرج بيشتغل على ويندوز، ومع مكنة متعرفة على الجهاز.")
                return False
            printer = self.v["printer"].get() or default_printer()
            if not printer:
                messagebox.showwarning("درجات", "اختار مكنة الأول.")
                return False
            bins = printer_bins(printer)
            if not bins:
                messagebox.showwarning("درجات", "مش قادر أقرا درجات المكنة دي:\n%s" % printer)
                return False
            cur = self.cfg.get("tray_cfg") or {}
            win = tk.Toplevel(self)
            win.title("درجات أول ورقة")
            win.configure(bg=P["BG"])
            win.transient(self)
            win.resizable(False, False)
            try:
                self._bind_esc_close(win)
            except Exception:
                pass
            top = ttk.Frame(win)
            top.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 2))
            ttk.Label(top, text="الدرجات من: %s" % printer).grid(row=0, column=0, sticky="w")
            ttk.Label(top, text="الإعداد ده بيتطبق على كل المكن اللي هتطبع عليها",
                      foreground=MUTED).grid(row=1, column=0, sticky="w", pady=(2, 0))
            body = ttk.Frame(win)
            body.grid(row=1, column=0, sticky="nsew", padx=8, pady=6)
            v1, v2 = tk.StringVar(), tk.StringVar()
            names = [nm for _n, nm in bins]
            num = {nm: n for n, nm in bins}

            def pick(var, binnum):
                for n, nm in bins:
                    if n == binnum:
                        var.set(nm)
                        return True
                return False

            if cur.get("first") is not None:
                try:
                    pick(v1, int(cur["first"]))
                except Exception:
                    pass
            if cur.get("rest") is not None:
                try:
                    pick(v2, int(cur["rest"]))
                except Exception:
                    pass
            if not v1.get():
                v1.set(names[0])
            if not v2.get():
                v2.set(names[min(1, len(names) - 1)])

            def props(var):
                """بروبرتيز: شاشة تعريف المكنة نفسها، وبعدها بناخد الدرج اللي اتختار فيها."""
                try:
                    hp = win32print.OpenPrinter(printer)
                    try:
                        dm2 = win32print.GetPrinter(hp, 2)["pDevMode"]
                        if win32print.DocumentProperties(win.winfo_id(), hp, printer, dm2, dm2, 8 | 2 | 4) == 1:
                            try:
                                pick(var, int(getattr(dm2, "DefaultSource", 0) or 0))
                            except Exception:
                                pass
                    finally:
                        win32print.ClosePrinter(hp)
                except Exception as e:
                    messagebox.showerror("Properties", str(e))

            for i, (title, var) in enumerate((("أول ورقة", v1), ("باقي الملف", v2))):
                f = ttk.LabelFrame(body, text=title)
                f.grid(row=0, column=i, padx=8, pady=6, sticky="nsew")
                ttk.Button(f, text="بروبرتيز", command=lambda v=var: props(v)).grid(
                    row=0, column=0, sticky="ew", padx=10, pady=(8, 4))
                ttk.Combobox(f, textvariable=var, values=names, state="readonly", width=26).grid(
                    row=1, column=0, padx=10, pady=(0, 10))

            def save():
                n1, n2 = num.get(v1.get()), num.get(v2.get())
                if n1 is None or n2 is None:
                    return
                self.cfg["tray_cfg"] = {"printer": printer, "first": int(n1), "first_name": v1.get(),
                                        "rest": int(n2), "rest_name": v2.get()}
                self.save_now()
                win.destroy()
                if then_on:
                    self.v["tray_split"].set(True)
                    try:
                        self._tb["tray"].draw()
                    except Exception:
                        pass

            bf = ttk.Frame(win)
            bf.grid(row=2, column=0, sticky="ew", padx=12, pady=(2, 12))
            ttk.Button(bf, text="حفظ", command=save).pack(side="right")
            ttk.Button(bf, text="إلغاء", command=win.destroy).pack(side="right", padx=(0, 8))
            return False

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

        # ---------- حاسبة السعر (الصفحات ÷ صفحات الورقة × سعر الورقة، بالقرش)
        def open_price(self):
            try:
                if self._price_win is not None and self._price_win.winfo_exists():
                    self._price_win.lift()
                    return
            except tk.TclError:
                pass
            P = self.pal
            win = self._price_win = tk.Toplevel(self)
            win.title("Price calculator  (حساب السعر)")
            win.transient(self)
            win.configure(bg=P["BG"])
            win.minsize(860, 420)
            win.geometry("1020x570")
            self._bind_esc_close(win)
            win.columnconfigure(0, weight=1)
            win.rowconfigure(4, weight=1)
            try:
                copies0 = max(1, int(self.v["copies"].get()))
            except Exception:
                copies0 = 1
            v_copies = tk.StringVar(value=str(copies0))
            v_all = tk.IntVar(value=1)                 # الوضع الافتراضي: وجهين (÷2)
            rowvars, cells, sig, dmode = {}, {}, [None], [1]
            v_pack = tk.StringVar(value="0")          # سعر التغليف: للعرض بس، مش بيتحفظ
            _style = ttk.Style(win)
            # صفوف الجدول خلفيتها بيضا في كل الثيمات، فلون الكتابة والدايرة فيها ثابت غامق
            _row_ink = "#26241f"
            for _sn, _sc in (("R0", "#ffffff"), ("R1", "#eef2f6")):
                try:
                    _style.configure(_sn + ".TLabel", background=_sc, foreground=_row_ink)
                    _style.configure(_sn + ".TRadiobutton", background=_sc, foreground=_row_ink,
                                     indicatorcolor="#ffffff", indicatorbackground="#ffffff")
                except Exception:
                    pass
            kinds_map = {}
            big = tkfont.Font(font=self.f_bold)
            big.configure(size=18)
            COLS = (("File", 0), ("Pages", 1), ("", 2), ("", 3), ("", 4), ("", 5), ("Price (EGP)", 6))

            # ---- فوق: سعر الورقة + النسخ
            top = ttk.Frame(win)
            top.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))
            ttk.Label(top, text="Sheet price  (سعر الورقة):", font=self.f_bold).pack(side="left")
            e_price = ttk.Entry(top, textvariable=self.sheet_price, width=9, justify="center")
            e_price.pack(side="left", padx=6)
            ttk.Label(top, text="EGP  (جنيه)      e.g. 0.50 = 50 piasters").pack(side="left")
            e_cop = ttk.Entry(top, textvariable=v_copies, width=5, justify="center")
            e_cop.pack(side="right", padx=(4, 16))
            ttk.Label(top, text="Copies:").pack(side="right")
            ttk.Checkbutton(top, text="Print price on 1st page  (\u0627\u0644\u0633\u0639\u0631 \u0639\u0644\u0649 \u0623\u0648\u0644 \u0648\u0631\u0642\u0629)",
                            variable=self.price_stamp,
                            command=lambda: (recalc(), self.save_now())).pack(side="right", padx=(0, 18))

            # ---- سطر تاني: سعر البوكلت (مبلغ ثابت للكتيب كله، مهما كان عدد صفحاته)
            bk = ttk.Frame(win)
            bk.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 6))
            ttk.Label(bk, text="Booklet price  (سعر البوكلت):", font=self.f_bold).pack(side="left")
            e_bk = ttk.Entry(bk, textvariable=self.booklet_price, width=6, justify="center")
            e_bk.pack(side="left", padx=6)
            ttk.Label(bk, text="EGP, flat for the whole booklet, any page count  "
                               "(ثابت للكتيب كله مهما كان عدد صفحاته)",
                      wraplength=520, justify="left").pack(side="left")

            # ---- سطر التغليف: مبلغ بيتضاف مرة لكل ملف في عمود السعر (٠ = مفيش تغيير)
            pk = ttk.Frame(win)
            pk.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 6))
            ttk.Label(pk, text="Finishing  (سعر التغليف):", font=self.f_bold).pack(side="left")
            e_pack = ttk.Entry(pk, textvariable=v_pack, width=6, justify="center")
            e_pack.pack(side="left", padx=6)
            ttk.Label(pk, text="EGP, added once to each file's price  "
                               "(يتضاف مرة لكل ملف في عمود السعر، و٠ ما بيغيّرش حاجة)",
                      wraplength=520, justify="left").pack(side="left")

            # ---- رأس الجدول: خانات بتختار الطريقة لكل الملفات مرة واحدة
            hdr = ttk.Frame(win)
            hdr.grid(row=3, column=0, sticky="ew", padx=12)
            body = ttk.Frame(win)
            body.grid(row=4, column=0, sticky="nsew", padx=12, pady=(2, 4))
            body.rowconfigure(0, weight=1)
            body.columnconfigure(0, weight=1)
            cv = tk.Canvas(body, highlightthickness=0, bd=0, bg=P["BG"])
            sbar = ttk.Scrollbar(body, orient="vertical", command=cv.yview)
            cv.configure(yscrollcommand=sbar.set)
            cv.grid(row=0, column=0, sticky="nsew")
            sbar.grid(row=0, column=1, sticky="ns")
            inner = ttk.Frame(cv)
            wid = cv.create_window((0, 0), window=inner, anchor="nw")
            inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
            cv.bind("<Configure>", lambda e: cv.itemconfigure(wid, width=e.width))
            for fr in (hdr, inner):
                fr.columnconfigure(0, minsize=26)      # لافته النوع
                fr.columnconfigure(1, weight=1)        # اسم الملف
                fr.columnconfigure(2, minsize=118)     # السعر: جنب الاسم، وبعيد عن أرقام الخيارات
                for c in (3, 4, 5, 6):
                    fr.columnconfigure(c, minsize=112)
                fr.columnconfigure(7, minsize=64)      # الأوراق
                fr.columnconfigure(8, minsize=70)      # الصفحات: آخر اليمين
            ttk.Label(hdr, text="").grid(row=0, column=0)
            ttk.Label(hdr, text="File", font=self.f_bold).grid(row=0, column=1, sticky="w", padx=4)
            ttk.Label(hdr, text="Price (EGP)", font=self.f_bold, anchor="e").grid(row=0, column=2, sticky="e", padx=(10, 26))
            ttk.Label(hdr, text="Sheets", font=self.f_bold).grid(row=0, column=7)
            ttk.Label(hdr, text="Pages", font=self.f_bold).grid(row=0, column=8)

            def apply_all():
                dmode[0] = max(0, v_all.get())
                for var in rowvars.values():
                    var.set(dmode[0])
                recalc()

            for i, (nm, div) in enumerate(PRICE_MODES):
                ttk.Radiobutton(hdr, text="%s  (\u00f7%d)" % (nm, div), variable=v_all, value=i,
                                command=apply_all).grid(row=0, column=3 + i)

            ttk.Separator(hdr, orient="horizontal").grid(row=2, column=0, columnspan=9, sticky="ew", pady=(4, 0))

            # ---- تحت: الإجمالي
            foot = ttk.Frame(win)
            foot.grid(row=5, column=0, sticky="ew", padx=12, pady=(0, 12))
            foot.columnconfigure(0, minsize=26)
            foot.columnconfigure(1, weight=1)
            foot.columnconfigure(2, minsize=118)
            for c in (3, 4, 5, 6):
                foot.columnconfigure(c, minsize=112)
            foot.columnconfigure(7, minsize=64)
            foot.columnconfigure(8, minsize=70)
            lb_info = ttk.Label(foot, text="")
            lb_info.grid(row=0, column=0, columnspan=2, sticky="w")
            lb_note = ttk.Label(foot, text="")
            lb_note.grid(row=1, column=0, columnspan=2, sticky="w")
            ttk.Label(foot, text="TOTAL  (الإجمالي)", font=self.f_bold).grid(row=2, column=1, sticky="e", padx=(0, 10))
            lb_total = ttk.Label(foot, text="-", font=big, anchor="e")
            lb_total.grid(row=2, column=2, sticky="e", padx=(10, 26))
            ttk.Label(foot, text="EGP").grid(row=2, column=3, sticky="w", padx=(4, 0))

            def recalc(*_):
                price = parse_money(self.sheet_price.get())
                fee = parse_money(v_pack.get()) or Decimal("0")   # سعر التغليف لكل ملف
                cps = parse_money(v_copies.get())
                copies = int(cps) if (cps is not None and cps >= 1) else 1
                whole = True   # الورق بيتحسب ورق كامل دايماً، مش كسور
                total, n_pages, n_sheets, n_files, pending = Decimal("0"), 0, Decimal("0"), 0, 0
                new_map = {}
                for f, w in cells.items():
                    pages = self.pages.get(f)
                    cp_f = copies                        # نسخ الملف: اللي في القايمة لو محدد، وإلا نسخ النافذة
                    try:
                        cp_f = max(1, int(self.file_copies.get(f) or copies))
                    except Exception:
                        cp_f = copies
                    if kinds_map.get(f) == "booklet":    # بوكلت: مبلغ ثابت للكتيب كله، والنسخ بتتضاعف
                        amt_f = booklet_amount({"booklet_price": self.booklet_price.get()}, cp_f)
                        for _p in w["prices"]:
                            _p.config(text="-")           # الطريقة مش بتغيّر سعر البوكلت
                        self.price_mode[f] = 1              # البوكلت وجهين
                        sh = ((Decimal(int(pages)) / Decimal(2)) * cp_f) if pages else Decimal(0)
                        w["sheets"].config(text=fmt_sheets(sh) if pages else "-")
                        w["price"].config(text=fmt_money(amt_f + fee))
                        new_map[f] = amt_f          # المطبوع على الورقة والسجل: من غير التغليف
                        total += amt_f + fee
                        n_pages += pages or 0
                        n_sheets += sh
                        n_files += 1
                        continue
                    if not pages or price is None:
                        pending += 0 if pages == 0 else (1 if pages is None else 0)
                        for _p in w["prices"]:
                            _p.config(text="-")
                        w["price"].config(text="-")
                        w["sheets"].config(text="-")
                        continue
                    for i, (nm, div) in enumerate(PRICE_MODES):
                        w["prices"][i].config(text=fmt_money(calc_price(pages, div, price, cp_f, whole)[1]))
                    self.price_mode[f] = rowvars[f].get()
                    sheets, amt = calc_price(pages, PRICE_MODES[rowvars[f].get()][1], price, cp_f, whole)
                    w["sheets"].config(text=fmt_sheets(sheets))
                    w["price"].config(text=fmt_money(amt + fee))
                    new_map[f] = amt            # المطبوع على الورقة والسجل: من غير التغليف
                    total += amt + fee
                    n_pages += pages
                    n_sheets += sheets
                    n_files += 1
                self.price_map = new_map
                modes = {rowvars[f].get() for f in cells}
                v_all.set(modes.pop() if len(modes) == 1 else -1)
                if price is None:
                    self.price_map = dict(new_map)     # اللي ليه سعر ثابت (بوكلت) بيفضل بسعره
                    if self.price_map:
                        lb_total.config(text=fmt_money(total))
                        lb_info.config(text="Files: %d      Pages: %d      Sheets: %s%s" % (
                            n_files, n_pages, fmt_sheets(n_sheets),
                            "      Copies: %d" % copies if copies > 1 else ""))
                        lb_note.config(text="Booklets only: enter a sheet price for the other files, e.g. 0.50")
                    else:
                        lb_total.config(text="-")
                        lb_note.config(text="Enter a valid sheet price, e.g. 0.50")
                        lb_info.config(text="")
                    return
                lb_total.config(text=fmt_money(total))
                pounds, piasters = divmod(int(total * 100), 100)
                lb_note.config(text="%d \u062c\u0646\u064a\u0647 \u0648 %d \u0642\u0631\u0634" % (pounds, piasters)
                               + ("      (%d file%s still being counted)" % (pending, "" if pending == 1 else "s")
                                  if pending else ""))
                lb_info.config(text="Files: %d      Pages: %d      Sheets: %s%s" % (
                    n_files, n_pages, fmt_sheets(n_sheets), "      Copies: %d" % copies if copies > 1 else ""))

            def rebuild():
                for ch in inner.winfo_children():
                    ch.destroy()
                cells.clear()
                self.config(cursor="watch")
                self.update_idletasks()
                try:
                    kinds = {f: self._kind_of(f) for f in self.files}
                finally:
                    self.config(cursor="")
                kinds_map.clear()
                kinds_map.update(kinds)
                for r, f in enumerate(self.files):
                    slide = kinds.get(f) == "slides"
                    book = kinds.get(f) == "booklet"
                    pm = self.printed_mode.get(f)
                    if pm is not None and f in rowvars:
                        try:
                            rowvars[f].set(pm)
                        except Exception:
                            pass
                    try:                       # نوع الطباعة الفعلي للملف ده (٤ سلايد / ٢ / وجهين)
                        live = self._mode_for(f, self.settings())
                    except Exception:
                        live = None
                    if live is None:
                        live = pm if pm is not None else self.price_mode.get(f, 2 if slide else 1)
                    var = rowvars.setdefault(f, tk.IntVar(value=live))
                    try:
                        var.set(live)
                    except Exception:
                        pass
                    w = {"radios": [], "prices": []}
                    _stripe = "#ffffff" if r % 2 == 0 else "#eef2f6"
                    _sty = "R0" if r % 2 == 0 else "R1"
                    _rr = 2 * r                       # صف الملف، وتحته صف الخط الفاصل
                    _band = tk.Frame(inner, bg=_stripe)
                    _band.grid(row=_rr, column=0, columnspan=9, sticky="nsew")
                    _k = kinds.get(f, "")
                    _badge = tk.Canvas(inner, width=20, height=20, bg=_stripe,
                                       highlightthickness=0, bd=0)
                    _badge.create_rectangle(1, 1, 19, 19, fill=KIND_COLORS.get(_k, "#9aa3ad"),
                                            outline=KIND_COLORS.get(_k, "#9aa3ad"))
                    _badge.create_text(10, 10, text=KIND_LETTERS.get(_k, "?"), fill="#ffffff",
                                       font=self.f_bold)
                    _badge.grid(row=_rr, column=0, padx=(4, 2), pady=4)
                    ttk.Label(inner, text="%s   (%s)" % (short_text(os.path.basename(f), 32),
                                                         "بوكلت" if book else ("سلايد" if slide else "مستند")),
                              anchor="w", style=_sty + ".TLabel", width=34).grid(
                        row=_rr, column=1, sticky="ew", padx=4, pady=4)
                    w["price"] = ttk.Label(inner, text="-", font=self.f_bold, anchor="e",
                                           style=_sty + ".TLabel")
                    w["price"].grid(row=_rr, column=2, sticky="e", padx=(10, 26), pady=4)
                    for i in range(len(PRICE_MODES)):
                        _cell = tk.Frame(inner, bg=_stripe)
                        _cell.grid(row=_rr, column=3 + i, pady=(5, 3))
                        rb = ttk.Radiobutton(_cell, variable=var, value=i, command=recalc,
                                             style=_sty + ".TRadiobutton")
                        rb.grid(row=0, column=0)
                        _pl = ttk.Label(_cell, text="-", font=self.f_bold, anchor="center",
                                        style=_sty + ".TLabel")
                        _pl.grid(row=1, column=0, pady=(1, 0))
                        w["prices"].append(_pl)
                        if book:                 # سعر البوكلت ثابت: الطريقة مش بتغيّره
                            rb.config(state="disabled")
                        if not book:             # دوسة على الرقم تختار الطريقة زي الأول
                            _pl.bind("<Button-1>", lambda e, vr=var, vv=i: (vr.set(vv), recalc()))
                        w["radios"].append(rb)
                    w["sheets"] = ttk.Label(inner, text="-", anchor="center", style=_sty + ".TLabel")
                    w["sheets"].grid(row=_rr, column=7, pady=4)
                    pg = self.pages.get(f)
                    ttk.Label(inner, text="..." if pg is None else str(pg), anchor="center",
                              style=_sty + ".TLabel").grid(row=_rr, column=8, pady=4)
                    tk.Frame(inner, height=1, bg="#d8dee6").grid(row=_rr + 1, column=0, columnspan=9,
                                                                 sticky="ew")
                    cells[f] = w
                if not self.files:
                    ttk.Label(inner, text="No files yet - add the files to the main list and they appear here.",
                              anchor="w").grid(row=0, column=0, columnspan=9, sticky="ew", padx=4, pady=12)
                recalc()

            def poll():
                try:
                    cur = (tuple(self.files), tuple(self.pages.get(f) for f in self.files),
                           tuple(sorted(self.printed_mode.items())),
                           tuple(sorted((self._slide_cfg or {}).items())),
                           tuple(sorted((self._batch_cfg or {}).items())), self.v["smart"].get(),
                           tuple(sorted((str(k), str(v)) for k, v in self.kind_override.items())),          # دوسة B جوه النافذة: الصف يتبني من جديد
                           tuple(sorted((str(k), str(v)) for k, v in getattr(self, "file_copies", {}).items())),   # نسخ كل ملف
                           self.v["duplex"].get(), self.v["handling"].get(),
                           self.v["multi_n"].get())
                    if cur != sig[0]:
                        sig[0] = cur
                        rebuild()
                    if win.winfo_exists():
                        win.after(600, poll)
                except tk.TclError:
                    pass

            def close():
                self.save_now()
                self._price_win = None
                win.destroy()

            for e in (e_price, e_cop, e_bk, e_pack):
                e.bind("<KeyRelease>", recalc)
                e.bind("<FocusOut>", recalc)
            win.protocol("WM_DELETE_WINDOW", close)
            bt = ttk.Frame(win)
            bt.grid(row=5, column=0, sticky="e", padx=12, pady=(0, 12))
            ttk.Button(bt, text="Close", command=close).pack()
            poll()
            e_price.focus_set()

        # ---------- الطباعة الذكية: يقرا نوع الملفات ويظبط الإعدادات لوحده
        # ---------- التعلم من تصحيحاته: مقاس أول صفحة
        def _doc_first_mm(self, d):
            """مقاس أول صفحة بالمليمتر."""
            try:
                r = d[0].rect
                w = float(r.width) * 25.4 / 72.0
                h = float(r.height) * 25.4 / 72.0
                if w > 0 and h > 0:
                    return (w, h)
            except Exception:
                pass
            return None

        def _learned_kind_mm(self, mm):
            """نوع الملف من المقاسات اللي اتعلمها من تصحيحاته — نسبة وتناسب، مش نفس الرقم بالظبط."""
            if not mm:
                return ""
            table = getattr(self, "kind_learn", None)
            if not table:
                return ""
            w, h = mm
            best, best_diff = "", None
            for key, kind in list(table.items()):
                if kind != "slides":        # درس السلايد بس: تصحيح المستند ما يقلبش ملفات تانية
                    continue
                try:
                    kw, kh = str(key).split("x")
                    kw, kh = float(kw), float(kh)
                except Exception:
                    continue
                if kw <= 0 or kh <= 0:
                    continue
                try:
                    if _paper_size(kw, kh):  # مقاس ورق عادي: مش درس مقاس
                        continue
                except Exception:
                    pass
                dw = abs(w - kw) / kw
                dh = abs(h - kh) / kh
                if dw <= LEARN_TOL and dh <= LEARN_TOL:
                    diff = dw + dh
                    if best_diff is None or diff < best_diff:
                        best, best_diff = kind, diff
            return best

        def _learn_kind(self, path, kind):
            """لما هو يصحح نوع ملف: يحفظ مقاس أول صفحة، وأي ملف قريب منه يبقى نفس النوع بعد كده."""
            try:
                while len(self.kind_override) > 1000:
                    self.kind_override.pop(next(iter(self.kind_override)), None)
            except Exception:
                pass
            if kind != "slides":
                return                      # التصحيح لمستند: للملف ده بس، مش درس مقاس
            try:
                d = open_doc(path)
            except Exception:
                return
            try:
                mm = self._doc_first_mm(d)
            finally:
                try:
                    d.close()
                except Exception:
                    pass
            if not mm:
                return
            try:                            # مقاس ورق عادي (A4/Letter/...): التصحيح للملف ده بس
                if _paper_size(mm[0], mm[1]):
                    return
            except Exception:
                pass
            key = "%dx%d" % (int(round(mm[0])), int(round(mm[1])))
            self.kind_learn[key] = kind
            try:
                while len(self.kind_learn) > 200:
                    self.kind_learn.pop(next(iter(self.kind_learn)), None)
            except Exception:
                pass
            self.save_now()

        def _file_kind(self, path):
            """'slides' لو الملف بوربوينت، أو أغلب صفحاته عريضة ومش مقاس ورقة عادية. غير كده 'doc'."""
            ext = os.path.splitext(path)[1].lower()
            if OFFICE.get(ext) == "ppt":
                return "slides"
            if ext in IMG_EXTS:
                return "doc"                     # الصور بتتطبع كمستندات مش سلايدات
            try:
                d = open_doc(path)
            except Exception:
                log_kind_fail("open", path, traceback.format_exc())
                return "doc"
            try:
                k = _doc_kind(d, os.path.basename(path))
                if k != "unsure":            # تصنيف واضح: التعلم ما يغيّرش رأيه
                    return k
                lk = self._learned_kind_mm(self._doc_first_mm(d))
                return lk or k               # مش واضح: المقاس اللي اتعلمه يفصل
            except Exception:
                log_kind_fail("detect", path, traceback.format_exc())
                return "doc"
            finally:
                try:
                    d.close()
                except Exception:
                    pass

        def _kind_of(self, f):
            k = self.kind_override.get(f) or self.kind_cache.get(f)
            if k is None:
                k = self._file_kind(f)
                self.kind_cache[f] = k
            return k

        def _kind_quick(self, f):
            """نوع الملف من غير ما يفتحه: الاختيار اليدوي (T/S/B)، أو اللي اتعرف قبل كده، أو امتداد البوربوينت."""
            try:
                k = self.kind_override.get(f) or self.kind_cache.get(f)
                if k:
                    if k == "booklet":
                        return "booklet"           # البوكلت بيظهر B في القايمة
                    return "slides" if k == "slides" else "doc"
                if OFFICE.get(os.path.splitext(f)[1].lower()) == "ppt":
                    return "slides"
            except Exception:
                pass
            return ""

        def _sync_done(self):
            """يرسم علامة ✔ على الملفات اللي اتطبعوا."""
            if not getattr(self, "_ft", False):
                return
            try:
                self.lb_files.set_done([f in self.done_files for f in self.files])
            except Exception:
                pass

        def _toggle_done(self, i):
            """دوسة على ✔: الملف يرجع يتطبع تاني."""
            try:
                if not (0 <= i < len(self.files)):
                    return
                f = self.files[i]
                if f in self.done_files:
                    self.done_files.discard(f)
                else:
                    self.done_files.add(f)
                self._sync_done()
                self.save_now()
            except Exception:
                pass

        def _sync_kinds(self):
            """يرسم حرف T أو S أو B جنب كل ملف في القايمة."""
            if not getattr(self, "_ft", False):
                return
            try:
                self.lb_files.set_kinds([self._kind_quick(f) for f in self.files])
            except Exception:
                pass


        def _apply_kind_panel(self, new, blang=None):
            """إعدادات النوع تظهر على اللوحة على طول (من غير أي نافذة).
            اللي هو ظابطه بإيده ما بيتلمسش — النوع بيتغير، واختياراته تفضل."""
            try:
                man = getattr(self, "_manual", ())

                def put(k, val):
                    if k in man:
                        return
                    self._set_auto(k, val)

                if new in ("doc", "slides"):
                    return                     # تصحيح T/S للملف ده بس: اللوحة (الإعدادات العامة) ما بتتغيرش
                elif new == "booklet":
                    put("handling", "booklet")
                    put("booklet_sub", "Both sides")
                    put("bind", "Right" if blang == "ar" else "Left")
                    put("orient", "Landscape")
                else:
                    cfg = self._slide_cfg or {}
                    n = str(cfg.get("n", "4") or "4")
                    ar = str(cfg.get("lang", "ar")) == "ar"
                    put("handling", "multi")
                    put("multi_n", n)
                    put("multi_order", "Horizontal Reversed" if ar else "Horizontal")
                    put("multi_border", True)
                    put("multi_gap", "5")
                    put("flip", "long" if n == "2" else "short")
                    put("orient", "Portrait" if n == "2" else "Landscape")
            except Exception:
                pass

        def _kind_menu(self, i):
            """دوسة على حرف النوع: لافته صغيرة جوّه القايمة نفسها فيها T و S و B."""
            try:
                if not (0 <= i < len(self.files)):
                    return
                f = self.files[i]
                self._log_line("Kind letter clicked: %s   (row %d)" % (os.path.basename(f), i + 1))
                if not getattr(self, "_ft", False):
                    self._log_line("Kind popup: the file list is the plain fallback, no letters to click")
                    return
                ok = self.lb_files.open_kind_menu(i)
                self._log_line("Kind popup %s:  T / S / B,  current %s" % (
                    "open" if ok else "could not open (the row is not on screen)",
                    {"doc": "T", "slides": "S", "booklet": "B"}.get(self._kind_quick(f) or "doc", "T")))
            except Exception as e:
                self._log_line("Kind popup failed: %s: %s" % (type(e).__name__, e))

        def _log_line(self, text):
            """سطر في اللوج، وما يوقفش البرنامج لو اللوج مش جاهز."""
            try:
                self.log.insert("end", text + "\n")
                self.log.yview_moveto(1)
            except Exception:
                pass

        def _kind_menu_close(self):
            """تقفل لافته النوع (لو مفتوحة). مفيش أي تغيير في النوع ولا في القايمة."""
            try:
                if getattr(self, "_ft", False):
                    self.lb_files.close_kind_menu()
            except Exception:
                pass

        def _set_kind(self, i, kind, prev=None):
            """النوع اللي اختاره من اللافته: يتحدد على طول، وشاشته تفتح على طول من غير أي استنى."""
            try:
                if not (0 <= i < len(self.files)):
                    return
                f = self.files[i]
                prev = prev or self._kind_quick(f) or "doc"
                blang = None
                if kind == "booklet":       # البوكلت بإيده: النوع بيتحط على طول، والشاشة على طول
                    blang = getattr(self, "_booklet_job_lang", None)
                    if blang:              # باقي الدفعة: من غير سؤال، بنفس اختيار الدفعة
                        try:               # ولو غيّر التجليد في اللوحة، الجديد هو اللي يمشي
                            _b = str(self.v["bind"].get()).strip().lower()
                            blang = "ar" if _b == "right" else "en"
                        except Exception:
                            pass
                    else:                  # أول ملف في الدفعة: بنفس آخر اختيار، والشاشة تأكده
                        try:
                            blang = (getattr(self, "_booklet_lang", None) or {}).get(f) \
                                or getattr(self, "_booklet_last", "ar") or "ar"
                        except Exception:
                            blang = "ar"
                    try:
                        self._booklet_lang[f] = blang     # لكل ملف اختياره، متعبّي من اختيار الدفعة
                    except Exception:
                        pass
                    try:                       # البوكلت بيشتغل بـ Smart: نشغّله لو مقفول (من هنا بس)
                        if not self.v["smart"].get():
                            self.v["smart"].set(True)
                            self.log.insert("end", "Smart print ON: booklet needs it.\n")
                            self.log.yview_moveto(1)
                    except Exception:
                        pass
                self.kind_override[f] = kind
                self.kind_cache[f] = kind
                self._learn_kind(f, kind)              # يتعلم المقاس من تصحيحه
                self._apply_kind_panel(kind, blang)    # إعدادات النوع تظهر على اللوحة على طول
                self.save_now()
                # مفيش ترتيب دلوقتي: الصف يفضل مكانه بنفس الاختيار والنسخ والعلامة،
                # والترتيب بيتعمل أول ما يروح لملف تاني (أو عند الطباعة، الترتيب اللي شايفه هو اللي بيتطبع)
                self._sort_pending = True
                self._refresh_files(i)
                self._update_total()
                self.schedule_preview()
                if kind == "slides" and not self._batch_cfg:   # لسه مفيش اختيار للدفعة: يتسأل ٢ ولا ٤
                    self._batch_asked = False
                self._kind_screen_now(f, prev)         # شاشة النوع على طول (T مش بتفتح حاجة)
                try:
                    self.log.insert("end", "%s  ->  %s\n" % (
                        os.path.basename(f),
                        {"slides": "S (slides)", "doc": "T (document)"}.get(
                            kind, "B (booklet, %s)" % ("right" if blang == "ar" else "left"))))
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            except Exception:
                pass

        def _kind_screen_now(self, f, prev=None):
            """شاشة النوع اللي اختاره من اللافته: سلايد ولا بوكلت، على طول من غير استنى."""
            kind = self._kind_quick(f)
            if kind == "booklet":
                if getattr(self, "_booklet_job_lang", None):
                    return
                _l0 = (getattr(self, "_booklet_lang", None) or {}).get(f) \
                    or getattr(self, "_booklet_last", "ar") or "ar"
                blang = self._booklet_dialog(os.path.basename(f), _l0)
                if not blang:
                    self._revert_kind(f, prev)
                    return
                self._booklet_job_lang = blang
                self._booklet_last = blang
                try:
                    self._booklet_lang[f] = blang
                except Exception:
                    pass
                if self._kind_quick(f) == "booklet":
                    self._apply_kind_panel("booklet", blang)
                self.save_now()
                self.schedule_preview()
                return
            if kind == "slides":
                self._ask_slide_early()         # شاشة السلايد: سؤال واحد للدفعة زي الأول

        def _revert_kind(self, f, prev=None):
            """لغى شاشة البوكلت: الملف يرجع نوعه اللي كان عليه قبل الدوسة، واللوحة معاه."""
            try:
                prev = prev or "doc"
                self.kind_override[f] = prev
                self.kind_cache[f] = prev
                self._learn_kind(f, prev)
                try:
                    (getattr(self, "_booklet_lang", None) or {}).pop(f, None)
                except Exception:
                    pass
                self._booklet_job_lang = None       # الدوسة الجاية تسأل تاني
                self._apply_kind_panel(prev, None)
                self.save_now()
                try:
                    i = self.files.index(f)
                except ValueError:
                    i = 0
                self._refresh_files(i)
                self._update_total()
                self.schedule_preview()
                try:
                    self.log.insert("end", "%s  ->  %s (booklet cancelled)\n" % (
                        os.path.basename(f), {"slides": "S (slides)"}.get(prev, "T (document)")))
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            except Exception:
                pass

        def _classify_async(self):
            """يعرف نوع كل ملف في الخلفية (مستند ولا سلايد) عشان تظهر الحروف في القايمة."""
            try:
                counting = getattr(self, "_counting", ())
                todo = [f for f in self.files
                        if f not in self.kind_override and self.kind_cache.get(f) is None
                        and f not in counting]
            except Exception:
                return
            if not todo:
                self._sync_kinds()
                return

            def work():
                for p in todo:
                    try:
                        self.kind_cache[p] = self._file_kind(p)
                    except Exception:
                        log_kind_fail("classify", p, traceback.format_exc())
                        self.kind_cache[p] = "doc"
                    try:                       # لغة السلايد تتحسب هنا في الخلفية، مش على الواجهة وقت السؤال
                        if self.kind_cache.get(p) == "slides" and p not in self._lang_cache:
                            _d = open_doc(p)
                            try:
                                self._lang_cache[p] = _doc_lang(_d)
                            finally:
                                _d.close()
                    except Exception:
                        pass
                self.q.put(("kinds",))
            threading.Thread(target=work, daemon=True).start()

        def _on_smart_changed(self):
            """أول ما Smart يتشغّل، البرنامج يعرف الملفات ويحط T/S جنب كل واحد."""
            try:
                if self.v["smart"].get():
                    self._smart_off_by_user = False
                    self._classify_async()
                    if self.files:                     # فيه سلايدات ولسه مفيش اختيار للدفعة: يتسأل مرة
                        self.after(300, self._ask_slide_early)
                else:
                    self._smart_off_by_user = True     # هو قفله بإيده: نحترم ده
                    self._batch_cfg = None             # قفل Smart: اختيار الدفعة يخلص، والإعدادات العامة ترجع
                    self._batch_asked = False
                self._sync_kinds()
                self.schedule_preview()
            except Exception:
                pass

        def _auto_smart_if_mixed(self):
            """لو القايمة فيها تكست وسلايد مع بعض: نشغّل Smart لوحده (إلا لو هو قافله بإيده)."""
            try:
                if getattr(self, "_smart_off_by_user", False) or self.v["smart"].get():
                    return
                kinds = set()
                for f in self.files:
                    k = self._kind_quick(f)
                    if k:
                        kinds.add(k)
                if "doc" in kinds and "slides" in kinds:
                    self.v["smart"].set(True)
                    try:
                        self.log.insert("end", "Smart print ON: the list has documents and slides.\n")
                        self.log.yview_moveto(1)
                    except Exception:
                        pass
            except Exception:
                pass

        def _mode_for(self, path, S):
            """نوع الطباعة اللي الملف هيتطبع بيه فعلاً: سلايد ٢ / سلايد ٤ / وجهين / وش واحد."""
            try:
                kind = self._kind_of(path)
            except Exception:
                kind = "doc"
            if kind == "booklet":             # البوكلت: وجهين، زي لما اللوحة كانت على Booklet
                return 1
            if S.get("smart") and kind == "slides":
                _c = self._batch_cfg or self._slide_cfg or {}
                return 3 if str(_c.get("n", "4")) == "4" else 2
            if S.get("handling") == "multi":
                try:
                    n = int(S.get("multi_n") or 1)
                except Exception:
                    n = 1
                if n >= 4:
                    return 3
                if n == 2:
                    return 2
            return 1 if S.get("duplex") else 0

        def _slide_dialog(self, head, lang0=None):
            """نافذة السلايدات: ٢ ولا ٤، وعربي ولا إنجليزي. ترجع {"n": "2"|"4", "lang": "ar"|"en"} أو None."""
            P = self.pal
            win = tk.Toplevel(self)
            win.title("Smart print  (طباعة ذكية)")
            win.transient(self)
            win.configure(bg=P["BG"])
            win.resizable(False, False)
            res = {"cfg": None}
            old = self._batch_cfg or self._slide_cfg or {}
            frm = ttk.Frame(win)
            frm.pack(fill="both", expand=True, padx=14, pady=12)
            ttk.Label(frm, text=head, font=self.f_bold).pack(anchor="w")
            g = ttk.LabelFrame(frm, text="السلايدات")
            g.pack(fill="x", pady=(10, 0))
            v_n = tk.StringVar(value=str(old.get("n", "4")))
            v_lang = tk.StringVar(value=old.get("lang") or lang0 or "ar")
            row = ttk.Frame(g)
            row.pack(anchor="w", pady=(4, 2))
            ttk.Label(row, text="كام سلايد في الصفحة:").pack(side="left")
            ttk.Radiobutton(row, text="2", variable=v_n, value="2").pack(side="left", padx=(10, 4))
            ttk.Radiobutton(row, text="4", variable=v_n, value="4").pack(side="left", padx=4)
            row2 = ttk.Frame(g)
            row2.pack(anchor="w", pady=(2, 6))
            ttk.Label(row2, text="الترتيب:").pack(side="left")
            ttk.Radiobutton(row2, text="عربي (يبدأ من اليمين)", variable=v_lang,
                            value="ar").pack(side="left", padx=(10, 4))
            ttk.Radiobutton(row2, text="English (starts left)", variable=v_lang,
                            value="en").pack(side="left", padx=4)
            ttk.Label(frm, text="الترتيب بيتحدد لكل ملف لوحده من كلامه، والاختيار ده للحالة اللي مفيش فيها كلام. "
                                "الاختيار ده للدفعة دي بس (لحد Clear)، والإعدادات العامة ما بتتغيرش. وبعد OK مش هيسألك تاني.",
                      wraplength=430, justify="left").pack(anchor="w", pady=(8, 0))

            def ok():
                res["cfg"] = {"n": v_n.get(), "lang": v_lang.get()}
                win.destroy()

            btns = ttk.Frame(frm)
            btns.pack(anchor="e", pady=(12, 0))
            ttk.Button(btns, text="OK", command=ok).pack(side="right")
            ttk.Button(btns, text="Cancel", command=win.destroy).pack(side="right", padx=(0, 6))
            win.bind("<Return>", lambda e: ok())
            win.bind("<Escape>", lambda e: win.destroy())
            try:
                win.grab_set()
            except tk.TclError:
                pass
            self.wait_window(win)
            return res["cfg"]

        def _booklet_dialog(self, head, lang0=None):
            """نافذة البوكلت: عربي (تجليد يمين) ولا إنجليزي (تجليد شمال). ترجع "ar" أو "en" أو None."""
            P = self.pal
            win = tk.Toplevel(self)
            win.title("Booklet  (بوكلت)")
            win.transient(self)
            win.configure(bg=P["BG"])
            win.resizable(False, False)
            res = {"lang": None}
            frm = ttk.Frame(win)
            frm.pack(fill="both", expand=True, padx=14, pady=12)
            ttk.Label(frm, text=head, font=self.f_bold).pack(anchor="w")
            g = ttk.LabelFrame(frm, text="البوكلت")
            g.pack(fill="x", pady=(10, 0))
            v_lang = tk.StringVar(value="en" if str(lang0 or "ar") == "en" else "ar")
            row = ttk.Frame(g)
            row.pack(anchor="w", pady=(4, 6))
            ttk.Radiobutton(row, text="عربي (تجليد يمين)", variable=v_lang,
                            value="ar").pack(side="left")
            ttk.Radiobutton(row, text="English (binding left)", variable=v_lang,
                            value="en").pack(side="left", padx=(10, 0))
            ttk.Label(frm, text="الملف ده لوحده هيتطبع بوكلت على A4 بوجهين، وباقي الملفات زي ما هي.",
                      wraplength=400, justify="left").pack(anchor="w", pady=(8, 0))

            def ok():
                res["lang"] = v_lang.get()
                win.destroy()

            btns = ttk.Frame(frm)
            btns.pack(anchor="e", pady=(12, 0))
            ttk.Button(btns, text="OK", command=ok).pack(side="right")
            ttk.Button(btns, text="Cancel", command=win.destroy).pack(side="right", padx=(0, 6))
            win.bind("<Return>", lambda e: ok())
            win.bind("<Escape>", lambda e: win.destroy())
            try:
                win.grab_set()
            except tk.TclError:
                pass
            self.wait_window(win)
            return res["lang"]

        def _apply_smart_panel(self, cfg):
            """يظبط لوحة الإعدادات على الحالة المختارة (للعرض)، والطباعة بتقرر لكل ملف لوحده.
            اللي هو ظابطه بإيده ما بيتلمسش، والمدى والـ Subset والعكس بتوعه ما بيتلمسوش خالص."""
            v = self.v
            cfg = cfg or {}
            n = str(cfg.get("n", "4"))

            def put(k, val):
                if k in getattr(self, "_manual", ()):     # اختياره هو: نسيبه
                    return
                self._set_auto(k, val)

            put("handling", "multi")
            put("multi_n", n)
            if n == "2":
                put("multi_order", "Horizontal")
                put("flip", "long")
                put("orient", "Portrait")
            else:
                put("multi_order", "Horizontal Reversed" if cfg.get("lang", "ar") == "ar" else "Horizontal")
                put("flip", "short")
                put("orient", "Landscape")
            put("multi_border", True)
            put("multi_gap", "5")
            put("scale_mode", "fit")
            put("duplex", True)
            put("autorotate", True)
            put("autocenter", True)
            put("paper_by_pdf", False)
            # المدى و Subset و Reverse: دول اختياره لكل طبعة، والسمارت ما بيلمسهمش (كان باج 120-278)
            self._set_auto("smart", True)
            try:
                self._show_handling()
            except Exception:
                pass

        def _first_slide_lang(self, files):
            for f in files:
                d = None
                try:
                    if self._kind_quick(f) != "slides":      # من غير فتح الملف
                        continue
                    if f in self._lang_cache:                # محسوبة في الخلفية: مفيش فتح على الواجهة
                        return self._lang_cache[f]
                    d = open_doc(f)
                    return _doc_lang(d)
                except Exception:
                    continue
                finally:
                    if d is not None:
                        try:
                            d.close()
                        except Exception:
                            pass
            return None

        def _ask_unsure(self, files):
            """ملفات مش واضحة: يسأله مرة واحدة، واختياره يمشي على الدفعة."""
            unsure = [f for f in files if self._kind_of(f) == "unsure"]
            if not unsure:
                return
            names = "\n".join("- " + os.path.basename(f) for f in unsure[:6])
            if len(unsure) > 6:
                names += "\n- و %d ملف كمان" % (len(unsure) - 6)
            ans = messagebox.askyesno(
                "Smart print",
                "الملفات دي مش واضحة (مش أغلبها سلايد ولا أغلبها مستند):\n\n%s\n\nتعاملها سلايدات؟" % names)
            for f in unsure:
                self.kind_override[f] = "slides" if ans else "doc"
                self._learn_kind(f, self.kind_override[f])
            self.save_now()                    # اختياره بيتحفظ مع باقي التصحيحات

        def _scan_kinds(self, files):
            self.config(cursor="watch")
            self.update_idletasks()
            try:
                kinds = {f: self._kind_of(f) for f in files}   # اختياره اليدوي (T/S) يغلب القراءة
                self.kind_cache.update(kinds)
                if any(k == "unsure" for k in kinds.values()):
                    self._ask_unsure(files)
                    kinds = {f: self._kind_of(f) for f in files}
            finally:
                self.config(cursor="")
            n_slides = sum(1 for k in kinds.values() if k == "slides")
            return n_slides, len(kinds) - n_slides

        def _ask_slide_early(self):
            """أول ما ملفات السلايد تتنزل: Smart يشتغل لوحده ويسأل مرة واحدة ٢ ولا ٤ للدفعة.
            تكست بس: مفيش سؤال ومفيش تغيير في Smart. الاختيار للدفعة دي بس، والإعدادات العامة ما بتتلمسش."""
            try:
                if not self.files or getattr(self, "running", False) or getattr(self, "_asking_slide", False):
                    return
                if time.time() - getattr(self, "_last_add_ts", 0) < 0.8:
                    self.after(400, self._ask_slide_early)   # لسه بيضيف ملفات: نستنى يخلص
                    return
                for f in self.files:          # لسه بيتعرّفوا؟ نستنى نتيجة التصنيف
                    if f not in self.kind_override and self.kind_cache.get(f) is None:
                        return
                smart_on = bool(self.v["smart"].get())
                if getattr(self, "_batch_cfg", None) or getattr(self, "_batch_asked", False):
                    return                    # الدفعة دي اتسألت (أو اختارت): مفيش سؤال تاني
                if not smart_on and getattr(self, "_smart_off_by_user", False):
                    return                    # قفل Smart بإيده: نحترم ده
                self._asking_slide = True
                try:
                    # ملف محتار في نوعه ومفيش مقاس متعلّم: يسأل عن النوع الأول
                    if any(f not in self.kind_override and self.kind_cache.get(f) == "unsure"
                           for f in self.files):
                        self._ask_unsure(self.files)
                        self._sync_kinds()
                    if not any(self._kind_quick(f) == "slides" for f in self.files):
                        return                # تكست بس: يفضل زي ما هو
                    if not self.v["smart"].get():
                        self.v["smart"].set(True)     # فيه سلايدات: Smart يتشغّل لوحده
                        try:
                            self.log.insert("end", "Smart print ON: the list has slides.\n")
                            self.log.yview_moveto(1)
                        except Exception:
                            pass
                    n_slides, n_docs = self._scan_kinds(self.files)
                    if not n_slides:
                        return
                    self._batch_asked = True
                    cfg = self._slide_dialog("%d ملف:  %d سلايد  و  %d مستند" % (len(self.files), n_slides, n_docs),
                                             self._first_slide_lang(self.files))
                    if cfg:
                        self._batch_cfg = dict(cfg)       # للدفعة دي بس: مش بيتكتب في الإعدادات العامة
                        self.save_now()
                    self.schedule_preview()
                finally:
                    self._asking_slide = False
            except Exception:
                self._asking_slide = False

        def open_smart(self):
            """يظبط الطباعة الذكية من غير ما يطبع."""
            if not self.files:
                messagebox.showinfo("Smart print", "Add the files first.")
                return
            n_slides, n_docs = self._scan_kinds(self.files)
            head = "%d ملف:  %d سلايد  و  %d مستند" % (len(self.files), n_slides, n_docs)
            if n_slides:
                cfg = self._slide_dialog(head, self._first_slide_lang(self.files))
                if cfg is None:
                    return
                self._batch_cfg = dict(cfg)           # للدفعة دي بس
                self._batch_asked = True
                self._set_auto("smart", True)
                msg = ("Smart print: %s سلايد في الصفحة للدفعة دي، والترتيب بيتحدد من لغة كل ملف."
                       % cfg["n"])
            else:
                self.v["smart"].set(True)
                msg = "Smart print: مفيش سلايدات، كل الملفات هتطبع طول ووش وضهر."
            self.save_now()
            self.schedule_preview()
            try:
                self.log.insert("end", msg + "   دوس Print.\n")
                self.log.yview_moveto(1)
            except Exception:
                pass
            self._toast("Smart print", msg + "  دوس Print.")

        # ---------- دمج ملفات في PDF واحد (مرتبة بالرقم: 1 ثم 2 ثم 3 ...)
        def open_merge(self):
            if fitz is None:
                messagebox.showerror("Merge", "PyMuPDF is required to merge files")
                return
            P = self.pal
            win = tk.Toplevel(self)
            win.title("Merge files into one PDF")
            win.transient(self)
            self._bind_esc_close(win)
            win.configure(bg=P["BG"])
            win.minsize(600, 460)
            win.geometry("700x560")
            win.columnconfigure(0, weight=1)
            win.rowconfigure(1, weight=1)
            sel0 = [self.files[i] for i in self.lb_files.curselection() if i < len(self.files)]
            entries = []                      # الملفات بالترتيب الحالي (مسارات)
            pc, state = {}, dict(manual=False, busy=False)
            stop, mq = threading.Event(), queue.Queue()
            v_fit, v_add = tk.StringVar(value="shape"), tk.BooleanVar(value=True)

            def pages_of(path):
                if path in pc:
                    return pc[path]
                n = None
                if os.path.splitext(path)[1].lower() in OFFICE:
                    n = self.pages.get(path)
                else:
                    try:
                        d = open_doc(path)
                        n = d.page_count
                        d.close()
                    except Exception:
                        n = 0
                if n is not None:
                    pc[path] = n
                return n

            def row_text(i, path):
                n = pages_of(path)
                ext = os.path.splitext(path)[1].lower().lstrip(".").upper()
                return "%3d.   %s      (%s, %s)" % (i + 1, os.path.basename(path), ext,
                                                  "? pages" if n is None else "%d page%s" % (n, "" if n == 1 else "s"))

            def refresh(select=()):
                lb.delete(0, "end")
                for i, pth in enumerate(entries):
                    lb.insert("end", row_text(i, pth))
                if not entries:      # القايمة فاضية: تلميح السحب والإفلات
                    lb.insert("end", "      Drag & drop files or folders here  (PDF, Word, Excel, PowerPoint, photos)"
                              if HAS_DND else "      Click  Add files...  to choose the files to merge")
                    lb.itemconfig(0, foreground=P["FG2"])
                for i in select:
                    lb.selection_set(i)
                total = sum(pages_of(x) or 0 for x in entries)
                info.config(text="%d file%s   -   %d page%s in the merged PDF" % (
                    len(entries), "" if len(entries) == 1 else "s", total, "" if total == 1 else "s"))

            def add(paths):
                have, new = set(entries), []
                for pth in paths:
                    pth = os.path.abspath(pth)
                    if (os.path.isfile(pth) and os.path.splitext(pth)[1].lower() in EXTS
                            and not os.path.basename(pth).startswith("~$") and pth not in have):
                        if os.path.splitext(pth)[1].lower() not in OFFICE:
                            try:
                                open_doc(pth).close()
                            except PasswordNeeded:
                                if not self._ask_password(pth, parent=win):
                                    continue            # ملف مقفول وما اتدخلتش كلمة سره: نتخطاه
                            except Exception:
                                pass
                        new.append(pth)
                        have.add(pth)
                entries.extend(sorted(new, key=natural_key))
                if not state["manual"]:
                    entries.sort(key=natural_key)           # الترتيب التلقائي: 1, 2, 3 ... 10
                refresh()

            def add_files():
                pats = " ".join("*" + e for e in sorted(EXTS))
                add(filedialog.askopenfilenames(parent=win, filetypes=[("Supported files", pats)]))

            def add_folder():
                d = filedialog.askdirectory(parent=win)
                if d:
                    add([os.path.join(d, n) for n in os.listdir(d)])

            def remove(_e=None):
                for i in reversed(lb.curselection()):
                    if i < len(entries):
                        del entries[i]
                refresh()

            def move(delta):
                idx = [i for i in lb.curselection() if i < len(entries)]
                if not idx:
                    return
                state["manual"] = True
                sel = set(idx)
                order = idx if delta < 0 else idx[::-1]
                for i in order:
                    j = i + delta
                    if 0 <= j < len(entries) and j not in sel:
                        entries[i], entries[j] = entries[j], entries[i]
                        sel.discard(i)
                        sel.add(j)
                refresh(sorted(sel))

            def set_position(event):
                i = lb.nearest(event.y)
                if not (0 <= i < len(entries)):
                    return
                n = simpledialog.askinteger("Order", "Move this file to position (1 - %d):" % len(entries),
                                            parent=win, minvalue=1, maxvalue=len(entries), initialvalue=i + 1)
                if n:
                    entries.insert(n - 1, entries.pop(i))
                    state["manual"] = True
                    refresh([n - 1])

            def sort_numbers():
                state["manual"] = False
                entries.sort(key=natural_key)
                refresh()

            def clear():
                entries.clear()
                refresh()

            # ---- الأزرار فوق
            tb = ttk.Frame(win)
            tb.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
            btns = []
            for text, cmd in (("Add files...", add_files), ("Add folder...", add_folder),
                              ("From main list", lambda: add(self.files)), ("Remove", remove), ("Clear", clear)):
                b = ttk.Button(tb, text=text, command=cmd)
                b.pack(side="left", padx=(0, 4))
                btns.append(b)
            # ---- القايمة
            body = ttk.Frame(win)
            body.grid(row=1, column=0, sticky="nsew", padx=10, pady=4)
            body.rowconfigure(0, weight=1)
            body.columnconfigure(0, weight=1)
            lb = tk.Listbox(body, selectmode="extended", exportselection=False, activestyle="none",
                            bg=P["FIELD"], fg=P["FG"], selectbackground=P["SEL"], selectforeground=P["SELFG"],
                            highlightthickness=0, bd=1, relief="solid")
            sb = ttk.Scrollbar(body, orient="vertical", command=lb.yview)
            lb.configure(yscrollcommand=sb.set)
            lb.grid(row=0, column=0, sticky="nsew")
            sb.grid(row=0, column=1, sticky="ns")
            lb.bind("<Double-Button-1>", set_position)
            lb.bind("<Delete>", remove)
            side = ttk.Frame(body)
            side.grid(row=0, column=2, sticky="n", padx=(8, 0))
            for text, cmd in (("Move up", lambda: move(-1)), ("Move down", lambda: move(1)),
                              ("Sort by number", sort_numbers)):
                b = ttk.Button(side, text=text, command=cmd, width=15)
                b.pack(pady=2)
                btns.append(b)
            ttk.Label(side, text="Double-click a file\nto set its position", justify="left").pack(pady=(10, 0))
            # ---- الخيارات
            op = ttk.LabelFrame(win, text="Options")
            op.grid(row=2, column=0, sticky="ew", padx=10, pady=4)
            ttk.Label(op, text="Photo pages:").grid(row=0, column=0, sticky="w", padx=6, pady=2)
            ttk.Radiobutton(op, text="Keep the photo's own shape (best with 'Enhance quality')",
                            variable=v_fit, value="shape").grid(row=0, column=1, sticky="w")
            ttk.Radiobutton(op, text="Fit on an A4 page", variable=v_fit, value="a4").grid(row=1, column=1, sticky="w")
            ttk.Checkbutton(op, text="Add the merged file to the main Files list",
                            variable=v_add).grid(row=2, column=0, columnspan=2, sticky="w", padx=6, pady=2)
            info = ttk.Label(win, text="")
            info.grid(row=3, column=0, sticky="w", padx=12)
            pf = ttk.Frame(win)
            pf.grid(row=4, column=0, sticky="ew", padx=10, pady=(2, 4))
            pf.columnconfigure(0, weight=1)
            pb = ttk.Progressbar(pf, maximum=100, style="Rep.Horizontal.TProgressbar")
            pb.grid(row=0, column=0, sticky="ew")
            st = ttk.Label(pf, text="")
            st.grid(row=1, column=0, sticky="w", pady=(2, 0))
            bt = ttk.Frame(win)
            bt.grid(row=5, column=0, sticky="e", padx=10, pady=(0, 10))

            def close():
                stop.set()
                win.destroy()

            def set_busy(on):
                state["busy"] = on
                for b in btns + [go_btn]:
                    b.config(state="disabled" if on else "normal")

            def finish(dest, pages, err):
                set_busy(False)
                pb.config(value=0 if err else 100)
                if err:
                    st.config(text="Failed: " + err)
                    messagebox.showerror("Merge", err, parent=win)
                    return
                st.config(text="Done: %d pages  ->  %s" % (pages, dest))
                if v_add.get():
                    self.add_paths([dest])
                if messagebox.askyesno("Merge", "Merged %d file(s) into one PDF (%d pages):\n%s\n\nOpen the folder?" % (
                        len(entries), pages, dest), parent=win):
                    try:
                        os.startfile(os.path.dirname(dest))
                    except Exception:
                        pass

            def go():
                if not entries:
                    messagebox.showinfo("Merge", "Add some files first", parent=win)
                    return
                first = entries[0]
                dest = filedialog.asksaveasfilename(
                    parent=win, defaultextension=".pdf", filetypes=[("PDF", "*.pdf")], initialfile="Merged.pdf",
                    initialdir=os.path.dirname(first), title="Save the merged PDF as")
                if not dest:
                    return
                paths, fit = list(entries), v_fit.get() == "a4"
                set_busy(True)
                pb.config(value=0)
                st.config(text="Starting...")

                def work():
                    com = False
                    try:
                        if any(os.path.splitext(x)[1].lower() in OFFICE for x in paths) and HAS_COM:
                            pythoncom.CoInitialize()
                            com = True
                        n = merge_to_pdf(paths, dest, office_pdf=self._office_pdf if HAS_COM else None, fit_a4=fit,
                                         progress=lambda i, t, nm: mq.put(("prog", i, t, nm)), stop=stop)
                        mq.put(("done", dest, n, None))
                    except Exception as e:
                        mq.put(("done", dest, 0, str(e)))
                    finally:
                        if com:
                            try:
                                pythoncom.CoUninitialize()
                            except Exception:
                                pass
                threading.Thread(target=work, daemon=True).start()

            go_btn = ttk.Button(bt, text="Merge to PDF...", style="Go.TButton", command=go)
            go_btn.pack(side="left", padx=4)
            ttk.Button(bt, text="Close", command=close).pack(side="left", padx=4)
            win.protocol("WM_DELETE_WINDOW", close)

            def poll():
                try:
                    while True:
                        m = mq.get_nowait()
                        if m[0] == "prog":
                            pb.config(value=100.0 * m[1] / max(1, m[2]))
                            st.config(text="%d / %d    %s" % (min(m[1] + 1, m[2]), m[2], m[3]) if m[3] else "Saving...")
                        elif m[0] == "done":
                            finish(m[1], m[2], m[3])
                except queue.Empty:
                    pass
                try:
                    if win.winfo_exists():
                        win.after(120, poll)
                except tk.TclError:
                    pass
            def on_drop(event):
                if state["busy"]:
                    return event.action
                paths = []
                for item in self.tk.splitlist(event.data):
                    if os.path.isdir(item):
                        paths += [os.path.join(item, n) for n in sorted(os.listdir(item), key=str.casefold)]
                    else:
                        paths.append(item)
                add(paths)
                return event.action
            if HAS_DND:        # سحب الملفات من الجهاز وإفلاتها على النافذة
                for w in (win, body, lb, op):
                    try:
                        w.drop_target_register(DND_FILES)
                        w.dnd_bind("<<Drop>>", on_drop)
                    except Exception:
                        pass
            add(sel0 or self.files)
            poll()
            win.focus_set()

        # ---------- ملفات
        def add_paths(self, paths):
            """يضيف ملفات. التقليب في الفولدرات وفكّ الـ ZIP في الخلفية، والقايمة بتتحدث مرة واحدة."""
            paths = [p for p in (paths or ()) if p]
            if not paths:
                return 0
            try:
                self._busy_reasons.add("add")
                self._busy_sync()
            except Exception:
                pass

            def work():
                items, notes = [], []
                for p in paths:
                    try:
                        p = os.path.abspath(p)
                    except Exception:
                        continue
                    if os.path.isdir(p):
                        try:
                            names = sorted(os.listdir(p))
                        except Exception as e:   # فولدر مقفول أو مقطوع: نقلب على اللي بعده
                            notes.append(("err", p, "%s: %s" % (type(e).__name__, e)))
                            continue
                        todo = [os.path.join(p, n) for n in names]
                    else:
                        todo = [p]
                    for f in todo:
                        if f.lower().endswith(".zip") and os.path.isfile(f):
                            try:                 # ملف مضغوط من الواتساب: نفكّه ونضيف اللي جواه
                                got = unzip_files(f)
                            except Exception as e:
                                notes.append(("zipbad", f, str(e)))
                                continue
                            if got:
                                items.extend(got)
                                notes.append(("zipok", f, len(got)))
                            else:
                                notes.append(("zipbad", f, 0))
                            continue
                        items.append(f)
                self.q.put(("add", items, notes))

            try:
                threading.Thread(target=work, daemon=True, name="add-files").start()
            except Exception:
                self._commit_added(paths, ())
            return 0

        def _commit_added(self, items, notes=()):
            """يدخل الملفات اللي الخلفية لقتها في القايمة مرة واحدة، على خيط الواجهة."""
            for note in (notes or ()):
                try:
                    if note[0] == "err":
                        self._err_log("folder: " + note[1], note[2])
                        self._notice_once("folder", "مش عارف أقرا الفولدر\n%s\n%s\n\nالتفاصيل في error_log.txt"
                                          % (note[1], note[2]))
                    elif note[0] == "zipok":
                        self.log.insert("end", "ZIP %s: %d file(s)\n" % (os.path.basename(note[1]), note[2]))
                        self.log.yview_moveto(1)
                    elif note[0] == "zipbad":
                        self.log.insert("end", "ZIP %s: مفيش ملفات مفهومة جواه\n" % os.path.basename(note[1]))
                        self.log.yview_moveto(1)
                except Exception:
                    pass
            was_empty = not self.files        # أول ملفات في دفعة جديدة
            new = []
            for f in (items or ()):
                try:
                    if (os.path.isfile(f) and os.path.splitext(f)[1].lower() in EXTS
                            and not os.path.basename(f).startswith("~$") and f not in self.files):
                        self.files.append(f)
                        new.append(f)
                except Exception:
                    pass
            if not new:
                return 0
            self._snapshot("add")
            try:
                self._inherit_copies(new)      # الملف الجديد ياخد رقم النسخ اللي في اللوحة
            except Exception:
                pass
            self._smart_off_by_user = False    # دفعة جديدة: نشوف تاني لو محتاجة Smart
            if was_empty:                      # دفعة جديدة: سؤال البوكلت و ٢/٤ يتسألوا تاني
                self._booklet_job_lang = None
                self._batch_cfg = None
                self._batch_asked = False
            self._auto_sort_files(by_name=True, force=True)
            self._refresh_files()
            # العدّ الأول: هو اللي بيفتح الملف مرة واحدة ويصنّفه، فالتصنيف مش بيفتحه تاني
            self._count_pages_async(new)
            self._classify_async()
            self._convert_async([f for f in new if os.path.splitext(f)[1].lower() in OFFICE])
            self._last_add_ts = time.time()
            self.after(700, self._ask_slide_early)     # نافذة السلايد تظهر على طول
            return len(new)

        def _on_drop(self, event):
            self.add_paths(self.tk.splitlist(event.data))
            return event.action

        def _dnd_files_box(self):
            """خانة الملفات نفسها تستقبل السحب: نفس Add files بالظبط، من غير نافذة.
            اللي بيتسحب عليها بيتحل هنا بس (break) عشان ما يتضافش مرتين."""
            if not HAS_DND:
                return
            try:
                box = getattr(self.lb_files, "cv", self.lb_files)
            except Exception:
                box = self.lb_files
            for w in (self.lb_files, box):
                try:
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._on_drop_box)
                except Exception:
                    pass
            try:
                box.bind("<Enter>", lambda e: None, add="+")
            except Exception:
                pass

        def _on_drop_box(self, event):
            try:
                self.add_paths(self.tk.splitlist(event.data))
            except Exception as e:
                try:
                    self.log.insert("end", "Drop failed: %r\n" % (e,))
                except Exception:
                    pass
            return "break"          # ات handled هنا: نافذة البرنامج ما تتعاملش معاه تاني

        def add_files(self):
            pats = " ".join("*" + e for e in sorted(EXTS))
            self.add_paths(filedialog.askopenfilenames(
                filetypes=[("Supported files", pats), ("Zip", "*.zip"), ("All files", "*.*")]))

        def add_folder(self):
            d = filedialog.askdirectory()
            if d:
                self.add_paths([d])

        # ---------- رجوع خطوة لورا (Ctrl+Z)
        def _snapshot(self, why=""):
            """يحفظ صورة من حالة الملفات قبل أي خطوة بتغيّرها، عشان Ctrl+Z يرجّعها."""
            try:
                stack = getattr(self, "_undo", None)
                if stack is None:
                    stack = self._undo = []
                stack.append({
                    "why": why,
                    "files": list(self.files),
                    "sel": list(self.lb_files.curselection()) if self.files else [],
                    "done": set(getattr(self, "done_files", ()) or ()),
                    "copies": dict(getattr(self, "file_copies", {}) or {}),
                    "kind": dict(getattr(self, "kind_override", {}) or {}),
                    "kind_cache": dict(getattr(self, "kind_cache", {}) or {}),
                    "printed": dict(getattr(self, "printed_mode", {}) or {}),
                    "split_one": getattr(self, "split_one", None),
                    "vars": {k: v.get() for k, v in self.v.items() if v is not None},
                    "slide_cfg": dict(self._slide_cfg) if self._slide_cfg else None,
                    "batch_cfg": dict(self._batch_cfg) if self._batch_cfg else None,
                    "batch_asked": bool(self._batch_asked),
                    "manual_keys": set(self._manual),
                })
                del stack[:-30]
            except Exception:
                pass

        def _undo_last(self, event=None):
            """Ctrl+Z: يرجّع الملفات والاختيارات زي ما كانت قبل آخر خطوة."""
            stack = getattr(self, "_undo", None)
            if not stack:
                try:
                    self.bell()
                    self.log.insert("end", "مفيش خطوة ترجعها\n")
                    self.log.yview_moveto(1)
                except Exception:
                    pass
                return "break"
            snap = stack.pop()
            try:
                self.files = list(snap.get("files") or [])
                self.done_files = set(snap.get("done") or ())
                try:
                    self.file_copies = dict(snap.get("copies") or {})
                except Exception:
                    pass
                self.kind_override = dict(snap.get("kind") or {})
                self.kind_cache = dict(snap.get("kind_cache") or {})
                try:
                    self.printed_mode = dict(snap.get("printed") or {})
                except Exception:
                    pass
                self._copies_busy = True       # الرجوع مش تغيير من المستخدم: ما يوزّعش النسخ تاني
                self._manual = set(snap.get("manual_keys", self._manual))
                try:
                    for k, val in (snap.get("vars") or {}).items():     # الإعدادات كمان، مش الملفات بس
                        if k in self.v:
                            self._set_auto(k, val)
                finally:
                    self._copies_busy = False
                try:                            # وأي توزيع كان مستني يلغي نفسه
                    if getattr(self, "_copies_after", None) is not None:
                        self.after_cancel(self._copies_after)
                except Exception:
                    pass
                self._copies_after = None
                self._slide_cfg = snap.get("slide_cfg")
                self._batch_cfg = dict(snap.get("batch_cfg")) if snap.get("batch_cfg") else None
                self._batch_asked = bool(snap.get("batch_asked"))
                self.split_one = snap.get("split_one")
                try:
                    self._mark_pages_chip()
                    self._show_handling()
                except Exception:
                    pass
                sel = [i for i in (snap.get("sel") or []) if 0 <= i < len(self.files)]
                self._sort_pending = False     # تراجع: الترتيب اللي رجّعه هو اللي يمشي
                self._refresh_files(sel[0] if sel else None)
                if sel:
                    try:
                        self.lb_files.selection_clear(0, "end")
                        for i in sel:
                            self.lb_files.selection_set(i)
                    except Exception:
                        pass
                self.save_now()
                try:
                    self.log.insert("end", "رجعت خطوة لورا\n")
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            except Exception:
                pass
            return "break"

        def _flow_file_buttons(self, event=None):
            """زراير الملفات بتتوزع على قد عرض لافته الملفات.

            كانوا في سطر واحد ثابت: على نافذة ضيقة أو بشاشة مكبّرة (125-150%) السطر
            كان بيطول عن اللافته، فـ«استبدال» و Clear يخرجوا بره الحد ويختفوا.
            دلوقتي: لو السطر مش سايبه، آخر زرار ينزل سطر جديد — الترتيب زي ما هو."""
            try:
                btns = getattr(self, "_fb_btns", None)
                bar = getattr(self, "_fb", None)
                if not btns or bar is None:
                    return
                W = bar.winfo_width()
                panel = bar.master
                try:
                    pw = panel.winfo_width()
                except Exception:
                    pw = 0
                if pw > 20:                     # ما نتعداش حدود اللافته نفسها
                    W = min(W, pw - 10)
                if W <= 1:
                    return
                gap = 6                         # padx 2+2 وفرق بسيط
                need = [max(40, b.winfo_reqwidth()) + gap for b in btns]
                rows, cur, curw = [], [], 0
                for k, w in enumerate(need):
                    if cur and (curw + w) > (W - 4):
                        rows.append(cur)
                        cur, curw = [], 0
                    cur.append(k)
                    curw += w
                if cur:
                    rows.append(cur)
                rh = max([b.winfo_reqheight() for b in btns] + [22]) + 4
                sig = (tuple(tuple(r) for r in rows), int(rh))
                if sig != getattr(self, "_fb_sig", None):
                    self._fb_sig = sig
                    for b in btns:
                        b.grid_forget()
                    for r, idxs in enumerate(rows):
                        for c, k in enumerate(idxs):
                            btns[k].grid(row=r, column=c, padx=2, pady=1, sticky="w")
                h = int(rh * len(rows))
                try:
                    if int(bar.cget("height")) != h:
                        bar.configure(height=h)
                except Exception:
                    pass
            except Exception:
                pass


        def replace_original(self, wh_mm=None, paths=None, parent=None):
            """مقاس صفحات كل ملف مختار بيتكتب جوه الملف الأصلي نفسه (استبدال، من غير نسخة احتياطية).
            paths: الملفات المختارة في نافذة المقاسات — من غيرها بياخد المختار من لستة الملفات."""
            if paths is None:
                sel = list(self.lb_files.curselection())
                paths = [self.files[i] for i in sel if 0 <= i < len(self.files)]
                keep_sel = sel[0] if sel else 0
            else:
                paths = [p for p in (paths or []) if p]
                keep_sel = None
            if not paths:
                messagebox.showinfo("استبدال", "اختار ملف أو أكتر من اللسته الأول، وبعدين دوس استبدال.",
                                    parent=parent)
                return
            pdfs = [p for p in paths if os.path.splitext(p)[1].lower() == ".pdf"]
            if not pdfs:
                messagebox.showinfo("استبدال", "الاستبدال بيشتغل على ملفات PDF بس. "
                                               "المختار كله مش PDF، فمفيش حاجة اتعملت.", parent=parent)
                return
            skipped = [p for p in paths if p not in pdfs]
            what = ("مقاس الملف نفسه" if wh_mm is None
                    else "%.0f×%.0f مم" % (wh_mm[0], wh_mm[1]))
            self.log.insert("end", "استبدال: %d ملف (%s)...\n" % (len(pdfs), what))
            self.log.yview_moveto(1)

            def work():
                done, same, fails = [], [], []
                for p in pdfs:
                    name = os.path.basename(p)
                    try:
                        target = wh_mm or pdf_first_size_mm(p)
                        if not target:
                            fails.append("%s: مقدرتش أقرا مقاسه" % name)
                            continue
                        if pdf_pages_match_mm(p, target):
                            same.append("%s (%.0f×%.0f مم)" % (name, target[0], target[1]))
                            continue
                        replace_pdf_size(p, target)
                        done.append("%s → %.0f×%.0f مم" % (name, target[0], target[1]))
                    except Exception as e:
                        fails.append("%s: %s" % (name, e))
                for p in skipped:
                    fails.append("%s: مش PDF" % os.path.basename(p))
                self.q.put(("replaced", done, same, fails, pdfs, keep_sel))

            threading.Thread(target=work, daemon=True).start()

        def _after_replace(self, done, same, fails, paths, keep_sel):
            """بعد الاستبدال: اللوج، وإعادة تحميل الملفات عشان المعاينة والصف يوروا المقاس الجديد."""
            try:
                for line in done:
                    self.log.insert("end", "استبدال: %s\n" % line)
                for line in same:
                    self.log.insert("end", "استبدال: %s — المقاس هو هو، ما اتغيّرش\n" % line)
                for line in fails:
                    self.log.insert("end", "استبدال فشل: %s\n" % line)
                self.log.yview_moveto(1)
            except Exception:
                pass
            try:
                if paths:
                    self._count_pages_async(list(paths))
            except Exception:
                pass
            try:
                if keep_sel is None:
                    self._refresh_files()          # من نافذة المقاسات: من غير تحديد قديم
                else:
                    self._refresh_files(keep_sel)  # بيعيد قراية الملف المفتوح من القرص
            except Exception:
                pass
            msg = "اتعمل استبدال لـ %d ملف." % len(done)
            if done:
                msg += "\n" + "\n".join(done[:8])
            if same:
                msg += "  %d ملف مقاسه كان هو هو فما اتغيّرش." % len(same)
            if fails:
                msg += "  فشل %d: %s" % (len(fails), "; ".join(fails[:4]))
            messagebox.showinfo("استبدال", msg)

        def remove_sel(self):
            self._snapshot("remove")
            sel = list(self.lb_files.curselection())
            at = sel[0] if sel else None       # مكان أول ملف اتمسح
            for i in reversed(sel):
                try:
                    self.done_files.discard(self.files[i])
                except Exception:
                    pass
                del self.files[i]
            self._refresh_files(at)            # الاختيار يروح للملف اللي بعده، مش لأول واحد من فوق
            if not self.files:
                self._reset_slide_cfg()        # دفعة جديدة: اختيار ٢/٤ يخلص، والإعدادات العامة زي ما هي

        TEXT_DEFAULTS = dict(handling="scale", scale_mode="fit", multi_n="2", multi_order="Horizontal",
                             multi_border=True, multi_gap="5", duplex=True, flip="long",
                             autorotate=True, autocenter=True, orient="Auto portrait/landscape",
                             range="all", pages_text="", subset="All pages in range", reverse=False,
                             paper_by_pdf=False, split="files")

        def _apply_text_defaults(self):
            """مسح الملفات بيرجّع إعدادات النص العادي (A4) بدل إعدادات السلايد."""
            for k, val in self.TEXT_DEFAULTS.items():
                if k in self.v and self.v[k] is not None:
                    self._set_auto(k, val)
            try:
                self._show_handling()
            except Exception:
                pass

        def clear(self):
            """يفضّي القايمة وحالة الدفعة بس، من غير تغيير إعدادات الطباعة أو المكن أو الأنواع المحفوظة."""
            self._snapshot("clear")
            self.files = []
            self._sort_pending = False
            self.done_files.clear()
            self.file_copies.clear()
            self._booklet_job_lang = None
            self._batch_cfg = None             # Clear بينهي اختيار ٢/٤ للدفعة
            self._batch_asked = False
            if self.split_one:
                self._clear_split_one()
                self._set_auto("split", "files")    # Pages المؤقت مربوط بالملف اللي اتمسح
            self._refresh_files()

        def _reset_slide_cfg(self):
            """دفعة جديدة: اختيار ٢/٤ بتاع الدفعة بيخلص. الإعدادات العامة المحفوظة وتصحيحات الملفات بتفضل."""
            self._booklet_job_lang = None      # دفعة جديدة: سؤال البوكلت يتسأل تاني
            self._batch_cfg = None
            self._batch_asked = False

        # ---------- عدد صفحات كل ملف + الإجمالي
        def _row_parts(self, f):
            """اسم الملف، والنص اللي بيتحاذى على اليمين (عدد الصفحات)."""
            name = os.path.basename(f)
            n = self.pages.get(f)
            if f in self.locked and not n:
                return name, "password"
            if n is not None:
                return name, "%d" % n      # الرقم بس: كلمة pages بقت في هيدر القايمة مرة واحدة
            if os.path.splitext(f)[1].lower() in OFFICE:
                st = self.office_state.get(f)
                return name, ("converting..." if st == "pending" else
                              "conversion failed" if st == "failed" else "...")
            return name, "..."

        def _list_font(self):
            f = self.lb_files.cget("font")
            key = str(f)
            if getattr(self, "_lbf_key", None) != key:
                self._lbf = None
                try:
                    if isinstance(f, str) and f in tkfont.names(self):
                        self._lbf = tkfont.nametofont(f, root=self)
                    else:
                        self._lbf = tkfont.Font(root=self, font=f)
                except Exception:
                    self._lbf = None
                self._lbf_key = key
            return self._lbf

        def _row_text(self, f):
            """الصف: الاسم على الشمال، وعدد الصفحات في عمود واحد على اليمين."""
            name, tail = self._row_parts(f)
            try:                        # النسخ بتاعة الملف تبان هنا كمان (x3)
                _cp = int(self.file_copies.get(f, 1) or 1)
            except Exception:
                _cp = 1
            if _cp > 1:
                tail = (tail + "   x%d" % _cp) if tail else ("x%d" % _cp)
            fnt = self._list_font()
            if not fnt:
                return name + "   " + tail
            try:
                sp = fnt.measure(" ") or 4
                nw, tw = fnt.measure(name), fnt.measure(tail)
                target = getattr(self, "_row_px", 0) or 360
                k = int(round((target - nw - tw) / float(sp)))
                if k < 2:
                    k = 2
                return name + (" " * k) + tail
            except Exception:
                return name + "   " + tail

        def _refresh_row(self, f):
            if f in self.files:
                i = self.files.index(f)
                if getattr(self, "_ft", False):
                    self.lb_files.set_row(i, *self._row_parts(f))
                    return
                was = i in self.lb_files.curselection()
                self.lb_files.delete(i)
                self.lb_files.insert(i, self._row_text(f))
                if was:
                    self.lb_files.selection_set(i)

        def _update_total(self):
            total = sum(self.pages.get(f, 0) for f in self.files)
            failed = sum(1 for f in self.files if self.office_state.get(f) == "failed")
            pending = sum(1 for f in self.files if f not in self.pages and self.office_state.get(f) != "failed")
            n = len(self.files)
            txt = "Total: {:,} pages in {} file{}".format(total, n, "" if n == 1 else "s")
            if failed:
                txt += "   (%d file%s could not be counted)" % (failed, "" if failed == 1 else "s")
            if pending:
                txt += "   counting..."
            self.lb_total.config(text=txt)

        def _count_pages_async(self, paths):
            todo = [p for p in paths if p not in self.pages and os.path.splitext(p)[1].lower() not in OFFICE]
            if not todo or fitz is None:
                return
            try:                       # الملف بيتفتح مرة واحدة: العدّ والتصنيف من نفس الفتحة
                self._counting |= set(todo)
            except Exception:
                self._counting = set(todo)
            self._count_total += len(todo)
            self._count_left += len(todo)
            self._busy_reasons.add("count")
            self._busy_sync()

            def work():
                for p in todo:
                    d = None
                    try:
                        d = open_doc(p)
                        n = d.page_count
                        try:
                            _k = _doc_kind(d, os.path.basename(p))
                            if _k == "unsure":     # مش واضح: المقاس اللي اتعلمه يفصل
                                _k = self._learned_kind_mm(self._doc_first_mm(d)) or _k
                            self.kind_cache[p] = _k
                        except Exception:
                            pass
                    except PasswordNeeded:
                        self.q.put(("needpass", p))
                        continue
                    except Exception:
                        n = 0
                    finally:      # الملف يتقفل حتى لو العدّ فشل، مش يتساب مفتوح
                        if d is not None:
                            try:
                                d.close()
                            except Exception:
                                pass
                    self.q.put(("pages", p, n))
                self.q.put(("sort",))
            threading.Thread(target=work, daemon=True).start()

        # ---------- Office: تحويل لـ PDF مرة واحدة (كاش) + عدّ صفحات + معاينة
        def _cached_office(self, f):
            hit = self.office_pdf.get(f)
            try:
                if hit and hit[0] == os.path.getmtime(f) and os.path.exists(hit[1]):
                    return hit[1]
            except OSError:
                pass
            return None

        def _office_pdf(self, f):
            """PDF محوّل للملف (من الكاش لو اتحوّل قبل كده)."""
            with self.conv_lock:
                pdf = self._cached_office(f)
                if pdf:
                    return pdf
                if self.tmpdir is None:
                    self.tmpdir = tempfile.mkdtemp(prefix="bprint_")
                pdf = convert_office(f, self.tmpdir)
                self.office_pdf[f] = (os.path.getmtime(f), pdf)
                return pdf

        def _convert_async(self, paths):
            paths = [p for p in paths if p not in self.pages]
            if not paths:
                return
            if not (HAS_COM and fitz):
                for p in paths:
                    self.office_state[p] = "failed"
                    self._refresh_row(p)
                self._update_total()
                self.log.insert("end", "Office files need pywin32 + Microsoft Office installed")
                return
            todo = [p for p in paths if self.office_state.get(p) != "pending"]
            for p in todo:
                self.office_state[p] = "pending"
                self._refresh_row(p)
            self._update_total()
            if todo:
                self._office_total += len(todo)
                self._office_left += len(todo)
                self._busy_reasons.add("office")
                self._busy_sync()

            def work():
                try:
                    pythoncom.CoInitialize()
                except Exception:
                    pass
                for p in todo:
                    try:
                        pdf = self._office_pdf(p)
                        d = fitz.open(pdf)
                        n = d.page_count
                        d.close()
                        self.q.put(("office", p, n, ""))
                    except Exception as e:
                        self.q.put(("office", p, None, str(e)))
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            threading.Thread(target=work, daemon=True).start()

        def _sort_rank(self, f):
            """0 = مستند A4 بالطول، 2 = سلايدات (بالبوربوينت أو بالعرض)، 1 = لسه مش معروف.
            مش بيفتح الملفات هنا: بيستخدم اللي اتعرف قبل كده، وإلا امتداد الملف."""
            try:
                k = self.kind_override.get(f) or self.kind_cache.get(f)
                if k is None:
                    ext = os.path.splitext(f)[1].lower()
                    if OFFICE.get(ext) == "ppt":
                        return 2
                    return 1
                if k == "slides":
                    return 2
                if k == "booklet":
                    return 0                 # البوكلت على A4: بيتطبع مع المستندات
                if k == "unsure":
                    return 1
                return 0
            except Exception:
                return 1

        def _name_key(self, path):
            """مفتاح ترتيب بالاسم: الأرقام تتقرا رقمية، يعني 2 قبل 10 مش 10 قبل 2."""
            try:
                parts = re.split(r"(\d+)", os.path.basename(path).lower())
                return [(0, int(p)) if p.isdigit() else (1, p) for p in parts]
            except Exception:
                return [(1, os.path.basename(path).lower())]

        def _kind_group(self, f):
            """نوع الملف من امتداده بس: 2 = سلايدات، 0 = مستندات."""
            try:
                return 2 if OFFICE.get(os.path.splitext(f)[1].lower()) == "ppt" else 0
            except Exception:
                return 0

        def _sort_after_change(self, f):
            """الترتيب اللي اتأجل وقت تغيير النوع: بيتعمل أول ما يروح لملف تاني،
            والملف اللي رايح له يفضل مختار وظاهر في القايمة."""
            try:
                if not self._auto_sort_files(force=True):
                    return False
            except Exception:
                return False
            try:
                idx = self.files.index(f)
            except ValueError:
                idx = 0
            self._refresh_files(idx)       # يرسم من جديد ويفضل مختار على نفس الملف
            try:
                self.lb_files.see(idx)     # والملف اللي رايح له يفضل باين في القايمة
            except Exception:
                pass
            self._sync_enh()
            return True

        def _auto_sort_files(self, by_name=False, force=False):
            """يرتّب القايمة. لو الدفعة كلها نوع واحد (كلها مستندات أو كلها سلايدات) والطلب جاي من الإضافة،
            الترتيب بالاسم والأرقام. لو فيهم النوعين مع بعض: المستندات فوق والسلايدات بعدها،
            والترتيب جوه كل مجموعة زي ما هو. بيرجع True لو الترتيب اتغيّر.
            لو في تغيير نوع مستني (force=False) مابيرتبش: الصف مايتحركش تحت إيده."""
            try:
                if getattr(self, "_sort_pending", False) and not force:
                    return False               # مستني لما يروح لملف تاني
                self._sort_pending = False     # أي ترتيب بيخلص اللي كان مستني
                if len(self.files) < 2:
                    return False
                if by_name:
                    self._name_mode = len({self._kind_group(f) for f in self.files}) == 1
                if getattr(self, "_name_mode", False):
                    ranks = {self._sort_rank(f) for f in self.files}
                    if 1 not in ranks and len(ranks) > 1:
                        self._name_mode = False      # بقى فيهم النوعين فعلاً: نرجع للترتيب القديم
                if getattr(self, "_name_mode", False):
                    new = sorted(self.files, key=self._name_key)
                    msg = "Files reordered by name."
                else:
                    keyed = [(self._sort_rank(f), i, f) for i, f in enumerate(self.files)]
                    new = [f for _, _, f in sorted(keyed)]
                    msg = "Files reordered: A4 documents first, then slides."
                if new == self.files:
                    return False
                self.files = new
                try:
                    self.log.insert("end", msg + "\n")
                    self.log.yview_moveto(1)
                except Exception:
                    pass
                return True
            except Exception:
                return False

        def _move_file(self, src, dst):
            """سحب ملف لفوق أو لتحت في القايمة بيغيّر ترتيب الطباعة."""
            try:
                n = len(self.files)
                if n < 2 or src == dst or not (0 <= src < n) or not (0 <= dst < n):
                    return
                f = self.files.pop(src)
                self.files.insert(dst, f)
                self._sort_pending = False     # سحب بإيده: الترتيب اللي عمله هو اللي يمشي
                if getattr(self, "_ft", False):
                    self._apply_list()
                    try:      # الترتيب اتغيّر: نفس القواعد تتحسب من جديد
                        self._sync_copy_rule()
                    except Exception:
                        pass
                    self.lb_files.selection_set(dst)
                else:
                    self._refresh_files()
                self._update_total()
                self.load_doc(f)
                self.schedule_preview()
            except Exception:
                pass

        def _set_radio_enabled(self, rb, enabled):
            """يفتح/يقفل خيار راديو بهدوء."""
            if rb is None:
                return
            try:
                rb.state(["!disabled"] if enabled else ["disabled"])
            except Exception:
                try:
                    rb.config(state="normal" if enabled else "disabled")
                except Exception:
                    pass

        def _over_split_pages(self, xr, yr):
            """الماوس وقت السحب فوق خانة Pages؟"""
            try:
                w = self.rb_split_pages
                if not w.winfo_ismapped():
                    return False
                x0, y0 = w.winfo_rootx(), w.winfo_rooty()
                return (x0 - 30 <= xr <= x0 + w.winfo_width() + 40
                        and y0 - 14 <= yr <= y0 + w.winfo_height() + 14)
            except Exception:
                return False

        def _mark_pages_chip(self):
            """علامة على خانة Pages: اسم الملف اللي اتفعّل، بلون مميز."""
            try:
                rb = self.rb_split_pages
                st = ttk.Style(self)
                if self.split_one:
                    st.configure("SplitOne.TRadiobutton", foreground="#0f8c46")
                    rb.configure(text="Pages  \u2190  " + short_text(os.path.basename(self.split_one), 22),
                                 style="SplitOne.TRadiobutton")
                else:
                    rb.configure(text="Pages (split each file across the printers)", style="TRadiobutton")
            except Exception:
                pass

        def _drop_on_pages(self, i):
            """ملف اتسحب على خانة Pages: يتطبع هو لوحده، والخانة تتعطل تاني بعد الإرسال."""
            try:
                if not (0 <= i < len(self.files)):
                    return
                self.split_one = self.files[i]
                self._set_radio_enabled(self.rb_split_pages, True)
                self.v["split"].set("pages")
                self._mark_pages_chip()
                try:
                    self.log.insert("end", "Pages: only %s will be printed.\n" % os.path.basename(self.split_one))
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            except Exception:
                pass

        def _on_split_change(self):
            try:
                if self.v["split"].get() != "pages":
                    self._clear_split_one()
            except Exception:
                pass

        def _clear_split_one(self):
            if getattr(self, "split_one", None):
                self.split_one = None
                self._mark_pages_chip()
                try:
                    self._sync_copy_rule()
                except Exception:
                    pass

        def _sync_copy_rule(self):
            """قواعد خيارات Split by:
            - Full copy on every printer: يتقفل بس لما أعداد النسخ تختلف بين الملفات (واحد ٢ وواحد ٣…).
              لو كلهم نفس العدد — ١ أو ٢ أو ٣ — أو فيه ملف واحد، يفضل شغال عادي.
            - Pages: يتقفل لو القايمة فيها أكتر من ملف.
            ولو الخيار المقفول كان هو المختار، نرجّع Files (أول اختيار من الشمال)."""
            try:
                nums = set()
                for f in self.files:
                    try:
                        nums.add(max(1, int(self.file_copies.get(f, 1) or 1)))
                    except Exception:
                        nums.add(1)
                mixed = len(nums) > 1
            except Exception:
                mixed = False
            try:
                multi = len(self.files) > 1
            except Exception:
                multi = False
            rb_all = getattr(self, "rb_split_all", None)
            rb_pages = getattr(self, "rb_split_pages", None)
            if rb_all is None and rb_pages is None:
                return
            one = bool(getattr(self, "split_one", None))
            self._set_radio_enabled(rb_all, not mixed)
            self._set_radio_enabled(rb_pages, (not multi) or one)
            try:
                cur = self.v["split"].get()
            except Exception:
                cur = ""
            if (mixed and cur == "all") or (multi and cur == "pages" and not one):
                try:
                    self._set_auto("split", "files")     # وضع مش ينفع في الحالة دي: يتصحّح
                except Exception:
                    pass

        def _apply_list(self):
            """يرسم القايمة كلها من الحالة الحقيقية مرة واحدة: الاسم والنوع والعلامة والنسخ،
            وكل صف معاه مسار ملفه — فالحالة بتبع الملف حتى لو الترتيب اتغيّر."""
            try:
                if not getattr(self, "_ft", False):
                    return False
                self.lb_files.set_state(
                    [self._row_parts(f) for f in self.files],
                    kinds=[self._kind_quick(f) for f in self.files],
                    done=[f in getattr(self, "done_files", ()) for f in self.files],
                    copies=[self.file_copies.get(f, 1) for f in self.files],
                    keys=list(self.files))
                return True
            except Exception:
                try:                     # لو حصل أي حاجة غريبة: الطريقة القديمة، عشان القايمة ما تفضلش فاضية
                    self.lb_files.set_rows([self._row_parts(f) for f in self.files])
                    self._sync_kinds()
                    self._sync_done()
                    self.lb_files.set_copies([self.file_copies.get(f, 1) for f in self.files])
                    return True
                except Exception:
                    return False

        def _sync_copies(self):
            """يخلي خانة النسخ جنب كل ملف مطابقة للمحفوظ (الافتراضي ١)."""
            try:
                self._apply_list()
            except Exception:
                pass
            try:
                self._sync_copy_rule()
            except Exception:
                pass

        def _on_copy_change(self, i, v, save=True):
            """عدد النسخ بيتحفظ على مسار الملف نفسه. i = مسار الملف، أو رقم الصف لو مفيش مسار."""
            try:
                if isinstance(i, str):
                    f = i
                elif 0 <= int(i) < len(self.files):
                    f = self.files[int(i)]
                else:
                    return
                self.file_copies[f] = max(1, min(999, int(v)))
                if save:
                    self.save_now()
                self._sync_copy_rule()
                self._apply_list()      # الرقم بيترسم من مسار الملف، مش من رقم الصف اللي اتفتح
            except Exception:
                pass

        def _panel_copies(self, default=1):
            """الرقم اللي في خانة Copies فوق."""
            try:
                return max(1, min(999, int(self.v["copies"].get())))
            except Exception:
                return default

        def _set_copies_all(self, n, save=True, snap=True):
            """خانة Copies بتحط الرقم لكل الملفات في القايمة مرة واحدة، بنفس مخزن نسخ الملف."""
            if getattr(self, "_copies_busy", False):
                return 0
            try:
                n = max(1, min(999, int(n)))
            except Exception:
                return 0
            files = list(getattr(self, "files", ()) or ())
            changed = [f for f in files if int(self.file_copies.get(f, 1) or 1) != n]
            if not changed:
                return 0
            if snap:
                self._snapshot("copies")          # خطوة واحدة: Ctrl+Z يرجّع أرقام كل الملفات
            for f in changed:
                self.file_copies[f] = n
            if save:
                self.save_now()
            self._sync_copy_rule()                # نفس قواعد Split by (قفل Full copy)
            self._apply_list()                    # الأرقام تترسم من مسار الملف
            try:
                self._update_total()
            except Exception:
                pass
            return len(changed)

        def _on_panel_copies(self, *a):
            """اتغيّرت خانة النسخ: نستنى الكتابة تخلص وبعدين نمشي الرقم على كل الملفات."""
            if getattr(self, "_copies_busy", False):
                return
            try:
                if getattr(self, "_copies_after", None) is not None:
                    self.after_cancel(self._copies_after)
            except Exception:
                pass
            try:
                self._copies_after = self.after(400, self._apply_panel_copies)
            except Exception:
                self._copies_after = None

        def _apply_panel_copies(self):
            self._copies_after = None
            try:
                self._set_copies_all(self._panel_copies())
            except Exception:
                pass

        def _inherit_copies(self, files):
            """الملفات الجديدة بتاخد عدد النسخ اللي في اللوحة وقت ما اتضافت — حتى لو ١.
            كده ملف اترجع للقايمة مايفضلش شايل رقم نسخ قديم من طبعة قديمة."""
            n = self._panel_copies()
            k = 0
            for f in files or ():
                if int(self.file_copies.get(f, 1) or 1) != n:
                    self.file_copies[f] = n
                    k += 1
            return k

        def _copies_for(self, items, files):
            """عدد النسخ لكل ملف بعد التحويل (Word/Excel بيبقى PDF باسم جديد)."""
            out, by_name = {}, {}
            for f in files:
                by_name.setdefault(os.path.basename(f), []).append(f)
            for pth, nm in items:
                lst = by_name.get(nm) or []
                if lst:
                    f0 = lst.pop(0)
                    try:
                        out[pth] = max(1, min(999, int(self.file_copies.get(f0, 1) or 1)))
                    except Exception:
                        out[pth] = 1
            return out

        def _refresh_files(self, sel=None):
            """يرسم القايمة من جديد. sel = رقم الملف اللي يفضل مختار (بدل ما يرجع لأول واحد)."""
            try:      # قواعد Split by تتبع عدد الملفات: Pages يتفتح تاني لما تفضل القايمة ملف واحد
                self._sync_copy_rule()
            except Exception:
                pass
            if getattr(self, "_ft", False):
                self._apply_list()
                self._update_total()
                if self.files:
                    i = 0 if sel is None else max(0, min(int(sel), len(self.files) - 1))
                    try:
                        self.lb_files.selection_clear(0, "end")
                    except Exception:
                        pass
                    self.lb_files.selection_set(i)
                    self.load_doc(self.files[i])
                else:
                    self.load_doc(None)
                return
            self.lb_files.delete(0, "end")
            try:
                w = self.lb_files.winfo_width()
                self._row_px = (w - 26) if w > 140 else 360
            except Exception:
                self._row_px = 360
            for f in self.files:
                self.lb_files.insert("end", self._row_text(f))
            self._update_total()
            if self.files:
                i = 0 if sel is None else max(0, min(int(sel), len(self.files) - 1))
                self.lb_files.selection_set(i)
                self.load_doc(self.files[i])
            else:
                self.load_doc(None)
            self._sync_enh()

        def _on_file_select(self, ev):
            sel = self.lb_files.curselection()
            if sel and sel[0] < len(self.files):
                f = self.files[sel[0]]
                # راح لملف تاني؟ الترتيب اللي اتأجل وقت تغيير النوع بيتعمل دلوقتي
                if getattr(self, "_sort_pending", False) and self._sort_after_change(f):
                    return
                self.load_doc(f)
            self._sync_enh()

        def selected_file(self):
            sel = self.lb_files.curselection()
            return self.files[sel[0]] if sel else (self.files[0] if self.files else None)

        # ---------- المعاينة
        def save_enhanced_pdf(self, path, prm=None, rects=None, crop=None, dpi=None,
                              progress=None, stop=None):
            """يحفظ نسخة محسّنة من الملف جنبه: <الاسم>_enh.pdf (وبعدها _enh2 و_enh3...).
            كل صفحة بتترسم بنفس خطوات الطباعة (قص الورقة، الميل، التحديد اليدوي، التحسين)،
            والأصل ما بيتلمسش خالص. بيرجّع dict(path=..., pages=..., err=...)."""
            res = dict(path="", pages=0, err="")
            src = out = None
            try:
                src = open_doc(path)
            except Exception as e:
                res["err"] = str(e)
                return res
            try:
                if prm is None:
                    prm = self._enh_params()
                if crop is None:
                    try:
                        crop = float(self.enh_cfg.get("crop", ENH_DEFAULT["crop"]) or 0)
                    except Exception:
                        crop = 100.0
                rects = rects or {}
                if dpi is None:
                    dpi = ENH_SAVE_DPI        # النسخة المحفوظة 300 dpi (الطباعة على إعداد الطباعة)
                dpi = max(72, min(600, int(dpi)))
                n = int(src.page_count)
                if n <= 0:
                    res["err"] = "الملف مفيهوش صفحات"
                    return res
                out = fitz.open()
                for i in range(n):
                    if stop is not None and stop.is_set():
                        break
                    img = enhanced_page_image(src, i, dpi / 72.0, crop=crop,
                                              rect=(rects.get(i) if rects else None), prm=prm)
                    if img.mode not in ("RGB", "L"):
                        img = img.convert("RGB")
                    page = out.new_page(width=img.width * 72.0 / dpi, height=img.height * 72.0 / dpi)
                    buf = io.BytesIO()
                    img.save(buf, format="JPEG", quality=92, optimize=True)
                    page.insert_image(page.rect, stream=buf.getvalue())
                    res["pages"] = i + 1
                    if progress is not None:
                        try:
                            progress(i + 1, n)
                        except Exception:
                            pass
                if stop is not None and stop.is_set():
                    res["err"] = "اتلغى (النافذة اتقفلت)"
                    res["pages"] = 0
                    return res
                if res["pages"] <= 0:
                    res["err"] = "ما اتحفظش ولا صفحة"
                    return res
                dst = enhanced_target_path(path)
                if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(path)):
                    res["err"] = "اسم النسخة زي الأصل"       # مستحيل، بس ما نكتبش على الأصل أبدًا
                    return res
                out.save(dst, garbage=3, deflate=True)
                res["path"] = dst
                return res
            except Exception as e:
                res["err"] = "%s: %s" % (type(e).__name__, e)
                return res
            finally:
                for d in (out, src):
                    try:
                        if d is not None:
                            d.close()
                    except Exception:
                        pass

        # ---------- الشهادة: تصميم PDF + أسماء، صفحة لكل اسم
        def _cert_cfg_for(self, path):
            d = self.cert_cfg.get(path) if isinstance(self.cert_cfg.get(path), dict) else {}
            return dict(rect=cert_rect_norm(d.get("rect") or []),
                        font=str(d.get("font") or ""),
                        size=float(d.get("size") or 24),
                        color=cert_colour(d.get("color")))

        def cert_build(self, path, cfg, names, dpi=300, progress=None, stop=None):
            """يحفظ PDF فيه صفحة لكل اسم بنفس تصميم الشهادة، جنب التصميم. الأصل ما يتلمسش.
            بيرجّع dict(path, pages, err, shrunk, size)."""
            res = dict(path="", pages=0, err="", shrunk=[], size=(0.0, 0.0))
            src = out = None
            try:
                src = open_doc(path)
            except Exception as e:
                res["err"] = str(e)
                return res
            try:
                names = list(names or [])
                if not names:
                    res["err"] = "مفيش أسماء"
                    return res
                page = src[0]
                pw, ph = float(page.rect.width), float(page.rect.height)
                sc = max(1.0, float(dpi) / 72.0)
                base = render_page(page, sc, None, False).convert("RGB")
                res["size"] = (pw, ph)
                x0, y0, x1, y1 = cert_rect_norm((cfg or {}).get("rect"))
                bx0, by0, bx1, by1 = x0 * base.width, y0 * base.height, x1 * base.width, y1 * base.height
                bw, bh = max(4.0, bx1 - bx0), max(4.0, by1 - by0)
                fam = str((cfg or {}).get("font") or "")
                try:
                    size = float((cfg or {}).get("size") or 24)
                except Exception:
                    size = 24.0
                col = cert_colour((cfg or {}).get("color"))
                out = fitz.open()
                for i, nm in enumerate(names):
                    if stop is not None and stop.is_set():
                        break
                    img = base.copy()
                    d = ImageDraw.Draw(img)
                    font, used, shrunk = cert_fit(d, nm, fam, size * sc, bw, bh)
                    cert_draw_text(d, ((bx0 + bx1) / 2.0, (by0 + by1) / 2.0), nm, font, col, anchor="mm")
                    if shrunk:
                        res["shrunk"].append((nm, round(used / sc, 1)))
                    buf = io.BytesIO()
                    img.save(buf, format="JPEG", quality=95, optimize=True)
                    pg = out.new_page(width=pw, height=ph)
                    pg.insert_image(pg.rect, stream=buf.getvalue())
                    res["pages"] = i + 1
                    if progress is not None:
                        try:
                            progress(i + 1, len(names))
                        except Exception:
                            pass
                if res["pages"] <= 0:
                    res["err"] = "ما اتحفظش ولا صفحة"
                    return res
                dst = cert_target_path(path)
                out.save(dst, garbage=3, deflate=True)
                res["path"] = dst
                return res
            except Exception as e:
                res["err"] = "%s: %s" % (type(e).__name__, e)
                return res
            finally:
                for _d in (out, src):
                    try:
                        if _d is not None:
                            _d.close()
                    except Exception:
                        pass

        def open_certificate(self):
            """نافذة الشهادة: ملف تصميم PDF، ماركر على مكان الاسم بيتسحب ويتكبّر بالماوس،
            خط من خطوط المكنة وحجم ولون، وصندوق أسماء. «ابدأ» بيعمل صفحة لكل اسم جنب التصميم.
            كل حاجة (مكان الماركر، الخط، الحجم، اللون) بتتحفظ مع ملف التصميم نفسه."""
            P = self.pal
            BG, FIELD, GRY, SEL = P["BG"], P["FIELD"], "#6b7280", P["SEL"]
            st = dict(path=None, doc=None, base=None, sc=1.0, rect=[0.18, 0.30, 0.82, 0.36],
                      fit=None, drag=None, busy=False, stop=threading.Event(), photo=None,
                      font="", size=24.0, color=(31, 42, 68))

            win = tk.Toplevel(self)
            win.title("شهادة")
            win.configure(bg=BG)
            win.transient(self)
            win.geometry("1010x690")
            try:
                win.minsize(880, 620)
            except Exception:
                pass

            top = ttk.Frame(win)
            top.pack(side="top", fill="x", padx=10, pady=(8, 4))
            ttk.Label(top, text="ملف الشهادة:", font=self.f_bold).pack(side="right", padx=(0, 6))
            v_file = tk.StringVar(value="")
            e_file = ttk.Entry(top, textvariable=v_file, state="readonly", width=44)
            e_file.pack(side="right", padx=(0, 6))
            b_file = ttk.Button(top, text="تغيير الملف...")
            b_file.pack(side="right", padx=(0, 6))

            body = ttk.Frame(win)
            body.pack(side="top", fill="both", expand=True, padx=10, pady=(0, 4))
            left = ttk.Frame(body)
            left.pack(side="left", fill="both", expand=True)
            right = ttk.Frame(body)
            right.pack(side="left", fill="y", padx=(8, 0))

            cv = tk.Canvas(left, width=520, height=480, bg=P["CANVAS"], highlightthickness=0)
            cv.pack(fill="both", expand=True)
            lb_hint = ttk.Label(left, text="الصفحة زي ما هي — اسحب المربع على الاسم، والأركان بتكبّره وتصغّره",
                                foreground=GRY)
            lb_hint.pack(anchor="e", pady=(3, 0))

            # ---- الخط
            ttk.Label(right, text="الخط", font=self.f_bold).pack(anchor="e")
            fbox = ttk.Frame(right)
            fbox.pack(fill="x")
            lb_font = tk.Listbox(fbox, height=7, width=30, exportselection=False, activestyle="none",
                                 bg=FIELD, fg=P["FG"], selectbackground=SEL, selectforeground=P["SELFG"],
                                 highlightthickness=1, highlightbackground=P["BORDER"], bd=0)
            sb = ttk.Scrollbar(fbox, orient="vertical", command=lb_font.yview)
            lb_font.configure(yscrollcommand=sb.set)
            sb.pack(side="left", fill="y")
            lb_font.pack(side="right", fill="x", expand=True)
            lb_sample = tk.Label(right, text="محمد أحمد عبد الله", bg=FIELD, fg=P["FG"], anchor="center",
                                 height=2, relief="flat", bd=0, font=(self.f_bold.cget("family") or "TkDefaultFont", 14))
            lb_sample.pack(fill="x", pady=(4, 6))

            # ---- الحجم واللون
            srow = ttk.Frame(right)
            srow.pack(fill="x", pady=(0, 4))
            ttk.Label(srow, text="الحجم", font=self.f_bold).pack(side="right", padx=(0, 4))
            v_size = tk.StringVar(value="24")
            sp_size = ttk.Spinbox(srow, from_=6, to=200, width=5, textvariable=v_size)
            sp_size.pack(side="right", padx=(0, 10))
            ttk.Label(srow, text="pt", foreground=GRY).pack(side="right", padx=(0, 10))
            ttk.Label(srow, text="اللون", font=self.f_bold).pack(side="right", padx=(0, 4))
            sw_box = ttk.Frame(srow)
            sw_box.pack(side="right")
            SWATCH = [(31, 42, 68), (0, 0, 0), (122, 31, 31), (31, 74, 47), (138, 106, 31), (31, 63, 122)]
            sw_btns = []

            # ---- الأسماء
            ttk.Label(right, text="الأسماء", font=self.f_bold).pack(anchor="e", pady=(8, 0))
            lb_count = ttk.Label(right, text="0 أسماء", foreground=GRY)
            lb_count.pack(anchor="w")
            tbox = ttk.Frame(right)
            tbox.pack(fill="both", expand=True)
            names_txt = tk.Text(tbox, height=9, width=30, wrap="word", bg=FIELD, fg=P["FG"], bd=0,
                                highlightthickness=1, highlightbackground=P["BORDER"], undo=True)
            nsb = ttk.Scrollbar(tbox, orient="vertical", command=names_txt.yview)
            names_txt.configure(yscrollcommand=nsb.set)
            nsb.pack(side="left", fill="y")
            names_txt.pack(side="right", fill="both", expand=True)
            ttk.Label(right, text="اسم في كل سطر — الصق الأسماء من ملف", foreground=GRY).pack(anchor="e")

            bar = ttk.Frame(win)
            bar.pack(side="bottom", fill="x", padx=10, pady=(2, 10))
            b_start = ttk.Button(bar, text="ابدأ")
            b_start.pack(side="right")
            b_close = ttk.Button(bar, text="إغلاق")
            b_close.pack(side="left")

            def set_sample():
                fam = st.get("font") or ""
                try:
                    lb_sample.config(text="محمد أحمد عبد الله", fg="#%02x%02x%02x" % st["color"],
                                     font=(fam or "TkDefaultFont", 14))
                except Exception:
                    pass

            def pick_font(_e=None):
                try:
                    sel = lb_font.curselection()
                    if sel:
                        st["font"] = lb_font.get(sel[0])
                except Exception:
                    pass
                set_sample()
                draw_page()

            def pick_size(*_a):
                try:
                    st["size"] = max(4.0, min(400.0, float(str(v_size.get()).replace(",", "."))))
                except Exception:
                    pass
                draw_page()

            def pick_colour(c):
                st["color"] = c
                for b, cc in sw_btns:
                    try:
                        b.config(relief="sunken" if cc == c else "raised",
                                 bd=2 if cc == c else 1)
                    except Exception:
                        pass
                set_sample()
                draw_page()

            for cc in SWATCH:
                b = tk.Button(sw_box, bg="#%02x%02x%02x" % cc, width=2, height=1, bd=1, relief="raised",
                              activebackground="#%02x%02x%02x" % cc, command=lambda c=cc: pick_colour(c))
                b.pack(side="right", padx=1)
                sw_btns.append((b, cc))

            def fill_fonts():
                fams = sorted(font_files().keys(), key=lambda s: s.lower())
                if not fams:      # مش قادرين نقرا خطوط المكنة: نعرض أسماء معروفة
                    fams = ["Arial", "Times New Roman", "Tahoma", "Traditional Arabic",
                            "Simplified Arabic", "Segoe UI"]
                lb_font.delete(0, "end")
                for x in fams:
                    lb_font.insert("end", x)
                return fams

            def choose_font_in_list(name):
                try:
                    items = lb_font.get(0, "end")
                    if name in items:
                        i = items.index(name)
                        lb_font.selection_clear(0, "end")
                        lb_font.selection_set(i)
                        lb_font.see(i)
                except Exception:
                    pass

            def sample_name():
                ns = cert_names(names_txt.get("1.0", "end"))
                return ns[0] if ns else "محمد أحمد عبد الله"

            def draw_marker(ox, oy, W, H):
                x0, y0, x1, y1 = st["rect"]
                ax0, ay0, ax1, ay1 = ox + x0 * W, oy + y0 * H, ox + x1 * W, oy + y1 * H
                cv.create_rectangle(ax0, ay0, ax1, ay1, outline=SEL, width=2, dash=(5, 3), tags="mk")
                for hx, hy in ((ax0, ay0), (ax1, ay0), (ax0, ay1), (ax1, ay1)):
                    cv.create_rectangle(hx - 4, hy - 4, hx + 4, hy + 4, fill="#ffffff", outline=SEL,
                                        width=2, tags="mk")
                cv.create_rectangle(ax1 - 9, ay1 - 9, ax1 - 1, ay1 - 1, fill=SEL, outline=SEL, tags="mk")

            def draw_page():
                base = st.get("base")
                try:
                    cv.delete("all")
                except Exception:
                    return
                if base is None:
                    return
                img = base.copy()
                d = ImageDraw.Draw(img)
                W, H = img.size
                x0, y0, x1, y1 = st["rect"]
                bx0, by0, bx1, by1 = x0 * W, y0 * H, x1 * W, y1 * H
                nm = sample_name()
                font, _used, _shr = cert_fit(d, nm, st["font"], st["size"] * st["sc"],
                                             max(4.0, bx1 - bx0), max(4.0, by1 - by0))
                cert_draw_text(d, ((bx0 + bx1) / 2.0, (by0 + by1) / 2.0), nm, font, st["color"], anchor="mm")
                st["photo"] = ImageTk.PhotoImage(img)
                try:
                    cw, chh = max(200, cv.winfo_width()), max(200, cv.winfo_height())
                except Exception:
                    cw, chh = 520, 480
                ox, oy = max(0, (cw - W) // 2), max(0, (chh - H) // 2)
                st["fit"] = (ox, oy, W, H)
                cv.create_image(ox, oy, image=st["photo"], anchor="nw")
                draw_marker(ox, oy, W, H)

            def load_design(path):
                try:
                    if st.get("doc") is not None:
                        st["doc"].close()
                except Exception:
                    pass
                st["doc"] = None
                st["base"] = None
                st["path"] = path
                v_file.set(os.path.basename(path) if path else "")
                if not path:
                    cv.delete("all")
                    return
                try:
                    st["doc"] = open_doc(path)
                    page = st["doc"][0]
                    pw, ph = float(page.rect.width), float(page.rect.height)
                    try:
                        cw, chh = max(200, cv.winfo_width()), max(200, cv.winfo_height())
                    except Exception:
                        cw, chh = 520, 480
                    st["sc"] = min((cw - 10) / max(1.0, pw), (chh - 10) / max(1.0, ph))
                    st["base"] = render_page(page, st["sc"], None, False).convert("RGB")
                    cfg = self._cert_cfg_for(path)
                    st["rect"] = list(cfg["rect"])
                    st["font"] = cfg["font"] or cert_default_font() or (lb_font.get(0) if lb_font.size() else "")
                    choose_font_in_list(st["font"])
                    st["size"] = float(cfg["size"])
                    v_size.set("%g" % st["size"])
                    pick_colour(cfg["color"])
                    set_sample()
                    draw_page()
                except Exception as e:
                    cv.delete("all")
                    cv.create_text(16, 16, anchor="nw", text="مش قادر أفتح التصميم: %s" % e)

            def choose_file():
                try:
                    p = filedialog.askopenfilename(parent=win, title="اختار تصميم الشهادة",
                                                   filetypes=[("PDF", "*.pdf"), ("All files", "*.*")])
                except Exception:
                    p = None
                if p:
                    load_design(p)

            b_file.config(command=choose_file)
            lb_font.bind("<<ListboxSelect>>", pick_font)
            sp_size.config(command=pick_size)
            for seq in ("<Return>", "<FocusOut>", "<KeyRelease>"):
                try:
                    sp_size.bind(seq, lambda e: pick_size())
                except Exception:
                    pass

            def count_names(*_a):
                n = len(cert_names(names_txt.get("1.0", "end")))
                lb_count.config(text="%d أسماء" % n)
                return n

            def on_names(*_a):
                count_names()
                draw_page()
            for seq in ("<KeyRelease>", "<<Paste>>", "<FocusOut>"):
                try:
                    names_txt.bind(seq, on_names)
                except Exception:
                    pass
            try:
                names_txt.bind("<<Modified>>", lambda e: (names_txt.edit_modified(False), on_names()))
            except Exception:
                pass

            # ---- سحب الماركر وتكبيرُه
            def on_press(e):
                if not st.get("fit"):
                    return
                ox, oy, W, H = st["fit"]
                x0, y0, x1, y1 = st["rect"]
                ax0, ay0, ax1, ay1 = ox + x0 * W, oy + y0 * H, ox + x1 * W, oy + y1 * H
                if abs(e.x - (ax1 - 5)) <= 8 and abs(e.y - (ay1 - 5)) <= 8:
                    st["drag"] = ("resize", list(st["rect"]))
                elif ax0 - 3 <= e.x <= ax1 + 3 and ay0 - 3 <= e.y <= ay1 + 3:
                    st["drag"] = ("move", e.x, e.y, list(st["rect"]))
                else:
                    st["drag"] = None

            def on_move(e):
                d = st.get("drag")
                if not d or not st.get("fit"):
                    return
                ox, oy, W, H = st["fit"]
                if d[0] == "move":
                    r = list(d[3])
                    dx = (e.x - d[1]) / float(max(1, W))
                    dy = (e.y - d[2]) / float(max(1, H))
                    dx = max(-r[0], min(1.0 - r[2], dx))
                    dy = max(-r[1], min(1.0 - r[3], dy))
                    st["rect"] = [r[0] + dx, r[1] + dy, r[2] + dx, r[3] + dy]
                else:
                    r = list(d[1])
                    nx = min(1.0, max(r[0] + 0.03, (e.x - ox) / float(max(1, W))))
                    ny = min(1.0, max(r[1] + 0.015, (e.y - oy) / float(max(1, H))))
                    st["rect"] = [r[0], r[1], nx, ny]
                draw_page()

            def on_release(e):
                st["drag"] = None

            cv.bind("<ButtonPress-1>", on_press)
            cv.bind("<B1-Motion>", on_move)
            cv.bind("<ButtonRelease-1>", on_release)

            # ---- ابدأ
            def save_cfg():
                p = st.get("path")
                if not p:
                    return
                self.cert_cfg[p] = dict(rect=list(st["rect"]), font=st["font"],
                                        size=float(st["size"]), color=list(st["color"]))
                try:
                    self.save_now()
                except Exception:
                    pass

            def start():
                if st.get("busy"):
                    return
                p = st.get("path")
                if not p:
                    messagebox.showwarning("شهادة", "اختار ملف التصميم الأول", parent=win)
                    return
                names = cert_names(names_txt.get("1.0", "end"))
                if not names:
                    messagebox.showwarning("شهادة", "الصق الأسماء الأول — اسم في كل سطر", parent=win)
                    return
                save_cfg()
                cfg = dict(rect=list(st["rect"]), font=st["font"], size=float(st["size"]),
                           color=list(st["color"]))
                st["busy"] = True
                st["stop"] = threading.Event()
                try:
                    b_start.config(state="disabled", text="جاري...")
                except Exception:
                    pass
                qq = queue.Queue()

                def work():
                    try:
                        r = self.cert_build(p, cfg, names, progress=lambda i, n: qq.put(("p", i, n)),
                                            stop=st["stop"])
                    except Exception as e:
                        r = dict(path="", pages=0, err="%s: %s" % (type(e).__name__, e), shrunk=[])
                    qq.put(("d", r))

                try:
                    threading.Thread(target=work, daemon=True, name="cert-build").start()
                except Exception as e:
                    st["busy"] = False
                    b_start.config(state="normal", text="ابدأ")
                    messagebox.showerror("شهادة", str(e), parent=win)
                    return

                def poll():
                    try:
                        while True:
                            m = qq.get_nowait()
                            if m[0] == "p":
                                try:
                                    b_start.config(text="جاري %d/%d" % (m[1], m[2]))
                                except Exception:
                                    pass
                                continue
                            st["busy"] = False
                            try:
                                b_start.config(state="normal", text="ابدأ")
                            except Exception:
                                pass
                            r = m[1] or {}
                            if r.get("err"):
                                messagebox.showerror("شهادة", "مقدرتش أحفظ: %s" % r["err"], parent=win)
                            else:
                                msg = "اتحفظت %d صفحة في:\n%s" % (r.get("pages") or 0, r.get("path") or "")
                                shr = r.get("shrunk") or []
                                if shr:
                                    msg += "\n\n%d اسم كان أطول من المربع فاتصغّر عشان يدخل." % len(shr)
                                messagebox.showinfo("شهادة", msg, parent=win)
                            return
                    except queue.Empty:
                        pass
                    except Exception:
                        pass
                    try:
                        win.after(120, poll)
                    except Exception:
                        pass
                try:
                    win.after(120, poll)
                except Exception:
                    pass

            b_start.config(command=start)
            b_close.config(command=lambda: (save_cfg(), win.destroy()))

            def _on_destroy(e):
                if e.widget is win:
                    st["stop"].set()
                    try:
                        if st.get("doc") is not None:
                            st["doc"].close()
                    except Exception:
                        pass
            win.bind("<Destroy>", _on_destroy, add="+")
            win.bind("<Escape>", lambda e: (save_cfg(), win.destroy()))

            fill_fonts()
            count_names()
            pick_colour(st["color"])
            f0 = self.selected_file()
            if f0 and os.path.splitext(f0)[1].lower() in (".pdf",):
                win.after(80, lambda: load_design(f0))
            try:
                win.grab_set()
            except tk.TclError:
                pass

        def open_enhance(self):
            """نافذة تحسين الصور: معاينة + شريط صفحات + تحديد يدوي بالمربع + إعدادات، وOK يطبّق على الملف."""
            f = self.selected_file()
            if not f or not self.doc:
                messagebox.showwarning("Enhance", "اختار ملف فيه صفحات الأول")
                return
            cfg = self.enh_cfg
            n_pages = max(1, int(self.doc.page_count))
            rects = {}
            try:
                for _k, _v in (self.enh_rects.get(f) or {}).items():
                    rects[int(_k)] = [float(x) for x in _v]
            except Exception:
                rects = {}
            state = {"page": min(max(0, int(self.cur) - 1), n_pages - 1), "after": False, "job": None,
                     "photo": None, "fit": None, "drag": None, "thumbs": {}, "queue": queue.Queue(),
                     "lv": _lv_norm(cfg.get("lv")), "lvout": _lv_out_norm(cfg.get("lv_out")),
                     "lvch": 0, "lsrc": None, "drop": None, "hdrag": None,
                     "rects": rects, "rq": queue.Queue(), "rgen": 0,
                     "wq": queue.Queue(maxsize=1), "stop": False, "src": None}

            win = tk.Toplevel(self)
            win.title("تحسين الصور")
            win.transient(self)
            bar = ttk.Frame(win)
            bar.pack(side="bottom", fill="x", padx=10, pady=(2, 10))
            strip_box = ttk.Frame(win)
            strip_box.pack(side="bottom", fill="x", padx=10)
            left = ttk.Frame(win)
            left.pack(side="left", fill="both", expand=True, padx=(10, 6), pady=10)
            right = ttk.Frame(win)
            right.pack(side="left", fill="y", padx=(6, 10), pady=10)

            cv = tk.Canvas(left, width=430, height=500, bg="#d9d9d9", highlightthickness=0)
            cv.pack(fill="both", expand=True)
            info = ttk.Frame(left)
            info.pack(fill="x", pady=(4, 0))
            lb_page = ttk.Label(info, text="", foreground="#6b7280")
            lb_page.pack(side="right")
            b_prev = ttk.Button(info, text="الأصل")
            b_prev.pack(side="left")

            ttk.Label(strip_box, text="الصفحات: دوس على صفحة أو استخدم أسهم الكيبورد (يمين وشمال)",
                      foreground="#6b7280").pack(anchor="e", pady=(6, 2))
            strip = tk.Canvas(strip_box, height=66, bg="#eceff3", highlightthickness=0)
            strip.pack(fill="x")

            def _iv(k):
                try:
                    v = cfg.get(k, ENH_DEFAULT[k])
                    return int(round(float(100 if v is True else (0 if v is False else v))))
                except Exception:
                    return int(ENH_DEFAULT[k])
            v_sharp = tk.IntVar(value=_iv("sharp"))      # كل شريط من 0 (من غير تغيير) لـ100
            v_paper = tk.IntVar(value=_iv("paper"))
            v_gamma = tk.IntVar(value=_iv("gamma"))
            v_ink = tk.IntVar(value=_iv("ink"))
            v_spec = tk.IntVar(value=_iv("despeckle"))
            v_crop = tk.IntVar(value=_iv("crop"))

            def params():
                return dict(sharp=float(v_sharp.get()), paper=float(v_paper.get()),
                            gamma=float(v_gamma.get()), despeckle=float(v_spec.get()),
                            ink=float(v_ink.get()), mode="color",
                            lv=[list(t) for t in state["lv"]], lv_out=list(state["lvout"]))

            def current_rect():
                return state["rects"].get(state["page"])

            _unset = object()

            def page_image(idx, doc=None, sc=None, crop=None, rect=_unset, after=None, prm=None,
                           ret_src=False):
                """صورة الصفحة زي ما هتتطبع: قص الورقة + تعديل الميل + التحديد اليدوي.
                لو جالها doc من بره بتشتغل على خيط لوحدها (مفيش أي لمسة للواجهة جواها)."""
                d = doc if doc is not None else self.doc
                if sc is None:
                    sc = 1.7                          # لو أي حاجة فشلت: نفس القديم بالظبط
                    try:                              # نفس قاعدة المعاينة: ٣ أضعاف مقاس العرض
                        _pw, _ph = float(d[idx].rect.width), float(d[idx].rect.height)
                        _cw, _ch = max(160, cv.winfo_width()), max(160, cv.winfo_height())
                        _fit = min(_cw / max(1.0, _pw), _ch / max(1.0, _ph))
                        sc = max(1.2, min(4.2, _fit * _ss_factor(_pw * _fit, _ph * _fit)))
                    except Exception:
                        sc = 1.7
                if crop is None:
                    crop = v_crop.get()
                rc = current_rect() if rect is _unset else rect
                # نفس دالة مسار الطباعة و«حفظ نسخة»: مسار واحد بس للتحسين في البرنامج كله
                return enhanced_page_image(d, idx, sc, crop=crop, rect=rc,
                                           prm=(prm if prm is not None else params()),
                                           after=(after if after is not None else state["after"]),
                                           ret_src=ret_src)

            def paint(idx, img, src=None):
                """يحط الصورة على الكانفس (خيط الواجهة بس)."""
                cw, chh = max(160, cv.winfo_width()), max(160, cv.winfo_height())
                w, h = img.size
                k = min(cw / float(w), chh / float(h), 1.0)
                dw, dh = max(1, int(w * k)), max(1, int(h * k))
                disp = img.resize((dw, dh), Image.LANCZOS) if k < 1.0 else img
                state["photo"] = ImageTk.PhotoImage(disp)
                x0, y0 = (cw - dw) // 2, (chh - dh) // 2
                state["fit"] = (x0, y0, dw, dh)
                cv.delete("all")
                cv.create_image(x0, y0, image=state["photo"], anchor="nw")
                if state["drag"]:
                    cv.create_rectangle(*state["drag"], outline="#2563eb", width=2, dash=(4, 3), tags="sel")
                if src is not None:
                    state["lsrc"] = src
                draw_hist()
                lb_page.config(text="صفحة %d من %d%s" % (
                    idx + 1, n_pages, "   (عليها تحديد)" if state["rects"].get(idx) else ""))

            def poll_img():
                """يستلم الصورة اللي اتجهزت في الخلفية ويعرضها لو لسه هي المطلوبة."""
                try:
                    while True:
                        gen, idx, img, err, src = state["rq"].get_nowait()
                        if gen != state.get("rgen") or idx != state["page"]:
                            continue              # اتأخرت: المستخدم بقى على صفحة تانية
                        if img is None:
                            cv.delete("all")
                            cv.create_text(16, 16, anchor="nw", text="مش قادر يعرض الصفحة%s" % (
                                (": %s" % err) if err else ""))
                        else:
                            paint(idx, img, src)
                except queue.Empty:
                    pass
                except Exception:
                    pass
                try:
                    win.after(60, poll_img)
                except Exception:
                    pass

            def enh_worker():
                """خيط واحد للرسم: بيفتح نسخة من الملف مرة واحدة، وبياخد آخر طلب بس."""
                d = None
                while not state.get("stop"):
                    try:
                        req = state["wq"].get(timeout=0.25)
                    except queue.Empty:
                        continue
                    if req is None:
                        break
                    gen, idx, sc, crop, rc, aft, prm = req
                    img, err, src = None, None, None
                    try:
                        if d is None:
                            d = open_doc(state["src"])      # نسخة لوحدنا: مش نلمس ملف المعاينة
                        res = page_image(idx, doc=d, sc=sc, crop=crop, rect=rc, after=aft, prm=prm,
                                         ret_src=True)
                        if isinstance(res, tuple):
                            img, src = res
                        else:
                            img = res
                    except Exception as e:
                        err = str(e)
                        if d is not None:
                            try:
                                d.close()
                            except Exception:
                                pass
                            d = None
                    state["rq"].put((gen, idx, img, err, src))
                if d is not None:
                    try:
                        d.close()
                    except Exception:
                        pass

            def render():
                """بياخد الأرقام من الواجهة على طول، والرسم الثقيل في خيط لوحده: النافذة ما تقفش."""
                try:
                    idx = state["page"]
                    state["rgen"] = state.get("rgen", 0) + 1
                    gen = state["rgen"]
                    cw, chh = max(160, cv.winfo_width()), max(160, cv.winfo_height())
                    prm, aft, crop = params(), state["after"], v_crop.get()
                    rc = state["rects"].get(idx)
                    sc = 1.7
                    try:
                        _pw, _ph = float(self.doc[idx].rect.width), float(self.doc[idx].rect.height)
                        _fit = min(cw / max(1.0, _pw), chh / max(1.0, _ph))
                        sc = max(1.2, min(4.2, _fit * _ss_factor(_pw * _fit, _ph * _fit)))
                    except Exception:
                        sc = 1.7
                    while True:                       # الطلبات اللي فاتت مالها لازمة
                        try:
                            state["wq"].get_nowait()
                        except queue.Empty:
                            break
                    try:
                        state["wq"].put_nowait((gen, idx, sc, crop, rc, aft, prm))
                    except queue.Full:
                        pass
                except Exception as e:
                    cv.delete("all")
                    cv.create_text(16, 16, anchor="nw", text="مش قادر يعرض الصفحة: %s" % e)

            def schedule(*_a):
                if state["job"]:
                    try:
                        win.after_cancel(state["job"])
                    except Exception:
                        pass
                state["job"] = win.after(280, render)

            def touch(*_a):
                """أي إعداد بيتغيّر: المعاينة بتترسم من جديد في نفس الوضع اللي هو شايفه.
                الزرار «الأصل / بعد التحسين» ما بيتغيّرش لوحده أبدًا: بيتغيّر لما يدوس هو بس."""
                schedule()

            # ---- شريط الصفحات
            TH_W, TH_H, TH_GAP = 46, 60, 6

            def draw_strip():
                strip.delete("all")
                for i in range(n_pages):
                    x = 6 + i * (TH_W + TH_GAP)
                    cur = (i == state["page"])
                    strip.create_rectangle(x - 2, 2, x + TH_W + 2, TH_H + 6,
                                           outline="#2563eb" if cur else "#c9cfd8",
                                           width=2 if cur else 1,
                                           fill="#ffffff" if cur else "#f4f6f9")
                    ph = state["thumbs"].get(i)
                    if ph:
                        strip.create_image(x + TH_W // 2, 4 + TH_H // 2, image=ph)
                    else:
                        strip.create_text(x + TH_W // 2, 4 + TH_H // 2, text=str(i + 1),
                                          fill="#8a8f98", font=self.f_small)
                    if i in state["rects"]:
                        strip.create_rectangle(x - 1, 3, x + TH_W + 1, TH_H + 5, outline="#0f8c46", width=1)
                strip.configure(scrollregion=(0, 0, 6 + n_pages * (TH_W + TH_GAP), TH_H + 10))
                try:
                    total = float(6 + n_pages * (TH_W + TH_GAP))
                    wv = max(60, strip.winfo_width())
                    strip.xview_moveto(max(0.0, (state["page"] * (TH_W + TH_GAP) - wv / 2.0) / max(1.0, total)))
                except Exception:
                    pass

            def load_thumbs():
                qq = state["queue"]

                def work():
                    d = None
                    try:
                        d = open_doc(f)          # نسخة لوحدنا: مش نلمس ملف المعاينة من ترابط تاني
                    except Exception:
                        d = None
                    for i in range(n_pages):
                        try:
                            if d is None:
                                raise RuntimeError("no doc")
                            t = render_page(d[i], 0.09, None, False)
                            t.thumbnail((TH_W, TH_H), Image.LANCZOS)
                            qq.put((i, t))
                        except Exception:
                            qq.put((i, None))
                    try:
                        if d is not None:
                            d.close()
                    except Exception:
                        pass
                threading.Thread(target=work, daemon=True).start()

                def poll():
                    got = False
                    try:
                        while True:
                            i, t = qq.get_nowait()
                            if t is not None:
                                try:
                                    state["thumbs"][i] = ImageTk.PhotoImage(t)
                                    got = True
                                except Exception:
                                    pass
                    except queue.Empty:
                        pass
                    if got:
                        draw_strip()
                    if len(state["thumbs"]) < n_pages:
                        win.after(150, poll)
                win.after(150, poll)

            def goto(i):
                i = max(0, min(n_pages - 1, int(i)))
                if i == state["page"]:
                    return
                state["page"] = i
                state["drag"] = None
                draw_strip()
                render()

            def on_strip_click(e):
                try:
                    x = strip.canvasx(e.x)
                except Exception:
                    x = e.x
                goto(int((x - 6) // (TH_W + TH_GAP)))

            strip.bind("<Button-1>", on_strip_click)

            # ---- التحديد اليدوي بالمربع على المعاينة
            def to_img(x, y):
                fit = state["fit"]
                if not fit:
                    return None
                fx0, fy0, dw, dh = fit
                if dw <= 0 or dh <= 0:
                    return None
                return (max(0.0, min(1.0, (x - fx0) / float(dw))),
                        max(0.0, min(1.0, (y - fy0) / float(dh))))

            def on_press(e):
                if state.get("drop"):                 # القطّارة شغالة: ناخد لون النقطة دي
                    _v = pick_point(e.x, e.y)
                    _k = state["drop"]
                    state["drop"] = None
                    if _v is not None:
                        apply_pick(_v, _k)
                    return
                p = to_img(e.x, e.y)
                if not p:
                    return
                state["drag"] = [e.x, e.y, e.x, e.y]
                cv.delete("sel")
                cv.create_rectangle(*state["drag"], outline="#2563eb", width=2, dash=(4, 3), tags="sel")

            def on_move(e):
                if not state["drag"]:
                    return
                state["drag"][2], state["drag"][3] = e.x, e.y
                cv.delete("sel")
                cv.create_rectangle(*state["drag"], outline="#2563eb", width=2, dash=(4, 3), tags="sel")

            def on_release(e):
                d = state["drag"]
                state["drag"] = None
                if not d:
                    return
                a = to_img(d[0], d[1])
                b = to_img(d[2], d[3])
                if not a or not b:
                    render()
                    return
                x0, x1 = sorted((a[0], b[0]))
                y0, y1 = sorted((a[1], b[1]))
                if x1 - x0 < 0.03 or y1 - y0 < 0.03:
                    render()                       # دوسة صغيرة: مش تحديد
                    return
                rc = current_rect()
                if rc:                             # المعاينة مقصوصة أصلاً: نرجّع التحديد لإحداثيات الصورة الأصلية
                    ox0, oy0, ox1, oy1 = rc
                    x0, x1 = ox0 + x0 * (ox1 - ox0), ox0 + x1 * (ox1 - ox0)
                    y0, y1 = oy0 + y0 * (oy1 - oy0), oy0 + y1 * (oy1 - oy0)
                state["rects"][state["page"]] = [x0, y0, x1, y1]
                draw_strip()
                render()

            cv.bind("<ButtonPress-1>", on_press)
            cv.bind("<B1-Motion>", on_move)
            cv.bind("<ButtonRelease-1>", on_release)
            cv.bind("<Left>", lambda e: goto(state["page"] - 1))
            cv.bind("<Right>", lambda e: goto(state["page"] + 1))
            win.bind("<Left>", lambda e: goto(state["page"] - 1))
            win.bind("<Right>", lambda e: goto(state["page"] + 1))

            # ---- شرايط الإعدادات: كل شريط مكتوب على طرفيه إيه اللي بيحصل
            BG = self.pal.get("BG", "#ffffff")
            RED = "#b05046"
            GRN = "#0f8c46"
            GRY = "#6b7280"

            def srow(title, var, lo, hi, lo_txt, hi_txt):
                box = ttk.Frame(right)
                box.pack(fill="x", pady=(9, 0))
                head = ttk.Frame(box)
                head.pack(fill="x")
                ttk.Label(head, text=title, font=self.f_bold).pack(side="right")
                val = ttk.Label(head, text=str(var.get()), foreground=GRY)
                val.pack(side="left")
                sc_ = tk.Scale(box, from_=lo, to=hi, orient="horizontal", variable=var,
                               showvalue=0, command=touch, bg=BG, highlightthickness=0,
                               troughcolor="#e3e7ee", activebackground="#2563eb", width=13,
                               bd=0, sliderrelief="flat", length=250)
                sc_.pack(fill="x", pady=(1, 0))
                ends = ttk.Frame(box)
                ends.pack(fill="x")
                ttk.Label(ends, text=lo_txt, foreground=RED).pack(side="left")
                ttk.Label(ends, text=hi_txt, foreground=GRN).pack(side="right")
                var.trace_add("write", lambda *a: val.config(text=str(var.get())))
                return sc_

            srow("تفتيح الأرضية", v_paper, 0, 100, "من غير", "أفتح")
            srow("الحبر", v_ink, 0, 100, "من غير", "أغمق")
            srow("توضيح الكلام", v_sharp, 0, 100, "من غير", "أوضح")
            srow("التباين", v_gamma, 0, 100, "من غير", "أقوى")
            srow("إزالة النقط", v_spec, 0, 100, "من غير", "أنضف")
            srow("قص الحواف", v_crop, 0, 100, "من غير", "قص أكتر")

            # ---- المستويات (زي فوتوشوب): قناة + هيستوجرام + ٣ أرقام + مخرج + ٣ قطّارات
            ttk.Separator(right, orient="horizontal").pack(fill="x", pady=(12, 6))
            ttk.Label(right, text="المستويات", font=self.f_bold).pack(anchor="e")
            pre_row = ttk.Frame(right)
            pre_row.pack(fill="x", pady=(2, 2))
            ttk.Label(pre_row, text="إعداد جاهز", foreground=GRY).pack(side="right", padx=(0, 6))
            v_pre = tk.StringVar(value=ENH_PRESETS[0][0])
            cb_pre = ttk.Combobox(pre_row, textvariable=v_pre, values=[p[0] for p in ENH_PRESETS],
                                  width=12, state="readonly")
            cb_pre.pack(side="right")
            lv_top = ttk.Frame(right)
            lv_top.pack(fill="x", pady=(4, 2))
            v_ch = tk.StringVar(value=ENH_CH[0])
            cb_ch = ttk.Combobox(lv_top, textvariable=v_ch, values=list(ENH_CH), width=5,
                                 state="readonly")
            cb_ch.pack(side="right")
            ttk.Label(lv_top, text="R   G/B", foreground=GRY).pack(side="right", padx=(0, 8))

            def _drop_icon(tone):
                im = Image.new("RGBA", (16, 16), (0, 0, 0, 0))
                dd = ImageDraw.Draw(im)
                dd.line([(3, 14), (10, 7)], fill=(45, 45, 45, 255), width=3)
                dd.ellipse([(9, 2), (15, 8)], fill=tone)
                return ImageTk.PhotoImage(im)

            _icons = {"b": _drop_icon((0, 0, 0, 255)), "g": _drop_icon((128, 128, 128, 255)),
                      "w": _drop_icon((255, 255, 255, 255))}
            _dbox = ttk.Frame(lv_top)
            _dbox.pack(side="left")
            for _k in ("b", "g", "w"):
                tk.Button(_dbox, image=_icons[_k], width=20, height=20, bd=0, relief="flat",
                          bg=BG, activebackground="#dbe7fb",
                          command=lambda k=_k: set_drop(k)).pack(side="left", padx=1)

            hcv = tk.Canvas(right, width=300, height=92, bg="#ffffff", highlightthickness=1,
                            highlightbackground="#cfd5dd")
            hcv.pack(fill="x", pady=(6, 0))
            num_row = ttk.Frame(right)
            num_row.pack(fill="x", pady=(2, 0))
            sv_b, sv_g, sv_w = tk.StringVar(), tk.StringVar(), tk.StringVar()
            sp_b = ttk.Spinbox(num_row, from_=0, to=254, width=5, textvariable=sv_b)
            sp_b.pack(side="right")
            sp_g = ttk.Spinbox(num_row, from_=0.10, to=9.99, increment=0.01, width=6,
                               textvariable=sv_g)
            sp_g.pack(side="right", padx=4)
            sp_w = ttk.Spinbox(num_row, from_=1, to=255, width=5, textvariable=sv_w)
            sp_w.pack(side="right")
            out_row = ttk.Frame(right)
            out_row.pack(fill="x", pady=(8, 0))
            v_ob, v_ow = tk.StringVar(), tk.StringVar()
            ocv = tk.Canvas(out_row, width=140, height=18, bg="#ffffff", highlightthickness=1,
                            highlightbackground="#cfd5dd")
            ocv.pack(side="left", fill="x", expand=True)
            sp_ob = ttk.Spinbox(out_row, from_=0, to=255, width=4, textvariable=v_ob)
            sp_ob.pack(side="left", padx=(4, 0))
            sp_ow = ttk.Spinbox(out_row, from_=0, to=255, width=4, textvariable=v_ow)
            sp_ow.pack(side="left", padx=4)

            def hv_w():
                try:
                    return max(120, hcv.winfo_width())
                except Exception:
                    return 300

            def hx(val):
                return 2 + (max(0.0, min(255.0, val)) / 255.0) * (hv_w() - 4)

            def hval(x):
                return max(0.0, min(255.0, (x - 2) * 255.0 / max(1.0, hv_w() - 4)))

            def hx_mid(b, g, w):
                return hx(b + (0.5 ** (1.0 / max(0.1, g))) * (w - b))

            def sync_lv_vars():
                b, g, w = state["lv"][state["lvch"]]
                sv_b.set("%g" % round(b, 1))
                sv_g.set("%.2f" % g)
                sv_w.set("%g" % round(w, 1))
                v_ob.set("%g" % round(state["lvout"][0]))
                v_ow.set("%g" % round(state["lvout"][1]))

            def lv_spin(*_a):
                ch = state["lvch"]
                b, g, w = state["lv"][ch]
                try:
                    b = max(0.0, min(254.0, float(sv_b.get())))
                except Exception:
                    pass
                try:
                    g = max(0.10, min(9.99, float(sv_g.get())))
                except Exception:
                    pass
                try:
                    w = max(1.0, min(255.0, float(sv_w.get())))
                except Exception:
                    pass
                if w <= b + 1:
                    w = min(255.0, b + 2)
                if b >= w - 1:
                    b = max(0.0, w - 2)
                state["lv"][ch] = [round(b, 1), round(g, 3), round(w, 1)]
                try:
                    state["lvout"] = [max(0.0, min(255.0, float(v_ob.get()))),
                                      max(0.0, min(255.0, float(v_ow.get())))]
                except Exception:
                    pass
                sync_lv_vars()
                draw_hist()
                touch()

            def hist_arr():
                im = state.get("lsrc")
                if im is None:
                    return None
                try:
                    ch = state["lvch"]
                    a = np.asarray(im.convert("L") if ch == 0 else im.convert("RGB").split()[ch - 1],
                                   dtype=np.uint8)
                except Exception:
                    return None
                if a.size > 300000:
                    st = int(math.sqrt(a.size / 300000.0)) + 1
                    a = a[::st, ::st]
                try:
                    return np.bincount(a.ravel(), minlength=256).astype(np.float64)
                except Exception:
                    return None

            def draw_hist():
                try:
                    hcv.delete("all")
                except Exception:
                    return
                W, H = hv_w(), 70
                h = hist_arr()
                if h is not None and h.any():
                    top = float(np.percentile(h[2:254], 99.0)) or float(h.max()) or 1.0
                    nb = 128
                    step = 256.0 / nb
                    for i in range(nb):
                        s0 = int(i * step)
                        s1 = max(s0 + 1, int((i + 1) * step))
                        bh = int(round(min(1.0, float(h[s0:s1].sum()) / top) * (H - 8)))
                        if bh <= 0:
                            continue
                        x = 2 + i * (W - 4) / float(nb)
                        hcv.create_rectangle(x, H - bh, x + (W - 4) / float(nb) - 0.5, H,
                                             fill="#3a3a3a", outline="")
                b, g, w = state["lv"][state["lvch"]]
                for xx, col in ((hx(b), "#111111"), (hx_mid(b, g, w), "#8a8a8a"), (hx(w), "#111111")):
                    hcv.create_polygon(xx - 5, H + 3, xx + 5, H + 3, xx, H - 4, fill=col, outline=col)
                    hcv.create_line(xx, 1, xx, H - 5, fill="#c3c9d1")
                hcv.create_line(0, H, W, H, fill="#d5d9e0")
                try:
                    ocv.delete("all")
                    ow = max(40, ocv.winfo_width())
                    for i in range(64):
                        v = int(i * 255 / 63)
                        ocv.create_rectangle(i * ow / 64.0, 0, (i + 1) * ow / 64.0, 15,
                                             fill="#%02x%02x%02x" % (v, v, v), outline="")
                    for val in state["lvout"]:
                        xx = 1 + (max(0.0, min(255.0, val)) / 255.0) * (ow - 2)
                        ocv.create_polygon(xx - 4, 17, xx + 4, 17, xx, 11, fill="#111111")
                except Exception:
                    pass

            def set_drop(k):
                state["drop"] = None if state.get("drop") == k else k
                try:
                    cv.config(cursor="crosshair" if state["drop"] else "")
                except Exception:
                    pass

            def pick_point(x, y):
                """ياخد لون نقطة من الصفحة زي قطّارة فوتوشوب (من الصورة قبل التحسين)."""
                fit, im = state.get("fit"), state.get("lsrc")
                if not fit or im is None:
                    return None
                fx0, fy0, dw, dh = fit
                if dw <= 0 or dh <= 0:
                    return None
                px = int((x - fx0) * im.width / float(dw))
                py = int((y - fy0) * im.height / float(dh))
                if not (0 <= px < im.width and 0 <= py < im.height):
                    return None
                try:
                    ch = state["lvch"]
                    if ch == 0:
                        return int(im.convert("L").getpixel((px, py)))
                    return int(im.convert("RGB").split()[ch - 1].getpixel((px, py)))
                except Exception:
                    return None

            def apply_pick(v, k):
                ch = state["lvch"]
                b, g, w = state["lv"][ch]
                v = max(0.0, min(255.0, float(v)))
                if k == "b":
                    b = min(v, w - 2)
                elif k == "w":
                    w = max(v, b + 2)
                else:
                    u = max(0.02, min(0.98, (v - b) / max(1.0, w - b)))
                    g = max(0.10, min(9.99, round(math.log(0.5) / math.log(u), 2)))
                state["lv"][ch] = [round(b, 1), round(g, 3), round(w, 1)]
                sync_lv_vars()
                draw_hist()
                touch()

            def on_hist_press(e):
                b, g, w = state["lv"][state["lvch"]]
                xs = {"b": hx(b), "g": hx_mid(b, g, w), "w": hx(w)}
                state["hdrag"] = min(xs, key=lambda k: abs(xs[k] - e.x))
                on_hist_move(e)

            def on_hist_move(e):
                k = state.get("hdrag")
                if not k:
                    return
                ch = state["lvch"]
                b, g, w = state["lv"][ch]
                v = hval(e.x)
                if k == "b":
                    b = min(v, w - 2)
                elif k == "w":
                    w = max(v, b + 2)
                else:
                    u = max(0.02, min(0.98, (v - b) / max(1.0, w - b)))
                    g = max(0.10, min(9.99, round(math.log(0.5) / math.log(u), 2)))
                state["lv"][ch] = [round(b, 1), round(g, 3), round(w, 1)]
                sync_lv_vars()
                draw_hist()
                touch()

            def on_hist_release(e):
                state["hdrag"] = None

            def on_preset(e=None):
                nm = v_pre.get()
                for p in ENH_PRESETS:
                    if p[0] == nm:
                        ch = state["lvch"]
                        state["lv"][ch] = [float(p[1]), float(p[2]), float(p[3])]
                        sync_lv_vars()
                        draw_hist()
                        touch()
                        return

            def on_ch_sel(e=None):
                try:
                    state["lvch"] = list(ENH_CH).index(v_ch.get())
                except Exception:
                    state["lvch"] = 0
                sync_lv_vars()
                draw_hist()

            def on_out_press(e):
                ow = max(40, ocv.winfo_width())
                ob, oo = state["lvout"]
                xb = 1 + (ob / 255.0) * (ow - 2)
                xw = 1 + (oo / 255.0) * (ow - 2)
                state["hdrag"] = "ob" if abs(xb - e.x) <= abs(xw - e.x) else "ow"
                on_out_move(e)

            def on_out_move(e):
                k = state.get("hdrag")
                if k not in ("ob", "ow"):
                    return
                ow = max(40, ocv.winfo_width())
                val = max(0.0, min(255.0, (e.x - 1) * 255.0 / max(1.0, ow - 2)))
                state["lvout"][0 if k == "ob" else 1] = round(val)
                sync_lv_vars()
                draw_hist()
                touch()

            def on_out_release(e):
                state["hdrag"] = None

            cb_ch.bind("<<ComboboxSelected>>", on_ch_sel)
            cb_pre.bind("<<ComboboxSelected>>", on_preset)
            hcv.bind("<Button-1>", on_hist_press)
            hcv.bind("<B1-Motion>", on_hist_move)
            hcv.bind("<ButtonRelease-1>", on_hist_release)
            ocv.bind("<Button-1>", on_out_press)
            ocv.bind("<B1-Motion>", on_out_move)
            ocv.bind("<ButtonRelease-1>", on_out_release)
            for _sp in (sp_b, sp_g, sp_w, sp_ob, sp_ow):
                try:
                    _sp.config(command=lv_spin)
                    _sp.bind("<Return>", lambda e: lv_spin())     # الكتابة بالإيد برضه بتحدّث المعاينة
                    _sp.bind("<FocusOut>", lambda e: lv_spin())
                    _sp.bind("<KeyRelease>", lambda e: lv_spin())
                except Exception:
                    pass
            sync_lv_vars()

            def toggle():
                state["after"] = not state["after"]
                b_prev.config(text="الأصل" if state["after"] else "بعد التحسين")
                render()

            b_prev.config(command=toggle)
            b_prev.config(text="بعد التحسين" if not state["after"] else "الأصل")
            try:
                draw_hist()
            except Exception:
                pass

            def keep_cfg():
                self.enh_cfg.update(sharp=int(v_sharp.get()), paper=int(v_paper.get()),
                                    gamma=int(v_gamma.get()), despeckle=int(v_spec.get()),
                                    ink=int(v_ink.get()), crop=int(v_crop.get()), mode="color",
                                    lv=[list(t) for t in state["lv"]],
                                    lv_out=[float(x) for x in state["lvout"]], ver=ENH_VER)
                if state["rects"]:
                    self.enh_rects[f] = dict(state["rects"])
                else:
                    self.enh_rects.pop(f, None)

            def apply_one():
                keep_cfg()
                self.enh_files.add(f)
                self._sync_enh()
                self.save_now()
                win.destroy()

            def apply_all():
                keep_cfg()
                for x in self.files:
                    self.enh_files.add(x)
                    if state["rects"] and x != f:
                        self.enh_rects[x] = dict(state["rects"])
                self._sync_enh()
                self.save_now()
                win.destroy()

            def drop_one():
                self.enh_files.discard(f)
                self.enh_rects.pop(f, None)
                self._sync_enh()
                self.save_now()
                win.destroy()

            def rect_all_pages():
                rc = current_rect()
                if not rc:
                    messagebox.showinfo("Enhance", "حدد جزء من الصفحة الأول بالمربع على المعاينة")
                    return
                for i in range(n_pages):
                    state["rects"][i] = list(rc)
                draw_strip()
                render()

            def rect_clear():
                state["rects"].pop(state["page"], None)
                draw_strip()
                render()

            ttk.Button(bar, text="شيل التحديد", command=rect_clear).pack(side="left", padx=(0, 6))
            ttk.Button(bar, text="طبّق التحديد على كل الصفحات", command=rect_all_pages).pack(side="left")

            # ---- حفظ نسخة محسّنة جنب الملف: كل الصفحات بنفس تحسين الطباعة، والأصل ما يتلمسش
            b_save = ttk.Button(bar, text="حفظ نسخة")
            b_save.pack(side="left", padx=(14, 0))
            b_saveall = ttk.Button(bar, text="حفظ نسخة لكل الملفات")
            b_saveall.pack(side="left", padx=(6, 0))
            lb_save = ttk.Label(bar, text="", foreground=GRY)
            lb_save.pack(side="left", padx=(10, 0))

            def save_run(files, one=False):
                """يحفظ نسخة محسّنة لملف واحد أو لكل الملفات في الخيط: النافذة ما تقفش،
                والتقدّم بيتكتب على الشريط (ملف كام من كام، وصفحة كام من كام)."""
                if state.get("saving"):
                    return
                files = [x for x in (files or []) if x]
                if not files:
                    messagebox.showinfo("حفظ نسخة", "مفيش ملفات في اللستة", parent=win)
                    return
                try:
                    keep_cfg()
                except Exception:
                    pass
                prm, crp = params(), v_crop.get()
                base_rects = dict((k, dict(v)) for k, v in state["rects"].items())
                state["saving"] = True
                stop_ev = threading.Event()
                state["save_stop"] = stop_ev
                sq = state.setdefault("sq", queue.Queue())
                try:
                    while True:
                        sq.get_nowait()
                except queue.Empty:
                    pass
                except Exception:
                    pass
                for _b in (b_save, b_saveall):
                    try:
                        _b.config(state="disabled")
                    except Exception:
                        pass
                try:
                    b_save.config(text="جاري الحفظ...")
                except Exception:
                    pass
                n_files = len(files)

                def work():
                    results = []
                    for i, fp in enumerate(files):
                        if stop_ev.is_set():
                            break
                        try:
                            sq.put(("f", i + 1, n_files, os.path.basename(fp)))
                        except Exception:
                            pass
                        rcs = base_rects if fp == f else (self.enh_rects.get(fp) or {})

                        def prog(k, nn, _i=i, _fp=fp):
                            try:
                                sq.put(("p", _i + 1, n_files, os.path.basename(_fp), k, nn))
                            except Exception:
                                pass
                        try:
                            r = self.save_enhanced_pdf(fp, prm=prm, rects=dict(rcs), crop=crp,
                                                       progress=prog, stop=stop_ev)
                        except Exception as e:
                            r = dict(path="", pages=0, err="%s: %s" % (type(e).__name__, e))
                        results.append((fp, r or {}))
                    try:
                        sq.put(("d", results))
                    except Exception:
                        pass

                try:
                    threading.Thread(target=work, daemon=True, name="enh-save-all").start()
                except Exception as e:
                    state["saving"] = False
                    for _b in (b_save, b_saveall):
                        try:
                            _b.config(state="normal")
                        except Exception:
                            pass
                    try:
                        b_save.config(text="حفظ نسخة")
                    except Exception:
                        pass
                    messagebox.showerror("حفظ نسخة", str(e), parent=win)
                    return

                def finish(results):
                    state["saving"] = False
                    for _b in (b_save, b_saveall):
                        try:
                            _b.config(state="normal")
                        except Exception:
                            pass
                    try:
                        b_save.config(text="حفظ نسخة")
                        lb_save.config(text="")
                    except Exception:
                        pass
                    ok = [(fp, r) for fp, r in results if r.get("path") and not r.get("err")]
                    bad = [(fp, r) for fp, r in results if r.get("err") or not r.get("path")]
                    if one:
                        if bad:
                            messagebox.showerror("حفظ نسخة", "مقدرتش أحفظ: %s" % (bad[0][1].get("err") or "?"),
                                                 parent=win)
                        else:
                            messagebox.showinfo("حفظ نسخة", "اتحفظت %d صفحة في:\n%s" % (
                                ok[0][1].get("pages") or 0, ok[0][1].get("path") or ""), parent=win)
                        return
                    if not bad:
                        messagebox.showinfo("حفظ نسخة", "اتحفظت %d نسخة (ملف من %d)." % (len(ok), len(results)),
                                            parent=win)
                        return
                    lines = ["اتحفظت %d من %d ملف." % (len(ok), len(results)), "", "اللي ما اتحفظش:"]
                    for fp, r in bad:
                        lines.append("• %s — %s" % (os.path.basename(fp), (r.get("err") or "مش معروف")[:120]))
                    messagebox.showinfo("حفظ نسخة", "\n".join(lines), parent=win)

                def poll_save():
                    try:
                        while True:
                            m = sq.get_nowait()
                            if m[0] == "f":
                                try:
                                    lb_save.config(text="ملف %d من %d — %s" % (m[1], m[2], m[3]))
                                    b_save.config(text="حفظ %d/%d" % (m[1], m[2]))
                                except Exception:
                                    pass
                            elif m[0] == "p":
                                try:
                                    lb_save.config(text="ملف %d من %d — صفحة %d من %d" % (
                                        m[1], m[2], m[4], m[5]))
                                except Exception:
                                    pass
                            else:
                                finish(m[1] or [])
                                return
                    except queue.Empty:
                        pass
                    except Exception:
                        pass
                    try:
                        win.after(120, poll_save)
                    except Exception:
                        pass

                try:
                    win.after(120, poll_save)
                except Exception:
                    pass

            b_save.config(command=lambda: save_run([f], one=True))
            b_saveall.config(command=lambda: save_run(list(self.files)))
            ttk.Button(bar, text="تمام للملف ده", command=apply_one).pack(side="right", padx=(6, 0))
            ttk.Button(bar, text="طبّق على كل الملفات", command=apply_all).pack(side="right", padx=(6, 0))
            if f in self.enh_files:
                ttk.Button(bar, text="شيل التحسين من الملف", command=drop_one).pack(side="right", padx=(6, 0))

            win.bind("<Escape>", lambda e: win.destroy())
            cv.bind("<Configure>", lambda e: schedule())
            draw_strip()
            load_thumbs()
            try:                                  # نفس الملف اللي المعاينة فاتحة منه
                state["src"] = self._pv_src_used or f
            except Exception:
                state["src"] = f
            threading.Thread(target=enh_worker, daemon=True, name="enh-render").start()

            def _on_destroy(e):
                if e.widget is win:
                    state["stop"] = True
                    try:
                        if state.get("save_stop") is not None:
                            state["save_stop"].set()
                    except Exception:
                        pass
                    try:
                        state["wq"].put_nowait(None)
                    except Exception:
                        pass
            win.bind("<Destroy>", _on_destroy, add="+")
            win.after(60, poll_img)          # يستلم الصور اللي بتترسم في الخلفية
            try:
                win.grab_set()
            except tk.TclError:
                pass
            win.after(120, lambda: (render(), cv.focus_set()))

        def _pv_src(self, path):
            """الملف اللي بيتقرا فعلاً للمعاينة (ملفات الـ Office بتتقرا من البي دي إف المحوّل)."""
            if path and os.path.splitext(path)[1].lower() in OFFICE:
                return self._cached_office(path)
            return path

        def _pv_same(self, path):
            """نفس الملف اللي مفتوح دلوقتي ومش اتغير على الديسك؟ (مش محتاجين نفتحه تاني)"""
            if not path or path != self.doc_path or self.doc is None:
                return False
            if file_stamp(path) != self._pv_stamp:
                return False
            try:
                return self._pv_src(path) == self._pv_src_used
            except Exception:
                return False

        def _pv_box(self):
            """مقاس الكانفس بالبكسل. قبل ما الواجهة تترسم بيبقى 1، فبناخد المقاس المضبوط."""
            cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
            if cw <= 2:
                cw = self.canvas.winfo_reqwidth()
            if ch <= 2:
                ch = self.canvas.winfo_reqheight()
            return max(120, int(cw)), max(160, int(ch))

        def _pv_render_box(self, cw, ch):
            """مقاس رسم الورقة بعد التكبير (بس بحد أقصى عشان الرام ما تتقلش)."""
            try:
                z = max(PV_ZOOM_MIN, float(self._pv_zoom))
            except Exception:
                z = PV_ZOOM_MIN
            rw, rh = int(round(cw * z)), int(round(ch * z))
            lim = 2400
            big = max(rw, rh)
            if big > lim:                        # الصفحة الكبيرة قوي بتترسم بحجم أقل شوية
                k = float(lim) / float(big)
                rw, rh = int(round(rw * k)), int(round(rh * k))
            return max(120, rw), max(160, rh)

        def _pv_view_frac(self):
            """اللي ظاهر دلوقتي في الورقة كنسبة من أولها (عشان يفضل هو هو بعد أي رسم)."""
            try:
                fx, fy = float(self.canvas.xview()[0]), float(self.canvas.yview()[0])
            except Exception:
                fx, fy = 0.0, 0.0
            return min(1.0, max(0.0, fx)), min(1.0, max(0.0, fy))

        def _pv_draw(self, cw, ch, res):
            """يعرض الورقة في الكانفس، ولو في تكبير يحط النقطة اللي تحت المؤشر مكانها."""
            cv = self.canvas
            cv.delete("all")
            img = res["img"]
            try:
                W, H = int(img.width()), int(img.height())
            except Exception:
                W, H = 0, 0
            if W <= 0 or H <= 0:
                W, H = max(1, int(cw)), max(1, int(ch))
            cx, cy = max(0, (cw - W) // 2), max(0, (ch - H) // 2)   # زي الأول: الورقة في النص
            cv.create_image(cx, cy, anchor="nw", image=img)
            cv.configure(scrollregion=(0, 0, max(W, cw), max(H, ch)))
            anc = self._pv_anchor
            self._pv_anchor = None
            if anc is not None:
                ax, ay, u, v = anc
                ox, oy = u * W - ax, v * H - ay
            else:
                fx, fy = self._pv_view_frac()
                ox, oy = fx * W, fy * H
            ox = min(max(0.0, ox), max(0.0, float(W - cw)))
            oy = min(max(0.0, oy), max(0.0, float(H - ch)))
            try:
                cv.xview_moveto(0.0 if W <= cw else ox / float(W))
                cv.yview_moveto(0.0 if H <= ch else oy / float(H))
            except Exception:
                pass
            self._pv_shown = (W, H, ox, oy)
            if self.note:
                cv.create_text(ox + cw // 2, oy + ch // 2, text=self.note, fill=self.pal["FG"],
                               width=cw - 40, justify="center")

        def _pv_wheel(self, e, sign=None):
            """عجلة الماوس وهي على المعاينة: لفوق يكبّر، وتحت يصغّر، حوالين النقطة اللي تحت المؤشر."""
            try:
                if int(getattr(e, "state", 0) or 0) & 0x0004:      # كترل + عجلة = مقاس الخط زي ما هو
                    return None
            except Exception:
                pass
            if sign is None:
                try:
                    d = int(getattr(e, "delta", 0) or 0)
                except Exception:
                    d = 0
                if not d:
                    return "break"
                sign = 1 if d > 0 else -1
            try:
                ax, ay = int(e.x), int(e.y)
            except Exception:
                ax, ay = 0, 0
            self._pv_drag = None          # عجلة وسط سحب: السحب يخلص والتكبير يمشي عادي
            self._pv_zoom_step(ax, ay, PV_ZOOM_STEP if sign > 0 else (1.0 / PV_ZOOM_STEP))
            return "break"

        def _pv_zoom_step(self, ax, ay, f):
            """خطوة تكبير واحدة والنقطة اللي تحت المؤشر تفضل في مكانها على الشاشة."""
            try:
                z0 = float(self._pv_zoom)
            except Exception:
                z0 = PV_ZOOM_MIN
            z1 = min(PV_ZOOM_MAX, max(PV_ZOOM_MIN, z0 * f))
            if abs(z1 - z0) < 1e-6:
                return                            # وصلنا الآخر: مفيش رسم تاني
            if self._pv_anchor is not None:       # لسه مفيش رسم جديد: كمل على نفس النقطة
                u, v = self._pv_anchor[2], self._pv_anchor[3]
            else:
                W, H, ox, oy = self._pv_shown
                if W <= 0 or H <= 0:
                    u = v = 0.5
                else:
                    u = min(1.0, max(0.0, (ox + ax) / float(W)))
                    v = min(1.0, max(0.0, (oy + ay) / float(H)))
            self._pv_zoom = z1
            self._pv_anchor = (ax, ay, u, v)
            self.schedule_preview(40)             # يجمع كذا ضغطة في رسمة واحدة

        def _pv_zoom_reset(self):
            """دبل كليك على المعاينة: رجّعها على قد المكان زي الأول."""
            try:
                z0 = float(self._pv_zoom)
            except Exception:
                z0 = PV_ZOOM_MIN
            if z0 <= PV_ZOOM_MIN + 1e-6:
                return
            self._pv_zoom = PV_ZOOM_MIN
            self._pv_anchor = None
            self.schedule_preview(0)

        def _pv_dbl(self, e=None):
            """دبل كليك على المعاينة: من قد المكان يكبّر للقراية، ومن أي تكبير يرجع لقد المكان."""
            try:
                z0 = float(self._pv_zoom)
            except Exception:
                z0 = PV_ZOOM_MIN
            self._pv_drag = None                 # دبل كليك وسط سحب: السحب يخلص الأول
            if z0 > PV_ZOOM_MIN + 1e-6:          # زوّم: رجّع على قد المكان زي الأول بالظبط
                self._pv_zoom_reset()
                return "break"
            cw, ch = self._pv_box()
            self._pv_zoom = min(PV_ZOOM_MAX, max(PV_ZOOM_MIN, PV_ZOOM_READ))
            self._pv_anchor = (cw // 2, 0, 0.5, 0.0)   # نص الورقة أفقي، وأولها فوق
            self.schedule_preview(0)
            return "break"

        def _pv_can_pan(self):
            """الورقة أكبر من المكان؟ يعني في حاجة تتسحب."""
            try:
                W, H = int(self._pv_shown[0]), int(self._pv_shown[1])
                cw, ch = self._pv_box()
                return W > cw or H > ch
            except Exception:
                return False

        def _pv_pan_start(self, e):
            """دوسة بالإيد على المعاينة: نبدأ نسحب الورقة زي ورقة على الترابيزة."""
            if not self._pv_can_pan():
                return None                    # على قد المكان: مفيش حاجة تتسحب، زي الأول
            try:
                W, H, ox, oy = self._pv_shown
                self._pv_drag = (int(e.x), int(e.y), float(ox), float(oy))
                self.canvas.config(cursor="fleur")      # مؤشر السحب يبان
            except Exception:
                self._pv_drag = None
                return None
            return "break"

        def _pv_pan_move(self, e):
            """السحب: الورقة تمشي مع الإيد، وبتقف عند طرفها (مفيش فراغ بعد الورقة)."""
            d = getattr(self, "_pv_drag", None)
            if not d:
                return None
            try:
                W, H, _ox, _oy = self._pv_shown
                cw, ch = self._pv_box()
                x0, y0, ox0, oy0 = d
                ox = ox0 - (int(e.x) - x0)
                oy = oy0 - (int(e.y) - y0)
                ox = min(max(0.0, ox), max(0.0, float(W - cw)))
                oy = min(max(0.0, oy), max(0.0, float(H - ch)))
                self.canvas.xview_moveto(0.0 if W <= cw else ox / float(W))
                self.canvas.yview_moveto(0.0 if H <= ch else oy / float(H))
                self._pv_shown = (W, H, ox, oy)
            except Exception:
                return None
            return "break"

        def _pv_pan_end(self, e=None):
            """ساب الإيد: المؤشر يرجع عادي، والسحب يخلص."""
            self._pv_drag = None
            try:
                self.canvas.config(cursor="")
            except Exception:
                pass
            return "break"

        def _pv_file_enh(self, S, path=None):
            """التحسين والتحديد اليدوي بتاع الملف المفتوح بس - زي الطباعة بالظبط."""
            path = self.doc_path if path is None else path
            try:
                if S.get("enhance_files") is not None:
                    S = dict(S)
                    S["enhance"] = bool(path and path in S["enhance_files"])
                    S["enh_rects"] = dict((S.get("enh_rect_map") or {}).get(path) or {})
            except Exception:
                pass
            return S

        def _pv_meta_get(self, src):
            with self._pv_lock:
                hit = self._pv_meta.get(src)
            if hit is not None and hit[0] == file_stamp(src):
                return hit[1]
            return None

        def _pv_meta_put(self, src, meta):
            with self._pv_lock:
                if len(self._pv_meta) > 64:
                    self._pv_meta.clear()
                self._pv_meta[src] = (file_stamp(src), meta)

        def _pv_sizes(self, doc, src):
            """مقاسات صفحات الملف: من الكاش لو موجودة، وإلا بتتقري مرة واحدة وبتتخزن."""
            meta = self._pv_meta_get(src)
            if meta is None:
                meta = dict(sizes=doc_sizes(doc))
                self._pv_meta_put(src, meta)
            return meta["sizes"]

        def _pv_keep(self, cache, key, val):
            """يحط صورة في الكاش ويمسح الأقدم لو العدد أو الميزانية زادت."""
            cache[key] = val
            while len(cache) > PV_CACHE_MAX:
                cache.popitem(last=False)
            self._pv_trim()

        def _pv_trim(self):
            """ميزانية صور المعاينة (٦٤ ميجا): الأقدم يخرج الأول لحد ما نوصل تحت الحد."""
            try:
                budget = PV_CACHE_MB * 1024 * 1024
                while True:
                    tot = 0
                    for _c in (self._pv_photo, self._pv_img):
                        for _v in _c.values():
                            tot += int(_v.get("_px") or 0) * 4
                    if tot <= budget:
                        return
                    for _c in (self._pv_photo, self._pv_img):
                        if _c:
                            _c.popitem(last=False)
                            break
                    else:
                        return
            except Exception:
                pass

        def _pv_take(self, key):
            """صورة المعاينة من الكاش: PhotoImage جاهزة، أو صورة PIL بتتحول دلوقتي."""
            im = None
            with self._pv_lock:
                hit = self._pv_photo.pop(key, None)
                if hit is not None:
                    self._pv_photo[key] = hit
                    return hit
                im = self._pv_img.pop(key, None)
                if im is not None:
                    self._pv_img[key] = im
            if im is None:
                return None
            out = dict(im)
            try:
                self._pv_last_pil = im["img"]      # آخر صورة حقيقية: بنعرضها كبديل وقت أي رسم جديد
            except Exception:
                pass
            out["img"] = ImageTk.PhotoImage(im["img"])
            with self._pv_lock:
                self._pv_keep(self._pv_photo, key, out)
            return out

        def _pv_build(self, S, cw, ch, key, store=True):
            """يرسم الورقة الحالية ويخزنها (بعد كده بتتعرض من الكاش على طول)."""
            res = preview_render(self.doc, self.sizes, self.cur, S, cw, ch,
                                 numbered=self._needs_numbers(S))
            out = dict(res)
            out["img"] = ImageTk.PhotoImage(res["img"])
            if store and not res.get("err"):      # صور التكبير مش بتتخزن (الرام)
                with self._pv_lock:
                    self._pv_keep(self._pv_photo, key, out)
            return out

        def _pv_start(self):
            """يشغّل خيط رسم المعاينة في الخلفية (مرة واحدة بس)."""
            if self._pv_thread is not None and self._pv_thread.is_alive():
                return
            self._pv_thread = threading.Thread(target=self._pv_worker, daemon=True,
                                               name="preview")
            self._pv_thread.start()

        def _pv_push(self, jobs, S0, cw, ch):
            """يحط الملفات اللي جنب الملف الحالي في الطابور عشان تترسم قبل ما تروح لها."""
            self._pv_gen += 1
            gen = self._pv_gen
            with self._pv_jobs_lock:
                self._pv_jobs.clear()
                for path, page in jobs:
                    self._pv_jobs.append(("pre", path, file_stamp(path), page, cw, ch, S0, gen))
            self._pv_start()
            self._pv_wake.set()

        def _pv_prefetch(self, S0, cw, ch):
            """الملف اللي بعده واللي قبله، والصفحة اللي بعد الحالية - كلهم في الخلفية."""
            if self.running or self.doc is None or not self.files or self.doc_path not in self.files:
                return
            n = len(self.sizes)
            page = min(max(1, self.cur), max(1, n))
            i = self.files.index(self.doc_path)
            jobs = []
            for j in (i + 1, i - 1):
                if 0 <= j < len(self.files):
                    jobs.append((self.files[j], page))
            if page < n:
                jobs.append((self.doc_path, page + 1))
            if jobs:
                self._pv_push(jobs, S0, cw, ch)

        def _pv_request(self, S, rw, rh, key):
            """رسم الصفحة اللي على الشاشة في الخلفية: طلب واحد بس، والجديد يلغي اللي قبله."""
            try:
                self._pv_view_gen += 1
                gen = self._pv_view_gen
                page = min(self.cur, len(self.sizes)) if self.sizes else 0
                self._pv_view_S = dict(S)
                with self._pv_jobs_lock:
                    self._pv_rough = ("rough", self.doc_path, self._pv_stamp, page, rw, rh,
                                      dict(S), gen, key)     # الأول: نسخة سريعة تبان على طول
                    self._pv_view = ("view", self.doc_path, self._pv_stamp, page, rw, rh,
                                     dict(S), gen, key)      # وبعدها: الرسم الحقيقي المفصّل
                self._pv_start()
                self._pv_wake.set()
            except Exception:
                pass

        def _pv_stand_in(self, cw, ch, rw, rh):
            """بديل فوري لحد ما الرسم الحقيقي يخلص: آخر صورة معروضة على المقاس الجديد."""
            pil = getattr(self, "_pv_last_pil", None)
            if pil is None:
                return False
            try:
                if (int(pil.width), int(pil.height)) != (int(rw), int(rh)):
                    pil = pil.resize((max(1, int(rw)), max(1, int(rh))), Image.BILINEAR)
                res = dict(img=ImageTk.PhotoImage(pil), zoom="", Wmm=210, Hmm=297, size=None, err=False)
            except Exception:
                return False
            self.photo = res["img"]
            self._pv_draw(cw, ch, res)
            return True

        def _pv_swap(self, key, res, gen, stage="crisp"):
            """الرسم الحقيقي خلص: بيتخزن، وبيتعرض لو لسه هو المطلوب على الشاشة.
            stage="rough": النسخة السريعة — تتعرض وخلاص، ومكانها مش في كاش الرسم الحقيقي."""
            if not res or res.get("err"):
                return
            if stage == "rough":
                if gen != self._pv_view_gen or key != getattr(self, "_pv_key_now", None):
                    return
                try:
                    out = dict(res)
                    out["img"] = ImageTk.PhotoImage(res["img"])
                except Exception:
                    return
                self._pv_last_pil = res["img"]      # البديل الجاي يبقى أوضح شوية
                self.photo = out["img"]
                cw, ch = self._pv_box()
                self._pv_draw(cw, ch, out)
                self._pv_labels(out, getattr(self, "_pv_view_S", None) or {}, cw, len(self.sizes))
                return
            try:
                out = dict(res)
                out["_px"] = int(res["img"].width) * int(res["img"].height)
                out["img"] = ImageTk.PhotoImage(res["img"])
            except Exception:
                return
            with self._pv_lock:
                self._pv_keep(self._pv_photo, key, out)
            if gen != self._pv_view_gen or key != getattr(self, "_pv_key_now", None):
                return                       # المستخدم اتحرك لواحد تاني: الصورة دي بقت قديمة
            self._pv_last_pil = res["img"]
            self.photo = out["img"]
            cw, ch = self._pv_box()
            self._pv_draw(cw, ch, out)
            self._pv_labels(out, getattr(self, "_pv_view_S", None) or {}, cw, len(self.sizes))

        def _pv_labels(self, res, S, cw, n):
            """لأبلات المعاينة: التكبير، اسم الملف ومقاسه، الورق، الترقيم."""
            self.lb_zoom.config(text="Zoom:   " + res["zoom"])
            try:                     # اللابل يلف بدل ما يوسّع اللوحة لو الاسم طويل
                self.lb_doc.config(wraplength=max(160, cw + 40))
            except Exception:
                pass
            _nm = os.path.basename(getattr(self, "doc_path", "") or "")
            if n and res["size"]:
                w, h = res["size"]
                _sz = "%.1f x %.1f cm" % (w / 72 * 2.54, h / 72 * 2.54)
                self.lb_doc.config(text=(_nm + "      " + _sz) if _nm else ("Document:   " + _sz))
            else:
                self.lb_doc.config(text=_nm or "Document:")
            self.lb_paper.config(text="Paper:   %.1f x %.1f cm" % (res["Wmm"] / 10, res["Hmm"] / 10))
            msg = ""
            if S.get("number") and self.doc and getattr(self.doc, "is_pdf", False):
                msg = "Numbering: " + ("will be added" if self._needs_numbers(S) else "file is already numbered")
            self.lb_num.config(text=msg)

        def _pv_worker(self):
            """خيط المعاينة: بيرسم الملفات اللي جنب المختار وبيسيبها في الكاش."""
            while True:
                try:
                    job = None
                    with self._pv_jobs_lock:
                        if self._pv_rough is not None:     # النسخة السريعة الأول، عشان الصفحة تبان
                            job, self._pv_rough = self._pv_rough, None
                        elif self._pv_view is not None:    # وبعدها الرسم الحقيقي
                            job, self._pv_view = self._pv_view, None
                        elif self._pv_jobs:
                            job = self._pv_jobs.popleft()
                    if job is None:
                        self._pv_wake.wait(1.0)
                        self._pv_wake.clear()
                        continue
                    self._pv_make(job)
                except Exception:
                    pass

        def _pv_doc(self, src, stamp):
            """الملف مفتوح مرة واحدة للمعاينة: مش بنفتحه من الأول مع كل صفحة.
            آخر ٣ ملفات بيفضلوا مفتوحين (المعاينة بترسم الملف اللي جنب المختار كمان)،
            والأقدم بيتقفل لوحده. بيتنادى من خيط المعاينة بس."""
            key = (src, stamp)
            cache = getattr(self, "_pvd_cache", None)
            if cache is None:
                cache = self._pvd_cache = collections.OrderedDict()
            hit = cache.get(key)
            if hit is not None:
                cache.move_to_end(key)
                return hit
            doc = open_doc(src)
            sizes = self._pv_sizes(doc, src)
            got = (doc, sizes)
            cache[key] = got
            while len(cache) > 3:
                _k, (old_doc, _s) = cache.popitem(last=False)
                try:
                    old_doc.close()
                except Exception:
                    pass
            return got

        def _pv_make(self, job):
            """رسم ملف واحد في الخلفية (من غير أي لمسة للواجهة)."""
            if job and job[0] == "view":          # الصفحة اللي على الشاشة: ترجع للواجهة عن طريق الطابور
                self._pv_make_view(job)
                return
            if job and job[0] == "rough":         # نسخة سريعة تبان فورًا، والحقيقية بتيجي بعدها
                self._pv_make_rough(job)
                return
            _tag, path, stamp, page, cw, ch, S0, gen = job
            if fitz is None or gen != self._pv_gen or self.running:
                return
            if path not in self.files or file_stamp(path) != stamp:
                return
            src = self._pv_src(path)
            if not src:
                return
            doc = None
            try:
                doc, sizes = self._pv_doc(src, stamp)
                S = smart_settings(dict(S0), doc, path)
                S = self._pv_file_enh(S, path)
                page = min(max(1, page), max(1, len(sizes)))
                key = pv_key(path, stamp, page, cw, ch, S)
                with self._pv_lock:
                    if key in self._pv_img or key in self._pv_photo:
                        return
                numbered = bool(S.get("number")) and self._doc_needs_numbers(doc, path)
                res = preview_render(doc, sizes, page, S, cw, ch, numbered=numbered)
                with self._pv_lock:
                    if not res.get("err") and key not in self._pv_img:
                        self._pv_keep(self._pv_img, key, res)
            except Exception:
                pass
            finally:
                pass

        def _pv_make_view(self, job):
            """رسم الصفحة اللي على الشاشة في الخلفية، وبعدين نحطها في الطابور للواجهة."""
            (_tag, path, stamp, page, cw, ch, S, gen, key) = job
            doc = None
            res = None
            try:
                if fitz is None or gen != self._pv_view_gen:
                    return
                if not path or file_stamp(path) != stamp:
                    return
                src = self._pv_src(path)
                if not src:
                    return
                doc, sizes = self._pv_doc(src, stamp)
                page = min(max(1, page), max(1, len(sizes)))
                numbered = bool(S.get("number")) and self._doc_needs_numbers(doc, path)
                with slow_op(self.q.put, "preview render"):
                    res = preview_render(doc, sizes, page, S, cw, ch, numbered=numbered)
                if res and not res.get("err"):
                    res["_px"] = int(res["img"].width) * int(res["img"].height)
                else:
                    res = None
            except Exception:
                res = None
            finally:
                pass
            try:
                if gen == self._pv_view_gen:       # المستخدم ما اتحركش: الواجهة تستلمها
                    self.q.put(("pv", key, res, gen))
            except Exception:
                pass

        def _pv_make_rough(self, job):
            """نسخة سريعة من الصفحة اللي على الشاشة: من غير تكبير زيادة ولا تحسين، تبان فورًا."""
            (_tag, path, stamp, page, cw, ch, S, gen, key) = job
            doc = None
            res = None
            try:
                if fitz is None or gen != self._pv_view_gen:
                    return
                if not path or file_stamp(path) != stamp:
                    return
                src = self._pv_src(path)
                if not src:
                    return
                with slow_op(self.q.put, "preview rough render"):
                    doc, sizes = self._pv_doc(src, stamp)
                    page = min(max(1, page), max(1, len(sizes)))
                    res = preview_render(doc, sizes, page, S, cw, ch, rough=True)
                if res and not res.get("err"):
                    res["_px"] = int(res["img"].width) * int(res["img"].height)
                else:
                    res = None
            except Exception:
                res = None
            finally:
                pass
            try:
                if gen == self._pv_view_gen:       # المستخدم ما اتحركش: الواجهة تستلمها
                    self.q.put(("pv", key, res, gen, "rough"))
            except Exception:
                pass

        def load_doc(self, path):
            """يحمل الملف للمعاينة. لو هو هو الملف المفتوح ومش اتغير، مش بيفتحه تاني."""
            if self._pv_same(path):
                self._sync_enh()
                self.schedule_preview(0)
                return
            if self.doc:
                try:
                    self.doc.close()
                except Exception:
                    pass
            self._pv_zoom, self._pv_anchor = PV_ZOOM_MIN, None      # ملف جديد يبدأ على قد المكان
            self.doc, self.sizes, self.cur, self.note, self.doc_path = None, [], 1, "", path
            try:      # اسم الملف كامل في لابل المعاينة: تيك تي كي بيعرض العربي صح مهما كان الخط
                self.lb_doc.config(text=(os.path.basename(path) if path else "Document:"))
            except Exception:
                pass
            self._pv_gen += 1                    # أي رسم قديم في الخلفية مالوش لازمة
            self._pv_view_gen += 1               # والرسم اللي على الشاشة كمان: ده ملف تاني
            self._pv_key_now, self._pv_last_pil = None, None
            with self._pv_jobs_lock:
                self._pv_view = None
                self._pv_rough = None
            src = self._pv_src(path)
            self._pv_src_used = src
            self._pv_stamp = file_stamp(path) if path else None
            if path and os.path.splitext(path)[1].lower() in OFFICE and src is None:
                self.note = ("Office file: converting to PDF..." if self.office_state.get(path) == "pending"
                             else "Office file: preview isn't available (conversion failed)")
            if src and fitz:
                try:
                    self.doc = open_doc(src)
                    self.sizes = self._pv_sizes(self.doc, src)
                except PasswordNeeded:
                    self.doc = None
                    self.locked.add(path)
                    self.note = "Password required: double-click the file in the list to enter it"
                except Exception as e:
                    self.log.insert("end", "Cannot open %s: %s" % (os.path.basename(path), e))
            self.slider.config(from_=1, to=max(1, len(self.sizes)))
            self.slider.set(1)
            self._sync_enh()
            self.schedule_preview(0)             # الملف الجديد يظهر على طول، مش بعد 120 مللي

        def _doc_needs_numbers(self, doc, path):
            """لازم نضيف أرقام على الملف ده؟ (الترقيم بيتحسب مرة واحدة وبيتخزن)"""
            if not (doc and getattr(doc, "is_pdf", False)):
                return False
            k = path or ""
            if k not in self.num_cache:
                try:
                    self.num_cache[k] = detect_numbered(doc)
                except Exception:
                    self.num_cache[k] = "unknown"
            return self.num_cache[k] != "yes"

        def _needs_numbers(self, S):
            if not (S.get("number") and self.doc and getattr(self.doc, "is_pdf", False)):
                return False
            return self._doc_needs_numbers(self.doc, self.doc_path)

        def set_page(self, n):
            self.cur = n
            if getattr(self, "_snapping", False):
                return                    # جاي من التقريب نفسه: مش محتاج رسم تاني
            self.schedule_preview(40)

        def _sel_pages(self, S=None):
            """أرقام الصفحات المختارة (1 للأول) بالترتيب اللي هتتطبع بيه."""
            try:
                n = len(self.sizes)
                if not n or self.doc is None:
                    return []
                S = S if S is not None else self.settings()
                return [p + 1 for p in select_pages(S, n, min(max(1, self.cur), n) - 1)]
            except Exception:
                return []

        def _snap_to_selection(self, S=None):
            """الصفحة المعروضة لازم تكون جوه المدى: لو لأ، نروح لأقرب صفحة مختارة."""
            pages = self._sel_pages(S)
            if not pages or self.cur in pages:
                return self.cur
            self.cur = min(pages, key=lambda p: (abs(p - self.cur), p))
            self._snapping = True
            try:
                self.slider.set(self.cur)
            except Exception:
                pass
            finally:
                self._snapping = False
            return self.cur

        def _page_label(self, S, n):
            """«Page 120 of 300» وكمان عدد الصفحات المختارة لو فيه مدى."""
            txt = "Page %d of %d" % (min(self.cur, n) if n else 0, n)
            try:
                if n and S and S.get("range") == "pages":
                    sel = self._sel_pages(S)
                    if sel:
                        txt += "   (%d selected)" % len(sel)
            except Exception:
                pass
            return txt

        def step(self, d):
            """الصفحة اللي بعدها/اللي قبلها جوه المدى المختار بس."""
            n = len(self.sizes)
            if not n:
                return
            pages = self._sel_pages()
            if pages:
                if self.cur in pages:
                    i = pages.index(self.cur)
                    self.slider.set(pages[min(len(pages) - 1, max(0, i + d))])
                else:
                    self.slider.set(pages[0] if d > 0 else pages[-1])
                return
            self.slider.set(min(n, max(1, self.cur + d)))

        def schedule_preview(self, delay=None):
            """يأجّل رسم المعاينة شوية عشان مايترسمش 20 مرة ورا بعض (delay=0 يعني على طول)."""
            if self._after:
                try:
                    self.after_cancel(self._after)
                except Exception:
                    pass
                self._after = None
            self._after = self.after(200 if delay is None else max(0, int(delay)), self._pv_run)

        # ---------- قسم الأداء: إيه اللي بياخد وقت، وإيه اللي بيشغل البرنامج
        def open_perf(self):
            """يفتح قسم الأداء. وهو مقفول مفيش مؤقت ولا قراية خالص."""
            w = getattr(self, "_perf_win", None)
            if w is not None:
                try:
                    w.deiconify()
                    w.lift()
                    return
                except Exception:
                    self._perf_win = None
            P = self.pal
            win = self._perf_win = tk.Toplevel(self)
            win.title("Performance  (الأداء)")
            win.geometry("760x430")
            win.configure(bg=P["BG"])
            win.transient(self)
            self._bind_esc_close(win)
            try:
                txt = tk.Text(win, wrap="word", bd=0, highlightthickness=0, bg=P["BG"], fg=P["FG"],
                              font=tkfont.nametofont("TkFixedFont"))
            except Exception:
                txt = tk.Text(win, wrap="word", bd=0, bg=P["BG"], fg=P["FG"])
            sb = ttk.Scrollbar(win, orient="vertical", command=txt.yview)
            txt.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y")
            txt.pack(side="left", fill="both", expand=True, padx=6, pady=6)
            self._perf_txt = txt
            try:
                win.protocol("WM_DELETE_WINDOW", self.close_perf)
            except Exception:
                pass
            self._perf_fill()
            self._perf_tick()

        def close_perf(self):
            """يقفل القسم ويوقف المؤقت: مفيش أي قراية وهو مقفول."""
            try:
                if getattr(self, "_perf_after", None) is not None:
                    self.after_cancel(self._perf_after)
            except Exception:
                pass
            self._perf_after = None
            w = getattr(self, "_perf_win", None)
            self._perf_win = None
            self._perf_txt = None
            if w is not None:
                try:
                    w.destroy()
                except Exception:
                    pass

        def _perf_tick(self):
            """يحدّث القسم كل ثانيتين — بس وهو مفتوح."""
            self._perf_after = None
            if getattr(self, "_perf_win", None) is None:
                return
            try:
                self._perf_fill()
            except Exception:
                pass
            if getattr(self, "_perf_win", None) is not None:
                self._perf_after = self.after(2000, self._perf_tick)

        def _perf_fill(self):
            txt = getattr(self, "_perf_txt", None)
            if txt is None:
                return
            with PERF["lock"]:
                rows = list(PERF["rows"])
                totals = {k: list(v) for k, v in PERF["totals"].items()}
            body = perf_text(proc_state(), rows, totals)
            try:
                txt.configure(state="normal")
                txt.delete("1.0", "end")
                txt.insert("1.0", body)
                txt.configure(state="disabled")
            except Exception:
                pass

        def _pv_run(self):
            """رسم المعاينة المجدول: مقاس بالوقت، ولو خد أكتر من ١٥٠ مللي بيتكتب في اللوج."""
            with slow_op(lambda s: self.log.insert("end", s + "\n"), "preview refresh"):
                self.refresh_preview()

        def refresh_preview(self):
            self._after = None
            try:
                S0 = self.settings()
                self._pv_last_S0 = S0
            except Exception as e:      # إعداد في اللوحة مش صالح: المعاينة تفضل شغالة مش تتجمد
                S0 = getattr(self, "_pv_last_S0", None)
                if str(e) != getattr(self, "_pv_err_last", None):
                    self._pv_err_last = str(e)
                    try:
                        self.log.insert("end", "Preview settings: %s\n" % e)
                        self.log.yview_moveto(1)
                    except Exception:
                        pass
                if S0 is None:
                    return
            S = S0
            if self.doc is not None:      # المعاينة بإعدادات الملف نفسه (سلايد ٢/٤ ولا تكست)
                try:
                    S = smart_settings(S, self.doc, self.doc_path or "")
                except Exception:
                    pass
                S = self._pv_file_enh(S)
            n = len(self.sizes)
            if self.doc is not None:
                self._snap_to_selection(S)     # المعروض يبقى جوه المدى من أول لحظة
            self.lb_page.config(text=self._page_label(S, n))
            cw, ch = self._pv_box()
            rw, rh = self._pv_render_box(cw, ch)
            key = pv_key(self.doc_path, self._pv_stamp, min(self.cur, n) if n else 0, rw, rh, S)
            self._pv_key_now = key
            res = self._pv_take(key) if self.doc is not None else None
            if res is None and self.doc is not None:
                # مفيش في الكاش: بديل فوري من آخر صورة، والرسم الحقيقي في الخلفية (الشاشة ما تتجمدش)
                self._pv_stand_in(cw, ch, rw, rh)
                self._pv_request(S, rw, rh, key)
            elif res is None:
                res = preview_render(None, self.sizes, self.cur, S, rw, rh)
                res = dict(res)
                res["_px"] = int(res["img"].width) * int(res["img"].height)
                res["img"] = ImageTk.PhotoImage(res["img"])
            if res is not None:
                self.photo = res["img"]
                self._pv_draw(cw, ch, res)
                self._pv_labels(res, S, cw, n)
            try:
                self._pv_prefetch(S0, cw, ch)      # الملف اللي بعده يبقى جاهز قبل ما تروح له
            except Exception:
                pass

        # ---------- الطباعة
        def on_print(self):
            if getattr(self, "_sending", False):
                return
            if getattr(self, "_printers_loading", False) and not self.printers:
                messagebox.showinfo("Print", "لسه بقرا الطابعات من ويندوز. ثانية وجرب تاني.")
                return
            if not (fitz and HAS_WIN):
                messagebox.showwarning("Print", "pymupdf / pywin32 not installed")
                return
            if not self.files:
                messagebox.showwarning("Print", "Add files first")
                return
            self._kind_menu_close()       # رايح يطبع: مفيش لافته نوع مفتوحة فوق الشغل
            self.save_now()
            S = self.settings()
            if S.get("range") == "pages":
                try:      # يبان في اللوج إن المدى هو اللي رايح للمكنة
                    self.log.insert("end", "Pages: %s\n" % str(S.get("pages_text") or ""))
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            files = list(self.files)
            if getattr(self, "split_one", None) and self.split_one in self.files:
                files = [self.split_one]          # الملف اللي اتسحب على Pages لوحده
            if S["range"] in ("view", "page"):
                sf = self.selected_file()
                files = [sf] if sf else []
            files = [f for f in files if f not in self.done_files]   # الباهت مش بيتطبع تاني
            if not S.get("smart") and any(self._kind_quick(f) == "booklet" for f in files):
                # في الشغل بوكلت: السمارت لازم يشتغل، وإلا البوكلت يخرب والباقي يطلع بوكلت بالغلط
                try:
                    self.v["smart"].set(True)
                except Exception:
                    pass
                S = dict(S, smart=True)
                try:
                    self.log.insert("end", "Smart print ON: the job has a booklet.\n")
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            if not files:
                messagebox.showinfo("Print", "كل الملفات في القايمة اتطبعت خلاص.\n"
                                             "دوس على علامة \u2714 جنب أي ملف لو عايز تطبعه تاني.")
                return
            if S.get("smart") and files and not self._batch_cfg and not self._batch_asked:
                # لسه ما اتسألش ٢ ولا ٤ للدفعة دي: نسأل مرة واحدة (غير كده الاختيار أو المحفوظ هو اللي يمشي)
                n_slides, n_docs = self._scan_kinds(files)
                if n_slides:
                    self._batch_asked = True
                    cfg = self._slide_dialog("%d ملف:  %d سلايد  و  %d مستند" % (len(files), n_slides, n_docs),
                                             self._first_slide_lang(files))
                    if cfg:
                        self._batch_cfg = dict(cfg)
                        self.save_now()
                    S = self.settings()        # لو لغى: الإعدادات العامة المحفوظة هي اللي تمشي
            for f in files:      # أي PDF مقفول بكلمة سر: نطلبها قبل ما الطباعة تبدأ
                if os.path.splitext(f)[1].lower() in OFFICE or not (f in self.locked or not self.pages.get(f)):
                    continue
                try:
                    open_doc(f).close()
                    self.locked.discard(f)
                except PasswordNeeded:
                    if not self._ask_password(f):
                        messagebox.showwarning("Print", "%s is password-protected.\nEnter its password "
                                               "(double-click the file) or remove it from the list." % os.path.basename(f))
                        return
                    self.locked.discard(f)
                except Exception:
                    pass
            printers = [p for p in self.printers if p in self.sel]
            if not printers:            # مفيش مكنة مختارة: البرنامج ما يختارش عنه
                messagebox.showwarning("Print", "Choose a printer")
                return
            if not getattr(self, "_jobs", 0):
                self.log.delete(0, "end")
                for n in list(self.tiles):
                    self.set_tile_status(n, "")
                self.report.reset(printers)
                self._stops = []
            self.nb.select(self.report)
            stop = threading.Event()
            self.stop = stop
            self._stops = [e for e in getattr(self, "_stops", []) if not e.is_set()] + [stop]
            self._jobs = getattr(self, "_jobs", 0) + 1
            self.running = True
            cur = min(self.cur, max(1, len(self.sizes))) - 1
            try:   # كل ملف بيتحفظ في السجل بسعره
                now_ts, rows = time.time(), []
                for f in files:
                    pg = self.pages.get(f)
                    S_f = S
                    try:
                        _cf = int(self.file_copies.get(f) or 0)
                    except Exception:
                        _cf = 0
                    if _cf > 0 and _cf != int(S.get("copies") or 1):
                        S_f = dict(S)
                        S_f["copies"] = _cf
                    pr = price_for(f, S_f)
                    if pr is None:
                        try:
                            kind = self._kind_of(f)
                        except Exception:
                            kind = None
                        pr = auto_price(S_f, pg, (S_f.get("price_mode") or {}).get(f), kind)
                    try:
                        pr = None if pr is None else float(pr)
                    except Exception:
                        pr = None
                    rows.append(dict(ts=now_ts, name=os.path.basename(f), pages=pg,
                                     price=pr, printers=list(printers),
                                     copies=(_cf or int(S.get("copies") or 1))))
                add_history(rows)
            except Exception:
                pass
            if getattr(self, "split_one", None) and self.split_one in files:
                # البهتان للملف اللي بيتطبع لوحده من خانة Pages بس
                self.done_files.update([self.split_one])
            self._sync_done()
            self.save_now()
            self.log.insert("end", "Batch sent: %d file(s) -> %s" % (len(files), ", ".join(printers)))
            threading.Thread(target=self._run, args=(dict(S), list(files), list(printers), cur, stop), daemon=True).start()
            # القفل ٥ ثواني بس، وبعدها النافذة تتفضى لدفعة جديدة
            self._sending = True
            self.btn_print.config(state="disabled", text="جاري الإرسال")
            self.after(5000, self._after_send)
            if getattr(self, "split_one", None):   # وضع مؤقت: Pages تتعطل تاني بعد الإرسال
                self.split_one = None
                self._mark_pages_chip()
                try:
                    self._set_auto("split", "files")
                    self._sync_copy_rule()
                except Exception:
                    pass

        def _after_send(self):
            """بعد الإرسال: بنفكّ القفل بس. القايمة تفضل زي ما هي لحد ما تمسحها بإيدك."""
            self._sending = False
            self.btn_print.config(state="normal", text="OK  (Print)")

        # ---------- نقل أوامر الطباعة: مكنة وقفت ولسه فيها شغل
        def _sync_transfer_flag(self):
            """قيمة الزرار في متغيّر عادي: خيوط الطباعة بتقراه من غير ما تلمس Tk."""
            try:
                self._transfer_on = bool(self.v["transfer_jobs"].get())
            except Exception:
                self._transfer_on = False

        def _open_recovery(self, printer, jobs=None):
            """شاشة المكنة اللي وقفت: بس لو زرار «نقل أوامر الطباعة» شغّال."""
            if not self._transfer_on:
                return
            jobs = [j for j in (jobs if jobs is not None else self._tracker.pending(printer))
                    if j.get("state") != "done"]
            if not jobs:
                return
            w = self._recovery_wins.get(printer)
            if w is not None:
                try:
                    if w.winfo_exists():
                        w.refresh(jobs)
                        w.lift()
                        return
                except tk.TclError:
                    pass
            try:
                self._recovery_wins[printer] = RecoveryDialog(self, printer, jobs, self._apply_recovery)
            except Exception:
                self._recovery_wins.pop(printer, None)
                self._err_log("recovery window", traceback.format_exc())

        def _transfer_service(self):
            return JobTransfer(tracker=self._tracker, print_fn=print_job, dm_store=self.dm_store,
                               cur=max(1, min(self.cur, max(1, len(self.sizes)))), emit=self.q.put,
                               stop=threading.Event())

        def _apply_recovery(self, printer, mode, target, jobs):
            """اللي اختاره من الشاشة. بنراجع حالة كل ملف من طابور المكنة من جديد الأول،
            والملف اللي بدأ يطبع (أو حالته مش معروفة) بيتعلّم للمراجعة اليدوية ومايتبعتش تاني.
            الترتيب: إلغاء على المكنة القديمة، تأكيد إن الأمر خرج، وبعد كده بعث للمكنة الجديدة."""
            threading.Thread(target=self._recovery_run, args=(printer, mode, target, list(jobs)),
                             daemon=True).start()

        def _recovery_run(self, printer, mode, target, jobs):
            """الشغل الحقيقي برّه خيط الواجهة: مراجعة الحالة، وبعدها إلغاء أو نقل."""
            fresh = fresh_job_states(printer, jobs)
            if fresh is None:
                self.q.put("RECOVERY: can't read the queue on %s - nothing cancelled, nothing moved"
                           % printer)
                return
            go, resend, review = split_recovery(fresh)
            if review:
                self._tracker.mark(printer, [j["jid"] for j in review], review=True,
                                   note="needs manual review", action="review")
                for j in review:
                    if (j.get("state") or "") == "started":
                        self.q.put("REVIEW: %s  (%d sheet(s) out) - started printing, not re-sent"
                                   % (j.get("name") or "", int(j.get("pages_printed") or 0)))
                    else:      # مفيش دليل إنه ما بدأش: نفس المعاملة، بس الكلام بيوضّح السبب
                        self.q.put("REVIEW: %s  - could not confirm it had not started, not re-sent"
                                   % (j.get("name") or ""))
                try:      # علامة على صف المكنة في التقرير
                    self.report.handle("note", printer, {"note": "%d file(s) need manual review" % len(review)})
                except Exception:
                    pass
            if mode == "move":
                if not go and not resend:
                    self.q.put("RECOVERY: nothing to move - every file on %s has started printing" % printer)
                    return
                if go:
                    self.q.put("RECOVERY: cancelling %d file(s) on %s, then sending them to %s"
                               % (len(go), printer, target))
                if resend:
                    self.q.put("RECOVERY: %d file(s) already cancelled - sending them to %s"
                               % (len(resend), target))
                self._recovery_move(printer, target, go, resend)
            else:
                if not go:
                    self.q.put("RECOVERY: nothing to cancel on %s" % printer)
                    return
                self.q.put("RECOVERY: cancelling %d file(s) on %s" % (len(go), printer))
                self._recovery_cancel(printer, go)

        def _recovery_cancel(self, printer, jobs):
            """إلغاء أوامر البرنامج على المكنة دي بس، من غير ما تتبعت لمكنة تانية."""
            res = self._transfer_service().cancel(printer, jobs, strict=False)
            ok, bad = res.get("done") or [], res.get("failed") or []
            if ok:
                self._tracker.mark(printer, [j["jid"] for j in ok], completed=True, action="cancelled")
                self.q.put("CANCEL: %d job(s) left the queue on %s" % (len(ok), printer))
            if bad:
                self._tracker.mark(printer, [j["jid"] for j in bad], action="cancel_failed",
                                   note="cancel not confirmed")
                self.q.put("CANCEL: %d job(s) still in the queue on %s - they may print when it comes back"
                           % (len(bad), printer))

        def _recovery_move(self, printer, target, jobs, resend=()):
            """إلغاء وتأكيد على المكنة القديمة، وبعد كده بعث للمكنة الجديدة.
            اللي اتلغى وما اتبعتش بيفضل في جدول الشغل وبترجعله شاشة النقل تاني."""
            tr = self._transfer_service()
            res = tr.move(printer, target, jobs) if jobs else dict(outcomes={}, cancel=None, send=None)
            outcomes = dict(res.get("outcomes") or {})
            back = list(resend or ())
            if back:
                snd2 = tr.send(target, back)
                for j in snd2.get("done") or []:
                    outcomes[j["jid"]] = "moved"
                for j in snd2.get("unconfirmed") or []:
                    outcomes[j["jid"]] = "sent_unconfirmed"
                for j in snd2.get("uncertain") or []:
                    outcomes[j["jid"]] = "send_uncertain"
                for j in snd2.get("failed") or []:
                    outcomes[j["jid"]] = "send_failed"
            out = apply_transfer_outcomes(self._tracker, printer, target, list(jobs) + back,
                                          outcomes, self.q.put)
            if out.get("unsent"):
                # الملفات اللي اتلغت وما اتبعتتش: شاشة النقل ترجع تاني عشان يجرّب مكنة تانية
                self.q.put(("rep", "recover", printer, {"jobs": out["unsent"]}))

        # ---------- Crop: إضافة مساحة حوالين الصفحات
        def open_margins(self):
            P = self.pal
            win = tk.Toplevel(self)
            win.title("Crop  -  add space around pages")
            win.configure(bg=P["BG"])
            win.transient(self)
            self._bind_esc_close(win)
            win.geometry("560x480")
            win.columnconfigure(0, weight=1)
            win.rowconfigure(0, weight=1)
            paths = []
            lb = tk.Listbox(win, exportselection=False, selectmode="extended")
            lb.grid(row=0, column=0, sticky="nsew", padx=10, pady=(10, 4))
            hint = ttk.Label(win, text="اسحب الملفات هنا، أو دوس Add files")
            hint.grid(row=1, column=0, sticky="w", padx=12)

            def add(fs):
                for f in fs:
                    if os.path.isdir(f):
                        sub = [os.path.join(f, n) for n in sorted(os.listdir(f), key=str.casefold)]
                        add([x for x in sub if os.path.isfile(x)])
                    elif f not in paths and (os.path.splitext(f)[1].lower() in (".pdf", ".png", ".jpg", ".jpeg") or os.path.splitext(f)[1].lower() in OFFICE):
                        paths.append(f)
                        lb.insert("end", os.path.basename(f))

            def add_files():
                add(filedialog.askopenfilenames(parent=win, filetypes=[("Supported files", "*.pdf *.png *.jpg *.jpeg *.doc *.docx *.xls *.xlsx *.ppt *.pptx")]))

            def remove():
                for i in reversed(lb.curselection()):
                    lb.delete(i)
                    del paths[i]
            bt = ttk.Frame(win)
            bt.grid(row=2, column=0, sticky="w", padx=10, pady=4)
            ttk.Button(bt, text="Add files...", command=add_files).pack(side="left", padx=2)
            ttk.Button(bt, text="From main list", command=lambda: add(self.files)).pack(side="left", padx=2)
            ttk.Button(bt, text="Remove", command=remove).pack(side="left", padx=2)
            op = ttk.LabelFrame(win, text="Add space on")
            op.grid(row=3, column=0, sticky="ew", padx=10, pady=4)
            sides = {k: tk.BooleanVar(value=False) for k in ("top", "bottom", "left", "right")}
            pad = ttk.Frame(op)
            pad.pack(side="left", padx=10, pady=6)
            for text, key, r, c in (("Top", "top", 0, 1), ("Left", "left", 1, 0), ("Right", "right", 1, 2), ("Bottom", "bottom", 2, 1)):
                ttk.Checkbutton(pad, text=text, variable=sides[key], style="Seg.Toolbutton", width=8).grid(row=r, column=c, padx=2, pady=2)
            side_r = ttk.Frame(op)
            side_r.pack(side="left", padx=20)
            v_amt = tk.StringVar(value="1")
            v_unit = tk.StringVar(value="cm")
            ar = ttk.Frame(side_r)
            ar.pack(anchor="w", pady=2)
            ttk.Label(ar, text="Amount:").pack(side="left")
            ttk.Entry(ar, textvariable=v_amt, width=6).pack(side="left", padx=4)
            ttk.Combobox(ar, textvariable=v_unit, values=["cm", "mm"], state="readonly", width=4).pack(side="left")
            v_pages = tk.StringVar(value="all")
            for text, val in (("All pages", "all"), ("Odd pages only", "odd"), ("Even pages only", "even")):
                ttk.Radiobutton(side_r, text=text, variable=v_pages, value=val).pack(anchor="w")
            st = ttk.Label(win, text="")
            st.grid(row=4, column=0, sticky="w", padx=12)
            q = queue.Queue()

            def poll():
                try:
                    while True:
                        m = q.get_nowait()
                        st.config(text=m[1])
                        if m[0] == "done":
                            go_btn.config(state="normal")
                            messagebox.showinfo("Crop", m[1], parent=win)
                except queue.Empty:
                    pass
                if win.winfo_exists():
                    win.after(200, poll)

            def go():
                if not paths:
                    messagebox.showinfo("Crop", "Add files first", parent=win)
                    return
                chosen = [k for k, v in sides.items() if v.get()]
                if not chosen:
                    messagebox.showinfo("Crop", "Choose at least one side (Top / Bottom / Left / Right)", parent=win)
                    return
                try:
                    amt = float(v_amt.get().replace(",", "."))
                    if amt <= 0:
                        raise ValueError
                except ValueError:
                    messagebox.showinfo("Crop", "Enter the amount as a number, like 1 or 2.5", parent=win)
                    return
                mm = amt * (10.0 if v_unit.get() == "cm" else 1.0)
                pts = {k: (mm * 72 / 25.4 if k in chosen else 0.0) for k in sides}
                which = v_pages.get()
                if len(paths) == 1:
                    base = os.path.splitext(os.path.basename(paths[0]))[0]
                    d = filedialog.asksaveasfilename(parent=win, defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                                                     initialfile="%s_space.pdf" % base,
                                                     initialdir=os.path.dirname(paths[0]), title="Save as")
                    if not d:
                        return
                    outs = [(paths[0], d)]
                else:
                    folder = filedialog.askdirectory(parent=win, title="Choose where to save the new files",
                                                     initialdir=os.path.dirname(paths[0]))
                    if not folder:
                        return
                    outs, used = [], set()
                    for f in paths:
                        base = os.path.splitext(os.path.basename(f))[0]
                        d = os.path.join(folder, "%s_space.pdf" % base)
                        k = 2
                        while d in used or os.path.exists(d):
                            d = os.path.join(folder, "%s_space_%d.pdf" % (base, k))
                            k += 1
                        used.add(d)
                        outs.append((f, d))
                go_btn.config(state="disabled")
                st.config(text="Working...")

                def work():
                    com = False
                    done, fails = [], []
                    try:
                        for f, d in outs:
                            q.put(("msg", "Working: " + os.path.basename(f)))
                            try:
                                ext = os.path.splitext(f)[1].lower()
                                src_path = f
                                if ext in OFFICE:
                                    if not HAS_COM:
                                        raise RuntimeError("Office conversion needs pywin32 (COM)")
                                    src_path = self._cached_office(f)
                                    if src_path is None:
                                        if not com:
                                            pythoncom.CoInitialize()
                                            com = True
                                        src_path = self._office_pdf(f)
                                add_space_pdf(src_path, d, pts, which)
                                done.append(d)
                            except Exception as e:
                                fails.append("%s: %s" % (os.path.basename(f), e))
                    finally:
                        if com:
                            try:
                                pythoncom.CoUninitialize()
                            except Exception:
                                pass
                    q.put(("done", "Saved %d file(s)." % len(done) + ("  Failed: " + "; ".join(fails) if fails else "")))
                threading.Thread(target=work, daemon=True).start()
            go_btn = ttk.Button(win, text="Add space and save...", style="Go.TButton", command=go)
            go_btn.grid(row=5, column=0, sticky="e", padx=10, pady=(4, 10))

            def on_drop(event):
                add(list(self.tk.splitlist(event.data)))
                return event.action
            if HAS_DND:
                for w in (win, lb):
                    try:
                        w.drop_target_register(DND_FILES)
                        w.dnd_bind("<<Drop>>", on_drop)
                    except Exception:
                        pass
            add(self.files)
            win.after(200, poll)

        # ---------- Page sizes: تغيير مقاس الصفحات وحفظ ملف جديد
        # ---------- زرار «أحمر»: ضغطة واحدة = تحويل لماجنتا صريح (من غير نافذة لون)
        def red_convert(self):
            """ضغطة واحدة: بتحوّل الأسود في الملفات المختارة (أو كل الملفات) لماجنتا صريح،
            بنفس سلوك الزرار: <الاسم>_red.pdf جنب الأصل، والنسخة الجديدة تدخل القايمة."""
            self._red_start()

        def _red_start(self):
            """الملفات المختارة (أو كل الملفات لو مفيش تحديد): كل PDF يتعمل له نسخة
            <الاسم>_red.pdf جنب الأصل، والنسخة الجديدة تدخل القايمة. الأصل ما بيتغيّرش."""
            if getattr(self, "_red_busy", False):
                messagebox.showinfo("أحمر", "التحويل شغال دلوقتي.\nاستنى لما يخلص الأول.", parent=self)
                return
            if fitz is None:
                messagebox.showerror("أحمر", "التحويل محتاج PyMuPDF (pymupdf).", parent=self)
                return
            sel = [self.files[i] for i in self.lb_files.curselection() if 0 <= i < len(self.files)]
            targets = sel or list(self.files)
            if not targets:
                messagebox.showinfo("أحمر", "مفيش ملفات في القايمة.", parent=self)
                return
            self._red_busy = True
            mq = queue.Queue()

            def work():
                done, skipped, failed, used = [], [], [], set()
                for f in targets:
                    name = os.path.basename(f)
                    dst = ""
                    try:
                        if os.path.splitext(f)[1].lower() != ".pdf":
                            skipped.append((name, "مش PDF"))
                            continue
                        if not os.path.isfile(f):
                            skipped.append((name, "الملف مش موجود"))
                            continue
                        mq.put(("prog", name))
                        folder = os.path.dirname(f)
                        base = os.path.splitext(os.path.basename(f))[0]
                        dst = os.path.join(folder, base + "_red.pdf")
                        k = 2
                        while dst in used or os.path.exists(dst):
                            dst = os.path.join(folder, "%s_red%d.pdf" % (base, k))
                            k += 1
                        used.add(dst)
                        make_red(f, dst)
                        done.append((name, dst))
                    except Exception as e:
                        if dst:
                            try:                      # ملف ناقص من محاولة فاشلة: نشيله
                                if os.path.exists(dst):
                                    os.remove(dst)
                            except Exception:
                                pass
                        failed.append((name, "%s: %s" % (type(e).__name__, e)))
                mq.put(("done", done, skipped, failed))

            def poll():
                try:
                    while True:
                        m = mq.get_nowait()
                        if m[0] == "prog":
                            try:
                                self.log.insert("end", "أحمر: بحوّل %s\n" % m[1])
                                self.log.yview_moveto(1)
                            except Exception:
                                pass
                        elif m[0] == "done":
                            self._red_busy = False
                            try:
                                self._red_done(m[1], m[2], m[3])
                            except Exception:
                                self._err_log("red", traceback.format_exc())
                            return
                except queue.Empty:
                    pass
                except Exception:
                    self._red_busy = False
                    self._err_log("red", traceback.format_exc())
                    return
                try:
                    self.after(120, poll)
                except Exception:
                    pass

            try:
                threading.Thread(target=work, daemon=True, name="red-pdf").start()
            except Exception:
                self._red_busy = False
                raise
            self.after(120, poll)

        def _red_done(self, done, skipped, failed):
            """التحويل خلص: النسخ الجديدة تدخل القايمة، ورسالة واحدة بالنتيجة."""
            paths = [d for _n, d in done]
            if paths:
                self.add_paths(paths)          # نفس دالة الإضافة بتاعة Add Files
            def _few(items):
                shown = ["  - %s  (%s)" % (n, why) for n, why in items[:25]]
                if len(items) > 25:
                    shown.append("  ... وكمان %d" % (len(items) - 25))
                return shown
            lines = ["اتحوّل %d ملف أحمر." % len(done) if done else "مفيش ملفات اتحوّلت."]
            for name, dst in done[:25]:
                lines.append("  - %s  ->  %s" % (name, os.path.basename(dst)))
            if len(done) > 25:
                lines.append("  ... وكمان %d" % (len(done) - 25))
            if skipped:
                lines.append("")
                lines.append("اتخطى %d ملف:" % len(skipped))
                lines.extend(_few(skipped))
            if failed:
                lines.append("")
                lines.append("فشل %d ملف:" % len(failed))
                lines.extend(_few(failed))
            txt = "\n".join(lines)
            try:
                self.log.insert("end", txt + "\n")
                self.log.yview_moveto(1)
            except Exception:
                pass
            if failed:
                messagebox.showwarning("أحمر", txt, parent=self)
            else:
                messagebox.showinfo("أحمر", txt, parent=self)

        def open_sizes(self):
            P = self.pal
            win = tk.Toplevel(self)
            win.title("Page sizes")
            win.configure(bg=P["BG"])
            win.transient(self)
            self._bind_esc_close(win)
            win.geometry("560x430")
            win.columnconfigure(0, weight=1)
            win.rowconfigure(1, weight=1)
            paths = []
            sizes = dict(_BUILTIN_SIZES)
            sizes.update(_load_custom_sizes())
            v_size = tk.StringVar(value="A4  (210 x 297 mm)")
            top = ttk.Frame(win)
            top.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
            ttk.Label(top, text="Page size:").pack(side="left")
            cb = ttk.Combobox(top, textvariable=v_size, state="readonly", width=26)
            cb.pack(side="left", padx=6)

            def fill():
                cb["values"] = ["%s" % k for k in sizes]
            fill()

            def add_size():
                name = simpledialog.askstring("New size", "Name:", parent=win)
                if not name or not name.strip():
                    return
                w = simpledialog.askfloat("New size", "Width (mm):", parent=win, minvalue=20, maxvalue=2000)
                h = simpledialog.askfloat("New size", "Height (mm):", parent=win, minvalue=20, maxvalue=2000)
                if not w or not h:
                    return
                label = "%s  (%g x %g mm)" % (name.strip(), w, h)
                sizes[label] = (w, h)
                custom = _load_custom_sizes()
                custom[label] = (w, h)
                _save_custom_sizes(custom)
                fill()
                v_size.set(label)
            ttk.Button(top, text="Add size...", command=add_size).pack(side="left", padx=4)
            lb = tk.Listbox(win, exportselection=False, selectmode="extended")
            lb.grid(row=1, column=0, sticky="nsew", padx=10, pady=4)
            st = ttk.Label(win, text="")
            st.grid(row=2, column=0, sticky="w", padx=12)

            def add_files():
                fs = filedialog.askopenfilenames(parent=win, filetypes=[("Supported files", "*.pdf *.png *.jpg *.jpeg *.doc *.docx *.xls *.xlsx *.ppt *.pptx")])
                for f in fs:
                    if f not in paths:
                        paths.append(f)
                        lb.insert("end", os.path.basename(f))

            def from_main():
                for f in self.files:
                    if f not in paths:
                        paths.append(f)
                        lb.insert("end", os.path.basename(f))

            def remove():
                for i in reversed(lb.curselection()):
                    lb.delete(i)
                    del paths[i]
            bt = ttk.Frame(win)
            bt.grid(row=3, column=0, sticky="ew", padx=10, pady=(4, 10))
            ttk.Button(bt, text="Add files...", command=add_files).pack(side="left", padx=2)
            ttk.Button(bt, text="From main list", command=from_main).pack(side="left", padx=2)
            ttk.Button(bt, text="Remove", command=remove).pack(side="left", padx=2)
            q = queue.Queue()

            def poll():
                try:
                    while True:
                        m = q.get_nowait()
                        if m[0] == "msg":
                            st.config(text=m[1])
                        else:
                            go_btn.config(state="normal")
                            st.config(text=m[1])
                            if m[2]:
                                messagebox.showinfo("Page sizes", m[1], parent=win)
                except queue.Empty:
                    pass
                if win.winfo_exists():
                    win.after(200, poll)

            def go():
                if not paths:
                    messagebox.showinfo("Page sizes", "Add files first", parent=win)
                    return
                wh = sizes[v_size.get()]
                tag = re.sub(r"[^A-Za-z0-9._-]+", "_", v_size.get().split("(")[0].strip()) or "size"
                outs = []
                if len(paths) == 1:
                    base = os.path.splitext(os.path.basename(paths[0]))[0]
                    d = filedialog.asksaveasfilename(parent=win, defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                                                     initialfile="%s_%s.pdf" % (base, tag),
                                                     initialdir=os.path.dirname(paths[0]), title="Save as")
                    if not d:
                        return
                    outs = [(paths[0], d)]
                else:
                    folder = filedialog.askdirectory(parent=win, title="Choose where to save the new files",
                                                     initialdir=os.path.dirname(paths[0]))
                    if not folder:
                        return
                    used = set()
                    for f in paths:
                        base = os.path.splitext(os.path.basename(f))[0]
                        d = os.path.join(folder, "%s_%s.pdf" % (base, tag))
                        k = 2
                        while d in used or os.path.exists(d):
                            d = os.path.join(folder, "%s_%s_%d.pdf" % (base, tag, k))
                            k += 1
                        used.add(d)
                        outs.append((f, d))
                go_btn.config(state="disabled")
                st.config(text="Working...")

                def work():
                    com = False
                    done, fails = [], []
                    try:
                        for f, d in outs:
                            q.put(("msg", "Working: " + os.path.basename(f)))
                            try:
                                ext = os.path.splitext(f)[1].lower()
                                src_path = f
                                if ext in OFFICE:
                                    if not HAS_COM:
                                        raise RuntimeError("Office conversion needs pywin32 (COM)")
                                    src_path = self._cached_office(f)
                                    if src_path is None:
                                        if not com:
                                            pythoncom.CoInitialize()
                                            com = True
                                        src_path = self._office_pdf(f)
                                resize_pdf(src_path, d, wh)
                                done.append(d)
                            except Exception as e:
                                fails.append("%s: %s" % (os.path.basename(f), e))
                    finally:
                        if com:
                            try:
                                pythoncom.CoUninitialize()
                            except Exception:
                                pass
                    msg = "Saved %d file(s)." % len(done) + ("  Failed: " + "; ".join(fails) if fails else "")
                    q.put(("done", msg, True))
                threading.Thread(target=work, daemon=True).start()
            go_btn = ttk.Button(bt, text="Resize and save...", style="Go.TButton", command=go)
            go_btn.pack(side="right", padx=2)

            # ---------- «استبدال»: هنا جنب Resize and save، بنفس الشكل واللون
            def replace_here(wh=None):
                """ياخد الملفات المختارة في النافذة دي ويكتب مقاسها جوه الملف الأصلي نفسه."""
                sel_i = list(lb.curselection())
                chosen = [paths[i] for i in sel_i if 0 <= i < len(paths)]
                if not chosen:
                    messagebox.showinfo("استبدال", "اختار ملف أو أكتر من اللسته الأول، وبعدين دوس استبدال.",
                                        parent=win)
                    return
                self.replace_original(wh, paths=chosen, parent=win)

            def replace_menu_here(event):
                mm = tk.Menu(win, tearoff=0)
                mm.add_command(label="استبدال بمقاس الملف نفسه", command=lambda: replace_here())
                mm.add_separator()
                for lab, wh in _BUILTIN_SIZES.items():
                    mm.add_command(label="استبدال بـ " + str(lab).split("  ")[0],
                                   command=lambda w=wh: replace_here(w))
                try:
                    mm.tk_popup(event.x_root, event.y_root)
                finally:
                    try:
                        mm.grab_release()
                    except Exception:
                        pass

            rep_btn = ttk.Button(bt, text="استبدال", style="Go.TButton", command=replace_here)
            rep_btn.pack(side="right", padx=(2, 6))
            rep_btn.bind("<Button-3>", replace_menu_here)
            self._tip(rep_btn, "يحط مقاس صفحات الملف المختار جوه الملف الأصلي نفسه (استبدال، من غير نسخة). "
                               "كليك يمين: استبدال بمقاس معيّن زي A4.")
            win.after(200, poll)

        def on_stop(self):
            if self.running:
                for e in getattr(self, "_stops", []):
                    e.set()
                self.log.insert("end", "Stopping after the current file...")

        def _ask_printer_ip(self, name):
            """خانة صغيرة: تكتب فيها عنوان المكنة، والبرنامج يقرا عدّادها من العنوان ده."""
            w = tk.Toplevel(self)
            w.title("Printer IP")
            w.transient(self)
            w.resizable(False, False)
            try:
                w.configure(bg=self.pal["BG"])
            except Exception:
                pass
            self._bind_esc_close(w)
            cur = ""
            try:
                cur = (PRINTER_IP.get(name) or "").strip()
                if not cur:
                    cur = printer_host(name) or ""
            except Exception:
                cur = ""
            ttk.Label(w, text=short_text(self.aliases.get(name) or name, 34),
                      font=self.f_bold).grid(row=0, column=0, columnspan=3, sticky="w", padx=12, pady=(12, 2))
            ttk.Label(w, text="عنوان المكنة في الشبكة (زي 192.168.1.50)").grid(
                row=1, column=0, columnspan=3, sticky="w", padx=12, pady=(0, 6))
            var = tk.StringVar(value=cur)
            ent = ttk.Entry(w, textvariable=var, width=20)
            ent.grid(row=2, column=0, sticky="w", padx=(12, 6))
            lbl = ttk.Label(w, text="", width=24)
            lbl.grid(row=2, column=1, columnspan=2, sticky="w", padx=(0, 12))

            def test():
                ip = (var.get() or "").strip()
                if not re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", ip):
                    lbl.configure(text="العنوان مش مظبوط")
                    return
                lbl.configure(text="بيسأل المكنة...")

                def work():
                    v = snmp_pages_any(ip, timeout=0.8, force=True)

                    def show():
                        if v is None:
                            lbl.configure(text="مفيش رد من العنوان ده")
                        else:
                            lbl.configure(text="العدّاد: %d ورقة" % v)
                    try:
                        w.after(0, show)
                    except Exception:
                        pass
                threading.Thread(target=work, daemon=True).start()

            def save():
                ip = (var.get() or "").strip()
                if not re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", ip):
                    lbl.configure(text="العنوان مش مظبوط")
                    return
                PRINTER_IP[name] = ip
                _SNMP_BAD.pop(ip, None)
                try:
                    v = snmp_pages_any(ip, timeout=0.8, force=True)
                    if v is not None:
                        SNMP_BASE[name] = v
                except Exception:
                    pass
                try:
                    self.save_now()
                except Exception:
                    pass
                w.destroy()

            bar = ttk.Frame(w)
            bar.grid(row=3, column=0, columnspan=3, sticky="e", padx=12, pady=(10, 12))
            ttk.Button(bar, text="Save", command=save).pack(side="left", padx=(0, 6))
            ttk.Button(bar, text="جرّب", command=test).pack(side="left", padx=(0, 6))
            ttk.Button(bar, text="Cancel", command=w.destroy).pack(side="left")
            ent.bind("<Return>", lambda e: save())
            try:
                ent.focus_set()
                ent.select_range(0, "end")
            except Exception:
                pass

        def _run(self, S, files, printers, cur, stop):
            com = False
            try:
                items, enh_print, orig_of = [], set(), {}
                for f in files:
                    if stop.is_set():
                        break
                    name, ext = os.path.basename(f), os.path.splitext(f)[1].lower()
                    if ext in OFFICE:
                        if not HAS_COM:
                            self.q.put("FAIL %s: Office conversion needs pywin32 (COM)" % name)
                            continue
                        pdf = self._cached_office(f)
                        if pdf is None:
                            if not com:
                                pythoncom.CoInitialize()
                                com = True
                            self.q.put("Converting %s ..." % name)
                            try:
                                pdf = self._office_pdf(f)
                            except Exception as e:
                                self.q.put("FAIL convert %s: %s" % (name, e))
                                continue
                        items.append((pdf, name))
                        orig_of[pdf] = f
                        if f in self.enh_files:
                            enh_print.add(pdf)
                    else:
                        items.append((f, name))
                        orig_of[f] = f
                        if f in self.enh_files:
                            enh_print.add(f)
                if items and not stop.is_set():
                    S = dict(S)
                    S["enhance_files"] = enh_print
                    runner = Runner(S, items, printers, cur, stop, self.q.put, self.dm_store,
                                    copies_by_path=self._copies_for(items, files),
                                    mode_for=self._mode_for, printed_mode=self.printed_mode,
                                    price_mode=self.price_mode, orig_by_path=orig_of,
                                    tracker=self._tracker,
                                    recover_enabled=lambda: self._transfer_on)
                    runner.run()      # الإرسال: كل مكنة بقفلها لوحدها، ومافيش انتظار للطباعة
                    runner.finish()   # وبعدين نستنى الطباعة والتقرير، من غير أي قفل
            except Exception as e:
                self.q.put("ERROR: %r" % (e,))
            finally:
                if com:
                    try:
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
                self.q.put("=== Stopped ===" if stop.is_set() else "=== Finished ===")
                self.q.put(("state", "idle"))

        # ---------- مجموعات الطابعات + خطة التوزيع
        def _apply_group(self):
            name = self.v_group.get()
            if name in self.groups:
                self.sel = set(self.groups[name]) & set(self.printers)
                for n in self.tiles:
                    self.paint_tile(n)
                missing = [p for p in self.groups[name] if p not in self.printers]
                if missing:
                    self.log.insert("end", "Group '%s': printers not found: %s" % (name, ", ".join(missing)))

        def _save_group(self):
            sel = [p for p in self.printers if p in self.sel]
            if not sel:
                messagebox.showinfo("Group", "Select the printers first, then save them as a group.")
                return
            name = simpledialog.askstring("Save group", "Group name:", parent=self)
            if not name or not name.strip():
                return
            name = name.strip()
            self.groups[name] = sel
            self.cb_group["values"] = sorted(self.groups)
            self.v_group.set(name)
            self.save_now()

        def group_props(self):
            """إعدادات الطابعة: يسأل مرة واحدة إعدادات أي مكنة، وبعد كده بيفتح نفسها.
            اللي اتغيّر بس بيتطبق على كل المكن. ولو ما غيّرتش حاجة: كل مكنة تفضل على إعداداتها هي."""
            name = getattr(self, "prop_printer", "") or ""
            if name not in self.printers:
                name = self._ask_prop_printer()
                if not name:
                    return
                self.prop_printer = name
                self.save_now()
            try:
                before = dm_clone(self.dm_store.get(name) or get_devmode(name))
            except Exception:
                before = None
            self.open_props(name)
            dm = self.dm_store.get(name)
            if dm is None or before is None:
                return
            changes = dm_diff(before, dm)
            if not changes:
                try:
                    self.log.insert("end", "Printer settings: no change, every printer keeps its own settings.\n")
                except Exception:
                    pass
                return
            notes = []
            for p in self.printers:
                if p == name:
                    continue
                try:
                    own = dm_clone(self.dm_store.get(p) or get_devmode(p))   # إعدادات المكنة نفسها
                    notes += dm_apply(own, changes, name, p)
                    self.dm_store[p] = own                                    # نسخة مستقلة لكل مكنة
                except Exception as e:
                    notes.append("%s: %r" % (p, e))
            try:
                self.log.insert("end", "Printer settings from '%s' applied to %d printer(s): %s\n"
                                % (self.aliases.get(name) or name, len(self.printers),
                                   ", ".join(sorted(changes))))
                for n in notes:
                    self.log.insert("end", "  ! %s\n" % n)
                self.log.yview_moveto(1)
            except Exception:
                pass

        def _props_menu(self, event):
            m = tk.Menu(self, tearoff=0)
            m.add_command(label="Change printer...", command=self._change_prop_printer)
            try:
                m.tk_popup(event.x_root, event.y_root)
            finally:
                try:
                    m.grab_release()
                except Exception:
                    pass

        def _change_prop_printer(self):
            self.prop_printer = ""
            self.save_now()
            self.group_props()

        def _ask_prop_printer(self):
            """سؤال مرة واحدة: إعدادات أي مكنة تفتح؟"""
            if not self.printers:
                messagebox.showinfo("Printer settings", "No printers in the list.")
                return ""
            P = self.pal
            win = tk.Toplevel(self)
            win.title("Printer settings")
            win.configure(bg=P["BG"])
            win.transient(self)
            win.resizable(False, False)
            ttk.Label(win, text="Open the settings of which printer?",
                      padding=(12, 12, 12, 4)).grid(row=0, column=0, sticky="w")
            labels = [self.aliases.get(p) or p for p in self.printers]
            var = tk.StringVar(value=labels[0])
            ttk.Combobox(win, textvariable=var, state="readonly", width=36,
                         values=labels).grid(row=1, column=0, sticky="ew", padx=12)
            res = {"v": ""}

            def ok(_e=None):
                lab = var.get()
                for p in self.printers:
                    if (self.aliases.get(p) or p) == lab:
                        res["v"] = p
                        break
                win.destroy()

            bt = ttk.Frame(win)
            bt.grid(row=2, column=0, sticky="e", padx=12, pady=10)
            ttk.Button(bt, text="Open settings", command=ok).pack(side="right")
            ttk.Button(bt, text="Cancel", command=win.destroy).pack(side="right", padx=6)
            win.bind("<Return>", ok)
            win.bind("<Escape>", lambda e: win.destroy())
            try:
                win.grab_set()
            except Exception:
                pass
            self.wait_window(win)
            return res["v"]

        def _delete_group(self):
            name = self.v_group.get()
            if name in self.groups and messagebox.askyesno("Delete group", "Delete the group '%s'?" % name):
                del self.groups[name]
                self.cb_group["values"] = sorted(self.groups)
                self.v_group.set("")
                self.save_now()

        # ---------- جروبات الملفات (لافتة صغيرة تحت زرار Groups)
        def _close_file_groups(self):
            w, self._fg_win = getattr(self, "_fg_win", None), None
            if w is not None:
                try:
                    w.destroy()
                except Exception:
                    pass
                try:
                    self.after(20, self.focus_force)
                except Exception:
                    pass

        def toggle_file_groups(self):
            if getattr(self, "_fg_win", None) is not None:
                self._close_file_groups()
            else:
                self._open_file_groups()

        def _fg_hex(self, h, a=255):
            """لون من الثيم -> (r, g, b, a)."""
            h = str(h or "#000000").lstrip("#")
            if len(h) == 3:
                h = "".join(c * 2 for c in h)
            try:
                return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16), a)
            except Exception:
                return (0, 0, 0, a)

        def _open_file_groups(self):
            """بيفتح شاشة الجروبات، ولو حصل أي خطأ بيفتح نسخة بسيطة مضمونة."""
            try:
                self._open_file_groups_overlay()
            except Exception:
                try:
                    self._close_file_groups()
                except Exception:
                    pass
                try:
                    self._open_file_groups_simple()
                except Exception:
                    _fatal_report(traceback.format_exc())

        def _open_file_groups_simple(self):
            """نسخة بسيطة من شاشة الجروبات (نافذة عادية) - شغالة على أي ثيم.
            بتستخدم نفس كروت الجروبات، فأيقونة الفولدر والاسم الكبير البولد زي اللافته."""
            P = self.pal
            w = tk.Toplevel(self)
            w.title("Groups")
            try:
                w.configure(bg=P.get("BG", "#222222"))
                w.geometry("+%d+%d" % (self.winfo_rootx() + 90, self.winfo_rooty() + 90))
            except Exception:
                pass
            self._fg_win = w
            box = tk.Frame(w, bg=P.get("BG", "#222222"))
            box.pack(fill="both", expand=True, padx=14, pady=12)
            tk.Label(box, text="Groups", bg=P.get("BG", "#222222"),
                     fg=P.get("FG2", "#a3a9b2"), font=("Segoe UI", 12, "bold")).pack(anchor="w")
            names = sorted(self.file_groups)
            if not names:
                tk.Label(box, text="No groups yet", bg=P.get("BG", "#222222"),
                         fg=P.get("FG2", "#a3a9b2"), font=("Segoe UI", 11)).pack(anchor="w", pady=8)
            else:
                grid = tk.Frame(box, bg=P.get("BG", "#222222"))
                grid.pack(fill="x", pady=(8, 0))
                cols, gw, ch = 3, 215, 52
                cards = []
                for i, nm in enumerate(names):
                    card = GroupCard(grid, nm, "%d files" % len(self.file_groups[nm]), P,
                                     w=gw, h=ch, on_click=self.apply_file_group,
                                     on_menu=self._file_group_menu)
                    card.grid(row=i // cols, column=i % cols, padx=(0, 6), pady=4, sticky="w")
                    cards.append(card)
                self._fg_marks(cards=cards, name="")
                tk.Label(box, text="كليك يمين على اسم الجروب: إعادة تسمية / Replace / Delete",
                         bg=P.get("BG", "#222222"), fg=P.get("FG2", "#a3a9b2"),
                         font=("Segoe UI", 9)).pack(anchor="w", pady=(8, 0))
            bar = tk.Frame(box, bg=P.get("BG", "#222222"))
            bar.pack(fill="x", pady=(10, 0))
            ttk.Button(bar, text="+  New group", command=self.new_file_group).pack(side="left")
            ttk.Button(bar, text="Close", width=8, command=self._close_file_groups).pack(side="right")
            try:
                w.bind("<Escape>", lambda e: self._close_file_groups())
            except Exception:
                pass

        def _open_file_groups_overlay(self):
            """شاشة Groups كبيرة في نص البرنامج، بحواف مدورة وأرضية شبه شفافة."""
            self._close_file_groups()
            P = self.pal
            try:
                self.update_idletasks()
            except Exception:
                pass
            x0, y0 = self.winfo_rootx(), self.winfo_rooty()
            W, H = max(420, self.winfo_width()), max(320, self.winfo_height())
            names = sorted(self.file_groups)
            pw = min(820, max(560, W - 140))
            cols = 3
            while cols < 6:
                rws = (len(names) + cols - 1) // cols if names else 1
                if 58 + rws * 64 + 46 + 18 <= H - 80:
                    break
                cols += 1
            rows = (len(names) + cols - 1) // cols if names else 1
            ph = min(58 + rows * 64 + 46 + 18, H - 40)
            px, py = (W - pw) // 2, (H - ph) // 2
            shot = None
            try:
                from PIL import ImageGrab, ImageTk
                snap = ImageGrab.grab(bbox=(x0, y0, x0 + W, y0 + H)).convert("RGB")
                snap = Image.blend(snap, Image.new("RGB", snap.size, (0, 0, 0)), 0.45)
                over = Image.new("RGBA", snap.size, (0, 0, 0, 0))
                od = ImageDraw.Draw(over)
                od.rounded_rectangle([px, py, px + pw, py + ph], radius=16,
                                     fill=self._fg_hex(P.get("BG", "#222222"), 236),
                                     outline=self._fg_hex(P.get("BORDER", "#555555"), 255), width=1)
                shot = ImageTk.PhotoImage(Image.alpha_composite(snap.convert("RGBA"), over).convert("RGB"))
            except Exception:
                shot = None
            w = tk.Toplevel(self)
            self._fg_win = w
            w.wm_overrideredirect(True)
            w.geometry("%dx%d+%d+%d" % (W, H, x0, y0))
            w.configure(bg=P.get("BG", "#222222"))
            try:
                w.transient(self)
                w.lift()
            except Exception:
                pass
            cv = tk.Canvas(w, width=W, height=H, highlightthickness=0, bd=0, bg="#000000")
            cv.pack(fill="both", expand=True)
            if shot is not None:
                self._fg_shot = shot
                cv.create_image(0, 0, image=shot, anchor="nw")
            else:
                cv.create_rectangle(px, py, px + pw, py + ph, fill=P.get("BG", "#222222"), outline=P.get("BORDER", "#555555"))
            cv.create_text(px + 24, py + 28, text="Groups", anchor="w", fill=P.get("FG2", "#a3a9b2"),
                           font=("Segoe UI", 12, "bold"))
            gw = (pw - 48 - (cols - 1) * 10) // cols
            if not names:
                cv.create_text(px + pw / 2, py + 62, text="No groups yet", anchor="n",
                               fill=P.get("FG2", "#a3a9b2"), font=("Segoe UI", 11))
            cards = []
            for i, nm in enumerate(names):
                card = GroupCard(cv, nm, "%d files" % len(self.file_groups[nm]), P,
                                 w=gw, h=52, on_click=self.apply_file_group,
                                 on_menu=self._file_group_menu)
                cv.create_window(px + 24 + (i % cols) * (gw + 10), py + 46 + (i // cols) * 64,
                                 window=card, anchor="nw")
                cards.append(card)
            self._fg_marks(cards=cards, name="")
            yb = py + 46 + rows * 64 + 6
            cv.create_line(px + 24, yb, px + pw - 24, yb, fill=P.get("BORDER", "#555555"))
            btn = Chip(cv, text="+  New group", pal=P, padx=12, pady=4, command=self.new_file_group)
            cv.create_window(px + 24, yb + 12, window=btn, anchor="nw")

            def _fg_click(e):
                if not (px <= e.x <= px + pw and py <= e.y <= py + ph):
                    self._close_file_groups()

            cv.bind("<Button-1>", _fg_click, add="+")
            w.bind("<Escape>", lambda e: self._close_file_groups())
            self._fg_win = w

        def _fg_click_away(self, e):
            """أي دوسة بره اللافته بتقفلها."""
            w = getattr(self, "_fg_win", None)
            if w is None:
                return
            try:
                if str(e.widget).startswith(str(w)):
                    return
            except Exception:
                pass
            if e.widget is getattr(self, "btn_groups", None):
                return
            self._close_file_groups()

        def _fg_marks(self, cards=None, name=None, on=None):
            """علامة الاختيار على كروت الجروبات."""
            try:
                if cards is not None:
                    self._fg_cards = list(cards)
                if name is not None:
                    pick = getattr(self, "_fg_pick", None) or set()
                    for c in getattr(self, "_fg_cards", []):
                        try:
                            c.set_selected(c._gname in pick)
                        except Exception:
                            pass
            except Exception:
                pass

        def apply_file_group(self, name, ctrl=False):
            """كليك = اللسته تبقى ملفات الجروب ده. Ctrl+كليك = يضيف جروب تاني للسته."""
            pick = getattr(self, "_fg_pick", None)
            if pick is None:
                pick = self._fg_pick = set()
            if ctrl:
                if name in pick:
                    pick.discard(name)
                    self._fg_marks(name=name)
                    return
                pick.add(name)
                self._fg_marks(name=name)
                self._close_file_groups()
                paths = [f for f in (self.file_groups.get(name) or []) if os.path.isfile(f)]
                add = [f for f in paths if f not in self.files]
                if add:
                    self._snapshot("group")
                    self.files.extend(add)
                    self._refresh_files()
                    self._count_pages_async(add)
                    self._convert_async([f for f in add if os.path.splitext(f)[1].lower() in OFFICE])
                try:
                    self.log.insert("end", "Group '%s': +%d file(s) (now %d)\n"
                                    % (name, len(add), len(self.files)))
                except Exception:
                    pass
                return
            pick.clear()
            pick.add(name)
            self._fg_marks(name=name)
            self._close_file_groups()
            paths = list(self.file_groups.get(name) or [])
            good = [f for f in paths if os.path.isfile(f)]
            missing = [f for f in paths if not os.path.isfile(f)]
            self.files = []
            self._reset_slide_cfg()
            if good:
                self.files = good
                self._refresh_files()
                self._count_pages_async(good)
                self._convert_async([f for f in good if os.path.splitext(f)[1].lower() in OFFICE])
            else:
                self._refresh_files()
            try:
                self.log.insert("end", "Group '%s': %d file(s) in the list\n" % (name, len(good)))
            except Exception:
                pass
            if missing:
                messagebox.showwarning(
                    "Groups", "Some files in '%s' are no longer where they were:\n\n%s"
                    % (name, "\n".join(os.path.basename(m) for m in missing[:8])))

        def new_file_group(self):
            self._close_file_groups()
            pats = " ".join("*" + e for e in sorted(EXTS))
            files = filedialog.askopenfilenames(parent=self, filetypes=[("Supported files", pats)])
            if not files:
                return
            name = simpledialog.askstring("New group", "Group name:", parent=self)
            if not name or not name.strip():
                return
            self.file_groups[name.strip()] = [os.path.abspath(f) for f in files]
            self.save_now()
            self._open_file_groups()

        def _file_group_menu(self, name, event):
            m = tk.Menu(self, tearoff=0)
            m.add_command(label="Rename...", command=lambda: self._rename_file_group(name))
            m.add_command(label="Add files...", command=lambda: self._add_to_file_group(name))
            m.add_command(label="Replace with current list", command=lambda: self._replace_file_group(name))
            m.add_separator()
            m.add_command(label="Delete group", command=lambda: self._delete_file_group(name))
            try:
                m.tk_popup(event.x_root, event.y_root)
            finally:
                try:
                    m.grab_release()
                except Exception:
                    pass

        def _rename_file_group(self, name):
            new = simpledialog.askstring("Rename group", "New name:", initialvalue=name, parent=self)
            if not new or not new.strip() or new.strip() == name:
                return
            self.file_groups[new.strip()] = self.file_groups.pop(name, [])
            self.save_now()
            self._open_file_groups()

        def _add_to_file_group(self, name):
            pats = " ".join("*" + e for e in sorted(EXTS))
            files = filedialog.askopenfilenames(parent=self, filetypes=[("Supported files", pats)])
            if not files:
                return
            cur = self.file_groups.setdefault(name, [])
            for f in files:
                f = os.path.abspath(f)
                if f not in cur:
                    cur.append(f)
            self.save_now()
            self._open_file_groups()

        def _replace_file_group(self, name):
            if not self.files:
                messagebox.showinfo("Groups", "The list is empty, add files first.")
                return
            self.file_groups[name] = [os.path.abspath(f) for f in self.files]
            self.save_now()
            self._open_file_groups()

        def _delete_file_group(self, name):
            if messagebox.askyesno("Delete group", "Delete the group '%s'?" % name):
                self.file_groups.pop(name, None)
                self.save_now()
                self._open_file_groups()

        def open_cleanup(self):
            """تنظيف الجهاز: ملفات البرنامج المؤقتة الأول، وبعدها تنظيف ويندوز بصلاحيات مدير. فيه طابور الطباعة كمان. مفيش Temp بتاعك ولا ملفاتك."""
            targets = bprint_dirs(exclude=getattr(self, "tmpdir", None))
            logp = os.path.join(tempfile.gettempdir(), "bprint_clean.log")
            if os.path.exists(logp):
                targets.append(logp)
            msg = ("هيتنضف الجهاز على مرحلتين:\n\n"
                   "1) ملفات البرنامج المؤقتة (%d حاجة، %s).\n\n"
                   "2) ويندوز (هيطلب صلاحيات مدير):\n"
                   "   - Temp بتاع ويندوز و Prefetch\n"
                   "   - تقارير الأعطال وملفات الـ dump ولوجات CBS\n"
                   "   - تحديثات ويندوز المحمّلة وكاش Delivery Optimization\n"
                   "   - سلة المحذوفات: هتتفضّى نهائي ومش هترجع\n"
                   "   - Windows.old: هتتشال نهائي ومش هتقدر ترجع لويندوز القديم\n"
                   "   - طابور الطباعة: أي شغل مستني في الطابور هيتشال نهائي.\n"
                   "     لو فيه حاجة بتطبع دلوقتي، هتضيع.\n\n"
                   "مش هيمس: Temp بتاعك ولا أي ملف من ملفاتك.\n\n"
                   "أكمّل؟" % (len(targets), fmt_bytes(size_of(targets) if targets else 0)))
            if not messagebox.askyesno("تنظيف الجهاز", msg, icon="warning", parent=self):
                return
            res = {"ok": 0, "bad": 0, "sz": 0, "ran": False, "free0": 0, "free1": 0}
            wlog = os.path.join(tempfile.gettempdir(), "bprint_clean_win.log")
            try:
                os.remove(wlog)
            except Exception:
                pass

            def work():
                try:
                    res["free0"] = shutil.disk_usage(sys_root()).free
                except Exception:
                    pass
                res["sz"] = size_of(targets) if targets else 0
                res["ok"], res["bad"] = remove_paths(targets) if targets else (0, 0)
                res["ran"] = run_elevated("admin", wlog, 900)
                try:
                    res["free1"] = shutil.disk_usage(sys_root()).free
                except Exception:
                    pass
                res["done"] = True

            threading.Thread(target=work, daemon=True).start()
            wait = tk.Toplevel(self)
            wait.title("تنظيف الجهاز")
            wait.transient(self)
            ttk.Label(wait, text="شغّال... وافق على نافذة صلاحيات المدير لما تظهر.", padding=20).pack()

            def poll():
                if not res.get("done"):
                    self.after(300, poll)
                    return
                try:
                    wait.destroy()
                except Exception:
                    pass
                self._show_cleanup_result(res, wlog)
            poll()

        def _show_cleanup_result(self, res, wlog):
            lines = ["== ملفات البرنامج =="]
            if res["ok"] or res["bad"]:
                lines.append("اتمسح %d حاجة (%s)%s" % (res["ok"], fmt_bytes(res["sz"]),
                             "" if not res["bad"] else "، و%d مقفولة اتساب" % res["bad"]))
            else:
                lines.append("مفيش ملفات مؤقتة للبرنامج")
            lines += ["", "== ويندوز =="]
            wl = []
            if res["ran"]:
                try:
                    with io.open(wlog, encoding="utf-8") as f:
                        wl = [x.rstrip("\n") for x in f if x.strip()]
                except Exception:
                    wl = []
            if not res["ran"]:
                lines.append("اتلغى: صلاحيات المدير ما اتوافقش عليها. ماتنضفش حاجة من ويندوز.")
            elif not wl:
                lines.append("النافذة اتقفلت من غير ما تسجّل نتيجة. مش متأكد إن حاجة اتنضفت.")
            else:
                lines += wl
                try:
                    os.remove(wlog)
                except Exception:
                    pass
            if res["free1"] > res["free0"]:
                lines += ["", "المساحة الفاضية على C: زادت %s" % fmt_bytes(res["free1"] - res["free0"])]
            d = tk.Toplevel(self)
            d.title("نتيجة تنظيف الجهاز")
            d.transient(self)
            d.geometry("560x420")
            self._bind_esc_close(d)
            fr = ttk.Frame(d)
            fr.pack(fill="both", expand=True, padx=8, pady=8)
            sb = ttk.Scrollbar(fr)
            sb.pack(side="right", fill="y")
            t = tk.Text(fr, wrap="word", yscrollcommand=sb.set)
            t.pack(side="left", fill="both", expand=True)
            sb.config(command=t.yview)
            t.insert("1.0", "\n".join(lines))
            t.config(state="disabled")
            ttk.Button(d, text="قفل", command=d.destroy).pack(pady=(0, 8))

        def show_plan(self):
            """نافذة واحدة بتبويبين: اللي اتحفظ في الطباعة بسعره، وخطة التوزيع."""
            S = self.settings()
            files = list(self.files)
            if S["range"] in ("view", "page"):
                sf = self.selected_file()
                files = [sf] if sf else []
            printers = [p for p in self.printers if p in self.sel]
            text = ""
            if not files:
                text = "Add files first."
            elif not printers:
                text = "Choose a printer."
            else:
                items, orig, notes = [], {}, []
                for f in files:
                    path = f
                    if os.path.splitext(f)[1].lower() in OFFICE:
                        path = self._cached_office(f)
                        if path is None:
                            notes.append("Skipped (not converted yet): " + os.path.basename(f))
                            continue
                    items.append((path, os.path.basename(f)))
                    orig[path] = f
                cur = min(self.cur, max(1, len(self.sizes))) - 1
                msgs = []
                try:
                    own = Runner(S, items, printers, cur, threading.Event(), msgs.append, self.dm_store,
                                 copies_by_path=self._copies_for(items, files),
                                 orig_by_path=orig).build()
                except Exception as e:
                    messagebox.showerror("Plan", str(e))
                    return

                def count_of(job):
                    if job["pages"] is not None:
                        return len(job["pages"])
                    n = self.pages.get(orig.get(job["path"], job["path"]))
                    if n is None:
                        return None
                    try:
                        return len(select_pages(S, n, cur))
                    except ValueError:
                        return None
                text = format_plan(S, own, printers, count_of, msgs + notes)

            P = self.pal
            d = tk.Toplevel(self)
            d.title("Saved printing  +  Distribution plan")
            d.configure(bg=P["BG"])
            d.transient(self)
            self._bind_esc_close(d)
            d.geometry("780x540")
            try:
                st = ttk.Style(d)
                st.configure("Hist.Treeview", background=P["FIELD"], fieldbackground=P["FIELD"],
                             foreground=P["FG"], rowheight=24, borderwidth=0)
                st.configure("Hist.Treeview.Heading", background=P["BTN"], foreground=P["FG"])
                st.map("Hist.Treeview", background=[("selected", P["SEL"])],
                       foreground=[("selected", P["SELFG"])])
            except Exception:
                pass

            nb = ttk.Notebook(d)
            nb.pack(fill="both", expand=True, padx=8, pady=(8, 0))

            # ================= التبويب الأول: السجل بالسعر
            hf = ttk.Frame(nb, padding=6)
            nb.add(hf, text="   اللي اتحفظ بالسعر   ")
            top = ttk.Frame(hf)
            top.pack(fill="x", pady=(0, 6))
            ttk.Label(top, text="الفترة:").pack(side="left")
            v_per = tk.StringVar(value="النهاردة")
            ttk.Combobox(top, textvariable=v_per, state="readonly", width=11,
                         values=["النهاردة", "آخر ٧ أيام", "آخر ٣٠ يوم", "الكل"]).pack(side="left", padx=(4, 10))
            v_q = tk.StringVar(value="")
            ttk.Label(top, text="دور على ملف:").pack(side="left")
            ttk.Entry(top, textvariable=v_q, width=18).pack(side="left", padx=(4, 0))

            cols = ("date", "time", "name", "pages", "copies", "printer", "price")
            tv = ttk.Treeview(hf, columns=cols, show="headings", height=14, style="Hist.Treeview")
            for c, t, w, a in (("date", "التاريخ", 92, "center"), ("time", "الساعة", 58, "center"),
                               ("name", "الملف", 250, "w"), ("pages", "صفحات", 62, "center"),
                               ("copies", "نسخ", 48, "center"), ("printer", "الطابعة", 118, "w"),
                               ("price", "السعر", 80, "e")):
                tv.heading(c, text=t)
                tv.column(c, width=w, anchor=a, stretch=(c == "name"))
            sbv = ttk.Scrollbar(hf, orient="vertical", command=tv.yview)
            tv.configure(yscrollcommand=sbv.set)

            tot_lbl = ttk.Label(hf, text="", font=("Segoe UI", 11, "bold"))
            tot_lbl.pack(side="bottom", fill="x", pady=(6, 0))
            tv.pack(side="left", fill="both", expand=True)
            sbv.pack(side="left", fill="y")

            def money(v):
                return "-" if v is None else fmt_money(v)

            def refresh(*_):
                for i in tv.get_children():
                    tv.delete(i)
                hist = load_history()
                per = v_per.get()
                lim = {"النهاردة": 0, "آخر ٧ أيام": 7, "آخر ٣٠ يوم": 30, "الكل": None}.get(per, 0)
                now, today = time.time(), time.strftime("%Y-%m-%d")
                q = (v_q.get() or "").strip().lower()
                total, cnt, miss = Decimal(0), 0, 0
                for r in reversed(hist):
                    ts = r.get("ts") or 0
                    day = hist_stamp(ts)[0]
                    if lim == 0 and day != today:
                        continue
                    if lim and lim != 0 and ts < now - lim * 86400:
                        continue
                    if q and q not in (r.get("name") or "").lower():
                        continue
                    p = r.get("price")
                    if p is None:
                        miss += 1
                    else:
                        try:
                            total += Decimal(str(p))
                        except Exception:
                            miss += 1
                            p = None
                    cnt += 1
                    tv.insert("", "end", values=(day, hist_stamp(ts)[1], r.get("name", ""),
                                                 "-" if r.get("pages") is None else r.get("pages"),
                                                 r.get("copies") or 1,
                                                 ", ".join(r.get("printers") or []), money(p)))
                tail = "" if not miss else "   (فيه %d ملف من غير سعر)" % miss
                tot_lbl.config(text="الإجمالي: %s جنيه   -   %d ملف%s" % (fmt_money(total), cnt, tail))

            bt = ttk.Frame(hf)
            bt.pack(side="left", fill="y", padx=(8, 0))
            ttk.Button(bt, text="تحديث", width=12, command=refresh).pack(pady=2)
            ttk.Button(bt, text="تنظيف الجهاز", width=14, command=self.open_cleanup).pack(pady=2)

            def export():
                rows = [tv.item(i)["values"] for i in tv.get_children()]
                if not rows:
                    messagebox.showinfo("Export", "مفيش حاجة تتصدّر", parent=d)
                    return
                p = filedialog.asksaveasfilename(parent=d, defaultextension=".csv",
                                                 filetypes=[("CSV", "*.csv")],
                                                 initialfile="print_history.csv")
                if not p:
                    return
                try:
                    with io.open(p, "w", encoding="utf-8-sig", newline="") as f:
                        f.write("Date,Time,File,Pages,Copies,Printer,Price\n")
                        for r in rows:
                            f.write(",".join('"%s"' % str(x).replace('"', '""') for x in r) + "\n")
                    messagebox.showinfo("Export", "اتصدّر: %s" % p, parent=d)
                except Exception as e:
                    messagebox.showerror("Export", str(e), parent=d)

            def clear_hist():
                if not messagebox.askyesno("Clear", "أمسح السجل كله؟ مش هيرجع تاني.", parent=d):
                    return
                save_history([])
                refresh()

            ttk.Button(bt, text="صدّر CSV", width=12, command=export).pack(pady=2)
            ttk.Button(bt, text="مسح السجل", width=12, command=clear_hist).pack(pady=2)
            v_per.trace_add("write", refresh)
            v_q.trace_add("write", refresh)
            refresh()

            # ================= التبويب التاني: خطة التوزيع
            pf = ttk.Frame(nb, padding=6)
            nb.add(pf, text="   خطة التوزيع   ")
            pf.rowconfigure(0, weight=1)
            pf.columnconfigure(0, weight=1)
            t = tk.Text(pf, wrap="none", bg=P["FIELD"], fg=P["FG"], relief="flat", highlightthickness=1,
                        highlightbackground=P["BORDER"], font="TkFixedFont")
            sb = ttk.Scrollbar(pf, orient="vertical", command=t.yview)
            t.config(yscrollcommand=sb.set)
            t.grid(row=0, column=0, sticky="nsew")
            sb.grid(row=0, column=1, sticky="ns")
            t.insert("1.0", text)
            t.config(state="disabled")

            bar = ttk.Frame(d, padding=(8, 6))
            bar.pack(fill="x")
            ttk.Button(bar, text="Close", command=d.destroy).pack(side="right")
            try:
                d.lift()
            except Exception:
                pass

        # ---------- مؤشّر الشغل في الخلفية: الشاشة تفضل حيّة مهما كتر الشغل
        def _busy_sync(self):
            """يحدّث سطر الشغل من الحالة الحقيقية. بيتنادى من خيط الواجهة بس، ورخيص."""
            try:
                why = getattr(self, "_busy_reasons", set())
                if "count" in why and getattr(self, "_count_left", 0) <= 0:
                    why.discard("count")      # العدّ خلص: الشريط يقفل لوحده
                if "office" in why and getattr(self, "_office_left", 0) <= 0:
                    why.discard("office")
                parts = []
                if "add" in why:
                    parts.append("بضيف الملفات...")
                if "count" in why:
                    total = max(0, getattr(self, "_count_total", 0))
                    left = max(0, getattr(self, "_count_left", 0))
                    parts.append("بعدّ الصفحات %d/%d" % (max(0, total - left), total))
                if "office" in why:
                    total = max(0, getattr(self, "_office_total", 0))
                    left = max(0, getattr(self, "_office_left", 0))
                    parts.append("بحوّل Office %d/%d" % (max(0, total - left), total))
                txt = "   ·   ".join(parts)
                if txt == getattr(self, "_busy_txt", None):
                    return
                self._busy_txt = txt
                if txt:
                    self._busy_lbl.config(text=txt)
                    if not getattr(self, "_busy_on", False):
                        self._busy_on = True
                        self._busy_box.grid()
                        self._busy_bar.start(30)
                elif getattr(self, "_busy_on", False):
                    self._busy_on = False
                    self._busy_bar.stop()
                    self._busy_box.grid_remove()
                    self._busy_lbl.config(text="")
            except Exception:
                pass

        def _busy_end(self):
            """الشغل خلص: نشيل السبب ونسيب الشريط يتقفل لو مفيش حاجة تانية."""
            self._busy_reasons.clear()
            self._busy_sync()

        def _rows_changed(self):
            """رسم واحد للقايمة والعدّاد بعد دفعة رسايل: أرخص بكتير من صف لكل رسالة."""
            try:
                if getattr(self, "_ft", False):
                    self._apply_list()
                else:
                    self._refresh_files()
            except Exception:
                pass
            try:
                self._update_total()
            except Exception:
                pass

        def _drain(self):
            """يقرا رسايل الخلفية. الوقت محدود والرسم مجمّع، فالواجهة ما تقفش أبدًا."""
            more, dirty_rows, dirty_kinds = False, False, False
            dirty_rep = set()
            t0, n_msgs = time.time(), 0
            try:
                while True:
                    if n_msgs >= DRAIN_MAX_MSGS or (n_msgs and time.time() - t0 > DRAIN_BUDGET):
                        more = True            # لسه في رسايل: نرجع للواجهة ونكمّل بعد شوية
                        break
                    m = self.q.get_nowait()
                    n_msgs += 1
                    _note_action(m[0] if isinstance(m, tuple) else str(m)[:40])
                    if isinstance(m, tuple):
                        if m[0] == "tile" and m[1] in self.tiles:
                            self.set_tile_status(m[1], m[2])
                        elif m[0] == "pv":
                            self._pv_swap(m[1], m[2], m[3], m[4] if len(m) > 4 else "crisp")
                        elif m[0] == "slow":
                            self.log.insert("end", m[1] + "\n")
                            self.log.yview_moveto(1)
                        elif m[0] == "voices":
                            line = self._voices_line(m[1]) if m[1] else ""
                            if line:
                                self.log.insert("end", line + "\n")
                                self.log.yview_moveto(1)
                            try:      # الإعدادات مفتوحة: السطر يتحدّث بالأصوات اللي لقاها
                                lb = getattr(self, "_voice_note_lbl", None)
                                if lb is not None and lb.winfo_exists():
                                    lb.config(text=self._voice_note())
                            except Exception:
                                pass
                        elif m[0] == "pages":
                            self.pages[m[1]] = m[2]
                            dirty_rows = True
                            self._count_left = max(0, getattr(self, "_count_left", 0) - 1)
                            self._busy_sync()
                        elif m[0] == "office":
                            if m[2] is None:
                                self.office_state[m[1]] = "failed"
                                self.log.insert("end", "Cannot convert %s: %s" % (os.path.basename(m[1]), m[3]))
                            else:
                                self.office_state.pop(m[1], None)
                                self.pages[m[1]] = m[2]
                            dirty_rows = True
                            self._office_left = max(0, getattr(self, "_office_left", 0) - 1)
                            self._busy_sync()
                            if m[1] == self.doc_path:
                                self.load_doc(m[1])
                        elif m[0] == "sort":
                            if self._auto_sort_files():
                                self._refresh_files()
                            else:
                                self._sync_kinds()
                            self._auto_smart_if_mixed()
                        elif m[0] == "kinds":
                            dirty_kinds = True
                            self._auto_smart_if_mixed()
                            self.after(200, self._ask_slide_early)
                        elif m[0] == "needpass":
                            if m[1] not in self._pw_queue:
                                self._pw_queue.append(m[1])
                            self.after_idle(self._process_passwords)
                        elif m[0] == "rep":
                            dirty_rep.add(m[2])
                            for ev in self.report.handle(m[1], m[2], m[3], defer=True):
                                self._report_event(ev)
                        elif m[0] == "printers":
                            self._apply_printers(m[1], m[2] if len(m) > 2 else "",
                                                 m[3] if len(m) > 3 else ())
                        elif m[0] == "add":
                            self._commit_added(m[1], m[2] if len(m) > 2 else ())
                            self._busy_reasons.discard("add")
                            self._busy_sync()
                        elif m[0] == "paper":
                            self._paper_show(m[1])
                        elif m[0] == "paper_touch":
                            self._paper_wins.touch()
                        elif m[0] == "replaced":
                            self._after_replace(m[1], m[2], m[3], m[4], m[5])
                        elif m[0] == "state":
                            self._jobs = max(0, getattr(self, "_jobs", 1) - 1)
                            if self._jobs == 0:
                                self.running = False
                                for ev in self.report.finalize(bool(self.stop is not None and self.stop.is_set())):
                                    self._report_event(ev)
                                try:      # المعاينة اللي اتأجلت وانت بتطبع تترسم دلوقتي لوحدها
                                    self.schedule_preview(0)
                                except Exception:
                                    pass
                    else:
                        self.log.insert("end", m)
                        self.log.yview_moveto(1)
            except queue.Empty:
                pass
            except Exception:            # رسالة وحشة ما توقفش طابور الرسايل كله
                try:
                    self.log.insert("end", traceback.format_exc())
                    self.log.yview_moveto(1)
                except Exception:
                    pass
            finally:
                try:
                    if dirty_rep:
                        self.report.flush(dirty_rep)
                    if dirty_kinds:
                        self._sync_kinds()
                    if dirty_rows:
                        self._rows_changed()
                except Exception:
                    pass
                try:
                    self.after(5 if more else 150, self._drain)
                except Exception:
                    pass


class FileTable(tk.Frame):
    """قايمة ملفات بخطوط بين الصفوف، بنفس أوامر الـ Listbox اللي البرنامج بيستخدمها."""

    PAD = 10

    def __init__(self, master, height=9, **kw):
        super().__init__(master, **kw)
        self._rows = []
        self._sel = set()
        self._fg_over = {}
        self._first = 0
        self._vis = max(1, height)
        self._bg, self._fg = "#ffffff", "#1a1a1a"
        self._selbg, self._selfg = "#cfe3f7", "#1a1a1a"
        self._border = "#a0a0a0"
        self._on_sel = None
        self._on_dbl = None
        self._on_drop_cb = None
        self._on_move = None      # (من, إلى) لما ملف يتسحب
        self._on_copy_change = None
        self._copies = []
        self._keys = []           # مسار الملف لكل صف: الحالة تتبع الملف مش رقم الصف
        self._copy_hits = {}
        self._kinds = []
        self._kind_hits = {}
        self._done = []
        self._done_hits = {}
        self._on_done = None
        self._on_kind = None
        self._on_kind_pick = None      # اختيار نوع من اللافته اللي جوّه القايمة
        self._menu = None              # الصف اللي اللافته مفتوحة عليه (ولا None)
        self._menu_cur = ""
        self._menu_cells = {}          # kind -> (x1, y1, x2, y2) على الكانفس
        self._menu_box = None
        self._menu_hover = None        # الخلية اللي تحت الماوس (ولا None)
        self._menu_ids = {}            # رقم رسم كل خلية: تلوينها بس بدل إعادة رسم القايمة
        self._drop_check = None   # (x_root, y_root) -> True لو الماوس فوق خانة Pages
        self._on_drag_out = None  # (رقم الملف) لما الملف يتسحب على خانة Pages
        self.COPW = 40           # خانة النسخ المدمجة: ٤٠ بكسل بدل ٦٢، وارتفاعها ١٦
        self.HDR = 18            # سطر العناوين فوق القايمة
        self._hdrbg = "#f2f4f7"  # خلفية سطر العناوين
        self._hdrfg = "#6b737d"  # لون كلام سطر العناوين
        self._drag_i = None
        self._drag_to = None
        self._drag_y = 0
        self._font = tkfont.nametofont("TkDefaultFont")
        self._namefont = self._pick_name_font(self._font)      # خط اسم الملف: عائلة فيها حروف عربي
        self.ROW = max(20, int(self._row_linespace()) + 8)
        self.cv = tk.Canvas(self, highlightthickness=1, bd=0, bg=self._bg, width=120,
                            height=max(3, height) * self.ROW,
                            highlightbackground=self._border, highlightcolor=self._border)
        self.sb = ttk.Scrollbar(self, orient="vertical", command=self._scroll,
                                style="List.Vertical.TScrollbar")
        self.sb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.cv.bind("<Configure>", lambda e: self._draw())
        self.cv.bind("<Button-1>", self._click)
        self.cv.bind("<Escape>", self._esc)          # Esc يقفل اللافته من غير أي تغيير
        self.cv.bind("<Motion>", self._hover)        # الخلية اللي تحت الماوس تبان
        self.cv.bind("<Leave>", self._leave)
        self.cv.bind("<B1-Motion>", self._motion)
        self.cv.bind("<ButtonRelease-1>", self._release)
        self.cv.bind("<Double-Button-1>", self._dbl)
        self.cv.bind("<MouseWheel>", self._wheel)
        self.cv.bind("<Button-4>", lambda e: self._scroll("scroll", -1, "units"))
        self.cv.bind("<Button-5>", lambda e: self._scroll("scroll", 1, "units"))
        try:
            if HAS_DND:
                for w in (self, self.cv):
                    w.drop_target_register(DND_FILES)
                super().dnd_bind("<<Drop>>", self._drop_event)
                self.cv.dnd_bind("<<Drop>>", self._drop_event)
        except Exception:
            pass

    # ---------- أوامر متوافقة مع الـ Listbox
    def bind(self, seq=None, func=None, add=None):
        if seq == "<<ListboxSelect>>":
            self._on_sel = func
            return None
        if seq == "<Double-Button-1>":
            self._on_dbl = func
            return None
        if seq == "<<Drop>>":
            self._on_drop_cb = func
            return None
        return super().bind(seq, func, add)

    def dnd_bind(self, seq=None, func=None, add=None):
        if seq == "<<Drop>>":
            self._on_drop_cb = func
        return None

    def _drop_event(self, e):
        if self._on_drop_cb:
            try:
                return self._on_drop_cb(e)
            except Exception:
                pass
        return None

    def cget(self, key):
        if key == "font":
            return self._font
        return super().cget(key)

    def config(self, **kw):
        for src, dst in (("bg", "_bg"), ("background", "_bg"), ("fg", "_fg"), ("foreground", "_fg"),
                         ("selectbackground", "_selbg"), ("selectforeground", "_selfg"),
                         ("highlightbackground", "_border"), ("highlightcolor", "_border")):
            if src in kw:
                setattr(self, dst, kw.pop(src))
        for junk in ("borderwidth", "highlightthickness", "relief", "font"):
            kw.pop(junk, None)
        try:
            self.cv.configure(bg=self._bg, highlightbackground=self._border, highlightcolor=self._border)
            super().configure(bg=self._bg)
        except Exception:
            pass
        if kw:
            try:
                super().configure(**kw)
            except Exception:
                pass
        self._draw()

    configure = config

    def _pad_state(self):
        """طول قوايم الصف (نسخ / نوع / علامة / مفتاح) = عدد الصفوف بالظبط،
        عشان رقم ملف ما يترسمش على صف ملف تاني لما القايمة تتغيّر."""
        n = len(self._rows)
        for attr, empty in (("_copies", 1), ("_kinds", ""), ("_done", False), ("_keys", None)):
            try:
                lst = list(getattr(self, attr, None) or [])
            except Exception:
                lst = []
            if len(lst) > n:
                del lst[n:]
            while len(lst) < n:
                lst.append(empty)
            setattr(self, attr, lst)

    @staticmethod
    def _as_copies(v):
        try:
            return max(1, min(999, int(v)))
        except Exception:
            return 1

    def set_rows(self, rows):
        self.close_kind_menu(redraw=False)
        self._rows = [(str(a), str(b)) for a, b in rows]
        self._sel = set(i for i in self._sel if i < len(self._rows))
        self._pad_state()
        self._clamp()
        self._draw()

    def set_state(self, rows, kinds=None, done=None, copies=None, keys=None):
        """القايمة كلها مرة واحدة: الاسم والنوع والعلامة والنسخ والمفتاح.
        كل حاجة بتتبدّل مع بعض، فمستحيل صف يترسم ببيانات صف تاني."""
        self._rows = [(str(a), str(b)) for a, b in rows]
        if kinds is not None:
            self._kinds = [str(v or "") for v in kinds]
        if done is not None:
            self._done = [bool(v) for v in done]
        if copies is not None:
            self._copies = [self._as_copies(v) for v in copies]
        if keys is not None:
            self._keys = [None if v is None else str(v) for v in keys]
        self.close_kind_menu(redraw=False)      # القايمة اتبنت من أول وجديد
        self._pad_state()
        self._sel = set(i for i in self._sel if i < len(self._rows))
        self._clamp()
        self._draw()

    def set_kinds(self, values):
        """نوع كل صف: doc (T أزرق) أو slides (S برتقالي) أو booklet (B بنفسجي) أو فاضي (؟ رمادي)."""
        self.close_kind_menu(redraw=False)
        self._kinds = [str(v or "") for v in values]
        self._draw()

    def set_done(self, values):
        """الملفات اللي اتطبعوا: صف باهت + علامة ✔ (الدوس على العلامة يرجّعه)."""
        self.close_kind_menu(redraw=False)
        self._done = [bool(v) for v in values]
        self._draw()

    def set_copies(self, values):
        """عدد النسخ لكل صف، بيترسم جنب عدد الصفحات."""
        self._copies = [self._as_copies(v) for v in values]
        self._pad_state()
        self._draw()

    def copies(self):
        return list(self._copies)

    def _edit_copy(self, i, box):
        x1, x2, y0, y1 = box
        # المفتاح (مسار الملف) بيتاخد دلوقتي، وقت الفتح: لو القايمة اترتّبت تاني
        # والرقم لسه بيتكتب، الرقم بيروح للملف نفسه مش للي بقى في نفس الصف.
        key = None
        try:
            key = self._keys[i] if 0 <= i < len(self._keys) else None
        except Exception:
            key = None
        try:
            e = tk.Entry(self.cv, justify="center", relief="solid", bd=1,
                         font=(getattr(self, "_bfont", None) or self._font),
                         bg="#ffffff", fg="#1b3f77")
        except Exception:
            return
        orig = self._copies[i] if i < len(self._copies) else 1
        e.insert(0, str(orig))
        try:
            e.select_range(0, "end")
        except Exception:
            pass
        _mid = (int(y0) + int(y1)) // 2                # الكتابة فوق الخانة المدمجة بالظبط
        e.place(x=int(x1) + 1, y=_mid - 8, width=max(28, int(x2 - x1) - 2), height=17)
        try:
            e.focus_set()
        except Exception:
            pass
        done = {"v": False}

        def tell(v, save):
            if self._on_copy_change:
                try:
                    self._on_copy_change(key if key is not None else i, v, save)
                except TypeError:
                    try:
                        self._on_copy_change(key if key is not None else i, v)
                    except Exception:
                        pass
                except Exception:
                    pass

        def live(ev=None):
            # كل رقم بيتكتب على الملف على طول: لو النافذة اتقفلت بأي طريقة (Enter،
            # خروج بالماوس، تغيير النوع) الرقم مش بيضيع وبيتبع الملف.
            try:
                v = int(str(e.get()).strip() or 1)
            except Exception:
                return
            v = max(1, min(999, v))
            if i < len(self._copies):
                self._copies[i] = v
            tell(v, False)

        def commit(ev=None):
            if done["v"]:
                return
            done["v"] = True
            try:
                v = int(str(e.get()).strip() or 1)
            except Exception:
                v = 1
            v = max(1, min(999, v))
            if i < len(self._copies):
                self._copies[i] = v
            try:
                e.destroy()
            except Exception:
                pass
            self._draw()
            tell(v, True)

        def cancel(ev=None):
            # Escape: الرقم يرجع زي ما كان (الكتابة على الملف بتحصل مع كل حرف)
            if done["v"]:
                return
            done["v"] = True
            try:
                if i < len(self._copies):
                    self._copies[i] = orig
            except Exception:
                pass
            try:
                e.destroy()
            except Exception:
                pass
            self._draw()
            tell(orig, True)

        e.bind("<Return>", commit)
        e.bind("<KP_Enter>", commit)
        e.bind("<FocusOut>", commit)
        e.bind("<KeyRelease>", live)
        e.bind("<Escape>", cancel)

    def set_row(self, i, name, tail):
        if 0 <= i < len(self._rows):
            self._rows[i] = (str(name), str(tail))
            self._draw()

    def insert(self, index, value):
        self.close_kind_menu(redraw=False)
        if isinstance(value, (tuple, list)):
            name, tail = value[0], value[1]
        else:
            name, tail = self._split(str(value))
        row = (str(name), str(tail))
        if index == "end" or not isinstance(index, int) or index >= len(self._rows):
            self._rows.append(row)
        else:
            self._rows.insert(max(0, index), row)
        self._clamp()
        self._draw()

    def delete(self, first, last=None):
        self.close_kind_menu(redraw=False)
        if last is None:
            if isinstance(first, int) and 0 <= first < len(self._rows):
                del self._rows[first]
                self._sel = set((i - 1 if i > first else i) for i in self._sel if i != first)
        else:
            self._rows = []
            self._sel = set()
            self._fg_over = {}
        self._clamp()
        self._draw()

    def curselection(self):
        return tuple(sorted(i for i in self._sel if i < len(self._rows)))

    def selection_set(self, i):
        if isinstance(i, (list, tuple, set)):
            self._sel = set(int(x) for x in i)
        else:
            self._sel = {int(i)}
        self._draw()

    def selection_clear(self, *a):
        self._sel = set()
        self._draw()

    def itemconfig(self, i, **kw):
        if "foreground" in kw:
            self._fg_over[int(i)] = kw["foreground"]
            self._draw()

    def nearest(self, y):
        if not self._rows:
            return 0
        i = self._first + int(max(0, y - getattr(self, "HDR", 18)) // self.ROW)
        return max(0, min(i, len(self._rows) - 1))

    def size(self):
        return len(self._rows)

    def see(self, i):
        """يخلي الصف ده ظاهر (بينزّل القايمة لو هو تحت)."""
        i = int(i)
        vis = max(1, self._vis)
        if i < self._first:
            self._first = i
        elif i >= self._first + vis:
            self._first = i - vis + 1
        self._clamp()
        self._draw()

    # ---------- الرسم والحركة
    @staticmethod
    def _split(text):
        t = str(text).rstrip()
        for k in range(len(t) - 1, 0, -1):
            if t[k] == " " and t[k - 1] == " ":
                return t[:k].rstrip(), t[k:].strip()
        return t, ""

    def _clamp(self):
        mx = max(0, len(self._rows) - max(1, self._vis))
        self._first = max(0, min(self._first, mx))

    def _pick_name_font(self, base):
        """خط اسم الملف: أول عائلة موجودة من (Segoe UI / Tahoma / Arial) — كلها فيها حروف عربي —
        بنفس مقاس خط القايمة، عشان الاسم يترسم بحروف عربي مضمونة مش بخط النظام اللي ممكن يفوّتها."""
        try:
            sz = int(base.cget("size"))
        except Exception:
            sz = 9
        try:
            fams = set(tkfont.families(self))
        except Exception:
            fams = set()
        for fam in ("Segoe UI", "Tahoma", "Arial"):
            if fam in fams:
                try:
                    f = tkfont.Font(root=self, family=fam, size=sz)
                    self._namefont_family = fam
                    return f
                except Exception:
                    continue
        self._namefont_family = ""
        return base

    def _row_linespace(self):
        """أطول سطر بين خط القايمة وخط الاسم، عشان النص ما يتقصّش من فوق ولا تحت."""
        try:
            return max(self._font.metrics("linespace"),
                       getattr(self, "_namefont", self._font).metrics("linespace"))
        except Exception:
            return self._font.metrics("linespace")

    def _fit_name(self, name, room, font):
        """الاسم بالمساحة المتاحة بس، وينتهي بـ… بدل ما يترسم تحت عدد الصفحات وخانة النسخ."""
        try:
            if room <= 0:
                return ""
            if font.measure(name) <= room:
                return name
            ell = "\u2026"
            ew = font.measure(ell)
            lo, hi = 0, len(name)
            while lo < hi:                     # أطول جزء بيدخل في المساحة
                mid = (lo + hi + 1) // 2
                if font.measure(name[:mid]) + ew <= room:
                    lo = mid
                else:
                    hi = mid - 1
            if lo <= 0:
                return ell
            return name[:lo].rstrip() + ell
        except Exception:
            return name

    def _draw(self):
        cv = self.cv
        try:
            self.ROW = max(20, int(self._row_linespace()) + 8)
            cv.delete("all")
            self._copy_hits = {}
            self._kind_hits = {}
            self._done_hits = {}
            try:
                fk = (self._font.cget("family"), int(self._font.cget("size")))
                if getattr(self, "_bkey", None) != fk:
                    sz = fk[1]
                    self._bfont = tkfont.Font(root=self, family=fk[0],
                                              size=(sz - 2 if sz > 0 else sz + 2), weight="bold")
                    self._bkey = fk
            except Exception:
                self._bfont = self._font
            w = cv.winfo_width() or 200
            h = cv.winfo_height() or (self._vis * self.ROW)
            hdr = getattr(self, "HDR", 18)             # سطر العناوين فوق القايمة
            self._vis = max(1, int(max(1, h - hdr) // self.ROW))
            self._clamp()
            n = len(self._rows)
            ndig = len(str(max(1, n)))          # رقم الملف: الخانة بتوسع لو الرقم ٣ أرقام
            self._num_w = 24 if ndig <= 2 else (32 if ndig == 3 else 40)
            nw = self._num_w
            nx1, nx2 = self.PAD - 2, self.PAD - 2 + nw
            hf = getattr(self, "_bfont", None) or self._font
            hbg = getattr(self, "_hdrbg", "#f2f4f7")
            hfg = getattr(self, "_hdrfg", "#6b737d")
            # عمود الصفحات: عرضه بيتحسب مرة واحدة من أوسع نص، فالأرقام وخانة النسخ
            # ثابتة المكان في كل الصفوف وفي سطر العناوين، على أي عرض للقايمة
            tdig, tstat = 0, ""
            for (_nm, _tl) in self._rows:
                if not _tl:
                    continue
                if _tl.isdigit():
                    tdig = max(tdig, len(_tl))
                elif len(_tl) > len(tstat):
                    tstat = _tl
            try:
                twid = hf.measure("8" * tdig) if tdig else 0
                if tstat:
                    twid = max(twid, hf.measure(tstat))
                tailw = max(26, int(twid) + 2, hf.measure("PAGES") + 2)   # العمود بيسع عنوانه
            except Exception:
                tailw = max(26, 8 * max(tdig, len(tstat)) + 2)
            rx = w - self.PAD                          # آخر عمود الصفحات: زي ما كان
            cb2 = rx - tailw - 10                      # خانة النسخ: شمال عمود الصفحات
            cb1 = cb2 - self.COPW
            show_box = bool(self._copies) and cb1 > 140
            name0 = nx2 + 4 + 16 + 6                   # أول الاسم بعد خانة النوع
            self._hdr_cols = (hdr, nx1, nx2, cb1, cb2, rx, show_box, tailw, name0)
            # ---- سطر العناوين: بيتكتب مرة واحدة، وبيتحرك مع الصفوف زي أي صف
            cv.create_rectangle(0, 0, w, hdr, fill=hbg, outline="")
            cv.create_text((nx1 + nx2) / 2.0, hdr // 2, text="#", font=hf, fill=hfg)
            cv.create_text(name0, hdr // 2, text="FILE", anchor="w", font=hf, fill=hfg)
            cv.create_text(rx, hdr // 2, text="PAGES", anchor="e", font=hf, fill=hfg)
            if show_box:      # آخر الخانة: ما يتلاقاش مع PAGES على أي عرض
                cv.create_text(cb2, hdr // 2, text="COPIES", anchor="e", font=hf, fill=hfg)
            cv.create_line(0, hdr, w, hdr, fill=self._border)
            for k in range(self._vis):
                i = self._first + k
                if i >= n:
                    break
                y0, y1 = hdr + k * self.ROW, hdr + (k + 1) * self.ROW
                if i in self._sel:
                    cv.create_rectangle(0, y0, w, y1, fill=self._selbg, outline="")
                name, tail = self._rows[i]
                done = bool(self._done[i]) if i < len(self._done) else False
                fg = "#b6bcc4" if done else (self._selfg if i in self._sel else self._fg_over.get(i, self._fg))
                mid = (y0 + y1) // 2
                # رقم الملف: مكانه في القايمة زي ما هو شايفها — ١..ن من غير فجوات
                nw = getattr(self, "_num_w", 24)
                nx1, nx2 = self.PAD - 2, self.PAD - 2 + nw
                cv.create_rectangle(nx1, mid - 8, nx2, mid + 8, fill=self._bg, outline=self._border)
                cv.create_text((nx1 + nx2) / 2.0, mid, text=str(i + 1),
                               font=getattr(self, "_bfont", self._font), fill=fg)
                name_x = nx2 + 4                 # خلية النوع بعد الرقم بـ ٤ بكسل
                kind = self._kinds[i] if i < len(self._kinds) else ""
                if kind:
                    col = KIND_COLORS.get(kind, "#9aa3ad")   # نفس ألوان لافته النوع
                    ch = KIND_LETTERS.get(kind, "?")
                    bx1, bx2 = name_x, name_x + 16
                    cv.create_rectangle(bx1, mid - 8, bx2, mid + 8, fill=col, outline=col)
                    cv.create_text((bx1 + bx2) / 2.0, mid, text=ch,
                                   font=getattr(self, "_bfont", self._font), fill="#ffffff")
                    self._kind_hits[i] = (bx1, bx2, y0, y1, mid)   # + وسط الخلية للافته
                    name_x = bx2 + 6
                if done:      # اتعمل: علامة ✔ والدوس عليها يرجّعه
                    dx1, dx2 = name_x - 2, name_x + 14
                    cv.create_rectangle(dx1, mid - 8, dx2, mid + 8, fill="#2f9e5f", outline="#2f9e5f")
                    cv.create_text((dx1 + dx2) / 2.0, mid, text="\u2714",
                                   font=getattr(self, "_bfont", self._font), fill="#ffffff")
                    self._done_hits[i] = (dx1, dx2, y0, y1)
                    name_x = dx2 + 6
                nf = getattr(self, "_namefont", self._font)     # خط فيه عربي: الاسم والعدّاد
                right = rx - tailw - 12                   # الاسم ما يعديش عمود الصفحات
                box = None
                if show_box and i < len(self._copies):
                    box = (cb1, cb2)                      # نفس الخانة في كل صف
                    right = min(right, cb1 - 10)          # ولا خانة النسخ
                cv.create_text(name_x, mid, text=self._fit_name(name, right - name_x, nf),
                               anchor="w", font=nf, fill=fg)
                if tail:                                  # رقم الصفحات بس، محاذي لعموده
                    cv.create_text(rx, mid, text=tail, anchor="e", font=nf, fill=fg)
                if box:
                    x1, x2 = box
                    cv.create_rectangle(x1, mid - 8, x2, mid + 8,
                                        fill="#ffffff", outline="#9db8dd")
                    cv.create_text((x1 + x2) / 2.0, mid, text=str(self._copies[i]),
                                   font=hf, fill="#1b3f77")
                    self._copy_hits[i] = (x1, x2, y0, y1)
                cv.create_line(0, y1, w, y1, fill=self._border)
            self._draw_kind_menu(cv, w, h)   # لافته النوع فوق الصف، جوّه نفس الكانفس
            if self._drag_to is not None and 0 <= self._drag_to < n and self._drag_i is not None:
                k = self._drag_to - self._first
                edge = 1 if self._drag_to > self._drag_i else 0
                ly = max(1, min(h - 1, hdr + (k + edge) * self.ROW))
                cv.create_line(0, ly, w, ly, fill="#2a6fb0", width=3)
            total = max(1, n)
            self.sb.set(self._first / float(total), min(1.0, (self._first + self._vis) / float(total)))
        except Exception:
            pass

    def _scroll(self, *args):
        self.close_kind_menu(redraw=False)      # السكرول بيقفل اللافته
        if not args:
            return
        if args[0] == "moveto":
            self._first = int(round(float(args[1]) * max(1, len(self._rows))))
        elif args[0] == "scroll":
            step = int(args[1])
            if len(args) > 2 and args[2] == "pages":
                step *= max(1, self._vis)
            self._first += step
        self._clamp()
        self._draw()

    def _wheel(self, e):
        self.close_kind_menu(redraw=False)      # عجلة الماوس بتقفل اللافته
        d = getattr(e, "delta", 0) or 0
        if d:
            self._first -= int(d / 120)
        self._clamp()
        self._draw()
        return "break"

    def _motion(self, e):
        if self._drag_i is None or self._on_move is None or len(self._rows) < 2:
            return
        if abs(e.y - self._drag_y) < 8:
            return
        to = self.nearest(e.y)
        if to != self._drag_to:
            self._drag_to = to
            try:
                self.cv.config(cursor="fleur")
            except Exception:
                pass
            self._draw()
        return "break"

    def _release(self, e):
        src, dst = self._drag_i, self._drag_to
        if src is not None:                     # سحب حقيقي: اللافته تقفل (الدوسة اللي فتحتها مش سحب)
            self.close_kind_menu(redraw=False)
        self._drag_i = self._drag_to = None
        try:
            self.cv.config(cursor="")
        except Exception:
            pass
        self._draw()
        if src is not None and getattr(self, "_drop_check", None) and getattr(self, "_on_drag_out", None):
            try:                          # اترمى على خانة Pages؟
                xr = self.cv.winfo_rootx() + e.x
                yr = self.cv.winfo_rooty() + e.y
                if self._drop_check(xr, yr):
                    self._on_drag_out(src)
                    return
            except Exception:
                pass
        if src is None or dst is None or src == dst or self._on_move is None:
            return
        try:
            self._on_move(src, dst)
        except Exception:
            pass

    def _click(self, e):
        try:
            self.cv.focus_set()
        except Exception:
            pass
        if self._menu is not None:      # اللافته مفتوحة: يا اختيار يا قفل، ومفيش أي حاجة تانية
            mi, mcur = self._menu, self._menu_cur
            hit = self._cell_at(e.x, e.y)     # نفس الخلايا اللي اترسمت، بنفس الأرقام
            self.close_kind_menu()
            self._drag_i = None
            if hit and self._on_kind_pick:
                try:
                    self._on_kind_pick(mi, hit, mcur)
                except Exception:
                    pass
            return "break"
        self._drag_i = self.nearest(e.y)
        self._drag_y = e.y
        self._drag_to = None
        i = self._drag_i
        dbox = self._done_hits.get(i)
        if dbox and dbox[0] - 2 <= e.x <= dbox[1] + 2:
            if self._on_done:
                try:
                    self._on_done(i)
                except Exception:
                    pass
            self._drag_i = None
            return "break"
        kbox = self._kind_hits.get(i)
        if kbox and kbox[0] - 2 <= e.x <= kbox[1] + 2:
            # دوسة على حرف النوع: اللافته تترسم جوّه القايمة على يمينه.
            # مش بنغيّر النوع هنا، ومش بنلمس الاختيار ولا السكرول.
            if self._on_kind:
                try:
                    self._on_kind(i)
                except Exception:
                    pass
            self._drag_i = None
            return "break"
        box = self._copy_hits.get(i)
        if box and box[0] <= e.x <= box[1]:
            self._edit_copy(i, box)
            self._drag_i = None          # دوسة على خانة النسخ مش سحب للملف
            return "break"
        if 0 <= i < len(self._rows):
            # Ctrl + دوسة: يضيف الملف للاختيار أو يشيله. من غير Ctrl: الملف لوحده.
            try:
                ctrl = bool(int(getattr(e, "state", 0) or 0) & 0x0004)
            except Exception:
                ctrl = False
            self._sel = toggle_pick(self._sel, i, ctrl)
            self._draw()
            if self._on_sel:
                try:
                    self._on_sel(None)
                except Exception:
                    pass

    def _dbl(self, e):
        self.close_kind_menu(redraw=False)
        if self._on_dbl:
            try:
                self._on_dbl(e)
            except Exception:
                pass

    def _menu_mid(self, i):
        """وسط الصف i على الكانفس، ولا None لو الصف مش ظاهر."""
        k = i - self._first
        if not (0 <= k < self._vis):
            return None
        return getattr(self, "HDR", 18) + k * self.ROW + self.ROW // 2

    def open_kind_menu(self, i):
        """تفتح لافته النوع على الصف i جوّه القايمة نفسها. ترجع True لو بانت على الشاشة."""
        if not (0 <= i < len(self._rows)):
            return False
        self._menu = i
        self._menu_cur = (self._kinds[i] if i < len(self._kinds) else "") or "doc"
        self._menu_cells = {}
        self._menu_box = None
        self._menu_hover = None
        self._draw()
        return bool(self._menu_cells)

    def close_kind_menu(self, redraw=True):
        """تقفل لافته النوع. مفيش أي تغيير في النوع ولا في القايمة."""
        if self._menu is None and not self._menu_cells:
            return
        self._menu = None
        self._menu_cells = {}
        self._menu_ids = {}
        self._menu_box = None
        self._menu_hover = None
        if redraw:
            self._draw()

    def _esc(self, e):
        if self._menu is None:
            return None
        self.close_kind_menu()
        return "break"

    def _draw_kind_menu(self, cv, w, h=None):
        """T فوق، S في النص، B تحت: خلايا ٢٤ سودا، واللي تحت الماوس بلونه، على نفس الكانفس."""
        self._menu_cells = {}
        self._menu_ids = {}
        self._menu_box = None
        if self._menu is None:
            return
        mid = self._menu_mid(self._menu)
        if mid is None:                     # الصف خرج من الشوف: مفيش لافته
            self._menu = None
            return
        (cell, gap, pad) = (KIND_MENU_CELL, 4, 4)
        bw = pad * 2 + cell                 # 32
        bh = pad * 2 + cell * 3 + gap * 2   # 88
        _kb = (self._kind_hits or {}).get(self._menu)
        x0 = (_kb[1] + 4) if _kb else (self.PAD + 18)     # لازقة في الحرف: ٤ بكسل بعده
        if x0 + bw > w - 4:                 # قايمة ضيقة: تفضل جوّه الشاشة
            x0 = max(2, w - 4 - bw)
        top = mid - bh // 2                 # في نص سطر الحرف
        if h:
            top = max(2, min(top, h - bh - 2))   # وما تطلعش فوق ولا تحت الكانفس
        else:
            top = max(2, top)
        cv.create_rectangle(x0, top, x0 + bw, top + bh, fill="#f6f7f9", outline="#9aa3ad")
        for (n, kind) in enumerate(KIND_ORDER):
            cx = x0 + pad
            cy = top + pad + n * (cell + gap)
            col = KIND_COLORS.get(kind, "#9aa3ad")
            fill = col if kind == self._menu_hover else "#1a1a1a"   # أسود، وبلونه تحت الماوس
            self._menu_ids[kind] = cv.create_rectangle(cx, cy, cx + cell, cy + cell,
                                                       fill=fill, outline=fill)
            if kind == self._menu_cur:      # النوع الحالي: إطار أبيض رفيع جوّه الخلية، باين على الأسود وعلى اللون
                cv.create_rectangle(cx + 1, cy + 1, cx + cell - 1, cy + cell - 1,
                                    outline="#ffffff", width=1)
            cv.create_text(cx + cell / 2.0, cy + cell / 2.0,
                           text=KIND_LETTERS.get(kind, "?"),
                           font=getattr(self, "_bfont", self._font), fill="#ffffff")
            self._menu_cells[kind] = (cx, cy, cx + cell, cy + cell)
        self._menu_box = (x0, top, x0 + bw, top + bh)

    def _cell_at(self, x, y):
        """الخلية اللي النقطة دي جوّاها (ولا None)."""
        for (kind, b) in (self._menu_cells or {}).items():
            if b[0] <= x <= b[2] and b[1] <= y <= b[3]:
                return kind
        return None

    def _menu_recolour(self, old, new):
        """الخلية اللي تحت الماوس بس بتتلوّن: مش بنعيد رسم القايمة كلها على كل حركة."""
        ids = getattr(self, "_menu_ids", None) or {}
        for kind in (old, new):
            rid = ids.get(kind)
            if rid is None:
                continue
            col = KIND_COLORS.get(kind, "#9aa3ad")
            fill = col if kind == new else "#1a1a1a"
            try:
                self.cv.itemconfig(rid, fill=fill, outline=fill)
            except Exception:
                return False        # الرسم اتغير تحت إيدينا: نرجع للرسم الكامل
        return True

    def _hover(self, e):
        """الماوس بيتحرك واللافته مفتوحة: الخلية اللي تحته تبان أوضح."""
        if self._menu is None:
            return None
        hit = self._cell_at(e.x, e.y)
        if hit != self._menu_hover:
            old = self._menu_hover
            self._menu_hover = hit
            if not self._menu_recolour(old, hit):
                self._draw()
        return None

    def _leave(self, e):
        """الماوس خرج من القايمة: مفيش خلية معلّمة."""
        if self._menu is not None and self._menu_hover is not None:
            old = self._menu_hover
            self._menu_hover = None
            if not self._menu_recolour(old, None):
                self._draw()

# ====================================================================
#  مقاطع تنبيه الورق (WAV مضمّنة جوه الملف نفسه: zlib + base64)
#  intro = «المكنة»   outro = «عايزة ورق. يلا انجز. الطالب عايز يروح.»
# ====================================================================
ALERT_WAV_B64 = {
    "intro": (
        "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"
        "7v9WJD96ZXSV3MfyO5ReiNLUl4sizXc6tHr/s/HAGq+3nwQnme812moT7ZkfujOIb5YgiKCU5/cxbdllvBR2siR44uXo5yOv"
        "Juymlg2umpXNNUtPKHwo+3dhQU5f4SIvz+gvkw1WFUZyem8Z+5pesr9i3+rxu/Muq3vWPdpPDSjjw9oXdC8I1FTNGWsXzKcO"
        "TpfO/DR8vV/c7Fq/p+Gnmt7aLTWPitZWJhU6594vUs2+lX05Qz7996R16da5WzP7qpMz3k2Ieaz9d2C67WvTFo9JH/ri/F7x"
        "WkGo8iPDTUYn3O+ubVmVuvaTZQVulAPXZbtrQ/jmUG+PSnMv0V/KPmofcB6wBZxfGUXSCcmB6Y6pgnHjwcihLePmM27zY3Ml"
        "kj2zP02vlfmpGOiKdFfo7dfMEAUbfWs+YXXL6Ve7BzZv2162lJpvML1naKDtoX1D21IgUxtSCJD8IHl/0mv654mywbvtZvV7"
        "mr6sP9XsVLOn9NfCc3mHi+PKXhYcKVBM+ih204t16S+Lttc3ZjrFxd5PuWb+/IuKz98cGtw1HtGbrznBErKn9F6oOtt9FEat"
        "XPfej6tLvIrtf7SmbQ+9lbHsYvAe19/5P/LeU36omsmv55QzFRgJsui5PPrwZFi/yZD3wA7ZCWVv5luKKyTjk2mSIFau9rC5"
        "wGqfQbvBhEGWaZh5u+MdpzH3b1zyLMssVhm7GjRoOIvvigu4NzmrqX2zX0xwx/4a+3DAZSCoSa+ts355zfrqi/lNZbH5eiW8"
        "4oQCi1duCbaJ4pin8T7ZG/M+zj2UuSL+wvX2e8n/5Fa83dbZ7T0bNyVVXKkqEcRz35jbu1n4dW9P3RCw7nzwkMNjO0W3Tct9"
        "Ii9EvOU4pOWgRCtFq/3GmeHuUjw4Nzw7MZM1dXZc3P9jty+43a5yQwpMma8kZHqr5IhqtM5zowjry+Z5ei9Ne00c7Ms8mB67"
        "3GIclBzvWG2wijNZr52qtU8rinuUO610T3pPYjPxZkx1cM/gzx2ZjU5Njq8zX6tXGBY8zn3+Mjb/7xJu/tHUhMSx6HMpL19w"
        "C34tnswVJt+5/ujWsz9dywuqFLvi54P7yjijysrKugI7QbzV/qDXqyQbGjcU+e90fmw7bNYZdi/s30CW87De+6wdaj8pm7Ks"
        "BYHKexghCuqyv+c756oGUoYmR29I3BS3KT9XOClznXWUFFIXxB1GRdZF5t8abDLsMgmx1LPTch1wft+528XcapN9taG+/qc6"
        "nZrzmn8LhnkTlOdCyKTJ5K5RneHsTlZr1xvLhmsVhhUG+b/n/pD1TYFf7pW8fZnno1akfv60JvFx7su8d0oFeVuu69/OufpX"
        "3MirHztDW/KlZ6d2y69ScVCo4HEMai3Ohm1dceLtqFV5XhqWMpv19u/6vLvK3NPC5YDOPVa72lX1cPagtgVLT/GwUipdtWAh"
        "uzwaNVoz+ZFETcFGuUo+mvFcup9+xC5T9zJYbdlrvM3svpm52TqrDxwv2Sq6PnHg2bIdWZZD5oOGRjrHtE5p9wqv8DYrZsqO"
        "zRlOXx+PGA7vf7uL15bT8KD6fvV7LxvzRFkf5z4q0Mgpyz4W45yg8OyDZ/O5pzM3FVXmbL47f93sRtPtpxkR7f82XJwcGVtJ"
        "bVU4pCxTLdc4Zr/ap3D1qbdSVn/ln2H3rU2ezfdef0bMh7h7f2/5s/pddjrfldutvp/fxi5kTyp6Ul9JPxnfM5o7yZD8KrdP"
        "8bJcgty/0vWS1QpxKroGR01VLO4bBhl/qd9udtjqho2D3UGneDtbB3XbK0YHjN/SztN8ommuLi9czxlQ0pmbnjQfy+9XGr7V"
        "VtZ+t+aj+g9LO0tL8/IydmRapflnvUibSd0SZxMbHEvHtGbO536dP53rcLf8ztd/X0mcLGF0K45fmy2eNVZ6m7Fb/EQcap3i"
        "stYvckVy2N4VC56/uinYbnX+3OumX3VgqQPX8ppws6CEoyNq1YziFwq+U5xQ0JD2z/02nTl9RWI4X6f4i3wzM4/RI2XIq8sb"
        "iVk6Hpb7jYtNo4w+0ZWZZht32AnsFR0ktu9bCc1nDQ7oGWuJNefUN4kzuTmqTPmh6cuTOeB4TbWpdHKad74xr3YqXlNgk5KW"
        "3Z60Iftp9rbM4+nimNWpjk+UMy2zPbMGi8+nfH/f5pHgb+e0L6snB78fmpMlj8fTWcr32H/qd1p6e673MVqp5Du88hu3dPdb"
        "9mqO33ucDFb2rfLIs2nR2MQfFlrwv9VN1asSbON4yDOl5+byZ3+c/XThrDSIfktuWu49xnKFRqlUMVQ1nv+VYZ3pB8a/GB/V"
        "E2vtNu4y/8ay2NHOSmR52KRI74Jeq66nDkN9Rv077l7Bu6zjcnELP0wqjHw29Efvzc7Szi3N52t1a/m5rQV5OYU5D/JPZIyn"
        "hyY1pXskSlM+S61MTszenLI/Ovy+422HR2/nH6vd2d00KhnLnNSk3akQ3oB+jBXPTd57lTft/ZengQPfucg21oHv9oN7kYvM"
        "+baJo0Yy/yTnL2GodoRmtfgAx1XugvQ76cBMvOw3BlvuNvM6c1SpVPGG0rS8SIXP6VffaXLabLXZcYNluuf19EyGLWn7DS4n"
        "bX601zF2NbtptNvgDz0l7ftaCeJQjUi1HczhuSNj3IGB7sKeiO67HfaNJ8q/y/00/UW6Z3pL9pE0t7SWBMOEtbH34+wSTj5X"
        "TDCNPfF88zPxo4dPPTKe5rEaO7utJ5ukHXI3pJNK4xyRfrSljcNOZw/nKWcf6312EZYPrZ/bbHPY6rDPecz6kPkhPU9xL1dP"
        "dExwUCdMc7voDOszhQHpF7I66oyiGmuabarG5gawz7KWs2vZ8/wn2gNGlPW89bfm+uafGCmabDD913rO7iuXHrvz1nEmZroZ"
        "Wn8L83i9AnlhEz9ebZnit5IfR8s7V3XId/zesbzLvU38xrriUuGKTMcsg8z3cqPybublZm/IEabOpTx48TAxIemthLikc3Ef"
        "p59J1yx2rox4HdZqNfR4MoEylunJKTLX8I9o2uuF6Z/VW2FYpd2nK9L/0+hf4wKTVsN6oySTrRZMi2qzSj1jnYeabTrD+kcN"
        "JXpGGv38bZxiLlv8nUayRrhoXCTjp4kWxLpaQi0NrUxNdZ09+qqmyeYnzHKM/qOnpddm9MR0h5mV6RH9aZ1ZcaE4m58qOM55"
        "xilV/VypkrFn7s1E/aBT97Ku6XZ2+6GmgLptlTuL/QqiX7a93JabnjOZdT3HOF0z0yCl4YVqTHrUhoe/PG1P2JuVXfiocKT0"
        "UeXJRm7Hoz73ke9nv6EalPhsD1G8ulT7vuastkSnx9DE3NL2pN33tl62y628rIusLGzUbLwsq83fmG43W2WSbBSi+66mr0aU"
        "6BPxK/FyDSPxGwGXZ8AZV/PgfiH4UOAk3qCup3VEu1VXxyBEz8rgG0Om8R6TION/jC4aORps1/2PloZGvHqPSMb7jmvAeqxs"
        "r9Aoc5Gcn/IaDRu+OJjYI+wab7Vr0KvdUVlW8lHxOwUvXl7L2fjSLCsjk5UWmiJNck08GvNt9OVoToJ6+u28huL4oorKgdfJ"
        "rRc6PXs/AL/jGC1RnGUqqj3jvys6JEwWD2l9ZahuqWerbW/geMZxo0Oe426HHqdlLoYuvzp/5fy7U5SDs42xeavx14YPDbcY"
        "axmFGnjpaWo3axirHxTdF5mor9TYo6mk+ZfGIc0o9SH1O+qBIk2hueioWE+ULbjO53Hj2SasZ8qHmX8wqxVPyksYn9KP53Nm"
        "5se3jHQPqPff7jJov9a8qyHu9buVF0pHivVensp6nVmQtZB5IysszSC1L6kwoTw661Fm1JfPh1KYuTFF80U/lh6r923e3ZLU"
        "rta3e/JfeqsKl9WmZirapuWss1vXxfCe+b8OEvePvJ28+70qvOq9tno/8brktder16vZ8wePSpe3HXjWuubaprnG+40u6fvo"
        "famjoblVNMCv4Frw93FTuSzuWa4630PwmP8Pv5w3ytXg7ueJ+V/ypfz9vPW83bwRjiIrjXVYtYS5TXFS3kz+FypFxpHcHU8a"
        "Thz4redNm2pLSyPndX7lx6Vj+bLMxPSPkt4k/pN6Ov1W4q64G8nVsXefH3l0/97Vh3dj9bJ5RWeKa159XRva8mv7Z92qw48m"
        "Ahkn2Rf55uJPdBRMcgxq9F6auFiXOgR7afpb+nkHHAy45e3n7eel4/Otd6H7F27a7sruL5wKrPQN/9BXM/hVV0M3RoenXaTJ"
        "EV3iH+KocSI4f3AOc+f5n4p3iO+Il4u2iL4SSniRvNP8g0It4YKggevPGWU7qKxR7lXUVhiXu03/S/1Gfz8XMmUzerqvolvc"
        "ta1ZpyH6tWLVsXLVwtYcl/TVSbbxHybcSl6bGJ1EJ/YlHow1in0Q9d49wRPjF5k50YUTFe3ViQ0R3a696oNxY1ulKioy3n/U"
        "2frqZifN5SxjzfUtaNtPnO94Vwb2BN0ILg684DPi4++j5Knp9sTF3bnG5X3nFbbfmZvo+2lraErFt4W7xe+LuvjreKVsHitZ"
        "dZWKu+pq1kl2C1dFoCFQF/oJj/Bzud/zannhgs+FlYL9gqs8EbdC7aXqYWU5pQT5TDkzRiYtmTsxtWuks/9al02raQOjdlWV"
        "Zfnd4icvH2V/lf5xwr/PX8T4J6xJ2PU84rlJzGAMK9rzYcod5qPqtNb83aW3q8rf2HRPDjWMNU9I5hYUfuO5aK7RW2+xx3bK"
        "Tt7umW25w7jLTS+jgP+EHooYiPgq7LNABX9l33c8El11Xb53Xu9c5LDN6kejYe0gzRKRAn+QK+X+zLvDs+e0q95QeaOyRtWM"
        "pcXu4CbxlUS7YYU2iVVF1wRfCKb5C/w/hOFCJ0E37zdOguoaleWKxXJnqL6FL6T3Z16Pfz28sndnm6hBoya2fF/JP4VOedFZ"
        "oalnkjXjHkSfebr+2QfPq5+5Ra+J0nnuHF0TFfaE9SQj8UDB6UrVus0tL7pCRk9PN84JGJuU5YVcXSPDB+bO9hudLjq7Oc86"
        "XXW75+3qrxs6FpYb9kfY18H7/aU+OZ6U227nOfs1drttV1jYG5ZqbRdZCgK4SuwtbD82V82LPa68V9lFZUhlj+om1lk1a/5F"
        "YZaoXvSzKEu0TLRNKBSaijTFy8SKIi3hKd4vnM9YecomSmL5CLkVMnlp8eTREdWBNZ0rmyvr71X3lR0rWV6wOjs9/beUN4mu"
        "z96KOhT9T8zVmM+i/KKaHvU/8Xs6HX3ksSQ6KudK6boa6ZsdLWNdX0zwZ55K1jN47CzNDIMKwz8s1Oyv2K13YjuVO//HmxP4"
        "dchUeGDk/cjPw7QCr/tZ+d7wLPH42u2A41eO5nbAhA3ua25UVxG/4a/hyfEfcWWcdZx0ld9VSlUyWDqcLrUKrpHwb5Gi2EbI"
        "FZgLlQVagtvCyyKBqFg4zzugdo59SeU482eFp/Rz2el5/ZmWceaQSs+R9luNktfhVYMl14qK8p5lSVN0XzxKaHo+9az5qWb0"
        "yphVMd8+bnu493HX44sxn8Y4xG1ONyjJrk1tDmo/1T44NjDHlPUorVb7U9xrWGvWb5FlzXI46JLvmue+w+d24FehX4c7R0rC"
        "bcK+C+r0l/kmeHh57HG978C2S7H80+g9HYZGseAvHo+zUs2XrciaYdEq3zG/YX7B3KHyqZoz9w1XJDggtBaniN4VTglPi2zE"
        "TI1ngN9h6haiSoEt35fTqPKx0nUFZ3kmLTd3ZvLG0HTPu+17Gm/Vfl5hVVJZsD43OuNgynjCXOztZwZRDU/OPP72uXHM9qe/"
        "PZTcr3yqG3MpLjOhIuNssVtdVeeOzuxu9THmnC8jUmVQLUB9tbG39SPbKrsZB1s3rnuJR4Dv0cD8MOdlPy87H/E8LCewzO+6"
        "d45ngfsh54MO79sJrY4YC/Ra1IcEJnwe52e1SvZOljK7g3VMpZ2ZpjyskqHWwRXwTgk+FE+oC9SPiHtFNSIH9UD19zQ7NNM0"
        "fhdRgvW8n9Rusz5jSuXEVMT8ytmtE9sG/Trjmifq368uKh8u6s6TZcWlLSSJ4v+K+TF6Z/S3T7Y/Xha9I/bh818fxzzkPHkR"
        "XZx4IrUTuPTu2l0dz3qK+/YN58yuYoiUt/Dc1N8z+tuqzM7V7pnjL85+boGetd4nAmdDKyM+ifwu4uOQPQHv+F7yMvcIdLvh"
        "rO3kZ+drudx4rc4esa1AwO1Qk1O7wNrGimQ1qRYqqzMDlXKYFarmHGveEcGUkKX+mbhPoCdM4l8QHBROiR6pz4vFogzeObU7"
        "YHM65TspNdmnkg+mD479PiDo7m5OqrtcFViWWuSQP5ITk2GVNpRkmKAf917M+mdCkDT7uNyE3NiIKMvnZfGjqTHZ3xduLMtr"
        "YPbaDf40Ej4plF5U0GdX83dqRRvvsEqwd7G/45Dr9IHrhLu/V5dfVNDR0OTQ9SErAox8wjxOunztFOvYY1dp/avFeuM0HWX1"
        "E9xy1i8qfOWHynXMbiUDpSbFGMVIhdXyHyiEKb/LTuJ8x+MJUoSvhO2CcX4i/1fBUdEq9V71HerPRCoCLd5htrtKktJOhZWM"
        "8/N/zu6YLBjZ2HepI6K5re5W9bJym1e/F4hflmRFp33xwjP5WqI4cTp2JM4+SZaclZQRNxj3e4JNujjvvVcLVUGNK3schk6N"
        "eU9+NfeT/GesrwV3NI8YvmMpsCu2y7Db7bDP6bBrj/u7Pk3+G4LdgtUCK329vO66r3MJdJ5w2GHfapNg+dDUWT9PM0fwCXeQ"
        "3c5uZHPYLuwW1W9VQ5TfVX5b2VElT82BNyr4WZQs3qbuJ7YSvRJ0CH8X/iFsEy0I3UQH+KmcYNYq5SwFc7nX9C3pydmYyXdH"
        "Px+I6mK0rn9zteaLil2l/xYmv/wp+3DG92ni1IVk1cTO2KgYz/i4ZGlyVOKB2HOxkcmtGbfyD5U+qWltPNe5u+/skObkuTkj"
        "+c9VIrgJ6h/oXzHNN8+0qLYItj5pt9lR1e0Tz00++331fTS8NDwOugY6r3HydGDZX7cdtBw222HUq7NTI0bgwg3jHFD7RG07"
        "57LaIbYxa4XKBZV9LHPOPv5yobLITP07jQManhor1f8Ua6gPidPV/9BYp+4ipgXKvCNq9aqNTA2lSsBnmeTSlOH4vmG1Pr2O"
        "7qbDdWE1QRXXX31U8H3uxaxjGSXpP6Q2Jt+K2xTzU/zVJIvkRwlxMVGxT15YZB8vXFeRVuveGNv2uOvuwO2JQ9Jlcp0qndy1"
        "6nO6ckaUqYHZZvPfLQJtKh1H3G94/+tT513l+czjkfuk22du61yNnQsd9RzcbJ9Yeppu0f+P1j6xUPinYFDwvvCmYIxXxulQ"
        "i1VjcHV5hoIA4SnRMvU8jbOav2gMiz8UKgo+5+cLPhPpibeJfuKv5pxT1WIeUGDKzdH3Fp7ObZ8pnng53NFb3/6ikVX3T3Vk"
        "ZXHZv6+EBbO545nDaZ+k/JAcltifsCXRLXlfsnqSe0JG3KqEz14MZL1bNFKZWtfadK/tapdmv8fovun8hWCFjaqzvCCNJp0v"
        "9FcYaBvMG75romH5vl268zX3MM/dHtfdSlz8nB873Xfa6Jzo/KOzptO4/XKbVvN9xh/pf6izSXu59rT2TZ18nefaCZr94mTh"
        "JYGj4JRASRgjnBY2C/T5GtyDbBPVUqap0h3FLMXfFYMV31JIktOhqIUWScpM2NSeiWdjMyPLhxsGjPqqu1LbI1pSG996c69u"
        "/PU/r5VfG9Q+qTpUsaXsp5L54j+KtAsn8rXyR1665nnl3yxc94pZblf1Z+3h+s2Nvi2Z7ce6W/sbRmymSuYO0b/LH1AaU8ln"
        "R/KcRec0g/W+MfrV7JRVpS3L4Zrj9071TiHO0c6HXVpdI9z2umW5zjifdnS1z7ZZa21vpWPZYGFl4WWebTpp3GSoZjCke1jn"
        "gPZOrRJNPU1bjVdiI1Gw4BrvLKeOHcEaV3mm7M/8XfGS/AHGc9mA1EcSM+02yR2/OaI99Ev/8R525/etIU1mb2pqv63aUD72"
        "6kGhf96jHPOs99KPp1QnaSdGxbvEWySUJZ1PsU6/nXk3+8NcubztBW6vJOWnaz0ajdtbej4a+mn8t5n78xOMBeaY2knRlPYp"
        "owWLXLu3nMvdYj1ferf5PvC3CUoMaQ/7MiIvIjyCDnMLVQj2Daz2P+/3kS/b5xuvDzyKXS86mdnfsFawuGHym6Ga/kGdAU13"
        "9XvCE7xJdpOKA9NBUVmez/iSrly4JZ2ZPTRdO7EwOja0dsCsr6b7l86w9umWW00v3vzyWrdmtlKx4q0y9ZL5otcFy/I6cjSz"
        "l2V+lh6Q+t6L6aSbSfXJ9SlnMj7NScu7X9hdLCtxLJ+rMqmrbfLrVOz3Gj0wZTC3VSYvf5JZzDYWrNL4RE/b5FfLl3b/cea5"
        "d3laefv5fOgb43csYGOQTcjm0PdDB4LXBPEDxH4/++h6q3vpeH7p/rvrA2dDx3fsRNZPzbeZvGV4Qu89nTitbRrPRVmAXRWs"
        "48rXFHvltlHFCyekmyTMmVOTy8cihkf6n/Y87RS0K7TONt1qsK8fqt1W3VTxVZl5yeMim4INL01zZjMH0stTI178mRSacDxe"
        "L2F/UnLK+YykbMbLo/klBcnF35Y5V/9c/7Alsos94DsqN/Xt3DH6mkKbym2uoXiNzqxhj3m+7TGnQjddr099vvEzD1AN2hty"
        "JMw2YkfkpcjKiNPhm0MfBxsHPQ74xl/iO+fd4bnT/YGLlpOy/T/Wmy1CTOcNlfQHtd00t4iXCVy5NKtIeYMiU45Dr53fLXk+"
        "LT+5d8xvOKU/qOe9zgttRc3vNB6pN3v9b/VCxeGy8JL+IoeCd1/aZR/MEKTNvJhLupkgihfGcoGLMeO2J65KeZDxKjvl5bl8"
        "kyK5UmHl/GvD5sudp/s7Rs5PvpKo0J8rbFLt5d4T79exMyoxn7KVOoV5sHzy/UYDAoJSgs+F3gtfHzmxbOXymGW7IyPDzUJP"
        "B/8SaBRw1++0T7zXGo+Hrq1OEvszNpssS00lhs/03ta21tgr+pnvzWlQVWJuk1ek8uZfSpRnPp68PZY3HD+Q3FvdZdlxojW9"
        "ybrhWl1HzeGqhfLTpf6v7hdW5Y3mWGVZpMtSkpJ3J0bHW8d9F/N3zKO4k4nmqUMZCTn78z4q2FH0d0lF5c660Ba7Lv6Ay+iJ"
        "ye2SKNkBBU9VGfd9sYHOX4Zc81qbH50c3L29mX5eAb5BnwcHhJqG34qYjwxfdj3ydMTTsKMh24IqA9T9c3z/8P7Kk+de7Ozk"
        "uMXugvVVC6ZpgGG6bo/mfXGbwI3npjavwlLyl4uWaUtPzE5O/TwxPao7bDZg0rus62h7XotvU/ObjXU1NR9V9ZXvKDV/9Wuh"
        "c35c7qOsoIxjqaYv9JNOJ1yPc4z9ILYkrjSxI8UzUzP3eL53YWJxRek7VdV1G1q+7rIcODe6Y1Jjrk82rFCuasf7W1ylXWOw"
        "2+xzmzuOFu7u3sp+RwIqAh8GFYV0haaG+0bujjSPXBOxO+xSCB30JOCQ/ynfJ96Jntvc410eOk3ZW9mKrD42W2kcrJ+knaDx"
        "UJTN7+asY1UyVym4Uffnt0tGpsInPEbthrb1u/VEdhq0GTf7NwTXsWrsKleXHX9lUHQyfyH3r+zCDMe0zhf2SesTquKKYrSf"
        "c59fiJmJ3//inYy5nPX5PxRaF0tLaiuqXouaazv1BsZG7k2ulNyVXVVQYUXxPlKv1Ek31DOX2lx22u2R6jPorx/kHHwwJCr0"
        "WvjyyPXL9VcsX7Fv+bXI4XAGrEJHkGUg5W/g2+612kPiGuo8b19kw7P8wvRvw826LZr/EesJbnPWs8KZl+TdaXpuw8yuCY3R"
        "zsHUvsjuVR1lLRWNKfV7aw9XrSy3LnEv+i7/Tu7u7JqM3WnhKQrJwwlH48JizJ+dinKKKomOjL2aqJoml33n5dsF7YXpxQfL"
        "vKsD3vDaHHo+Gtw8VjWlJLVkqDM/VZsXTGm06L408rc4arfOZZWn2FfD3zFgLKA48HrwQmhVeHzkL8ukkX0Rm8KjQzeF3Aqa"
        "DFjr/5Xvn97HPVe767uecfK397bZZRFo4mkQrsPXpEUL/GbOVVYc86y8J90xJ5h5f2Ji5PXgX31fdvt1aLQONabVX6sNqqLK"
        "x19xizzyX+Weyw7I3Jz+bWrki61JFgk5sQ9jxLEX4z2TY9Lzc5YVsF5ZlqSXflD+nyrbup+aBV1t/Taj9pNhkgOyKfktqrPc"
        "Q+JBrbf1V5n8YPmdvarrqOcNn1V+v/j97kcFHAsMC7kdxo1YHnE9XBy2N0QSZB340l/Tb59PtNcpj8duhS5nnOrtE21qLfJM"
        "Dhm8p2OqOSTyFazmOrOjlPcpTNDHpV/OrJl4OeI7ONo73vVlu3NLWcOOuszq8fKwkqhCs7yU7KSM7tS9LwKTlBPiYi8/vxu1"
        "/cnfj4ufjEfvjrufvDv90+wduVtexuUdLCh95Va5r259SxNYAtuR9slv5n5j6Cn3q7UK7TU/0pswVrT61eGym7e3p598wJ8B"
        "jkFGIXvDLkY+X75+ZdlK75WrVuxarrYsLWIhXDfsdMiDoA8Dsv2u+uh5tbt5O2fZHbEKMfMzctQv0J7VuCka4D1hTzJ3yG+X"
        "FUn8pr4bez3E6l/fvaK9ujnqza3aTZVrSqOLluX9lX05/d+Ug0n18ZWxbz0/Hn3h8VcPDR88ePD74+PROfEGLy6nh2V+luWU"
        "/XeOSsGtV6rVu+r3t5R1ftxnO8KeOjO/Vy5H+Ws1e8F7GkzdYuMxy1UOv7k4uNd4xHuWeD/ypQN6gz8PWwh3jTge0Rz+Y3hK"
        "WEtodohr8JVAif+8X6vvGZ/3vezdjzr72G+xXjBfMDlnJNUP0W3SnBGd56myP2TGy12SnZ17M901/nz4Yf+T7n/b1zV//OaD"
        "2o2VqqXBhd4vl2cJ0yOh71TCxZiGqHOP333EePzn07aY/YnLU80z1mdWZQZmDeUI89eUFFQ+qpM1ybfX9ygMHZv0kZ5hbGHO"
        "sFz4n4lf6dwzEljq2//iZOS23z3Z08fnkD8/eHNoZ/jRiKuR1yMzIysiL0W8F3EgjBf6VbBC0FeB+gFH/Sy9Z92POH9lP2Bt"
        "ZtFummlkaNCjY6z5WviAM6yiqthGBc23zFyc6BvO6J/oOt1m2mRZ71fTVh7ySpJXl2Wctin5nYQ/Y+ufXXkqefj63s67E3dv"
        "Pvjw6caYawmTyU9fVKb4po2lJ2ZvzheW2Fe+9Xqo4Z32FX02o8UzOxfa5LeqnOakisa0TxittKi0/dxx3OWMu7rXD37WQe+H"
        "bYjUXX5+xbqVb69KWrXzrbZVK1Z9uvLX5a7LTkbIwtXCz4TOBhX4hXmtdq1wMLS9ZGVncdX0HaMS3TMaf/CrWXVKPnJTC9aS"
        "0gnP4TO9KzquNNe/aarNqqws8Si4kX0q7VXylQTPuJXPi55efbj5XuCdztub7l156BP1eYxZQmKS5MU7aeEZ9VkbcjcVpL2a"
        "rfi5jtMS131s6I8J2ezHslCFTJVveXvU/XTzDIdMV1nN2i53euTa7mnr2+QfHlQY3B+aE74Q6b+8bvl7y6cjhyM+CT8aVhe6"
        "LPRJiGlwfIC5L8fzlMt5h3DbM1Z8C4nJqCGld1hzm/AYR0c1W/EW47P57un50T0D57oPtnNa7Braai9V8F815xlnP04PSNFI"
        "Soj77Znp0xuPZh++eDT+tPvZvTjfpG9eXEsrzGjJ+iX7cW5dnm7Rg9KsKpeG4PbB3o3DmRMakjxZgcJ11XreRfFqrQ7dLwzX"
        "md6zFNptdlrn1uZxzsvB56Xv5gDT4PWhGWFJYZLQ+JDdwbZBBYFtgTmBEwENfv4+xp51rn85mTu02F6xPmFhaXrO0FFXTvOu"
        "UMZtYr3DDJZrn781s2385yFZ70LnpVatRkltf0X7q+CCpBz/DLMUUaJd3JXnZ55pPBt9lh3zLO5You8LUdqyDNOs4KzQrPjs"
        "Pbl7CnxKqqqMG75qW+j+cKBqdOX0L/Nr5QKUz6s9520XvdD4Wnez0cfmR2xGHA66hLjd9/je65DvtQC1YEFoXahHWGno56HL"
        "Q/1DPUNbQ8xC1gStCtDx+8Sb7bnbrdfZ3nHENsTqK7Mho1d6cVoW4me8HtYvSpaMFOmpac+xNwMPute3qTZG1TpXOL5yzRdm"
        "d6T+k3Q77rvnDtFJTyOetj51ix59VhT7bYJN0sfJxsk9SWbJr15cT5/Ldiq8X3a99o/GI+2ve34YSp70m3OnPBSrVaw5HQJ1"
        "TXu9WuMIi2GbOw5tzmluHp5/+OT4Hwg6HnIs1D5sX9iOMNuwqNDdoT+EVAV/GVQU0O+3xWeLV6X7DtcIJ0d7V5sWixhTltGX"
        "eoe1Novv8VpYM0pXGT/Mm84UjT0Z3NOzsv2tpqA6QdWdkr8KqnIuZnSl9CUNJOjFJ8btjdOJ905sSNqYopXqkfpLinWKQ8qV"
        "1HWZj3NPFseWq9VyGle2KfaIhlwmSyW/0nfkVzBFbCHPUGyktUxfbKJhEWt9yW7OcdClxWPMe8x32m+3X7DfFt9pHw3fZb7r"
        "fP18Crw2e3zkdtalyonnmG7Xaj1gnmDywvCF/jd6/+jc0bJQz+UPsKeZtvLv06XSspnvJrKG3Hpr2yVN9+up2ueV/DLvYmb+"
        "llz17OEM/YzL6XXpypntmTZZTlnZmVUZaRnama7Z918qFnqU9JZ71+x7s6q1vrtmSG5SdVYmjaYvy/+g/DZbk6+unqQ9ZzBn"
        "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"
        "5tVWky3SFe0t800mmzOrgdtQLoKjjbnz+Q6hn2S+rIdylnqZNlI/1a+r4bUhzXDI0NyQ6TfGr0a/RX9Xp9J61JNUnRVy+Sop"
        "InkpLhe9Fe4WHhRE8BfxHnCFnIFYDOaHzkUZdAJ7rMTaYkuxCZgOO40uR0PYdbIK+YAkIbUwBMdCnwAIMNHrqHtkEVGBn8HX"
        "40Kcgx/y7fEO9WZ4tnlg7ygv7nng2elRe2h3O0+U55F7CtvnUNdA1zHXYVe6a7trv3OcA3H8srdyqB1Zdj+71FJYu6C6rtxq"
        "HFtGlJhLD5RVlx2roCpUlc+qF1VvNf1X99Vy0X7Fc8B3nXjMVgEnQAO6CwnHnnOGcrP5fUS7JOvlV5R7VDc1Ds0UrUaP6D7o"
        "JugbazM0m9nqdpnqhtIi95MXSE1if/FQYYLAw5/Km8qL5cVz93CXcI9xRnOOskclZzgX457gvuBKeb94e3hLec95g3g0t4S7"
        "lSvhgtzRnKnYC5SPJsLLoQPgAeYg/ZA6T04glxItiWc4jLt9Y3xV3tleGzvKJ91L3HHuh+4M92X3PPdT1xZXsXOgM8Px2z7A"
        "/tQ2zjbMNsC20ma3TrVk1YaYDJVPy6aUtCm6WniocEbhhuLKklFli8u/GQdUXKzqU72k5pTlvm2Tk/Fq8VLyB9AafAoXo3vR"
        "/ZwJvPH8F6Jw6THZb9UPTab2tR9oeOpXYZjrl6Tj6ddpUzXztG51lNqn0irnK7Lkl6X7JTfFu4SNhQbhP4KewgzhK6FC9E04"
        "RDhVGCusEYDCxYI3grlCtXCn8IewBXtdmPAbP5T/jTecm8zpxumKabE96GrkH9gOHgCmMxfpeZSFHEeuJNoRC/AMX4zvkZfj"
        "DfesdSe7lriszgPOKGeqI8oZ45ztXOW87pA6mtg72L5au1sDrRrrDEu1eXCt0hRStaXcUvKsqCR/Rd7b/FkFQ4ualGUaA8pn"
        "VI6rfFJ5uOZc7c26i/bmzovuffgJsj+TBJ2Bl6EzOBnYIN5KwXihV3JXvkGp1Ubov+s5hgS/e7oZumJNjTpbvVM1VFWlvKSY"
        "rdApqmSNZJcls0TxwnL+Ir5EIBJ8F7Rl14uBwt7C64K/gnxBgKCHIJX/kj9LMFFwRwAIbwmKBKsE0fwlvDbccxiELUH/IuVI"
        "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"
        "Y5uRw5wMziL+K8kq+WD1c79e/qqAusD7+pWqzTI7epPmeOS18RUvyhYWNyoFyj8Zs6tW1p2xWV07PC09GZ42Hty91bnGwlT3"
        "Kqv8W5j55nvfzyPfJj8dem/Encr/19R3wMlRXOlXT86zeVe7Wml3tasckAQIEMgWSHCIZJMPTE4GfCaczYFtko9gbDDBRBOF"
        "wWAyQhISSRIooCxQjkhabY4zs5Nnuv7f+7rN/bd+3dNdXV3xhe+9qq79cOXS9WuW7VpxJDGwLf+Ve3lJvmxKydORJz3n+B8N"
        "PxF8JeoIz/V9HtwQ/TxwSuigx1P4wDyhcJO527MiEChZVHtO49Pjrpq2+ug7ji09dta05mnTJh+c8MmYi5pG1D9T01X5i7JP"
        "S18NFQKL/PN9t4Z2hR8pOVQ2p6K18qLKP1cuLBkIzvCMK05P3TfY3rntSNfh7QfPam1pn9cZ7F3W7xhsjR0ffzA+GHtsYHzv"
        "jvZzDy3as2Dr3I0vr5z31VdL71046dP/WXHBtyfturC9ufPu7CZju3NjtBiY4a70ZrwP+kuj7dHrQnNKbig9vbyj4vXSusBk"
        "9yzHPY4B5yuedf4zIlMq7xtxd4ua8Oqk9klPTjpq8kuT7pgQHv+blhGN8fon644e5q8qlk8qKQs3hbcGjw+9Hjwt6IfFvDd8"
        "dPjC8JPBP7q/cYwv1qRPjD/Ud33XyvZo+2NHtrR5Or/oWtU7tn/SwML+pb1Xd1/Xlj5w+u4/bXt64w2b9qzpWLHx6x1fPvLN"
        "1o3P7nh6X3fn/QOThso8rzuj7u8Czzgu8q8qeTMSqHqz6kDpvKqGso2hX4efcM9w7Xc8Z4x1Pep9IDy3Ijh8daNnbM2kkUf9"
        "5/SZU2dNWTlx2eiDLXc23jU8X/NoxZnRJyJXhktD74ZfCrvDLRFfZGRkRmRW9M1IDhbbNc4ZxcOZzsSlA8/0uDtKWp9qXdV2"
        "bsea7vu7n+1+rO/KgfsH6vqebHtxf9nu2Pb3v39o823fPrby4TXODc9tu27fhQe3t1cN/nzoJnWpYRSrnc+ZEz3XROtKPqwI"
        "lL9UGi9tLF8afdW3wXOvcZzziGe6b3bwzciJ5WfXmU3G2BETEhNrJl078dPxH4359aiqkR/WXVF9dcVHpZlIV+TtcFfozdDa"
        "oAr9KTg1ON93lecB193OE1y3qJuLZ2RuTDwUn9/v66/sXtuxobO5a0fPZT1P9DzSO7PH2fdu9/90RA6X7Ht0R81WY/OjGyZv"
        "at9yx476A472Td0HY+enXslcA9srrPY7V3r3ekcEVkZeDX1YWlZWHn0yOjl0u/8l/9HepZ77fRP8CyJvlRUrF9SdO3JXU+OY"
        "eWMOttzd/E3jYyP+MPycmljFFWXvltaVtpROLH06Uh6eEqzz/8NTdHYaH5hj9c3FO/Ln5OalWpJNQ+7E+PjU2EX9gYGqwURf"
        "3+CGvld7P+r7vrus8+MjY/b7d/5lx53f/WbrJdtO3jqwd9ihE7p+HRudOC1dkn64cJb6wbjFfZbzMccf3Pd4rg2OjqwIrQ2t"
        "D70bikeujUwLPhb4nf+c0ISS52DZvF51z7Dz6q9qeKHx5oafj1xV/9f6e+uerjmp6s6Kjyq2lX9cvqR0V7gxvCbQ4Fvn9hr3"
        "FJP5t3ODmZPSTw0tiF8fPy/RFm+JXxhbN7h2sDZxfawllu1f3fNh1/vtnYfu3Ne7273t3m3Tt03Zduee2P532l7pua1/XeKC"
        "ZF92YvEKPVP9TX3k6HD2e4f7r/IvDpwevj4aKF1dEonUhX8Wro5siv4+ekzJltILK/cP66pbXx+t/239ohFPjFhS/0PtQ9XD"
        "Ky+quKJ8f+k1JfMjs8P+cE/wBf92T5vzp8YSfWHx9pzK3DN0cuL8+JzYrljl4K8GH4s9NPhQ/KbY5QMPDqzo+UfXso5hraMP"
        "Nv/g2PvF3nf3rdlX2vrT9mT34oH7BsNDKrUhG8+/XPzAPFl7nUtdRzzven/n3eX7LjAQfj8yNVofPjf8YKQjcnnJc5G3I19H"
        "h0prKgcqb6n6e9WwmodrPXULarfX/LTq75W7K+rKryx1R7zB8QGvz+l53PmZPrF4af793CnZ69IPpC4e2jhUktw9tCY5LTkp"
        "9XTqztS+9JzkrUPL42X9D/be1/XL9h+O3N365aHokaa2xzq/6p3a3xQ/M7EwuTEzIatzRv6PhVvMi9Qxzn7nZ56XfWcFLw5P"
        "Dj8QPi40OWQEt/jf8d/hW+Q7JmAG/hF6NPJodF/p8IrnK/5VKb7dCyuvrLiqfHXZqpL+aGXEDF4bUL6X3K85LlXPFK/Kn5F7"
        "L/1K6lDyz0O/TR6dDCQ/T36bXIYa3px6M7ls6MbEUzH3QGN/b9c/um7uvKd9XJeza2+Pf3Dn4NTEuUO3DD2XvCI9Mf1AJp2Z"
        "l3ObX+h+x0TXC+7XveP8geDVwZcDkcAy/4TA3OC24N+Dz4bKw6vC4agjelp0cXRBdG/JTaWPlx5T+nDJgejdkDbHhP4UmOa/"
        "3bvNk3ePd+9ztjpeMaaoDnNhoZibkV2Z/hVqNHtoV+LpxLmJDYmHEq8ldsSXxCOx+sHfD3zXd03/ir7L+jb3q4HLYrsSXw4t"
        "T25JfZe8MH1r5q30z3On5nbltdmpPY5ljgPOz1yve+Z6L/E+6H3W80vvi95zfRf4v/TPC4L2Ix3RqSWvRl+NXhbdFDkSORje"
        "H/pd6Org+sAdgff89/l+4bvAU+M+XdZ8GMuAJ+qLqcKCwraCKmbyf8q/mF+Z+31ub+bB1NnJVYnPE+n4/8ZmD84YuGfAHNwa"
        "uz5eiDsTrw3dlvoo5UrPTwVTRnpVemZmVXZJdnPu4uIc8+fGTuNZR6mzzXGM6zfOU1zXOec7L3c/527wzYGkaQioYG2wJHRZ"
        "6Ongf4cOB1vRo2uCB4N3BDcE3gtcE2j3/81/in+M7wxvlee3rkudfzZ26VPNVYWrCtFCTeHZvCf/u9zzuYW5Obl3sqdm/pKe"
        "nW5MD6ZuS+1J7kv+LKVwfWfq4aQ3+cSQP3l28vnkzamR6fsz52WvyR3JfZ6/sbi7OE2v0YN6t0qoaY4LHTHnk66b3Kd513uy"
        "0Jg+3zLf5b5f+pp8R9CvN3rne+7zGN4q7+W+831rfCf6Df9kf4P/f3yfeoPeu9x7XW3OKsch43z1un5JHzEfMecX06jn+vxz"
        "+e7czlwm+3V2e/ZGnJOZ+Zl7Mg+lL0+fk+5JHYXz++lFmT9mt+a25pcXjin+rRgwlTnLPLPoLz5cuKlQX5xTnGV2m+epUxwX"
        "O09x/9rd7PnAc4vnkOcMT4/7bPdE92h3tXuy+3j3v9whz82eWz3Nnk3uue4m9xuuo1xnOs9xfGCk1YC6Vx2tzsbxT9WhnlPH"
        "qHb9nt6nf6sfMS8rHls4JR/Kv55bnr03Oy3bmm3OP5kfyP+qsKhwT3GseUextZDJb8q9lTucfSD7abYj68tvKcSKCbNLf63P"
        "Uq+rS9X1qlx9rWerz9QI42GjzvGGY4XzEdcTrm2ugGu103A943zDeZpzqeOQ41tHwTHZmXa848g5zncucTpcf3DucrzgmOpI"
        "Gu8ZF6vF2q9j5i/0f+sT9YfmdvMN069D+lbzF2a86DIPFJuKewqJ/F35R/JX5efld+ZX5b2FSLGh2Fr8X/N35nR9t96oveoJ"
        "faleZn5tzjFvN5eY95gNeqtZr/+hN+szVLc6C3S5EXW53fmI8xLnM855Tu1Y4qhx7DKijlLHy+CpNx0rHa2OtKMfCKnTuMEY"
        "bWxWT6njVEh9qrfoI/p5/Ym+QJ8E2zKsq/Rh8y1zo/mJmTbj5jfmc+Yos9HsK1aYqWJfcV3xSHGK2WCeZnYUW9CKe80cRtOt"
        "L9Fv6OHqPbUbdul4I6+ON/7LiKs+tUstUmXGDKPKuMqYY/zBWG+8b2ww7jAmGrOMsLFfVRhepKx0zHSc4TjBkTV8jh7jPMMw"
        "TlOH9DeoUa1eZS42N5t36fl6la5W+/Rt6io1WbXpifopc5x5sHh1saK4Djz+QLG/+Dh6eLh+WC/XQXVQx/Vb+kG896J+VV+m"
        "p+i5+ga9RJeruep+tU4NqaONUwyX0Ql+iat64wQjYJxsnGmMQk0nG/VGll+4Hm3MQ7gLz36CmF+pC9U7+p/6GX0zRvQanBdq"
        "+R/yQdWlD+pNqPFtukwvNq82zzcvN39uRs3B4opid7EePOAy24tdxaPM35hPmq+ay80afSso1q0O6xPUT9RD6jVQnfzv7wqV"
        "07Von0udph5XGdWjWlCnCqPR2KD+pOaoJtThURVTlxhPGTuMlLHPWGfchr7MIoer1BlqSP8LNbxb34NRvU/fD544X8/TI0Ax"
        "HeZfzU2gv6x5oh6jf6L/U/9GX6nP06fqhNluvmveZ55tnmHeZX5oHqWv1Yt1CjUTXvidKlG79QL9X/oifZau1DX6Lv2Zvl9V"
        "GtcacdBY3lhpzDZWqxtURuf0Lp3W89Ttar1yGqZy4fhMfaDOVSNUrZL/VF+nHCrP/xUv362NxZMx/H5yC2jwHlDgbD1DV+O4"
        "Vv9Mf6SXQaa1oZdf17/SF+sJepKeifo+jJHdrz1qFr8avUJdon6mpqljIQeOUdch7g71IhDNWmWqJuMk4xrjIeMZ413jJeMW"
        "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"
        "oXyTOf0WphlhpxjOvrT8Ds38/0ZVlOClto9vBGV1BcspsT3uIWIB0Z2inzO2R07wfN7GfqJ1BVsNkALTRBYp20fXR0liyQdB"
        "NU5iNSdzEvSSI7aMMW03ZY+g2EOcY22nF283bXH5fy4ruVryK64LW8S5ny9g9S6mVfwVZ3qWw8oVr57M93wD23cV777hqq31"
        "1K7f4ncF/y/JN0y3DLbzYtjX79ETJz69+fTQvayf04/jeIleuxf1swgv4dkrXHf6gn4a8S/gkHWpf9Ov4vcVvPcWfXr/0gtQ"
        "vsw9ree6rB1cYStSbxdx+F7KskOUIbL+rZP9NEAfvyVhLK+04tyi8LOH+DFITC3jEeDsaZBWjVCqhZtLOW5RG5GV2vrW8p9V"
        "8e7fZ6GqkbRJa8h7jeQ34eVR9C4103/UZP+HlbG2h6yBqxFrSO3Wuo6i7YPPUecoroMQy8maG8lwVZeHeNyaC7UsCB9tCh/X"
        "IYm3qpbWrKwNFilSR16tIX6Q/0kjEizC+esKzgI5OKOquXLCR60boMdI0YPm5zquEvJIJc615JIW2td1xKzCQULjzdT/o9jq"
        "Fq7OFPxjyZKR5LiR5DnhFumfBvZCA7hrCr1aE+ndGE0EUUeesdZqBe3RCHM+wprr9iprzYWpPZzZcyuXPbenbcRaJA4tEIkO"
        "cHZogJq5l1rKsjhj7NcktcYANU8HbcQOasVO6s/9XLlwkCv/ttNjtZX+LfFRbeBM6UpyxlqGb+kB2wAO20Sf0E573mi/jWv3"
        "U/se5iqHQ5whaqc27UAJ3Yw7hLuMjTQGSQVD1GdD9qxnTlt/Sv0b51uj56A88fLwsTfctNCCxJtuznlHaHOVcN7ehdH0qAGu"
        "ZqhgvDX7H6EPoIoekQpSZQ1laRV7fhi9BBZeK6F2qCX9VlK+ldi+AWs8TBt1DVI3GkgzXh1PHTeG8+vT6De19NIEaqsxpIoW"
        "+pas9btV9gxmEylmJCljGOtTas9tVFCvhGzkWEZOdRE1iyT0s2VBzmA5aLEUtVUvy3dT1NZ6pAKtpAS9+2nO2FtYZYhzbnEb"
        "6SQ4f5jhs7ydSwrjlcQYxkAlCe3jOirzRz+GQQssTUQpHqQE0V2Cc2YZeggTXFk+RNxkzWYm7LnVNN+xfCpx4to+UqzMKwxR"
        "xiWJV/LM1UKQ1tqqIstyKUt+JH60W9K2dybN51mipkHbT5kmFhYNIuu5BjnzedheaZTUYsVkuZqlmjNmY8i9DcT0I+k5ixLR"
        "D6cmLKdFX0a9H6Zl41fWKhk/qcyyr72kEhet/CBljpNrtyvsGUdrjlP810F6BDxcv+HiLKG1Cs3kmg8351Ms7rdWXBQ5M2mt"
        "+PBw3K0VLyapMc0+9agcV23LWkmRIuX27HeRfr2i7a3K2/a0Q1lWcc72+lnzn4ay1rtZqYtMb82rWqizwJnpIvvaQvMuru/I"
        "2ZZ4ktSQIXUUtDUra9pXSdJJjFZNgvLJ8iBm7JnhLloz1vqoOEfU5PcHh2gT76Lu+38Ja1aE"
    ),
    "outro": (
        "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"
        "d6UhXY/bCloEXTelG1UOazm6yzrAjWZ8QcVbFxhcDN/o3DWXVHPlEfKzimbFfEWJ5FhzW8Wu/OsvH70oKLzeuMww0HtY+qlp"
        "MV+1L4lc8t3k9shBppoS2bmrh5SHsw5tPcF69aDnYdDtYWMXfLs0b4nb7KCh16KOs3d2V743PWbdn/B0e8nCrq/sK936Bf4S"
        "sSbmSuSR0E7vqXwp/YMpxHDWXGPdSD/JWcf+lWdzsvFWuCS5IOcLzhreQOcmfpVLtmsx/yunCI6a+snBsFUb9IZinVV7yMKk"
        "njAbnGX8Uy5XXO5w/2Xsshdq1soWdxW3xnW+kvkodxkuWKc4SunxzDbGW1qn7aQxQX1MrpA1yq4qV6iuafS6GPUSDVsxqO1Q"
        "ffT76pcH3viX2Ls2Oc+JDRjhO3/3krTFX047kPqdC69z1aMv/xl85I/fC858n9e/62fXgD7qcT/O/3Nx/azIYdmxtU55iqc1"
        "1YX5eW/yN5Rlt7XpUzmPveeHtkXwo74I8fNd6B7pfIAx2PGVlW55ZBtDP886xRPxJTx/Ho2rZ+YzTzJ/YfBZCVx3507h7+Jr"
        "7jvcnF2eM+bZIw0v5UXSId2/SM+or5j/pX/vPNJ1m2iXUMzrTRtheCVf3YlanjbXtXp2b1dfNe+kidmZHBU7l9Ftn2fqq9JL"
        "vDqutua3fyudrjykqzMdN40wGnTuPbUt0VXJ744W/PGBJW3i6GKODN40ddSc7qktg0Rx4Zw7Lbvz4i/vOrX80l8PrB92GEeI"
        "Byf4DIoaXTr6+6Gr+twPXMy7pb3dMa7Rvc6zKa/jmNzT9CMK4b4RXHUTiGeJd7vPEW1zHe66VrCR/7XTDvZ2ljNrDHMJ6z5z"
        "HsOP8RedzohjGdiVnN5OPU6HnNOFU10zhRrBSqdbjLmIZbmh26f1VB9Xb9PfNcdQl1gPeHW8A1wr/ZSVYTijdJb9JP1G6t2z"
        "ULPWcMCaQtuAHlB/2cea4nXDVSNl6yTHuqo6b3a3y7vVPxommP4xnTA+Ua+UVrXkVv5b8rp0V3WgfA63Kyw/Z+Ek8/Qzk7xz"
        "+wT/TQW3Dn777mH7nbv3IguftS6y+fvOiXfN+HNAbVZh7xsxm703OE1zVKtX9qgkfSQX5G3qpQaVxdcWQj1ibOHuFkhF7l5O"
        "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"
        "edCLWaXcaj5XqBAOdF0vDHd75R4gPumd6fev3wm/EN/ffCp8M/1n+Z3w3uL1UjTdTei22eUvfr6zjsvg7mfvYoBUoaH2aMto"
        "01ZDl/6K/pFuv7pacarbp8PYOr41oXVZ66qmb+uuVb+s+qJ6bU1dZVDZN/leLy7e2nHjiweKN8HVCbVba+9Wbqha1TpL08pi"
        "ijL9TvhnBz0NmR1xqBe7Dze1d9/cPrlJ7b38Ih4GzPTheS4Tl7neEgziFqPjNokh3xhodrc9ti9HKfTFtIGsBewNvOEu3YJ0"
        "93+8Hns998n20/s2+Lv7GwIPhMSHLAve6v/Cb4U3y2u31yH3DJHExdtpsNMVtpURgWymZ7qR2pHqtdoqTYX8lOxDx6vW163T"
        "W7mt2tatTd/WjqjRVFVV10Pmifzzr9ff7XftwJ0tjx+VTKllfMgsohWaiq43I1MxJ9Uj2CfCc5vXAd89Yd1JA7OKslF2THp7"
        "ytr4zugpEd+EbQi/EHTfe6brUfZU9MbiaRKZvEzbjXn6zZoHarOmSedmabH9TrOxVnE7+HfczoizvB/7xwXoQ36ITI3+JS4n"
        "ZnpkfBQK/zLsSsiMoCr/NO8CcahrMY/HfuR4Zd1tTTQnmhy6rXJdV2bHhLZNbdPaclsy689W15VFlGwpbSr9uvj+m68et92Q"
        "Xhh9Neue5NXSitD8Aa+evXiQN6Z6XE+csZTV42TjqoWXPE4HDIzl9V7fd3/G+fSv0q73ndEnLfFsUkJifjw3zhL+wO+DeDn/"
        "V57WaYnTX5w99IOW7w2PdW6GOcbr5t8sf1oc5pF2AdrISnU673xG2E80VpzrxwpcH9I37PswKux9WHZ4fvjycEvwVP9Ar2xx"
        "iNsEobcL34nDKrEtMR3RvJLTemZKMto5be11hz5UlnQWHijYlB+el/606m711XPnN1/LvM17NuJN1fPMRxefOOX9VFsn+VHu"
        "b8m1LKRd4SwUhPiEhH0VPTNpSO+1fbLSz/f1y1iQ7pw5N2N7+s3erxLfxxyLUoYEBqX78MVPBEedvmAzGcPtG82L9DZ1kM5P"
        "d0XfW5elDtN+ri83Sag+rAqOxEnnpOJ3u33mtdTvcdDvgV8FJPuP9BvunxvEC+4J3OO7yfOVqIRfzmtl3qAn2wvNPoAxT7Ud"
        "ron+sKkk5f3u/Jpnx+8ev/nL+aUXXC6mXv395pabkhtRd7iPxr5tLptcn9D6c9dF1TLLGfo4pwrPBUEDYpri7iWJUr/L6JPl"
        "yE0d0DE4fFDugPb+M7OV/cZknE01JqyP/iGs0Z/p7eWe7fKCc4R+yb7PlGGYqOYq1fKzPeMUhUq5cpBmr+ZL/SPTYxtFH8TZ"
        "6tTgMtxlrNsLUbpXkv9yf4HfYN/bniLP3z0nuz92fyqcxLvBdKZumQ+rFyj8W4ObXStuFq3KO/DiwgOP29sv1JwO+O/PM9Ou"
        "FN78/E75/ZV3P3ua9aa0YmDbOalS1duUb9vj9K/Hu6BrsWcSV/ZWp/+SZRh0aKTb2KvjmkefGP3daOHo/sPMg37LykmTJ38W"
        "OypydNAD8QjBcPYEaoxtqmGkdrRiSndO1xddt7t2SY5LBnVbZdNkZUq+tsdw0zqZ0tPmsPdzbrkMFdwQrXajg0f0EJeJxrk3"
        "Ce45sdgSxwPrWE2D+kxHfktGRU5p3vuMws+e2e5fuFJw9cbNf+/yX2x9M/zZpBffP99b0FI9rK2qh9KajfdMJ+kDnON9boaN"
        "6LU48WnKlD5n+20emDsiYfRPozeOZo70GB40RD9wdc7PWadTJyUti14UssD3pbuLYB4vj77I1mjYrFIrhvQYpHOkIyVrOrd3"
        "7OtidT+Sz1ey1N9rnPUTjVPsv6MpzMmsLYyB7H2sKO4V1mGGznrVPMjwn3qMpl2yuDWuKbTueMW8qoJ3xvyzeYefTH35Iv9R"
        "sWultfx14bPi4orI1kFSgzpO+8EYbKQhT6cob1ng0XBdxMY4QdL8PsHZFwe0DPIcqh7kNOD9wGX9XXKSsj/05SRXxPUK+zN4"
        "uU+H5zDhOt4tJHZojQnGL7RZqmPybNmczhvdQVJFTy4gztFyhnqbNt6Ya/1gm2X3csQ59lg3oQbzCEqkl+pGqJ7LTNK3HTua"
        "trVaGxXV2ppTr/cXXnjze9HVkknFCe+nlnq/3/9BXr6oZVjHwu4E5ThVqmkLYvCmuI7z+9m3KHxy1Iiks6nj+wlyBg/4c2DO"
        "kP1Dfhv+cjB34Lus0ozeaXP6pCbcimoPZPsUuwcLTvLqaIMc/+mR5qCyW14iU3Wzui5LvpfYJJelM+UrFTT1aXWL9j99vWmR"
        "Od36wrzLoDPu1r7SHtU4Kw4oZraPaqtuetN+uV3RyqiqK96Rxyv/tfRkw9tqWfGl0uB38yqXNRRLRnbOlY3puCsvM6ocHJdi"
        "YYe40pvpvyOCkTgqdUO/zVnjc9py8gaXDqGG0ocU5Xr2/ydzf/rO1MuJfaPNgWqfGx7fuk5xqWRn2y8bv9T0KHPUQxVt0t1d"
        "0R0HO37oypOVyNzkpTIXuUEWouap/9a+UFWrjncXKP7tvi6dJb3cMadjfdP21vlNWyTLm10atpSNLNtfmttW2qBqP1mzriyq"
        "KqHG1DVM/rW2XtpP8UxqMh9lHBE5if8Tb/WY5GUMbY2Xpl7NPNNvXVpZv9XZ+YOWDv1paG22a9ajtKupz/uOTL4Vpwv/3n+T"
        "1zhxqes6voPx2MYyu2mr9FPUClX/nrDuvzp8pPckWT2zZZe6lktmdTR1qyRiqbhL2DGx8V7b1rrrzX7Nb+vm1N+oF9XcbE6v"
        "H1qtqZhXfrhpZe0T6e5acVNjw0/V/bufSRdpFmnmamPkGkuPNd+JIx7rbvXs5ePhNyLydMKmlKNZ/L6mzK/T1dnHc6cPjs/d"
        "mnM67Uj6nj4lSW8TZ8Z8HyYICPBJdx3iZuIOZS+iPG2H9McMlzRKxZ+Kn6U53Se7b0hGdWqlc9uzJdfbuZ3ftmR3NDTxm91b"
        "vq0/V7u2/lJlYHXf5qNV5uYdDeby2MqY6iVVXdKvmte2Bdb90jCneZfMofhNq9L+JvcxsnTd7FbeCdEf7uvEizwOBXwWKYof"
        "kLoyJamvJvVdhjh77UBr/we5EzO2Z1xJe9nHlrIgYX1MSJhH0Gmvfl6V/DaXOYx4+n7rYotAH6XbrbgindPzoOuerKf9sWRF"
        "c2ZHaMuA1sqWL5ub6tbV7azfXLW7tqWC8aGl/FXVocrd9b/VjqyOKl/8oV9VS8ulrg2ta1oK6iLafux6qJ2neWBs0b3Wih08"
        "R75wjLDce7u7v/9on4ExlXFhKc5pzD6j+v2UJhiYm3150BfZRTmJGc3Zu1JzUn9KUsSMifot7L3fRR8X0RIXI7eAIaHts10z"
        "dWgvqHrkqxRLuxXdUzr927a3dLUMb1nRTK8/X5dUuanKo7q6ot+HZSXniqrfL/+wpuJYnW+Ve9lXxXkVj2v4rfe7FzSOaY1s"
        "WtTmrtLoNuv2207oxtjuOto50a5HvSWe7b58vyMhlXEpvfam5fe+msHIGJTllxU2YGROc/bUnLS0tenD+kxOqotvinWEskN3"
        "ev8mXu0ax29nH2G9tVvN/fQzNW+V4xVbe9q6zna8aN3ZOKv1cEtj3cKmwZVHKvdW3vow7gOtsqdkybvbJU/fe1WH1LNrxn+Q"
        "lv1ZxqpXtnd2He6WtMtaLV1sZaFhnC3Nsd3+1v4fesM1Czu9k/1qfKmAaSF3wn9MEKZQqffT/NJ60niZgkxt9vAs38zrGV2J"
        "luTqXrejz8a4hFT4H/Yc5PoFf6ITh93p8Lcv1B3Uvu65pbJJWrtndk5u0DdPaVjXxK7XNy0p/blmdXlN8dyapSXnSw8WtxXW"
        "F5VVvaraUh9SyaxwKV9UP7316+5tPTHSfp33u9vkB02R1DXGPmSgHWMeY+707O0xKazG71V4pf+ZaFvslpSr/Wr6fp51ts+q"
        "jDmZpVnTc//sL+pr7/tPbHOiIHZJr2ehWSGB4guCtwIzR+C8kzrs6K+6qhneo5EO0yxskXb51qbWNdSj+hX1zR/WVwe9CyoL"
        "KV1a/Hd5Y/G4vHlFIwpOfmDWFtTUljWUoYp5dY2dKskgtaQ9QZHSIdOHWv9g+jH9OV+gK5xT/CixLNTuWx512O9qxMXo+wnv"
        "Mmx9g/vN7zs5c06aLpuXw8o+nkMlB6Zaer2IPxm/IHxu5CvPUs9egsnOvzuF0XYw1qnXmXjd8+TpPYy2h13Lq8ubvyrb1/Rj"
        "+bSq6BpTQVi5rGhk4YHyAyXojWdJ69uG8p8qj9cPLPOpM1aU1R7q2Nk9WTtX9lpb1LXYvM1QwE1k+gpfsHY7DeM7XDcF/RPw"
        "d+yZwKlRg8Iq426n+PT16nezb0JaUO8DfSPS07MWZZxJtSZ0R7vGzIrojDwd/Jl/hdtewQBeGsuV5UzdNdM1cfKd3ZckeZ1/"
        "tRqaI6tstV9+GFCVW10O9vVV0ZuCJ+9b309+N6Hw+buAInG5e9WoMlmNpMy//nbDpa5TsnLl6Z4/lBz917pYdigjUFDNrRVc"
        "4G7yPONjCeiKCwvmxU0JHxj3JFGcvjVzSWZJxs1Ur76sTGtmU39h+tzewoTE2NboXVHWiHvBZT5FAg2/gh3FvU6b4XilmahR"
        "dP3Sta1zTouhdSiMKqMs4MOi8u+LI0vbC5reTSm4nR+bl/p21tvJ7+LKq4uUZeeKT5X0r9zeGNb2Tc+u7gcgW8MVCut8RxDv"
        "d85wIZ8zR9hfPMr3ZuT18IDYNZF1sV/ELk4dlO7I+ik3BaSeneHod7X/7f4T+71LC06KS5wdvaPXvkjf8Id+S0WX3K5z1E5t"
        "6DvqmjFZ86F7bdfAzrjmea1zq5qqXle0laWXZRSb393JH//O+fUX+ZmvnN7cfeNR8ODdvHdfFru9qytOLy9q2NXY2J3Qul+6"
        "oLtRMU+fR11n3uY8dwpgbRMOczvmXx88PepaxNWoyqj3se69c9K/638/OzM9KWtM2p7+uf33Z4uyxqZV9/42NinFM2J7gijU"
        "4DXAL9ul2WUT9w3jkRU5bN1DVfVdi1t6SUsqhjRd/pBVtep9VcXxd6aC3mUDnsa/H/G8PW/9m9a3XYWMdysLx77lFQcUT6pf"
        "WSPtHNzIlxzq3CCL1I6xSugnaIv5HtRf7gd4D/xH+q8J9Y4JCn0f1yvycp87KTeyP+//TUZJTmfa9Zwl2ZxB4f21WdVpj5Oe"
        "p7TEaRJWRecFaYJPuke79neZwolkKKzhujE9nsqhzXdB2gPqJtTve6+q/LKwuSQlT/7e6znrbenbnsc/Fo14/Me7iW92vu18"
        "KygYWkKvcK/W1Q1pSmw/3XZNNqOnWt+D3hgP83MQXXiD/14U5ScMjIreFbwvjhNZnmhILk39MvtiVnf/b7Nu9X+WJRlQkFvf"
        "vy6Xn3YtY3dv94SDyYFRa6Miw055lXhsc+3k/Mw8jLy1K2yxkpPdv7aW1g5vXFW1vXbR+z8+eL5Z/laZJ3q167X+ef3rqocj"
        "XuU/TXxx5dWtl1vzKt+ufv/wHad6auUXjWPqe7Uzux6r5Poq0y4aEw3jdbH/c18kmhQ6PuhEeE3ktMiipKuJwzLvpH+Ra88+"
        "m4UGTs1ZN1ife2/QLsCW97LSUovSpfG9E0Vxc8PKgjL8DoomCXtxi9A5aqDpKy1dtk9S0mRqOdiA6o/WGcq2fXj2JqjYp2Dl"
        "2/8KRxQue7mr4Hhe+YuN7/QvLEWziqzvXUonVDOry+u31n3ZtrA7V+arExqURg7dFznoqYLjzkm+Nnd68HS/4LDiyPXh6sS8"
        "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"
        "ozb+Sfus+P2Oyvj98adiFlsl40/cO9oBaa4oh5KCU4IDAs91NnT81FHZsd8/rr3I81LbntYO1/DWHNeI1jTXAy2drvSmaU3l"
        "N++oGFpZfONG6Z6SY9c/KR1ZkV51X93XeCtYoQyzDMoIDCub+q/ZY2fvnnT3sIt4n8jJ29PzWv6S7mO6D05usG6K/NCYWXHw"
        "xvDyXQ2veX8JuMRnIv2D5uDt/tjAX2I5V2RvSp+eO6xHOO++LuXJL6G7nhY/J3GJszH5JccC6ynyfYi021qzm0a1LHNP9AWD"
        "TaGNoW6hrNCSCK/+IDTZvnaUJRWnxqdNSxue8n7irnh/TLHtsnW1Ld+60XSaX6fMF78KrwntCOdFgqHq0JHg2KA/VBFujswX"
        "W8K7IyfC50JNwYKOdd5r3v3uwvbPfRs82e5rTS/X/1BXVrOy6nDp9GuVl7dc+bTkj+q+DW/Uy80j3c9HPfGbu2qjNs0YMvPu"
        "eZcmV4+5VJiffyOzd5es7Inp3uxtcVnmk8EeTcuq468Xl02rirSc6ZDlNi6T+zfXEL1bGaE9a56W2J65tMeO/IpeI3N9mZZk"
        "LabI+rZxsOVt63nzaNNP8raAu/W9xs76Vc1rPKo/EDFLx5Qy7WttJxnIHzRdsr2YkJ+yIrVf6rQEv122fmSxoPdZZijkqPaw"
        "Ui4PjXrCr4e/C20Vi6SD6jPcIG4Pp5GtRKNbyT46mJ6mHlmQT4r54ecClb553ldbN7TGtOS31XjmeGJ87rYFrsaGITXp1cmV"
        "F6t/rjE2hJu/bmpr/Kz298Yity0oJozJXTDGdOfhuypvHzr+9KB+fSYWrOjydpe+XaQEp/NO6066OtTa8FRJ5ZWya0MrB7cG"
        "/b2kDxQxuh+xOF39xHh/7N7kH7quyivJ69MtMfVc3FyTwFXRPoLdeMYkCGeUPhHqW+MZ2LbCe7XjHXElrRJet+w1TTSo/PMC"
        "Mf5sWRT7RdzD9pXWeaZ7jN/Qq8oCqYu4UKpTFtIxwgThWdKP2LSPNBvtQX7lPYYK02OW160bLRtNO8lL8rLojXAquk+nZImu"
        "iIwIJnf277B4Hd4DbZ+3bfeu6ng6fFP6Xu4ZXRDa5L/heaZ1aJuv1e7Jas/15bU92jq6vrXybNn5qt6tNxUl8e6u7/WbMvjQ"
        "oAeHXR711fB9g/f1u5R3PLcyOzljTApn2yYvaXuqenlZQvnA6mCzw2cIPiu71ce1B8kBtavWIqy3XU76T1dv3vm8vl1nJrfF"
        "TBTu184oRfIOJVY7J4ekk5GPO7q0T/Dc9O4IndKWmE7HUvvauJW2N80h42Zjg+mi9aOY5XGtsSWWq/wC+YNggb/Gl9KJKqqO"
        "4nYJHxlMvJlc0rarZaRGuM00zJYSezZmmmWw4TtNlp6TNkhPKQnqHdLl8BudvXxN3nsRjb6wGvVIRFGkTLmbVCeWixnibHG4"
        "bFBrlSI1HJnRfq5pTs09FcNuBuo21VbWLkfOX1zLtz0R2ED8TmMeP+SH23ImFUzpNXbk8F69f+02rtujKcgAcQb+/aij4z3X"
        "ycYnaopLby8zVJysW9FxUDPEk+Q/kg8l2eIfs220vRy71dGQ/GtKa+L78XHmbuqx0HHPUNf8llVt2/xxkSnaPL6cm8f5VKNW"
        "wefZria8nfZelpDxSfL6+DUWzmgWPPQJLV0rUCzKB8q66BTxZPARv+xb2EmiqfQhw0DTSUM9/wt3jU801JuSLSfMu62ZlmfN"
        "ZuN6UqOsiCwN/tyRHVgSyhEtUlH0N2mp+KNYFV0ZHaQupGHOacgwfCdUkYVqf3FfsFvnCt+T/lfaP24v83a4Y9quNxtaejTP"
        "aTnjerN1vbvBvdpfFBwmjifD+a6msbHB1ONdjuceG3L0Ns/E+6bvG/p4Rlfzj54zLf8Mv6w2Cn+Y/ynntU937ax/t6Wwrae3"
        "XuS5lfEpmZu7zun6pdNp9CpfiKflF0yb47rYZ9kq6fOis0Noy3I90zKs9UR7nPiFkBY7JX6O/UNrrpDM5xvuiTns3JU2JEtI"
        "DzuyrfkkJDYEZwemBisjx5Qc7ZDaGS0JvdE5vmNZcLyYT2ebxtn+tO+yy7YXzE9wZ+VwpFB8SRqqvkpWc7+TH9Wp0vFIXjgj"
        "fDLqpKMN35rftUYtzxgFXtQiSkQZo55THNoV7VE6nztIMohROyHfJ1dKvCIo05RfohbRH9zq87aPcN/teqs5uVGp/6N+RdMX"
        "TddaprY+6tkT7FA/Nd9wbMs61y2rZ/aAEUMeGmUfVV6Y5Dzlc1evvnasqq1jjvqGaaClSp0ZyOtICJzyjdKGx+1y7sv9rE97"
        "v8N9ns+K2O6Rh7Tnty0PnFBNxkdM2+n+kMuVWT+7bk/T697u4jnhlzhnijOjNb0y6baYNkHgPue3WHclWFPuTP429jJXEh6D"
        "yD/oXucbE94rryd7DAMNT3Dn1ProL5FXo6tpnanT/puzIWFFbEB4R3IF7+v8qHNcJE3JJfmGYuMTwg46QJks/lfYFS2nPS0H"
        "7ecTKh0rrRfI/OjpQEtnWvBoOEt+Vr2qzaeX1SSpTzgpMDswUTTRReZV9t8T3nOcjTlpGkAmKk8ph7VUvsigGXnjWu4ILZFE"
        "VPjTngL3c67vXNPbXnXPblveuLCu6qa7YVH7y3SDPT/lqez5ORvTJiaet/ymGrkE0kQ+tpw3+vlFRJGSg//w7vJub/9Px12R"
        "b6XTRDHNiHM7spJOONscRxNXJdQl85mrs0wZi5M2xB3gtshLQlN8b/rmtj/hMwbeDS+W9yg27ax6Ws7RCshRQ1dbgX2k49X4"
        "d2LrTT7+LG1W/pB/iPLiUTjBGGm8bJY/i0bDq4NS0CTOUqq53qYmywbrA9YbllHmHqbbjHbjIcNg4zfGHqa15gLjEf6UJkUb"
        "wxdDRyKLpEItnlvPX+BfJK3aBrVSeUil2naup5BgPGoaZbIYR/Kv0o+V+fIKZZY2n3/QMMIUNP4uXOUq6Sv0BF3LTzWttuyx"
        "3RXjjOlue9vsNBTTRcpwyRy9W56sfkVncrnci2SvoklJUUNwbtDlH9K+N7Qi0lM7aVpAmrQV4Yut/2n9/WZVyeZr8X/mXSqu"
        "/rj9J8InrkxqdmyL3xLnSx7eY2zhrMLcAW/1eyv9Y5uZTvWPaU1uebFZbNziyvePCQ2Ws8UDgWWhj8Pj1GJzhnNxZmZ2XE5z"
        "Ru9Ed8w14xY+RItlIu2SsvCe809xanCG72vPUM98X0VkDRGs7zqKE10JF+NLYr+1pdt6x3SJjYs7HKNZThnTuJD8bvjJzj6+"
        "Vb4nOyeES6O88r2yR75fWhR9RDqunuIfNztij9ud9gfiHrcNNdkFle7SCujjdAV5lXRox9StUigyJDI3vFJ0KnOJ23Cf2WHZ"
        "bL5gnGR4XcgRtglOw9OGxwx+4SZ/lhRomtRTnBMuDfnDHnGZnKMWa4PoBNpCiwj7n9MwodCwydhsmm+eYu4w9uJXkU/VMXKx"
        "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"
        "Fvx/ngn5v9f/xSb/7++/AaZVqm4="
    ),
}


if __name__ == "__main__":
    try:
        try:
            sys.setswitchinterval(0.001)     # الواجهة تاخد دورها بسرعة والطباعة شغالة
        except Exception:
            pass
        if tk is None:
            _fatal_report("tkinter is not available in this Python.\n\nReinstall Python from python.org and tick tcl/tk.")
            raise SystemExit(1)
        if "--cleanup" in sys.argv:
            cleanup_elevated([a for a in sys.argv[sys.argv.index("--cleanup") + 1:] if not a.startswith("-")])
            raise SystemExit(0)
        _arm_crash_log()
        _app = App()
        try:
            _app.after(300000, _app._beat)
        except Exception:
            pass
        _app.mainloop()
    except SystemExit:
        raise
    except BaseException:
        _fatal_report(traceback.format_exc())
        raise
