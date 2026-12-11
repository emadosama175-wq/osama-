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
            with open(os.path.join(folder, "error_log.txt"), "w", encoding="utf-8") as f:
                f.write(tb)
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
VERSION = "207"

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


def _enh_p(p):
    """إعدادات التحسين: حدة، وأقصى بياض للورقة، وقوة التباين، وإزالة النقط، والنمط."""
    p = p or {}
    try:
        sharp = max(0.0, min(2.0, float(p.get("sharp", 70)) / 100.0 * 1.2))
    except Exception:
        sharp = 0.84
    try:
        paper = max(180.0, min(255.0, float(p.get("paper", 236))))
    except Exception:
        paper = 236.0
    try:
        gamma = max(0.6, min(2.6, float(p.get("gamma", 1.35))))
    except Exception:
        gamma = 1.35
    dv = p.get("despeckle", 100)
    if isinstance(dv, bool):
        dv = 100.0 if dv else 0.0
    try:
        spec = float(dv)
    except Exception:
        spec = 100.0
    spec = max(0.0, min(100.0, spec))
    mode = str(p.get("mode") or "color").strip().lower()
    if mode not in ("color", "gray"):      # الأبيض والأسود اتشال: أي إعداد محفوظ قديم يبقى رمادي
        mode = ("gray" if mode in ("bw", "b&w", "b/w", "black", "black & white", "black&white", "mono")
                else "color")
    return sharp, paper, gamma, spec, mode


def _enhance_pil(img, p=None):
    """النسخة الاحتياطية (من غير OpenCV): خلفية بيضاء + إزالة الظلال واللون الأصفر."""
    sharp, paper, gamma, despeckle, mode = _enh_p(p)
    img = img.convert("RGB")
    w, h = img.size
    sw, sh = max(8, w // 8), max(8, h // 8)
    # 1) لون الورقة المحيطة بكل نقطة (من السطوع) -> نشيل الظل
    small = img.convert("L").resize((sw, sh), Image.BILINEAR).filter(ImageFilter.MaxFilter(9))
    gain = small.filter(ImageFilter.GaussianBlur(3)).resize((w, h), Image.BICUBIC).point(_GAIN)
    cpu_yield()                      # خطوة تقيلة خلصت: الواجهة تاخد دورها
    chans = []
    for ch in img.split():
        c = ImageChops.multiply(ch, gain).point(_X3)
        # 2) توازن الأبيض: لون الورقة نفسه (غالب الصفحة) يتحول لأبيض في كل قناة
        hist, acc, p = c.histogram(), 0, 255
        for v in range(256):
            acc += hist[v]
            if acc >= w * h * 0.85:
                p = max(v, 100)
                break
        k = 255.0 / p
        chans.append(c.point([min(255, int(i * k)) for i in range(256)]))
        cpu_yield()                  # قناة خلصت (٣ قنوات): نفسح للواجهة
    out = Image.merge("RGB", chans)
    # 3) منحنى تباين: الورقة أبيض صريح والحروف أغمق
    wh = int(max(180, min(254, paper)))
    lut = [255 if i >= wh else int(255 * (i / float(wh)) ** (gamma * 1.2)) for i in range(256)]
    out = out.point(lut * 3)
    cpu_yield()
    if mode == "gray":
        out = out.convert("L").convert("RGB")
    elif mode == "bw":
        out = out.convert("L").point(lambda v: 255 if v > 140 else 0).convert("RGB")
    if despeckle > 0:
        out = out.filter(ImageFilter.MedianFilter(5 if despeckle > 55 else 3))
        cpu_yield()                  # إزالة النقط أبطأ خطوة
    if sharp > 0.02:
        out = out.filter(ImageFilter.UnsharpMask(radius=1.5, percent=int(60 + sharp * 55), threshold=2))
    return out


def _enhance_cv(img, dpi=None, p=None):
    """تحسين صور الموبايل بأسلوب السكانر الاحترافي:
    1) نقدّر إضاءة الورقة في كل نقطة (من نسخة مصغرة) ونشيل الظلال والإضاءة المش متساوية،
    2) نوازن لون الورقة (المصفر) مرة واحدة على الصفحة كلها من غير ما نبوّظ ألوان الصور والمربعات الغامقة،
    3) نضبط المستويات: الورقة أبيض صريح والحبر أغمق، 4) نوضّح حواف الحروف حسب دقة الصورة."""
    sharp, paper_w, gamma, despeckle, mode = _enh_p(p)
    rgb = np.array(img.convert("RGB"))
    h, w = rgb.shape[:2]
    bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
    del rgb
    # ---- 1) إضاءة الورقة: closing (يمسح الحروف الرفيعة) على نسخة صغيرة
    k = min(1.0, 900.0 / max(h, w))
    small = cv2.resize(bgr, (max(16, int(w * k)), max(16, int(h * k))), interpolation=cv2.INTER_AREA)
    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    p92 = float(np.percentile(gray, 92))
    if p92 < 100 or float(np.mean(gray > 0.85 * p92)) < 0.15:
        return img.convert("RGB")                  # مفيش ورقة فاتحة واضحة (صورة فوتوغرافية/غامقة): ما نبوّظهاش
    ks = max(9, int(max(small.shape[:2]) * 0.03)) | 1
    se = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (ks, ks))
    med = cv2.medianBlur(cv2.morphologyEx(gray, cv2.MORPH_CLOSE, se), ks | 1)
    bgl = cv2.GaussianBlur(med, (0, 0), ks / 2.5)
    paper = max(60.0, float(np.percentile(bgl, 92)))
    # مربعات/صور غامقة بحواف حادة: مش ظل، فنسيبها زي ما هي (الظل بيتدرج بنعومة، والمربع له حافة حادة)
    # مربعات/صور غامقة جدًا (أغمق بكتير من أي ظل): نسيبها زي ما هي بدل ما تتحول لأزرق/رمادي فاتح
    cand = (med < paper * 0.30).astype(np.uint8)
    cnt, lab, stats, _ = cv2.connectedComponentsWithStats(cand, connectivity=8)
    keep = np.zeros_like(cand)
    tiny = max(30, int(0.002 * cand.size))
    for i in range(1, cnt):
        if stats[i, cv2.CC_STAT_AREA] >= tiny:
            keep[lab == i] = 1
    if keep.any():       # الإضاءة جوه المربع الغامق نقدّرها من الورق حواليه، فيطلع بلونه الحقيقي والكلام فيه أبيض
        hole = cv2.dilate(keep, se) * 255
        if int(np.count_nonzero(hole)) < hole.size * 0.9:
            bgl = cv2.GaussianBlur(cv2.inpaint(bgl, hole, 5, cv2.INPAINT_TELEA), (0, 0), ks / 2.5)
        else:
            bgl[:] = int(paper)
    bgl = np.maximum(bgl, int(paper * 0.42))        # حد أدنى للمناطق الغامقة الباقية
    bgl = cv2.resize(bgl, (w, h), interpolation=cv2.INTER_CUBIC)
    # ---- 2) توازن لون الورقة (مرة واحدة للصفحة كلها)
    pc = [max(40.0, float(np.percentile(c, 92))) for c in cv2.split(cv2.GaussianBlur(small, (0, 0), 3))]
    chans = [cv2.divide(c, bgl, scale=min(400.0, 255.0 * paper / pcv)) for c, pcv in zip(cv2.split(bgr), pc)]
    del bgr, bgl
    out = cv2.merge(chans)
    del chans
    # ---- 3) مستويات: الورقة أبيض والحبر أغمق (gamma خفيف يغمّق أنصاف الدرجات فيبان الكلام)
    g2 = cv2.cvtColor(cv2.resize(out, (max(16, int(w * k)), max(16, int(h * k))), interpolation=cv2.INTER_AREA),
                      cv2.COLOR_BGR2GRAY)
    black = float(np.clip(np.percentile(g2, 0.4), 0, 110))
    white = paper_w
    if white - black < 25:
        white = black + 25
    x = np.arange(256, dtype=np.float32)
    lut = (255.0 * np.clip((x - black) / (white - black), 0, 1) ** gamma).astype(np.uint8)
    cv2.LUT(out, lut, dst=out)
    if despeckle > 0:
        out = cv2.medianBlur(out, 5 if despeckle > 55 else 3)
    # ---- 4) توضيح الحواف بقوة تناسب دقة الصورة
    est = float(dpi) if dpi else max(h, w) / 11.7
    sigma = float(np.clip(est / 200.0, 0.8, 3.0))
    if sharp > 0.02:
        soft = cv2.GaussianBlur(out, (0, 0), sigma)
        cv2.addWeighted(out, 1.0 + sharp, soft, -sharp, 0, dst=out)
        del soft
    if mode == "gray":
        out = cv2.cvtColor(cv2.cvtColor(out, cv2.COLOR_BGR2GRAY), cv2.COLOR_GRAY2BGR)
    elif mode == "bw":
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


def _contains_ink(quad, ink):
    """نسبة الكلام الموجود جوه المستطيل (المستطيل الصح لازم يشمل الكتابة كلها تقريباً)."""
    total = int(np.count_nonzero(ink))
    if total < 30:
        return 1.0
    m = np.zeros(ink.shape, np.uint8)
    c = quad.mean(axis=0)
    cv2.fillConvexPoly(m, (c + (quad - c) * 1.03).astype("int32"), 255)
    return float(np.count_nonzero(cv2.bitwise_and(ink, m))) / total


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


def _quad_score(quad, shape, cnt_area, ink=None, edge=None):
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
    if ink is not None:
        keep = _contains_ink(quad, ink)
        if keep < 0.6:
            return 0.0
        score *= keep ** 4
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
    ink = _ink_mask(gray)
    sob = cv2.GaussianBlur(gray, (5, 5), 0)
    mag = cv2.magnitude(cv2.Sobel(sob, cv2.CV_32F, 1, 0, ksize=3), cv2.Sobel(sob, cv2.CV_32F, 0, 1, ksize=3))
    edge = cv2.dilate((mag > 14).astype("uint8"), np.ones((7, 7), np.uint8))
    best, best_s = None, 0.0
    for c in cands:
        if cv2.contourArea(c) < 0.15 * w * h:
            continue
        q = _quad_from_contour(c)
        sc = _quad_score(q, (h, w), cv2.contourArea(c), ink, edge)
        if sc > best_s:
            best, best_s = q, sc
    if best_s < 0.3:
        q = _content_quad(ink, (h, w))
        if q is not None and _quad_score(q, (h, w), cv2.contourArea(q), ink) > 0:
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
        quad = _refine_quad(cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY), quad.astype("float32"))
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
    return dict(quad=quad, size=(float(cw), float(ch)), kind=kind)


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


def effective_sizes(doc, sizes, pages, S):
    """مقاسات الصفحات بعد القص (للصفحات المتصورة فقط ولو التحسين شغال)."""
    if not (S.get("enhance") and HAS_CV):
        return sizes
    out = list(sizes)
    for p in pages:
        if p is None:
            continue
        fx = scan_fix(doc, p)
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
        return img.rotate(best_ang, resample=Image.BICUBIC, expand=False, fillcolor="white")
    except Exception:
        return img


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
        fx = scan_fix(doc, pl["page"]) if (S.get("enhance") and _crop > 0) else None
        _ss = (_ss_factor(pl["w"], pl["h"])
               if (ss and S.get("enhance") and (fx or page_is_scan(page))) else 1.0)
        _sc = pl["sc"] * _ss   # المعاينة بترسم أعلى وتنعّم في الآخر، عشان التحسين يبقى زي الطباعة
        if fx:      # صورة موبايل: قص الورقة + تعديل الميل، وبعدين التحسين
            tile = warp_page(page_renderer(page, _sc, None, S["markups"]), fx, _sc)
            tile = _trim_paper(tile)                 # الحواف الغامقة الزايدة
            tile = _straighten_page(tile)            # الميل اللي فاضل
            if _crop > 1:                            # «قص أكتر»: شريط زيادة بسيط
                _m = min(0.008, 0.00008 * _crop)
                _tw, _th = tile.size
                _dx, _dy = int(_tw * _m), int(_th * _m)
                if _dx or _dy:
                    tile = tile.crop((_dx, _dy, _tw - _dx, _th - _dy))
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
    if S["gray"]:      # رمادي: كل صفحة بتتحول رمادي (درجات) قبل ما تتبعت للطابعة
        img = img.convert("L")
    return img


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
    eff = effective_sizes(doc, sizes, pages, S) if (pages and doc is not None) else sizes
    land = decide_landscape(eff, pages, S) if pages else False
    Wmm, Hmm = (297, 210) if land else (210, 297)
    cw, ch = max(120, int(cw)), max(160, int(ch))
    dpi = min((cw - 8) / (Wmm / MM), (ch - 8) / (Hmm / MM))
    geo = preview_geo(land, dpi)
    img, zoom = Image.new("RGB", (int(geo.W), int(geo.H)), "white"), ""
    err = False
    ci = min(cur, n) - 1 if n else -1
    if pages and doc is not None:
        if numbered and num_pt is None:
            num_pt = cached_text_size(doc, pages)
        for sh in build_sheets(eff, pages, geo, S):
            hit = [p for p in sh if p["page"] == ci]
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
    return dict(img=img, zoom=zoom, Wmm=Wmm, Hmm=Hmm, size=(eff[ci] if 0 <= ci < n else None), err=err)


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
    if not S.get("smart"):
        return S
    out = dict(S)
    man = set(S.get("manual") or ())

    def put(k, v):
        """القيمة الأوتوماتيك بتتحط بس لو هو ماظبطهاش بإيده."""
        if k not in man:
            out[k] = v

    put("reverse", False)
    put("scale_mode", "fit")
    put("autorotate", True)
    put("autocenter", True)
    put("duplex", True)
    try:
        _km = S.get("kind_map") or {}
        _kind = _km.get(path) or cached_kind(doc)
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
        cfg = S.get("smart_slides") or {}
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
        if S["gray"]:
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
                        progress(dict(file=os.path.basename(path), plan=dict(
                            jid=jid, copies=(copies if _normal else 1), together=together,
                            n_sheets=(len(sheets) if _normal else max(1, len(job["sides"]))),
                            total=(total if _normal else len(job["sides"])),
                            labels=[sheet_pages_label(x) for x in job["sides"]])))
                    except Exception:
                        pass
                for sh in job["sides"]:
                    if stop is not None and stop.is_set():
                        break
                    report(sent)
                    if sh is not prev:
                        with _render_slot():     # مكنة واحدة أو اتنين بترسم في نفس الوقت، مش كلهم
                            with slow_op(_slow_emit, "render page %d" % (sent + 1)):
                                img = render_sheet(doc, sh, geo, S, number=number, stats=stats,
                                                   num_pt=num_pt)
                        if price_text and sent == 0:
                            img = draw_price_box(img, price_text, geo)
                        dib = ImageWin.Dib(img)
                        prev = sh
                    _dev(jdc.StartPage)
                    dib.draw(jdc.GetHandleOutput(), (-ox, -oy, pw - ox, ph - oy))
                    _dev(jdc.EndPage)
                    sent += 1
                    cpu_yield()              # بعد كل ورقة: الواجهة تلحق ترد على الدوسات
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
TB_DEFAULT = ("number", "tray", "smart", "sizes", "crop", "merge", "price")   # ترتيب زراير شريط الملفات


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
PAPER_ALERT_SECS = 10.0          # بعد أول حركة ماوس: النافذة تقفل لوحدها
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


def draw_card(cv, w, h, name, fonts, tray=0.85, countdown=None, hint=True, kind="paper"):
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

    # العنوان
    cv.text(w / 2.0, S(388), "الورق محشور" if jam else "محتاجة ورق", S(62), "bold",
            JAM_INK if jam else INK, "s", rtl=True)

    # اسم المكنة: كبير وواضح، وبيتصغّر لو الاسم طويل
    size = S(30)
    while size > S(15) and cv.textwidth(name, size, "bold") > w - S(120):
        size -= max(1.0, S(1))
    tw = cv.textwidth(name, size, "bold")
    pill_w = tw + S(52)
    y0 = S(400)
    cv.rrect(w / 2.0 - pill_w / 2.0, y0, w / 2.0 + pill_w / 2.0, y0 + S(52), S(26), NAME_BG, NAME_EDGE,
             max(1.0, S(1.5)))
    cv.text(w / 2.0, y0 + S(26), name, size, "bold", NAME_INK, "center")

    if hint:
        if jam:
            cv.text(w / 2.0, S(488), "افتح المكنة وشيل الورق المحشور وكمّل الطباعة", S(20), "normal",
                    MUTED, "center", rtl=True)
        else:
            cv.text(w / 2.0, S(488), "حطّ ورق في الدرج وكمّل الطباعة", S(20), "normal", MUTED,
                    "center", rtl=True)
        cv.text(w / 2.0, S(516), "تدوس على النافذة أو Esc عشان تقفلها", S(15), "normal", "#A6AEBA",
                "center", rtl=True)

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


def alert_voice_info():
    """(في صوت؟ عربي؟ اسمه) — للشرح في الإعدادات، من غير ما نغيّر أي حاجة."""
    info = dict(any=False, arabic=False, name="")
    if not HAS_COM:
        return info
    com = False
    try:
        pythoncom.CoInitialize()
        com = True
    except Exception:
        pass
    try:
        v = win32client.Dispatch("SAPI.SpVoice")
        info["any"] = True
        try:
            info["name"] = str(v.Voice.GetDescription())
        except Exception:
            pass
        try:
            ar = v.GetVoices("Language=401", "")      # 401 = عربي
            if ar.Count > 0:
                info["arabic"] = True
                try:
                    info["name"] = str(ar.Item(0).GetDescription())
                except Exception:
                    pass
        except Exception:
            pass
    except Exception:
        pass
    finally:
        if com:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    return info


def _fill_printer(text, names):
    """{printer} أو {اسم المكنة} في جملته يتحولوا لاسم المكنة الحقيقي."""
    s = str(text or "")
    nm = u"، ".join([str(n) for n in (names or []) if n])
    for k in ("{printer}", "{name}", "{المكنة}", "{اسم المكنة}", "{اسم_المكنة}"):
        if k in s:
            s = s.replace(k, nm)
    return re.sub(r"\s{2,}", " ", s).strip()


def make_sapi_voice():
    """(الصوت، عربي؟) من ويندوز نفسه. (None, False) لو مفيش صوت خالص."""
    if not HAS_COM:
        return None, False
    try:
        v = win32client.Dispatch("SAPI.SpVoice")
    except Exception:
        return None, False
    arabic = False
    try:
        ar = v.GetVoices("Language=401", "")      # 401 = عربي
        if ar.Count > 0:
            v.Voice = ar.Item(0)
            arabic = True
    except Exception:
        arabic = False
    return v, arabic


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

    # ---------- إعداد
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
        self._names, self._jam_names = paper, jam
        self._rebuild()

    def set_text(self, txt):
        """جملته هو. فاضية = التنبيه الأصلي بالمقاطع زي ما كان."""
        self._text = str(txt or "").strip()

    def set_jam_text(self, txt):
        """جملة الحشر. فاضية = الجملة الافتراضية بنفس الروح."""
        self._jam_text = str(txt or "").strip()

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
        if voice is not None and (arabic or not _has_arabic(line)):
            secs = min(40.0, 2.5 + len(line) / 11.0)     # على قد طول الجملة
            if self._say(voice, line, ev, secs):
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
        """التنبيه الأصلي: «أنا مكنة» + اسم المكنة + «حد يحطلي ورق...»."""
        self._play("intro", ev)
        if ev.is_set():
            return True
        names = [n for n in (names or []) if n]
        failed = False
        if voice is not None and names:
            if not arabic:                       # اسم عربي من غير صوت عربي: ما نقراهوش غلط
                names = [n for n in names if not _has_arabic(n)]
            if names and not self._say(voice, u"، ".join(names), ev):
                failed = True                    # الصوت وقع: من هنا ورايح المقاطع بس
        if ev.is_set():
            return True
        self._play("outro", ev)
        return not failed

    def _jam_round(self, ev, voice, arabic, names):
        """الحشر: جملة واحدة بنفس الروح. من غير مقاطع الورق — دي بتقول «عايزة ورق» غلط."""
        p = custom_alert_wav("jam")          # paper_jam.wav لو حاطه بياخد مكان الكلام
        if p and self._play_file(p, ev):
            return True
        if ev.is_set():
            return True
        line = jam_default_text(names)
        if voice is not None and (arabic or not _has_arabic(line)):
            secs = min(40.0, 2.5 + len(line) / 11.0)
            if self._say(voice, line, ev, secs):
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
            info = alert_voice_info()
            if not info.get("any") or (_has_arabic(txt) and not info.get("arabic")):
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
                if voice is None and not self._tried:
                    self._tried = True
                    try:
                        voice, arabic = make_sapi_voice()
                    except Exception:
                        voice, arabic = None, False
                t0 = time.time()
                try:
                    ok = self._round_all(ev, voice, arabic)
                except Exception:
                    ok = True
                if ok is False:
                    voice, arabic = None, False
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
            draw_card(TkCanvas(cv, self.family), w, h, name, None, kind=(d.get("kind") or "paper"))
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
        """أول حركة ماوس أو كليك أو زرار: نبدأ العدّ التنازلي (١٠ ثواني) وبعدها النوافذ تقفل."""
        if not self.wins or self._after is not None:
            return
        try:
            self._after = self.app.after(int(PAPER_ALERT_SECS * 1000), self.close_all)
        except Exception:
            self._after = None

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
    """بيسأل ويندوز كل شوية: مين محتاج ورق؟ كل مكنة في خيط لوحدها عشان مكنة معلّقة ما توقفش الباقي."""

    def __init__(self, app):
        threading.Thread.__init__(self, daemon=True)
        self.app = app
        self.stop_ev = threading.Event()
        self._wmi_at = {}
        self._next = {}          # مكنة بطيئة (شبكة مقفولة): منسألهاش كل ٥ ثواني
        self._pending = {}       # مكنة -> سؤال لسه ماشي في خيط لوحده

    def stop(self):
        self.stop_ev.set()

    @staticmethod
    def _probe(name, wmi, box):
        try:
            box["v"] = problem_state_map([name], (name,) if wmi else ())[name]
        except Exception:
            box["v"] = None

    def _start_due(self, now):
        names = [n for n in (getattr(self.app, "all_printers", None) or [])
                 if n and now >= self._next.get(n, 0.0) and n not in self._pending]
        for n in names:
            wmi = now - self._wmi_at.get(n, 0.0) >= PAPER_ALERT_WMI_EVERY
            if wmi:
                self._wmi_at[n] = now
            box = {"t0": now, "v": None}
            th = threading.Thread(target=self._probe, args=(n, wmi, box), daemon=True)
            box["th"] = th
            self._pending[n] = box
            th.start()

    def _collect(self, now):
        states = {}
        for n, box in list(self._pending.items()):
            th = box.get("th")
            if th is not None and th.is_alive():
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
                         phys_frac=d.get("frac", 0.0), phys_sheets=d.get("printed_all", 0),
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
            if S["smart"]:
                for j in jobs:
                    self.shared.put(j)
            else:
                own = distribute(jobs, printers, S["dist_mode"])
        self.st["pending"] = sum(len(v) for v in own.values()) + self.shared.qsize()
        return own

    def run(self):
        own = self.build()
        self.emit(("rep", "plan", None, {"files": self.st["pending"]}))
        if self.st["pending"] == 0:
            return self.st
        threads = [threading.Thread(target=self.worker, args=(p, own[p]), daemon=True,
                                    name="print:%s" % p) for p in self.printers]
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
        ctx = dict(plans=[], sent_all=threading.Event(), watcher=None)
        try:
            self._work(printer, own, ctx)
        finally:
            ctx["sent_all"].set()
            if ctx["watcher"] is not None:          # نستنى الماكينة تخلص طباعة فعلًا (مش بس الإرسال)
                ctx["watcher"].join()
            self.emit(("rep", "end", printer, {"done": self.done_by.get(printer, 0), "stopped": self.stop.is_set()}))

    def _watch(self, printer, plans, sent_all, n_files):
        """يراقب طابور الطابعة: كام ورقة اتطبعت فعلًا، ونحن في أنهي نسخة وصفحة، وفي مشكلة (ورق/أوفلاين)؟
        كل اللي هنا من win32print وSNMP بس: مفيش أي PowerShell في الطريق ده."""
        t0 = time.time()
        first_seen = {}
        seen = set()
        host, c0 = None, None
        try:                              # عنوان المكنة وعدّادها: مرة واحدة في أول الشغل وبعد كده محفوظين
            host = printer_host(printer)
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
                note, cur = "", None
                info_by_jid = {}           # لكل أمر: لسه في الطابور؟ كام صفحة طلعت منه؟ قبله شغل؟
                head_jid = None            # أول أمر لسه ما خلصش: هو اللي ممكن يكون بيطبع دلوقتي
                for pl in snap:
                    j = jobs.get(pl["jid"])
                    if j is not None:
                        seen.add(pl["jid"])
                    if j is not None and not (j["Status"] & DONE_JOB):
                        p = max(0, min(int(j.get("PagesPrinted", 0) or 0), pl["total"]))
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
                        info_by_jid[pl["jid"]] = dict(in_queue=True, pages_printed=0, completed=False,
                                                      ahead=head_jid is not None)
                    else:
                        p = pl["total"]
                        files_done += 1
                        info_by_jid[pl["jid"]] = dict(in_queue=False, pages_printed=pl["total"], completed=True)
                    if pl["jid"] in info_by_jid and not info_by_jid[pl["jid"]]["completed"] and head_jid is None:
                        head_jid = pl["jid"]
                    done_all += p
                    total_all += pl["total"]
                d = dict(left=left, note=note, numbers=False, src="send")
                p_all, src_name = None, ""
                if snap and host and c0 is not None:      # عدّاد المكنة: طلب مشترك كل ٣ ثواني على الأكثر
                    c = snmp_shared([host]).get(host)
                    if c is not None and c >= c0:
                        p_all, src_name = c - c0, "printer"
                counter_map = None        # كام ورقة من كل أمر خرجت من المكنة (من عدّادها)
                if p_all is not None:
                    idx, base = 0, 0
                    while idx < len(snap) - 1 and p_all - base >= snap[idx]["total"]:
                        base += snap[idx]["total"]
                        idx += 1
                    pl = snap[idx]
                    p = max(0, min(p_all - base, pl["total"]))
                    counter_map = {}
                    for k, plx in enumerate(snap):
                        counter_map[plx["jid"]] = (plx["total"] if k < idx else (p if k == idx else 0))
                    i = max(0, min(p, pl["total"] - 1))
                    est = total_all + max(0, n_files - len(snap)) * (total_all / float(len(snap)))
                    d.update(numbers=True, src=src_name, file=pl["file"], file_i=pl["file_i"],
                             copies=pl["copies"],
                             copy=copy_position(i, pl["n_sheets"], pl["copies"], pl["together"])[0],
                             page=pl["labels"][i] if i < len(pl["labels"]) else "", done=p,
                             total=pl["total"], frac=(p_all / est) if est else 0.0,
                             printed_all=p_all, files_done=idx)
                elif cur is not None and not cur[2]:          # مفيش عدّاد: أرقام الدرايفر
                    pl, p = cur[0], cur[1]
                    i = max(0, min(p, pl["total"] - 1))
                    est = total_all + max(0, n_files - len(snap)) * (total_all / float(len(snap)))
                    d.update(numbers=True, file=pl["file"], file_i=pl["file_i"], copies=pl["copies"],
                             copy=copy_position(i, pl["n_sheets"], pl["copies"], pl["together"])[0],
                             page=pl["labels"][i] if i < len(pl["labels"]) else "", done=p,
                             total=pl["total"], frac=(done_all / est) if est else 0.0,
                             printed_all=done_all, files_done=files_done, src="driver")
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
        try:                              # نقرا عدّاد المكنة قبل ما نبدأ، عشان الفرق يبقى صح
            _h = printer_host(printer)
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
                            target=self._watch, args=(printer, ctx["plans"], ctx["sent_all"], n_files), daemon=True)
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
                self.done_by[printer] = done
                with self.lock:
                    st["ok"] += 1
                    st["pending"] -= 1
                self.emit("OK   %s -> %s%s" % (label, printer, (" (" + info + ")") if info else ""))
                rep("cut" if self.stop.is_set() else "ok", file=label)
                tile("%d done" % done)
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
        tile("%d done" % done if done else "idle")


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
    """كل صفحة تتحط في صفحة جديدة بالمقاس المطلوب (نفس الاتجاه، من غير قص ولا تشويه، متوسطة)."""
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
            r = src[i].rect
            w, h = wh_mm[0] * 72 / 25.4, wh_mm[1] * 72 / 25.4
            if r.width > r.height:
                w, h = h, w
            np_ = out.new_page(width=w, height=h)
            np_.show_pdf_page(np_.rect, src, i, keep_proportion=True)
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

        def handle(self, kind, printer, d):
            events = self.model.apply(kind, printer, d)
            if printer in self.widgets:
                self._refresh_row(printer)
            self._refresh_summary()
            self._schedule_drops()
            return events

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
            self._slide_cfg = self.cfg.get("slide_cfg") if isinstance(self.cfg.get("slide_cfg"), dict) else None
            # آخر اختيار سلايدات اتأكد (٢ ولا ٤ + الترتيب): بيفضل محفوظ حتى بعد مسح القايمة
            _sl = self.cfg.get("slide_last")
            self._slide_last = {"n": str(_sl.get("n")), "lang": str(_sl.get("lang") or "ar")} \
                if isinstance(_sl, dict) and str(_sl.get("n")) in ("2", "4") else None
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
            self.enh_rects = {}                   # ملف -> {رقم الصفحة: [x0,y0,x1,y1] بنسب}
            try:
                for _k, _d in (self.cfg.get("enh_rects") or {}).items():
                    if isinstance(_d, dict):
                        self.enh_rects[str(_k)] = {int(_p): [float(x) for x in _v]
                                                   for _p, _v in _d.items() if len(_v) == 4}
            except Exception:
                self.enh_rects = {}
            ec = self.cfg.get("enh_cfg") if isinstance(self.cfg.get("enh_cfg"), dict) else {}
            self.enh_cfg = dict(sharp=70, paper=236, gamma=135, despeckle=100, crop=100, mode="color")
            for k in list(self.enh_cfg):
                if k in ec:
                    try:
                        v = ec[k]
                        if k in ("despeckle", "crop"):
                            self.enh_cfg[k] = 100 if v is True else (0 if v is False else int(round(float(v))))
                        else:
                            self.enh_cfg[k] = type(self.enh_cfg[k])(v)
                    except Exception:
                        pass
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
                              "ورق، أو بعد ١٠ ثواني من أول حركة ماوس.",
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
            ttk.Label(f, text=self._voice_note(), wraplength=580, foreground="#7a7a7a").grid(
                row=8, column=0, columnspan=3, sticky="w", pady=(2, 0))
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
                    "paper_alert": bool(self.paper_alert.get()),
                    "paper_alert_text": str(getattr(self, "v_alert_text", None).get()
                                            if getattr(self, "v_alert_text", None) is not None else
                                            (self.cfg.get("paper_alert_text") or "")).strip(),
                    "paper_jam_text": str(getattr(self, "v_jam_text", None).get()
                                          if getattr(self, "v_jam_text", None) is not None else
                                          (self.cfg.get("paper_jam_text") or "")).strip(),
                    "tray_cfg": dict(self.cfg.get("tray_cfg") or {})}

        def save_now(self):
            try:
                save_settings(self.collect_settings())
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

        def _voice_note(self):
            """سطر بيقول له صوته هيتكلم إزاي — قبل ما يعتمد على الجملة."""
            try:
                p = custom_alert_wav()
                if p:
                    return "الصوت: ملف %s اللي جنب البرنامج (أحسن من أي كلام آلي)." % os.path.basename(p)
                info = alert_voice_info()
                if info.get("arabic"):
                    return "الصوت: %s — عربي، فهيقرا جملتك زي ما هي." % (info.get("name") or "صوت ويندوز")
                if info.get("any"):
                    return ("مفيش صوت عربي على الجهاز (الموجود: %s)، فجملتك مش هتتقري وهيفضل "
                            "التنبيه الأصلي يشتغل. حط ملف اسمه paper_alert.wav جنب البرنامج وهيتشغّل بدل الكلام."
                            % (info.get("name") or "إنجليزي"))
                return ("الجهاز مفيهوش صوت ويندوز خالص، فهيفضل التنبيه الأصلي يشتغل. "
                        "حط ملف اسمه paper_alert.wav جنب البرنامج وهيتشغّل بدل الكلام.")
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
                                    "batch_printer.py وهيتشغّل بدل الكلام.", parent=getattr(self, "_dlg", None))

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
                                    "batch_printer.py وهيتشغّل بدل الكلام.", parent=getattr(self, "_dlg", None))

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
                if bw:
                    vs["gray"] = True
                    try:
                        self.v["gray"].set(True)
                    except Exception:
                        pass
                self.cfg["vars"] = vs
                ec = self.cfg.get("enh_cfg")
                if isinstance(ec, dict):
                    m0 = str(ec.get("mode") or "color").strip().lower()
                    if m0 not in ("color", "gray"):
                        ec["mode"] = "gray"          # النمط المحفوظ "bw" يبقى رمادي
                        self.cfg["enh_cfg"] = ec
                        if isinstance(self.enh_cfg, dict):
                            self.enh_cfg["mode"] = "gray"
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

        def on_close(self):
            try:
                self._paper_stop()
            except Exception:
                pass
            self.save_now()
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
            try:
                gm = float(c.get("gamma", 135)) / 100.0
            except Exception:
                gm = 1.35
            return dict(sharp=float(c.get("sharp", 70)), paper=float(c.get("paper", 236)), gamma=gm,
                        despeckle=float(c.get("despeckle", 100) or 0), mode=str(c.get("mode", "color")))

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
                copies=copies, collate=g("collate"), gray=g("gray"), bw=False, number=g("number"), enhance=g("enhance"),   # bw دايماً False: الأبيض والأسود مابقاش موجود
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
                kind_lang=dict(getattr(self, "_booklet_lang", {}) or {}),
                booklet_lang=str(getattr(self, "_booklet_last", "ar") or "ar"),
                smart_slides=self._slide_cfg, failover=False,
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
            self.cb.grid(row=0, column=1, sticky="w")
            ttk.Button(top, text="Properties", command=self.open_props).grid(row=0, column=2, padx=6)
            self.btn_refresh = ttk.Button(top, text="Refresh", command=self._refresh_all)
            self.btn_refresh.grid(row=0, column=3)
            cb_gray = ttk.Checkbutton(top, text="Print as grayscale", variable=v["gray"])
            cb_gray.grid(row=0, column=4, padx=10)
            self._tip(cb_gray, "Prints in shades of gray instead of color: lighter on ink and faster to send.")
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
            if not isinstance(_order, list) or sorted(_order) != sorted(self._tb):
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
            # آخر زرار ينزل سطر جديد بدل ما يخرج بره اللافته ويختفي (استبدال و Clear).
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
                ttk.Button(self._fb, text="استبدال", command=self.replace_original, width=10),
                ttk.Button(self._fb, text="Clear", command=self.clear, width=10),
            ]
            self.btn_replace = self._fb_btns[3]
            self.btn_replace.bind("<Button-3>", self._replace_menu)
            self._tip(self.btn_replace, "يحط مقاس صفحات كل ملف مختار جوه الملف الأصلي نفسه (استبدال، من غير نسخة). "
                                        "كليك يمين: استبدال بمقاس معيّن زي A4.")
            self._fb_sig = None
            self._fb.bind("<Configure>", self._flow_file_buttons)
            self.after(150, self._flow_file_buttons)
            self.lb_total = ttk.Label(fl, text="Total: 0 pages in 0 files")
            self.lb_total.grid(row=3, column=0, columnspan=5, sticky="w", padx=6, pady=(0, 4))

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
            self._tip(self.rb_split_all, "كل مكنة تطبع نسخة كاملة من كل ملف. الخيار ده بيتقفل لما يبقى فيه ملف عايز نسختين أو أكتر، "
                                         "عشان ميتطبعش نفس العدد على كل مكنة.")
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
        def load_printers(self):
            notes = []
            self.all_printers = list_printers(notes)
            self.printers = [p for p in self.all_printers if p not in self.hidden]
            order = self.cfg.get("printer_order")
            if isinstance(order, list) and order:
                rank = {n: i for i, n in enumerate(order)}
                self.printers.sort(key=lambda n: rank.get(n, len(rank)))
            self.cb["values"] = self.printers
            dp, cur = default_printer(), self.v["printer"].get()
            self.v["printer"].set(cur if cur in self.printers else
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
            self.printers = [p for p in self.all_printers if p not in self.hidden]
            self.cb["values"] = self.printers
            cur, dp = self.v["printer"].get(), default_printer()
            if cur not in self.printers:
                self.v["printer"].set(dp if dp in self.printers else (self.printers[0] if self.printers else ""))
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
            avail = [p for p in self.all_printers if p in self.hidden]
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
            self.paint_tile(n)

        def pick_tile(self, n, ctrl=False):
            """كليك عادي = المكنة لوحدها. Ctrl+كليك = يضيفها أو يشيلها والباقي زي ما هو."""
            if ctrl:
                if n in self.sel:
                    self.sel.discard(n)
                else:
                    self.sel.add(n)
            else:
                self.sel = {n}
            for m in self.tiles:
                self.paint_tile(m)

        def _select_all_tiles(self):
            self.sel = set(self.printers)
            for n in self.tiles:
                self.paint_tile(n)

        def _clear_tiles(self):
            self.sel = set()
            for n in self.tiles:
                self.paint_tile(n)
                if self.tiles[n].get("status"):
                    self.set_tile_status(n, "")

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
            win.minsize(720, 420)
            win.geometry("860x560")
            self._bind_esc_close(win)
            win.columnconfigure(0, weight=1)
            win.rowconfigure(3, weight=1)
            try:
                copies0 = max(1, int(self.v["copies"].get()))
            except Exception:
                copies0 = 1
            v_copies = tk.StringVar(value=str(copies0))
            v_all = tk.IntVar(value=1)                 # الوضع الافتراضي: وجهين (÷2)
            rowvars, cells, sig, dmode = {}, {}, [None], [1]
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

            # ---- رأس الجدول: خانات بتختار الطريقة لكل الملفات مرة واحدة
            hdr = ttk.Frame(win)
            hdr.grid(row=2, column=0, sticky="ew", padx=12)
            body = ttk.Frame(win)
            body.grid(row=3, column=0, sticky="nsew", padx=12, pady=(2, 4))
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
                fr.columnconfigure(0, weight=1)
                fr.columnconfigure(1, minsize=70)
                for c in (2, 3, 4, 5):
                    fr.columnconfigure(c, minsize=122)
                fr.columnconfigure(6, minsize=64)
                fr.columnconfigure(7, minsize=100)
            ttk.Label(hdr, text="File", font=self.f_bold).grid(row=0, column=0, sticky="w", padx=4)
            ttk.Label(hdr, text="Pages", font=self.f_bold).grid(row=0, column=1)
            ttk.Label(hdr, text="Sheets", font=self.f_bold).grid(row=0, column=6)
            ttk.Label(hdr, text="Price (EGP)", font=self.f_bold, anchor="e").grid(row=0, column=7, sticky="e", padx=4)

            def apply_all():
                dmode[0] = max(0, v_all.get())
                for var in rowvars.values():
                    var.set(dmode[0])
                recalc()

            for i, (nm, div) in enumerate(PRICE_MODES):
                ttk.Radiobutton(hdr, text="%s  (\u00f7%d)" % (nm, div), variable=v_all, value=i,
                                command=apply_all).grid(row=0, column=2 + i, sticky="w")

            def auto_all():
                for f, var in rowvars.items():
                    var.set(2 if kinds_map.get(f) == "slides" else 1)
                v_all.set(-1)
                recalc()

            ttk.Button(hdr, text="Auto by file type  (\u0623\u0648\u062a\u0648\u0645\u0627\u062a\u064a\u0643 \u062d\u0633\u0628 \u0627\u0644\u0646\u0648\u0639)",
                       command=auto_all).grid(row=1, column=0, columnspan=8, sticky="w", pady=(6, 0))
            ttk.Separator(hdr, orient="horizontal").grid(row=2, column=0, columnspan=8, sticky="ew", pady=(4, 0))

            # ---- تحت: الإجمالي
            foot = ttk.Frame(win)
            foot.grid(row=4, column=0, sticky="ew", padx=12, pady=(0, 12))
            foot.columnconfigure(0, weight=1)
            lb_info = ttk.Label(foot, text="")
            lb_info.grid(row=0, column=0, sticky="w")
            lb_note = ttk.Label(foot, text="")
            lb_note.grid(row=1, column=0, sticky="w")
            ttk.Label(foot, text="TOTAL  (الإجمالي)", font=self.f_bold).grid(row=0, column=1, sticky="e", padx=(0, 10))
            lb_total = ttk.Label(foot, text="-", font=big, anchor="e")
            lb_total.grid(row=0, column=2, rowspan=2, sticky="e")
            ttk.Label(foot, text="EGP").grid(row=0, column=3, rowspan=2, sticky="sw", padx=(4, 0), pady=(0, 6))

            def recalc(*_):
                price = parse_money(self.sheet_price.get())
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
                        for r in w["radios"]:
                            r.config(text="-")           # الطريقة مش بتغيّر سعر البوكلت
                        self.price_mode[f] = 1              # البوكلت وجهين
                        sh = ((Decimal(int(pages)) / Decimal(2)) * cp_f) if pages else Decimal(0)
                        w["sheets"].config(text=fmt_sheets(sh) if pages else "-")
                        w["price"].config(text=fmt_money(amt_f))
                        new_map[f] = amt_f
                        total += amt_f
                        n_pages += pages or 0
                        n_sheets += sh
                        n_files += 1
                        continue
                    if not pages or price is None:
                        pending += 0 if pages == 0 else (1 if pages is None else 0)
                        for r in w["radios"]:
                            r.config(text="-")
                        w["price"].config(text="-")
                        w["sheets"].config(text="-")
                        continue
                    for i, (nm, div) in enumerate(PRICE_MODES):
                        w["radios"][i].config(text=fmt_money(calc_price(pages, div, price, cp_f, whole)[1]))
                    self.price_mode[f] = rowvars[f].get()
                    sheets, amt = calc_price(pages, PRICE_MODES[rowvars[f].get()][1], price, cp_f, whole)
                    w["sheets"].config(text=fmt_sheets(sheets))
                    w["price"].config(text=fmt_money(amt))
                    new_map[f] = amt
                    total += amt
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
                    w = {"radios": []}
                    ttk.Label(inner, text="%s   (%s)" % (short_text(os.path.basename(f), 32),
                                                         "بوكلت" if book else ("سلايد" if slide else "مستند")),
                              anchor="w").grid(row=r, column=0, sticky="ew", padx=4, pady=3)
                    pg = self.pages.get(f)
                    ttk.Label(inner, text="..." if pg is None else str(pg), anchor="center").grid(row=r, column=1)
                    for i in range(len(PRICE_MODES)):
                        rb = ttk.Radiobutton(inner, text="-", variable=var, value=i, command=recalc)
                        rb.grid(row=r, column=2 + i, sticky="w")
                        if book:                 # سعر البوكلت ثابت: الطريقة مش بتغيّره
                            rb.config(state="disabled")
                        w["radios"].append(rb)
                    w["sheets"] = ttk.Label(inner, text="-", anchor="center")
                    w["sheets"].grid(row=r, column=6)
                    w["price"] = ttk.Label(inner, text="-", font=self.f_bold, anchor="e")
                    w["price"].grid(row=r, column=7, sticky="e", padx=4)
                    cells[f] = w
                if not self.files:
                    ttk.Label(inner, text="No files yet - add the files to the main list and they appear here.",
                              anchor="w").grid(row=0, column=0, columnspan=8, sticky="ew", padx=4, pady=12)
                recalc()

            def poll():
                try:
                    cur = (tuple(self.files), tuple(self.pages.get(f) for f in self.files),
                           tuple(sorted(self.printed_mode.items())),
                           tuple(sorted((self._slide_cfg or {}).items())),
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

            for e in (e_price, e_cop, e_bk):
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
                try:
                    kw, kh = str(key).split("x")
                    kw, kh = float(kw), float(kh)
                except Exception:
                    continue
                if kw <= 0 or kh <= 0:
                    continue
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
            if kind not in ("doc", "slides"):
                return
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
                return "doc"
            try:
                lk = self._learned_kind_mm(self._doc_first_mm(d))
                if lk:
                    return lk                # مقاس اتعلمه من تصحيحاته قبل كده
                return _doc_kind(d, os.path.basename(path))
            except Exception:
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

                if new == "doc":
                    put("handling", "scale")
                    put("scale_mode", "fit")
                    put("orient", "Portrait")
                    put("flip", "long")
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
                if getattr(self, "running", False) or not (0 <= i < len(self.files)):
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
                if not (0 <= i < len(self.files)) or getattr(self, "running", False):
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
                if kind == "slides":                   # سؤال السلايد يتسأل تاني للملف ده
                    self._slide_asked_key = None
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
                todo = [f for f in self.files
                        if f not in self.kind_override and self.kind_cache.get(f) is None]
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
                        self.kind_cache[p] = "doc"
                self.q.put(("kinds",))
            threading.Thread(target=work, daemon=True).start()

        def _on_smart_changed(self):
            """أول ما Smart يتشغّل، البرنامج يعرف الملفات ويحط T/S جنب كل واحد."""
            try:
                if self.v["smart"].get():
                    self._smart_off_by_user = False
                    self._classify_async()
                else:
                    self._smart_off_by_user = True     # هو قفله بإيده: نحترم ده
                self._sync_kinds()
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
                return 3 if str((self._slide_cfg or {}).get("n", "4")) == "4" else 2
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
            old = self._slide_cfg or {}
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
                                "وبعد ما تدوس OK هيكمل لوحده، مش هيسألك تاني.",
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
                    if self._file_kind(f) != "slides":
                        continue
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
            """أول ما ملفات السلايد تتنزل: نافذة السلايد تظهر على طول، من غير ما تستنى Print."""
            try:
                if not self.files or getattr(self, "running", False):
                    return
                if time.time() - getattr(self, "_last_add_ts", 0) < 0.8:
                    self.after(400, self._ask_slide_early)   # لسه بيضيف ملفات: نستنى يخلص
                    return
                key = tuple(sorted(self.files))
                if getattr(self, "_slide_asked_key", None) == key:
                    return
                for f in self.files:          # لسه بيتعرّفوا؟ نستنى نتيجة التصنيف
                    if f not in self.kind_override and self.kind_cache.get(f) is None:
                        return
                has_slide = any(self._kind_quick(f) == "slides" for f in self.files)
                if has_slide and not self.v["smart"].get() and not getattr(self, "_smart_off_by_user", False):
                    self.v["smart"].set(True)     # فيه سلايدات: Smart يتشغّل لوحده
                if not self.v["smart"].get() or not has_slide:
                    self._slide_asked_key = key
                    return
                n_slides, n_docs = self._scan_kinds(self.files)
                self._slide_asked_key = key
                if not n_slides:
                    return
                cfg = self._slide_dialog("%d ملف:  %d سلايد  و  %d مستند" % (len(self.files), n_slides, n_docs),
                                         self._first_slide_lang(self.files))
                if cfg:
                    self._slide_cfg = cfg
                    self._slide_last = dict(cfg)      # آخر اختيار: الطباعة بتمشي عليه من غير سؤال
                    self._apply_smart_panel(cfg)
                    self.save_now()
                    self.schedule_preview()
            except Exception:
                pass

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
                self._slide_cfg = cfg
                self._slide_last = dict(cfg)          # آخر اختيار: الطباعة بتمشي عليه من غير سؤال
                self._apply_smart_panel(cfg)
                msg = ("Smart print: %s سلايد في الصفحة، والترتيب بيتحدد من لغة كل ملف."
                       % cfg["n"])
            else:
                self.v["smart"].set(True)
                msg = "Smart print: مفيش سلايدات، كل الملفات هتطبع طول ووش وضهر."
            self.save_now()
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
            self._snapshot("add")
            was_empty = not self.files        # أول ملفات في دفعة جديدة
            added, new = 0, []
            todo = []
            for p in paths:
                p = os.path.abspath(p)
                if os.path.isdir(p):
                    try:
                        names = sorted(os.listdir(p))
                    except Exception as e:   # فولدر مقفول أو مقطوع: نقلب على اللي بعده بدل ما الدفعة كلها تضيع
                        self._err_log("folder: " + p, "%s: %s" % (type(e).__name__, e))
                        self._notice_once("folder", "مش عارف أقرا الفولدر\n%s\n%s\n\nالتفاصيل في error_log.txt"
                                          % (p, e))
                        continue
                    todo.extend(os.path.join(p, n) for n in names)
                else:
                    todo.append(p)
            items = []
            for f in todo:            # ملف مضغوط من الواتساب: نفكّه ونضيف اللي جواه
                if f.lower().endswith(".zip") and os.path.isfile(f):
                    got = unzip_files(f)
                    if got:
                        items.extend(got)
                        try:
                            self.log.insert("end", "ZIP %s: %d file(s)\n" % (os.path.basename(f), len(got)))
                            self.log.yview_moveto(1)
                        except Exception:
                            pass
                    else:
                        try:
                            self.log.insert("end", "ZIP %s: مفيش ملفات مفهومة جواه\n" % os.path.basename(f))
                        except Exception:
                            pass
                    continue
                items.append(f)
            for f in items:
                if (os.path.isfile(f) and os.path.splitext(f)[1].lower() in EXTS
                        and not os.path.basename(f).startswith("~$") and f not in self.files):
                    self.files.append(f)
                    new.append(f)
                    added += 1
            if added:
                try:
                    self._inherit_copies(new)      # الملف الجديد ياخد رقم النسخ اللي في اللوحة
                except Exception:
                    pass
                self._smart_off_by_user = False    # دفعة جديدة: نشوف تاني لو محتاجة Smart
                if was_empty:                      # دفعة جديدة: سؤال البوكلت يتسأل تاني
                    self._booklet_job_lang = None
                self._auto_sort_files(by_name=True, force=True)
                self._refresh_files()
                self._classify_async()
                self._count_pages_async(new)
                self._convert_async([f for f in new if os.path.splitext(f)[1].lower() in OFFICE])
                self._last_add_ts = time.time()
                self.after(700, self._ask_slide_early)     # نافذة السلايد تظهر على طول
            return added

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
                try:
                    for k, val in (snap.get("vars") or {}).items():     # الإعدادات كمان، مش الملفات بس
                        var = self.v.get(k)
                        if var is not None:
                            try:
                                var.set(val)
                            except Exception:
                                pass
                finally:
                    self._copies_busy = False
                try:                            # وأي توزيع كان مستني يلغي نفسه
                    if getattr(self, "_copies_after", None) is not None:
                        self.after_cancel(self._copies_after)
                except Exception:
                    pass
                self._copies_after = None
                self._slide_cfg = snap.get("slide_cfg")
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


        def _replace_menu(self, event):
            """كليك يمين على «استبدال»: نفس الاستبدال بمقاس معيّن."""
            m = tk.Menu(self, tearoff=0)
            m.add_command(label="استبدال بمقاس الملف نفسه",
                          command=lambda: self.replace_original())
            m.add_separator()
            for lab, wh in _BUILTIN_SIZES.items():
                m.add_command(label="استبدال بـ " + str(lab).split("  ")[0],
                              command=lambda w=wh: self.replace_original(w))
            try:
                m.tk_popup(event.x_root, event.y_root)
            finally:
                try:
                    m.grab_release()
                except Exception:
                    pass

        def replace_original(self, wh_mm=None):
            """مقاس صفحات كل ملف مختار بيتكتب جوه الملف الأصلي نفسه (استبدال، من غير نسخة احتياطية)."""
            sel = list(self.lb_files.curselection())
            paths = [self.files[i] for i in sel if 0 <= i < len(self.files)]
            if not paths:
                messagebox.showinfo("استبدال", "اختار ملف أو أكتر من اللسته الأول، وبعدين دوس استبدال.")
                return
            pdfs = [p for p in paths if os.path.splitext(p)[1].lower() == ".pdf"]
            if not pdfs:
                messagebox.showinfo("استبدال", "الاستبدال بيشتغل على ملفات PDF بس. "
                                               "المختار كله مش PDF، فمفيش حاجة اتعملت.")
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
                self.q.put(("replaced", done, same, fails, pdfs, sel[0] if sel else 0))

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
                self._refresh_files(keep_sel)      # بيعيد قراية الملف المفتوح من القرص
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
                self._reset_slide_cfg()
                self._apply_text_defaults()

        TEXT_DEFAULTS = dict(handling="scale", scale_mode="fit", multi_n="2", multi_order="Horizontal",
                             multi_border=True, multi_gap="5", duplex=True, flip="long",
                             autorotate=True, autocenter=True, orient="Auto portrait/landscape",
                             range="all", pages_text="", subset="All pages in range", reverse=False,
                             paper_by_pdf=False, split="files")

        def _apply_text_defaults(self):
            """مسح الملفات بيرجّع إعدادات النص العادي (A4) بدل إعدادات السلايد."""
            for k, val in self.TEXT_DEFAULTS.items():
                var = self.v.get(k)
                if var is None:
                    continue
                try:
                    var.set(val)
                except Exception:
                    pass
            try:
                self._show_handling()
            except Exception:
                pass

        def clear(self):
            self._snapshot("clear")
            self.files = []
            self._sort_pending = False
            self.done_files.clear()
            self._slide_asked_key = None
            self._clear_split_one()
            self._reset_slide_cfg()
            self._apply_text_defaults()
            try:                       # دفعة جديدة: نلغي المكن اللي كان متحدد
                self._clear_tiles()
            except Exception:
                pass
            self._refresh_files()

        def _reset_slide_cfg(self):
            """مسح الملفات = دفعة جديدة: اختيار الدفعة يتمسح، لكن آخر اختيار محفوظ (slide_last) بيفضل."""
            self._booklet_job_lang = None      # دفعة جديدة: سؤال البوكلت يتسأل تاني
            if self._slide_cfg is not None:
                self._slide_cfg = None
                self.save_now()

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

            def work():
                for p in todo:
                    d = None
                    try:
                        d = open_doc(p)
                        n = d.page_count
                        try:
                            self.kind_cache[p] = _doc_kind(d, os.path.basename(p))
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
            - Full copy on every printer: يتقفل لو أي ملف نسخه ٢ أو أكتر.
            - Pages: يتقفل لو القايمة فيها أكتر من ملف.
            ولو الخيار المقفول كان هو المختار، نرجّع Files (أول اختيار من الشمال)."""
            try:
                many = any(int(self.file_copies.get(f, 1) or 1) > 1 for f in self.files)
            except Exception:
                many = False
            try:
                multi = len(self.files) > 1
            except Exception:
                multi = False
            rb_all = getattr(self, "rb_split_all", None)
            rb_pages = getattr(self, "rb_split_pages", None)
            if rb_all is None and rb_pages is None:
                return
            one = bool(getattr(self, "split_one", None))
            self._set_radio_enabled(rb_all, not many)
            self._set_radio_enabled(rb_pages, (not multi) or one)
            try:
                cur = self.v["split"].get()
            except Exception:
                cur = ""
            if (many and cur == "all") or (multi and cur == "pages" and not one):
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
            """الملفات الجديدة بتاخد عدد النسخ اللي في اللوحة وقت ما اتضافت."""
            n = self._panel_copies()
            if n <= 1:
                return 0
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
            state = {"page": min(max(0, int(self.cur) - 1), n_pages - 1), "after": True, "job": None,
                     "photo": None, "fit": None, "drag": None, "thumbs": {}, "queue": queue.Queue(),
                     "rects": rects}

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

            v_sharp = tk.IntVar(value=int(cfg.get("sharp", 70)))
            v_paper = tk.IntVar(value=int(cfg.get("paper", 236)))
            v_gamma = tk.IntVar(value=int(cfg.get("gamma", 135)))
            try:
                v_spec = tk.IntVar(value=int(round(float(cfg.get("despeckle", 100) or 0))))
            except Exception:
                v_spec = tk.IntVar(value=100)
            try:
                v_crop = tk.IntVar(value=int(round(float(cfg.get("crop", 100) or 0))))
            except Exception:
                v_crop = tk.IntVar(value=100)
            _m0 = str(cfg.get("mode", "color") or "color").strip().lower()
            v_mode = tk.StringVar(value=("gray" if _m0 not in ("color", "gray") else _m0))

            def params():
                try:
                    gm = max(0.6, min(2.6, float(v_gamma.get()) / 100.0))
                except Exception:
                    gm = 1.35
                return dict(sharp=float(v_sharp.get()), paper=float(v_paper.get()), gamma=gm,
                            despeckle=float(v_spec.get()), mode=v_mode.get())

            def current_rect():
                return state["rects"].get(state["page"])

            def page_image(idx):
                """صورة الصفحة زي ما هتتطبع: قص الورقة + تعديل الميل + التحديد اليدوي."""
                sc = 1.7                              # لو أي حاجة فشلت: نفس القديم بالظبط
                try:                                  # نفس قاعدة المعاينة: ٣ أضعاف مقاس العرض
                    _pw, _ph = float(self.doc[idx].rect.width), float(self.doc[idx].rect.height)
                    _cw, _ch = max(160, cv.winfo_width()), max(160, cv.winfo_height())
                    _fit = min(_cw / max(1.0, _pw), _ch / max(1.0, _ph))
                    sc = max(1.2, min(4.2, _fit * _ss_factor(_pw * _fit, _ph * _fit)))
                except Exception:
                    sc = 1.7
                img = render_page(self.doc[idx], sc, None, False)
                if v_crop.get() > 0:
                    try:
                        fx = scan_fix(self.doc, idx)
                        if fx:
                            img = warp_page(img, fx, sc)
                            img = _trim_paper(img)
                            img = _straighten_page(img)
                            if v_crop.get() > 1:
                                m = min(0.008, 0.00008 * v_crop.get())
                                iw, ih = img.size
                                dx, dy = int(iw * m), int(ih * m)
                                if dx or dy:
                                    img = img.crop((dx, dy, iw - dx, ih - dy))
                        elif page_is_scan(self.doc[idx]):
                            img = _trim_paper(img)
                    except Exception:
                        pass
                rc = current_rect()
                if rc:
                    img = crop_norm(img, rc)
                if state["after"]:
                    img = enhance_image(img, dpi=sc * 72.0, p=params())
                return img

            def render():
                try:
                    img = page_image(state["page"])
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
                    lb_page.config(text="صفحة %d من %d%s" % (
                        state["page"] + 1, n_pages, "   (عليها تحديد)" if current_rect() else ""))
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
                               showvalue=0, command=schedule, bg=BG, highlightthickness=0,
                               troughcolor="#e3e7ee", activebackground="#2563eb", width=13,
                               bd=0, sliderrelief="flat", length=250)
                sc_.pack(fill="x", pady=(1, 0))
                ends = ttk.Frame(box)
                ends.pack(fill="x")
                ttk.Label(ends, text=lo_txt, foreground=RED).pack(side="left")
                ttk.Label(ends, text=hi_txt, foreground=GRN).pack(side="right")
                var.trace_add("write", lambda *a: val.config(text=str(var.get())))
                return sc_

            srow("تفتيح الأرضية", v_paper, 200, 255, "أغمق", "أفتح")
            srow("توضيح الكلام", v_sharp, 0, 150, "أهدى", "أوضح")
            srow("التباين", v_gamma, 80, 220, "أضعف", "أقوى")
            srow("إزالة النقط", v_spec, 0, 100, "من غير", "أنضف")
            srow("قص الحواف", v_crop, 0, 100, "من غير", "قص أكتر")

            ttk.Label(right, text="النتيجة:").pack(anchor="w", pady=(12, 0))
            mrow = ttk.Frame(right)
            mrow.pack(anchor="w", fill="x")
            for txt, val in (("ألوان", "color"), ("رمادي", "gray")):
                ttk.Radiobutton(mrow, text=txt, value=val, variable=v_mode,
                                command=schedule).pack(side="right", padx=(0, 10))

            def toggle():
                state["after"] = not state["after"]
                b_prev.config(text="الأصل" if state["after"] else "بعد التحسين")
                render()

            b_prev.config(command=toggle)

            def keep_cfg():
                self.enh_cfg.update(sharp=int(v_sharp.get()), paper=int(v_paper.get()),
                                    gamma=int(v_gamma.get()), despeckle=int(v_spec.get()),
                                    crop=int(v_crop.get()), mode=v_mode.get())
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
            ttk.Button(bar, text="تمام للملف ده", command=apply_one).pack(side="right", padx=(6, 0))
            ttk.Button(bar, text="طبّق على كل الملفات", command=apply_all).pack(side="right", padx=(6, 0))
            if f in self.enh_files:
                ttk.Button(bar, text="شيل التحسين من الملف", command=drop_one).pack(side="right", padx=(6, 0))

            win.bind("<Escape>", lambda e: win.destroy())
            cv.bind("<Configure>", lambda e: schedule())
            draw_strip()
            load_thumbs()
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
                doc = open_doc(src)
                sizes = self._pv_sizes(doc, src)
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
                if doc is not None:
                    try:
                        doc.close()
                    except Exception:
                        pass

        def _pv_make_view(self, job):
            """رسم الصفحة اللي على الشاشة في الخلفية، وبعدين نحطها في الطابور للواجهة."""
            (_tag, path, stamp, page, cw, ch, S, gen, key) = job
            doc = None
            res = None
            try:
                if fitz is None or gen != self._pv_view_gen or self.running:
                    return
                if not path or file_stamp(path) != stamp:
                    return
                src = self._pv_src(path)
                if not src:
                    return
                doc = open_doc(src)
                sizes = self._pv_sizes(doc, src)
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
                if doc is not None:
                    try:
                        doc.close()
                    except Exception:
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
                if fitz is None or gen != self._pv_view_gen or self.running:
                    return
                if not path or file_stamp(path) != stamp:
                    return
                src = self._pv_src(path)
                if not src:
                    return
                with slow_op(self.q.put, "preview rough render"):
                    doc = open_doc(src)
                    sizes = self._pv_sizes(doc, src)
                    page = min(max(1, page), max(1, len(sizes)))
                    res = preview_render(doc, sizes, page, S, cw, ch, rough=True)
                if res and not res.get("err"):
                    res["_px"] = int(res["img"].width) * int(res["img"].height)
                else:
                    res = None
            except Exception:
                res = None
            finally:
                if doc is not None:
                    try:
                        doc.close()
                    except Exception:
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
            self.schedule_preview(40)

        def step(self, d):
            n = len(self.sizes)
            if n:
                self.slider.set(min(n, max(1, self.cur + d)))

        def schedule_preview(self, delay=None):
            """يأجّل رسم المعاينة شوية عشان مايترسمش 20 مرة ورا بعض (delay=0 يعني على طول)."""
            if self._after:
                try:
                    self.after_cancel(self._after)
                except Exception:
                    pass
                self._after = None
            self._after = self.after(120 if delay is None else max(0, int(delay)), self._pv_run)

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
            self.lb_page.config(text="Page %d of %d" % (min(self.cur, n) if n else 0, n))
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
            if S.get("smart") and not self._slide_cfg and files:
                last = getattr(self, "_slide_last", None)
                if isinstance(last, dict) and last:
                    self._slide_cfg = dict(last)      # آخر اختيار عمله: نمشي عليه، مفيش سؤال عند الطباعة
                    if any(self._kind_quick(f) == "slides" for f in files):
                        self._apply_smart_panel(self._slide_cfg)   # اللوحة تبان زي اللي هيتطبع
                    S = self.settings()
                else:
                    n_slides, n_docs = self._scan_kinds(files)     # أول مرة بس: نسأل مرة واحدة
                    if n_slides:
                        cfg = self._slide_dialog("%d ملف:  %d سلايد  و  %d مستند" % (len(files), n_slides, n_docs),
                                                 self._first_slide_lang(files))
                        if cfg:
                            self._slide_cfg = cfg
                            self._slide_last = dict(cfg)
                            self._apply_smart_panel(cfg)
                            self.save_now()
                            S = self.settings()
                        else:                  # لغى سؤال السلايد: منقفلش السمارت لو في بوكلت
                            if not any(self._kind_quick(f) == "booklet" for f in files):
                                S = dict(S, smart=False)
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
            if not printers and self.v["printer"].get():
                printers = [self.v["printer"].get()]
            if not printers:
                messagebox.showwarning("Print", "Choose a printer")
                return
            if not getattr(self, "_jobs", 0):
                self.log.delete(0, "end")
                for n in list(self.tiles):
                    self.set_tile_status(n, "")
                self.report.reset(printers)
                self.after(1200, lambda ps=list(printers): self._ask_missing_ips(ps))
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

        def _ask_missing_ips(self, printers):
            """لو البرنامج مش عارف يوصل لعدّاد ماكينة، يسأل عن الـ IP مرة واحدة ويحفظه."""
            holder = {}

            def work():
                out = []
                for p in printers:
                    try:
                        if (PRINTER_IP.get(p) or "").strip():
                            continue            # هو كتبه بنفسه قبل كده
                        h = printer_host(p)
                        if h and snmp_pages_any(h) is not None:
                            continue            # العدّاد شغال، مش محتاجين نسأل
                        out.append(p)
                    except Exception:
                        pass
                holder["out"] = out

            threading.Thread(target=work, daemon=True).start()

            def poll():                     # نسأل من الترابط الرئيسي بس
                if "out" not in holder:
                    self.after(250, poll)
                    return
                if holder["out"]:
                    self._ip_dialog(holder["out"])

            self.after(250, poll)

        def _ip_dialog(self, printers):
            w = tk.Toplevel(self)
            w.title("Printer IP")
            w.transient(self)
            self._bind_esc_close(w)
            w.resizable(False, False)
            ttk.Label(w, text="البرنامج مش قادر يقرا عدّاد الورق من المكنة دي.\n"
                              "اكتب IP المكنة (زي 192.168.1.50) مرة واحدة وهيفضل محفوظ.",
                      justify="right").grid(row=0, column=0, columnspan=3, sticky="e", padx=10, pady=(10, 6))
            vars_, res = {}, {}
            for i, p in enumerate(printers, start=1):
                ttk.Label(w, text=short_text(self.aliases.get(p) or p, 26)).grid(
                    row=i, column=0, sticky="w", padx=(10, 8), pady=2)
                try:
                    _cur = (PRINTER_IP.get(p) or printer_host(p) or "")
                except Exception:
                    _cur = ""
                var = tk.StringVar(value=_cur)
                ttk.Entry(w, textvariable=var, width=16).grid(row=i, column=1, sticky="w", padx=(0, 8), pady=2)
                lb = ttk.Label(w, text="", width=16)
                lb.grid(row=i, column=2, sticky="w", padx=(0, 10), pady=2)
                vars_[p], res[p] = var, lb
            bar = ttk.Frame(w)
            bar.grid(row=len(printers) + 1, column=0, columnspan=3, sticky="e", padx=10, pady=(8, 10))

            def test():
                vals = {p: (v.get() or "").strip() for p, v in vars_.items()}
                got = {}

                def work():
                    for p, ip in vals.items():
                        if not re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", ip):
                            got[p] = "IP غلط"
                            continue
                        v = snmp_pages_any(ip, timeout=0.6, force=True)
                        got[p] = ("العدّاد: %d" % v) if v is not None else "مفيش رد"
                    got["_done"] = True

                threading.Thread(target=work, daemon=True).start()

                def poll():
                    if not got.get("_done"):
                        w.after(250, poll)
                        return
                    for p in vars_:
                        res[p].config(text=got.get(p, ""))

                w.after(250, poll)

            def save():
                for p, var in vars_.items():
                    val = (var.get() or "").strip()
                    if re.fullmatch(r"\d{1,3}(?:\.\d{1,3}){3}", val):
                        PRINTER_IP[p] = val
                        _SNMP_BAD.pop(val, None)
                try:
                    self.save_now()
                except Exception:
                    pass
                w.destroy()

            ttk.Button(bar, text="جرّب", command=test).pack(side="left", padx=(0, 6))
            ttk.Button(bar, text="Save", command=save).pack(side="left", padx=(0, 6))
            ttk.Button(bar, text="Later", command=w.destroy).pack(side="left")
            w.grab_set()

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
                    locks = [_printer_lock(p) for p in sorted(set(printers))]
                    for lk in locks:
                        lk.acquire()
                    try:
                        Runner(S, items, printers, cur, stop, self.q.put, self.dm_store,
                               copies_by_path=self._copies_for(items, files),
                               mode_for=self._mode_for, printed_mode=self.printed_mode,
                               price_mode=self.price_mode, orig_by_path=orig_of,
                               tracker=self._tracker,
                               recover_enabled=lambda: self._transfer_on).run()
                    finally:
                        for lk in reversed(locks):
                            lk.release()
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
            """إعدادات الطابعة: يسأل مرة واحدة إعدادات أي مكنة، وبعد كده بيفتح نفسها، والتعديل بيتطبق على الكل."""
            name = getattr(self, "prop_printer", "") or ""
            if name not in self.printers:
                name = self._ask_prop_printer()
                if not name:
                    return
                self.prop_printer = name
                self.save_now()
            self.open_props(name)
            dm = self.dm_store.get(name)
            if dm is None:
                return
            for p in self.printers:
                self.dm_store[p] = dm
            try:
                self.log.insert("end", "Printer settings from '%s' applied to %d printer(s)\n"
                                % (self.aliases.get(name) or name, len(self.printers)))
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
            if not printers and self.v["printer"].get():
                printers = [self.v["printer"].get()]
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

        def _drain(self):
            try:
                while True:
                    m = self.q.get_nowait()
                    if isinstance(m, tuple):
                        if m[0] == "tile" and m[1] in self.tiles:
                            self.set_tile_status(m[1], m[2])
                        elif m[0] == "pv":
                            self._pv_swap(m[1], m[2], m[3], m[4] if len(m) > 4 else "crisp")
                        elif m[0] == "slow":
                            self.log.insert("end", m[1] + "\n")
                            self.log.yview_moveto(1)
                        elif m[0] == "pages":
                            self.pages[m[1]] = m[2]
                            self._refresh_row(m[1])
                            self._update_total()
                        elif m[0] == "office":
                            if m[2] is None:
                                self.office_state[m[1]] = "failed"
                                self.log.insert("end", "Cannot convert %s: %s" % (os.path.basename(m[1]), m[3]))
                            else:
                                self.office_state.pop(m[1], None)
                                self.pages[m[1]] = m[2]
                            self._refresh_row(m[1])
                            self._update_total()
                            if m[1] == self.doc_path:
                                self.load_doc(m[1])
                        elif m[0] == "sort":
                            if self._auto_sort_files():
                                self._refresh_files()
                            else:
                                self._sync_kinds()
                            self._auto_smart_if_mixed()
                        elif m[0] == "kinds":
                            self._sync_kinds()
                            self._auto_smart_if_mixed()
                            self.after(200, self._ask_slide_early)
                        elif m[0] == "needpass":
                            if m[1] not in self._pw_queue:
                                self._pw_queue.append(m[1])
                            self.after_idle(self._process_passwords)
                        elif m[0] == "rep":
                            for ev in self.report.handle(m[1], m[2], m[3]):
                                self._report_event(ev)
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
                    self.after(150, self._drain)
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
        "eNrEu3d8FNX3Nz6btkl2s33Te++9957QRIo0KYKCigqooPBRRFGkCiiigKDSewLpIb2QSnohIb33Xjeb7DznnuTz/T6v3+v5"
        "/5dhZu/cuffOLee8z/ucO6xdFh7+qIOiNgZtCNvz2UFDHkVRDDiMN1BU6BOKkqN41Mpl69ZrQ/6yt8JXL1sXvp4D6ZU7v9rj"
        "7mzvBP8cXagPdh7c+QG08v/fH+N/UjT+yf4/x3//FksslpL9P8rJ/q/cBXqeltJztASOWXrm/zpmIWcOnkmhDDkWy879T+n/"
        "1zG7dJ39v9pavFtsaX6ppf/tA43tkpYXDym2v3j8b6uL6TlshbSxOEYyI/T/pP93Tv7b3uLY/rddctC0AqVEsSk1SkxpUCI4"
        "VSkywiY6l06m79NX6R/oT+h1tCNtRevRbJpPS2X9sgE4KZpDq9EatDltQGvTznQY7UpvpNfQAfQ2egO9Cc736KP0Kfom/ZLO"
        "hNZq6G66n+6ilSh1eI8FZUTxQdLkKA6kjKgg6jvqNyqfmqY4DE2GJRwOjLcZ7zA2Mj5l7GaEMFwY+iCifdQIVUflUS1UB9VO"
        "VVNVVDGVSRVS6VQ8FUX9Q31DHaa+pT6lDlHHqXPUTeoS9Qf1gHpCxVGPqEQoE0M9pq5Sp6kvqN3UB9RWah21ggqgrCl9So8y"
        "oazgcKLWUiGUN7Wa2khFUmuocCjxFpTxgzOM8qDcqAhqJeT4UaGUP9TTplTgOkRzYUw0bULN0fLUJF1GN9C1cHTAeFWoGfit"
        "hhlIgpkogLkop5/TJ+iPYVadaT96GRzf0Hthrs7TJ+H8jY6DudKGnoRQb1PvU59QB2BMF6gz1O/UQ+oWdYW6SP2Ko3pKlVJt"
        "1BuYk0lqlFJl8Bk8hhXDiGEPc+eIKSOGBkONQUOJZqoXZqyFGqLmqAkoPw91n8Cc3YIjjkqg7sK8/ArvOAIz+B3M0CmYvz9g"
        "Fg/AsRPOfdS71HaYGz/KnTKFFTQCjBBTdpQWReR3jK6HMU7D7zA9BNduuObDSDLoKjjGYQ54IGEUJQ8H+RVQNpQzjM+dcqF8"
        "YVYDqHdgTfbjyL4COfidOk+dpO5T/0LqBnUZxv8l9OETvO6Bvh2HHkbDit6BFS2G3xiQgWwYQyLkXqT+os5SH1MbqB3UXmoz"
        "rJMvtYoyBImzpJjwfgndQ7fSjbBChbAaVXQKXUr3Qt4AaFQXPUGrUrO0DqVIKcAopfQoPQX6VkG/outAJwZoJoyaByvuA+sT"
        "DBJgTzlSBiDFfGh7FEp0QdkqaKWFboZWGyHdTLfTlbCixfQ/9EVY53dAT7zoQNoSdMobDj96Pb2dPkKfpf+E1T9GH6L3gBZF"
        "QikDWosW0DzQLjvagg6iP4encSA9FTDLkzDHCzSfGqEH6RHoZTe8eRK0mQWr4wnj3UP9B+bpV1jdZ1QqdQ/m5gp1HWbzJzi+"
        "hnnZRm2hNlGBoAfbqY9AX/bDdQPm+sDasmCVJuhO6HktnQezVQdryKKUYewikHgD0BMzKOVCOcC8OlO2MLe6kM8BDZCDOZuF"
        "OSOyIIEZaIaZS6Mf0ffoePoMjOAneifgwlb6A/pdehf9GeR8D7pwCkZ+lb5LP4OyhXQ2rEkWXLNgzpJBhqLoGPoh/QR+4zD9"
        "gI6G6xX6V5ixb7D+p3D9jj4OdyehrTP0NSgZR+fQ6XQJzP0b6IcE1qQLejMEY2mD+2y4VsHYskBXc+hU6GUioF0t9PIpvOkW"
        "tPwX5NyCIwre9xJKEYmZBsSdoZVhjGxASl3ASic43EAP/PBYC5JMZsWK4lJCmEVSeg7eOwVvH4R5GaPFIClikB87kEYtmENN"
        "uLqADLmBJLlTywFZVoHEukDaHHKdYZ59sJw2/AbDHZl3dVidHsDSGZoDyENGGAcz1QjSSVpnwZpoUa6oW37QYijgmz205EwZ"
        "A8ppQwkj6J0KpKxRksUwCjbILhukeBpkqRfmaAh63A2zNQjXEXiPIpQxhfLmoLfeIF9OoLOOMEIRjHASpI+iGmE9pLB2T2FV"
        "DkE6FuzGHbhehZwk+gV9jv4bpOAW/P4Da/QFXK/Aml2E+1Nw/y/9M6x9Cax7OV0ESDIGc90F0qdCtYPmDMG6JEDdZGjtEtT8"
        "GWqcpn+EFf8G0vvpP6Dln2C14uBN90E2kuC98VD+Bn0b8h7AXRa0fgHS0ZB7FUo/Ax2qhnI58JsOa/sa2o+Hp6SF6yBb6dCj"
        "OMgh7f0F5x3oWR727yXUyIf2EgHHi0GKikCKqmHOqqGtSpCtQWjtDcxZJ8hXE4xgAGawBMpXw7N6yGmFsbRAiRKQuHJYs1cw"
        "ywNwttJ9ULoN8lrgtw5KVUKv3kCdNsCmeljtVpiXCZiZIdCxSVgfGlLzIJGqcEcBWjHgbEVGMg/aOgZrRuz8FNxTsMYq1DCt"
        "AZIzCnrMAqnTADkgkqgHa6gAK68JKSOwgRYou2JAaCOQIi7Imy6ssyac6qD3GpDDhWdCkBhFeGIMKQ48NYByXJA7G8i1gzZU"
        "4UreoAenAFI8yDFEWSd3BiB1QiivR+lAqwJ4yoWTIKgW8hAOlBbBM3OoQ6wyad0Z5M8FkMYONMUVJNAB5JvYEA9IEc1xhzxv"
        "wOMQYBIE8SPh6gN3/oBxfpDyhNMX7vwhFQB5vvA8BKz7SrDnQWDZA1BT/ED7vEHPtkD9tyE/CDR6BZRZDvkRcIQAL1gLzGAd"
        "3L8FdyFQYxlcl0MpUn8FPFkOtTdDmdVw9wn1Idx/BLmb4NgGFuktQNz3ocQWwN2d1HtQcjOk10OJtXANx7eEwkH6awd6Zg8z"
        "YAMpB7gStNDHe1NIW8PVHH7N4ZkZpG0BUUxxfvRhBSwgj6yBPsypIcwpE1adBwhOEHqGJjxxGKSDQY3D7zAg0wQgJIOaQqTq"
        "BemZBYkbQAxoRkmuAI2sBllvAJtZCpJZArpeCtcakNNqeF4FMkr43SjUHUGpkwAyzNGkRcJA1dD20yips3AvD7xhBBks6c0C"
        "9GEA7ofhrht0pweOLnhXD6SbQO67oQ/d0K92yG1CTSC60g76UQOa0oh6QuxsM9x3wZM2uH8D5cqw3GtINYFmvYHnDailrXDN"
        "wzGkga7ngI0phhwyEqKVBcDVsuEsgSv5zYd2SuFJPmj7K0CALHz+Eq1HBqQK4MlLZAikNw3QnzbQ4lrocSv8DiMTbIGjDp61"
        "4Aiqoe1aeGcepNLA+hTDs1J4SwG8vQRyX0FOKdzlQA9L4KiAfDL75ErOMhhfDVzr4K4O+l0BrZXAe1uQpbQi+ryBaweOnPSi"
        "AeelGueqCVJ1kEdWswmOISjZh3IwiKs+CqtAUJ+s1xzIywIguxxotgqyJ3lKhitH7PsCllKgiM9ISjNBzhThnAdrQnReA3wL"
        "BdB1PbgjPoYSnLogxTxkj/pwJezfADXcAKTdFKTbE2TeCnTcFX7d0L76gi5Ego4GgqaFgW4EoaYSHXGDPHfAAB84iU0i2h4K"
        "GrccSwaAbgZD7TDI94Ea4Vg3HBGBaDmx2IFQyh9yVy6hgiu04o64EgDpCHhmTXlBWWKjXeB93nB1RXvtAb82cPXFJ/ZQzhFG"
        "YQ6aZwi/hnBPDi3EO01AMy0YuQ6MmoxeBHMihLQuzAyZHQHiH8FbdSgvBNtMUlxkywI4eTD36oi+pBRpxQDKaKO/ZoRtseGZ"
        "DGwBn1JFJOVDXSVMEevOxlZUEde1oLQSYjEHcVeE2K+BbxdADWX45SBf58NVHXvGw3sulGKiJdCEkwUrTbRYEVon2EI0mw0n"
        "uapgj0gtJUxx0A4IoW0eor0Af9UhRwX7awBX0hs5uFeDFlhQjxwysFak70zsAwvnTQvnwBxmgfRbd8l2cNGisHH8DGiF2BA1"
        "yFND2dSDltjwPhLlUIV2GWi/FKAcG+6IpSTINIn2knjOEhiVIkWwcI4miEmQkgG4pQgjWJR14lcT9GIAF5SAFkyBFk2Ankwh"
        "0xwFCzwIOQR9iMUeRnzrQ0QdAR1rBCzrhXviHxCseAXa3IJWvw5RpB40uh2eEe5D9L0Grg2o6WXwpAJwKA9wpwJQJw1Owk5L"
        "kMU0odfRAS0Pwm83HAOg253QNvFMBtBL6EA+UY+/xFfrQebYjQhAtJ/wDaL/E5DTCs8nYCzjiAx9cA5DyUEYXz+0P41+06Kl"
        "IEg/iqUJ6hNsX/RLxuB3EPKIXzgIY+pBT4vYCMIyR9HykFZHkbNM45NpKD8D+WT+RyB/GnPmYWUkyMBJHIPYFAasLpl/BZQr"
        "ohuEkRIOzAEJEcNBPBZ1WGciIWyUdB7IsDbqki7IlQD0VB+kTx2Rh+iqAJ+TSIghsBsN1FotwCNbvDeBwxbwwB20zgH0nXBi"
        "G9B9U9B6ayhlCacJoIcL5AYAMtgjNjgDWjhieQ9kLy6IHvaAX4SN+MEdwTFvKOcEpyvUI7GGcMAwgmVhcLwNfIOgVzjmv41e"
        "AuEX6+EaBmUW88MAJVfCSdjIMuQSb0O7YYiCy5HDrAUfLwzeEkGtAd6xCXI2I0faAC2tAR98LZQlPGo7vMGX2gX3DtBWGPad"
        "4JIJjNAaOYcX5ARA+06QCoFRm2N/LKBkIPAOQ8izB+0iKGgM43WCek7I0rzhOcF6wmXIrw6UIfivh3OuhnaCg76kOuQpokYT"
        "xjAD0tICstMAklsHkl4PukA4x2vQnRLQgGLUi3LQoArQDWI7S+BajLY5B+x0JljqQszJh19it5PhmgUc/zHoUCZ4KS/AT3gM"
        "PsATYP4JS15mOqSfQc5z4Pux4A0koc+QAPlFmJcB5WKhZhSUeg61E8BDeAa/yfDeVMhJgVQslEuC9ySjFxsPnsU/+K4X8NY4"
        "KBML+UmgzfFQIxvKEkaSgO9LhxKkjRzsTxycpM/EIyb9X2QdufBbgOPKgdGT2EApHCTaQBhEOcxQFcxJGzKfGvR9Cb68QYQh"
        "aNIE+kz8EYIdBEEIKyBspBtKdAJalMCzDqjbjJxrEJGiewnfhkFbib6OwR3RaQVA0EnQynnUVSmcMmAHxJYI0dsgmMxCXVUF"
        "jCW2iKw0wWhii1TQFyFWUYhaqo/20Rxkzhh1i3gCppAm+moOv//1DfTRsyCcl9xbQw7xdy0xKmGB9czgKfGgjeDOGO8tkRWT"
        "fCtsww5klGivC0i/DcY03KCuLRzG8NQe0cEOnxNdJfpN7L43aEAE/BJ9Xcx1BZ5BfA2iQx5wOiFWuCO3WImaTnwKX+Qr3ujB"
        "EGSwxfeT9p3h3UbYRwvEGzNElP/ek0MXcW3RA1MGHeHAjArRbquCniiCNSMRGCb+KuBKSBAvSbyYRJIJ0pJYxDisWx/o1ABi"
        "dj9idRfoF7Fdo5BP4gDEEowg8hPvsx8lpQVShE/2wUEYdydYpwZoldgVwtUb0OZ0QboXrcMktNUEMtSCJZrQl6gGiST89TVG"
        "h0rxjnjRpO025PQNUL8B8rrANtVAjVqQ5DKU9DLQimzQC6IzKaAxuSD3uajNhKkv2sVU0J5UeJoO1yzQpyK4JqDW50H9Kngv"
        "8dxJpIH474TTF2I/iBUuAr2oQb7+Gv0Bwtjr0cNpwXG3oJ3swxESS0aiJcQWDsAxjjaNWKvFaP8cWKkpyJ3BCPw02ikVsFhz"
        "NGEg8hiNJJyacA05ZFFKyKU5yIFUII+BvIi9lJbHc9HTV4W2mLDuhO3wQf41QTKM0E80Q8wljNoE49NGIDWEYWpCrjbeE2k2"
        "RY5qB2VNoI4l2i8b9CEdUZYtoY4+liQxcSKH7shuvUB+3UF+AyHlA5bDF0o7QAkHqOsE7VnB6Qppa5BoI2iVtOWO0fMAtEjk"
        "DEQP3RltnhWyfKJ3LqhHhM17IAf3wgiWK8bX3KBvluj168LpjO8i2mkGJ2HmTqjxxmiLzfHdphilJPqrg96xCYxWG6OUlsid"
        "3aEdA8QITRwX8Uq0cVdCB0upY8RYA7WNg34KG7kEE/kGB9aD+DKEOSoil1yglWFFFmjiZ6viPgzxd5ThiQz3Y6aBRbKQOZId"
        "IGrJF1ZG9ri4U6VA/XdHRhl3bxZ9Z7LHNYW+OWGbCrizs4A6zaAWmeks7v/M4f4OqUe4rBT5EYU8VYEipZVBZkjLRNZUERuU"
        "4F4JUUMJ92GUoK1JaJGGFklvSEnSzqKsTtNkbFKQYsJvh0CmZfCWcUQOogFDqBdDmCZRgHbEmEUUeANHI1rsSvTTieYTbtuI"
        "Tyoh5zUyX2KxiE0qg1QR2vOX6AtnwV0p/maBtmejRS+AJ/l4FqN3TlJpcJShxleA3SpA60+YAGEHi9pfCKXyAT1yEC3IUQw4"
        "kg7lixEtCFK8RFtaCC3lYRSa+OhFiCLkHaVQOxtaz4G7YkSffPTRC5feVo7Wd5GRlKI/X4qefSFGDoqgrcU4w2vIITsFRRgd"
        "WIxhvAa0aUCGX4sspxg9/zL02usBfZoxoliPmNSJPn4b8vh+RNdBuBtauk7gTswYovoEHDKM6kzAqo3BKYerSaSEyNwM/Coi"
        "7hBmTZBo0Yqw0MNjYuRIGf0k4lFxlmJ4XPTp1JCxcdEn5CBbJn6lCHGG8GZt9NIMkTcb4dUEbfgiPpkCwphhFMsGGaQxWmxT"
        "OCwh3wKjXIseNUEnwkHt8SCa74hxRhL7I8hAWKktRgzIrzlGw6zgiQNaThtEAhusa40lHBDrrJfyXPCp5VJskdyRaKIHnMSm"
        "E8vsiPacoA55rx0ioAuyAHcsR6y4NT51WUo5Y9+sMGJP+kNipU7QFwOM4BOE0YerLjJfA+TDRljGAH0QEi9QQ4+GixaAh+ij"
        "CtrMQOSQojUnTGsad3SJVo7AIUVrPgt6TGzTFFqqfvTAhvAYhvx23JXsAHkjkapWZH8k/kx0tANjSE2om00gW40YN6tBm1yD"
        "lrFlyX63oqfajDHq11iyDtl4A97Vo9VuxxRpuQKl9jWUqsXaLSjRi9GqWowtNmMLzdhS91JvWrBfDUvxxxq0w9XYUi1oTiPW"
        "aIQy5agv5Vhn0SuoBO0qRwtejJ5AJWgfYbelWIro1hvsfz3GCRvwaMH56MBW2nGc/ahhY8iDhxDJOtCr7UK9GkDEG4PUCM7w"
        "KEYBxtDXX/Rnp9B3noC7ccRLGawSjWxs8QuCcVgpGT2PkXoGxmYXMXceI28k1qCAuMxFe6JCqSBzVgKNXIyyEGQmjIFYGCV8"
        "QhCejfrLhVLK6B+T0gs0iXKQuMiifivgU2W0TywsT9gkC30vUlKAh9pShEiI3EQFGTzxook8auH+lgaigS7KrA5aUMJN9dCa"
        "EmkmOYs7VoR3kHi/NsauSFoLcnUQLfjIxhftrgYiiAZ+IyDG/QEheuTkbeT9Qqi9uIfGwfgWD2NNPHxGxqKOc8RBK8zCaI0y"
        "sikuehhkdhZ5shzM2qLNIytCbOgcRhYWcI1mQaPm8TsNCq0i8WdGl+I880saJ8Nys7iyJNpNUYs1yLoxcJXk0c4qwxtJ7JuF"
        "ETIVjGWJcCRayN+U0Tsieq4COSSCpoUxLgHu8/EwrqUJNViItiyMxAnQD+AvRTsWn5PYBxv9ZT6OlYd1uLhyHLT5iigzTJwH"
        "Js7AIisg1p9CpkBjtIvIHkEXYu8XmYkKchN5/DKEXvruRYZfwshwnpRQlhb568ISF2EgUyHMYR6ek+8i5JYi/4THyvCewpUg"
        "jFYO6s/jU8IxaJxloi/Ec5HHiDKFNor0jexTkHeTtxJEVFmKRZIrhV4PhVE64mUS/qKEcs9YYtdyOOY5bEF+iVPTS/tmUtzN"
        "JOs9iexrHMpMAB4RTB2HvMU42CTq9xBgKfF1JqG/BGmJ7hOvaBKReApxgeDEMOJDH/rJ/RiZ68fYWyucw+hN9+BeJ4kHktja"
        "ou9EPKtu9KmaMacZ8acFzkV/rA/je4OIlY3oNbWiF0ae9CDSE7wfR59kdCmGN7q0nzuCcb8BjM31Ya8HsKcjGHcjqWksP45a"
        "sLhzPY2sog/xr29p/BM4KimOUIpIOI3jHkVdmse8MWiT8I9ptFREh8i3AQuQS9bvv2uggGtAJG4BkZBg5WJUlkSYF7moMn4/"
        "ooTlaHxCZGdxJ2kemfEC7iSRmhTGpRnUIksm2jqDNpOs8vQSs57HVZ1f+rKLaC7BAwlGfIl0zGI8l0bbKodSKY8StPiV1qLs"
        "yyGjJ31fxA2C10RC1fCXgfJGfDVF9BZYMD7iE3BQH4lNJ9yKg9qoilKsgrqqiPmKyLAILnCxPWWUbBI9kcOouSru9RPdUMIc"
        "ZURxNvZRBa9sRB5FxBw59DtpjGMv6ps8RmiIByGPewSq6Kss+qIEF5VQf5iIGKRVedQjJYzfsPGXg33i4MjksdbiWiqhVqmi"
        "JZJHH1f5f+yNMrZK9jWI1WIuReHFOF5lRCEl9JEV0TcifV/0RUj/1XAe5LB1OdRoeRw7E/WbhQjL/J8oiDK2sihji16YCtrK"
        "OeS98tTi93yz9GLsf3Eva3hJzmfRhx9dkvtZRAKiLWOQWoyd9MCTAUhLMMYhgVJSjPTPYe0p3AeYRj0ilmIG2cE8coEpbHOY"
        "lqLkzaPtWPyebxE7ib+3uK9A7NGinJH+kjw2YuiijBFJVF1CPmXcKyEWSEqT1Dyiq2ypFGlLDmMILJx9srpyuBfCxG8o5XDe"
        "VOGqiiuqtCS3CsgFZLTKEv+QX1oHJZREGcb3aLQIcrimcshIKJQB0k/pkl8qxXj9DM4LKcdAmzqLsz+NdkSG9leGqLuAekdR"
        "/Yi5E9jG4k7yBGoeQWEJItUM+jajiGaTGCEma0rWkLCzBUTlSUiRPYph/OqH5PRCK0NwN4gIOIv7DIv4PIPsbXGfRgr37YiJ"
        "i3mjuL7jiHmE2w1jXzvR1x3FtsaxtSHA4SHU0gnEVtKTaUQd0n9iKweQ9ZF9jQ445fEboSF6kWXIUUPIRgbR2k2jbZHid0Mz"
        "iESLiMOiiHSS/SgF/F5Thj65HDJIeURNYu2JPBEOtwC152kd3B1UpCZpsudF/M3/wDq10YGQfk7vpQ5QT+iTwLJ/oVqBW3xM"
        "f0b/S5tTe8F3IRhKeArxxU3Av1GnuoE5O1MfgKczAx5wOa2KrM0U/BtzeAPh5XJw5wC1lJHRkbgJQXTyHQmRQi6iGuELRFrI"
        "PqHm0i4na4m7sZETMdD7VEN0kEc85KCui6A0C3FPDevyUPL4yAMZiDeEt5IZ0YL2JIgf87TKEmsk72ThXrQyXueQZ6hBq4Qv"
        "TdEc/G6LSL4EuccCyukM1F9A/Z8ErZrBfcJFbJCixZjGFZxGTjiFyL+IGKM02U0cQCQYhTLEPlNQn1xJu8QaK1ET6ElM4B4k"
        "ib0OoJQNI9b0on3txf32PpT1NmQNw0tx22nkEyNLtnkE60yhFR9Cv68LGcs4aEEv9GXx644htMS98ES6ZPEHEJmG8TqOUk/2"
        "WnrheR/6O32IYGOoP30wjlHsTwtqwSDi2SjWJCxlBnK7MDZKdgZbsR3yhcEEaNQQ8pYh/EaBeKNNyKLId1Id4KORJ434xUYj"
        "joZY5TqMuTZjhKkP2c0iZ+pFz3YEOc0iC5uGVrvw7eM43xOIm8P4bYsM57YfZ4Mg0BhqLLE9FEWYEtm3IDozA+0RHRtCDSNW"
        "axa/uKLxOxXCHaWIGPPofc/RZD+cAb6BAt4RiV/klCponVVQxskuNvFjFPDLVwXc1echM1dDK054vBH6M2ooxxpLe5gc/ApK"
        "E+4W7b9gyacjHJ+mFy2tBlo8FcRpoivy6PcooK0j9nIO44nKyCKEuMfGRS2i8VsBDdwfV0SOwkefkYn2hPSJ6IfmEqeWx/16"
        "IdoEFeQ2CjhKDnI1OeyVCvpbiwxCFWZjDOOPBNXUcE9iagnxifWdgNknFoLwiQXUB8LYiH1lot4QzRtHCR5HPJQgq55ANtu2"
        "xFaHgfMOoiQRlG7Br4+6UcqIVSZxsEW23QM9IBGDLpRxIsESkDeiIw3Qk2Hc4yd3LYjqA2jVu3BHuxPlqh/qSEFOB/G7OpJP"
        "rPwIakkXWvYh3AVY3P8ewFzCXEjfGpZiCZ34vW4p9GkxxkD2Nkh8oRy/8iP7KmS/n+zdNcNJIiXky+QO/A6omS6kX0JeDhxt"
        "kCZf++RgfCULUnV0PsYU8/BrpUy4i6FT6TI4yS5oNp1BP4F2FuOkJXQCtFRFJ0P7yfi9Yix+mZ9Jx0OtKiyZS9+m0zGGEo/v"
        "SsFIaCrU7YBaKZBDIqTDMIpqHHUztluKOyXku+/KpS+SunBstfiFYwnMHcGd1/itQA/MP9lLpKgORB8SVSHfIPbifNSDXhEf"
        "xxokqAUx1Qq/SQmkCAI10OR/Jxgs4b81WguyN6EBV0eQwXWgiY7UBoposxG1ilpOddEuVAVNvoNZj9ELU7BzI4g9p6k7YBWl"
        "0Pc0kPNy6g96HUgv2Q2soy5jPJBY1QvUSuow+Yqa/oMKpGcoO8qX+oLKpz0AQXjULuogZUG9TZ2hjagQyoOao9ypaOpXGAmJ"
        "ofhT4Yxw6ifKgrFatowxTT+lahgVYBez6Q9hJgQMF5rPuEbdoKMYuvQF2WVG5oKh3EWwsLOM6AVbeqdMiXrBSJHbLb93Plpu"
        "85Q3I2/houJW1afyLkql8+ckirKdUm85VbarvB5TKnkqeTBmqWzDiGUqKtqPZc+flbsqS1XUlzWPVCp+RE3INBU/kdbMhjMO"
        "LeTKDJlXGK+k7IWbVO4cizm1wKXLZaPzL6lPZb8wv5TIKSTC7L+h2IwkpUb6ICN91lCmza5U2KU6LPl2Wm72DvVCPpOlwNjB"
        "YFBB84eVfmPckVuhtGvh9pyaXNCsOUNTbt28IfPJ1A7pXYaCtF157cRdSb3cjjmJzFtRfq5LYVi6URKizFbylX/CKJD9NaOk"
        "ND13nXZWWb/wTNlM8rfcE/lBqZmsTm4v1a4kZMQN3Z+qGL83rD9/VlV5JmHecCir1VB+h4LrTDLHZ8hfArZlwU8mnhO0vtuV"
        "pqipNCuul7ec/Wkka/InxUQ+TzNEuUxJIN+qMMC9rZbEnVL9jfWu2lWtF+pDGv/wWtWuqAhVPxbrsjaqzTHLmL8rqnCrFHbK"
        "xcrfnNtA/yTbo/BK9hu1S8qYPil5KpXMPlEonZ0bD5tY1/6F9Ob0VgUeK2ZWRB+U75vVnXhOzXadVWB0JjeN9Bu39/bJ6ovK"
        "9Tu5c0dbDnfx4jcnubcO19EKAeYrWVc0A4dzy0fmFjTPBn8U9rHGYVU7pXGzEP+bNqWGKzk9gndsnzkUaGnyz8+mz83xBbwL"
        "nGTqSb/awJPxb2cVFkIlzBHZyC9Ta6f/oV7Mn5ETyx+kpEob2ZnCWM2z6smiM+IqYZMex/Q9o26trwXyrAmejegTQSzfkR3F"
        "/lNtTv4bJZoROfcWLT9tttA5kTK4veXr9prufwc+HRh5c6G5ptavI77XtS23Nb7uVklMq+ab/Q2StrH8i3UenfO1+SPB5eE5"
        "N4sPV//QGMzkSbewKI0tfS7UfdpTM9L/oqO/3R3Nbt0I6y8do1yKDSeNx9R/tLgiljNSYLbLn6TFC8eVtOScGXmDQRM/DD9k"
        "cOSdFwZnHIdPjjnLPmI78m5q+rB+Vn6X48H7wETRcq3leWNzYwPDGotYa7G5v/WEeaHZdybdmk/VFNlmqhy1D9WPqsQqRs/s"
        "GlqYuj60c2R6SLFjttGyeUPd05rkprjc7DLq9aF083Ze1op8kxr/zO8L5rONMu+WjzXM5Lzz+Le/dt81KXxHslJSx2DORna1"
        "K7y38Nz4pOPyAIF/u//b7jFumgGfOxr4Orlm+m3xe+5bYnJO8zKznnmI78YzECXLm82sG9zZ3T/IGi+URk+LZsy7cvoGh40n"
        "t7JUlJN5R9UCOFWC3dpW+iOGzWa51p22QW5SO5Fdnfl9EyMLD7ufrHWtfXTYnJ/ZhUoMThHXQ/WprH/apv+DXsveyI5D3eua"
        "TeqcXg9Ualf/XLktbzLLMXmk4EZOb/WWjJ2xsdH7n36RtqrCul4teTLh4F8HH35Wvo8WiMLEKSNys9vlBOLX7q89jnk+Czzp"
        "/84y1rI1/pkuJdY/O9j7vAhl+ejYZLIdFTxoO1UB/6w4WTV+IWSgpq2qu2YwRWom+XhqYpju444fkwlVLnE6WPdUDgh+07xr"
        "JjT7yPATozGLm06dHuPu79q8MVMznjOuteFY7DLN1Qrg/8U6zjrDvKX47ezeqQN9MX0tg/yepjZu/WBpVml+VXNletVCgU3S"
        "hfiWZMeXG6oMkiVJqx4cTjKp8Kg+kaH/pPzfkzd2lG96/QfrpeCkXKHSvlkdRQuLnz0ZAc3LLYI0gu+sTvZeFfjEPd81zWNP"
        "SJ0z3+WN7l3FbYqpC7uVYvmB7I1UwlR481Tzja7C/vR5A8nVycjxF6Pqkg8U+WpqrEbedjUXnWnD8xbK5gpG8SZbzUIc0py2"
        "uU5bnDPbalCts8tkhf4O3RnRKpU/5c9Tp2WH5vTmsoYq+5K7dNo8WkfrLzS+rt1Tf79hddXfRafKvk75sKCxUq3wZsGz7Od3"
        "5Upq8vllaa98/vW9+f6jq0np7b7TV6U9nIC5NoXLKs/Vzzt97Pcw7Mbq+ys3L9MNdfA0drILvuP9eURfkL5ltL6+msdCukq2"
        "2j3lnfzKuesD2QOnWk/3hI0fH7Wf2TyjODox8Y3ktsRcaY2SkUqUeIvOZT0Vm2zd8/ofG5cbfGY/59zssNOqwGST5hWtVbry"
        "Wv66t4RlzB1yylPj07mThhOvxgv6JK3rWz0btzZ+2dBYe7bSv+Zc5YmK0UrPMs1X+/PUciKyzFN+zNUv3lZ2onJToeM/qU8c"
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
        "FTAiMC+EFyoP3uO/2fulqJRfwWtjXqf3dhRZ/ABjnmw/XBv7fnNp6rvdBbVPj905duPnc8vOu11Iu/LbjS03JNdjbnMfjnvT"
        "Uj6lIantp+4L6uXW0/TxLpXeC0MGxjUn3E0RpX2T2TfbmZc2sHNI5OC8gR0DZuao+o/NPJNmStoQ+31EUyDT18czx+055wj9"
        "omOfOdM4ScNVaRRn5OOVRSqFarB2r/Zzw0PzIztFH8zZ6tLoNsJtnMdzUYZPSuCKQEHAEP9b3iLv37yneD7yfCKczLvOdKVu"
        "Wg5rFioD20Jb3CtvFK/OP/D8/H2vW9vP154K+u/P09MvF92Yf7vi3qo7nzzJfl1WOaj9rFSl7mMusO9x+dfrbcjV+NPJq/po"
        "Mn7ONg4+NMpj3JXxLWOOj/lmjHDMgOGWwb9m56Yren8SPzp6TMh98UjBCPZEaqx9mnGUboxyak9u92fdt7p3SY5JBvfYZNNl"
        "5Sq+Tm68YZtCGWhz2Ps5N92GCa6L1njQwSN6ictF4z2bBXddWGyJ875tnLZRc7qzoDWzMrcs/11m0SdP7ffOXy68cv3Gv3f4"
        "z7e+HvF08vNvn+0tbK0Z3l4tp3QW013zCfpA10S/GxEjey1JfpI6te+Z/t8NyhuZNObHMZvGMEd5jQgZahi0Jven7FNpk1OW"
        "xy4OW+j/wtNNMI+XT19sbzJ+p9Yoh8qN0jnSUZK1Xds793Wzeh4qFqhYmm+1roZJpqmO39BU5hTWFsYg9j5WDPcy6zBDb7ti"
        "GWz8TzNW2yFZ0pbQHF5/rHJedeFbU8GZ/MOPp714XvCwxL3KVvGq6GlJSWV022CpUZOge28KNdGQt0uMryz490h91KYEQcqC"
        "vqE5Fwa2DvYephnsMvDdoOUD3HJTct734/SuTOgV8WfoCr9O7+HC9bybSOzUmZJMn+my1UcVObI5Xdd7QqRKeR4gzjEKhmab"
        "LtGUZ3tvn+XwcSY499g2o0bLSEpkkOpHqp/JzNI3nTuat7XZmpQ1utqTr/YXnX/9W/GV0sklSe+mlfm+2/9eUbG4dXjnop4k"
        "1Xh1mnkLYvCmuo8P+Mm/OHJKzMiUM2kT+gtyhwz8c1Du0P1Dfx3xYgh30Nvsssw+6XP6piXdjOkIZvuVeIYKTvDqaYOd/xmQ"
        "9qCqR1EqU/ewui9JvpXYJZekMxWrlDTNKU2r7j9Dg3mxJcP23LLLqDft1r3U/a51VR5QzuwY3V7T/LrjUoeyjVFdX7Ijn1fx"
        "S9mJxjc1spKLZaFv51UtbyyRjOqaKxvbeUdRblI7OW4lwk5xlS8zcEcUI3l02sb+32VPyG3PzR9SNpQaRh9anOc94J+s/Rk7"
        "0y4l94u1BGv8rnt97T7VrYqd47hk+lwrV+Vqhinbpbu7YzsPdn7fnS8rlXkoymRuCqMsTMPT/K17rq5RH+spVP7bc006S3qp"
        "c07nhubtbQuat0hWtLg1bikfVb6/LK+9rFHdcaJ2fXlMdVKtuXu44ktdg7S/8qnUbPmdcUTkIv5PvNVrso8pvC1RmnYl63T/"
        "9enl/dfkFAxeNuzHYXU57tkP06+kPes3qvfNBH3kt4GbfcaLy9zX852MR3aWxUNXbZiqUaoHyCN6/ur0k96VZMtnyy52r5DM"
        "6mzuUUvEUnG3sHNS0932rfXXWgJa3tTPabjeIKq90ZLRMKxGWzmv4nDzqrrH0t114uamxh9rBvQ8lS7WLtbO1cUptFa5rcCF"
        "Ix7nafPu5ecVMDL6VNLm1N+z+f3MWV9maHKO5c0Ykpi3NfdU+pGMPX1LU94kz4z7NkIQFOSX4T7Uw8wdxl5MedsPGY4aL2pV"
        "yj+VP0lze070XJeM7tJJ53bkSK51cLu+bs3pbGzmt3i2ft1wtm5dw8Wq4Jp+Lb9XW1p2NFoq4qviapZWd0u/aFnXHlz/c+Oc"
        "ll0yp/JXnVr3q8LPxNL3sNt4x0V/eK4XL/Y6FPRJtChxYNqq1JR+2rS3meKcdYNsA+7nTcrcnnk5/UVfe+rCpA1xYRFeIad8"
        "+vtU8dvd5jAS6fttS6wCQ4x+t/KydI78fvddmbzjkWRlS1ZneOvAtqrWz1ua69fX72z4rnp3XWsl431rxcvqQ1W7G36tG1UT"
        "U7Hkff/q1taL3Rvb1rYW1ke1/9D9QDdPe9/Uqn+lEzt5zgLhWGGF73bPwMAxfoPiqhIiUl3TmX1H9/8xXTAoL+fS4M9yinOT"
        "M1tydqXlpv2YoowbG/NrxLuAC35uoqVuJm4hQ0LbZ79q7tSdV8sVq5XLepQ9U7sC27e3dreOaF3ZQm84V59Stbnaq6amsv/7"
        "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"
        "YG6kfIVqpu82/8UBT/2r/Ob7jvU75F/md8jvltfbKpfsMrdFPOaa4HBbgy2DLVnmz021xsvGMuMhQz/dipYvm/dqjE3dNPFN"
        "3TXhTbMbTU0R9UPrS16NKM0uO1lQULS38GL+gaIepRHl06tPQFSwyNNV2SnS3LV4yD/j+ozbPXBS11yIJ+KT96bmpcxK6p3U"
        "OaRWtdH+b11U6amCbiW7ar9pvWpucnxq72BRWIYZvM0vHCXcCt/6iOGJXdvYkqfHlIR8Cd71UL/xgbOC6kK+9J+iukUuWIlO"
        "rYmt79m4QDtAb7HUW9dbE6zR1ll2XvhXUq8+4V8cfDLML3xoeLfQXwJ3+Rm8TqqfqZarU1Tr5Xf5NZ7JjuO2VdYdtmS7xVph"
        "PWvpYzFYS20N9smORttu+w3bA2u9JcO4pjWv9ZA2U3dYv64lVptXv7Lm3+riysXlZ4qG55U92/z8YOGjivTa72rcDT20S50t"
        "fpvixJ4bR3YZNWni00EVvZ9mpqQURLWNiY4dENEau80nWnHT0qZ+QYVf/snioeX2xntGt7uZi+L+x9U6J3m6i58phgbqot5r"
        "syOlNK1Hoj5KGSJ6rVD9KOus/FH1UNFLftm9zazV/FxnqlnSsKpFMJjtCtdFT7F4QtxJOvKn5E/VywJSQheFtQ8bGmDwdav2"
        "KJXg+yyQZnJUnOspcWc7W2wbbH9btzpWuE4Jn3KduL2cSLYSkW4l+2lnepe2uCXum44U2+fmMv3E1q816zRejSnNlS3jW7z0"
        "2uYpTXW1XSojKkLKciuuVMpqbQ0n6pvr/qi6U7dCq7Y4AnonTuktH31mTNmw7Jy7ndq3G5CxKObHmPQYV0BQ0GjVTrrcqqn9"
        "uLDseXFedllnjcWQ5vrV43AeAlkcLhyQzfTeF/Jv3JLkwuR2CYFhD3wmyCVcOW0n8ZXdk0sk9zzt7FS/qqVj86LWl8YtjsW0"
        "XLJBuU8+QCrwSyVEdkU5w/uIz1zfxaqJ8qmyP+lLzxRXjGOaq9ozjfaW9Jd8RtoTtbhHVNM25DrfIi2Vf6jcoFqvXC/fSb50"
        "L3AW2MLA+wxyKZ2L7N0tIaYORmWrf+ux5sPN21uXGD+xvXJdcKc6p1g3GgpaPtVkN+s1vi3RukR9cvMHml41mrL7xQ/L22pe"
        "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"
        "QVeLb3t07nrnI+cnzh62PPsIy1DLRmtnyyGzx9zF/JNpsDnSVG68YdpvWmbSGr8y1ho2mZ6abht6mvoZwozLjHsNr/T/GA7r"
        "sw1W/VbdbX2cbpF+u57oPLr5um76H3U5+njdBt23+hn6dSaVMd6oMS01d7NOsG+0f+763uMUZtAyfgm/WrFGvsBrvddsn0X+"
        "V/06BOcFrwj9ImxH+FcR/aMzoqbFlEV9F3M4Vh+VEPNXVFX0q8iTEVWhzaH1oZtDAgJ9/af4fuNz0GesqlCxTf6+ZKD0Nu1M"
        "ium3wlThkDPfKXUVOD9w5DlO2Lfaz9jvWTrYTba2jgrbEttLc5St1faNdbA93/LQssiaYC42b7GkWDjzblOc8V1DT+PXhp36"
        "Bbo9urnaslaT9lGzjyZG4wJarWze0GRsctfZtVc013R3Wr1airQ9DMVmH+vfnkRnd889sZewj/9ZGeTdyyfU75z3cv/0sBPh"
        "P8XciCyM1cV0iZ+WeDxpaXJV8pKUXxIvJwcmbkrsnNQuMT/2UrQ5ellEz8j3QxeGvvAv9Z3rE+E1Wv2RMlT6P24VuSxU02HC"
        "dZfNkePo6hDt2dbplhD7YYvFNM+cbLKa75vKzIdMeyynTUbjNUu4+RvLh+ZIs81QYTphem4IMXXV9zd8oH+75ZpuVuuWlnCN"
        "svn7+rCmfZqb9Sebxtfdrzld6WyM1U1qXtDYs75nzeyWCuufLpnLZttnnOmZxkXJTyvivR76ZAdQv3W+T0LORx5Ivp9sjv0l"
        "5nLC/1J/afd7+sSUS217th2UYko+nvRdm/1JHyX0iB0VpQ2nYauDSgJ/9O+n7qM8KB8jaSBrhVr7LHuC84llmy3aUNFSqSvS"
        "LzNeNhQYzujX62N0UvNEyyXrLvuPNqOds2e5enrWCjVCDk0WRooZgkwIFQ1U5/rM9Za7p+Wq47J9umWZZYd+rj5C19j8rqZz"
        "zdD6gQ1LqoMqXpWEF3i9Cqy6WDuk5pOKaWW60u817zWtMX8NONNZ3zIPtcfIP/NaFfBX0CLfYUE0dHI01/bDtu+0z01PTF3c"
        "9mT6Ox2GdjV36ddxQaas7aXUk6lz0rakrkj6Ir450jdUG1Dg94PXGpVUeZhPFQc7+pqvmjNsMeabhnDD+pabzeWt/7XM1V3R"
        "99QdNf5gPGvuaLc6Ap0/e5a560iq7JzsoPx7yXouRXZJ5aW6oe4ruSKqqcpDiIt0E6Wu7bqSprsNvq39zKH67ZXml/tvd3p4"
        "4VlsQezTwY/bPb718OWTilzN/UkFbUtuV65r+Lm+SPvM0M4Yac/nanzPRqXFTI1+Gp4TczItpPtffU0DZvc1dL+VvTv7px7Z"
        "A+4N7j5wZI/GLE3a8rR30u62HZ70cdTVoBFerQqH1OJZ6FbYRhjiW180lNW0q71SnVD9ZbW1amzNx7X365Ibipo+brpn+M/6"
        "ifuFeIgelf4rr1b/69s7+IvI05GKiCfBP4R8HfJe5MXoX8P3BkYrgqS7SX+JwE+mn1pG14aXRpeNqffTllSW5zXc6Hn5/Usr"
        "/6648MvFkJvTH/e/3/fGh3dW3for//dSS9W34OIftXcT2vF5Chp5LsW3c8+OLzPHd7B0+aj/sBGl45dM2Db61JCgnE979+07"
        "LCeyj7r7rxlhqa1x1qh1QdO9GiV250l7vbGNwa+ld93YClnx2PxrRc+LdxZdKk0vmV16tuJhQ7+WOut5+yl7kvhK8p2fOvyT"
        "+Kj4KXERiV3bDE6/2mlqVn1mbPvvk0yJexJvJvSMTQpuVepcvDDMfdbo1v1VMv/p8QeK+4dzM/Lfeaq6qDui+K3Nzu8OPj7p"
        "f2bD/4Iurrv89b0Ldw88TSmWNCzU73OtdC9U7g6pTFjZ8XR2TV/bwLr+14aEDUsdqZh0Zmrfqd9MGjSqx4DTOcO6hXbqmTo7"
        "7tPIpMAJPveUX3sslp+aTpa3Kw8ppkWPSj7I35L77vPVz359UVBiKcmonFDVt3Zl6xT3WHlXn3P+XwevilyceLXdb1nJ2X90"
        "+aJLbPaMHr497/Za0VWSuTalbfSgmKpwv7CRaureYHqg794yozG/+tTLGbknrquvTLgW/2TqwwN3p/398c7Unb33HDiy5d/9"
        "V4zXDXnd80jpW1XVdfcsgcTK9fGaEHA46Vl2Zd+TQ5oGLOibmRM+wG9g7cimocOHXximzfmhZ2n3Ph3GpfwQcVP+lEaRlaJL"
        "2GX3a1bVvl/ctXh30dqC8UU/5X+W93fZtfLZ9UEtvzSLuiS9jznN87v6eMC4yKcxR6P9k5wpXdpNbJ+SEdd+fIfqrLsdArOG"
        "pqentE8eG6UMneATLe8jSXMcN09tPdK0v+FEfXXFqNL0l20eJT089Ej3pM3du9cajz/d3/vo8iPbzi26ePHafy+9KkZWdGoY"
        "3bS89V3hX3pCWR4xrQ3pcXRw70FzBjb11fTrPdCZsyinpO+VnFU53/T7oPdHXd9KT4g8prKJB2yvrB7LItMNXbVmQ/Xq2tja"
        "rRUnyvLz058vLLlTeVuzzzbaMd3V6hlFB8v6e+/3Gx9WG34q5mjioZRhGXXtd7Rbm/ppUkrib4lfxsfFt4kaEjEodL9/vtwo"
        "DLA9Np1vOadZUju3akeNuclQf7qqrGJusU+xJ++te4uv7DrHH3x4rOKvVf8kXk1+8Lgky8hZc01jDcu1S605ks4hje33dX6n"
        "1+i+f+UoBn48hO97vGt9u4/iWhO7to/uMrRHv04LEsOCn0ivCWPsW4wfarzqF9X0a3K13DR1sqaaQrXaunVVL2peNCfq21o7"
        "CAulL72Cw96O/DB6beT90KXBl8LLIhSxoxNGJZUnp6YsT/ou/q1Iv5AJ/qHqk8p5st8k4bzCXWbLMQ/RT2i52qCtMdeMb5gG"
        "espe36WqsHj1y9ybF86HnRiw79bhB2eD/9lw31O+yNZfsUYyxD3I9p5LqS4Nv5Ma2lnRbXLO0OGGMV3GjRrcppuYpIgiYVtj"
        "vkt6mNQhJjo8yes/2WfCn9b/NC8qxxWmF8+qWNm4Rb/AtMA8x9BBH2mYZMw2dje/a63wlKococMTW9J822ravJNYGX8ubmB8"
        "XmxLVP/o72J8439N5OPbR/8QkudzWvEFuedusL1rTNIHauM05ZoxTaM0RQ0LahdXR5f/U5D57NP7J6+Zz505/vX+JQfvnCo7"
        "Z7/jXxmgP+C1Q/2fuEpyXdUhWJs6r0Nm9vs5Q4eOH3/pLcnE8gHzO/dN7BR2KKApaF6wJeiAbxeVTfqC/8E90lhfV1yy8rk2"
        "b3+p+9W2pgO69pbOrh7uDM9k0eD+n8vg+Yb8rlwY0hxXmXahQ1CnyR0+b384ZV98WtTxkG5Bc4PrQrwjC6OCY5/HjossCNYp"
        "Uz07zDOaM+tuVdGKk1VfNCxqvq+dqV1a/33pqedr/ks/1+1Y3z1PdpDfEw8cO9M3t/lVPnfK5zw/QB6gvhIwKCk47WaWsevg"
        "nORRZ946NG3M+Fv91ncYFLM1qNbrF5VK8Yz7m18vESUZsp89VvP8ZleFu2RMUW5x7/IBNVc0bkOsM5qmShyyQ5JSyWTZfMU7"
        "vppgd+SypKepnrYz2+WmSZKmRr8M8fHNVFeozqg/9O8UWhBxN3pV+JTgY+oCss9W2FxQU1C1tvZS3e9N2zQdW/nWuQ1zCmfc"
        "Nv/z3R8zf32yI2P7N4d11w8WRts9skTVBp/+wZ3iDyb5xNuj7sXoMhK75Q1qNzy1v6X70g5jUsPiPMGHVNmUOvs6cl3/I410"
        "tmB2dLPMNnbSu1riNYvqac2qxu2Gd1w/cXPl07y2+/4SeDhkfZg6PCyUD7WGbYzoGxkW9XFkQOj8IN73LVWhcqHsO/kRRVvV"
        "H947fR75LvOerphPlA4vQ5H2voavH19dVbOmrqH+Rc3cwvbPIu+lXZpxuu+h6iPz//r+XmbZ2jqFrcAzxT8sUd+mZ/s+KcbE"
        "0WkjOjRnpWdL09ek/J18OmFn7KFoedAMn8/lq6ULJSu4TPo/e5RpqWGKzlefr9upvds8v6W7frL1tuccN0S2QPW1358hWdEX"
        "Y57ELUxYGR8WT+KPR1+KuBu8ze+0+oh8BL+W60VaxJVcjuwbxS6vE17vK/+UjSCnnF2sPq3b64dVry5dWdRYdKPgyIujT/Y8"
        "SLrfcMdx49LV4iepJQ8raP0qzY+GsZIZQQNjhrRtSYzPnJ69vNfSvlmd76fJEsSwD0Ie+XRVeSRn+OOyPcp73j18klTfcjLn"
        "dMM4TUHNt+VcUWNh7/J9db9bJHyib1PEjfg1qdnpB9pNTHknoXvks9ALgRsCHvtPDqgN6hjcHPRV4Hr/fT5NynLZLe4mDSOn"
        "xWE0iYZ6Qtxq+7uG45r86qPFk1789cR896vbU291vnnjzuyH/R8FFPz3SqspMW3Qzmp8aOkhzJU/DxnvvyQqtX1Vl6lDMoeu"
        "6XOpe1DmubTVMSv9kmSb3I9dAZ5SwcWnSSdIJ0qWit3sKYZnDf+r8BSG5KcVTaue0zraOV65J2RCgif9ctb2rCkZY5KnxHwQ"
        "fNf7S3kZV8m5pX+o/vSTB9+KeB4THpsSXRIq+LVXBtEb1sUto+sWVTSW1BRPLNqWf+DFmJctefb8nvnjnxXl7ng+Ne9omVi9"
        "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"
        "Va5UlPdNljqETsKBPWfagY5trZebRfxfTTEtzi3Y1g3t5ra8jm89eT3Z3f96gF4/YbTopPCVaKFUKd+mStKsNGy0HIcXQFH4"
        "Z5R4Jt9Z77HHy8DDBL8P/Rh5M8onLjSBFP89cXJSeGJJEjPJEj8yYUzcg5ibUcZwY/D5gHc8nedol0jOKVoHsQizH222WUw4"
        "429trvaL9o+iQPlUk6P8q+iWl/ZNljlLMMKWLv/Oz21d/JeNKxqm1637963u/r9NdW8bzjUub3Llj22pb+lu8W9Pbx/aLuhk"
        "9OzvfSnKl5Yp4jVrDSct7xxFEB1/hjyRmeAEuFd6uvDKgp6E9kZVxS5LWJQ8JvVkWm96Z7oi7VA6knYtxSfpXUJMnCnqZ8T4"
        "kKO8wbwpXu9cl7H3U2MpCtwSIN/+wTTD/Fd/SLNEPV+zTvVI7qbuUcjlX/v8ZGOlruJSwbSuK535Hd0t65s/NF1ubG543ujV"
        "eKG+r2Fc04zGeY2zmjKbiptmNXc2T2h+2b6ta2PPMqG7jKOcrWEb31uGw3owG4cSVTQze5nLQS7D70kgFH4w2hxvTI7LWJyp"
        "z1ycvW5gfVZw5ruMs6mFyeqEougHEcrQvKB9frDnJg8Pl49MPnUTYTpmLzrNoTE5NP6amepV/dF7u+ykdKLcrhgp+ywp7hsn"
        "dZWFirmCD4Jpvbu7yJ3FHfq25JaslrvNen5Bk6Whpj6zYWbDurrjdV71Jxq3NgU3f24VdjzpMYu2yfTyp5qThonmAnsEisdM"
        "wF+luDL/OXG4y31zg8iRpXGtSYsz7FlOg/xyJww+nmsedGNgYlZCxvyUwwlLY3dGvAju9Kf6aD1OOY9miah/SSlYBwzBn8wl"
        "unXazUqHJEB0STpDfFEI9Xr3jpbkivPFZ0S/JJ9lhbI1MpY0SPpXPEJsFJ7u0XTtaZe1lbVSWln8wQ0R/LdN55ssTdVNv5sP"
        "tP1on9Hu0728d5ggX3xWVq8gqnboBpuL7J1AJXYQeSvziSvqOcGvInh7pDiuMHlj2s3M2EFlOS5DJgy5M6R8aMXgrEF12ecG"
        "AKmP4k9HjAx+4vfZfRL7PXUEcTZ0B3a2rTJFGodqRPJ4RXAfXoT0LO/80Hm8+07H3Lb4Drj7gmCsZKOsum+fpkqPN3YbRhh3"
        "6CdpF+t0igTpd/EhgVNvZTe2S9Apbd/bcbBzSqdbx9q2sLbzrf9ax7WuaD7f8rk9q2trT5i4pe+wJsGMgSMx+SQc4xqnyCPM"
        "19N/dzA2MjCOmBycTs9akUMedn9EyijRKMLoipGOYV9zrmfKUiyxRWHL/CzuO5wY1CzsHugofMt03/hUf0LDVYf2nRON6Efu"
        "+M7JLTVNw5uvtL5v+d66qKNW6NYnUATpxpgm2J46quCfSBLMsPHNP4w7dCfUz+XTpTekyv4s4akQ0yvoZXSP6brafoi/nt9d"
        "/+zfzdrjtd/+WesY/Avtz7t/SDYpIcPnfk3fw82ibGDaOA5XtecHv49BEZFVcQkp7tnqISdHuI9dkbduou/ky+PtY/eMkg3Z"
        "M7Ar1StuSPgxf3dPJ+c19ASSP2aWY4T5ivGrjiTPE0PChb3l3YPasvnnmkY1/+GHNy1tftqW0jVcuFz6p++VtspUY/GB9wDL"
        "oL3QA3AcRIF2Ak4wYl1l4VkeGqdoq9TblHMVU2WAcFD3gw63tueNI+qu1a76u6gG+ju6tr6+uSmt/UjnSNFYxQ31f8Y2azBy"
        "DLuf9JTqxRrl6uF9hbcwdE9MbeLBzNc5rUMfjho4Jnbcl7GGUYNGmoZsz0bSNiVyomeEJviFesx2RhhLyDZwlJ1hzte9VvEk"
        "Gb3Tu463J7T+aDrb5N4kbBzTnNua1ZHXkyOcJtmuCNC9MW6yHLaPBxBcB2EycTR5HPU1PYDRTXWi7CPfJubhQjH1cJ0t0LpL"
        "d1y9Qy4UmbrDOr62jKkj1Rb++v5t3Pd9n299Nn0+W+n5C/93VVN+2xvBVmWMIdVxF6wgnKYLOCdch3od4C0IWhi1NR6fWjqA"
        "mFs18vfofXkFeZfzssafG+U+7HK2KXVV7PSQP7xHbg7mOkoPlgSIbTSjQb1H4ZBMFMi7lrdN7Wcp2xpDmpbzW/gn2r52cUV1"
        "fTHqt4ZyewfwDssnJFGjGZsZXPYP1l+WkLOWDbEPsI4xhzLuUHtJZTgNtASdar1s2Km+2acX7+n51LaGz6un/f1aNeAH7yvn"
        "0/v3u9/MeP/kU84Hx5fo39v/BbXvF3coqfBu4i+GpzvZ2z/oSdjgCHksKR6fPCt1RWr9gOtZBwdtGvQw5+ZgRm5CzpwBO5Kr"
        "YyeGevLWu3ylBOEwcK7lmM5VKemr7ef4P/sz8FxpteSo9JIkVeoi9Rcvk3L7hiqsOg+zzEaCYkgZTLxTl+th9+nck15DuEfc"
        "XV1DOceZs2gbyW6kafhyzExwL3ocbra8NdZrZypOyW6LxD2JXVfaJM1T+BWNx+sD/1X+nf77Q5Xrz+bK+18KK3d8mv/J/q32"
        "697qUv6tdqw6AZhGmsxtC09J88/VDreMbhkROCxuyLWsicmj4i5GGkLbwu6GJgY9CVwXyA6cyXP1/ObU1s/PouGVuigZTqDo"
        "Brqe9nwQvpDN0620sNEwbCFBQawgxhNhLAszFj0LX0b3oZcw//A5ZITJdLrjofbCeA7yvOH2xvkpq5M0BjsXHmkpNGXp4/Tt"
        "+j5do+GIIUHPMHjpijRZulGaJapRqpuqzZo7/cxykNFo6jHsVC2Rxwqft/NawbqS6qRfkd8oX2mVgR+/vvz1rqNyc+WvhinC"
        "z9IlRKHfvfi/4ydPLZzOnD9qFmnG6pHZKWj4au95XJiDpSwg5RNm0nKZNnoFQ0s8g9uC/WF9romWFnUZ2mpad3TihBNUoMOI"
        "X81BvUcF3AuqCFT6vHTXsCRED5BjCzWvMPobj5pz7TpAhzlHNFLPUJ5TJpBH4/SYJ+BDZChyEzkK3sHMwRcTscQ9xEe4R9A7"
        "dKVlme6A+rZC0/ddcVF5TF1k2GwROB5B23AApg3dBv+16I0bdHRZbu/E9pAmbJ35b+LfazUPa+/8WlfNqM78iP95/e/OX7Fd"
        "8/SPsHUhxmz/0Z/nF6xIWnFq2ZkZA4f9jLnr/Yryyi7SMITBgisSiuqccbL1PPwGnQ5OB+LsI0wDNLtVxzXBui5LHnCGuJ/t"
        "wsX7xQRuD7zhu9EzghNGGg+wzF+1HYp6xUvVRN1E80V7HDgVG4NPJIwg3MAfxn4BY4FXwHgIgXYQRpLLKE6szWwJ6zanjSEj"
        "VeILgR9Whslf66YcpjyhWKdYpF1sGGxROPhwHHoJiIZUIBaQO4Zatxr36npUWLlMPEFwRfC7e3S7dzdGMKoVaH/ckv99/veG"
        "b7kfFfX07kuy4cRtfrczCiZenv93kde8lNkxo+8krvVBoE/qf8LXbTNbre33BH9VdCsZAxM7yLfIHbhwELXnWOpMdmOsLRV6"
        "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"
        "8l3zUauwnsBR2Pc9Pnvudx/MyIAmWOcZ3W1UzDHyXYaA/AO5qWzsyG54+29Gy2HRa8NsHIGxgFXBeI99ZV9oDFb+1s2yfQRd"
        "wbnK/Pbv1YfeeH8wf7zx55042P6N+9ff2Xu3n5Vb43OW5xkQ4H8nVB65LPpy6piAm+i6ru0fP76+WLmoLrxvmD0K+YWANjcD"
        "2TDcWIz00Dq48aFdCar48PANXmxChTXG6G0+AlzD9WBL4WeGJ8qf8vPaDXYcieJ23/9L+Nzwk7yrzs4ELXIVzgOeEHLJwZQo"
        "nNXSrlmsGKuOseD7uVwLugseap6tyZO+6O0WInKpJYx8hp3kftK91KmaMZ5wHnoJHzN4Sqc13PqKPHv4aFj56xfAu/3fP7Qa"
        "xI+hZheBb3DCjwRB6qChC7OrcmLTN4VGeu+lPrc8kn/u7Kl7U0OsTauPa2voDZNIlSftcnKnNy7ybXxt4tPInSEZflGeYV4s"
        "15PsJaT9tk5Nl+ha5/jOTR0jezcob9pHE6dxtnh5+6zmBQXkBVKCuf4vvVOcnhCOoN3m4SaWabt2imKO+ET30e5EkYsi0qB3"
        "XEY88NlEPqGZ9p15m61i4TiRTg2u9zlcMFjB+jb5+vaLc84n3Pjx5ND3w131vb19KYaJxoPYw07ScPxQ7jTu/MXTp43Mjsli"
        "LXWkyAuEN4VzhHbRKNGKro0tZS1zOx7LJjhYTLeAorj6lJ8p6+KYoVa/iZ48981O9RQWJLAQdB5yL0mjIE+0VE7WXrfFYkeS"
        "OexlLg3ueT42v6O8Au8ot3esyZQdeCmYD0dbsgwF6muKB/I8xS3VG81TXZdRA1/DeDL47OuMG9RyaCz+JIvIXsk2OT521315"
        "XEK50nu+/KL3Tcur6fV3BHgz2o8MKOkYxzd4afqXPO7M47PcRiLR413m2iMUE4X+PSulgXKr8o9yZV+3+JE0Xc1EfVkx/m6x"
        "VxKnJAZF5weGeFZydtFfkW3En4SZ+A2YF3CmyVmTrmApYV0APJvwk5HpMs41zCWbPZOynHSMvJCxhd3ANtDTCMthvH5an1Lg"
        "LA6WH5EfNCU6HgHFFAlpJHkl9Mw61BCPmcWYxxwBL+549dypoODSk/M9l3YUxr6S8PuEp+GRGF8izqnYZXqoW+ry4dsnKEeP"
        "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"
        "sXAQRoGsRy5YMXq7+prstOBNr6HR86/x4883G8uHFYcVnrhIKD76tOIt9seyKkG1ri2+T6D6ad9k7rF04POAm8T5SKT5u+m1"
        "cbwlztxr225Rw6uAd4QH7LceGf70kI+R05NPpgZmGtNLUmalcdNfp6ZnpCYciN0TJQmhhxNCDgZc8ke5vr5bPE55qtzHc1aw"
        "99FdGUvpnWQ5LhojAZYAGUirdbYBIx8o29Yb1lnRtOKH98fOV7Ofutw/dAdzNaNkShnn46C3h38G/Ipp7JEkCAvMyZpKIwsw"
        "WYdjIOts4zbDflOV+YEl1n7FtgGBMX3kTU5ePqyAYaFf47YlmtL/ZBan381IyAhKn5LmlAIncuNGxs6MDo04FfU25FXg04CR"
        "vhbvSi8f98NuZ1wecHLZ2bRSajXBFz8Cq0CqkO3WQYZepUO2qre6fWoD+mP7142v+U+P3Sm/dffe2MKAD4Vlw95BP82fp3Tl"
        "NR+RMRUjlC/1440tZonJWX9OWaf+p/1PN9mo1rqYNtoQDIPawk7lHvYbGaaOTk86l3o3tV9dadfTT6fXpvxKnB5/KfZFzJqY"
        "kmhpRHP4zlD/0P+CW3n5vie95B4c7nCXx5wcJkjfTPYkPyaUQstAuzXdwNG+lF3r/dU8r37J9yufl726W+xTUnt37v2qVzXl"
        "i19f+oz9idZzWpd3xkvjFTXKUwadOsRwRCmS6/puq2Tqf+pIjbNuqaUc3Ef8zXjgFu67IfhA1KJYe9LClGupcSmOlOSU8uTw"
        "pKcJ2fGr4hLj5sWMjN4adSpcEOYeMjNohf90nquPhrvXY7XTTfZl5l3qQEonbi0Wi5y2xRptqhxlsiCq7VrT5N/kysevi+/7"
        "lSY+ePgw8Rnj2dgXbe/df66s9mwZ0nai54u0V+ypma+YqV0mN/bNUzxQijUq5U7tMd1SmwKSEaM5T93afX+GLA4fnHAlPjG1"
        "N+VdSnrK2eTFKSuSfZOwyc6JQ5I2JM2Pq4gLju2KaIu4GNIduCbIw3eO533Xg5x01j66iTSPfBjTCy2y/dPrLPfEierg1oi2"
        "0/wV302Vm8rjHt8vITwcXGp+eOrJ4SfJb5BPGd+i6j/Uj2/f33G5BxIxJUPk4ySA/JaiSsHWHlbjDcGWI8gzYi/toftKr9Sg"
        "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"
        "+E22UhIsjpN3wl9iFsIX5TEfwg9LwX2pU7ZE60TDD2NVy/ZGxvSp8d+6o7Wp32bljSq7W4jo/tbC4kK9ouR7yTnTd9sl/hQe"
        "AWP0FwRayT/orCC7Z19fv8hjPvMCjrZRt/2SOCuhruOMDrs6jIwM7rQkLDM8K6okyC9shCZJkKlqK7kh/k/6iwkwNRpf15EV"
        "5rrQ2u+12dVT8q/l7PnpWpRXYi7zLQclEysF1QnV25ql+nRrO2Yq/ZEdhhQRXWVF8m3qz15LvPJ9K3w7eXbxUwZeD3gQdMhP"
        "7tXHK9pjp3qWS4VyuWyT5C0eDqZzi+lXjlTLFXO5QWho1i5q3Nh4sf52w+kWUXPfZlIr0l3Ub7AMsOx2uPBb2FvwX0SJ9RV5"
        "yo7L7ktuyCOUYpdCtwmuHq6nXLeotsmzFA8lXWX7pBr0KHaNX09ep0nLvuaLzeO0sQ35tf411wvO5GeXziy2/NbV7a5yZG8v"
        "sH8sfC3RhjdEMTokovFYTS+DwrZTHBzSVdPefb7rv9Lnni9C2rf73bk6Go+Uh30OHdzhYufEmMEdj0b4h4xo8yB4rg/lmSuZ"
        "IB0qN+DvsXZcjvGFNqM+vy6+ZX9LTW192ZCC7gU9SrHKKXVr6nbUnKgbXdet4ZCu2tKPaYW2RudgGgEnGqKoVHd0G+8Z7z3I"
        "O8Rnqed3TQ+vIK8Y7/+8PTwmqPspfMU3hRbRV+E+Yj1U0oj1ovmP2WQ4Ybyv/9D8p2l/Q13tlfoBTW2aA7Vi7ZqWC/o4s8ga"
        "RoYx2dwXdKIz9pwTHBTkSBj5EkW16plLo6qzKlA5WBGurFL9VD2V/yWTS1hhuNRfuEW4Axcj78A4JpihyCJbraXOWKlf3jLI"
        "oNSra+oaBtZtL00yj2+sqhij9a16V+NHVppCzV8s+6ufFlfUj9KeQnb5TBNfRV5bjhk4kbu7PIDz/9t1meaVep1LSsDvgAet"
        "+rU+7rPE453/M7+9gS5Bf7v/dFN6r/aMcn+j6Ck8iiQjDeAO/wMU8H6OVN3khroG/5bzliX68vqY+sVVfet/N7s3++jvGhcZ"
        "/S2TrDpyAX8JmYa3YGWCl7JCVYg6V71CVaAK1RS6DdasdP/uIlFvV2pkj2XHpSMkH0XtMODMq6H8Bm4Q42b1sshMR/SHzOGm"
        "L4bfxgst3ZsKWnDdNuNLa7V5vjHeUmC541DzG/iB6CnsLZpEbBCeFq+QzZcx0vWyabKxitaKbbIT0vXCOcIe4tmis6JewotI"
        "FNTA9bwX+h7dAe+wFjLDXkW9owdR8cxmm9jia99vDrcG2Rh9gqGzUaZVW05ak/RGU5lO2ZxhvcRpqSsYsM2ovdX4uWqmOZTQ"
        "E1mYDx9gT6Z9cLVYJycVw2VFit6q/1yneWRrLri/0aS6dfONCgwKSAs4oWmrdqjt7v08G7zfa4YrQ2Q3cCs6FWfQh8gmviN5"
        "3nrastbU2tRdd6Nla3Npc7h+ts5Nf00n1CbpGL3c7OIYyLrxs+B27hA3CtzADojrpWHyKfLesgbZE9l9+XHFaoWH4rXMQ5Yq"
        "bSV5K0KJMrTAWc2kosGAYq9TetssWyvbYdt+J0oxWuLMrUwjTZ0t4dZ11n+ssbYe9jzSjXnOJvFX+T6gG5KEvRX0E24SpYv2"
        "CheLfoqniztJ5JLPwjWi2UKWaC+Q4hqUQL+APGQ9+hx5h+Y6sYov15c9zSvgMzaXDmI+2M/b79oPmL9bdhq1RqBLMdwy2Zry"
        "9HtaDI0DzWZHmb2G223/t354/dhaj6ZHpBaDHIFO4/vbdyPv8I+CXMUJJZSLXaF7d89i7yNeSzXv3TM9TgUEBW0JGRvY0WOT"
        "23m1VD1aM0jTzXWh0kVSiR/C1iBDYCP7ggy3N1gn2Hpbu5n268hG10a66U6Ll/Ff0wLTUUOM3s/gZ37lyKZncOOd9cQydA7+"
        "RnBbeFUUJV4tgTKVYp0qRHVLHi31FncUq6WrZBOlWeISQTpGITcgAcW8D7eN0ZL3HP3sQ213rEZzrKmD+ZQ5xpJku27tYw23"
        "b7B1sWeQG+nf7Hy4BaCgGNmIfceOCHYKVghHiuLE38RbxRmSGeIqUTvRdKFC2EZ0TviPcLMAJ27iWeg6LAFNQA4hDyHLPmLt"
        "ZIajl+Oe6bo53lDR8ti0vfGWPrepT31v3cL6EG2IaY/hu2WL7WL9j8Z9TWG1w60nab2jyFmvj2FW8s/xZmSleIxcKstSTXDf"
        "4PHYc5nnCs1UtwZNH598X9eAngHtvSdrit0eqKa4PFX/Uk6TT5K1EvoL1hGzwB/uE93eMc7+n6PO7m0fbk0xHtC91BbpKgzj"
        "LPHWSOswq9pqtlrtmeQR6gr7kDsMx2EK3IxPFbQl2hCNohNim3SnoovsosQo7ic6Ixos2SBOFZeJwgV7CC02Go1z7sRX3C52"
        "KCtkxzMXqKWO97YKa7JtoP2dYySZQkrJhY7Vjt0kQt9m5nHd4GvYAPKR0+AXkuHEeBnEYcEUgVGwUrAJT8JP4KPwq8Qs4R5B"
        "mPCU4DHegFWh5agrehq9gFTDfc6clEedcPC2XRaD+Yfxs2mWYZbujLagKal5VMtj/UrjRtNK421d96ZH9SeabzYMNEc67tgW"
        "szsZKV3ESZGz3D08VewvTnN57Maq5Zp/3e65SN0mefCe2/02+rv7Rfis92zRrHOrdS1VlyhDlRolKT0pHSm2oiKQycqoZfQy"
        "5io1hfpkP2t2GB8Y/jagpkVmd0uwU4tl1vk2s3W+/ZL9gGMHvYntDCXoTPQ+Og17jl3GbwpWiEaI50uiJQKJXVwmrhW7iL+K"
        "JCK5UCpcLhhBNGCX0ONgAzzFH+aGsuuZUno8tZTaTAVSoc75tpGBZDZZSrrRM5nrzDWmxInYFrOp/FzeFx4Hy524YyMyCbkB"
        "9Igr8gjxc874Fp9OZOEz8W3YDGwXdhc9jd1AzwAP0MAXMheZWXStXerIsz21LLcEm/eaPukbjTUGlbHBZDJ3NxzX2/QnmkZp"
        "pxtmmKTWMSRCLrI/4IKoMqYAXQVbEy7iTHFXWXeXS8ovykXqecoGl89uVe7xnms9B3vKPVa6t3ab6XpSVaKCygD5aYWXXCOp"
        "FI8WfHOibYrf6az/MziLE1EfoYY4ujs+2brZVtr62nTOfVZnr3KccxxyhJEhjlvkKvoVk86tcyLyFngKmQlS0e1OBP8F9ydi"
        "iWRBneCbIEXQQLB4BNGROOdEvE34fPwXOh5tj7Ry6nEw3M7/zYugO3+e78Fb2N8sZN3YHtw9rpCt5Qaxp9kz7DvGm5vBnmA/"
        "cCVsOafhVvEznPh1CPjGb0TeIVNBHHYDsYDd6H5wCfmGjIF/gy58KFzEz2TWca/pKhKnEUe97apjqf2KJYYU2zBrG8cy6xzT"
        "F9NB8179KdMdS5Tlma3cUerYQf5HzaaKmB7cS34ROgzbJBgjihD/I/GRPJA8kc6VWeWbVITLLZdxrr/VWS6/XXqqeiiTlAGK"
        "yfJS+Sn5QhkrmSk+J+xHiPFadBoyHXkDmvgLsBevYvOZN/RoMoikHCMdrcnz5HOykSwn/yX/IR+TW8mj1H46munNruSG84k8"
        "5O/yrWEpnwILAYLIUBLNRmXYfVSDpWA0Mt6ZR+8hZagORREzehBdgPRH4pBpyEknGj8NMCcSvw6OgVHgG9wLYyAK9/Pe8DNf"
        "wdPQBU6AP2EZdxYa+XD+E9zGjQNyxJ9PR+ci27lrWDH/jP+JdgcZ7BkkB8m1ryau0QF0AR5vHIy/YrPs9fwEyyL8rnWtFQWz"
        "6c2mQTzNaAzRENJLTK2YGdQgO6SLbULuDPmMj7T78ieBn2MN9hDOYlvwb9CdeI72xP6RHEZXiaZLDuJzRdNd7Oh50XL3N/Cy"
        "MkQdC+vVg+XeRIrMqLiEZ0oOKqrgK9lF8Sx+t6QJ5/n7+CpUAh8jCtiFy8I0lJVLAP+RajiWHkunwUaqNfUQ6CiJIwefY28h"
        "ffBGWxasY3kyAKnm+5PdQRJ61tIk2MXts7cVDab3QTXSj+sIj6F2Lp4JFymoOIAI6+y5+Bdwlz2CX2HT4QOsM3cAPketvAp5"
        "jK1ntWAhMZL3BzdAByyQ7YiPRX86zkkv8XOoP5IZsMhCq3TcG/0Z9wB2i/WW7ApmNvWSDcQCDdcURbzF0lPyGF63fhG15vMt"
        "XeU9bAXkftFwy3NMRHZleVRk6YWvtJwG/cBaU5Lgs3kYt1CwqvmN6Ds1zXZS0td4hVstdFj8eIpoNnsJhrM9mUzitv0DpkLX"
        "kKFiPTefjxN9BUp0osACrgnSRPc4UrxYcg2ZR7RXeqJTiQJFNnYKPy8jCFykJkaIRon2oy7ivVgGvl1UyX3A/cXXmTrChLfj"
        "P2CFaCz/HzwlCKamQYqII8cj9eATI+A+od9pC/0blHJldCu+NxJNHYMO4HA0wlSsyHoFrhMMM61GXglDdUvxM7jQ8hr2A9fZ"
        "OHo2HMgBNswZ0SLgWP6ttVG0167mjqBjzRWKR/q7nFzVo4nDE8W/TCaQKFxCreGKiI5MOv6N8cPbI03UVcVHc7z4BDcTiRau"
        "N43S+Ft+8T6uabp24krhf9QE9pTiNFnP+rh46aDwuHJc0yl5g/CG3iz7isTZSmXPmbPkPdVX83G0RHTVekQ0kG/NCoUf2Azk"
        "JjiMVKKV9FBiAKjgG0EyNhC+ZluLptMT0V5wGptNFJH7AYacpERIEhzGNFMuyFsYaJ6DzyVvczIWofNZSOZglw1pYDc/11rM"
        "H2RD6c3kL1Tg+E3785G82vEXCEUKzRniK9QQco10hy0W7cEvFWTbN2Cd5Sb9VVUFOwz1ES5hAlyuWhjZG0mM+bZnvaO9RCC9"
        "aAce+xydZeeEC/h0yQThXf6+5G/hHvqZuifjL9Aomk1bPefbS/FsRXtLowpjXqMtUi+qK7ZUPJ4uA7MlrUhXeFPq5hiOSEXz"
        "rfMkRcxMpgpvZrM5AgiQe+RiLITbzRfCy/a9gjGUhOawCPs1+IJ7wgQwx7lQxkpX0jtZii6wJ8A2FEFNZhXsDFsbPp8a5aiF"
        "J+yz2WMUj2yzZKH+TIklXTFJPwWMFQJbIr4JIFhvegAaLj1hNeIrFbutCvEx0QXmk2Q5LJV0AschJ0fQ7YCRjkZi8Rzxatgo"
        "LMf6wTXSjVgx+V71hl/Meiv2OAwijh2F4OK3xtWqf+h79FGZu3GNtMWO8k1EuEWCR/MLyCRED785gth7+B6bN3Vb/LzZLg53"
        "tKVW4Unm2fhd2y7+A7uXzmHf05259+g70zV8BruQCkKhNV90z/aCx/B+tmHYLlDPPqCmiy3UCDpLUmcfKvhMhQm2oyttRyU5"
        "2DuHJ94iG2XVoZ+Urazj8AqJlvpHmAUA/lXgw6YJLMKd9ivKZm4pr5I+ZAZLUdZIfMUHsxGinmhfOlb8A42igsV5+DPbJskL"
        "YoE5QloAGhyvxOtZBTyIr2eGgm54FDeL2Snpbn0L7ssI/T5RB8FB22uwGYshakyXBYQw3voVuSyqYLPMLeqZdC/TT9d6Mtau"
        "l2C8F7eRz8NLmI9QC7xBayYJNzP9YYTgtwmTNvO/zJvFDxEX60XknGgiKbaTcj9Y1KD3ENFl2tWameZc7hyxzvFLnG7Zg+wQ"
        "h1lykLkCFx6hZ6ArxJ7mWc6IIGGMnBtRhY+ybFN4s++p9/J5tkqkm/ixZaUwWrzXMFPSR+Ru1IiPCnDza+E6wW3LCLETozCJ"
        "yHFhX/tO5JlEY52PIIrb+izxDnygfTgxn9klVZvr8e9CaF9LbAIq8AsKgDtQICwzGN/Hr2JHSo6SQ0i9+rphNcLKaxp6uJjQ"
        "hVovl6Wsl2OcaDCJEDb6DPNS8rdtHOcrkdoOYuvBTPssxTbTMSRe7G8olOVQfwErPMyUSPeaB6N9FESjQV3J/LKpFFfZ8ZQO"
        "8xMdsHQVFiAL6d14LpCw7oIf8B5lEnbEAo0Cl6VwvOmTa7OtB3tVWkzv4JZxz+VvzJfQ7hJP03p5qV2LKQUdjKnqHVSYY7qL"
        "whYLDgj+gq3ZwaCvYAe5Cm0neGlRCs8RmbadhBEvdewG4YrV5ukM7zZGP4e7qpRY/qABws+2HYIOnBpPd3RQlBh+od89jMUd"
        "NWmy+KpfSpnwm3W047ZmiEVo/1uDmBvZflI/5jvszuXBXcR1brh1gSoCOdNk9TpkGU0Wq7JNPNZA9LRnCzOgnItBb8EB4Cab"
        "hy/iP5guuS/iJPWDApaayul/FREta93nmjpSnLqPdQCTIRqOl1o9uKfKazYNmeh6XBeMOZSRLVewjrJ4y0RkEPYv/lj3XJGI"
        "hppLhO2ER/TFcj333bpXfswRxgRJvzEvyO6S7tRdgdXSWxoIBPrDHnnGbtwZiYhD6FEwyGP8H517pFxUfsw3ltpojXF9a8Gp"
        "Hr6da48Q4xVnDG2kTbZq7JvookEk/4B56NI0yyy90Gv8MjBcXNm8ViERrq3frElAXere+J/RpcF7wnJeYT0tvih1rXge8MAW"
        "Smoll8zzlV2MA9GT0p76dcrPVI6jVO7puAhOMA450bxb8kaqqwtyay8iy2Xe7fHG0vTgPdos9LioUb/WdYe1wNri86j5Nj1N"
        "c6phpriD5FTDMI+nNpr1kKzVP/bPK0mTD/ON+DEtcAkxrSo80GBubTN7XavwUQ1URfx5FrDV+gHmiiabv8qXsyfsVbKtzAlj"
        "SFBuw3yWdZU6/KhmYQIiZiucflHlWEV0EnXXfVAftPejB8iOcVozq/5O/kXelp6jFhNl5AiBFl1n0cssbEfSU3HMck98ju1t"
        "z1Yu4lqMqNRL1M+Qg15S72qehOb7vCnhXMZL19VQajHSwTxRPpwz8u1hJBCiz+iHRDT7huklTzC4ik9JjfWfPW8arxAbiTva"
        "Mx6DbZkOsZul5apEjpSa2rtFm2+SSz38TDr7Qe+QpqM4qk6vPu3WFRwyCFwWw3/1d9TdBMPLksLrTe/MwUo1qLR3B89lbWz1"
        "MFNxqvmWEgUbTd3Fx5V7q74pYuSvdJnoCYnUQon/gmNMn9Un2BzHcyIZ/+DQCPozjcwU5V+WX47TPvfqx/HJIctycv3GKW0/"
        "QsMeCgb+/ukfLz1XeNInQNS5Ya4Uw5dZO4vWCD7X3QjItoc0fg5z0UJrL81YB07NxvfhB6wPJSmOJmwdcZiKtiAB+S3BhpA2"
        "E6uiWbVnR+ND6rpmt3YE7Rd4+88LyR//CXkLZCvD8O9fpFzQ0LwhqikB91/+FWOEW/PjWzULY/501Jx32Vk4zucAMVCXhb1U"
        "BtTN8fdrmct+Uv1HnnekOWNAb3Y33hf+4IrQQcg4Zoio0ZwofoL+5ZiPqoXXDLTyIjrG0purdjlPTjQtcSlzNHCbpNutBPfO"
        "hdT7Y+nSJU0Z8gkuGSVn3L4ofOtrhG/d+lTZZSNcjhRJA5Lg6JYxykzZkZI0fxvWo7bcc6exhpCKq82Tmc/upxl1VXRk7+o6"
        "9JVqV2Oi236uW8OQNtUNt1qyo3Krs6yJAaO1TeQ8/7iyG66RxMrGWZoR3ELzN6JIOlwncO7IZPY2OlSwy2B1+US5WGZ52rSR"
        "dErAkIoT4pXy8donknPCiurDrUL1qx3r3R9at9i/+sypzyKkCkfzNVkT0ag9J18vCrBMAGFoo2Se4QB+VDzHeEahdXShIj18"
        "WsbAfprxuit8nKyTbbnkKX3T0V/eBnSzjJbRsMhuFe9G/2vUaHRIq8Yfmh3UIusyz7ZaF/u30B516fZIzVx6lqFck2mbTCOK"
        "4xYbmif4YS9hcI+k+jhsqVprDzG4hyWXFwh+qsdUHZSq/eTv/GPKGbRoaruvxuumSJ9U/T7rgvB9OfeD1pIhlj4u7tw0wxTX"
        "FKqAbhG3tfURQ45gM9FtaBhYQl/GVqF3HH9LWlO3bPm++bWjsWLNwxbSrg5dUdRKttf7fXZFxDiBrLBdoEVG/9wR9ojKMnAK"
        "KSqxjCI6KT7VpygfiT7U4Z57Ca/i9xH9qKm1jX7etgYuU/TZ5K/QA1frfNE/MJ3rTyisH4TzJIeaO6qv09vpUGKi4GbzSa9n"
        "lv7WHP/hpT6e9fxDu0LQSpjU/MJvoamtURvgYulguO7xnHdp8vYP0n9kMPfIxgmKAdgl8zthmbJTzWh3GXpCu0BzwXRSQhgz"
        "1MAWK75ofCr/jP4gv5Nt1D5Uon2gx5HyMr+59DId5fYICS1fHbWzRVvPtj5nHVk9rs0bvUInaCv7M1SY4X6mLgp74DmoNkrE"
        "yyQGO3FEamqZovQArYwH3X9TeHOviMZaxn47fG1pGtqs2ahrxzOqn9pfklgC1wZ4DbSMdmboYA9D9QtiqP+tP5/UJu4ueUyY"
        "hXbTFfvK9TFkof+u0lSlu/JJbaLsm+hTncKviflc3iVqUUOQucK/p3GlNdF/UH1be7u2tyuTLUNbL2npVIn1eJ3TFvYN+lH7"
        "hevqNUk7yo62s307KrsWtj27XHXKe3v5PPEuudowVbSYSNV2c7tBv6cRJkedrecIKVLEP+DFQsIaIzyHRVu6qVIsA4nbeJb1"
        "m6C1WNEQ4z1VO0XgTayhSrldEq1NKhpGIcIB9rcES0yy/oSLXEY2UpIFbncLdf5Gbpb+k6S35HVtroeBS2tcGbhQH85cUi0n"
        "PxhQ/4xmX65K7WUQoAYXt/rLsgOiDoZqyTSqgLjNbbL5q0+Rh21rFSs5f/t7ST6ZyUaqdmp7CpXCNvwPY7ayjTi7up3M6nq7"
        "6jCe4NVYHqDJIp9wHdFpuNRc4TmtcppHK3IQcgj5YEwJvlozglwYtMqy8U+HuJEVK8nEkGtF011Hq+78wgOnyX/k/RvSGhlc"
        "N1lTz943N2ieNn0XjlBYGtzEL5BvWIZjIfNNtch6BNvIPBZswY8bc8Q9iaOGXwoZF2SfJDNQVjhb+qi0V2QP7Vkt5jMH5lfn"
        "Bh00mqihmq/Va10ZiFpL0ceKB9ojonp+ON7A7aVKFTPNT5CLyhXVT3we0KomXdARs2/L6CCztaopsNWk+gdMv9Aev1Jd/lEn"
        "1j6Q7gbv8WLdYU+dOdgi9T+oLTE5k2LDWMf64KSKIEG0q6XliSgcs1sGqcUt19yeGs+gqyXQ7kW/chlhvWPhgm+U8gKH6jH1"
        "b/2dduEV+fgWz5FFl7x/i4eX3NY8dOd+jvHuL27fMlu4H/+bWiNMoVPpBEWJPQeZyS0kPgK9EfGu0UnIsV7bdBquv7LQ0Z7r"
        "hXYRXCZHszelY2B7faH6JK+xEi7p2kku3+jftizXY4ZUXCy4SEbhDtxDP9rjpm4iWqPGmoMxpfvt+liilU+vX2M9g11O5McG"
        "pIl6Fr1rZeTDq4f5jOSDTOcVRtsQ0Sh7sWSSYy9iEZOOIQYi7E3daHta8JCGS3Stt8RUbr3kPs0QJoxDbtkuK0rJwbyBC1BG"
        "WC86tF79q6e6/C0cXmP1KgLD6nP9/qa5yrro7NJQ5kCrLwWT3dYo55TmeiaLYeGAyOuGdc1FgYW21ob2HklWBZ2sPmmZR8e4"
        "7rVMYTop3amv1pfqTPtm+3e30+ae/FpxD2oX20n1qnGrbLXggaM1vVCZagkWRuLVhmIZIprXZBLN0ZzNOdJ+jlnTfCeoq7Gf"
        "ZYj/sqYl9EifQXUlgt0CP3DE/F6u4HY41oqPQIvpjBLAUEuS/AZyxfDAZSp93lEtfUb35UaA1eK99gdMsXwg6cdvYceon+h+"
        "4iFCF1uK3GIUyaTUVOQUpyXucRPJAdJkeNm2RtZk6yqIx3sZeisjoYZ8gUSJptjbCMLAWftxxRNzBxRK/OzfyReqC8wEaiB6"
        "SLCJ87a08VhgCGVUXh4NBqFWMl43WbEJ1JEG+p16jG2jrdm9Qe8DzrvhDalYjtf6WgH87u1oBEy1b3KdXFyAbqCmSTFLnKAQ"
        "mPiJ/ELkFW/CzCQvlNJHkZ3oGjiG6YquxLbDWttk6SnuEdNWuNVRKHGlntN28QN+Bd2MDENIbjXRQvpgo9CTdIYgBrGZl0h8"
        "hfe1FokOTKIriDhyieyg4xp1y2W31Z0+KBvBqcn9+D3ioG0EHiIq1DGyVOwv41rRCGGQc1/aiL4Go3iU5EOzUDRNUV//r9qH"
        "D7HXSWrZxU5kYOW2cAGElcuy+yqvsF9MSteVtv60xQ2tXyEe4OJdP1lySxKib8BmKm7Wf1dXAA/zNdl2bjPXjcsnziG3jf+p"
        "tqIZDeO9PtDAVOlaRr02lvrctH42GLwL9We5hcp3hsVovNjiOIMkYn+Y76gLfAPr4Ai4Dv9hH4JPEonNYtkJ8iBYLPbRj5S3"
        "pccJ0mwvsZ/iEMtU4XcQDSzWcLc003vHZc8Jlpd2iwpwg1pW+wtN60w1rSaVdJXfUZ2snqMkZJ3r1qoC0GCKg1JhFP2F3yDt"
        "aM7AhkqGOtaxzwRLeYbVCXbZFOKdeInxpZyl83F39oc9SXmbUdpLJHMwk2mj9DXh0mxwu+T4wY8WrjYCSbQUaqNwD+l7x3Vu"
        "iCDfvlDcwGVZFZp7+oXodNlXWxr9ShFqj4SFxAXqGohRahq2yMWSfi2HVKMoES9CxwgD9FnyUOQa6axP4VNuNjGOa8WOwhYw"
        "7cV/6AtsNt4fFiG37EvlnkxX+wdFMdPRtkO2gR/p2CW55gDIStG/9u3ggqjCng13yJcYvosy+EbsHf2Cn49P5S4hOnqa0Owo"
        "wAZh62AO2xH8FmbYTmA/iamWhaJBuNocJLwl71j3Tt0Jf9M40vuNhaHOuB1s/IUnuA7XeTkGaQoYVF+iSbEPcIS6+pu2Iy2i"
        "QIrjx4o+2GfgU7HLjCdzVFLKBdlECrHjOJCJiy1LuCqXyba9pIfCTCmRTnAsbEE9YRZP0CvFntwy0MzegkXS+fqOomzRZcMG"
        "Qa7osOGybBP4av7sttXyxR7lvth8mI2TfHK8IUzcR+4tIWG3cy6yessgbBMe56gWn2TO2mXuy2yI2eFppsfpVrmhzvyzUnWF"
        "cbftVm227uGyVWnaZSDZxWaTmuK99nLbmjp6jmUyrT7yanIRt0GWbhwpDhLgus3KNliTyY14hBvo76xa9JwPZ8Lxh6g7t4qb"
        "KHRzDMRzhd11f5STuSZyvTzYMZUeqqznolqWeY0jv1ojlbn2Cuw0SAAufAmyHPLoCEqAPcZfOMbirxEV+Jv+Ih5p24LvFeub"
        "HyhpACxS2WWkxNaIscKx5Hvogx9hnmCnsRO2HkSidLN+p+Ct5JbtP+aTIpq9YS5XfuN+W0oUdqbQ3iQ/ZAP4SqSKd2EmokPF"
        "S1r6ut5k+5p+us6jcNouHUlNIe0qHXXHJhRHiNaZ16LxkhXWB8Rb2I72EzbCMCoLJ0SJ+jbiC4qo+guyQYLBZk4UB1s7uioQ"
        "aq3DWX7a9jpmuGDkWTpWut5uBo/xDSwJVoGR/GzBWMoXrhdNs+/FTwELW4485bvjz9iPbF/hQbaUr+VRtBxMholMvHMfvNKN"
        "F33FYuhiOBodgf0hXdBG/AfaybxL5Cb10s6XxHN7kBT0tO27DHXkI+MEO8gDYDZRxdh4HGSByegZPp6bJ7js6IVPFEZrP6gG"
        "wRC7SlQC9rAtzEbZeet9pJiIt7+XX7L8JfAhYs2z5JlMnZ2Q9IRNjvbCA/RlmIV/pivBd7wXG8YlCV4xB9G3cCQtEQU50SiH"
        "d+AjwThOgY0EKt4BBvASzMSNZlcI/3A/nJbXIE/AAiYRuQOHIzaujLsguESP5i+LpOQQaCbm01HoIv4wIuA6OG1RZNeIRoGd"
        "1CvMAcV8A3gHr/G7EAm8jFi5Rv4vQQeyESGxcdxI/j2/VTCeAkCEt2Hy0N3gHnsNnQ4AewMMRytZG3qRH8NKhIPpi7AQK6FF"
        "whuOTOSr5KcuQvyUsFnvCjfCVM6CLuM6wjykI/+WvYzlgv/oQwSEnbnV4B+uFnEF6zkrGAcvoxNhFXOJuAP7spf5L4IhzAVG"
        "4KwzDeghZCD3DZ3G38DWMzy8gz9l5sPe2Dt2AnIdv0orMSnahbmJDEZ9qVLwmzhPj0Eo7i42Dr1FPcF+Ieu4ocAIzjNNSBvs"
        "GDcZGc6nIvsxKbsf6c+cRinc6ljj5EPz7fgt+FCmI3grpBxu/EpREL0Avsf/Zrpg8VgKswq7x99mzxHxXALfFxnDyYhnaGvy"
        "X7RRPNmeyoeIUriL7CGURPqyoWhHdAX/GNTCFLQt/M3ORyEsZDcgODqc3w0NSClyl22E50BvzhP/BRrpcDQLvc+1RbsjAdAF"
        "S6XTgRF7wvRFFqEb+GUghljKRCATiHh6BJThm2ABew9C7BMI5Zfxs3E3fqFTRx3o63AG0Z28ih4i3tGX4CtiAOvG3SCu03Ik"
        "CG9PR6IBeCL3FkqI8ex54I2EwTCsgU1HwsB+kMCHIaEYzu7BrsNRrAS/C9QMjWWAh/RT3IoUsXooxyxsKBTjz1krbOP0cW8w"
        "FLbFbvCfuaXYVue6JoEkuAgRAQi/wEFoDqvC9mL+zF6ExfRUAfoI30BDpBfamatEEBiBBIKX7CfkE7qTtXPNAorlGDMmRcKd"
        "tdwcbBU/h+OJZ2x/9iRxhL/BMuhoXgTmIAiyBKRzE7A2fA0ciiZyvxE37D3nATqg20Euvw3mgHscjQB+EJyLxMBAJJS3A3ek"
        "E1OKiPEAZjwYg9yHKLKc3w/egpX8HT4BFfA4nId7MW7oKfwMtQotxCax6wEF9oIz0BuKsSJYyC1FIpCOnCtSCp6zXdEhyFc2"
        "A/wBudxaJAJ84d6DHXAVX4SW8uF8JraZX8qPQm/xJ/mxiB4I4ShoQkr5r/AMKOMHIN5gCL8CWEEUvx6MB0/5m8gHaORdkC7A"
        "yI8GX+BQeBRk83sgjdTyXvwNZDZ4yHs5ZV3Oj4I+qJ3XgN5oJPzAt0HOgEgI4CDwGPzmFaAV+AXHgmmwFmaANSCZn+LUjp0f"
        "yHPgG5gHt0Ab3A1WAMhb4RRAwmswHY4CLfAOIMA62AvIwTpnDWeGrREfcIrvCvRIM9+Vx1EN8pj7DQ4hF/kzMBUsgsmgHt6F"
        "r2FbEAga4GZYCJ+DPGeVgwIDhFAM3sPzIBUAsAF4wyHglVOyHWAo6An7O1cgAlNhEZgChsGk/3939UmQBn1AW+Q6jAS/wDH4"
        "FrYG+2AIHAY6O9f+DS5EnsEg6OWMCf5wIciHns4K6RPsAuaDjoCF3uA2DAaZzhXHgfdgrrPO+gzCwWfIA8wZP1Y75ewBFGA8"
        "PAReOGl+wVpwF96G3QAC6qACtAFJYImTphoeBJPAAfgTTgatnU+/gjPALPAb9gQTnfLKnRmRhhpwBjx23rGCZpgMr4Bx4KJz"
        "bJBznnQoBAHAFxgh4uRogO6gCObCAaAnqIQOJ+dU0N85dhcsgxIwzTlvIZSDgyATPoEPnLzz4EbnSj7Av8BA53Mjnd7wA7YB"
        "20E2tELWqdH/fQM5FQwGt2BX4ANcgQvo5JS+BsYAFZgMciAFb4GPsBXY7OSIOe/1AwXwolMSIyyC75y6+QBb4CqnXp879VoC"
        "eXgG6p18PUF3EA/2OOkXgdlOmdXgKvjitGWt0xJHnLoXOf0xySn9aLiVT4Q7nU/XOe3hj/yNemJnnP55GXnkpPgMCTQSaYKn"
        "nRRGOA3+gJud8hc4ebaCx5z6xZ3+VQpkYIVzLccgxR3hlLyQn8J/52/zRXxb2BX6w0R4D8qc2j7ltGKds38AGSAIBIMOYCPs"
        "5tTR/2z8N3jiHP8CzoIuIBEsdXrwRWd2TXcejzrvdfg/pr4CTqrqe/y96e6ZnZ3tbpbulg4FCUEEKUEawUAxEEFUBFRAkBDp"
        "Rrq7O5aFZbt7dmIndvr9zj0zX///vZ9X9953343T95xZaiDMXSeqN4x9HXUQ8q5SD6n71CXqWxhfHaz3CmYe8xHzLfMv84zZ"
        "w8xiRsIKpgBUtWI6QeoLRzrI5+8zw5jx8E0h4wlUBsoDEmYg8wdzGiDyGvMPvD2PWQgYtIG5wpQAnNkZORUGsJZNJcAI3Uw9"
        "UwN5fOh5B+xlB1i5bvjb0YNhTiZQPakkWD0f08Q0MGamGGDtCXOKOcgcgrl9wBTCu7XQRgPc5TNWeDLCjFYzucwd5jZg2nXm"
        "FbxRBrlFUKeWKWX8sMZSKprSU3KAzgZotwqSC66voL3r0OoTaMkJMBoGUD6M6kGNo6bAMZv6GGB3FMBcCpVM8QGWxADD5Jet"
        "2TAKEbSpgVYNUNYaxtYf5rY3NZRKhVrkl6kLmTyA39fw/VzmEeDTQ7hWMx6Ap7ZQbyBAVS/41njAm1HUEJiDREoL3xBQKuhn"
        "NFALNSWEllhAG3TwnAW96gznDFjxKMAgDmIbDdRITYXDvGZAnTjALSW0EgcpEXpFjgSYywzAtTQqE9oMhxHqIb8jfK879Lgr"
        "tJkJb5AvqCDFA95EQ/1WUDqQGgBHX4D9tvDUFc49YGX6QE6P0O99d4B6WTA7beBKjlT4ViK0QTA8DFpTYssqOKth5pVAXTTw"
        "TL4VjykN34iH8RggLwq+rYdzMuSQ+U6CNiIhPwzGQEYWBjnhMCM6uI+HmkkwKh2U6PFbGpwvOSbyC+QKOCuhjHxbB+3L4U4P"
        "M6aCEhmUCSkRFWC4MH8ceBJAuRBgUwBPPDhzYSXk8EzKWQAzdqAdblg7P0PByjsZL9x78ezD/ADCGBvq+iDXyTQDRFqAejRB"
        "MgKMmuHaCMkYOpug1AE1XVDXivBL8m3w5Ay1ysDVB+2Sbwagnh8SyfVDfgDetcE7TdBOI+KIFc6N+L0GODdAi+SuGa4NkKrh"
        "agScq4M6Zsg1Qx3SQ4IdJqxvwnrkfSu07YBSO6RmvJI+eeBwAI2z46hdcHVgaoH6LVBK5oCcW6BtMnIjvmfHnOZQT0ntFjjb"
        "oe9WyLVhPQuWWrHPVri3Yd8tgN/1cDVDsuMMubDfLaE6ZMQebM2JB2mNlAfniYGZcsKV9MgHK8bg2QOlZG4ZhmAND1eaC2sm"
        "gLXmwcEFOJAhFkgxieBJi1BMIFcBOUKsQaBEBPUJ1AiwnjCUSyCIQJ8CYE4MJWpsTwt5GkgEEvUAi1q8JzgcjngeDXcGfNLC"
        "EYE5cQDzCYBLcXCfiLiSDG/EIOakQk4sHAmQE4X4Q7A9FXE9BZ6TEf+TIYe8HRPCxxi8j4PyWEgJ8B0DXONCrZKvE6pDcqOw"
        "F5GhfkVjrSQ4UgDX4/FLEdheCmJ7KtaIx5Jk7HsqYm8cfiUWRxZN6ZDuhEHLhAJF4Fyo4NDA3JJ5VuNZDmvCxZklOKiA+eTj"
        "OrHg4MBK0UAL/bCKPkhBCCWw4EAYa0GcMAJEmwHK6xEOCUQbET/qgB43MuQ/CzQiXDVCvRrAi2qmHOh0IZzLgVNVgXRTAecS"
        "4DnFQLfL4CiGklLML8enUqhdBMcLoO6FULMEagXr5Yfo/Ss85wKHfwXHY6j5BHjpU0jk/BJyX4SuLyE9htLXUJLDEEmInEkq"
        "gkRaycf7PKiXC3eF+O4byH0F3yQ1SuDLRZBDvlnIFMA1H85FUErOFdg78j8SKrCXZUwl3DfADBgR9xuYGhxvHY6O8EWCdWSG"
        "CKWw4LwZQ7SL0AY74hnBKgdeCQVwI10iNIpBahWkV4QWEjpFsM4P3JIDT2ykroSfsXEdgxgoAzwhmCOFVeciJskRvpSw/io8"
        "pHBPsFCHnFGHV3LWACSpsUQawlId1lRACwTrZEjzDfhOJNwRbhLkNARzCBYSCI1BXEpFbEtDHIpG/IvE3FjEvHiE5DjEtURM"
        "hDsRbIvDXMJho5BvBvEkBcri4Y0oOJIxL4gbUYi1EYjFBD8Iv9Njn3SIc3o4G6CfUcgLdcjZtcg5CSUhNIaMT4K0hQ8YIwlR"
        "Kxk8EX4W5GVBOiUEbGFgjnlwx0I5QQLzTlaCQo5GOBmhhyysxQJeSFYteFCwIoRqekMUsxk5kwuSBbmBDbDNi3Sd5BP4aEZc"
        "syClJpykCmDIBIcF6boJoShYRmQ/AnclcFQC1BEcrMVE+GIZPDVAPpHQShFHSxAXghhK4LQYSioRV2sQeiugtATKyrBWFVwJ"
        "jhIsLUUprwprEEwtRAwhx0vAqDzEFdBUsbQI6wffLED8zwOMI/hEMOsJSnH5cORBSQmcSxDfC7FvhF7kIx6W4FgqIZHeVSHH"
        "rQzNBOkt4cJ1OI7geAkekrltQh7YhPNnwblyIa6ZkE+aQ5TOgXNPMMeP8kZQQnAjDrqQC/tD/I9GLAuuPAdggw1rT6CGj7lB"
        "mBAB5MgRd+QIW2KU1hSIJ+QapNg6xKuwUE0pwmMU5hMo1gKWEAofjlwjAvE2yEl0yMui8T/JRGN5NHK8CMQCfagmydGhXBYR"
        "epvgYgziTRi+FQ5PeuQa5N3wUKukZhzKjVGIZzHYZjjiegxKuaQP5At65GikxBDiRHrsUwTUi4FzGHIiNdKS/8mfEThyPWKk"
        "AWeAfFWF+qQSZ02OtOV/hwrmjsxukHcR2SBIyUSQI6IIfjGoMRDax0IcJHIHjZIHhdjmRVnFhjIOkVucKD25YeVtACUO0JRI"
        "KwGkyQRrWlCy8wPEPAd4zwWtkNDag0wq9LMSeMl2ZjNAJAt6Q2hLM8OhCpm/EWsIxJ9ltjBHmH1w1EM7fuYTZhUjpk4zJxgh"
        "zGpP0HE11GvIv4H/V+hL5mfmPKTj8G4dYE4lfO8C9DQK4NABUHwFNLMjkO4DT3sEeHIN+rGL2Q055+BbRLosh15eh3rX4Hw3"
        "xKGeQl4xtGVBXu6BWlXw/BwwqwLuW5CnEMhuQr5jg9kjsBuUh4PSI5GbG3E2GuE+ADNAoazAQQmBSNwN0A6HInUJj3IjxQvg"
        "OtAoS4hg/n0oDxJ+RFaH4BThTiLUIMIgEeiTIeV0YT0B6hlZoDOFoczCg9Un0JgMugjhJZqQtChG6ixFWArS9jTElCDEEFwL"
        "1lSgtEjeCHI0ArdqlDUFiJka/DqRl5TwJEIqLoFyIk8aEHJVWEsFKx0H39KghutjiO5HIF6D3ydfFYa4oh65igrbFEGrYuS+"
        "hCZoYAQGrM2DXKL9qLFFokMJsXcClN5IG4TLRiBvikZIJ6UR0JoA3lSjPKdEzi5GOqPGlkjLZFw0jjiogZGREkwno+RQLSjL"
        "BaVxHtQja07DGywolaE0SNaZSB6EEzUD/FajHcAWkgZ9qE/xKKKtNKFkU4l0vhzg9jVKOHaAGPJWCdLbWpRsGlDmKUDaH+QM"
        "BYBVhF80ABzVYi3CkwjFL4Ir4UGFKGPVAkaUYe0i5FyFJP4d3n8OOELaKoe6hdB6LcphhJMVAE6QvhCLxgvEGMJlSL08lO/y"
        "MPc5JCIRPkO57yXcvUL+Uo78rgFHTSTdMpT9iK3jJXIoIpFWQrmDCfJwHkX0IEuID5WjnmVDnawO8mmK4IQIVk6CcCOE1SCw"
        "IETpzIOygRzXSoNShwLXl9SPR4koEXGDi/IEDzEmCjWNCIRtIZQoEW6JPqFGCUyJbRFISabaUu1AvopHSFEjFBCpKxPwKBFx"
        "JRZlq0iU0aKhfhpIVRlwBGm4DrWTDGghFc6JKC+qQ/YGgpkG6EkCtJWEuhLBQilqZ3y0Caig30qEf1nomZwVCPVC5JFEP5Tg"
        "swrxUBnCUhm+oUN4FSO1lyJ8srB1CcK0CKmJAOckqMkIEZI5KJGxcbbYSM3IHw/5axjSBTXyDEFIOhagPSGAFgE/8niyqizE"
        "DjGOxY0atg2gwY7lAmiFBm7SgjIZkc5syEc8SP0YlBCCOpMVdeigNcCEskgtyk4ExoiMUoMWAiK3FKMERLSVPIC0HIC/evyf"
        "cdXITwguFKH0RXgLkX1eAcQG679BiC5DqC/5TwYLwvOz/3Shl/DeyxBWlIUwqwhx8A2WF6AUlgu1irHlImyxAnWbSpS4SlA2"
        "JBJfcWgEZSilEbwmNWsQ+ypQqyHUog7HVw11CpBGlKOsVgnnctSFmtByY8YZqUIcr0WptB6xjjw1Q506xo9akBclNAvKtza0"
        "aRBbTlPIzhG0gPhxBTlIme0hWdqP/K0FE7mzhnRZD3IyokcRfkQj1LAAFvzImfzYFiskP3DRUsVGO1VQwuNhHoFBNsogBDZl"
        "0EYA4IlAAAvpqQi1Bym8wUKZhUglwhDskz0J8qxDGCPQHon8SoY2PDXWUiNvEyF8y1EHiUQJLArPBpT7dEj1ST096lq6kPYV"
        "5HA6xOGgZhYeks00yCfJtwwhHqIISWKa/2iQDC17IpTBpGh/FaLFVI68ToHcOdgjcchmI0bpjlhktNiOCqW6/1litGg5DFop"
        "w7FcEfqGOtQHIsvJkTaoccxy5IxB3VSLtZU4nwqkE0GeLf2P/0tCNiIx6rpEt2Ih7tMhqwYb9S5CC9gof3DhaAlZqBgmKOl7"
        "UO53hiDKhtIhSSZMFpQF60KWNDta0UgO0c3NaBcxodxoQhhtRJnSHrLTmdFOF7TmWZDb2RAOgzaSJoD6OoR0I6YmhGsrymSm"
        "UH1iTbCgjbMRtZcGvDaiDliP+l8TvlcWohkVyIdKkR6UIvUoDlGPSsDGfKQSZcjj6kM2C8LhCvD8JqSplcJdMbZA3nuD10Kk"
        "T8UhnS4HqUY+0pYy3CUgWt1rpEDBVvLhq+T6BlsvDlGACtQ5G1FPDcoFDdjrBryS8TpDs2kO6WY2pJOEDpuRohLN2BgqsYX0"
        "ZjfabX1or/Qh3hN7KsFThiHYx0G8pRGXg/ZECUqWNOKXGO+5IXsYG6981PAJLApQ+xciFBLM5OC9COFchhCvwHsVSn1hCPFk"
        "L8YQsq8E7eOEFwYtfzGIj1Ehq2QEcmB9SHsL6lLEshiDPJrYQVLQVp/+n40wAWUDYmdMQ10uaPuIRTtKHNRrFbIOJuKOBOHp"
        "ZF+C7ANkAh/PpLIxtxVy+iQsTw2lNHgjEyTvNLSHJuG3k0NtxOFeAiknVk+yR5KAT8Rek44SQhZ+KQl3QxJRdonFpxjUF5PQ"
        "xhOJGmUE9jRoEY3D+TEgxVLjLIbhfMqRNspxjoOaH6GmXMRnASYh0gTBfxp3cJ15qA/ykF4zDKntY4I0nFAGP9piiJ0sqJX4"
        "kT/4EP+DGl/QPmD6zzYf5PBBq70V4dOOcFuH+GlEThfkbNVo+SOwWw1PtcgBiTWwOmRNCXLV0hAOliLWlCDO5CPfJ/w3P8ST"
        "yUHk0+dYQuRVYgt9CBItsV++xLwnKNe+gbt8tLgUIO/O/88C8xpL8xCDK/4/S4kRZfHgGIM7Li7Ui/1470BeSqQjglPskD5A"
        "eBihocTOQWaZ2KyIFOQLWSbZqO3xEM+UuHIqpO2SEJVWh/an5EjR1bjKYZgbtFZHo4YSj7yLQHM46kQ6TJFor9MgF9EgZKiw"
        "hXDkGEFpkY8WTya0R+JAS3Uz0pCm/6w8NqQgVqQcXrS0eUNSG+EHRF4gkqIMubwMZXQJ8kcJ7jAEOWLQQkiHtGBZaDeLDn07"
        "aO9zMxy0xfoYHloi+BSRCf4ffPJxToIcVRGiL8ReQni9FjU4SYhLqhETwpBDaxE3lDhyDeqcwf2OIG8N2mWC1pSgzScaJYUM"
        "3P1LD6VkxGiCqeT/+bah2sNBMDk7RDFiQ3uZaYiv8SEMDUMpQoY8nuzgiEJapwKTCmUAAfLrIE1VIO79DyL4uL+nRA1IizKL"
        "DCmrAGfDg3ZRItMH4YnYBmQh66wCetEeKUob6C3ZBW1Ndaa6Uz2orlQHSG1gRFnY30icJQ32Mz5kVSNakwdhnMwl0RXrmEhq"
        "EnWGuQRf0uJ+J6FOUqoOajjQ2tEAvbEDthBrjg7gvRx5lAu1PbIjQiRIN+APsby6UG814h0DeFWK+x5BibYaqQI5Ez5ahjJz"
        "CXJxE1poCW2wIdYF9yc9Id3DHrJXEptLE9IPI2AuoSaEdtTgF4whylIdkqPL0QZbjpp1KfL14J5KBUraNcj5S9EuW4xadCNK"
        "EoR/mlDvrgntR9SinbQeJfhK5MQNaCVyhSQjN3p/SJACsJHeEqhvRumHYJT1P8m/JiTP16IsUo82AGPIjkRmxwJv1KNE34y7"
        "nU6UzsldkO540GeHyGxclOWCNicZaoAqlEXZIclOiViqCe1PiPDMR5n1fzuDMpQPg3YSIebKET7FIf6iwn1tKWIbSXrkxBrU"
        "htMBM2LQVhqBVsvI0E6fBjFXhF8UhPQBLkqcxPblCNkaiX4R3BMI7n/TqMVz4K3/2f4FaGsiIyDSCvlz4X4yoVOe0B52HcxM"
        "c2i9/iclWpEfWZC+NYbsI2SdCfTVhPaqCnFfl7xTg6tbhdb2x3BcAvnNjDaTZ8BPzGiTt8A7NXD3EnjKdWYvc4Z5xPzLXGOu"
        "MleAn1yAdJM5DucbzDngRMTq50FNlsi0ApyDZiYM7XbxaHmgYD79TDbViRoEc9jCtKaGwRijKfJf0HuAzNAKZtcO7ROLTBFw"
        "tFMw/ufMAeY8sxt68zsTxgxi3oEvVjCfwhe3M72ZngwTmMUcZPYx9+H5LIxsJbMOauuYCOZ9ZimkB9A7mhpPHWTmU3eg9cXU"
        "fZiTcdQNJh5jj01MBFUM47sHY5oKVISm8mEcKVQXqifQlf3UJqCAbMj/hDpC3aMM9BR6Bb2XttAbaA2toDtTv1EDqFtMDYyw"
        "FVXLkF/VbPAX+rMDHv/SQJeAgtlPLaA+Y3T+af7fA8mUjp5G/8XaSGezerKfstO5K1nlrDTOLVYFewWzivKxbtM9ODl+vr/M"
        "3+g97+f60t0mZ4SD7VC0nPS+56wyv29dbY5yyDwvmoXOX1peOC94/vb96rXRA9kfsK4L9os/km5XfCa3KK+pU5VXVe6wlRFn"
        "wrJVXrlO+0S7WdKV24Gl4UzhpAf6+PtCj876tnkue8e6B9p7WZbYNtsXmZ6a2tvbUwv5ZZzenGb2fKbM180boOpFHFlANTdi"
        "b8RM/UhdqapWu0oaZltvm8nfrK9IehhdodgiMhm3FB+uaWy45xzLfOnILUl56D9Vckl579tzj/YrNvXafv3e93krLfud/zbM"
        "tKxr3FP1m4PDHa6YnSnLVrcydvyw+0dDPhxX2U/R4UjqxLgHGQs6nOn0oOPirKKItaIG7zxrmWWyeXHV1ddtXyS/Xlx6oz5Q"
        "d7O0+fX9Z63z3lTqTU89P9KR/C7Kn7Tzo04nlaZNTB2a9m1C96Sj2fJ2dZ3eb+1P7Bl7J7JjRJtwte5txTf8In+1s6ujwj7X"
        "eLn6UPWcqsF1hrqMuresF43jKhyFywvzjCvsa2zH/Ovl6dIy/8HqjvmuphT2XMFxekf5pbszn8y43uvxrOvnDnx28suT626r"
        "ino0pDO3hRvV/f011kSnmP4j4YMsccb25KL2jR31gyz9D3fvmr0k1ac7po9JrEoua/tu25FRP8s/4mQ5KO+JFm7j0vq7NYeq"
        "rNbnLYudla4DTTuqWqpWV+mtd6j1gr8kY+QzJZ+royJU+mkGl/YX7WntR2pn2J/6SVHLIs7pOqtNMpE8UThA/LNwJbOaFjsv"
        "MdfYg5lCznvuXlwWddX5l6VbxVRLWKPX3dG7x/OhwmHa4hlrfvv50PLBhT2bbrGaX9Rcydv/2fGNR1gnUneHbTWeSDn+eY6m"
        "bmQzw2rPvc44fH5bGT01PK/dqfZJ3Tp0/LbrzuG/D/tu6IXebTN/TE9OW5yV1IHdeXDHiIwh0Unc0kCqM8fylXVddauy5PKI"
        "ilON75s+MC4r71M0PK8sf3VtpXm1+zo3T/Sj/OewI/rbhpiEkdHPYv6MY8deS+mZ5cnYk/VJxvuJH0adCNup0EqvyS7wYzkt"
        "7EHeAf4H/hG2ds4h5tfG4oonpS8LBhV9Updd5bXbvMesVS3fVmyt0RUdzZ3fOMYeTU2r+enW6avMOdu5zaeMO0qO3j/89s2X"
        "zyKN590GegTvrj/M88i50NMj7K8Md9s57ce0dfRYO5gaVtfb3flIZkuKMj0ps6XT8+4jurzfbkVsjqI/613vtw5F0/CqH4tm"
        "VvRrENtYjqUWUe3h8hUFnxT8W3HXeM7Xi+UU/iP5TXtHP0u/NqpnxKOo0RH6iDMJKzO/bjOj/fLW01OKozLU2+TLZLXyWWIZ"
        "7wv2hYCbddXf2fvS+WfDiPq1b94rDCs2lHdrdFXPN6sa7jjeM31Sz27sk+999UOpxvKXfatv08szt57c2Xzi4pXDp2U7Ey8c"
        "uTj/iazq/eb91FpBO7rRtdbd5E6nd8f0Sgprs7X1howu/bYOOtPn106VKS9jxQnGuLczT3eiusRlD0jhhg+VcPkjfSpXvoVX"
        "u6P2nGmHdwM1P+BwLm9MKF9Q8UPl38Zyx6GWB4FZfIW0XLs+PFkTHXZddVlzRV8efSdhRebcrCnp76TmxAyIOqLdoBgpuSJ8"
        "n0fzfJwD/E7czEBqSwfbeOPhxq3VD6q611ZU8ht6NQy1lDg7u1dU7XS68k6WpFfMeDPSVms/Uf+qpPwp61rxrdor3Q89Pfjd"
        "kR+Ob37xS/FxYx/uDl87r4I1wrnHl8QaKmoVUZiyMeFw6wu9FvXzDnzWaXpGTWJ8QlaCplVhm3YdXrbNbHU/5c/YTzWjBO/S"
        "5ba8RnPj+01bXLd8Fe4hnmvm+JpJ1Z9WCKra1Gc0RDp+DHjZStFdRaPiO809Zblqpfq0ZpJhZeyW9EGZPVrlZAhTdyXURi0M"
        "+0Z3RLFeppfFiWmJVtiXMfufW6Wm3JpF5VmlvNJeJcuK29YerJ7c2FI/tmrBmzX5wx7ZcnaXLSx0G3eVtM+dcn/cfdWtrdfo"
        "090ORp0w3Bz5ZHulzv3EO4VqT591/8hS0g+5p1UjI25H9k460mZw392Dhvfr0+XzrIVpx5OOpBa3utN6QFtF9pqMdhmbE78x"
        "nFOuY8kcamujsa1NEYgObPFH+drbm8y3mkY3VNd9Ui+oP2ua4BLSLHG0/Lz0uThPclz6h7ybql79p2Fv9B/xQ1LyUr5Obo79"
        "KTJgaK/trDmqfKSyKyYrdGKrYAN3bKDW1d76U2NafbfqzKqJtdsqOY1zq8OrZXWtitMLVr3UPxubdy3/TPH68iEF5551v//e"
        "w/du2W8eOvHniUeXd985UGCqWmWP9FS0pAVSXBZ6SWAOvUQ2S5pt8EU/zXivZ03X613Y2YvSSjLuJHfM+CXzcFbr1qLW19pM"
        "bbM8bUPS7rAGqYivZXZQj1lvc8YJ1LxP2a2YP7xz3dG2VEtf4ypjhPVu83LvfOZj+hRrO6uYs5LTj/szuy9fIdor36qpCCs1"
        "ZBsqww9GnNBs0R3VnpdLNStkVZIq5WXheaGN341R+nc6v7SEWe8aF9a3afqz9qppZGPruuENgvKakpvF83If5vuLs1/+VPrl"
        "008eb8z1Pej+YvGt8+dP3njrakHud69bla1sbKo5aX9pe+72BRo826nF1HaOWVSjuREXn6LIWJf8LK1f5sqsda1s6fPTBqbb"
        "0j/KFrXJbL0v63CqP+HTmGUGi76d5jPVOHl7SWeZT3JKLBN+wDXQl32nPQH3D+4PvF3cHM+73kzvbXoRK4stYu9l9tC9OK35"
        "OQITPyBoES4XJUmOSE6K50gkwp78rpzz7I2cT+mLrKfMe74XngSX1D3bmeGYa13X9MCaYe1n7WebbN1ivWi5Wt/X1to4vKFj"
        "k7r6+4ZrFetqn1Utra4slxf1z7/6asWr469ZRYNLOZX7auvrnzcVWdo1F9grHbdbjI7+7sXe7VRXbl9hoaSPbKtylfqRtos+"
        "Ub9KPyZ8keFsVGrMkdhF8Z3jJyVsjJ0RdyTqadSuyKvhyeEqXT+tQvuWpkl1RH5P1lV6TXRApBQUcml+Jj+d95y7mDeMp+Ys"
        "52WwZrL7cmWsTfREdk9WOj2HPZKlYmew2rEX0COYtkx64Fv/HZ/Bu8ijco32rHC57aedJ53lFoVtqr3EVGCptm62HW/uaN7W"
        "vKT5nGWFdYR1anOJqZ1ZY8+3vjEvsw4wzzH1MXONi4xnGnfUf2h60tjXTJt6mL60DDVPsZRZApZW1pXNvZppW4HjuDPd/a7n"
        "mPevwDymO1vE3cpbLvxEZBTHyD6V31PeUx5VrVJ9qJZqHJp2Gqf6grpGtVZ9XfVQuVCpVuyR58q3yA7LhsiiZN+BinFU8rYk"
        "W9IiZkk2iz8VLxC3iL8XL5JMkfwtSZWulqyU/CDZKJ4g9okGiTqIfhfm8pX8Gq6J7WcJ6SlMtT/Zx/G+cVe6+rr+cn7smG4/"
        "2DyteaL1pmW65aZ5rJlnXmI6YRphPm46YHrZFGeSmTaZrpk+MS8xZ5o/sGRahlnyLJ9arOZOFq95tmW59TdrhbWHrY0txxbm"
        "+NbRzlnurHf+26J1f+emvV18Gf5egZHMGuoCPYaVzJ7EUXNvcVP5LfwqQZHwbZFZ9Jt4k/iKuIvkqDhe8q3kC0meRC+9K4mT"
        "xkgF0qnSmdLR0tXSs9J86SaZVN5avka+Vb5cvheug+Uj5HHyG7Lrsh9lHWUM1DRJRBK1eK5oiXCF4F/+Ct407nXOZ+zZrMl0"
        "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"
        "rsi0w37XXc1s5OeKB6hnaHto54fd1KZq6tRjFDFioWAxq9w3y7u2Zah9oOMfxxUXm+nPbSV2q47royKnxr6JmRu5LixC3pv3"
        "yDfHPrlpaX2gdkbdmaZW9hX+fF6+9JDarx2rm6grVIiEFuap87R5QWOP+hs1D+rzG/eZDa6HvnjvZN9U50TTuCpt7uib7pPy"
        "o8P2Tj887uTG8/EvWtUVsgbEHMta1mfq8Jj3yieUjjIOTukSSOttsIprvVONNVX80rblc2rY9fHWlJZy5pboqmpNmDk8PuJ0"
        "uD/stPZn+UnRdE5fv9r70nnF0eRIcC7xrA5UcjZL1qsmhrWKyI7+K3pw9KfhoxS/C7owbVuSLR80xNZMqH5U39r8qKU9NZX3"
        "SLZP0z88KeK4fqh6qFjMXeHLcbxjfr9+el1e7d26oXU/NG5rzK0PaxpX/XOhJHfgvV+vGS8OPpN+vPjinzfznk41Pvec0joz"
        "ZnS5Ntz4nviDMe/Fj1jYp33r3Nhlkgvu7o1jiybk5eYdffNH2c760/ZBrHp5WsSZuNXJq5N6JSyPydE9VJzlnvfXtBTZttku"
        "2Ipcx31DOL+Ldik/MHwewYvSRE4Pu6aqkb7FUfm62dONKxp/bXA3LDAztgFeLztW8kqRpGnU9FbfVtLiHPZub6A51ziz/kiN"
        "tmpUTfe6Ew2PrDk2n/2285atpPGr4g3Pbt0ccyH2xL+HZxwadtJ5tz7/qmeQTpf21yDP+2tnTZx9ZtZ3kzsNd3c0REXzztcP"
        "fPHOneLLX17XP1r0qnUd422n2JCQ3HZs5w86czs40/QxduUnrHLn+Yb1VWnV8fVzrMc9xzlcRVl4U9y15JjkGdGJYZOkbHaa"
        "5465V21YZd+qrNot5lktSwNFArlyTtjCyKcRS/QH1D9JDrMSvO/ZujTMrrlSkV1WWTGySlhbblxmvmvr73zcPNqUXPnyddbD"
        "y1c2X75+6uaJI5fYd3YVH/KGyWekf9c3YsTK6c7ZfT5eObHV8Nr2nWLtwpuNJW96PPzk2pg7dx/3ej25bpFbKvs+dmirxe2u"
        "tt/aOid5ZpRCdpjhO/o1zqpLqMsyHXQeprNlG3WdY1mJaxIPxo8Ivypvz17i6mfW1yZW51YerRtvee2ysGukc3XZkerYDjH1"
        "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"
        "/JFW75KcUEHMq2wgW6drnTcRlhn4ArqG6kPICevmdAh73Ck6TcgL+ybsH3s+ZXfK+tSzGYN7mTOWx1+Puc47wo6kbiLnU1YR"
        "s/HJ8FpQs6fSRjUtVDvUgGqldpIOpR9u2q53q7myxq7B3eO7oN0ru7bKTN0Tuje1CptH1lSVPfyV9rtXJb85KCUba6wd9u+2"
        "HN+/kHcAC1gQ3EkfwUqJzo8ewr8Xe5rvi4LwUuKMiY+SMCnWuO6M0Sm0lNjoyaH0kNMkJXU5KYlSjEMhz4DH+JM9ebY+Zrcm"
        "R23QHDb+Y5VZx5u2asLVs+Wjes5hvKxVjpCapO+lXKmnZU4d5Pei73t+9C3j15DbFsiLjWTTTvsYtwaChq9DnQZVo+BhQ8K/"
        "JEQLd/ElkecjDkW18s/EP4+OiiUnXIw9nj4xdmAsK/Qm/TFFhRtFRROe4NYABlg+ZEpgjWus7bC5UZdhOmkiukY6htnvW0zG"
        "HZpc3QftVaVE09Ap0STK/PK5HSvq+1asKpQXnfl+sHx7A0Ei073WxdlR9jDQZeAmYgIqAcRhvuB3R4YkXOCPFG0UFQhWRi4W"
        "fI/7GJEV2xXZLzEuebTIIoQzxNQtpGW4tRQ/wY+hIjfC0sEDQRO9Uut380/jHBPK0e202rsdJYax+vOa3vps9QO1rnuc9Jjy"
        "nSxVsUusrnb94hTOLfJ9P/HXX/eqo141wDDM3OjaiygFPcQ4ITb0LfYYQW7cqugRUTDR0MiQ6C+ixdG9oxzRHVEbozvjdsZM"
        "iHaEVTNQxPfEL0QpMZuIRocix8H94M1BpO+m66210nLXcs1Gcj/xlNnJ5m4lWXNc/0enVCK6Jks75FBlXff1FlNVXDHsK+jL"
        "y0JO2d/a0tbkzgL9c3W7dwricfA9Lhf0h3iIJRKFxz6PNcSwIzNiFFE7Im/EXhR2xeRHJkdfiXXEVsVsF4ay4ilnqRfIcCqa"
        "zMR/x7ZjcmHzofJgtG+Lq8m22bzLetTx3e1xjjIn9/DocPUxHUOe2gnvWtO1WH6twyW5Un245PC3jW8pn/Z/JZcxmoNNyepr"
        "8nxHMuyEH459Bdbgf5FJ/ITIxARNojlKlUCMGh8ViP4uGhpjiXkX5YkdGZ+YeCTuJD+GXUT7QLlEK6OMIBOIUwk3UOFAKVgY"
        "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"
        "2swa2d3YNps0td3Utm3c2rad2laqpG1sbJJV1rZxO8/zMmf+/5zzdR9RIVV1yn7mPDvdPxZN8NFQyZg++FNhu9iLI1PCk6KW"
        "RcmTLqbSc4Znt2WczdyfvSlfnz8uX5F9JY2ZDklGJMXHMGLFob3su4yeoK3Et2g0yu33AkTO/0wOe7x6t26OgiOe3E3ogbWX"
        "tU9sX9e4vymy/kvdhbqPjfm1Z+qP1+lr+LW9daNrhtaX1yOb61rmCkb3rJZfVmZoU3XnbEu9fsgl8EvYFmQF8TxjJ688ZEj4"
        "6ahV4djEXcn3sz5ldWeB0/9m1uZdyYcVcvJ+pK3PmpX8J7E4YWPMhwhe8MBgIPEV+RJhF2w3Yqx3qneObbEVa3il/6g8IyGJ"
        "DPyk7vf/lMpoKmq53fi0/kwjr2FPQ/+GA7V9Gl7WPq9T1DXW5tQBmmKatB2LBbt7GuRYLaRX7igy43xiuNqDQM6EG0jP6K/D"
        "f7IzIoGh3MipCQvSEzMLc9enyTPuZ4X1uVNILZqRdy0dnItN3ZayLlkU9yx8dsgO5gtqCF2OFWI50E+Bwd5mR6Ul20zTm+T5"
        "0u09jwUZ/KP8q22lzeymZY36hq31joaHNYrakmpt9bm6nKqG2iVVSVWrm35VVfM3t9f1CEW75EdkzxS1/gOaT/hNdl0gAslB"
        "HWVF88bwSCGjw6oiNkUvyanNuJsTnJuYFpG/uM/c/oTi5X035sBzv+XTU12ZN1LvxGRGJXB5wRxGHWMIZifOByIDjvgeWn/Z"
        "fhgvqQYpNgjtwgFd27oiO1Ob5rUy6l83ldVhG3/U6GrmVLX+7lMz9K/i7+rqZb85tVurLjbEt2Z07BbaulMVe7pTLWV6nwcN"
        "+mVPDLSAZuO8tHscPcvPHcg1hzXGNqQ1ZRekNWTrUpj5x4t/9T3bl1q4Pl+X/TNvVQY3uyr5ewIvEhY6nkcInkC/RfoPPRmV"
        "DfngO+eB2lvNGMNTRZzsoiRGGC/4yn/XObdlQ9ujJnBzc1O/OlH9iqopNRFVC/4Oqi2ufF8ztLpPVVvjmoYVXZ+buhT7O5bJ"
        "49UP5G8CNdZYD8RT4XmK6CLG0HLZfMZqLonzKJoXfy59UkZzBjq1Ont8QVJxasmwPrjCiXnj8kxZBZkjM8cm9Yv/GPmBczB0"
        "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"
        "VepSZV/VclVrVd1UuVfFOyS/WpnGpvRIqOjKtWxlOCyorvDswKzCIfkw72z24KyJWbsyPZnHsxpmb8vx5M7Kn+qxkYzrs2Dt"
        "8GrJUCLaFPQQ9GAv8y0tV2yVnHPiLse/SPypSIeiXVO6F7tUbGqxyyl3i4rJdxLnxdd3nbR1FX9jf8P19OnyzlDZQLI3s2BD"
        "/uXcgbltcyflBvIqFVhINDwR0MKdFE2bjlcy1fgqlt9tyxwLXG/ixrq7xfeL97qPuwfEtXK5nE3s56wJlgx+IreKWQbG4t7G"
        "Ae2M6pPPSaWl/uH5IXuoasAZcPl7e8t7hxY6C6oUtMljssvmNsl8865j1oK3rTP25jTJ3JM31rvd65JHGlvhXmsX16KkfsV/"
        "L7mi/JFKvascrz63urU6rta4ckb5c2XiS7Ap7sTOjiPCV/Co9qFkD2YVli54k5uccyzbmh3Oap6zKIfLO5u/vWBvYZa3sl8N"
        "fEKwXX3pqHxAnab/htrAY+xi4Y417GDdnyf2S96TwhY/l7azRIn0+SWeFnemZiT/m1Do2m2dz32OZynnQlV8G/P35KRk1Xqf"
        "n1HpfYvMcdnD8u54Nvgzw2+VGqgV059fbelpv+QY6ioXFxdXNI53dXV+5Lhgy7b2towRC4Ub/DF+HH+dK85r3FfcAS6fvcy0"
        "ZWrBzvhD9LWeqpZX6kvfh5PDaSFMECIMd480kpYpS4l3W4sHgnHgN6YR7ACegt3qc+lQ+Glh/Txb9uVXdV9sejH78c1nw15c"
        "eTE9o21OZd/vWkdQztGtSLvUieWDVb6qFqzVrnarmj1qtq9at9ydkvuK7Yg/a18j/INvqe2UnJAaOBWcGegZOB06GXoSmhkZ"
        "Fjka4sN3go98kveTwnr5rfJycuvlrspr7unlLR/cKH9pXGf/tf3l/j65YdqIUrfKtqqAK2SUP192a6n0tIfJa+LDthXcVbRT"
        "Ph380csXHMr9Nmdy9pXsZzkf5x0reFY42H8/+DZ8W85QD+s18USwGn7H+rlOQqplo/UFyR9Hu36MS41/Hd8koWnCz/GP3UKc"
        "7rDZV4nnuVcwDX2k2ZUekUCoRei74J3gu9BpkvVnyO+UNK2qccGYid7hg/gp9oLvgB0aMJ1ZzfbmHvKZwidiXYvDsk8sJg7g"
        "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"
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
        App().mainloop()
    except SystemExit:
        raise
    except BaseException:
        _fatal_report(traceback.format_exc())
        raise
