# -*- coding: utf-8 -*-
"""
Batch Print - نافذة طباعة PDF كاملة (مثل Foxit/Acrobat) + توزيع الملفات على عدة طابعات.
المتطلبات (للتشغيل من الكود): pip install pymupdf pywin32 pillow
"""
import collections
import concurrent.futures as _futures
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
VERSION = "195"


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
        img = img.convert("RGB")       # الطباعة أبيض وأسود بترجّع صورة mode 1 ومش بتقبل ألوان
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
    return sharp, paper, gamma, spec, str(p.get("mode") or "color")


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
    """أسود وأبيض للورق والصور تفضل رمادي.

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
    if S["bw"] or S["gray"]:     # أبيض وأسود خالص: الكلام والصور
        img = bw_page(img)
        img = img.convert("L").convert("1")      # الصور كمان بتبقى أبيض وأسود بتدريج نقطي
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
    """الطباعة الذكية: كل ملف بيتطبع بإعداداته بالظبط، والترتيب العربي/الإنجليزي بيتحدد من الملف نفسه."""
    if not S.get("smart"):
        return S
    out = dict(S)
    out["range"] = "all"
    out["reverse"] = False
    out["scale_mode"] = "fit"
    out["autorotate"] = True
    out["autocenter"] = True
    out["duplex"] = True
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
        out["handling"] = "booklet"
        out["bind"] = "right" if _bl == "ar" else "left"
        out["flip"] = "short"
        out["orient"] = "landscape"
    elif _kind == "slides":                 # نفس قاعدة التصنيف اللي في النافذة (+ اختياره اليدوي)
        cfg = S.get("smart_slides") or {}
        try:
            n = int(cfg.get("n") or 4)
        except Exception:
            n = 4
        lang = cached_lang(doc) or cfg.get("lang") or "ar"
        out["handling"] = "multi"
        out["multi_n"] = n
        out["multi_border"] = True
        # الفاصل زي ما هو في اللوحة (يقدر يغيّره)، والافتراضي ٥ مللي (نص سنتيمتر) لو الإعداد مش موجود
        try:
            _g = S.get("multi_gap_mm")
            out["multi_gap_mm"] = 5.0 if _g in (None, "") else max(0.0, float(_g))
        except (TypeError, ValueError):
            out["multi_gap_mm"] = 5.0
        if n == 2:
            out["multi_order"] = "h"
            out["flip"] = "long"
            out["orient"] = "portrait"
        else:
            out["multi_order"] = "hr" if lang == "ar" else "h"
            out["flip"] = "short"
            out["orient"] = "landscape"
    else:
        out["handling"] = "scale"
        out["orient"] = "portrait"
        out["flip"] = "long"
    return out


def print_job(printer, path, S, dm_store, cur_page, pages=None, wait=False, stop=None, check=False,
              progress=None, orig_path=None, emit=None):
    if check:
        check_printer_ready(printer)
    _slow_emit = emit if emit is not None else (lambda _s: None)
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
PRINTER_STATUS_PAPER_OUT = 0x00000010
JOB_STATUS_PAPEROUT = 0x00000040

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

# الاسم اللي بيظهر لو المكنة من غير اسم
PA_UNKNOWN = "Printer"


# --------------------------------------------------------------------
#  هل المكنة محتاجة ورق؟ (من ويندوز نفسه، مش من البرنامج)
# --------------------------------------------------------------------
def paper_out_now(printer):
    """True محتاجة ورق / False شغالة / None مش عارفين."""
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
    if st & PRINTER_STATUS_PAPER_OUT:
        return True
    for j in jobs:
        try:
            if int(j.get("Status", 0) or 0) & JOB_STATUS_PAPEROUT:
                return True
        except Exception:
            pass
    return False


def wmi_paper_out(printer):
    """للمكن اللي الـ spooler ساكت عنها (غالبًا شبكة): نسأل ويندوز برضه.
    True / False / None."""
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
                return int(r.DetectedErrorState) == 4      # 4 = No Paper
            except Exception:
                return None
    except Exception:
        return None
    return None


def paper_state_map(printers, wmi_due=()):
    """{اسم المكنة: True/False/None} — الـ spooler هو الطريق السريع،
    وWMI بيسند المكن اللي الـ spooler ساكت عنها."""
    out = {}
    for name in printers:
        st = paper_out_now(name)
        if st is False and name in wmi_due:
            w = wmi_paper_out(name)
            if w is True:
                st = True
        out[name] = st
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


def draw_card(cv, w, h, name, fonts, tray=0.85, countdown=None, hint=True):
    """نافذة التنبيه كاملة. cv = كانفس (Tk أو PIL)، w/h = مقاس النافذة بالبكسل."""
    s = w / float(PA_W)

    def S(v):
        return v * s

    # الإطار
    cv.rrect(0, 0, w - 1, h - 1, S(16), WHITE, SHELL_EDGE, max(1.0, S(1.5)))
    # شريط العنوان
    cv.rrect(S(1), S(1), w - S(1), S(52), S(15), TITLE_BG)
    cv.poly([(S(1), S(34)), (w - S(1), S(34)), (w - S(1), S(52)), (S(1), S(52))], TITLE_BG)
    cv.line(S(1), S(52), w - S(1), S(52), TITLE_EDGE, max(1.0, S(1)))
    cv.rrect(S(1), S(1), w - S(1), S(6), S(3), AMBER)

    cy = S(28)
    # أيقونة صغيرة على اليمين
    ix0, iy0, ix1, iy1 = w - S(52), S(15), w - S(26), S(41)
    cv.rrect(ix0, iy0, ix1, iy1, S(6), PILL_BG, PILL_EDGE, max(1.0, S(1)))
    cx, cyy = (ix0 + ix1) / 2.0, (iy0 + iy1) / 2.0
    cv.rrect(cx - S(7), cyy - S(2), cx + S(7), cyy + S(6), S(2), "#BE8228")
    cv.poly([(cx - S(5), cyy - S(7)), (cx + S(5), cyy - S(7)),
             (cx + S(5), cyy - S(1)), (cx - S(5), cyy - S(1))], "#BE8228")

    cv.text(w - S(62), cy, "Batch Printer", S(17), "bold", "#4A5360", "e")
    tw = cv.textwidth("Batch Printer", S(17), "bold")
    pw = cv.textwidth("تنبيه", S(14), "bold")
    px1 = w - S(62) - tw - S(14)
    cv.rrect(px1 - pw - S(20), cy - S(12), px1, cy + S(12), S(11), PILL_BG, PILL_EDGE, max(1.0, S(1)))
    cv.text(px1 - S(10), cy + S(1), "تنبيه", S(14), "bold", PILL_INK, "e", rtl=True)

    # ظل خفيف تحت المكنة
    draw_printer_art(cv, w / 2.0 - S(140), S(46), S(280), tray=tray)

    # العنوان
    cv.text(w / 2.0, S(388), "محتاجة ورق", S(62), "bold", INK, "s", rtl=True)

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
        cv.text(w / 2.0, S(492), "حطّ ورق في الدرج وكمّل الطباعة", S(20), "normal", MUTED, "center", rtl=True)

    if countdown is not None:
        rem = max(0.0, min(1.0, countdown))
        x0, x1 = S(40), w - S(40)
        yb, bh = h - S(16), S(6)
        cv.rrect(x0, yb, x1, yb + bh, bh / 2.0, "#EDF0F4")
        if rem > 0:
            cv.rrect(x0, yb, x0 + (x1 - x0) * rem, yb + bh, bh / 2.0, AMBER)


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
    """القرار كله في مكان واحد: مين يظهر، ومين يتقفل، ومين يرجع يظهر تاني.
    states = {اسم المكنة: True/False/None}"""
    states = states or {}
    for n, v in states.items():
        if v is not True:              # الورق رجع (أو الحالة بقت مش معروفة): التنبيه مسموح يرجع لو خلص تاني
            alerts.dismissed.discard(n)
    alerts.sync([n for n, v in states.items() if v is True])


class PaperAlerts(object):
    """بيفتح نافذة لكل مكنة محتاجة ورق، ويقفلها لوحدها."""

    def __init__(self, app):
        self.app = app
        self.wins = {}          # اسم المكنة -> {"win", "cv", "size"}
        self._after = None
        self.family = None
        self.dismissed = set()  # مكن اتقفل تنبيهه بالعدّاد: مايرجعش يظهر غير لما الورق يرجع يخلص تاني

    # ---------- ويندوز
    def _screen(self):
        try:
            return self.app.winfo_screenwidth(), self.app.winfo_screenheight()
        except Exception:
            return 1920, 1080

    def _make(self, name, size):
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
        self.wins[name] = {"win": w, "cv": cv, "size": size}
        self._paint(name, size)
        return w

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
            draw_card(TkCanvas(cv, self.family), w, h, name, None)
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

    # ---------- الواجهة اللي البرنامج بينادي عليها
    def sync(self, names):
        names = [n for n in dict.fromkeys(names) if n and n not in self.dismissed]
        keep = set(names)
        for n in list(self.wins):
            if n not in keep:
                self._kill(n)
        if not names:
            return
        size, rows, per_row = layout_windows(len(names), *self._screen())
        for n in names:
            d = self.wins.get(n)
            if d is None:
                self._make(n, size)
            elif d.get("size") != size:      # المقاس اتغير بس: نعيد الرسم
                d["size"] = size
                self._paint(n, size)
        self._place(names, size, rows, per_row)

    def touch(self):
        """أول حركة ماوس أو كليك: نبدأ العدّ التنازلي (١٠ ثواني) وبعدها النوافذ تقفل."""
        if not self.wins or self._after is not None:
            return
        try:
            self._after = self.app.after(int(PAPER_ALERT_SECS * 1000), self.close_all)
        except Exception:
            self._after = None

    def close_all(self):
        self._after = None
        self.dismissed |= set(self.wins)     # اتقفل بالعدّاد: مش يرجع يظهر لوحده
        for n in list(self.wins):
            self._kill(n)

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
    return None


class PaperMonitor(threading.Thread):
    """بيسأل ويندوز كل شوية: مين محتاج ورق؟ وبيراقب الماوس."""

    def __init__(self, app):
        threading.Thread.__init__(self, daemon=True)
        self.app = app
        self.stop_ev = threading.Event()
        self._wmi_at = {}
        self._next = {}          # مكنة بطيئة (شبكة مقفولة): منسألهاش كل ٥ ثواني

    def stop(self):
        self.stop_ev.set()

    def run(self):
        try:
            if HAS_COM:
                pythoncom.CoInitialize()
        except Exception:
            pass
        last = None
        tick = 0
        every = max(1, int(round(PAPER_ALERT_POLL / PAPER_ALERT_TICK)))
        while not self.stop_ev.is_set():
            pt = cursor_pos()
            if pt is not None:
                if last is not None and pt != last:
                    try:
                        self.app.q.put(("paper_touch",))
                    except Exception:
                        pass
                last = pt
            if tick % every == 0:
                try:
                    now = time.time()
                    names = [n for n in (getattr(self.app, "all_printers", None) or []) if n
                             and now >= self._next.get(n, 0.0)]
                    wmi_due = set()
                    for n in names:
                        if now - self._wmi_at.get(n, 0.0) >= PAPER_ALERT_WMI_EVERY:
                            wmi_due.add(n)
                            self._wmi_at[n] = now
                    states = {}
                    for n in names:
                        t0 = time.time()
                        try:
                            states[n] = paper_state_map([n], wmi_due if n in wmi_due else ())[n]
                        except Exception:
                            states[n] = None
                        if time.time() - t0 > 3.0:      # مكنة بترد ببطء: منزنقش الطابور عليها
                            self._next[n] = time.time() + 60.0
                    if states:
                        self.app.q.put(("paper", states))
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
            self.bind("<Button-1>", lambda e: self._click(self._gname), add="+")
        if self._menu is not None:
            self.bind("<Button-3>", lambda e: self._menu(self._gname, e), add="+")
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
        if self._hover:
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
            self.title("Batch Printer v" + app_version())   # النسخة الحقيقية اللي هو شغالها
            self._set_app_icon()
            self.cfg = load_settings()
            # تنبيه الورق: خيار محفوظ في الإعدادات، وبيبدأ شغله مع فتح البرنامج
            self.paper_alert = tk.BooleanVar(value=bool(self.cfg.get("paper_alert", True)))
            self._paper_wins = PaperAlerts(self)
            self._paper_mon = None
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
            self._sync_transfer_flag()
            try:
                self.v["transfer_jobs"].trace_add("write", lambda *a: self._sync_transfer_flag())
            except Exception:
                pass
            self._migrate_gap5()               # صفر قديم في الإعدادات المحفوظة -> ٥ مللي (مرة واحدة)
            try:                       # البوكلت إعداد شغل مش إعداد دائم: منبدأش على Booklet بقايمة فاضية
                if self.v["handling"].get() == "booklet":
                    self.v["handling"].set("scale")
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
            ttk.Label(f, text="Your options are saved automatically in:").grid(
                row=4, column=0, columnspan=2, sticky="w", pady=(14, 0))
            ttk.Label(f, text=settings_path(), wraplength=420).grid(row=5, column=0, columnspan=2, sticky="w")
            bf = ttk.Frame(f)
            bf.grid(row=6, column=0, columnspan=2, sticky="e", pady=(14, 0))
            ttk.Button(bf, text="Open folder", command=self._open_settings_folder).pack(side="left", padx=4)
            ttk.Button(bf, text="المقاسات المتعلّمة", command=self.open_learned).pack(side="left", padx=4)
            ttk.Button(bf, text="رجّع ترتيب الزراير", command=self.reset_ui_order).pack(side="left", padx=4)
            ttk.Button(bf, text="Reset all settings", command=self.reset_settings).pack(side="left", padx=4)
            ttk.Button(bf, text="Close", command=close).pack(side="left", padx=4)
            ttk.Label(f, text="Tip: right-click any button, checkbox or title to rename it.\n"
                              "Right-click a printer to rename it (the real name stays in the tooltip).",
                      wraplength=420).grid(row=7, column=0, columnspan=2, sticky="w", pady=(12, 0))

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
            lb = tk.Listbox(f, height=12, width=48, activestyle="dotbox",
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
                sel = lb.curselection()
                ks = keys()
                if not sel or not ks:
                    return
                k = ks[sel[0]]
                self.kind_learn.pop(k, None)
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
            for k, val in self.defaults.items():
                if k == "printer":
                    continue
                try:
                    self.v[k].set(val)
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
                    "paper_alert": bool(self.paper_alert.get()),
                    "tray_cfg": dict(self.cfg.get("tray_cfg") or {})}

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
            try:      # زرار الدرج ما يفضلش شغال من غير درجات محفوظة
                if self.v["tray_split"].get() and not tray_cfg_ok(self.cfg.get("tray_cfg") or {}):
                    self.v["tray_split"].set(False)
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
                if zero:
                    self.v["multi_gap"].set("5")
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
                else:
                    if self._paper_mon is not None:
                        self._paper_mon.stop()
                        self._paper_mon = None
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
                self.v["enhance"].set(bool(f and f in self.enh_files))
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
            return dict(
                copies=copies, collate=g("collate"), gray=g("gray"), bw=False, number=g("number"), enhance=g("enhance"),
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
                kind_map=dict(self.kind_override),
                kind_lang=dict(getattr(self, "_booklet_lang", {}) or {}),
                booklet_lang=str(getattr(self, "_booklet_last", "ar") or "ar"),
                smart_slides=self._slide_cfg, failover=False,
                price_stamp=bool(self.price_stamp.get()), price_map=dict(self.price_map),
                tray_on=bool(g("tray_split")), tray_cfg=dict(self.cfg.get("tray_cfg") or {}),
                sheet_price=self.sheet_price.get(), price_mode=dict(self.price_mode),
                booklet_price=self.booklet_price.get())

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
            cb_bw = ttk.Checkbutton(top, text="Print as black & white", variable=v["gray"])
            cb_bw.grid(row=0, column=4, padx=10)
            self._tip(cb_bw, "Everything prints pure black and white (1-bit): text and pictures. "
                             "Faster, less ink.")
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
            e.bind("<KeyRelease>", lambda ev: v["range"].set("pages"))
            ttk.Checkbutton(rg, text="Reverse pages", variable=v["reverse"]).grid(row=2, column=0, sticky="w")
            ttk.Label(rg, text="Sample: 1,5-9,12").grid(row=2, column=1, sticky="w")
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
            lbf.grid(row=1, column=0, columnspan=4, sticky="nsew", padx=4, pady=4)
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
                self.lb_files = tk.Listbox(lbf, height=3, exportselection=False)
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
            for i, (t, c) in enumerate((("Add Files", self.add_files), ("Add Folder", self.add_folder),
                                        ("Remove", self.remove_sel), ("Clear", self.clear))):
                ttk.Button(fl, text=t, command=c, width=10).grid(row=2, column=i, padx=2, pady=(0, 4))
            self.lb_total = ttk.Label(fl, text="Total: 0 pages in 0 files")
            self.lb_total.grid(row=3, column=0, columnspan=4, sticky="w", padx=6, pady=(0, 4))

            v["autorotate"].set(True)      # شغالين دايمًا ومخفيين
            v["autocenter"].set(True)

            self.pw_v.add(main, stretch="always", minsize=240)

            # ---- الطابعات (مربعات جنب بعض) + خيارات التوزيع
            pr = ttk.LabelFrame(self.pw_v, text="Printers    (click = select  ·  double-click = properties  ·  "
                                           "right-click = menu / Delete  ·  hover + Delete key = remove)")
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
                        self.v["duplex"].set(True)
                    self.v["flip"].set("short")
                    self.rb_flip_long.state(["disabled"])
                    self.rb_flip_short.state(["disabled"])
                elif self.v["handling"].get() == "scale":
                    # تكست: البرنامج قاراها تكست، فالقَلب على الحرف الطويل — مقفولة مش بمزاجه
                    self.v["flip"].set("long")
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
                self.toggle_tile(n)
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
            """إعدادات النوع تظهر على اللوحة على طول (من غير أي نافذة)."""
            try:
                v = self.v
                if new == "doc":
                    v["handling"].set("scale")
                    v["scale_mode"].set("fit")
                    v["orient"].set("Portrait")
                    v["flip"].set("long")
                elif new == "booklet":
                    v["handling"].set("booklet")
                    v["booklet_sub"].set("Both sides")
                    v["bind"].set("Right" if blang == "ar" else "Left")
                    v["orient"].set("Landscape")
                else:
                    cfg = self._slide_cfg or {}
                    n = str(cfg.get("n", "4") or "4")
                    ar = str(cfg.get("lang", "ar")) == "ar"
                    v["handling"].set("multi")
                    v["multi_n"].set(n)
                    v["multi_order"].set("Horizontal Reversed" if ar else "Horizontal")
                    v["multi_border"].set(True)
                    v["multi_gap"].set("5")
                    v["flip"].set("long" if n == "2" else "short")
                    v["orient"].set("Portrait" if n == "2" else "Landscape")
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
            """يظبط لوحة الإعدادات على الحالة المختارة (للعرض)، والطباعة بتقرر لكل ملف لوحده."""
            v = self.v
            cfg = cfg or {}
            n = str(cfg.get("n", "4"))
            v["handling"].set("multi")
            v["multi_n"].set(n)
            if n == "2":
                v["multi_order"].set("Horizontal")
                v["flip"].set("long")
                v["orient"].set("Portrait")
            else:
                v["multi_order"].set("Horizontal Reversed" if cfg.get("lang", "ar") == "ar" else "Horizontal")
                v["flip"].set("short")
                v["orient"].set("Landscape")
            v["multi_border"].set(True)
            v["multi_gap"].set("5")
            v["scale_mode"].set("fit")
            v["duplex"].set(True)
            v["autorotate"].set(True)
            v["autocenter"].set(True)
            v["paper_by_pdf"].set(False)
            v["range"].set("all")
            v["subset"].set("All pages in range")
            v["reverse"].set(False)
            v["smart"].set(True)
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
                    self.v["split"].set("files")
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
            v_mode = tk.StringVar(value=str(cfg.get("mode", "color")))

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
            for txt, val in (("ألوان", "color"), ("رمادي", "gray"), ("أبيض وأسود", "bw")):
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
                    self.v["split"].set("files")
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
                for i, nm in enumerate(names):
                    card = GroupCard(grid, nm, "%d files" % len(self.file_groups[nm]), P,
                                     w=gw, h=ch, on_click=self.apply_file_group,
                                     on_menu=self._file_group_menu)
                    card.grid(row=i // cols, column=i % cols, padx=(0, 6), pady=4, sticky="w")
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
            for i, nm in enumerate(names):
                card = GroupCard(cv, nm, "%d files" % len(self.file_groups[nm]), P,
                                 w=gw, h=52, on_click=self.apply_file_group,
                                 on_menu=self._file_group_menu)
                cv.create_window(px + 24 + (i % cols) * (gw + 10), py + 46 + (i // cols) * 64,
                                 window=card, anchor="nw")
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

        def apply_file_group(self, name):
            """يفضي اللسته ويحط ملفات الجروب بس."""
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
