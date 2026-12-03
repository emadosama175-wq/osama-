# -*- coding: utf-8 -*-
"""
برنامج طباعة جماعية: يوزع مجموعة ملفات على عدد من الطابعات ويطبعها بالتوازي.
التشغيل:  python batch_printer.py   (Windows + Python 3.8+)
اختياري: ضع SumatraPDF.exe بجانب البرنامج لطباعة PDF صامتة وأسرع.
"""
import os
import queue
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
import sys
HERE = os.path.dirname(sys.executable if getattr(sys, "frozen", False)
                       else os.path.abspath(__file__))
SUMATRA = os.path.join(HERE, "SumatraPDF.exe")
EXTS = {".pdf", ".doc", ".docx", ".xls", ".xlsx", ".txt", ".jpg", ".jpeg", ".png"}


def get_printers():
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-Printer | Select-Object -ExpandProperty Name"],
            capture_output=True, text=True, creationflags=NO_WINDOW, timeout=20)
        return [p.strip() for p in out.stdout.splitlines() if p.strip()]
    except Exception:
        return []


def distribute(files, printers, mode):
    """mode = 'rr' (واحد لكل طابعة بالتناوب) أو 'chunk' (أجزاء متساوية متتالية)"""
    plan = {p: [] for p in printers}
    n = len(printers)
    if mode == "rr":
        for i, f in enumerate(files):
            plan[printers[i % n]].append(f)
    else:
        size, extra, start = divmod(len(files), n)[0], len(files) % n, 0
        for i, p in enumerate(printers):
            end = start + size + (1 if i < extra else 0)
            plan[p] = files[start:end]
            start = end
    return plan


def print_one(path, printer, copies):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf" and os.path.exists(SUMATRA):
        subprocess.run([SUMATRA, "-print-to", printer, "-silent",
                        "-print-settings", f"{copies}x", path],
                       creationflags=NO_WINDOW, timeout=300)
        return
    for _ in range(copies):
        ps = ("Start-Process -FilePath '{}' -Verb PrintTo "
              "-ArgumentList '\"{}\"' -WindowStyle Hidden -Wait"
              ).format(path.replace("'", "''"), printer.replace("'", "''"))
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       creationflags=NO_WINDOW, timeout=300)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("الطباعة الجماعية الموزعة")
        self.geometry("860x600")
        self.files = []
        self.q = queue.Queue()
        self.mode = tk.StringVar(value="rr")
        self.copies = tk.IntVar(value=1)
        self._build()
        self.after(150, self._drain)

    def _build(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill="both", expand=True)

        left = ttk.LabelFrame(top, text="الملفات", padding=6)
        left.pack(side="left", fill="both", expand=True)
        self.lb_files = tk.Listbox(left, selectmode="extended")
        self.lb_files.pack(fill="both", expand=True)
        bf = ttk.Frame(left)
        bf.pack(fill="x", pady=4)
        ttk.Button(bf, text="إضافة ملفات", command=self.add_files).pack(side="left", padx=2)
        ttk.Button(bf, text="إضافة مجلد", command=self.add_folder).pack(side="left", padx=2)
        ttk.Button(bf, text="حذف المحدد", command=self.remove_sel).pack(side="left", padx=2)
        ttk.Button(bf, text="مسح الكل", command=self.clear).pack(side="left", padx=2)
        self.lbl_count = ttk.Label(left, text="0 ملف")
        self.lbl_count.pack(anchor="w")

        right = ttk.LabelFrame(top, text="الطابعات والإعدادات", padding=6)
        right.pack(side="right", fill="both", padx=(8, 0))
        self.lb_pr = tk.Listbox(right, selectmode="multiple", exportselection=False, width=38, height=10)
        self.lb_pr.pack(fill="x")
        ttk.Button(right, text="تحديث قائمة الطابعات", command=self.load_printers).pack(fill="x", pady=4)

        ttk.Label(right, text="طريقة التوزيع:").pack(anchor="w")
        ttk.Radiobutton(right, text="بالتناوب (ملف لكل طابعة)", variable=self.mode, value="rr").pack(anchor="w")
        ttk.Radiobutton(right, text="أجزاء متساوية متتالية", variable=self.mode, value="chunk").pack(anchor="w")

        cf = ttk.Frame(right)
        cf.pack(anchor="w", pady=6)
        ttk.Label(cf, text="عدد النسخ:").pack(side="left")
        ttk.Spinbox(cf, from_=1, to=99, textvariable=self.copies, width=5).pack(side="left", padx=4)

        ttk.Button(right, text="معاينة التوزيع", command=self.preview).pack(fill="x", pady=2)
        ttk.Button(right, text="ابدأ الطباعة", command=self.start).pack(fill="x", pady=2)

        self.log = tk.Listbox(self, height=9)
        self.log.pack(fill="x", padx=8, pady=(0, 8))
        self.load_printers()

    # ---- files
    def _refresh(self):
        self.lb_files.delete(0, "end")
        for f in self.files:
            self.lb_files.insert("end", os.path.basename(f))
        self.lbl_count.config(text=f"{len(self.files)} ملف")

    def add_files(self):
        for f in filedialog.askopenfilenames():
            if f not in self.files:
                self.files.append(f)
        self._refresh()

    def add_folder(self):
        d = filedialog.askdirectory()
        if not d:
            return
        for name in sorted(os.listdir(d)):
            p = os.path.join(d, name)
            if os.path.isfile(p) and os.path.splitext(name)[1].lower() in EXTS and p not in self.files:
                self.files.append(p)
        self._refresh()

    def remove_sel(self):
        for i in reversed(self.lb_files.curselection()):
            del self.files[i]
        self._refresh()

    def clear(self):
        self.files = []
        self._refresh()

    # ---- printers
    def load_printers(self):
        self.lb_pr.delete(0, "end")
        for p in get_printers():
            self.lb_pr.insert("end", p)

    def _selected(self):
        pr = [self.lb_pr.get(i) for i in self.lb_pr.curselection()]
        if not self.files:
            messagebox.showwarning("تنبيه", "أضف ملفات أولاً")
            return None
        if not pr:
            messagebox.showwarning("تنبيه", "اختر طابعة واحدة على الأقل")
            return None
        return distribute(self.files, pr, self.mode.get())

    def preview(self):
        plan = self._selected()
        if plan is None:
            return
        self.log.delete(0, "end")
        for p, fs in plan.items():
            self.log.insert("end", f"{p}: {len(fs)} ملف")

    # ---- printing
    def start(self):
        plan = self._selected()
        if plan is None:
            return
        copies = max(1, int(self.copies.get()))
        self.log.delete(0, "end")
        for printer, fs in plan.items():
            if fs:
                threading.Thread(target=self._worker, args=(printer, fs, copies), daemon=True).start()

    def _worker(self, printer, files, copies):
        for f in files:
            try:
                print_one(f, printer, copies)
                self.q.put(f"✔ {os.path.basename(f)} → {printer}")
            except Exception as e:
                self.q.put(f"✘ {os.path.basename(f)} → {printer}: {e}")
        self.q.put(f"== انتهت طابعة {printer} ==")

    def _drain(self):
        while not self.q.empty():
            self.log.insert("end", self.q.get())
            self.log.yview_moveto(1)
        self.after(150, self._drain)


if __name__ == "__main__":
    App().mainloop()
