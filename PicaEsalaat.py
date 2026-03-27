#!/usr/bin/env python3
"""
search_receipts.py

تطبيق مستقل لعرض بيانات من ملفات Excel والبحث الفوري وعرض صورة الإيصال المرتبطة.
يتضمن دعمًا أفضل عند تحويل البرنامج إلى exe (PyInstaller) واكتشاف ملفات الإكسل
ومجلد receipts بجانب الـ exe أو داخل مجلد العمل، مع واجهة محسّنة وأزرار أكبر.

تم توسيع التطبيق لإضافة:
 - زر استيراد ملف Excel وحفظ السجلات في قاعدة بيانات SQLite
 - زر مسح كل محتويات الجداول (قاعدة البيانات)
 - حقل وزر قفز بحسب رقم إيصال لتحديد السطر في الجدول دون إخفاء النتائج
 - تحسينات واجهة مستخدم دون حذف أي عنصر
المتط��بات:
    pip install pandas pillow openpyxl
"""
import os
import re
import sys
import threading
import traceback
import glob
import json
import sqlite3
import datetime
import tkinter as tk
from tkinter import messagebox, StringVar, LEFT, RIGHT, BOTH, X, Y, W, BOTTOM, TOP, CENTER
from tkinter import ttk, filedialog
import tkinter.font as tkfont
from PIL import Image, ImageTk
import pandas as pd

# ---------- تكوين المسارات - دعم التشغيل كـ exe ----------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.abspath(os.path.dirname(__file__))

MEIPASS_DIR = getattr(sys, "_MEIPASS", None)

SCRIPT_DIR = BASE_DIR
RECEIPTS_DIR = os.path.join(SCRIPT_DIR, "receipts")

# SQLite DB path (موجود بجانب exe/السكربت)
DB_PATH = os.path.join(BASE_DIR, "records.db")

RECEIPT_COL_KEYWORDS = [
    "receipt", "receipt_no", "receipt number", "receipt_number",
    "رقم", "إيصال", "ايصال", "رقم الإيصال", "رقم الايصال", "إيصال رقم"
]

# Theme / Colors (modern, bright accents on dark)
class AppColors:
    BG = "#0e1113"
    FRAME_BG = "#121416"
    PANEL_BG = "#0d1012"
    FG = "#e7eef8"
    MUTED = "#9aa6b2"
    ACCENT = "#39c0ff"
    ACCENT_DARK = "#0aa0e6"
    ACCENT2 = "#46e07a"
    DANGER = "#ff6b6b"
    BTN_FG = "#0f1113"
    RECEIPT_HIGHLIGHT = "#ffb74d"
    SELECT_BG = "#1f6feb"
    ROW_ALT = "#0b0d0f"

# الحقول المطلوبة والمرادفات الممكنة
DESIRED_LABELS = [
    "الاسم",
    "الكنية",
    "اسم الأب",
    "اسم الأم",
    "رقم الإيصال",
    "اسم الوكيل",
    "المجموع",
]

DESIRED_FIELD_CANDIDATES = {
    "الاسم": ["الاسم", "الاسم الكامل", "name", "full_name", "first_name", "الاسم الاول", "الاسم_الاول"],
    "الكنية": ["الكنية", "اللقب", "lastname", "surname", "family_name", "الكنية/العائلة"],
    "اسم الأب": ["اسم الأب", "اب", "father", "father_name"],
    "اسم الأم": ["اسم الأم", "ام", "mother", "mother_name"],
    "اسم الوكيل": ["اسم الوكيل", "الوكيل", "agent", "agent_name"],
    "المجموع": ["المجموع", "المبلغ", "total", "sum", "amount"]
}

# ---------- مساعدة في إيجاد ملفات الإكسل عند التشغيل كـ exe ----------
def find_excel_files_in_search_paths():
    """
    (بقيت للتماشي مع النسخة السابقة) يبحث عن ملفات .xlsx في عدة مسارات ذات صلة بالبرنامج.
    قد يبقى مفيدًا للبحث اليدوي أو للتحقق، لكن الآن الاستيراد يتم عبر زر.
    """
    candidates_dirs = []
    if MEIPASS_DIR:
        candidates_dirs.append(MEIPASS_DIR)
    if SCRIPT_DIR:
        candidates_dirs.append(SCRIPT_DIR)
    candidates_dirs.append(os.getcwd())

    found = []
    seen = set()
    for d in candidates_dirs:
        try:
            if not d or not os.path.isdir(d):
                continue
            for p in glob.glob(os.path.join(d, "*.xlsx")):
                bn = os.path.basename(p)
                if bn.startswith("~$"):
                    continue
                ap = os.path.abspath(p)
                if ap not in seen:
                    seen.add(ap)
                    found.append(ap)
        except Exception:
            continue
    return found

# ---------- مساعدة في التعامل مع القيم ----------
def normalize_str(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.endswith(".0") and s.replace(".0", "").isdigit():
        s = s[:-2]
    return s

def detect_receipt_number_from_row(row, columns):
    """
    يحاول استخراج رقم الإيصال من صف باستخدام أسماء الأعمدة المحتملة،
    ثم كاحتياط يأخذ أول خانة تحتوي رقمًا وتبدو معقولة.
    """
    for col in columns:
        low = col.lower()
        for kw in RECEIPT_COL_KEYWORDS:
            if kw in low:
                val = normalize_str(row.get(col, ""))
                if val:
                    return val
    for col in columns:
        val = normalize_str(row.get(col, ""))
        if val and any(ch.isdigit() for ch in val) and len(val) <= 60:
            return val
    return ""

def _regex_match_in_filename(num, fname_lower):
    pattern = re.compile(r'(?<!\d){}(?!\d)'.format(re.escape(num)))
    return bool(pattern.search(fname_lower))

def find_receipt_file(receipt_number):
    """
    يبحث في مجلدات البحث عن ملف ا��إيصال المطابق لرقم الإيصال بالمطابقة الدقيقة أولاً.
    يدعم البحث في مجلد receipts بجانب exe، ومجلد العمل الحالي، ومجلد sys._MEIPASS (إن وُجد).
    يعيد المسار الكامل لأول تطابق أو None.
    """
    if not receipt_number:
        return None

    search_dirs = []
    if MEIPASS_DIR:
        search_dirs.append(MEIPASS_DIR)
    search_dirs.append(RECEIPTS_DIR)
    search_dirs.append(os.getcwd())

    fname_lowers = []
    for d in search_dirs:
        try:
            if not os.path.isdir(d):
                continue
            for fname in os.listdir(d):
                fname_lowers.append((os.path.join(d, fname), fname.lower()))
        except Exception:
            continue

    candidates = []
    rn = str(receipt_number).strip()
    nums = re.findall(r'\d+', rn)
    if nums:
        for n in nums:
            candidates.append(n)
            n_nozeros = n.lstrip('0')
            if n_nozeros and n_nozeros != n:
                candidates.append(n_nozeros)
        if rn.endswith('.0'):
            alt = rn[:-2]
            nums2 = re.findall(r'\d+', alt)
            for n in nums2:
                candidates.append(n)
                n_nozeros = n.lstrip('0')
                if n_nozeros and n_nozeros != n:
                    candidates.append(n_nozeros)
    else:
        candidates.append(rn)

    seen = []
    for c in candidates:
        if c not in seen and c != '':
            seen.append(c)
    candidates = seen

    for cand in candidates:
        for fullpath, fname_lower in fname_lowers:
            if _regex_match_in_filename(cand, fname_lower):
                return fullpath

    try:
        if rn.isdigit():
            if len(rn) >= 3:
                for fullpath, fname_lower in fname_lowers:
                    if rn in fname_lower:
                        return fullpath
        else:
            pattern = re.compile(r'(?<![A-Za-z0-9]){}(?![A-Za-z0-9])'.format(re.escape(rn.lower())))
            for fullpath, fname_lower in fname_lowers:
                if pattern.search(fname_lower):
                    return fullpath
    except Exception:
        pass

    return None

# ---------- Database (SQLite) helpers ----------
def init_db():
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        # table records: data_json (row as json), receipt (extracted), filename, created_at
        c.execute("""
            CREATE TABLE IF NOT EXISTS records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                data_json TEXT NOT NULL,
                receipt TEXT,
                filename TEXT,
                created_at TEXT
            )
        """)
        conn.commit()
        conn.close()
    except Exception:
        traceback.print_exc()

def insert_records_to_db(records, filename=None):
    """
    records: list of dicts (raw row dicts)
    filename: optional source filename
    """
    if not records:
        return
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        for rec in records:
            # compute receipt quickly
            cols = list(rec.keys())
            receipt = detect_receipt_number_from_row(rec, cols)
            data_json = json.dumps(rec, ensure_ascii=False)
            created_at = datetime.datetime.utcnow().isoformat() + "Z"
            c.execute("INSERT INTO records (data_json, receipt, filename, created_at) VALUES (?, ?, ?, ?)",
                      (data_json, receipt, filename or "", created_at))
        conn.commit()
        conn.close()
    except Exception:
        traceback.print_exc()

def load_all_records_from_db():
    """
    Returns list of dicts representing rows (loaded from data_json)
    """
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT data_json, receipt, filename FROM records ORDER BY id ASC")
        rows = c.fetchall()
        conn.close()
        result = []
        for data_json, receipt, filename in rows:
            try:
                d = json.loads(data_json)
                if isinstance(d, dict):
                    # ensure all values are strings for consistency
                    row = {k: normalize_str(v) for k, v in d.items()}
                    # if receipt missing, maybe use the stored receipt
                    if not any(k.lower().find("receipt") >= 0 or k.lower().find("إيصال") >= 0 or k.lower().find("رقم") >= 0 for k in row.keys()):
                        # still keep stored receipt as a field named '_receipt' (internal)
                        if receipt:
                            row["_receipt_extracted"] = receipt
                    result.append(row)
            except Exception:
                continue
        return result
    except Exception:
        traceback.print_exc()
        return []

def clear_all_records_db():
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("DELETE FROM records")
        conn.commit()
        conn.close()
    except Exception:
        traceback.print_exc()

# ---------- عارض الإيصال (نافذة منفصلة) ----------
class ReceiptViewer:
    def __init__(self, parent, image_path, colors=AppColors):
        self.parent = parent
        self.image_path = image_path
        self.colors = colors
        self.top = tk.Toplevel(parent)
        self.top.title(f"عرض الإيصال - {os.path.basename(image_path)}")
        self.top.configure(bg=self.colors.PANEL_BG)
        self.top.geometry("1000x700")
        self.top.minsize(480, 320)
        self.fullscreen = False
        self.original_image = None
        self.display_image = None

        btn_frame = tk.Frame(self.top, bg=self.colors.PANEL_BG)
        btn_frame.pack(fill=X, padx=8, pady=8)

        self.btn_toggle_fs = tk.Button(
            btn_frame, text="⛶ ملء الشاشة", command=self.toggle_fullscreen,
            bg=self.colors.ACCENT, fg=self.colors.BTN_FG, bd=0, padx=10, pady=6
        )
        self.btn_toggle_fs.pack(side=LEFT, padx=(0, 8))

        self.btn_close = tk.Button(
            btn_frame, text="✕ إغلاق", command=self.close,
            bg="#555555", fg=self.colors.FG, bd=0, padx=10, pady=6
        )
        self.btn_close.pack(side=LEFT, padx=(0, 8))

        self.img_label = tk.Label(self.top, bg="#000000")
        self.img_label.pack(fill=BOTH, expand=True, padx=8, pady=(0, 8))

        self.top.bind("<Escape>", lambda e: self.exit_fullscreen_if_any())
        self.top.bind("<F11>", lambda e: self.toggle_fullscreen())
        self.top.bind("<Configure>", lambda e: self.redraw_image())

        threading.Thread(target=self._load_image_thread, daemon=True).start()

    def _load_image_thread(self):
        try:
            img = Image.open(self.image_path)
            img = img.convert("RGBA") if img.mode in ("RGBA", "LA") else img.convert("RGB")
            self.original_image = img
            self.top.after(10, self.redraw_image)
        except Exception as e:
            self.top.after(10, lambda: messagebox.showerror("خطأ", f"تعذر فتح الصورة:\n{e}"))

    def redraw_image(self):
        if self.original_image is None:
            return
        w = self.img_label.winfo_width()
        h = self.img_label.winfo_height()
        if w <= 1 or h <= 1:
            w = self.top.winfo_width() - 20
            h = self.top.winfo_height() - 120
        if w <= 0 or h <= 0:
            return
        img = self.original_image.copy()
        img_w, img_h = img.size
        ratio = min(w / img_w, h / img_h, 1.0)
        new_w = max(1, int(img_w * ratio))
        new_h = max(1, int(img_h * ratio))
        try:
            resized = img.resize((new_w, new_h), Image.LANCZOS)
        except Exception:
            resized = img.resize((new_w, new_h))
        self.display_image = ImageTk.PhotoImage(resized)
        self.img_label.configure(image=self.display_image)

    def toggle_fullscreen(self):
        self.fullscreen = not self.fullscreen
        self.top.attributes("-fullscreen", self.fullscreen)
        self.btn_toggle_fs.config(text="خروج ملء الشاشة" if self.fullscreen else "⛶ ملء الشاشة")
        self.redraw_image()

    def exit_fullscreen_if_any(self):
        if self.fullscreen:
            self.toggle_fullscreen()

    def close(self):
        try:
            self.top.destroy()
        except Exception:
            pass

# ---------- التطبيق الرئيسي ----------
class App:
    def __init__(self, root):
        self.root = root
        self.colors = AppColors
        self.root.title("برنامج الإبصالات والوكلاء لفرقة السلطان مراد")
        self.root.configure(bg=self.colors.BG)

        # إعداد الخطوط: حجم افتراضي قابل للتعديل
        self.font_size = 11
        self.base_font = tkfont.nametofont("TkDefaultFont").copy()
        self.base_font.configure(size=self.font_size, family="Segoe UI" if os.name == "nt" else "Helvetica")
        self.heading_font = self.base_font.copy()
        self.heading_font.configure(weight="bold", size=max(self.font_size + 1, 12))

        # حجم الأزرار (متناسب)
        self.button_font = self.base_font.copy()
        self.button_font.configure(weight="bold", size=self.font_size + 1)

        # نافذة افتراضية مرنة
        self.root.geometry("1240x780")
        self.root.minsize(900, 600)

        self.df = None
        self.columns = []
        self.loaded_files = []

        # تأكد من وجود قاعدة البيانات
        init_db()

        # تحميل البيانات من قاعدة البيانات إذا كانت موجودة
        self.load_from_db()

        # بناء الواجهة
        self.build_ui()

        # إعداد حالات البحث
        self._after_id = None
        self.search_results = []
        self.selected_index = None
        self.schedule_search(delay=10)

    # ---- UI helpers ----
    def style_button(self, btn, bg, hover_bg):
        """Apply colored background + hover effect to a tk.Button and set font/padding"""
        try:
            btn.configure(bg=bg, fg=self.colors.BTN_FG, activebackground=hover_bg, bd=0,
                          font=(self.button_font.actual("family"), self.button_font.actual("size"), "bold"),
                          padx=10, pady=6)
            def on_enter(e):
                try:
                    e.widget.configure(bg=hover_bg)
                except Exception:
                    pass
            def on_leave(e):
                try:
                    e.widget.configure(bg=bg)
                except Exception:
                    pass
            btn.bind("<Enter>", on_enter)
            btn.bind("<Leave>", on_leave)
        except Exception:
            pass

    def build_ui(self):
        # Top bar (أكبر وأوضح، مع أزرار الاستيراد والمسح والقفز)
        topbar = tk.Frame(self.root, bg=self.colors.FRAME_BG, height=70)
        topbar.pack(fill=X, side=TOP)
        title = tk.Label(topbar, text="🔎 البحث وعرض الإيصالات", bg=self.colors.FRAME_BG, fg=self.colors.FG,
                         font=(self.heading_font.actual("family"), self.heading_font.actual("size"), "bold"))
        title.pack(side=LEFT, padx=18, pady=12)

        # يمين: قائمة بالملفات المحملة (من قاعدة البيانات)
        files_lbl = tk.Label(topbar, text=f"ملفات: {', '.join(self.loaded_files) if self.loaded_files else '— لا يوجد ملفات'}",
                             bg=self.colors.FRAME_BG, fg=self.colors.MUTED, font=(self.base_font.actual("family"), max(self.font_size - 2, 10)))
        files_lbl.pack(side=RIGHT, padx=14)

        # Toolbar صغير أسفل topbar لاحتواء أزرار الاستيراد والمسح والقفز
        toolbar = tk.Frame(self.root, bg=self.colors.BG)
        toolbar.pack(fill=X, padx=14, pady=(8, 6))

        btn_import = tk.Button(toolbar, text="📥 استيراد ملف Excel", command=self.import_excel)
        btn_import.pack(side=LEFT, padx=(0, 8))
        self.style_button(btn_import, bg=self.colors.ACCENT, hover_bg=self.colors.ACCENT_DARK)

        btn_clear_db = tk.Button(toolbar, text="🗑️ مسح كل البيانات", command=self.confirm_clear_db)
        btn_clear_db.pack(side=LEFT, padx=(0, 8))
        self.style_button(btn_clear_db, bg=self.colors.DANGER, hover_bg="#ff8b8b")

        # Jump to receipt (قفز بحسب رقم الإيصال)
        self.jump_var = StringVar()
        entry_jump = tk.Entry(toolbar, textvariable=self.jump_var, bg="#ffffff", fg="#000000", width=20,
                              font=(self.base_font.actual("family"), self.font_size))
        entry_jump.pack(side=LEFT, padx=(6, 6))
        btn_jump = tk.Button(toolbar, text="🔎 قفز لرقم الإيصال", command=self.jump_to_receipt)
        btn_jump.pack(side=LEFT, padx=(0, 8))
        self.style_button(btn_jump, bg=self.colors.ACCENT2, hover_bg="#35c463")

        # Search area
        search_frame = tk.Frame(self.root, bg=self.colors.BG)
        search_frame.pack(fill=X, padx=14, pady=(8, 8))

        lbl = tk.Label(search_frame, text="ابحث فورياً:", bg=self.colors.BG, fg=self.colors.FG,
                       font=(self.base_font.actual("family"), self.font_size))
        lbl.pack(side=LEFT, padx=(8, 12))

        # Entry
        self.search_var = StringVar()
        self.entry_search = tk.Entry(search_frame, textvariable=self.search_var, bg="#fbfbfd", fg="#000000",
                                     insertbackground="#000000", relief="flat",
                                     font=(self.base_font.actual("family"), self.font_size), bd=6)
        self.entry_search.pack(side=LEFT, fill=X, expand=True, padx=(0, 12))
        self.entry_search.bind("<KeyRelease>", lambda e: self.schedule_search())

        # Column selector
        self.col_var = StringVar()
        cols_for_combo = ["Any"] + self.columns
        self.combo_cols = ttk.Combobox(search_frame, textvariable=self.col_var, values=cols_for_combo, state="readonly", width=28,
                                       font=(self.base_font.actual("family"), max(self.font_size - 1, 10)))
        if cols_for_combo:
            try:
                self.combo_cols.current(0)
            except Exception:
                pass
        self.combo_cols.pack(side=LEFT, padx=(0, 8))
        self.combo_cols.bind("<<ComboboxSelected>>", lambda e: self.schedule_search())

        # Buttons
        btn_clear = tk.Button(search_frame, text="✖ مسح", command=self.clear_search)
        btn_clear.pack(side=LEFT, padx=(6, 6))
        self.style_button(btn_clear, bg="#6b6f75", hover_bg="#8b8f95")

        btn_zoom_in = tk.Button(search_frame, text="A+ تكبير", command=self.zoom_in)
        btn_zoom_in.pack(side=LEFT, padx=(0, 6))
        self.style_button(btn_zoom_in, bg=self.colors.ACCENT, hover_bg=self.colors.ACCENT_DARK)

        btn_zoom_out = tk.Button(search_frame, text="A- تصغير", command=self.zoom_out)
        btn_zoom_out.pack(side=LEFT, padx=(0, 6))
        self.style_button(btn_zoom_out, bg="#3a3c3f", hover_bg="#5a5c5f")

        # Main frames
        main_frame = tk.Frame(self.root, bg=self.colors.BG)
        main_frame.pack(fill=BOTH, expand=True, padx=14, pady=(0, 12))

        left_frame = tk.Frame(main_frame, bg=self.colors.PANEL_BG)
        left_frame.pack(side=LEFT, fill=BOTH, expand=True)

        right_frame = tk.Frame(main_frame, bg=self.colors.FRAME_BG, width=420)
        right_frame.pack(side=RIGHT, fill="y", padx=(14, 0), pady=0)

        # Results label
        lbl_results = tk.Label(left_frame, text="النتائج:", bg=self.colors.PANEL_BG, fg=self.colors.FG,
                               font=(self.heading_font.actual("family"), self.heading_font.actual("size")))
        lbl_results.pack(anchor=W, padx=12, pady=(10, 8))

        # Treeview
        tree_columns = ["الاسم والكنية", "اسم الأب", "اسم الأم", "رقم الإيصال", "اسم الوكيل", "المجموع"]
        self.tree = ttk.Treeview(left_frame, columns=tree_columns, show="headings", selectmode="browse", height=18)

        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview",
                        background=self.colors.PANEL_BG,
                        foreground=self.colors.FG,
                        fieldbackground=self.colors.PANEL_BG,
                        rowheight=27,
                        font=(self.base_font.actual("family"), max(self.font_size - 1, 10)))
        style.configure("Treeview.Heading", font=(self.heading_font.actual("family"), self.heading_font.actual("size")), background=self.colors.FRAME_BG, foreground=self.colors.FG)
        style.map("Treeview", background=[('selected', self.colors.SELECT_BG)], foreground=[('selected', self.colors.BG)])

        for col in tree_columns:
            self.tree.heading(col, text=col)
            if col == "الاسم والكنية":
                self.tree.column(col, width=340, anchor=W)
            elif col == "رقم الإيصال":
                self.tree.column(col, width=150, anchor=W)
            else:
                self.tree.column(col, width=170, anchor=W)

        vsb = ttk.Scrollbar(left_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side=RIGHT, fill=Y)
        self.tree.pack(fill=BOTH, expand=True, padx=12, pady=(0, 8))

        # Footer
        footer_text = "تمت البرمجة من قبل محمد نجيب قلعه جي /أبو نجيب/ إدلب ـ حاس 2026"
        self.footer_label = tk.Label(left_frame, text=footer_text, anchor=W, bg=self.colors.PANEL_BG, fg=self.colors.MUTED,
                                     font=(self.base_font.actual("family"), max(self.font_size - 3, 14)))
        self.footer_label.pack(fill=X, padx=12, pady=(8, 12))

        # Right panel contents
        lbl_detail = tk.Label(right_frame, text="تفاصيل السجل المختار:", bg=self.colors.FRAME_BG, fg=self.colors.FG,
                              font=(self.heading_font.actual("family"), self.heading_font.actual("size")))
        lbl_detail.pack(anchor=W, padx=12, pady=(14, 8))

        self.details_text = tk.Text(right_frame, bg=self.colors.PANEL_BG, fg=self.colors.FG, height=21, wrap="word", relief="flat",
                                    font=(self.base_font.actual("family"), max(self.font_size - 1, 10)))
        self.details_text.pack(fill=BOTH, padx=12, pady=(0, 8), expand=False)
        self.details_text.config(state="disabled")

        # View receipt button
        self.btn_view = tk.Button(right_frame, text="📷 عرض الإيصال", command=self.view_receipt)
        self.btn_view.pack(fill=X, padx=12, pady=(8, 10))
        self.style_button(self.btn_view, bg=self.colors.ACCENT2, hover_bg="#35c463")
        self.btn_view.config(state="disabled")

        # Status bar
        self.status_label = tk.Label(self.root, text="", anchor=W, bg=self.colors.BG, fg=self.colors.MUTED,
                                    font=(self.base_font.actual("family"), max(self.font_size - 2, 10)))
        self.status_label.pack(fill=X, padx=12, pady=(0, 8))

        # Bind selection
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)

    # ---- Data loading & mapping ----
    def load_from_db(self):
        """
        Load all records from SQLite DB and create DataFrame self.df
        """
        recs = load_all_records_from_db()
        if not recs:
            # no data yet
            self.df = pd.DataFrame()
            self.columns = []
            self.loaded_files = []
            return
        # determine union of columns
        all_keys = set()
        filenames = set()
        for r in recs:
            all_keys.update(r.keys())
            # if filename field present in the JSON (unlikely), skip
        # Build dataframe
        try:
            df = pd.DataFrame(recs)
            df = df.fillna("")
            self.df = df
            self.columns = list(self.df.columns)
            # loaded_files can be recovered by querying DB filenames
            try:
                conn = sqlite3.connect(DB_PATH)
                c = conn.cursor()
                c.execute("SELECT DISTINCT filename FROM records WHERE filename<>''")
                rows = c.fetchall()
                conn.close()
                self.loaded_files = [r[0] for r in rows]
            except Exception:
                self.loaded_files = []
        except Exception:
            self.df = pd.DataFrame()
            self.columns = []
            self.loaded_files = []

    def map_desired_columns(self):
        mapped = []
        cols_lower = {c.lower(): c for c in self.columns} if self.columns else {}
        used_actuals = set()

        for label in DESIRED_LABELS:
            if label == "رقم الإيصال":
                mapped.append((label, None))
                continue

            candidates = DESIRED_FIELD_CANDIDATES.get(label, [label])
            found = None
            for cand in candidates:
                lc = cand.lower()
                if lc in cols_lower and cols_lower[lc] not in used_actuals:
                    found = cols_lower[lc]
                    break
            if not found:
                for cand in candidates:
                    lc = cand.lower()
                    for actual_lower, actual in cols_lower.items():
                        if lc in actual_lower and actual not in used_actuals:
                            found = actual
                            break
                    if found:
                        break
            if found:
                used_actuals.add(found)
                mapped.append((label, found))
            else:
                mapped.append((label, None))
        return mapped

    # ---- Import / DB actions ----
    def import_excel(self):
        """
        يفتح حوار لاختيار ملف Excel، يقرأ السجلات، يدرجها في قاعدة البيانات ويعيد تحميل الواجهة.
        """
        filetypes = [("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        path = filedialog.askopenfilename(title="اختر ملف Excel للاستيراد", filetypes=filetypes, initialdir=os.getcwd())
        if not path:
            return
        try:
            df = pd.read_excel(path, engine="openpyxl", dtype=str)
            df = df.fillna("")
            records = df.to_dict(orient="records")
            insert_records_to_db(records, filename=os.path.basename(path))
            # بعد النجاح نعيد تحميل البيانات من قاعدة البيانات
            self.load_from_db()
            # تحديث القيم في combobox للأعمدة
            try:
                vals = ["Any"] + self.columns
                self.combo_cols['values'] = vals
                self.combo_cols.current(0)
            except Exception:
                pass
            self.schedule_search(delay=50)
            messagebox.showinfo("تم", f"تم استيراد الملف وحفظه في قاعدة البيانات: {os.path.basename(path)}")
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("خطأ أثناء الاستيراد", f"تعذر استيراد الملف:\n{e}")

    def confirm_clear_db(self):
        if messagebox.askyesno("تأكيد", "هل أنت متأكد أنك تريد مسح كل السجلات من قاعدة البيانات؟ لا يمكن التراجع عن هذا الإجراء."):
            try:
                clear_all_records_db()
                self.load_from_db()
                try:
                    vals = ["Any"] + self.columns
                    self.combo_cols['values'] = vals
                    self.combo_cols.current(0)
                except Exception:
                    pass
                self.schedule_search(delay=50)
                messagebox.showinfo("تم", "تم مسح كل السجلات من قاعدة البيانات.")
            except Exception as e:
                traceback.print_exc()
                messagebox.showerror("خطأ", f"تعذر مسح قاعدة البيانات:\n{e}")

    # ---- Search scheduling & actions ----
    def schedule_search(self, delay=300):
        if getattr(self, "_after_id", None):
            try:
                self.root.after_cancel(self._after_id)
            except Exception:
                pass
        self._after_id = self.root.after(delay, self.do_search)

    def clear_search(self):
        self.search_var.set("")
        if self.combo_cols['values']:
            try:
                self.combo_cols.current(0)
            except Exception:
                pass
        self.schedule_search(delay=50)

    def zoom_in(self):
        self.font_size += 1
        self.base_font.configure(size=self.font_size)
        self.heading_font.configure(size=max(self.font_size + 1, 12))
        self.button_font.configure(size=self.font_size + 1)
        style = ttk.Style()
        style.configure("Treeview", font=(self.base_font.actual("family"), max(self.font_size - 1, 10)), rowheight=27)
        style.configure("Treeview.Heading", font=(self.heading_font.actual("family"), self.heading_font.actual("size")))
        self.details_text.configure(font=(self.base_font.actual("family"), max(self.font_size - 1, 10)))

    def zoom_out(self):
        if self.font_size > 8:
            self.font_size -= 1
            self.base_font.configure(size=self.font_size)
            self.heading_font.configure(size=max(self.font_size + 1, 12))
            self.button_font.configure(size=self.font_size + 1)
            style = ttk.Style()
            style.configure("Treeview", font=(self.base_font.actual("family"), max(self.font_size - 1, 10)), rowheight=27)
            style.configure("Treeview.Heading", font=(self.heading_font.actual("family"), self.heading_font.actual("size")))
            self.details_text.configure(font=(self.base_font.actual("family"), max(self.font_size - 1, 10)))

    def do_search(self):
        q = self.search_var.get().strip().lower()
        selected_col = self.col_var.get() if self.col_var.get() else "Any"
        results = []
        if self.df is None or self.df.empty:
            self.search_results = []
            self.populate_tree()
            self.status_label.config(text=f"قاعدة البيانات فارغة أو غير موجودة. استخدم زر 'استيراد ملف Excel' لإضافة بيانات.")
            return

        for idx, row in self.df.iterrows():
            found = False
            if q == "":
                found = True
            else:
                if selected_col == "Any":
                    for v in row:
                        if q in str(v).lower():
                            found = True
                            break
                else:
                    if selected_col in self.df.columns and q in str(row.get(selected_col, "")).lower():
                        found = True
            if found:
                row_dict = {c: normalize_str(row.get(c, "")) for c in self.columns}
                # if there is an internal '_receipt_extracted' use it, else try detection
                receipt_num = ""
                if "_receipt_extracted" in row_dict and row_dict["_receipt_extracted"]:
                    receipt_num = row_dict["_receipt_extracted"]
                else:
                    receipt_num = detect_receipt_number_from_row(row_dict, self.columns)
                results.append({"index": idx, "row": row_dict, "receipt": receipt_num})
        self.search_results = results
        self.populate_tree()
        files_info = f" | ملفات: {', '.join(self.loaded_files)}" if self.loaded_files else ""
        self.status_label.config(text=f"عدد النتائج: {len(results)}{files_info}")
        # auto-select first row
        if results:
            children = self.tree.get_children()
            if children:
                first_iid = children[0]
                try:
                    self.tree.selection_set(first_iid)
                    self.tree.focus(first_iid)
                    self.on_tree_select(None)
                except Exception:
                    pass
        else:
            self.details_text.config(state="normal")
            self.details_text.delete("1.0", "end")
            self.details_text.config(state="disabled")
            self.btn_view.config(state="disabled")

    def populate_tree(self):
        # clear
        for it in self.tree.get_children():
            self.tree.delete(it)
        # mapping
        self.display_mappings = self.map_desired_columns()
        mapping = {label: actual for (label, actual) in self.display_mappings}
        for i, item in enumerate(self.search_results):
            row = item["row"]
            values = []
            # merged name + surname
            name_val = ""
            name_actual = mapping.get("الاسم")
            kniya_actual = mapping.get("الكنية")
            if name_actual:
                name_val = row.get(name_actual, "")
            if kniya_actual:
                if name_val:
                    name_val = f"{name_val} {row.get(kniya_actual, '')}".strip()
                else:
                    name_val = row.get(kniya_actual, "")
            values.append(name_val)
            # father
            father_actual = mapping.get("اسم الأب")
            values.append(row.get(father_actual, "") if father_actual else "")
            # mother
            mother_actual = mapping.get("اسم الأم")
            values.append(row.get(mother_actual, "") if mother_actual else "")
            # receipt
            receipt_text = item["receipt"] or ""
            values.append(receipt_text)
            # agent
            agent_actual = mapping.get("اسم الوكيل")
            values.append(row.get(agent_actual, "") if agent_actual else "")
            # total
            total_actual = mapping.get("المجموع")
            values.append(row.get(total_actual, "") if total_actual else "")

            iid = f"r{i}"
            tags = ()
            # alternate stripe
            if i % 2 == 0:
                tags = ("even",)
            else:
                tags = ("odd",)
            if receipt_text:
                tags = tags + ("has_receipt",)
            else:
                tags = tags + ("no_receipt",)
            self.tree.insert("", "end", iid=iid, values=values, tags=tags)

        # Tag styling
        try:
            self.tree.tag_configure("has_receipt", foreground=self.colors.RECEIPT_HIGHLIGHT)
            self.tree.tag_configure("no_receipt", foreground=self.colors.MUTED)
            self.tree.tag_configure("even", background=self.colors.PANEL_BG)
            self.tree.tag_configure("odd", background=self.colors.ROW_ALT)
        except Exception:
            pass

    def on_tree_select(self, event):
        sel = self.tree.selection()
        if not sel:
            self.selected_index = None
            self.btn_view.config(state="disabled")
            return
        iid = sel[0]
        try:
            idx = int(iid[1:])
        except Exception:
            self.selected_index = None
            self.btn_view.config(state="disabled")
            return
        if idx < 0 or idx >= len(self.search_results):
            self.selected_index = None
            self.btn_view.config(state="disabled")
            return
        self.selected_index = idx
        item = self.search_results[idx]
        row = item["row"]
        # show details
        self.details_text.config(state="normal")
        self.details_text.delete("1.0", "end")
        for k in self.columns:
            v = row.get(k, "")
            self.details_text.insert("end", f"{k}: {v}\n")
        self.details_text.insert("end", f"\nرقم الإيصال (مستخلص): {item['receipt']}\n")
        self.details_text.config(state="disabled")
        receipt_file = find_receipt_file(item["receipt"]) if item["receipt"] else None
        if receipt_file:
            self.btn_view.config(state="normal")
        else:
            self.btn_view.config(state="disabled")

    def view_receipt(self):
        if self.selected_index is None:
            return
        item = self.search_results[self.selected_index]
        receipt_num = item["receipt"]
        if not receipt_num:
            messagebox.showinfo("تنبيه", "لا يوجد رقم إيصال لهذا السجل.")
            return
        receipt_file = find_receipt_file(receipt_num)
        if not receipt_file:
            messagebox.showerror("غير موجود", f"لم يتم العثور على ملف إيصال يحتوي '{receipt_num}' داخل المجلد:\n{RECEIPTS_DIR}\nأو في مجلد العمل الحالي أو ضمن موارد الحزمة. تأكد من أن ملفات الصورة موجودة وأن اسم الملف يحتوي على رقم الإيصال بصورة واضحة.")
            return
        ReceiptViewer(self.root, receipt_file, colors=self.colors)

    # ---- Jump to receipt (لا يخفي النتائج) ----
    def jump_to_receipt(self):
        q = self.jump_var.get().strip()
        if not q:
            messagebox.showinfo("تنبيه", "أدخل رقم الإيصال للقفز إليه.")
            return
        # Ensure search results updated
        self.do_search()
        # Look for exact match first, then contains
        found_idx = None
        for i, item in enumerate(self.search_results):
            if item["receipt"] == q:
                found_idx = i
                break
        if found_idx is None:
            for i, item in enumerate(self.search_results):
                if q in (item["receipt"] or ""):
                    found_idx = i
                    break
        if found_idx is None:
            messagebox.showinfo("غير موجود", f"لم يتم العثور على أي سجل برقم إيصال مطابق: {q}")
            return
        iid = f"r{found_idx}"
        try:
            self.tree.selection_set(iid)
            self.tree.focus(iid)
            self.tree.see(iid)
            self.on_tree_select(None)
        except Exception:
            pass

# ------ نقطة البداية ------
def main():
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()