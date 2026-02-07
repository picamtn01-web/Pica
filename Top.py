
import os
import sys
import sqlite3
import datetime
import tempfile
import webbrowser
import html
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import tkinter.font as tkfont

# اختيارياً: ttkbootstrap لتحسين المظهر
USE_BOOTSTRAP = False
try:
    import ttkbootstrap as tb
    from ttkbootstrap.constants import *
    USE_BOOTSTRAP = True
except Exception:
    USE_BOOTSTRAP = False

# اختيارياً: pandas/openpyxl لدعم Excel
PANDAS_AVAILABLE = False
try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except Exception:
    PANDAS_AVAILABLE = False

DB_FILENAME = "clinic.db"

# ----------------- قاعدة البيانات وترحيل الحقول -----------------
def create_db_and_migrate():
    conn = sqlite3.connect(DB_FILENAME)
    c = conn.cursor()
    # جدول المرضى مع الحقول القديمة محفوظه و birth_info مدموج
    c.execute('''
        CREATE TABLE IF NOT EXISTS patients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            nickname TEXT,
            father TEXT,
            mother TEXT,
            birthplace TEXT,
            dob TEXT,
            birth_info TEXT,
            camp TEXT,
            battalion TEXT,
            chronic TEXT,
            allergies TEXT,
            previous_injuries TEXT,
            notes TEXT,
            created_at TEXT
        )
    ''')
    # جدول المراجعات
    c.execute('''
        CREATE TABLE IF NOT EXISTS visits (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            patient_id INTEGER,
            visit_date TEXT,
            visit_time TEXT,
            complaint TEXT,
            treatment TEXT,
            meds TEXT,
            duration TEXT,
            rest TEXT,
            doctor TEXT,
            created_at TEXT,
            FOREIGN KEY(patient_id) REFERENCES patients(id) ON DELETE CASCADE
        )
    ''')
    # ترحيل أعمدة إن لم تكن موجودة
    c.execute("PRAGMA table_info(visits)")
    vcols = [r[1] for r in c.fetchall()]
    if 'visit_time' not in vcols:
        try:
            c.execute("ALTER TABLE visits ADD COLUMN visit_time TEXT")
        except Exception:
            pass
    if 'doctor' not in vcols:
        try:
            c.execute("ALTER TABLE visits ADD COLUMN doctor TEXT")
        except Exception:
            pass
    c.execute("PRAGMA table_info(patients)")
    pcols = [r[1] for r in c.fetchall()]
    if 'birth_info' not in pcols:
        try:
            c.execute("ALTER TABLE patients ADD COLUMN birth_info TEXT")
        except Exception:
            pass
    if 'previous_injuries' not in pcols:
        try:
            c.execute("ALTER TABLE patients ADD COLUMN previous_injuries TEXT")
        except Exception:
            pass
    conn.commit()
    conn.close()

# ----------------- زر hover لواجهات بدون ttkbootstrap -----------------
class HoverButton(tk.Button):
    def __init__(self, master=None, **kw):
        self.normal_bg = kw.pop('bg', '#0f1720')
        self.fg = kw.pop('fg', '#f8fafc')
        self.hover_bg = kw.pop('hoverbackground', '#06b6d4')
        self.active_bg = kw.pop('activebackground', '#0891b2')
        super().__init__(master, bg=self.normal_bg, fg=self.fg, activebackground=self.active_bg, bd=0, relief='flat', **kw)
        self.default_relief = self['relief']
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
        self.bind("<ButtonPress-1>", self.on_press)
        self.bind("<ButtonRelease-1>", self.on_release)

    def on_enter(self, e):
        self.configure(bg=self.hover_bg)

    def on_leave(self, e):
        self.configure(bg=self.normal_bg)

    def on_press(self, e):
        self.configure(relief='sunken')

    def on_release(self, e):
        self.configure(relief=self.default_relief)
        x, y = e.x, e.y
        if 0 <= x <= self.winfo_width() and 0 <= y <= self.winfo_height():
            self.configure(bg=self.hover_bg)
        else:
            self.configure(bg=self.normal_bg)

# ----------------- التطبيق -----------------
class ClinicApp:
    ROW_COLORS = ["#0b1220", "#081827", "#0f1727", "#08202a"]
    FOOTER_TEXT = "/برمجة وتصميم محمد نجيب قلعه جي (أبو نجيب) إدلب ـ حاس 2026/"

    def __init__(self, root):
        self.root = root
        self.root.title("نظام مستوصف عسكري - الوضع الليلي")
        self.MAIN_W = 1200
        self.MAIN_H = 760
        self.root.geometry(f"{self.MAIN_W}x{self.MAIN_H}")
        self.root.minsize(1000, 700)

        self.conn = sqlite3.connect(DB_FILENAME, detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES)
        self.setup_style()
        self.build_ui()
        # footer fixed (bold, not italic)
        self.footer_label.config(text=self.FOOTER_TEXT)
        self.load_filter_values()
        self.load_patients()

    def setup_style(self):
        if USE_BOOTSTRAP:
            self.tree_bg = "#0f1720"
            return
        s = ttk.Style(self.root)
        try:
            s.theme_use('clam')
        except Exception:
            pass
        bg = "#071226"
        widget_bg = "#0b1220"
        fg = "#e6eef6"
        heading_bg = "#0e1720"
        s.configure("TFrame", background=bg)
        s.configure("TLabel", background=bg, foreground=fg)
        s.configure("TEntry", fieldbackground=widget_bg, foreground=fg)
        s.configure("TButton", background=widget_bg, foreground=fg)
        s.configure("Treeview", background=widget_bg, fieldbackground=widget_bg, foreground=fg)
        s.configure("Treeview.Heading", background=heading_bg, foreground=fg)
        self.tree_bg = widget_bg
        self.font_normal = tkfont.nametofont("TkDefaultFont")
        self.font_normal.configure(size=10)

    def make_button(self, parent, text, command, style=None, width=None):
        if USE_BOOTSTRAP:
            if style is None: style = "secondary"
            return tb.Button(parent, text=text, command=command, bootstyle=style, width=width)
        else:
            return HoverButton(parent, text=text, command=command, bg="#0f1720", fg="#f8fafc",
                               hoverbackground="#06b6d4", activebackground="#0891b2", width=(width or 16))

    def build_ui(self):
        main = ttk.Frame(self.root, padding=8)
        main.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(main)
        left.pack(side=tk.LEFT, fill=tk.Y, padx=(0,8))

        ttk.Label(left, text="بحث (الاسم / الأب / الكنية / الأم):").pack(anchor='w')
        self.var_search = tk.StringVar()
        ent_search = ttk.Entry(left, textvariable=self.var_search, width=30, justify='right')
        ent_search.pack(fill=tk.X, pady=4)
        ent_search.bind("<KeyRelease>", lambda e: self.load_patients())

        filt_frame = ttk.Frame(left)
        filt_frame.pack(fill=tk.X, pady=4)
        ttk.Label(filt_frame, text="المعسكر:").grid(row=0, column=0, sticky='w', padx=2)
        self.cb_camp = ttk.Combobox(filt_frame, state="readonly", values=[], width=18, justify='right')
        self.cb_camp.grid(row=0, column=1, sticky='we', padx=2)
        self.cb_camp.bind("<<ComboboxSelected>>", lambda e: self.load_patients())
        ttk.Label(filt_frame, text="الكتيبة:").grid(row=1, column=0, sticky='w', padx=2)
        self.cb_battalion = ttk.Combobox(filt_frame, state="readonly", values=[], width=18, justify='right')
        self.cb_battalion.grid(row=1, column=1, sticky='we', padx=2)
        self.cb_battalion.bind("<<ComboboxSelected>>", lambda e: self.load_patients())

        # قائمة المرضى: نعرض اسمًا مدمجًا واحدًا
        cols = ("name_full","camp","battalion")
        self.tree_patients = ttk.Treeview(left, columns=cols, show="headings", selectmode="browse", height=26)
        self.tree_patients.heading("name_full", text="الاسم والكنية")
        self.tree_patients.heading("camp", text="المعسكر")
        self.tree_patients.heading("battalion", text="الكتيبة")
        self.tree_patients.column("name_full", width=260, anchor='e', stretch=False, minwidth=180)
        self.tree_patients.column("camp", width=120, anchor='center', stretch=False, minwidth=100)
        self.tree_patients.column("battalion", width=120, anchor='center', stretch=False, minwidth=100)
        self.tree_patients.pack(fill=tk.BOTH, expand=True, pady=6)
        self.tree_patients.bind("<<TreeviewSelect>>", lambda e: self.on_patient_select())

        btn_frame = ttk.Frame(left)
        btn_frame.pack(fill=tk.X, pady=6)
        self.make_button(btn_frame, "➕ إضافة عنصر", self.add_patient_dialog, style="success").pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        self.make_button(btn_frame, "✏️ تعديل عنصر", self.edit_patient_dialog, style="warning").pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        self.make_button(btn_frame, "🗑️ حذف عنصر", self.delete_selected_patient, style="danger").pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

        right = ttk.Frame(main)
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        header_frame = ttk.Frame(right)
        header_frame.pack(fill=tk.X)
        self.lbl_header = ttk.Label(header_frame, text="اختر عنصرًا من اليسار", font=("Segoe UI", 14, "bold"), anchor='e')
        self.lbl_header.pack(side=tk.RIGHT, fill=tk.X, expand=True)
        # كبرت عرض زر الطباعة ليتسع النص بالكامل
        self.make_button(header_frame, "🖨️ طباعة صفحة العنصر", self.print_patient_page, style="primary", width=28).pack(side=tk.LEFT, padx=6)

        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill=tk.BOTH, expand=True, pady=8)

        self.tab_personal = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_personal, text="البيانات الشخصية 🧾")
        self.build_personal_tab(self.tab_personal)

        self.tab_medical = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_medical, text="السجل الطبي 🩺")
        self.build_medical_tab(self.tab_medical)

        self.tab_visits = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_visits, text="مراجعات المستوصف 🩹")
        self.build_visits_tab(self.tab_visits)

        # Footer ثابت بخط عريض وغير مائل
        footer = ttk.Frame(self.root)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        bold_font = ("Segoe UI", 9, "bold")
        self.footer_label = ttk.Label(footer, text="", anchor='e', font=bold_font)
        self.footer_label.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(0,20), pady=6)

    # ----------------- بناء التبويبات -----------------
    def build_personal_tab(self, parent):
        frm = ttk.Frame(parent)
        frm.pack(fill=tk.BOTH, expand=True)
        labels = [
            ("الاسم والكنية:", "name_full"),
            ("اسم الأب:", "father"),
            ("اسم الأم:", "mother"),
            ("مكان وتاريخ الولادة:", "birth_info"),  # الحقل المدمج
            ("المعسكر:", "camp"),
            ("الكتيبة:", "battalion")
        ]
        self.personal_vars = {}
        r = 0
        for label_text, key in labels:
            ttk.Label(frm, text=label_text).grid(row=r, column=0, sticky='e', padx=6, pady=6)
            sv = tk.StringVar()
            ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
            frm.columnconfigure(1, weight=1)
            self.personal_vars[key] = sv
            r += 1

    def build_medical_tab(self, parent):
        frm = ttk.Frame(parent)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="الأمراض المزمنة:", anchor='e').grid(row=0, column=0, sticky='ne', padx=6, pady=6)
        self.txt_chronic = tk.Text(frm, height=4, wrap='word'); self.style_text(self.txt_chronic); self.txt_chronic.grid(row=0, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الحساسية الدوائية:", anchor='e').grid(row=1, column=0, sticky='ne', padx=6, pady=6)
        self.txt_allergy = tk.Text(frm, height=3, wrap='word'); self.style_text(self.txt_allergy); self.txt_allergy.grid(row=1, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="سوابق جراحية ومرضية وإصابات:", anchor='e').grid(row=2, column=0, sticky='ne', padx=6, pady=6)
        self.txt_prev_inj = tk.Text(frm, height=3, wrap='word'); self.style_text(self.txt_prev_inj); self.txt_prev_inj.grid(row=2, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="ملاحظات عامة:", anchor='e').grid(row=3, column=0, sticky='ne', padx=6, pady=6)
        self.txt_notes = tk.Text(frm, height=4, wrap='word'); self.style_text(self.txt_notes); self.txt_notes.grid(row=3, column=1, sticky='we', padx=6, pady=6)
        frm.columnconfigure(1, weight=1)

        # روابط الاستيراد والتصدير
        io_frame = ttk.Frame(frm)
        io_frame.grid(row=4, column=1, sticky='e', pady=8)
        self.make_button(io_frame, "استيراد من إكسل", self.import_from_excel, style="info").pack(side=tk.LEFT, padx=6)
        self.make_button(io_frame, "تصدير إلى إكسل", self.export_to_excel, style="info").pack(side=tk.LEFT, padx=6)

        # ربط إزالة/استعادة النص الافتراضي "لا يوجد" عند التركيز والخروج
        for txt in (self.txt_chronic, self.txt_allergy, self.txt_prev_inj, self.txt_notes):
            self._bind_text_default_behavior(txt)

    def build_visits_tab(self, parent):
        top = ttk.Frame(parent)
        top.pack(fill=tk.BOTH, expand=True)
        self.display_cols = ("visit_date","visit_time","complaint","treatment","meds","duration","rest","doctor")
        headings = {"visit_date":"التاريخ","visit_time":"التوقيت","complaint":"الشكوى","treatment":"العلاج",
                    "meds":"الأدوية","duration":"مدة العلاج المقترحة","rest":"الالاستراحات","doctor":"الطبيب المناوب"}
        container = ttk.Frame(top)
        container.pack(fill=tk.BOTH, expand=True)
        self.grid_canvas = tk.Canvas(container, highlightthickness=0, bg=self.tree_bg)
        self.grid_canvas.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.tree_visits = ttk.Treeview(container, columns=self.display_cols, show="headings")
        for col in self.display_cols:
            self.tree_visits.heading(col, text=headings[col])
            self.tree_visits.column(col, anchor='e', width=140, stretch=False, minwidth=80)
        self.tree_visits.column("visit_date", width=100, anchor='center', stretch=False)
        self.tree_visits.column("visit_time", width=80, anchor='center', stretch=False)
        self.tree_visits.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.tree_visits.lift()
        self.tree_visits.bind("<Configure>", lambda e: self.redraw_grid())
        self.tree_visits.bind("<ButtonRelease-1>", lambda e: self._enforce_column_widths())

        btns = ttk.Frame(top)
        btns.pack(fill=tk.X, pady=6)
        self.make_button(btns, "➕ إضافة مراجعة", self.add_visit_dialog, style="success").pack(side=tk.LEFT, padx=4)
        self.make_button(btns, "✏️ تحرير مراجعة", self.edit_visit_dialog, style="warning").pack(side=tk.LEFT, padx=4)
        self.make_button(btns, "🗑️ حذف مراجعة", self.delete_visit, style="danger").pack(side=tk.LEFT, padx=4)
        self.make_button(btns, "📋 عرض كامل المراجعات (نافذة)", self.show_all_visits_window, style="info").pack(side=tk.RIGHT, padx=4)
        self.make_button(btns, "📊 محصلة المراجعات", self.show_summary_dialog, style="secondary").pack(side=tk.RIGHT, padx=8)

    def style_text(self, txt):
        if USE_BOOTSTRAP:
            return
        txt.configure(background="#071226", foreground="#e6eef6", insertbackground="#ffffff")

    # ----------------- مساعدات لعرض/حفظ القيم الفارغة -----------------
    def _display_default(self, s):
        return s if s and str(s).strip() else "لا يوجد"

    def _normalize_for_save(self, s):
        if s is None:
            return ""
        st = str(s).strip()
        if st == "" or st == "لا يوجد":
            return ""
        return st

    def _bind_text_default_behavior(self, text_widget):
        # إذا كان المحتوى فارغًا أو "لا يوجد" عند الخروج، ضع "لا يوجد"
        def on_focus_in(e):
            cur = text_widget.get("1.0", "end-1c")
            if cur.strip() == "لا يوجد":
                text_widget.delete("1.0", tk.END)
        def on_focus_out(e):
            cur = text_widget.get("1.0", "end-1c")
            if not cur.strip():
                text_widget.delete("1.0", tk.END)
                text_widget.insert("1.0", "لا يوجد")
        text_widget.bind("<FocusIn>", on_focus_in)
        text_widget.bind("<FocusOut>", on_focus_out)

    # ----------------- تقسيم الاسم والكنية -----------------
    def _split_name_and_nickname(self, combined: str):
        if not combined:
            return ("", "")
        s = combined.strip()
        for sep in ['|', '-', '(']:
            if sep in s:
                if sep == '(':
                    idx = s.find('(')
                    name = s[:idx].strip()
                    nick = s[idx+1:].strip()
                    if nick.endswith(')'):
                        nick = nick[:-1].strip()
                    return (name, nick)
                else:
                    parts = s.split(sep, 1)
                    return (parts[0].strip(), parts[1].strip())
        return (s, "")

    # ----------------- تحميل المرضى -----------------
    def load_filter_values(self):
        c = self.conn.cursor()
        c.execute("SELECT DISTINCT camp FROM patients WHERE camp IS NOT NULL AND camp<>''")
        camps = [r[0] for r in c.fetchall()]
        c.execute("SELECT DISTINCT battalion FROM patients WHERE battalion IS NOT NULL AND battalion<>''")
        bats = [r[0] for r in c.fetchall()]
        camps_sorted = sorted([x for x in camps if x])
        bats_sorted = sorted([x for x in bats if x])
        self.cb_camp['values'] = [""] + camps_sorted
        self.cb_battalion['values'] = [""] + bats_sorted

    def load_patients(self):
        q = self.var_search.get().strip()
        camp_filter = self.cb_camp.get().strip()
        bat_filter = self.cb_battalion.get().strip()
        c = self.conn.cursor()
        sql = "SELECT id, name, nickname, birth_info, birthplace, dob, camp, battalion FROM patients WHERE 1=1"
        params = []
        if q:
            like = f"%{q}%"
            sql += " AND (name LIKE ? OR father LIKE ? OR nickname LIKE ? OR mother LIKE ?)"
            params += [like, like, like, like]
        if camp_filter:
            sql += " AND camp = ?"; params.append(camp_filter)
        if bat_filter:
            sql += " AND battalion = ?"; params.append(bat_filter)
        sql += " ORDER BY id DESC"
        c.execute(sql, params)
        rows = c.fetchall()
        for it in self.tree_patients.get_children():
            self.tree_patients.delete(it)
        for r in rows:
            pid, name, nick, birth_info, birthplace, dob, camp, battalion = r
            if nick:
                name_full = f"{name} | {nick}"
            else:
                name_full = name or ""
            self.tree_patients.insert("", tk.END, iid=str(pid), values=(name_full, camp or "", battalion or ""))

    def on_patient_select(self):
        sel = self.tree_patients.selection()
        if not sel:
            return
        pid = int(sel[0])
        self.load_patient(pid)

    def load_patient(self, pid):
        c = self.conn.cursor()
        c.execute("SELECT * FROM patients WHERE id=?", (pid,))
        row = c.fetchone()
        if not row:
            messagebox.showerror("خطأ", "لم يتم العثور على العنصر.")
            return
        cols = [d[0] for d in c.description]
        data = dict(zip(cols, row))
        self.current_patient_id = data['id']
        name = data.get('name') or ""
        nick = data.get('nickname') or ""
        combined_name = f"{name} | {nick}" if nick else name
        self.lbl_header.config(text=f"العنصر: {combined_name} (#{self.current_patient_id})", anchor='e')
        self.personal_vars['name_full'].set(combined_name)
        self.personal_vars['father'].set(data.get('father') or "")
        self.personal_vars['mother'].set(data.get('mother') or "")
        birth_info = data.get('birth_info')
        if not birth_info:
            bp = data.get('birthplace') or ""
            db = data.get('dob') or ""
            birth_info = f"{bp} | {db}" if bp and db else (bp or db)
        self.personal_vars['birth_info'].set(birth_info or "")
        self.personal_vars['camp'].set(data.get('camp') or "")
        self.personal_vars['battalion'].set(data.get('battalion') or "")
        # في السجل الطبي عوض الفارغ ب "لا يوجد" للعرض
        for txt_field, db_key in ((self.txt_chronic, 'chronic'), (self.txt_allergy, 'allergies'), (self.txt_prev_inj, 'previous_injuries'), (self.txt_notes, 'notes')):
            txt_field.delete("1.0", tk.END)
            val = data.get(db_key) or ""
            if not val.strip():
                txt_field.insert("1.0", "لا يوجد")
            else:
                txt_field.insert("1.0", val)
        self.load_visits_for_patient(pid)
        self.load_filter_values()

    # ----------------- إضافة / تعديل / حذف عنصر -----------------
    def add_patient_dialog(self):
        dlg = self._open_dialog_sized("إضافة عنصر جديد", w_ratio=0.7, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        entries = {}
        fields = [
            ("الاسم والكنية:", "name_full"),
            ("اسم الأب:", "father"),
            ("اسم الأم:", "mother"),
            ("مكان وتاريخ الولادة:", "birth_info"),
            ("المعسكر:", "camp"),
            ("الكتيبة:", "battalion")
        ]
        r = 0
        for label, key in fields:
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=6)
            sv = tk.StringVar()
            ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
            entries[key] = sv
            frm.columnconfigure(1, weight=1)
            r += 1
        ttk.Label(frm, text="الأمراض المزمنة:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_ch = tk.Text(frm, height=3); self.style_text(txt_ch); txt_ch.grid(row=r, column=1, sticky='we', pady=6); r += 1
        ttk.Label(frm, text="الحساسية الدوائية:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_al = tk.Text(frm, height=2); self.style_text(txt_al); txt_al.grid(row=r, column=1, sticky='we', pady=6); r += 1
        ttk.Label(frm, text="إصابات سابقة:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_pr = tk.Text(frm, height=2); self.style_text(txt_pr); txt_pr.grid(row=r, column=1, sticky='we', pady=6); r += 1
        ttk.Label(frm, text="ملاحظات:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_no = tk.Text(frm, height=3); self.style_text(txt_no); txt_no.grid(row=r, column=1, sticky='we', pady=6); r += 1

        # ربط سلوك "لا يوجد" في مربعات النص
        for t in (txt_ch, txt_al, txt_pr, txt_no):
            self._bind_text_default_behavior(t)
            t.insert("1.0", "لا يوجد")

        btns = ttk.Frame(frm); btns.grid(row=r, column=1, sticky='e', pady=8)
        def do_create():
            combined = entries['name_full'].get().strip()
            name, nick = self._split_name_and_nickname(combined)
            father = entries['father'].get().strip()
            mother = entries['mother'].get().strip()
            birth_info = entries['birth_info'].get().strip()
            camp = entries['camp'].get().strip()
            battalion = entries['battalion'].get().strip()
            chronic = self._normalize_for_save(txt_ch.get("1.0", tk.END))
            allergies = self._normalize_for_save(txt_al.get("1.0", tk.END))
            prev_inj = self._normalize_for_save(txt_pr.get("1.0", tk.END))
            notes = self._normalize_for_save(txt_no.get("1.0", tk.END))
            created_at = datetime.datetime.utcnow().isoformat()
            c = self.conn.cursor()
            c.execute("""
                INSERT INTO patients (name,nickname,father,mother,birth_info,camp,battalion,chronic,allergies,previous_injuries,notes,created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (name, nick, father, mother, birth_info, camp, battalion, chronic, allergies, prev_inj, notes, created_at))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم إضافة العنصر.")
            dlg.grab_release(); dlg.destroy()
            self.load_filter_values()
            self.load_patients()
        self.make_button(btns, "إنشاء", do_create, style="success").pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary").pack(side=tk.LEFT, padx=6)

    def edit_patient_dialog(self):
        sel = self.tree_patients.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً للتعديل.")
            return
        pid = int(sel[0])
        c = self.conn.cursor()
        c.execute("SELECT name,nickname,father,mother,birth_info,birthplace,dob,camp,battalion,chronic,allergies,previous_injuries,notes FROM patients WHERE id=?", (pid,))
        row = c.fetchone()
        if not row:
            messagebox.showerror("خطأ", "المريض غير موجود.")
            return
        name, nickname, father, mother, birth_info, birthplace, dob, camp, battalion, chronic, allergies, prev_inj, notes = row
        # prefer birth_info, else compose
        if not birth_info:
            combined_birth = ""
            if birthplace:
                combined_birth = birthplace
            if dob:
                combined_birth = f"{combined_birth} | {dob}" if combined_birth else dob
        else:
            combined_birth = birth_info
        combined_name = f"{name} | {nickname}" if nickname else name
        dlg = self._open_dialog_sized("تعديل بيانات العنصر", w_ratio=0.72, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        entries = {}
        fields = [
            ("الاسم والكنية:", "name_full", combined_name),
            ("اسم الأب:", "father", father),
            ("اسم الأم:", "mother", mother),
            ("مكان وتاريخ الولادة:", "birth_info", combined_birth),
            ("المعسكر:", "camp", camp),
            ("الكتيبة:", "battalion", battalion)
        ]
        r = 0
        for label, key, val in fields:
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=6)
            sv = tk.StringVar(value=val or "")
            ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
            entries[key] = sv
            frm.columnconfigure(1, weight=1)
            r += 1
        ttk.Label(frm, text="الأمراض المزمنة:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_ch = tk.Text(frm, height=3); self.style_text(txt_ch); txt_ch.grid(row=r, column=1, sticky='we', pady=6); txt_ch.insert(tk.END, chronic or ""); r += 1
        ttk.Label(frm, text="الحساسية الدوائية:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_al = tk.Text(frm, height=2); self.style_text(txt_al); txt_al.grid(row=r, column=1, sticky='we', pady=6); txt_al.insert(tk.END, allergies or ""); r += 1
        ttk.Label(frm, text="إصابات سابقة:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_pr = tk.Text(frm, height=2); self.style_text(txt_pr); txt_pr.grid(row=r, column=1, sticky='we', pady=6); txt_pr.insert(tk.END, prev_inj or ""); r += 1
        ttk.Label(frm, text="ملاحظات:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_no = tk.Text(frm, height=3); self.style_text(txt_no); txt_no.grid(row=r, column=1, sticky='we', pady=6); txt_no.insert(tk.END, notes or ""); r += 1

        # ربط سلوك "لا يوجد" في مربعات النص
        for t in (txt_ch, txt_al, txt_pr, txt_no):
            self._bind_text_default_behavior(t)
            # إذا الحقل فارغ ضع "لا يوجد"
            cur = t.get("1.0", "end-1c")
            if not cur.strip():
                t.delete("1.0", tk.END)
                t.insert("1.0", "لا يوجد")

        btns = ttk.Frame(frm); btns.grid(row=r, column=1, sticky='e', pady=8)
        def do_save():
            combined_new = entries['name_full'].get().strip()
            name_new, nick_new = self._split_name_and_nickname(combined_new)
            father_new = entries['father'].get().strip()
            mother_new = entries['mother'].get().strip()
            birth_info_new = entries['birth_info'].get().strip()
            camp_new = entries['camp'].get().strip()
            battalion_new = entries['battalion'].get().strip()
            chronic_new = self._normalize_for_save(txt_ch.get("1.0", tk.END))
            allergies_new = self._normalize_for_save(txt_al.get("1.0", tk.END))
            prev_inj_new = self._normalize_for_save(txt_pr.get("1.0", tk.END))
            notes_new = self._normalize_for_save(txt_no.get("1.0", tk.END))
            c2 = self.conn.cursor()
            c2.execute("""
                UPDATE patients SET name=?, nickname=?, father=?, mother=?, birth_info=?, camp=?, battalion=?, chronic=?, allergies=?, previous_injuries=?, notes=?
                WHERE id=?
            """, (name_new, nick_new, father_new, mother_new, birth_info_new, camp_new, battalion_new, chronic_new, allergies_new, prev_inj_new, notes_new, pid))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم حفظ التعديلات.")
            dlg.grab_release(); dlg.destroy()
            self.load_filter_values()
            self.load_patients()
            if getattr(self, 'current_patient_id', None) == pid:
                self.load_patient(pid)
        self.make_button(btns, "حفظ", do_save, style="primary").pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary").pack(side=tk.LEFT, padx=6)

    def delete_selected_patient(self):
        sel = self.tree_patients.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً.")
            return
        pid = int(sel[0])
        if messagebox.askyesno("تأكيد", "هل تريد حذف هذا العنصر وكل مراجعته؟"):
            c = self.conn.cursor()
            c.execute("DELETE FROM visits WHERE patient_id=?", (pid,))
            c.execute("DELETE FROM patients WHERE id=?", (pid,))
            self.conn.commit()
            self.load_filter_values()
            self.load_patients()
            if getattr(self, 'current_patient_id', None) == pid:
                self.current_patient_id = None
                self.lbl_header.config(text="اختر عنصرًا من اليسار")
                for v in self.personal_vars.values(): v.set("")
                self.txt_chronic.delete("1.0", tk.END)
                self.txt_allergy.delete("1.0", tk.END)
                self.txt_prev_inj.delete("1.0", tk.END)
                self.txt_notes.delete("1.0", tk.END)
                for it in self.tree_visits.get_children(): self.tree_visits.delete(it)
                self.redraw_grid()

    # ----------------- حذف مراجعة -----------------
    def delete_visit(self):
        sel = self.tree_visits.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر مراجعة للحذف.")
            return
        try:
            vid = int(sel[0])
        except Exception:
            messagebox.showerror("خطأ", "معرف المراجعة غير صالح.")
            return
        if messagebox.askyesno("تأكيد", "هل تريد حذف هذه المراجعة؟"):
            c = self.conn.cursor()
            c.execute("DELETE FROM visits WHERE id=?", (vid,))
            self.conn.commit()
            pid = getattr(self, 'current_patient_id', None)
            if pid:
                self.load_visits_for_patient(pid)
            else:
                for it in self.tree_visits.get_children():
                    self.tree_visits.delete(it)
                try:
                    self.redraw_grid()
                except Exception:
                    pass

    # ----------------- مراجعات (تحميل/إضافة/تعديل) -----------------
    def load_visits_for_patient(self, pid):
        for it in self.tree_visits.get_children():
            self.tree_visits.delete(it)
        c = self.conn.cursor()
        c.execute("""SELECT id, visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor
                     FROM visits WHERE patient_id=? ORDER BY visit_date DESC, visit_time DESC""", (pid,))
        rows = c.fetchall()
        palette = self.ROW_COLORS
        for i, r in enumerate(rows):
            vid, vdate, vtime, complaint, treatment, meds, duration, rest, doctor = r
            # عرض "لا يوجد" إذا كانت القيمة فارغة
            vals = (self._display_default(vdate), self._display_default(vtime),
                    self._display_default(complaint), self._display_default(treatment), self._display_default(meds),
                    self._display_default(duration), self._display_default(rest), self._display_default(doctor))
            tag = f"r{i % len(palette)}"
            self.tree_visits.insert("", tk.END, iid=str(vid), values=vals, tags=(tag,))
        for i in range(len(palette)):
            self.tree_visits.tag_configure(f"r{i}", background=palette[i], foreground="#e6eef6")
        self._autosize_treeview_columns(self.tree_visits)
        n = min(max(4, len(rows)), 12)
        self.tree_visits.config(height=n)
        self.root.update_idletasks()
        self.redraw_grid()

    def add_visit_dialog(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً لإضافة مراجعة.")
            return
        dlg = self._open_dialog_sized("إضافة مراجعة جديدة", w_ratio=0.72, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        now = datetime.datetime.now()
        auto_date = now.date().isoformat()
        auto_time = now.strftime("%H:%M")
        fields = [("تاريخ المراجعة (تلقائي):","visit_date"),("توقيت المراجعة (تلقائي):","visit_time"),
                  ("الشكوى:","complaint"),("العلاج:","treatment"),("الأدوية:","meds"),("مدة العلاج المقترحة:","duration"),
                  ("الاستراحات الممنوحة:","rest"),("الطبيب المناوب:","doctor")]
        entries = {}
        r = 0
        for label,key in fields:
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=6)
            if key in ("complaint","treatment","meds"):
                txt = tk.Text(frm, height=4); self.style_text(txt); txt.grid(row=r, column=1, sticky='we', pady=6)
                entries[key] = txt
                # ربط سلوك "لا يوجد"
                self._bind_text_default_behavior(txt)
                txt.insert("1.0", "لا يوجد")
            elif key=="visit_date":
                sv = tk.StringVar(value=auto_date)
                ent = ttk.Entry(frm, textvariable=sv, justify='right', state='disabled')
                ent.grid(row=r, column=1, sticky='we', padx=6, pady=6)
                entries[key] = sv
            elif key=="visit_time":
                svt = tk.StringVar(value=auto_time)
                entt = ttk.Entry(frm, textvariable=svt, justify='right', state='disabled')
                entt.grid(row=r, column=1, sticky='we', padx=6, pady=6)
                entries[key] = svt
            else:
                sv = tk.StringVar()
                ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
                entries[key] = sv
            frm.columnconfigure(1, weight=1)
            r += 1
        btns = ttk.Frame(frm); btns.grid(row=r, column=1, sticky='e', pady=8)
        def do_add():
            visit_date = entries['visit_date'].get().strip()
            visit_time = entries['visit_time'].get().strip()
            complaint = self._normalize_for_save(entries['complaint'].get("1.0", tk.END))
            treatment = self._normalize_for_save(entries['treatment'].get("1.0", tk.END))
            meds = self._normalize_for_save(entries['meds'].get("1.0", tk.END))
            duration = self._normalize_for_save(entries['duration'].get().strip()) if isinstance(entries['duration'], tk.StringVar) else ""
            rest = self._normalize_for_save(entries['rest'].get().strip()) if isinstance(entries['rest'], tk.StringVar) else ""
            doctor = self._normalize_for_save(entries['doctor'].get().strip()) if isinstance(entries['doctor'], tk.StringVar) else ""
            created_at = datetime.datetime.utcnow().isoformat()
            c = self.conn.cursor()
            c.execute("""
                INSERT INTO visits (patient_id, visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (pid, visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor, created_at))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم إضافة المراجعة.")
            dlg.grab_release(); dlg.destroy()
            self.load_visits_for_patient(pid)
        self.make_button(btns, "إضافة", do_add, style="success").pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary").pack(side=tk.LEFT, padx=6)

    def edit_visit_dialog(self):
        sel = self.tree_visits.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر مراجعة للتعديل.")
            return
        vid = int(sel[0])
        c = self.conn.cursor()
        c.execute("SELECT visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor FROM visits WHERE id=?", (vid,))
        row = c.fetchone()
        if not row:
            messagebox.showerror("خطأ", "المراجعة غير موجودة.")
            return
        visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor = row
        dlg = self._open_dialog_sized("تحرير المراجعة", w_ratio=0.72, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="تاريخ المراجعة (YYYY-MM-DD):").grid(row=0, column=0, sticky='w')
        sv_date = tk.StringVar(value=visit_date or ""); ttk.Entry(frm, textvariable=sv_date, justify='right').grid(row=0, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="توقيت المراجعة (HH:MM):").grid(row=1, column=0, sticky='w')
        sv_time = tk.StringVar(value=visit_time or ""); ttk.Entry(frm, textvariable=sv_time, justify='right').grid(row=1, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الشكوى:").grid(row=2, column=0, sticky='nw')
        txt_cmp = tk.Text(frm, height=4); self.style_text(txt_cmp); txt_cmp.grid(row=2, column=1, sticky='we', pady=6); txt_cmp.insert(tk.END, complaint or "")
        self._bind_text_default_behavior(txt_cmp)
        if not (complaint and complaint.strip()): txt_cmp.delete("1.0", tk.END); txt_cmp.insert("1.0", "لا يوجد")
        ttk.Label(frm, text="العلاج:").grid(row=3, column=0, sticky='nw')
        txt_tr = tk.Text(frm, height=4); self.style_text(txt_tr); txt_tr.grid(row=3, column=1, sticky='we', pady=6); txt_tr.insert(tk.END, treatment or "")
        self._bind_text_default_behavior(txt_tr)
        if not (treatment and treatment.strip()): txt_tr.delete("1.0", tk.END); txt_tr.insert("1.0", "لا يوجد")
        ttk.Label(frm, text="الأدوية:").grid(row=4, column=0, sticky='nw')
        txt_md = tk.Text(frm, height=3); self.style_text(txt_md); txt_md.grid(row=4, column=1, sticky='we', pady=6); txt_md.insert(tk.END, meds or "")
        self._bind_text_default_behavior(txt_md)
        if not (meds and meds.strip()): txt_md.delete("1.0", tk.END); txt_md.insert("1.0", "لا يوجد")
        ttk.Label(frm, text="مدة العلاج المقترحة:").grid(row=5, column=0, sticky='w')
        sv_du = tk.StringVar(value=duration or ""); ttk.Entry(frm, textvariable=sv_du, justify='right').grid(row=5, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الاستراحات:").grid(row=6, column=0, sticky='w')
        sv_rs = tk.StringVar(value=rest or ""); ttk.Entry(frm, textvariable=sv_rs, justify='right').grid(row=6, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الطبيب المناوب:").grid(row=7, column=0, sticky='w')
        sv_doc = tk.StringVar(value=doctor or ""); ttk.Entry(frm, textvariable=sv_doc, justify='right').grid(row=7, column=1, sticky='we', padx=6, pady=6)
        btns = ttk.Frame(frm); btns.grid(row=8, column=1, sticky='e', pady=8)
        def do_save():
            nd = sv_date.get().strip()
            nt = sv_time.get().strip()
            nc = self._normalize_for_save(txt_cmp.get("1.0", tk.END))
            ntreat = self._normalize_for_save(txt_tr.get("1.0", tk.END))
            nmeds = self._normalize_for_save(txt_md.get("1.0", tk.END))
            ndu = self._normalize_for_save(sv_du.get().strip())
            nrs = self._normalize_for_save(sv_rs.get().strip())
            ndoc = self._normalize_for_save(sv_doc.get().strip())
            c2 = self.conn.cursor()
            c2.execute("""
                UPDATE visits SET visit_date=?, visit_time=?, complaint=?, treatment=?, meds=?, duration=?, rest=?, doctor=?
                WHERE id=?
            """, (nd, nt, nc, ntreat, nmeds, ndu, nrs, ndoc, vid))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم حفظ التعديلات.")
            dlg.grab_release(); dlg.destroy()
            self.load_visits_for_patient(self.current_patient_id)
        self.make_button(btns, "حفظ", do_save, style="primary").pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary").pack(side=tk.LEFT, padx=6)

    # ----------------- عرض المراجعات الكاملة وطباعة HTML -----------------
    def show_all_visits_window(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً.")
            return
        c = self.conn.cursor()
        c.execute("SELECT visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor FROM visits WHERE patient_id=? ORDER BY visit_date DESC, visit_time DESC", (pid,))
        rows = c.fetchall()
        wnd = self._open_dialog_sized("قائمة المراجعات الكاملة", w_ratio=0.8, h_ratio=0.78)
        inner = ttk.Frame(wnd, padding=8); inner.pack(fill=tk.BOTH, expand=True)
        txt = tk.Text(inner)
        txt.pack(fill=tk.BOTH, expand=True)
        for r in rows:
            visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor = r
            # عرض "لا يوجد" للحقل الفارغ
            visit_date = self._display_default(visit_date)
            visit_time = self._display_default(visit_time)
            complaint = self._display_default(complaint)
            treatment = self._display_default(treatment)
            meds = self._display_default(meds)
            duration = self._display_default(duration)
            rest = self._display_default(rest)
            doctor = self._display_default(doctor)
            txt.insert(tk.END, f"--- تاريخ: {visit_date} | التوقيت: {visit_time} ---\n")
            txt.insert(tk.END, f"الطبيب المناوب: {doctor}\n")
            txt.insert(tk.END, f"الشكوى:\n{complaint}\n")
            txt.insert(tk.END, f"العلاج:\n{treatment}\n")
            txt.insert(tk.END, f"الأدوية: {meds}\n")
            txt.insert(tk.END, f"مدة العلاج المقترحة: {duration}\n")
            txt.insert(tk.END, f"الاستراحات: {rest}\n\n")
        txt.configure(state=tk.NORMAL)
        btns = ttk.Frame(inner); btns.pack(fill=tk.X, pady=6)
        self.make_button(btns, "طباعة", lambda: self._print_text_widget_as_html(txt, title="قائمة المراجعات الكاملة"), style="primary").pack(side=tk.RIGHT, padx=6)
        self.make_button(btns, "إغلاق", lambda: (wnd.grab_release(), wnd.destroy()), style="secondary").pack(side=tk.RIGHT, padx=6)

    # ----------------- طباعة صفحة العنصر (HTML) -----------------
    def print_patient_page(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً للطباعة.")
            return
        c = self.conn.cursor()
        c.execute("SELECT id,name,nickname,father,mother,birth_info,birthplace,dob,camp,battalion,chronic,allergies,previous_injuries,notes,created_at FROM patients WHERE id=?", (pid,))
        p = c.fetchone()
        if not p:
            messagebox.showerror("خطأ", "المريض غير موجود.")
            return
        (pid, name, nickname, father, mother, birth_info, birthplace, dob, camp, battalion, chronic, allergies, prev_inj, notes, created_at) = p
        # visits
        c.execute("SELECT visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor FROM visits WHERE patient_id=? ORDER BY visit_date DESC, visit_time DESC", (pid,))
        visits = c.fetchall()
        # prepare patient info HTML
        full_name = f"{name} | {nickname}" if nickname else name
        if not birth_info:
            birth_info_val = ""
            if birthplace:
                birth_info_val = birthplace
            if dob:
                birth_info_val = f"{birth_info_val} | {dob}" if birth_info_val else dob
        else:
            birth_info_val = birth_info
        patient_section = f"""
<div class="card">
<h3>معلومات العنصر</h3>
<p><strong>الاسم والكنية:</strong> {html.escape(full_name or 'لا يوجد')}</p>
<p><strong>اسم الأب:</strong> {html.escape(father or 'لا يوجد')}</p>
<p><strong>اسم الأم:</strong> {html.escape(mother or 'لا يوجد')}</p>
<p><strong>مكان وتاريخ الولادة:</strong> {html.escape(birth_info_val or 'لا يوجد')}</p>
<p><strong>المعسكر:</strong> {html.escape(camp or 'لا يوجد')} &nbsp; <strong>الكتيبة:</strong> {html.escape(battalion or 'لا يوجد')}</p>
</div>
"""
        medical_section = f"""
<div class="card">
<h3>السجل الطبي</h3>
<p><strong>الأمراض المزمنة:</strong><br><pre>{html.escape(chronic or 'لا يوجد')}</pre></p>
<p><strong>الحساسية الدوائية:</strong><br><pre>{html.escape(allergies or 'لا يوجد')}</pre></p>
<p><strong>إصابات سابقة:</strong><br><pre>{html.escape(prev_inj or 'لا يوجد')}</pre></p>
<p><strong>ملاحظات عامة:</strong><br><pre>{html.escape(notes or 'لا يوجد')}</pre></p>
</div>
"""
        visits_html = "<div class='card'><h3>المراجعات</h3>"
        if not visits:
            visits_html += "<p>لا توجد مراجعات.</p>"
        else:
            for v in visits:
                visit_date, visit_time, complaint, treatment, meds, duration, rest, doctor = v
                visit_date = visit_date or "لا يوجد"
                visit_time = visit_time or "لا يوجد"
                complaint = complaint or "لا يوجد"
                treatment = treatment or "لا يوجد"
                meds = meds or "لا يوجد"
                duration = duration or "لا يوجد"
                rest = rest or "لا يوجد"
                doctor = doctor or "لا يوجد"
                visits_html += f"""
<div style="border-top:1px solid #123; padding-top:8px; margin-top:8px;">
<p><strong>التاريخ:</strong> {html.escape(visit_date)} &nbsp; <strong>التوقيت:</strong> {html.escape(visit_time)}</p>
<p><strong>الطبيب المناوب:</strong> {html.escape(doctor)}</p>
<p><strong>الشكوى:</strong><br><pre>{html.escape(complaint)}</pre></p>
<p><strong>العلاج:</strong><br><pre>{html.escape(treatment)}</pre></p>
<p><strong>الأدوية:</strong> {html.escape(meds)}</p>
<p><strong>مدة العلاج المقترحة:</strong> {html.escape(duration)} &nbsp; <strong>الاستراحات:</strong> {html.escape(rest)}</p>
</div>
"""
        visits_html += "</div>"
        body = patient_section + medical_section + visits_html
        self._export_html_and_open(body, title=f"صفحة العنصر - {full_name or 'لا يوجد'}")

    # ----------------- محصلة المراجعات -----------------
    def show_summary_dialog(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً لإظهار المحصلة.")
            return
        dlg = self._open_dialog_sized("محصلة المراجعات (تقرير)", w_ratio=0.7, h_ratio=0.7)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="اختر نوع المحصلة:").pack(anchor='w')
        var = tk.StringVar(value="يومية")
        rb_frame = ttk.Frame(frm); rb_frame.pack(anchor='w', pady=6)
        ttk.Radiobutton(rb_frame, text="يومية", value="يومية", variable=var).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(rb_frame, text="أسبوعية", value="أسبوعية", variable=var).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(rb_frame, text="شهرية", value="شهرية", variable=var).pack(side=tk.LEFT, padx=6)
        ttk.Label(frm, text="نطاق التاريخ (اختياري):").pack(anchor='w', pady=(8,0))
        range_frame = ttk.Frame(frm); range_frame.pack(fill=tk.X, pady=4)
        start_var = tk.StringVar()
        end_var = tk.StringVar()
        ttk.Entry(range_frame, textvariable=start_var, width=15, justify='right').pack(side=tk.LEFT, padx=4)
        ttk.Label(range_frame, text=" إلى ").pack(side=tk.LEFT)
        ttk.Entry(range_frame, textvariable=end_var, width=15, justify='right').pack(side=tk.LEFT, padx=4)
        result_txt = tk.Text(frm, height=15); self.style_text(result_txt); result_txt.pack(fill=tk.BOTH, expand=True, pady=8)
        def do_generate():
            mode = var.get()
            start = start_var.get().strip()
            end = end_var.get().strip()
            c = self.conn.cursor()
            sql = "SELECT visit_date FROM visits WHERE patient_id=?"
            params = [pid]
            if start:
                sql += " AND visit_date>=?"; params.append(start)
            if end:
                sql += " AND visit_date<=?"; params.append(end)
            c.execute(sql, params)
            rows = [r[0] for r in c.fetchall()]
            counts = {}
            if mode == "يومية":
                for d in rows:
                    counts[d] = counts.get(d,0)+1
            elif mode == "أسبوعية":
                for d in rows:
                    try:
                        dt = datetime.datetime.fromisoformat(d)
                        year, week, _ = dt.isocalendar()
                        key = f"{year}-W{week}"
                        counts[key] = counts.get(key,0)+1
                    except Exception:
                        counts[d] = counts.get(d,0)+1
            else:
                for d in rows:
                    try:
                        dt = datetime.datetime.fromisoformat(d)
                        key = f"{dt.year}-{dt.month:02d}"
                        counts[key] = counts.get(key,0)+1
                    except Exception:
                        counts[d] = counts.get(d,0)+1
            result_txt.configure(state=tk.NORMAL); result_txt.delete("1.0", tk.END)
            total = 0
            for k in sorted(counts.keys(), reverse=True):
                result_txt.insert(tk.END, f"{k}: {counts[k]} مراجعة\n")
                total += counts[k]
            result_txt.insert(tk.END, f"\nإجمالي المراجعات: {total}\n")
            result_txt.configure(state=tk.DISABLED)
        self.make_button(frm, "إنشاء المحصلة", do_generate, style="primary").pack(anchor='e', pady=4)
        self.make_button(frm, "طباعة التقرير", lambda: self._print_text_widget_as_html(result_txt, title="محصلة المراجعات"), style="success").pack(anchor='e', pady=4)

    # ----------------- Excel import/export -----------------
    def export_to_excel(self):
        if not PANDAS_AVAILABLE:
            messagebox.showwarning("مطلوب مكتبة", "خاصية التصدير إلى إكسل تتطلب تثبيت pandas و openpyxl:\n\npip install pandas openpyxl")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
        if not path:
            return
        c = self.conn.cursor()
        c.execute("SELECT id,name,nickname,birth_info,birthplace,dob,father,mother,camp,battalion,chronic,allergies,previous_injuries,notes,created_at FROM patients")
        rows = c.fetchall()
        data = []
        for r in rows:
            pid, name, nick, birth_info, birthplace, dob, father, mother, camp, battalion, chronic, allergies, prev_inj, notes, created_at = r
            name_full = f"{name} | {nick}" if nick else (name or "")
            if not birth_info:
                binfo = ""
                if birthplace:
                    binfo = birthplace
                if dob:
                    binfo = f"{binfo} | {dob}" if binfo else dob
            else:
                binfo = birth_info
            data.append((pid, name_full, father, mother, binfo, camp, battalion, chronic, allergies, prev_inj, notes, created_at))
        cols = ["id","name_full","father","mother","birth_info","camp","battalion","chronic","allergies","previous_injuries","notes","created_at"]
        df = pd.DataFrame(data, columns=cols)
        try:
            df.to_excel(path, index=False)
            messagebox.showinfo("تم", f"تم تصدير البيانات إلى: {path}")
        except Exception as e:
            messagebox.showerror("خطأ", f"فشل التصدير: {e}")

    def import_from_excel(self):
        if not PANDAS_AVAILABLE:
            messagebox.showwarning("مطلوب مكتبة", "خاصية الاستيراد من إكسل تتطلب تثبيت pandas و openpyxl:\n\npip install pandas openpyxl")
            return
        path = filedialog.askopenfilename(filetypes=[("Excel files","*.xlsx;*.xls")])
        if not path: return
        try:
            df = pd.read_excel(path, dtype=str)
        except Exception as e:
            messagebox.showerror("خطأ", f"فشل قراءة الملف: {e}")
            return
        inserted = 0
        for _, row in df.iterrows():
            if 'name_full' in df.columns:
                combined = row.get('name_full', '') or ""
                name, nick = self._split_name_and_nickname(combined)
            else:
                name = row.get('name', '') or ""
                nick = row.get('nickname', '') or ""
            birth_info = row.get('birth_info', '') if 'birth_info' in df.columns else ""
            father = row.get('father', '') if 'father' in df.columns else ""
            mother = row.get('mother', '') if 'mother' in df.columns else ""
            camp = row.get('camp', '') if 'camp' in df.columns else ""
            battalion = row.get('battalion', '') if 'battalion' in df.columns else ""
            chronic = row.get('chronic', '') if 'chronic' in df.columns else ""
            allergies = row.get('allergies', '') if 'allergies' in df.columns else ""
            prev_inj = row.get('previous_injuries', '') if 'previous_injuries' in df.columns else ""
            notes = row.get('notes', '') if 'notes' in df.columns else ""
            created_at = datetime.datetime.utcnow().isoformat()
            c = self.conn.cursor()
            c.execute("""
                INSERT INTO patients (name,nickname,father,mother,birth_info,camp,battalion,chronic,allergies,previous_injuries,notes,created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (name, nick, father, mother, birth_info, camp, battalion, chronic, allergies, prev_inj, notes, created_at))
            inserted += 1
        self.conn.commit()
        messagebox.showinfo("استيراد", f"تم استيراد {inserted} عنصر.")
        self.load_filter_values()
        self.load_patients()

    # ----------------- autosize & grid -----------------
    def _autosize_treeview_columns(self, tree):
        font = tkfont.Font()
        for col in tree['columns']:
            header = tree.heading(col)['text']
            max_w = font.measure(header + "  ")
            for iid in tree.get_children():
                txt = str(tree.set(iid, col) or "")
                w = font.measure(txt + "  ")
                if w > max_w: max_w = w
            max_w += 16
            tree.column(col, width=max_w, minwidth=max_w, stretch=False)

    def _enforce_column_widths(self):
        self._autosize_treeview_columns(self.tree_visits)
        self.redraw_grid()

    def redraw_grid(self):
        try:
            tree = self.tree_visits
            canvas = self.grid_canvas
            canvas.delete("grid")
            width = tree.winfo_width()
            height = tree.winfo_height()
            if width <=0 or height<=0:
                return
            canvas.config(width=width, height=height)
            x = 0
            for col in tree['columns']:
                col_w = tree.column(col, 'width')
                try: col_w = int(col_w)
                except: col_w = 120
                x += col_w
                canvas.create_line(x, 0, x, height, fill="#0f1720", tags="grid")
            for iid in tree.get_children():
                b = tree.bbox(iid)
                if b:
                    _, y, _, h = b
                    canvas.create_line(0, y+h, width, y+h, fill="#0f1720", tags="grid")
        except Exception:
            pass

    # ----------------- طباعة HTML مساعدة -----------------
    def _export_html_and_open(self, html_body, title="طباعة"):
        try:
            html_page = f"""<!doctype html>
<html lang="ar">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<style>
body {{ background: #0b1220; color: #e6eef6; font-family: Tahoma, Arial, sans-serif; direction: rtl; padding: 20px; }}
.container {{ max-width: 1100px; margin: auto; }}
.header {{ text-align: center; margin-bottom: 10px; }}
.card {{ background: #071226; border: 1px solid #123; padding: 12px; margin-bottom: 10px; border-radius:6px; }}
pre {{ white-space: pre-wrap; word-wrap: break-word; font-family: Tahoma, Arial, sans-serif; }}
@media print {{
  body {{ background: #fff; color: #000; }}
  .card {{ background: #fff; border: none; }}
}}
</style>
</head>
<body>
<div class="container">
<div class="header"><h2>{html.escape(title)}</h2></div>
{html_body}
</div>
</body>
</html>
"""
            fd, path = tempfile.mkstemp(suffix=".html", text=True)
            os.close(fd)
            with open(path, "w", encoding="utf-8") as f:
                f.write(html_page)
            webbrowser.open_new_tab('file://' + os.path.abspath(path))
            return True
        except Exception as e:
            messagebox.showerror("طباعة", f"فشل إنشاء صفحة الطباعة: {e}")
            return False

    def _print_text_widget_as_html(self, txt_widget, title="طباعة"):
        content = txt_widget.get("1.0", tk.END).strip()
        if not content:
            messagebox.showinfo("طباعة", "لا يوجد محتوى للطباعة.")
            return
        escaped = html.escape(content)
        body = f"<div class='card'><pre>{escaped}</pre></div>"
        self._export_html_and_open(body, title=title)

    # ----------------- نوافذ مساعدة -----------------
    def _open_dialog_sized(self, title, w_ratio=0.78, h_ratio=0.78, min_w=820, min_h=580):
        geom = self.root.geometry()
        parts = geom.split('+')
        wh = parts[0]
        x = int(parts[1]) if len(parts) > 1 else self.root.winfo_x()
        y = int(parts[2]) if len(parts) > 2 else self.root.winfo_y()
        w_main, h_main = map(int, wh.split('x'))
        w = max(min_w, int(w_main * w_ratio))
        h = max(min_h, int(h_main * h_ratio))
        offset_x = x + max(20, (w_main - w)//2)
        offset_y = y + max(20, (h_main - h)//2)
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.transient(self.root)
        dlg.geometry(f"{w}x{h}+{offset_x}+{offset_y}")
        dlg.minsize(min_w, min_h)
        dlg.grab_set()
        return dlg

    def close(self):
        try:
            self.conn.close()
        except:
            pass
        self.root.quit()

# ----------------- تشغيل -----------------
def main():
    create_db_and_migrate()
    if USE_BOOTSTRAP:
        app = tb.Window(themename="darkly")
        clinic = ClinicApp(app)
        app.protocol("WM_DELETE_WINDOW", clinic.close)
        app.mainloop()
    else:
        root = tk.Tk()
        clinic = ClinicApp(root)
        root.protocol("WM_DELETE_WINDOW", clinic.close)
        root.mainloop()

if __name__ == "__main__":
    main()