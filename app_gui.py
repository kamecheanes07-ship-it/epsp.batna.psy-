# -*- coding: utf-8 -*-
"""
النسخة الاحترافية المتكاملة لتطبيق إحصائيات UDS - EPSP Batna
الميزات:
1. فحص وحفظ ملف واحد بدقة عالية مع حماية الاستبدال وتقرير الأخطاء.
2. فحص وحفظ عدة ملفات دفعة واحدة (Batch Mode).
3. لوحة متابعة الوحدات الـ 14 (1ER / 2EME / 3EME / ANNUEL).
"""

import sys
import os
os.environ.setdefault("HF_HUB_DISABLE_PROGRESS_BARS", "1")

class _NullStream:
    def write(self, _s):
        return 0
    def flush(self):
        pass
    def isatty(self):
        return False

if sys.stdout is None:
    sys.stdout = _NullStream()
if sys.stderr is None:
    sys.stderr = _NullStream()
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from bilan_validator import (
    validate_bilan_file,
    check_existing_save,
    save_and_aggregate,
    get_available_years,
    get_uds_dashboard_status,
    rebuild_all_aggregates,
    ValidationResult,
)
from psychologie_manager import (
    validate_psycho_file,
    check_existing_psycho_save,
    save_and_aggregate_psycho,
    get_base_psycho_dir,
    get_available_psycho_years,
    get_psycho_summary_rows,
    PsychoRecord,
)
from dss_manager import (
    DSS_TEMPLATE_NAME,
    validate_dss_file,
    check_existing_dss_save,
    save_and_aggregate_dss,
    get_base_dss_dir,
    get_available_dss_years,
    get_dss_dashboard_rows,
    DssValidationResult,
)
from cloud_sync import (
    DEFAULT_REPO_ID,
    get_stats_root,
    load_hf_config,
    save_hf_config,
    test_connection as hf_test_connection,
    list_cloud_files as hf_list_cloud_files,
    upload_entire_archive as hf_upload_archive,
    download_entire_archive as hf_download_archive,
    upload_custom_file as hf_upload_custom_file,
    download_cloud_file as hf_download_single,
    delete_cloud_file as hf_delete_single,
    snapshot_local_archive as hf_snapshot_local,
)
from bilan_validator import VALID_UDS_LIST
from analytics_engine import (
    collect_analytics_data,
    render_charts_to_pngs,
    export_analytics_pptx,
    list_archive_overview,
)
from ai_assistant import (
    DEFAULT_SPACE_URL,
    load_ai_config,
    save_ai_config,
    ask_genisi,
    get_current_datetime_context,
)
import tempfile
try:
    from PIL import Image, ImageTk
    _HAS_PIL = True
except Exception:
    _HAS_PIL = False


def resource_path(relative_path: str) -> str:
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


DEFAULT_TEMPLATE_NAME = "BILAN uds 2026-2027 nouveau .xlsx"


class BilanApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("نظام إحصائيات UDS الاحترافي - EPSP Batna")
        self.geometry("1160x740")
        self.minsize(1020, 640)
        self.configure(bg="#F4F7FA")
        self.geometry("1220x780")

        self.selected_file: str = ""
        self.last_result: ValidationResult | None = None
        self.template_path: str = resource_path(DEFAULT_TEMPLATE_NAME)
        self.batch_results: list[tuple[str, ValidationResult]] = []
        self.psycho_results: list[tuple[str, PsychoRecord]] = []
        self.dss_template_path: str = resource_path(DSS_TEMPLATE_NAME)
        self.dss_results: list[tuple[str, DssValidationResult]] = []
        self.cloud_cfg: dict = load_hf_config()
        self.cloud_files_all: list[str] = []
        self.cloud_busy: bool = False
        self._auto_sync_var = tk.BooleanVar(value=bool(self.cloud_cfg.get("auto_sync", True)))
        self._auto_sync_running: bool = False
        self._auto_sync_pending: bool = False
        self._local_archive_snap: dict = hf_snapshot_local()
        self.ai_cfg: dict = load_ai_config()
        self._analytics_stats: dict = {}
        self._chart_photo_refs: dict = {}
        self._chart_tmp_dir: str = tempfile.mkdtemp(prefix="bilan_charts_")
        self._ai_busy: bool = False
        self._last_ai_summary: str = ""

        self._setup_styles()
        self._build_ui()
        self.refresh_dashboard()
        self.refresh_psycho_summary()
        self.refresh_dss_dashboard()
        self.after(400, self.refresh_analytics_dashboard)
        self.after(12000, self._poll_local_archive_for_auto_sync)

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Treeview",
            font=("Segoe UI", 10),
            rowheight=32,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground="#1E293B",
            borderwidth=0,
        )
        style.map(
            "Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", "#0F2942")],
        )
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            background="#EDF2F7",
            foreground="#0F2942",
            relief="flat",
            padding=[8, 8],
        )
        style.map(
            "Treeview.Heading",
            background=[("active", "#E2E8F0")],
        )
        style.configure(
            "TNotebook",
            background="#FFFFFF",
            borderwidth=0,
            tabmargins=[10, 4, 10, 0],
        )
        style.configure(
            "TNotebook.Tab",
            font=("Segoe UI", 10, "bold"),
            padding=[14, 9],
            background="#FFFFFF",
            foreground="#475569",
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#EFF6FF"), ("active", "#F8FAFC")],
            foreground=[("selected", "#1D5B8A"), ("active", "#0F2942")],
        )

    def _build_ui(self):
        # الشريط العلوي الاحترافي
        header = tk.Frame(self, bg="#0F2942", height=66)
        header.pack(fill="x")
        header.pack_propagate(False)

        title_wrap = tk.Frame(header, bg="#0F2942")
        title_wrap.pack(side="right", padx=20, pady=10)
        tk.Label(
            title_wrap,
            text="نظام التحقق الذكي وتجميع إحصائيات UDS — EPSP Batna",
            font=("Segoe UI", 14, "bold"),
            bg="#0F2942",
            fg="#FFFFFF",
        ).pack(side="right")
        tk.Label(
            title_wrap,
            text="النسخة الاحترافية",
            font=("Segoe UI", 8, "bold"),
            bg="#1E3E5C",
            fg="#CBD5E1",
            padx=10,
            pady=3,
        ).pack(side="right", padx=(0, 12))

        tk.Button(
            header,
            text="📁 فتح مجلد الإحصائيات",
            font=("Segoe UI", 9, "bold"),
            bg="#1E3E5C",
            fg="#FFFFFF",
            activebackground="#29527A",
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.on_open_stats_folder,
        ).pack(side="left", padx=(16, 6), pady=15)

        self.lbl_hdr_sync = tk.Label(
            header,
            text="☁️ مزامنة تلقائية" if self._auto_sync_var.get() else "☁️ يدوي",
            font=("Segoe UI", 8, "bold"),
            bg="#0F766E" if self._auto_sync_var.get() else "#475569",
            fg="#FFFFFF",
            padx=10,
            pady=4,
        )
        self.lbl_hdr_sync.pack(side="left", padx=6, pady=18)

        tk.Button(
            header,
            text="📄 تغيير القالب الفارغ",
            font=("Segoe UI", 9, "bold"),
            bg="#17334E",
            fg="#E2E8F0",
            activebackground="#24486B",
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.on_select_template,
        ).pack(side="left", padx=4, pady=15)

        # شريط علوي أبيض خفيف للتبويبات
        accent_line = tk.Frame(self, bg="#1D5B8A", height=2)
        accent_line.pack(fill="x")

        # التبويبات الرئيسية
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=(8, 12))

        self.tab_single = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_batch = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_dash = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_psycho = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_dss = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_cloud = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_analytics = tk.Frame(self.notebook, bg="#F4F7FA")
        self.tab_ai = tk.Frame(self.notebook, bg="#F4F7FA")

        self.notebook.add(self.tab_single, text=" 🔍 ملف واحد UDS ")
        self.notebook.add(self.tab_batch, text=" 📚 عدة ملفات UDS ")
        self.notebook.add(self.tab_dash, text=" 📊 لوحة UDS (14) ")
        self.notebook.add(self.tab_psycho, text=" 🧠 Psychologie ")
        self.notebook.add(self.tab_dss, text=" 📋 DSS (4 فصول) ")
        self.notebook.add(self.tab_cloud, text=" ☁️ الأرشيف السحابي ")
        self.notebook.add(self.tab_analytics, text=" 📈 الإحصائيات والرسوم ")
        self.notebook.add(self.tab_ai, text=" 🤖 Genisi 5 Nexus ")

        self._build_single_tab()
        self._build_batch_tab()
        self._build_dash_tab()
        self._build_psycho_tab()
        self._build_dss_tab()
        self._build_cloud_tab()
        self._build_analytics_tab()
        self._build_ai_tab()

    # ==================== تبويب 1: ملف واحد ====================
    def _build_single_tab(self):
        ctrl = tk.Frame(self.tab_single, bg="#F4F7FA", pady=10, padx=10)
        ctrl.pack(fill="x")

        self.btn_select = tk.Button(
            ctrl,
            text="📂  اختيار ملف إكسل للتحقق",
            font=("Segoe UI", 11, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
            command=self.on_select_file,
        )
        self.btn_select.pack(side="right", padx=(8, 0))

        self.btn_save = tk.Button(
            ctrl,
            text="💾  حفظ الملف وتحديث المجاميع",
            font=("Segoe UI", 11, "bold"),
            bg="#0F766E",
            fg="white",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
            state="disabled",
            command=self.on_save_file,
        )
        self.btn_save.pack(side="right", padx=8)

        self.btn_copy_errors = tk.Button(
            ctrl,
            text="📋  نسخ تقرير الأخطاء",
            font=("Segoe UI", 10, "bold"),
            bg="#D97706",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            state="disabled",
            command=self.on_copy_errors,
        )
        self.btn_copy_errors.pack(side="right", padx=8)

        info_frame = tk.LabelFrame(
            self.tab_single,
            text=" معلومات الملف المحدد ",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            fg="#2D3748",
            padx=14,
            pady=8,
        )
        info_frame.pack(fill="x", padx=10, pady=(0, 8))

        self.lbl_file = tk.Label(info_frame, text="لم يتم اختيار ملف بعد", font=("Segoe UI", 10), bg="white", fg="#4A5568", anchor="e")
        self.lbl_file.pack(fill="x")

        meta_row = tk.Frame(info_frame, bg="white", pady=4)
        meta_row.pack(fill="x")
        tk.Label(meta_row, text="الوحدة (UDS):", font=("Segoe UI", 10, "bold"), bg="white", fg="#4A5568").pack(side="right")
        self.lbl_uds_val = tk.Label(meta_row, text="-", font=("Segoe UI", 10, "bold"), bg="white", fg="#1A202C")
        self.lbl_uds_val.pack(side="right", padx=(18, 6))

        tk.Label(meta_row, text="السنة:", font=("Segoe UI", 10, "bold"), bg="white", fg="#4A5568").pack(side="right")
        self.lbl_year_val = tk.Label(meta_row, text="-", font=("Segoe UI", 10, "bold"), bg="white", fg="#1A202C")
        self.lbl_year_val.pack(side="right", padx=(18, 6))

        tk.Label(meta_row, text="الفصل:", font=("Segoe UI", 10, "bold"), bg="white", fg="#4A5568").pack(side="right")
        self.lbl_trim_val = tk.Label(meta_row, text="-", font=("Segoe UI", 10, "bold"), bg="white", fg="#1A202C")
        self.lbl_trim_val.pack(side="right", padx=(18, 6))

        self.status_banner = tk.Label(
            self.tab_single,
            text="يرجى اختيار ملف إكسل للتحقق من صحته",
            font=("Segoe UI", 12, "bold"),
            bg="#E2E8F0",
            fg="#2D3748",
            pady=10,
        )
        self.status_banner.pack(fill="x", padx=10, pady=(0, 8))

        tbl_frame = tk.Frame(self.tab_single, bg="#F4F7FA")
        tbl_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.tree = ttk.Treeview(tbl_frame, columns=("message", "cell", "sheet"), show="headings")
        self.tree.heading("sheet", text="الورقة (Sheet)")
        self.tree.heading("cell", text="الخلية")
        self.tree.heading("message", text="تفاصيل الخطأ (انقر مرتين لعرض النص كاملاً)")
        self.tree.column("sheet", width=170, anchor="center")
        self.tree.column("cell", width=95, anchor="center")
        self.tree.column("message", width=680, anchor="e")
        self.tree.bind("<Double-1>", self.on_error_double_click)

        vsb = ttk.Scrollbar(tbl_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    # ==================== تبويب 2: عدة ملفات دفعة واحدة ====================
    def _build_batch_tab(self):
        ctrl = tk.Frame(self.tab_batch, bg="#F4F7FA", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Button(
            ctrl,
            text="📂  اختيار عدة ملفات إكسل معاً",
            font=("Segoe UI", 11, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2",
            command=self.on_batch_select,
        ).pack(side="right", padx=(8, 0))

        self.btn_batch_save = tk.Button(
            ctrl,
            text="💾  حفظ جميع الملفات السليمة دفعة واحدة",
            font=("Segoe UI", 11, "bold"),
            bg="#0F766E",
            fg="white",
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2",
            state="disabled",
            command=self.on_batch_save_all,
        )
        self.btn_batch_save.pack(side="right", padx=8)

        self.lbl_batch_summary = tk.Label(
            self.tab_batch,
            text="اختر عدة ملفات UDS لفحصها جميعاً في لحظة واحدة",
            font=("Segoe UI", 11, "bold"),
            bg="#E2E8F0",
            fg="#2D3748",
            pady=8,
        )
        self.lbl_batch_summary.pack(fill="x", padx=10, pady=(0, 8))

        tbl_frame = tk.Frame(self.tab_batch, bg="#F4F7FA")
        tbl_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.batch_tree = ttk.Treeview(tbl_frame, columns=("status", "trim", "uds", "file"), show="headings")
        self.batch_tree.heading("file", text="اسم الملف")
        self.batch_tree.heading("uds", text="الوحدة (UDS)")
        self.batch_tree.heading("trim", text="الفصل")
        self.batch_tree.heading("status", text="الحالة")
        self.batch_tree.column("file", width=260, anchor="e")
        self.batch_tree.column("uds", width=290, anchor="e")
        self.batch_tree.column("trim", width=140, anchor="center")
        self.batch_tree.column("status", width=220, anchor="center")
        self.batch_tree.tag_configure("ok", background="#E6FFFA")
        self.batch_tree.tag_configure("err", background="#FFF5F5")
        self.batch_tree.tag_configure("empty", background="#EBF8FF")
        self.batch_tree.bind("<Double-1>", self.on_batch_double_click)

        vsb = ttk.Scrollbar(tbl_frame, orient="vertical", command=self.batch_tree.yview)
        self.batch_tree.configure(yscrollcommand=vsb.set)
        self.batch_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    # ==================== تبويب 3: لوحة متابعة الوحدات الـ 14 ====================
    def _build_dash_tab(self):
        ctrl = tk.Frame(self.tab_dash, bg="#F4F7FA", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Label(ctrl, text="السنة الدراسية:", font=("Segoe UI", 11, "bold"), bg="#F4F7FA").pack(side="right", padx=(6, 0))
        self.year_var = tk.StringVar(value="2026-2027")
        self.cmb_year = ttk.Combobox(ctrl, textvariable=self.year_var, values=get_available_years(), state="readonly", width=14, font=("Segoe UI", 10))
        self.cmb_year.pack(side="right", padx=8)
        self.cmb_year.bind("<<ComboboxSelected>>", lambda _e: self.refresh_dashboard())

        tk.Button(
            ctrl,
            text="🔄  تحديث اللوحة",
            font=("Segoe UI", 10, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.refresh_dashboard,
        ).pack(side="right", padx=8)

        tk.Button(
            ctrl,
            text="🔧  إصلاح وإعادة توليد كل ملفات الأرشيف (بدون إعادة إدخال)",
            font=("Segoe UI", 10, "bold"),
            bg="#D97706",
            fg="white",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.on_rebuild_all_archives,
        ).pack(side="left", padx=8)

        self.lbl_dash_stats = tk.Label(
            self.tab_dash,
            text="",
            font=("Segoe UI", 11, "bold"),
            bg="#EDF2F7",
            fg="#0F2942",
            pady=8,
        )
        self.lbl_dash_stats.pack(fill="x", padx=10, pady=(0, 8))

        tbl_frame = tk.Frame(self.tab_dash, bg="#F4F7FA")
        tbl_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.dash_tree = ttk.Treeview(tbl_frame, columns=("ann", "t3", "t2", "t1", "uds"), show="headings")
        self.dash_tree.heading("uds", text="وحدة الكشف والمتابعة (UDS)")
        self.dash_tree.heading("t1", text="الفصل 1")
        self.dash_tree.heading("t2", text="الفصل 2")
        self.dash_tree.heading("t3", text="الفصل 3")
        self.dash_tree.heading("ann", text="السنوي (ANNUEL)")
        self.dash_tree.column("uds", width=420, anchor="e")
        self.dash_tree.column("t1", width=120, anchor="center")
        self.dash_tree.column("t2", width=120, anchor="center")
        self.dash_tree.column("t3", width=120, anchor="center")
        self.dash_tree.column("ann", width=140, anchor="center")

        vsb = ttk.Scrollbar(tbl_frame, orient="vertical", command=self.dash_tree.yview)
        self.dash_tree.configure(yscrollcommand=vsb.set)
        self.dash_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    # ==================== الأحداث والمنطق ====================
    def on_error_double_click(self, _event):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], "values")
        if vals:
            messagebox.showinfo(f"تفاصيل الخطأ - {vals[2]} ({vals[1]})", f"الورقة: {vals[2]}\nالخلية: {vals[1]}\n\n{vals[0]}")

    def on_copy_errors(self):
        if not self.last_result or not self.last_result.errors:
            return
        lines = [
            f"تقرير أخطاء ملف: {os.path.basename(self.selected_file)}",
            f"UDS: {self.last_result.uds or '-'} | السنة: {self.last_result.annee or '-'} | الفصل: {self.last_result.trimestre or '-'}",
            "-" * 50,
        ]
        for idx, e in enumerate(self.last_result.errors, start=1):
            lines.append(f"{idx}. [{e.sheet} | {e.cell}] {e.message}")
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        messagebox.showinfo("تم النسخ", "تم نسخ تقرير الأخطاء كاملاً إلى الحافظة.")

    def on_select_template(self):
        path = filedialog.askopenfilename(title="اختر ملف القالب الفارغ المعتمد", filetypes=[("Excel Files", "*.xlsx")])
        if path:
            self.template_path = path
            messagebox.showinfo("تم", f"تم تحديد القالب الفارغ:\n{os.path.basename(path)}")

    def on_select_file(self):
        path = filedialog.askopenfilename(title="اختر ملف الإحصائيات للتحقق", filetypes=[("Excel Files", "*.xlsx")])
        if not path:
            return
        self.selected_file = path
        self.lbl_file.config(text=f"الملف: {path}")
        for item in self.tree.get_children():
            self.tree.delete(item)

        res = validate_bilan_file(path)
        self.last_result = res
        self.lbl_uds_val.config(text=res.uds or "-")
        self.lbl_year_val.config(text=res.annee or "-")
        self.lbl_trim_val.config(text=res.trimestre or "-")

        if res.is_empty_file:
            self.status_banner.config(
                text="ℹ️  هذا هو القالب الفارغ (جميع الدوال سليمة، لكنه غير مملوء بالإحصائيات بعد — لا يُحفظ قبل ملئه)",
                bg="#BEE3F8", fg="#2A4365",
            )
            self.btn_save.config(state="disabled")
            self.btn_copy_errors.config(state="disabled")
            return

        if res.is_valid:
            existing = check_existing_save(res)
            if existing:
                self.status_banner.config(
                    text="✅  الملف سليم — تنبيه: يوجد ملف محفوظ مسبقاً لهذه الوحدة وهذا الفصل",
                    bg="#FEFCBF", fg="#744210",
                )
            else:
                self.status_banner.config(
                    text="✅  الملف سليم — جميع الدوال وقواعد التحقق صحيحة، يمكنك الحفظ الآن",
                    bg="#C6F6D5", fg="#22543D",
                )
            self.btn_save.config(state="normal")
            self.btn_copy_errors.config(state="disabled")
        else:
            self.status_banner.config(text=f"❌  الملف خاطئ — تم العثور على {len(res.errors)} خطأ", bg="#FED7D7", fg="#742A2A")
            self.btn_save.config(state="disabled")
            self.btn_copy_errors.config(state="normal")
            for err in res.errors:
                self.tree.insert("", "end", values=(err.message, err.cell, err.sheet))

    def on_save_file(self):
        if not self.selected_file or not self.last_result or not self.last_result.is_valid:
            return
        if not os.path.isfile(self.template_path):
            messagebox.showerror("خطأ", f"ملف القالب الفارغ غير موجود:\n{self.template_path}")
            return

        add_alongside = False
        existing = check_existing_save(self.last_result)
        if existing:
            ans = messagebox.askyesnocancel(
                "يوجد ملف لنفس الوحدة والفصل",
                f"يوجد حالياً ({existing['count']}) ملف محفوظ لهذه الوحدة ({self.last_result.uds})\n"
                f"في الفصل ({self.last_result.trimestre}) للسنة ({self.last_result.annee}).\n"
                f"آخر حفظ: {existing['modified_at']}\n\n"
                "هل تريد إضافة هذا الملف بجانب الملف الموجود؟\n\n"
                "• نعم (Yes): إضافة الملف بجانب الملف القديم وجمع القيم معاً (طبيب/مختص ثانٍ).\n"
                "• لا (No): استبدال الملف القديم بهذا الملف الجديد.\n"
                "• إلغاء (Cancel): إلغاء الحفظ.",
            )
            if ans is None:
                return
            add_alongside = bool(ans)

        try:
            out = save_and_aggregate(
                self.selected_file,
                self.template_path,
                allow_overwrite=True,
                add_alongside=add_alongside,
            )
            messagebox.showinfo(
                "تم الحفظ بنجاح",
                f"تم حفظ الملف وتحديث المجاميع!\n\n"
                f"• ملف الوحدة: {out['uds_trim_file']}\n"
                f"{('• مجموع ملفات الوحدة (Total): ' + str(out['uds_trim_total_file']) + chr(10)) if out.get('uds_trim_total_file') else ''}"
                f"• السنوي للوحدة ({out['uds_trims_count']} فصل): {out['uds_annuel_file']}\n"
                f"• EPSP Batna للفصل ({out['uds_count_in_trim']} وحدة): {out['epsp_trim_file']}\n"
                f"• EPSP Batna السنوي ({out['uds_count_in_annuel']} وحدة): {out['epsp_annuel_file']}",
            )
            self.status_banner.config(text="✅  تم الحفظ وتحديث المجاميع بنجاح", bg="#C6F6D5", fg="#22543D")
            self.refresh_dashboard()
            self._trigger_auto_cloud_sync("حفظ ملف UDS")
        except Exception as e:
            messagebox.showerror("خطأ أثناء الحفظ", str(e))

    def on_batch_select(self):
        paths = filedialog.askopenfilenames(title="اختر ملفات الإحصائيات", filetypes=[("Excel Files", "*.xlsx")])
        if not paths:
            return
        for item in self.batch_tree.get_children():
            self.batch_tree.delete(item)
        self.batch_results = []

        valid_cnt, err_cnt, empty_cnt = 0, 0, 0
        for p in paths:
            res = validate_bilan_file(p)
            self.batch_results.append((p, res))
            fname = os.path.basename(p)
            if res.is_empty_file:
                empty_cnt += 1
                status, tag = "ℹ️ قالب فارغ", "empty"
            elif res.is_valid:
                valid_cnt += 1
                status, tag = "✅ سليم (جاهز للحفظ)", "ok"
            else:
                err_cnt += 1
                status, tag = f"❌ خاطئ ({len(res.errors)} أخطاء)", "err"
            self.batch_tree.insert("", "end", values=(status, res.trimestre or "-", res.uds or "-", fname), tags=(tag,))

        self.lbl_batch_summary.config(
            text=f"الإجمالي: {len(paths)} ملف  |  ✅ سليم: {valid_cnt}  |  ❌ خاطئ: {err_cnt}  |  ℹ️ فارغ: {empty_cnt}"
        )
        self.btn_batch_save.config(state="normal" if valid_cnt > 0 else "disabled")

    def on_batch_double_click(self, _event):
        sel = self.batch_tree.selection()
        if not sel:
            return
        idx = self.batch_tree.index(sel[0])
        p, res = self.batch_results[idx]
        if res.is_empty_file:
            messagebox.showinfo(os.path.basename(p), "هذا الملف هو القالب الفارغ (لا يحتوي على أرقام إحصائية بعد).")
        elif res.is_valid:
            messagebox.showinfo(os.path.basename(p), "✅ الملف سليم 100% وجاهز للحفظ.")
        else:
            msg = "\n".join(f"• [{e.sheet} | {e.cell}] {e.message}" for e in res.errors[:15])
            if len(res.errors) > 15:
                msg += f"\n... و {len(res.errors) - 15} أخطاء أخرى."
            messagebox.showwarning(f"أخطاء {os.path.basename(p)}", msg)

    def on_batch_save_all(self):
        valid_items = [(p, r) for p, r in self.batch_results if r.is_valid]
        if not valid_items:
            return
        seen_keys = set()
        has_intra_dup = False
        for _p, r in valid_items:
            k = (r.uds, r.annee, r.trimestre)
            if k in seen_keys:
                has_intra_dup = True
                break
            seen_keys.add(k)
        has_dup = has_intra_dup or any(check_existing_save(r) is not None for _p, r in valid_items)
        add_alongside = False
        if has_dup:
            ans = messagebox.askyesnocancel(
                "ملفات لنفس الوحدة والفصل",
                f"سيتم حفظ {len(valid_items)} ملفاً، وبعضها يخص وحدة وفصلاً لديه ملف محفوظ مسبقاً.\n\n"
                "هل تريد إضافة الملفات الجديدة بجانب الملفات الموجودة؟\n\n"
                "• نعم (Yes): إضافة بجانب القديم وجمع القيم معاً.\n"
                "• لا (No): استبدال القديم بالجديد.\n"
                "• إلغاء (Cancel): إلغاء الحفظ.",
            )
            if ans is None:
                return
            add_alongside = bool(ans)
        else:
            ok = messagebox.askyesno("تأكيد الحفظ الجماعي", f"هل تريد حفظ {len(valid_items)} ملفاً سليماً وتحديث جميع مجاميع EPSP Batna؟")
            if not ok:
                return
        saved = 0
        for p, _r in valid_items:
            save_and_aggregate(p, self.template_path, allow_overwrite=True, add_alongside=add_alongside)
            saved += 1
        self.refresh_dashboard()
        self._trigger_auto_cloud_sync("حفظ جماعي UDS")
        messagebox.showinfo("تم الحفظ الجماعي", f"تم حفظ {saved} ملفاً سليماً وتحديث المجاميع السنوية ومجاميع EPSP Batna بنجاح!")

    def refresh_dashboard(self):
        years = get_available_years()
        self.cmb_year["values"] = years
        if self.year_var.get() not in years and years:
            self.year_var.set(years[0])

        for item in self.dash_tree.get_children():
            self.dash_tree.delete(item)

        rows = get_uds_dashboard_status(self.year_var.get())
        c1 = sum(1 for r in rows if "✅" in r["1ER TRIMESTRE"])
        c2 = sum(1 for r in rows if "✅" in r["2EME TRIMESTRE"])
        c3 = sum(1 for r in rows if "✅" in r["3EME TRIMESTRE"])
        ca = sum(1 for r in rows if "✅" in r["ANNUEL"])
        self.lbl_dash_stats.config(
            text=f"السنة {self.year_var.get()}  —  الفصل 1: {c1}/14  |  الفصل 2: {c2}/14  |  الفصل 3: {c3}/14  |  السنوي: {ca}/14"
        )
        for r in rows:
            self.dash_tree.insert("", "end", values=(r["ANNUEL"], r["3EME TRIMESTRE"], r["2EME TRIMESTRE"], r["1ER TRIMESTRE"], r["uds"]))


    def on_rebuild_all_archives(self):
        if not os.path.isfile(self.template_path):
            messagebox.showerror("خطأ", f"ملف القالب الفارغ غير موجود:\n{self.template_path}")
            return
        ok = messagebox.askyesno(
            "تأكيد الإصلاح التلقائي للأرشيف",
            "سيقوم التطبيق بإعادة توليد جميع ملفات (UDS ANNUEL) و (EPSP Batna) "
            "من الملفات الفصلية المؤرشفة حالياً دون حذف أو إعادة إدخال أي ملف.\n\n"
            "يرجى التأكد من إغلاق أي ملف إكسل مفتوح ثم اضغط نعم (Yes).",
        )
        if not ok:
            return
        try:
            res = rebuild_all_aggregates(self.template_path)
            self.refresh_dashboard()
            messagebox.showinfo(
                "تم الإصلاح بنجاح",
                f"تمت إعادة توليد الملفات المجمّعة بشكل سليم تماماً!\n\n"
                f"• السنوات: {res['years']}\n"
                f"• ملفات UDS ANNUEL المصلحة: {res['uds_annuel']}\n"
                f"• ملفات EPSP Batna الفصلية المصلحة: {res['epsp_trim']}\n"
                f"• ملفات EPSP Batna السنوية المصلحة: {res['epsp_annuel']}",
            )
        except PermissionError as exc:
            messagebox.showerror(
                "ملف مفتوح",
                f"أغلق جميع ملفات إكسل المفتوحة ثم أعد الضغط على زر الإصلاح.\n\n{exc}",
            )
        except Exception as exc:
            messagebox.showerror("خطأ أثناء الإصلاح", str(exc))

    def on_open_stats_folder(self):
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        base_dir = os.path.join(desktop, "cordinatrice statistics")
        os.makedirs(base_dir, exist_ok=True)
        if sys.platform.startswith("win"):
            os.startfile(base_dir)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", base_dir])
        else:
            subprocess.Popen(["xdg-open", base_dir])



    # ==================== تبويب 4: إحصائيات الاستشارة النفسية ====================
    def _build_psycho_tab(self):
        ctrl = tk.Frame(self.tab_psycho, bg="#F4F7FA", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Button(
            ctrl,
            text="📂  اختيار ملف/ملفات الاستشارة النفسية",
            font=("Segoe UI", 11, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            command=self.on_psycho_select,
        ).pack(side="right", padx=(6, 0))

        self.btn_psycho_save = tk.Button(
            ctrl,
            text="💾  حفظ وتحديث MENSUEL و SEMESTRIEL",
            font=("Segoe UI", 11, "bold"),
            bg="#0F766E",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            state="disabled",
            command=self.on_psycho_save,
        )
        self.btn_psycho_save.pack(side="right", padx=6)

        tk.Button(
            ctrl,
            text="📁  فتح مجلد Psychologie",
            font=("Segoe UI", 10, "bold"),
            bg="#4A5568",
            fg="white",
            relief="flat",
            padx=12,
            pady=8,
            cursor="hand2",
            command=self.on_open_psycho_folder,
        ).pack(side="left", padx=4)

        self.lbl_psycho_banner = tk.Label(
            self.tab_psycho,
            text="اختر ملفاً أو عدة ملفات من نوع (ACIVITE DE CONSULTATION PSYCHOLOGIQUE) للتحقق وحفظها تلقائياً داخل cordinatrice statistics",
            font=("Segoe UI", 11, "bold"),
            bg="#E2E8F0",
            fg="#2D3748",
            pady=8,
        )
        self.lbl_psycho_banner.pack(fill="x", padx=10, pady=(0, 6))

        # جدول الملفات المحددة للفحص
        check_frame = tk.LabelFrame(
            self.tab_psycho,
            text=" الملفات المختارة للتحقق (انقر مرتين على أي ملف لعرض التفاصيل أو الأخطاء) ",
            font=("Segoe UI", 10, "bold"),
            bg="#F4F7FA",
            fg="#2D3748",
            padx=6,
            pady=4,
        )
        check_frame.pack(fill="both", expand=True, padx=10, pady=(0, 6))

        self.psycho_tree = ttk.Treeview(
            check_frame,
            columns=("status", "entretient", "total", "year", "month", "unit", "file"),
            show="headings",
            height=6,
        )
        self.psycho_tree.heading("file", text="اسم الملف")
        self.psycho_tree.heading("unit", text="الوحدة (ETABLISEMENT)")
        self.psycho_tree.heading("month", text="الشهر")
        self.psycho_tree.heading("year", text="السنة")
        self.psycho_tree.heading("total", text="TOTAL")
        self.psycho_tree.heading("entretient", text="ENTRETIENT")
        self.psycho_tree.heading("status", text="الحالة")
        self.psycho_tree.column("file", width=180, anchor="e")
        self.psycho_tree.column("unit", width=220, anchor="e")
        self.psycho_tree.column("month", width=90, anchor="center")
        self.psycho_tree.column("year", width=70, anchor="center")
        self.psycho_tree.column("total", width=75, anchor="center")
        self.psycho_tree.column("entretient", width=95, anchor="center")
        self.psycho_tree.column("status", width=190, anchor="center")
        self.psycho_tree.tag_configure("ok", background="#E6FFFA")
        self.psycho_tree.tag_configure("err", background="#FFF5F5")
        self.psycho_tree.tag_configure("dup", background="#FEFCBF")
        self.psycho_tree.bind("<Double-1>", self.on_psycho_double_click)

        ps_vsb = ttk.Scrollbar(check_frame, orient="vertical", command=self.psycho_tree.yview)
        self.psycho_tree.configure(yscrollcommand=ps_vsb.set)
        self.psycho_tree.pack(side="left", fill="both", expand=True)
        ps_vsb.pack(side="right", fill="y")

        # جدول متابعة الملفات المحفوظة
        saved_frame = tk.LabelFrame(
            self.tab_psycho,
            text=" الملفات المحفوظة في مجلد الاستشارة النفسية ",
            font=("Segoe UI", 10, "bold"),
            bg="#F4F7FA",
            fg="#2D3748",
            padx=6,
            pady=4,
        )
        saved_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        s_ctrl = tk.Frame(saved_frame, bg="#F4F7FA", pady=4)
        s_ctrl.pack(fill="x")
        tk.Label(s_ctrl, text="السنة:", font=("Segoe UI", 10, "bold"), bg="#F4F7FA").pack(side="right", padx=(6, 0))
        self.psycho_year_var = tk.StringVar(value="2026")
        self.cmb_psycho_year = ttk.Combobox(
            s_ctrl,
            textvariable=self.psycho_year_var,
            values=get_available_psycho_years(),
            state="readonly",
            width=10,
            font=("Segoe UI", 10),
        )
        self.cmb_psycho_year.pack(side="right", padx=6)
        self.cmb_psycho_year.bind("<<ComboboxSelected>>", lambda _e: self.refresh_psycho_summary())

        tk.Button(
            s_ctrl,
            text="🔄 تحديث",
            font=("Segoe UI", 9, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.refresh_psycho_summary,
        ).pack(side="right", padx=6)

        self.psycho_saved_tree = ttk.Treeview(
            saved_frame,
            columns=("orientation", "tests", "relaxation", "entretient", "total", "adulte", "enfant", "unit", "month"),
            show="headings",
            height=6,
        )
        self.psycho_saved_tree.heading("month", text="الشهر")
        self.psycho_saved_tree.heading("unit", text="الوحدة")
        self.psycho_saved_tree.heading("enfant", text="ENFANT")
        self.psycho_saved_tree.heading("adulte", text="ADULTE")
        self.psycho_saved_tree.heading("total", text="TOTAL")
        self.psycho_saved_tree.heading("entretient", text="ENTRETIENT")
        self.psycho_saved_tree.heading("relaxation", text="RELAX.")
        self.psycho_saved_tree.heading("tests", text="TESTS")
        self.psycho_saved_tree.heading("orientation", text="ORIENT.")
        self.psycho_saved_tree.column("month", width=95, anchor="center")
        self.psycho_saved_tree.column("unit", width=250, anchor="e")
        for col_k in ("enfant", "adulte", "total", "entretient", "relaxation", "tests", "orientation"):
            self.psycho_saved_tree.column(col_k, width=82, anchor="center")

        sv_vsb = ttk.Scrollbar(saved_frame, orient="vertical", command=self.psycho_saved_tree.yview)
        self.psycho_saved_tree.configure(yscrollcommand=sv_vsb.set)
        self.psycho_saved_tree.pack(side="left", fill="both", expand=True)
        sv_vsb.pack(side="right", fill="y")

    def on_psycho_select(self):
        paths = filedialog.askopenfilenames(
            title="اختر ملف أو عدة ملفات للاستشارة النفسية",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if not paths:
            return
        for item in self.psycho_tree.get_children():
            self.psycho_tree.delete(item)
        self.psycho_results = []

        valid_cnt, err_cnt, dup_cnt = 0, 0, 0
        for p in paths:
            rec = validate_psycho_file(p)
            self.psycho_results.append((p, rec))
            fname = os.path.basename(p)
            if rec.is_valid:
                existing = check_existing_psycho_save(rec)
                valid_cnt += 1
                if existing:
                    dup_cnt += 1
                    status, tag = "⚠️ سليم (يوجد ملف سابق)", "dup"
                else:
                    status, tag = "✅ سليم وجاهز للحفظ", "ok"
            else:
                err_cnt += 1
                status, tag = f"❌ خاطئ ({len(rec.errors)} خطأ)", "err"

            self.psycho_tree.insert(
                "",
                "end",
                values=(
                    status,
                    rec.entretient,
                    rec.total,
                    rec.annee or "-",
                    rec.mois or "-",
                    rec.etablissement or "-",
                    fname,
                ),
                tags=(tag,),
            )

        self.lbl_psycho_banner.config(
            text=f"الإجمالي: {len(paths)}  |  ✅ سليم: {valid_cnt} (مكرر: {dup_cnt})  |  ❌ خاطئ: {err_cnt}",
            bg="#C6F6D5" if err_cnt == 0 and valid_cnt > 0 else ("#FED7D7" if valid_cnt == 0 else "#FEFCBF"),
            fg="#1A202C",
        )
        self.btn_psycho_save.config(state="normal" if valid_cnt > 0 else "disabled")

    def on_psycho_double_click(self, _event):
        sel = self.psycho_tree.selection()
        if not sel:
            return
        idx = self.psycho_tree.index(sel[0])
        p, rec = self.psycho_results[idx]
        if rec.is_valid:
            messagebox.showinfo(
                os.path.basename(p),
                f"✅ الملف سليم 100%\n\n"
                f"الوحدة: {rec.etablissement}\n"
                f"الشهر: {rec.mois} | السنة: {rec.annee}\n"
                f"ENFANT: {rec.enfant} | ADULTE: {rec.adulte} | TOTAL: {rec.total}\n"
                f"ENTRETIENT CLINIQUE: {rec.entretient}",
            )
        else:
            msg = "\n".join(f"• [{e.cell}] {e.message}" for e in rec.errors)
            messagebox.showwarning(f"أخطاء {os.path.basename(p)}", msg)

    def on_psycho_save(self):
        valid_items = [(p, r) for p, r in self.psycho_results if r.is_valid]
        if not valid_items:
            return
        ok = messagebox.askyesno(
            "تأكيد الحفظ والتجميع",
            f"هل تريد حفظ {len(valid_items)} ملفاً سليماً وتحديث ملفات GLOBAL و SEMESTRIEL تلقائياً؟",
        )
        if not ok:
            return

        try:
            last_out = None
            saved_count = 0
            total_created = 0
            seen_keys = set()
            for p, r in valid_items:
                key = (r.annee, r.mois, r.etablissement)
                existing = check_existing_psycho_save(r)
                keep_both = False
                if existing or key in seen_keys:
                    cnt = existing["count"] if existing else 1
                    ans = messagebox.askyesnocancel(
                        "ملف مكرر لنفس الوحدة والشهر",
                        f"يوجد بالفعل ملف ({cnt}) للوحدة:\n{r.etablissement}\nالشهر: {r.mois} — السنة: {r.annee}\n\n"
                        "• نعم (Yes): الاحتفاظ بالملفين معاً وجمعهما (مع إنشاء ملف Total.xlsx)\n"
                        "• لا (No): استبدال الملف القديم بالملف الجديد\n"
                        "• إلغاء (Cancel): تخطي هذا الملف",
                    )
                    if ans is None:
                        continue
                    keep_both = bool(ans)
                last_out = save_and_aggregate_psycho(p, keep_both=keep_both)
                seen_keys.add(key)
                saved_count += 1
                if last_out.get("unit_total_file"):
                    total_created += 1

            if last_out:
                self.psycho_year_var.set(last_out["annee"])
            self.refresh_psycho_summary()
            if saved_count > 0:
                self._trigger_auto_cloud_sync("حفظ ملف Psychologie")
            extra = f" (وتم إنشاء/تحديث {total_created} ملف Total)" if total_created else ""
            self.lbl_psycho_banner.config(
                text=f"✅ تم حفظ {saved_count} ملفاً{extra} وتحديث MENSUEL و GLOBAL و SEMESTRIEL",
                bg="#C6F6D5",
                fg="#22543D",
            )
            messagebox.showinfo(
                "تم الحفظ بنجاح",
                f"تم حفظ {saved_count} ملفاً{extra} وتحديث جميع المجاميع تلقائياً داخل:\n{get_base_psycho_dir()}",
            )
        except PermissionError as exc:
            messagebox.showerror(
                "الملف مفتوح في Excel",
                f"تعذّر الحفظ لأن أحد ملفات الإكسل مفتوح حالياً. يرجى إغلاق الملفات المفتوحة ثم المحاولة مجدداً.\n\n{exc}",
            )
        except Exception as exc:
            messagebox.showerror("خطأ أثناء الحفظ", str(exc))

    def refresh_psycho_summary(self):
        years = get_available_psycho_years()
        self.cmb_psycho_year["values"] = years
        if self.psycho_year_var.get() not in years and years:
            self.psycho_year_var.set(years[0])
        for item in self.psycho_saved_tree.get_children():
            self.psycho_saved_tree.delete(item)
        for row in get_psycho_summary_rows(self.psycho_year_var.get()):
            self.psycho_saved_tree.insert(
                "",
                "end",
                values=(
                    row["orientation"],
                    row["tests"],
                    row["relaxation"],
                    row["entretient"],
                    row["total"],
                    row["adulte"],
                    row["enfant"],
                    row["unit"],
                    row["mois"],
                ),
            )

    def on_open_psycho_folder(self):
        base_dir = get_base_psycho_dir()
        os.makedirs(base_dir, exist_ok=True)
        if sys.platform.startswith("win"):
            os.startfile(base_dir)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", base_dir])
        else:
            subprocess.Popen(["xdg-open", base_dir])



    # ==================== تبويب 5: أنشطة DSS (4 فصول + سنوي) ====================
    def _build_dss_tab(self):
        ctrl = tk.Frame(self.tab_dss, bg="#F4F7FA", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Button(
            ctrl,
            text="📂  اختيار ملف/ملفات DSS (4 فصول)",
            font=("Segoe UI", 11, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            command=self.on_dss_select,
        ).pack(side="right", padx=(6, 0))

        self.btn_dss_save = tk.Button(
            ctrl,
            text="💾  حفظ وتحديث الفصول و ANNUEL و EPSP Batna",
            font=("Segoe UI", 11, "bold"),
            bg="#0F766E",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            state="disabled",
            command=self.on_dss_save,
        )
        self.btn_dss_save.pack(side="right", padx=6)

        tk.Button(
            ctrl,
            text="📁  فتح مجلد DSS",
            font=("Segoe UI", 10, "bold"),
            bg="#4A5568",
            fg="white",
            relief="flat",
            padx=12,
            pady=8,
            cursor="hand2",
            command=self.on_open_dss_folder,
        ).pack(side="left", padx=4)

        self.lbl_dss_banner = tk.Label(
            self.tab_dss,
            text="اختر ملفاً أو عدة ملفات (bilan des activites dss) للتحقق وحفظها مستقلة بأربع فصول وسنوي",
            font=("Segoe UI", 11, "bold"),
            bg="#E2E8F0",
            fg="#2D3748",
            pady=8,
        )
        self.lbl_dss_banner.pack(fill="x", padx=10, pady=(0, 6))

        check_frame = tk.LabelFrame(
            self.tab_dss,
            text=" الملفات المختارة للتحقق (انقر مرتين لعرض التفاصيل أو الأخطاء) ",
            font=("Segoe UI", 10, "bold"),
            bg="#F4F7FA",
            fg="#2D3748",
            padx=6,
            pady=4,
        )
        check_frame.pack(fill="both", expand=True, padx=10, pady=(0, 6))

        self.dss_tree = ttk.Treeview(
            check_frame,
            columns=("status", "year", "trim", "unit", "file"),
            show="headings",
            height=5,
        )
        self.dss_tree.heading("file", text="اسم الملف")
        self.dss_tree.heading("unit", text="الوحدة (Structure)")
        self.dss_tree.heading("trim", text="الفصل")
        self.dss_tree.heading("year", text="السنة")
        self.dss_tree.heading("status", text="الحالة")
        self.dss_tree.column("file", width=220, anchor="e")
        self.dss_tree.column("unit", width=250, anchor="e")
        self.dss_tree.column("trim", width=130, anchor="center")
        self.dss_tree.column("year", width=80, anchor="center")
        self.dss_tree.column("status", width=220, anchor="center")
        self.dss_tree.tag_configure("ok", background="#E6FFFA")
        self.dss_tree.tag_configure("err", background="#FFF5F5")
        self.dss_tree.tag_configure("dup", background="#FEFCBF")
        self.dss_tree.tag_configure("empty", background="#EBF8FF")
        self.dss_tree.bind("<Double-1>", self.on_dss_double_click)

        ds_vsb = ttk.Scrollbar(check_frame, orient="vertical", command=self.dss_tree.yview)
        self.dss_tree.configure(yscrollcommand=ds_vsb.set)
        self.dss_tree.pack(side="left", fill="both", expand=True)
        ds_vsb.pack(side="right", fill="y")

        # لوحة متابعة الفصول الأربعة والسنوي للوحدات الـ 13
        dash_frame = tk.LabelFrame(
            self.tab_dss,
            text=" لوحة متابعة وحدات DSS (الفصول 1 - 2 - 3 - 4 - ANNUEL) ",
            font=("Segoe UI", 10, "bold"),
            bg="#F4F7FA",
            fg="#2D3748",
            padx=6,
            pady=4,
        )
        dash_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        d_ctrl = tk.Frame(dash_frame, bg="#F4F7FA", pady=4)
        d_ctrl.pack(fill="x")
        tk.Label(d_ctrl, text="السنة:", font=("Segoe UI", 10, "bold"), bg="#F4F7FA").pack(side="right", padx=(6, 0))
        self.dss_year_var = tk.StringVar(value="2026")
        self.cmb_dss_year = ttk.Combobox(
            d_ctrl,
            textvariable=self.dss_year_var,
            values=get_available_dss_years(),
            state="readonly",
            width=10,
            font=("Segoe UI", 10),
        )
        self.cmb_dss_year.pack(side="right", padx=6)
        self.cmb_dss_year.bind("<<ComboboxSelected>>", lambda _e: self.refresh_dss_dashboard())

        tk.Button(
            d_ctrl,
            text="🔄 تحديث",
            font=("Segoe UI", 9, "bold"),
            bg="#1D5B8A",
            fg="white",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.refresh_dss_dashboard,
        ).pack(side="right", padx=6)

        self.dss_dash_tree = ttk.Treeview(
            dash_frame,
            columns=("ann", "t4", "t3", "t2", "t1", "unit"),
            show="headings",
            height=6,
        )
        self.dss_dash_tree.heading("unit", text="الوحدة (Structure)")
        self.dss_dash_tree.heading("t1", text="الفصل 1")
        self.dss_dash_tree.heading("t2", text="الفصل 2")
        self.dss_dash_tree.heading("t3", text="الفصل 3")
        self.dss_dash_tree.heading("t4", text="الفصل 4")
        self.dss_dash_tree.heading("ann", text="السنوي")
        self.dss_dash_tree.column("unit", width=300, anchor="e")
        for ck in ("t1", "t2", "t3", "t4", "ann"):
            self.dss_dash_tree.column(ck, width=110, anchor="center")

        dd_vsb = ttk.Scrollbar(dash_frame, orient="vertical", command=self.dss_dash_tree.yview)
        self.dss_dash_tree.configure(yscrollcommand=dd_vsb.set)
        self.dss_dash_tree.pack(side="left", fill="both", expand=True)
        dd_vsb.pack(side="right", fill="y")

    def on_dss_select(self):
        paths = filedialog.askopenfilenames(
            title="اختر ملف أو عدة ملفات DSS",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if not paths:
            return
        for item in self.dss_tree.get_children():
            self.dss_tree.delete(item)
        self.dss_results = []

        valid_cnt, err_cnt, empty_cnt = 0, 0, 0
        for p in paths:
            res = validate_dss_file(p)
            self.dss_results.append((p, res))
            fname = os.path.basename(p)
            if res.is_empty_template:
                empty_cnt += 1
                status, tag = "ℹ️ قالب فارغ", "empty"
            elif res.is_valid:
                valid_cnt += 1
                if check_existing_dss_save(res):
                    status, tag = "⚠️ سليم (يوجد ملف سابق)", "dup"
                else:
                    status, tag = "✅ سليم وجاهز للحفظ", "ok"
            else:
                err_cnt += 1
                status, tag = f"❌ خاطئ ({len(res.errors)} خطأ)", "err"

            self.dss_tree.insert(
                "",
                "end",
                values=(status, res.annee or "-", res.trimestre or "-", res.structure or "-", fname),
                tags=(tag,),
            )

        self.lbl_dss_banner.config(
            text=f"الإجمالي: {len(paths)}  |  ✅ سليم: {valid_cnt}  |  ❌ خاطئ: {err_cnt}  |  ℹ️ فارغ: {empty_cnt}",
            bg="#C6F6D5" if err_cnt == 0 and valid_cnt > 0 else ("#FED7D7" if valid_cnt == 0 else "#FEFCBF"),
            fg="#1A202C",
        )
        self.btn_dss_save.config(state="normal" if valid_cnt > 0 else "disabled")

    def on_dss_double_click(self, _event):
        sel = self.dss_tree.selection()
        if not sel:
            return
        idx = self.dss_tree.index(sel[0])
        p, res = self.dss_results[idx]
        if res.is_empty_template:
            messagebox.showinfo(os.path.basename(p), "هذا الملف هو القالب الفارغ (لم يتم اختيار الوحدة أو الفصل أو السنة).")
        elif res.is_valid:
            messagebox.showinfo(
                os.path.basename(p),
                f"✅ الملف سليم وجاهز للحفظ\n\nالوحدة: {res.structure}\nالفصل: {res.trimestre}\nالسنة: {res.annee}",
            )
        else:
            msg = "\n".join(f"• [{e.sheet} | {e.cell}] {e.message}" for e in res.errors[:18])
            if len(res.errors) > 18:
                msg += f"\n... و {len(res.errors) - 18} أخطاء أخرى."
            messagebox.showwarning(f"أخطاء {os.path.basename(p)}", msg)

    def on_dss_save(self):
        valid_items = [(p, r) for p, r in self.dss_results if r.is_valid]
        if not valid_items:
            return
        if not os.path.isfile(self.dss_template_path):
            # البحث الصامت عن القالب بجانب الـ EXE أو المجلد الحالي (وإلا سيستخدم save_and_aggregate_dss الملف نفسه كقالب تلقائياً)
            exe_dir = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
            for alt_tpl in (
                os.path.join(exe_dir, DSS_TEMPLATE_NAME),
                os.path.join(os.getcwd(), DSS_TEMPLATE_NAME),
                os.path.join(get_base_dss_dir(), DSS_TEMPLATE_NAME),
            ):
                if os.path.isfile(alt_tpl):
                    self.dss_template_path = alt_tpl
                    break
        ok = messagebox.askyesno(
            "تأكيد الحفظ",
            f"هل تريد حفظ {len(valid_items)} ملفاً سليماً وتحديث ملفات ANNUEL و EPSP Batna (4 فصول)؟",
        )
        if not ok:
            return
        try:
            last_yr = None
            saved_count = 0
            total_created = 0
            seen_keys = set()
            for p, r in valid_items:
                key = (r.annee, r.trimestre, r.structure)
                existing = check_existing_dss_save(r)
                keep_both = False
                if existing or key in seen_keys:
                    cnt = existing["count"] if existing else 1
                    ans = messagebox.askyesnocancel(
                        "ملف مكرر لنفس الوحدة والفصل",
                        f"يوجد بالفعل ملف ({cnt}) للوحدة:\n{r.structure}\nالفصل: {r.trimestre} — السنة: {r.annee}\n\n"
                        "• نعم (Yes): الاحتفاظ بالملفين معاً وجمعهما (مع إنشاء ملف Total.xlsx)\n"
                        "• لا (No): استبدال الملف القديم بالملف الجديد\n"
                        "• إلغاء (Cancel): تخطي هذا الملف",
                    )
                    if ans is None:
                        continue
                    keep_both = bool(ans)
                out = save_and_aggregate_dss(p, self.dss_template_path, keep_both=keep_both)
                seen_keys.add(key)
                last_yr = r.annee
                saved_count += 1
                if out.get("trim_total_file"):
                    total_created += 1
            if last_yr:
                self.dss_year_var.set(last_yr)
            self.refresh_dss_dashboard()
            if saved_count > 0:
                self._trigger_auto_cloud_sync("حفظ ملف DSS")
            extra = f" (وتم إنشاء/تحديث {total_created} ملف Total)" if total_created else ""
            self.lbl_dss_banner.config(
                text=f"✅ تم حفظ {saved_count} ملفاً{extra} وتحديث جميع مجاميع DSS بنجاح",
                bg="#C6F6D5",
                fg="#22543D",
            )
            messagebox.showinfo(
                "تم الحفظ بنجاح",
                f"تم حفظ {saved_count} ملفاً{extra} وتحديث جميع ملفات الفصول و ANNUEL داخل:\n{get_base_dss_dir()}",
            )
        except PermissionError as exc:
            messagebox.showerror("ملف مفتوح", f"أغلق جميع ملفات إكسل المفتوحة ثم أعد المحاولة.\n\n{exc}")
        except Exception as exc:
            messagebox.showerror("خطأ أثناء الحفظ", str(exc))

    def refresh_dss_dashboard(self):
        years = get_available_dss_years()
        self.cmb_dss_year["values"] = years
        if self.dss_year_var.get() not in years and years:
            self.dss_year_var.set(years[0])
        for item in self.dss_dash_tree.get_children():
            self.dss_dash_tree.delete(item)
        for row in get_dss_dashboard_rows(self.dss_year_var.get()):
            self.dss_dash_tree.insert(
                "",
                "end",
                values=(
                    row["ANNUEL"],
                    row["4EME TRIMESTRE"],
                    row["3EME TRIMESTRE"],
                    row["2EME TRIMESTRE"],
                    row["1ER TRIMESTRE"],
                    row["unit"],
                ),
            )

    def on_open_dss_folder(self):
        base_dir = get_base_dss_dir()
        os.makedirs(base_dir, exist_ok=True)
        if sys.platform.startswith("win"):
            os.startfile(base_dir)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", base_dir])
        else:
            subprocess.Popen(["xdg-open", base_dir])


    # ==================== تبويب 6: الأرشيف السحابي (Hugging Face) ====================
    def _build_cloud_tab(self):
        # بطاقة الإعدادات والاتصال
        cfg_card = tk.Frame(
            self.tab_cloud,
            bg="#FFFFFF",
            highlightthickness=1,
            highlightbackground="#D9E2EC",
            bd=0,
            padx=16,
            pady=12,
        )
        cfg_card.pack(fill="x", padx=12, pady=(12, 8))

        tk.Label(
            cfg_card,
            text="إعدادات الاتصال بـ Hugging Face Dataset",
            font=("Segoe UI", 11, "bold"),
            bg="#FFFFFF",
            fg="#0F2942",
            anchor="e",
        ).pack(fill="x", pady=(0, 8))

        row1 = tk.Frame(cfg_card, bg="#FFFFFF")
        row1.pack(fill="x", pady=3)
        tk.Label(row1, text="اسم المستودع (Dataset):", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#475569", width=22, anchor="e").pack(side="right")
        self.ent_hf_repo = tk.Entry(row1, font=("Segoe UI", 10), bg="#F8FAFC", fg="#0F2942", relief="solid", bd=1, width=42)
        self.ent_hf_repo.pack(side="right", padx=8, ipady=4)
        self.ent_hf_repo.insert(0, self.cloud_cfg.get("repo_id") or DEFAULT_REPO_ID)

        self.btn_hf_test = tk.Button(
            row1,
            text="🔍 فحص الاتصال",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#1D5B8A",
            relief="solid",
            bd=1,
            padx=12,
            pady=4,
            cursor="hand2",
            command=self.on_cloud_test,
        )
        self.btn_hf_test.pack(side="left", padx=4)

        row2 = tk.Frame(cfg_card, bg="#FFFFFF")
        row2.pack(fill="x", pady=4)
        tk.Label(row2, text="رمز التوكن (HF Token):", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#475569", width=22, anchor="e").pack(side="right")
        self.ent_hf_token = tk.Entry(row2, font=("Segoe UI", 10), bg="#F8FAFC", fg="#0F2942", relief="solid", bd=1, width=42, show="•")
        self.ent_hf_token.pack(side="right", padx=8, ipady=4)
        self.ent_hf_token.insert(0, self.cloud_cfg.get("token") or "")

        self._hf_show_token = False
        self.btn_hf_eye = tk.Button(
            row2,
            text="إظهار",
            font=("Segoe UI", 9),
            bg="#F1F5F9",
            fg="#334155",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self._toggle_hf_token_visibility,
        )
        self.btn_hf_eye.pack(side="right", padx=2)

        tk.Button(
            row2,
            text="💾 حفظ الإعدادات",
            font=("Segoe UI", 9, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            relief="flat",
            padx=14,
            pady=5,
            cursor="hand2",
            command=self.on_cloud_save_config,
        ).pack(side="left", padx=4)

        # بطاقة الإجراءات السريعة (مزامنة كاملة + استرجاع + رفع أي ملف)
        act_card = tk.Frame(
            self.tab_cloud,
            bg="#FFFFFF",
            highlightthickness=1,
            highlightbackground="#D9E2EC",
            bd=0,
            padx=16,
            pady=12,
        )
        act_card.pack(fill="x", padx=12, pady=(0, 8))

        btn_bar = tk.Frame(act_card, bg="#FFFFFF")
        btn_bar.pack(fill="x")

        self.btn_cloud_sync_up = tk.Button(
            btn_bar,
            text="☁️ مزامنة الأرشيف بالكامل (رفع الكل)",
            font=("Segoe UI", 10, "bold"),
            bg="#1D5B8A",
            fg="#FFFFFF",
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2",
            command=self.on_cloud_upload_archive,
        )
        self.btn_cloud_sync_up.pack(side="right", padx=(6, 0))

        self.btn_cloud_sync_down = tk.Button(
            btn_bar,
            text="📥 استرجاع الأرشيف من السحابة",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#0F2942",
            relief="solid",
            bd=1,
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.on_cloud_download_archive,
        )
        self.btn_cloud_sync_down.pack(side="right", padx=6)

        self.btn_cloud_upload_any = tk.Button(
            btn_bar,
            text="📤 أرشفة أي ملف اختياري",
            font=("Segoe UI", 10, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            command=self.on_cloud_upload_custom,
        )
        self.btn_cloud_upload_any.pack(side="right", padx=6)

        tk.Label(btn_bar, text="مجلد الرفع الاختياري:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#475569").pack(side="right", padx=(10, 4))
        self.cmb_cloud_folder = ttk.Combobox(
            btn_bar,
            values=["Autres", "Archives", "Bilan UDS", "ACIVITE DE CONSULTATION PSYCHOLOGIQUE", "BILAN DES ACTIVITES DSS"],
            font=("Segoe UI", 9),
            width=24,
        )
        self.cmb_cloud_folder.set("Autres")
        self.cmb_cloud_folder.pack(side="right", padx=4)

        auto_row = tk.Frame(act_card, bg="#FFFFFF")
        auto_row.pack(fill="x", pady=(8, 0))
        tk.Checkbutton(
            auto_row,
            text="تفعيل المزامنة السحابية التلقائية (Automation): رفع أي ملف جديد أو معدّل داخل cordinatrice statistics تلقائياً",
            variable=self._auto_sync_var,
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#0F766E",
            activebackground="#FFFFFF",
            selectcolor="#E6F4EA",
            cursor="hand2",
            command=self._on_toggle_auto_sync,
        ).pack(side="right")

        self.lbl_cloud_status = tk.Label(
            act_card,
            text="جاهز للمزامنة مع المستودع: " + (self.cloud_cfg.get("repo_id") or DEFAULT_REPO_ID),
            font=("Segoe UI", 9, "bold"),
            bg="#EFF6FF",
            fg="#1D5B8A",
            anchor="e",
            padx=12,
            pady=7,
        )
        self.lbl_cloud_status.pack(fill="x", pady=(10, 0))

        # بطاقة متصفح الملفات السحابية
        list_card = tk.Frame(
            self.tab_cloud,
            bg="#FFFFFF",
            highlightthickness=1,
            highlightbackground="#D9E2EC",
            bd=0,
            padx=16,
            pady=12,
        )
        list_card.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        top_list = tk.Frame(list_card, bg="#FFFFFF")
        top_list.pack(fill="x", pady=(0, 8))

        tk.Label(top_list, text="الملفات المؤرشفة في السحابة", font=("Segoe UI", 10, "bold"), bg="#FFFFFF", fg="#0F2942").pack(side="right")

        self.ent_cloud_search = tk.Entry(top_list, font=("Segoe UI", 9), bg="#F8FAFC", fg="#0F2942", relief="solid", bd=1, width=28)
        self.ent_cloud_search.pack(side="right", padx=10, ipady=3)
        self.ent_cloud_search.bind("<KeyRelease>", lambda _e: self._filter_cloud_tree())
        tk.Label(top_list, text="بحث:", font=("Segoe UI", 9), bg="#FFFFFF", fg="#64748B").pack(side="right")

        self.btn_cloud_refresh = tk.Button(
            top_list,
            text="🔄 تحديث القائمة",
            font=("Segoe UI", 9, "bold"),
            bg="#1D5B8A",
            fg="#FFFFFF",
            relief="flat",
            padx=12,
            pady=4,
            cursor="hand2",
            command=self.on_cloud_refresh_list,
        )
        self.btn_cloud_refresh.pack(side="left", padx=4)

        tk.Button(
            top_list,
            text="📥 تحميل المحدد",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#0F2942",
            relief="solid",
            bd=1,
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.on_cloud_download_selected,
        ).pack(side="left", padx=4)

        tk.Button(
            top_list,
            text="🗑️ حذف المحدد",
            font=("Segoe UI", 9, "bold"),
            bg="#FEE2E2",
            fg="#B91C1C",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.on_cloud_delete_selected,
        ).pack(side="left", padx=4)

        tree_wrap = tk.Frame(list_card, bg="#FFFFFF")
        tree_wrap.pack(fill="both", expand=True)
        self.cloud_tree = ttk.Treeview(tree_wrap, columns=("path", "type"), show="headings", height=11)
        self.cloud_tree.heading("path", text="مسار الملف في السحابة", anchor="w")
        self.cloud_tree.heading("type", text="النوع", anchor="center")
        self.cloud_tree.column("path", width=860, anchor="w")
        self.cloud_tree.column("type", width=120, anchor="center")
        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.cloud_tree.yview)
        self.cloud_tree.configure(yscrollcommand=vsb.set)
        self.cloud_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    def _toggle_hf_token_visibility(self):
        self._hf_show_token = not self._hf_show_token
        self.ent_hf_token.config(show="" if self._hf_show_token else "•")
        self.btn_hf_eye.config(text="إخفاء" if self._hf_show_token else "إظهار")

    def _get_hf_creds(self) -> tuple[str, str]:
        return self.ent_hf_repo.get().strip(), self.ent_hf_token.get().strip()

    def _set_cloud_status(self, text: str, level: str = "info"):
        colors = {
            "info": ("#EFF6FF", "#1D5B8A"),
            "ok": ("#E6F4EA", "#0F766E"),
            "warn": ("#FEF3C7", "#92400E"),
            "err": ("#FEE2E2", "#B91C1C"),
        }
        bg, fg = colors.get(level, colors["info"])
        self.lbl_cloud_status.config(text=text, bg=bg, fg=fg)

    def _set_cloud_busy(self, busy: bool):
        self.cloud_busy = busy
        st = "disabled" if busy else "normal"
        for btn in (self.btn_cloud_sync_up, self.btn_cloud_sync_down, self.btn_cloud_upload_any, self.btn_cloud_refresh, self.btn_hf_test):
            btn.config(state=st)

    def on_cloud_save_config(self):
        repo_id, token = self._get_hf_creds()
        saved_to = save_hf_config(repo_id, token, auto_sync=self._auto_sync_var.get())
        self.cloud_cfg = {"repo_id": repo_id, "token": token}
        self._set_cloud_status(f"✅ تم حفظ إعدادات الاتصال محلياً بنجاح.", "ok")
        messagebox.showinfo("تم الحفظ", f"تم حفظ إعدادات Hugging Face بنجاح في:\n{saved_to}")

    def on_cloud_test(self):
        repo_id, token = self._get_hf_creds()
        self._set_cloud_busy(True)
        self._set_cloud_status("⏳ جاري فحص الاتصال بمستودع Hugging Face...", "info")

        def worker():
            ok, msg = hf_test_connection(repo_id, token)
            self.after(0, lambda: self._on_cloud_test_done(ok, msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_cloud_test_done(self, ok: bool, msg: str):
        self._set_cloud_busy(False)
        self._set_cloud_status(("✅ " if ok else "❌ ") + msg, "ok" if ok else "err")
        if ok:
            messagebox.showinfo("نجاح الاتصال", msg)
        else:
            messagebox.showerror("فشل الاتصال", msg)

    def on_cloud_upload_archive(self):
        repo_id, token = self._get_hf_creds()
        local_root = get_stats_root()
        if not os.path.isdir(local_root):
            messagebox.showwarning("المجلد غير موجود", f"لم يتم العثور على مجلد الإحصائيات:\n{local_root}")
            return
        if not messagebox.askyesno("تأكيد المزامنة", f"هل تريد رفع ومزامنة كل ملفات:\n{local_root}\nإلى المستودع:\n{repo_id}؟"):
            return
        save_hf_config(repo_id, token, auto_sync=self._auto_sync_var.get())
        self._set_cloud_busy(True)
        self._set_cloud_status("⏳ جاري رفع كامل مجلد الإحصائيات إلى السحابة...", "info")

        def worker():
            try:
                cnt = hf_upload_archive(repo_id, token, local_root=local_root, progress_cb=lambda m: self.after(0, lambda msg=m: self._set_cloud_status("⏳ " + msg, "info")))
                self.after(0, lambda: self._finish_cloud_op(True, f"تمت مزامنة ورفع {cnt} ملف إلى السحابة بنجاح.", refresh=True))
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_cloud_op(False, f"خطأ أثناء الرفع: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def on_cloud_download_archive(self):
        repo_id, token = self._get_hf_creds()
        local_root = get_stats_root()
        if not messagebox.askyesno("تأكيد الاسترجاع", f"هل تريد تنزيل واسترجاع ملفات الأرشيف من:\n{repo_id}\nإلى المجلد المحلي:\n{local_root}؟"):
            return
        save_hf_config(repo_id, token, auto_sync=self._auto_sync_var.get())
        self._set_cloud_busy(True)
        self._set_cloud_status("⏳ جاري استرجاع الأرشيف من السحابة...", "info")

        def worker():
            try:
                hf_download_archive(repo_id, token, local_root=local_root, progress_cb=lambda m: self.after(0, lambda msg=m: self._set_cloud_status("⏳ " + msg, "info")))
                self.after(0, lambda: self._finish_cloud_op(True, "تم استرجاع الأرشيف السحابي إلى جهازك بنجاح.", refresh=False))
                self.after(0, self.refresh_dashboard)
                self.after(0, self.refresh_psycho_summary)
                self.after(0, self.refresh_dss_dashboard)
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_cloud_op(False, f"خطأ أثناء الاسترجاع: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def on_cloud_upload_custom(self):
        paths = filedialog.askopenfilenames(title="اختر أي ملف أو ملفات لأرشفتها في السحابة", filetypes=[("All Files", "*.*")])
        if not paths:
            return
        repo_id, token = self._get_hf_creds()
        folder = self.cmb_cloud_folder.get().strip() or "Autres"
        save_hf_config(repo_id, token, auto_sync=self._auto_sync_var.get())
        self._set_cloud_busy(True)
        self._set_cloud_status(f"⏳ جاري رفع {len(paths)} ملف إلى {folder}/ ...", "info")

        def worker():
            try:
                uploaded = []
                for p in paths:
                    dest = hf_upload_custom_file(repo_id, token, p, remote_folder=folder)
                    uploaded.append(dest)
                self.after(0, lambda: self._finish_cloud_op(True, f"تم رفع {len(uploaded)} ملف بنجاح إلى مجلد {folder}/ في السحابة.", refresh=True))
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_cloud_op(False, f"خطأ أثناء رفع الملف: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def on_cloud_refresh_list(self):
        repo_id, token = self._get_hf_creds()
        self._set_cloud_busy(True)
        self._set_cloud_status("⏳ جاري جلب قائمة الملفات من السحابة...", "info")

        def worker():
            try:
                files = hf_list_cloud_files(repo_id, token)
                self.after(0, lambda: self._populate_cloud_tree(files))
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_cloud_op(False, f"تعذّر جلب قائمة الملفات: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _populate_cloud_tree(self, files: list[str]):
        self.cloud_files_all = files
        self._filter_cloud_tree()
        self._set_cloud_busy(False)
        self._set_cloud_status(f"✅ تم تحميل قائمة الملفات السحابية ({len(files)} ملف).", "ok")

    def _filter_cloud_tree(self):
        q = self.ent_cloud_search.get().strip().lower()
        for item in self.cloud_tree.get_children():
            self.cloud_tree.delete(item)
        for fp in self.cloud_files_all:
            if q and q not in fp.lower():
                continue
            ext = os.path.splitext(fp)[1].upper().lstrip(".") or "FILE"
            self.cloud_tree.insert("", "end", values=(fp, ext))

    def on_cloud_download_selected(self):
        sel = self.cloud_tree.selection()
        if not sel:
            messagebox.showinfo("تنبيه", "اختر ملفاً من القائمة أولاً.")
            return
        repo_path = self.cloud_tree.item(sel[0], "values")[0]
        dest = filedialog.asksaveasfilename(
            title="اختر مكان حفظ الملف",
            initialfile=os.path.basename(repo_path),
            filetypes=[("All Files", "*.*")],
        )
        if not dest:
            return
        repo_id, token = self._get_hf_creds()
        self._set_cloud_busy(True)
        self._set_cloud_status(f"⏳ جاري تحميل {os.path.basename(repo_path)} ...", "info")

        def worker():
            try:
                hf_download_single(repo_id, token, repo_path, dest)
                self.after(0, lambda: self._finish_cloud_op(True, f"تم تحميل الملف بنجاح إلى:\n{dest}", refresh=False))
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_cloud_op(False, f"تعذّر تحميل الملف: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def on_cloud_delete_selected(self):
        sel = self.cloud_tree.selection()
        if not sel:
            messagebox.showinfo("تنبيه", "اختر ملفاً من القائمة أولاً.")
            return
        repo_path = self.cloud_tree.item(sel[0], "values")[0]
        if not messagebox.askyesno("تأكيد الحذف", f"هل تريد حذف الملف من السحابة نهائياً؟\n\n{repo_path}"):
            return
        repo_id, token = self._get_hf_creds()
        self._set_cloud_busy(True)
        self._set_cloud_status(f"⏳ جاري حذف {os.path.basename(repo_path)} ...", "info")

        def worker():
            try:
                hf_delete_single(repo_id, token, repo_path)
                self.after(0, lambda: self._finish_cloud_op(True, f"تم حذف الملف من السحابة: {repo_path}", refresh=True))
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_cloud_op(False, f"تعذّر حذف الملف: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_cloud_op(self, ok: bool, msg: str, refresh: bool = False):
        self._set_cloud_busy(False)
        self._set_cloud_status(("✅ " if ok else "❌ ") + msg.replace("\n", " "), "ok" if ok else "err")
        if ok:
            messagebox.showinfo("الأرشيف السحابي", msg)
            if refresh:
                self.on_cloud_refresh_list()
        else:
            messagebox.showerror("الأرشيف السحابي", msg)


    def _on_toggle_auto_sync(self):
        enabled = bool(self._auto_sync_var.get())
        repo_id, token = self._get_hf_creds()
        save_hf_config(repo_id, token, auto_sync=enabled)
        self.cloud_cfg["auto_sync"] = enabled
        if hasattr(self, "lbl_hdr_sync"):
            self.lbl_hdr_sync.config(
                text="☁️ مزامنة تلقائية" if enabled else "☁️ يدوي",
                bg="#0F766E" if enabled else "#475569",
            )
        if enabled:
            self._set_cloud_status("✅ تم تفعيل المزامنة السحابية التلقائية (Automation).", "ok")
            self._poll_local_archive_for_auto_sync(schedule_next=False)
        else:
            self._set_cloud_status("⏸️ تم إيقاف المزامنة التلقائية (الرفع يدوي فقط).", "warn")

    def _poll_local_archive_for_auto_sync(self, schedule_next: bool = True):
        try:
            if self._auto_sync_var.get() and not self.cloud_busy and not self._auto_sync_running:
                new_snap = hf_snapshot_local()
                if new_snap != self._local_archive_snap and len(new_snap) > 0:
                    # تحقق من وجود إضافات أو تعديلات فعلية
                    changed = any(
                        k not in self._local_archive_snap or self._local_archive_snap[k] != v
                        for k, v in new_snap.items()
                    )
                    self._local_archive_snap = new_snap
                    if changed:
                        self._trigger_auto_cloud_sync("ملف جديد/معدّل في الأرشيف")
                else:
                    self._local_archive_snap = new_snap
        except Exception:
            pass
        if schedule_next:
            self.after(12000, self._poll_local_archive_for_auto_sync)

    def _trigger_auto_cloud_sync(self, reason: str = "تحديث محلي"):
        if not self._auto_sync_var.get():
            return
        repo_id, token = self._get_hf_creds()
        if not repo_id or not token:
            return
        local_root = get_stats_root()
        if not os.path.isdir(local_root):
            return
        if self._auto_sync_running:
            self._auto_sync_pending = True
            return

        self._auto_sync_running = True
        self._auto_sync_pending = False
        if hasattr(self, "lbl_hdr_sync"):
            self.lbl_hdr_sync.config(text="⏳ جاري الرفع...", bg="#D97706")
        self._set_cloud_status(f"⏳ مزامنة تلقائية ({reason}) جارية في الخلفية...", "info")

        def worker():
            try:
                cnt = hf_upload_archive(repo_id, token, local_root=local_root)
                self._local_archive_snap = hf_snapshot_local(local_root)
                self.after(0, lambda: self._on_auto_sync_done(True, f"متزامن تلقائياً ({cnt} ملف)"))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_auto_sync_done(False, f"تعذّرت المزامنة التلقائية: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _on_auto_sync_done(self, ok: bool, msg: str):
        self._auto_sync_running = False
        if ok:
            if hasattr(self, "lbl_hdr_sync"):
                self.lbl_hdr_sync.config(text="☁️ متزامن ✓", bg="#0F766E")
            self._set_cloud_status(f"✅ {msg}", "ok")
        else:
            if hasattr(self, "lbl_hdr_sync"):
                self.lbl_hdr_sync.config(text="⚠️ خطأ مزامنة", bg="#B91C1C")
            self._set_cloud_status(f"⚠️ {msg}", "err")

        if self._auto_sync_pending:
            self._auto_sync_pending = False
            self.after(1500, lambda: self._trigger_auto_cloud_sync("تحديثات إضافية"))



    # ==================== تبويب 7: الإحصائيات والرسوم البيانية ====================
    def _build_analytics_tab(self):
        # شريط الفلاتر العلوي
        bar = tk.Frame(
            self.tab_analytics,
            bg="#FFFFFF",
            padx=12,
            pady=10,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        bar.pack(fill="x", padx=10, pady=(10, 8))

        tk.Button(
            bar,
            text="📊 تصدير PowerPoint (AI)",
            font=("Segoe UI", 10, "bold"),
            bg="#0F2942",
            fg="#FFFFFF",
            activebackground="#1E3A5F",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self._on_export_analytics_pptx,
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            bar,
            text="🔄 تحديث البيانات",
            font=("Segoe UI", 10, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            activebackground="#115E59",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.refresh_analytics_dashboard,
        ).pack(side="left", padx=4)

        self.an_status_var = tk.StringVar(value="جاهز")
        tk.Label(
            bar,
            textvariable=self.an_status_var,
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#475569",
        ).pack(side="left", padx=10)

        # خيارات التصفية (يمين)
        years = get_available_years() or ["2026-2027"]
        self.an_year_var = tk.StringVar(value=years[0])
        self.an_trim_var = tk.StringVar(value="الكل (سنوي)")
        self.an_uds_var = tk.StringVar(value="جميع الوحدات / EPSP Batna")

        self.an_uds_cb = ttk.Combobox(
            bar,
            textvariable=self.an_uds_var,
            values=["جميع الوحدات / EPSP Batna"] + list(VALID_UDS_LIST),
            state="readonly",
            width=28,
        )
        self.an_uds_cb.pack(side="right", padx=4)
        tk.Label(bar, text="الوحدة:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").pack(side="right")

        self.an_trim_cb = ttk.Combobox(
            bar,
            textvariable=self.an_trim_var,
            values=["الكل (سنوي)", "1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"],
            state="readonly",
            width=16,
        )
        self.an_trim_cb.pack(side="right", padx=6)
        tk.Label(bar, text="الفصل:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").pack(side="right")

        self.an_year_cb = ttk.Combobox(
            bar,
            textvariable=self.an_year_var,
            values=years,
            state="readonly",
            width=11,
        )
        self.an_year_cb.pack(side="right", padx=6)
        tk.Label(bar, text="السنة:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").pack(side="right")

        self.an_year_cb.bind("<<ComboboxSelected>>", lambda _e: self.refresh_analytics_dashboard())
        self.an_trim_cb.bind("<<ComboboxSelected>>", lambda _e: self.refresh_analytics_dashboard())
        self.an_uds_cb.bind("<<ComboboxSelected>>", lambda _e: self.refresh_analytics_dashboard())

        # بطاقات KPI الأربعة
        kpi_row = tk.Frame(self.tab_analytics, bg="#F4F7FA")
        kpi_row.pack(fill="x", padx=10, pady=(0, 8))
        for i in range(4):
            kpi_row.columnconfigure(i, weight=1, uniform="kpi")

        self._kpi_vars = {}
        kpi_defs = [
            ("files", "إجمالي الملفات المعالجة", "0 ملف", "#0F766E", "📁"),
            ("pct", "نسبة استلام تقارير UDS", "0%", "#1D5B8A", "🎯"),
            ("oriented", "التلاميذ الموجهون / متابعة", "0", "#D97706", "📋"),
            ("detected", "الحالات المكتشفة / المتكفل بها", "0", "#E76F51", "📈"),
        ]
        for idx, (key, title, default_val, color, icon) in enumerate(kpi_defs):
            card = tk.Frame(
                kpi_row,
                bg="#FFFFFF",
                highlightbackground="#E2E8F0",
                highlightthickness=1,
            )
            card.grid(row=0, column=idx, sticky="nsew", padx=5)
            tk.Frame(card, bg=color, width=5).pack(side="right", fill="y")
            body = tk.Frame(card, bg="#FFFFFF", padx=12, pady=10)
            body.pack(side="right", fill="both", expand=True)
            tk.Label(
                body,
                text=f"{icon} {title}",
                font=("Segoe UI", 9, "bold"),
                bg="#FFFFFF",
                fg="#64748B",
                anchor="e",
            ).pack(fill="x")
            val_var = tk.StringVar(value=default_val)
            sub_var = tk.StringVar(value="--")
            tk.Label(
                body,
                textvariable=val_var,
                font=("Segoe UI", 16, "bold"),
                bg="#FFFFFF",
                fg="#0F2942",
                anchor="e",
            ).pack(fill="x", pady=(2, 0))
            tk.Label(
                body,
                textvariable=sub_var,
                font=("Segoe UI", 8),
                bg="#FFFFFF",
                fg=color,
                anchor="e",
            ).pack(fill="x")
            self._kpi_vars[key] = (val_var, sub_var)

        # منطقة الرسوم البيانية القابلة للتمرير
        canvas_wrap = tk.Frame(self.tab_analytics, bg="#F4F7FA")
        canvas_wrap.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        self._an_canvas = tk.Canvas(canvas_wrap, bg="#F4F7FA", highlightthickness=0)
        an_sb = ttk.Scrollbar(canvas_wrap, orient="vertical", command=self._an_canvas.yview)
        self._an_inner = tk.Frame(self._an_canvas, bg="#F4F7FA")
        self._an_inner.bind(
            "<Configure>",
            lambda _e: self._an_canvas.configure(scrollregion=self._an_canvas.bbox("all")),
        )
        self._an_win_id = self._an_canvas.create_window((0, 0), window=self._an_inner, anchor="nw")
        self._an_canvas.bind(
            "<Configure>",
            lambda e: self._an_canvas.itemconfigure(self._an_win_id, width=e.width),
        )
        self._an_canvas.configure(yscrollcommand=an_sb.set)
        an_sb.pack(side="right", fill="y")
        self._an_canvas.pack(side="left", fill="both", expand=True)

        # الصف الأول: Bar + Trend
        row1 = tk.Frame(self._an_inner, bg="#F4F7FA")
        row1.pack(fill="x", pady=(0, 8))
        row1.columnconfigure(0, weight=1, uniform="r1")
        row1.columnconfigure(1, weight=1, uniform="r1")

        self._chart_labels = {}
        self._make_chart_card(row1, 0, 0, "bar", "توزيع الحالات حسب الوحدات UDS")
        self._make_chart_card(row1, 0, 1, "trend", "منحنى تطور الفحوصات عبر الفصول")

        # الصف الثاني: Donut + Gauge + Disorders
        row2 = tk.Frame(self._an_inner, bg="#F4F7FA")
        row2.pack(fill="x", pady=(0, 8))
        row2.columnconfigure(0, weight=1, uniform="r2")
        row2.columnconfigure(1, weight=1, uniform="r2")
        row2.columnconfigure(2, weight=1, uniform="r2")

        self._make_chart_card(row2, 0, 0, "donut", "توزيع الحالات حسب النوع")
        self._make_chart_card(row2, 0, 1, "gauge", "حالة استلام التقارير (UDS)")
        self._make_chart_card(row2, 0, 2, "disorders", "أبرز الاضطرابات المكتشفة")

    def _make_chart_card(self, parent, r, c, key, title):
        card = tk.Frame(
            parent,
            bg="#FFFFFF",
            highlightbackground="#E2E8F0",
            highlightthickness=1,
            padx=8,
            pady=8,
        )
        card.grid(row=r, column=c, sticky="nsew", padx=5)
        tk.Label(
            card,
            text=title,
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#0F2942",
            anchor="e",
        ).pack(fill="x", pady=(0, 4))
        lbl = tk.Label(
            card,
            text="جاري تحميل الرسم البياني...",
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#94A3B8",
        )
        lbl.pack(fill="both", expand=True)
        self._chart_labels[key] = lbl

    def refresh_analytics_dashboard(self):
        years = get_available_years() or ["2026-2027"]
        cur_y = self.an_year_var.get()
        if hasattr(self, "an_year_cb"):
            self.an_year_cb["values"] = years
            if cur_y not in years:
                self.an_year_var.set(years[0])
                cur_y = years[0]
        trim = self.an_trim_var.get()
        scope = self.an_uds_var.get()
        self.an_status_var.set("⏳ جاري قراءة الملفات ورسم المخططات...")

        def worker():
            try:
                stats = collect_analytics_data(annee=cur_y, trimestre=trim, selected_uds=scope)
                paths = render_charts_to_pngs(stats, self._chart_tmp_dir)
                self.after(0, lambda s=stats, p=paths: self._apply_analytics_ui(s, p))
            except Exception as exc:
                self.after(0, lambda e=exc: self.an_status_var.set(f"⚠️ خطأ في التحليل: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_analytics_ui(self, stats: dict, chart_paths: dict):
        self._analytics_stats = stats
        self._kpi_vars["detected"][0].set(f"{int(stats.get('total_detected', 0)):,}")
        self._kpi_vars["detected"][1].set(f"متكفل بها: {int(stats.get('total_pec', 0)):,}")
        self._kpi_vars["oriented"][0].set(f"{int(stats.get('total_oriented', 0)):,}")
        self._kpi_vars["oriented"][1].set(f"متابعة: {int(stats.get('total_oriented_pec', 0)):,}")
        self._kpi_vars["pct"][0].set(f"{stats.get('pct_received', 0)}%")
        self._kpi_vars["pct"][1].set(f"{stats.get('received_units', 0)} من {stats.get('total_units', 0)} وحدة")
        self._kpi_vars["files"][0].set(f"{int(stats.get('total_files', 0)):,} ملف")
        self._kpi_vars["files"][1].set(f"أنشطة تواصل: {int(stats.get('comm_events_count', 0))}")

        size_map = {
            "bar": (540, 290),
            "trend": (540, 290),
            "donut": (355, 250),
            "gauge": (355, 250),
            "disorders": (355, 250),
        }
        for key, lbl in self._chart_labels.items():
            p = chart_paths.get(key)
            if p and os.path.exists(p):
                try:
                    tw, th = size_map.get(key, (360, 240))
                    if _HAS_PIL:
                        im = Image.open(p)
                        im.thumbnail((tw, th), Image.Resampling.LANCZOS)
                        photo = ImageTk.PhotoImage(im)
                    else:
                        photo = tk.PhotoImage(file=p)
                    self._chart_photo_refs[key] = photo
                    lbl.config(image=photo, text="")
                except Exception as exc:
                    lbl.config(image="", text=f"تعذّر عرض الرسم: {exc}")
            else:
                lbl.config(image="", text="لا توجد بيانات كافية لهذا الرسم")

        self.an_status_var.set(f"✅ محدّث ({stats.get('year')} — {stats.get('trimestre')})")

    def _on_export_analytics_pptx(self):
        default_name = f"EPSP_Batna_Bilan_{self.an_year_var.get()}.pptx"
        out_path = filedialog.asksaveasfilename(
            title="حفظ عرض PowerPoint",
            defaultextension=".pptx",
            initialfile=default_name,
            filetypes=[("PowerPoint", "*.pptx")],
        )
        if not out_path:
            return
        self.an_status_var.set("⏳ جاري إنشاء عرض PowerPoint بدعم Genisi 5 Nexus...")

        cur_y = self.an_year_var.get()
        trim = self.an_trim_var.get()
        scope = self.an_uds_var.get()

        def worker():
            try:
                stats = self._analytics_stats or collect_analytics_data(annee=cur_y, trimestre=trim, selected_uds=scope)
                ai_text, ai_src = ask_genisi(
                    "اكتب ملخصاً تنفيذياً احترافياً ومختصراً لكل ملفات الإحصائيات الجاهزة وأبرز التوصيات لعرض PowerPoint.",
                    stats,
                    config=self.ai_cfg,
                )
                self._last_ai_summary = ai_text
                saved = export_analytics_pptx(stats, out_path, ai_summary=ai_text)
                self.after(
                    0,
                    lambda p=saved, s=ai_src: self._on_pptx_exported(p, s),
                )
            except Exception as exc:
                self.after(0, lambda e=exc: (
                    self.an_status_var.set(f"❌ فشل التصدير: {e}"),
                    messagebox.showerror("خطأ التصدير", f"تعذّر إنشاء ملف PowerPoint:\n{e}"),
                ))

        threading.Thread(target=worker, daemon=True).start()

    def _on_pptx_exported(self, path: str, ai_src: str):
        src_lbl = "Genisi 5 Nexus (سحابي)" if ai_src == "cloud" else "Genisi 5 Nexus (تحليل محلي ذكي)"
        self.an_status_var.set(f"✅ تم تصدير PowerPoint عبر {src_lbl}")
        if messagebox.askyesno("تم التصدير بنجاح", f"تم إنشاء عرض PowerPoint بنجاح:\n{path}\n\nالمصدر التحليلي: {src_lbl}\nهل تريد فتح الملف الآن؟"):
            try:
                if sys.platform.startswith("win"):
                    os.startfile(path)
                else:
                    subprocess.Popen(["xdg-open", path])
            except Exception:
                pass

    # ==================== تبويب 8: المساعد الذكي Genisi 5 Nexus ====================
    def _build_ai_tab(self):
        dt = get_current_datetime_context()

        # 1) شريط العنوان العلوي مع التاريخ والوقت الحي
        hdr = tk.Frame(self.tab_ai, bg="#0F2942", padx=16, pady=10)
        hdr.pack(side="top", fill="x", padx=10, pady=(8, 4))

        tk.Label(
            hdr,
            text="🤖 Genisi 5 Nexus — من AnesNT",
            font=("Segoe UI", 13, "bold"),
            bg="#0F2942",
            fg="#FFFFFF",
        ).pack(side="right")

        self.ai_badge_lbl = tk.Label(
            hdr,
            text="⚡ جاهز | أدوات: التاريخ + الأرشيف + بحث الويب",
            font=("Segoe UI", 9, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            padx=10,
            pady=3,
        )
        self.ai_badge_lbl.pack(side="left")

        self.ai_clock_lbl = tk.Label(
            hdr,
            text=f"📅 {dt['date_ar']}  ⏰ {dt['time']}",
            font=("Segoe UI", 9, "bold"),
            bg="#1E3A5F",
            fg="#E2E8F0",
            padx=10,
            pady=3,
        )
        self.ai_clock_lbl.pack(side="left", padx=8)

        # 2) شريط الإعدادات المختصر
        cfg_box = tk.Frame(
            self.tab_ai,
            bg="#FFFFFF",
            padx=10,
            pady=6,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        cfg_box.pack(side="top", fill="x", padx=10, pady=(0, 4))

        self.ai_space_var = tk.StringVar(value=self.ai_cfg.get("space_url", DEFAULT_SPACE_URL))
        self.ai_oai_url_var = tk.StringVar(value=self.ai_cfg.get("openai_base_url", ""))
        self.ai_oai_key_var = tk.StringVar(value=self.ai_cfg.get("openai_api_key", ""))
        self.ai_web_search_var = tk.BooleanVar(value=True)

        r1 = tk.Frame(cfg_box, bg="#FFFFFF")
        r1.pack(fill="x", pady=1)
        tk.Button(
            r1,
            text="💾 حفظ الإعدادات",
            font=("Segoe UI", 9, "bold"),
            bg="#1D5B8A",
            fg="#FFFFFF",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
            command=self._on_save_ai_config,
        ).pack(side="left", padx=(0, 8))
        tk.Entry(r1, textvariable=self.ai_space_var, font=("Consolas", 9), width=46).pack(side="right", padx=6)
        tk.Label(r1, text=":رابط Space", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").pack(side="right")

        r2 = tk.Frame(cfg_box, bg="#FFFFFF")
        r2.pack(fill="x", pady=1)
        tk.Entry(r2, textvariable=self.ai_oai_key_var, font=("Consolas", 9), width=22, show="*").pack(side="left", padx=4)
        tk.Label(r2, text="API Key (اختياري):", font=("Segoe UI", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        tk.Entry(r2, textvariable=self.ai_oai_url_var, font=("Consolas", 9), width=38).pack(side="right", padx=6)
        tk.Label(r2, text=":رابط OpenAI-compatible (اختياري)", font=("Segoe UI", 8), bg="#FFFFFF", fg="#64748B").pack(side="right")

        # 3) أزرار الأدوات والأوامر السريعة
        quick = tk.Frame(self.tab_ai, bg="#F4F7FA")
        quick.pack(side="top", fill="x", padx=10, pady=(0, 4))
        quick_prompts = [
            ("📋 ملخص الملفات", "اكتب لي ملخصاً شاملاً لكل ملفات الإحصائيات الجاهزة في الأرشيف."),
            ("⚠️ الوحدات المتأخرة", "ما هي وحدات UDS التي لم ترسل تقاريرها بعد؟"),
            ("📈 تحليل الاضطرابات", "حلل أبرز الاضطرابات المكتشفة ونسب التكفل بها."),
            ("📅 تاريخ اليوم", "ما هو التاريخ اليوم وما هو الفصل الدراسي الحالي؟"),
        ]
        for label, prompt in quick_prompts:
            tk.Button(
                quick,
                text=label,
                font=("Segoe UI", 9, "bold"),
                bg="#EDF2F7",
                fg="#0F2942",
                activebackground="#E2E8F0",
                relief="flat",
                padx=8,
                pady=4,
                cursor="hand2",
                command=lambda q=prompt: self._send_ai_message(q),
            ).pack(side="right", padx=3)

        tk.Button(
            quick,
            text="📊 تصدير PowerPoint (AI)",
            font=("Segoe UI", 9, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self._on_export_analytics_pptx,
        ).pack(side="left", padx=3)

        tk.Button(
            quick,
            text="🗑️ مسح المحادثة",
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#64748B",
            relief="solid",
            bd=1,
            padx=8,
            pady=3,
            cursor="hand2",
            command=self._clear_ai_chat,
        ).pack(side="left", padx=3)

        # 4) شريط إدخال الأوامر — يُثبّت أولاً في الأسفل (side="bottom") ليظهر دائماً ولا يختفي أبداً!
        inp_wrap = tk.Frame(
            self.tab_ai,
            bg="#FFFFFF",
            padx=10,
            pady=8,
            highlightbackground="#CBD5E1",
            highlightthickness=1,
        )
        inp_wrap.pack(side="bottom", fill="x", padx=10, pady=(4, 10))

        self.btn_ai_send = tk.Button(
            inp_wrap,
            text="إرسال 🚀",
            font=("Segoe UI", 10, "bold"),
            bg="#0F2942",
            fg="#FFFFFF",
            activebackground="#1E3A5F",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
            command=lambda: self._send_ai_message(self.ai_input_var.get()),
        )
        self.btn_ai_send.pack(side="left", padx=(0, 8))

        tk.Checkbutton(
            inp_wrap,
            text="🌐 بحث في الويب",
            variable=self.ai_web_search_var,
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#0F766E",
            activebackground="#FFFFFF",
            selectcolor="#FFFFFF",
        ).pack(side="left", padx=(0, 10))

        self.ai_input_var = tk.StringVar()
        self.ai_input_entry = tk.Entry(
            inp_wrap,
            textvariable=self.ai_input_var,
            font=("Segoe UI", 11),
            bg="#F8FAFC",
            fg="#0F172A",
            justify="right",
            relief="solid",
            bd=1,
        )
        self.ai_input_entry.pack(side="right", fill="x", expand=True, ipady=7)
        self.ai_input_entry.bind("<Return>", lambda _e: self._send_ai_message(self.ai_input_var.get()))

        # 5) سجل المحادثة في المساحة الوسطى المتبقية
        chat_card = tk.Frame(
            self.tab_ai,
            bg="#FFFFFF",
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        chat_card.pack(side="top", fill="both", expand=True, padx=10, pady=(0, 4))

        self.ai_chat_text = tk.Text(
            chat_card,
            wrap="word",
            font=("Segoe UI", 10),
            bg="#FFFFFF",
            fg="#1E293B",
            relief="flat",
            padx=14,
            pady=10,
            height=10,
            state="disabled",
        )
        ai_sb = ttk.Scrollbar(chat_card, orient="vertical", command=self.ai_chat_text.yview)
        self.ai_chat_text.configure(yscrollcommand=ai_sb.set)
        ai_sb.pack(side="right", fill="y")
        self.ai_chat_text.pack(side="left", fill="both", expand=True)

        self.ai_chat_text.tag_configure("user_hdr", foreground="#1D5B8A", font=("Segoe UI", 10, "bold"), justify="right")
        self.ai_chat_text.tag_configure("user_body", foreground="#0F172A", font=("Segoe UI", 10), justify="right", spacing3=8)
        self.ai_chat_text.tag_configure("ai_hdr", foreground="#0F766E", font=("Segoe UI", 10, "bold"), justify="right")
        self.ai_chat_text.tag_configure("ai_body", foreground="#1E293B", font=("Segoe UI", 10), justify="right", spacing3=12)
        self.ai_chat_text.tag_configure("sys", foreground="#64748B", font=("Segoe UI", 9, "italic"), justify="center", spacing3=6)

        self._append_ai_chat(
            "sys",
            "مرحباً! أنا Genisi 5 Nexus من AnesNT. اكتب أي برومت في الشريط بالأسفل، فعّل «🌐 بحث في الويب» للبحث المباشر، أو اسألني عن ملفاتك وتاريخ اليوم.",
        )
        self.after(30000, self._tick_ai_clock)

    def _tick_ai_clock(self):
        try:
            if hasattr(self, "ai_clock_lbl"):
                dt = get_current_datetime_context()
                self.ai_clock_lbl.config(text=f"📅 {dt['date_ar']}  ⏰ {dt['time']}")
        except Exception:
            pass
        self.after(30000, self._tick_ai_clock)

    def _clear_ai_chat(self):
        self.ai_chat_text.config(state="normal")
        self.ai_chat_text.delete("1.0", "end")
        self.ai_chat_text.config(state="disabled")
        self._append_ai_chat("sys", "تم مسح المحادثة. يمكنك إرسال سؤال جديد الآن.")

    def _on_save_ai_config(self):
        space_url = self.ai_space_var.get().strip() or DEFAULT_SPACE_URL
        oai_url = self.ai_oai_url_var.get().strip()
        oai_key = self.ai_oai_key_var.get().strip()
        save_ai_config(space_url, oai_url, oai_key)
        self.ai_cfg = load_ai_config()
        messagebox.showinfo("تم الحفظ", "تم حفظ إعدادات Genisi 5 Nexus بنجاح.")

    def _append_ai_chat(self, kind: str, text: str):
        self.ai_chat_text.config(state="normal")
        if kind == "user":
            self.ai_chat_text.insert("end", "أنت:\n", "user_hdr")
            self.ai_chat_text.insert("end", f"{text}\n\n", "user_body")
        elif kind == "ai_cloud":
            self.ai_chat_text.insert("end", "Genisi 5 Nexus [☁️ سحابي]:\n", "ai_hdr")
            self.ai_chat_text.insert("end", f"{text}\n\n", "ai_body")
        elif kind == "ai_web":
            self.ai_chat_text.insert("end", "Genisi 5 Nexus [🌐 بحث الويب + الأرشيف]:\n", "ai_hdr")
            self.ai_chat_text.insert("end", f"{text}\n\n", "ai_body")
        elif kind == "ai_local":
            self.ai_chat_text.insert("end", "Genisi 5 Nexus [💻 تحليل محلي ذكي]:\n", "ai_hdr")
            self.ai_chat_text.insert("end", f"{text}\n\n", "ai_body")
        else:
            self.ai_chat_text.insert("end", f"{text}\n\n", "sys")
        self.ai_chat_text.config(state="disabled")
        self.ai_chat_text.see("end")

    def _send_ai_message(self, prompt: str):
        q = (prompt or "").strip()
        if not q or self._ai_busy:
            return
        self.ai_input_var.set("")
        self._append_ai_chat("user", q)
        self._ai_busy = True
        self.btn_ai_send.config(state="disabled", text="جاري التفكير...")
        self.ai_badge_lbl.config(text="⏳ جاري المعالجة والبحث...", bg="#D97706")

        cur_y = self.an_year_var.get() if hasattr(self, "an_year_var") else "2026-2027"
        trim = self.an_trim_var.get() if hasattr(self, "an_trim_var") else "الكل (سنوي)"
        scope = self.an_uds_var.get() if hasattr(self, "an_uds_var") else "جميع الوحدات / EPSP Batna"
        do_web = bool(self.ai_web_search_var.get()) if hasattr(self, "ai_web_search_var") else False

        def worker():
            try:
                stats = self._analytics_stats or collect_analytics_data(annee=cur_y, trimestre=trim, selected_uds=scope)
                overview = list_archive_overview()
                reply, src = ask_genisi(
                    q,
                    stats,
                    config=self.ai_cfg,
                    use_web_search=do_web,
                    archive_overview=overview,
                )
                self._last_ai_summary = reply
                self.after(0, lambda r=reply, s=src: self._on_ai_reply(r, s))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_ai_reply(f"تعذّر إتمام الطلب: {e}", "local"))

        threading.Thread(target=worker, daemon=True).start()

    def _on_ai_reply(self, reply: str, src: str):
        self._ai_busy = False
        self.btn_ai_send.config(state="normal", text="إرسال 🚀")
        if src == "cloud":
            self.ai_badge_lbl.config(text="☁️ متصل بـ Genisi 5 Nexus", bg="#0F766E")
            self._append_ai_chat("ai_cloud", reply)
        elif src == "web":
            self.ai_badge_lbl.config(text="🌐 بحث الويب المباشر", bg="#0F766E")
            self._append_ai_chat("ai_web", reply)
        else:
            self.ai_badge_lbl.config(text="💻 تحليل محلي ذكي", bg="#1D5B8A")
            self._append_ai_chat("ai_local", reply)

if __name__ == "__main__":
    app = BilanApp()
    app.mainloop()
