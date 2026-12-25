# -*- coding: utf-8 -*-
"""
النسخة الاحترافية المتكاملة لتطبيق إحصائيات UDS - EPSP Batna
الميزات:
1. فحص وحفظ ملف واحد بدقة عالية مع حماية الاستبدال وتقرير الأخطاء.
2. فحص وحفظ عدة ملفات دفعة واحدة (Batch Mode).
3. لوحة متابعة الوحدات الـ 14 (1ER / 2EME / 3EME / ANNUEL).
"""

import os
import sys
import subprocess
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
        self.configure(bg="#F0F4F8")

        self.selected_file: str = ""
        self.last_result: ValidationResult | None = None
        self.template_path: str = resource_path(DEFAULT_TEMPLATE_NAME)
        self.batch_results: list[tuple[str, ValidationResult]] = []
        self.psycho_results: list[tuple[str, PsychoRecord]] = []
        self.dss_template_path: str = resource_path(DSS_TEMPLATE_NAME)
        self.dss_results: list[tuple[str, DssValidationResult]] = []

        self._setup_styles()
        self._build_ui()
        self.refresh_dashboard()
        self.refresh_psycho_summary()
        self.refresh_dss_dashboard()

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview", font=("Segoe UI", 10), rowheight=30)
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#1A365D", foreground="white")
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[10, 8])

    def _build_ui(self):
        # الشريط العلوي
        header = tk.Frame(self, bg="#1A365D", height=64)
        header.pack(fill="x")
        tk.Label(
            header,
            text="نظام التحقق الذكي وتجميع إحصائيات UDS — EPSP Batna",
            font=("Segoe UI", 15, "bold"),
            bg="#1A365D",
            fg="white",
            pady=14,
        ).pack(side="right", padx=20)

        tk.Button(
            header,
            text="📁 فتح مجلد الإحصائيات",
            font=("Segoe UI", 10, "bold"),
            bg="#2B6CB0",
            fg="white",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.on_open_stats_folder,
        ).pack(side="left", padx=12, pady=12)

        tk.Button(
            header,
            text="📄 تغيير القالب الفارغ",
            font=("Segoe UI", 10),
            bg="#E2E8F0",
            fg="#1A202C",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.on_select_template,
        ).pack(side="left", padx=4, pady=12)

        # التبويبات الرئيسية
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=10)

        self.tab_single = tk.Frame(self.notebook, bg="#F0F4F8")
        self.tab_batch = tk.Frame(self.notebook, bg="#F0F4F8")
        self.tab_dash = tk.Frame(self.notebook, bg="#F0F4F8")
        self.tab_psycho = tk.Frame(self.notebook, bg="#F0F4F8")

        self.notebook.add(self.tab_single, text=" 🔍 UDS ملف واحد ")
        self.notebook.add(self.tab_batch, text=" 📚 UDS عدة ملفات ")
        self.notebook.add(self.tab_dash, text=" 📊 لوحة UDS (14) ")
        self.tab_dss = tk.Frame(self.notebook, bg="#F0F4F8")

        self.notebook.add(self.tab_psycho, text=" 🧠 Psychologie ")
        self.notebook.add(self.tab_dss, text=" 📋 DSS (4 فصول) ")

        self._build_single_tab()
        self._build_batch_tab()
        self._build_dash_tab()
        self._build_psycho_tab()
        self._build_dss_tab()

    # ==================== تبويب 1: ملف واحد ====================
    def _build_single_tab(self):
        ctrl = tk.Frame(self.tab_single, bg="#F0F4F8", pady=10, padx=10)
        ctrl.pack(fill="x")

        self.btn_select = tk.Button(
            ctrl,
            text="📂  اختيار ملف إكسل للتحقق",
            font=("Segoe UI", 11, "bold"),
            bg="#2B6CB0",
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
            bg="#2F855A",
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
            bg="#DD6B20",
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

        tbl_frame = tk.Frame(self.tab_single, bg="#F0F4F8")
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
        ctrl = tk.Frame(self.tab_batch, bg="#F0F4F8", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Button(
            ctrl,
            text="📂  اختيار عدة ملفات إكسل معاً",
            font=("Segoe UI", 11, "bold"),
            bg="#2B6CB0",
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
            bg="#2F855A",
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

        tbl_frame = tk.Frame(self.tab_batch, bg="#F0F4F8")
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
        ctrl = tk.Frame(self.tab_dash, bg="#F0F4F8", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Label(ctrl, text="السنة الدراسية:", font=("Segoe UI", 11, "bold"), bg="#F0F4F8").pack(side="right", padx=(6, 0))
        self.year_var = tk.StringVar(value="2026-2027")
        self.cmb_year = ttk.Combobox(ctrl, textvariable=self.year_var, values=get_available_years(), state="readonly", width=14, font=("Segoe UI", 10))
        self.cmb_year.pack(side="right", padx=8)
        self.cmb_year.bind("<<ComboboxSelected>>", lambda _e: self.refresh_dashboard())

        tk.Button(
            ctrl,
            text="🔄  تحديث اللوحة",
            font=("Segoe UI", 10, "bold"),
            bg="#2B6CB0",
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
            bg="#DD6B20",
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
            fg="#1A365D",
            pady=8,
        )
        self.lbl_dash_stats.pack(fill="x", padx=10, pady=(0, 8))

        tbl_frame = tk.Frame(self.tab_dash, bg="#F0F4F8")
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
                f"• السنوي للوحدة ({out['uds_trims_count']} فصل): {out['uds_annuel_file']}\n"
                f"• EPSP Batna للفصل ({out['uds_count_in_trim']} وحدة): {out['epsp_trim_file']}\n"
                f"• EPSP Batna السنوي ({out['uds_count_in_annuel']} وحدة): {out['epsp_annuel_file']}",
            )
            self.status_banner.config(text="✅  تم الحفظ وتحديث المجاميع بنجاح", bg="#C6F6D5", fg="#22543D")
            self.refresh_dashboard()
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
        has_dup = any(check_existing_save(r) is not None for _p, r in valid_items)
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
        ctrl = tk.Frame(self.tab_psycho, bg="#F0F4F8", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Button(
            ctrl,
            text="📂  اختيار ملف/ملفات الاستشارة النفسية",
            font=("Segoe UI", 11, "bold"),
            bg="#2B6CB0",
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
            bg="#2F855A",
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
            bg="#F0F4F8",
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
            bg="#F0F4F8",
            fg="#2D3748",
            padx=6,
            pady=4,
        )
        saved_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        s_ctrl = tk.Frame(saved_frame, bg="#F0F4F8", pady=4)
        s_ctrl.pack(fill="x")
        tk.Label(s_ctrl, text="السنة:", font=("Segoe UI", 10, "bold"), bg="#F0F4F8").pack(side="right", padx=(6, 0))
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
            bg="#2B6CB0",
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
            for p, _r in valid_items:
                last_out = save_and_aggregate_psycho(p)

            if last_out:
                self.psycho_year_var.set(last_out["annee"])
            self.refresh_psycho_summary()
            self.lbl_psycho_banner.config(
                text=f"✅ تم حفظ {len(valid_items)} ملفاً وتحديث ملفات MENSUEL و GLOBAL و SEMESTRIEL بنجاح",
                bg="#C6F6D5",
                fg="#22543D",
            )
            messagebox.showinfo(
                "تم الحفظ بنجاح",
                f"تم حفظ {len(valid_items)} ملفاً وتحديث جميع المجاميع تلقائياً داخل:\n{get_base_psycho_dir()}",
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
        ctrl = tk.Frame(self.tab_dss, bg="#F0F4F8", pady=10, padx=10)
        ctrl.pack(fill="x")

        tk.Button(
            ctrl,
            text="📂  اختيار ملف/ملفات DSS (4 فصول)",
            font=("Segoe UI", 11, "bold"),
            bg="#2B6CB0",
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
            bg="#2F855A",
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
            bg="#F0F4F8",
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
            bg="#F0F4F8",
            fg="#2D3748",
            padx=6,
            pady=4,
        )
        dash_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        d_ctrl = tk.Frame(dash_frame, bg="#F0F4F8", pady=4)
        d_ctrl.pack(fill="x")
        tk.Label(d_ctrl, text="السنة:", font=("Segoe UI", 10, "bold"), bg="#F0F4F8").pack(side="right", padx=(6, 0))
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
            bg="#2B6CB0",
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
            # التحقق بجانب ملف الـ EXE أو المجلد الحالي
            exe_dir = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
            alt_tpl = os.path.join(exe_dir, DSS_TEMPLATE_NAME)
            if os.path.isfile(alt_tpl):
                self.dss_template_path = alt_tpl
            else:
                picked = filedialog.askopenfilename(
                    title="اختر ملف قالب DSS الفارغ (BILAN_DSS_ACTIVITES_TEMPLATE.xlsx)",
                    filetypes=[("Excel Files", "*.xlsx")],
                )
                if not picked:
                    return
                self.dss_template_path = picked
        ok = messagebox.askyesno(
            "تأكيد الحفظ",
            f"هل تريد حفظ {len(valid_items)} ملفاً سليماً وتحديث ملفات ANNUEL و EPSP Batna (4 فصول)؟",
        )
        if not ok:
            return
        try:
            last_yr = None
            for p, r in valid_items:
                save_and_aggregate_dss(p, self.dss_template_path)
                last_yr = r.annee
            if last_yr:
                self.dss_year_var.set(last_yr)
            self.refresh_dss_dashboard()
            self.lbl_dss_banner.config(
                text=f"✅ تم حفظ {len(valid_items)} ملفاً وتحديث جميع مجاميع DSS بنجاح",
                bg="#C6F6D5",
                fg="#22543D",
            )
            messagebox.showinfo(
                "تم الحفظ بنجاح",
                f"تم حفظ {len(valid_items)} ملفاً وتحديث جميع ملفات الفصول و ANNUEL داخل:\n{get_base_dss_dir()}",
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


if __name__ == "__main__":
    app = BilanApp()
    app.mainloop()
