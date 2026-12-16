# -*- coding: utf-8 -*-
"""
واجهة تطبيق التحقق الذكي وحفظ إحصائيات UDS وتجميعها (Windows Desktop GUI)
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
    ValidationResult,
)


def resource_path(relative_path: str) -> str:
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


DEFAULT_TEMPLATE_NAME = "BILAN uds 2026-2027 nouveau .xlsx"


class BilanApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("تطبيق التحقق وحفظ إحصائيات UDS - EPSP Batna")
        self.geometry("950x660")
        self.minsize(840, 580)
        self.configure(bg="#F4F6F9")

        self.selected_file: str = ""
        self.last_result: ValidationResult | None = None
        self.template_path: str = resource_path(DEFAULT_TEMPLATE_NAME)

        self._build_ui()

    def _build_ui(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview", font=("Segoe UI", 10), rowheight=30)
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#1F4E78", foreground="white")

        header = tk.Frame(self, bg="#1F4E78", height=64)
        header.pack(fill="x")
        tk.Label(
            header,
            text="نظام التحقق الذكي من ملفات إحصائيات UDS وتجميعها (EPSP Batna)",
            font=("Segoe UI", 15, "bold"),
            bg="#1F4E78",
            fg="white",
            pady=16,
        ).pack()

        ctrl_frame = tk.Frame(self, bg="#F4F6F9", pady=12, padx=16)
        ctrl_frame.pack(fill="x")

        self.btn_select = tk.Button(
            ctrl_frame,
            text="📂  اختيار ملف إكسل للتحقق",
            font=("Segoe UI", 11, "bold"),
            bg="#2B6CB0",
            fg="white",
            activebackground="#2C5282",
            activeforeground="white",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
            command=self.on_select_file,
        )
        self.btn_select.pack(side="right", padx=(8, 0))

        self.btn_save = tk.Button(
            ctrl_frame,
            text="💾  حفظ الملف وتحديث المجاميع",
            font=("Segoe UI", 11, "bold"),
            bg="#2F855A",
            fg="white",
            activebackground="#276749",
            activeforeground="white",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
            state="disabled",
            command=self.on_save_file,
        )
        self.btn_save.pack(side="right", padx=8)

        self.btn_open_folder = tk.Button(
            ctrl_frame,
            text="📁  فتح مجلد الإحصائيات",
            font=("Segoe UI", 10),
            bg="#4A5568",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
            command=self.on_open_stats_folder,
        )
        self.btn_open_folder.pack(side="left")

        self.btn_template = tk.Button(
            ctrl_frame,
            text="📄  تغيير القالب الفارغ",
            font=("Segoe UI", 10),
            bg="#E2E8F0",
            fg="#1A202C",
            relief="flat",
            padx=12,
            pady=8,
            cursor="hand2",
            command=self.on_select_template,
        )
        self.btn_template.pack(side="left", padx=8)

        info_frame = tk.LabelFrame(
            self,
            text=" معلومات الملف المحدد ",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            fg="#2D3748",
            padx=14,
            pady=10,
        )
        info_frame.pack(fill="x", padx=16, pady=(0, 10))

        self.lbl_file = tk.Label(info_frame, text="لم يتم اختيار ملف بعد", font=("Segoe UI", 10), bg="white", fg="#4A5568", anchor="e")
        self.lbl_file.pack(fill="x")

        meta_row = tk.Frame(info_frame, bg="white", pady=6)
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
            self,
            text="يرجى اختيار ملف إكسل للتحقق من صحته",
            font=("Segoe UI", 13, "bold"),
            bg="#EDF2F7",
            fg="#2D3748",
            pady=10,
        )
        self.status_banner.pack(fill="x", padx=16, pady=(0, 10))

        table_frame = tk.Frame(self, bg="#F4F6F9")
        table_frame.pack(fill="both", expand=True, padx=16, pady=(0, 14))

        cols = ("message", "cell", "sheet")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings")
        self.tree.heading("sheet", text="الورقة (Sheet)")
        self.tree.heading("cell", text="الخلية")
        self.tree.heading("message", text="تفاصيل الخطأ")

        self.tree.column("sheet", width=170, anchor="center")
        self.tree.column("cell", width=95, anchor="center")
        self.tree.column("message", width=610, anchor="e")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    def on_select_template(self):
        path = filedialog.askopenfilename(
            title="اختر ملف القالب الفارغ المعتمد",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if path:
            self.template_path = path
            messagebox.showinfo("تم", f"تم تحديد القالب الفارغ:\n{os.path.basename(path)}")

    def on_select_file(self):
        path = filedialog.askopenfilename(
            title="اختر ملف الإحصائيات للتحقق",
            filetypes=[("Excel Files", "*.xlsx")],
        )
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
                bg="#BEE3F8",
                fg="#2A4365",
            )
            self.btn_save.config(state="disabled")
            return

        if res.is_valid:
            existing = check_existing_save(res)
            if existing:
                self.status_banner.config(
                    text="✅  الملف سليم — تنبيه: يوجد ملف محفوظ مسبقاً لهذه الوحدة وهذا الفصل",
                    bg="#FEFCBF",
                    fg="#744210",
                )
            else:
                self.status_banner.config(
                    text="✅  الملف سليم — جميع الدوال وقواعد التحقق صحيحة، يمكنك الحفظ الآن",
                    bg="#C6F6D5",
                    fg="#22543D",
                )
            self.btn_save.config(state="normal")
        else:
            self.status_banner.config(
                text=f"❌  الملف خاطئ — تم العثور على {len(res.errors)} خطأ",
                bg="#FED7D7",
                fg="#742A2A",
            )
            self.btn_save.config(state="disabled")
            for err in res.errors:
                self.tree.insert("", "end", values=(err.message, err.cell, err.sheet))

    def on_save_file(self):
        if not self.selected_file or not self.last_result or not self.last_result.is_valid:
            return

        if not os.path.isfile(self.template_path):
            messagebox.showerror(
                "خطأ",
                f"ملف القالب الفارغ غير موجود:\n{self.template_path}\nيرجى تحديده عبر زر 'تغيير القالب الفارغ'.",
            )
            return

        existing = check_existing_save(self.last_result)
        if existing:
            confirm = messagebox.askyesno(
                "تأكيد الاستبدال",
                f"يوجد ملف محفوظ مسبقاً لهذه الوحدة ({self.last_result.uds})\n"
                f"في الفصل ({self.last_result.trimestre}) للسنة ({self.last_result.annee}):\n\n"
                f"الملف: {os.path.basename(existing['path'])}\n"
                f"تاريخ الحفظ السابق: {existing['modified_at']}\n\n"
                "هل تريد استبداله وتحديث المجاميع السنوية ومجاميع EPSP Batna؟",
            )
            if not confirm:
                return

        try:
            out = save_and_aggregate(self.selected_file, self.template_path, allow_overwrite=True)
            msg = (
                "تم حفظ الملف وتحديث جميع المجاميع بنجاح!\n\n"
                f"1. ملف الفصل للوحدة:\n{out['uds_trim_file']}\n\n"
                f"2. الملف السنوي للوحدة ANNUEL (يجمع {out['uds_trims_count']} فصل):\n{out['uds_annuel_file']}\n\n"
                f"3. ملف EPSP Batna للفصل ({out['uds_count_in_trim']} وحدة):\n{out['epsp_trim_file']}\n\n"
                f"4. ملف EPSP Batna السنوي ANNUEL ({out['uds_count_in_annuel']} وحدة):\n{out['epsp_annuel_file']}"
            )
            messagebox.showinfo("تم الحفظ بنجاح", msg)
            self.status_banner.config(
                text="✅  تم الحفظ وتحديث المجاميع بنجاح",
                bg="#C6F6D5",
                fg="#22543D",
            )
        except Exception as e:
            messagebox.showerror("خطأ أثناء الحفظ", str(e))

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


if __name__ == "__main__":
    app = BilanApp()
    app.mainloop()
