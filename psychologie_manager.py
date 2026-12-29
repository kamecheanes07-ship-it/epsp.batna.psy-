# -*- coding: utf-8 -*-
"""
وحدة إدارة والتحقق من وتجميع إحصائيات:
ACIVITE DE CONSULTATION PSYCHOLOGIQUE — EPSP Batna

تعمل بشكل مستقل تماماً عن وحدة UDS القديمة ولا تمس ملفاتها.
هيكل الحفظ تحت Desktop\cordinatrice statistics\:
  ACIVITE DE CONSULTATION PSYCHOLOGIQUE\
    <السنة>\
      MENSUEL\
        <الشهر>\
          <الوحدة>\
            <الملف المرسل>.xlsx
          GLOBAL_<الشهر>_<السنة>.xlsx
        GLOBAL\
          GLOBAL_PSYCHOLOGIE_<السنة>.xlsx
      SEMESTRIEL\
        S1 (JANVIER - JUIN)\
          GLOBAL_S1_<السنة>.xlsx
        S2 (JUILLET - DECEMBRE)\
          GLOBAL_S2_<السنة>.xlsx
        GLOBAL\
          GLOBAL_ANNUEL_<السنة>.xlsx
"""

from __future__ import annotations

import datetime
import os
import re
import shutil
from dataclasses import dataclass, field
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PSYCHO_FOLDER_NAME = "ACIVITE DE CONSULTATION PSYCHOLOGIQUE"

MONTH_ORDER: list[str] = [
    "جانفي",
    "فيفري",
    "مارس",
    "افريل",
    "ماي",
    "جوان",
    "جويلية",
    "اوت",
    "سبتمبر",
    "أكتوبر",
    "نوفمبر",
    "ديسمبر",
]

MONTH_ALIASES: dict[str, str] = {
    "جانفي": "جانفي",
    "يناير": "جانفي",
    "janvier": "جانفي",
    "فيفري": "فيفري",
    "فبراير": "فيفري",
    "fevrier": "فيفري",
    "février": "فيفري",
    "مارس": "مارس",
    "mars": "مارس",
    "افريل": "افريل",
    "أفريل": "افريل",
    "ابريل": "افريل",
    "avril": "افريل",
    "ماي": "ماي",
    "مايو": "ماي",
    "mai": "ماي",
    "جوان": "جوان",
    "يونيو": "جوان",
    "juin": "جوان",
    "جويلية": "جويلية",
    "يوليو": "جويلية",
    "juillet": "جويلية",
    "اوت": "اوت",
    "أوت": "اوت",
    "اغسطس": "اوت",
    "أغسطس": "اوت",
    "aout": "اوت",
    "août": "اوت",
    "سبتمبر": "سبتمبر",
    "septembre": "سبتمبر",
    "أكتوبر": "أكتوبر",
    "اكتوبر": "أكتوبر",
    "octobre": "أكتوبر",
    "نوفمبر": "نوفمبر",
    "novembre": "نوفمبر",
    "ديسمبر": "ديسمبر",
    "decembre": "ديسمبر",
    "décembre": "ديسمبر",
}

S1_MONTHS = set(MONTH_ORDER[:6])   # جانفي -> جوان
S2_MONTHS = set(MONTH_ORDER[6:])   # جويلية -> ديسمبر

METRIC_KEYS = ("enfant", "adulte", "entretient", "relaxation", "tests", "orientation")


@dataclass
class PsychoError:
    cell: str
    message: str


@dataclass
class PsychoRecord:
    file_path: str
    etablissement: str = ""
    mois: str = ""
    annee: str = ""
    enfant: int = 0
    adulte: int = 0
    total: int = 0
    entretient: int = 0
    relaxation: int = 0
    tests: int = 0
    orientation: int = 0
    errors: list[PsychoError] = field(default_factory=list)

    @property
    def is_valid(self) -> bool:
        return len(self.errors) == 0


def get_base_psycho_dir(custom_desktop: str | None = None) -> str:
    desktop_dir = custom_desktop or os.path.join(os.path.expanduser("~"), "Desktop")
    return os.path.join(desktop_dir, "cordinatrice statistics", PSYCHO_FOLDER_NAME)


def sanitize_folder_name(name: str) -> str:
    cleaned = str(name or "").strip()
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned or "INCONNU"


def normalize_month(raw: Any) -> str:
    s = str(raw or "").strip().lower()
    if s in MONTH_ALIASES:
        return MONTH_ALIASES[s]
    s_raw = str(raw or "").strip()
    for k, v in MONTH_ALIASES.items():
        if k in s or k in s_raw:
            return v
    return s_raw


def _parse_int(val: Any, allow_blank_zero: bool = True) -> tuple[bool, int]:
    if val is None or (isinstance(val, str) and val.strip() == ""):
        return (True, 0) if allow_blank_zero else (False, 0)
    if isinstance(val, bool):
        return (False, 0)
    if isinstance(val, int):
        return (True, val)
    if isinstance(val, float):
        if val.is_integer():
            return (True, int(val))
        return (False, 0)
    if isinstance(val, str):
        s = val.strip().replace(" ", "")
        if s.startswith("="):
            return (False, 0)
        try:
            f = float(s.replace(",", "."))
            if f.is_integer():
                return (True, int(f))
        except ValueError:
            pass
    return (False, 0)


def validate_psycho_file(file_path: str) -> PsychoRecord:
    rec = PsychoRecord(file_path=file_path)
    if not os.path.isfile(file_path):
        rec.errors.append(PsychoError("-", "الملف غير موجود."))
        return rec

    try:
        wb_v = openpyxl.load_workbook(file_path, data_only=True)
        wb_f = openpyxl.load_workbook(file_path, data_only=False)
    except Exception as exc:
        rec.errors.append(PsychoError("-", f"تعذّر فتح ملف الإكسل: {exc}"))
        return rec

    if "Feuil1" not in wb_f.sheetnames:
        sheet_name = wb_f.sheetnames[0]
    else:
        sheet_name = "Feuil1"

    ws_v = wb_v[sheet_name]
    ws_f = wb_f[sheet_name]

    # 1. قراءة البيانات التعريفية (B10 / B11 / B12)
    raw_etab = ws_v["B10"].value if ws_v["B10"].value is not None else ws_f["B10"].value
    raw_mois = ws_v["B11"].value if ws_v["B11"].value is not None else ws_f["B11"].value
    raw_annee = ws_v["B12"].value if ws_v["B12"].value is not None else ws_f["B12"].value

    etab = str(raw_etab or "").strip()
    mois = normalize_month(raw_mois)
    annee_str = str(raw_annee or "").strip()
    if annee_str.endswith(".0"):
        annee_str = annee_str[:-2]

    if not etab or "اختر الوحدة" in etab:
        rec.errors.append(PsychoError("B10", "لم يتم اختيار اسم الوحدة في خانة (ETABLISEMENT)."))
    else:
        rec.etablissement = etab

    if not mois or "اختر الشهر" in mois or mois not in MONTH_ORDER:
        rec.errors.append(PsychoError("B11", f"الشهر غير صالح أو غير محدد ({raw_mois}). يجب اختيار شهر من القائمة."))
    else:
        rec.mois = mois

    if not annee_str or "اختر السنة" in annee_str or not re.fullmatch(r"20\d{2}", annee_str):
        rec.errors.append(PsychoError("B12", f"السنة غير صالحة أو غير محددة ({raw_annee})."))
    else:
        rec.annee = annee_str

    # 2. قراءة الأرقام في السطر 18
    cell_map = {
        "enfant": ("B18", "ENFANT"),
        "adulte": ("C18", "ADULTE"),
        "entretient": ("E18", "ENTRETIENT CLINIQUE"),
        "relaxation": ("F18", "RELAXATION"),
        "tests": ("G18", "TESTS"),
        "orientation": ("H18", "ORIENTATION"),
    }

    parsed_vals: dict[str, int] = {}
    for key, (coord, label) in cell_map.items():
        val = ws_v[coord].value
        if val is None and isinstance(ws_f[coord].value, (int, float, str)) and not str(ws_f[coord].value).startswith("="):
            val = ws_f[coord].value
        ok, num = _parse_int(val, allow_blank_zero=True)
        if not ok:
            rec.errors.append(PsychoError(coord, f"قيمة غير صالحة في ({label}): يجب أن تكون عدداً صحيحاً."))
            parsed_vals[key] = 0
        elif num < 0:
            rec.errors.append(PsychoError(coord, f"قيمة سالبة في ({label}): {num}. يجب أن تكون ≥ 0."))
            parsed_vals[key] = 0
        else:
            parsed_vals[key] = num

    rec.enfant = parsed_vals["enfant"]
    rec.adulte = parsed_vals["adulte"]
    rec.total = rec.enfant + rec.adulte
    rec.entretient = parsed_vals["entretient"]
    rec.relaxation = parsed_vals["relaxation"]
    rec.tests = parsed_vals["tests"]
    rec.orientation = parsed_vals["orientation"]

    # 3. التحقق من D18 (إذا كانت قيمة ثابتة وليست معادلة، نتأكد أنها تساوي مجموع ENFANT + ADULTE)
    d18_raw = ws_f["D18"].value
    d18_cached = ws_v["D18"].value
    if d18_raw is not None and not (isinstance(d18_raw, str) and d18_raw.strip().startswith("=")):
        ok_d, num_d = _parse_int(d18_raw, allow_blank_zero=False)
        if ok_d and num_d != rec.total:
            rec.errors.append(
                PsychoError("D18", f"مجموع (TOTAL = {num_d}) لا يساوي ENFANT + ADULTE ({rec.enfant} + {rec.adulte} = {rec.total}).")
            )
    elif d18_cached is not None:
        ok_d, num_d = _parse_int(d18_cached, allow_blank_zero=True)
        if ok_d and num_d != rec.total:
            rec.errors.append(
                PsychoError("D18", f"القيمة المحسوبة في TOTAL ({num_d}) لا تطابق ENFANT + ADULTE ({rec.total}).")
            )

    # 4. الشرط الأساسي: ENTRETIENT CLINIQUE >= TOTAL
    if rec.entretient < rec.total:
        rec.errors.append(
            PsychoError(
                "E18",
                f"عدد (ENTRETIENT CLINIQUE = {rec.entretient}) أصغر من مجموع الاستشارات (TOTAL = {rec.total}). يجب أن يكون ≥ {rec.total}.",
            )
        )

    wb_v.close()
    wb_f.close()
    return rec


def _is_total_psycho_name(fn: str) -> bool:
    low = fn.lower()
    return low.endswith(" total.xlsx") or low.endswith("_total.xlsx")


def _find_all_psycho_xlsx(folder: str, include_total: bool = False) -> list[str]:
    if not os.path.isdir(folder):
        return []
    out: list[str] = []
    for f in sorted(os.listdir(folder)):
        if not f.lower().endswith(".xlsx") or f.startswith("~$"):
            continue
        if not include_total and _is_total_psycho_name(f):
            continue
        out.append(os.path.join(folder, f))
    return out


def _unique_psycho_dest(folder: str, base_name: str) -> str:
    stem, ext = os.path.splitext(base_name)
    cand = os.path.join(folder, f"{stem}{ext}")
    if not os.path.exists(cand):
        return cand
    idx = 2
    while os.path.exists(os.path.join(folder, f"{stem}_{idx}{ext}")):
        idx += 1
    return os.path.join(folder, f"{stem}_{idx}{ext}")


def check_existing_psycho_save(rec: PsychoRecord, custom_desktop: str | None = None) -> dict[str, Any] | None:
    if not rec.annee or not rec.mois or not rec.etablissement:
        return None
    unit_dir = os.path.join(
        get_base_psycho_dir(custom_desktop),
        sanitize_folder_name(rec.annee),
        "MENSUEL",
        sanitize_folder_name(rec.mois),
        sanitize_folder_name(rec.etablissement),
    )
    files = _find_all_psycho_xlsx(unit_dir, include_total=False)
    if not files:
        return None
    first = files[0]
    mtime = datetime.datetime.fromtimestamp(os.path.getmtime(first)).strftime("%Y-%m-%d %H:%M")
    return {"folder": unit_dir, "filename": os.path.basename(first), "modified_at": mtime, "count": len(files)}


def _collect_unit_totals(year_dir: str, months_filter: set[str] | None = None) -> dict[str, dict[str, int]]:
    """يقرأ كل ملفات الوحدات داخل MENSUEL ويجمعها لكل وحدة."""
    mensuel_dir = os.path.join(year_dir, "MENSUEL")
    totals: dict[str, dict[str, int]] = {}
    if not os.path.isdir(mensuel_dir):
        return totals

    for month_name in os.listdir(mensuel_dir):
        if month_name.upper() == "GLOBAL":
            continue
        norm_m = normalize_month(month_name)
        if months_filter is not None and norm_m not in months_filter:
            continue
        month_path = os.path.join(mensuel_dir, month_name)
        if not os.path.isdir(month_path):
            continue

        for unit_name in os.listdir(month_path):
            unit_path = os.path.join(month_path, unit_name)
            if not os.path.isdir(unit_path):
                continue
            xlsx_files = _find_all_psycho_xlsx(unit_path, include_total=False)
            if not xlsx_files:
                continue
            # نجمع جميع الملفات الموجودة للوحدة في ذلك الشهر (مع تجاهل Total.xlsx لمنع الازدواجية)
            for xf in xlsx_files:
                rec = validate_psycho_file(xf)
                etab = rec.etablissement or unit_name
                if etab not in totals:
                    totals[etab] = {k: 0 for k in METRIC_KEYS}
                totals[etab]["enfant"] += rec.enfant
                totals[etab]["adulte"] += rec.adulte
                totals[etab]["entretient"] += rec.entretient
                totals[etab]["relaxation"] += rec.relaxation
                totals[etab]["tests"] += rec.tests
                totals[etab]["orientation"] += rec.orientation

    return totals


def _write_global_workbook(
    output_path: str,
    title_period: str,
    annee: str,
    unit_totals: dict[str, dict[str, int]],
) -> None:
    """ينشئ ملف إكسل منسّق (نفس تصميم EPSP Batna الرسمي) مع كل الوحدات + سطر TOTAL."""
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Feuil1"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="000000")
    med = Side(style="medium", color="000000")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=med, bottom=med)

    header_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    total_fill = PatternFill(start_color="CBD5E1", end_color="CBD5E1", fill_type="solid")
    auto_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")

    # الترويسة الرسمية
    official_lines = [
        "RÉPUBLIQUE ALGÉRIENNE DÉMOCRATIQUE ET POPULAIRE",
        "MINISTÈRE DE LA SANTÉ",
        "WILAYA DE BATNA",
        "ETABLISSEMENT PUBLIC DE SANTE DE PROXIMITE BATNA",
        "SOUS DIRECTION DES ACTIVITES SANITAIRES",
    ]
    for idx, line in enumerate(official_lines, start=1):
        ws.merge_cells(f"A{idx}:H{idx}")
        c = ws[f"A{idx}"]
        c.value = line
        c.font = Font(name="Calibri", size=14, bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[idx].height = 24
        for col in range(1, 9):
            ws.cell(idx, col).border = border_cell

    # العنوان الرئيسي
    ws.merge_cells("A8:H8")
    t = ws["A8"]
    t.value = "ACIVITE DE CONSULTATION PSYCHOLOGIQUE"
    t.font = Font(name="Calibri", size=18, bold=True, underline="single")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[8].height = 32

    # معلومات المؤسسة والفترة
    meta = [
        (10, "ETABLISSEMENT", "EPSP BATNA"),
        (11, "PERIODE", title_period),
        (12, "ANNEE", int(annee) if annee.isdigit() else annee),
    ]
    for r, lbl, val in meta:
        c_lbl = ws.cell(r, 1, lbl)
        c_lbl.font = Font(name="Calibri", size=12, bold=True)
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")
        c_lbl.border = border_cell
        ws.merge_cells(f"B{r}:D{r}")
        c_val = ws.cell(r, 2, val)
        c_val.font = Font(name="Calibri", size=13, bold=True)
        c_val.alignment = Alignment(horizontal="center", vertical="center", readingOrder=2)
        for col in range(2, 5):
            ws.cell(r, col).border = border_cell
        ws.row_dimensions[r].height = 24

    # رؤوس الجدول
    ws.merge_cells("A16:A17")
    ws["A16"].value = "POLYCLINIQUE / UNITE"
    ws.merge_cells("B16:D16")
    ws["B16"].value = "CONSULTATION"
    ws.merge_cells("E16:H16")
    ws["E16"].value = "TYPE DE PRISE EN CHARGE"

    sub_headers = [
        (2, "ENFANT"),
        (3, "ADULTE"),
        (4, "TOTAL"),
        (5, "ENTRETIENT CLINIQUE"),
        (6, "RELAXATION"),
        (7, "TESTS"),
        (8, "ORIENTATION"),
    ]
    for r in (16, 17):
        for col in range(1, 9):
            c = ws.cell(r, col)
            c.fill = header_fill
            c.border = border_cell
            c.font = Font(name="Calibri", size=12, bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col, text in sub_headers:
        ws.cell(17, col, text)

    ws.row_dimensions[16].height = 26
    ws.row_dimensions[17].height = 36

    # بيانات الوحدات
    start_row = 18
    sorted_units = sorted(unit_totals.keys())
    for i, unit_name in enumerate(sorted_units):
        r = start_row + i
        vals = unit_totals[unit_name]

        c_name = ws.cell(r, 1, unit_name)
        c_name.font = Font(name="Calibri", size=12, bold=True)
        c_name.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
        c_name.border = border_cell

        data_cols = [
            (2, vals["enfant"]),
            (3, vals["adulte"]),
            (5, vals["entretient"]),
            (6, vals["relaxation"]),
            (7, vals["tests"]),
            (8, vals["orientation"]),
        ]
        for col, v in data_cols:
            c = ws.cell(r, col, v)
            c.font = Font(name="Calibri", size=12)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.number_format = "#,##0"
            c.border = border_cell

        c_tot = ws.cell(r, 4, f"=SUM(B{r}:C{r})")
        c_tot.font = Font(name="Calibri", size=12, bold=True)
        c_tot.fill = auto_fill
        c_tot.alignment = Alignment(horizontal="center", vertical="center")
        c_tot.number_format = "#,##0"
        c_tot.border = border_cell

        ws.row_dimensions[r].height = 28

    # سطر TOTAL الكلي في الأسفل
    total_row = start_row + len(sorted_units)
    c_t_lbl = ws.cell(total_row, 1, "TOTAL")
    c_t_lbl.font = Font(name="Calibri", size=13, bold=True)
    c_t_lbl.fill = total_fill
    c_t_lbl.alignment = Alignment(horizontal="center", vertical="center")
    c_t_lbl.border = border_total

    for col in range(2, 9):
        col_letter = get_column_letter(col)
        if sorted_units:
            formula = f"=SUM({col_letter}{start_row}:{col_letter}{total_row - 1})"
        else:
            formula = "=0"
        c = ws.cell(total_row, col, formula)
        c.font = Font(name="Calibri", size=13, bold=True)
        c.fill = total_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.number_format = "#,##0"
        c.border = border_total
    ws.row_dimensions[total_row].height = 28

    # التوقيع أسفل الجدول
    sign_row = total_row + 3
    c_sign = ws.cell(sign_row, 1, "LA COORDINATRICE")
    c_sign.font = Font(name="Calibri", size=13, bold=True)
    ws.row_dimensions[sign_row].height = 26

    # عرض الأعمدة
    col_widths = {
        "A": 40,
        "B": 14,
        "C": 14,
        "D": 14,
        "E": 20,
        "F": 15,
        "G": 14,
        "H": 15,
    }
    for letter, w in col_widths.items():
        ws.column_dimensions[letter].width = w

    # إعدادات الطباعة لصفحة أفقية واحدة
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = f"A1:H{sign_row}"

    wb.save(output_path)


def save_and_aggregate_psycho(
    file_path: str,
    custom_desktop: str | None = None,
    keep_both: bool = False,
) -> dict[str, Any]:
    """يحفظ الملف المرسل في المسار الصحيح ويعيد حساب ملفات GLOBAL و SEMESTRIEL تلقائياً."""
    rec = validate_psycho_file(file_path)
    if not rec.is_valid:
        raise ValueError("الملف يحتوي على أخطاء ولا يمكن حفظه قبل تصحيحها.")

    base_dir = get_base_psycho_dir(custom_desktop)
    year_safe = sanitize_folder_name(rec.annee)
    month_safe = sanitize_folder_name(rec.mois)
    unit_safe = sanitize_folder_name(rec.etablissement)

    year_dir = os.path.join(base_dir, year_safe)
    mensuel_dir = os.path.join(year_dir, "MENSUEL")
    month_dir = os.path.join(mensuel_dir, month_safe)
    unit_dir = os.path.join(month_dir, unit_safe)
    mensuel_global_dir = os.path.join(mensuel_dir, "GLOBAL")

    semestriel_dir = os.path.join(year_dir, "SEMESTRIEL")
    s1_dir = os.path.join(semestriel_dir, "S1 (JANVIER - JUIN)")
    s2_dir = os.path.join(semestriel_dir, "S2 (JUILLET - DECEMBRE)")
    sem_global_dir = os.path.join(semestriel_dir, "GLOBAL")

    for d in (unit_dir, mensuel_global_dir, s1_dir, s2_dir, sem_global_dir):
        os.makedirs(d, exist_ok=True)

    total_unit_file = os.path.join(unit_dir, f"{unit_safe} Total.xlsx")
    if keep_both:
        dest_file = _unique_psycho_dest(unit_dir, os.path.basename(file_path))
    else:
        for existing in os.listdir(unit_dir):
            if existing.lower().endswith(".xlsx"):
                try:
                    os.remove(os.path.join(unit_dir, existing))
                except OSError:
                    pass
        dest_file = os.path.join(unit_dir, os.path.basename(file_path))
    shutil.copy2(file_path, dest_file)

    # إذا وُجد ملفان أو أكثر لنفس الوحدة في نفس الشهر -> إنشاء <اسم الوحدة> Total.xlsx
    unit_raw_files = _find_all_psycho_xlsx(unit_dir, include_total=False)
    created_unit_total = None
    if len(unit_raw_files) >= 2:
        u_sum = {k: 0 for k in METRIC_KEYS}
        for xf in unit_raw_files:
            r_x = validate_psycho_file(xf)
            for k in METRIC_KEYS:
                u_sum[k] += int(getattr(r_x, k, 0) or 0)
        _write_global_workbook(total_unit_file, f"{rec.mois} - TOTAL", rec.annee, {rec.etablissement: u_sum})
        created_unit_total = total_unit_file
    elif os.path.isfile(total_unit_file):
        try:
            os.remove(total_unit_file)
        except OSError:
            pass

    # 1. تحديث ملف الشهر (كل الوحدات في هذا الشهر + TOTAL)
    month_totals = _collect_unit_totals(year_dir, months_filter={rec.mois})
    month_global_file = os.path.join(month_dir, f"GLOBAL_{month_safe}_{year_safe}.xlsx")
    _write_global_workbook(month_global_file, rec.mois, rec.annee, month_totals)

    # 2. تحديث ملف GLOBAL الشهري الكلي للسنة (كل الأشهر × كل الوحدات + TOTAL)
    all_totals = _collect_unit_totals(year_dir, months_filter=None)
    mensuel_global_file = os.path.join(mensuel_global_dir, f"GLOBAL_PSYCHOLOGIE_{year_safe}.xlsx")
    _write_global_workbook(mensuel_global_file, "GLOBAL MENSUEL (TOUS LES MOIS)", rec.annee, all_totals)

    # 3. تحديث ملفات SEMESTRIEL (S1: جانفي->جوان، S2: جويلية->ديسمبر، GLOBAL ANNUEL)
    s1_totals = _collect_unit_totals(year_dir, months_filter=S1_MONTHS)
    s1_file = os.path.join(s1_dir, f"GLOBAL_S1_{year_safe}.xlsx")
    _write_global_workbook(s1_file, "SEMESTRE 1 (JANVIER - JUIN)", rec.annee, s1_totals)

    s2_totals = _collect_unit_totals(year_dir, months_filter=S2_MONTHS)
    s2_file = os.path.join(s2_dir, f"GLOBAL_S2_{year_safe}.xlsx")
    _write_global_workbook(s2_file, "SEMESTRE 2 (JUILLET - DECEMBRE)", rec.annee, s2_totals)

    sem_global_file = os.path.join(sem_global_dir, f"GLOBAL_ANNUEL_{year_safe}.xlsx")
    _write_global_workbook(sem_global_file, "GLOBAL ANNUEL (S1 + S2)", rec.annee, all_totals)

    return {
        "unit_file": dest_file,
        "month_global_file": month_global_file,
        "mensuel_global_file": mensuel_global_file,
        "s1_file": s1_file,
        "s2_file": s2_file,
        "sem_global_file": sem_global_file,
        "units_in_year": len(all_totals),
        "units_in_month": len(month_totals),
        "annee": rec.annee,
        "mois": rec.mois,
        "etablissement": rec.etablissement,
        "unit_total_file": created_unit_total,
        "unit_files_count": len(unit_raw_files),
    }


def get_available_psycho_years(custom_desktop: str | None = None) -> list[str]:
    base_dir = get_base_psycho_dir(custom_desktop)
    if not os.path.isdir(base_dir):
        return ["2026"]
    years = sorted(
        [d for d in os.listdir(base_dir) if os.path.isdir(os.path.join(base_dir, d)) and re.fullmatch(r"20\d{2}", d)],
        reverse=True,
    )
    return years or ["2026"]


def get_psycho_summary_rows(annee: str, custom_desktop: str | None = None) -> list[dict[str, Any]]:
    year_dir = os.path.join(get_base_psycho_dir(custom_desktop), sanitize_folder_name(annee))
    mensuel_dir = os.path.join(year_dir, "MENSUEL")
    rows: list[dict[str, Any]] = []
    if not os.path.isdir(mensuel_dir):
        return rows

    months_found = [
        d for d in os.listdir(mensuel_dir)
        if os.path.isdir(os.path.join(mensuel_dir, d)) and d.upper() != "GLOBAL"
    ]
    # ترتيب الأشهر حسب التسلسل الطبيعي
    def sort_key(m: str) -> int:
        nm = normalize_month(m)
        return MONTH_ORDER.index(nm) if nm in MONTH_ORDER else 99

    for m in sorted(months_found, key=sort_key):
        m_path = os.path.join(mensuel_dir, m)
        for u in sorted(os.listdir(m_path)):
            u_path = os.path.join(m_path, u)
            if not os.path.isdir(u_path):
                continue
            files = [f for f in os.listdir(u_path) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
            if not files:
                continue
            rec = validate_psycho_file(os.path.join(u_path, files[0]))
            rows.append({
                "mois": m,
                "unit": u,
                "enfant": rec.enfant,
                "adulte": rec.adulte,
                "total": rec.total,
                "entretient": rec.entretient,
                "relaxation": rec.relaxation,
                "tests": rec.tests,
                "orientation": rec.orientation,
            })
    return rows
