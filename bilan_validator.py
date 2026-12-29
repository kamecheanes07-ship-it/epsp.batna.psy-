import math
import unicodedata
import pathlib
# -*- coding: utf-8 -*-
"""
محرك التحقق القوي والشامل من ملفات إحصائيات UDS وحفظها وتجميعها
يحافظ حرفياً على القالب الفارغ (التصميم، الصيغ، قواعد التحقق x14:dataValidation، الملاحظات)
"""

import os
import re
import shutil
import zipfile
import datetime
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from typing import List, Dict, Tuple, Optional
import openpyxl
from openpyxl.utils import get_column_letter

SHEET_TROUBLE = "trouble diagnostique"
SHEET_ORIENTE = "Elève oriente"
SHEET_COMM = "Communication sociele"
REQUIRED_SHEETS = [SHEET_TROUBLE, SHEET_ORIENTE, SHEET_COMM]

VALID_UDS_LIST = [
    "UDS CEM OURTEL BACHIR - PARC A FORAGE -",
    "UDS LYCEE -  BEN  BOULAID -",
    "UDS LYCEE -  KHADIJA OUM ALMOUMINE -",
    "UDS LYCEE  base 07 BOUZOURAN",
    "UDS LYCEE MOHAMED LAID ALKHALIFA",
    "UDS CEM  AMIROUCHE01",
    "UDS CEM  ARAR MOHAMED KECHIDA",
    "UDS LYCEE  MOHAMED BACHIR EL IBRAHIMI",
    "UDS LYCEE  BENFLIS HAMLA1",
    "UDS CEM ROUABEH AMMAR CITE CHIKHI",
    "UDS CEM CHEIKH TAHAR MESSAOUDENE",
    "UDS LYCEE  EL-AMIR ABDELKADER - TAZOULT-",
    "UDS TIMGADE",
    "UDS PIEMENT -  SAFH ELDJABAL-",
]

VALID_TRIMESTRES = [
    "1ER TRIMESTRE",
    "2EME TRIMESTRE",
    "3EME TRIMESTRE",
    "ANNUEL",
]

VALID_SPECIALITES = [
    "Orthophoniste",
    "Neurologue",
    "pédopsychiatre",
    "urologue",
    "Pédiatre",
]

EXCEL_ERRORS = {"#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

CROSS_SHEET_RULES = [
    ([16], 19, "Dyslexie (élèves orienté en consultation spécialisée) اصغر من او تساوي Dyslexie (pris en charge) في الصفحة الاولى"),
    ([17, 18], 20, "dyscalculie+dysgraphie لابد ان يكون اصغر من او تساوي Autres التي تحت Dyslexie"),
    ([19], 21, "retard scolaire (élèves orienté en consultation spécialisée) اصغر من او تساوي retard scolaire (pris en charge) في الصفحة الاولى"),
    ([20], 22, "echec scolaire (élèves orienté en consultation spécialisée) اصغر من او تساوي echec scolaire (pris en charge) في الصفحة الاولى"),
    ([21], 23, "bégaiment (élèves orienté en consultation spécialisée) اصغر من او تساوي bégaiment (pris en charge) في الصفحة الاولى"),
    ([22, 23, 24, 25], 24, "trouble de language+Trouble de l’articulation de la parole + aphasie + dysphasie لابد ان يكون اصغر من او تساوي Autres التي تحت Bégaiment"),
    ([26], 25, "phobie (élèves orienté en consultation spécialisée) اصغر من او تساوي phobie (pris en charge) في الصفحة الاولى"),
    ([27], 26, "anxiété générale (élèves orienté en consultation spécialisée) اصغر من او تساوي anxiété générale (pris en charge) في الصفحة الاولى"),
    ([28, 29, 30, 31, 32], 27, "mutisme sélectif + separation anxieté + Anxiété sociale + trouble panique + Agoraphobie لابد ان يكون اصغر من او تساوي Autres التي تحت anxiété générale"),
    ([33], 28, "addiction (élèves orienté en consultation spécialisée) اصغر من او تساوي addiction (pris en charge) في الصفحة الاولى"),
    ([34], 29, "agressivités (élèves orienté en consultation spécialisée) اصغر من او تساوي agressivités (pris en charge) في الصفحة الاولى"),
    ([35, 36, 37, 38, 39, 40], 30, "le vol + fugues du domicile + mensonges répétés + vandalisme + transgression des règles+ cruauté envers les animaux لابد ان يكون اصغر من او تساوي Autres التي تحت agressivités من الصفحة الاولى"),
    ([41], 31, "TDAH (élèves orienté en consultation spécialisée) اصغر من او تساوي TDAH (pris en charge) في الصفحة الاولى"),
    ([42], 32, "retard mental (élèves orienté en consultation spécialisée) اصغر من او تساوي retard mental (pris en charge) في الصفحة الاولى"),
    ([43], 33, "TSA (élèves orienté en consultation spécialisée) اصغر من او تساوي TSA (pris en charge) في الصفحة الاولى"),
    ([44, 45, 46], 34, "tic+Epilespie+imc لابد ان يكون اصغر من او تساوي Autres التي تحت TSA من الصفحة الاولى"),
    ([47], 35, "anorexie (élèves orienté en consultation spécialisée) اصغر من او تساوي anorexie (pris en charge) في الصفحة الاولى"),
    ([48], 36, "boulimie (élèves orienté en consultation spécialisée) اصغر من او تساوي boulimie (pris en charge) في الصفحة الاولى"),
    ([49, 50], 37, "pica + mérycisme لابد ان يكون اصغر من او تساوي Autres التي تحت boulimie من الصفحة الاولى"),
    ([51], 38, "enurésie (élèves orienté en consultation spécialisée) اصغر من او تساوي enurésie (pris en charge) في الصفحة الاولى"),
    ([52], 39, "Encoprésie (élèves orienté en consultation spécialisée) اصغر من او تساوي Encoprésie (pris en charge) في الصفحة الاولى"),
    ([53, 54, 55, 56, 57, 58], 41, "schizophrénie+bipolaire+TOC+Trichotillomanie+PTSD+dépression لابد ان يكون اصغر من او تساوي Autres الكبير والاخير في الصفحة الاولى"),
]

LEVEL_NAMES = ["Préscol", "Prim", "Moyen", "Second"]
MAX_REASONABLE_CELL_VALUE = 10000

EXPECTED_WS1_ROWS = {19: 'dyslexie', 20: 'autres', 21: 'retard scolaire', 22: 'echec scolaire', 23: 'bégaiement', 24: 'autres', 25: 'phobie', 26: 'anxiété générale', 27: 'autres', 28: 'addictions', 29: 'agressivités', 30: 'autres', 31: "tadah = trouble déficitaire de l'attention avec ou sans hyperactivité", 32: 'retard mental', 33: 'tsa= trouble de spectre autistique', 34: 'autres', 35: 'anorexie', 36: 'boulimie', 37: 'autres', 38: 'enurésie', 39: 'encoprésie', 40: 'autres', 41: 'autres'}
EXPECTED_WS2_ROWS = {16: 'dyslexie', 17: 'dyscalculie', 18: 'dysgraphie', 19: 'retard scolaire', 20: 'echec scolaire', 21: 'bégaiement', 22: 'trouble du langage', 23: 'trouble de l’articulation de la parole', 24: 'aphasie', 25: 'dysphasie', 26: 'phobie', 27: 'anxiété générale', 28: 'mutisme sélectif', 29: 'separation anxieté', 30: 'anxiété sociale', 31: 'trouble panique', 32: 'agoraphobie', 33: 'addictions', 34: 'agressivités', 35: 'le vol', 36: 'fugues du domicile', 37: 'mensonges répétés', 38: 'vandalisme intentionnel', 39: 'transgression des règles', 40: 'cruauté envers les animaux', 41: 'tdah', 42: 'retard mental', 43: 'tsa', 44: 'tic', 45: 'epilepsie', 46: 'imc', 47: 'anorexie', 48: 'boulimie', 49: 'pica', 50: 'mérycisme', 51: 'enurésie', 52: 'encoprésie', 53: 'schizophrénie', 54: 'bipolaire', 55: 'toc', 56: 'trichotillomanie', 57: 'ptsd', 58: 'dépression'}


@dataclass
class ValidationErrorItem:
    sheet: str
    cell: str
    message: str


@dataclass
class ValidationResult:
    is_valid: bool
    uds: str
    annee: str
    trimestre: str
    errors: List[ValidationErrorItem]
    is_empty_file: bool = False


def _norm(val) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _int_num(val) -> Tuple[Optional[int], str]:
    """
    يتحقق بدقة أن القيمة عدد صحيح غير سالب (>= 0).
    يرجع: (القيمة الصحيحة، سبب الخطأ أو "" إذا كانت سليمة).
    """
    if val is None or (isinstance(val, str) and val.strip() == ""):
        return 0, ""
    if isinstance(val, bool):
        return None, f"قيمة منطقية غير صالحة في خانة الأرقام: {val}"
    if isinstance(val, int):
        if val < 0:
            return None, f"لا يمكن إدخال عدد سالب ({val})"
        return val, ""
    if isinstance(val, float):
        if val < 0:
            return None, f"لا يمكن إدخال عدد سالب ({val})"
        if not val.is_integer():
            return None, f"لا يمكن إدخال عدد عشري/فاصلة ({val})؛ يجب أن يكون عدداً صحيحاً"
        return int(val), ""
    if isinstance(val, str):
        s = val.strip()
        if s.startswith("="):
            return None, f"تم إدخال صيغة غير متوقعة في خلية إدخال الأرقام: {s}"
        s_dot = s.replace(",", ".")
        try:
            f = float(s_dot)
            if f < 0:
                return None, f"لا يمكن إدخال عدد سالب ({s})"
            if not f.is_integer():
                return None, f"لا يمكن إدخال عدد عشري ({s})؛ يجب أن يكون عدداً صحيحاً"
            return int(f), ""
        except ValueError:
            return None, f"قيمة نصية غير صالحة في خلية الأرقام: '{s}'"
    return None, f"قيمة غير صالحة: {val}"


def _match_in_list(val: str, valid_list: List[str]) -> Optional[str]:
    nv = _norm(val)
    for item in valid_list:
        if _norm(item) == nv:
            return item
    return None


def _row_label_ws1(ws1, r: int) -> str:
    a = _norm(ws1.cell(r, 1).value)
    b = _norm(ws1.cell(r, 2).value)
    if a and b:
        return f"{a} / {b}"
    return b or a or f"صف {r}"


def _row_label_ws2(ws2, r: int) -> str:
    return _norm(ws2.cell(r, 1).value) or f"صف {r}"


def _check_formula_refs(formula: str, expected_refs: List[str]) -> bool:
    """يتحقق أن الصيغة تحتوي على المراجع الصحيحة للخلايا أو النطاق."""
    f_up = formula.upper().replace("$", "")
    if not f_up.startswith("="):
        return False
    # إذا كانت صيغة SUM(D19:G19) مثلاً
    if "SUM" in f_up and len(expected_refs) >= 2:
        first, last = expected_refs[0].upper(), expected_refs[-1].upper()
        if f"{first}:{last}" in f_up:
            return True
    return all(ref.upper() in f_up for ref in expected_refs)


def validate_bilan_file(filepath: str) -> ValidationResult:
    errors: List[ValidationErrorItem] = []

    if not os.path.isfile(filepath):
        return ValidationResult(False, "", "", "", [ValidationErrorItem("الملف", "-", "الملف غير موجود.")])

    try:
        wb_f = openpyxl.load_workbook(filepath, data_only=False)
        wb_v = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        return ValidationResult(False, "", "", "", [ValidationErrorItem("الملف", "-", f"تعذر فتح ملف إكسل: {e}")])

    for s in REQUIRED_SHEETS:
        if s not in wb_f.sheetnames:
            errors.append(ValidationErrorItem("بنية الملف", "-", f"الورقة المطلوبة '{s}' غير موجودة في الملف."))

    if errors:
        return ValidationResult(False, "", "", "", errors)

    ws1, ws2, ws3 = wb_f[SHEET_TROUBLE], wb_f[SHEET_ORIENTE], wb_f[SHEET_COMM]
    ws1_v, ws2_v, _ = wb_v[SHEET_TROUBLE], wb_v[SHEET_ORIENTE], wb_v[SHEET_COMM]

    # فحص مسبق: هل الملف يحتوي على أي بيانات مدخلة؟
    total_entries = 0
    for r in range(19, 42):
        for c_idx in list(range(4, 8)) + list(range(9, 13)) + list(range(14, 18)):
            v, err_msg = _int_num(ws1.cell(r, c_idx).value)
            if err_msg or (v is not None and v > 0):
                total_entries += 1
    for r in range(16, 59):
        for c_idx in list(range(4, 8)) + list(range(9, 13)):
            v, err_msg = _int_num(ws2.cell(r, c_idx).value)
            if err_msg or (v is not None and v > 0):
                total_entries += 1
    for r in range(17, 27):
        for c_idx in range(6, 13):
            v, err_msg = _int_num(ws3.cell(r, c_idx).value)
            if err_msg or (v is not None and v > 0):
                total_entries += 1
        # أي نص إضافي في التيمات (غير T1: .. T10 الافتراضية)
        a_txt = _norm(ws3.cell(r, 1).value)
        if a_txt and not re.match(r"^T\d+\s*:?$", a_txt):
            total_entries += 1

    # 1. التحقق الصارم من الدوال (Formulas) ومراجعها في الورقتين 1 و 2
    formula_errors: List[ValidationErrorItem] = []
    for r in range(19, 42):
        lbl = _row_label_ws1(ws1, r)
        expected_map = {
            "H": [f"D{r}", f"E{r}", f"F{r}", f"G{r}"],
            "M": [f"I{r}", f"J{r}", f"K{r}", f"L{r}"],
            "R": [f"N{r}", f"O{r}", f"P{r}", f"Q{r}"],
            "S": [f"R{r}", f"M{r}", f"H{r}"],
        }
        for col_letter, refs in expected_map.items():
            f_val = ws1[f"{col_letter}{r}"].value
            if not (isinstance(f_val, str) and f_val.startswith("=")):
                formula_errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_letter}{r}",
                    f"الدالة (Function) مفقودة أو تم استبدالها برقم ثابت في {col_letter}{r} ({lbl})."
                ))
            elif not _check_formula_refs(f_val, refs):
                formula_errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_letter}{r}",
                    f"تم تعديل صيغة الدالة بشكل خاطئ في {col_letter}{r} ({lbl}): {f_val}"
                ))

    for r in range(16, 59):
        lbl2 = _row_label_ws2(ws2, r)
        expected_map2 = {
            "H": [f"D{r}", f"E{r}", f"F{r}", f"G{r}"],
            "M": [f"I{r}", f"J{r}", f"K{r}", f"L{r}"],
            "N": [f"M{r}", f"H{r}"],
        }
        for col_letter, refs in expected_map2.items():
            f_val = ws2[f"{col_letter}{r}"].value
            if not (isinstance(f_val, str) and f_val.startswith("=")):
                formula_errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_letter}{r}",
                    f"الدالة (Function) مفقودة أو تم استبدالها برقم ثابت في {col_letter}{r} ({lbl2})."
                ))
            elif not _check_formula_refs(f_val, refs):
                formula_errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_letter}{r}",
                    f"تم تعديل صيغة الدالة بشكل خاطئ في {col_letter}{r} ({lbl2}): {f_val}"
                ))

    # 2. قراءة والتحقق من البيانات التعريفية (UDS، السنة، الفصل)
    uds_values = {}
    trim_values = {}
    annee_values = {}
    meta_errors: List[ValidationErrorItem] = []

    for sname, ws in [(SHEET_TROUBLE, ws1), (SHEET_ORIENTE, ws2), (SHEET_COMM, ws3)]:
        u_raw = _norm(ws["B9"].value)
        if u_raw.upper() == "EPSP BATNA":
            meta_errors.append(ValidationErrorItem(
                sname, "B9",
                "هذا الملف مجمّع باسم (EPSP BATNA) وليس ملف وحدة UDS فردية؛ لا يمكن إدخاله كملف وحدة."
            ))
        else:
            u_match = _match_in_list(u_raw, VALID_UDS_LIST)
            if not u_match:
                meta_errors.append(ValidationErrorItem(
                    sname, "B9",
                    "قم بالضغط على السهم الموجود على يمين الخانة لاختيار وحدة الكشف و المتابعة التابعين لها"
                ))
            else:
                uds_values[sname] = u_match

        t_raw = ws["B11"].value
        t_match = _match_in_list(str(t_raw or ""), VALID_TRIMESTRES)
        if not t_match:
            meta_errors.append(ValidationErrorItem(
                sname, "B11",
                "قم بالضغط على السهم الموجود على يمين الخانة لاختيار الفصل المناسب"
            ))
        else:
            trim_values[sname] = t_match

        a_raw = _norm(ws["B10"].value)
        if not a_raw:
            meta_errors.append(ValidationErrorItem(sname, "B10", "خانة السنة الدراسية (Annee scolaire) فارغة."))
        elif not re.match(r"^\d{4}\s*[/\-]\s*\d{4}$", a_raw):
            meta_errors.append(ValidationErrorItem(sname, "B10", f"صيغة السنة الدراسية غير صحيحة ('{a_raw}')؛ مثال صحيح: 2026/2027"))
        else:
            annee_values[sname] = re.sub(r"\s+", "", a_raw)

    uds_final = uds_values.get(SHEET_TROUBLE) or next(iter(uds_values.values()), "")
    trim_final = trim_values.get(SHEET_TROUBLE) or next(iter(trim_values.values()), "")
    annee_final = annee_values.get(SHEET_TROUBLE) or next(iter(annee_values.values()), "")

    # إذا كان الملف فارغاً تماماً ودواله سليمة -> يميز كقالب فارغ بدون أخطاء وهمية
    if total_entries == 0 and not formula_errors:
        return ValidationResult(
            is_valid=False,
            uds=uds_final,
            annee=annee_final,
            trimestre=trim_final,
            errors=[],
            is_empty_file=True,
        )

    errors.extend(formula_errors)
    errors.extend(meta_errors)

    if len(set(uds_values.values())) > 1:
        errors.append(ValidationErrorItem("تطابق الأوراق", "B9", "اسم وحدة الكشف والمتابعة (UDS) غير متطابق بين الأوراق الثلاث."))
    if len(set(trim_values.values())) > 1:
        errors.append(ValidationErrorItem("تطابق الأوراق", "B11", "الفصل المختار (Trimestre) غير متطابق بين الأوراق الثلاث."))
    if len(set(annee_values.values())) > 1:
        errors.append(ValidationErrorItem("تطابق الأوراق", "B10", "السنة الدراسية (Annee scolaire) غير متطابقة بين الأوراق الثلاث."))

    if _norm(trim_final) == "ANNUEL":
        errors.append(ValidationErrorItem(
            "نوع الملف", "B11",
            "تم اختيار (ANNUEL) في خانة الفصل؛ ملف ANNUEL يحسبه التطبيق تلقائياً من الفصول الثلاثة ولا يُحفظ يدوياً."
        ))

    # 2b. التحقق الوزاري من عدم تغيير ترتيب الصفوف أو أسماء الاضطرابات (منع إدراج/حذف صفوف)
    for r, exp_lbl in EXPECTED_WS1_ROWS.items():
        actual_lbl = _norm(ws1.cell(r, 2).value or ws1.cell(r, 1).value).lower()
        if actual_lbl != exp_lbl:
            errors.append(ValidationErrorItem(
                SHEET_TROUBLE, f"A{r}:B{r}",
                f"تم تغيير اسم أو ترتيب الاضطراب في الصف {r}: المتوقع '{exp_lbl}' والموجود '{actual_lbl}'."
            ))
    for r, exp_lbl in EXPECTED_WS2_ROWS.items():
        actual_lbl = _norm(ws2.cell(r, 1).value).lower()
        if actual_lbl != exp_lbl:
            errors.append(ValidationErrorItem(
                SHEET_ORIENTE, f"A{r}",
                f"تم تغيير اسم أو ترتيب الاضطراب في الصف {r}: المتوقع '{exp_lbl}' والموجود '{actual_lbl}'."
            ))

    # 3. التحقق من الأرقام والمنطق في الورقة الأولى: trouble diagnostique (19..41)
    for r in range(19, 42):
        lbl = _row_label_ws1(ws1, r)
        for col_letter in ["H", "M", "R", "S"]:
            v_val = ws1_v[f"{col_letter}{r}"].value
            if isinstance(v_val, str) and v_val in EXCEL_ERRORS and not (col_letter == "S" and v_val == "#DIV/0!"):
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_letter}{r}",
                    f"خطأ في نتيجة الدالة في الخلية {col_letter}{r} ({lbl}): {v_val}"
                ))

        for c_idx in list(range(4, 8)) + list(range(9, 13)) + list(range(14, 18)):
            val = ws1.cell(r, c_idx).value
            _, err_msg = _int_num(val)
            if err_msg:
                col_l = get_column_letter(c_idx)
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_l}{r}",
                    f"({lbl}): {err_msg}"
                ))

        # التحقق من تطابق القيم المحسوبة المخزنة (H, M, R) مع المجموع الفعلي
        d_g = [_int_num(ws1.cell(r, c).value)[0] or 0 for c in range(4, 8)]
        i_l = [_int_num(ws1.cell(r, c).value)[0] or 0 for c in range(9, 13)]
        n_q = [_int_num(ws1.cell(r, c).value)[0] or 0 for c in range(14, 18)]
        for col_l, expected_sum in [("H", sum(d_g)), ("M", sum(i_l)), ("R", sum(n_q))]:
            cached = ws1_v[f"{col_l}{r}"].value
            if isinstance(cached, (int, float)) and int(round(cached)) != expected_sum:
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_l}{r}",
                    f"({lbl}): القيمة المحسوبة المخزنة في {col_l}{r} ({cached}) لا تطابق المجموع الفعلي ({expected_sum})؛ افتح الملف في إكسل واضغط حفظ لإعادة الحساب."
                ))
        for c_idx in list(range(4, 8)) + list(range(9, 13)) + list(range(14, 18)):
            v_chk, e_chk = _int_num(ws1.cell(r, c_idx).value)
            if not e_chk and v_chk > MAX_REASONABLE_CELL_VALUE:
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{get_column_letter(c_idx)}{r}",
                    f"({lbl}): قيمة ضخمة غير منطقية ({v_chk})؛ يرجى التحقق من عدم وجود خطأ مطبعي."
                ))

        for idx, level in enumerate(LEVEL_NAMES):
            vd, ed = _int_num(ws1.cell(r, 4 + idx).value)
            vi, ei = _int_num(ws1.cell(r, 9 + idx).value)
            vn, en = _int_num(ws1.cell(r, 14 + idx).value)
            if not ed and not ei and not en and vn > (vd + vi):
                col_n = get_column_letter(14 + idx)
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_n}{r}",
                    f"[{level}] ({lbl}): Elèves pris en charge ({vn}) أكبر من مجموع التلاميذ الجدد والقدامى ({vd + vi})."
                ))

    # 4. التحقق من الأرقام والتخصصات في الورقة الثانية: Elève oriente (16..58)
    for r in range(16, 59):
        lbl2 = _row_label_ws2(ws2, r)
        for col_letter in ["H", "M", "N"]:
            v_val = ws2_v[f"{col_letter}{r}"].value
            if isinstance(v_val, str) and v_val in EXCEL_ERRORS and not (col_letter == "N" and v_val == "#DIV/0!"):
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_letter}{r}",
                    f"خطأ في نتيجة الدالة في الخلية {col_letter}{r} ({lbl2}): {v_val}"
                ))

        d_g2 = [_int_num(ws2.cell(r, c).value)[0] or 0 for c in range(4, 8)]
        i_l2 = [_int_num(ws2.cell(r, c).value)[0] or 0 for c in range(9, 13)]
        for col_l, expected_sum in [("H", sum(d_g2)), ("M", sum(i_l2))]:
            cached = ws2_v[f"{col_l}{r}"].value
            if isinstance(cached, (int, float)) and int(round(cached)) != expected_sum:
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_l}{r}",
                    f"({lbl2}): القيمة المحسوبة المخزنة في {col_l}{r} ({cached}) لا تطابق المجموع الفعلي ({expected_sum})؛ افتح الملف في إكسل واضغط حفظ لإعادة الحساب."
                ))
        for c_idx in list(range(4, 8)) + list(range(9, 13)):
            v_chk, e_chk = _int_num(ws2.cell(r, c_idx).value)
            if not e_chk and v_chk > MAX_REASONABLE_CELL_VALUE:
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{get_column_letter(c_idx)}{r}",
                    f"({lbl2}): قيمة ضخمة غير منطقية ({v_chk})؛ يرجى التحقق من عدم وجود خطأ مطبعي."
                ))

        row_has_data = False
        for idx, level in enumerate(LEVEL_NAMES):
            col_d = 4 + idx
            col_i = 9 + idx
            v_d, ed = _int_num(ws2.cell(r, col_d).value)
            v_i, ei = _int_num(ws2.cell(r, col_i).value)
            col_dl = get_column_letter(col_d)
            col_il = get_column_letter(col_i)

            if ed:
                errors.append(ValidationErrorItem(SHEET_ORIENTE, f"{col_dl}{r}", f"({lbl2}): {ed}"))
            if ei:
                errors.append(ValidationErrorItem(SHEET_ORIENTE, f"{col_il}{r}", f"({lbl2}): {ei}"))

            if not ed and not ei:
                if v_d > 0 or v_i > 0:
                    row_has_data = True
                if v_i > v_d:
                    errors.append(ValidationErrorItem(
                        SHEET_ORIENTE, f"{col_il}{r}",
                        f"[{level}] ({lbl2}): Elèves pris en charge ({v_i}) اصغر من او تساوي Elèves oriente ({v_d})"
                    ))

        spec_val = ws2.cell(r, 2).value
        spec_norm = _norm(spec_val)
        if spec_norm:
            if not _match_in_list(spec_norm, VALID_SPECIALITES):
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"B{r}",
                    f"({lbl2}): اضغط على السهم الموجود على يمين الخانة المختارة و اختر التخصص الطبي المناسب"
                ))
        elif row_has_data:
            errors.append(ValidationErrorItem(
                SHEET_ORIENTE, f"B{r}",
                f"({lbl2}): اضغط على السهم الموجود على يمين الخانة المختارة و اختر التخصص الطبي المناسب"
            ))

    # 5. التحقق من قواعد الربط بين الورقة الثانية (D..G) والورقة الأولى (N..Q)
    for or_rows, td_row, msg in CROSS_SHEET_RULES:
        for idx, level in enumerate(LEVEL_NAMES):
            or_col = 4 + idx
            td_col = 14 + idx
            or_sum = 0
            valid_or = True
            for r in or_rows:
                v, err_m = _int_num(ws2.cell(r, or_col).value)
                if err_m:
                    valid_or = False
                else:
                    or_sum += v
            td_val, err_td = _int_num(ws1.cell(td_row, td_col).value)
            if valid_or and not err_td and or_sum > td_val:
                rows_lbl = "+".join(f"{get_column_letter(or_col)}{r}" for r in or_rows)
                td_lbl = f"{get_column_letter(td_col)}{td_row}"
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, rows_lbl,
                    f"[{level}] {msg} ({rows_lbl}={or_sum} > {SHEET_TROUBLE}!{td_lbl}={td_val})"
                ))

    # 6. التحقق الشامل من الورقة الثالثة: Communication sociele (17..26)
    for r in range(17, 27):
        row_num_total = 0
        row_has_num_err = False
        for c_idx in range(6, 13):
            val = ws3.cell(r, c_idx).value
            v_num, err_m = _int_num(val)
            if err_m:
                row_has_num_err = True
                col_l = get_column_letter(c_idx)
                errors.append(ValidationErrorItem(SHEET_COMM, f"{col_l}{r}", f"صف {r}: {err_m}"))
            else:
                row_num_total += v_num

        theme_txt = _norm(ws3.cell(r, 1).value)
        theme_filled = bool(theme_txt and not re.match(r"^T\d+\s*:?$", theme_txt))
        date_val = ws3.cell(r, 2).value
        pop_val = _norm(ws3.cell(r, 3).value)
        lieu_val = _norm(ws3.cell(r, 4).value)

        if isinstance(date_val, str) and date_val.strip() in EXCEL_ERRORS:
            errors.append(ValidationErrorItem(SHEET_COMM, f"B{r}", f"خطأ في خانة التاريخ: {date_val}"))

        if not row_has_num_err and (row_num_total > 0 or theme_filled):
            if not theme_filled:
                errors.append(ValidationErrorItem(SHEET_COMM, f"A{r}", f"صف {r} يحتوي على متدخلين دون كتابة موضوع الحملة (Thème)."))
            if date_val is None or (isinstance(date_val, str) and not date_val.strip()):
                errors.append(ValidationErrorItem(SHEET_COMM, f"B{r}", f"صف {r}: تاريخ الحملة (Dates des évenements) مفقود."))
            if not pop_val:
                errors.append(ValidationErrorItem(SHEET_COMM, f"C{r}", f"صف {r}: الفئة المستهدفة (Population cible) مفقودة."))
            if not lieu_val:
                errors.append(ValidationErrorItem(SHEET_COMM, f"D{r}", f"صف {r}: مكان الحملة (Lieu) مفقود."))
            if row_num_total == 0:
                errors.append(ValidationErrorItem(SHEET_COMM, f"F{r}:L{r}", f"صف {r}: تم إدخال حملة دون تحديد عدد المتدخلين في الأعمدة F..L."))

    return ValidationResult(
        is_valid=(len(errors) == 0),
        uds=uds_final,
        annee=annee_final,
        trimestre=trim_final,
        errors=errors,
        is_empty_file=False,
    )


def _sanitize_folder_name(name: str) -> str:
    s = re.sub(r'[<>:"/\\|?*]', '-', name).strip()
    return re.sub(r'\s+', ' ', s)


UDS_ROOT_FOLDER = "Bilan UDS"
UDS_UNITS_SUBFOLDER = "Bilan UDS"
_NON_UDS_TOP_FOLDERS = (
    UDS_ROOT_FOLDER,
    "ACIVITE DE CONSULTATION PSYCHOLOGIQUE",
    "BILAN DES ACTIVITES DSS",
)


def _merge_move_dir(src_dir: str, dst_dir: str) -> None:
    """ينقل محتوى src_dir إلى dst_dir بأمان دون فقدان أي ملف ثم يحذف المجلد القديم إذا فرغ."""
    if not os.path.isdir(src_dir):
        return
    os.makedirs(dst_dir, exist_ok=True)
    for item in list(os.listdir(src_dir)):
        s_path = os.path.join(src_dir, item)
        d_path = os.path.join(dst_dir, item)
        if os.path.isdir(s_path):
            _merge_move_dir(s_path, d_path)
        else:
            if not os.path.exists(d_path):
                shutil.move(s_path, d_path)
            else:
                # احتفظ بالملف الأحدث إذا كانا مختلفين
                try:
                    if os.path.getmtime(s_path) > os.path.getmtime(d_path):
                        os.replace(s_path, d_path)
                    else:
                        os.remove(s_path)
                except OSError:
                    pass
    try:
        if not os.listdir(src_dir):
            os.rmdir(src_dir)
    except OSError:
        pass


def get_uds_dirs(desktop_dir: Optional[str] = None) -> Dict[str, str]:
    if desktop_dir is None:
        desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    root_stats_dir = os.path.join(desktop_dir, "cordinatrice statistics")
    uds_root_dir = os.path.join(root_stats_dir, UDS_ROOT_FOLDER)
    uds_units_dir = os.path.join(uds_root_dir, UDS_UNITS_SUBFOLDER)
    epsp_root_dir = os.path.join(uds_root_dir, "EPSP Batna")
    return {
        "root_stats_dir": root_stats_dir,
        "uds_root_dir": uds_root_dir,
        "uds_units_dir": uds_units_dir,
        "epsp_root_dir": epsp_root_dir,
    }


def migrate_legacy_uds_folders(desktop_dir: Optional[str] = None) -> int:
    """ينقل تلقائياً مجلدات UDS و EPSP Batna القديمة من جذر cordinatrice statistics إلى الهيكل الجديد:
    cordinatrice statistics/Bilan UDS/EPSP Batna/...
    cordinatrice statistics/Bilan UDS/Bilan UDS/<UDS>/...
    دون لمس مجلدي Psychologie و DSS.
    """
    dirs = get_uds_dirs(desktop_dir)
    root_stats_dir = dirs["root_stats_dir"]
    if not os.path.isdir(root_stats_dir):
        return 0
    valid_clean = {_sanitize_folder_name(u).lower() for u in VALID_UDS_LIST}
    moved = 0
    for entry in list(os.listdir(root_stats_dir)):
        if entry in _NON_UDS_TOP_FOLDERS:
            continue
        src_path = os.path.join(root_stats_dir, entry)
        if not os.path.isdir(src_path):
            continue
        if entry == "EPSP Batna":
            _merge_move_dir(src_path, dirs["epsp_root_dir"])
            moved += 1
        elif entry.lower().startswith("uds ") or entry.lower() in valid_clean:
            dst_path = os.path.join(dirs["uds_units_dir"], entry)
            _merge_move_dir(src_path, dst_path)
            moved += 1
    return moved


def get_target_paths(res: ValidationResult, desktop_dir: Optional[str] = None) -> Dict[str, str]:
    migrate_legacy_uds_folders(desktop_dir)
    dirs = get_uds_dirs(desktop_dir)
    uds_root_dir = dirs["uds_root_dir"]
    uds_units_dir = dirs["uds_units_dir"]
    epsp_root_dir = dirs["epsp_root_dir"]
    uds_folder_name = _sanitize_folder_name(res.uds)
    annee_folder_name = _sanitize_folder_name(res.annee)
    trim_folder_name = _sanitize_folder_name(res.trimestre)
    uds_year_dir = os.path.join(uds_units_dir, uds_folder_name, annee_folder_name)
    epsp_year_dir = os.path.join(epsp_root_dir, annee_folder_name)
    dest_trim_file = os.path.join(
        uds_year_dir,
        trim_folder_name,
        f"BILAN_{uds_folder_name}_{annee_folder_name}_{trim_folder_name}.xlsx"
    )
    return {
        "base_dir": uds_units_dir,
        "uds_root_dir": uds_root_dir,
        "uds_units_dir": uds_units_dir,
        "epsp_root_dir": epsp_root_dir,
        "uds_year_dir": uds_year_dir,
        "epsp_year_dir": epsp_year_dir,
        "dest_trim_file": dest_trim_file,
        "uds_folder_name": uds_folder_name,
        "annee_folder_name": annee_folder_name,
        "trim_folder_name": trim_folder_name,
    }


def check_existing_save(res: ValidationResult, desktop_dir: Optional[str] = None) -> Optional[Dict[str, object]]:
    paths = get_target_paths(res, desktop_dir)
    trim_dir = os.path.dirname(paths["dest_trim_file"])
    existing_files = _find_all_xlsx_in_dir(trim_dir)
    if existing_files:
        latest = max(existing_files, key=os.path.getmtime)
        mtime = datetime.datetime.fromtimestamp(os.path.getmtime(latest)).strftime("%Y-%m-%d %H:%M")
        return {
            "path": latest,
            "paths": existing_files,
            "count": len(existing_files),
            "modified_at": mtime,
        }
    return None


def _col_letters_to_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx


def _preserve_root_namespaces(original_xml: bytes, serialized_xml: bytes) -> bytes:
    """Re-adds any xmlns:* declarations from the original root tag dropped by ElementTree (fixes mc:Ignorable errors in Excel)."""
    orig_text = original_xml.decode("utf-8", errors="ignore")
    ser_text = serialized_xml.decode("utf-8", errors="ignore")

    m_orig = re.search(r"<worksheet\b[^>]*>", orig_text)
    m_ser = re.search(r"<worksheet\b[^>]*>", ser_text)
    if not m_orig or not m_ser:
        return serialized_xml

    orig_tag = m_orig.group(0)
    ser_tag = m_ser.group(0)

    orig_ns = re.findall(r'(xmlns(?::[A-Za-z0-9_.-]+)?="[^"]*")', orig_tag)
    missing_ns = []
    for decl in orig_ns:
        prefix = decl.split("=", 1)[0]
        if not re.search(rf"\b{re.escape(prefix)}=", ser_tag):
            missing_ns.append(decl)

    if missing_ns:
        insert_str = " " + " ".join(missing_ns)
        new_ser_tag = ser_tag[:-1] + insert_str + ">"
        ser_text = ser_text[:m_ser.start()] + new_ser_tag + ser_text[m_ser.end():]

    if ser_text.startswith("<?xml"):
        ser_text = re.sub(
            r"<\?xml[^?]*\?>",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            ser_text,
            count=1,
        )
    return ser_text.encode("utf-8")


def _force_full_calc_workbook_xml(wb_xml_bytes: bytes) -> bytes:
    """يُجبر إكسل على إعادة حساب جميع الدوال والمعادلات فوراً عند فتح الملف."""
    text = wb_xml_bytes.decode("utf-8", errors="ignore")
    if "<calcPr" in text:
        def _upd(m: re.Match) -> str:
            tag = m.group(0)
            if "fullCalcOnLoad=" not in tag:
                tag = tag[:-2] + ' fullCalcOnLoad="1"/>' if tag.endswith("/>") else tag[:-1] + ' fullCalcOnLoad="1">'
            else:
                tag = re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', tag)
            if "forceFullCalc=" not in tag:
                tag = tag[:-2] + ' forceFullCalc="1"/>' if tag.endswith("/>") else tag[:-1] + ' forceFullCalc="1">'
            else:
                tag = re.sub(r'forceFullCalc="[^"]*"', 'forceFullCalc="1"', tag)
            return tag
        text = re.sub(r"<calcPr[^>]*/?>", _upd, text, count=1)
    else:
        text = text.replace("</workbook>", '<calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>', 1)
    return text.encode("utf-8")


def _write_cells_preserving_template(
    template_path: str,
    output_path: str,
    cell_updates: Dict[str, Dict[str, object]]
):
    NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", NS_MAIN)

    wb_meta = openpyxl.load_workbook(template_path, read_only=True)
    sheet_to_xml = {sname: f"xl/worksheets/sheet{idx}.xml" for idx, sname in enumerate(wb_meta.sheetnames, start=1)}
    wb_meta.close()

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    tmp_path = output_path + ".tmp"

    with zipfile.ZipFile(template_path, "r") as zin:
        ss_xml_bytes = zin.read("xl/sharedStrings.xml")
        ss_root = ET.fromstring(ss_xml_bytes)
        ss_items = ss_root.findall(f"{{{NS_MAIN}}}si")

        def add_shared_string(text: str) -> int:
            si = ET.SubElement(ss_root, f"{{{NS_MAIN}}}si")
            t = ET.SubElement(si, f"{{{NS_MAIN}}}t")
            if text.startswith(" ") or text.endswith(" "):
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t.text = text
            idx = len(ss_items)
            ss_items.append(si)
            ss_root.set("count", str(int(ss_root.get("count", str(idx))) + 1))
            ss_root.set("uniqueCount", str(len(ss_items)))
            return idx

        xml_to_sheet = {v: k for k, v in sheet_to_xml.items()}
        modified_sheets: Dict[str, bytes] = {}

        for xml_path, sname in xml_to_sheet.items():
            updates = cell_updates.get(sname)
            if not updates:
                continue
            raw_xml = zin.read(xml_path)
            with zin.open(xml_path) as xf:
                for _, (prefix, uri) in ET.iterparse(xf, events=["start-ns"]):
                    if prefix:
                        ET.register_namespace(prefix, uri)

            root = ET.fromstring(raw_xml)
            sheet_data = root.find(f"{{{NS_MAIN}}}sheetData")
            row_map = {int(row_el.get("r")): row_el for row_el in sheet_data.findall(f"{{{NS_MAIN}}}row")}

            # التقاط تنسيق السطر النموذجي الأخير (سطر 26) في ورقة Communication sociele لتطبيقه على أي أسطر إضافية (T11+)
            comm_template_row_attrs: Dict[str, str] = {}
            comm_template_col_styles: Dict[str, str] = {}
            if sname == SHEET_COMM:
                tpl_row_el = row_map.get(26) or row_map.get(18)
                if tpl_row_el is not None:
                    for k, v in tpl_row_el.attrib.items():
                        if k != "r":
                            comm_template_row_attrs[k] = v
                    for tc in tpl_row_el.findall(f"{{{NS_MAIN}}}c"):
                        mc = re.match(r"^([A-Z]+)\d+$", tc.get("r", ""))
                        if mc and tc.get("s") is not None:
                            comm_template_col_styles[mc.group(1)] = tc.get("s")

            def _ensure_styled_comm_row(row_el_target: ET.Element, target_r: int) -> None:
                if sname != SHEET_COMM or target_r <= 26 or not comm_template_col_styles:
                    return
                for k, v in comm_template_row_attrs.items():
                    row_el_target.attrib.setdefault(k, v)
                existing_by_col = {}
                for ec in row_el_target.findall(f"{{{NS_MAIN}}}c"):
                    mc = re.match(r"^([A-Z]+)\d+$", ec.get("r", ""))
                    if mc:
                        existing_by_col[mc.group(1)] = ec
                for c_idx in range(1, 13):
                    cl = get_column_letter(c_idx)
                    st = comm_template_col_styles.get(cl)
                    if cl in existing_by_col:
                        if st is not None and existing_by_col[cl].get("s") is None:
                            existing_by_col[cl].set("s", st)
                    else:
                        new_c = ET.Element(f"{{{NS_MAIN}}}c", {"r": f"{cl}{target_r}"})
                        if st is not None:
                            new_c.set("s", st)
                        inserted_c = False
                        for pos, ec in enumerate(list(row_el_target)):
                            mc = re.match(r"^([A-Z]+)\d+$", ec.get("r", ""))
                            if mc and _col_letters_to_index(mc.group(1)) > c_idx:
                                row_el_target.insert(pos, new_c)
                                inserted_c = True
                                break
                        if not inserted_c:
                            row_el_target.append(new_c)

            for coord, new_val in updates.items():
                m = re.match(r"^([A-Z]+)(\d+)$", coord)
                if not m:
                    continue
                col_letters, row_num_str = m.group(1), m.group(2)
                row_num = int(row_num_str)
                target_col_idx = _col_letters_to_index(col_letters)

                row_el = row_map.get(row_num)
                if row_el is None:
                    row_el = ET.Element(f"{{{NS_MAIN}}}row", {"r": str(row_num)})
                    inserted_row = False
                    for pos, existing_row in enumerate(list(sheet_data)):
                        if int(existing_row.get("r", "0")) > row_num:
                            sheet_data.insert(pos, row_el)
                            inserted_row = True
                            break
                    if not inserted_row:
                        sheet_data.append(row_el)
                    row_map[row_num] = row_el
                _ensure_styled_comm_row(row_el, row_num)

                cell_el = None
                for c in row_el.findall(f"{{{NS_MAIN}}}c"):
                    if c.get("r") == coord:
                        cell_el = c
                        break
                if cell_el is None:
                    cell_el = ET.Element(f"{{{NS_MAIN}}}c", {"r": coord})
                    inserted_cell = False
                    for pos, existing_c in enumerate(list(row_el)):
                        mc = re.match(r"^([A-Z]+)\d+$", existing_c.get("r", ""))
                        if mc and _col_letters_to_index(mc.group(1)) > target_col_idx:
                            row_el.insert(pos, cell_el)
                            inserted_cell = True
                            break
                    if not inserted_cell:
                        row_el.append(cell_el)

                if cell_el.find(f"{{{NS_MAIN}}}f") is not None:
                    continue

                v_el = cell_el.find(f"{{{NS_MAIN}}}v")
                if new_val is None or new_val == "":
                    if "t" in cell_el.attrib:
                        del cell_el.attrib["t"]
                    if v_el is not None:
                        cell_el.remove(v_el)
                elif isinstance(new_val, (int, float)):
                    if "t" in cell_el.attrib:
                        del cell_el.attrib["t"]
                    if v_el is None:
                        v_el = ET.SubElement(cell_el, f"{{{NS_MAIN}}}v")
                    v_el.text = str(int(new_val) if float(new_val).is_integer() else new_val)
                else:
                    ss_idx = add_shared_string(str(new_val))
                    cell_el.set("t", "s")
                    if v_el is None:
                        v_el = ET.SubElement(cell_el, f"{{{NS_MAIN}}}v")
                    v_el.text = str(ss_idx)

            if sname == SHEET_COMM and row_map:
                # ضبط عرض الأعمدة A..E تلقائياً وارتفاع كل سطر (17+) لمنع قصّ النص أو التفافه بشكل سيئ
                col_min_max = {
                    1: (38.0, 54.0),  # A: Thèmes
                    2: (14.5, 16.0),  # B: Dates (DD/MM/YYYY)
                    3: (20.0, 30.0),  # C: Population cible
                    4: (26.0, 38.0),  # D: Lieu
                    5: (20.0, 30.0),  # E: Supports et moyens utilisés
                }
                col_max_line_len = {c: 0 for c in col_min_max}
                row_text_map: Dict[int, Dict[int, str]] = {}

                for coord, val in updates.items():
                    mc_u = re.match(r"^([A-Z]+)(\d+)$", coord)
                    if not mc_u:
                        continue
                    r_u = int(mc_u.group(2))
                    c_u = _col_letters_to_index(mc_u.group(1))
                    if r_u >= 17 and c_u in col_min_max and val is not None:
                        txt_u = str(val).replace("\r\n", "\n").replace("\r", "\n").strip()
                        if txt_u:
                            row_text_map.setdefault(r_u, {})[c_u] = txt_u
                            longest = max((len(part) for part in txt_u.split("\n")), default=0)
                            if longest > col_max_line_len[c_u]:
                                col_max_line_len[c_u] = longest

                # Calculate final column widths
                final_col_widths: Dict[int, float] = {}
                for c_idx, (w_min, w_max) in col_min_max.items():
                    if c_idx == 2:
                        # Date column fits DD/MM/YYYY cleanly unless multi-line
                        needed = max(w_min, min(w_max, col_max_line_len[c_idx] * 1.15 + 3.0))
                    else:
                        factor = 1.05 if c_idx == 1 else 1.02
                        needed = max(w_min, min(w_max, col_max_line_len[c_idx] * factor + 3.0))
                    final_col_widths[c_idx] = round(needed, 2)

                # Apply widths to <cols>
                cols_el = root.find(f"{{{NS_MAIN}}}cols")
                if cols_el is not None:
                    for c_idx, new_w in final_col_widths.items():
                        matched = False
                        for col_el in cols_el.findall(f"{{{NS_MAIN}}}col"):
                            cmin = int(col_el.get("min", "0"))
                            cmax = int(col_el.get("max", "0"))
                            if cmin <= c_idx <= cmax:
                                if cmin == c_idx and cmax == c_idx:
                                    col_el.set("width", str(new_w))
                                    col_el.set("customWidth", "1")
                                    matched = True
                                    break
                        if not matched:
                            new_col_el = ET.Element(f"{{{NS_MAIN}}}col", {
                                "min": str(c_idx),
                                "max": str(c_idx),
                                "width": str(new_w),
                                "customWidth": "1",
                            })
                            cols_el.append(new_col_el)

                # Estimate wrapped line count per row using Excel proportional font heuristic
                def _count_wrapped_lines(text: str, col_w: float, is_bold: bool) -> int:
                    eff_chars = max(8, int(col_w * (0.86 if is_bold else 0.96)))
                    total = 0
                    for para in text.split("\n"):
                        para = para.strip()
                        if not para:
                            total += 1
                            continue
                        words = para.split(" ")
                        cur_len = 0
                        lines_p = 1
                        for w in words:
                            wl = len(w)
                            if cur_len == 0:
                                if wl > eff_chars:
                                    lines_p += (wl - 1) // eff_chars
                                    cur_len = wl % eff_chars or eff_chars
                                else:
                                    cur_len = wl
                            elif cur_len + 1 + wl <= eff_chars:
                                cur_len += 1 + wl
                            else:
                                lines_p += 1
                                if wl > eff_chars:
                                    lines_p += (wl - 1) // eff_chars
                                    cur_len = wl % eff_chars or eff_chars
                                else:
                                    cur_len = wl
                        total += lines_p
                    return max(1, total)

                for r_u, cols_txt in row_text_map.items():
                    row_el_u = row_map.get(r_u)
                    if row_el_u is None:
                        continue
                    max_lines = 1
                    for c_idx, txt_u in cols_txt.items():
                        ln_cnt = _count_wrapped_lines(txt_u, final_col_widths[c_idx], is_bold=(c_idx == 1))
                        if ln_cnt > max_lines:
                            max_lines = ln_cnt
                    # Comfortable vertical padding so top/bottom lines never clip
                    new_ht = round(max(20.0, max_lines * 15.5 + 8.0), 2)
                    row_el_u.set("ht", str(new_ht))
                    row_el_u.set("customHeight", "1")

                max_row_written = max(row_map.keys())
                dim_el = root.find(f"{{{NS_MAIN}}}dimension")
                if dim_el is not None:
                    ref = dim_el.get("ref", "")
                    md = re.match(r"^([A-Z]+\d+):([A-Z]+)(\d+)$", ref)
                    if md and max_row_written > int(md.group(3)):
                        dim_el.set("ref", f"{md.group(1)}:{md.group(2)}{max_row_written}")

            # إعادة حساب القيم المخزّنة (cached <v>) لجميع خلايا المجاميع والنسب المئوية وإزالة أي #DIV/0! قديم
            if sname in (SHEET_TROUBLE, SHEET_ORIENTE):
                def _get_num_from_row(r_el: ET.Element, col_l: str, r_n: int) -> float:
                    coord_t = f"{col_l}{r_n}"
                    for ce in r_el.findall(f"{{{NS_MAIN}}}c"):
                        if ce.get("r") == coord_t:
                            ve = ce.find(f"{{{NS_MAIN}}}v")
                            if ve is not None and ve.text not in (None, ""):
                                try:
                                    return float(ve.text)
                                except ValueError:
                                    return 0.0
                            return 0.0
                    return 0.0

                def _set_cached_v(r_el: ET.Element, col_l: str, r_n: int, val_num: float, is_pct: bool = False) -> None:
                    coord_t = f"{col_l}{r_n}"
                    for ce in r_el.findall(f"{{{NS_MAIN}}}c"):
                        if ce.get("r") == coord_t:
                            if ce.get("t") in ("e", "str"):
                                del ce.attrib["t"]
                            ve = ce.find(f"{{{NS_MAIN}}}v")
                            if ve is None:
                                ve = ET.SubElement(ce, f"{{{NS_MAIN}}}v")
                            if is_pct:
                                ve.text = f"{val_num:.10g}"
                            else:
                                ve.text = str(int(val_num) if float(val_num).is_integer() else round(val_num, 4))
                            return

                if sname == SHEET_TROUBLE:
                    for r_n, r_el in row_map.items():
                        if 19 <= r_n <= 41:
                            h_val = sum(_get_num_from_row(r_el, c, r_n) for c in ("D", "E", "F", "G"))
                            m_val = sum(_get_num_from_row(r_el, c, r_n) for c in ("I", "J", "K", "L"))
                            r_val = sum(_get_num_from_row(r_el, c, r_n) for c in ("N", "O", "P", "Q"))
                            s_val = (r_val / (m_val + h_val) * 100.0) if (m_val + h_val) > 0 else 0.0
                            _set_cached_v(r_el, "H", r_n, h_val)
                            _set_cached_v(r_el, "M", r_n, m_val)
                            _set_cached_v(r_el, "R", r_n, r_val)
                            _set_cached_v(r_el, "S", r_n, s_val, is_pct=True)
                elif sname == SHEET_ORIENTE:
                    for r_n, r_el in row_map.items():
                        if 16 <= r_n <= 58:
                            h_val = sum(_get_num_from_row(r_el, c, r_n) for c in ("D", "E", "F", "G"))
                            m_val = sum(_get_num_from_row(r_el, c, r_n) for c in ("I", "J", "K", "L"))
                            n_val = (m_val / h_val * 100.0) if h_val > 0 else 0.0
                            _set_cached_v(r_el, "H", r_n, h_val)
                            _set_cached_v(r_el, "M", r_n, m_val)
                            _set_cached_v(r_el, "N", r_n, n_val, is_pct=True)

            ser_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            ser_bytes = _preserve_root_namespaces(raw_xml, ser_bytes)
            modified_sheets[xml_path] = _wrap_div_formulas_in_xml(ser_bytes)

        new_ss_bytes = ET.tostring(ss_root, encoding="utf-8", xml_declaration=True)
        ss_text = re.sub(
            r"<\?xml[^?]*\?>",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            new_ss_bytes.decode("utf-8"),
            count=1,
        )
        new_ss_bytes = ss_text.encode("utf-8")

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/sharedStrings.xml":
                    zout.writestr(item, new_ss_bytes)
                elif item.filename == "xl/workbook.xml":
                    zout.writestr(item, _force_full_calc_workbook_xml(zin.read(item.filename)))
                elif item.filename in modified_sheets:
                    zout.writestr(item, modified_sheets[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    shutil.move(tmp_path, output_path)
    # تدقيق تلقائي بعد الحفظ للتأكد من سلامة XML وقواعد التحقق والصيغ
    with zipfile.ZipFile(output_path, "r") as zchk:
        s2_chk = zchk.read("xl/worksheets/sheet2.xml").decode("utf-8", errors="ignore")
        if "dataValidations" not in s2_chk:
            raise RuntimeError("فشل التدقيق بعد الحفظ: قواعد التحقق غير موجودة في الملف الناتج.")

def _extract_numeric_data(filepath: str) -> Dict[str, Dict[str, float]]:
    wb = openpyxl.load_workbook(filepath, data_only=False)
    data = {SHEET_TROUBLE: {}, SHEET_ORIENTE: {}, SHEET_COMM: {}}

    ws1 = wb[SHEET_TROUBLE]
    for r in range(19, 42):
        for c_idx in list(range(4, 8)) + list(range(9, 13)) + list(range(14, 18)):
            v, err = _int_num(ws1.cell(r, c_idx).value)
            if not err and v > 0:
                data[SHEET_TROUBLE][f"{get_column_letter(c_idx)}{r}"] = float(v)

    ws2 = wb[SHEET_ORIENTE]
    for r in range(16, 59):
        for c_idx in list(range(4, 8)) + list(range(9, 13)):
            v, err = _int_num(ws2.cell(r, c_idx).value)
            if not err and v > 0:
                data[SHEET_ORIENTE][f"{get_column_letter(c_idx)}{r}"] = float(v)

    ws3 = wb[SHEET_COMM]
    for r in range(17, 27):
        for c_idx in range(6, 13):
            v, err = _int_num(ws3.cell(r, c_idx).value)
            if not err and v > 0:
                data[SHEET_COMM][f"{get_column_letter(c_idx)}{r}"] = float(v)

    wb.close()
    return data


def _wrap_div_formulas_in_xml(xml_bytes: bytes) -> bytes:
    text = xml_bytes.decode("utf-8", errors="ignore")
    def repl(m):
        attrs = m.group(1) or ""
        formula = m.group(2).strip()
        if "/" in formula and "IFERROR(" not in formula.upper():
            return f"<f{attrs}>IFERROR({formula},0)</f>"
        return m.group(0)
    return re.sub(r"<f(\s+[^>]*)?>([^<]+)</f>", repl, text).encode("utf-8")


def _excel_serial_to_date(val: float) -> Optional[datetime.date]:
    try:
        num = float(val)
    except (ValueError, TypeError):
        return None
    if 30000 <= num <= 65000:
        return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(num)))
    return None


def _normalize_event_date(raw_val: object) -> Tuple[str, str, bool]:
    """Returns (sort_key, display_text, is_real_date) with DD/MM/YYYY formatting and Excel serial decoding."""
    if raw_val is None:
        return ("", "", False)
    if isinstance(raw_val, datetime.datetime):
        d = raw_val.date()
        return (d.strftime("%Y-%m-%d"), d.strftime("%d/%m/%Y"), True)
    if isinstance(raw_val, datetime.date):
        return (raw_val.strftime("%Y-%m-%d"), raw_val.strftime("%d/%m/%Y"), True)
    if isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
        d = _excel_serial_to_date(raw_val)
        if d is not None:
            return (d.strftime("%Y-%m-%d"), d.strftime("%d/%m/%Y"), True)

    s = str(raw_val).replace("\xa0", " ").strip()
    if not s:
        return ("", "", False)

    # Pure Excel serial string (e.g. "46287" or "46287.0" or "46287,0")
    s_num = s.replace(",", ".")
    if re.fullmatch(r"\d{5}(?:\.\d+)?", s_num):
        d = _excel_serial_to_date(float(s_num))
        if d is not None:
            return (d.strftime("%Y-%m-%d"), d.strftime("%d/%m/%Y"), True)

    # Standard date formats (handle leading/trailing text or timestamps)
    iso_m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s]+\d{1,2}:\d{2}(?::\d{2})?)?", s)
    if iso_m:
        try:
            d = datetime.date(int(iso_m.group(1)), int(iso_m.group(2)), int(iso_m.group(3)))
            return (d.strftime("%Y-%m-%d"), d.strftime("%d/%m/%Y"), True)
        except ValueError:
            pass

    dmy_m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?", s)
    if dmy_m:
        try:
            yr = int(dmy_m.group(3))
            if yr < 100:
                yr += 2000
            d = datetime.date(yr, int(dmy_m.group(2)), int(dmy_m.group(1)))
            return (d.strftime("%Y-%m-%d"), d.strftime("%d/%m/%Y"), True)
        except ValueError:
            pass

    # Mixed text containing 5-digit Excel serial numbers (e.g. "46287 / 46288" or multi-line)
    def _replace_serial(match: re.Match) -> str:
        d_tok = _excel_serial_to_date(float(match.group(0)))
        return d_tok.strftime("%d/%m/%Y") if d_tok is not None else match.group(0)

    def _replace_iso(match: re.Match) -> str:
        try:
            d_tok = datetime.date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
            return d_tok.strftime("%d/%m/%Y")
        except ValueError:
            return match.group(0)

    converted = re.sub(r"\b\d{5}\b", _replace_serial, s)
    converted = re.sub(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b", _replace_iso, converted)
    if converted != s:
        m_first = re.search(r"(\d{2})/(\d{2})/(\d{4})", converted)
        if m_first:
            sk = f"{m_first.group(3)}-{m_first.group(2)}-{m_first.group(1)}"
            return (sk, converted, True)
        return (converted.lower(), converted, False)

    return (s.lower(), s, False)


def _strip_placeholder_theme(val: object) -> str:
    if val is None:
        return ""
    s = str(val).replace("\xa0", " ").strip()
    # Skip empty placeholder labels like T1 :, T2 :, ..., T10
    if re.fullmatch(r"T\s*\d+\s*:?", s, flags=re.IGNORECASE):
        return ""
    return s


def _join_unique(items: List[str], sep: str = " / ") -> str:
    seen = set()
    out = []
    for it in items:
        s = str(it or "").strip()
        if not s:
            continue
        k = s.lower()
        if k not in seen:
            seen.add(k)
            out.append(s)
    return s


def _format_uds_label(raw_uds: str) -> str:
    s = re.sub(r"\s+", " ", str(raw_uds or "").strip())
    if not s:
        return ""
    if s.upper().startswith("UDS"):
        return s
    return f"UDS {s}"


def _extract_source_uds_name(wb: openpyxl.Workbook, fallback_path: str) -> str:
    for sn in (SHEET_COMM, SHEET_TROUBLE, SHEET_ORIENTE):
        if sn in wb.sheetnames:
            val = wb[sn]["B9"].value
            if val is not None and str(val).strip():
                v = re.sub(r"\s+", " ", str(val).strip())
                if v.upper() != "EPSP BATNA":
                    return v
    # Fallback: parent folder above year folder (<UDS>/<year>/<trim>/file.xlsx)
    parts = pathlib.Path(fallback_path).parts
    if len(parts) >= 4:
        return parts[-4]
    return ""


def _strip_accents_lower(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text or "")
    no_acc = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return no_acc.lower().strip()


_LIEU_PATTERNS = re.compile(
    r"(?:\bep\s*[:.]|\be\s*\.\s*p\b|\becole\b|\bpri\s+[a-z]|\bprimaire\b"
    r"|\bc\s*\.?\s*e\s*\.?\s*m\b|\bcm\s+[a-z]|\blycee\b|\blyc\b|\bcollege\b"
    r"|\buds\b|\binstitut\b|\bannexe\b|\bcentre\b|\bpolyclinique\b|\bcite\b)",
    flags=re.IGNORECASE,
)

_POP_PATTERNS = re.compile(
    r"(?:\beleve[s]?\b|\bparent[s]?\b|\benseignant[s]?\b|\bprofesseur[s]?\b"
    r"|\bpersonnel\b|\badolescent[s]?\b|\benfant[s]?\b|\bjeune[s]?\b"
    r"|\bprescol(?:aire)?\b|\bmoyen\b|\bsecondaire\b|\bmoy\b|\bsec\b"
    r"|\b[1-5]\s*(?:er|ere|em|eme|ap|am|as|p|m|s)\b)",
    flags=re.IGNORECASE,
)


def _fix_swapped_pop_lieu(c_txt: str, d_txt: str) -> Tuple[str, str]:
    """يصحّح تلقائياً عكس عمود Population cible (C) مع Lieu (D) إذا كانت C اسماً لمؤسسة و D مستوى دراسي/فئة."""
    if not c_txt or not d_txt:
        return c_txt, d_txt
    cn = _strip_accents_lower(c_txt)
    dn = _strip_accents_lower(d_txt)
    c_lieu = len(_LIEU_PATTERNS.findall(cn))
    c_pop = len(_POP_PATTERNS.findall(cn))
    d_lieu = len(_LIEU_PATTERNS.findall(dn))
    d_pop = len(_POP_PATTERNS.findall(dn))

    # swap only when C is clearly a place (lieu > pop) and D is clearly a population/grade (pop > lieu)
    if c_lieu > 0 and d_pop > 0 and c_lieu > c_pop and d_pop > d_lieu:
        return d_txt, c_txt
    return c_txt, d_txt


def _aggregate_communication_by_date(filepaths: List[str]) -> Dict[str, object]:
    """يضع كل حدث في الورقة الثالثة (Communication sociele) في سطر مستقل بالشكل:
    T1 : اسم الحدث (UDS ...)
    مرتباً زمنياً حسب التاريخ دون دمج الأحداث المتوافقة في نفس اليوم.
    """
    events: List[Tuple[Tuple[int, str, int], Dict[str, object]]] = []
    seq = 0

    for fp in filepaths:
        if not os.path.isfile(fp):
            continue
        wb = openpyxl.load_workbook(fp, data_only=True)
        if SHEET_COMM not in wb.sheetnames:
            wb.close()
            continue

        uds_label = _format_uds_label(_extract_source_uds_name(wb, fp))
        ws = wb[SHEET_COMM]
        max_r = max(ws.max_row, 26)
        for r in range(17, max_r + 1):
            a_txt = _strip_placeholder_theme(ws.cell(r, 1).value)
            b_raw = ws.cell(r, 2).value
            c_txt = str(ws.cell(r, 3).value or "").strip()
            d_txt = str(ws.cell(r, 4).value or "").strip()
            c_txt, d_txt = _fix_swapped_pop_lieu(c_txt, d_txt)
            e_txt = str(ws.cell(r, 5).value or "").strip()

            nums: Dict[int, Optional[int]] = {}
            has_num = False
            for c_idx in range(6, 13):  # F..L
                v, err = _int_num(ws.cell(r, c_idx).value)
                if not err and v > 0:
                    nums[c_idx] = int(v)
                    has_num = True
                else:
                    nums[c_idx] = None

            if not any([a_txt, b_raw, c_txt, d_txt, e_txt, has_num]):
                continue

            # إزالة البادئة القديمة "T1 :" إن وُجدت عند إعادة القراءة من ملف ANNUEL
            clean_theme = re.sub(r"^T\s*\d+\s*:\s*", "", a_txt, flags=re.IGNORECASE).strip()

            # إلحاق اسم الوحدة (UDS ...) إذا لم يكن موجوداً بالفعل في نهاية النص
            has_uds_tag = bool(re.search(r"\(\s*UDS\b[^)]*\)\s*$", clean_theme, flags=re.IGNORECASE))
            if not has_uds_tag and uds_label:
                if clean_theme:
                    final_theme = f"{clean_theme} ({uds_label})"
                else:
                    final_theme = f"({uds_label})"
            else:
                final_theme = clean_theme

            sort_key, disp_date, is_date = _normalize_event_date(b_raw)
            order_bucket = 0 if is_date else (1 if disp_date else 2)
            seq += 1
            events.append((
                (order_bucket, sort_key, seq),
                {
                    "theme": final_theme,
                    "date": disp_date or None,
                    "pop": c_txt or None,
                    "lieu": d_txt or None,
                    "support": e_txt or None,
                    "nums": nums,
                },
            ))
        wb.close()

    # Sort chronologically (keeping insertion order for same date)
    events.sort(key=lambda item: item[0])

    # Clear template rows 17..26 (and any extra rows if needed)
    clear_until = max(26, 16 + len(events))
    comm_updates: Dict[str, object] = {}
    for r in range(17, clear_until + 1):
        for c_idx in range(1, 13):
            comm_updates[f"{get_column_letter(c_idx)}{r}"] = None

    for idx, (_sk, ev) in enumerate(events, start=1):
        r = 16 + idx
        if ev["theme"]:
            comm_updates[f"A{r}"] = f"T{idx} : {ev['theme']}"
        else:
            comm_updates[f"A{r}"] = f"T{idx} :"
        comm_updates[f"B{r}"] = ev["date"]
        comm_updates[f"C{r}"] = ev["pop"]
        comm_updates[f"D{r}"] = ev["lieu"]
        comm_updates[f"E{r}"] = ev["support"]
        for c_idx in range(6, 13):
            comm_updates[f"{get_column_letter(c_idx)}{r}"] = ev["nums"][c_idx]

    return comm_updates


def _sum_files(filepaths: List[str]) -> Dict[str, Dict[str, object]]:
    totals = {SHEET_TROUBLE: {}, SHEET_ORIENTE: {}, SHEET_COMM: {}}
    for fp in filepaths:
        if not os.path.isfile(fp):
            continue
        d = _extract_numeric_data(fp)
        for sname, cells in d.items():
            for coord, val in cells.items():
                totals[sname][coord] = totals[sname].get(coord, 0.0) + val
    totals[SHEET_COMM] = _aggregate_communication_by_date(filepaths)
    return totals


def _is_total_summary_file(filename: str) -> bool:
    low = filename.lower()
    return low.endswith(" total.xlsx") or low.endswith("_total.xlsx")


def _find_all_xlsx_in_dir(folder: str, include_total: bool = False) -> List[str]:
    if not os.path.isdir(folder):
        return []
    return [
        os.path.join(folder, fn)
        for fn in sorted(os.listdir(folder))
        if fn.lower().endswith(".xlsx")
        and not fn.startswith("~$")
        and (include_total or not _is_total_summary_file(fn))
    ]


def _update_trim_total_if_multiple(
    trim_dir: str,
    uds_folder_name: str,
    uds_label: str,
    annee_label: str,
    trim_label: str,
    template_filepath: str,
) -> Optional[str]:
    """ينشئ ملف إكسل باسم (<اسم الوحدة> Total.xlsx) داخل نفس مجلد الفصل إذا كان هناك طبيبان/ملفان أو أكثر،
    ويحذفه إذا بقي ملف واحد فقط حتى لا يبقى ملف قديم غير دقيق."""
    total_path = os.path.join(trim_dir, f"{uds_folder_name} Total.xlsx")
    doc_files = _find_all_xlsx_in_dir(trim_dir, include_total=False)
    if len(doc_files) >= 2:
        t_updates = _sum_files(doc_files)
        for sname in REQUIRED_SHEETS:
            t_updates[sname]["B9"] = uds_label
            t_updates[sname]["B10"] = annee_label
            t_updates[sname]["B11"] = trim_label
        _write_cells_preserving_template(template_filepath, total_path, t_updates)
        return total_path
    else:
        if os.path.isfile(total_path):
            try:
                os.remove(total_path)
            except OSError:
                pass
        return None


def _find_first_xlsx_in_dir(folder: str) -> Optional[str]:
    files = _find_all_xlsx_in_dir(folder)
    return files[0] if files else None


def _next_available_filepath(base_filepath: str) -> str:
    if not os.path.exists(base_filepath):
        return base_filepath
    stem, ext = os.path.splitext(base_filepath)
    idx = 2
    while True:
        candidate = f"{stem}_{idx}{ext}"
        if not os.path.exists(candidate):
            return candidate
        idx += 1


def save_and_aggregate(
    source_filepath: str,
    template_filepath: str,
    desktop_dir: Optional[str] = None,
    allow_overwrite: bool = True,
    add_alongside: bool = False,
) -> Dict[str, object]:
    res = validate_bilan_file(source_filepath)
    if not res.is_valid:
        raise ValueError("الملف غير سليم ولا يمكن حفظه.")

    paths = get_target_paths(res, desktop_dir)
    base_dir = paths["base_dir"]
    uds_year_dir = paths["uds_year_dir"]
    epsp_year_dir = paths["epsp_year_dir"]
    dest_trim_file = paths["dest_trim_file"]
    uds_folder_name = paths["uds_folder_name"]
    annee_folder_name = paths["annee_folder_name"]
    trim_folder_name = paths["trim_folder_name"]

    for sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE", "ANNUEL"]:
        os.makedirs(os.path.join(uds_year_dir, sub), exist_ok=True)
        os.makedirs(os.path.join(epsp_year_dir, sub), exist_ok=True)

    trim_dir = os.path.dirname(dest_trim_file)
    existing_in_trim = _find_all_xlsx_in_dir(trim_dir)
    if add_alongside and existing_in_trim:
        dest_trim_file = _next_available_filepath(dest_trim_file)
    else:
        for old_fp in existing_in_trim:
            if not allow_overwrite:
                raise FileExistsError(f"يوجد ملف محفوظ مسبقاً: {old_fp}")
            if os.path.abspath(old_fp) != os.path.abspath(dest_trim_file):
                os.remove(old_fp)
        old_total_fp = os.path.join(trim_dir, f"{uds_folder_name} Total.xlsx")
        if os.path.isfile(old_total_fp):
            os.remove(old_total_fp)

    shutil.copy2(source_filepath, dest_trim_file)

    # إنشاء أو حذف ملف "<اسم الوحدة> Total.xlsx" داخل نفس مجلد الفصل حسب عدد ملفات الأطباء
    uds_trim_total_file = _update_trim_total_if_multiple(
        trim_dir=trim_dir,
        uds_folder_name=uds_folder_name,
        uds_label=res.uds,
        annee_label=res.annee,
        trim_label=res.trimestre,
        template_filepath=template_filepath,
    )

    uds_trims = []
    for t_sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"]:
        uds_trims.extend(_find_all_xlsx_in_dir(os.path.join(uds_year_dir, t_sub)))

    uds_annuel_file = os.path.join(
        uds_year_dir,
        "ANNUEL",
        f"BILAN_{uds_folder_name}_{annee_folder_name}_ANNUEL.xlsx"
    )
    if uds_trims:
        uds_ann_updates = _sum_files(uds_trims)
        for sname in REQUIRED_SHEETS:
            uds_ann_updates[sname]["B9"] = res.uds
            uds_ann_updates[sname]["B10"] = res.annee
            uds_ann_updates[sname]["B11"] = " ANNUEL "
        _write_cells_preserving_template(template_filepath, uds_annuel_file, uds_ann_updates)

    all_uds_dirs = [
        d for d in sorted(os.listdir(base_dir))
        if os.path.isdir(os.path.join(base_dir, d)) and d not in ("EPSP Batna", "ACIVITE DE CONSULTATION PSYCHOLOGIQUE", "BILAN DES ACTIVITES DSS")
    ]

    epsp_trim_sources = []
    for ud in all_uds_dirs:
        epsp_trim_sources.extend(_find_all_xlsx_in_dir(os.path.join(base_dir, ud, annee_folder_name, trim_folder_name)))

    epsp_trim_file = os.path.join(
        epsp_year_dir,
        trim_folder_name,
        f"BILAN_EPSP_Batna_{annee_folder_name}_{trim_folder_name}.xlsx"
    )
    if epsp_trim_sources:
        epsp_t_updates = _sum_files(epsp_trim_sources)
        for sname in REQUIRED_SHEETS:
            epsp_t_updates[sname]["B9"] = "EPSP BATNA"
            epsp_t_updates[sname]["B10"] = res.annee
            epsp_t_updates[sname]["B11"] = res.trimestre
        _write_cells_preserving_template(template_filepath, epsp_trim_file, epsp_t_updates)

    epsp_ann_sources = []
    for ud in all_uds_dirs:
        f_a = _find_first_xlsx_in_dir(os.path.join(base_dir, ud, annee_folder_name, "ANNUEL"))
        if f_a:
            epsp_ann_sources.append(f_a)

    epsp_ann_file = os.path.join(
        epsp_year_dir,
        "ANNUEL",
        f"BILAN_EPSP_Batna_{annee_folder_name}_ANNUEL.xlsx"
    )
    if epsp_ann_sources:
        epsp_a_updates = _sum_files(epsp_ann_sources)
        for sname in REQUIRED_SHEETS:
            epsp_a_updates[sname]["B9"] = "EPSP BATNA"
            epsp_a_updates[sname]["B10"] = res.annee
            epsp_a_updates[sname]["B11"] = " ANNUEL "
        _write_cells_preserving_template(template_filepath, epsp_ann_file, epsp_a_updates)

    return {
        "base_dir": base_dir,
        "uds_trim_file": dest_trim_file,
        "uds_trim_total_file": uds_trim_total_file,
        "uds_annuel_file": uds_annuel_file if uds_trims else None,
        "uds_trims_count": len(uds_trims),
        "epsp_trim_file": epsp_trim_file if epsp_trim_sources else None,
        "epsp_annuel_file": epsp_ann_file if epsp_ann_sources else None,
        "uds_count_in_trim": len(epsp_trim_sources),
        "uds_count_in_annuel": len(epsp_ann_sources),
    }


def get_available_years(desktop_dir: Optional[str] = None) -> List[str]:
    migrate_legacy_uds_folders(desktop_dir)
    dirs = get_uds_dirs(desktop_dir)
    uds_units_dir = dirs["uds_units_dir"]
    if not os.path.isdir(uds_units_dir):
        return ["2026-2027"]
    years = set()
    for d in os.listdir(uds_units_dir):
        dp = os.path.join(uds_units_dir, d)
        if os.path.isdir(dp):
            for y in os.listdir(dp):
                if os.path.isdir(os.path.join(dp, y)) and re.fullmatch(r"20\d{2}-20\d{2}", y):
                    years.add(y)
    return sorted(years, reverse=True) if years else ["2026-2027"]


def get_uds_dashboard_status(annee: str, desktop_dir: Optional[str] = None) -> List[Dict[str, str]]:
    """يرجع حالة استلام الفصول الثلاثة والسنوي لكل وحدة من الوحدات الـ 14."""
    migrate_legacy_uds_folders(desktop_dir)
    dirs = get_uds_dirs(desktop_dir)
    uds_units_dir = dirs["uds_units_dir"]
    annee_clean = _sanitize_folder_name(annee)
    rows = []
    for uds in VALID_UDS_LIST:
        uds_clean = _sanitize_folder_name(uds)
        row = {"uds": uds}
        for sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE", "ANNUEL"]:
            folder = os.path.join(uds_units_dir, uds_clean, annee_clean, sub)
            has_file = bool(_find_first_xlsx_in_dir(folder))
            row[sub] = "✅ مستلم" if has_file else "⏳ منتظر"
        rows.append(row)
    return rows


def rebuild_all_aggregates(
    template_filepath: str,
    desktop_dir: Optional[str] = None,
) -> Dict[str, int]:
    """ينقل المجلدات القديمة تلقائياً ويعيد توليد كل ملفات ANNUEL و EPSP Batna المجمّعة دون لمس أي ملف أصلي."""
    migrate_legacy_uds_folders(desktop_dir)
    dirs = get_uds_dirs(desktop_dir)
    uds_units_dir = dirs["uds_units_dir"]
    epsp_root_dir = dirs["epsp_root_dir"]
    if not os.path.isdir(uds_units_dir):
        return {"uds_annuel": 0, "epsp_trim": 0, "epsp_annuel": 0, "years": 0}

    all_uds_dirs = [
        d for d in sorted(os.listdir(uds_units_dir))
        if os.path.isdir(os.path.join(uds_units_dir, d))
    ]

    years_set = set()
    for ud in all_uds_dirs:
        ud_path = os.path.join(uds_units_dir, ud)
        for yr in os.listdir(ud_path):
            if os.path.isdir(os.path.join(ud_path, yr)) and re.fullmatch(r"20\d{2}-20\d{2}", yr):
                years_set.add(yr)

    rebuilt_uds_ann = 0
    rebuilt_epsp_trim = 0
    rebuilt_epsp_ann = 0

    for yr in sorted(years_set):
        epsp_year_dir = os.path.join(epsp_root_dir, yr)
        for sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE", "ANNUEL"]:
            os.makedirs(os.path.join(epsp_year_dir, sub), exist_ok=True)

        # 1) إعادة توليد ANNUEL لكل وحدة من فصولها المؤرشفة
        for ud in all_uds_dirs:
            uds_year_dir = os.path.join(uds_units_dir, ud, yr)
            if not os.path.isdir(uds_year_dir):
                continue
            uds_trims = []
            uds_label = ud
            for t_sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"]:
                t_dir = os.path.join(uds_year_dir, t_sub)
                f_list = _find_all_xlsx_in_dir(t_dir)
                if f_list:
                    uds_trims.extend(f_list)
                    f_t = f_list[0]
                    try:
                        wb_m = openpyxl.load_workbook(f_t, data_only=True, read_only=True)
                        if SHEET_TROUBLE in wb_m.sheetnames:
                            b9 = wb_m[SHEET_TROUBLE]["B9"].value
                            if b9:
                                uds_label = str(b9).strip()
                        wb_m.close()
                    except Exception:
                        pass
                    _update_trim_total_if_multiple(
                        trim_dir=t_dir,
                        uds_folder_name=ud,
                        uds_label=uds_label,
                        annee_label=yr,
                        trim_label=t_sub,
                        template_filepath=template_filepath,
                    )
            if uds_trims:
                os.makedirs(os.path.join(uds_year_dir, "ANNUEL"), exist_ok=True)
                uds_annuel_file = os.path.join(
                    uds_year_dir, "ANNUEL", f"BILAN_{ud}_{yr}_ANNUEL.xlsx"
                )
                uds_ann_updates = _sum_files(uds_trims)
                for sname in REQUIRED_SHEETS:
                    uds_ann_updates[sname]["B9"] = uds_label
                    uds_ann_updates[sname]["B10"] = yr
                    uds_ann_updates[sname]["B11"] = " ANNUEL "
                _write_cells_preserving_template(template_filepath, uds_annuel_file, uds_ann_updates)
                rebuilt_uds_ann += 1

        # 2) إعادة توليد EPSP Batna لكل فصل (1ER / 2EME / 3EME)
        for t_sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"]:
            epsp_trim_sources = []
            for ud in all_uds_dirs:
                epsp_trim_sources.extend(_find_all_xlsx_in_dir(os.path.join(uds_units_dir, ud, yr, t_sub)))
            if epsp_trim_sources:
                epsp_trim_file = os.path.join(
                    epsp_year_dir, t_sub, f"BILAN_EPSP_Batna_{yr}_{t_sub}.xlsx"
                )
                epsp_t_updates = _sum_files(epsp_trim_sources)
                for sname in REQUIRED_SHEETS:
                    epsp_t_updates[sname]["B9"] = "EPSP BATNA"
                    epsp_t_updates[sname]["B10"] = yr
                    epsp_t_updates[sname]["B11"] = f" {t_sub} "
                _write_cells_preserving_template(template_filepath, epsp_trim_file, epsp_t_updates)
                rebuilt_epsp_trim += 1

        # 3) إعادة توليد EPSP Batna ANNUEL
        epsp_ann_sources = []
        for ud in all_uds_dirs:
            f_a = _find_first_xlsx_in_dir(os.path.join(uds_units_dir, ud, yr, "ANNUEL"))
            if f_a:
                epsp_ann_sources.append(f_a)
        if epsp_ann_sources:
            epsp_ann_file = os.path.join(
                epsp_year_dir, "ANNUEL", f"BILAN_EPSP_Batna_{yr}_ANNUEL.xlsx"
            )
            epsp_a_updates = _sum_files(epsp_ann_sources)
            for sname in REQUIRED_SHEETS:
                epsp_a_updates[sname]["B9"] = "EPSP BATNA"
                epsp_a_updates[sname]["B10"] = yr
                epsp_a_updates[sname]["B11"] = " ANNUEL "
            _write_cells_preserving_template(template_filepath, epsp_ann_file, epsp_a_updates)
            rebuilt_epsp_ann += 1

    return {
        "years": len(years_set),
        "uds_annuel": rebuilt_uds_ann,
        "epsp_trim": rebuilt_epsp_trim,
        "epsp_annuel": rebuilt_epsp_ann,
    }
