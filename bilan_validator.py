# -*- coding: utf-8 -*-
"""
محرك التحقق من ملفات إحصائيات UDS وحفظها وتجميعها
يحافظ حرفياً على القالب الفارغ (التصميم، الصيغ، قواعد التحقق x14:dataValidation، الملاحظات)
"""

import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from typing import List, Dict, Tuple, Optional
import openpyxl
from openpyxl.utils import get_column_letter

# الأوراق المطلوبة
SHEET_TROUBLE = "trouble diagnostique"
SHEET_ORIENTE = "Elève oriente"
SHEET_COMM = "Communication sociele"
REQUIRED_SHEETS = [SHEET_TROUBLE, SHEET_ORIENTE, SHEET_COMM]

# قائمة الوحدات الرسمية (من D59:D72 في trouble diagnostique)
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

# قائمة الفصول الرسمية (من D75:D78)
VALID_TRIMESTRES = [
    "1ER TRIMESTRE",
    "2EME TRIMESTRE",
    "3EME TRIMESTRE",
    "ANNUEL",
]

# قائمة التخصصات الطبية الرسمية (من D80:D84)
VALID_SPECIALITES = [
    "Orthophoniste",
    "Neurologue",
    "pédopsychiatre",
    "urologue",
    "Pédiatre",
]

EXCEL_ERRORS = {"#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

# قواعد المقارنة بين Elève oriente (D..G) و trouble diagnostique (N..Q)
# كل قاعدة: (صفوف Elève oriente, صف trouble diagnostique, رسالة الخطأ من الملف)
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


def _norm(val) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _num(val) -> Tuple[Optional[float], bool]:
    """يرجع (القيمة العددية أو 0 إذا فارغ، هل هو رقم صحيح صالح؟)"""
    if val is None or (isinstance(val, str) and val.strip() == ""):
        return 0.0, True
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if val < 0:
            return None, False
        return float(val), True
    if isinstance(val, str):
        s = val.strip().replace(",", ".")
        try:
            f = float(s)
            if f < 0:
                return None, False
            return f, True
        except ValueError:
            return None, False
    return None, False


def _match_in_list(val: str, valid_list: List[str]) -> Optional[str]:
    nv = _norm(val)
    for item in valid_list:
        if _norm(item) == nv:
            return item
    return None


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

    # 1. التحقق من خانة UDS (B9) وخانة الفصل (B11) وخانة السنة (B10) في الأوراق الثلاث
    uds_values = {}
    trim_values = {}
    annee_values = {}

    for sname, ws in [(SHEET_TROUBLE, ws1), (SHEET_ORIENTE, ws2), (SHEET_COMM, ws3)]:
        u_raw = ws["B9"].value
        u_match = _match_in_list(str(u_raw or ""), VALID_UDS_LIST)
        if not u_match:
            errors.append(ValidationErrorItem(
                sname, "B9",
                "قم بالضغط على السهم الموجود على يمين الخانة لاختيار وحدة الكشف و المتابعة التابعين لها"
            ))
        else:
            uds_values[sname] = u_match

        t_raw = ws["B11"].value
        t_match = _match_in_list(str(t_raw or ""), VALID_TRIMESTRES)
        if not t_match:
            errors.append(ValidationErrorItem(
                sname, "B11",
                "قم بالضغط على السهم الموجود على يمين الخانة لاختيار الفصل المناسب"
            ))
        else:
            trim_values[sname] = t_match

        a_raw = _norm(ws["B10"].value)
        if not a_raw:
            errors.append(ValidationErrorItem(sname, "B10", "خانة السنة الدراسية (Annee scolaire) فارغة."))
        else:
            annee_values[sname] = a_raw

    if len(set(uds_values.values())) > 1:
        errors.append(ValidationErrorItem("تطابق الأوراق", "B9", "اسم وحدة الكشف والمتابعة (UDS) غير متطابق بين الأوراق الثلاث."))
    if len(set(trim_values.values())) > 1:
        errors.append(ValidationErrorItem("تطابق الأوراق", "B11", "الفصل المختار (Trimestre) غير متطابق بين الأوراق الثلاث."))

    uds_final = uds_values.get(SHEET_TROUBLE) or next(iter(uds_values.values()), "")
    trim_final = trim_values.get(SHEET_TROUBLE) or next(iter(trim_values.values()), "")
    annee_final = annee_values.get(SHEET_TROUBLE) or next(iter(annee_values.values()), "")

    # 2. التحقق من الدوال (Formulas) في الورقة الأولى: trouble diagnostique (الصفوف 19..41)
    for r in range(19, 42):
        for col_letter in ["H", "M", "R", "S"]:
            f_val = ws1[f"{col_letter}{r}"].value
            if not (isinstance(f_val, str) and f_val.startswith("=")):
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_letter}{r}",
                    f"الدالة (Function) مفقودة أو تم استبدالها برقم ثابت في الخلية {col_letter}{r}."
                ))
            v_val = ws1_v[f"{col_letter}{r}"].value
            if isinstance(v_val, str) and v_val in EXCEL_ERRORS and not (col_letter == "S" and v_val == "#DIV/0!"):
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_letter}{r}",
                    f"خطأ في نتيجة الدالة في الخلية {col_letter}{r}: {v_val}"
                ))

        # التحقق من صحة الأرقام المدخلة في D..G, I..L, N..Q
        for c_idx in list(range(4, 8)) + list(range(9, 13)) + list(range(14, 18)):
            val = ws1.cell(r, c_idx).value
            num_val, ok = _num(val)
            if not ok:
                col_l = get_column_letter(c_idx)
                errors.append(ValidationErrorItem(
                    SHEET_TROUBLE, f"{col_l}{r}",
                    f"قيمة غير صالحة (يجب أن تكون عدداً غير سالب) في الخلية {col_l}{r}: {val}"
                ))

    # 3. التحقق من الدوال والأرقام والتخصصات في الورقة الثانية: Elève oriente (الصفوف 16..58)
    for r in range(16, 59):
        for col_letter in ["H", "M", "N"]:
            f_val = ws2[f"{col_letter}{r}"].value
            if not (isinstance(f_val, str) and f_val.startswith("=")):
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_letter}{r}",
                    f"الدالة (Function) مفقودة أو تم استبدالها برقم ثابت في الخلية {col_letter}{r}."
                ))
            v_val = ws2_v[f"{col_letter}{r}"].value
            if isinstance(v_val, str) and v_val in EXCEL_ERRORS and not (col_letter == "N" and v_val == "#DIV/0!"):
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_letter}{r}",
                    f"خطأ في نتيجة الدالة في الخلية {col_letter}{r}: {v_val}"
                ))

        row_has_data = False
        for idx, level in enumerate(LEVEL_NAMES):
            col_d = 4 + idx   # D, E, F, G (orienté)
            col_i = 9 + idx   # I, J, K, L (pris en charge)
            v_d, ok_d = _num(ws2.cell(r, col_d).value)
            v_i, ok_i = _num(ws2.cell(r, col_i).value)
            col_dl = get_column_letter(col_d)
            col_il = get_column_letter(col_i)

            if not ok_d:
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_dl}{r}",
                    f"قيمة غير صالحة في الخلية {col_dl}{r}: {ws2.cell(r, col_d).value}"
                ))
            if not ok_i:
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"{col_il}{r}",
                    f"قيمة غير صالحة في الخلية {col_il}{r}: {ws2.cell(r, col_i).value}"
                ))

            if ok_d and ok_i:
                if v_d > 0 or v_i > 0:
                    row_has_data = True
                if v_i > v_d:
                    errors.append(ValidationErrorItem(
                        SHEET_ORIENTE, f"{col_il}{r}",
                        f"Elèves pris en charge ({int(v_i)}) اصغر من او تساوي Elèves oriente ({int(v_d)}) [{level}]"
                    ))

        # التحقق من التخصص الطبي B16:B58 إذا كان هناك أرقام في الصف أو إذا تم إدخال تخصص غير صالح
        spec_val = ws2.cell(r, 2).value
        spec_norm = _norm(spec_val)
        if spec_norm:
            if not _match_in_list(spec_norm, VALID_SPECIALITES):
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, f"B{r}",
                    "اضغط على السهم الموجود على يمين الخانة المختارة و اختر التخصص الطبي المناسب"
                ))
        elif row_has_data:
            errors.append(ValidationErrorItem(
                SHEET_ORIENTE, f"B{r}",
                f"اضغط على السهم الموجود على يمين الخانة المختارة و اختر التخصص الطبي المناسب (الصف {r} به أرقام بدون تحديد التخصص)"
            ))

    # 4. التحقق من قواعد الربط بين الورقة الثانية (D..G) والورقة الأولى (N..Q)
    for or_rows, td_row, msg in CROSS_SHEET_RULES:
        for idx, level in enumerate(LEVEL_NAMES):
            or_col = 4 + idx   # D=4, E=5, F=6, G=7
            td_col = 14 + idx  # N=14, O=15, P=16, Q=17
            or_sum = 0.0
            valid_or = True
            for r in or_rows:
                v, ok = _num(ws2.cell(r, or_col).value)
                if not ok:
                    valid_or = False
                else:
                    or_sum += v
            td_val, valid_td = _num(ws1.cell(td_row, td_col).value)
            if valid_or and valid_td and or_sum > td_val:
                rows_lbl = "+".join(f"{get_column_letter(or_col)}{r}" for r in or_rows)
                td_lbl = f"{get_column_letter(td_col)}{td_row}"
                errors.append(ValidationErrorItem(
                    SHEET_ORIENTE, rows_lbl,
                    f"[{level}] {msg} ({rows_lbl}={int(or_sum)} > {SHEET_TROUBLE}!{td_lbl}={int(td_val)})"
                ))

    # 5. التحقق من الأرقام في الورقة الثالثة: Communication sociele (F17:L26)
    for r in range(17, 27):
        for c_idx in range(6, 13):  # F..L
            val = ws3.cell(r, c_idx).value
            _, ok = _num(val)
            if not ok:
                col_l = get_column_letter(c_idx)
                errors.append(ValidationErrorItem(
                    SHEET_COMM, f"{col_l}{r}",
                    f"قيمة غير صالحة في الخلية {col_l}{r}: {val}"
                ))

    return ValidationResult(
        is_valid=(len(errors) == 0),
        uds=uds_final,
        annee=annee_final,
        trimestre=trim_final,
        errors=errors
    )


def _sanitize_folder_name(name: str) -> str:
    s = re.sub(r'[<>:"/\\|?*]', '-', name).strip()
    return re.sub(r'\s+', ' ', s)


def _write_cells_preserving_template(
    template_path: str,
    output_path: str,
    cell_updates: Dict[str, Dict[str, object]]
):
    """
    ينسخ القالب الفارغ حرفياً ويعدل فقط قيم الخلايا المطلوبة داخل XML الأوراق
    مع الحفاظ التام على: التصميم، الألوان، الدمج، الصيغ، x14:dataValidations، الملاحظات، إلخ.
    cell_updates: { sheet_name: { "D19": 5, "B9": "UDS ...", ... } }
    """
    NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", NS_MAIN)

    wb_meta = openpyxl.load_workbook(template_path, read_only=True)
    sheet_to_xml = {}
    for idx, sname in enumerate(wb_meta.sheetnames, start=1):
        sheet_to_xml[sname] = f"xl/worksheets/sheet{idx}.xml"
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
            row_map = {}
            for row_el in sheet_data.findall(f"{{{NS_MAIN}}}row"):
                row_map[int(row_el.get("r"))] = row_el

            for coord, new_val in updates.items():
                m = re.match(r"^([A-Z]+)(\d+)$", coord)
                if not m:
                    continue
                row_num = int(m.group(2))
                row_el = row_map.get(row_num)
                if row_el is None:
                    row_el = ET.SubElement(sheet_data, f"{{{NS_MAIN}}}row", {"r": str(row_num)})
                    row_map[row_num] = row_el

                cell_el = None
                for c in row_el.findall(f"{{{NS_MAIN}}}c"):
                    if c.get("r") == coord:
                        cell_el = c
                        break
                if cell_el is None:
                    cell_el = ET.SubElement(row_el, f"{{{NS_MAIN}}}c", {"r": coord})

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

            modified_sheets[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

        new_ss_bytes = ET.tostring(ss_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/sharedStrings.xml":
                    zout.writestr(item, new_ss_bytes)
                elif item.filename in modified_sheets:
                    zout.writestr(item, modified_sheets[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    shutil.move(tmp_path, output_path)


def _extract_numeric_data(filepath: str) -> Dict[str, Dict[str, float]]:
    wb = openpyxl.load_workbook(filepath, data_only=False)
    data = {SHEET_TROUBLE: {}, SHEET_ORIENTE: {}, SHEET_COMM: {}}

    ws1 = wb[SHEET_TROUBLE]
    for r in range(19, 42):
        for c_idx in list(range(4, 8)) + list(range(9, 13)) + list(range(14, 18)):
            v, ok = _num(ws1.cell(r, c_idx).value)
            if ok and v > 0:
                data[SHEET_TROUBLE][f"{get_column_letter(c_idx)}{r}"] = v

    ws2 = wb[SHEET_ORIENTE]
    for r in range(16, 59):
        for c_idx in list(range(4, 8)) + list(range(9, 13)):
            v, ok = _num(ws2.cell(r, c_idx).value)
            if ok and v > 0:
                data[SHEET_ORIENTE][f"{get_column_letter(c_idx)}{r}"] = v

    ws3 = wb[SHEET_COMM]
    for r in range(17, 27):
        for c_idx in range(6, 13):
            v, ok = _num(ws3.cell(r, c_idx).value)
            if ok and v > 0:
                data[SHEET_COMM][f"{get_column_letter(c_idx)}{r}"] = v

    wb.close()
    return data


def _sum_files(filepaths: List[str]) -> Dict[str, Dict[str, object]]:
    totals = {SHEET_TROUBLE: {}, SHEET_ORIENTE: {}, SHEET_COMM: {}}
    for fp in filepaths:
        if not os.path.isfile(fp):
            continue
        d = _extract_numeric_data(fp)
        for sname, cells in d.items():
            for coord, val in cells.items():
                totals[sname][coord] = totals[sname].get(coord, 0.0) + val
    return totals


def _find_first_xlsx_in_dir(folder: str) -> Optional[str]:
    if not os.path.isdir(folder):
        return None
    for fn in sorted(os.listdir(folder)):
        if fn.lower().endswith(".xlsx") and not fn.startswith("~$"):
            return os.path.join(folder, fn)
    return None


def save_and_aggregate(
    source_filepath: str,
    template_filepath: str,
    desktop_dir: Optional[str] = None
) -> Dict[str, object]:
    """
    1. يتحقق من سلامة الملف.
    2. يحفظه في: Desktop/cordinatrice statistics/<UDS>/<Année>/<Trimestre>/
    3. يحسب ويحفظ ANNUEL للوحدة (جمع 1ER + 2EME + 3EME TRIMESTRE).
    4. يحسب ويحفظ ملف EPSP Batna للفصل الحالي (جمع كل UDS لنفس الفصل).
    5. يحسب ويحفظ ملف EPSP Batna السنوي ANNUEL (جمع كل ملفات ANNUEL للوحدات).
    """
    res = validate_bilan_file(source_filepath)
    if not res.is_valid:
        raise ValueError("الملف غير سليم ولا يمكن حفظه.")

    if desktop_dir is None:
        desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")

    base_dir = os.path.join(desktop_dir, "cordinatrice statistics")
    uds_folder_name = _sanitize_folder_name(res.uds)
    annee_folder_name = _sanitize_folder_name(res.annee)
    trim_folder_name = _sanitize_folder_name(res.trimestre)

    uds_year_dir = os.path.join(base_dir, uds_folder_name, annee_folder_name)
    epsp_year_dir = os.path.join(base_dir, "EPSP Batna", annee_folder_name)

    for sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE", "ANNUEL"]:
        os.makedirs(os.path.join(uds_year_dir, sub), exist_ok=True)
        os.makedirs(os.path.join(epsp_year_dir, sub), exist_ok=True)

    dest_trim_file = os.path.join(
        uds_year_dir,
        trim_folder_name,
        f"BILAN_{uds_folder_name}_{annee_folder_name}_{trim_folder_name}.xlsx"
    )
    shutil.copy2(source_filepath, dest_trim_file)

    uds_trims = []
    for t_sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"]:
        f_t = _find_first_xlsx_in_dir(os.path.join(uds_year_dir, t_sub))
        if f_t:
            uds_trims.append(f_t)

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
        if os.path.isdir(os.path.join(base_dir, d)) and d != "EPSP Batna"
    ]

    epsp_trim_sources = []
    for ud in all_uds_dirs:
        f_u = _find_first_xlsx_in_dir(os.path.join(base_dir, ud, annee_folder_name, trim_folder_name))
        if f_u:
            epsp_trim_sources.append(f_u)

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
        "uds_annuel_file": uds_annuel_file if uds_trims else None,
        "epsp_trim_file": epsp_trim_file if epsp_trim_sources else None,
        "epsp_annuel_file": epsp_ann_file if epsp_ann_sources else None,
        "uds_count_in_trim": len(epsp_trim_sources),
        "uds_count_in_annuel": len(epsp_ann_sources),
    }
