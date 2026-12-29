# -*- coding: utf-8 -*-
"""
وحدة إدارة والتحقق من وتجميع ملفات:
BILAN DES ACTIVITES DSS (4 فصول + ANNUEL) — EPSP Batna

مستقلة تماماً عن وحدة UDS وعن وحدة الاستشارة النفسية.
هيكل الحفظ تحت Desktop\cordinatrice statistics\BILAN DES ACTIVITES DSS\:
  <اسم الوحدة>\
    <السنة>\
      1ER TRIMESTRE\
      2EME TRIMESTRE\
      3EME TRIMESTRE\
      4EME TRIMESTRE\
      ANNUEL\
  EPSP Batna\
    <السنة>\
      1ER TRIMESTRE\
      2EME TRIMESTRE\
      3EME TRIMESTRE\
      4EME TRIMESTRE\
      ANNUEL\
"""

from __future__ import annotations

import datetime
import os
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

DSS_FOLDER_NAME = "BILAN DES ACTIVITES DSS"
DSS_TEMPLATE_NAME = "BILAN_DSS_ACTIVITES_TEMPLATE.xlsx"

SHEET_ADDICTO = "prise en charge en addictologie"
SHEET_PSY = "activité de psychiatrie adulte"
SHEET_VICTIMES = "pris en charge des victimes "
SHEET_SUICIDE = "tableau de suicide"

REQUIRED_DSS_SHEETS = [SHEET_ADDICTO, SHEET_PSY, SHEET_VICTIMES, SHEET_SUICIDE]

TRIMESTRES_DSS = [
    "1ER TRIMESTRE",
    "2EME TRIMESTRE",
    "3EME TRIMESTRE",
    "4EME TRIMESTRE",
]

DSS_UNITS = [
    "Polyclinique hamla 03",
    "Polyclinique timgade",
    "Polyclinique parc Afourage",
    "Polyclinique kechida",
    "Polyclinique fisdis",
    "Polyclinique tazoult",
    "Polyclinique douar eddis",
    "salle de soin toufana",
    "salle de soin bouzourane",
    "salle de soin bouakal03",
    "salle de soin said sahraoui",
    "centre CISA",
    "centre CISM",
]


@dataclass
class DssError:
    sheet: str
    cell: str
    message: str


@dataclass
class DssValidationResult:
    filepath: str
    structure: str = ""
    trimestre: str = ""
    annee: str = ""
    is_empty_template: bool = False
    errors: List[DssError] = field(default_factory=list)

    @property
    def is_valid(self) -> bool:
        return (not self.is_empty_template) and len(self.errors) == 0


def get_base_dss_dir(desktop_dir: Optional[str] = None) -> str:
    if desktop_dir is None:
        desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    return os.path.join(desktop_dir, "cordinatrice statistics", DSS_FOLDER_NAME)


def sanitize_name(name: str) -> str:
    cleaned = str(name or "").strip()
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned or "INCONNU"


def normalize_trimestre(raw: Any) -> str:
    s = str(raw or "").strip().lower()
    if not s or "اختر" in s:
        return ""
    if "1" in s or "premier" in s or "1er" in s:
        return "1ER TRIMESTRE"
    if "2" in s or "deux" in s or "2ème" in s or "2eme" in s:
        return "2EME TRIMESTRE"
    if "3" in s or "trois" in s or "3ème" in s or "3eme" in s:
        return "3EME TRIMESTRE"
    if "4" in s or "quatr" in s or "4ème" in s or "4eme" in s:
        return "4EME TRIMESTRE"
    return s.upper()


def _parse_int(val: Any) -> Tuple[int, bool]:
    if val is None or (isinstance(val, str) and val.strip() == ""):
        return 0, False
    if isinstance(val, bool):
        return 0, True
    if isinstance(val, int):
        return val, False
    if isinstance(val, float):
        if val.is_integer():
            return int(val), False
        return 0, True
    if isinstance(val, str):
        s = val.strip().replace(" ", "")
        if s.startswith("="):
            return 0, False
        try:
            f = float(s.replace(",", "."))
            if f.is_integer():
                return int(f), False
        except ValueError:
            pass
    return 0, True


def _get_sheet_input_coords(sheet_name: str) -> List[str]:
    coords: List[str] = []
    if sheet_name == SHEET_ADDICTO:
        coords.extend(["E11", "G11", "C15", "E15", "G15", "C16", "E16", "G16"])
        for r in range(19, 55):
            for c_idx in range(3, 9):  # C..H
                coords.append(f"{get_column_letter(c_idx)}{r}")
    elif sheet_name == SHEET_PSY:
        for r in (14, 15, 16, 18, 19, 21, 23, 25):
            for c_idx in range(3, 7):  # C..F
                coords.append(f"{get_column_letter(c_idx)}{r}")
    elif sheet_name == SHEET_VICTIMES:
        for r in range(14, 25):
            for c_idx in range(4, 14):  # D..M
                coords.append(f"{get_column_letter(c_idx)}{r}")
    elif sheet_name == SHEET_SUICIDE:
        for r in (15, 16, 28, 29):
            for c_idx in range(1, 13):  # A..L
                coords.append(f"{get_column_letter(c_idx)}{r}")
    return coords


def validate_dss_file(filepath: str) -> DssValidationResult:
    res = DssValidationResult(filepath=filepath)
    if not os.path.isfile(filepath):
        res.errors.append(DssError("-", "-", "الملف غير موجود."))
        return res

    try:
        wb_v = openpyxl.load_workbook(filepath, data_only=True)
        wb_f = openpyxl.load_workbook(filepath, data_only=False)
    except Exception as exc:
        res.errors.append(DssError("-", "-", f"تعذّر فتح ملف الإكسل: {exc}"))
        return res

    missing = [s for s in REQUIRED_DSS_SHEETS if s not in wb_f.sheetnames]
    if missing:
        res.errors.append(DssError("-", "-", f"أوراق ناقصة في الملف: {', '.join(missing)}"))
        wb_v.close()
        wb_f.close()
        return res

    # قراءة البيانات التعريفية من جميع الأوراق الأربع (مع اعتماد أي ورقة اختيرت فيها البيانات)
    meta_map = [
        (SHEET_ADDICTO, "B6", "F6", "B7"),
        (SHEET_PSY, "B8", "F8", "B10"),
        (SHEET_VICTIMES, "B6", "F6", "B8"),
        (SHEET_SUICIDE, "B5", "F5", "B7"),
    ]
    found_structs: List[Tuple[str, str]] = []
    found_trims: List[Tuple[str, str]] = []
    found_annees: List[Tuple[str, str]] = []

    for sname, c_st, c_tr, c_an in meta_map:
        wsv = wb_v[sname]
        wsf = wb_f[sname]
        # كشف ديناميكي لموقع structure / trimestre / Année (يعالج اختلاف الصفوف بين القالب وملف tableau de suicide)
        for rr in range(1, 14):
            lbl_a = str(wsf.cell(rr, 1).value or "").strip().lower()
            lbl_e = str(wsf.cell(rr, 5).value or "").strip().lower()
            if lbl_a.startswith("structure"):
                c_st = f"B{rr}"
            elif lbl_a.startswith("ann"):
                c_an = f"B{rr}"
            if lbl_e.startswith("trimestre"):
                c_tr = f"F{rr}"
        rv_st = wsv[c_st].value if wsv[c_st].value is not None else wsf[c_st].value
        rv_tr = wsv[c_tr].value if wsv[c_tr].value is not None else wsf[c_tr].value
        rv_an = wsv[c_an].value if wsv[c_an].value is not None else wsf[c_an].value

        st = str(rv_st or "").strip()
        if st and "اختر" not in st:
            found_structs.append((sname, st))
        tr = normalize_trimestre(rv_tr)
        if tr:
            found_trims.append((sname, tr))
        an = str(rv_an or "").strip()
        if an.endswith(".0"):
            an = an[:-2]
        if an and "اختر" not in an and re.fullmatch(r"20\d{2}", an):
            found_annees.append((sname, an))

    # فحص ما إذا كان الملف يحتوي على أي أرقام مدخلة قبل اعتباره قالباً فارغاً
    has_any_number = False
    for sname in REQUIRED_DSS_SHEETS:
        wsv = wb_v[sname]
        wsf = wb_f[sname]
        for coord in _get_sheet_input_coords(sname):
            rf = wsf[coord].value
            if isinstance(rf, str) and rf.strip().startswith("="):
                continue
            v = wsv[coord].value if wsv[coord].value is not None else rf
            n, is_e = _parse_int(v)
            if not is_e and n > 0:
                has_any_number = True
                break
        if has_any_number:
            break

    if not found_structs and not found_trims and not found_annees and not has_any_number:
        res.is_empty_template = True
        wb_v.close()
        wb_f.close()
        return res

    if not found_structs:
        res.errors.append(DssError(SHEET_ADDICTO, "B6", "لم يتم اختيار اسم الوحدة (structure) في أي ورقة."))
    else:
        uniq_st = sorted({v for _, v in found_structs})
        res.structure = found_structs[0][1]
        if len(uniq_st) > 1:
            res.errors.append(DssError("-", "-", f"تعارض في اسم الوحدة بين الأوراق: {', '.join(uniq_st)}"))

    if not found_trims:
        res.errors.append(DssError(SHEET_ADDICTO, "F6", "لم يتم اختيار الفصل (trimestre) في أي ورقة."))
    else:
        uniq_tr = sorted({v for _, v in found_trims})
        res.trimestre = found_trims[0][1]
        if len(uniq_tr) > 1:
            res.errors.append(DssError("-", "-", f"تعارض في الفصل بين الأوراق: {', '.join(uniq_tr)}"))

    if not found_annees:
        res.errors.append(DssError(SHEET_ADDICTO, "B7", "لم يتم اختيار السنة (Année) في أي ورقة."))
    else:
        uniq_an = sorted({v for _, v in found_annees})
        res.annee = found_annees[0][1]
        if len(uniq_an) > 1:
            res.errors.append(DssError("-", "-", f"تعارض في السنة بين الأوراق: {', '.join(uniq_an)}"))

    # فحص جميع القيم الرقمية في الأوراق الأربع (أعداد صحيحة ≥ 0)
    for sname in REQUIRED_DSS_SHEETS:
        ws_v = wb_v[sname]
        ws_f = wb_f[sname]
        for coord in _get_sheet_input_coords(sname):
            raw_f = ws_f[coord].value
            if isinstance(raw_f, str) and raw_f.strip().startswith("="):
                continue
            val = ws_v[coord].value if ws_v[coord].value is not None else raw_f
            # تجاهل عناوين الصفوف النصية في ورقة الانتحار (مثل 'suicide' في A15)
            if sname == SHEET_SUICIDE and coord.startswith("A") and isinstance(val, str) and "suicide" in val.lower():
                continue
            num, is_err = _parse_int(val)
            if is_err:
                res.errors.append(DssError(sname, coord, f"قيمة غير رقمية أو غير صحيحة ({val})."))
            elif num < 0:
                res.errors.append(DssError(sname, coord, f"قيمة سالبة ({num}). يجب أن تكون ≥ 0."))

    # فحص القواعد المنطقية في ورقة الإدمان (prise en charge en addictologie)
    ws_a_v = wb_v[SHEET_ADDICTO]
    ws_a_f = wb_f[SHEET_ADDICTO]
    def _rv(coord: str) -> int:
        v = ws_a_v[coord].value
        if v is None:
            v = ws_a_f[coord].value
        n, _ = _parse_int(v)
        return n
    e11, g11 = _rv("E11"), _rv("G11")
    c15, e15, g15 = _rv("C15"), _rv("E15"), _rv("G15")
    c16, e16, g16 = _rv("C16"), _rv("E16"), _rv("G16")
    tot_m = c15 + e15 + g15
    tot_f = c16 + e16 + g16

    if tot_m < e11:
        res.errors.append(DssError(SHEET_ADDICTO, "I15", f"مجموع الحالات الذكور (CC+CISA+Autre = {tot_m}) أقل من الحالات الجديدة ({e11})."))
    if tot_f < g11:
        res.errors.append(DssError(SHEET_ADDICTO, "I16", f"مجموع الحالات الإناث (CC+CISA+Autre = {tot_f}) أقل من الحالات الجديدة ({g11})."))

    wb_v.close()
    wb_f.close()
    return res


def _col_letters_to_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx


def _preserve_root_namespaces(original_xml: bytes, serialized_xml: bytes) -> bytes:
    orig_text = original_xml.decode("utf-8", errors="ignore")
    ser_text = serialized_xml.decode("utf-8", errors="ignore")

    m_orig = re.search(r"<worksheet\b[^>]*>", orig_text)
    m_ser = re.search(r"<worksheet\b[^>]*>", ser_text)
    if not m_orig or not m_ser:
        return serialized_xml

    orig_tag = m_orig.group(0)
    ser_tag = m_ser.group(0)
    orig_ns = re.findall(r'(xmlns(?::[A-Za-z0-9_.-]+)?="[^"]*")', orig_tag)
    missing_ns = [d for d in orig_ns if not re.search(rf"\b{re.escape(d.split('=', 1)[0])}=", ser_tag)]

    if missing_ns:
        new_ser_tag = ser_tag[:-1] + " " + " ".join(missing_ns) + ">"
        ser_text = ser_text[:m_ser.start()] + new_ser_tag + ser_text[m_ser.end():]

    if ser_text.startswith("<?xml"):
        ser_text = re.sub(
            r"<\?xml[^?]*\?>",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            ser_text,
            count=1,
        )
    return ser_text.encode("utf-8")


def _write_dss_preserving_template(
    template_path: str,
    output_path: str,
    cell_updates: Dict[str, Dict[str, object]],
) -> None:
    NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", NS_MAIN)

    wb_meta = openpyxl.load_workbook(template_path, read_only=True)
    sheet_to_xml = {sname: f"xl/worksheets/sheet{idx}.xml" for idx, sname in enumerate(wb_meta.sheetnames, start=1)}
    wb_meta.close()

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    tmp_path = output_path + ".tmp"

    with zipfile.ZipFile(template_path, "r") as zin:
        ss_root = ET.fromstring(zin.read("xl/sharedStrings.xml"))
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

            for coord, new_val in updates.items():
                m = re.match(r"^([A-Z]+)(\d+)$", coord)
                if not m:
                    continue
                col_letters, row_num = m.group(1), int(m.group(2))
                target_col_idx = _col_letters_to_index(col_letters)

                row_el = row_map.get(row_num)
                if row_el is None:
                    row_el = ET.Element(f"{{{NS_MAIN}}}row", {"r": str(row_num)})
                    inserted = False
                    for pos, existing_row in enumerate(list(sheet_data)):
                        if int(existing_row.get("r", "0")) > row_num:
                            sheet_data.insert(pos, row_el)
                            inserted = True
                            break
                    if not inserted:
                        sheet_data.append(row_el)
                    row_map[row_num] = row_el

                cell_el = None
                for c in row_el.findall(f"{{{NS_MAIN}}}c"):
                    if c.get("r") == coord:
                        cell_el = c
                        break
                if cell_el is None:
                    cell_el = ET.Element(f"{{{NS_MAIN}}}c", {"r": coord})
                    inserted_c = False
                    for pos, existing_c in enumerate(list(row_el)):
                        mc = re.match(r"^([A-Z]+)\d+$", existing_c.get("r", ""))
                        if mc and _col_letters_to_index(mc.group(1)) > target_col_idx:
                            row_el.insert(pos, cell_el)
                            inserted_c = True
                            break
                    if not inserted_c:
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

            ser_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            modified_sheets[xml_path] = _preserve_root_namespaces(raw_xml, ser_bytes)

        new_ss_bytes = re.sub(
            r"<\?xml[^?]*\?>",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            ET.tostring(ss_root, encoding="utf-8", xml_declaration=True).decode("utf-8"),
            count=1,
        ).encode("utf-8")

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/sharedStrings.xml":
                    zout.writestr(item, new_ss_bytes)
                elif item.filename == "xl/workbook.xml":
                    wb_t = zin.read(item.filename).decode("utf-8", errors="ignore")
                    if "<calcPr" in wb_t:
                        wb_t = re.sub(r"<calcPr[^>]*/?>", '<calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/>', wb_t, count=1)
                    else:
                        wb_t = wb_t.replace("</workbook>", '<calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>', 1)
                    zout.writestr(item, wb_t.encode("utf-8"))
                elif item.filename in modified_sheets:
                    zout.writestr(item, modified_sheets[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    shutil.move(tmp_path, output_path)


def _sum_dss_files(filepaths: List[str]) -> Dict[str, Dict[str, object]]:
    totals: Dict[str, Dict[str, object]] = {s: {} for s in REQUIRED_DSS_SHEETS}
    for fp in filepaths:
        if not os.path.isfile(fp):
            continue
        wb_v = openpyxl.load_workbook(fp, data_only=True)
        wb_f = openpyxl.load_workbook(fp, data_only=False)
        for sname in REQUIRED_DSS_SHEETS:
            if sname not in wb_f.sheetnames:
                continue
            ws_v = wb_v[sname]
            ws_f = wb_f[sname]
            for coord in _get_sheet_input_coords(sname):
                raw_f = ws_f[coord].value
                if isinstance(raw_f, str) and raw_f.strip().startswith("="):
                    continue
                totals[sname].setdefault(coord, None)
                val = ws_v[coord].value if ws_v[coord].value is not None else raw_f
                num, is_err = _parse_int(val)
                if not is_err and num > 0:
                    prev = totals[sname][coord]
                    totals[sname][coord] = (prev or 0) + num
        wb_v.close()
        wb_f.close()
    return totals


def _apply_meta_headers(updates: Dict[str, Dict[str, object]], struct: str, trim: str, annee: str) -> None:
    updates[SHEET_ADDICTO]["B6"] = struct
    updates[SHEET_ADDICTO]["F6"] = trim
    updates[SHEET_ADDICTO]["B7"] = annee

    updates[SHEET_PSY]["B8"] = struct
    updates[SHEET_PSY]["F8"] = trim
    updates[SHEET_PSY]["B10"] = annee

    updates[SHEET_VICTIMES]["B6"] = struct
    updates[SHEET_VICTIMES]["F6"] = trim
    updates[SHEET_VICTIMES]["B8"] = annee

    updates[SHEET_SUICIDE]["B5"] = struct
    updates[SHEET_SUICIDE]["F5"] = trim
    updates[SHEET_SUICIDE]["B7"] = annee


def _is_total_filename(fn: str) -> bool:
    low = fn.lower()
    return low.endswith(" total.xlsx") or low.endswith("_total.xlsx")


def _find_all_xlsx(folder: str, include_total: bool = False) -> List[str]:
    if not os.path.isdir(folder):
        return []
    out: List[str] = []
    for f in sorted(os.listdir(folder)):
        if not f.lower().endswith(".xlsx") or f.startswith("~$"):
            continue
        if not include_total and _is_total_filename(f):
            continue
        out.append(os.path.join(folder, f))
    return out


def _find_first_xlsx(folder: str) -> Optional[str]:
    files = _find_all_xlsx(folder, include_total=False)
    return files[0] if files else None


def _unique_dest_path(folder: str, base_name: str) -> str:
    stem, ext = os.path.splitext(base_name)
    candidate = os.path.join(folder, f"{stem}{ext}")
    if not os.path.exists(candidate):
        return candidate
    idx = 2
    while os.path.exists(os.path.join(folder, f"{stem}_{idx}{ext}")):
        idx += 1
    return os.path.join(folder, f"{stem}_{idx}{ext}")


def check_existing_dss_save(res: DssValidationResult, desktop_dir: Optional[str] = None) -> Optional[Dict[str, Any]]:
    if not res.structure or not res.trimestre or not res.annee:
        return None
    t_dir = os.path.join(
        get_base_dss_dir(desktop_dir),
        sanitize_name(res.annee),
        sanitize_name(res.structure),
        res.trimestre,
    )
    files = _find_all_xlsx(t_dir, include_total=False)
    if files:
        existing = files[0]
        mtime = datetime.datetime.fromtimestamp(os.path.getmtime(existing)).strftime("%Y-%m-%d %H:%M")
        return {"path": existing, "modified_at": mtime, "count": len(files)}
    return None


def save_and_aggregate_dss(
    source_filepath: str,
    template_filepath: str,
    desktop_dir: Optional[str] = None,
    keep_both: bool = False,
) -> Dict[str, Any]:
    """
    الهيكل المطلوب:
      Desktop\cordinatrice statistics\BILAN DES ACTIVITES DSS\
        <السنة>\
          <اسم الوحدة>\
            1ER TRIMESTRE\
            2EME TRIMESTRE\
            3EME TRIMESTRE\
            4EME TRIMESTRE\
            ANNUEL\
          ANNUEL\
            1ER TRIMESTRE\
            2EME TRIMESTRE\
            3EME TRIMESTRE\
            4EME TRIMESTRE\
            BILAN_DSS_EPSP_Batna_<السنة>_ANNUEL.xlsx
    """
    res = validate_dss_file(source_filepath)
    if not res.is_valid:
        raise ValueError("ملف DSS يحتوي على أخطاء ولا يمكن حفظه قبل تصحيحها.")

    base_dir = get_base_dss_dir(desktop_dir)

    # حل مسار القالب تلقائياً دون إظهار أي نافذة اختيار ملف للمستخدم
    if not template_filepath or not os.path.isfile(template_filepath):
        import sys as _sys
        _exe_dir = os.path.dirname(_sys.executable) if getattr(_sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
        _candidates = [
            os.path.join(_exe_dir, DSS_TEMPLATE_NAME),
            os.path.join(os.getcwd(), DSS_TEMPLATE_NAME),
            os.path.join(base_dir, DSS_TEMPLATE_NAME),
            source_filepath,
        ]
        for _cand in _candidates:
            if _cand and os.path.isfile(_cand):
                template_filepath = _cand
                break

    year_safe = sanitize_name(res.annee)
    unit_safe = sanitize_name(res.structure)
    trim_safe = res.trimestre

    year_dir = os.path.join(base_dir, year_safe)
    unit_dir = os.path.join(year_dir, unit_safe)
    global_annuel_dir = os.path.join(year_dir, "ANNUEL")

    for sub in TRIMESTRES_DSS + ["ANNUEL"]:
        os.makedirs(os.path.join(unit_dir, sub), exist_ok=True)
    os.makedirs(global_annuel_dir, exist_ok=True)

    # حفظ الملف الأصلي داخل <السنة>/<الوحدة>/<الفصل> مع دعم حفظ ملفين أو أكثر
    trim_dir = os.path.join(unit_dir, trim_safe)
    total_trim_file = os.path.join(trim_dir, f"{unit_safe} Total.xlsx")
    if keep_both:
        dest_file = _unique_dest_path(trim_dir, f"BILAN_DSS_{unit_safe}_{year_safe}_{trim_safe}.xlsx")
    else:
        dest_file = os.path.join(trim_dir, f"BILAN_DSS_{unit_safe}_{year_safe}_{trim_safe}.xlsx")
        for fn in os.listdir(trim_dir):
            if fn.lower().endswith(".xlsx") and not fn.startswith("~$"):
                old_fp = os.path.join(trim_dir, fn)
                if os.path.abspath(old_fp) != os.path.abspath(dest_file):
                    try:
                        os.remove(old_fp)
                    except OSError:
                        pass
    shutil.copy2(source_filepath, dest_file)

    # إذا وُجد ملفان أو أكثر لنفس الوحدة في نفس الفصل -> إنشاء ملف <اسم الوحدة> Total.xlsx
    trim_raw_files = _find_all_xlsx(trim_dir, include_total=False)
    created_trim_total = None
    if len(trim_raw_files) >= 2:
        t_updates = _sum_dss_files(trim_raw_files)
        _apply_meta_headers(t_updates, res.structure, trim_safe, res.annee)
        _write_dss_preserving_template(template_filepath, total_trim_file, t_updates)
        created_trim_total = total_trim_file
    elif os.path.isfile(total_trim_file):
        try:
            os.remove(total_trim_file)
        except OSError:
            pass

    # 1. إعادة حساب ANNUEL الخاص بالوحدة (مجموع كل الملفات غير Total عبر الفصول 1..4 بدون ازدواجية)
    unit_trim_files = []
    for t_sub in TRIMESTRES_DSS:
        unit_trim_files.extend(_find_all_xlsx(os.path.join(unit_dir, t_sub), include_total=False))
    unit_annuel_file = os.path.join(unit_dir, "ANNUEL", f"BILAN_DSS_{unit_safe}_{year_safe}_ANNUEL.xlsx")
    if unit_trim_files:
        u_updates = _sum_dss_files(unit_trim_files)
        _apply_meta_headers(u_updates, res.structure, "ANNUEL", res.annee)
        _write_dss_preserving_template(template_filepath, unit_annuel_file, u_updates)

    # 2. قائمة جميع الوحدات الموجودة داخل مجلد السنة
    all_units = [
        d for d in sorted(os.listdir(year_dir))
        if os.path.isdir(os.path.join(year_dir, d)) and d.upper() != "ANNUEL"
    ]

    # 3. إعادة حساب مجاميع كل فصل على مستوى EPSP Batna داخل <السنة>/ANNUEL/<الفصل>
    epsp_trim_file = None
    for t_sub in TRIMESTRES_DSS:
        sources = []
        for ud in all_units:
            sources.extend(_find_all_xlsx(os.path.join(year_dir, ud, t_sub), include_total=False))
        if sources:
            t_out_dir = os.path.join(global_annuel_dir, t_sub)
            os.makedirs(t_out_dir, exist_ok=True)
            t_out_file = os.path.join(t_out_dir, f"BILAN_DSS_EPSP_Batna_{year_safe}_{t_sub}.xlsx")
            et_updates = _sum_dss_files(sources)
            _apply_meta_headers(et_updates, "EPSP BATNA", t_sub, res.annee)
            _write_dss_preserving_template(template_filepath, t_out_file, et_updates)
            if t_sub == trim_safe:
                epsp_trim_file = t_out_file

    # 4. إعادة حساب ملف الانيال الكلي (مجموع كل الفصول لكل الوحدات) مباشرة داخل <السنة>/ANNUEL
    epsp_ann_sources = []
    for ud in all_units:
        f_a = _find_first_xlsx(os.path.join(year_dir, ud, "ANNUEL"))
        if f_a:
            epsp_ann_sources.append(f_a)
    epsp_ann_file = os.path.join(global_annuel_dir, f"BILAN_DSS_EPSP_Batna_{year_safe}_ANNUEL.xlsx")
    if epsp_ann_sources:
        ea_updates = _sum_dss_files(epsp_ann_sources)
        _apply_meta_headers(ea_updates, "EPSP BATNA", "ANNUEL", res.annee)
        _write_dss_preserving_template(template_filepath, epsp_ann_file, ea_updates)

    return {
        "unit_file": dest_file,
        "unit_annuel_file": unit_annuel_file,
        "epsp_trim_file": epsp_trim_file,
        "epsp_annuel_file": epsp_ann_file,
        "unit_trims_count": len(unit_trim_files),
        "units_in_annuel": len(epsp_ann_sources),
        "trim_total_file": created_trim_total,
        "trim_files_count": len(trim_raw_files),
    }


def get_available_dss_years(desktop_dir: Optional[str] = None) -> List[str]:
    base_dir = get_base_dss_dir(desktop_dir)
    if not os.path.isdir(base_dir):
        return ["2026"]
    years = sorted(
        [d for d in os.listdir(base_dir) if os.path.isdir(os.path.join(base_dir, d)) and re.fullmatch(r"20\d{2}(?:[-_]20\d{2})?", d)],
        reverse=True,
    )
    return years or ["2026"]


def get_dss_dashboard_rows(annee: str, desktop_dir: Optional[str] = None) -> List[Dict[str, str]]:
    year_dir = os.path.join(get_base_dss_dir(desktop_dir), sanitize_name(annee))
    rows: List[Dict[str, str]] = []
    for unit in DSS_UNITS:
        u_dir = os.path.join(year_dir, sanitize_name(unit))
        row = {"unit": unit}
        for sub in TRIMESTRES_DSS + ["ANNUEL"]:
            has = _find_first_xlsx(os.path.join(u_dir, sub)) is not None
            row[sub] = "✅ محفوظ" if has else "⏳ ناقص"
        rows.append(row)
    return rows
