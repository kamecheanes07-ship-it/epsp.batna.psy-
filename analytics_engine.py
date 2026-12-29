# -*- coding: utf-8 -*-
"""
محرك التحليلات والرسوم البيانية وتصدير عروض PowerPoint العصرية — EPSP Batna
مدعوم بمساعد الذكاء الاصطناعي Genisi 5 Nexus — من AnesNT
"""

from __future__ import annotations

import datetime
import os
import re
import tempfile
from typing import Dict, List, Optional, Tuple

import openpyxl

from bilan_validator import (
    SHEET_COMM,
    SHEET_ORIENTE,
    SHEET_TROUBLE,
    VALID_UDS_LIST,
    _find_all_xlsx_in_dir,
    _find_first_xlsx_in_dir,
    _sanitize_folder_name,
    get_uds_dirs,
)

# لوحة ألوان عصرية مطابقة لتصميم الواجهة
C_NAVY = "#0F2942"
C_TEAL = "#0F766E"
C_TEAL_LIGHT = "#14B8A6"
C_BLUE = "#1D5B8A"
C_AMBER = "#F59E0B"
C_CORAL = "#E76F51"
C_VIOLET = "#7C3AED"
C_SLATE = "#64748B"
C_BG = "#FFFFFF"
C_SOFT_BG = "#F4F7FA"
C_GRID = "#E2E8F0"


def _to_num(val) -> float:
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", ".").strip())
    except ValueError:
        return 0.0


_METRICS_CACHE: Dict[Tuple[str, float, int], Dict[str, object]] = {}


def _read_uds_file_metrics(filepath: str) -> Dict[str, object]:
    """يقرأ الأرقام الرئيسية من ملف UDS واحد بسرعة عالية (iter_rows + cache) مع حماية كاملة ضد NoneType."""
    out = {
        "detected": 0,      # H + M في trouble diagnostique
        "new_cases": 0,     # H
        "old_cases": 0,     # M
        "pec": 0,           # R
        "oriented": 0,      # H في Elève oriente
        "oriented_pec": 0,  # M في Elève oriente
        "comm_events": 0,   # عدد الأحداث في Communication sociele
        "disorders": {},    # اسم الاضطراب -> العدد (H+M)
    }
    if not filepath or not os.path.isfile(filepath):
        return out
    try:
        st = os.stat(filepath)
        cache_key = (filepath, float(st.st_mtime), int(st.st_size))
        cached = _METRICS_CACHE.get(cache_key)
        if cached is not None:
            return cached
    except OSError:
        cache_key = None

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    except Exception:
        return out

    try:
        if SHEET_TROUBLE in wb.sheetnames:
            ws = wb[SHEET_TROUBLE]
            for r_idx, row in enumerate(
                ws.iter_rows(min_row=19, max_row=41, min_col=1, max_col=18, values_only=True),
                start=19,
            ):
                if not row:
                    continue
                def _gv(col_1idx):
                    idx = col_1idx - 1
                    return row[idx] if idx < len(row) else None
                h = sum(_to_num(_gv(c)) for c in range(4, 8))    # D..G
                m = sum(_to_num(_gv(c)) for c in range(9, 13))   # I..L
                pec = sum(_to_num(_gv(c)) for c in range(14, 18)) # N..Q
                tot = h + m
                if tot > 0 or pec > 0:
                    out["new_cases"] += int(round(h))
                    out["old_cases"] += int(round(m))
                    out["detected"] += int(round(tot))
                    out["pec"] += int(round(pec))
                    lbl = str(_gv(3) or _gv(2) or f"Row {r_idx}").strip()
                    lbl = re.sub(r"\s+", " ", lbl)[:36]
                    if lbl:
                        out["disorders"][lbl] = out["disorders"].get(lbl, 0) + int(round(tot))

        if SHEET_ORIENTE in wb.sheetnames:
            ws = wb[SHEET_ORIENTE]
            for row in ws.iter_rows(min_row=16, max_row=58, min_col=4, max_col=12, values_only=True):
                if not row:
                    continue
                def _gvo(offset):
                    return row[offset] if offset < len(row) else None
                h = sum(_to_num(_gvo(c - 4)) for c in range(4, 8))
                m = sum(_to_num(_gvo(c - 4)) for c in range(9, 13))
                out["oriented"] += int(round(h))
                out["oriented_pec"] += int(round(m))

        if SHEET_COMM in wb.sheetnames:
            ws = wb[SHEET_COMM]
            max_r_raw = ws.max_row
            max_r = max(27, int(max_r_raw)) if isinstance(max_r_raw, int) and max_r_raw > 0 else 120
            max_r = min(max_r, 300)
            for row in ws.iter_rows(min_row=17, max_row=max_r, min_col=1, max_col=2, values_only=True):
                if not row:
                    continue
                a = str(row[0] or "").strip() if len(row) >= 1 else ""
                b = row[1] if len(row) >= 2 else None
                if (a and not re.fullmatch(r"T\s*\d+\s*:?", a, flags=re.I)) or (b is not None and str(b).strip() != ""):
                    out["comm_events"] += 1
    finally:
        wb.close()

    if cache_key is not None:
        _METRICS_CACHE[cache_key] = out
    return out


def list_archive_overview(desktop_dir: Optional[str] = None) -> Dict[str, object]:
    """يعطي ملخصاً سريعاً لعدد الملفات في جميع مجلدات الأرشيف (UDS + Psychologie + DSS)."""
    dirs = get_uds_dirs(desktop_dir)
    root = dirs["root_stats_dir"]
    counts = {"uds": 0, "psycho": 0, "dss": 0, "total": 0}
    if not os.path.isdir(root):
        return counts
    for r_dir, _ds, fns in os.walk(root):
        low = r_dir.lower()
        for fn in fns:
            if not fn.lower().endswith(".xlsx") or fn.startswith("~$"):
                continue
            counts["total"] += 1
            if "psycholog" in low:
                counts["psycho"] += 1
            elif "dss" in low:
                counts["dss"] += 1
            else:
                counts["uds"] += 1
    return counts

def collect_analytics_data(
    annee: str = "2026-2027",
    trimestre: str = "الكل (سنوي)",
    selected_uds: str = "جميع الوحدات / EPSP Batna",
    desktop_dir: Optional[str] = None,
) -> Dict[str, object]:
    """يجمع كل الإحصائيات الفعلية من مجلد cordinatrice statistics للعرض والرسوم البيانية وPowerPoint."""
    dirs = get_uds_dirs(desktop_dir)
    root_stats = dirs["root_stats_dir"]
    uds_units_dir = dirs["uds_units_dir"]
    annee_clean = _sanitize_folder_name(annee)

    trim_map = {
        "1ER TRIMESTRE": ["1ER TRIMESTRE"],
        "2EME TRIMESTRE": ["2EME TRIMESTRE"],
        "3EME TRIMESTRE": ["3EME TRIMESTRE"],
    }
    target_trims = trim_map.get(trimestre, ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"])

    # عد جميع ملفات الإكسل المؤرشفة عبر UDS + Psychologie + DSS
    total_files = 0
    if os.path.isdir(root_stats):
        for r_dir, _ds, fns in os.walk(root_stats):
            for fn in fns:
                if fn.lower().endswith(".xlsx") and not fn.startswith("~$"):
                    total_files += 1

    unit_breakdown: List[Dict[str, object]] = []
    trim_totals = {
        "1ER TRIMESTRE": {"detected": 0, "pec": 0, "oriented": 0, "comm": 0},
        "2EME TRIMESTRE": {"detected": 0, "pec": 0, "oriented": 0, "comm": 0},
        "3EME TRIMESTRE": {"detected": 0, "pec": 0, "oriented": 0, "comm": 0},
    }
    disorder_agg: Dict[str, int] = {}
    received_units = 0
    missing_units: List[str] = []

    sum_detected = 0
    sum_new = 0
    sum_old = 0
    sum_pec = 0
    sum_oriented = 0
    sum_oriented_pec = 0
    sum_comm = 0

    filter_all = selected_uds.startswith("جميع") or selected_uds == "EPSP Batna"

    for uds in VALID_UDS_LIST:
        uds_clean = _sanitize_folder_name(uds)
        if not filter_all and uds != selected_uds and uds_clean != selected_uds:
            continue

        u_det = u_new = u_old = u_pec = u_ori = u_ori_p = u_comm = 0
        has_any_for_filter = False

        for t_sub in ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"]:
            t_dir = os.path.join(uds_units_dir, uds_clean, annee_clean, t_sub)
            files_t = _find_all_xlsx_in_dir(t_dir, include_total=False)
            for fp in files_t:
                m = _read_uds_file_metrics(fp)
                trim_totals[t_sub]["detected"] += m["detected"]
                trim_totals[t_sub]["pec"] += m["pec"]
                trim_totals[t_sub]["oriented"] += m["oriented"]
                trim_totals[t_sub]["comm"] += m["comm_events"]

                if t_sub in target_trims:
                    has_any_for_filter = True
                    u_det += m["detected"]
                    u_new += m["new_cases"]
                    u_old += m["old_cases"]
                    u_pec += m["pec"]
                    u_ori += m["oriented"]
                    u_ori_p += m["oriented_pec"]
                    u_comm += m["comm_events"]
                    for dk, dv in m["disorders"].items():
                        disorder_agg[dk] = disorder_agg.get(dk, 0) + dv

        if has_any_for_filter:
            received_units += 1
        else:
            missing_units.append(uds)

        short_name = uds.replace("UDS ", "").strip()
        if len(short_name) > 22:
            short_name = short_name[:20] + ".."
        unit_breakdown.append({
            "uds": uds,
            "short": short_name,
            "detected": u_det,
            "pec": u_pec,
            "oriented": u_ori,
            "comm": u_comm,
            "status": "مستلم" if has_any_for_filter else "منتظر",
        })

        sum_detected += u_det
        sum_new += u_new
        sum_old += u_old
        sum_pec += u_pec
        sum_oriented += u_ori
        sum_oriented_pec += u_ori_p
        sum_comm += u_comm

    total_units_scope = len(VALID_UDS_LIST) if filter_all else 1
    pct_received = (received_units / total_units_scope * 100.0) if total_units_scope else 0.0
    top_disorders = sorted(disorder_agg.items(), key=lambda x: x[1], reverse=True)[:8]

    return {
        "year": annee,
        "trimestre": trimestre,
        "scope": selected_uds,
        "total_detected": sum_detected,
        "total_new": sum_new,
        "total_old": sum_old,
        "total_pec": sum_pec,
        "total_oriented": sum_oriented,
        "total_oriented_pec": sum_oriented_pec,
        "comm_events_count": sum_comm,
        "total_files": total_files,
        "received_units": received_units,
        "total_units": total_units_scope,
        "pct_received": round(pct_received, 1),
        "missing_units": missing_units,
        "unit_breakdown": unit_breakdown,
        "trim_totals": trim_totals,
        "top_disorders": top_disorders,
    }


def _short_ar_rev(txt: str) -> str:
    """يعرض النص الفرنسي/اللاتيني كما هو لتفادي انعكاس الحروف في matplotlib بدون arabic_reshaper."""
    return str(txt or "")


def render_charts_to_pngs(stats: Dict[str, object], out_dir: str) -> Dict[str, str]:
    """يرسم 4 مخططات عالية الدقة بأسلوب عصري لاستخدامها داخل الواجهة وداخل ملف PowerPoint."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Wedge
    import numpy as np

    os.makedirs(out_dir, exist_ok=True)
    plt.rcParams["font.family"] = "DejaVu Sans"
    paths: Dict[str, str] = {}

    # 1) Bar Chart: Cases by UDS unit
    ub = [u for u in stats.get("unit_breakdown", []) if u["detected"] > 0 or u["oriented"] > 0]
    if not ub:
        ub = list(stats.get("unit_breakdown", []))[:6]
    ub_plot = ub[:8]

    fig, ax = plt.subplots(figsize=(6.8, 3.3), dpi=140)
    fig.patch.set_facecolor(C_BG)
    ax.set_facecolor(C_BG)
    labels = [u["short"] for u in ub_plot]
    x = np.arange(len(labels))
    w = 0.26
    v1 = [u["detected"] for u in ub_plot]
    v2 = [u["pec"] for u in ub_plot]
    v3 = [u["oriented"] for u in ub_plot]

    b1 = ax.bar(x - w, v1, w, label="Detectes (Total)", color=C_TEAL, edgecolor="none", zorder=3)
    b2 = ax.bar(x, v2, w, label="Pris en charge", color=C_BLUE, edgecolor="none", zorder=3)
    b3 = ax.bar(x + w, v3, w, label="Orientes", color=C_CORAL, edgecolor="none", zorder=3)

    for bars in (b1, b2, b3):
        for bar in bars:
            h = bar.get_height()
            if h > 0:
                ax.text(bar.get_x() + bar.get_width() / 2, h + max(1, h * 0.02), f"{int(h)}",
                        ha="center", va="bottom", fontsize=7, fontweight="bold", color=C_NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=7, rotation=16, ha="right", color="#334155")
    ax.grid(axis="y", color=C_GRID, linestyle="--", linewidth=0.7, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(C_GRID)
    ax.spines["bottom"].set_color(C_GRID)
    ax.set_title("Repartition par UDS", fontsize=10.5, fontweight="bold", color=C_NAVY, pad=10)
    ax.legend(frameon=False, fontsize=7.5, ncol=3, loc="upper right")
    plt.tight_layout()
    p_bar = os.path.join(out_dir, "chart_uds_bar.png")
    fig.savefig(p_bar, dpi=140, facecolor=C_BG)
    plt.close(fig)
    paths["bar"] = p_bar

    # 2) Trend Line Chart across Trimesters
    tt = stats.get("trim_totals", {})
    t_keys = ["1ER TRIMESTRE", "2EME TRIMESTRE", "3EME TRIMESTRE"]
    t_lbls = ["T1", "T2", "T3"]
    y_det = [tt.get(k, {}).get("detected", 0) for k in t_keys]
    y_pec = [tt.get(k, {}).get("pec", 0) for k in t_keys]
    y_ori = [tt.get(k, {}).get("oriented", 0) for k in t_keys]

    fig, ax = plt.subplots(figsize=(6.0, 3.3), dpi=140)
    fig.patch.set_facecolor(C_BG)
    ax.set_facecolor(C_BG)
    ax.plot(t_lbls, y_det, marker="o", linewidth=2.4, color=C_TEAL, label="Detectes")
    ax.fill_between(t_lbls, y_det, color=C_TEAL, alpha=0.14)
    ax.plot(t_lbls, y_pec, marker="s", linewidth=2.2, color=C_BLUE, label="Pris en charge")
    ax.plot(t_lbls, y_ori, marker="^", linewidth=2.2, color=C_CORAL, label="Orientes")

    for i, val in enumerate(y_det):
        ax.text(i, val + max(1, val * 0.04), f"{val}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=C_TEAL)

    ax.grid(axis="y", color=C_GRID, linestyle="--", linewidth=0.7)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(C_GRID)
    ax.spines["bottom"].set_color(C_GRID)
    ax.set_title("Evolution Trimestrielle (T1 - T3)", fontsize=10.5, fontweight="bold", color=C_NAVY, pad=10)
    ax.legend(frameon=False, fontsize=7.5, ncol=3, loc="upper left")
    plt.tight_layout()
    p_trend = os.path.join(out_dir, "chart_trend.png")
    fig.savefig(p_trend, dpi=140, facecolor=C_BG)
    plt.close(fig)
    paths["trend"] = p_trend

    # 3) Donut Chart: Case Categories (New / Old / PEC / Oriented)
    vals_d = [
        int(stats.get("total_new", 0)),
        int(stats.get("total_old", 0)),
        int(stats.get("total_pec", 0)),
        int(stats.get("total_oriented", 0)),
    ]
    lbls_d = ["Nouveau", "Ancien", "Pris en charge", "Orientes"]
    cols_d = [C_TEAL, C_BLUE, C_AMBER, C_VIOLET]
    if sum(vals_d) == 0:
        vals_d = [1, 1, 1, 1]

    fig, ax = plt.subplots(figsize=(4.2, 3.0), dpi=140)
    fig.patch.set_facecolor(C_BG)
    wedges, _texts, autotexts = ax.pie(
        vals_d,
        colors=cols_d,
        autopct=lambda pct: f"{pct:.0f}%" if pct >= 6 else "",
        startangle=90,
        wedgeprops={"width": 0.42, "edgecolor": "white", "linewidth": 2},
        pctdistance=0.78,
    )
    for at in autotexts:
        at.set_color("white")
        at.set_fontsize(8)
        at.set_fontweight("bold")
    ax.legend(wedges, lbls_d, loc="lower center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=7.5)
    ax.set_title("Repartition des Activites", fontsize=10, fontweight="bold", color=C_NAVY, pad=6)
    plt.tight_layout()
    p_donut = os.path.join(out_dir, "chart_donut.png")
    fig.savefig(p_donut, dpi=140, facecolor=C_BG)
    plt.close(fig)
    paths["donut"] = p_donut

    # 4) Semi-circular Completion Gauge (ANNUEL / Trimester reception rate)
    pct_r = max(0.0, min(100.0, float(stats.get("pct_received", 0.0))))
    rec_n = int(stats.get("received_units", 0))
    tot_n = int(stats.get("total_units", 14))
    fig, ax = plt.subplots(figsize=(4.0, 2.8), dpi=140)
    fig.patch.set_facecolor(C_BG)
    ax.set_aspect("equal")
    ax.add_patch(Wedge((0, 0), 1.0, 0, 180, width=0.28, facecolor="#E2E8F0", edgecolor="white", linewidth=1.5))
    ang = 180.0 - (pct_r / 100.0 * 180.0)
    ax.add_patch(Wedge((0, 0), 1.0, ang, 180, width=0.28, facecolor=C_TEAL, edgecolor="white", linewidth=1.5))
    if pct_r < 100:
        ax.add_patch(Wedge((0, 0), 1.0, 0, ang, width=0.28, facecolor=C_AMBER, edgecolor="white", linewidth=1.5))
    ax.text(0, 0.25, f"{pct_r:.0f}%", ha="center", va="center", fontsize=22, fontweight="bold", color=C_TEAL)
    ax.text(0, 0.02, f"Recus: {rec_n} / {tot_n} UDS", ha="center", va="center", fontsize=8.5, fontweight="bold", color=C_NAVY)
    ax.set_xlim(-1.2, 1.2)
    ax.set_ylim(-0.18, 1.22)
    ax.axis("off")
    ax.set_title("Taux de Reception UDS", fontsize=10, fontweight="bold", color=C_NAVY, pad=4)
    plt.tight_layout()
    p_gauge = os.path.join(out_dir, "chart_gauge.png")
    fig.savefig(p_gauge, dpi=140, facecolor=C_BG)
    plt.close(fig)
    paths["gauge"] = p_gauge

    # 5) Horizontal Bar: Top Disorders
    td = list(stats.get("top_disorders", []))[:6]
    fig, ax = plt.subplots(figsize=(4.8, 3.0), dpi=140)
    fig.patch.set_facecolor(C_BG)
    ax.set_facecolor(C_BG)
    if td:
        d_lbls = [x[0][:24] for x in reversed(td)]
        d_vals = [x[1] for x in reversed(td)]
        bar_cols = [C_CORAL, C_AMBER, C_VIOLET, C_BLUE, C_TEAL_LIGHT, C_TEAL][:len(d_lbls)]
        bars = ax.barh(d_lbls, d_vals, color=bar_cols, height=0.58)
        for bar in bars:
            w_val = bar.get_width()
            ax.text(w_val + max(0.3, w_val * 0.03), bar.get_y() + bar.get_height() / 2, f"{int(w_val)}",
                    va="center", fontsize=7.5, fontweight="bold", color=C_NAVY)
    else:
        ax.text(0.5, 0.5, "Aucune donnee archivee", ha="center", va="center", color=C_SLATE, fontsize=9)
        ax.set_xticks([])
        ax.set_yticks([])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(C_GRID)
    ax.spines["bottom"].set_color(C_GRID)
    ax.tick_params(axis="y", labelsize=7.5)
    ax.set_title("Principaux Troubles Detectes", fontsize=10, fontweight="bold", color=C_NAVY, pad=8)
    plt.tight_layout()
    p_top = os.path.join(out_dir, "chart_disorders.png")
    fig.savefig(p_top, dpi=140, facecolor=C_BG)
    plt.close(fig)
    paths["disorders"] = p_top

    return paths


def export_analytics_pptx(
    stats: Dict[str, object],
    output_path: str,
    ai_summary: str = "",
) -> str:
    """ينتج عرض PowerPoint احترافي وعصري مبني على الإحصائيات الفعلية وملخص Genisi 5 Nexus."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.util import Inches, Pt

    NAVY = RGBColor(0x0F, 0x29, 0x42)
    TEAL = RGBColor(0x0F, 0x76, 0x6E)
    BLUE = RGBColor(0x1D, 0x5B, 0x8A)
    AMBER = RGBColor(0xD9, 0x77, 0x06)
    CORAL = RGBColor(0xE7, 0x6F, 0x51)
    BG_LIGHT = RGBColor(0xF4, 0xF7, 0xFA)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    TEXT_DARK = RGBColor(0x1E, 0x29, 0x3B)
    MUTED = RGBColor(0x64, 0x74, 0x8B)
    BORDER = RGBColor(0xD9, 0xE2, 0xEC)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def _set_bg(slide, color):
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = color

    def _add_header(slide, title: str, subtitle: str = ""):
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.05))
        bar.fill.solid()
        bar.fill.fore_color.rgb = NAVY
        bar.line.fill.background()

        tf = slide.shapes.add_textbox(Inches(0.6), Inches(0.18), Inches(10.5), Inches(0.5)).text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = WHITE

        if subtitle:
            tf2 = slide.shapes.add_textbox(Inches(0.6), Inches(0.64), Inches(10.5), Inches(0.32)).text_frame
            p2 = tf2.paragraphs[0]
            p2.text = subtitle
            p2.font.size = Pt(12)
            p2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

        # Footer brand line
        ft = slide.shapes.add_textbox(Inches(0.6), Inches(7.08), Inches(12.1), Inches(0.3)).text_frame
        fp = ft.paragraphs[0]
        fp.text = "EPSP Batna  |  Genisi 5 Nexus — by AnesNT"
        fp.font.size = Pt(9.5)
        fp.font.color.rgb = MUTED

    # Generate high-res charts in temp dir
    tmp_charts = tempfile.mkdtemp(prefix="pptx_charts_")
    try:
        charts = render_charts_to_pngs(stats, tmp_charts)

        # -------- SLIDE 1: Cover --------
        s1 = prs.slides.add_slide(blank)
        _set_bg(s1, NAVY)
        stripe = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(6.25), Inches(13.333), Inches(0.14))
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = TEAL
        stripe.line.fill.background()

        badge = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(1.4), Inches(3.7), Inches(0.48))
        badge.fill.solid()
        badge.fill.fore_color.rgb = TEAL
        badge.line.fill.background()
        btf = badge.text_frame
        btf.paragraphs[0].text = "EPSP BATNA  •  SANTE SCOLAIRE"
        btf.paragraphs[0].alignment = PP_ALIGN.CENTER
        btf.paragraphs[0].font.size = Pt(12)
        btf.paragraphs[0].font.bold = True
        btf.paragraphs[0].font.color.rgb = WHITE

        tf_t = s1.shapes.add_textbox(Inches(0.85), Inches(2.2), Inches(11.6), Inches(1.8)).text_frame
        tf_t.word_wrap = True
        p_t = tf_t.paragraphs[0]
        p_t.text = "Rapport Statistique & Analytique UDS"
        p_t.font.size = Pt(42)
        p_t.font.bold = True
        p_t.font.color.rgb = WHITE
        p_sub = tf_t.add_paragraph()
        p_sub.space_before = Pt(14)
        p_sub.text = f"Annee: {stats.get('year', '2026-2027')}   |   Periode: {stats.get('trimestre', 'ANNUEL')}   |   {stats.get('scope', 'EPSP Batna')}"
        p_sub.font.size = Pt(19)
        p_sub.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

        tf_f = s1.shapes.add_textbox(Inches(0.85), Inches(6.55), Inches(11.6), Inches(0.5)).text_frame
        pf = tf_f.paragraphs[0]
        pf.text = f"Genere automatiquement par Genisi 5 Nexus (AnesNT)  •  {datetime.date.today().strftime('%d/%m/%Y')}"
        pf.font.size = Pt(12.5)
        pf.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

        # -------- SLIDE 2: KPI Cards + AI Executive Summary --------
        s2 = prs.slides.add_slide(blank)
        _set_bg(s2, BG_LIGHT)
        _add_header(s2, "Synthese Executive & Indicateurs Cles (KPI)", f"{stats.get('year')} — {stats.get('trimestre')}")

        kpis = [
            ("Cas Detectes", f"{int(stats.get('total_detected', 0)):,}", CORAL),
            ("Pris en Charge", f"{int(stats.get('total_pec', 0)):,}", TEAL),
            ("Eleves Orientes", f"{int(stats.get('total_oriented', 0)):,}", BLUE),
            ("Reception UDS", f"{float(stats.get('pct_received', 0)):.1f}%", AMBER),
        ]
        for idx, (label, val, accent) in enumerate(kpis):
            x = Inches(0.6 + idx * 3.1)
            card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(1.4), Inches(2.85), Inches(1.55))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = BORDER
            card.line.width = Pt(1)

            top_bar = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, Inches(1.4), Inches(2.85), Inches(0.1))
            top_bar.fill.solid()
            top_bar.fill.fore_color.rgb = accent
            top_bar.line.fill.background()

            ktf = s2.shapes.add_textbox(x + Inches(0.2), Inches(1.62), Inches(2.45), Inches(1.2)).text_frame
            ktf.word_wrap = True
            p1 = ktf.paragraphs[0]
            p1.text = label
            p1.font.size = Pt(13)
            p1.font.color.rgb = MUTED
            p2 = ktf.add_paragraph()
            p2.space_before = Pt(8)
            p2.text = val
            p2.font.size = Pt(30)
            p2.font.bold = True
            p2.font.color.rgb = NAVY

        sum_card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(3.25), Inches(12.13), Inches(3.55))
        sum_card.fill.solid()
        sum_card.fill.fore_color.rgb = WHITE
        sum_card.line.color.rgb = BORDER
        sum_card.line.width = Pt(1)

        stf = s2.shapes.add_textbox(Inches(0.9), Inches(3.45), Inches(11.5), Inches(3.2)).text_frame
        stf.word_wrap = True
        sp0 = stf.paragraphs[0]
        sp0.text = "Analyse Genisi 5 Nexus — AnesNT"
        sp0.font.size = Pt(15)
        sp0.font.bold = True
        sp0.font.color.rgb = TEAL
        summary_txt = ai_summary.strip() or (
            f"Total cas detectes: {stats.get('total_detected', 0):,} | "
            f"Pris en charge: {stats.get('total_pec', 0):,} | "
            f"Orientes: {stats.get('total_oriented', 0):,} | "
            f"Actions de communication: {stats.get('comm_events_count', 0):,} | "
            f"Taux de reception: {stats.get('pct_received', 0)}% ({stats.get('received_units', 0)}/{stats.get('total_units', 14)} UDS)."
        )
        for line in summary_txt.splitlines()[:10]:
            if not line.strip():
                continue
            pl = stf.add_paragraph()
            pl.space_before = Pt(4)
            pl.text = line.strip()[:140]
            pl.font.size = Pt(12)
            pl.font.color.rgb = TEXT_DARK

        # -------- SLIDE 3: Bar & Trend Charts --------
        s3 = prs.slides.add_slide(blank)
        _set_bg(s3, BG_LIGHT)
        _add_header(s3, "Repartition par Unite & Evolution Trimestrielle", "Analyse graphique des activites UDS")
        s3.shapes.add_picture(charts["bar"], Inches(0.55), Inches(1.4), width=Inches(6.35))
        s3.shapes.add_picture(charts["trend"], Inches(7.05), Inches(1.4), width=Inches(5.75))

        # -------- SLIDE 4: Donut, Gauge & Top Disorders --------
        s4 = prs.slides.add_slide(blank)
        _set_bg(s4, BG_LIGHT)
        _add_header(s4, "Indicateurs de Structure & Principaux Troubles", "Vue analytique detaillee")
        s4.shapes.add_picture(charts["donut"], Inches(0.55), Inches(1.55), width=Inches(3.95))
        s4.shapes.add_picture(charts["gauge"], Inches(4.65), Inches(1.65), width=Inches(3.75))
        s4.shapes.add_picture(charts["disorders"], Inches(8.55), Inches(1.55), width=Inches(4.25))

        # -------- SLIDE 5: Modern UDS Summary Table --------
        s5 = prs.slides.add_slide(blank)
        _set_bg(s5, BG_LIGHT)
        _add_header(s5, "Tableau Recapitulatif des Unites UDS", f"{stats.get('year')} — {stats.get('trimestre')}")

        rows_data = list(stats.get("unit_breakdown", []))[:14]
        n_rows = len(rows_data) + 1
        tbl_shape = s5.shapes.add_table(n_rows, 6, Inches(0.55), Inches(1.3), Inches(12.23), Inches(5.45))
        tbl = tbl_shape.table
        headers = ["Unite UDS", "Detectes", "Pris en charge", "Orientes", "Comm. Soc.", "Statut"]
        col_widths = [Inches(4.83), Inches(1.45), Inches(1.65), Inches(1.45), Inches(1.4), Inches(1.45)]
        for c_i, cw in enumerate(col_widths):
            tbl.columns[c_i].width = cw

        for c_i, htxt in enumerate(headers):
            cell = tbl.cell(0, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = htxt
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
            p.font.size = Pt(11.5)
            p.font.bold = True
            p.font.color.rgb = WHITE

        for r_i, u in enumerate(rows_data, start=1):
            row_bg = WHITE if r_i % 2 == 1 else RGBColor(0xF1, 0xF5, 0xF9)
            vals = [
                str(u["uds"]),
                str(u["detected"]),
                str(u["pec"]),
                str(u["oriented"]),
                str(u["comm"]),
                "Recu" if u["status"] == "مستلم" else "En attente",
            ]
            for c_i, vtxt in enumerate(vals):
                cell = tbl.cell(r_i, c_i)
                cell.fill.solid()
                cell.fill.fore_color.rgb = row_bg
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.text = vtxt
                p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
                p.font.size = Pt(9.5)
                if c_i == 5:
                    p.font.bold = True
                    p.font.color.rgb = TEAL if u["status"] == "مستلم" else AMBER
                else:
                    p.font.color.rgb = TEXT_DARK

        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        prs.save(output_path)
        return output_path
    finally:
        import shutil
        shutil.rmtree(tmp_charts, ignore_errors=True)
