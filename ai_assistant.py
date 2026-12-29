# -*- coding: utf-8 -*-
"""
Genisi 5 Nexus — من AnesNT
مساعد الذكاء الاصطناعي المدمج لتطبيق إحصائيات EPSP Batna
المزايا:
- متصل افتراضياً بمساحة Hugging Face: https://qwen-qwen3-5-omni-online-demo.hf.space
- دعم اختياري لأي نقطة OpenAI-compatible
- وعي فوري بالتاريخ والوقت والسنة الدراسية والفصل الحالي
- أداة بحث مباشر في الويب (DuckDuckGo بدون مفتاح API)
- أدوات تحليل محلية فورية لأرشيف UDS وPsychologie وDSS
"""

from __future__ import annotations

import datetime
import html
import json
import os
import re
import sys
import urllib.parse
import urllib.request
from typing import Dict, List, Optional, Tuple

AI_NAME = "Genisi 5 Nexus"
AI_AUTHOR = "AnesNT"
DEFAULT_SPACE_URL = "https://qwen-qwen3-5-omni-online-demo.hf.space"
AI_CONFIG_NAME = "ai_config.json"

os.environ.setdefault("HF_HUB_DISABLE_PROGRESS_BARS", "1")

_AR_DAYS = {
    0: "الاثنين",
    1: "الثلاثاء",
    2: "الأربعاء",
    3: "الخميس",
    4: "الجمعة",
    5: "السبت",
    6: "الأحد",
}

_AR_MONTHS = {
    1: "جانفي",
    2: "فيفري",
    3: "مارس",
    4: "أفريل",
    5: "ماي",
    6: "جوان",
    7: "جويلية",
    8: "أوت",
    9: "سبتمبر",
    10: "أكتوبر",
    11: "نوفمبر",
    12: "ديسمبر",
}


def _exe_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_current_datetime_context() -> Dict[str, str]:
    now = datetime.datetime.now()
    day_ar = _AR_DAYS.get(now.weekday(), "")
    month_ar = _AR_MONTHS.get(now.month, str(now.month))
    date_ar = f"{day_ar} {now.day:02d} {month_ar} {now.year}"
    date_iso = now.strftime("%Y-%m-%d")
    time_str = now.strftime("%H:%M")

    # تقدير السنة الدراسية والفصل في الجزائر
    if now.month >= 9:
        school_year = f"{now.year}-{now.year + 1}"
        trim_guess = "1ER TRIMESTRE"
    elif now.month <= 3:
        school_year = f"{now.year - 1}-{now.year}"
        trim_guess = "2EME TRIMESTRE"
    elif now.month <= 6:
        school_year = f"{now.year - 1}-{now.year}"
        trim_guess = "3EME TRIMESTRE"
    else:
        school_year = f"{now.year - 1}-{now.year}"
        trim_guess = "ANNUEL"

    return {
        "date_ar": date_ar,
        "date_iso": date_iso,
        "time": time_str,
        "school_year": school_year,
        "trim_guess": trim_guess,
    }


def load_ai_config() -> Dict[str, str]:
    path = os.path.join(_exe_dir(), AI_CONFIG_NAME)
    if os.path.isfile(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return {
                    "space_url": str(data.get("space_url") or DEFAULT_SPACE_URL).strip(),
                    "openai_base_url": str(data.get("openai_base_url") or "").strip(),
                    "openai_api_key": str(data.get("openai_api_key") or "").strip(),
                    "openai_model": str(data.get("openai_model") or "qwen3.5-omni-plus").strip(),
                }
        except Exception:
            pass
    return {
        "space_url": DEFAULT_SPACE_URL,
        "openai_base_url": "",
        "openai_api_key": "",
        "openai_model": "qwen3.5-omni-plus",
    }


def save_ai_config(
    space_url: str,
    openai_base_url: str = "",
    openai_api_key: str = "",
    openai_model: str = "qwen3.5-omni-plus",
) -> str:
    path = os.path.join(_exe_dir(), AI_CONFIG_NAME)
    payload = {
        "space_url": (space_url or DEFAULT_SPACE_URL).strip(),
        "openai_base_url": (openai_base_url or "").strip(),
        "openai_api_key": (openai_api_key or "").strip(),
        "openai_model": (openai_model or "qwen3.5-omni-plus").strip(),
    }
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    return path


def web_search(query: str, max_results: int = 5) -> List[Dict[str, str]]:
    """يبحث مباشرة في الويب عبر DuckDuckGo (بدون الحاجة لمفتاح API)."""
    q = (query or "").strip()
    if not q:
        return []
    results: List[Dict[str, str]] = []
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
        "Accept-Language": "ar,fr;q=0.9,en;q=0.8",
    }

    # 1) DuckDuckGo HTML endpoint
    try:
        url = "https://html.duckduckgo.com/html/?q=" + urllib.parse.quote(q)
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=10) as resp:
            page = resp.read().decode("utf-8", errors="ignore")

        links = re.findall(
            r'<a[^>]*class="result__a"[^>]*href="([^"]+)"[^>]*>(.*?)</a>',
            page,
            flags=re.S | re.I,
        )
        snips = re.findall(
            r'<a[^>]*class="result__snippet"[^>]*>(.*?)</a>|<div[^>]*class="result__snippet"[^>]*>(.*?)</div>',
            page,
            flags=re.S | re.I,
        )
        for idx, (href, raw_title) in enumerate(links[:max_results]):
            title = html.unescape(re.sub(r"<[^>]+>", "", raw_title)).strip()
            snippet = ""
            if idx < len(snips):
                raw_s = snips[idx][0] or snips[idx][1] or ""
                snippet = html.unescape(re.sub(r"<[^>]+>", "", raw_s)).strip()
            # فك رابط التحويل uddg إن وجد
            clean_url = href
            if "uddg=" in href:
                m = re.search(r"uddg=([^&]+)", href)
                if m:
                    clean_url = urllib.parse.unquote(m.group(1))
            if title:
                results.append({"title": title, "snippet": snippet, "url": clean_url})
    except Exception:
        pass

    # 2) Fallback: DuckDuckGo Instant Answer JSON API
    if not results:
        try:
            url = (
                "https://api.duckduckgo.com/?q="
                + urllib.parse.quote(q)
                + "&format=json&no_html=1&skip_disambig=1"
            )
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=8) as resp:
                data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            if data.get("AbstractText"):
                results.append({
                    "title": str(data.get("Heading") or q),
                    "snippet": str(data["AbstractText"]),
                    "url": str(data.get("AbstractURL") or ""),
                })
            for rt in (data.get("RelatedTopics") or [])[:max_results]:
                if isinstance(rt, dict) and rt.get("Text"):
                    results.append({
                        "title": str(rt.get("Text"))[:80],
                        "snippet": str(rt.get("Text")),
                        "url": str(rt.get("FirstURL") or ""),
                    })
        except Exception:
            pass

    return results[:max_results]


def _should_auto_search(prompt: str) -> bool:
    p = (prompt or "").lower()
    triggers = [
        "ابحث", "بحث في", "في النت", "انترنت", "الإنترنت", "الويب", "جوجل", "google",
        "search", "web", "أخبار", "اخر اخبار", "آخر أخبار", "ما هو", "ما هي آخر",
        "سعر", "طقس", "معلومات عن", "تعريف ", "wikipedia", "ويكيبيديا",
    ]
    return any(t in p for t in triggers)


def _is_date_question(prompt: str) -> bool:
    p = (prompt or "").lower()
    triggers = [
        "التاريخ", "تاريخ اليوم", "اليوم كم", "كم اليوم", "اي يوم", "أي يوم",
        "الساعة", "الوقت", "الآن كم", "date", "today", "time", "الفصل الحالي", "السنة الدراسية الحالية",
    ]
    return any(t in p for t in triggers)


def build_local_smart_summary(
    prompt: str,
    stats: Dict[str, object],
    web_results: Optional[List[Dict[str, str]]] = None,
    archive_overview: Optional[Dict[str, object]] = None,
) -> str:
    """محرك تحليل محلي فوري يعمل مباشرة على أرقام الأرشيف الفعلية + التاريخ + نتائج الويب."""
    dt = get_current_datetime_context()
    p_low = (prompt or "").lower()
    lines: List[str] = []

    if _is_date_question(p_low):
        lines.extend([
            f"📅 التاريخ اليوم: {dt['date_ar']} ({dt['date_iso']})",
            f"⏰ الوقت الحالي: {dt['time']}",
            f"🎓 السنة الدراسية المقدرة: {dt['school_year']} — الفصل المقترح: {dt['trim_guess']}",
            "",
        ])

    if web_results:
        lines.append(f"🌐 نتائج البحث المباشر من الإنترنت حول «{prompt}»:")
        for i, item in enumerate(web_results, start=1):
            lines.append(f"{i}. {item['title']}")
            if item.get("snippet"):
                lines.append(f"   {item['snippet']}")
            if item.get("url"):
                lines.append(f"   الرابط: {item['url']}")
        lines.append("")
        if _is_date_question(p_low) or _should_auto_search(p_low):
            if not any(k in p_low for k in ["ملف", "وحد", "اضطراب", "احصا", "إحصا", "تقرير", "uds", "dss", "psycho"]):
                lines.append(f"— {AI_NAME} (من {AI_AUTHOR})")
                return "\n".join(lines)

    year = stats.get("year", dt["school_year"])
    trim = stats.get("trimestre", "الكل (سنوي)")
    total_detected = int(stats.get("total_detected", 0) or 0)
    total_pec = int(stats.get("total_pec", 0) or 0)
    total_oriented = int(stats.get("total_oriented", 0) or 0)
    total_files = int(stats.get("total_files", 0) or 0)
    received_units = int(stats.get("received_units", 0) or 0)
    total_units = int(stats.get("total_units", 14) or 14)
    pct_recv = float(stats.get("pct_received", 0.0) or 0.0)
    missing_units: List[str] = list(stats.get("missing_units", []) or [])
    top_disorders: List[Tuple[str, int]] = list(stats.get("top_disorders", []) or [])
    comm_count = int(stats.get("comm_events_count", 0) or 0)
    pec_rate = (total_pec / total_detected * 100.0) if total_detected > 0 else 0.0

    lines.extend([
        f"مرحباً، معك {AI_NAME} (من {AI_AUTHOR}) — {dt['date_ar']} ({dt['time']}):",
        f"ملخص ذكي فوري بناءً على ملفاتك المؤرشفة للسنة {year} ({trim}):",
        "",
        f"• إجمالي الحالات المسجّلة (trouble diagnostique): {total_detected:,} حالة (تم التكفل بـ {total_pec:,} حالة بنسبة {pec_rate:.1f}%).",
        f"• إجمالي التلاميذ الموجهين (Elève oriente): {total_oriented:,} تلميذ.",
        f"• حملات التوعية والاتصال الاجتماعي (Communication sociele): {comm_count:,} نشاط مسجّل.",
        f"• نسبة استلام تقارير وحدات UDS: {pct_recv:.1f}% ({received_units} من أصل {total_units} وحدة).",
        f"• إجمالي ملفات الإكسل المؤرشفة: {total_files:,} ملف.",
    ])

    if archive_overview and int(archive_overview.get("total", 0) or 0) > 0:
        lines.append(
            f"• توزيع الملفات حسب المجلدات: UDS ({archive_overview.get('uds', 0)}) | "
            f"Psychologie ({archive_overview.get('psycho', 0)}) | "
            f"DSS ({archive_overview.get('dss', 0)})"
        )

    if top_disorders:
        lines.append("")
        lines.append("أبرز الحالات والاضطرابات المسجّلة:")
        for label, val in top_disorders[:6]:
            lines.append(f"  - {label}: {val:,}")

    if missing_units or "متأخر" in p_low or "ناقص" in p_low:
        lines.append("")
        if missing_units:
            lines.append(f"الوحدات المتبقية/الناقصة ({len(missing_units)}):")
            for u in missing_units[:14]:
                lines.append(f"  - {u}")
        else:
            lines.append("✅ جميع وحدات UDS الـ 14 مكتملة ومؤرشفة!")

    lines.extend([
        "",
        "توصيات تنفيذية مقترحة:",
        "1. متابعة الوحدات المتأخرة لاستكمال الأرشيف السنوي قبل إغلاق الحصيلة.",
        "2. تعزيز التكفل النفسي والبيداغوجي بالاضطرابات الأعلى تسجيلاً في الجدول.",
        "3. يمكنك تفعيل زر «🌐 بحث في الويب» لطرح أي سؤال خارجي أو الضغط على «تصدير PowerPoint» لإخراج عرض جاهز للاجتماع.",
    ])
    return "\n".join(lines)


def _try_gradio_space(space_url: str, system_prompt: str, user_prompt: str) -> Optional[str]:
    try:
        from gradio_client import Client
    except ImportError:
        return None
    try:
        client = Client(space_url, verbose=False)
        full_prompt = f"{system_prompt}\n\n{user_prompt}".strip()
        for fn in ("/chat_predict", "/predict", "/generate"):
            try:
                res = client.predict(
                    full_prompt, None, None, None, [], system_prompt, 0.5, 0.8, 20,
                    api_name=fn,
                )
                if isinstance(res, str) and res.strip():
                    return res.strip()
                if isinstance(res, (list, tuple)):
                    for item in res:
                        if isinstance(item, list) and item and isinstance(item[-1], dict):
                            txt = str(item[-1].get("content") or "").strip()
                            if txt:
                                return txt
                        if isinstance(item, str) and item.strip():
                            return item.strip()
            except Exception:
                continue
    except Exception:
        return None
    return None


def _try_openai_compatible(
    base_url: str,
    api_key: str,
    model_name: str,
    system_prompt: str,
    user_prompt: str,
) -> Optional[str]:
    if not base_url or not api_key:
        return None
    try:
        url = base_url.rstrip("/") + "/chat/completions"
        payload = json.dumps({
            "model": model_name or "qwen3.5-omni-plus",
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            "temperature": 0.4,
        }).encode("utf-8")
        req = urllib.request.Request(
            url,
            data=payload,
            headers={
                "Content-Type": "application/json",
                "Authorization": f"Bearer {api_key}",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return str(data["choices"][0]["message"]["content"]).strip()
    except Exception:
        return None


def ask_genisi(
    user_prompt: str,
    stats: Dict[str, object],
    config: Optional[Dict[str, str]] = None,
    use_web_search: bool = False,
    archive_overview: Optional[Dict[str, object]] = None,
) -> Tuple[str, str]:
    """يرسل السؤال إلى Genisi 5 Nexus مع التاريخ والوقت والأرشيف وأداة بحث الويب.
    يرجع (النص، المصدر) حيث المصدر: 'cloud' أو 'web' أو 'local'.
    """
    cfg = config or load_ai_config()
    dt = get_current_datetime_context()

    web_results: List[Dict[str, str]] = []
    if use_web_search or _should_auto_search(user_prompt):
        web_results = web_search(user_prompt, max_results=5)

    web_ctx = ""
    if web_results:
        web_lines = [f"- {w['title']}: {w.get('snippet', '')} ({w.get('url', '')})" for w in web_results]
        web_ctx = "\n\nنتائج بحث الويب المباشر:\n" + "\n".join(web_lines)

    compact_ctx = (
        f"التاريخ الآن: {dt['date_ar']} ({dt['date_iso']}) الساعة {dt['time']} | "
        f"السنة الدراسية الحالية: {dt['school_year']} | الفصل المقترح: {dt['trim_guess']} | "
        f"سنة الأرشيف المختارة: {stats.get('year', '-')} | الفصل: {stats.get('trimestre', '-')} | "
        f"الحالات المكتشفة: {stats.get('total_detected', 0)} | المتكفل بها: {stats.get('total_pec', 0)} | "
        f"الموجهون: {stats.get('total_oriented', 0)} | حملات التوعية: {stats.get('comm_events_count', 0)} | "
        f"استلام UDS: {stats.get('received_units', 0)}/{stats.get('total_units', 14)} ({stats.get('pct_received', 0)}%) | "
        f"إجمالي الملفات: {stats.get('total_files', 0)} | "
        f"أبرز الاضطرابات: {stats.get('top_disorders', [])[:6]} | "
        f"وحدات ناقصة: {stats.get('missing_units', [])}"
    )
    sys_prompt = (
        f"أنت {AI_NAME} من تطوير {AI_AUTHOR}، مساعد ذكي متخصص في تحليل إحصائيات الصحة المدرسية (EPSP Batna) "
        f"ولديك معرفة دقيقة بالتاريخ والوقت الحالي ({dt['date_ar']} {dt['time']}) وأداة بحث مباشر في الويب. "
        "أجب بالعربية الواضحة والمختصرة، واعتمد فقط على الأرقام ونتائج البحث المعطاة دون اختلاق."
    )
    full_user = f"السياق الحي:\n{compact_ctx}{web_ctx}\n\nسؤال المستخدم: {user_prompt}"

    # 1) Try OpenAI-compatible endpoint if user configured one
    ans = _try_openai_compatible(
        cfg.get("openai_base_url", ""),
        cfg.get("openai_api_key", ""),
        cfg.get("openai_model", "qwen3.5-omni-plus"),
        sys_prompt,
        full_user,
    )
    if ans:
        return ans, "cloud"

    # 2) Try Hugging Face Space URL (https://qwen-qwen3-5-omni-online-demo.hf.space)
    ans = _try_gradio_space(cfg.get("space_url") or DEFAULT_SPACE_URL, sys_prompt, full_user)
    if ans:
        return ans, "cloud"

    # 3) Instant smart local answer with real archive + live date + web search results
    ans_local = build_local_smart_summary(
        user_prompt,
        stats,
        web_results=web_results,
        archive_overview=archive_overview,
    )
    return ans_local, ("web" if web_results else "local")
