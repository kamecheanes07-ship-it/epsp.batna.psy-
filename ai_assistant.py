# -*- coding: utf-8 -*-
"""
Genisi 5 Nexus — من AnesNT
مساعد الذكاء الاصطناعي المدمج لتطبيق إحصائيات EPSP Batna
متصل افتراضياً بمساحة Hugging Face: https://qwen-qwen3-5-omni-online-demo.hf.space
"""

from __future__ import annotations

import json
import os
import sys
from typing import Dict, List, Optional, Tuple

AI_NAME = "Genisi 5 Nexus"
AI_AUTHOR = "AnesNT"
DEFAULT_SPACE_URL = "https://qwen-qwen3-5-omni-online-demo.hf.space"
AI_CONFIG_NAME = "ai_config.json"

os.environ.setdefault("HF_HUB_DISABLE_PROGRESS_BARS", "1")


def _exe_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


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


def save_ai_config(space_url: str, openai_base_url: str = "", openai_api_key: str = "", openai_model: str = "qwen3.5-omni-plus") -> str:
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


def build_local_smart_summary(prompt: str, stats: Dict[str, object]) -> str:
    """محرك تحليل محلي فوري يعمل مباشرة على أرقام الأرشيف الفعلية كبديل مضمون عند تعذّر الوصول للـ Space."""
    year = stats.get("year", "2026-2027")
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
    p_low = (prompt or "").lower()

    lines = [
        f"مرحباً، معك {AI_NAME} (من {AI_AUTHOR}) — ملخص ذكي فوري بناءً على ملفاتك المؤرشفة للسنة {year} ({trim}):",
        "",
        f"• إجمالي الحالات المسجّلة (trouble diagnostique): {total_detected:,} حالة (تم التكفل بـ {total_pec:,} حالة بنسبة {pec_rate:.1f}%).",
        f"• إجمالي التلاميذ الموجهين (Elève oriente): {total_oriented:,} تلميذ.",
        f"• حملات التوعية والاتصال الاجتماعي (Communication sociele): {comm_count:,} نشاط مسجّل.",
        f"• نسبة استلام تقارير وحدات UDS: {pct_recv:.1f}% ({received_units} من أصل {total_units} وحدة).",
        f"• إجمالي ملفات الإكسل المؤرشفة: {total_files:,} ملف.",
    ]

    if top_disorders:
        lines.append("")
        lines.append("أبرز الحالات والاضطرابات المسجّلة:")
        for label, val in top_disorders[:5]:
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
        "3. استخدام زر «تصدير PowerPoint» في تبويب الإحصائيات والرسوم البيانية لإخراج عرض جاهز للاجتماع.",
    ])
    return "\n".join(lines)


def _try_gradio_space(space_url: str, system_prompt: str, user_prompt: str) -> Optional[str]:
    try:
        from gradio_client import Client
    except ImportError:
        return None
    try:
        client = Client(space_url, verbose=False)
        # Try common text-chat endpoints gracefully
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


def _try_openai_compatible(base_url: str, api_key: str, model_name: str, system_prompt: str, user_prompt: str) -> Optional[str]:
    if not base_url or not api_key:
        return None
    try:
        import urllib.request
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
) -> Tuple[str, str]:
    """يرسل السؤال إلى Genisi 5 Nexus مع سياق كامل لإحصائيات الأرشيف.
    يرجع (النص، المصدر) حيث المصدر إما 'cloud' أو 'local'.
    """
    cfg = config or load_ai_config()
    compact_ctx = (
        f"السنة: {stats.get('year', '-')} | الفصل: {stats.get('trimestre', '-')} | "
        f"الحالات المكتشفة: {stats.get('total_detected', 0)} | المتكفل بها: {stats.get('total_pec', 0)} | "
        f"الموجهون: {stats.get('total_oriented', 0)} | حملات التوعية: {stats.get('comm_events_count', 0)} | "
        f"استلام UDS: {stats.get('received_units', 0)}/{stats.get('total_units', 14)} ({stats.get('pct_received', 0)}%) | "
        f"إجمالي الملفات: {stats.get('total_files', 0)} | "
        f"أبرز الاضطرابات: {stats.get('top_disorders', [])[:6]} | "
        f"وحدات ناقصة: {stats.get('missing_units', [])}"
    )
    sys_prompt = (
        f"أنت {AI_NAME} من تطوير {AI_AUTHOR}، مساعد ذكي متخصص في تحليل إحصائيات الصحة المدرسية (EPSP Batna). "
        "أجب بالعربية الواضحة والمختصرة، واعتمد فقط على الأرقام المعطاة دون اختلاق أرقام."
    )
    full_user = f"البيانات الفعلية من الأرشيف:\n{compact_ctx}\n\nسؤال المستخدم: {user_prompt}"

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

    # 3) Instant smart local summary grounded in real Excel data
    return build_local_smart_summary(user_prompt, stats), "local"
