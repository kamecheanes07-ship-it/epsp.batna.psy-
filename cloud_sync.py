# -*- coding: utf-8 -*-
"""
وحدة المزامنة والأرشفة السحابية مع Hugging Face Dataset
المستودع الافتراضي: anesn-728/EPSP_Batna_psy_cor_statics
"""

from __future__ import annotations

import os
os.environ["HF_HUB_DISABLE_PROGRESS_BARS"] = "1"

import sys as _sys_guard
class _NullStream:
    def write(self, _s):
        return 0
    def flush(self):
        pass
    def isatty(self):
        return False

if _sys_guard.stdout is None:
    _sys_guard.stdout = _NullStream()
if _sys_guard.stderr is None:
    _sys_guard.stderr = _NullStream()


import json
import os
import shutil
import sys
from typing import Callable, Dict, List, Optional, Tuple

DEFAULT_REPO_ID = "anesn-728/EPSP_Batna_psy_cor_statics"
CONFIG_FILENAME = "hf_config.json"
STATS_FOLDER_NAME = "cordinatrice statistics"


def _resource_path(relative_path: str) -> str:
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


def _exe_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_stats_root(desktop_dir: Optional[str] = None) -> str:
    if desktop_dir is None:
        desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    return os.path.join(desktop_dir, STATS_FOLDER_NAME)


def _writable_config_path() -> str:
    return os.path.join(_exe_dir(), CONFIG_FILENAME)


def _hidden_stats_config_path() -> str:
    return os.path.join(get_stats_root(), ".hf_config.json")


def load_hf_config() -> Dict[str, str]:
    candidates = [
        _writable_config_path(),
        _hidden_stats_config_path(),
        _resource_path(CONFIG_FILENAME),
    ]
    for path in candidates:
        if os.path.isfile(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    return {
                        "repo_id": str(data.get("repo_id") or DEFAULT_REPO_ID).strip(),
                        "token": str(data.get("token") or "").strip(),
                        "auto_sync": bool(data.get("auto_sync", True)),
                    }
            except Exception:
                continue
    return {"repo_id": DEFAULT_REPO_ID, "token": "", "auto_sync": True}


def save_hf_config(repo_id: str, token: str, auto_sync: bool = True) -> str:
    repo_id = (repo_id or DEFAULT_REPO_ID).strip()
    token = (token or "").strip()
    payload = {"repo_id": repo_id, "token": token, "auto_sync": bool(auto_sync)}
    target = _writable_config_path()
    try:
        os.makedirs(os.path.dirname(target), exist_ok=True)
        with open(target, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2, ensure_ascii=False)
        return target
    except Exception:
        fallback = _hidden_stats_config_path()
        os.makedirs(os.path.dirname(fallback), exist_ok=True)
        with open(fallback, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2, ensure_ascii=False)
        return fallback


def _require_hf():
    os.environ["HF_HUB_DISABLE_PROGRESS_BARS"] = "1"
    if sys.stdout is None:
        sys.stdout = _NullStream()
    if sys.stderr is None:
        sys.stderr = _NullStream()
    try:
        from huggingface_hub import HfApi, hf_hub_download, snapshot_download
        try:
            from huggingface_hub.utils import disable_progress_bars
            disable_progress_bars()
        except Exception:
            pass
        return HfApi, hf_hub_download, snapshot_download
    except ImportError as exc:
        raise RuntimeError(
            "مكتبة huggingface_hub غير مثبتة. يرجى تثبيتها بالأمر: pip install huggingface_hub"
        ) from exc


def test_connection(repo_id: str, token: str) -> Tuple[bool, str]:
    HfApi, _, _ = _require_hf()
    repo_id = (repo_id or "").strip()
    token = (token or "").strip()
    if not repo_id:
        return False, "يرجى إدخال اسم المستودع (Dataset ID)."
    if not token:
        return False, "يرجى إدخال رمز التوكن (Hugging Face Token)."
    try:
        api = HfApi(token=token)
        info = api.dataset_info(repo_id=repo_id)
        user_info = api.whoami()
        uname = user_info.get("name", "") if isinstance(user_info, dict) else ""
        return True, f"الاتصال ناجح! الحساب: {uname} | المستودع: {info.id}"
    except Exception as exc:
        return False, f"تعذّر الاتصال بالمستودع: {exc}"


def list_cloud_files(repo_id: str, token: str) -> List[str]:
    HfApi, _, _ = _require_hf()
    api = HfApi(token=token.strip())
    files = api.list_repo_files(repo_id=repo_id.strip(), repo_type="dataset")
    ignored = {".gitattributes", "README.md", ".hf_config.json", CONFIG_FILENAME}
    return [f for f in sorted(files) if f not in ignored and not os.path.basename(f).startswith("~$")]


def upload_entire_archive(
    repo_id: str,
    token: str,
    local_root: Optional[str] = None,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> int:
    HfApi, _, _ = _require_hf()
    local_root = local_root or get_stats_root()
    if not os.path.isdir(local_root):
        raise FileNotFoundError(f"المجلد المحلي غير موجود: {local_root}")

    if progress_cb:
        progress_cb("جاري رفع كامل مجلد الإحصائيات إلى Hugging Face...")

    api = HfApi(token=token.strip())
    # Count real files to upload
    file_count = 0
    for root, dirs, files in os.walk(local_root):
        for fn in files:
            if fn.startswith("~$") or fn.endswith(".tmp") or fn in (".hf_config.json", CONFIG_FILENAME):
                continue
            file_count += 1

    api.upload_folder(
        folder_path=local_root,
        repo_id=repo_id.strip(),
        repo_type="dataset",
        ignore_patterns=["~$*", "*.tmp", ".hf_config.json", CONFIG_FILENAME, "__pycache__/*"],
        commit_message="Sync cordinatrice statistics archive from EPSP Batna app",
    )
    if progress_cb:
        progress_cb(f"تمت مزامنة ورفع {file_count} ملف بنجاح.")
    return file_count


def download_entire_archive(
    repo_id: str,
    token: str,
    local_root: Optional[str] = None,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> str:
    _, _, snapshot_download = _require_hf()
    local_root = local_root or get_stats_root()
    os.makedirs(local_root, exist_ok=True)
    if progress_cb:
        progress_cb("جاري تنزيل واسترجاع الأرشيف من Hugging Face...")
    out_dir = snapshot_download(
        repo_id=repo_id.strip(),
        repo_type="dataset",
        token=token.strip(),
        local_dir=local_root,
        ignore_patterns=[".gitattributes", "README.md", ".hf_config.json", CONFIG_FILENAME],
    )
    if progress_cb:
        progress_cb("تم استرجاع الأرشيف السحابي إلى المجلد المحلي بنجاح.")
    return out_dir


def upload_custom_file(
    repo_id: str,
    token: str,
    local_file: str,
    remote_folder: str = "Autres",
    progress_cb: Optional[Callable[[str], None]] = None,
) -> str:
    HfApi, _, _ = _require_hf()
    if not os.path.isfile(local_file):
        raise FileNotFoundError(f"الملف غير موجود: {local_file}")
    fname = os.path.basename(local_file)
    folder_clean = (remote_folder or "").strip().strip("/\\").replace("\\", "/")
    path_in_repo = f"{folder_clean}/{fname}" if folder_clean else fname
    if progress_cb:
        progress_cb(f"جاري رفع الملف: {fname} ...")
    api = HfApi(token=token.strip())
    api.upload_file(
        path_or_fileobj=local_file,
        path_in_repo=path_in_repo,
        repo_id=repo_id.strip(),
        repo_type="dataset",
        commit_message=f"Upload {path_in_repo} from EPSP Batna app",
    )
    if progress_cb:
        progress_cb(f"تم رفع الملف بنجاح إلى: {path_in_repo}")
    return path_in_repo


def download_cloud_file(
    repo_id: str,
    token: str,
    path_in_repo: str,
    dest_filepath: str,
) -> str:
    _, hf_hub_download, _ = _require_hf()
    cached = hf_hub_download(
        repo_id=repo_id.strip(),
        filename=path_in_repo,
        repo_type="dataset",
        token=token.strip(),
    )
    os.makedirs(os.path.dirname(dest_filepath), exist_ok=True)
    shutil.copy2(cached, dest_filepath)
    return dest_filepath


def delete_cloud_file(repo_id: str, token: str, path_in_repo: str) -> None:
    HfApi, _, _ = _require_hf()
    api = HfApi(token=token.strip())
    api.delete_file(
        path_in_repo=path_in_repo,
        repo_id=repo_id.strip(),
        repo_type="dataset",
        commit_message=f"Delete {path_in_repo} from EPSP Batna app",
    )


def snapshot_local_archive(local_root: Optional[str] = None) -> Dict[str, Tuple[int, float]]:
    """يرجع بصمة الملفات المحلية (المسار النسبي -> (الحجم، وقت التعديل)) لاكتشاف أي ملف جديد تلقائياً."""
    local_root = local_root or get_stats_root()
    snap: Dict[str, Tuple[int, float]] = {}
    if not os.path.isdir(local_root):
        return snap
    for root, dirs, files in os.walk(local_root):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            if fn.startswith("~$") or fn.endswith(".tmp") or fn in (".hf_config.json", CONFIG_FILENAME):
                continue
            fp = os.path.join(root, fn)
            try:
                st = os.stat(fp)
                rel = os.path.relpath(fp, local_root).replace("\\", "/")
                snap[rel] = (st.st_size, round(st.st_mtime, 1))
            except OSError:
                continue
    return snap
