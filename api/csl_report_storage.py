"""Supabase Storage を使った CSL マルチチャネルレポートの永続化ヘルパ。

app/main.py の Supabase Storage REST 呼び出し (requests ベース) と同じ流儀で実装する。
event-manager の csl_report_storage.py (supabase-py クライアント版) と機能は同等。

レイアウト (バケット: CSL_REPORT_BUCKET, デフォルト "csl-report"):
- master/doctor/{period}/email.json, callKeyMessage.json, event.json  (period: "YYYY-1h" / "YYYY-2h")
- bk/YYYYMMDD/docterData.csv
- master-csv/{name}  (TargetList_ALL_NEW.csv, TargetList_ALL_OLD.csv, User.csv)
- event-csv/{name}   (Event_attendees_list_merged_3.csv, event_master.csv)
"""

from __future__ import annotations

import json
import os
import re
from typing import Dict, List, Optional

import requests

SUPABASE_URL = os.environ.get("SUPABASE_URL", "")
SUPABASE_SERVICE_ROLE_KEY = os.environ.get("SUPABASE_SERVICE_ROLE_KEY", "")
BUCKET = os.getenv("CSL_REPORT_BUCKET", "csl-report")

# masterData CSV (上書き型、通常用/医師別用で共通して使用する)
MASTER_CSV_FILES = ["TargetList_ALL_NEW.csv", "TargetList_ALL_OLD.csv", "User.csv"]

# 医師別用の event 系 createData CSV
EVENT_CSV_FILES = ["Event_attendees_list_merged_3.csv", "event_master.csv"]

# 医師別用の旧 JSON (masterData/ にマウントして使う)
PAST_FILES = ["email.json", "callKeyMessage.json", "event.json"]


def _headers(content_type: Optional[str] = None) -> dict:
    headers = {
        "Authorization": f"Bearer {SUPABASE_SERVICE_ROLE_KEY}",
        "apikey": SUPABASE_SERVICE_ROLE_KEY,
    }
    if content_type:
        headers["Content-Type"] = content_type
    return headers


def _list_objects(prefix: str) -> List[dict]:
    if not SUPABASE_URL or not SUPABASE_SERVICE_ROLE_KEY:
        return []
    url = f"{SUPABASE_URL}/storage/v1/object/list/{BUCKET}"
    body = {"prefix": prefix, "limit": 200, "offset": 0, "sortBy": {"column": "name", "order": "desc"}}
    try:
        res = requests.post(url, headers=_headers("application/json"), json=body, timeout=15)
        if not res.ok:
            return []
        items = res.json()
        return items if isinstance(items, list) else []
    except Exception:
        return []


def _download(path: str) -> Optional[bytes]:
    if not SUPABASE_URL or not SUPABASE_SERVICE_ROLE_KEY:
        return None
    url = f"{SUPABASE_URL}/storage/v1/object/{BUCKET}/{path}"
    try:
        res = requests.get(url, headers=_headers(), timeout=30)
        if not res.ok:
            return None
        return res.content
    except Exception:
        return None


def _upload(path: str, data: bytes, content_type: str) -> bool:
    if not SUPABASE_URL or not SUPABASE_SERVICE_ROLE_KEY:
        return False
    url = f"{SUPABASE_URL}/storage/v1/object/{BUCKET}/{path}"
    headers = _headers(content_type)
    headers["x-upsert"] = "true"
    try:
        res = requests.post(url, headers=headers, data=data, timeout=60)
        return res.ok
    except Exception:
        return False


# ---- 期間キー -----------------------------------------------------------


def period_key_from_date(date_str: Optional[str]) -> Optional[str]:
    """YYYY-MM-DD → 'YYYY-1h' (1〜6月) / 'YYYY-2h' (7〜12月)。不正なら None。"""
    if not date_str:
        return None
    m = re.match(r"^(\d{4})-(\d{1,2})-\d{1,2}", str(date_str).strip())
    if not m:
        return None
    year = int(m.group(1))
    month = int(m.group(2))
    if 1 <= month <= 6:
        return f"{year}-1h"
    if 7 <= month <= 12:
        return f"{year}-2h"
    return None


def legacy_period_for(period: Optional[str]) -> Optional[str]:
    """現期間に対応する旧期 period を返す。2H期→同年1H。1H期→旧期不要 (None)。"""
    if not period:
        return None
    m = re.match(r"^(\d{4})-([12])h$", str(period).strip())
    if not m:
        return None
    year = int(m.group(1))
    half = m.group(2)
    if half == "2":
        return f"{year}-1h"
    return None


# ---- 旧 JSON (masterData/*.json) ----------------------------------------


def fetch_past_master(period: Optional[str] = None, kind: str = "doctor") -> Dict[str, bytes]:
    out: Dict[str, bytes] = {}
    if not period:
        return out
    for fn in PAST_FILES:
        blob = _download(f"master/{kind}/{period}/{fn}")
        if blob:
            out[f"masterData/{fn}"] = blob
    return out


def list_past_master(period: Optional[str] = None, kind: str = "doctor") -> Dict[str, dict]:
    out: Dict[str, dict] = {}
    if not period:
        for fn in PAST_FILES:
            out[fn] = {"exists": False, "size": None, "updated_at": None}
        return out
    items = _list_objects(f"master/{kind}/{period}")
    by_name = {}
    for it in items:
        name = it.get("name")
        if not name:
            continue
        meta = it.get("metadata") or {}
        by_name[name] = {
            "exists": True,
            "size": meta.get("size"),
            "updated_at": it.get("updated_at") or it.get("created_at"),
        }
    for fn in PAST_FILES:
        out[fn] = by_name.get(fn, {"exists": False, "size": None, "updated_at": None})
    return out


def upload_master(outputs: Dict[str, bytes], period: Optional[str] = None, kind: str = "doctor") -> List[str]:
    """convert 後の result/*.json を masterData として period 付きで保存。期間不明は保存しない。"""
    if not period:
        return []
    saved: List[str] = []
    for fn in PAST_FILES:
        rel = f"result/{fn}"
        if rel not in outputs:
            continue
        path = f"master/{kind}/{period}/{fn}"
        if _upload(path, outputs[rel], "application/json"):
            saved.append(path)
    return saved


# ---- _BK (docterData.csv 履歴) ------------------------------------------


def fetch_latest_bk(exclude: Optional[str] = None, before: Optional[str] = None) -> Dict[str, bytes]:
    """直近の _BK/{YYYYMMDD}/docterData.csv を取得。

    exclude: 除外したい YYYYMMDD (今回出力予定の日付など)。
    before:  この YYYYMMDD より厳密に古い (< before) 日付のみ対象とする。
    """
    items = _list_objects("bk")
    names = sorted(
        [it["name"] for it in items if it.get("name") and not it["name"].startswith(".")],
        reverse=True,
    )
    if exclude:
        names = [n for n in names if n != exclude]
    if before:
        names = [n for n in names if n < before]
    if not names:
        return {}
    latest = names[0]
    blob = _download(f"bk/{latest}/docterData.csv")
    if blob:
        return {f"_BK/{latest}/docterData.csv": blob}
    return {}


def upload_bk(outputs: Dict[str, bytes]) -> Optional[str]:
    bk_keys = [k for k in outputs.keys() if k.startswith("_BK/") and k.endswith("docterData.csv")]
    if not bk_keys:
        return None
    src = bk_keys[0]
    rel = src[len("_BK/"):]
    path = f"bk/{rel}"
    if _upload(path, outputs[src], "text/csv"):
        return path
    return None


# ---- masterData CSV 管理 --------------------------------------------------


def list_master_csv() -> Dict[str, dict]:
    items = _list_objects("master-csv")
    by_name = {}
    for it in items:
        name = it.get("name")
        if not name:
            continue
        meta = it.get("metadata") or {}
        by_name[name] = {
            "exists": True,
            "size": meta.get("size"),
            "updated_at": it.get("updated_at") or it.get("created_at"),
        }
    return {name: by_name.get(name, {"exists": False, "size": None, "updated_at": None}) for name in MASTER_CSV_FILES}


def fetch_master_csv() -> Dict[str, bytes]:
    out: Dict[str, bytes] = {}
    for name in MASTER_CSV_FILES:
        blob = _download(f"master-csv/{name}")
        if blob:
            out[f"masterData/{name}"] = blob
    return out


def upload_master_csv(name: str, data: bytes) -> bool:
    if name not in MASTER_CSV_FILES:
        raise ValueError(f"未知の master CSV: {name}")
    return _upload(f"master-csv/{name}", data, "text/csv")


# ---- event 系 createData CSV (医師別用) -----------------------------------


def list_event_csv() -> Dict[str, dict]:
    items = _list_objects("event-csv")
    by_name = {}
    for it in items:
        name = it.get("name")
        if not name:
            continue
        meta = it.get("metadata") or {}
        by_name[name] = {
            "exists": True,
            "size": meta.get("size"),
            "updated_at": it.get("updated_at") or it.get("created_at"),
        }
    return {name: by_name.get(name, {"exists": False, "size": None, "updated_at": None}) for name in EVENT_CSV_FILES}


def fetch_event_csv() -> Dict[str, bytes]:
    out: Dict[str, bytes] = {}
    for name in EVENT_CSV_FILES:
        blob = _download(f"event-csv/{name}")
        if blob:
            out[f"createData/{name}"] = blob
    return out


def upload_event_csv(name: str, data: bytes) -> bool:
    if name not in EVENT_CSV_FILES:
        raise ValueError(f"未知の event CSV: {name}")
    return _upload(f"event-csv/{name}", data, "text/csv")


# ---- マルチチャネルレポート Vault マップ設定 (テストアップ先 doc_info ID) --------------------

VAULT_MAP_PATH = "config/vault-map.json"

# 【嶐丸環境】/ 【本番環境】の Vault ドメイン (doc_info ID の前の固定 URL)
TEST_VAULT_BASE = "https://vvagency-arashimaru.veevavault.com/ui/#doc_info/"
RELEASE_VAULT_BASE = "https://cslbehring-promomats-us-ft.veevavault.com/ui/#doc_info/"

DEFAULT_VAULT_MAP = [
    {"keyword": "メール送付実績", "test": "8201", "release": "494546"},
    {"keyword": "コンテンツ使用実績", "test": "8102", "release": "494544"},
    {"keyword": "Call実績", "test": "8101", "release": "494542"},
    {"keyword": "医師詳細", "test": "6701", "release": "461209"},
]


def get_vault_map() -> List[dict]:
    blob = _download(VAULT_MAP_PATH)
    if blob:
        try:
            data = json.loads(blob.decode("utf-8"))
            if isinstance(data, list):
                return data
        except Exception:
            pass
    return [dict(item) for item in DEFAULT_VAULT_MAP]


def set_vault_map(items: List[dict]) -> bool:
    body = json.dumps(items, ensure_ascii=False).encode("utf-8")
    return _upload(VAULT_MAP_PATH, body, "application/json")
