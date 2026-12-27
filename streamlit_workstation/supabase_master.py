from __future__ import annotations
from datetime import datetime, timezone
import hmac, os, requests, streamlit as st

def get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    return os.environ.get(key, default)

def verify_edit_password(candidate: str) -> bool:
    expected = get_secret("EDIT_PASSWORD", "")
    return bool(expected and candidate) and hmac.compare_digest(candidate.encode(), expected.encode())

def fetch_master_lookup() -> dict[str, tuple[str, str, str]]:
    url, key = get_secret("SUPABASE_URL").rstrip("/"), get_secret("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        return {}
    r = requests.get(f"{url}/rest/v1/inv_item_master", params={"select": "item_code,item_name,category,sub_category"},
                     headers={"apikey": key, "Authorization": f"Bearer {key}"}, timeout=20)
    r.raise_for_status()
    return {str(row.get("item_code", "")).strip(): (str(row.get("item_name", "")).strip(),
            str(row.get("category", "")).strip(), str(row.get("sub_category", "")).strip())
            for row in r.json() if str(row.get("item_code", "")).strip()}

def upsert_approved_items(rows: list[dict[str, str]]) -> int:
    url, key = get_secret("SUPABASE_URL").rstrip("/"), get_secret("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        raise RuntimeError("Missing SUPABASE_URL or SUPABASE_SERVICE_ROLE_KEY.")
    now_iso = datetime.now(timezone.utc).isoformat()
    payload = [{"item_code": r["item_code"].strip(), "item_name": r["item_name"].strip(),
                "category": r["category"].strip(), "sub_category": r["sub_category"].strip(), "updated_at": now_iso}
               for r in rows if r.get("item_code", "").strip() and r.get("item_name", "").strip()]
    if not payload:
        return 0
    r = requests.post(f"{url}/rest/v1/inv_item_master", params={"on_conflict": "item_code"},
                      headers={"apikey": key, "Authorization": f"Bearer {key}", "Content-Type": "application/json",
                               "Prefer": "resolution=merge-duplicates,return=minimal"}, json=payload, timeout=30)
    r.raise_for_status()
    return len(payload)
