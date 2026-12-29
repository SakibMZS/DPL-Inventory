from __future__ import annotations

from datetime import datetime, timezone
import hmac
import os
import requests
import streamlit as st

RM_SUBS = {"MB", "SFG", "FG", "Resin / Virgin RM", "Chips / Crush / Scrap", "Filler"}
PM_SUBS = {"Carton", "Poly", "Sticker", "Label / IML", "Hardware / Component", "Other PM", "Barcode", "Bag", "MRP"}


def get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    return os.environ.get(key, default).strip()


def _auth_headers(key: str, extra: dict[str, str] | None = None) -> dict[str, str]:
    """Supabase sb_secret_ keys must be sent ONLY on apikey (not Authorization: Bearer)."""
    h = {"apikey": key}
    if key.startswith("eyJ"):
        h["Authorization"] = f"Bearer {key}"
    if extra:
        h.update(extra)
    return h


def verify_edit_password(candidate: str) -> bool:
    expected = get_secret("EDIT_PASSWORD", "")
    return bool(expected and candidate) and hmac.compare_digest(candidate.encode(), expected.encode())


def fetch_master_lookup() -> dict[str, tuple[str, str, str]]:
    """Paginates through the entire inv_item_master table (bypasses PostgREST 1,000-row cap)."""
    url = get_secret("SUPABASE_URL").rstrip("/")
    key = get_secret("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        raise RuntimeError("Missing SUPABASE_URL or SUPABASE_SERVICE_ROLE_KEY in secrets.")

    endpoint = f"{url}/rest/v1/inv_item_master"
    page_size = 1000
    offset = 0
    out: dict[str, tuple[str, str, str]] = {}
    expected_total: int | None = None

    while True:
        headers = _auth_headers(key, {
            "Range-Unit": "items",
            "Range": f"{offset}-{offset + page_size - 1}",
            "Prefer": "count=exact",
        })
        r = requests.get(
            endpoint,
            params={"select": "item_code,item_name,category,sub_category", "order": "item_code.asc"},
            headers=headers,
            timeout=25,
        )
        r.raise_for_status()
        cr = r.headers.get("Content-Range", "")
        if "/" in cr:
            tot_part = cr.rsplit("/", 1)[-1].strip()
            if tot_part.isdigit():
                expected_total = int(tot_part)

        batch = r.json()
        if not batch:
            break
        for row in batch:
            code = str(row.get("item_code", "")).strip()
            if code:
                out[code] = (
                    str(row.get("item_name", "")).strip(),
                    str(row.get("category", "")).strip(),
                    str(row.get("sub_category", "")).strip(),
                )
        if len(batch) < page_size:
            break
        offset += page_size

    if expected_total is not None and len(out) < expected_total:
        raise RuntimeError(f"Incomplete Supabase fetch: got {len(out)} of {expected_total} rows.")
    return out


def validate_master_rows(rows: list[dict[str, str]]) -> list[str]:
    errs: list[str] = []
    for r in rows:
        code = str(r.get("item_code", "")).strip()
        name = str(r.get("item_name", "")).strip()
        cat = str(r.get("category", "")).strip()
        sub = str(r.get("sub_category", "")).strip()
        if not code or not name:
            errs.append(f"Blank code/name skipped ({code or 'empty'}).")
        elif cat == "RM" and sub not in RM_SUBS:
            errs.append(f"{code}: category RM cannot use PM sub-category '{sub}'.")
        elif cat == "PM" and sub not in PM_SUBS:
            errs.append(f"{code}: category PM cannot use RM sub-category '{sub}'.")
    return errs


def upsert_approved_items(rows: list[dict[str, str]]) -> int:
    url = get_secret("SUPABASE_URL").rstrip("/")
    key = get_secret("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        raise RuntimeError("Missing SUPABASE_URL or SUPABASE_SERVICE_ROLE_KEY.")

    errs = validate_master_rows(rows)
    if errs:
        raise ValueError(" | ".join(errs[:5]))

    now_iso = datetime.now(timezone.utc).isoformat()
    payload = [
        {
            "item_code": str(r["item_code"]).strip(),
            "item_name": str(r["item_name"]).strip(),
            "category": str(r["category"]).strip(),
            "sub_category": str(r["sub_category"]).strip(),
            "updated_at": now_iso,
        }
        for r in rows
        if str(r.get("item_code", "")).strip() and str(r.get("item_name", "")).strip()
    ]
    if not payload:
        return 0

    headers = _auth_headers(key, {
        "Content-Type": "application/json",
        "Prefer": "resolution=merge-duplicates,return=representation",
    })
    r = requests.post(
        f"{url}/rest/v1/inv_item_master",
        params={"on_conflict": "item_code"},
        headers=headers,
        json=payload,
        timeout=30,
    )
    r.raise_for_status()
    returned = r.json() if r.text.strip() else payload
    return len(returned)
def insert_new_items(rows: list[dict[str, str]]) -> int:
    """Insert-only write for unseen items (never overwrites existing item_code rows)."""
    url = get_secret("SUPABASE_URL").rstrip("/")
    key = get_secret("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        raise RuntimeError("Missing SUPABASE_URL or SUPABASE_SERVICE_ROLE_KEY.")

    errs = validate_master_rows(rows)
    if errs:
        raise ValueError(" | ".join(errs[:5]))

    now_iso = datetime.now(timezone.utc).isoformat()
    payload = [
        {
            "item_code": str(r["item_code"]).strip(),
            "item_name": str(r["item_name"]).strip(),
            "category": str(r["category"]).strip(),
            "sub_category": str(r["sub_category"]).strip(),
            "updated_at": now_iso,
        }
        for r in rows
        if str(r.get("item_code", "")).strip() and str(r.get("item_name", "")).strip()
    ]
    if not payload:
        return 0

    headers = _auth_headers(key, {
        "Content-Type": "application/json",
        "Prefer": "resolution=ignore-duplicates,return=representation",
    })
    r = requests.post(
        f"{url}/rest/v1/inv_item_master",
        params={"on_conflict": "item_code"},
        headers=headers,
        json=payload,
        timeout=30,
    )
    r.raise_for_status()
    returned = r.json() if r.text.strip() else []
    return len(returned)
