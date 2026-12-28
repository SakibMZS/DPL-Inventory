from __future__ import annotations

import io
import re
from dataclasses import dataclass
import numpy as np
import pandas as pd


@dataclass
class ParseResult:
    source_type: str  # "batch_tsv" | "onhand_xls" | "receiving_xlsx"
    slot: str
    detected_org: str  # "P31" | "PB0" | "UNK"
    banner: str
    df: pd.DataFrame
    warnings: list[str]


def raw_code(val: object) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    s = str(val).replace("'", "").replace("\xa0", "").strip()
    return s[:-2] if s.endswith(".0") else s


def norm_code(val: object) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    s = str(val).replace("'", "").replace("\xa0", "").strip()
    if s.endswith(".0"):
        s = s[:-2]
    if s.isdigit():
        s = str(int(s))
    return s


def norm_uom(val: object) -> str:
    s = str(val or "").strip().upper()
    if s in {"KG", "KILOGRAM", "KGS"}:
        return "KG"
    if s in {"PCS", "PIECES", "PC", "NOS", "SET"}:
        return "PCS"
    return s or "PCS"


def is_numeric_only_name(name: object) -> bool:
    if name is None or (isinstance(name, float) and np.isnan(name)):
        return True
    s = str(name).strip()
    if not s or s.lower() in {"nan", "none", "null", "-"}:
        return True
    return bool(re.fullmatch(r"[\d\s.,/-]+", s))


def _slot_org(slot: str) -> str:
    u = slot.upper()
    if "P31" in u:
        return "P31"
    if "PB0" in u:
        return "PB0"
    return "UNK"


def parse_batch_tsv(payload: bytes, slot: str) -> ParseResult:
    warnings: list[str] = []
    df = pd.read_csv(io.BytesIO(payload), sep="\t", dtype=str, low_memory=False)
    df.columns = [str(c).strip() for c in df.columns]

    subs = df["Subinventory"].dropna().astype(str).head(50).tolist() if "Subinventory" in df.columns else []
    detected = "P31" if any(s.startswith("P31") for s in subs) else ("PB0" if any(s.startswith("PB0") for s in subs) else _slot_org(slot))
    if _slot_org(slot) != "UNK" and detected != _slot_org(slot):
        warnings.append(f"Batch uploaded in '{slot}' actually contains '{detected}' data — auto-routed to {detected}.")

    dt = pd.to_datetime(df.get("Transaction Date", ""), format="%d-%b-%Y %H:%M:%S", errors="coerce")
    if dt.isna().all() and "Transaction Date" in df.columns:
        dt = pd.to_datetime(df["Transaction Date"], errors="coerce")

    out = pd.DataFrame({
        "org": detected,
        "item_code": df["Item"].apply(norm_code) if "Item" in df.columns else "",
        "tx_type": df["Transaction Type"].astype(str).str.strip() if "Transaction Type" in df.columns else "",
        "tx_qty": pd.to_numeric(df.get("Transaction Quantity", 0.0), errors="coerce").fillna(0.0),
        "unit": df["Primary UOM"].apply(norm_uom) if "Primary UOM" in df.columns else (df["Transaction UOM"].apply(norm_uom) if "Transaction UOM" in df.columns else "KG"),
        "tx_date": dt.dt.normalize(),
        "subinventory": df["Subinventory"].astype(str).str.strip() if "Subinventory" in df.columns else "",
        "has_description": False,
    })
    out["is_use"] = out["tx_type"].isin(["WIP Issue", "WIP Return"])
    out = out[out["item_code"] != ""].reset_index(drop=True)
    return ParseResult("batch_tsv", slot, detected, "", out, warnings)


def parse_onhand_html_xls(payload: bytes, slot: str) -> ParseResult:
    warnings: list[str] = []
    tables = pd.read_html(io.BytesIO(payload))
    if not tables:
        return ParseResult("onhand_xls", slot, _slot_org(slot), "", pd.DataFrame(), [f"On-Hand ({slot}): no HTML tables found."])

    raw = tables[0].copy()
    if raw.shape[0] < 3:
        return ParseResult("onhand_xls", slot, _slot_org(slot), "", pd.DataFrame(), [f"On-Hand ({slot}): table too short."])

    banner = str(raw.iloc[0, 0]).strip() if pd.notna(raw.iloc[0, 0]) else ""
    headers = [str(v).strip() if pd.notna(v) else f"col_{i}" for i, v in enumerate(raw.iloc[1])]
    df = raw.iloc[2:].copy()
    df.columns = headers
    df = df.dropna(how="all").reset_index(drop=True)

    org_col = next((c for c in df.columns if c.lower() == "org"), None)
    code_col = next((c for c in df.columns if c.lower() == "code"), None)
    name_col = next((c for c in df.columns if "item name" in c.lower()), None)
    cat_col = next((c for c in df.columns if c.lower() == "category"), None)
    uom_col = next((c for c in df.columns if "pri.uom" in c.lower() or c.lower() == "uom"), None)
    oh_col = next((c for c in df.columns if "on hand" in c.lower()), None)
    tr_col = next((c for c in df.columns if "in-transit" in c.lower() or "in transit" in c.lower()), None)
    rt_col = next((c for c in df.columns if "pending qty" in c.lower()), None)
    bv_col = next((c for c in df.columns if "book value" in c.lower()), None)

    orgs = df[org_col].dropna().astype(str).tolist() if org_col else []
    detected = "P31" if any("P31" in o for o in orgs) else ("PB0" if any("PB0" in o for o in orgs) else _slot_org(slot))
    if _slot_org(slot) != "UNK" and detected != _slot_org(slot):
        warnings.append(f"On-Hand uploaded in '{slot}' actually contains '{detected}' data — auto-routed to {detected}.")

    if not code_col or not oh_col:
        warnings.append(f"On-Hand ({slot}): missing Code/On Hand Qty; found {list(df.columns)[:8]}")

    in_transit = pd.to_numeric(df[tr_col], errors="coerce").fillna(0.0) if tr_col else 0.0
    rt_pend = pd.to_numeric(df[rt_col], errors="coerce").fillna(0.0) if rt_col else 0.0

    out = pd.DataFrame({
        "org": detected,
        "item_code": df[code_col].apply(norm_code) if code_col else "",
        "raw_code": df[code_col].apply(raw_code) if code_col else "",
        "item_name": df[name_col].astype(str).str.strip() if name_col else "",
        "erp_category": df[cat_col].fillna("").astype(str).str.strip() if cat_col else "",
        "pri_uom_raw": df[uom_col].fillna("").astype(str).str.strip() if uom_col else "",
        "unit": df[uom_col].apply(norm_uom) if uom_col else "PCS",
        "on_hand_qty": pd.to_numeric(df[oh_col], errors="coerce").fillna(0.0) if oh_col else 0.0,
        "in_transit_qty": in_transit + rt_pend,
        "book_value": pd.to_numeric(df[bv_col], errors="coerce").fillna(0.0) if bv_col else 0.0,
    })
    out = out[out["item_code"] != ""].copy()
    out["has_description"] = ~out["item_name"].apply(is_numeric_only_name)
    return ParseResult("onhand_xls", slot, detected, banner, out.reset_index(drop=True), warnings)


def parse_receiving_xlsx(payload: bytes, slot: str) -> ParseResult:
    warnings: list[str] = []
    xl = pd.ExcelFile(io.BytesIO(payload), engine="openpyxl")
    sheet = next((s for s in ("Received Nov26 Row", "Sheet1") if s in xl.sheet_names), xl.sheet_names[0])
    df = pd.read_excel(xl, sheet_name=sheet)
    df.columns = [str(c).strip() for c in df.columns]

    to_org_col = next((c for c in df.columns if c.lower() == "to organization code"), None)
    to_orgs = df[to_org_col].dropna().astype(str).tolist() if to_org_col else []
    detected = "P31" if any("P31" in o for o in to_orgs) else ("PB0" if any("PB0" in o for o in to_orgs) else _slot_org(slot))
    if _slot_org(slot) != "UNK" and detected != _slot_org(slot):
        warnings.append(f"Receiving uploaded in '{slot}' actually contains '{detected}' data — auto-routed to {detected}.")

    code_col = next((c for c in df.columns if c.lower() in {"item code", "item"}), None)
    desc_col = next((c for c in df.columns if "description" in c.lower() or "item name" in c.lower()), None)
    uom_col = next((c for c in df.columns if c.lower() == "uom"), None)
    date_col = next((c for c in df.columns if c.lower() in {"creation date", "need-by", "need by"}), None)
    req_col = next((c for c in df.columns if c.lower() in {"required qty", "quantity"}), None)
    dlv_col = next((c for c in df.columns if c.lower() in {"issue qty", "qty delivered"}), None)
    pend_col = next((c for c in df.columns if c.lower() in {"pending qty", "pending"}), None)
    ord_col = next((c for c in df.columns if c.lower() in {"ir demand no", "order number"}), None)
    rem_col = next((c for c in df.columns if c.lower() == "remarks"), None)
    stat_col = next((c for c in df.columns if c.lower() == "status"), None)
    ctg_col = next((c for c in df.columns if c.lower() == "ctg"), None)

    if not code_col:
        warnings.append(f"Receiving ({slot}/{sheet}): no Item Code column found.")

    if date_col:
        dt = pd.to_datetime(df[date_col], format="%d-%b-%y %I:%M:%S %p", errors="coerce")
        if dt.isna().all():
            dt = pd.to_datetime(df[date_col], errors="coerce")
        need_by = dt.dt.normalize()
    else:
        need_by = pd.Series(pd.NaT, index=df.index)

    req = pd.to_numeric(df[req_col], errors="coerce").fillna(0.0) if req_col else pd.Series(0.0, index=df.index)
    dlv = pd.to_numeric(df[dlv_col], errors="coerce").fillna(0.0) if dlv_col else pd.Series(0.0, index=df.index)
    if pend_col:
        p_raw = pd.to_numeric(df[pend_col], errors="coerce")
        pend = p_raw.where(p_raw.notna(), (req - dlv).clip(lower=0.0)).clip(lower=0.0)
    else:
        pend = (req - dlv).clip(lower=0.0)

    cause = pd.Series("", index=df.index, dtype=str)
    if rem_col and stat_col:
        cause = df[rem_col].fillna(df[stat_col]).fillna("").astype(str).str.strip()
    elif rem_col:
        cause = df[rem_col].fillna("").astype(str).str.strip()
    elif stat_col:
        cause = df[stat_col].fillna("").astype(str).str.strip()

    out = pd.DataFrame({
        "org": detected,
        "item_code": df[code_col].apply(norm_code) if code_col else "",
        "raw_code": df[code_col].apply(raw_code) if code_col else "",
        "item_name": df[desc_col].fillna("").astype(str).str.strip() if desc_col else "",
        "unit": df[uom_col].apply(norm_uom) if uom_col else "PCS",
        "need_by": need_by,
        "required": req,
        "delivered": dlv,
        "pending": pend,
        "order_no": df[ord_col].fillna("-").astype(str).str.replace(r"\.0$", "", regex=True) if ord_col else "-",
        "cause": cause,
        "ctg_raw": df[ctg_col].fillna("").astype(str).str.strip() if ctg_col else "",
    })
    out = out[out["item_code"] != ""].copy()
    out["has_description"] = ~out["item_name"].apply(is_numeric_only_name)
    return ParseResult("receiving_xlsx", slot, detected, "", out.reset_index(drop=True), warnings)


def extract_master_candidates(results: list[ParseResult]) -> pd.DataFrame:
    """Strictly excludes batch_tsv; only Receiving & On-Hand with non-numeric names qualify."""
    frames: list[pd.DataFrame] = []
    for res in results:
        if res.source_type == "batch_tsv" or res.df.empty:
            continue
        sub = res.df[res.df["has_description"]].copy()
        if sub.empty:
            continue
        frames.append(pd.DataFrame({
            "item_code": sub["item_code"],
            "raw_code": sub["raw_code"] if "raw_code" in sub.columns else sub["item_code"],
            "item_name": sub["item_name"],
            "unit": sub["unit"],
            "erp_category": sub["erp_category"] if "erp_category" in sub.columns else "",
            "source_type": res.source_type,
            "org": res.detected_org,
        }))
    if not frames:
        return pd.DataFrame(columns=["item_code", "item_name", "unit", "erp_category", "source_type", "org"])
    out = pd.concat(frames, ignore_index=True)
    out["_len"] = out["raw_code"].str.len()
    out = out.sort_values(["item_code", "_len"], ascending=[True, False]).drop_duplicates(subset=["item_code"], keep="first").drop(columns=["_len"])
    return out.sort_values(["item_code"]).reset_index(drop=True)
