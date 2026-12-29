from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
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
    native_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    native_headers: list[str] = field(default_factory=list)
    footer_rows: list[list[str]] = field(default_factory=list)
    excluded_test_lines: int = 0
    excluded_test_qty: float = 0.0


def raw_code(val: object) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    s = str(val).replace("'", "").replace("\xa0", "").strip()
    return s[:-2] if s.endswith(".0") else s


def norm_code(val: object) -> str:
    s = raw_code(val)
    if not s:
        return ""
    return str(int(s)) if s.isdigit() else s


def norm_uom(val: object) -> str:
    s = str(val or "").strip().upper()
    if s in {"KG", "KILOGRAM", "KGS"}:
        return "KG"
    if s in {"PCS", "PIECES", "PC", "NOS"}:
        return "PCS"
    if s in {"SET", "SETS"}:
        return "SET"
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
    if "P31" in u: return "P31"
    if "PB0" in u: return "PB0"
    return "UNK"


def parse_batch_tsv(payload: bytes, slot: str) -> ParseResult:
    warnings: list[str] = []
    first_line = payload.splitlines()[0].decode("utf-8", errors="replace").rstrip("\r\n") if payload else ""
    raw_hdrs = [h.strip() for h in first_line.split("\t")]
    if raw_hdrs and raw_hdrs[-1] == "":
        raw_hdrs = raw_hdrs[:-1]
    raw_df = pd.read_csv(io.BytesIO(payload), sep="\t", dtype=str, low_memory=False)
    native = raw_df.loc[:, ~raw_df.columns.astype(str).str.startswith("Unnamed:")].copy()
    native.columns = [str(c).strip() for c in native.columns]

    subs = native["Subinventory"].dropna().astype(str).head(50).tolist() if "Subinventory" in native.columns else []
    detected = "P31" if any(s.startswith("P31") for s in subs) else ("PB0" if any(s.startswith("PB0") for s in subs) else _slot_org(slot))
    if _slot_org(slot) != "UNK" and detected != _slot_org(slot):
        warnings.append(f"Batch uploaded in '{slot}' actually contains '{detected}' data — auto-routed to {detected}.")

    dt = pd.to_datetime(native.get("Transaction Date", ""), format="%d-%b-%Y %H:%M:%S", errors="coerce")
    if dt.isna().all() and "Transaction Date" in native.columns:
        dt = pd.to_datetime(native["Transaction Date"], errors="coerce")

    out = pd.DataFrame({
        "org": detected,
        "item_code": native["Item"].apply(norm_code) if "Item" in native.columns else "",
        "raw_code": native["Item"].apply(raw_code) if "Item" in native.columns else "",
        "tx_type": native["Transaction Type"].astype(str).str.strip() if "Transaction Type" in native.columns else "",
        "tx_qty": pd.to_numeric(native.get("Transaction Quantity", 0.0), errors="coerce").fillna(0.0),
        "unit": native["Primary UOM"].apply(norm_uom) if "Primary UOM" in native.columns else (native["Transaction UOM"].apply(norm_uom) if "Transaction UOM" in native.columns else "KG"),
        "tx_date": dt.dt.normalize(),
        "subinventory": native["Subinventory"].astype(str).str.strip() if "Subinventory" in native.columns else "",
        "has_description": False,
    })
    out["is_use"] = out["tx_type"].isin(["WIP Issue", "WIP Return"])
    out = out[out["item_code"] != ""].reset_index(drop=True)
    return ParseResult("batch_tsv", slot, detected, "", out, warnings, native_df=native, native_headers=raw_hdrs[:len(native.columns)])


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
    native = raw.iloc[2:].copy()
    native.columns = headers
    native = native.dropna(how="all").reset_index(drop=True)

    org_col = next((c for c in native.columns if c.lower() == "org"), None)
    code_col = next((c for c in native.columns if c.lower() == "code"), None)
    name_col = next((c for c in native.columns if "item name" in c.lower()), None)
    cat_col = next((c for c in native.columns if c.lower() == "category"), None)
    uom_col = next((c for c in native.columns if "pri.uom" in c.lower() or c.lower() == "uom"), None)
    oh_col = next((c for c in native.columns if "on hand" in c.lower()), None)
    tr_col = next((c for c in native.columns if "in-transit" in c.lower() or "in transit" in c.lower()), None)
    rt_col = next((c for c in native.columns if "pending qty" in c.lower()), None)
    bv_col = next((c for c in native.columns if "book value" in c.lower()), None)

    orgs = native[org_col].dropna().astype(str).tolist() if org_col else []
    detected = "P31" if any("P31" in o for o in orgs) else ("PB0" if any("PB0" in o for o in orgs) else _slot_org(slot))
    if _slot_org(slot) != "UNK" and detected != _slot_org(slot):
        warnings.append(f"On-Hand uploaded in '{slot}' actually contains '{detected}' data — auto-routed to {detected}.")
    if not code_col or not oh_col:
        warnings.append(f"On-Hand ({slot}): missing Code/On Hand Qty; found {list(native.columns)[:8]}")

    in_transit = pd.to_numeric(native[tr_col], errors="coerce").fillna(0.0) if tr_col else 0.0
    rt_pend = pd.to_numeric(native[rt_col], errors="coerce").fillna(0.0) if rt_col else 0.0

    out = pd.DataFrame({
        "org": detected,
        "item_code": native[code_col].apply(norm_code) if code_col else "",
        "raw_code": native[code_col].apply(raw_code) if code_col else "",
        "item_name": native[name_col].fillna("").astype(str).str.strip() if name_col else "",
        "erp_category": native[cat_col].fillna("").astype(str).str.strip() if cat_col else "",
        "pri_uom_raw": native[uom_col].fillna("").astype(str).str.strip() if uom_col else "",
        "unit": native[uom_col].apply(norm_uom) if uom_col else "PCS",
        "on_hand_qty": pd.to_numeric(native[oh_col], errors="coerce").fillna(0.0) if oh_col else 0.0,
        "in_transit_qty": in_transit + rt_pend,
        "book_value": pd.to_numeric(native[bv_col], errors="coerce").fillna(0.0) if bv_col else 0.0,
    })
    out = out[out["item_code"] != ""].copy()
    out["has_description"] = ~out["item_name"].apply(is_numeric_only_name)
    footers: list[list[str]] = []
    for extra_tbl in tables[1:]:
        for _, frow in extra_tbl.iterrows():
            vals = ["" if pd.isna(v) else str(v).strip() for v in frow.tolist()]
            if any(vals):
                footers.append(vals)
    return ParseResult("onhand_xls", slot, detected, banner, out.reset_index(drop=True), warnings, native_df=native, footer_rows=footers)


def parse_receiving_xlsx(payload: bytes, slot: str) -> ParseResult:
    warnings: list[str] = []
    xl = pd.ExcelFile(io.BytesIO(payload), engine="openpyxl")
    sheet = next((s for s in ("Received Nov26 Row", "Sheet1") if s in xl.sheet_names), xl.sheet_names[0])
    native = pd.read_excel(xl, sheet_name=sheet)
    native.columns = [str(c).strip() for c in native.columns]

    to_org_col = next((c for c in native.columns if c.lower() == "to organization code"), None)
    to_orgs = native[to_org_col].dropna().astype(str).tolist() if to_org_col else []
    detected = "P31" if any("P31" in o for o in to_orgs) else ("PB0" if any("PB0" in o for o in to_orgs) else _slot_org(slot))
    if _slot_org(slot) != "UNK" and detected != _slot_org(slot):
        warnings.append(f"Receiving uploaded in '{slot}' actually contains '{detected}' data — auto-routed to {detected}.")

    code_col = next((c for c in native.columns if c.lower() in {"item code", "item"}), None)
    desc_col = next((c for c in native.columns if "description" in c.lower() or "item name" in c.lower()), None)
    uom_col = next((c for c in native.columns if c.lower() == "uom"), None)
    date_col = next((c for c in native.columns if c.lower() in {"creation date", "need-by", "need by"}), None)
    req_col = next((c for c in native.columns if c.lower() in {"required qty", "quantity"}), None)
    dlv_col = next((c for c in native.columns if c.lower() in {"issue qty", "qty delivered"}), None)
    pend_col = next((c for c in native.columns if c.lower() in {"pending qty", "pending"}), None)
    ord_col = next((c for c in native.columns if c.lower() in {"ir demand no", "order number"}), None)
    rem_col = next((c for c in native.columns if c.lower() == "remarks"), None)
    stat_col = next((c for c in native.columns if c.lower() == "status"), None)

    if not code_col:
        warnings.append(f"Receiving ({slot}/{sheet}): no Item Code column found.")

    if date_col:
        dt = pd.to_datetime(native[date_col], format="%d-%b-%y %I:%M:%S %p", errors="coerce")
        if dt.isna().all():
            dt = pd.to_datetime(native[date_col], errors="coerce")
        need_by = dt.dt.normalize()
    else:
        need_by = pd.Series(pd.NaT, index=native.index)

    req = pd.to_numeric(native[req_col], errors="coerce").fillna(0.0) if req_col else pd.Series(0.0, index=native.index)
    dlv = pd.to_numeric(native[dlv_col], errors="coerce").fillna(0.0) if dlv_col else pd.Series(0.0, index=native.index)
    if pend_col:
        p_raw = pd.to_numeric(native[pend_col], errors="coerce")
        pend = p_raw.where(p_raw.notna(), (req - dlv).clip(lower=0.0)).clip(lower=0.0)
    else:
        pend = (req - dlv).clip(lower=0.0)

    cause = pd.Series("", index=native.index, dtype=str)
    if rem_col and stat_col: cause = native[rem_col].fillna(native[stat_col]).fillna("").astype(str).str.strip()
    elif rem_col: cause = native[rem_col].fillna("").astype(str).str.strip()
    elif stat_col: cause = native[stat_col].fillna("").astype(str).str.strip()

    out = pd.DataFrame({
        "org": detected,
        "item_code": native[code_col].apply(norm_code) if code_col else "",
        "raw_code": native[code_col].apply(raw_code) if code_col else "",
        "item_name": native[desc_col].fillna("").astype(str).str.strip() if desc_col else "",
        "unit": native[uom_col].apply(norm_uom) if uom_col else "PCS",
        "need_by": need_by,
        "required": req,
        "delivered": dlv,
        "pending": pend,
        "order_no": native[ord_col].fillna("-").astype(str).str.replace(r"\.0$", "", regex=True) if ord_col else "-",
        "cause": cause,
    })
    out = out[out["item_code"] != ""].copy()
    out["has_description"] = ~out["item_name"].apply(is_numeric_only_name)
    excl_n, excl_q = 0, 0.0
    if rem_col:
        rem_s = native.loc[out.index, rem_col].fillna("").astype(str)
        is_test = rem_s.str.contains(r"\btest\b", case=False, regex=True)
        if is_test.any():
            excl_n = int(is_test.sum())
            excl_q = float(out.loc[is_test, "required"].sum())
            out = out[~is_test].copy()
    return ParseResult("receiving_xlsx", slot, detected, "", out.reset_index(drop=True), warnings, native_df=native, excluded_test_lines=excl_n, excluded_test_qty=excl_q)


def extract_master_candidates(results: list[ParseResult]) -> pd.DataFrame:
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
        return pd.DataFrame(columns=["item_code", "raw_code", "item_name", "unit", "erp_category", "source_type", "org"])
    out = pd.concat(frames, ignore_index=True)
    out["_len"] = out["raw_code"].str.len()
    out = out.sort_values(["item_code", "_len"], ascending=[True, False]).drop_duplicates(subset=["item_code"], keep="first").drop(columns=["_len"])
    return out.sort_values(["item_code"]).reset_index(drop=True)
