from __future__ import annotations

import io
import math
import re
import pandas as pd
from parsers import ParseResult, norm_code

RM_SUBCATEGORIES = [
    "MB", "SFG", "FG", "Resin / Virgin RM", "Chips / Crush / Scrap", "Filler",
]
PM_SUBCATEGORIES = [
    "Carton", "Poly", "Sticker", "Label / IML", "Hardware / Component",
    "Other PM", "Barcode", "Bag", "MRP",
]

# Exact CT_Settings tables from updated2.xlsx
PM_WORDS = (
    "CTN", "CARTON", "PDQ", "INNER PACKET", "LABEL", "STICKER", "STK", "STICK",
    "MRP", "IML", "FOIL", "HSF", "TAG", "HEADER", "M BAR", "POLY", "BAG",
    "BLISTER", "SUPPORT", "SUPPORTER", "SCREW", "SPRING", "GEARBOX", "SHAFT",
    "MIRROR", "STRAW", "HOOK", "CLOTH", "TUBE", "MANIPOL", "BOTTOM LID", "TOP LID",
)
PM_CATS = (
    "PE Bag", "Acces & Pack.Carton", "Acces & Pack.Label",
    "Acces & Pack.Packaging", "Printing and Packaging", "Sigma.Alu Bubble",
)
GEN_CATS = (
    "Acces & Pack", "Default.Default", "Fixed Assets",
    "Prominent.One Time Inj", "Accessories and Component", "Sulov.", "Goodluck.",
)


def _has_pm_word(name: str) -> bool:
    clean = re.sub(r"[-().,/:+_&]", " ", str(name).upper())
    padded = f" {clean} "
    return any(f" {w} " in padded for w in PM_WORDS)


def classify_item(name: str, uom: str = "", erp_category: str = "") -> tuple[str, str]:
    """Deterministic RM/PM + sub_category classifier for inv_item_master triage."""
    nm = str(name or "").strip()
    u = nm.upper()
    cat = str(erp_category or "").strip()

    # RM resin/polymer/MB/crush/filler rules MUST precede generic POLY -> PM / Poly
    if any(k in u for k in ("RESIN", "POLYCARBONATE", "POLY CARBONATE", "P.C", "ABS", "HDPE", "LDPE", "LLDPE", "GPPS", "HIPS", "PP ", "RANDOM CP", "HOMO", "SAN)")):
        return "RM", "Resin / Virgin RM"
    if any(k in u for k in ("FILLER", "CALCIUM", "TALC")):
        return "RM", "Filler"
    if any(k in u for k in ("CRUSH", "RECYCLED", "REJEC", "REJECTION", "CHIPS", "SCRAP", "GRIND", "COMPOUND")):
        return "RM", "Chips / Crush / Scrap"
    if u.startswith("MB ") or u.startswith("MB-") or "MASTERBATCH" in u or "master" in cat.lower():
        return "RM", "MB"
    if str(uom).upper() == "KG" and not cat.startswith("PE Bag") and not _has_pm_word(nm):
        return "RM", "Resin / Virgin RM"

    if "CARTON" in u or u.startswith("CTN"):
        return "PM", "Carton"
    if "STICKER" in u or " STK " in f" {u} ":
        return "PM", "Sticker"
    if "LABEL" in u or "IML" in u:
        return "PM", "Label / IML"
    if "BARCODE" in u:
        return "PM", "Barcode"
    if "MRP" in u:
        return "PM", "MRP"
    if "BAG" in u or "SACK" in u or cat.startswith("PE Bag"):
        return "PM", "Bag"
    if "POLY" in u or "BOPP" in u or "FILM" in u or "ZIP" in u or "SHEET" in u:
        return "PM", "Poly"
    if any(k in u for k in ("SCREW", "SPRING", "PIN", "CLIP", "SHAFT", "GEARBOX", "MIRROR", "HOOK", "SUPPORT")):
        return "PM", "Hardware / Component"
    return "PM", "Other PM"


def _group_from_onhand(name: str, erp_cat: str, pri_uom_raw: str) -> str:
    """Exact CT_Calc formula for On-Hand rows; excludes FG/SFG molded parts."""
    cat = str(erp_cat or "").strip()
    nm = str(name or "").strip()
    uom = str(pri_uom_raw or "").strip().lower()
    if not cat:
        return ""
    if cat.startswith("PE Bag"):
        return "PM"
    if uom in {"kilogram", "kg"}:
        if "FILLER" in nm.upper():
            return "RM RW"
        u_nm = nm.upper().strip()
        if u_nm.startswith("MB ") or u_nm.startswith("MB-") or "master" in cat.lower():
            return "RM MB"
        return "RM RW"
    if any(cat.startswith(p) for p in PM_CATS):
        return "PM"
    if any(cat.startswith(g) for g in GEN_CATS) and _has_pm_word(nm):
        return "PM"
    return ""


def _group_from_master(cat: str, sub: str, unit: str = "") -> str:
    c = str(cat or "").strip().upper()
    s = str(sub or "").strip().upper()
    u = str(unit or "").strip().upper()
    if c == "PM":
        return "PM"
    if c == "RM":
        if s in {"FG", "SFG"}:
            return ""
        # Plastic-3 RM (resin, MB, filler, crush) is strictly KG; PCS items are PM packaging
        if u and u != "KG":
            return "PM"
        return "RM MB" if s == "MB" else "RM RW"
    return ""


def _group_from_receiving(name: str, uom: str, ctg_raw: str) -> str:
    ctg = str(ctg_raw or "").strip().upper()
    nm = str(name or "").strip()
    if ctg == "PM":
        return "PM"
    if ctg.startswith("RM"):
        if "FILLER" in nm.upper():
            return "RM RW"
        if nm.upper().startswith("MB"):
            return "RM MB"
        return ctg
    cat, sub = classify_item(nm, uom)
    return _group_from_master(cat, sub)


def reconcile_all(
    results: list[ParseResult],
    master_lookup: dict[str, tuple[str, str, str]] | None = None,
    critical_days: int = 7,
    low_days: int = 15,
    target_days: int = 30,
    excess_days: int = 90,
    daily_basis: str = "Full period",
    period_days_override: int | None = None,
) -> dict[str, object]:
    raw_master = master_lookup or {}
    master = {norm_code(k): v for k, v in raw_master.items() if norm_code(k)}

    oh_frames = [r.df for r in results if r.source_type == "onhand_xls" and not r.df.empty]
    rec_frames = [r.df for r in results if r.source_type == "receiving_xlsx" and not r.df.empty]
    bat_frames = [r.df for r in results if r.source_type == "batch_tsv" and not r.df.empty]
    oh_banner = next((r.banner for r in results if r.source_type == "onhand_xls" and r.banner), "")

    # 1. On-Hand
    oh = pd.concat(oh_frames, ignore_index=True) if oh_frames else pd.DataFrame()
    if not oh.empty:
        oh["group"] = [
            _group_from_master(*master[c][1:3], unit=u_norm) if c in master else _group_from_onhand(n, cat, u)
            for c, n, cat, u, u_norm in zip(oh["item_code"], oh["item_name"], oh["erp_category"], oh["pri_uom_raw"], oh["unit"])
        ]
        oh_valid = oh[oh["group"] != ""].copy()
    else:
        oh_valid = pd.DataFrame()

    # 2. Receiving
    rv = pd.concat(rec_frames, ignore_index=True) if rec_frames else pd.DataFrame()
    if not rv.empty:
        rv["group"] = [
            _group_from_master(*master[c][1:3], unit=u) if c in master else _group_from_receiving(n, u, ctg)
            for c, n, u, ctg in zip(rv["item_code"], rv["item_name"], rv["unit"], rv["ctg_raw"])
        ]

    # 3. Batch
    bt = pd.concat(bat_frames, ignore_index=True) if bat_frames else pd.DataFrame()
    use_b = bt[bt["is_use"]].copy() if not bt.empty else pd.DataFrame()

    if not use_b.empty and use_b["tx_date"].notna().any():
        data_start = use_b["tx_date"].min()
        data_end = use_b["tx_date"].max()
        auto_days = max(1, int((data_end - data_start).days) + 1)
    else:
        data_end = pd.Timestamp.today().normalize()
        data_start = data_end
        auto_days = 1
    period_days = max(1, int(period_days_override)) if period_days_override else auto_days

    as_of_date = data_end
    if not rv.empty and rv["need_by"].notna().any():
        as_of_date = max(data_end, rv["need_by"].max())

    # 4. Catalog union (On-Hand valid RM/PM -> Receiving -> Batch items that already exist in Supabase master)
    catalog: dict[str, dict[str, str]] = {}
    if not oh_valid.empty:
        for _, r in oh_valid.iterrows():
            c = r["item_code"]
            if c not in catalog:
                m_name = master[c][0] if c in master and master[c][0] else r["item_name"]
                catalog[c] = {"item_code": c, "item_name": m_name, "group": r["group"], "unit": r["unit"]}
    if not rv.empty:
        for _, r in rv.iterrows():
            c = r["item_code"]
            if c not in catalog and r["group"]:
                m_name = master[c][0] if c in master and master[c][0] else r["item_name"]
                catalog[c] = {"item_code": c, "item_name": m_name, "group": r["group"], "unit": r["unit"]}
    if not use_b.empty:
        for _, r in use_b[["item_code", "unit"]].drop_duplicates().iterrows():
            c = r["item_code"]
            if c not in catalog and c in master:
                grp = _group_from_master(*master[c][1:3], unit=r["unit"])
                if grp:
                    catalog[c] = {"item_code": c, "item_name": master[c][0], "group": grp, "unit": r["unit"]}

    # Aggregations
    p31_s = oh_valid[oh_valid["org"] == "P31"].groupby("item_code")["on_hand_qty"].sum() if not oh_valid.empty else pd.Series(dtype=float)
    pb0_s = oh_valid[oh_valid["org"] == "PB0"].groupby("item_code")["on_hand_qty"].sum() if not oh_valid.empty else pd.Series(dtype=float)
    tr_s = oh_valid.groupby("item_code")["in_transit_qty"].sum() if not oh_valid.empty else pd.Series(dtype=float)
    bv_s = oh_valid.groupby("item_code")["book_value"].sum() if not oh_valid.empty else pd.Series(dtype=float)
    iso_s = rv.groupby("item_code")["pending"].sum() if not rv.empty else pd.Series(dtype=float)

    use_grp = use_b.groupby(["item_code", "unit"])["tx_qty"].sum() if not use_b.empty else pd.Series(dtype=float)
    use_7d = (
        use_b[use_b["tx_date"] >= (data_end - pd.Timedelta(days=6))].groupby(["item_code", "unit"])["tx_qty"].sum()
        if not use_b.empty else pd.Series(dtype=float)
    )

    # 5. Stock Cover
    records = []
    for c, meta in catalog.items():
        p31 = float(p31_s.get(c, 0.0))
        pb0 = float(pb0_s.get(c, 0.0))
        stock = p31 + pb0
        transit = float(tr_s.get(c, 0.0))
        iso = float(iso_s.get(c, 0.0))
        bv = float(bv_s.get(c, 0.0))
        used = max(0.0, -float(use_grp.get((c, meta["unit"]), 0.0)))
        used7 = max(0.0, -float(use_7d.get((c, meta["unit"]), 0.0)))
        daily = (used7 / min(7, period_days)) if daily_basis == "Last 7 days" else (used / period_days)
        cover = (stock / daily) if daily > 0 else None
        cover_inc = ((stock + transit + iso) / daily) if daily > 0 else None
        sug = max(0, math.ceil(target_days * daily - stock - transit - iso)) if (daily > 0 and meta["group"].startswith("RM")) else 0

        if daily > 0:
            if stock <= 0:
                status = "STOCK-OUT"
            elif cover <= critical_days:
                status = "CRITICAL"
            elif cover <= low_days:
                status = "LOW"
            elif cover <= excess_days:
                status = "OK"
            else:
                status = "EXCESS"
        else:
            status = "NO USE" if stock > 0 else ("ON ORDER" if iso > 0 else "NIL")

        records.append({
            "Item code": c,
            "Item name": meta["item_name"],
            "Group": meta["group"],
            "Unit": meta["unit"],
            "Stock P31": round(p31, 2),
            "Stock PB0": round(pb0, 2),
            "Total stock": round(stock, 2),
            "In transit": round(transit, 2),
            "ISO pending": round(iso, 2),
            "Used in period": round(used, 2),
            "Daily use": round(daily, 2),
            "Cover (days)": round(cover, 1) if cover is not None else None,
            "Cover incl. incoming": round(cover_inc, 1) if cover_inc is not None else None,
            "Suggested order": int(sug),
            "Book value (BDT)": round(bv, 2),
            "Status": status,
        })

    rank = {"STOCK-OUT": 1, "CRITICAL": 2, "LOW": 3, "OK": 4, "EXCESS": 5, "NO USE": 6, "ON ORDER": 7, "NIL": 8}
    stock_cover = pd.DataFrame(records)
    if not stock_cover.empty:
        stock_cover["_r"] = stock_cover["Status"].map(rank).fillna(9)
        stock_cover = stock_cover.sort_values(["_r", "Cover (days)", "Item code"], na_position="last").drop(columns=["_r"]).reset_index(drop=True)
    status_by_code = dict(zip(stock_cover["Item code"], stock_cover["Status"])) if not stock_cover.empty else {}

    # 6. Chase List (oldest first)
    chase_cols = ["Need-by", "Age (days)", "Org", "Group", "Item code", "Description", "Required", "Delivered", "Pending", "Order number", "Cause noted", "Item status now"]
    if not rv.empty:
        open_rv = rv[rv["pending"] > 0].copy()
        if not open_rv.empty:
            age = (as_of_date - open_rv["need_by"]).dt.days.fillna(0).astype(int)
            chase_list = pd.DataFrame({
                "Need-by": open_rv["need_by"].dt.strftime("%Y-%m-%d").fillna("-"),
                "Age (days)": age,
                "Org": open_rv["org"],
                "Group": open_rv["group"],
                "Item code": open_rv["item_code"],
                "Description": open_rv["item_name"],
                "Required": open_rv["required"].round(2),
                "Delivered": open_rv["delivered"].round(2),
                "Pending": open_rv["pending"].round(2),
                "Order number": open_rv["order_no"],
                "Cause noted": open_rv["cause"],
                "Item status now": open_rv["item_code"].map(status_by_code).fillna(""),
            }).sort_values(["Age (days)", "Pending"], ascending=[False, False]).reset_index(drop=True)
        else:
            chase_list = pd.DataFrame(columns=chase_cols)
    else:
        chase_list = pd.DataFrame(columns=chase_cols)

    # 7. Idle Stock (NO USE & Book value > 0, highest value first)
    idle_cols = ["Item code", "Item name", "Group", "Unit", "Stock", "Book value (BDT)", "Share of idle value (%)"]
    if not stock_cover.empty:
        idle_src = stock_cover[(stock_cover["Status"] == "NO USE") & (stock_cover["Book value (BDT)"] > 0)].copy()
        if not idle_src.empty:
            idle_src = idle_src.sort_values("Book value (BDT)", ascending=False).reset_index(drop=True)
            tot_idle = float(idle_src["Book value (BDT)"].sum()) or 1.0
            idle_stock = pd.DataFrame({
                "Item code": idle_src["Item code"],
                "Item name": idle_src["Item name"],
                "Group": idle_src["Group"],
                "Unit": idle_src["Unit"],
                "Stock": idle_src["Total stock"],
                "Book value (BDT)": idle_src["Book value (BDT)"],
                "Share of idle value (%)": (idle_src["Book value (BDT)"] / tot_idle * 100.0).round(2),
            })
        else:
            idle_stock = pd.DataFrame(columns=idle_cols)
    else:
        idle_stock = pd.DataFrame(columns=idle_cols)

    # 8. Daily Flow (RM KG across period dates)
    date_idx = pd.date_range(data_start, data_end, freq="D")
    rm_codes = {c for c, m in catalog.items() if m["group"].startswith("RM")}
    req_d = pd.Series(0.0, index=date_idx)
    dlv_d = pd.Series(0.0, index=date_idx)
    pnd_d = pd.Series(0.0, index=date_idx)
    if not rv.empty:
        rv_rm = rv[rv["group"].str.startswith("RM", na=False) & rv["need_by"].notna()]
        if not rv_rm.empty:
            req_d = rv_rm.groupby("need_by")["required"].sum().reindex(date_idx, fill_value=0.0)
            dlv_d = rv_rm.groupby("need_by")["delivered"].sum().reindex(date_idx, fill_value=0.0)
            pnd_d = rv_rm.groupby("need_by")["pending"].sum().reindex(date_idx, fill_value=0.0)

    con_d = pd.Series(0.0, index=date_idx)
    if not use_b.empty:
        bt_rm = use_b[(use_b["unit"] == "KG") & use_b["tx_date"].notna() & use_b["item_code"].isin(rm_codes)]
        if not bt_rm.empty:
            con_d = (-bt_rm.groupby("tx_date")["tx_qty"].sum()).reindex(date_idx, fill_value=0.0)

    daily_flow = pd.DataFrame({
        "Date": date_idx.strftime("%Y-%m-%d"),
        "Required": req_d.values.round(2),
        "Delivered": dlv_d.values.round(2),
        "Pending": pnd_d.values.round(2),
        "Consumed": con_d.values.round(2),
        "Net (delivered - consumed)": (dlv_d.values - con_d.values).round(2),
    })

    # 9. Control Tower KPIs (matches updated2.xlsx 8 KPI cards)
    rm_sc = stock_cover[stock_cover["Group"].str.startswith("RM", na=False)] if not stock_cover.empty else pd.DataFrame()
    pm_sc = stock_cover[stock_cover["Group"] == "PM"] if not stock_cover.empty else pd.DataFrame()

    rm_stock_ton = float(rm_sc["Total stock"].sum()) / 1000.0 if not rm_sc.empty else 0.0
    rm_bv_mn = float(rm_sc["Book value (BDT)"].sum()) / 1e6 if not rm_sc.empty else 0.0
    rm_daily_ton = float(rm_sc["Daily use"].sum()) / 1000.0 if not rm_sc.empty else 0.0
    rm_cons_stock = float(rm_sc[rm_sc["Daily use"] > 0]["Total stock"].sum()) if not rm_sc.empty else 0.0
    rm_overall_cover = (rm_cons_stock / (rm_daily_ton * 1000.0)) if rm_daily_ton > 0 else 0.0

    rv_rm_all = rv[rv["group"].str.startswith("RM", na=False)] if not rv.empty else pd.DataFrame()
    rv_pm_all = rv[rv["group"] == "PM"] if not rv.empty else pd.DataFrame()
    rm_iso_pend_ton = float(rv_rm_all["pending"].sum()) / 1000.0 if not rv_rm_all.empty else 0.0
    rm_iso_req = float(rv_rm_all["required"].sum()) if not rv_rm_all.empty else 0.0
    pm_iso_pend_pcs = float(rv_pm_all["pending"].sum()) if not rv_pm_all.empty else 0.0
    pm_iso_req = float(rv_pm_all["required"].sum()) if not rv_pm_all.empty else 0.0

    exc_sc = stock_cover[stock_cover["Status"] == "EXCESS"] if not stock_cover.empty else pd.DataFrame()
    idle_bv_mn = float(idle_stock["Book value (BDT)"].sum()) / 1e6 if not idle_stock.empty else 0.0
    exc_bv_mn = float(exc_sc["Book value (BDT)"].sum()) / 1e6 if not exc_sc.empty else 0.0

    control_tower = {
        "Period": f"{data_start.strftime('%d %b')} to {data_end.strftime('%d %b %Y')} ({period_days} days)",
        "On-Hand Banner": oh_banner,
        "Total items": int(len(stock_cover)),
        "RM items": int(len(rm_sc)),
        "PM items": int(len(pm_sc)),
        "RM Stock On Hand (TON)": round(rm_stock_ton, 2),
        "RM Book Value (BDT MN)": round(rm_bv_mn, 2),
        "RM Used / Day (TON)": round(rm_daily_ton, 2),
        "RM Overall Cover (days)": round(rm_overall_cover, 1),
        "RM Stock-Out": int((rm_sc["Status"] == "STOCK-OUT").sum()) if not rm_sc.empty else 0,
        "RM Critical": int((rm_sc["Status"] == "CRITICAL").sum()) if not rm_sc.empty else 0,
        "RM Low": int((rm_sc["Status"] == "LOW").sum()) if not rm_sc.empty else 0,
        "PM Stock-Out": int((pm_sc["Status"] == "STOCK-OUT").sum()) if not pm_sc.empty else 0,
        "PM Critical": int((pm_sc["Status"] == "CRITICAL").sum()) if not pm_sc.empty else 0,
        "PM Low": int((pm_sc["Status"] == "LOW").sum()) if not pm_sc.empty else 0,
        "RM ISO Pending (TON)": round(rm_iso_pend_ton, 2),
        "RM ISO Pending (%)": round((rm_iso_pend_ton * 1000.0 / rm_iso_req * 100.0), 1) if rm_iso_req > 0 else 0.0,
        "PM ISO Pending (PCS)": int(round(pm_iso_pend_pcs)),
        "PM ISO Pending (%)": round((pm_iso_pend_pcs / pm_iso_req * 100.0), 1) if pm_iso_req > 0 else 0.0,
        "Idle Stock Value (BDT MN)": round(idle_bv_mn, 2),
        "Idle Items": int(len(idle_stock)),
        "Excess Cover (BDT MN)": round(exc_bv_mn, 2),
        "Excess Items": int(len(exc_sc)),
        "Open Chase Lines": int(len(chase_list)),
    }

    group_by_code = {c: m["group"] for c, m in catalog.items()}
    raw_oh_p31 = oh[oh["org"] == "P31"].copy() if not oh.empty else pd.DataFrame()
    raw_oh_pb0 = oh[oh["org"] == "PB0"].copy() if not oh.empty else pd.DataFrame()
    raw_bat = use_b.copy() if not use_b.empty else pd.DataFrame()
    if not raw_bat.empty:
        raw_bat["group"] = raw_bat["item_code"].map(group_by_code).fillna("")

    return {
        "control_tower": control_tower,
        "stock_cover": stock_cover,
        "chase_list": chase_list,
        "idle_stock": idle_stock,
        "daily_flow": daily_flow,
        "raw_oh_p31": raw_oh_p31,
        "raw_oh_pb0": raw_oh_pb0,
        "raw_receiving": rv.copy() if not rv.empty else pd.DataFrame(),
        "raw_batch_use": raw_bat,
        "meta": {
            "critical_days": critical_days,
            "low_days": low_days,
            "target_days": target_days,
            "excess_days": excess_days,
            "period_days": period_days,
            "data_start": data_start,
            "data_end": data_end,
            "as_of_date": as_of_date,
            "selected_date": data_end,
        },
    }


def build_xlsx_export(reconciled: dict[str, object]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        ct = reconciled["control_tower"]
        pd.DataFrame([{"Metric": k, "Value": v} for k, v in ct.items()]).to_excel(writer, sheet_name="Control Tower", index=False)
        for sheet, key in [
            ("Stock Cover", "stock_cover"),
            ("Chase List", "chase_list"),
            ("Idle Stock", "idle_stock"),
            ("Daily Flow", "daily_flow"),
        ]:
            df = reconciled.get(key)
            if isinstance(df, pd.DataFrame):
                df.to_excel(writer, sheet_name=sheet, index=False)
    buf.seek(0)
    return buf.getvalue()
