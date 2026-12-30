from __future__ import annotations

import math
import re
import pandas as pd
from parsers import ParseResult, norm_code

RM_SUBCATEGORIES = ["MB", "SFG", "FG", "Resin / Virgin RM", "Chips / Crush / Scrap", "Filler"]
PM_SUBCATEGORIES = ["Carton", "Poly", "Sticker", "Label / IML", "Hardware / Component", "Other PM", "Barcode", "Bag", "MRP"]
PM_WORDS = ("CTN", "CARTON", "PDQ", "INNER PACKET", "LABEL", "STICKER", "STK", "STICK", "MRP", "IML", "FOIL", "HSF", "TAG", "HEADER", "M BAR", "POLY", "BAG", "BLISTER", "SUPPORT", "SUPPORTER", "SCREW", "SPRING", "GEARBOX", "SHAFT", "MIRROR", "STRAW", "HOOK", "CLOTH", "TUBE", "MANIPOL", "BOTTOM LID", "TOP LID")


def _has_pm_word(name: str) -> bool:
    clean = re.sub(r"[-().,/:+_&]", " ", str(name).upper())
    return any(f" {w} " in f" {clean} " for w in PM_WORDS)


def classify_item(name: str, uom: str = "", erp_category: str = "") -> tuple[str, str]:
    nm = str(name or "").strip()
    u = nm.upper()
    cat = str(erp_category or "").strip()
    if any(k in u for k in ("RESIN", "POLYCARBONATE", "POLY CARBONATE", "P.C", "ABS", "HDPE", "LDPE", "LLDPE", "GPPS", "HIPS", "PP ", "RANDOM CP", "HOMO", "SAN)")):
        return "RM", "Resin / Virgin RM"
    if any(k in u for k in ("FILLER", "CALCIUM", "TALC")): return "RM", "Filler"
    if any(k in u for k in ("CRUSH", "RECYCLED", "REJEC", "REJECTION", "CHIPS", "SCRAP", "GRIND", "COMPOUND")): return "RM", "Chips / Crush / Scrap"
    if u.startswith("MB ") or u.startswith("MB-") or "MASTERBATCH" in u or "master" in cat.lower(): return "RM", "MB"
    if str(uom).upper() == "KG" and not cat.startswith("PE Bag") and not _has_pm_word(nm): return "RM", "Resin / Virgin RM"
    if "CARTON" in u or u.startswith("CTN"): return "PM", "Carton"
    if "STICKER" in u or " STK " in f" {u} ": return "PM", "Sticker"
    if "LABEL" in u or "IML" in u: return "PM", "Label / IML"
    if "BARCODE" in u: return "PM", "Barcode"
    if "MRP" in u: return "PM", "MRP"
    if "BAG" in u or "SACK" in u or cat.startswith("PE Bag"): return "PM", "Bag"
    if "POLY" in u or "BOPP" in u or "FILM" in u or "ZIP" in u or "SHEET" in u: return "PM", "Poly"
    if any(k in u for k in ("SCREW", "SPRING", "PIN", "CLIP", "SHAFT", "GEARBOX", "MIRROR", "HOOK", "SUPPORT")): return "PM", "Hardware / Component"
    return "PM", "Other PM"


def _resolve_cat_sub(code: str, master: dict[str, tuple[str, str, str]], unit: str = "") -> tuple[str, str]:
    if code not in master:
        return "Unknown", "Unknown"
    _, cat, sub = master[code]
    cat = str(cat or "").strip() or "Unknown"
    sub = str(sub or "").strip() or "Unknown"
    if cat == "RM" and sub not in {"SFG", "FG"} and unit and str(unit).upper() != "KG":
        return "PM", "Poly" if sub == "Resin / Virgin RM" else "Other PM"
    return cat, sub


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

    oh_results = [r for r in results if r.source_type == "onhand_xls" and not r.df.empty]
    rec_results = [r for r in results if r.source_type == "receiving_xlsx" and not r.df.empty]
    bat_results = [r for r in results if r.source_type == "batch_tsv" and not r.df.empty]

    p31_banner = next((r.banner for r in oh_results if r.detected_org == "P31" and r.banner), "")
    pb0_banner = next((r.banner for r in oh_results if r.detected_org == "PB0" and r.banner), "")
    oh_banner = p31_banner or pb0_banner

    native_oh_p31 = pd.concat([r.native_df for r in oh_results if r.detected_org == "P31" and not r.native_df.empty], ignore_index=True) if any(r.detected_org == "P31" for r in oh_results) else pd.DataFrame()
    native_oh_pb0 = pd.concat([r.native_df for r in oh_results if r.detected_org == "PB0" and not r.native_df.empty], ignore_index=True) if any(r.detected_org == "PB0" for r in oh_results) else pd.DataFrame()
    native_rec = pd.concat([r.native_df for r in rec_results if not r.native_df.empty], ignore_index=True) if rec_results else pd.DataFrame()
    native_bat = pd.concat([r.native_df for r in bat_results if not r.native_df.empty], ignore_index=True) if bat_results else pd.DataFrame()
    native_bat_headers = next((r.native_headers for r in bat_results if r.native_headers), list(native_bat.columns) if not native_bat.empty else [])
    p31_footers = next((r.footer_rows for r in oh_results if r.detected_org == "P31" and r.footer_rows), [])
    pb0_footers = next((r.footer_rows for r in oh_results if r.detected_org == "PB0" and r.footer_rows), [])

    oh = pd.concat([r.df for r in oh_results], ignore_index=True) if oh_results else pd.DataFrame()
    if not oh.empty:
        res_cs = [_resolve_cat_sub(c, master, u) for c, u in zip(oh["item_code"], oh["unit"])]
        oh["category"] = [x[0] for x in res_cs]
        oh["sub_category"] = [x[1] for x in res_cs]
        oh_active = oh[~oh["sub_category"].isin(["SFG", "FG"])].copy()
    else:
        oh_active = pd.DataFrame()

    rv = pd.concat([r.df for r in rec_results], ignore_index=True) if rec_results else pd.DataFrame()
    if not rv.empty:
        res_cs = [_resolve_cat_sub(c, master, u) for c, u in zip(rv["item_code"], rv["unit"])]
        rv["category"] = [x[0] for x in res_cs]
        rv["sub_category"] = [x[1] for x in res_cs]

    bt = pd.concat([r.df for r in bat_results], ignore_index=True) if bat_results else pd.DataFrame()
    use_b = bt[bt["is_use"]].copy() if not bt.empty else pd.DataFrame()
    if not use_b.empty:
        res_cs = [_resolve_cat_sub(c, master, u) for c, u in zip(use_b["item_code"], use_b["unit"])]
        use_b["category"] = [x[0] for x in res_cs]
        use_b["sub_category"] = [x[1] for x in res_cs]

    if not use_b.empty and use_b["tx_date"].notna().any():
        data_start, data_end = use_b["tx_date"].min(), use_b["tx_date"].max()
        auto_days = max(1, int((data_end - data_start).days) + 1)
    else:
        data_end = data_start = pd.Timestamp.today().normalize()
        auto_days = 1
    period_days = max(1, int(period_days_override)) if period_days_override else auto_days
    as_of_date = max(data_end, rv["need_by"].max()) if (not rv.empty and rv["need_by"].notna().any()) else data_end

    catalog: dict[str, dict[str, str]] = {}
    if not oh_active.empty:
        for _, r in oh_active.iterrows():
            c = r["item_code"]
            if c not in catalog:
                catalog[c] = {"item_code": c, "item_name": master[c][0] if (c in master and master[c][0]) else r["item_name"], "category": r["category"], "sub_category": r["sub_category"], "unit": r["unit"]}
    if not rv.empty:
        for _, r in rv.iterrows():
            c = r["item_code"]
            if c not in catalog and r["sub_category"] not in {"SFG", "FG"}:
                catalog[c] = {"item_code": c, "item_name": master[c][0] if (c in master and master[c][0]) else r["item_name"], "category": r["category"], "sub_category": r["sub_category"], "unit": r["unit"]}
    if not use_b.empty:
        for _, r in use_b[["item_code", "unit", "category", "sub_category"]].drop_duplicates().iterrows():
            c = r["item_code"]
            if c not in catalog and r["sub_category"] not in {"SFG", "FG"}:
                catalog[c] = {"item_code": c, "item_name": master[c][0] if (c in master and master[c][0]) else f"Unknown ({c})", "category": r["category"], "sub_category": r["sub_category"], "unit": r["unit"]}

    p31_s = oh_active[oh_active["org"] == "P31"].groupby("item_code")["on_hand_qty"].sum() if not oh_active.empty else pd.Series(dtype=float)
    pb0_s = oh_active[oh_active["org"] == "PB0"].groupby("item_code")["on_hand_qty"].sum() if not oh_active.empty else pd.Series(dtype=float)
    tr_s = oh_active.groupby("item_code")["in_transit_qty"].sum() if not oh_active.empty else pd.Series(dtype=float)
    bv_s = oh_active.groupby("item_code")["book_value"].sum() if not oh_active.empty else pd.Series(dtype=float)
    iso_s = rv.groupby("item_code")["pending"].sum() if not rv.empty else pd.Series(dtype=float)
    use_grp = use_b.groupby(["item_code", "unit"])["tx_qty"].sum() if not use_b.empty else pd.Series(dtype=float)
    use_7d = use_b[use_b["tx_date"] >= (data_end - pd.Timedelta(days=6))].groupby(["item_code", "unit"])["tx_qty"].sum() if not use_b.empty else pd.Series(dtype=float)

    records = []
    for c, meta in catalog.items():
        p31, pb0 = float(p31_s.get(c, 0.0)), float(pb0_s.get(c, 0.0))
        stock, transit, iso, bv = p31 + pb0, float(tr_s.get(c, 0.0)), float(iso_s.get(c, 0.0)), float(bv_s.get(c, 0.0))
        used = max(0.0, -float(use_grp.get((c, meta["unit"]), 0.0)))
        used7 = max(0.0, -float(use_7d.get((c, meta["unit"]), 0.0)))
        daily = (used7 / min(7, period_days)) if daily_basis == "Last 7 days" else (used / period_days)
        cover = (stock / daily) if daily > 0 else None
        cover_inc = ((stock + transit + iso) / daily) if daily > 0 else None
        sug = max(0, math.ceil(target_days * daily - stock - transit - iso)) if (daily > 0 and meta["category"] in {"RM", "PM"}) else 0
        if daily > 0:
            status = "STOCK-OUT" if stock <= 0 else ("CRITICAL" if cover <= critical_days else ("LOW" if cover <= low_days else ("OK" if cover <= excess_days else "EXCESS")))
        else:
            status = "NO USE" if stock > 0 else ("ON ORDER" if iso > 0 else "NIL")
        records.append({
            "Item code": c, "Item name": meta["item_name"], "Category": meta["category"], "Sub-category": meta["sub_category"], "Unit": meta["unit"],
            "Stock P31": round(p31, 2), "Stock PB0": round(pb0, 2), "Total stock": round(stock, 2), "In transit": round(transit, 2), "ISO pending": round(iso, 2),
            "Used in period": round(used, 2), "Daily use": round(daily, 2),
            "Cover (days)": round(cover, 1) if cover is not None else None,
            "Cover incl. incoming": round(cover_inc, 1) if cover_inc is not None else None,
            "Suggested order": int(sug), "Book value (BDT)": round(bv, 2), "Status": status,
        })

    rank = {"STOCK-OUT": 1, "CRITICAL": 2, "LOW": 3, "OK": 4, "EXCESS": 5, "NO USE": 6, "ON ORDER": 7, "NIL": 8}
    all_cover = pd.DataFrame(records)
    if not all_cover.empty:
        all_cover["_r"] = all_cover["Status"].map(rank).fillna(9)
        all_cover = all_cover.sort_values(["_r", "Cover (days)", "Item code"], na_position="last").drop(columns=["_r"]).reset_index(drop=True)
        unknown_audit = all_cover[all_cover["Category"] == "Unknown"].reset_index(drop=True)
        stock_cover = all_cover[all_cover["Category"] != "Unknown"].reset_index(drop=True)
        status_by_code = dict(zip(all_cover["Item code"], all_cover["Status"]))
    else:
        unknown_audit = pd.DataFrame()
        stock_cover = all_cover
        status_by_code = {}

    chase_cols = ["Requested on", "Age (days)", "Org", "Category", "Sub-category", "Item code", "Description", "Required", "Delivered", "Pending", "Order number", "Cause noted", "Item status now"]
    if not rv.empty and (rv["pending"] > 0).any():
        open_rv = rv[rv["pending"] > 0].copy()
        chase_list = pd.DataFrame({
            "Requested on": open_rv["need_by"].dt.strftime("%Y-%m-%d").fillna("-"),
            "Age (days)": (as_of_date - open_rv["need_by"]).dt.days.fillna(0).astype(int),
            "Org": open_rv["org"], "Category": open_rv["category"], "Sub-category": open_rv["sub_category"],
            "Item code": open_rv["item_code"], "Description": open_rv["item_name"],
            "Required": open_rv["required"].round(2), "Delivered": open_rv["delivered"].round(2), "Pending": open_rv["pending"].round(2),
            "Order number": open_rv["order_no"], "Cause noted": open_rv["cause"],
            "Item status now": open_rv["item_code"].map(status_by_code).fillna(""),
            "Action": open_rv["item_code"].map(lambda c: "Stop — Excess Stock" if status_by_code.get(c) == "EXCESS" else ("Urgent — Follow Up" if status_by_code.get(c) in {"STOCK-OUT", "CRITICAL"} else "Regular Follow-Up")),
        }).sort_values(["Age (days)", "Pending"], ascending=[False, False]).reset_index(drop=True)
    else:
        chase_list = pd.DataFrame(columns=chase_cols)

    idle_cols = ["Item code", "Item name", "Category", "Sub-category", "Unit", "Stock", "Book value (BDT)", "Share of idle value (%)"]
    if not stock_cover.empty:
        idle_src = stock_cover[(stock_cover["Status"] == "NO USE") & (stock_cover["Book value (BDT)"] > 0)].sort_values("Book value (BDT)", ascending=False).reset_index(drop=True)
        if not idle_src.empty:
            tot_idle = float(idle_src["Book value (BDT)"].sum()) or 1.0
            idle_stock = pd.DataFrame({
                "Item code": idle_src["Item code"], "Item name": idle_src["Item name"],
                "Category": idle_src["Category"], "Sub-category": idle_src["Sub-category"], "Unit": idle_src["Unit"],
                "Stock": idle_src["Total stock"], "Book value (BDT)": idle_src["Book value (BDT)"],
                "Share of idle value (%)": (idle_src["Book value (BDT)"] / tot_idle * 100.0).round(2),
            })
        else:
            idle_stock = pd.DataFrame(columns=idle_cols)
    else:
        idle_stock = pd.DataFrame(columns=idle_cols)

    date_idx = pd.date_range(data_start, data_end, freq="D")
    req_d = dlv_d = pnd_d = con_d = pd.Series(0.0, index=date_idx)
    if not rv.empty:
        rv_rm = rv[(rv["category"] == "RM") & rv["need_by"].notna()]
        if not rv_rm.empty:
            req_d = rv_rm.groupby("need_by")["required"].sum().reindex(date_idx, fill_value=0.0)
            dlv_d = rv_rm.groupby("need_by")["delivered"].sum().reindex(date_idx, fill_value=0.0)
            pnd_d = rv_rm.groupby("need_by")["pending"].sum().reindex(date_idx, fill_value=0.0)
    if not use_b.empty:
        bt_rm = use_b[(use_b["category"] == "RM") & (use_b["unit"] == "KG") & use_b["tx_date"].notna()]
        if not bt_rm.empty:
            con_d = (-bt_rm.groupby("tx_date")["tx_qty"].sum()).reindex(date_idx, fill_value=0.0)
    daily_flow = pd.DataFrame({
        "Date": date_idx.strftime("%Y-%m-%d"), "Required": req_d.values.round(2), "Delivered": dlv_d.values.round(2),
        "Pending": pnd_d.values.round(2), "Consumed": con_d.values.round(2), "Net (delivered - consumed)": (dlv_d.values - con_d.values).round(2),
    })

    rm_sc = stock_cover[stock_cover["Category"] == "RM"] if not stock_cover.empty else pd.DataFrame()
    pm_sc = stock_cover[stock_cover["Category"] == "PM"] if not stock_cover.empty else pd.DataFrame()
    unk_sc = unknown_audit
    rm_stock_ton = float(rm_sc["Total stock"].sum()) / 1000.0 if not rm_sc.empty else 0.0
    rm_bv_mn = float(rm_sc["Book value (BDT)"].sum()) / 1e6 if not rm_sc.empty else 0.0
    rm_daily_ton = float(rm_sc["Daily use"].sum()) / 1000.0 if not rm_sc.empty else 0.0
    rm_cons_stock = float(rm_sc[rm_sc["Daily use"] > 0]["Total stock"].sum()) if not rm_sc.empty else 0.0
    rm_overall_cover = (rm_cons_stock / (rm_daily_ton * 1000.0)) if rm_daily_ton > 0 else 0.0
    rv_rm_all = rv[rv["category"] == "RM"] if not rv.empty else pd.DataFrame()
    rv_pm_all = rv[rv["category"] == "PM"] if not rv.empty else pd.DataFrame()
    rm_iso_pend_ton = float(rv_rm_all["pending"].sum()) / 1000.0 if not rv_rm_all.empty else 0.0
    rm_iso_req = float(rv_rm_all["required"].sum()) if not rv_rm_all.empty else 0.0
    pm_iso_pend_pcs = float(rv_pm_all["pending"].sum()) if not rv_pm_all.empty else 0.0
    pm_iso_req = float(rv_pm_all["required"].sum()) if not rv_pm_all.empty else 0.0
    exc_sc = stock_cover[stock_cover["Status"] == "EXCESS"] if not stock_cover.empty else pd.DataFrame()

    control_tower = {
        "Period": f"{data_start.strftime('%d %b')} to {data_end.strftime('%d %b %Y')} ({period_days} days)",
        "On-Hand Banner": oh_banner, "Total items": int(len(stock_cover)), "RM items": int(len(rm_sc)), "PM items": int(len(pm_sc)), "Unknown items": int(len(unk_sc)),
        "RM Stock On Hand (TON)": round(rm_stock_ton, 2), "RM Book Value (BDT MN)": round(rm_bv_mn, 2),
        "RM Used / Day (TON)": round(rm_daily_ton, 2), "RM Overall Cover (days)": round(rm_overall_cover, 1),
        "RM Stock-Out": int((rm_sc["Status"] == "STOCK-OUT").sum()) if not rm_sc.empty else 0,
        "RM Critical": int((rm_sc["Status"] == "CRITICAL").sum()) if not rm_sc.empty else 0,
        "RM Low": int((rm_sc["Status"] == "LOW").sum()) if not rm_sc.empty else 0,
        "PM Stock-Out": int((pm_sc["Status"] == "STOCK-OUT").sum()) if not pm_sc.empty else 0,
        "PM Critical": int((pm_sc["Status"] == "CRITICAL").sum()) if not pm_sc.empty else 0,
        "PM Low": int((pm_sc["Status"] == "LOW").sum()) if not pm_sc.empty else 0,
        "RM ISO Pending (TON)": round(rm_iso_pend_ton, 2), "RM ISO Pending (%)": round((rm_iso_pend_ton * 1000.0 / rm_iso_req * 100.0), 1) if rm_iso_req > 0 else 0.0,
        "PM ISO Pending (PCS)": int(round(pm_iso_pend_pcs)), "PM ISO Pending (%)": round((pm_iso_pend_pcs / pm_iso_req * 100.0), 1) if pm_iso_req > 0 else 0.0,
        "Idle Stock Value (BDT MN)": round(float(idle_stock["Book value (BDT)"].sum()) / 1e6, 2) if not idle_stock.empty else 0.0,
        "Idle Items": int(len(idle_stock)),
        "Excess Cover (BDT MN)": round(float(exc_sc["Book value (BDT)"].sum()) / 1e6, 2) if not exc_sc.empty else 0.0,
        "Excess Items": int(len(exc_sc)), "Open Chase Lines": int(len(chase_list)),
        "Excluded Test Lines": int(sum(getattr(r, "excluded_test_lines", 0) for r in rec_results)),
        "Excluded Test Qty": round(float(sum(getattr(r, "excluded_test_qty", 0.0) for r in rec_results)), 2),
    }

    org_imb_rows = []
    if not use_b.empty and not stock_cover.empty:
        org_use = use_b.groupby(["item_code", "org"])["tx_qty"].sum()
        for _, r in stock_cover[stock_cover["Category"].isin(["RM", "PM"])].iterrows():
            c = r["Item code"]
            u_p31 = max(0.0, -float(org_use.get((c, "P31"), 0.0))) / period_days
            u_pb0 = max(0.0, -float(org_use.get((c, "PB0"), 0.0))) / period_days
            s_p31, s_pb0 = float(r["Stock P31"]), float(r["Stock PB0"])
            c_p31 = (s_p31 / u_p31) if u_p31 > 0 else 999.0
            c_pb0 = (s_pb0 / u_pb0) if u_pb0 > 0 else 999.0
            if u_pb0 > 0 and c_pb0 <= critical_days and s_p31 > u_pb0 * 7:
                org_imb_rows.append({"Category": r["Category"], "Item code": c, "Item name": r["Item name"], "Starving Org": "PB0", "Cover (d)": round(c_pb0, 1), "Stock PB0 (KG)": round(s_pb0, 1), "Stock P31 (KG)": round(s_p31, 1), "Daily PB0 (KG)": round(u_pb0, 1), "Suggestion": f"Transfer from P31 → PB0"})
            elif u_p31 > 0 and c_p31 <= critical_days and s_pb0 > u_p31 * 7:
                org_imb_rows.append({"Category": r["Category"], "Item code": c, "Item name": r["Item name"], "Starving Org": "P31", "Cover (d)": round(c_p31, 1), "Stock P31 (KG)": round(s_p31, 1), "Stock PB0 (KG)": round(s_pb0, 1), "Daily P31 (KG)": round(u_p31, 1), "Suggestion": f"Transfer from PB0 → P31"})
    org_imbalance = pd.DataFrame(org_imb_rows).sort_values("Cover (d)").reset_index(drop=True) if org_imb_rows else pd.DataFrame()

    return {
        "org_imbalance": org_imbalance,
        "control_tower": control_tower, "stock_cover": stock_cover, "chase_list": chase_list, "idle_stock": idle_stock, "daily_flow": daily_flow,
        "raw_oh_p31": oh[oh["org"] == "P31"].copy() if not oh.empty else pd.DataFrame(),
        "raw_oh_pb0": oh[oh["org"] == "PB0"].copy() if not oh.empty else pd.DataFrame(),
        "raw_receiving": rv.copy() if not rv.empty else pd.DataFrame(),
        "raw_batch_use": use_b, "native_oh_p31": native_oh_p31, "native_oh_pb0": native_oh_pb0, "native_rec": native_rec, "native_bat": native_bat,
        "unknown_audit": unknown_audit, "native_bat_headers": native_bat_headers, "p31_footers": p31_footers, "pb0_footers": pb0_footers, "master_raw": raw_master,
        "meta": {"critical_days": critical_days, "low_days": low_days, "target_days": target_days, "excess_days": excess_days, "period_days": period_days, "data_start": data_start, "data_end": data_end, "as_of_date": as_of_date, "selected_date": data_end, "p31_banner": p31_banner, "pb0_banner": pb0_banner},
    }
