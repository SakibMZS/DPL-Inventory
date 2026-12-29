from __future__ import annotations

import io
from datetime import date, datetime
import pandas as pd
import xlsxwriter
from parsers import norm_code, norm_uom


def _excel_date(val) -> datetime | None:
    if val is None or pd.isna(val):
        return None
    if isinstance(val, pd.Timestamp):
        return val.to_pydatetime()
    if isinstance(val, datetime):
        return val
    if isinstance(val, date):
        return datetime(val.year, val.month, val.day)
    dt = pd.to_datetime(val, errors="coerce")
    return None if pd.isna(dt) else dt.to_pydatetime()


def _excel_serial(dt: datetime | None) -> int | str:
    return "" if dt is None else (dt.date() - date(1899, 12, 30)).days


def _num(val) -> float:
    try:
        v = float(val)
        return 0.0 if pd.isna(v) else v
    except Exception:
        return 0.0


def _match_key_formula(cell_ref: str) -> str:
    return (
        f'=IF({cell_ref}="","",IF(ISNUMBER(--SUBSTITUTE(TRIM({cell_ref}),"\'","")),'
        f'TEXT(--SUBSTITUTE(TRIM({cell_ref}),"\'",""),"0"),'
        f'TRIM(SUBSTITUTE({cell_ref},"\'",""))))'
    )


def _col_ltr(idx0: int) -> str:
    s, n = "", idx0 + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def build_formula_workbook(reconciled: dict[str, object]) -> bytes:
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "strings_to_urls": False, "nan_inf_to_errors": True})

    f_title = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0F172A"})
    f_sub = wb.add_format({"italic": True, "font_size": 9, "font_color": "#475569"})
    f_sec = wb.add_format({"bold": True, "font_size": 11, "bg_color": "#1E293B", "font_color": "#FFFFFF", "indent": 1})
    f_hdr = wb.add_format({"bold": True, "bg_color": "#E2E8F0", "font_color": "#0F172A", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    f_hdr_hlp = wb.add_format({"bold": True, "bg_color": "#DBEAFE", "font_color": "#1E3A8A", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    f_hlp = wb.add_format({"bg_color": "#F8FAFC", "font_color": "#1E3A8A", "border": 1, "align": "center"})
    f_hlp_num = wb.add_format({"bg_color": "#F8FAFC", "font_color": "#1E3A8A", "border": 1, "num_format": "#,##0.00"})
    f_hlp_dt = wb.add_format({"bg_color": "#F8FAFC", "font_color": "#1E3A8A", "border": 1, "num_format": "dd-mmm-yyyy", "align": "center"})
    f_lbl = wb.add_format({"bold": True, "bg_color": "#F8FAFC", "border": 1})
    f_yel = wb.add_format({"bold": True, "bg_color": "#FEF08A", "border": 1, "align": "center"})
    f_yel_dt = wb.add_format({"bold": True, "bg_color": "#FEF08A", "border": 1, "align": "center", "num_format": "dd-mmm-yyyy"})
    f_txt = wb.add_format({"border": 1})
    f_code = wb.add_format({"border": 1, "align": "center"})
    f_num = wb.add_format({"border": 1, "num_format": "#,##0.00"})
    f_int = wb.add_format({"border": 1, "num_format": "#,##0"})
    f_pct = wb.add_format({"border": 1, "num_format": "0.0%"})
    f_dt = wb.add_format({"border": 1, "num_format": "dd-mmm-yyyy", "align": "center"})
    f_dt_ts = wb.add_format({"num_format": "dd-mmm-yy hh:mm AM/PM"})
    f_tot = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1, "num_format": "#,##0.00"})
    f_tot_lbl = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1})
    f_kpi_lbl = wb.add_format({"bold": True, "font_size": 9, "bg_color": "#EFF6FF", "font_color": "#1E3A8A", "border": 1, "align": "center"})
    f_kpi_val = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#FFFFFF", "font_color": "#0F172A", "border": 1, "align": "center", "num_format": "#,##0.00"})
    f_kpi_int = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#FFFFFF", "font_color": "#0F172A", "border": 1, "align": "center", "num_format": "#,##0"})

    ct, sc, ch, idle, dflow = reconciled["control_tower"], reconciled["stock_cover"], reconciled["chase_list"], reconciled["idle_stock"], reconciled["daily_flow"]
    meta = reconciled.get("meta", {})
    raw_p31_c, raw_pb0_c, raw_rec_c = reconciled.get("raw_oh_p31", pd.DataFrame()), reconciled.get("raw_oh_pb0", pd.DataFrame()), reconciled.get("raw_receiving", pd.DataFrame())
    nat_p31, nat_pb0, nat_rec, nat_bat = reconciled.get("native_oh_p31", pd.DataFrame()), reconciled.get("native_oh_pb0", pd.DataFrame()), reconciled.get("native_rec", pd.DataFrame()), reconciled.get("native_bat", pd.DataFrame())
    unknown_audit: pd.DataFrame = reconciled.get("unknown_audit", pd.DataFrame())
    native_bat_headers: list[str] = reconciled.get("native_bat_headers", [])
    p31_footers: list[list[str]] = reconciled.get("p31_footers", [])
    pb0_footers: list[list[str]] = reconciled.get("pb0_footers", [])
    master_raw: dict[str, tuple[str, str, str]] = reconciled.get("master_raw", {})
    master_norm = {norm_code(k): v for k, v in master_raw.items() if norm_code(k)}

    crit_d, low_d, targ_d, exc_d, period_days = int(meta.get("critical_days", 7)), int(meta.get("low_days", 15)), int(meta.get("target_days", 30)), int(meta.get("excess_days", 90)), int(meta.get("period_days", 26))
    data_end = _excel_date(meta.get("data_end")) or datetime.today()
    as_of_dt = _excel_date(meta.get("as_of_date")) or data_end
    sel_date = _excel_date(meta.get("selected_date")) or data_end

    ws_sum, ws_ct, ws_sc, ws_ch, ws_id, ws_df = (wb.add_worksheet(n) for n in ("Summary", "Control Tower", "Stock Cover", "Chase List", "Idle Stock", "Daily Flow"))
    ws_p31, ws_pb0, ws_rec, ws_bat, ws_mst = (wb.add_worksheet(n) for n in ("OnHand_P31", "OnHand_PB0", "Receiving_Raw", "Batch_Raw", "Item_Master"))

    # 1. Item_Master
    for c, h in enumerate(["Item Code", "Match Key", "Item Name", "Category", "Sub-category"]):
        ws_mst.write(0, c, h, f_hdr)
    mst_items = sorted(master_raw.items(), key=lambda kv: kv[0])
    for i, (code_raw, (nm, cat, sub)) in enumerate(mst_items, start=1):
        ws_mst.write_string(i, 0, str(code_raw), f_code); ws_mst.write_string(i, 1, norm_code(code_raw), f_code)
        ws_mst.write_string(i, 2, str(nm), f_txt); ws_mst.write_string(i, 3, str(cat or "Unknown"), f_code); ws_mst.write_string(i, 4, str(sub or "Unknown"), f_code)
    ws_mst.set_column(0, 1, 15); ws_mst.set_column(2, 2, 40); ws_mst.set_column(3, 4, 22); ws_mst.freeze_panes(1, 0)
    mst_last = max(2, len(mst_items) + 1)

    def _lookup_cs(mk: str) -> tuple[str, str]:
        if not mk: return "", ""
        if mk not in master_norm: return "Unknown", "Unknown"
        _, cv, sv = master_norm[mk]
        return str(cv or "Unknown"), str(sv or "Unknown")

    # 2. OnHand_P31 & OnHand_PB0 (exact 17-col Oracle format A:Q + shaded R:U)
    f_oh_num = wb.add_format({"num_format": "#,##0.00"})
    def write_native_oh(ws, df_nat: pd.DataFrame, banner: str, footers: list[list[str]]) -> int:
        ws.merge_range(0, 0, 0, 1, banner or "On-Hand Report", f_sub)
        default_oh = ["Org", "Code", "Item Name", "Category", "Last Trns DT", "Pri.UOM", "On Hand Qty", "In-Transit Qty", "RT (Sub-Inv) Pending Qty", "Total Stock Qty", "COST", "*Book Value*", "Sub-Inv", "Sec.UOM", "Factor", "Sec Qty", "Physical Stock"]
        cols = list(df_nat.columns)[:17] if not df_nat.empty else default_oh
        for c, h in enumerate(cols): ws.write(1, c, str(h), f_hdr)
        for c, h in enumerate(["Match Key", "Category", "Sub-category", "Norm Unit"], start=17): ws.write(1, c, h, f_hdr_hlp)
        num_cols = {6, 7, 8, 9, 10, 11, 14, 15, 16}
        last_item_row = 3
        if not df_nat.empty:
            for i, row in enumerate(df_nat.itertuples(index=False), start=2):
                er = i + 1
                for c in range(min(17, len(row))):
                    val = row[c]
                    if val is None or (isinstance(val, float) and pd.isna(val)): continue
                    if c in num_cols:
                        nv = pd.to_numeric(val, errors="coerce")
                        if pd.notna(nv): ws.write_number(i, c, float(nv), f_oh_num)
                        else: ws.write_string(i, c, str(val))
                    else:
                        ws.write_string(i, c, str(val))
                mk = norm_code(row[1] if len(row) > 1 else None)
                if mk:
                    last_item_row = er
                    cv, sv = _lookup_cs(mk)
                    un = norm_uom(row[5] if len(row) > 5 else "")
                    ws.write_formula(i, 17, _match_key_formula(f"B{er}"), f_hlp, mk)
                    ws.write_formula(i, 18, f'=IF(R{er}="","",IFERROR(INDEX(Item_Master!$D$2:$D${mst_last},MATCH(R{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown"))', f_hlp, cv)
                    ws.write_formula(i, 19, f'=IF(R{er}="","",IFERROR(INDEX(Item_Master!$E$2:$E${mst_last},MATCH(R{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown"))', f_hlp, sv)
                    ws.write_formula(i, 20, f'=IF(R{er}="","",IF(OR(UPPER(TRIM(F{er}))="KILOGRAM",UPPER(TRIM(F{er}))="KG"),"KG",IF(OR(UPPER(TRIM(F{er}))="SET",UPPER(TRIM(F{er}))="SETS"),"SET","PCS")))', f_hlp, un)
            next_r = len(df_nat) + 2
            for frow in footers:
                for c, fv in enumerate(frow[:17]):
                    if fv: ws.write_string(next_r, c, fv, f_sub)
                next_r += 1
        ws.set_column(0, 1, 18); ws.set_column(2, 3, 32); ws.set_column(4, 16, 14); ws.set_column(17, 20, 18); ws.freeze_panes(2, 3)
        return max(3, last_item_row)

    p31_last = write_native_oh(ws_p31, nat_p31, str(meta.get("p31_banner") or ""), p31_footers)
    pb0_last = write_native_oh(ws_pb0, nat_pb0, str(meta.get("pb0_banner") or ""), pb0_footers)

    # 3. Receiving_Raw (exact 22-col Report Details A:V + shaded W:AA)
    rec_cols = list(nat_rec.columns)[:22] if not nat_rec.empty else ["From Organization Code", "To Organization Code", "From Org", "To Org", "Creation Date", "IR Demand No", "Item Code", "Item Description", "Uom", "Factor", "Required Qty", "Issue Qty", "Pending Qty", "Subinventory", "Item Locator", "Shipment No", "ISO Creation By", "ISO Creation Date", "Requester", "Trip No", "Status", "Remarks"]
    for c, h in enumerate(rec_cols): ws_rec.write(0, c, str(h), f_hdr)
    for c, h in enumerate(["Match Key", "Category", "Sub-category", "Need-By Day", "Effective Pending"], start=22): ws_rec.write(0, c, h, f_hdr_hlp)
    if not nat_rec.empty:
        dt_e = pd.to_datetime(nat_rec.iloc[:, 4], format="%d-%b-%y %I:%M:%S %p", errors="coerce")
        if dt_e.isna().all(): dt_e = pd.to_datetime(nat_rec.iloc[:, 4], errors="coerce")
        dt_el = dt_e.tolist()
        for idx, row in enumerate(nat_rec.itertuples(index=False)):
            i = idx + 1; er = i + 1
            for c in range(min(22, len(row))):
                val = row[c]
                if val is None or (isinstance(val, float) and pd.isna(val)): continue
                if c == 4: ws_rec.write_string(i, c, str(val))
                elif c in {5, 9, 10, 11, 12, 15, 19}:
                    nv = pd.to_numeric(val, errors="coerce")
                    if pd.notna(nv): ws_rec.write_number(i, c, float(nv))
                    else: ws_rec.write_string(i, c, str(val))
                else: ws_rec.write_string(i, c, str(val))
            mk = norm_code(row[6] if len(row) > 6 else "")
            cv, sv = _lookup_cs(mk)
            day_s = _excel_serial(dt_el[idx].normalize().to_pydatetime()) if pd.notna(dt_el[idx]) else ""
            req_v, dlv_v = _num(row[10] if len(row) > 10 else 0.0), _num(row[11] if len(row) > 11 else 0.0)
            p_raw = pd.to_numeric(row[12] if len(row) > 12 else None, errors="coerce")
            eff_p = max(0.0, float(p_raw)) if pd.notna(p_raw) else max(0.0, req_v - dlv_v)
            ws_rec.write_formula(i, 22, _match_key_formula(f"G{er}"), f_hlp, mk)
            ws_rec.write_formula(i, 23, f'=IF(W{er}="","",IFERROR(INDEX(Item_Master!$D$2:$D${mst_last},MATCH(W{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown"))', f_hlp, cv)
            ws_rec.write_formula(i, 24, f'=IF(W{er}="","",IFERROR(INDEX(Item_Master!$E$2:$E${mst_last},MATCH(W{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown"))', f_hlp, sv)
            ws_rec.write_formula(i, 25, f'=IF(E{er}="","",IF(ISNUMBER(E{er}),INT(E{er}),IFERROR(DATE(2000+VALUE(MID(E{er},8,2)),INT((FIND(UPPER(MID(E{er},4,3)),"JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC")-1)/3)+1,VALUE(LEFT(E{er},2))),"")))', f_hlp_dt, day_s)
            ws_rec.write_formula(i, 26, f"=IF(ISNUMBER(M{er}),MAX(0,M{er}),MAX(0,N(K{er})-N(L{er})))", f_hlp_num, eff_p)
    ws_rec.set_column(0, 6, 15); ws_rec.set_column(7, 7, 34); ws_rec.set_column(8, 21, 14); ws_rec.set_column(22, 26, 17); ws_rec.freeze_panes(1, 0)
    rec_last = max(2, len(nat_rec) + 1)

    # 4. Batch_Raw (exact 101-col batches.xlsx format A:CW + shaded CX:DA)
    bat_cols = (native_bat_headers[:101] if native_bat_headers else list(nat_bat.columns)[:101]) if not nat_bat.empty else ["Item", "Subinventory", "Locator", "Location", "Material Classification Code", "Revision", "Transfer Subinventory", "Transfer Locator", "Transfer Org", "Owning Party", "Planning Party", "Supplier", "Transaction Date", "Transaction ID", "Transaction Quantity", "Transaction UOM", "Primary Quantity", "Primary UOM", "Secondary Quantity", "Secondary UOM", "Source Type", "Source", "Transaction Type"]
    n_bat = len(bat_cols)
    for c, h in enumerate(bat_cols): ws_bat.write(0, c, str(h), f_hdr)
    for off, h in enumerate(["Match Key", "Category", "Sub-category", "Tx Day"]): ws_bat.write(0, n_bat + off, h, f_hdr_hlp)
    mk_l, cat_l, day_l = _col_ltr(n_bat), _col_ltr(n_bat + 1), _col_ltr(n_bat + 3)
    if not nat_bat.empty:
        dt_m = pd.to_datetime(nat_bat.iloc[:, 12], format="%d-%b-%Y %H:%M:%S", errors="coerce") if n_bat > 12 else pd.Series(pd.NaT, index=nat_bat.index)
        if dt_m.isna().all() and n_bat > 12: dt_m = pd.to_datetime(nat_bat.iloc[:, 12], errors="coerce")
        dt_ml = dt_m.tolist()
        ol = pd.to_numeric(nat_bat.iloc[:, 14], errors="coerce").tolist() if n_bat > 14 else [None] * len(nat_bat)
        ql = pd.to_numeric(nat_bat.iloc[:, 16], errors="coerce").tolist() if n_bat > 16 else [None] * len(nat_bat)
        for idx, row in enumerate(nat_bat.iloc[:, :n_bat].fillna("").values.tolist()):
            i = idx + 1; er = i + 1; dtv, ov, qv = dt_ml[idx], ol[idx], ql[idx]
            for c, v in enumerate(row):
                if v != "":
                    if c == 12 and pd.notna(dtv): ws_bat.write_datetime(i, c, dtv.to_pydatetime(), f_dt_ts)
                    elif c == 14 and pd.notna(ov): ws_bat.write_number(i, c, float(ov))
                    elif c == 16 and pd.notna(qv): ws_bat.write_number(i, c, float(qv))
                    else: ws_bat.write_string(i, c, str(v))
            mk = norm_code(row[0] if row else "")
            cv, sv = _lookup_cs(mk)
            day_s = _excel_serial(dtv.normalize().to_pydatetime()) if pd.notna(dtv) else ""
            ws_bat.write_formula(i, n_bat, _match_key_formula(f"A{er}"), f_hlp, mk)
            ws_bat.write_formula(i, n_bat + 1, f'=IF({mk_l}{er}="","",IFERROR(INDEX(Item_Master!$D$2:$D${mst_last},MATCH({mk_l}{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown"))', f_hlp, cv)
            ws_bat.write_formula(i, n_bat + 2, f'=IF({mk_l}{er}="","",IFERROR(INDEX(Item_Master!$E$2:$E${mst_last},MATCH({mk_l}{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown"))', f_hlp, sv)
            ws_bat.write_formula(i, n_bat + 3, f'=IF(ISNUMBER(M{er}),INT(M{er}),"")', f_hlp_dt, day_s)
    ws_bat.set_column(0, 1, 15); ws_bat.set_column(12, 17, 16); ws_bat.set_column(n_bat, n_bat + 3, 17); ws_bat.freeze_panes(1, 2)
    bat_last = max(2, len(nat_bat) + 1)

    # 5. Stock Cover (Category + Sub-category, live SUMIFS to Native Tabs)
    ws_sc.write(0, 0, "STOCK COVER — RM, PM & Unknown Items, Most Urgent First (Live Formulas)", f_title)
    unk_n = len(unknown_audit)
    sc_note = f"Linked to native input tabs & Item_Master. Note: {unk_n} unmapped item(s) not in Item_Master are analyzed separately in the Unknown Audit section below." if unk_n > 0 else "Linked directly to native OnHand_P31, OnHand_PB0, Receiving_Raw, Batch_Raw & Item_Master."
    ws_sc.write(1, 0, sc_note, f_sub)
    for c, h in enumerate(["#", "Item code", "Item name", "Category", "Sub-category", "Unit", "Stock P31", "Stock PB0", "Total stock", "In transit", "ISO pending", "Used in period", "Daily use", "Cover (days)", "Cover incl. incoming", "Suggested order", "Book value (BDT)", "Status"]):
        ws_sc.write(2, c, h, f_hdr)
    for i, row in enumerate(sc.itertuples(index=False)):
        r = 3 + i; er = r + 1
        ws_sc.write_number(r, 0, i + 1, f_int); ws_sc.write_string(r, 1, str(row[0]), f_code); ws_sc.write_string(r, 2, str(row[1]), f_txt)
        ws_sc.write_formula(r, 3, f'=IFERROR(INDEX(Item_Master!$D$2:$D${mst_last},MATCH(B{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown")', f_code, str(row[2]))
        ws_sc.write_formula(r, 4, f'=IFERROR(INDEX(Item_Master!$E$2:$E${mst_last},MATCH(B{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown")', f_code, str(row[3]))
        ws_sc.write_string(r, 5, str(row[4]), f_code)
        ws_sc.write_formula(r, 6, f"=SUMIFS(OnHand_P31!$G$3:$G${p31_last},OnHand_P31!$R$3:$R${p31_last},B{er})", f_num, _num(row[5]))
        ws_sc.write_formula(r, 7, f"=SUMIFS(OnHand_PB0!$G$3:$G${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{er})", f_num, _num(row[6]))
        ws_sc.write_formula(r, 8, f"=G{er}+H{er}", f_num, _num(row[7]))
        ws_sc.write_formula(r, 9, f"=SUMIFS(OnHand_P31!$H$3:$H${p31_last},OnHand_P31!$R$3:$R${p31_last},B{er})+SUMIFS(OnHand_P31!$I$3:$I${p31_last},OnHand_P31!$R$3:$R${p31_last},B{er})+SUMIFS(OnHand_PB0!$H$3:$H${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{er})+SUMIFS(OnHand_PB0!$I$3:$I${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{er})", f_num, _num(row[8]))
        ws_sc.write_formula(r, 10, f"=SUMIFS(Receiving_Raw!$AA$2:$AA${rec_last},Receiving_Raw!$W$2:$W${rec_last},B{er})", f_num, _num(row[9]))
        ws_sc.write_formula(r, 11, f'=MAX(0,-SUMIFS(Batch_Raw!$O$2:$O${bat_last},Batch_Raw!${mk_l}$2:${mk_l}${bat_last},B{er},Batch_Raw!$R$2:$R${bat_last},F{er},Batch_Raw!$W$2:$W${bat_last},"WIP Issue")-SUMIFS(Batch_Raw!$O$2:$O${bat_last},Batch_Raw!${mk_l}$2:${mk_l}${bat_last},B{er},Batch_Raw!$R$2:$R${bat_last},F{er},Batch_Raw!$W$2:$W${bat_last},"WIP Return"))', f_num, _num(row[10]))
        ws_sc.write_formula(r, 12, f"=IF('Control Tower'!$K$5>0,L{er}/'Control Tower'!$K$5,0)", f_num, _num(row[11]))
        ws_sc.write_formula(r, 13, f'=IF(M{er}>0,I{er}/M{er},"")', f_num, "" if pd.isna(row[12]) else _num(row[12]))
        ws_sc.write_formula(r, 14, f'=IF(M{er}>0,(I{er}+J{er}+K{er})/M{er},"")', f_num, "" if pd.isna(row[13]) else _num(row[13]))
        ws_sc.write_formula(r, 15, f'=IF(AND(M{er}>0,OR(D{er}="RM",D{er}="PM")),MAX(0,ROUNDUP(\'Control Tower\'!$G$5*M{er}-I{er}-J{er}-K{er},0)),0)', f_int, int(_num(row[14])))
        ws_sc.write_formula(r, 16, f"=SUMIFS(OnHand_P31!$L$3:$L${p31_last},OnHand_P31!$R$3:$R${p31_last},B{er})+SUMIFS(OnHand_PB0!$L$3:$L${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{er})", f_num, _num(row[15]))
        ws_sc.write_formula(r, 17, f'=IF(M{er}>0,IF(I{er}<=0,"STOCK-OUT",IF(N{er}<=\'Control Tower\'!$C$5,"CRITICAL",IF(N{er}<=\'Control Tower\'!$E$5,"LOW",IF(N{er}<=\'Control Tower\'!$I$5,"OK","EXCESS")))),IF(I{er}>0,"NO USE",IF(K{er}>0,"ON ORDER","NIL")))', f_code, str(row[16]))
    sc_last = max(4, 3 + len(sc))
    for lbl, bg, fg in [("STOCK-OUT", "#FEE2E2", "#991B1B"), ("CRITICAL", "#FFEDD5", "#9A3412"), ("LOW", "#FEF9C3", "#854D0E"), ("OK", "#DCFCE7", "#166534"), ("EXCESS", "#DBEAFE", "#1E40AF")]:
        ws_sc.conditional_format(3, 17, sc_last - 1, 17, {"type": "cell", "criteria": "==", "value": f'"{lbl}"', "format": wb.add_format({"bg_color": bg, "font_color": fg, "bold": True})})
    ws_sc.conditional_format(3, 3, sc_last - 1, 4, {"type": "cell", "criteria": "==", "value": '"Unknown"', "format": wb.add_format({"bg_color": "#FEF3C7", "font_color": "#92400E", "bold": True})})
    ws_sc.set_column(0, 0, 5); ws_sc.set_column(1, 1, 14); ws_sc.set_column(2, 2, 36); ws_sc.set_column(3, 3, 11); ws_sc.set_column(4, 4, 21); ws_sc.set_column(5, 5, 8); ws_sc.set_column(6, 17, 14)
    ws_sc.freeze_panes(3, 3); ws_sc.autofilter(2, 0, sc_last - 1, 17)
    if not unknown_audit.empty:
        au_r = sc_last + 2
        ws_sc.merge_range(au_r, 0, au_r, 17, f"UNMAPPED / UNKNOWN ITEMS — ANALYZED SEPARATELY ({len(unknown_audit)} items not in Item_Master)", f_sec)
        for c, h in enumerate(["#", "Item code", "Item name", "Category", "Sub-category", "Unit", "Stock P31", "Stock PB0", "Total stock", "In transit", "ISO pending", "Used in period", "Daily use", "Cover (days)", "Cover incl. incoming", "Suggested order", "Book value (BDT)", "Status"]):
            ws_sc.write(au_r + 1, c, h, f_hdr)
        for j, urow in enumerate(unknown_audit.itertuples(index=False)):
            ur = au_r + 2 + j; uer = ur + 1
            ws_sc.write_number(ur, 0, j + 1, f_int); ws_sc.write_string(ur, 1, str(urow[0]), f_code); ws_sc.write_string(ur, 2, str(urow[1]), f_txt)
            ws_sc.write_formula(ur, 3, f'=IFERROR(INDEX(Item_Master!$D$2:$D${mst_last},MATCH(B{uer},Item_Master!$B$2:$B${mst_last},0)),"Unknown")', f_code, "Unknown")
            ws_sc.write_formula(ur, 4, f'=IFERROR(INDEX(Item_Master!$E$2:$E${mst_last},MATCH(B{uer},Item_Master!$B$2:$B${mst_last},0)),"Unknown")', f_code, "Unknown")
            ws_sc.write_string(ur, 5, str(urow[4]), f_code)
            ws_sc.write_formula(ur, 6, f"=SUMIFS(OnHand_P31!$G$3:$G${p31_last},OnHand_P31!$R$3:$R${p31_last},B{uer})", f_num, _num(urow[5]))
            ws_sc.write_formula(ur, 7, f"=SUMIFS(OnHand_PB0!$G$3:$G${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{uer})", f_num, _num(urow[6]))
            ws_sc.write_formula(ur, 8, f"=G{uer}+H{uer}", f_num, _num(urow[7]))
            ws_sc.write_formula(ur, 9, f"=SUMIFS(OnHand_P31!$H$3:$H${p31_last},OnHand_P31!$R$3:$R${p31_last},B{uer})+SUMIFS(OnHand_PB0!$H$3:$H${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{uer})", f_num, _num(urow[8]))
            ws_sc.write_formula(ur, 10, f"=SUMIFS(Receiving_Raw!$AA$2:$AA${rec_last},Receiving_Raw!$W$2:$W${rec_last},B{uer})", f_num, _num(urow[9]))
            ws_sc.write_formula(ur, 11, f'=MAX(0,-SUMIFS(Batch_Raw!$O$2:$O${bat_last},Batch_Raw!${mk_l}$2:${mk_l}${bat_last},B{uer},Batch_Raw!$R$2:$R${bat_last},F{uer},Batch_Raw!$W$2:$W${bat_last},"WIP Issue")-SUMIFS(Batch_Raw!$O$2:$O${bat_last},Batch_Raw!${mk_l}$2:${mk_l}${bat_last},B{uer},Batch_Raw!$R$2:$R${bat_last},F{uer},Batch_Raw!$W$2:$W${bat_last},"WIP Return"))', f_num, _num(urow[10]))
            ws_sc.write_formula(ur, 12, f"=IF('Control Tower'!$K$5>0,L{uer}/'Control Tower'!$K$5,0)", f_num, _num(urow[11]))
            ws_sc.write_string(ur, 13, "", f_code); ws_sc.write_string(ur, 14, "", f_code); ws_sc.write_number(ur, 15, 0, f_int)
            ws_sc.write_formula(ur, 16, f"=SUMIFS(OnHand_P31!$L$3:$L${p31_last},OnHand_P31!$R$3:$R${p31_last},B{uer})+SUMIFS(OnHand_PB0!$L$3:$L${pb0_last},OnHand_PB0!$R$3:$R${pb0_last},B{uer})", f_num, _num(urow[15]))
            ws_sc.write_string(ur, 17, "UNMAPPED", f_code)

    # 6. Chase List
    ws_ch.write(0, 0, "CHASE LIST — Open ISO lines not yet delivered, oldest first", f_title)
    for c, h in enumerate(["#", "Requested on", "Age (days)", "Org", "Category", "Sub-category", "Item code", "Description", "Required", "Delivered", "Pending", "Order number", "Cause noted", "Item status now"]):
        ws_ch.write(2, c, h, f_hdr)
    for i, row in enumerate(ch.itertuples(index=False)):
        r = 3 + i; er = r + 1
        ws_ch.write_number(r, 0, i + 1, f_int)
        dt_v = _excel_date(row[0])
        if dt_v: ws_ch.write_datetime(r, 1, dt_v, f_dt)
        else: ws_ch.write_string(r, 1, "-", f_code)
        ws_ch.write_formula(r, 2, f"=IF(ISNUMBER(B{er}),'Control Tower'!$M$5-B{er},0)", f_int, int(_num(row[1])))
        ws_ch.write_string(r, 3, str(row[2]), f_code)
        ws_ch.write_formula(r, 4, f'=IFERROR(INDEX(Item_Master!$D$2:$D${mst_last},MATCH(G{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown")', f_code, str(row[3]))
        ws_ch.write_formula(r, 5, f'=IFERROR(INDEX(Item_Master!$E$2:$E${mst_last},MATCH(G{er},Item_Master!$B$2:$B${mst_last},0)),"Unknown")', f_code, str(row[4]))
        ws_ch.write_string(r, 6, str(row[5]), f_code); ws_ch.write_string(r, 7, str(row[6]), f_txt)
        ws_ch.write_number(r, 8, _num(row[7]), f_num); ws_ch.write_number(r, 9, _num(row[8]), f_num)
        ws_ch.write_formula(r, 10, f"=MAX(0,I{er}-J{er})", f_num, _num(row[9]))
        ws_ch.write_string(r, 11, str(row[10]), f_code); ws_ch.write_string(r, 12, str(row[11]), f_txt)
        ws_ch.write_formula(r, 13, f'=IFERROR(INDEX(\'Stock Cover\'!$R$4:$R${sc_last},MATCH(G{er},\'Stock Cover\'!$B$4:$B${sc_last},0)),"")', f_code, str(row[12]))
    ch_last = max(4, 3 + len(ch))
    ws_ch.set_column(0, 0, 5); ws_ch.set_column(1, 6, 14); ws_ch.set_column(7, 7, 35); ws_ch.set_column(8, 13, 14); ws_ch.freeze_panes(3, 0); ws_ch.autofilter(2, 0, ch_last - 1, 13)

    # 7. Idle Stock
    ws_id.write(0, 0, "IDLE STOCK — On hand with zero issue in period, highest value first", f_title)
    for c, h in enumerate(["#", "Item code", "Item name", "Category", "Sub-category", "Unit", "Stock", "Book value (BDT)", "Share of idle value"]):
        ws_id.write(2, c, h, f_hdr)
    id_last = max(4, 3 + len(idle))
    for i, row in enumerate(idle.itertuples(index=False)):
        r = 3 + i; er = r + 1
        ws_id.write_number(r, 0, i + 1, f_int); ws_id.write_string(r, 1, str(row[0]), f_code); ws_id.write_string(r, 2, str(row[1]), f_txt)
        ws_id.write_string(r, 3, str(row[2]), f_code); ws_id.write_string(r, 4, str(row[3]), f_code); ws_id.write_string(r, 5, str(row[4]), f_code)
        ws_id.write_number(r, 6, _num(row[5]), f_num); ws_id.write_number(r, 7, _num(row[6]), f_num)
        ws_id.write_formula(r, 8, f"=IFERROR(H{er}/SUM($H$4:$H${id_last}),0)", f_pct, _num(row[7]) / 100.0)
    ws_id.set_column(0, 0, 5); ws_id.set_column(1, 1, 14); ws_id.set_column(2, 2, 36); ws_id.set_column(3, 4, 18); ws_id.set_column(5, 8, 15); ws_id.freeze_panes(3, 0); ws_id.autofilter(2, 0, id_last - 1, 8)

    # 8. Daily Flow + Chart
    ws_df.write(0, 0, "DAILY FLOW — Raw Material (KG): Receiving vs. Batch Consumption", f_title)
    for c, h in enumerate(["Date", "Required (KG)", "Delivered (KG)", "Pending (KG)", "Consumed (KG)", "Net (Delivered - Consumed)"]):
        ws_df.write(2, c, h, f_hdr)
    for i, row in enumerate(dflow.itertuples(index=False)):
        r = 3 + i; er = r + 1
        dt_v = _excel_date(row[0])
        if dt_v: ws_df.write_datetime(r, 0, dt_v, f_dt)
        else: ws_df.write_string(r, 0, str(row[0]), f_code)
        ws_df.write_formula(r, 1, f'=SUMIFS(Receiving_Raw!$K$2:$K${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},A{er},Receiving_Raw!$X$2:$X${rec_last},"RM")', f_num, _num(row[1]))
        ws_df.write_formula(r, 2, f'=SUMIFS(Receiving_Raw!$L$2:$L${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},A{er},Receiving_Raw!$X$2:$X${rec_last},"RM")', f_num, _num(row[2]))
        ws_df.write_formula(r, 3, f'=SUMIFS(Receiving_Raw!$AA$2:$AA${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},A{er},Receiving_Raw!$X$2:$X${rec_last},"RM")', f_num, _num(row[3]))
        ws_df.write_formula(r, 4, f'=MAX(0,-SUMIFS(Batch_Raw!$O$2:$O${bat_last},Batch_Raw!${day_l}$2:${day_l}${bat_last},A{er},Batch_Raw!$R$2:$R${bat_last},"KG",Batch_Raw!${cat_l}$2:${cat_l}${bat_last},"RM",Batch_Raw!$W$2:$W${bat_last},"WIP Issue")-SUMIFS(Batch_Raw!$O$2:$O${bat_last},Batch_Raw!${day_l}$2:${day_l}${bat_last},A{er},Batch_Raw!$R$2:$R${bat_last},"KG",Batch_Raw!${cat_l}$2:${cat_l}${bat_last},"RM",Batch_Raw!$W$2:$W${bat_last},"WIP Return"))', f_num, _num(row[4]))
        ws_df.write_formula(r, 5, f"=C{er}-E{er}", f_num, _num(row[5]))
    df_last = max(4, 3 + len(dflow))
    ws_df.set_column(0, 5, 18); ws_df.freeze_panes(3, 0)
    if len(dflow) > 0:
        c_df = wb.add_chart({"type": "column"})
        c_df.add_series({"name": "Delivered (KG)", "categories": ["Daily Flow", 3, 0, df_last - 1, 0], "values": ["Daily Flow", 3, 2, df_last - 1, 2], "data_labels": {"value": True}, "fill": {"color": "#2563EB"}})
        c_df.add_series({"name": "Consumed (KG)", "categories": ["Daily Flow", 3, 0, df_last - 1, 0], "values": ["Daily Flow", 3, 4, df_last - 1, 4], "data_labels": {"value": True}, "fill": {"color": "#F97316"}})
        c_df.set_title({"name": "Daily RM Delivered vs. Batch Consumed (KG)"}); c_df.set_size({"width": 720, "height": 340})
        ws_df.insert_chart(2, 7, c_df)

    # 9. Control Tower
    ws_ct.write(0, 1, "PLASTIC-3 RM & PM SUPPLY CONTROL TOWER", f_title)
    ws_ct.write(1, 1, f"Period: {ct['Period']}   |   {ct.get('On-Hand Banner') or 'P31 + PB0'}   |   Note: {len(unknown_audit)} unmapped item(s) analyzed separately on Stock Cover", f_sub)
    ws_ct.merge_range(3, 1, 3, 12, "SETTINGS — Edit Yellow Cells to Recalculate Workbook Live", f_sec)
    ws_ct.write(4, 1, "Critical <= days", f_lbl); ws_ct.write_number(4, 2, crit_d, f_yel)
    ws_ct.write(4, 3, "Low <= days", f_lbl); ws_ct.write_number(4, 4, low_d, f_yel)
    ws_ct.write(4, 5, "Target days", f_lbl); ws_ct.write_number(4, 6, targ_d, f_yel)
    ws_ct.write(4, 7, "Excess > days", f_lbl); ws_ct.write_number(4, 8, exc_d, f_yel)
    ws_ct.write(4, 9, "Period days", f_lbl); ws_ct.write_number(4, 10, period_days, f_yel)
    ws_ct.write(4, 11, "As-Of Date", f_lbl); ws_ct.write_datetime(4, 12, as_of_dt, f_yel_dt)
    for rb, kpis in [
        (6, [
            (1, 3, "RM STOCK ON HAND (TON)", f'=SUMIFS(\'Stock Cover\'!$I$4:$I${sc_last},\'Stock Cover\'!$D$4:$D${sc_last},"RM")/1000', ct["RM Stock On Hand (TON)"], f_kpi_val),
            (4, 6, "RM USED PER DAY (TON)", f'=SUMIFS(\'Stock Cover\'!$M$4:$M${sc_last},\'Stock Cover\'!$D$4:$D${sc_last},"RM")/1000', ct["RM Used / Day (TON)"], f_kpi_val),
            (7, 9, "RM OUT OR CRITICAL", f'=COUNTIFS(\'Stock Cover\'!$R$4:$R${sc_last},"STOCK-OUT",\'Stock Cover\'!$D$4:$D${sc_last},"RM")+COUNTIFS(\'Stock Cover\'!$R$4:$R${sc_last},"CRITICAL",\'Stock Cover\'!$D$4:$D${sc_last},"RM")', ct["RM Stock-Out"] + ct["RM Critical"], f_kpi_int),
            (10, 12, "PM OUT OR CRITICAL", f'=COUNTIFS(\'Stock Cover\'!$R$4:$R${sc_last},"STOCK-OUT",\'Stock Cover\'!$D$4:$D${sc_last},"PM")+COUNTIFS(\'Stock Cover\'!$R$4:$R${sc_last},"CRITICAL",\'Stock Cover\'!$D$4:$D${sc_last},"PM")', ct["PM Stock-Out"] + ct["PM Critical"], f_kpi_int),
        ]),
        (9, [
            (1, 3, "RM ISO PENDING (TON)", f'=SUMIFS(Receiving_Raw!$AA$2:$AA${rec_last},Receiving_Raw!$X$2:$X${rec_last},"RM")/1000', ct["RM ISO Pending (TON)"], f_kpi_val),
            (4, 6, "PM ISO PENDING (PCS)", f'=SUMIFS(Receiving_Raw!$AA$2:$AA${rec_last},Receiving_Raw!$X$2:$X${rec_last},"PM")', ct["PM ISO Pending (PCS)"], f_kpi_int),
            (7, 9, "IDLE STOCK VALUE (BDT MN)", f"=SUM('Idle Stock'!$H$4:$H${id_last})/1000000", ct["Idle Stock Value (BDT MN)"], f_kpi_val),
            (10, 12, "EXCESS COVER (BDT MN)", f'=SUMIFS(\'Stock Cover\'!$Q$4:$Q${sc_last},\'Stock Cover\'!$R$4:$R${sc_last},"EXCESS")/1000000', ct["Excess Cover (BDT MN)"], f_kpi_val),
        ]),
    ]:
        for c1, c2, lbl, frm, val, fmt_v in kpis:
            ws_ct.merge_range(rb, c1, rb, c2, lbl, f_kpi_lbl); ws_ct.merge_range(rb + 1, c1, rb + 1, c2, "", fmt_v); ws_ct.write_formula(rb + 1, c1, frm, fmt_v, val)
    ws_ct.merge_range(12, 1, 12, 11, "1. ORDER / EXPEDITE NOW — RM Running Out (Linked to Stock Cover)", f_sec)
    for ic, h in enumerate(["Item Code", "Item Name", "Category", "Sub-category", "Stock", "Daily Use", "Cover (d)", "In Transit", "ISO Pending", "Suggested Order", "Status"], start=1):
        ws_ct.write(13, ic, h, f_hdr)
    rm_r = sc[(sc["Category"] == "RM") & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])].head(15) if not sc.empty else pd.DataFrame()
    for i, r_sc in enumerate(rm_r.index.tolist()):
        rr = 14 + i; s_er = 4 + r_sc
        ws_ct.write_formula(rr, 1, f"='Stock Cover'!B{s_er}", f_code, str(sc.loc[r_sc, "Item code"]))
        ws_ct.write_formula(rr, 2, f"='Stock Cover'!C{s_er}", f_txt, str(sc.loc[r_sc, "Item name"]))
        ws_ct.write_formula(rr, 3, f"='Stock Cover'!D{s_er}", f_code, str(sc.loc[r_sc, "Category"]))
        ws_ct.write_formula(rr, 4, f"='Stock Cover'!E{s_er}", f_code, str(sc.loc[r_sc, "Sub-category"]))
        ws_ct.write_formula(rr, 5, f"='Stock Cover'!I{s_er}", f_num, _num(sc.loc[r_sc, "Total stock"]))
        ws_ct.write_formula(rr, 6, f"='Stock Cover'!M{s_er}", f_num, _num(sc.loc[r_sc, "Daily use"]))
        ws_ct.write_formula(rr, 7, f"='Stock Cover'!N{s_er}", f_num, "" if pd.isna(sc.loc[r_sc, "Cover (days)"]) else _num(sc.loc[r_sc, "Cover (days)"]))
        ws_ct.write_formula(rr, 8, f"='Stock Cover'!J{s_er}", f_num, _num(sc.loc[r_sc, "In transit"]))
        ws_ct.write_formula(rr, 9, f"='Stock Cover'!K{s_er}", f_num, _num(sc.loc[r_sc, "ISO pending"]))
        ws_ct.write_formula(rr, 10, f"='Stock Cover'!P{s_er}", f_int, int(_num(sc.loc[r_sc, "Suggested order"])))
        ws_ct.write_formula(rr, 11, f"='Stock Cover'!R{s_er}", f_code, str(sc.loc[r_sc, "Status"]))
    ws_ct.set_column(0, 0, 3); ws_ct.set_column(1, 1, 14); ws_ct.set_column(2, 2, 34); ws_ct.set_column(3, 4, 17); ws_ct.set_column(5, 12, 13)

    # 10. Summary Tab + 5 Native Charts
    ws_sum.write(0, 1, "RAW MATERIAL & MASTER BATCH RECEIVING & ON-HAND SUMMARY DASHBOARD", f_title)
    ws_sum.write(1, 1, f"Period: {ct['Period']}   |   Driven by exact Category & Sub-category SUMIFS from native tabs", f_sub)
    ws_sum.write(3, 1, "Selected Date:", f_lbl); ws_sum.write_datetime(3, 2, sel_date, f_yel_dt)
    ws_sum.write(3, 4, "As-Of Date:", f_lbl); ws_sum.write_datetime(3, 5, as_of_dt, f_yel_dt)
    ws_sum.merge_range(5, 1, 5, 6, "1. RM RECEIVING SUMMARY BY SUB-CATEGORY (SELECTED DATE + MTD)", f_sec)
    for ic, h in enumerate(["RM Sub-category", "Selected Date (KG)", "MTD Required (KG)", "MTD Delivered (KG)", "MTD Pending (KG)", "UOM"], start=1): ws_sum.write(6, ic, h, f_hdr)
    td = tmr = tmd = tmp = 0.0
    for ri, sn in enumerate(["Resin / Virgin RM", "MB", "Chips / Crush / Scrap", "Filler"]):
        r = 7 + ri
        if not raw_rec_c.empty:
            ms = (raw_rec_c["category"] == "RM") & (raw_rec_c["sub_category"] == sn)
            dr = float(raw_rec_c[ms & (raw_rec_c["need_by"] == pd.Timestamp(sel_date))]["required"].sum())
            mr = float(raw_rec_c[ms & (raw_rec_c["need_by"] <= pd.Timestamp(as_of_dt))]["required"].sum())
            md = float(raw_rec_c[ms & (raw_rec_c["need_by"] <= pd.Timestamp(as_of_dt))]["delivered"].sum())
            mp = float(raw_rec_c[ms & (raw_rec_c["need_by"] <= pd.Timestamp(as_of_dt))]["pending"].sum())
        else: dr = mr = md = mp = 0.0
        td += dr; tmr += mr; tmd += md; tmp += mp
        ws_sum.write_string(r, 1, sn, f_txt)
        ws_sum.write_formula(r, 2, f'=SUMIFS(Receiving_Raw!$K$2:$K${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},$C$4,Receiving_Raw!$X$2:$X${rec_last},"RM",Receiving_Raw!$Y$2:$Y${rec_last},"{sn}")', f_num, dr)
        ws_sum.write_formula(r, 3, f'=SUMIFS(Receiving_Raw!$K$2:$K${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},"<="&$F$4,Receiving_Raw!$X$2:$X${rec_last},"RM",Receiving_Raw!$Y$2:$Y${rec_last},"{sn}")', f_num, mr)
        ws_sum.write_formula(r, 4, f'=SUMIFS(Receiving_Raw!$L$2:$L${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},"<="&$F$4,Receiving_Raw!$X$2:$X${rec_last},"RM",Receiving_Raw!$Y$2:$Y${rec_last},"{sn}")', f_num, md)
        ws_sum.write_formula(r, 5, f'=SUMIFS(Receiving_Raw!$AA$2:$AA${rec_last},Receiving_Raw!$Z$2:$Z${rec_last},"<="&$F$4,Receiving_Raw!$X$2:$X${rec_last},"RM",Receiving_Raw!$Y$2:$Y${rec_last},"{sn}")', f_num, mp)
        ws_sum.write_string(r, 6, "KG", f_code)
    ws_sum.write_string(11, 1, "Total RM", f_tot_lbl)
    for ci, cl, cv in [(2, "C", td), (3, "D", tmr), (4, "E", tmd), (5, "F", tmp)]: ws_sum.write_formula(11, ci, f"=SUM({cl}8:{cl}11)", f_tot, cv)
    ws_sum.write_string(11, 6, "KG", f_tot_lbl)

    def write_top_rec(sr: int, title: str, df_sub: pd.DataFrame, cr: int, color: str):
        ws_sum.merge_range(sr, 1, sr, 6, title, f_sec)
        for ic, h in enumerate(["Rank", "Item Code", "Item Description", "Sub-category", "Selected Date (KG)", "Period R.Qty (KG)"], start=1): ws_sum.write(sr + 1, ic, h, f_hdr)
        st_r = sr + 2
        for i, row in enumerate(df_sub.itertuples(index=False)):
            r = st_r + i; er = r + 1
            dv = float(raw_rec_c[(raw_rec_c["item_code"] == row.item_code) & (raw_rec_c["need_by"] == pd.Timestamp(sel_date))]["required"].sum())
            ws_sum.write_number(r, 1, i + 1, f_int); ws_sum.write_string(r, 2, str(row.item_code), f_code)
            ws_sum.write_string(r, 3, str(row.item_name), f_txt); ws_sum.write_string(r, 4, str(row.sub_category), f_code)
            ws_sum.write_formula(r, 5, f"=SUMIFS(Receiving_Raw!$K$2:$K${rec_last},Receiving_Raw!$W$2:$W${rec_last},C{er},Receiving_Raw!$Z$2:$Z${rec_last},$C$4)", f_num, dv)
            ws_sum.write_formula(r, 6, f"=SUMIFS(Receiving_Raw!$K$2:$K${rec_last},Receiving_Raw!$W$2:$W${rec_last},C{er})", f_num, float(row.required))
        if len(df_sub) > 0:
            ch_r = wb.add_chart({"type": "bar"})
            ch_r.add_series({"name": "Period R.Qty (KG)", "categories": ["Summary", st_r, 3, st_r + len(df_sub) - 1, 3], "values": ["Summary", st_r, 6, st_r + len(df_sub) - 1, 6], "data_labels": {"value": True}, "fill": {"color": color}})
            ch_r.set_title({"name": title}); ch_r.set_legend({"none": True}); ch_r.set_size({"width": 540, "height": 290})
            ws_sum.insert_chart(cr, 8, ch_r)

    top12 = raw_rec_c[raw_rec_c["category"] == "RM"].groupby(["item_code", "item_name", "sub_category"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(12) if not raw_rec_c.empty else pd.DataFrame()
    top10 = raw_rec_c[(raw_rec_c["category"] == "RM") & (raw_rec_c["sub_category"] == "MB")].groupby(["item_code", "item_name", "sub_category"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(10) if not raw_rec_c.empty else pd.DataFrame()
    write_top_rec(13, "2. TOP 12 HIGHEST RECEIVING RM ITEMS (KG)", top12, 5, "#2563EB")
    write_top_rec(29, "3. TOP 10 MASTER BATCH (MB) RECEIVING (KG)", top10, 22, "#7C3AED")

    def write_top20_oh(sr: int, title: str, df_c: pd.DataFrame, sref: str, lr: int, cr: int, color: str):
        ws_sum.merge_range(sr, 1, sr, 6, title, f_sec)
        for ic, h in enumerate(["Rank", "Item Code", "Item Description", "Sub-category", "Unit", "On Hand Qty (KG)"], start=1): ws_sum.write(sr + 1, ic, h, f_hdr)
        t20 = df_c[(df_c["category"] == "RM") & (df_c["unit"] == "KG")].groupby(["item_code", "item_name", "sub_category"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not df_c.empty else pd.DataFrame()
        st_r = sr + 2
        for i, row in enumerate(t20.itertuples(index=False)):
            r = st_r + i; er = r + 1
            ws_sum.write_number(r, 1, i + 1, f_int); ws_sum.write_string(r, 2, str(row.item_code), f_code)
            ws_sum.write_string(r, 3, str(row.item_name), f_txt); ws_sum.write_string(r, 4, str(row.sub_category), f_code); ws_sum.write_string(r, 5, "KG", f_code)
            ws_sum.write_formula(r, 6, f"=SUMIFS({sref}!$G$3:$G${lr},{sref}!$R$3:$R${lr},C{er})", f_num, float(row.on_hand_qty))
        if len(t20) > 0:
            ch_o = wb.add_chart({"type": "bar"})
            ch_o.add_series({"name": "On Hand (KG)", "categories": ["Summary", st_r, 3, st_r + len(t20) - 1, 3], "values": ["Summary", st_r, 6, st_r + len(t20) - 1, 6], "data_labels": {"value": True}, "fill": {"color": color}})
            ch_o.set_title({"name": title}); ch_o.set_legend({"none": True}); ch_o.set_size({"width": 540, "height": 380})
            ws_sum.insert_chart(cr, 8, ch_o)

    write_top20_oh(43, "4. ON HAND P31 — TOP 20 RM KILOGRAM ITEMS", raw_p31_c, "OnHand_P31", p31_last, 39, "#059669")
    write_top20_oh(67, "5. ON HAND PB0 — TOP 20 RM KILOGRAM ITEMS", raw_pb0_c, "OnHand_PB0", pb0_last, 60, "#0D9488")

    sec6 = 91
    ws_sum.merge_range(sec6, 1, sec6, 6, "6. ON HAND STOCK SUMMARY — P31 & PB0 (BY CATEGORY & SUB-CATEGORY)", f_sec)
    for ic, h in enumerate(["SL", "Metric", "Source", "Exact Rule", "UOM", "On Hand Qty"], start=1): ws_sum.write(sec6 + 1, ic, h, f_hdr)
    p31_rm_t = float(raw_p31_c[(raw_p31_c["category"] == "RM") & (raw_p31_c["unit"] == "KG")]["on_hand_qty"].sum()) / 1000.0 if not raw_p31_c.empty else 0.0
    pb0_rm_t = float(raw_pb0_c[(raw_pb0_c["category"] == "RM") & (raw_pb0_c["unit"] == "KG")]["on_hand_qty"].sum()) / 1000.0 if not raw_pb0_c.empty else 0.0
    p31_ctn = float(raw_p31_c[raw_p31_c["sub_category"] == "Carton"]["on_hand_qty"].sum()) if not raw_p31_c.empty else 0.0
    pb0_ctn = float(raw_pb0_c[raw_pb0_c["sub_category"] == "Carton"]["on_hand_qty"].sum()) if not raw_pb0_c.empty else 0.0
    pb0_poly = float(raw_pb0_c[(raw_pb0_c["sub_category"] == "Poly") & (raw_pb0_c["unit"] == "KG")]["on_hand_qty"].sum()) if not raw_pb0_c.empty else 0.0
    for i, (sl, mn, src, cond, uom, frm, val) in enumerate([
        (1, "P31-161-PF RM (Ton)", "OnHand_P31", "Category=RM, Unit=KG (/1000)", "Ton", f'=SUMIFS(OnHand_P31!$G$3:$G${p31_last},OnHand_P31!$S$3:$S${p31_last},"RM",OnHand_P31!$U$3:$U${p31_last},"KG")/1000', p31_rm_t),
        (2, "PB0-161-PF RM (Ton)", "OnHand_PB0", "Category=RM, Unit=KG (/1000)", "Ton", f'=SUMIFS(OnHand_PB0!$G$3:$G${pb0_last},OnHand_PB0!$S$3:$S${pb0_last},"RM",OnHand_PB0!$U$3:$U${pb0_last},"KG")/1000', pb0_rm_t),
        (3, "P31-161-PF Carton (Pcs)", "OnHand_P31", "Sub-category=Carton", "Pcs", f'=SUMIFS(OnHand_P31!$G$3:$G${p31_last},OnHand_P31!$T$3:$T${p31_last},"Carton")', p31_ctn),
        (4, "PB0-161-PF Carton (Pcs)", "OnHand_PB0", "Sub-category=Carton", "Pcs", f'=SUMIFS(OnHand_PB0!$G$3:$G${pb0_last},OnHand_PB0!$T$3:$T${pb0_last},"Carton")', pb0_ctn),
        (5, "PB0-161-PF Poly (KG)", "OnHand_PB0", "Sub-category=Poly, Unit=KG", "KG", f'=SUMIFS(OnHand_PB0!$G$3:$G${pb0_last},OnHand_PB0!$T$3:$T${pb0_last},"Poly",OnHand_PB0!$U$3:$U${pb0_last},"KG")', pb0_poly),
    ]):
        r = sec6 + 2 + i
        ws_sum.write_number(r, 1, sl, f_int); ws_sum.write_string(r, 2, mn, f_txt); ws_sum.write_string(r, 3, src, f_code)
        ws_sum.write_string(r, 4, cond, f_txt); ws_sum.write_string(r, 5, uom, f_code); ws_sum.write_formula(r, 6, frm, f_num, val)
    c_s6 = wb.add_chart({"type": "column"})
    c_s6.add_series({"name": "On Hand Stock", "categories": ["Summary", sec6 + 2, 2, sec6 + 6, 2], "values": ["Summary", sec6 + 2, 6, sec6 + 6, 6], "data_labels": {"value": True}, "fill": {"color": "#0284C7"}})
    c_s6.set_title({"name": "On Hand Stock Summary — P31 & PB0"}); c_s6.set_legend({"none": True}); c_s6.set_size({"width": 540, "height": 280})
    ws_sum.insert_chart(81, 8, c_s6)
    ws_sum.set_column(0, 0, 3); ws_sum.set_column(1, 1, 22); ws_sum.set_column(2, 2, 18); ws_sum.set_column(3, 3, 34); ws_sum.set_column(4, 6, 18)

    wb.close()
    buf.seek(0)
    return buf.getvalue()
