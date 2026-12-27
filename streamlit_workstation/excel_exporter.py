from __future__ import annotations

import io
from datetime import date, datetime
import pandas as pd
import xlsxwriter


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


def _num(val) -> float:
    try:
        v = float(val)
        return 0.0 if pd.isna(v) else v
    except Exception:
        return 0.0


def build_formula_workbook(reconciled: dict[str, object]) -> bytes:
    """Builds a 10-sheet formula-intact .xlsx workbook with 6 native Excel charts."""
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "nan_inf_to_errors": True})

    f_title = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0F172A"})
    f_sub = wb.add_format({"italic": True, "font_size": 9, "font_color": "#475569"})
    f_sec = wb.add_format({"bold": True, "font_size": 11, "bg_color": "#1E293B", "font_color": "#FFFFFF", "indent": 1})
    f_hdr = wb.add_format({"bold": True, "bg_color": "#E2E8F0", "font_color": "#0F172A", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    f_lbl = wb.add_format({"bold": True, "bg_color": "#F8FAFC", "border": 1})
    f_yel = wb.add_format({"bold": True, "bg_color": "#FEF08A", "border": 1, "align": "center"})
    f_yel_dt = wb.add_format({"bold": True, "bg_color": "#FEF08A", "border": 1, "align": "center", "num_format": "dd-mmm-yyyy"})
    f_txt = wb.add_format({"border": 1})
    f_code = wb.add_format({"border": 1, "align": "center"})
    f_num = wb.add_format({"border": 1, "num_format": "#,##0.00"})
    f_int = wb.add_format({"border": 1, "num_format": "#,##0"})
    f_pct = wb.add_format({"border": 1, "num_format": "0.0%"})
    f_dt = wb.add_format({"border": 1, "num_format": "dd-mmm-yyyy", "align": "center"})
    f_tot = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1, "num_format": "#,##0.00"})
    f_tot_lbl = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1})
    f_kpi_lbl = wb.add_format({"bold": True, "font_size": 9, "bg_color": "#EFF6FF", "font_color": "#1E3A8A", "border": 1, "align": "center"})
    f_kpi_val = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#FFFFFF", "font_color": "#0F172A", "border": 1, "align": "center", "num_format": "#,##0.00"})
    f_kpi_int = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#FFFFFF", "font_color": "#0F172A", "border": 1, "align": "center", "num_format": "#,##0"})

    ct = reconciled["control_tower"]
    sc: pd.DataFrame = reconciled["stock_cover"]
    ch: pd.DataFrame = reconciled["chase_list"]
    idle: pd.DataFrame = reconciled["idle_stock"]
    dflow: pd.DataFrame = reconciled["daily_flow"]
    meta = reconciled.get("meta", {})
    raw_p31: pd.DataFrame = reconciled.get("raw_oh_p31", pd.DataFrame())
    raw_pb0: pd.DataFrame = reconciled.get("raw_oh_pb0", pd.DataFrame())
    raw_rec: pd.DataFrame = reconciled.get("raw_receiving", pd.DataFrame())
    raw_bat: pd.DataFrame = reconciled.get("raw_batch_use", pd.DataFrame())

    crit_d = int(meta.get("critical_days", 7))
    low_d = int(meta.get("low_days", 15))
    targ_d = int(meta.get("target_days", 30))
    exc_d = int(meta.get("excess_days", 90))
    period_days = int(meta.get("period_days", 26))
    data_end = _excel_date(meta.get("data_end")) or datetime.today()
    as_of_dt = _excel_date(meta.get("as_of_date")) or data_end
    sel_date = _excel_date(meta.get("selected_date")) or data_end

    ws_sum = wb.add_worksheet("Summary")
    ws_ct = wb.add_worksheet("Control Tower")
    ws_sc = wb.add_worksheet("Stock Cover")
    ws_ch = wb.add_worksheet("Chase List")
    ws_id = wb.add_worksheet("Idle Stock")
    ws_df = wb.add_worksheet("Daily Flow")
    ws_p31 = wb.add_worksheet("Raw_OnHand_P31")
    ws_pb0 = wb.add_worksheet("Raw_OnHand_PB0")
    ws_rec = wb.add_worksheet("Raw_Receiving")
    ws_bat = wb.add_worksheet("Raw_Batch_USE")

    # 1. Raw On-Hand tabs
    oh_headers = ["Item Code", "Item Name", "ERP Category", "Group", "Unit", "On Hand Qty", "In Transit + RT", "Book Value (BDT)"]
    for ws_raw, df_raw in [(ws_p31, raw_p31), (ws_pb0, raw_pb0)]:
        for c, h in enumerate(oh_headers):
            ws_raw.write(0, c, h, f_hdr)
        for r_idx, row in enumerate(df_raw.itertuples(index=False), start=1):
            ws_raw.write_string(r_idx, 0, str(getattr(row, "item_code", "")))
            ws_raw.write_string(r_idx, 1, str(getattr(row, "item_name", "")))
            ws_raw.write_string(r_idx, 2, str(getattr(row, "erp_category", "")))
            ws_raw.write_string(r_idx, 3, str(getattr(row, "group", "")))
            ws_raw.write_string(r_idx, 4, str(getattr(row, "unit", "")))
            ws_raw.write_number(r_idx, 5, _num(getattr(row, "on_hand_qty", 0.0)), f_num)
            ws_raw.write_number(r_idx, 6, _num(getattr(row, "in_transit_qty", 0.0)), f_num)
            ws_raw.write_number(r_idx, 7, _num(getattr(row, "book_value", 0.0)), f_num)
        ws_raw.set_column(0, 0, 14); ws_raw.set_column(1, 2, 34); ws_raw.set_column(3, 7, 15)
        ws_raw.freeze_panes(1, 0)
    p31_last = max(2, len(raw_p31) + 1)
    pb0_last = max(2, len(raw_pb0) + 1)

    # 2. Raw Receiving tab
    rec_headers = ["Need-By Date", "Item Code", "Item Description", "Group", "Unit", "Org", "Required Qty", "Delivered Qty", "Pending Qty", "Order Number", "Cause / Status"]
    for c, h in enumerate(rec_headers):
        ws_rec.write(0, c, h, f_hdr)
    for r_idx, row in enumerate(raw_rec.itertuples(index=False), start=1):
        dt_val = _excel_date(getattr(row, "need_by", None))
        if dt_val: ws_rec.write_datetime(r_idx, 0, dt_val, f_dt)
        else: ws_rec.write_string(r_idx, 0, "")
        ws_rec.write_string(r_idx, 1, str(getattr(row, "item_code", "")))
        ws_rec.write_string(r_idx, 2, str(getattr(row, "item_name", "")))
        ws_rec.write_string(r_idx, 3, str(getattr(row, "group", "")))
        ws_rec.write_string(r_idx, 4, str(getattr(row, "unit", "")))
        ws_rec.write_string(r_idx, 5, str(getattr(row, "org", "")))
        ws_rec.write_number(r_idx, 6, _num(getattr(row, "required", 0.0)), f_num)
        ws_rec.write_number(r_idx, 7, _num(getattr(row, "delivered", 0.0)), f_num)
        ws_rec.write_formula(r_idx, 8, f"=MAX(0,G{r_idx+1}-H{r_idx+1})", f_num, _num(getattr(row, "pending", 0.0)))
        ws_rec.write_string(r_idx, 9, str(getattr(row, "order_no", "")))
        ws_rec.write_string(r_idx, 10, str(getattr(row, "cause", "")))
    ws_rec.set_column(0, 1, 14); ws_rec.set_column(2, 2, 36); ws_rec.set_column(3, 10, 14)
    ws_rec.freeze_panes(1, 0)
    rec_last = max(2, len(raw_rec) + 1)

    # 3. Raw Batch USE tab
    bat_headers = ["Org", "Item Code", "Tx Type", "Tx Qty (Signed)", "Unit", "Tx Date", "Subinventory", "Group"]
    for c, h in enumerate(bat_headers):
        ws_bat.write(0, c, h, f_hdr)
    for r_idx, row in enumerate(raw_bat.itertuples(index=False), start=1):
        ws_bat.write_string(r_idx, 0, str(getattr(row, "org", "")))
        ws_bat.write_string(r_idx, 1, str(getattr(row, "item_code", "")))
        ws_bat.write_string(r_idx, 2, str(getattr(row, "tx_type", "")))
        ws_bat.write_number(r_idx, 3, _num(getattr(row, "tx_qty", 0.0)), f_num)
        ws_bat.write_string(r_idx, 4, str(getattr(row, "unit", "")))
        dt_val = _excel_date(getattr(row, "tx_date", None))
        if dt_val: ws_bat.write_datetime(r_idx, 5, dt_val, f_dt)
        else: ws_bat.write_string(r_idx, 5, "")
        ws_bat.write_string(r_idx, 6, str(getattr(row, "subinventory", "")))
        ws_bat.write_string(r_idx, 7, str(getattr(row, "group", "")))
    ws_bat.set_column(0, 7, 15)
    ws_bat.freeze_panes(1, 0)
    bat_last = max(2, len(raw_bat) + 1)

    # 4. Stock Cover (live formulas)
    ws_sc.write(0, 0, "STOCK COVER — RM and PM items, most urgent first (Live Formulas)", f_title)
    ws_sc.write(1, 0, "Edit yellow threshold cells on 'Control Tower' (C5, E5, G5, I5, K5) to recalculate dynamically.", f_sub)
    sc_headers = [
        "#", "Item code", "Item name", "Group", "Unit",
        "Stock P31", "Stock PB0", "Total stock", "In transit", "ISO pending",
        "Used in period", "Daily use", "Cover (days)", "Cover incl. incoming",
        "Suggested order", "Book value (BDT)", "Status",
    ]
    for c, h in enumerate(sc_headers):
        ws_sc.write(2, c, h, f_hdr)

    for i, row in enumerate(sc.itertuples(index=False)):
        r = 3 + i; er = r + 1
        ws_sc.write_number(r, 0, i + 1, f_int)
        ws_sc.write_string(r, 1, str(row[0]), f_code)
        ws_sc.write_string(r, 2, str(row[1]), f_txt)
        ws_sc.write_string(r, 3, str(row[2]), f_code)
        ws_sc.write_string(r, 4, str(row[3]), f_code)
        ws_sc.write_formula(r, 5, f"=SUMIFS(Raw_OnHand_P31!$F$2:$F${p31_last},Raw_OnHand_P31!$A$2:$A${p31_last},B{er})", f_num, _num(row[4]))
        ws_sc.write_formula(r, 6, f"=SUMIFS(Raw_OnHand_PB0!$F$2:$F${pb0_last},Raw_OnHand_PB0!$A$2:$A${pb0_last},B{er})", f_num, _num(row[5]))
        ws_sc.write_formula(r, 7, f"=F{er}+G{er}", f_num, _num(row[6]))
        ws_sc.write_formula(r, 8, f"=SUMIFS(Raw_OnHand_P31!$G$2:$G${p31_last},Raw_OnHand_P31!$A$2:$A${p31_last},B{er})+SUMIFS(Raw_OnHand_PB0!$G$2:$G${pb0_last},Raw_OnHand_PB0!$A$2:$A${pb0_last},B{er})", f_num, _num(row[7]))
        ws_sc.write_formula(r, 9, f"=SUMIFS(Raw_Receiving!$I$2:$I${rec_last},Raw_Receiving!$B$2:$B${rec_last},B{er})", f_num, _num(row[8]))
        ws_sc.write_formula(r, 10, f"=MAX(0,-SUMIFS(Raw_Batch_USE!$D$2:$D${bat_last},Raw_Batch_USE!$B$2:$B${bat_last},B{er},Raw_Batch_USE!$E$2:$E${bat_last},E{er}))", f_num, _num(row[9]))
        ws_sc.write_formula(r, 11, f"=IF('Control Tower'!$K$5>0,K{er}/'Control Tower'!$K$5,0)", f_num, _num(row[10]))
        cov_v = "" if pd.isna(row[11]) else _num(row[11])
        cov_i = "" if pd.isna(row[12]) else _num(row[12])
        ws_sc.write_formula(r, 12, f'=IF(L{er}>0,H{er}/L{er},"")', f_num, cov_v)
        ws_sc.write_formula(r, 13, f'=IF(L{er}>0,(H{er}+I{er}+J{er})/L{er},"")', f_num, cov_i)
        ws_sc.write_formula(r, 14, f'=IF(AND(L{er}>0,LEFT(D{er},2)="RM"),MAX(0,ROUNDUP(\'Control Tower\'!$G$5*L{er}-H{er}-I{er}-J{er},0)),0)', f_int, int(_num(row[13])))
        ws_sc.write_formula(r, 15, f"=SUMIFS(Raw_OnHand_P31!$H$2:$H${p31_last},Raw_OnHand_P31!$A$2:$A${p31_last},B{er})+SUMIFS(Raw_OnHand_PB0!$H$2:$H${pb0_last},Raw_OnHand_PB0!$A$2:$A${pb0_last},B{er})", f_num, _num(row[14]))
        ws_sc.write_formula(r, 16, f'=IF(L{er}>0,IF(H{er}<=0,"STOCK-OUT",IF(M{er}<=\'Control Tower\'!$C$5,"CRITICAL",IF(M{er}<=\'Control Tower\'!$E$5,"LOW",IF(M{er}<=\'Control Tower\'!$I$5,"OK","EXCESS")))),IF(H{er}>0,"NO USE",IF(J{er}>0,"ON ORDER","NIL")))', f_code, str(row[15]))

    sc_last = max(4, 3 + len(sc))
    for lbl, bg, fg in [("STOCK-OUT", "#FEE2E2", "#991B1B"), ("CRITICAL", "#FFEDD5", "#9A3412"), ("LOW", "#FEF9C3", "#854D0E"), ("OK", "#DCFCE7", "#166534"), ("EXCESS", "#DBEAFE", "#1E40AF")]:
        ws_sc.conditional_format(3, 16, sc_last - 1, 16, {"type": "cell", "criteria": "==", "value": f'"{lbl}"', "format": wb.add_format({"bg_color": bg, "font_color": fg, "bold": True})})
    ws_sc.set_column(0, 0, 5); ws_sc.set_column(1, 1, 14); ws_sc.set_column(2, 2, 38); ws_sc.set_column(3, 4, 10); ws_sc.set_column(5, 16, 14)
    ws_sc.freeze_panes(3, 3); ws_sc.autofilter(2, 0, sc_last - 1, 16)

    # 5. Chase List
    ws_ch.write(0, 0, "CHASE LIST — Open ISO lines not yet delivered, oldest first", f_title)
    ch_headers = ["#", "Need-by", "Age (days)", "Org", "Group", "Item code", "Description", "Required", "Delivered", "Pending", "Order number", "Cause noted", "Item status now"]
    for c, h in enumerate(ch_headers):
        ws_ch.write(2, c, h, f_hdr)
    for i, row in enumerate(ch.itertuples(index=False)):
        r = 3 + i; er = r + 1
        ws_ch.write_number(r, 0, i + 1, f_int)
        dt_v = _excel_date(row[0])
        if dt_v: ws_ch.write_datetime(r, 1, dt_v, f_dt)
        else: ws_ch.write_string(r, 1, "-", f_code)
        ws_ch.write_formula(r, 2, f"=IF(ISNUMBER(B{er}),'Control Tower'!$M$5-B{er},0)", f_int, int(_num(row[1])))
        ws_ch.write_string(r, 3, str(row[2]), f_code)
        ws_ch.write_string(r, 4, str(row[3]), f_code)
        ws_ch.write_string(r, 5, str(row[4]), f_code)
        ws_ch.write_string(r, 6, str(row[5]), f_txt)
        ws_ch.write_number(r, 7, _num(row[6]), f_num)
        ws_ch.write_number(r, 8, _num(row[7]), f_num)
        ws_ch.write_formula(r, 9, f"=MAX(0,H{er}-I{er})", f_num, _num(row[8]))
        ws_ch.write_string(r, 10, str(row[9]), f_code)
        ws_ch.write_string(r, 11, str(row[10]), f_txt)
        ws_ch.write_formula(r, 12, f'=IFERROR(INDEX(\'Stock Cover\'!$Q$4:$Q${sc_last},MATCH(F{er},\'Stock Cover\'!$B$4:$B${sc_last},0)),"")', f_code, str(row[11]))
    ch_last = max(4, 3 + len(ch))
    ws_ch.set_column(0, 0, 5); ws_ch.set_column(1, 5, 13); ws_ch.set_column(6, 6, 36); ws_ch.set_column(7, 12, 14)
    ws_ch.freeze_panes(3, 0); ws_ch.autofilter(2, 0, ch_last - 1, 12)

    # 6. Idle Stock
    ws_id.write(0, 0, "IDLE STOCK — On hand with zero issue in period, highest value first", f_title)
    for c, h in enumerate(["#", "Item code", "Item name", "Group", "Unit", "Stock", "Book value (BDT)", "Share of idle value"]):
        ws_id.write(2, c, h, f_hdr)
    id_last = max(4, 3 + len(idle))
    for i, row in enumerate(idle.itertuples(index=False)):
        r = 3 + i; er = r + 1
        ws_id.write_number(r, 0, i + 1, f_int)
        ws_id.write_string(r, 1, str(row[0]), f_code)
        ws_id.write_string(r, 2, str(row[1]), f_txt)
        ws_id.write_string(r, 3, str(row[2]), f_code)
        ws_id.write_string(r, 4, str(row[3]), f_code)
        ws_id.write_number(r, 5, _num(row[4]), f_num)
        ws_id.write_number(r, 6, _num(row[5]), f_num)
        ws_id.write_formula(r, 7, f"=IFERROR(G{er}/SUM($G$4:$G${id_last}),0)", f_pct, _num(row[6]) / 100.0)
    ws_id.set_column(0, 0, 5); ws_id.set_column(1, 1, 14); ws_id.set_column(2, 2, 38); ws_id.set_column(3, 7, 15)
    ws_id.freeze_panes(3, 0); ws_id.autofilter(2, 0, id_last - 1, 7)

    # 7. Daily Flow + Chart
    ws_df.write(0, 0, "DAILY FLOW — Raw Material (KG): Receiving vs. Batch Consumption", f_title)
    for c, h in enumerate(["Date", "Required (KG)", "Delivered (KG)", "Pending (KG)", "Consumed (KG)", "Net (Delivered - Consumed)"]):
        ws_df.write(2, c, h, f_hdr)
    for i, row in enumerate(dflow.itertuples(index=False)):
        r = 3 + i; er = r + 1
        dt_v = _excel_date(row[0])
        if dt_v: ws_df.write_datetime(r, 0, dt_v, f_dt)
        else: ws_df.write_string(r, 0, str(row[0]), f_code)
        ws_df.write_formula(r, 1, f'=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$A$2:$A${rec_last},A{er},Raw_Receiving!$D$2:$D${rec_last},"RM*")', f_num, _num(row[1]))
        ws_df.write_formula(r, 2, f'=SUMIFS(Raw_Receiving!$H$2:$H${rec_last},Raw_Receiving!$A$2:$A${rec_last},A{er},Raw_Receiving!$D$2:$D${rec_last},"RM*")', f_num, _num(row[2]))
        ws_df.write_formula(r, 3, f'=SUMIFS(Raw_Receiving!$I$2:$I${rec_last},Raw_Receiving!$A$2:$A${rec_last},A{er},Raw_Receiving!$D$2:$D${rec_last},"RM*")', f_num, _num(row[3]))
        ws_df.write_formula(r, 4, f'=MAX(0,-SUMIFS(Raw_Batch_USE!$D$2:$D${bat_last},Raw_Batch_USE!$F$2:$F${bat_last},A{er},Raw_Batch_USE!$E$2:$E${bat_last},"KG",Raw_Batch_USE!$H$2:$H${bat_last},"RM*"))', f_num, _num(row[4]))
        ws_df.write_formula(r, 5, f"=C{er}-E{er}", f_num, _num(row[5]))
    df_last = max(4, 3 + len(dflow))
    ws_df.set_column(0, 5, 18); ws_df.freeze_panes(3, 0)
    if len(dflow) > 0:
        c_df = wb.add_chart({"type": "column"})
        c_df.add_series({"name": "Delivered (KG)", "categories": ["Daily Flow", 3, 0, df_last - 1, 0], "values": ["Daily Flow", 3, 2, df_last - 1, 2], "fill": {"color": "#2563EB"}})
        c_df.add_series({"name": "Consumed (KG)", "categories": ["Daily Flow", 3, 0, df_last - 1, 0], "values": ["Daily Flow", 3, 4, df_last - 1, 4], "fill": {"color": "#F97316"}})
        c_df.set_title({"name": "Daily RM Delivered vs. Batch Consumed (KG)"})
        c_df.set_size({"width": 720, "height": 340})
        ws_df.insert_chart(2, 7, c_df)

    # 8. Control Tower
    ws_ct.write(0, 1, "PLASTIC-3 RM & PM SUPPLY CONTROL TOWER", f_title)
    ws_ct.write(1, 1, f"Period: {ct['Period']}   |   {ct.get('On-Hand Banner') or 'P31 + PB0'}", f_sub)
    ws_ct.merge_range(3, 1, 3, 12, "SETTINGS — Edit Yellow Cells to Recalculate Workbook Live", f_sec)
    ws_ct.write(4, 1, "Critical <= days", f_lbl); ws_ct.write_number(4, 2, crit_d, f_yel)
    ws_ct.write(4, 3, "Low <= days", f_lbl); ws_ct.write_number(4, 4, low_d, f_yel)
    ws_ct.write(4, 5, "Target days", f_lbl); ws_ct.write_number(4, 6, targ_d, f_yel)
    ws_ct.write(4, 7, "Excess > days", f_lbl); ws_ct.write_number(4, 8, exc_d, f_yel)
    ws_ct.write(4, 9, "Period days", f_lbl); ws_ct.write_number(4, 10, period_days, f_yel)
    ws_ct.write(4, 11, "As-Of Date", f_lbl); ws_ct.write_datetime(4, 12, as_of_dt, f_yel_dt)

    for row_base, kpis in [
        (6, [
            (1, 3, "RM STOCK ON HAND (TON)", f'=SUMIFS(\'Stock Cover\'!$H$4:$H${sc_last},\'Stock Cover\'!$D$4:$D${sc_last},"RM*")/1000', ct["RM Stock On Hand (TON)"], f_kpi_val),
            (4, 6, "RM USED PER DAY (TON)", f'=SUMIFS(\'Stock Cover\'!$L$4:$L${sc_last},\'Stock Cover\'!$D$4:$D${sc_last},"RM*")/1000', ct["RM Used / Day (TON)"], f_kpi_val),
            (7, 9, "RM OUT OR CRITICAL", f'=COUNTIFS(\'Stock Cover\'!$Q$4:$Q${sc_last},"STOCK-OUT",\'Stock Cover\'!$D$4:$D${sc_last},"RM*")+COUNTIFS(\'Stock Cover\'!$Q$4:$Q${sc_last},"CRITICAL",\'Stock Cover\'!$D$4:$D${sc_last},"RM*")', ct["RM Stock-Out"] + ct["RM Critical"], f_kpi_int),
            (10, 12, "PM OUT OR CRITICAL", f'=COUNTIFS(\'Stock Cover\'!$Q$4:$Q${sc_last},"STOCK-OUT",\'Stock Cover\'!$D$4:$D${sc_last},"PM")+COUNTIFS(\'Stock Cover\'!$Q$4:$Q${sc_last},"CRITICAL",\'Stock Cover\'!$D$4:$D${sc_last},"PM")', ct["PM Stock-Out"] + ct["PM Critical"], f_kpi_int),
        ]),
        (9, [
            (1, 3, "RM ISO PENDING (TON)", f'=SUMIFS(Raw_Receiving!$I$2:$I${rec_last},Raw_Receiving!$D$2:$D${rec_last},"RM*")/1000', ct["RM ISO Pending (TON)"], f_kpi_val),
            (4, 6, "PM ISO PENDING (PCS)", f'=SUMIFS(Raw_Receiving!$I$2:$I${rec_last},Raw_Receiving!$D$2:$D${rec_last},"PM")', ct["PM ISO Pending (PCS)"], f_kpi_int),
            (7, 9, "IDLE STOCK VALUE (BDT MN)", f"=SUM('Idle Stock'!$G$4:$G${id_last})/1000000", ct["Idle Stock Value (BDT MN)"], f_kpi_val),
            (10, 12, "EXCESS COVER (BDT MN)", f'=SUMIFS(\'Stock Cover\'!$P$4:$P${sc_last},\'Stock Cover\'!$Q$4:$Q${sc_last},"EXCESS")/1000000', ct["Excess Cover (BDT MN)"], f_kpi_val),
        ]),
    ]:
        for c1, c2, lbl, frm, val, fmt_v in kpis:
            ws_ct.merge_range(row_base, c1, row_base, c2, lbl, f_kpi_lbl)
            ws_ct.merge_range(row_base + 1, c1, row_base + 1, c2, "", fmt_v)
            ws_ct.write_formula(row_base + 1, c1, frm, fmt_v, val)

    ws_ct.merge_range(12, 1, 12, 10, "1. ORDER / EXPEDITE NOW — RM Running Out (Linked to Stock Cover)", f_sec)
    for idx_c, h in enumerate(["Item Code", "Item Name", "Group", "Stock", "Daily Use", "Cover (d)", "In Transit", "ISO Pending", "Suggested Order", "Status"], start=1):
        ws_ct.write(13, idx_c, h, f_hdr)
    rm_risk = sc[sc["Group"].str.startswith("RM", na=False) & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])].head(15) if not sc.empty else pd.DataFrame()
    for i, r_sc in enumerate(rm_risk.index.tolist()):
        rr = 14 + i; s_er = 4 + r_sc
        ws_ct.write_formula(rr, 1, f"='Stock Cover'!B{s_er}", f_code, str(sc.loc[r_sc, "Item code"]))
        ws_ct.write_formula(rr, 2, f"='Stock Cover'!C{s_er}", f_txt, str(sc.loc[r_sc, "Item name"]))
        ws_ct.write_formula(rr, 3, f"='Stock Cover'!D{s_er}", f_code, str(sc.loc[r_sc, "Group"]))
        ws_ct.write_formula(rr, 4, f"='Stock Cover'!H{s_er}", f_num, _num(sc.loc[r_sc, "Total stock"]))
        ws_ct.write_formula(rr, 5, f"='Stock Cover'!L{s_er}", f_num, _num(sc.loc[r_sc, "Daily use"]))
        cov_c = "" if pd.isna(sc.loc[r_sc, "Cover (days)"]) else _num(sc.loc[r_sc, "Cover (days)"])
        ws_ct.write_formula(rr, 6, f"='Stock Cover'!M{s_er}", f_num, cov_c)
        ws_ct.write_formula(rr, 7, f"='Stock Cover'!I{s_er}", f_num, _num(sc.loc[r_sc, "In transit"]))
        ws_ct.write_formula(rr, 8, f"='Stock Cover'!J{s_er}", f_num, _num(sc.loc[r_sc, "ISO pending"]))
        ws_ct.write_formula(rr, 9, f"='Stock Cover'!O{s_er}", f_int, int(_num(sc.loc[r_sc, "Suggested order"])))
        ws_ct.write_formula(rr, 10, f"='Stock Cover'!Q{s_er}", f_code, str(sc.loc[r_sc, "Status"]))
    ws_ct.set_column(0, 0, 3); ws_ct.set_column(1, 1, 14); ws_ct.set_column(2, 2, 34); ws_ct.set_column(3, 12, 13)

    # 9. Summary Tab (Primary Management Dashboard + 5 Native Charts)
    ws_sum.write(0, 1, "RAW MATERIAL & MASTER BATCH RECEIVING & ON-HAND SUMMARY DASHBOARD", f_title)
    ws_sum.write(1, 1, f"Period: {ct['Period']}   |   All totals dynamically linked via SUMIFS to Raw_* tabs", f_sub)
    ws_sum.write(3, 1, "Selected Date:", f_lbl); ws_sum.write_datetime(3, 2, sel_date, f_yel_dt)
    ws_sum.write(3, 4, "As-Of Date:", f_lbl); ws_sum.write_datetime(3, 5, as_of_dt, f_yel_dt)

    ws_sum.merge_range(5, 1, 5, 6, "1. RECEIVING SUMMARY (SELECTED DATE + MONTH-TO-DATE)", f_sec)
    for idx_c, h in enumerate(["Category", "Selected Date (KG)", "MTD Required (KG)", "MTD Delivered (KG)", "MTD Pending (KG)", "UOM"], start=1):
        ws_sum.write(6, idx_c, h, f_hdr)
    tot_d = tot_mr = tot_md = tot_mp = 0.0
    for row_i, grp_code in enumerate(["RM RW", "RM MB"]):
        r = 7 + row_i
        d_req = float(raw_rec[(raw_rec["group"] == grp_code) & (raw_rec["need_by"] == pd.Timestamp(sel_date))]["required"].sum()) if not raw_rec.empty else 0.0
        m_req = float(raw_rec[(raw_rec["group"] == grp_code) & (raw_rec["need_by"] <= pd.Timestamp(as_of_dt))]["required"].sum()) if not raw_rec.empty else 0.0
        m_dlv = float(raw_rec[(raw_rec["group"] == grp_code) & (raw_rec["need_by"] <= pd.Timestamp(as_of_dt))]["delivered"].sum()) if not raw_rec.empty else 0.0
        m_pnd = float(raw_rec[(raw_rec["group"] == grp_code) & (raw_rec["need_by"] <= pd.Timestamp(as_of_dt))]["pending"].sum()) if not raw_rec.empty else 0.0
        tot_d += d_req; tot_mr += m_req; tot_md += m_dlv; tot_mp += m_pnd
        ws_sum.write_string(r, 1, grp_code, f_code)
        ws_sum.write_formula(r, 2, f'=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$A$2:$A${rec_last},$C$4,Raw_Receiving!$D$2:$D${rec_last},"{grp_code}")', f_num, d_req)
        ws_sum.write_formula(r, 3, f'=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$A$2:$A${rec_last},"<="&$F$4,Raw_Receiving!$D$2:$D${rec_last},"{grp_code}")', f_num, m_req)
        ws_sum.write_formula(r, 4, f'=SUMIFS(Raw_Receiving!$H$2:$H${rec_last},Raw_Receiving!$A$2:$A${rec_last},"<="&$F$4,Raw_Receiving!$D$2:$D${rec_last},"{grp_code}")', f_num, m_dlv)
        ws_sum.write_formula(r, 5, f'=SUMIFS(Raw_Receiving!$I$2:$I${rec_last},Raw_Receiving!$A$2:$A${rec_last},"<="&$F$4,Raw_Receiving!$D$2:$D${rec_last},"{grp_code}")', f_num, m_pnd)
        ws_sum.write_string(r, 6, "KG", f_code)
    ws_sum.write_string(9, 1, "Total RM", f_tot_lbl)
    for col_i, col_l, cached_v in [(2, "C", tot_d), (3, "D", tot_mr), (4, "E", tot_md), (5, "F", tot_mp)]:
        ws_sum.write_formula(9, col_i, f"=SUM({col_l}8:{col_l}9)", f_tot, cached_v)
    ws_sum.write_string(9, 6, "KG", f_tot_lbl)

    # Section 2: Top 12 Highest Receiving RM Items
    ws_sum.merge_range(11, 1, 11, 6, "2. TOP 12 HIGHEST RECEIVING RM ITEMS (PERIOD)", f_sec)
    for idx_c, h in enumerate(["Rank", "Item Code", "Item Description", "Group", "Selected Date (KG)", "Period R.Qty (KG)"], start=1):
        ws_sum.write(12, idx_c, h, f_hdr)
    top12 = (raw_rec[raw_rec["group"].str.startswith("RM", na=False)].groupby(["item_code", "item_name", "group"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(12)) if not raw_rec.empty else pd.DataFrame()
    for i, row in enumerate(top12.itertuples(index=False)):
        r = 13 + i; er = r + 1
        d_val = float(raw_rec[(raw_rec["item_code"] == row.item_code) & (raw_rec["need_by"] == pd.Timestamp(sel_date))]["required"].sum())
        ws_sum.write_number(r, 1, i + 1, f_int); ws_sum.write_string(r, 2, str(row.item_code), f_code)
        ws_sum.write_string(r, 3, str(row.item_name), f_txt); ws_sum.write_string(r, 4, str(row.group), f_code)
        ws_sum.write_formula(r, 5, f"=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$B$2:$B${rec_last},C{er},Raw_Receiving!$A$2:$A${rec_last},$C$4)", f_num, d_val)
        ws_sum.write_formula(r, 6, f"=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$B$2:$B${rec_last},C{er})", f_num, float(row.required))
    if len(top12) > 0:
        c1 = wb.add_chart({"type": "bar"})
        c1.add_series({"name": "Period R.Qty (KG)", "categories": ["Summary", 13, 3, 13 + len(top12) - 1, 3], "values": ["Summary", 13, 6, 13 + len(top12) - 1, 6], "fill": {"color": "#2563EB"}})
        c1.set_title({"name": "Top 12 Highest Receiving RM Items (KG)"}); c1.set_legend({"none": True}); c1.set_size({"width": 540, "height": 300})
        ws_sum.insert_chart(5, 8, c1)

    # Section 3: Top 10 Master Batch (RM MB)
    ws_sum.merge_range(27, 1, 27, 6, "3. TOP 10 MASTER BATCH (RM MB) ITEMS", f_sec)
    for idx_c, h in enumerate(["Rank", "Item Code", "Item Description", "Group", "Selected Date (KG)", "Period R.Qty (KG)"], start=1):
        ws_sum.write(28, idx_c, h, f_hdr)
    top10 = (raw_rec[raw_rec["group"] == "RM MB"].groupby(["item_code", "item_name", "group"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(10)) if not raw_rec.empty else pd.DataFrame()
    for i, row in enumerate(top10.itertuples(index=False)):
        r = 29 + i; er = r + 1
        d_val = float(raw_rec[(raw_rec["item_code"] == row.item_code) & (raw_rec["need_by"] == pd.Timestamp(sel_date))]["required"].sum())
        ws_sum.write_number(r, 1, i + 1, f_int); ws_sum.write_string(r, 2, str(row.item_code), f_code)
        ws_sum.write_string(r, 3, str(row.item_name), f_txt); ws_sum.write_string(r, 4, str(row.group), f_code)
        ws_sum.write_formula(r, 5, f"=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$B$2:$B${rec_last},C{er},Raw_Receiving!$A$2:$A${rec_last},$C$4)", f_num, d_val)
        ws_sum.write_formula(r, 6, f"=SUMIFS(Raw_Receiving!$G$2:$G${rec_last},Raw_Receiving!$B$2:$B${rec_last},C{er})", f_num, float(row.required))
    if len(top10) > 0:
        c2 = wb.add_chart({"type": "bar"})
        c2.add_series({"name": "Period R.Qty (KG)", "categories": ["Summary", 29, 3, 29 + len(top10) - 1, 3], "values": ["Summary", 29, 6, 29 + len(top10) - 1, 6], "fill": {"color": "#7C3AED"}})
        c2.set_title({"name": "Top 10 Master Batch (RM MB) Receiving (KG)"}); c2.set_legend({"none": True}); c2.set_size({"width": 540, "height": 280})
        ws_sum.insert_chart(22, 8, c2)

    # Section 4 & 5: On Hand P31 & PB0 Top 20 KG
    def write_top20_oh(start_r: int, title: str, df_raw: pd.DataFrame, sheet_ref: str, last_r: int, chart_r: int, color: str):
        ws_sum.merge_range(start_r, 1, start_r, 6, title, f_sec)
        for idx_c, h in enumerate(["Rank", "Item Code", "Item Description", "Category", "Unit", "On Hand Qty (KG)"], start=1):
            ws_sum.write(start_r + 1, idx_c, h, f_hdr)
        t20 = (df_raw[df_raw["unit"] == "KG"].groupby(["item_code", "item_name", "erp_category"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20)) if not df_raw.empty else pd.DataFrame()
        s_r = start_r + 2
        for i, row in enumerate(t20.itertuples(index=False)):
            r = s_r + i; er = r + 1
            ws_sum.write_number(r, 1, i + 1, f_int); ws_sum.write_string(r, 2, str(row.item_code), f_code)
            ws_sum.write_string(r, 3, str(row.item_name), f_txt); ws_sum.write_string(r, 4, str(row.erp_category), f_txt)
            ws_sum.write_string(r, 5, "KG", f_code)
            ws_sum.write_formula(r, 6, f"=SUMIFS({sheet_ref}!$F$2:$F${last_r},{sheet_ref}!$A$2:$A${last_r},C{er})", f_num, float(row.on_hand_qty))
        if len(t20) > 0:
            ch_o = wb.add_chart({"type": "bar"})
            ch_o.add_series({"name": "On Hand (KG)", "categories": ["Summary", s_r, 3, s_r + len(t20) - 1, 3], "values": ["Summary", s_r, 6, s_r + len(t20) - 1, 6], "fill": {"color": color}})
            ch_o.set_title({"name": title}); ch_o.set_legend({"none": True}); ch_o.set_size({"width": 540, "height": 380})
            ws_sum.insert_chart(chart_r, 8, ch_o)

    write_top20_oh(41, "4. ON HAND P31 — TOP 20 KILOGRAM ITEMS", raw_p31, "Raw_OnHand_P31", p31_last, 39, "#059669")
    write_top20_oh(65, "5. ON HAND PB0 — TOP 20 KILOGRAM ITEMS", raw_pb0, "Raw_OnHand_PB0", pb0_last, 60, "#0D9488")

    # Section 6: On Hand Stock Summary P31 & PB0
    sec6 = 89
    ws_sum.merge_range(sec6, 1, sec6, 6, "6. ON HAND STOCK SUMMARY — P31 & PB0 (RM TON, CTN PCS & POLY KG)", f_sec)
    for idx_c, h in enumerate(["SL", "Metric", "Source", "Filter Condition", "UOM", "On Hand Qty"], start=1):
        ws_sum.write(sec6 + 1, idx_c, h, f_hdr)
    p31_rm_t = float(raw_p31[raw_p31["unit"] == "KG"]["on_hand_qty"].sum()) / 1000.0 if not raw_p31.empty else 0.0
    pb0_poly_m = (raw_pb0["unit"] == "KG") & raw_pb0["item_name"].str.contains("POLY", case=False, na=False) if not raw_pb0.empty else pd.Series(dtype=bool)
    pb0_rm_t = float(raw_pb0[(raw_pb0["unit"] == "KG") & ~pb0_poly_m]["on_hand_qty"].sum()) / 1000.0 if not raw_pb0.empty else 0.0
    p31_ctn = float(raw_p31[raw_p31["item_name"].str.contains("CTN", case=False, na=False)]["on_hand_qty"].sum()) if not raw_p31.empty else 0.0
    pb0_ctn = float(raw_pb0[raw_pb0["item_name"].str.contains("CTN", case=False, na=False)]["on_hand_qty"].sum()) if not raw_pb0.empty else 0.0
    pb0_poly = float(raw_pb0[pb0_poly_m]["on_hand_qty"].sum()) if not raw_pb0.empty else 0.0

    for i, (sl, m_name, src, cond, uom, frm, val) in enumerate([
        (1, "P31-161-PF RM (Ton)", "Raw_OnHand_P31", "Unit = KG (/1000)", "Ton", f'=SUMIFS(Raw_OnHand_P31!$F$2:$F${p31_last},Raw_OnHand_P31!$E$2:$E${p31_last},"KG")/1000', p31_rm_t),
        (2, "PB0-161-PF RM (Ton)", "Raw_OnHand_PB0", "Unit = KG excl. Poly (/1000)", "Ton", f'=SUMIFS(Raw_OnHand_PB0!$F$2:$F${pb0_last},Raw_OnHand_PB0!$E$2:$E${pb0_last},"KG",Raw_OnHand_PB0!$B$2:$B${pb0_last},"<>*POLY*")/1000', pb0_rm_t),
        (3, "P31-161-PF CTN (Pcs)", "Raw_OnHand_P31", "Item Name contains CTN", "Pcs", f'=SUMIFS(Raw_OnHand_P31!$F$2:$F${p31_last},Raw_OnHand_P31!$B$2:$B${p31_last},"*CTN*")', p31_ctn),
        (4, "PB0-161-PF CTN (Pcs)", "Raw_OnHand_PB0", "Item Name contains CTN", "Pcs", f'=SUMIFS(Raw_OnHand_PB0!$F$2:$F${pb0_last},Raw_OnHand_PB0!$B$2:$B${pb0_last},"*CTN*")', pb0_ctn),
        (5, "PB0-161-PF Total Poly (KG)", "Raw_OnHand_PB0", "Item Name contains Poly (KG)", "KG", f'=SUMIFS(Raw_OnHand_PB0!$F$2:$F${pb0_last},Raw_OnHand_PB0!$E$2:$E${pb0_last},"KG",Raw_OnHand_PB0!$B$2:$B${pb0_last},"*POLY*")', pb0_poly),
    ]):
        r = sec6 + 2 + i
        ws_sum.write_number(r, 1, sl, f_int); ws_sum.write_string(r, 2, m_name, f_txt)
        ws_sum.write_string(r, 3, src, f_code); ws_sum.write_string(r, 4, cond, f_txt)
        ws_sum.write_string(r, 5, uom, f_code); ws_sum.write_formula(r, 6, frm, f_num, val)

    c_s6 = wb.add_chart({"type": "column"})
    c_s6.add_series({"name": "On Hand Stock", "categories": ["Summary", sec6 + 2, 2, sec6 + 6, 2], "values": ["Summary", sec6 + 2, 6, sec6 + 6, 6], "fill": {"color": "#0284C7"}})
    c_s6.set_title({"name": "On Hand Stock Summary — P31 & PB0"}); c_s6.set_legend({"none": True}); c_s6.set_size({"width": 540, "height": 280})
    ws_sum.insert_chart(81, 8, c_s6)

    ws_sum.set_column(0, 0, 3); ws_sum.set_column(1, 1, 10); ws_sum.set_column(2, 2, 18); ws_sum.set_column(3, 3, 36); ws_sum.set_column(4, 6, 18)

    wb.close()
    buf.seek(0)
    return buf.getvalue()
