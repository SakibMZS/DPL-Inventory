from __future__ import annotations

import io
import re
from datetime import datetime
import pandas as pd
import xlsxwriter

_EMOJI_RE = re.compile(r"^[\U0001F300-\U0001FAFF\u2600-\u27BF\uFE0F\s]+")

STATUS_STYLES: dict[str, tuple[str, str]] = {
    "STOCK-OUT": ("#FEE2E2", "#991B1B"),
    "CRITICAL": ("#FFEDD5", "#9A3412"),
    "LOW": ("#FEF9C3", "#854D0E"),
    "OK": ("#DCFCE7", "#166534"),
    "EXCESS": ("#DBEAFE", "#1E40AF"),
    "NO USE": ("#F1F5F9", "#475569"),
    "ON ORDER": ("#F3E8FF", "#6B21A8"),
    "NIL": ("#E2E8F0", "#334155"),
    "UNMAPPED": ("#FEF3C7", "#92400E"),
}

TEXT_COL_KEYS = {
    "item code", "item_code", "code", "order number", "order_no",
    "org", "unit", "uom", "category", "sub-category", "sub_category",
    "status", "item status now", "need-by", "date",
}
INT_COL_KEYS = {"suggested order", "age (days)", "items", "rank", "sl"}
PCT_COL_KEYS = {"share of idle value (%)", "share"}
SUMMABLE_KEYS = {
    "stock p31", "stock pb0", "total stock", "in transit", "iso pending",
    "used in period", "daily use", "suggested order", "book value (bdt)",
    "stock", "required", "delivered", "pending", "consumed",
    "net (delivered - consumed)", "on_hand_qty", "on hand (kg)",
    "selected date (kg)", "mtd required (kg)", "mtd delivered (kg)", "mtd pending (kg)",
}


def _col_ltr(idx0: int) -> str:
    s, n = "", idx0 + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def _clean_status(val: object) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return _EMOJI_RE.sub("", str(val)).strip()


def build_styled_table_xlsx(
    df: pd.DataFrame,
    title: str,
    subtitle: str = "",
    sheet_name: str = "Report",
    include_totals: bool = True,
) -> bytes:
    """Exports any DataFrame into a print-ready, yellow-header executive Excel table."""
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "strings_to_urls": False, "nan_inf_to_errors": True})
    safe_sheet = re.sub(r"[\[\]:*?/\\]", "", sheet_name)[:31] or "Report"
    ws = wb.add_worksheet(safe_sheet)

    n_cols = max(1, len(df.columns))
    last_c = n_cols - 1

    f_brand = wb.add_format({"bold": True, "font_size": 13, "font_color": "#FFFFFF", "bg_color": "#0F172A", "valign": "vcenter", "indent": 1})
    f_sub = wb.add_format({"italic": True, "font_size": 9, "font_color": "#334155", "bg_color": "#F1F5F9", "valign": "vcenter", "indent": 1, "bottom": 1, "bottom_color": "#CBD5E1"})
    f_hdr = wb.add_format({"bold": True, "font_size": 10, "font_color": "#0F172A", "bg_color": "#FDE047", "border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "text_wrap": True})

    def _row_fmts(zebra: bool):
        bg = "#F8FAFC" if zebra else "#FFFFFF"
        base = {"bg_color": bg, "border": 1, "border_color": "#CBD5E1", "valign": "vcenter", "font_size": 10}
        return {
            "txt": wb.add_format({**base, "align": "left"}),
            "ctr": wb.add_format({**base, "align": "center"}),
            "num": wb.add_format({**base, "align": "right", "num_format": "#,##0.00"}),
            "int": wb.add_format({**base, "align": "right", "num_format": "#,##0"}),
            "pct": wb.add_format({**base, "align": "right", "num_format": "0.00%"}),
        }

    rf_even, rf_odd = _row_fmts(False), _row_fmts(True)
    status_fmts = {
        k: wb.add_format({"bold": True, "font_size": 9, "bg_color": bg, "font_color": fg, "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter"})
        for k, (bg, fg) in STATUS_STYLES.items()
    }
    f_tot_lbl = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#FEF9C3", "font_color": "#0F172A", "top": 2, "bottom": 2, "left": 1, "right": 1, "border_color": "#64748B", "align": "left", "valign": "vcenter"})
    f_tot_num = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#FEF9C3", "font_color": "#0F172A", "top": 2, "bottom": 2, "left": 1, "right": 1, "border_color": "#64748B", "align": "right", "valign": "vcenter", "num_format": "#,##0.00"})
    f_tot_int = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#FEF9C3", "font_color": "#0F172A", "top": 2, "bottom": 2, "left": 1, "right": 1, "border_color": "#64748B", "align": "right", "valign": "vcenter", "num_format": "#,##0"})

    ts = datetime.now().strftime("%d-%b-%Y %I:%M %p")
    sub_line = f"{subtitle}   |   Exported: {ts}   |   Rows: {len(df):,}" if subtitle else f"RIP-DPL · Plastic-3 Inventory Workstation   |   Exported: {ts}   |   Rows: {len(df):,}"
    if last_c > 0:
        ws.merge_range(0, 0, 0, last_c, f"RIP-DPL · PLASTIC-3 — {title.upper()}", f_brand)
        ws.merge_range(1, 0, 1, last_c, sub_line, f_sub)
    else:
        ws.write_string(0, 0, f"RIP-DPL · PLASTIC-3 — {title.upper()}", f_brand)
        ws.write_string(1, 0, sub_line, f_sub)
    ws.set_row(0, 26)
    ws.set_row(1, 18)

    cols = [str(c) for c in df.columns]
    col_keys = [c.strip().lower() for c in cols]
    col_widths = [max(len(c) + 4, 11) for c in cols]
    for c_idx, h in enumerate(cols):
        ws.write_string(2, c_idx, h, f_hdr)
    ws.set_row(2, 24)

    data_start_r = 3
    for r_i, row in enumerate(df.itertuples(index=False)):
        r = data_start_r + r_i
        ws.set_row(r, 19)
        rf = rf_odd if (r_i % 2 == 1) else rf_even
        for c_idx, val in enumerate(row):
            ck = col_keys[c_idx]
            if val is None or (isinstance(val, float) and pd.isna(val)):
                ws.write_blank(r, c_idx, None, rf["txt"])
                continue

            if ck in {"status", "item status now"}:
                clean = _clean_status(val)
                ws.write_string(r, c_idx, clean, status_fmts.get(clean.upper(), rf["ctr"]))
                col_widths[c_idx] = max(col_widths[c_idx], len(clean) + 4)
            elif ck in TEXT_COL_KEYS:
                s = str(val).strip()
                if s.endswith(".0") and ck in {"item code", "item_code", "code", "order number", "order_no"}:
                    s = s[:-2]
                ws.write_string(r, c_idx, s, rf["ctr"] if ck != "item name" else rf["txt"])
                col_widths[c_idx] = max(col_widths[c_idx], len(s) + 3)
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                fval = float(val)
                if ck in PCT_COL_KEYS:
                    ws.write_number(r, c_idx, fval / 100.0 if abs(fval) > 1.0 else fval, rf["pct"])
                elif ck in INT_COL_KEYS:
                    ws.write_number(r, c_idx, fval, rf["int"])
                else:
                    ws.write_number(r, c_idx, fval, rf["num"])
                col_widths[c_idx] = max(col_widths[c_idx], len(f"{fval:,.2f}") + 3)
            else:
                s = str(val).strip()
                ws.write_string(r, c_idx, s, rf["txt"])
                col_widths[c_idx] = max(col_widths[c_idx], min(len(s) + 3, 46))

    data_end_r = data_start_r + len(df) - 1

    if include_totals and len(df) > 0 and any(ck in SUMMABLE_KEYS for ck in col_keys):
        tot_r = data_end_r + 1
        ws.set_row(tot_r, 22)
        for c_idx, ck in enumerate(col_keys):
            if c_idx == 0:
                ws.write_string(tot_r, c_idx, "TOTAL", f_tot_lbl)
            elif ck in SUMMABLE_KEYS:
                cl = _col_ltr(c_idx)
                frm = f"=SUM({cl}{data_start_r + 1}:{cl}{data_end_r + 1})"
                col_sum = float(pd.to_numeric(df.iloc[:, c_idx], errors="coerce").fillna(0.0).sum())
                ws.write_formula(tot_r, c_idx, frm, f_tot_int if ck in INT_COL_KEYS else f_tot_num, col_sum)
            else:
                ws.write_blank(tot_r, c_idx, None, f_tot_lbl)

    for c_idx, w in enumerate(col_widths):
        ws.set_column(c_idx, c_idx, min(max(w, 10), 46))
    ws.freeze_panes(3, 0)
    if len(df) > 0:
        ws.autofilter(2, 0, data_end_r, last_c)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(0, 2)

    wb.close()
    buf.seek(0)
    return buf.getvalue()
