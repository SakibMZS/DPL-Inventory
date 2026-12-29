from __future__ import annotations

import altair as alt
import pandas as pd
import streamlit as st
from parsers import extract_master_candidates, norm_code
from reconciler import PM_SUBCATEGORIES, RM_SUBCATEGORIES, classify_item
from supabase_master import fetch_master_lookup, insert_new_items, upsert_approved_items, verify_edit_password
from table_exporter import build_styled_table_xlsx
from ui_theme import decorate_status

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _xlsx_btn(df: pd.DataFrame, label: str, title: str, filename: str, key: str, subtitle: str = "", full_width: bool = False) -> None:
    if df is None or df.empty:
        return
    st.download_button(
        label,
        data=build_styled_table_xlsx(df, title=title, subtitle=subtitle, sheet_name=title[:31]),
        file_name=filename,
        mime=XLSX_MIME,
        key=key,
        use_container_width=full_width,
    )


def render_overview(rec: dict, store) -> None:
    ct, sc = rec["control_tower"], rec["stock_cover"]
    ch, idle = rec.get("chase_list", pd.DataFrame()), rec.get("idle_stock", pd.DataFrame())
    rm_risk = sc[(sc["Category"] == "RM") & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])] if not sc.empty else pd.DataFrame()
    pm_risk = sc[(sc["Category"] == "PM") & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])] if not sc.empty else pd.DataFrame()

    if ct.get("Unknown items", 0) > 0:
        st.error(
            f"⚠ **{ct['Unknown items']} unmapped active code(s)** found in Batch files are missing from Supabase `inv_item_master` and excluded from RM/PM alerts. "
            "Check **Stock Cover → Unmapped / Unknown Items Audit**."
        )
    c_chart, c_brief = st.columns([1.85, 1.15], gap="large")
    with c_chart:
        h_l, h_r = st.columns([2.0, 1.8])
        h_l.markdown('<div class="p3-panel-head">RM Coverage Runway (Days of Cover)</div>', unsafe_allow_html=True)
        mode = h_r.radio("Runway view", ["Lowest Cover (Urgent)", "Top 10 Most-Used RM"], horizontal=True, label_visibility="collapsed", key="ov_runway_mode")
        rm_act = sc[(sc["Category"] == "RM") & (sc["Daily use"] > 0)].copy() if not sc.empty else pd.DataFrame()
        if not rm_act.empty:
            rm_act["Cover (days)"] = rm_act["Cover (days)"].fillna(0.0)
            rm_act["Cover capped"] = rm_act["Cover (days)"].clip(upper=60.0)
            rm_act["Short name"] = rm_act["Item name"].str.slice(0, 34)
            if mode == "Top 10 Most-Used RM":
                runway = rm_act.sort_values("Daily use", ascending=False).head(10)
                y_enc = alt.Y("Short name:N", sort=alt.EncodingSortField(field="Daily use", order="descending"), title=None)
            else:
                runway = rm_act.sort_values(["Cover (days)", "Daily use"], ascending=[True, False]).head(14)
                y_enc = alt.Y("Short name:N", sort=alt.EncodingSortField(field="Cover (days)", order="ascending"), title=None)
            bars = alt.Chart(runway).mark_bar(cornerRadiusEnd=5, height=18).encode(
                x=alt.X("Cover capped:Q", title="Cover Days (capped at 60d)", scale=alt.Scale(domain=[0, 62])),
                y=y_enc,
                color=alt.Color("Status:N", scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS"], range=["#DC2626", "#EA580C", "#D97706", "#16A34A", "#2563EB"]), legend=alt.Legend(orient="top", title=None)),
                tooltip=["Item code", "Item name", "Sub-category", alt.Tooltip("Total stock:Q", format=",.1f"), alt.Tooltip("Daily use:Q", format=",.1f"), alt.Tooltip("Cover (days):Q", format=",.1f"), alt.Tooltip("Suggested order:Q", format=",.0f"), "Status"],
            )
            rules = alt.Chart(pd.DataFrame({"Threshold": [store.crit_days, store.low_days, store.target_days]})).mark_rule(strokeDash=[4, 4], color="#475569", strokeWidth=1.2).encode(x="Threshold:Q")
            st.altair_chart((bars + rules).properties(height=340), use_container_width=True)
        else:
            st.info("No active RM consumption records in this period.")

    with c_brief:
        st.markdown('<div class="p3-panel-head">Executive Inventory Brief</div>', unsafe_allow_html=True)
        top_u = ", ".join(rm_risk["Item name"].head(3).tolist()) if not rm_risk.empty else "None"
        brief = (
            f"PLASTIC-3 RM & PM INVENTORY BRIEF ({ct['Period']})\n"
            f"• RM On-Hand: {ct['RM Stock On Hand (TON)']:.2f} T (BDT {ct['RM Book Value (BDT MN)']:.2f}M) | Pace: {ct['RM Used / Day (TON)']:.2f} T/day ({ct['RM Overall Cover (days)']}d cover)\n"
            f"• RM Alerts: {ct['RM Stock-Out']} stock-out, {ct['RM Critical']} critical, {ct['RM Low']} low — Top: {top_u}\n"
            f"• PM Alerts: {ct['PM Stock-Out']} stock-out, {ct['PM Critical']} critical, {ct['PM Low']} low\n"
            f"• Open ISO Pending: {ct['RM ISO Pending (TON)']:.2f} T RM ({ct['RM ISO Pending (%)']}%) | {ct['PM ISO Pending (PCS)']:,} PCS PM ({ct['Open Chase Lines']} lines)\n"
            f"• Tied-Up Capital: Idle BDT {ct['Idle Stock Value (BDT MN)']:.2f}M ({ct['Idle Items']} items) | Excess BDT {ct['Excess Cover (BDT MN)']:.2f}M ({ct['Excess Items']} items)"
        )
        st.markdown(f'<div class="p3-brief">{brief.replace(chr(10), "<br>")}</div>', unsafe_allow_html=True)
        with st.expander("Copy Plain Text for WhatsApp / Email"): st.code(brief, language=None)
        if not sc.empty:
            st.markdown('<div class="p3-panel-head" style="margin-top:0.8rem;">Catalog Status Mix</div>', unsafe_allow_html=True)
            mix = sc["Status"].value_counts().reset_index(); mix.columns = ["Status", "Items"]
            st.altair_chart(alt.Chart(mix).mark_bar(cornerRadiusEnd=4, height=16).encode(x=alt.X("Items:Q", title=None), y=alt.Y("Status:N", sort="-x", title=None), color=alt.Color("Status:N", scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS", "NO USE", "ON ORDER", "NIL"], range=["#DC2626", "#EA580C", "#D97706", "#16A34A", "#2563EB", "#94A3B8", "#7C3AED", "#334155"]), legend=None), tooltip=["Status", "Items"]).properties(height=165), use_container_width=True)

    st.divider()
    q_l, q_r = st.columns([1.35, 1.0], gap="large")
    with q_l:
        st.markdown('<div class="p3-panel-head">1. Order / Expedite Now — Raw Materials at Risk</div>', unsafe_allow_html=True)
        if rm_risk.empty: st.success("All active raw materials are above the Low cover threshold.")
        else:
            rm_exp = rm_risk[["Item code", "Item name", "Sub-category", "Total stock", "Daily use", "Cover (days)", "ISO pending", "Suggested order", "Status"]]
            st.dataframe(decorate_status(rm_exp), column_config={"Total stock": st.column_config.NumberColumn("Stock (KG)", format="%,.1f"), "Daily use": st.column_config.NumberColumn("Daily (KG)", format="%,.1f"), "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=30, format="%.1f d"), "ISO pending": st.column_config.NumberColumn("ISO Pend", format="%,.1f"), "Suggested order": st.column_config.NumberColumn("Order Qty", format="%,.0f")}, use_container_width=True, hide_index=True)
            _xlsx_btn(rm_exp, "↓ Export RM Risk (.xlsx)", "Raw Materials at Risk", "rm_at_risk.xlsx", "dl_ov_rm", ct["Period"])
    with q_r:
        st.markdown('<div class="p3-panel-head">2. Packing Materials at Risk</div>', unsafe_allow_html=True)
        if pm_risk.empty: st.success("No packing materials below the Low cover threshold.")
        else:
            pm_exp = pm_risk[["Item code", "Item name", "Sub-category", "Total stock", "Daily use", "Cover (days)", "ISO pending", "Suggested order", "Status"]]
            st.dataframe(decorate_status(pm_exp), column_config={"Total stock": st.column_config.NumberColumn("Stock", format="%,.0f"), "Daily use": st.column_config.NumberColumn("Daily", format="%,.1f"), "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=30, format="%.1f d"), "ISO pending": st.column_config.NumberColumn("ISO Pend", format="%,.0f"), "Suggested order": st.column_config.NumberColumn("Order Qty", format="%,.0f")}, use_container_width=True, hide_index=True)
            _xlsx_btn(pm_exp, "↓ Export PM Risk (.xlsx)", "Packing Materials at Risk", "pm_at_risk.xlsx", "dl_ov_pm", ct["Period"])

    st.divider()
    q3, q4 = st.columns([1.25, 1.0], gap="large")
    with q3:
        st.markdown('<div class="p3-panel-head">3. Chase These Deliveries — Largest Pending RM ISO Lines</div>', unsafe_allow_html=True)
        rm_ch = ch[ch["Category"] == "RM"].sort_values("Pending", ascending=False).head(10) if not ch.empty else pd.DataFrame()
        if rm_ch.empty: st.success("No pending RM ISO deliveries to chase.")
        else:
            ch_exp = rm_ch[["Requested on", "Age (days)", "Org", "Description", "Pending", "Order number", "Item status now"]]
            st.dataframe(decorate_status(ch_exp, "Item status now"), column_config={"Pending": st.column_config.NumberColumn("Pending (KG)", format="%,.1f")}, use_container_width=True, hide_index=True)
            _xlsx_btn(ch_exp, "↓ Export Pending ISO (.xlsx)", "Largest Pending RM ISO Lines", "pending_rm_iso.xlsx", "dl_ov_ch", ct["Period"])
    with q4:
        st.markdown('<div class="p3-panel-head">4. Money Sitting Idle — Highest-Value Zero-Issue Items</div>', unsafe_allow_html=True)
        top_idle = idle.head(8) if not idle.empty else pd.DataFrame()
        if top_idle.empty: st.info("No idle stock with positive book value.")
        else:
            id_exp = top_idle[["Item name", "Category", "Stock", "Book value (BDT)", "Share of idle value (%)"]]
            st.dataframe(id_exp, column_config={"Stock": st.column_config.NumberColumn(format="%,.1f"), "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f"), "Share of idle value (%)": st.column_config.ProgressColumn("Share", min_value=0, max_value=25, format="%.1f%%")}, use_container_width=True, hide_index=True)
            _xlsx_btn(id_exp, "↓ Export Top Idle (.xlsx)", "Top Idle Stock Items", "top_idle_stock.xlsx", "dl_ov_id", ct["Period"])

def render_stock_cover(sc: pd.DataFrame, unknown_audit: pd.DataFrame | None = None) -> None:
    f1, f2, f3, f4, f5 = st.columns([1.0, 1.3, 1.2, 1.8, 0.9])
    cat_f = f1.multiselect("Category", sorted(sc["Category"].unique().tolist()) if not sc.empty else [], key="sc_cat")
    sub_pool = sc[sc["Category"].isin(cat_f)] if (not sc.empty and cat_f) else sc
    sub_f = f2.multiselect("Sub-category", sorted(sub_pool["Sub-category"].unique().tolist()) if not sub_pool.empty else [], key="sc_sub")
    st_f = f3.multiselect("Status", sorted(sc["Status"].unique().tolist()) if not sc.empty else [], key="sc_status")
    q = f4.text_input("Search code or description", placeholder="e.g. PP HP, 862121, CTN...", key="sc_q")
    view = sc.copy()
    if cat_f: view = view[view["Category"].isin(cat_f)]
    if sub_f: view = view[view["Sub-category"].isin(sub_f)]
    if st_f: view = view[view["Status"].isin(st_f)]
    if q.strip():
        ql = q.strip().lower()
        view = view[view["Item code"].str.lower().str.contains(ql) | view["Item name"].str.lower().str.contains(ql)]
    with f5:
        st.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        _xlsx_btn(view, "↓ Export Excel", "Stock Cover", "stock_cover.xlsx", "dl_sc_xlsx", full_width=True)
    st.dataframe(decorate_status(view), column_config={"Stock P31": st.column_config.NumberColumn(format="%,.1f"), "Stock PB0": st.column_config.NumberColumn(format="%,.1f"), "Total stock": st.column_config.NumberColumn(format="%,.1f"), "In transit": st.column_config.NumberColumn(format="%,.1f"), "ISO pending": st.column_config.NumberColumn(format="%,.1f"), "Used in period": st.column_config.NumberColumn(format="%,.1f"), "Daily use": st.column_config.NumberColumn(format="%,.2f"), "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=60, format="%.1f d"), "Cover incl. incoming": st.column_config.NumberColumn(format="%.1f d"), "Suggested order": st.column_config.NumberColumn(format="%,.0f"), "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f")}, use_container_width=True, hide_index=True, height=540)
    if unknown_audit is not None and not unknown_audit.empty:
        st.warning(f"**{len(unknown_audit)} unmapped item(s)** not found in Supabase `inv_item_master` are excluded from RM/PM stock-out alerts and analyzed separately below.")
        with st.expander(f"Unmapped / Unknown Items Audit ({len(unknown_audit)} items)"):
            unk_exp = unknown_audit[["Item code", "Item name", "Unit", "Total stock", "ISO pending", "Used in period", "Daily use", "Book value (BDT)"]]
            st.dataframe(unk_exp, use_container_width=True, hide_index=True)
            _xlsx_btn(unk_exp, "↓ Export Unknown Audit (.xlsx)", "Unmapped Unknown Items Audit", "unknown_items_audit.xlsx", "dl_sc_unk")


def render_summary(rec: dict) -> None:
    raw_rec, raw_p31, raw_pb0 = rec.get("raw_receiving", pd.DataFrame()), rec.get("raw_oh_p31", pd.DataFrame()), rec.get("raw_oh_pb0", pd.DataFrame())
    if not raw_rec.empty and raw_rec["need_by"].notna().any():
        avail = sorted(raw_rec["need_by"].dropna().dt.date.unique().tolist(), reverse=True)
        d_col, _ = st.columns([1.8, 4.2])
        sel_dt = d_col.selectbox("Selected Date (Daily Receiving Breakdown)", avail, index=0, key="sum_dt")
        if rec["meta"].get("selected_date") != sel_dt:
            rec["meta"]["selected_date"] = sel_dt
            if "ws" in st.session_state:
                st.session_state.ws.xlsx_bytes = None
        sel_ts = pd.Timestamp(sel_dt)
        mtd_mask = (raw_rec["need_by"].dt.year == sel_ts.year) & (raw_rec["need_by"].dt.month == sel_ts.month) & (raw_rec["need_by"] <= sel_ts)
        st.dataframe(pd.DataFrame([{"RM Sub-category": sub, "Selected Date (KG)": round(float(raw_rec[(raw_rec["category"] == "RM") & (raw_rec["sub_category"] == sub) & (raw_rec["need_by"] == sel_ts)]["required"].sum()), 2), "MTD Required (KG)": round(float(raw_rec[mtd_mask & (raw_rec["category"] == "RM") & (raw_rec["sub_category"] == sub)]["required"].sum()), 2), "MTD Delivered (KG)": round(float(raw_rec[mtd_mask & (raw_rec["category"] == "RM") & (raw_rec["sub_category"] == sub)]["delivered"].sum()), 2), "MTD Pending (KG)": round(float(raw_rec[mtd_mask & (raw_rec["category"] == "RM") & (raw_rec["sub_category"] == sub)]["pending"].sum()), 2)} for sub in ("Resin / Virgin RM", "MB", "Chips / Crush / Scrap", "Filler")]), use_container_width=True, hide_index=True)

        day_items = raw_rec[raw_rec["need_by"] == sel_ts].groupby(["item_code", "item_name", "category", "sub_category", "unit"], as_index=False)[["required", "delivered", "pending"]].sum().sort_values("required", ascending=False)
        with st.expander(f"Itemized Receiving on {sel_dt} ({len(day_items)} items, sorted highest to lowest)"):
            st.dataframe(day_items, column_config={"required": st.column_config.NumberColumn("Required", format="%,.1f"), "delivered": st.column_config.NumberColumn("Delivered", format="%,.1f"), "pending": st.column_config.NumberColumn("Pending", format="%,.1f")}, use_container_width=True, hide_index=True)
            _xlsx_btn(day_items, "↓ Export Daily List (.xlsx)", f"Daily Receiving {sel_dt}", f"daily_receiving_{sel_dt}.xlsx", "dl_sum_day")

        c1, c2 = st.columns(2, gap="large")
        with c1:
            st.markdown('<div class="p3-panel-head">Top 12 Highest Receiving RM Items (KG)</div>', unsafe_allow_html=True)
            t12 = raw_rec[raw_rec["category"] == "RM"].groupby(["item_code", "item_name", "sub_category"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(12)
            if not t12.empty:
                t12["short"] = t12["item_name"].str.slice(0, 32)
                st.altair_chart(alt.Chart(t12).mark_bar(cornerRadiusEnd=4, color="#2563EB").encode(x=alt.X("required:Q", title="Required (KG)"), y=alt.Y("short:N", sort="-x", title=None), tooltip=["item_code", "item_name", "sub_category", alt.Tooltip("required:Q", format=",.1f")]).properties(height=300), use_container_width=True)
                st.dataframe(t12[["item_code", "item_name", "sub_category", "required"]], use_container_width=True, hide_index=True)
                _xlsx_btn(t12[["item_code", "item_name", "sub_category", "required"]], "↓ Export Top 12 RM (.xlsx)", "Top 12 Receiving RM Items", "top12_rm_receiving.xlsx", "dl_sum_t12")
        with c2:
            st.markdown('<div class="p3-panel-head">Top 10 Master Batch (MB) Receiving (KG)</div>', unsafe_allow_html=True)
            t10 = raw_rec[(raw_rec["category"] == "RM") & (raw_rec["sub_category"] == "MB")].groupby(["item_code", "item_name"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(10)
            if not t10.empty:
                t10["short"] = t10["item_name"].str.slice(0, 32)
                st.altair_chart(alt.Chart(t10).mark_bar(cornerRadiusEnd=4, color="#7C3AED").encode(x=alt.X("required:Q", title="Required (KG)"), y=alt.Y("short:N", sort="-x", title=None), tooltip=["item_code", "item_name", alt.Tooltip("required:Q", format=",.1f")]).properties(height=300), use_container_width=True)
                st.dataframe(t10[["item_code", "item_name", "required"]], use_container_width=True, hide_index=True)
                _xlsx_btn(t10[["item_code", "item_name", "required"]], "↓ Export Top 10 MB (.xlsx)", "Top 10 Master Batch Receiving", "top10_mb_receiving.xlsx", "dl_sum_t10")

    st.divider()
    st.markdown('<div class="p3-panel-head">On-Hand Stock Summary — P31 &amp; PB0 (By Category &amp; Sub-category)</div>', unsafe_allow_html=True)
    p31_rm_t = float(raw_p31[(raw_p31["category"] == "RM") & (raw_p31["unit"] == "KG")]["on_hand_qty"].sum()) / 1000.0 if not raw_p31.empty else 0.0
    pb0_rm_t = float(raw_pb0[(raw_pb0["category"] == "RM") & (raw_pb0["unit"] == "KG")]["on_hand_qty"].sum()) / 1000.0 if not raw_pb0.empty else 0.0
    p31_ctn = float(raw_p31[raw_p31["sub_category"] == "Carton"]["on_hand_qty"].sum()) if not raw_p31.empty else 0.0
    pb0_ctn = float(raw_pb0[raw_pb0["sub_category"] == "Carton"]["on_hand_qty"].sum()) if not raw_pb0.empty else 0.0
    pb0_poly = float(raw_pb0[(raw_pb0["sub_category"] == "Poly") & (raw_pb0["unit"] == "KG")]["on_hand_qty"].sum()) if not raw_pb0.empty else 0.0
    s6_df = pd.DataFrame([
        {"Metric": "P31-161-PF RM (Ton)", "UOM": "Ton", "On Hand": round(p31_rm_t, 2)},
        {"Metric": "PB0-161-PF RM (Ton)", "UOM": "Ton", "On Hand": round(pb0_rm_t, 2)},
        {"Metric": "P31-161-PF Carton (Pcs)", "UOM": "Pcs", "On Hand": round(p31_ctn, 2)},
        {"Metric": "PB0-161-PF Carton (Pcs)", "UOM": "Pcs", "On Hand": round(pb0_ctn, 2)},
        {"Metric": "PB0-161-PF Poly (KG)", "UOM": "KG", "On Hand": round(pb0_poly, 2)},
    ])
    s6_l, s6_r = st.columns([1.15, 1.0], gap="large")
    with s6_l:
        st.altair_chart(alt.Chart(s6_df).mark_bar(cornerRadiusEnd=4, color="#0284C7").encode(x=alt.X("On Hand:Q", title="On Hand Qty"), y=alt.Y("Metric:N", sort=None, title=None), tooltip=["Metric", "UOM", alt.Tooltip("On Hand:Q", format=",.2f")]).properties(height=215), use_container_width=True)
    with s6_r:
        st.dataframe(s6_df, column_config={"On Hand": st.column_config.NumberColumn(format="%,.2f")}, use_container_width=True, hide_index=True)
        _xlsx_btn(s6_df, "↓ Export Stock Summary (.xlsx)", "On-Hand Stock Summary P31 PB0", "onhand_stock_summary.xlsx", "dl_sum_s6")

    oh1, oh2 = st.columns(2, gap="large")
    with oh1:
        st.markdown('<div class="p3-panel-head">On Hand P31 — Top 20 RM KG Items</div>', unsafe_allow_html=True)
        t20 = raw_p31[(raw_p31["category"] == "RM") & (raw_p31["unit"] == "KG")].groupby(["item_code", "item_name", "sub_category"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not raw_p31.empty else pd.DataFrame()
        if not t20.empty:
            t20["short"] = t20["item_name"].str.slice(0, 30)
            st.altair_chart(alt.Chart(t20).mark_bar(cornerRadiusEnd=4, color="#059669").encode(x=alt.X("on_hand_qty:Q", title="On Hand (KG)"), y=alt.Y("short:N", sort="-x", title=None), tooltip=["item_code", "item_name", "sub_category", alt.Tooltip("on_hand_qty:Q", format=",.2f")]).properties(height=380), use_container_width=True)
        st.dataframe(t20[["item_code", "item_name", "sub_category", "on_hand_qty"]] if not t20.empty else t20, column_config={"on_hand_qty": st.column_config.NumberColumn("On Hand (KG)", format="%,.2f")}, use_container_width=True, hide_index=True)
        if not t20.empty: _xlsx_btn(t20[["item_code", "item_name", "sub_category", "on_hand_qty"]], "↓ Export P31 Top 20 (.xlsx)", "On Hand P31 Top 20 RM", "onhand_p31_top20.xlsx", "dl_sum_p31")
    with oh2:
        st.markdown('<div class="p3-panel-head">On Hand PB0 — Top 20 RM KG Items</div>', unsafe_allow_html=True)
        t20b = raw_pb0[(raw_pb0["category"] == "RM") & (raw_pb0["unit"] == "KG")].groupby(["item_code", "item_name", "sub_category"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not raw_pb0.empty else pd.DataFrame()
        if not t20b.empty:
            t20b["short"] = t20b["item_name"].str.slice(0, 30)
            st.altair_chart(alt.Chart(t20b).mark_bar(cornerRadiusEnd=4, color="#0D9488").encode(x=alt.X("on_hand_qty:Q", title="On Hand (KG)"), y=alt.Y("short:N", sort="-x", title=None), tooltip=["item_code", "item_name", "sub_category", alt.Tooltip("on_hand_qty:Q", format=",.2f")]).properties(height=380), use_container_width=True)
        st.dataframe(t20b[["item_code", "item_name", "sub_category", "on_hand_qty"]] if not t20b.empty else t20b, column_config={"on_hand_qty": st.column_config.NumberColumn("On Hand (KG)", format="%,.2f")}, use_container_width=True, hide_index=True)
        if not t20b.empty: _xlsx_btn(t20b[["item_code", "item_name", "sub_category", "on_hand_qty"]], "↓ Export PB0 Top 20 (.xlsx)", "On Hand PB0 Top 20 RM", "onhand_pb0_top20.xlsx", "dl_sum_pb0")

def render_chase_list(ch: pd.DataFrame) -> None:
    cf1, cf2, cf3, cf4 = st.columns([1.0, 1.1, 1.3, 1.0])
    org_f = cf1.multiselect("Org", sorted(ch["Org"].unique().tolist()) if not ch.empty else [], key="ch_org")
    cat_pool = ch[ch["Org"].isin(org_f)] if (not ch.empty and org_f) else ch
    cat_f = cf2.multiselect("Category", sorted(cat_pool["Category"].unique().tolist()) if not cat_pool.empty else [], key="ch_cat")
    sub_pool = cat_pool[cat_pool["Category"].isin(cat_f)] if (not cat_pool.empty and cat_f) else cat_pool
    sub_f = cf3.multiselect("Sub-category", sorted(sub_pool["Sub-category"].unique().tolist()) if not sub_pool.empty else [], key="ch_sub")
    view = ch.copy()
    if org_f: view = view[view["Org"].isin(org_f)]
    if cat_f: view = view[view["Category"].isin(cat_f)]
    if sub_f: view = view[view["Sub-category"].isin(sub_f)]
    with cf4:
        st.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        _xlsx_btn(view, "↓ Export Excel", "Chase List — Open ISO", "chase_list.xlsx", "dl_ch_xlsx", full_width=True)
    st.dataframe(
        decorate_status(view, "Item status now"),
        column_config={"Required": st.column_config.NumberColumn(format="%,.1f"), "Delivered": st.column_config.NumberColumn(format="%,.1f"), "Pending": st.column_config.NumberColumn(format="%,.1f")},
        use_container_width=True, hide_index=True, height=500,
    )


def render_daily_flow(dflow: pd.DataFrame) -> None:
    if not dflow.empty:
        melted = dflow.melt(id_vars=["Date"], value_vars=["Delivered", "Consumed"], var_name="Flow", value_name="KG")
        bars = alt.Chart(melted).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
            x=alt.X("Date:N", title="Date"), xOffset="Flow:N", y=alt.Y("KG:Q", title="Kilograms (KG)"),
            color=alt.Color("Flow:N", scale=alt.Scale(domain=["Delivered", "Consumed"], range=["#2563EB", "#F97316"]), legend=alt.Legend(orient="top", title=None)),
            tooltip=["Date", "Flow", alt.Tooltip("KG:Q", format=",.1f")],
        )
        req_line = alt.Chart(dflow).mark_line(color="#0F172A", strokeWidth=2.2, point=True).encode(
            x=alt.X("Date:N"), y=alt.Y("Required:Q"),
            tooltip=["Date", alt.Tooltip("Required:Q", title="Required (KG)", format=",.1f")],
        )
        st.caption("Blue = Delivered · Orange = Batch Consumed · Dark Line = ISO Required (KG)")
        st.altair_chart((bars + req_line).properties(height=350), use_container_width=True)
    st.dataframe(dflow, column_config={c: st.column_config.NumberColumn(format="%,.1f") for c in ["Required", "Delivered", "Pending", "Consumed", "Net (delivered - consumed)"]}, use_container_width=True, hide_index=True)
    _xlsx_btn(dflow, "↓ Export Daily Flow (.xlsx)", "Daily RM Flow (KG)", "daily_flow.xlsx", "dl_df_xlsx")

def render_working_capital(rec: dict, excess_days: int) -> None:
    ct, sc, idle = rec["control_tower"], rec["stock_cover"], rec["idle_stock"]
    wc_l, wc_r = st.columns([1.15, 1.0], gap="large")
    with wc_l:
        st.markdown(f'<div class="p3-panel-head">Idle Stock — Zero Issue ({len(idle)} items · BDT {ct["Idle Stock Value (BDT MN)"]:.2f}M)</div>', unsafe_allow_html=True)
        st.dataframe(idle, column_config={"Stock": st.column_config.NumberColumn(format="%,.1f"), "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f"), "Share of idle value (%)": st.column_config.ProgressColumn("Idle Share", min_value=0, max_value=25, format="%.2f%%")}, use_container_width=True, hide_index=True, height=500)
        _xlsx_btn(idle, "↓ Export Idle Stock (.xlsx)", "Idle Stock — Zero Issue", "idle_stock.xlsx", "dl_id_xlsx", ct["Period"])
    with wc_r:
        exc_df = sc[sc["Status"] == "EXCESS"].sort_values("Book value (BDT)", ascending=False) if not sc.empty else pd.DataFrame()
        st.markdown(f'<div class="p3-panel-head">Excess Cover — Above {excess_days}d ({len(exc_df)} items · BDT {ct["Excess Cover (BDT MN)"]:.2f}M)</div>', unsafe_allow_html=True)
        exc_view = exc_df[["Item code", "Item name", "Category", "Sub-category", "Total stock", "Cover (days)", "Book value (BDT)"]] if not exc_df.empty else exc_df
        st.dataframe(exc_view, column_config={"Total stock": st.column_config.NumberColumn(format="%,.1f"), "Cover (days)": st.column_config.NumberColumn(format="%,.0f d"), "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f")}, use_container_width=True, hide_index=True, height=500)
        _xlsx_btn(exc_view, "↓ Export Excess Cover (.xlsx)", f"Excess Cover Above {excess_days}d", "excess_cover.xlsx", "dl_exc_xlsx", ct["Period"])


def _refresh_after_sync(store, recompute_fn) -> int:
    fresh = fetch_master_lookup()
    store.master = fresh
    master_keys = {norm_code(k) for k in fresh.keys()}
    cand = extract_master_candidates(store.parsed)
    store.candidates = cand[~cand["item_code"].isin(master_keys)].reset_index(drop=True) if not cand.empty else cand
    recompute_fn(store)
    return len(fresh)


def render_triage(store, recompute_fn) -> None:
    candidates = store.candidates
    st.caption("Only unseen items from Receiving (.xlsx) and On-Hand (.xls) with non-numeric names appear here. Batch-only codes are excluded.")

    col_stat, col_btn = st.columns([3.5, 1.3])
    col_stat.info(f"Supabase `inv_item_master` synced: **{len(store.master):,}** items loaded in memory.")
    if col_btn.button("↻ Re-sync Master Now", use_container_width=True):
        try:
            total = _refresh_after_sync(store, recompute_fn)
            st.toast(f"Synced {total:,} master items from Supabase.")
            st.rerun()
        except Exception as e:
            st.error(f"Supabase sync failed: {e}")

    # 1. Unseen item discovery queue
    if candidates.empty:
        st.success("All named items from Receiving and On-Hand are already present in Supabase inv_item_master.")
    else:
        select_all = st.checkbox(f"Select all {len(candidates)} unseen items for approval", value=False, key="triage_sel_all")
        rows = []
        for _, r in candidates.iterrows():
            cat, sub = classify_item(r["item_name"], r["unit"], r["erp_category"])
            rows.append({
                "approve": select_all,
                "item_code": r.get("raw_code", r["item_code"]),
                "item_name": r["item_name"],
                "category": cat,
                "sub_category": sub,
                "source": f"{r['source_type']} ({r['org']})",
            })
        edited = st.data_editor(
            pd.DataFrame(rows),
            column_config={
                "approve": st.column_config.CheckboxColumn("Approve"),
                "item_code": st.column_config.TextColumn("Item Code", disabled=True),
                "category": st.column_config.SelectboxColumn("Category", options=["RM", "PM"], required=True),
                "sub_category": st.column_config.SelectboxColumn("Sub-category", options=RM_SUBCATEGORIES + PM_SUBCATEGORIES, required=True),
                "source": st.column_config.TextColumn("Source", disabled=True),
            },
            hide_index=True, use_container_width=True, key="triage_editor",
        )
        info_col, b_col = st.columns([2.2, 1.4])
        info_col.caption("Insert-only: new items can be classified without a password. Existing items cannot be overwritten here.")
        if b_col.button("Save New Items & Refresh Analysis", type="primary", use_container_width=True):
            approved = edited[edited["approve"]].to_dict("records")
            if not approved:
                st.warning("Check at least one item under 'Approve' first.")
            else:
                try:
                    count = insert_new_items(approved)
                    total = _refresh_after_sync(store, recompute_fn)
                    st.toast(f"Inserted {count} new item(s) and refreshed dashboard ({total:,} master items).")
                    st.rerun()
                except Exception as e:
                    st.error(f"Insert failed: {e}")

    # 2. Live Master Inspector + Password-Gated Inline Editor
    with st.expander(f"Inspect & Edit Live Supabase Master Table ({len(store.master):,} items)", expanded=store.master_unlocked):
        if not store.master:
            st.warning("Master table is empty in memory — check Supabase connection above.")
            return

        hdr_search, hdr_cat, hdr_edit = st.columns([2.4, 1.2, 1.4])
        mq = hdr_search.text_input("Search master database", placeholder="Filter by code, name, or sub-category...", key="master_search")
        m_cat = hdr_cat.multiselect("Filter Category", ["RM", "PM"], key="master_cat_f")

        with hdr_edit:
            st.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
            if not store.master_unlocked:
                with st.popover("✎ Edit Master (Password)", use_container_width=True):
                    epwd = st.text_input("EDIT_PASSWORD", type="password", key="master_unlock_pwd", placeholder="Enter password")
                    if st.button("Unlock Editor", type="primary", use_container_width=True):
                        if verify_edit_password(epwd):
                            store.master_unlocked = True
                            st.rerun()
                        else:
                            st.error("Invalid EDIT_PASSWORD.")
            else:
                if st.button("🔒 Lock Editor", use_container_width=True):
                    store.master_unlocked = False
                    st.rerun()

        m_df = pd.DataFrame([
            {"item_code": k, "item_name": v[0], "category": v[1], "sub_category": v[2]}
            for k, v in sorted(store.master.items())
        ])
        if m_cat:
            m_df = m_df[m_df["category"].isin(m_cat)]
        if mq.strip():
            ql = mq.strip().lower()
            m_df = m_df[
                m_df["item_code"].str.lower().str.contains(ql)
                | m_df["item_name"].str.lower().str.contains(ql)
                | m_df["sub_category"].str.lower().str.contains(ql)
            ]

        if not store.master_unlocked:
            st.dataframe(m_df, use_container_width=True, hide_index=True, height=380)
        else:
            st.info("🔓 **Edit Mode Active** — Modify any Item Name, Category, or Sub-category below, or add a new row at the bottom. Only changed/added rows are upserted to Supabase.")
            edited_m = st.data_editor(
                m_df,
                column_config={
                    "item_code": st.column_config.TextColumn("Item Code", required=True),
                    "item_name": st.column_config.TextColumn("Item Name", required=True),
                    "category": st.column_config.SelectboxColumn("Category", options=["RM", "PM"], required=True),
                    "sub_category": st.column_config.SelectboxColumn("Sub-category", options=RM_SUBCATEGORIES + PM_SUBCATEGORIES, required=True),
                },
                num_rows="dynamic", hide_index=True, use_container_width=True, height=420, key="master_live_editor",
            )
            changed_rows: list[dict[str, str]] = []
            for _, row in edited_m.iterrows():
                c_val = str(row.get("item_code") or "").strip()
                n_val = str(row.get("item_name") or "").strip()
                cat_v = str(row.get("category") or "").strip()
                sub_v = str(row.get("sub_category") or "").strip()
                if not c_val or not n_val:
                    continue
                orig = store.master.get(c_val)
                if orig is None or orig != (n_val, cat_v, sub_v):
                    changed_rows.append({"item_code": c_val, "item_name": n_val, "category": cat_v, "sub_category": sub_v})

            s_l, s_r = st.columns([2.5, 1.5])
            if changed_rows:
                s_l.warning(f"**{len(changed_rows)} modified / new row(s)** ready to save to Supabase.")
            else:
                s_l.caption("No unsaved changes yet.")
            if s_r.button("Save Changes & Refresh Dashboard", type="primary", disabled=(not changed_rows), use_container_width=True):
                try:
                    count = upsert_approved_items(changed_rows)
                    total = _refresh_after_sync(store, recompute_fn)
                    st.toast(f"Updated {count} item(s) in Supabase & refreshed analysis ({total:,} total items).")
                    st.rerun()
                except Exception as e:
                    st.error(f"Save failed: {e}")
