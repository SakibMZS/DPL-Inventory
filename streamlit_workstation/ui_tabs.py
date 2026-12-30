from __future__ import annotations

import altair as alt
import pandas as pd
import streamlit as st
from parsers import extract_master_candidates, norm_code
from reconciler import PM_SUBCATEGORIES, RM_SUBCATEGORIES, classify_item
from supabase_master import fetch_master_lookup, insert_new_items, upsert_approved_items, verify_edit_password
from table_exporter import build_styled_table_xlsx
from ui_theme import decorate_status, kpi_card, style_chart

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



def _hbar_labeled(df: pd.DataFrame, x_col: str, y_col: str, color: str, x_title: str, dark_mode: bool, fmt: str = ",.0f") -> alt.LayerChart:
    d = df.copy()
    d["_short"] = d[y_col].astype(str).str.slice(0, 32)
    d["_val_lbl"] = d[x_col].map(lambda v: format(float(v), fmt))
    order = d["_short"].tolist()
    max_x = float(d[x_col].max()) * 1.18 if not d.empty else 10.0
    y_enc = alt.Y("_short:N", sort=order, title=None, axis=alt.Axis(labelOverlap=False))
    bars = alt.Chart(d).mark_bar(cornerRadiusEnd=5, color=color, size=16).encode(
        x=alt.X(f"{x_col}:Q", title=x_title, scale=alt.Scale(domain=[0, max(max_x, 1.0)])),
        y=y_enc,
        tooltip=[y_col, alt.Tooltip(f"{x_col}:Q", format=fmt)],
    )
    lbls = alt.Chart(d).mark_text(align="left", dx=6, fontSize=11, fontWeight="bold", color="#E2E8F0" if dark_mode else "#1E293B").encode(
        x=alt.X(f"{x_col}:Q"), y=y_enc, text="_val_lbl:N",
    )
    return style_chart((bars + lbls).properties(height=max(280, len(d) * 28)), dark_mode)


def render_overview(rec: dict, store) -> None:
    dm = getattr(store, "dark_mode", True)
    ct, sc = rec["control_tower"], rec["stock_cover"]
    ch, idle = rec.get("chase_list", pd.DataFrame()), rec.get("idle_stock", pd.DataFrame())
    org_imb = rec.get("org_imbalance", pd.DataFrame())
    rm_risk = sc[(sc["Category"] == "RM") & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])] if not sc.empty else pd.DataFrame()
    pm_risk = sc[(sc["Category"] == "PM") & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])] if not sc.empty else pd.DataFrame()

    if ct.get("Unknown items", 0) > 0:
        st.error(f"⚠ **{ct['Unknown items']} unmapped active code(s)** found in Batch files are missing from Supabase `inv_item_master` and excluded from RM/PM alerts. Check **Stock Cover → Unmapped / Unknown Items Audit**.")

    # Row 1: Chart 1 (RM Coverage Runway with OUT labels) + Executive Brief
    c_chart, c_brief = st.columns([1.85, 1.15], gap="large")
    with c_chart:
        h_l, h_r = st.columns([2.0, 1.8])
        h_l.markdown('<div class="p3-panel-head">1. RM Coverage Runway (Days of Cover)</div>', unsafe_allow_html=True)
        mode = h_r.radio("Runway view", ["Lowest Cover", "Top 10 Used"], horizontal=True, label_visibility="collapsed", key="ov_runway_mode")
        rm_act = sc[(sc["Category"] == "RM") & (sc["Daily use"] > 0)].copy() if not sc.empty else pd.DataFrame()
        if not rm_act.empty:
            rm_act["Cover (days)"] = rm_act["Cover (days)"].fillna(0.0)
            rm_act["Cover capped"] = rm_act["Cover (days)"].clip(upper=60.0)
            rm_act["Bar label"] = rm_act.apply(lambda r: "OUT" if r["Status"] == "STOCK-OUT" else f"{r['Cover (days)']:.1f}d", axis=1)
            rm_act["Short name"] = rm_act["Item name"].str.slice(0, 32)
            if mode == "Top 10 Used":
                runway = rm_act.sort_values("Daily use", ascending=False).head(10)
            else:
                runway = rm_act.sort_values(["Cover (days)", "Daily use"], ascending=[True, False]).head(12)
            ordered_names = runway["Short name"].tolist()
            max_x = max(float(store.target_days) + 4.0, min(66.0, float(runway["Cover capped"].max()) + 8.0))
            y_enc = alt.Y("Short name:N", sort=ordered_names, title=None, axis=alt.Axis(labelOverlap=False))
            bars = alt.Chart(runway).mark_bar(cornerRadiusEnd=5, size=16).encode(
                x=alt.X("Cover capped:Q", title="Cover Days", scale=alt.Scale(domain=[0, max_x])),
                y=y_enc,
                color=alt.Color("Status:N", scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS"], range=["#EF4444", "#F97316", "#F59E0B", "#10B981", "#3B82F6"]), legend=alt.Legend(orient="top", title=None)),
                tooltip=["Item code", "Item name", "Sub-category", alt.Tooltip("Total stock:Q", format=",.1f"), alt.Tooltip("Daily use:Q", format=",.1f"), alt.Tooltip("Cover (days):Q", format=",.1f"), alt.Tooltip("Suggested order:Q", format=",.0f"), "Status"],
            )
            lbls = alt.Chart(runway).mark_text(align="left", dx=6, fontSize=12, fontWeight="bold").encode(
                x=alt.X("Cover capped:Q"), y=y_enc, text="Bar label:N",
                color=alt.condition(alt.datum.Status == "STOCK-OUT", alt.value("#EF4444"), alt.value("#E2E8F0" if dm else "#1E293B")),
            )
            rules = alt.Chart(pd.DataFrame({"Threshold": [store.crit_days, store.low_days, store.target_days]})).mark_rule(strokeDash=[4, 4], color="#64748B", strokeWidth=1.2).encode(x="Threshold:Q")
            st.altair_chart(style_chart((bars + lbls + rules).properties(height=max(340, len(runway) * 32)), dm), use_container_width=True)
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
            f"• Open ISO Pending: {ct['RM ISO Pending (TON)']:.2f} T RM ({ct['RM ISO Pending (%)']}%) | {ct['PM ISO Pending (PCS)']:,} PCS PM ({ct['Open Chase Entries']} entries)\n"
            f"• Tied-Up Capital: Idle BDT {ct['Idle Stock Value (BDT MN)']:.2f}M ({ct['Idle Items']} items) | Excess BDT {ct['Excess Cover (BDT MN)']:.2f}M ({ct['Excess Items']} items)"
        )
        st.markdown(f'<div class="p3-brief">{brief.replace(chr(10), "<br>")}</div>', unsafe_allow_html=True)
        with st.expander("Copy Plain Text for WhatsApp / Email"): st.code(brief, language=None)
        if not sc.empty:
            st.markdown('<div class="p3-panel-head" style="margin-top:0.8rem;">Catalog Status Mix</div>', unsafe_allow_html=True)
            mix = sc["Status"].value_counts().reset_index(); mix.columns = ["Status", "Items"]
            st.altair_chart(style_chart(alt.Chart(mix).mark_bar(cornerRadiusEnd=4, height=16).encode(x=alt.X("Items:Q", title=None), y=alt.Y("Status:N", sort="-x", title=None), color=alt.Color("Status:N", scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS", "NO USE", "ON ORDER", "NIL"], range=["#EF4444", "#F97316", "#F59E0B", "#10B981", "#3B82F6", "#94A3B8", "#8B5CF6", "#475569"]), legend=None), tooltip=["Status", "Items"]).properties(height=165), dm), use_container_width=True)

    # Row 2: Chart 2 (P31 vs PB0 Transfer Radar) + Chart 3 (Risk & Capital Bubble Matrix)
    st.divider()
    g2, g3 = st.columns([1.05, 1.25], gap="large")
    with g2:
        t_l, t_r = st.columns([2.2, 1.0])
        t_l.markdown('<div class="p3-panel-head">2. P31 vs. PB0 Imbalance — Transfer Radar</div>', unsafe_allow_html=True)
        imb_cat = t_r.radio("Transfer Cat", ["RM", "PM"], horizontal=True, label_visibility="collapsed", key="ov_imb_cat")
        org_imb_f = org_imb[org_imb["Category"] == imb_cat] if (not org_imb.empty and "Category" in org_imb.columns) else org_imb
        if org_imb_f.empty:
            st.success(f"No single-org {imb_cat} shortages with surplus in the opposite org.")
        else:
            imb_top = org_imb_f.head(8).copy()
            imb_top["Short name"] = imb_top["Item name"].str.slice(0, 26)
            melted_imb = imb_top.melt(id_vars=["Short name", "Item name", "Suggestion"], value_vars=["Stock P31 (KG)", "Stock PB0 (KG)"], var_name="Org", value_name="KG")
            c_imb = alt.Chart(melted_imb).mark_bar(cornerRadiusEnd=4).encode(
                x=alt.X("KG:Q", title="Stock On Hand (KG)"),
                y=alt.Y("Short name:N", title=None, axis=alt.Axis(labelOverlap=False)),
                yOffset="Org:N",
                color=alt.Color("Org:N", scale=alt.Scale(domain=["Stock P31 (KG)", "Stock PB0 (KG)"], range=["#38BDF8", "#F59E0B"]), legend=alt.Legend(orient="top", title=None)),
                tooltip=["Item name", "Org", alt.Tooltip("KG:Q", format=",.1f"), "Suggestion"],
            ).properties(height=270)
            st.altair_chart(style_chart(c_imb, dm), use_container_width=True)
            with st.expander(f"View {len(org_imb_f)} Org Transfer Opportunity(s)"):
                st.dataframe(org_imb_f, use_container_width=True, hide_index=True)

    with g3:
        st.markdown('<div class="p3-panel-head">3. RM Risk &amp; Capital Matrix (Cover vs. Daily Burn)</div>', unsafe_allow_html=True)
        bub_df = sc[(sc["Category"] == "RM") & (sc["Daily use"] > 0)].copy() if not sc.empty else pd.DataFrame()
        if not bub_df.empty:
            bub_df["Cover capped"] = bub_df["Cover (days)"].fillna(0.0).clip(upper=120.0)
            bub_df["Value (BDT M)"] = (bub_df["Book value (BDT)"] / 1e6).round(2)
            c_bub = alt.Chart(bub_df).mark_circle(opacity=0.82, stroke="#0F172A", strokeWidth=0.6).encode(
                x=alt.X("Cover capped:Q", title="Days of Cover (capped at 120d)", scale=alt.Scale(domain=[-2, 125])),
                y=alt.Y("Daily use:Q", title="Daily Use (KG / day)"),
                size=alt.Size("Book value (BDT):Q", title="Book Value", scale=alt.Scale(range=[45, 700]), legend=None),
                color=alt.Color("Status:N", scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS"], range=["#EF4444", "#F97316", "#F59E0B", "#10B981", "#3B82F6"]), legend=alt.Legend(orient="top", title=None)),
                tooltip=["Item code", "Item name", "Sub-category", alt.Tooltip("Cover (days):Q", format=",.1f"), alt.Tooltip("Daily use:Q", format=",.1f"), alt.Tooltip("Value (BDT M):Q", format=",.2f"), "Status"],
            ).properties(height=270)
            st.altair_chart(style_chart(c_bub, dm), use_container_width=True)
        else:
            st.info("No active RM items to plot.")

    # Full-width stacked action tables (Status pinned first)
    st.divider()
    st.markdown('<div class="p3-panel-head">Order / Expedite Now — Raw Materials at Risk</div>', unsafe_allow_html=True)
    if rm_risk.empty: st.success("All active raw materials are above the Low cover threshold.")
    else:
        rm_exp = rm_risk[["Status", "Item code", "Item name", "Sub-category", "Total stock", "Daily use", "Cover (days)", "ISO pending", "Suggested order"]]
        st.dataframe(decorate_status(rm_exp), column_config={"Total stock": st.column_config.NumberColumn("Stock (KG)", format="%,.1f"), "Daily use": st.column_config.NumberColumn("Daily (KG)", format="%,.1f"), "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=30, format="%.1f d"), "ISO pending": st.column_config.NumberColumn("ISO Pend", format="%,.1f"), "Suggested order": st.column_config.NumberColumn("Order Qty", format="%,.0f")}, use_container_width=True, hide_index=True)
        _xlsx_btn(rm_exp, "↓ Export RM Risk (.xlsx)", "Raw Materials at Risk", "rm_at_risk.xlsx", "dl_ov_rm", ct["Period"])

    st.markdown('<div class="p3-panel-head" style="margin-top:1rem;">Packing Materials at Risk</div>', unsafe_allow_html=True)
    if pm_risk.empty: st.success("No packing materials below the Low cover threshold.")
    else:
        pm_exp = pm_risk[["Status", "Item code", "Item name", "Sub-category", "Total stock", "Daily use", "Cover (days)", "ISO pending", "Suggested order"]]
        st.dataframe(decorate_status(pm_exp), column_config={"Total stock": st.column_config.NumberColumn("Stock", format="%,.0f"), "Daily use": st.column_config.NumberColumn("Daily", format="%,.1f"), "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=30, format="%.1f d"), "ISO pending": st.column_config.NumberColumn("ISO Pend", format="%,.0f"), "Suggested order": st.column_config.NumberColumn("Order Qty", format="%,.0f")}, use_container_width=True, hide_index=True)
        _xlsx_btn(pm_exp, "↓ Export PM Risk (.xlsx)", "Packing Materials at Risk", "pm_at_risk.xlsx", "dl_ov_pm", ct["Period"])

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


def render_summary(rec: dict, dark_mode: bool = True) -> None:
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
                st.altair_chart(_hbar_labeled(t12, "required", "short", "#3B82F6", "Required (KG)", dark_mode), use_container_width=True)
                st.dataframe(t12[["item_code", "item_name", "sub_category", "required"]], use_container_width=True, hide_index=True)
                _xlsx_btn(t12[["item_code", "item_name", "sub_category", "required"]], "↓ Export Top 12 RM (.xlsx)", "Top 12 Receiving RM Items", "top12_rm_receiving.xlsx", "dl_sum_t12")
        with c2:
            st.markdown('<div class="p3-panel-head">Top 10 Master Batch (MB) Receiving (KG)</div>', unsafe_allow_html=True)
            t10 = raw_rec[(raw_rec["category"] == "RM") & (raw_rec["sub_category"] == "MB")].groupby(["item_code", "item_name"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(10)
            if not t10.empty:
                t10["short"] = t10["item_name"].str.slice(0, 32)
                st.altair_chart(_hbar_labeled(t10, "required", "short", "#8B5CF6", "Required (KG)", dark_mode), use_container_width=True)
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
    sc_pm = rec.get("stock_cover", pd.DataFrame())
    if not sc_pm.empty:
        pm_only = sc_pm[sc_pm["Category"] == "PM"].copy()
        if "Unit" in pm_only.columns:
            pm_only = pm_only[pm_only["Unit"] == "PCS"]
        pm_p31 = pm_only[pm_only["Stock P31"] > 0].sort_values("Stock P31", ascending=False).head(15)
        pm_pb0 = pm_only[pm_only["Stock PB0"] > 0].sort_values("Stock PB0", ascending=False).head(15)
        pc1, pc2 = st.columns(2, gap="large")
        with pc1:
            st.markdown('<div class="p3-panel-head">On Hand P31 — Top 15 PM Items (PCS)</div>', unsafe_allow_html=True)
            if pm_p31.empty: st.info("No P31 PM (PCS) stock on hand.")
            else: st.altair_chart(_hbar_labeled(pm_p31, "Stock P31", "Item name", "#38BDF8", "On Hand (PCS)", dark_mode), use_container_width=True)
        with pc2:
            st.markdown('<div class="p3-panel-head">On Hand PB0 — Top 15 PM Items (PCS)</div>', unsafe_allow_html=True)
            if pm_pb0.empty: st.info("No PB0 PM (PCS) stock on hand.")
            else: st.altair_chart(_hbar_labeled(pm_pb0, "Stock PB0", "Item name", "#F59E0B", "On Hand (PCS)", dark_mode), use_container_width=True)

    org_cards = "".join([
        kpi_card("P31 Export RM", f"{p31_rm_t:,.2f} T", "On-Hand KG / 1,000", "P31", "rgba(56,189,248,0.14)", "#38BDF8"),
        kpi_card("PB0 Domestic RM", f"{pb0_rm_t:,.2f} T", "On-Hand KG / 1,000", "PB0", "rgba(245,158,11,0.14)", "#F59E0B"),
        kpi_card("P31 Export Carton", f"{p31_ctn:,.0f}", "Pieces on hand", "PCS", "rgba(16,185,129,0.14)", "#10B981"),
        kpi_card("PB0 Domestic Carton", f"{pb0_ctn:,.0f}", "Pieces on hand", "PCS", "rgba(139,92,246,0.14)", "#A78BFA"),
        kpi_card("PB0 Domestic Poly", f"{pb0_poly:,.1f} KG", "Poly film / bags", "KG", "rgba(236,72,153,0.14)", "#F472B6"),
    ])
    st.markdown(f'<div class="p3-org-grid">{org_cards}</div>', unsafe_allow_html=True)
    _xlsx_btn(s6_df, "↓ Export Stock Summary (.xlsx)", "On-Hand Stock Summary P31 PB0", "onhand_stock_summary.xlsx", "dl_sum_s6")

    oh1, oh2 = st.columns(2, gap="large")
    with oh1:
        st.markdown('<div class="p3-panel-head">On Hand P31 — Top 20 RM KG Items</div>', unsafe_allow_html=True)
        t20 = raw_p31[(raw_p31["category"] == "RM") & (raw_p31["unit"] == "KG")].groupby(["item_code", "item_name", "sub_category"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not raw_p31.empty else pd.DataFrame()
        if not t20.empty:
            t20["short"] = t20["item_name"].str.slice(0, 30)
            st.altair_chart(_hbar_labeled(t20, "on_hand_qty", "short", "#10B981", "On Hand (KG)", dark_mode), use_container_width=True)
        st.dataframe(t20[["item_code", "item_name", "sub_category", "on_hand_qty"]] if not t20.empty else t20, column_config={"on_hand_qty": st.column_config.NumberColumn("On Hand (KG)", format="%,.2f")}, use_container_width=True, hide_index=True)
        if not t20.empty: _xlsx_btn(t20[["item_code", "item_name", "sub_category", "on_hand_qty"]], "↓ Export P31 Top 20 (.xlsx)", "On Hand P31 Top 20 RM", "onhand_p31_top20.xlsx", "dl_sum_p31")
    with oh2:
        st.markdown('<div class="p3-panel-head">On Hand PB0 — Top 20 RM KG Items</div>', unsafe_allow_html=True)
        t20b = raw_pb0[(raw_pb0["category"] == "RM") & (raw_pb0["unit"] == "KG")].groupby(["item_code", "item_name", "sub_category"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not raw_pb0.empty else pd.DataFrame()
        if not t20b.empty:
            t20b["short"] = t20b["item_name"].str.slice(0, 30)
            st.altair_chart(_hbar_labeled(t20b, "on_hand_qty", "short", "#14B8A6", "On Hand (KG)", dark_mode), use_container_width=True)
        st.dataframe(t20b[["item_code", "item_name", "sub_category", "on_hand_qty"]] if not t20b.empty else t20b, column_config={"on_hand_qty": st.column_config.NumberColumn("On Hand (KG)", format="%,.2f")}, use_container_width=True, hide_index=True)
        if not t20b.empty: _xlsx_btn(t20b[["item_code", "item_name", "sub_category", "on_hand_qty"]], "↓ Export PB0 Top 20 (.xlsx)", "On Hand PB0 Top 20 RM", "onhand_pb0_top20.xlsx", "dl_sum_pb0")

def render_chase_list(ch: pd.DataFrame, dark_mode: bool = True) -> None:
    if not ch.empty and "Action" in ch.columns:
        def _act_stats(lbl: str) -> tuple[int, float]:
            sub = ch[ch["Action"] == lbl]
            rm_t = float(sub[sub["Category"] == "RM"]["Pending"].sum()) / 1000.0 if not sub.empty else 0.0
            return int(len(sub)), rm_t

        u_n, u_t = _act_stats("Urgent — Follow Up")
        r_n, r_t = _act_stats("Regular Follow-Up")
        s_n, s_t = _act_stats("Stop — Excess Stock")

        cards_html = "".join([
            kpi_card("Urgent — Follow Up", f"{u_n} entries · {u_t:.2f} T RM", "Stock-out or critical stock; push stores now", "URGENT", "rgba(239,68,68,0.16)", "#EF4444"),
            kpi_card("Regular Follow-Up", f"{r_n} entries · {r_t:.2f} T RM", "Stock is OK or low; standard delivery", "REGULAR", "rgba(56,189,248,0.16)", "#38BDF8"),
            kpi_card("Stop — Excess Stock", f"{s_n} entries · {s_t:.2f} T RM", "Already have >90d stock; hold or cancel request", "EXCESS", "rgba(245,158,11,0.16)", "#F59E0B"),
        ])
        st.markdown(f'<div style="display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:0.8rem;margin-bottom:1rem;">{cards_html}</div>', unsafe_allow_html=True)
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


def render_daily_flow(rec: dict, dark_mode: bool = True) -> None:
    dflow = rec.get("daily_flow", pd.DataFrame())
    raw_rec = rec.get("raw_receiving", pd.DataFrame())
    raw_bat = rec.get("raw_batch_use", pd.DataFrame())
    master_raw = rec.get("master_raw", {})
    master_names = {norm_code(k): v[0] for k, v in master_raw.items() if norm_code(k)}

    if not dflow.empty:
        avg_con = float(dflow["Consumed"].mean())
        melted = dflow.melt(id_vars=["Date"], value_vars=["Delivered", "Consumed"], var_name="Flow", value_name="KG")
        bars = alt.Chart(melted).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
            x=alt.X("Date:N", title="Date"), xOffset="Flow:N", y=alt.Y("KG:Q", title="Kilograms (KG)"),
            color=alt.Color("Flow:N", scale=alt.Scale(domain=["Delivered", "Consumed"], range=["#38BDF8", "#F97316"]), legend=alt.Legend(orient="top", title=None)),
            tooltip=["Date", "Flow", alt.Tooltip("KG:Q", format=",.1f")],
        )
        req_line = alt.Chart(dflow).mark_line(color="#E2E8F0" if dark_mode else "#0F172A", strokeWidth=2.0, point=True).encode(
            x=alt.X("Date:N"), y=alt.Y("Required:Q"),
            tooltip=["Date", alt.Tooltip("Required:Q", title="Required (KG)", format=",.1f")],
        )
        avg_rule = alt.Chart(pd.DataFrame({"Avg": [avg_con]})).mark_rule(strokeDash=[5, 4], color="#EF4444", strokeWidth=1.5).encode(y="Avg:Q")
        spikes = dflow[dflow["Consumed"] > avg_con * 2.0]
        spike_note = f" · ⚠ {len(spikes)} spike day(s) > 2× avg ({', '.join(spikes['Date'].tolist())})" if not spikes.empty else ""
        st.caption(f"Blue = Delivered · Orange = Consumed · Dashed Red = Avg Daily Consumption ({avg_con:,.0f} KG/d){spike_note}")
        st.altair_chart(style_chart((bars + req_line + avg_rule).properties(height=360), dark_mode), use_container_width=True)

    st.dataframe(dflow, column_config={c: st.column_config.NumberColumn(format="%,.1f") for c in ["Required", "Delivered", "Pending", "Consumed", "Net (delivered - consumed)"]}, use_container_width=True, hide_index=True)
    _xlsx_btn(dflow, "↓ Export Daily Flow (.xlsx)", "Daily RM Flow (KG)", "daily_flow.xlsx", "dl_df_xlsx")

    # Specific Day Breakdown
    if dflow.empty:
        return
    st.divider()
    st.markdown('<div class="p3-panel-head">Specific Day Breakdown — Stats &amp; All Transactions</div>', unsafe_allow_html=True)

    avail_dates = sorted(dflow["Date"].dropna().unique().tolist(), reverse=True)
    dc1, dc2, dc3 = st.columns([1.4, 1.2, 1.2], gap="small")
    sel_day = dc1.selectbox("Select Date", avail_dates, index=0, key="df_day_sel")
    day_cat = dc2.selectbox("Category Filter", ["All", "RM", "PM"], index=0, key="df_day_cat")
    day_org = dc3.selectbox("Org Filter", ["All", "P31", "PB0"], index=0, key="df_day_org")
    sel_ts = pd.Timestamp(sel_day)

    day_rec = raw_rec[raw_rec["need_by"] == sel_ts].copy() if (not raw_rec.empty and "need_by" in raw_rec.columns) else pd.DataFrame()
    day_bat = raw_bat[raw_bat["tx_date"] == sel_ts].copy() if (not raw_bat.empty and "tx_date" in raw_bat.columns) else pd.DataFrame()

    if day_cat != "All":
        if not day_rec.empty: day_rec = day_rec[day_rec["category"] == day_cat]
        if not day_bat.empty: day_bat = day_bat[day_bat["category"] == day_cat]
    if day_org != "All":
        if not day_rec.empty: day_rec = day_rec[day_rec["org"] == day_org]
        if not day_bat.empty: day_bat = day_bat[day_bat["org"] == day_org]

    rm_rec_d = day_rec[day_rec["category"] == "RM"] if not day_rec.empty else pd.DataFrame()
    rm_bat_d = day_bat[(day_bat["category"] == "RM") & (day_bat["unit"] == "KG")] if not day_bat.empty else pd.DataFrame()
    d_req = float(rm_rec_d["required"].sum()) if not rm_rec_d.empty else 0.0
    d_dlv = float(rm_rec_d["delivered"].sum()) if not rm_rec_d.empty else 0.0
    d_pnd = float(rm_rec_d["pending"].sum()) if not rm_rec_d.empty else 0.0
    d_con = max(0.0, -float(rm_bat_d["tx_qty"].sum())) if not rm_bat_d.empty else 0.0
    d_net = d_dlv - d_con

    day_cards = "".join([
        kpi_card("RM Required", f"{d_req:,.1f} KG", f"{len(day_rec)} receiving entry(s)", sel_day, "rgba(56,189,248,0.14)", "#38BDF8"),
        kpi_card("RM Delivered", f"{d_dlv:,.1f} KG", "Issued against ISO", "INFLOW", "rgba(16,185,129,0.14)", "#10B981"),
        kpi_card("RM Pending", f"{d_pnd:,.1f} KG", "Open from this date", "PENDING", "rgba(245,158,11,0.14)", "#F59E0B"),
        kpi_card("RM Consumed", f"{d_con:,.1f} KG", f"{len(day_bat)} batch tx(s)", "OUTFLOW", "rgba(249,115,22,0.14)", "#F97316"),
        kpi_card("Net RM Flow", f"{d_net:+,.1f} KG", "Delivered − Consumed", "NET", "rgba(16,185,129,0.14)" if d_net >= 0 else "rgba(239,68,68,0.14)", "#10B981" if d_net >= 0 else "#EF4444"),
    ])
    st.markdown(f'<div class="p3-org-grid">{day_cards}</div>', unsafe_allow_html=True)

    st.markdown(f'<div class="p3-panel-head">Receiving Transactions on {sel_day} ({len(day_rec)} entries)</div>', unsafe_allow_html=True)
    if day_rec.empty:
        st.info(f"No receiving entries on {sel_day} for the selected filters.")
    else:
        rec_view = day_rec[["org", "category", "sub_category", "item_code", "item_name", "unit", "required", "delivered", "pending", "order_no", "cause"]].rename(columns={
            "org": "Org", "category": "Category", "sub_category": "Sub-category", "item_code": "Item code", "item_name": "Item name",
            "unit": "Unit", "required": "Required", "delivered": "Delivered", "pending": "Pending", "order_no": "Order number", "cause": "Cause noted",
        }).sort_values("Required", ascending=False)
        st.dataframe(rec_view, column_config={"Required": st.column_config.NumberColumn(format="%,.1f"), "Delivered": st.column_config.NumberColumn(format="%,.1f"), "Pending": st.column_config.NumberColumn(format="%,.1f")}, use_container_width=True, hide_index=True)
        _xlsx_btn(rec_view, f"↓ Export {sel_day} Receiving (.xlsx)", f"Receiving Transactions {sel_day}", f"receiving_{sel_day}.xlsx", "dl_df_day_rec")

    st.markdown(f'<div class="p3-panel-head" style="margin-top:0.8rem;">Batch Consumption Transactions on {sel_day} ({len(day_bat)} entries)</div>', unsafe_allow_html=True)
    if day_bat.empty:
        st.info(f"No batch WIP Issue / Return transactions on {sel_day} for the selected filters.")
    else:
        day_bat["Item name"] = day_bat["item_code"].map(lambda c: master_names.get(c, f"Unknown ({c})"))
        day_bat["Consumed Qty"] = (-day_bat["tx_qty"]).round(2)
        bat_view = day_bat[["org", "category", "sub_category", "item_code", "Item name", "unit", "tx_type", "Consumed Qty", "subinventory"]].rename(columns={
            "org": "Org", "category": "Category", "sub_category": "Sub-category", "item_code": "Item code",
            "unit": "Unit", "tx_type": "Tx Type", "subinventory": "Subinventory",
        }).sort_values("Consumed Qty", ascending=False)
        st.dataframe(bat_view, column_config={"Consumed Qty": st.column_config.NumberColumn(format="%,.2f")}, use_container_width=True, hide_index=True)
        _xlsx_btn(bat_view, f"↓ Export {sel_day} Batch Tx (.xlsx)", f"Batch Transactions {sel_day}", f"batch_tx_{sel_day}.xlsx", "dl_df_day_bat")


def render_working_capital(rec: dict, excess_days: int, dark_mode: bool = True) -> None:
    sc_wc = rec.get("stock_cover", pd.DataFrame())
    if not sc_wc.empty and "Book value (BDT)" in sc_wc.columns:
        cap_df = sc_wc[sc_wc["Book value (BDT)"] > 0].copy()
        cap_df["Capital Type"] = cap_df["Status"].map(lambda s: "Idle (No Use)" if s == "NO USE" else ("Excess (>Limit)" if s == "EXCESS" else "Active / Healthy"))
        cap_grp = cap_df.groupby(["Sub-category", "Capital Type"], as_index=False)["Book value (BDT)"].sum()
        cap_grp["BDT (MN)"] = (cap_grp["Book value (BDT)"] / 1e6).round(2)
        st.markdown('<div class="p3-panel-head">Capital Breakdown by Sub-category (Active vs. Excess vs. Idle · BDT MN)</div>', unsafe_allow_html=True)
        c_cap = alt.Chart(cap_grp).mark_bar(cornerRadiusEnd=3).encode(
            x=alt.X("BDT (MN):Q", title="Book Value (BDT Million)"),
            y=alt.Y("Sub-category:N", sort="-x", title=None),
            color=alt.Color("Capital Type:N", scale=alt.Scale(domain=["Active / Healthy", "Excess (>Limit)", "Idle (No Use)"], range=["#10B981", "#3B82F6", "#94A3B8"]), legend=alt.Legend(orient="top", title=None)),
            tooltip=["Sub-category", "Capital Type", alt.Tooltip("BDT (MN):Q", format=",.2f")],
        ).properties(height=250)
        st.altair_chart(style_chart(c_cap, dark_mode), use_container_width=True)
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
