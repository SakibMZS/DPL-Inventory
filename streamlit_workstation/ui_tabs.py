from __future__ import annotations

import altair as alt
import pandas as pd
import streamlit as st
from reconciler import PM_SUBCATEGORIES, RM_SUBCATEGORIES, classify_item
from parsers import extract_master_candidates, norm_code
from supabase_master import fetch_master_lookup, upsert_approved_items, verify_edit_password
from ui_theme import decorate_status


def render_overview(rec: dict, store) -> None:
    ct, sc = rec["control_tower"], rec["stock_cover"]
    rm_risk = sc[sc["Group"].str.startswith("RM", na=False) & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])] if not sc.empty else pd.DataFrame()
    pm_risk = sc[(sc["Group"] == "PM") & sc["Status"].isin(["STOCK-OUT", "CRITICAL", "LOW"])] if not sc.empty else pd.DataFrame()

    c_chart, c_brief = st.columns([1.85, 1.15], gap="large")
    with c_chart:
        st.markdown('<div class="p3-panel-head">RM Coverage Runway — Lowest Cover Active Materials (Days)</div>', unsafe_allow_html=True)
        rm_act = sc[sc["Group"].str.startswith("RM", na=False) & (sc["Daily use"] > 0)].copy() if not sc.empty else pd.DataFrame()
        if not rm_act.empty:
            rm_act["Cover (days)"] = rm_act["Cover (days)"].fillna(0.0)
            rm_act["Cover capped"] = rm_act["Cover (days)"].clip(upper=60.0)
            rm_act["Short name"] = rm_act["Item name"].str.slice(0, 34)
            runway = rm_act.sort_values(["Cover (days)", "Daily use"], ascending=[True, False]).head(14)
            bars = alt.Chart(runway).mark_bar(cornerRadiusEnd=5, height=18).encode(
                x=alt.X("Cover capped:Q", title="Cover Days (capped at 60d)", scale=alt.Scale(domain=[0, 62])),
                y=alt.Y("Short name:N", sort=alt.EncodingSortField(field="Cover (days)", order="ascending"), title=None),
                color=alt.Color(
                    "Status:N",
                    scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS"], range=["#DC2626", "#EA580C", "#D97706", "#16A34A", "#2563EB"]),
                    legend=alt.Legend(orient="top", title=None),
                ),
                tooltip=["Item code", "Item name", alt.Tooltip("Total stock:Q", format=",.1f"), alt.Tooltip("Daily use:Q", format=",.1f"), alt.Tooltip("Cover (days):Q", format=",.1f"), alt.Tooltip("Suggested order:Q", format=",.0f"), "Status"],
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
        with st.expander("Copy Plain Text for WhatsApp / Email"):
            st.code(brief, language=None)

        if not sc.empty:
            st.markdown('<div class="p3-panel-head" style="margin-top:0.8rem;">Catalog Status Mix</div>', unsafe_allow_html=True)
            mix = sc["Status"].value_counts().reset_index()
            mix.columns = ["Status", "Items"]
            st.altair_chart(
                alt.Chart(mix).mark_bar(cornerRadiusEnd=4, height=16).encode(
                    x=alt.X("Items:Q", title=None),
                    y=alt.Y("Status:N", sort="-x", title=None),
                    color=alt.Color("Status:N", scale=alt.Scale(domain=["STOCK-OUT", "CRITICAL", "LOW", "OK", "EXCESS", "NO USE", "ON ORDER", "NIL"], range=["#DC2626", "#EA580C", "#D97706", "#16A34A", "#2563EB", "#94A3B8", "#7C3AED", "#334155"]), legend=None),
                    tooltip=["Status", "Items"],
                ).properties(height=165),
                use_container_width=True,
            )

    st.divider()
    q_l, q_r = st.columns([1.35, 1.0], gap="large")
    with q_l:
        st.markdown('<div class="p3-panel-head">1. Order / Expedite Now — Raw Materials at Risk</div>', unsafe_allow_html=True)
        if rm_risk.empty:
            st.success("All active raw materials are above the Low cover threshold.")
        else:
            st.dataframe(
                decorate_status(rm_risk[["Item code", "Item name", "Group", "Total stock", "Daily use", "Cover (days)", "ISO pending", "Suggested order", "Status"]]),
                column_config={
                    "Total stock": st.column_config.NumberColumn("Stock (KG)", format="%,.1f"),
                    "Daily use": st.column_config.NumberColumn("Daily (KG)", format="%,.1f"),
                    "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=30, format="%.1f d"),
                    "ISO pending": st.column_config.NumberColumn("ISO Pend", format="%,.1f"),
                    "Suggested order": st.column_config.NumberColumn("Order Qty", format="%,.0f"),
                },
                use_container_width=True, hide_index=True,
            )
    with q_r:
        st.markdown('<div class="p3-panel-head">2. Packing Materials at Risk</div>', unsafe_allow_html=True)
        if pm_risk.empty:
            st.success("No packing materials below the Low cover threshold.")
        else:
            st.dataframe(
                decorate_status(pm_risk[["Item code", "Item name", "Total stock", "Daily use", "Cover (days)", "ISO pending", "Status"]]),
                column_config={
                    "Total stock": st.column_config.NumberColumn("Stock", format="%,.0f"),
                    "Daily use": st.column_config.NumberColumn("Daily", format="%,.1f"),
                    "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=30, format="%.1f d"),
                    "ISO pending": st.column_config.NumberColumn("ISO Pend", format="%,.0f"),
                },
                use_container_width=True, hide_index=True,
            )


def render_stock_cover(sc: pd.DataFrame) -> None:
    f1, f2, f3, f4 = st.columns([1.2, 1.4, 2.2, 1.0])
    grp_f = f1.multiselect("Group", sorted(sc["Group"].unique().tolist()) if not sc.empty else [], key="sc_grp")
    st_f = f2.multiselect("Status", sorted(sc["Status"].unique().tolist()) if not sc.empty else [], key="sc_status")
    q = f3.text_input("Search code or description", placeholder="e.g. PP HP, 862121, CTN...")
    view = sc.copy()
    if grp_f: view = view[view["Group"].isin(grp_f)]
    if st_f: view = view[view["Status"].isin(st_f)]
    if q.strip():
        ql = q.strip().lower()
        view = view[view["Item code"].str.lower().str.contains(ql) | view["Item name"].str.lower().str.contains(ql)]
    with f4:
        st.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        st.download_button("Export CSV", data=view.to_csv(index=False).encode(), file_name="stock_cover.csv", use_container_width=True)
    st.dataframe(
        decorate_status(view),
        column_config={
            "Stock P31": st.column_config.NumberColumn(format="%,.1f"),
            "Stock PB0": st.column_config.NumberColumn(format="%,.1f"),
            "Total stock": st.column_config.NumberColumn(format="%,.1f"),
            "In transit": st.column_config.NumberColumn(format="%,.1f"),
            "ISO pending": st.column_config.NumberColumn(format="%,.1f"),
            "Used in period": st.column_config.NumberColumn(format="%,.1f"),
            "Daily use": st.column_config.NumberColumn(format="%,.2f"),
            "Cover (days)": st.column_config.ProgressColumn("Cover (d)", min_value=0, max_value=60, format="%.1f d"),
            "Cover incl. incoming": st.column_config.NumberColumn(format="%.1f d"),
            "Suggested order": st.column_config.NumberColumn(format="%,.0f"),
            "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f"),
        },
        use_container_width=True, hide_index=True, height=540,
    )


def render_summary(rec: dict) -> None:
    raw_rec = rec.get("raw_receiving", pd.DataFrame())
    raw_p31 = rec.get("raw_oh_p31", pd.DataFrame())
    raw_pb0 = rec.get("raw_oh_pb0", pd.DataFrame())
    if not raw_rec.empty and raw_rec["need_by"].notna().any():
        avail = sorted(raw_rec["need_by"].dropna().dt.date.unique().tolist(), reverse=True)
        d_col, _ = st.columns([1.6, 4.4])
        sel_dt = d_col.selectbox("Selected Date (Daily Receiving Breakdown)", avail, index=0)
        rec["meta"]["selected_date"] = sel_dt
        sel_ts = pd.Timestamp(sel_dt)
        s1 = [
            {
                "Category": g,
                "Selected Date (KG)": round(float(raw_rec[(raw_rec["group"] == g) & (raw_rec["need_by"] == sel_ts)]["required"].sum()), 2),
                "MTD Required (KG)": round(float(raw_rec[raw_rec["group"] == g]["required"].sum()), 2),
                "MTD Delivered (KG)": round(float(raw_rec[raw_rec["group"] == g]["delivered"].sum()), 2),
                "MTD Pending (KG)": round(float(raw_rec[raw_rec["group"] == g]["pending"].sum()), 2),
            }
            for g in ("RM RW", "RM MB")
        ]
        st.dataframe(pd.DataFrame(s1), use_container_width=True, hide_index=True)

        c1, c2 = st.columns(2, gap="large")
        with c1:
            st.markdown('<div class="p3-panel-head">Top 12 Highest Receiving RM Items (KG)</div>', unsafe_allow_html=True)
            t12 = raw_rec[raw_rec["group"].str.startswith("RM", na=False)].groupby(["item_code", "item_name", "group"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(12)
            if not t12.empty:
                t12["short"] = t12["item_name"].str.slice(0, 32)
                st.altair_chart(alt.Chart(t12).mark_bar(cornerRadiusEnd=4, color="#2563EB").encode(x=alt.X("required:Q", title="Required (KG)"), y=alt.Y("short:N", sort="-x", title=None), tooltip=["item_code", "item_name", "group", alt.Tooltip("required:Q", format=",.1f")]).properties(height=300), use_container_width=True)
                st.dataframe(t12[["item_code", "item_name", "group", "required"]], use_container_width=True, hide_index=True)
        with c2:
            st.markdown('<div class="p3-panel-head">Top 10 Master Batch (RM MB) Receiving (KG)</div>', unsafe_allow_html=True)
            t10 = raw_rec[raw_rec["group"] == "RM MB"].groupby(["item_code", "item_name"], as_index=False)["required"].sum().sort_values("required", ascending=False).head(10)
            if not t10.empty:
                t10["short"] = t10["item_name"].str.slice(0, 32)
                st.altair_chart(alt.Chart(t10).mark_bar(cornerRadiusEnd=4, color="#7C3AED").encode(x=alt.X("required:Q", title="Required (KG)"), y=alt.Y("short:N", sort="-x", title=None), tooltip=["item_code", "item_name", alt.Tooltip("required:Q", format=",.1f")]).properties(height=300), use_container_width=True)
                st.dataframe(t10[["item_code", "item_name", "required"]], use_container_width=True, hide_index=True)

    st.divider()
    st.markdown('<div class="p3-panel-head">On-Hand Stock Summary — P31 &amp; PB0 (RM Ton, CTN Pcs, Poly KG)</div>', unsafe_allow_html=True)
    p31_rm_t = float(raw_p31[raw_p31["unit"] == "KG"]["on_hand_qty"].sum()) / 1000.0 if not raw_p31.empty else 0.0
    pb0_poly_m = (raw_pb0["unit"] == "KG") & raw_pb0["item_name"].str.contains("POLY", case=False, na=False) if not raw_pb0.empty else pd.Series(dtype=bool)
    pb0_rm_t = float(raw_pb0[(raw_pb0["unit"] == "KG") & ~pb0_poly_m]["on_hand_qty"].sum()) / 1000.0 if not raw_pb0.empty else 0.0
    p31_ctn = float(raw_p31[raw_p31["item_name"].str.contains("CTN", case=False, na=False)]["on_hand_qty"].sum()) if not raw_p31.empty else 0.0
    pb0_ctn = float(raw_pb0[raw_pb0["item_name"].str.contains("CTN", case=False, na=False)]["on_hand_qty"].sum()) if not raw_pb0.empty else 0.0
    pb0_poly = float(raw_pb0[pb0_poly_m]["on_hand_qty"].sum()) if not raw_pb0.empty else 0.0
    st.dataframe(pd.DataFrame([
        {"Metric": "P31-161-PF RM (Ton)", "UOM": "Ton", "On Hand": round(p31_rm_t, 2)},
        {"Metric": "PB0-161-PF RM (Ton, excl. Poly)", "UOM": "Ton", "On Hand": round(pb0_rm_t, 2)},
        {"Metric": "P31-161-PF CTN (Pcs)", "UOM": "Pcs", "On Hand": round(p31_ctn, 2)},
        {"Metric": "PB0-161-PF CTN (Pcs)", "UOM": "Pcs", "On Hand": round(pb0_ctn, 2)},
        {"Metric": "PB0-161-PF Total Poly (KG)", "UOM": "KG", "On Hand": round(pb0_poly, 2)},
    ]), column_config={"On Hand": st.column_config.NumberColumn(format="%,.2f")}, use_container_width=True, hide_index=True)

    oh1, oh2 = st.columns(2, gap="large")
    with oh1:
        st.markdown('<div class="p3-panel-head">On Hand P31 — Top 20 KG Items</div>', unsafe_allow_html=True)
        t20 = raw_p31[raw_p31["unit"] == "KG"].groupby(["item_code", "item_name"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not raw_p31.empty else pd.DataFrame()
        st.dataframe(t20, column_config={"on_hand_qty": st.column_config.NumberColumn("On Hand (KG)", format="%,.2f")}, use_container_width=True, hide_index=True)
    with oh2:
        st.markdown('<div class="p3-panel-head">On Hand PB0 — Top 20 KG Items</div>', unsafe_allow_html=True)
        t20b = raw_pb0[raw_pb0["unit"] == "KG"].groupby(["item_code", "item_name"], as_index=False)["on_hand_qty"].sum().sort_values("on_hand_qty", ascending=False).head(20) if not raw_pb0.empty else pd.DataFrame()
        st.dataframe(t20b, column_config={"on_hand_qty": st.column_config.NumberColumn("On Hand (KG)", format="%,.2f")}, use_container_width=True, hide_index=True)


def render_chase_list(ch: pd.DataFrame) -> None:
    cf1, cf2, cf3 = st.columns([1.2, 1.2, 1.0])
    org_f = cf1.multiselect("Org", sorted(ch["Org"].unique().tolist()) if not ch.empty else [], key="ch_org")
    grp_f = cf2.multiselect("Group", sorted(ch["Group"].unique().tolist()) if not ch.empty else [], key="ch_grp")
    view = ch.copy()
    if org_f: view = view[view["Org"].isin(org_f)]
    if grp_f: view = view[view["Group"].isin(grp_f)]
    with cf3:
        st.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        st.download_button("Export CSV", data=view.to_csv(index=False).encode(), file_name="chase_list.csv", use_container_width=True)
    st.dataframe(decorate_status(view, "Item status now"), column_config={"Required": st.column_config.NumberColumn(format="%,.1f"), "Delivered": st.column_config.NumberColumn(format="%,.1f"), "Pending": st.column_config.NumberColumn(format="%,.1f")}, use_container_width=True, hide_index=True, height=500)


def render_daily_flow(dflow: pd.DataFrame) -> None:
    if not dflow.empty:
        melted = dflow.melt(id_vars=["Date"], value_vars=["Delivered", "Consumed"], var_name="Flow", value_name="KG")
        st.altair_chart(
            alt.Chart(melted).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
                x=alt.X("Date:N", title="Date"), xOffset="Flow:N", y=alt.Y("KG:Q", title="Kilograms (KG)"),
                color=alt.Color("Flow:N", scale=alt.Scale(domain=["Delivered", "Consumed"], range=["#2563EB", "#F97316"])),
                tooltip=["Date", "Flow", alt.Tooltip("KG:Q", format=",.1f")],
            ).properties(height=340),
            use_container_width=True,
        )
    st.dataframe(dflow, column_config={c: st.column_config.NumberColumn(format="%,.1f") for c in ["Required", "Delivered", "Pending", "Consumed", "Net (delivered - consumed)"]}, use_container_width=True, hide_index=True)
    st.download_button("Export Daily Flow (.csv)", data=dflow.to_csv(index=False).encode(), file_name="daily_flow.csv")


def render_working_capital(rec: dict, excess_days: int) -> None:
    ct, sc, idle = rec["control_tower"], rec["stock_cover"], rec["idle_stock"]
    wc_l, wc_r = st.columns([1.15, 1.0], gap="large")
    with wc_l:
        st.markdown(f'<div class="p3-panel-head">Idle Stock — Zero Issue ({len(idle)} items · BDT {ct["Idle Stock Value (BDT MN)"]:.2f}M)</div>', unsafe_allow_html=True)
        st.dataframe(idle, column_config={"Stock": st.column_config.NumberColumn(format="%,.1f"), "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f"), "Share of idle value (%)": st.column_config.ProgressColumn("Idle Share", min_value=0, max_value=25, format="%.2f%%")}, use_container_width=True, hide_index=True, height=500)
        st.download_button("Export Idle Stock (.csv)", data=idle.to_csv(index=False).encode(), file_name="idle_stock.csv")
    with wc_r:
        exc_df = sc[sc["Status"] == "EXCESS"].sort_values("Book value (BDT)", ascending=False) if not sc.empty else pd.DataFrame()
        st.markdown(f'<div class="p3-panel-head">Excess Cover — Above {excess_days}d ({len(exc_df)} items · BDT {ct["Excess Cover (BDT MN)"]:.2f}M)</div>', unsafe_allow_html=True)
        st.dataframe(exc_df[["Item code", "Item name", "Group", "Total stock", "Cover (days)", "Book value (BDT)"]] if not exc_df.empty else exc_df, column_config={"Total stock": st.column_config.NumberColumn(format="%,.1f"), "Cover (days)": st.column_config.NumberColumn(format="%,.0f d"), "Book value (BDT)": st.column_config.NumberColumn(format="%,.0f")}, use_container_width=True, hide_index=True, height=500)


def render_triage(store, recompute_fn) -> None:
    candidates = store.candidates
    st.caption("Only unseen items from Receiving (.xlsx) and On-Hand (.xls) with non-numeric names appear here. Batch-only codes are excluded.")

    col_stat, col_btn = st.columns([3.5, 1.3])
    col_stat.info(f"Supabase `inv_item_master` synced: **{len(store.master):,}** items loaded in memory.")
    if col_btn.button("↻ Re-sync Master Now", use_container_width=True):
        try:
            fresh = fetch_master_lookup()
            store.master = fresh
            master_keys = {norm_code(k) for k in fresh.keys()}
            cand = extract_master_candidates(store.parsed)
            store.candidates = cand[~cand["item_code"].isin(master_keys)].reset_index(drop=True) if not cand.empty else cand
            recompute_fn(store)
            st.toast(f"Synced {len(fresh):,} master items from Supabase.")
            st.rerun()
        except Exception as e:
            st.error(f"Supabase sync failed: {e}")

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
            hide_index=True,
            use_container_width=True,
            key="triage_editor",
        )
        p_col, b_col = st.columns([2, 1.4])
        pwd = p_col.text_input("EDIT_PASSWORD", type="password", label_visibility="collapsed", placeholder="Enter EDIT_PASSWORD to save approved items to Supabase")
        if b_col.button("Save Approved & Refresh Analysis", type="primary", use_container_width=True):
            approved = edited[edited["approve"]].to_dict("records")
            if not approved:
                st.warning("Check at least one item under 'Approve' first.")
            elif not verify_edit_password(pwd):
                st.error("Invalid EDIT_PASSWORD.")
            else:
                try:
                    count = upsert_approved_items(approved)
                    fresh = fetch_master_lookup()
                    store.master = fresh
                    master_keys = {norm_code(k) for k in fresh.keys()}
                    cand = extract_master_candidates(store.parsed)
                    store.candidates = cand[~cand["item_code"].isin(master_keys)].reset_index(drop=True) if not cand.empty else cand
                    recompute_fn(store)
                    st.toast(f"Saved {count} item(s) to Supabase and refreshed dashboard ({len(fresh):,} total master items).")
                    st.rerun()
                except Exception as e:
                    st.error(f"Upsert failed: {e}")

    with st.expander(f"Inspect Live Supabase Master Table ({len(store.master):,} items)"):
        if store.master:
            m_df = pd.DataFrame([
                {"item_code": k, "item_name": v[0], "category": v[1], "sub_category": v[2]}
                for k, v in sorted(store.master.items())
            ])
            mq = st.text_input("Search master database", placeholder="Filter by code, name, or category...", key="master_search")
            if mq.strip():
                ql = mq.strip().lower()
                m_df = m_df[
                    m_df["item_code"].str.lower().str.contains(ql)
                    | m_df["item_name"].str.lower().str.contains(ql)
                    | m_df["sub_category"].str.lower().str.contains(ql)
                ]
            st.dataframe(m_df, use_container_width=True, hide_index=True, height=360)
        else:
            st.warning("Master table is empty in memory — check Supabase connection above.")
