from __future__ import annotations
from datetime import datetime
from zoneinfo import ZoneInfo

import hashlib
from dataclasses import dataclass, field
from pathlib import Path
import pandas as pd
import streamlit as st
from excel_exporter import build_formula_workbook
from parsers import ParseResult, extract_master_candidates, norm_code, parse_batch_tsv, parse_onhand_html_xls, parse_receiving_xlsx
from reconciler import reconcile_all
from supabase_master import fetch_master_lookup
from ui_tabs import render_chase_list, render_daily_flow, render_overview, render_stock_cover, render_summary, render_triage, render_working_capital
from ui_theme import inject_css, kpi_card

st.set_page_config(
    page_title="Plastic-3 Inventory Workstation",
    page_icon=str(Path(__file__).parent / "favicon.png"),
    layout="wide",
    initial_sidebar_state="collapsed",
)

GROUPS = [
    ("batch", "Step 1 · Batch Transactions", "Batch Files (.tsv)", "Select both P31 Export & PB0 Domestic .tsv files", ["tsv"]),
    ("receiving", "Step 2 · Receiving Details", "Receiving Reports (.xlsx)", "Select both P31 Export & PB0 Domestic .xlsx files", ["xlsx"]),
    ("onhand", "Step 3 · On-Hand Balances", "On-Hand Stock (.xls)", "Select both P31 Export & PB0 Domestic .xls files", ["xls"]),
]


@dataclass
class Artifact:
    group: str
    filename: str
    sha256: str
    payload: bytes


@dataclass
class Store:
    view_mode: str = "upload"
    parsed: list[ParseResult] = field(default_factory=list)
    master: dict[str, tuple[str, str, str]] = field(default_factory=dict)
    reconciled: dict[str, object] = field(default_factory=dict)
    candidates: pd.DataFrame = field(default_factory=pd.DataFrame)
    warnings: list[str] = field(default_factory=list)
    crit_days: int = 7
    low_days: int = 15
    target_days: int = 30
    excess_days: int = 90
    daily_basis: str = "Full period"
    master_unlocked: bool = False
    xlsx_bytes: bytes | None = None
    is_partial: bool = False
    dark_mode: bool = True
    org_scope: str = "ALL"


def get_store() -> Store:
    if "ws" not in st.session_state:
        st.session_state.ws = Store()
    return st.session_state.ws


def recompute(store: Store) -> None:
    if not store.parsed:
        return
    store.xlsx_bytes = None
    active_parsed = store.parsed if store.org_scope == "ALL" else [r for r in store.parsed if r.detected_org == store.org_scope]
    store.reconciled = reconcile_all(
        active_parsed,
        master_lookup=store.master,
        critical_days=int(store.crit_days),
        low_days=int(store.low_days),
        target_days=int(store.target_days),
        excess_days=int(store.excess_days),
        daily_basis=store.daily_basis,
    )


store = get_store()
inject_css(store.dark_mode)

# STAGE 1: INGESTION DECK
if store.view_mode == "upload" or not store.reconciled:
    u_l, _, u_r = st.columns([2.2, 6.6, 1.2])
    with u_l:
        if store.reconciled and st.button("← Back to Active Dashboard"):
            store.view_mode = "dashboard"
            st.rerun()
    with u_r:
        if st.button("☀ Light" if store.dark_mode else "🌙 Dark", key="up_theme_toggle", use_container_width=True):
            store.dark_mode = not store.dark_mode
            st.rerun()

    st.markdown(
        '<div class="p3-hero"><div class="p3-hero-tag">RIP-DPL · Plastic-3 Production</div>'
        '<h1>RM &amp; PM Inventory Workstation</h1>'
        '<p>Drop your paired <b>P31 (Export)</b> and <b>PB0 (Domestic)</b> Oracle ERP exports below. '
        'Org routing is automatic, analytics stay session-only, and you get both an executive dashboard and a native-format formula Excel workbook.</p></div>',
        unsafe_allow_html=True,
    )

    _, mid, _ = st.columns([0.4, 9.2, 0.4])
    with mid:
        cols = st.columns(3, gap="medium")
        artifacts: list[Artifact] = []
        counts: dict[str, int] = {}
        seen_hashes: dict[str, str] = {}
        up_warns: list[str] = []

        for col, (grp, step_lbl, title, desc, allowed_exts) in zip(cols, GROUPS):
            with col:
                st.markdown(
                    f'<div class="p3-up-card"><div class="p3-up-step">{step_lbl}</div>'
                    f'<div class="p3-up-title">{title}</div><div class="p3-up-desc">{desc}</div></div>',
                    unsafe_allow_html=True,
                )
                files = st.file_uploader(title, type=allowed_exts, accept_multiple_files=True, key=f"up_{grp}", label_visibility="collapsed")
                kept = 0
                for up in files or []:
                    raw = up.getvalue()
                    h = hashlib.sha256(raw).hexdigest()
                    if h in seen_hashes:
                        up_warns.append(f"Duplicate skipped (SHA-256): {up.name} matches {seen_hashes[h]}")
                        continue
                    seen_hashes[h] = f"{title} / {up.name}"
                    artifacts.append(Artifact(grp, up.name, h, raw))
                    kept += 1
                counts[grp] = kept
                if kept == 2: st.success("Ready · 2 / 2 files attached")
                elif kept == 1: st.warning("Partial · 1 / 2 files attached")
                elif kept > 2:
                    st.warning(f"{kept} files attached (expected 2)")
                    up_warns.append(f"{title}: {kept} files attached (expected P31 + PB0).")
                else: st.caption("Waiting for P31 & PB0 files...")

        for w in up_warns: st.warning(w)

        missing = [f"{title} ({counts.get(grp, 0)}/2)" for grp, _, title, _, _ in GROUPS if counts.get(grp, 0) < 2]
        allow_partial = True
        if artifacts and missing:
            st.info("Missing files: " + " · ".join(missing))
            allow_partial = st.checkbox("Proceed with partial analysis", value=False)

        st.markdown("<div style='height:0.65rem'></div>", unsafe_allow_html=True)
        _, cta_col, _ = st.columns([2.2, 2.2, 2.2])
        if cta_col.button("Launch Control Tower →", type="primary", disabled=(not artifacts or not allow_partial), use_container_width=True):
            with st.spinner("Parsing ERP exports and syncing item master..."):
                results: list[ParseResult] = []
                warns: list[str] = []
                block_errs: list[str] = []
                orgs_by_grp: dict[str, list[str]] = {"batch": [], "receiving": [], "onhand": []}
                for art in artifacts:
                    try:
                        res = parse_batch_tsv(art.payload, "Auto") if art.group == "batch" else (parse_receiving_xlsx(art.payload, "Auto") if art.group == "receiving" else parse_onhand_html_xls(art.payload, "Auto"))
                        if res.df.empty:
                            block_errs.append(f"{art.filename}: parsed 0 valid rows — check that you uploaded the right Oracle export.")
                        results.append(res)
                        orgs_by_grp[art.group].append(res.detected_org)
                        warns.extend(res.warnings)
                    except Exception as e:
                        block_errs.append(f"{art.filename}: failed to read file ({e}).")

                for grp, _, title, _, _ in GROUPS:
                    orgs = orgs_by_grp[grp]
                    if len(orgs) >= 2 and len(set(orgs)) < len(orgs):
                        block_errs.append(f"{title}: duplicate org detected ({', '.join(orgs)}). Upload one P31 and one PB0 file.")

                try:
                    master = fetch_master_lookup()
                    if not master:
                        block_errs.append("Supabase inv_item_master returned 0 items. Cannot build dashboard without item master.")
                except Exception as e:
                    master = {}
                    block_errs.append(f"Supabase inv_item_master unreachable: {e}")

                if block_errs:
                    for err in block_errs:
                        st.error(err)
                    st.stop()

                store.parsed = results
                store.master = master
                store.warnings = warns
                store.is_partial = bool(missing)
                recompute(store)
                master_keys = {norm_code(k) for k in master.keys()}
                cand = extract_master_candidates(results)
                store.candidates = cand[~cand["item_code"].isin(master_keys)].reset_index(drop=True) if not cand.empty else cand
                store.view_mode = "dashboard"
                st.rerun()
    st.stop()

# STAGE 2: EXECUTIVE WORKSTATION
rec = store.reconciled
ct = rec["control_tower"]

hdr_l, hdr_dc, hdr_s, hdr_dl, hdr_up = st.columns([3.8, 1.25, 1.25, 1.95, 1.05], gap="small")
with hdr_l:
    st.markdown(
        '<div class="p3-brand"><div class="p3-mark">P3</div>'
        f'<div><div class="p3-app-title">Plastic-3 RM &amp; PM Control Tower</div>'
        f'<div class="p3-app-sub">{ct["Period"]} · {ct.get("On-Hand Banner") or "P31 + PB0"}</div></div></div>',
        unsafe_allow_html=True,
    )

with hdr_dc:
    with st.popover("✓ Data Checks", use_container_width=True):
        rv_chk = rec.get("raw_receiving", pd.DataFrame())
        mismatch_n = int(((rv_chk["required"] - (rv_chk["delivered"] + rv_chk["pending"])).abs() > 0.05).sum()) if not rv_chk.empty else 0
        st.markdown("**Live Reconciliation Checks**")
        st.write(f"• Required ≠ Delivered + Pending: **{mismatch_n}** entries")
        st.write(f"• RM ISO Pending: **{ct['RM ISO Pending (TON)']:.2f} T** ({ct['RM ISO Pending (%)']}%)")
        st.write(f"• Verified Catalog: **{ct['RM items']} RM · {ct['PM items']} PM**")
        st.write(f"• Unmapped / Unknown Codes: **{ct.get('Unknown items', 0)}** (audited separately)")
        st.write(f"• Supabase Master Synced: **{len(store.master):,}** items")
        st.write(f"• Excluded Test Entries (Receiving): **{ct.get('Excluded Test Entries', 0)}** ({ct.get('Excluded Test Qty', 0.0):,.1f} qty)")
        st.divider()
        for r in store.parsed:
            st.caption(f"{r.source_type} ({r.detected_org}): {len(r.df):,} active rows")

with hdr_s:
    with st.popover("⚙ Settings", use_container_width=True):
        st.markdown("**Appearance**")
        if st.button("☀ Switch to Light Mode" if store.dark_mode else "🌙 Switch to Dark Mode", key="dash_theme_toggle", use_container_width=True):
            store.dark_mode = not store.dark_mode
            st.rerun()
        st.divider()
        st.markdown("**Cover Thresholds**")
        c_crit = int(st.number_input("Critical <= days", 1, 60, store.crit_days))
        c_low = int(st.number_input("Low <= days", 2, 90, store.low_days))
        c_targ = int(st.number_input("Target cover days", 7, 180, store.target_days))
        c_exc = int(st.number_input("Excess > days", 30, 365, store.excess_days))
        c_basis = st.selectbox("Daily-use basis", ["Full period", "Last 7 days"], index=0 if store.daily_basis == "Full period" else 1)
        if st.button("Apply Settings", type="primary", use_container_width=True):
            store.crit_days, store.low_days, store.target_days, store.excess_days, store.daily_basis = c_crit, c_low, c_targ, c_exc, c_basis
            recompute(store)
            st.rerun()

with hdr_dl:
    if store.xlsx_bytes is None:
        if st.button("⚙ Build Formula Excel", type="primary", use_container_width=True):
            with st.spinner("Building 11-sheet native-format workbook..."):
                store.xlsx_bytes = build_formula_workbook(rec)
            st.rerun()
    else:
        st.download_button(
            "↓ Download Formula Excel (.xlsx)",
            data=store.xlsx_bytes,
            file_name=f"P-3 Inventory {datetime.now(ZoneInfo('Asia/Dhaka')).strftime('%d-%m-%y %I-%M%p')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

with hdr_up:
    if st.button("↺ New Files", use_container_width=True):
        store.view_mode = "upload"
        st.rerun()

pills = [
    f'<span class="p3-pill"><span class="p3-dot" style="background:#16A34A;"></span>Crit ≤{store.crit_days}d · Low ≤{store.low_days}d · Target {store.target_days}d · Excess >{store.excess_days}d</span>',
    f'<span class="p3-pill"><span class="p3-dot" style="background:#2563EB;"></span>Basis: {store.daily_basis}</span>',
    f'<span class="p3-pill"><span class="p3-dot" style="background:#7C3AED;"></span>Master Sync: {len(store.master):,} items</span>',
]
if ct.get("Unknown items", 0) > 0:
    pills.append(f'<span class="p3-pill"><span class="p3-dot" style="background:#D97706;"></span>Unknown codes: <b>{ct["Unknown items"]}</b></span>')
# File/row pills moved to Data Checks for compact header
p_col, org_col = st.columns([3.2, 1.3], gap="small")
with p_col:
    st.markdown(f'<div class="p3-pill-row">{"".join(pills)}</div>', unsafe_allow_html=True)
with org_col:
    org_opts = ["ALL", "P31", "PB0"]
    org_lbls = {"ALL": "All", "P31": "P31", "PB0": "PB0"}
    sel_org = st.radio(
        "Org Scope",
        org_opts,
        index=org_opts.index(store.org_scope) if store.org_scope in org_opts else 0,
        format_func=lambda x: org_lbls[x],
        horizontal=True,
        label_visibility="collapsed",
        key="global_org_scope",
    )
    if sel_org != store.org_scope:
        store.org_scope = sel_org
        recompute(store)
        st.rerun()

if store.is_partial:
    st.error("⚠ **PARTIAL RUN** — Not all 6 ERP files were uploaded. Totals and stock-out alerts are incomplete.")
for w in store.warnings: st.warning(w)
if not store.candidates.empty:
    st.warning(
        f"⚠ **{len(store.candidates)} new item(s) detected** — open the **Item Master ({len(store.candidates)})** tab to classify them (no password required for new items)."
    )

rm_risk_n = ct["RM Stock-Out"] + ct["RM Critical"]
pm_risk_n = ct["PM Stock-Out"] + ct["PM Critical"]
kpi_html = "".join([
    kpi_card("RM Stock On Hand", f"{ct['RM Stock On Hand (TON)']:.2f} T", f"Book value BDT {ct['RM Book Value (BDT MN)']:.2f}M", f"{ct['RM Overall Cover (days)']}d cover", "#ECFDF5", "#047857"),
    kpi_card("RM Daily Consumption", f"{ct['RM Used / Day (TON)']:.2f} T/d", f"Catalog: {ct['RM items']} RM · {ct['PM items']} PM", store.daily_basis, "#EFF6FF", "#1D4ED8"),
    kpi_card("Material Risk Alerts", f"{rm_risk_n} RM · {pm_risk_n} PM", f"RM: {ct['RM Stock-Out']} out, {ct['RM Critical']} crit, {ct['RM Low']} low", "PARTIAL" if store.is_partial else ("URGENT" if rm_risk_n > 0 else "STABLE"), "#FEF2F2" if rm_risk_n > 0 else "#ECFDF5", "#B91C1C" if rm_risk_n > 0 else "#047857"),
    kpi_card("Open ISO Pending", f"{ct['RM ISO Pending (TON)']:.2f} T", f"PM: {ct['PM ISO Pending (PCS)']:,} pcs · {ct['Open Chase Entries']} entries", f"{ct['RM ISO Pending (%)']}% RM", "#FFF7ED", "#C2410C"),
    kpi_card("Tied-Up Capital", f"BDT {ct['Idle Stock Value (BDT MN)'] + ct['Excess Cover (BDT MN)']:.2f}M", f"Idle {ct['Idle Stock Value (BDT MN)']:.2f}M ({ct['Idle Items']}) · Excess {ct['Excess Cover (BDT MN)']:.2f}M ({ct['Excess Items']})", "WORKING CAP", "#F5F3FF", "#6D28D9"),
])
st.markdown(f'<div class="p3-kpi-grid">{kpi_html}</div>', unsafe_allow_html=True)

triage_lbl = f"Item Master ({len(store.candidates)})" if not store.candidates.empty else "Item Master"
tabs = st.tabs(["Overview", "Stock Cover", "Summary", "Open Orders", "Daily Flow", "Working Capital", triage_lbl])
with tabs[0]: render_overview(rec, store)
with tabs[1]: render_stock_cover(rec["stock_cover"], rec.get("unknown_audit"))
with tabs[2]: render_summary(rec, store.dark_mode)
with tabs[3]: render_chase_list(rec["chase_list"], store.dark_mode)
with tabs[4]: render_daily_flow(rec, store.dark_mode)
with tabs[5]: render_working_capital(rec, store.excess_days, store.dark_mode)
with tabs[6]: render_triage(store, recompute)
