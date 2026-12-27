from __future__ import annotations

import pandas as pd
import streamlit as st

STATUS_ICON = {
    "STOCK-OUT": "🔴 STOCK-OUT",
    "CRITICAL": "🟠 CRITICAL",
    "LOW": "🟡 LOW",
    "OK": "🟢 OK",
    "EXCESS": "🔵 EXCESS",
    "NO USE": "⚪ NO USE",
    "ON ORDER": "🟣 ON ORDER",
    "NIL": "⚫ NIL",
}

CSS = """
<style>
[data-testid="stSidebar"], [data-testid="collapsedControl"] { display: none !important; }
header[data-testid="stHeader"] { background: rgba(248, 250, 252, 0.88); backdrop-filter: blur(8px); height: 2.75rem; }
.block-container { padding-top: 3.35rem !important; padding-bottom: 2.5rem; max-width: 1480px; }

.p3-brand { display: flex; align-items: center; gap: 0.65rem; }
.p3-mark { width: 34px; height: 34px; border-radius: 9px; background: #0F172A; color: #FFFFFF; display: inline-flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.82rem; }
.p3-app-title { font-size: 1.22rem; font-weight: 800; color: #0F172A; letter-spacing: -0.02em; line-height: 1.15; }
.p3-app-sub { font-size: 0.78rem; color: #64748B; margin-top: 0.1rem; }
.p3-pill-row { display: flex; flex-wrap: wrap; gap: 0.45rem; margin: 0.55rem 0 1.05rem 0; }
.p3-pill { display: inline-flex; align-items: center; gap: 0.35rem; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 999px; padding: 0.22rem 0.7rem; font-size: 0.74rem; color: #334155; font-weight: 500; }
.p3-dot { width: 7px; height: 7px; border-radius: 999px; display: inline-block; }

.p3-kpi-grid { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 0.85rem; margin-bottom: 1.25rem; }
.p3-kpi { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 1rem 1.1rem; box-shadow: 0 1px 2px rgba(15,23,42,0.03); }
.p3-kpi-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.45rem; }
.p3-kpi-label { font-size: 0.7rem; font-weight: 700; color: #64748B; text-transform: uppercase; letter-spacing: 0.06em; }
.p3-badge { font-size: 0.68rem; font-weight: 700; padding: 0.12rem 0.5rem; border-radius: 999px; }
.p3-kpi-val { font-size: 1.58rem; font-weight: 800; color: #0F172A; letter-spacing: -0.03em; font-variant-numeric: tabular-nums; line-height: 1.1; }
.p3-kpi-sub { font-size: 0.76rem; color: #64748B; margin-top: 0.35rem; font-variant-numeric: tabular-nums; }

.p3-hero { text-align: center; padding: 1.1rem 0 1.4rem 0; }
.p3-hero-tag { display: inline-block; background: #EFF6FF; color: #1D4ED8; border: 1px solid #BFDBFE; border-radius: 999px; padding: 0.2rem 0.75rem; font-size: 0.72rem; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; margin-bottom: 0.6rem; }
.p3-hero h1 { font-size: 2rem; font-weight: 800; color: #0F172A; letter-spacing: -0.03em; margin: 0 0 0.45rem 0; }
.p3-hero p { color: #475569; font-size: 0.92rem; max-width: 680px; margin: 0 auto; line-height: 1.5; }
.p3-up-card { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 1rem 1.1rem 0.55rem 1.1rem; margin-bottom: 0.5rem; box-shadow: 0 1px 2px rgba(15,23,42,0.03); }
.p3-up-step { font-size: 0.68rem; font-weight: 700; color: #2563EB; text-transform: uppercase; letter-spacing: 0.08em; }
.p3-up-title { font-size: 0.98rem; font-weight: 700; color: #0F172A; margin: 0.15rem 0; }
.p3-up-desc { font-size: 0.78rem; color: #64748B; }

.p3-panel-head { font-size: 0.92rem; font-weight: 700; color: #0F172A; margin: 0.25rem 0 0.6rem 0; }
.p3-brief { background: #FFFFFF; border: 1px solid #E2E8F0; border-left: 4px solid #0F172A; border-radius: 10px; padding: 1rem 1.15rem; font-size: 0.84rem; color: #1E293B; line-height: 1.6; }

.stTabs [data-baseweb="tab-list"] { gap: 0.25rem; border-bottom: 1px solid #E2E8F0; padding-bottom: 0.1rem; }
.stTabs [data-baseweb="tab"] { background: transparent; border-radius: 8px 8px 0 0; padding: 0.5rem 0.95rem; font-weight: 600; font-size: 0.84rem; color: #475569; }
.stTabs [aria-selected="true"] { color: #0F172A !important; border-bottom: 2px solid #0F172A !important; }
@media (max-width: 1180px) { .p3-kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
</style>
"""


def inject_css() -> None:
    st.markdown(CSS, unsafe_allow_html=True)


def kpi_card(label: str, value: str, sub: str, badge: str, bg: str, fg: str) -> str:
    return (
        '<div class="p3-kpi">'
        f'<div class="p3-kpi-top"><span class="p3-kpi-label">{label}</span>'
        f'<span class="p3-badge" style="background:{bg};color:{fg};">{badge}</span></div>'
        f'<div class="p3-kpi-val">{value}</div>'
        f'<div class="p3-kpi-sub">{sub}</div></div>'
    )


def decorate_status(df: pd.DataFrame, col: str = "Status") -> pd.DataFrame:
    if df.empty or col not in df.columns:
        return df
    out = df.copy()
    out[col] = out[col].map(lambda s: STATUS_ICON.get(str(s), str(s)))
    return out
