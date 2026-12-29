from __future__ import annotations

import altair as alt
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

DARK_VARS = """
:root {
  --p3-bg: #0B1120; --p3-surface: #111827; --p3-surface-2: #1E293B; --p3-border: #263244;
  --p3-text: #F8FAFC; --p3-muted: #94A3B8; --p3-accent: #38BDF8;
  --p3-mark-bg: #38BDF8; --p3-mark-fg: #0B1120; --p3-shadow: 0 2px 10px rgba(0,0,0,0.35);
}
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] { background-color: #0B1120 !important; color: #F8FAFC !important; }
header[data-testid="stHeader"] { background: rgba(11,17,32,0.92) !important; }
section[data-testid="stFileUploaderDropzone"] { background-color: #111827 !important; border: 1.5px dashed #334155 !important; border-radius: 10px !important; color: #E2E8F0 !important; }
section[data-testid="stFileUploaderDropzone"] small { color: #94A3B8 !important; }
button[data-testid^="stBaseButton-secondary"], [data-testid="stPopover"] > button { background-color: #1E293B !important; color: #F8FAFC !important; border: 1px solid #334155 !important; font-weight: 600 !important; }
button[data-testid^="stBaseButton-secondary"]:hover, [data-testid="stPopover"] > button:hover { background-color: #334155 !important; border-color: #38BDF8 !important; color: #FFFFFF !important; }
button[data-testid^="stBaseButton-primary"] { background-color: #0284C7 !important; color: #FFFFFF !important; border: 1px solid #38BDF8 !important; font-weight: 600 !important; }
button[data-testid^="stBaseButton-primary"]:hover { background-color: #0369A1 !important; }
button[data-testid^="stBaseButton"]:disabled { background-color: #111827 !important; color: #64748B !important; border: 1px solid #1E293B !important; }
.stTabs [data-baseweb="tab"] { color: #94A3B8 !important; }
.stTabs [aria-selected="true"] { color: #F8FAFC !important; border-bottom: 2px solid #38BDF8 !important; }
"""

LIGHT_VARS = """
:root {
  --p3-bg: #F8FAFC; --p3-surface: #FFFFFF; --p3-surface-2: #F1F5F9; --p3-border: #CBD5E1;
  --p3-text: #0F172A; --p3-muted: #475569; --p3-accent: #0F172A;
  --p3-mark-bg: #0F172A; --p3-mark-fg: #FFFFFF; --p3-shadow: 0 1px 3px rgba(15,23,42,0.06);
}
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] { background-color: #F8FAFC !important; color: #0F172A !important; }
header[data-testid="stHeader"] { background: rgba(248,250,252,0.92) !important; color: #0F172A !important; }
header[data-testid="stHeader"] svg, header[data-testid="stHeader"] button { color: #0F172A !important; fill: #0F172A !important; }
section[data-testid="stFileUploaderDropzone"] { background-color: #FFFFFF !important; border: 1.5px dashed #94A3B8 !important; border-radius: 10px !important; color: #0F172A !important; }
section[data-testid="stFileUploaderDropzone"] * { color: #0F172A !important; }
section[data-testid="stFileUploaderDropzone"] small { color: #475569 !important; }
button[data-testid^="stBaseButton-secondary"], [data-testid="stPopover"] > button { background-color: #FFFFFF !important; color: #0F172A !important; border: 1px solid #CBD5E1 !important; font-weight: 600 !important; }
button[data-testid^="stBaseButton-secondary"]:hover, [data-testid="stPopover"] > button:hover { background-color: #F1F5F9 !important; border-color: #0F172A !important; }
button[data-testid^="stBaseButton-primary"] { background-color: #0F172A !important; color: #FFFFFF !important; border: 1px solid #0F172A !important; font-weight: 600 !important; }
button[data-testid^="stBaseButton-primary"]:hover { background-color: #1E293B !important; }
button[data-testid^="stBaseButton"]:disabled { background-color: #E2E8F0 !important; color: #64748B !important; border: 1px solid #CBD5E1 !important; }
[data-baseweb="input"], [data-baseweb="select"] > div, [data-testid="stNumberInput"] input { background-color: #FFFFFF !important; color: #0F172A !important; border-color: #CBD5E1 !important; }
[data-baseweb="input"] input, [data-baseweb="select"] * { color: #0F172A !important; }
[data-testid="stRadio"] label, [data-testid="stCheckbox"] label, [data-testid="stCaptionContainer"] { color: #334155 !important; }
[data-testid="stExpander"] { background: #FFFFFF !important; border: 1px solid #CBD5E1 !important; border-radius: 10px !important; }
[data-testid="stExpander"] summary, [data-testid="stExpander"] summary * { color: #0F172A !important; }
.stTabs [data-baseweb="tab"] { color: #475569 !important; }
.stTabs [aria-selected="true"] { color: #0F172A !important; border-bottom: 2px solid #0F172A !important; }
"""

BASE_CSS = """
[data-testid="stSidebar"], [data-testid="collapsedControl"] { display: none !important; }
header[data-testid="stHeader"] { backdrop-filter: blur(8px); height: 2.4rem; opacity: 0; transition: opacity 0.2s ease; }
header[data-testid="stHeader"]:hover { opacity: 1; }
.block-container { padding-top: 1.15rem !important; padding-bottom: 1.8rem; max-width: 1520px; }
.p3-brand { display: flex; align-items: center; gap: 0.65rem; }
.p3-mark { width: 34px; height: 34px; border-radius: 9px; background: var(--p3-mark-bg); color: var(--p3-mark-fg); display: inline-flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.82rem; }
.p3-app-title { font-size: 1.18rem; font-weight: 800; color: var(--p3-text); letter-spacing: -0.02em; line-height: 1.15; }
.p3-app-sub { font-size: 0.76rem; color: var(--p3-muted); margin-top: 0.08rem; }
.p3-pill-row { display: flex; flex-wrap: wrap; gap: 0.4rem; margin: 0.4rem 0 0.85rem 0; }
.p3-pill { display: inline-flex; align-items: center; gap: 0.35rem; background: var(--p3-surface); border: 1px solid var(--p3-border); border-radius: 999px; padding: 0.18rem 0.65rem; font-size: 0.72rem; color: var(--p3-muted); font-weight: 500; }
.p3-dot { width: 7px; height: 7px; border-radius: 999px; display: inline-block; }
.p3-kpi-grid { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 0.8rem; margin-bottom: 1.1rem; }
.p3-kpi { background: var(--p3-surface); border: 1px solid var(--p3-border); border-radius: 12px; padding: 0.9rem 1.05rem; box-shadow: var(--p3-shadow); }
.p3-kpi-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem; }
.p3-kpi-label { font-size: 0.68rem; font-weight: 700; color: var(--p3-muted); text-transform: uppercase; letter-spacing: 0.06em; }
.p3-badge { font-size: 0.66rem; font-weight: 700; padding: 0.12rem 0.48rem; border-radius: 999px; }
.p3-kpi-val { font-size: 1.52rem; font-weight: 800; color: var(--p3-text); letter-spacing: -0.03em; font-variant-numeric: tabular-nums; line-height: 1.1; }
.p3-kpi-sub { font-size: 0.74rem; color: var(--p3-muted); margin-top: 0.32rem; font-variant-numeric: tabular-nums; }
.p3-hero { text-align: center; padding: 0.25rem 0 0.85rem 0; }
.p3-hero-tag { display: inline-block; background: rgba(56,189,248,0.12); color: #38BDF8; border: 1px solid rgba(56,189,248,0.3); border-radius: 999px; padding: 0.18rem 0.7rem; font-size: 0.7rem; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; margin-bottom: 0.45rem; }
.p3-hero h1 { font-size: 1.75rem; font-weight: 800; color: var(--p3-text); letter-spacing: -0.03em; margin: 0 0 0.3rem 0; }
.p3-hero p { color: var(--p3-muted); font-size: 0.85rem; max-width: 660px; margin: 0 auto; line-height: 1.45; }
.p3-up-card { background: var(--p3-surface); border: 1px solid var(--p3-border); border-radius: 12px; padding: 0.75rem 0.95rem 0.45rem 0.95rem; margin-bottom: 0.4rem; box-shadow: var(--p3-shadow); }
section[data-testid="stFileUploaderDropzone"] { padding: 0.65rem 0.85rem !important; }
.p3-up-step { font-size: 0.68rem; font-weight: 700; color: #38BDF8; text-transform: uppercase; letter-spacing: 0.08em; }
.p3-up-title { font-size: 0.96rem; font-weight: 700; color: var(--p3-text); margin: 0.15rem 0; }
.p3-up-desc { font-size: 0.76rem; color: var(--p3-muted); }
.p3-panel-head { font-size: 0.9rem; font-weight: 700; color: var(--p3-text); margin: 0.2rem 0 0.55rem 0; }
.p3-brief { background: var(--p3-surface); border: 1px solid var(--p3-border); border-left: 4px solid var(--p3-accent); border-radius: 10px; padding: 0.95rem 1.1rem; font-size: 0.82rem; color: var(--p3-text); line-height: 1.6; }
.p3-org-grid { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 0.75rem; margin: 0.4rem 0 1rem 0; }
.stTabs [data-baseweb="tab-list"] { gap: 0.25rem; border-bottom: 1px solid var(--p3-border); padding-bottom: 0.1rem; }
.stTabs [data-baseweb="tab"] { background: transparent; border-radius: 8px 8px 0 0; padding: 0.45rem 0.9rem; font-weight: 600; font-size: 0.83rem; }
@media (max-width: 1180px) { .p3-kpi-grid, .p3-org-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
"""


def inject_css(dark_mode: bool = True) -> None:
    theme_css = DARK_VARS if dark_mode else LIGHT_VARS
    st.html(f"<style>{theme_css}{BASE_CSS}</style>")


def style_chart(chart: alt.Chart | alt.LayerChart, dark_mode: bool = True):
    fg = "#CBD5E1" if dark_mode else "#334155"
    grid = "#1E293B" if dark_mode else "#E2E8F0"
    bg = "#111827" if dark_mode else "#FFFFFF"
    return (
        chart.configure(background=bg)
        .configure_view(strokeWidth=0, fill=bg)
        .configure_axis(labelColor=fg, titleColor=fg, gridColor=grid, domainColor=grid, tickColor=grid, labelLimit=260, labelFontSize=12, titleFontSize=12, labelPadding=6)
        .configure_legend(labelColor=fg, titleColor=fg)
        .configure_title(color=fg)
    )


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
