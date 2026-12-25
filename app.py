# -*- coding: utf-8 -*-
"""
CCTS — Carbon Compliance Credit (CCC) Monte Carlo & Market Price Discovery Platform
Institutional Edition.
"""

from __future__ import annotations
import os
os.environ['MPLCONFIGDIR'] = '/tmp'
import io
import base64
import json
import glob
import datetime
from typing import Optional, Dict, List, Tuple

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import streamlit as st
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.image as mpimg
import matplotlib.patches as patches
import textwrap
from matplotlib.backends.backend_pdf import PdfPages

try:
    import pdfplumber
except Exception:
    pdfplumber = None

from engine import (
    load_main_sheet_from_excel,
    rebuild_main_sheet_from_sources,
    apply_sidebar_adjustments,
    clean_num,
    load_macc,
    get_sector_emissions_mtco2,
    add_sector_column,
    isolate_for_company,
    mask_competitors,
    run_ccc_monte_carlo,
    run_price_discovery,
    ENGINE_RANDOM,
    ENGINE_MACC,
    compute_plant_macc_table,
    abate_vs_buy_decision,
    compute_cbam_liability,
)
from engine.sandbox import (
    SANDBOX_ARCHETYPES,
    is_sandbox_company,
    get_sandbox_dropdown_options,
    build_sandbox_plants_df,
)
from engine.v2_features import (
    PRICE_MODE_DISCOVERY,
    PRICE_MODE_MANUAL,
    PRICE_MODE_HYBRID,
    load_monthly_auctions,
    save_monthly_auction_session,
    compute_monthly_tranche_signal,
    apply_price_mode_override,
    build_ccc_inventory_df,
    build_sector_peer_leaderboard,
    generate_day1_readiness_pdf,
    generate_dynamic_wizard_pdf,
    load_ccts_ticker_data,
    render_ccts_ticker_strip_html,
    build_ccts_ticker_compact_fig,
    build_ccts_ticker_expanded_fig,
    format_dd_mmm,
    render_marquee_ticker_html,
    apply_sector_market_overrides,
    load_simulation_history,
    save_simulation_snapshot,
    compute_price_to_market_backward_check,
    FOUR_CORE_SECTORS,
)
from engine.online_db import (
    is_cloud_db_configured,
    load_online_cycle_data,
    save_online_cycle_data,
    run_cycle_sanity_checks,
    run_dummy_plant_sanity_check,
)
from engine.macc_cbam import get_marginal_abatement_cap
from engine.reports import build_market_analysis_sheet, build_company_wise_sheet, build_sector_summary_table

APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_DIR = os.path.join(APP_DIR, "config")
EXCEL_PATH = os.path.join(APP_DIR, "3. Data sheet.xlsx")
LOGO_PATH = os.path.join(APP_DIR, "assets", "climactio_logo.png")

@st.cache_data
def get_logo_base64() -> str:
    if os.path.exists(LOGO_PATH):
        try:
            with open(LOGO_PATH, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
        except Exception:
            return ""
    return ""

N_CCC_SIM = 10_000
N_PRICE_SESSIONS = 5_000
SEED = 42
DEFAULT_PRICE_FLOOR = 600
DEFAULT_PRICE_CAP = 1600
PRICE_STEP = 25
COMPLIANCE_YEARS = [2026, 2027, 2028, 2029, 2030]

MAIN_SHEET_COLS = [
    "Company", "S_No", "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI",
    "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI",
]

# ---------------------------------------------------------------------------
# Page Configuration & Dynamic Dual Theme (Light/Dark) — CLIC Branding
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="CLIC — Climactio Intelligence for CCTS | Climactio Services Private Limited",
    page_icon=LOGO_PATH if os.path.exists(LOGO_PATH) else "🌱",
    layout="wide",
)

if "theme_mode" not in st.session_state:
    st.session_state["theme_mode"] = "☀️ Nordic Clean Eco (Palette 2)"

def get_current_theme():
    return "☀️ Nordic Clean Eco (Palette 2)"

def is_dark_theme():
    return False

def get_plotly_template():
    return "plotly_white"

def inject_theme_css():
    if not is_dark_theme():
        # =========================================================================
        # PALETTE 2: THE NORDIC CLEAN ECO (Crisp White + Jet Black + Forest Green)
        # =========================================================================
        css = """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600;700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        /* 1. Base Canvas - Executive Luminous Off-White with Subtle Mint & Sage Ambient Glow */
        html, body, [data-testid="stAppViewContainer"], .stApp {
            min-height: 100vh !important;
            background-color: #fbfdfc !important;
            background-image: 
                radial-gradient(at 0% 0%, rgba(16, 185, 129, 0.055) 0px, transparent 40%),
                radial-gradient(at 100% 0%, rgba(5, 150, 105, 0.04) 0px, transparent 45%),
                radial-gradient(at 50% 50%, rgba(240, 253, 244, 0.45) 0px, transparent 60%),
                linear-gradient(180deg, #ffffff 0%, #f7fbf9 50%, #f2f7f4 100%) !important;
            background-attachment: fixed !important;
            color: #0f172a !important;
            font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif !important;
        }

        /* 2. Numerical Monospace Font */
        [data-testid="stMetricValue"], [data-testid="stMetricValue"] div,
        .tabular-numbers, [data-testid="stDataFrame"] {
            font-family: 'JetBrains Mono', 'Roboto Mono', Menlo, monospace !important;
            font-variant-numeric: tabular-nums !important;
        }

        /* 3. Bento Metric Cards (White to Pale Mint subtle gradient, Light Emerald border, Jet-Black Value) */
        [data-testid="stMetric"] {
            background: linear-gradient(145deg, #ffffff 0%, #f0fdf4 100%) !important;
            border: 1.5px solid #d1fae5 !important;
            border-radius: 12px !important;
            padding: 14px 18px !important;
            box-shadow: 0 2px 6px rgba(16, 185, 129, 0.05), 0 1px 3px rgba(0, 0, 0, 0.03) !important;
            transition: all 0.22s ease-in-out !important;
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            border-color: #10b981 !important;
            box-shadow: 0 6px 18px rgba(16, 185, 129, 0.12), 0 2px 6px rgba(0, 0, 0, 0.04) !important;
        }
        [data-testid="stMetricValue"], [data-testid="stMetricValue"] div {
            color: #0f172a !important;
            font-weight: 800 !important;
            font-size: clamp(16px, 1.35vw, 20px) !important;
            letter-spacing: -0.4px !important;
            white-space: normal !important;
            overflow: visible !important;
            text-overflow: clip !important;
            line-height: 1.25 !important;
        }
        [data-testid="stMetricLabel"], [data-testid="stMetricLabel"] p {
            color: #334155 !important;
            font-weight: 700 !important;
            font-size: 12px !important;
            text-transform: uppercase !important;
            letter-spacing: 0.4px !important;
            white-space: normal !important;
        }
        [data-testid="stMetricDelta"], [data-testid="stMetricDelta"] div, [data-testid="stMetricDelta"] svg {
            font-weight: 700 !important;
            font-size: 11.5px !important;
            white-space: normal !important;
            overflow: visible !important;
            text-overflow: clip !important;
            line-height: 1.3 !important;
        }

        /* 4. Layout & Sticky Grounded Footer Structure */
        .main {
            display: flex !important;
            flex-direction: column !important;
            min-height: 100vh !important;
        }
        .main .block-container, [data-testid="stAppViewBlockContainer"] {
            flex: 1 1 auto !important;
            display: flex !important;
            flex-direction: column !important;
            padding-bottom: 0rem !important;
            margin-bottom: 0rem !important;
            min-height: calc(100vh - 2rem) !important;
        }
        [data-testid="stBottom"], [data-testid="stBottomBlockContainer"] {
            display: none !important;
            height: 0px !important;
            padding: 0px !important;
        }
        footer, [data-testid="stFooter"] {
            display: none !important;
            height: 0px !important;
            padding: 0px !important;
        }
        .climactio-website-footer {
            margin-top: auto !important;
            width: calc(100% + 10rem) !important;
            margin-left: -5rem !important;
            margin-right: -5rem !important;
            margin-bottom: -5rem !important;
            padding: 42px 5rem 38px 5rem !important;
            border-radius: 0px !important;
        }
        @media (max-width: 768px) {
            .climactio-website-footer {
                width: calc(100% + 2rem) !important;
                margin-left: -1rem !important;
                margin-right: -1rem !important;
                margin-bottom: -1rem !important;
                padding: 30px 1.5rem 24px 1.5rem !important;
            }
        }

        /* 5. Typography: 100% WCAG AAA Contrast (Jet-Black Headers & Rich Charcoal Text) */
        div[data-testid="stMarkdownContainer"] > p,
        div[data-testid="stMarkdownContainer"] > span,
        div[data-testid="stMarkdownContainer"] > li,
        .stApp p, .stApp span, .stApp div {
            color: #0f172a;
        }
        h1, h2, h3, h4, h5, h6 {
            color: #0f172a !important;
            font-weight: 800 !important;
            letter-spacing: -0.4px !important;
        }
        strong, b {
            color: #000000;
            font-weight: 800;
        }
        [data-testid="stWidgetLabel"] label, [data-testid="stWidgetLabel"] p,
        [data-baseweb="radio"] span, [data-baseweb="checkbox"] span {
            color: #0f172a !important;
            font-weight: 700 !important;
        }
        .stCaption, [data-testid="stCaptionContainer"], small {
            color: #475569 !important;
            font-weight: 500 !important;
        }

        /* 6. Sidebar: Sleek Grounding Obsidian Black (Matching Footer & Ticker) */
        [data-testid="stSidebar"], [data-testid="stSidebar"] > div:first-child {
            background-color: #090d16 !important;
            border-right: 1.5px solid #1e293b !important;
        }
        [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3, [data-testid="stSidebar"] h4 {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, [data-testid="stSidebar"] label {
            color: #e2e8f0 !important;
            font-weight: 600 !important;
        }
        [data-testid="stSidebar"] .stCaption, [data-testid="stSidebar"] small {
            color: #94a3b8 !important;
        }
        [data-testid="stSidebar"] [data-baseweb="select"] > div {
            background-color: #111827 !important;
            border-color: #334155 !important;
            color: #ffffff !important;
        }
        [data-testid="stSidebar"] [data-baseweb="select"] span,
        [data-testid="stSidebar"] [data-baseweb="select"] div,
        [data-testid="stSidebar"] [data-baseweb="select"] input {
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
        }
        [data-testid="stSidebar"] input {
            background-color: #111827 !important;
            border-color: #334155 !important;
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
        }
        [data-testid="stSidebar"] div[data-testid="stExpander"] {
            background-color: #111827 !important;
            border: 1px solid #1e293b !important;
        }
        [data-testid="stSidebar"] div[data-testid="stExpander"] summary span {
            color: #f8fafc !important;
        }
        [data-testid="stSidebar"] hr {
            border-color: #1e293b !important;
        }
        [data-testid="stSidebar"] [data-testid="stSlider"] label,
        [data-testid="stSidebar"] [data-testid="stSlider"] p,
        [data-testid="stSidebar"] [data-testid="stSlider"] span {
            color: #e2e8f0 !important;
        }

        /* 7. Tabs: Clean Forest Green Underline Indicator */
        .stTabs [data-baseweb="tab"] {
            color: #475569 !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            padding: 10px 18px !important;
            border-bottom: 2px solid transparent !important;
            transition: all 0.2s ease !important;
        }
        .stTabs [data-baseweb="tab"] p {
            color: #475569 !important;
        }
        .stTabs [aria-selected="true"] p, .stTabs [aria-selected="true"] {
            color: #047857 !important;
            font-weight: 800 !important;
            border-bottom: 3px solid #047857 !important;
        }

        /* 8. Buttons: Combining Forest Green CTA + High-End Jet Black Secondary Outlines */
        button[kind="primary"], button[data-testid="baseButton-primary"] {
            background-color: #047857 !important;
            border: 1px solid #047857 !important;
            border-radius: 8px !important;
            padding: 9px 20px !important;
            box-shadow: 0 2px 5px rgba(4,120,87,0.25) !important;
            transition: all 0.2s ease !important;
        }
        button[kind="primary"] p, button[kind="primary"] span, button[data-testid="baseButton-primary"] p, button[data-testid="baseButton-primary"] span {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        button[kind="primary"]:hover, button[data-testid="baseButton-primary"]:hover {
            background-color: #064e3b !important;
            border-color: #064e3b !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 4px 10px rgba(4,120,87,0.35) !important;
        }
        button[kind="secondary"], button[data-testid="baseButton-secondary"] {
            background-color: #ffffff !important;
            border: 1.5px solid #0f172a !important;
            border-radius: 8px !important;
            padding: 9px 20px !important;
            box-shadow: 0 1px 3px rgba(0,0,0,0.03) !important;
            transition: all 0.2s ease !important;
        }
        button[kind="secondary"] p, button[kind="secondary"] span, button[data-testid="baseButton-secondary"] p, button[data-testid="baseButton-secondary"] span {
            color: #0f172a !important;
            font-weight: 700 !important;
        }
        button[kind="secondary"]:hover, button[data-testid="baseButton-secondary"]:hover {
            background-color: #f0fdf4 !important;
            border-color: #047857 !important;
            color: #047857 !important;
            transform: translateY(-1px) !important;
        }
        button[kind="secondary"]:hover p, button[kind="secondary"]:hover span {
            color: #047857 !important;
        }
        .stDownloadButton > button {
            background-color: #0f172a !important;
            border: 1.5px solid #0f172a !important;
            border-radius: 8px !important;
            padding: 9px 20px !important;
            box-shadow: 0 2px 4px rgba(15,23,42,0.15) !important;
            transition: all 0.2s ease !important;
        }
        .stDownloadButton > button p, .stDownloadButton > button span {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        .stDownloadButton > button:hover {
            background-color: #047857 !important;
            border-color: #047857 !important;
            transform: translateY(-1px) !important;
        }

        /* 9. Input Fields, Dropdowns & Sliders (Crisp White with Forest Green Accent Focus) */
        input, textarea, [data-baseweb="input"] input {
            background-color: #ffffff !important;
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            border: 1.5px solid #cbd5e1 !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
        }
        input:focus, textarea:focus, [data-baseweb="input"] input:focus {
            border-color: #047857 !important;
            box-shadow: 0 0 0 3px rgba(4,120,87,0.15) !important;
        }
        [data-baseweb="select"] > div {
            background-color: #ffffff !important;
            color: #0f172a !important;
            border: 1.5px solid #cbd5e1 !important;
            border-radius: 8px !important;
        }
        [data-baseweb="select"] span, [data-baseweb="select"] div, [data-baseweb="select"] input {
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            font-weight: 600 !important;
        }

        /* 9b. Persistent Executive Pill Navigation */
        div[data-testid="stRadio"].corp-nav-marker + div,
        div[role="radiogroup"][aria-label="Workspace Navigation"],
        div.st-key-corp_unified_tab div[role="radiogroup"] {
            display: flex !important;
            flex-wrap: wrap !important;
            gap: 10px !important;
            background: linear-gradient(135deg, #f0fdf4 0%, #ecfdf5 100%) !important;
            border: 1.5px solid #a7f3d0 !important;
            padding: 12px 14px !important;
            border-radius: 14px !important;
            margin-bottom: 18px !important;
            box-shadow: 0 3px 10px rgba(4, 120, 87, 0.06) !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label,
        div.st-key-corp_unified_tab div[role="radiogroup"] label {
            background: #ffffff !important;
            border: 1.5px solid #cbd5e1 !important;
            border-radius: 10px !important;
            padding: 10px 18px !important;
            margin: 0 !important;
            cursor: pointer !important;
            box-shadow: 0 2px 4px rgba(15, 23, 42, 0.05) !important;
            transition: all 0.16s ease !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label p,
        div[role="radiogroup"][aria-label="Workspace Navigation"] label span,
        div.st-key-corp_unified_tab div[role="radiogroup"] label p,
        div.st-key-corp_unified_tab div[role="radiogroup"] label span {
            font-size: 14.5px !important;
            font-weight: 700 !important;
            color: #0f172a !important;
            line-height: 1.25 !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label:hover,
        div.st-key-corp_unified_tab div[role="radiogroup"] label:hover {
            background: #ecfdf5 !important;
            border-color: #047857 !important;
            transform: translateY(-1px) !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label:has(input:checked),
        div.st-key-corp_unified_tab div[role="radiogroup"] label:has(input:checked) {
            background: linear-gradient(135deg, #047857 0%, #065f46 100%) !important;
            border-color: #064e3b !important;
            box-shadow: 0 4px 10px rgba(4, 120, 87, 0.28) !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label:has(input:checked) *,
        div.st-key-corp_unified_tab div[role="radiogroup"] label:has(input:checked) * {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label > div:first-child,
        div.st-key-corp_unified_tab div[role="radiogroup"] label > div:first-child {
            display: none !important;
        }

        /* 10. Data Tables & Data Editors (Executive Soft-Mint & Emerald Border) */
        [data-testid="stDataFrame"], [data-testid="stDataEditor"] {
            background-color: #ffffff !important;
            border: 1.5px solid #d1fae5 !important;
            border-radius: 12px !important;
            box-shadow: 0 4px 16px -2px rgba(4, 120, 87, 0.04), 0 1px 3px rgba(0, 0, 0, 0.02) !important;
            overflow: hidden !important;
        }
        [data-testid="stDataFrame"] > div, [data-testid="stDataEditor"] > div {
            border-radius: 10px !important;
        }
        /* Native HTML tables (st.table) */
        div[data-testid="stTable"] table {
            border-collapse: separate !important;
            border-spacing: 0 !important;
            border: 1.5px solid #d1fae5 !important;
            border-radius: 10px !important;
            overflow: hidden !important;
            width: 100% !important;
        }
        div[data-testid="stTable"] th {
            background: linear-gradient(180deg, #ecfdf5 0%, #e6f7ed 100%) !important;
            color: #064e3b !important;
            font-weight: 700 !important;
            font-size: 13px !important;
            padding: 10px 14px !important;
            border-bottom: 2px solid #a7f3d0 !important;
        }
        div[data-testid="stTable"] td {
            color: #0f172a !important;
            padding: 10px 14px !important;
            border-bottom: 1px solid #f0fdf4 !important;
            font-size: 13px !important;
        }
        div[data-testid="stTable"] tr:nth-child(even) td {
            background-color: #f7fcf9 !important;
        }
        div[data-testid="stTable"] tr:hover td {
            background-color: #ecfdf5 !important;
        }

        /* 11. Alerts, Expanders, & Banners */
        .auth-panel {
            border: 1.5px solid #d1fae5;
            border-radius: 12px;
            padding: 16px 20px;
            margin-bottom: 16px;
            background: #f0fdf4;
        }
        .auth-title {font-size: 1.1rem; font-weight: 800; margin-bottom: 8px; color: #0f172a;}
        .isolated-badge {background: #ecfdf5; border-left: 4px solid #047857; padding: 8px 12px; border-radius: 6px; font-size: 0.88rem; margin-bottom: 12px; color: #064e3b;}
        .admin-badge {background: #f0fdf4; border-left: 4px solid #10b981; padding: 8px 12px; border-radius: 6px; font-size: 0.88rem; margin-bottom: 12px; color: #065f46;}
        .news-banner {
            background: linear-gradient(90deg, #ecfdf5 0%, #f0fdf4 100%) !important;
            border-left: 5px solid #047857 !important;
            border: 1.5px solid #a7f3d0 !important;
            padding: 14px 18px !important;
            margin-bottom: 20px !important;
            border-radius: 10px !important;
            box-shadow: 0 1px 4px rgba(4,120,87,0.06);
        }
        .news-banner * {
            color: #0f172a !important;
        }
        .news-banner span:first-child {
            color: #047857 !important;
            font-weight: 800 !important;
        }
        .graph-desc-card {
            background-color: #f0fdf4 !important;
            border: 1.5px solid #d1fae5 !important;
            border-radius: 10px !important;
            padding: 14px 18px !important;
            margin-top: 10px !important;
            margin-bottom: 18px !important;
            font-size: 13.5px !important;
            color: #1e293b !important;
            line-height: 1.55 !important;
        }
        div[data-testid="stExpander"] {
            border: 1.5px solid #e2e8f0 !important;
            border-radius: 10px !important;
            background-color: #ffffff !important;
            box-shadow: 0 1px 3px rgba(0,0,0,0.02) !important;
        }
        div[data-testid="stExpander"] summary span {
            color: #0f172a !important;
            font-weight: 700 !important;
        }
        </style>
        """
    else:
        # High-Contrast Institutional Dark Theme (Every single word perfectly visible)
        css = """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600;700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        html, body, [data-testid="stAppViewContainer"], .stApp {
            min-height: 100vh !important;
            background-color: #0a0f1d !important;
            color: #f8fafc !important;
            font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif !important;
        }
        [data-testid="stMetricValue"], [data-testid="stMetricValue"] div,
        .tabular-numbers, [data-testid="stDataFrame"] {
            font-family: 'JetBrains Mono', 'Roboto Mono', Menlo, monospace !important;
            font-variant-numeric: tabular-nums !important;
        }
        [data-testid="stMetric"] {
            background: linear-gradient(180deg, #111827 0%, #0d1522 100%) !important;
            border: 1.5px solid rgba(16, 185, 129, 0.25) !important;
            border-radius: 12px !important;
            padding: 14px 18px !important;
            box-shadow: 0 2px 8px rgba(0,0,0,0.4) !important;
            transition: all 0.2s ease !important;
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            border-color: #10b981 !important;
            box-shadow: 0 6px 16px rgba(16, 185, 129, 0.25) !important;
        }
        .main {
            display: flex !important;
            flex-direction: column !important;
            min-height: 100vh !important;
        }
        .main .block-container, [data-testid="stAppViewBlockContainer"] {
            flex: 1 1 auto !important;
            display: flex !important;
            flex-direction: column !important;
            padding-bottom: 0rem !important;
            margin-bottom: 0rem !important;
            min-height: calc(100vh - 2rem) !important;
        }
        [data-testid="stBottom"], [data-testid="stBottomBlockContainer"] {
            display: none !important;
            height: 0px !important;
            padding: 0px !important;
        }
        footer, [data-testid="stFooter"] {
            display: none !important;
            height: 0px !important;
            padding: 0px !important;
        }
        .climactio-website-footer {
            margin-top: auto !important;
            width: calc(100% + 10rem) !important;
            margin-left: -5rem !important;
            margin-right: -5rem !important;
            margin-bottom: -5rem !important;
            padding: 42px 5rem 38px 5rem !important;
            border-radius: 0px !important;
        }
        @media (max-width: 768px) {
            .climactio-website-footer {
                width: calc(100% + 2rem) !important;
                margin-left: -1rem !important;
                margin-right: -1rem !important;
                margin-bottom: -1rem !important;
                padding: 30px 1.5rem 24px 1.5rem !important;
            }
        }
        /* All general text & markdown */
        .stApp p, .stApp span, .stApp label, .stApp div, .stApp li {
            color: #f1f5f9;
        }
        .stApp [data-testid="stMarkdownContainer"] p,
        .stApp [data-testid="stMarkdownContainer"] span,
        .stApp [data-testid="stMarkdownContainer"] li {
            color: #f1f5f9 !important;
        }
        .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6 {
            color: #ffffff !important;
            font-weight: 800 !important;
            letter-spacing: -0.3px;
        }
        .stApp strong, .stApp b {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        .stApp em, .stApp i {
            color: #cbd5e1 !important;
        }
        [data-testid="stWidgetLabel"] label, [data-testid="stWidgetLabel"] p,
        [data-baseweb="radio"] span, [data-baseweb="checkbox"] span {
            color: #f8fafc !important;
            font-weight: 600 !important;
        }
        .stCaption, [data-testid="stCaptionContainer"], small {
            color: #94a3b8 !important;
        }
        /* Sidebar in Dark Theme */
        [data-testid="stSidebar"], [data-testid="stSidebar"] > div:first-child {
            background-color: #0d131f !important;
            border-right: 1.5px solid #1e293b !important;
        }
        [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3 {
            color: #f8fafc !important;
        }
        /* Tabs in Dark Theme */
        .stTabs [data-baseweb="tab"] {
            color: #94a3b8 !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            padding: 8px 16px !important;
        }
        .stTabs [data-baseweb="tab"] p {
            color: #94a3b8 !important;
        }
        .stTabs [aria-selected="true"] p, .stTabs [aria-selected="true"] {
            color: #10b981 !important;
            font-weight: 800 !important;
            border-bottom: 2px solid #10b981 !important;
        }
        /* Metric Cards in Dark Theme */
        [data-testid="stMetric"] {
            background-color: #111827 !important;
            border: 1px solid #1e293b !important;
            border-radius: 12px !important;
            padding: 12px 14px !important;
            box-shadow: 0 2px 6px rgba(0,0,0,0.3);
        }
        [data-testid="stMetricValue"], [data-testid="stMetricValue"] div {
            color: #ffffff !important;
            font-weight: 800 !important;
            font-size: 26px !important;
        }
        [data-testid="stMetricLabel"], [data-testid="stMetricLabel"] p {
            color: #cbd5e1 !important;
            font-weight: 600 !important;
            font-size: 13px !important;
        }
        /* Primary Buttons */
        button[kind="primary"], button[data-testid="baseButton-primary"] {
            background-color: #047857 !important;
            border: none !important;
            border-radius: 8px !important;
            padding: 8px 16px !important;
            box-shadow: 0 2px 5px rgba(4,120,87,0.4) !important;
            transition: all 0.2s ease !important;
        }
        button[kind="primary"] p, button[kind="primary"] span, button[data-testid="baseButton-primary"] p, button[data-testid="baseButton-primary"] span {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        button[kind="primary"]:hover, button[data-testid="baseButton-primary"]:hover {
            background-color: #064e3b !important;
            transform: translateY(-1px) !important;
        }
        /* Secondary Buttons */
        button[kind="secondary"], button[data-testid="baseButton-secondary"] {
            background-color: #1e2838 !important;
            border: 1px solid #3a475a !important;
            border-radius: 8px !important;
            padding: 8px 16px !important;
            transition: all 0.2s ease !important;
        }
        button[kind="secondary"] p, button[kind="secondary"] span, button[data-testid="baseButton-secondary"] p, button[data-testid="baseButton-secondary"] span {
            color: #f8fafc !important;
            font-weight: 600 !important;
        }
        button[kind="secondary"]:hover, button[data-testid="baseButton-secondary"]:hover {
            background-color: #2a374c !important;
            border-color: #4a5a72 !important;
            transform: translateY(-1px) !important;
        }
        /* Download Buttons */
        .stDownloadButton > button {
            background-color: #0f172a !important;
            border: 1px solid #334155 !important;
            border-radius: 8px !important;
            box-shadow: 0 2px 5px rgba(0,0,0,0.3) !important;
        }
        .stDownloadButton > button p, .stDownloadButton > button span {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        .stDownloadButton > button:hover {
            background-color: #047857 !important;
        }
        .stCaption, [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p, small {
            color: #cbd5e1 !important;
            font-weight: 500 !important;
        }
        input, textarea, [data-baseweb="input"] input {
            background-color: #111827 !important;
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
            border-color: #334155 !important;
        }
        input:disabled, textarea:disabled, [data-baseweb="input"] input:disabled {
            background-color: #1a2332 !important;
            color: #e2e8f0 !important;
            -webkit-text-fill-color: #e2e8f0 !important;
            opacity: 0.95 !important;
        }
        [data-baseweb="select"] > div {
            background-color: #111827 !important;
            color: #ffffff !important;
            border-color: #334155 !important;
        }
        [data-baseweb="select"] span, [data-baseweb="select"] div, [data-baseweb="select"] input {
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
        }
        [data-baseweb="popover"], [data-baseweb="menu"], ul[role="listbox"], div[data-testid="stPopoverBody"] {
            background-color: #0d131f !important;
            color: #ffffff !important;
            border: 1px solid #334155 !important;
        }
        div[data-testid="stPopoverBody"] *, [data-baseweb="popover"] * {
            color: #f1f5f9 !important;
        }
        div[data-testid="stPopoverBody"] h1, div[data-testid="stPopoverBody"] h2,
        div[data-testid="stPopoverBody"] h3, div[data-testid="stPopoverBody"] h4 {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        div[data-testid="stPopoverBody"] strong, div[data-testid="stPopoverBody"] b {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        ul[role="listbox"] li {
            background-color: #111827 !important;
            color: #ffffff !important;
        }
        ul[role="listbox"] li:hover {
            background-color: #1e293b !important;
        }
        div[data-testid="stExpander"] {
            background-color: #0d131f !important;
            border: 1px solid #1e293b !important;
            border-radius: 8px !important;
        }
        div[data-testid="stExpander"] summary span {
            color: #f8fafc !important;
            font-weight: 700 !important;
        }
        .stAlert, [data-testid="stAlert"], [data-testid="stAlert"] > div,
        .stAlert > div, [data-baseweb="notification"], div[role="alert"], div[data-testid="stAlertContent"] {
            background-color: #111827 !important;
            border: 1px solid #1e293b !important;
            border-radius: 8px !important;
        }
        .stAlert *, [data-testid="stAlert"] *, [data-baseweb="notification"] *,
        div[role="alert"] *, div[data-testid="stAlertContent"] *,
        div[data-testid="stAlertContent"] p, div[data-testid="stAlertContent"] span {
            color: #f8fafc !important;
        }
        [data-baseweb="notification"] svg {
            fill: #10b981 !important;
        }
        [data-testid="stNumberInput"] button {
            background-color: #1a2536 !important;
            color: #ffffff !important;
            border-color: #334155 !important;
        }
        [data-testid="stNumberInput"] button * {
            color: #ffffff !important;
        }
        [data-testid="stSlider"] label, [data-testid="stSlider"] p,
        [data-testid="stSlider"] span, [data-testid="stSlider"] div {
            color: #cbd5e1 !important;
        }
        .auth-panel {border:1px solid #1e293b; border-radius:10px; padding:14px 18px; margin-bottom:16px; background:#111827;}
        .auth-title {font-size:1.1rem; font-weight:700; margin-bottom:8px; color:#ffffff;}
        .isolated-badge {background:#0f291e; border-left:4px solid #10b981; padding:8px 12px; border-radius:6px; font-size:0.88rem; margin-bottom:12px; color:#f1f5f9;}
        .admin-badge {background:#0c3629; border-left:4px solid #10b981; padding:8px 12px; border-radius:6px; font-size:0.88rem; margin-bottom:12px; color:#f1f5f9;}
        .news-banner {
            background-color: #0b3426 !important;
            border-left: 5px solid #10b981 !important;
            padding: 14px 18px !important;
            margin-bottom: 20px !important;
            border-radius: 8px !important;
        }
        .news-banner * {
            color: #ecfdf5 !important;
        }
        .news-banner span:first-child {
            color: #a7f3d0 !important;
            font-weight: 800 !important;
        }
        .graph-desc-card {
            background-color: #111827 !important;
            border: 1px solid #1e293b !important;
            border-radius: 8px !important;
            padding: 14px 16px !important;
            margin-top: 10px !important;
            margin-bottom: 18px !important;
            font-size: 13.5px !important;
            color: #e2e8f0 !important;
            line-height: 1.55 !important;
        }
        .graph-desc-card * {
            color: #e2e8f0 !important;
        }
        [data-testid="stDataFrame"], [data-testid="stDataEditor"] {
            background-color: #111827 !important;
            color: #f1f5f9 !important;
        }
        </style>
        """
    st.markdown(css, unsafe_allow_html=True)

inject_theme_css()

# ---------------------------------------------------------------------------
# Interactive Tooltip Helper (?)
# ---------------------------------------------------------------------------
import html as py_html

def qmark(text: str) -> str:
    clean_text = py_html.escape(text, quote=True)
    return (
        f'<details style="display:inline-block; vertical-align:middle; margin-left:6px;">'
        f'<summary title="{clean_text}" style="list-style:none; cursor:pointer; display:inline-flex; align-items:center; justify-content:center; width:17px; height:17px; border-radius:50%; background:#64748b; color:#ffffff; font-size:11px; font-weight:700; user-select:none;">?</summary>'
        f'<div style="margin-top:6px; padding:8px 12px; background:#0f172a; color:#f8fafc; border-radius:8px; font-size:12px; font-weight:400; line-height:1.45; max-width:520px; box-shadow:0 4px 14px rgba(0,0,0,0.22);">{clean_text}</div>'
        f'</details>'
    )

def render_tab_guide(title: str, subtitle: str, guide_markdown: str):
    c_title, c_pop = st.columns([4.2, 1.2])
    with c_title:
        st.markdown(f"### {title}")
        if subtitle:
            st.caption(subtitle)
    with c_pop:
        with st.popover("❓ Module Guide", help="Click to open detailed operational and methodology guide"):
            st.markdown(guide_markdown)

# ---------------------------------------------------------------------------
# Responsive Footer (Social & Official Contact) — Climactio Services Private
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Professional Company Name Formatter (Title Case & Acronym Preservation)
# ---------------------------------------------------------------------------
KNOWN_ACRONYMS = {'ACC', 'DCW', 'ITC', 'JK', 'JSW', 'KCP', 'KJS', 'KR', 'NALCO', 'NCL', 'NU', 'SRF', 'GHCL', 'DCM', 'GACL', 'SAIL', 'RINL', 'JSPL', 'BALCO', 'BEE', 'CCTS', 'CBAM', 'BILT'}

def format_company_name(name: str) -> str:
    if not name or str(name).strip().lower() == "nan":
        return ""
    s = str(name).strip().rstrip('.')
    if "[sandbox]" in s.lower():
        return str(name).strip()
    if s.lower() == "ultratech":
        return "UltraTech"
    if s.lower() == "hindalco":
        return "Hindalco"
    words = s.split()
    formatted = []
    for w in words:
        clean_w = w.strip()
        upper_w = clean_w.upper()
        if upper_w in KNOWN_ACRONYMS or (len(clean_w) <= 4 and clean_w.isupper() and clean_w.isalpha()):
            formatted.append(upper_w)
        elif clean_w.lower() in {'and', 'of', '&'} and len(formatted) > 0:
            formatted.append(clean_w.lower())
        else:
            formatted.append(clean_w.capitalize())
    return ' '.join(formatted)

def render_climactio_footer():
    dark = is_dark_theme()
    # Palette 2: Grounding Jet Obsidian Footer anchored to Clean White Canvas
    bg_color = "#090d16"
    border_color = "#1e293b"
    title_color = "#ffffff"
    sub_color = "#cbd5e1"
    icon_border = "#475569"
    icon_color = "#ffffff"
    contact_val_color = "#f8fafc"
    email_color = "#34d399"
    addr_color = "#e2e8f0"
    copy_color = "#94a3b8"
    logo_b64 = get_logo_base64()
    logo_img_tag = f'<img src="data:image/png;base64,{logo_b64}" style="height: 34px; object-fit: contain; margin-right: 6px; vertical-align: middle;">' if logo_b64 else ''
    
    html_code = f"""<div class="climactio-website-footer" style="margin-top: auto; margin-left: -5rem; margin-right: -5rem; margin-bottom: -5rem; padding: 40px 5rem 36px 5rem; background-color: {bg_color}; border-top: 1.5px solid {border_color}; border-left: none; border-right: none; border-bottom: none; border-radius: 0px; color: {title_color}; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;">
<div style="display: flex; justify-content: space-between; align-items: flex-start; flex-wrap: wrap; gap: 24px; padding-bottom: 22px; border-bottom: 1px solid {border_color};">
<div style="max-width: 460px;">
<div style="display: flex; align-items: center; gap: 10px; margin-bottom: 10px;">
{logo_img_tag}
<span style="font-size: 24px; font-weight: 900; letter-spacing: -0.5px; color: {title_color};">CLIMACTIO</span>
<span style="background: rgba(16,185,129,0.22); border: 1px solid rgba(52,211,153,0.45); color: #34d399; font-size: 11px; font-weight: 800; padding: 2px 8px; border-radius: 6px; letter-spacing: 0.5px;">CLIC</span>
</div>
<div style="font-size: 13.5px; color: {sub_color}; line-height: 1.5; margin-bottom: 6px;">
<span style="font-weight: 800; color: {title_color};">CLIC</span> — Climactio Intelligence for CCTS
</div>
<div style="font-size: 12.5px; color: {addr_color}; line-height: 1.5;">
Climactio Services Private Limited • Enterprise Carbon Market Analytics & Compliance Intelligence OS
</div>
</div>
<div style="display: flex; flex-direction: column; align-items: flex-end; gap: 14px;">
<div style="display: flex; gap: 12px; align-items: center;">
<a href="https://www.linkedin.com/company/climactio" target="_blank" style="text-decoration: none;" title="LinkedIn">
<div style="width: 38px; height: 38px; border: 1.5px solid {icon_border}; border-radius: 50%; display: flex; align-items: center; justify-content: center; color: {icon_color}; font-weight: 700; font-size: 16px;">in</div>
</a>
<a href="https://twitter.com/climactio" target="_blank" style="text-decoration: none;" title="X (Twitter)">
<div style="width: 38px; height: 38px; border: 1.5px solid {icon_border}; border-radius: 50%; display: flex; align-items: center; justify-content: center; color: {icon_color}; font-weight: 700; font-size: 16px;">𝕏</div>
</a>
<a href="https://facebook.com/climactio" target="_blank" style="text-decoration: none;" title="Facebook">
<div style="width: 38px; height: 38px; border: 1.5px solid {icon_border}; border-radius: 50%; display: flex; align-items: center; justify-content: center; color: {icon_color}; font-weight: 700; font-size: 18px; font-family: serif;">f</div>
</a>
<a href="https://instagram.com/climactio" target="_blank" style="text-decoration: none;" title="Instagram">
<div style="width: 38px; height: 38px; border: 1.5px solid {icon_border}; border-radius: 50%; display: flex; align-items: center; justify-content: center; color: {icon_color}; font-weight: 700; font-size: 16px;">📷</div>
</a>
</div>
<div style="text-align: right;">
<div style="font-size: 15px; font-weight: 800; color: {title_color}; margin-bottom: 6px;">Contact</div>
<div style="font-size: 14px; color: {contact_val_color}; margin-bottom: 4px; font-weight: 700;">+91 8660310017</div>
<div style="font-size: 14px; color: {email_color}; margin-bottom: 8px; font-weight: 600;">Kaustav@Climactio.In</div>
<div style="font-size: 13px; color: {addr_color}; font-weight: 500; line-height: 1.5;">
3rd Floor, Raj Pinnacle,<br>
Doddanekundi Industrial Area,<br>
Bangalore – 560048
</div>
</div>
</div>
</div>
<div style="text-align: center; padding-top: 16px; font-size: 12.5px; color: {copy_color};">
© 2026 Climactio Services Private Limited. All rights reserved. | Powered by <span style="color: #34d399; font-weight: 700;">Content Vision</span>
</div>
</div>"""
    st.markdown(html_code, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Comprehensive Institutional Knowledge Base, Glossary & FAQs Component
# ---------------------------------------------------------------------------
def render_knowledge_base_faq(portal_type: str = "corporate"):
    st.markdown("""
    ### 📖 CLIC Knowledge Base, Simple Glossary & CCTS FAQs
    **Climactio Intelligence for CCTS (CLIC)** • Statutory Framework, Clear Definitions, Charts Explained & Platform Guide.
    """)
    search_q = st.text_input("🔍 Search Knowledge Base & Glossary (e.g. 'Mode GEI', 'Forbearance', 'P90', 'Shortfall', 'Charts', 'Article 9', 'MACC'):", key=f"faq_search_{portal_type}").strip().lower()

    faqs = [
        # Category 1: Statutory Regime & Architecture
        {
            "cat": "🏛️ 1. CCTS Statutory Framework & Core Equations",
            "q": "What is CCTS (India's Carbon Credit Trading Scheme) and how does intensity compliance work?",
            "a": """**CCTS** is India's statutory carbon compliance market under the **Energy Conservation (Amendment) Act 2022**, administered by the **Bureau of Energy Efficiency (BEE)** and regulated by **CERC**.
- **Baseline-and-Credit (Intensity-Based), NOT Cap-and-Trade:** India regulates **Greenhouse Gas Emission Intensity (GEI)** per tonne of equivalent product ($\\text{tCO}_2\\text{e/t}$), allowing output growth without penalty whenever plant intensity stays below target.
- **Core Statutory Formula:**
$$\\text{CCC Balance} = (\\text{Target Intensity} - \\text{Achieved / Mode GEI}) \\times \\text{Achieved / Projected Output}$$
where $\\text{Achieved GEI} = \\frac{\\text{Verified Emissions (tCO}_2\\text{)}}{\\text{Achieved Output (t)}}$.
- **Surplus ($+$):** $\\text{Mode GEI} < \\text{Target Intensity}$ earns tradable **Carbon Credit Certificates (CCCs)** ($1\\text{ CCC} = 1\\text{ tCO}_2\\text{e}$).
- **Deficit ($-$):** $\\text{Mode GEI} > \\text{Target Intensity}$ creates a compliance shortfall requiring CCC purchases on PXIL / IEX via the **Closed Double-Sided Auction Mechanism**."""
        },
        {
            "cat": "🏛️ 1. CCTS Statutory Framework & Core Equations",
            "q": "What is Plant Inter-Netting (No Inter-Netting Rule), Penalty of Non-Compliance & Shortfall Despite Trading?",
            "a": """1. **Plant Inter-Netting Prohibited (BEE Rule):** Each Designated Consumer (DC) plant carries an independent statutory Registration ID (`Reg_Number`). Corporate groups **cannot** net Plant A's surplus against Plant B's deficit internally—each deficit plant must settle via MACC abatement or exchange CCC surrender.
2. **Penalty of Non-Compliance (Section 14A — 2x MCP):** Failing to surrender required CCCs by the deadline triggers a statutory penalty modelled at **$2.0\\times$ Expected Market Clearing Price (MCP)** per missing certificate.
3. **Shortfall Despite Trading (`Fill Rate < 100%`):** Even when a deficit entity submits buy orders on the exchange, it can fail to land all needed CCCs if national demand exceeds available spot supply (for example when surplus plants use **Banking**) or if custom sealed bid limits sit below MCP. Those **unfulfilled CCCs** incur the **$2.0\\times$ MCP** statutory penalty directly inside **Net Cashflow Exposure** (`Filled CCCs × 1x MCP + Unfulfilled CCCs × 2x MCP`)."""
        },
        {
            "cat": "🏛️ 1. CCTS Statutory Framework & Core Equations",
            "q": "What are Price Band, Floor Price, Forbearance Price & Breach Stress Testing?",
            "a": """CERC/BEE regulate a statutory **Price Band** on accredited Indian power exchanges:
- **Floor Price (Default ₹600 / CCC):** Minimum bid/offer clearing price protecting clean-technology capital and surplus generators.
- **Forbearance Price (Default ₹1,600 / CCC):** Statutory upper ceiling price protecting obligated deficit buyers from extreme market spikes.
- **Forbearance Breach Stress Test (Tab 5):** Lets treasury teams raise the ceiling above statutory levels to quantify cashflow outlays if extreme market scarcity pushes clearing prices upward."""
        },
        {
            "cat": "🏛️ 1. CCTS Statutory Framework & Core Equations",
            "q": "Why are Baseline Output, Baseline Intensity, and Registration ID read-only, and how do I edit plant data?",
            "a": """`Baseline Intensity (2024)`, `Baseline Output (2024)`, and `Registration ID` reflect fixed gazetted BEE baseline audits and remain locked for integrity. To test temporary session values for **Target Intensity**, **Projected Output**, or **Mode GEI**, use **Sidebar → Quick-Tweak Plant Inputs** or enter audited totals inside **Tab 1 → Enter Audited Verified Emissions (tCO₂)**. All table views stay read-only to prevent accidental edits."""
        },

        # Category 2: Complete Simple Glossary (Plain Language — No Analogies)
        {
            "cat": "📖 2. Complete CCTS & CLIC Glossary (Plain Simple Terms)",
            "q": "Compliance Metrics: Compliance Year, GHG Intensity, Baseline/Target/Achieved Output & Intensity, Mode GEI, Verified Emissions",
            "a": """- **Compliance Year:** The statutory 12-month BEE reporting period (`2026` active base cycle, plus `2027–2029` planning years) during which targets are measured and true-up surrender occurs.
- **GHG Intensity (GEI):** Greenhouse gas emissions emitted per tonne of equivalent product manufactured (`tCO₂e / tonne`).
- **Baseline Output (2024) & Baseline Intensity (2024):** Fixed FY24 historical audited production tonnage (`t`) and audited baseline emissions intensity (`tCO₂/t`) gazetted by BEE.
- **Target Intensity:** Annual statutory GEI limit (`tCO₂/t`) set by BEE that a plant must meet to avoid a deficit.
- **Achieved Output / Projected Output:** Actual verified production tonnage (once audited) or modeled annual production output (`tonnes`) for the selected compliance year.
- **Achieved Intensity / Mode GEI:** In planning mode, **Mode GEI** is the most likely operating intensity used as the central mode inside the 3-point PERT forecast (`Min / Mode / Max GEI`). Once **Audited Verified Emissions** (`tCO₂`) are entered in Tab 1, `Achieved Intensity = Verified Emissions ÷ Achieved Output` locks cleanly with zero forecast uncertainty (`Min = Mode = Max = Mode GEI`)."""
        },
        {
            "cat": "📖 2. Complete CCTS & CLIC Glossary (Plain Simple Terms)",
            "q": "Trading & Market Mechanics: CCC, MCP, Closed Double-Sided Auction, Sealed Bid, Price Band, Banking, CUF Shock Factor",
            "a": """- **CCC (Carbon Credit Certificate):** Official tradable BEE compliance instrument where **1 CCC = 1 tonne CO₂e** reduced below Target Intensity.
- **Market Clearing Price (MCP):** Single uniform clearing price (`₹/CCC`) at which aggregate market buy demand equals aggregate sell supply in a trading session.
- **Closed Double-Sided Auction Mechanism:** Exchange settlement protocol (`PXIL / IEX`) where buyers submit sealed maximum buy bids and sellers submit sealed minimum sell offers simultaneously; all matched orders clear uniformly at one **MCP** (`Price Band: Floor Price` to `Forbearance Price`).
- **Sealed Bid:** A confidential buy ceiling price or sell floor price (`₹/CCC`) entered for a facility in Tab 2 that overrides default bidding behavior during exchange clearing.
- **Banking (Carry-Forward %):** Share (`%`) of earned Surplus CCCs that companies withhold from spot exchange sale and reserve to meet stricter future (`2027–2030`) targets. Higher banking reduces spot market liquidity and can trigger shortfall risk for deficit buyers.
- **CUF Shock Factor:** Percentage production adjustment (`% Capacity Utilization Factor` shift, `-20% to +20%`) stress-testing how plant utilization booms or slowdowns alter CCC demand, surplus supply, and clearing price."""
        },
        {
            "cat": "📖 2. Complete CCTS & CLIC Glossary (Plain Simple Terms)",
            "q": "Abatement, Simulation & Treasury Terms: MACC, Sub-MCP, Abatement Lever, Stochastic PERT, Monte Carlo, Internal Pricing, Buying Tranche, Liquidity Coverage Ratio",
            "a": """- **MACC (Marginal Abatement Cost Curve):** Ranked ladder of engineering decarbonisation projects showing marginal cost per tonne of CO₂ avoided (`₹/tCO₂`) and total abatement potential (`tCO₂`).
- **Abatement Lever:** A specific operational or capital technology (such as Waste Heat Recovery WHRS, Alternative Fuels AFR, Clinker Substitution, or Renewable Power RE) that lowers a plant's emissions. You can uncheck a lever or set capacity & price to `0` if already exhausted.
- **Sub-MCP:** Any MACC abatement lever whose marginal cost (`₹/tCO₂`) is **lower than Expected MCP**—making internal project execution cheaper than buying CCCs on the exchange.
- **Stochastic PERT:** A 3-point probability distribution defined by Optimistic (`Min GEI`), Most-Likely (`Mode GEI`), and Pessimistic (`Max GEI`) bounds.
- **Monte Carlo Simulation:** Automated computational sampling (`10,000` PERT draws across all `248` Indian DC plants for CCC Demand & Supply; `5,000` exchange clearing auctions for MCP) to quantify full probability ranges rather than one fragile guess.
- **P10, P50 (Median), P90 in Demand/Supply Results:** Across 10,000 Monte Carlo plant runs: **P10** represents the conservative downside (10th percentile net CCC position—worst surplus / highest deficit), **P50 (Median)** is the 50/50 midpoint volume, and **P90** is the upside 90th percentile outcome.
- **P10, P50 (Median), P90 in Price Discovery Results:** Across 5,000 cleared exchange sessions: **P10** is the low clearing price exceeded in 90% of sessions, **P50 (Median)** is the exact 50/50 midpoint clearing price, **Expected MCP** is the expected mean clearing price, and **P90** is the **Treasury Safe Ceiling** covering 90% of simulated market outcomes.
- **Internal Carbon Pricing (ICP):** An internal shadow price (`₹/tCO₂`) set by corporate finance to value multi-year carbon liabilities and justify green CapEx projects in advance.
- **Buying Tranche (`35% / 35% / 30%`):** Phased procurement split allocating CCC purchases across Q1 (35%), Q2 (35%), and Q3 (30%) windows to avoid late-cycle price squeezes before the July 31 BEE filing deadline.
- **Liquidity Coverage Ratio:** National exchange health metric equal to `(Total National Spot Supply ÷ Total National Buy Demand) × 100%`. Ratios below 100% mean physical scarcity where deficit plants risk partial unfulfilled buy orders."""
        },
        {
            "cat": "📖 2. Complete CCTS & CLIC Glossary (Plain Simple Terms)",
            "q": "Cross-Border Terms: EU CBAM, CBAM UK, and Article 9 EU CBAM",
            "a": """- **EU CBAM (`Regulation 2023/956`):** The European Union's **Carbon Border Adjustment Mechanism** charging European importers for embedded GHG emissions in covered exports (`Cement`, `Steel`, `Aluminium`, etc.) priced near the EU ETS benchmark (`~€85/tCO₂`).
- **CBAM UK:** The United Kingdom's equivalent border carbon adjustment levy scheduled for UK-bound exports of covered industrial sectors starting `2027`.
- **Article 9 EU CBAM:** Legal provision under EU Regulation 2023/956 allowing exporters to deduct **explicit carbon prices effectively paid in the country of origin** (such as Indian CCTS compliance costs) rupee-for-rupee against their European CBAM border liability, provided verified origin payment documentation exists. *(Opt-in in Tab 7; defaults to OFF / 0% for domestic-only producers.)*"""
        },
        {
            "cat": "📊 3. All 5 Financial & Market Charts Explained Simply",
            "q": "How do I read all 5 charts in Tab 5 (Price Discovery & Exposure) and the Advisory PDF?",
            "a": """1. **Chart 1 — Supply vs. Demand Intersection (Merit-Order Equilibrium):** Blue curve shows total exchange buy demand across 248 plants (decreasing as price rises); red curve shows available sell supply (increasing as price rises). The green diamond marks **Expected MCP** where supply meets demand.
2. **Chart 2 — Clearing Price Clustering & Cleared Volume:** Bars show how frequently (`%` of 5,000 sessions) each ₹25 price tick cleared, overlaid with traded CCC volume and markers for Expected MCP & P90 Safe Ceiling.
3. **Chart 3 — Budget Confidence Curve (Cumulative CDF):** Plots cumulative probability (`0%–100%`) against CCC price. Budgeting at P50 leaves a 50% overrun risk; provisioning at **P90** covers 90% of simulated outcomes.
4. **Chart 4 — Top 5 Budget Variance Drivers (Tornado Chart):** Ranks key sensitivity shocks in `₹ Cr` (Output swings ±10%, Price squeeze to P90, Banking withholding, MACC delay, Target tightening)—Red bars show downside cost expansion; Green bars show potential savings.
5. **Chart 5 — Quarterly Buying Windows & Price Trajectory:** Combines recommended **35% Q1 / 35% Q2 / 30% Q3** buying tranches (blue bars) with projected seasonal auction pricing rising toward the July 31 BEE compliance deadline."""
        },

        # Category 4: Tab-by-Tab Guide
        {
            "cat": "🧭 4. Complete Tab-by-Tab Platform Guide (Tabs 0–10)",
            "q": "Tabs 0–3 (Executive Summary, Plant Profile, MACC Abatement & 2030 Decarbonisation Roadmap): How do they work together?",
            "a": """- **Tab 0 (Executive Summary):** Clean C-suite overview reconciling `Baseline Intensity (2024)`, `Target Intensity`, `Mode GEI`, `Projected Output`, `CCC Demand & Supply`, `Expected Price / CCC`, `Net Cashflow Exposure` (incl. `P10–P90` bands & unfilled 2x shortfall), `2x Penalty Exposure`, `Abate vs. Buy Capital Decision`, `Active Cycle CCC Registry`, and the aligned 13-column plant table + PDF export.
- **Tab 1 (Plant Profile & Verified Actuals):** Enter audited `tonnes` output & `tCO₂` emissions (`Achieved GEI = Emissions ÷ Output`, locking zero variance) or export the read-only facility register. Quick-tweaks live cleanly in the left Sidebar.
- **Tab 2 (Plant MACC Abatement):** Inspect sector engineering levers (`₹/tCO₂` vs MCP), enable sub-MCP portfolio optimizations, **uncheck or zero (`Potential = 0`, `Cost = 0`) already-exhausted technologies**, and enter optional sealed buy/sell limit orders.
- **Tab 3 (2030 Decarbonisation Roadmap):** Configure CAGR intensity tightening sliders, production growth (`%/yr`), and MACC overlays (`2024–2030`), push temporary `2027–2029` targets to the Monte Carlo engine, and run the **Internal Carbon Pricing (ICP)** simulator."""
        },
        {
            "cat": "🧭 4. Complete Tab-by-Tab Platform Guide (Tabs 0–10)",
            "q": "Tabs 4–9 (CCC Monte Carlo, Price Discovery, Market Analytics, CBAM, Advisory Report & Historical Intake): What does each deliver?",
            "a": """- **Tab 4 (CCC Monte Carlo):** 10,000-draw PERT demand, surplus, `P10 / Median / P90` ranges, and shortfall probabilities across every facility.
- **Tab 5 (Price Discovery & Exposure):** `5,000`-session clearing prices (`Expected MCP`, `P10`, `P50`, `P90`), **Forbearance Price Breach Stress Test** slider, `Facility CCC Inventory & Quarterly Tranches`, all 5 explained market/treasury charts, and plant-level cashflow table.
- **Tab 6 (Market & Sector Analytics):** National 248-plant market balance, **Liquidity Coverage Ratio**, sector performance breakdowns, and your corporate GEI vs Sector Peer Average.
- **Tab 7 (CBAM Export Exposure):** Opt-in module (`Default: OFF / 0% Exports`). Activate only for EU or UK export shares to model Article 9 origin CCTS deductions.
- **Tab 8 (Commercial Advisory Report):** Synchronized on-screen executive report matching **Tab 0** and the **7-Page Board Advisory PDF** (`100%` aligned KPIs, facility audit table, milestones, charts, conditional Domestic Forbearance / EU CBAM schedule, and Board Sign-Off).
- **Tab 9 (Historical & CapEx Intake):** Log audited **FY23–FY25** production/emissions and sanctioned CapEx pipelines for Climactio advisory calibration."""
        },

        # Category 5: Governance & Support
        {
            "cat": "📋 5. Data Security, Session Isolation & Support",
            "q": "Are master Excel files or code ever modified when scenarios are tested?",
            "a": """No. All sidebar inputs, Verified Emissions entries, MACC edits, 2030 Roadmap syncs, and stress tests remain **strictly inside temporary browser session memory**. Master Excel workbooks and base code are never overwritten."""
        },
        {
            "cat": "📋 5. Data Security, Session Isolation & Support",
            "q": "How can I contact Climactio Services Private Limited for enterprise advisory or technical support?",
            "a": """**Climactio Services Private Limited**
- **Phone:** +91 8660310017
- **Email:** Kaustav@Climactio.In
- **Corporate Address:** 3rd Floor, Raj Pinnacle, Doddanekundi Industrial Area, Bangalore – 560048."""
        }
    ]

    # Filter by search
    if search_q:
        filtered_faqs = [
            f for f in faqs 
            if search_q in f["q"].lower() or search_q in f["a"].lower() or search_q in f["cat"].lower()
        ]
        st.write(f"Showing **{len(filtered_faqs)}** result(s) matching: `'{search_q}'`")
    else:
        filtered_faqs = faqs

    if not filtered_faqs:
        st.warning(f"No entries found matching '{search_q}'. Try keywords like 'Mode GEI', 'Forbearance', 'P90', 'Shortfall', 'MACC', 'Article 9', or 'Banking'.")
        return

    # Group by category
    cats = []
    for f in filtered_faqs:
        if f["cat"] not in cats:
            cats.append(f["cat"])

    for cat in cats:
        st.subheader(cat)
        cat_items = [f for f in filtered_faqs if f["cat"] == cat]
        for item in cat_items:
            with st.expander(f"📌 {item['q']}", expanded=(len(filtered_faqs) <= 3)):
                st.markdown(item["a"])


def _ss(key, default=None):
    if key not in st.session_state:
        st.session_state[key] = default
    return st.session_state[key]

# Session State Keys
_ss("login_mode", None)
_ss("role", None)
_ss("company", None)
_ss("overrides", {})
_ss("price_engine", ENGINE_MACC)
_ss("run_mc", False)
_ss("run_pd", False)
_ss("df_plants", None)
_ss("load_source", None)
_ss("new_facilities", [])
_ss("macc_abate_overrides", {})
_ss("auction_bid_overrides", {})
_ss("corp_overrides", {})
_ss("corp_macc_overrides", {})
_ss("corp_macc_cost_overrides", {})
_ss("corp_macc_table_state", {})
_ss("corp_auction_overrides", {})

# ---------------------------------------------------------------------------
# Climactio Institutional Branding Helpers
# ---------------------------------------------------------------------------
def render_climactio_header(subtitle: str = "Enterprise Carbon Market Architecture & Simulation Engine"):
    c1, c2 = st.columns([1.2, 6.8])
    with c1:
        if os.path.exists(LOGO_PATH):
            st.image(LOGO_PATH, width=105)
    with c2:
        st.markdown(
            f"""
            <div style="padding-top: 2px;">
                <div style="display: flex; align-items: baseline; gap: 14px; flex-wrap: wrap;">
                    <span style="font-size: 42px; font-weight: 900; color: #059669; letter-spacing: -1px; text-shadow: 0 1px 3px rgba(5,150,105,0.2);">CLIC</span>
                    <span style="font-size: 24px; font-weight: 800; letter-spacing: -0.5px; opacity: 0.95;">Climactio Intelligence for CCTS</span>
                </div>
                <div style="font-size: 15px; font-weight: 600; color: #059669; margin-top: 3px; letter-spacing: 0.2px;">
                    Climactio Services Private Limited • {subtitle}
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )
    st.divider()

def render_company_header(comp_name: str, compliance_year: int = None):
    if compliance_year is None:
        compliance_year = st.session_state.get("admin_last_compliance_year") or st.session_state.get("compliance_year") or st.session_state.get("corp_compliance_yr") or 2026
    formatted_name = format_company_name(comp_name)
    logo_b64 = get_logo_base64()
    logo_tag = f'<img src="data:image/png;base64,{logo_b64}" style="height: 48px; object-fit: contain; margin-right: 16px; vertical-align: middle; filter: drop-shadow(0 2px 6px rgba(0,0,0,0.4));">' if logo_b64 else ''

    hero_banner = f"""<div style="background: linear-gradient(135deg, #022c22 0%, #064e3b 28%, #065f46 55%, #0f172a 85%, #090d16 100%); border: 1.5px solid rgba(16, 185, 129, 0.35); border-radius: 16px; padding: 24px 28px; margin-bottom: 16px; box-shadow: 0 8px 24px rgba(4, 78, 57, 0.16), 0 2px 6px rgba(0, 0, 0, 0.08); position: relative; overflow: hidden;">
<svg style="position: absolute; right: -20px; top: -10px; bottom: -10px; height: 120%; width: 55%; opacity: 0.16; pointer-events: none;" viewBox="0 0 500 200" preserveAspectRatio="none"><path d="M0,80 C140,160 300,10 500,90 L500,200 L0,200 Z" fill="#10b981"></path><path d="M0,50 C180,0 260,150 500,40 L500,200 L0,200 Z" fill="#34d399"></path></svg>
<div style="position: relative; z-index: 1;">
<div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 18px;">
<div style="display: flex; align-items: center;">
{logo_tag}
<div>
<div style="display: flex; align-items: center; gap: 10px; flex-wrap: wrap;">
<span style="font-size: 27px; font-weight: 900; color: #ffffff; letter-spacing: -0.5px; line-height: 1.2;">🏢 {formatted_name}</span>
<span style="background: rgba(16, 185, 129, 0.22); border: 1px solid rgba(16, 185, 129, 0.5); color: #6ee7b7; font-size: 11px; font-weight: 800; padding: 2px 9px; border-radius: 20px; letter-spacing: 0.5px;">OBLIGATED ENTITY</span>
</div>
<div style="font-size: 13.5px; color: #cbd5e1; margin-top: 4px; font-weight: 500;">CCTS Enterprise Compliance Portfolio • Designated Consumer Facilities</div>
</div>
</div>
<div style="display: flex; align-items: center; gap: 12px; flex-wrap: wrap;">
<div style="background: rgba(0,0,0,0.32); border: 1px solid rgba(255,255,255,0.12); padding: 7px 14px; border-radius: 10px; text-align: right;">
<div style="font-size: 10.5px; color: #94a3b8; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">Statutory Regime</div>
<div style="font-size: 13px; font-weight: 800; color: #6ee7b7;">Intensity-Based (BEE)</div>
</div>
<div style="background: rgba(16, 185, 129, 0.16); border: 1px solid rgba(16, 185, 129, 0.4); padding: 7px 14px; border-radius: 10px; text-align: right;">
<div style="font-size: 10.5px; color: #a7f3d0; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">Compliance Cycle</div>
<div style="font-size: 13px; font-weight: 800; color: #ffffff;">FY {compliance_year} Active</div>
</div>
</div>
</div>
</div>
</div>"""
    st.markdown(hero_banner, unsafe_allow_html=True)

def render_market_ticker_strip(comp_name: str = None, compliance_year: int = None):
    if compliance_year is None:
        compliance_year = st.session_state.get("admin_last_compliance_year") or st.session_state.get("compliance_year") or st.session_state.get("corp_compliance_yr") or 2026
    bg = "#090d16"
    border = "#1e293b"
    txt_lbl = "#cbd5e1"
    txt_val = "#ffffff"
    accent_green = "#34d399"

    is_corp_ctx = (comp_name is not None) or (_ss("role") == "corp")
    if is_corp_ctx:
        pf = st.session_state.get("corp_pfloor", DEFAULT_PRICE_FLOOR)
        pc = st.session_state.get("corp_pcap", DEFAULT_PRICE_CAP)
        ps = st.session_state.get("corp_price_summary")
    else:
        pf = st.session_state.get("price_floor", DEFAULT_PRICE_FLOOR)
        pc = st.session_state.get("price_cap", DEFAULT_PRICE_CAP)
        ps = st.session_state.get("price_summary")
    mcp_chip = ""
    if isinstance(ps, dict) and ps.get("expected_mcp") is not None:
        mcp_chip = (
            f'<div><span style="color: {txt_lbl}; font-size: 11px;">EXPECTED MCP: </span>'
            f'<span style="color: #6ee7b7; font-weight: 800;">₹{float(ps["expected_mcp"]):,.0f}/CCC</span></div>'
        )

    html = (
        f'<div class="clic-market-ticker" style="background:{bg}; border: 1.5px solid {border}; border-radius: 12px; padding: 10px 20px; margin-bottom: 20px; display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 14px; font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, sans-serif; box-shadow: 0 4px 12px rgba(0,0,0,0.18);">'
        f'<div style="display: flex; align-items: center; gap: 12px; flex-wrap: wrap;">'
        f'<span style="display: inline-flex; align-items: center; gap: 6px; background: rgba(16,185,129,0.20); border: 1px solid rgba(52,211,153,0.55); padding: 4px 12px; border-radius: 20px; font-size: 11.5px; font-weight: 800; color: {accent_green}; letter-spacing: 0.5px;">'
        f'<span style="width: 7px; height: 7px; border-radius: 50%; background: {accent_green}; box-shadow: 0 0 8px {accent_green};"></span>'
        f'CCTS CYCLE {compliance_year} ACTIVE'
        f'</span>'
        f'<span style="color: #334155;">|</span>'
        f'<span style="font-size: 11.5px; color: {txt_lbl}; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">STATUTORY REGIME:</span>'
        f'<span style="font-size: 12.5px; font-weight: 800; color: #a7f3d0;">INTENSITY-BASED (BASELINE &amp; CREDIT)</span>'
        f'</div>'
        f'<div style="display: flex; align-items: center; gap: 18px; font-family: \'JetBrains Mono\', \'Roboto Mono\', Menlo, monospace; font-size: 12px; flex-wrap: wrap;">'
        f'{mcp_chip}'
        f'<div><span style="color: {txt_lbl}; font-size: 11px;">PRICE BAND: </span><span style="color: {txt_val}; font-weight: 800;">₹{int(pf):,} – ₹{int(pc):,}</span></div>'
        f'<div><span style="color: {txt_lbl}; font-size: 11px;">SETTLEMENT: </span><span style="color: #7dd3fc; font-weight: 800;">SEALED DOUBLE-AUCTION CLEARING</span></div>'
        f'<div><span style="color: {txt_lbl}; font-size: 11px;">INTER-NETTING: </span><span style="color: #fda4af; background: rgba(244,63,94,0.24); border: 1px solid rgba(251,113,133,0.45); padding: 2px 8px; border-radius: 4px; font-weight: 800;">PROHIBITED (BEE)</span></div>'
        f'</div></div>'
    )
    st.markdown(html, unsafe_allow_html=True)

def render_sidebar_branding():
    if os.path.exists(LOGO_PATH):
        st.sidebar.image(LOGO_PATH, width=80)
    st.sidebar.markdown(
        """<div style="margin-top: -6px; margin-bottom: 12px; padding: 10px 12px; background: rgba(16,185,129,0.08); border: 1px solid rgba(16,185,129,0.25); border-radius: 10px;">
<div style="font-size: 20px; font-weight: 900; color: #10b981; letter-spacing: 0.5px; line-height: 1.1;">CLIC</div>
<div style="font-size: 12.5px; font-weight: 800; color: #0f172a; line-height: 1.25; margin-top: 3px;">Climactio Intelligence for CCTS</div>
<div style="font-size: 10.5px; color: #475569; margin-top: 2px;">Climactio Services Private Limited</div>
</div>""",
        unsafe_allow_html=True
    )

# News Helper Functions
def load_market_news() -> List[dict]:
    path = os.path.join(CONFIG_DIR, "market_news.json")
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return []

def save_market_news(news_list: List[dict]):
    path = os.path.join(CONFIG_DIR, "market_news.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(news_list, f, indent=2)

def render_news_banner():
    news_items = load_market_news()
    active_news = [n for n in news_items if n.get("active", True)]
    if active_news:
        latest = active_news[0]
        extra_count = len(active_news) - 1
        more_badge = f" <span style='font-size:11px; background:#d1fae5; color:#065f46; padding:2px 8px; border-radius:12px; font-weight:700;'>+{extra_count} more active alert{'s' if extra_count>1 else ''}</span>" if extra_count > 0 else ""
        st.markdown(
            f"""
<div class="news-banner">
<span style="font-weight: 700; color: #065f46; text-transform: uppercase; font-size: 12px; letter-spacing: 0.5px;">📢 REGULATORY ALERT & MARKET UPDATE ({latest.get('date', 'Latest')}){more_badge}</span><br>
<span style="font-weight: 700; font-size: 14.5px;">{latest.get('title', '')}</span>
<p style="margin: 4px 0 0 0; font-size: 13.5px; opacity: 0.85;">{latest.get('summary', '')}</p>
</div>
            """,
            unsafe_allow_html=True
        )
        if extra_count > 0:
            with st.expander(f"📜 View All Active Regulatory Alerts ({len(active_news)})"):
                for idx_an, an in enumerate(active_news[1:], 2):
                    st.markdown(f"**{idx_an}. [{an.get('date', '')}] {an.get('title', '')}** — *{an.get('category', '')}*")
                    st.caption(an.get('summary', ''))

def load_year_rules() -> dict:
    path = os.path.join(CONFIG_DIR, "year_rules.json")
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def load_company_credentials() -> dict:
    path = os.path.join(CONFIG_DIR, "company_credentials.json")
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

# ---------------------------------------------------------------------------
# Data loading (for Market Admin & National Registry)
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def _load_existing_main(excel_path):
    return load_main_sheet_from_excel(excel_path)[0]

@st.cache_data(show_spinner=False)
def _load_rebuilt_main(excel_path, year):
    return rebuild_main_sheet_from_sources(excel_path, compliance_year=year)[0]

def load_facility_data(auth_mode, auth_company, data_mode, uploaded_csv, compliance_year):
    """Load facility data for 248 installations."""
    df_plants = None
    load_source = None

    if data_mode == "Existing Excel 'Main Sheet'":
        if os.path.exists(EXCEL_PATH):
            df_plants = _load_existing_main(EXCEL_PATH)
            load_source = "Main Sheet"
    elif data_mode == "Rebuild from source tabs":
        if os.path.exists(EXCEL_PATH):
            with st.spinner("Rebuilding Main Sheet from source tabs…"):
                df_plants = _load_rebuilt_main(EXCEL_PATH, compliance_year)
            load_source = "Rebuilt from sources"
    else:
        if uploaded_csv is not None:
            try:
                df_up = pd.read_csv(uploaded_csv)
                col_map = {}
                for c in df_up.columns:
                    cs = str(c).strip().lower()
                    if "reg" in cs: col_map[c] = "Reg_Number"
                    elif "company" in cs: col_map[c] = "Company"
                    elif "plant" in cs and "reg" not in cs: col_map[c] = "Plant"
                    elif "baseline" in cs: col_map[c] = "Baseline_GEI"
                    elif "target" in cs: col_map[c] = "Target_GEI"
                    elif "base" in cs and "prod" in cs: col_map[c] = "Base_Production"
                    elif "actual" in cs or "2026" in cs: col_map[c] = "Actual_Production"
                    elif "min" in cs: col_map[c] = "Min_GEI"
                    elif "mode" in cs or "most" in cs or "median" in cs: col_map[c] = "Mode_GEI"
                    elif "max" in cs: col_map[c] = "Max_GEI"
                df_up = df_up.rename(columns=col_map)
                for col in MAIN_SHEET_COLS:
                    if col not in df_up.columns: df_up[col] = np.nan
                df_plants = df_up[MAIN_SHEET_COLS]
                load_source = "Uploaded CSV"
            except Exception as e:
                st.error(f"Failed to read CSV: {e}")

    if df_plants is None or df_plants.empty:
        return None, None, None, None

    df_plants = add_sector_column(df_plants)

    # Apply overrides (year-aware)
    adm_ov_key = f"admin_overrides_{compliance_year}"
    if compliance_year > 2026:
        overrides = st.session_state.get(adm_ov_key, {})
    else:
        overrides = st.session_state.get(adm_ov_key, st.session_state.get("admin_overrides", {}))
    is_future_yr = (compliance_year > 2026)

    # Immediately ingest pending data_editor edits from session state
    adm_ed_key = f"admin_facilities_editor_{compliance_year}"
    if adm_ed_key in st.session_state:
        ed_state = st.session_state[adm_ed_key]
        if isinstance(ed_state, dict) and "edited_rows" in ed_state and ed_state["edited_rows"]:
            for r_idx, chgs in ed_state["edited_rows"].items():
                if r_idx < len(df_plants):
                    r_reg = str(df_plants.iloc[r_idx]["Reg_Number"])
                    if r_reg not in overrides:
                        overrides[r_reg] = {}
                    for col_k, val in chgs.items():
                        c_mapped = "Min_GEI" if col_k == "Low_GEI" else ("Max_GEI" if col_k == "High_GEI" else col_k)
                        overrides[r_reg][c_mapped] = float(val) if val is not None else 0.0
                    # If Mode_GEI is changed, auto-align Min_GEI and Max_GEI if not explicitly specified
                    if "Mode_GEI" in chgs:
                        m_val = float(chgs["Mode_GEI"]) if chgs["Mode_GEI"] is not None else 0.0
                        if "Min_GEI" not in chgs and "Low_GEI" not in chgs:
                            overrides[r_reg]["Min_GEI"] = m_val * 0.98 if m_val > 0 else 0.0
                        if "Max_GEI" not in chgs and "High_GEI" not in chgs:
                            overrides[r_reg]["Max_GEI"] = m_val * 1.02 if m_val > 0 else 0.0
            st.session_state[adm_ov_key] = overrides
            if compliance_year == 2026:
                st.session_state["admin_overrides"] = overrides

    if is_future_yr:
        blank_cols = ["Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Low_GEI", "Mode_GEI", "High_GEI", "Min_GEI", "Max_GEI"]
        for idx_p, row_p in df_plants.iterrows():
            reg = str(row_p["Reg_Number"])
            if reg in overrides:
                for k, v in overrides[reg].items():
                    target_k = "Min_GEI" if k == "Low_GEI" else ("Max_GEI" if k == "High_GEI" else k)
                    if target_k in df_plants.columns and v is not None:
                        df_plants.at[idx_p, target_k] = float(v)
            else:
                for k in blank_cols:
                    if k in df_plants.columns:
                        df_plants.at[idx_p, k] = 0.0
    else:
        if overrides:
            for reg, ov in overrides.items():
                mask = df_plants["Reg_Number"].astype(str) == str(reg)
                for k, v in ov.items():
                    target_k = "Min_GEI" if k == "Low_GEI" else ("Max_GEI" if k == "High_GEI" else k)
                    if target_k in df_plants.columns and v is not None:
                        df_plants.loc[mask, target_k] = float(v)

    # Ensure numeric columns are strictly float
    for num_c in ["Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI"]:
        if num_c in df_plants.columns:
            df_plants[num_c] = pd.to_numeric(df_plants[num_c], errors="coerce").fillna(0.0)

    sim_df = apply_sidebar_adjustments(df_plants, compliance_year,
                                       _ss("banking_pct", 0), _ss("cuf_shock", 0))
    return sim_df, None, None, load_source

def df_to_excel_bytes(dfs):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet, d in dfs.items():
            d.to_excel(writer, sheet_name=sheet, index=False)
    buf.seek(0)
    return buf.read()

# ---------------------------------------------------------------------------
# Google GenAI (Auto-Update tab)
# ---------------------------------------------------------------------------
try:
    from google import genai as _genai_mod
    HAS_GENAI = True
except Exception:
    HAS_GENAI = False
    _genai_mod = None

GEMINI_PROMPT = """
You are a data-extraction assistant for India's Carbon Compliance Credit Scheme (CCTS).
Extract plant/corporate disclosure data from the uploaded BEE target document or BRSR report.

Return ONLY a JSON array of objects, each with these exact fields:
- company (string)
- plant (string)
- reg_number (string)
- baseline_gei (number, GHG intensity 2023-24)
- target_gei (number, target intensity 2025-26)
- base_production (number, 2024 equivalent output)
- actual_production (number, 2026 equivalent product)
- min_gei (number, best-case intensity)
- mode_gei (number, most-likely intensity / CAGR)
- max_gei (number, worst-case intensity)

Rules:
- Use only numbers present in the document; do not invent values.
- If a field is unavailable, set it to null.
- One object per plant/facility.
- Output valid JSON only, no markdown fences, no explanation.
"""

def gemini_parse_pdf(pdf_file, api_key):
    if not HAS_GENAI:
        raise RuntimeError("google-genai is not installed. Add it to requirements.txt.")
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is not set.")
    from google import genai as genai_mod
    client = genai_mod.Client(api_key=api_key)

    pdf_file.seek(0)
    with pdfplumber.open(pdf_file) as pdf:
        text = "\\n".join((p.extract_text() or "") for p in pdf.pages)
    if not text.strip():
        raise ValueError("No text could be extracted from the PDF.")

    response = client.models.generate_content(
        model="gemini-2.0-flash",
        contents=GEMINI_PROMPT + "\\n\\n--- DOCUMENT TEXT ---\\n" + text[:12000],
    )
    raw = response.text or "[]"
    raw = raw.strip()
    if raw.startswith("```"):
        raw = raw.strip("`")
        if "\\n" in raw:
            raw = "\\n".join(raw.split("\\n")[1:])
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        start = raw.find("[")
        end = raw.rfind("]")
        if start != -1 and end != -1 and end > start:
            data = json.loads(raw[start:end + 1])
        else:
            raise
    records = []
    for item in data:
        records.append({
            "Company": item.get("company"),
            "Plant": item.get("plant"),
            "Reg_Number": item.get("reg_number"),
            "Baseline_GEI": clean_num(item.get("baseline_gei")),
            "Target_GEI": clean_num(item.get("target_gei")),
            "Base_Production": clean_num(item.get("base_production")) or 0.0,
            "Actual_Production": clean_num(item.get("actual_production")),
            "Min_GEI": clean_num(item.get("min_gei")),
            "Mode_GEI": clean_num(item.get("mode_gei")),
            "Max_GEI": clean_num(item.get("max_gei")),
        })
    records = [r for r in records if r["Reg_Number"] and r["Baseline_GEI"] is not None
               and r["Target_GEI"] is not None and r["Actual_Production"] is not None
               and r["Min_GEI"] is not None and r["Mode_GEI"] is not None
               and r["Max_GEI"] is not None]
    return records

# ---------------------------------------------------------------------------
# Elite Commercial Advisory Report Generator (5 Core Sections in Uniform A4 PDF)
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False, max_entries=16)
def _cached_run_ccc_mc(df_in: pd.DataFrame, n_sim: int, seed: int):
    return run_ccc_monte_carlo(df_in, n_sim=n_sim, seed=seed)

@st.cache_data(show_spinner=False, max_entries=16)
def _cached_run_price_disc(
    demand_vols: np.ndarray,
    surplus_vols: np.ndarray,
    price_floor: float,
    price_cap: float,
    n_sessions: int,
    seed: int,
    engine: str,
    macc_caps: Optional[np.ndarray],
    buyer_items: Tuple[Tuple[int, float], ...],
    seller_items: Tuple[Tuple[int, float], ...],
):
    return run_price_discovery(
        demand_vols, surplus_vols,
        price_floor=price_floor, price_cap=price_cap,
        n_sessions=n_sessions, seed=seed,
        engine=engine,
        macc_inr_per_tco2=macc_caps,
        buyer_bid_overrides=dict(buyer_items) if buyer_items else None,
        seller_offer_overrides=dict(seller_items) if seller_items else None,
    )

@st.cache_data(show_spinner=False, max_entries=8)
def generate_commercial_advisory_pdf(
    company_name, active_plants, my_res, my_sum, price_sum, price_tick, curves_data, mcps, decarb_data, macc_table,
    include_cbam: bool = False, cbam_export_pct: float = 0.0
):
    buf = io.BytesIO()
    has_export_cbam = bool(include_cbam) and float(cbam_export_pct or 0.0) > 0.0
    comp_yr = int((my_sum or {}).get('compliance_year', 2026) or 2026)
    bank_pct_ref = float((my_sum or {}).get('seller_banking_pct', (my_sum or {}).get('banking_carry_pct', 0.0)) or 0.0)
    emcp = float(price_sum['expected_mcp']) if price_sum else float(DEFAULT_PRICE_CAP)
    p10_val = float((price_sum or {}).get('p10', emcp)) if price_sum else emcp
    p50_val = float(price_sum['p50']) if price_sum else emcp
    p90_val = float(price_sum['p90']) if price_sum else emcp
    mkt_fill_rate = float((price_sum or {}).get('mkt_fill_rate', 1.0)) if price_sum else 1.0
    price_cap_ref = float((price_sum or {}).get('price_cap', (my_sum or {}).get('price_cap', DEFAULT_PRICE_CAP)))
    net_bal = float(my_sum['total_mean_net']) if my_sum else 0.0
    p10_net_bal = float((my_sum or {}).get('total_p10_net', my_res["P10_Net_Position"].sum() if (my_res is not None and not my_res.empty and "P10_Net_Position" in my_res.columns) else net_bal))
    p90_net_bal = float((my_sum or {}).get('total_p90_net', my_res["P90_Net_Position"].sum() if (my_res is not None and not my_res.empty and "P90_Net_Position" in my_res.columns) else net_bal))
    tot_dem = float(my_sum['total_gross_demand']) if my_sum else 0.0
    tot_sup = float(my_sum['total_gross_supply']) if my_sum else 0.0
    applied_macc_t = float((my_sum or {}).get('total_macc_abated', 0.0) or 0.0)
    applied_macc_cost = float((my_sum or {}).get('total_macc_cost', 0.0) or 0.0)
    if applied_macc_t == 0.0 and my_res is not None and not my_res.empty and "MACC_Abated_tCO2" in my_res.columns:
        applied_macc_t = float(my_res["MACC_Abated_tCO2"].fillna(0).sum())
    raw_dem = float((my_sum or {}).get('raw_gross_demand', tot_dem + applied_macc_t))

    sell_frac = max(0.0, 1.0 - bank_pct_ref / 100.0)
    pen_px = emcp if emcp > 0 else price_cap_ref
    filled_dem = tot_dem * mkt_fill_rate
    unfilled_dem = tot_dem * (1.0 - mkt_fill_rate)
    unfilled_pen_inr = unfilled_dem * pen_px * 2.0
    tot_cost = (filled_dem * emcp) + unfilled_pen_inr
    sellable_sup_pdf = tot_sup * sell_frac
    tot_rev = sellable_sup_pdf * emcp
    net_cashflow = (tot_rev - tot_cost) - applied_macc_cost
    penalty_exposure = tot_dem * pen_px * 2.0

    src_tbl_cal = my_res if (my_res is not None and not my_res.empty) else active_plants
    bp_map_pdf = {}
    if active_plants is not None and not active_plants.empty and "Base_Production" in active_plants.columns:
        bp_map_pdf = active_plants.set_index(active_plants["Reg_Number"].astype(str))["Base_Production"].to_dict()
    cal_aprod = float(src_tbl_cal["Actual_Production"].fillna(0).sum()) if "Actual_Production" in src_tbl_cal.columns else 0.0
    if "Base_Production" in src_tbl_cal.columns:
        cal_bprod_s = src_tbl_cal["Base_Production"].fillna(0)
    else:
        cal_bprod_s = src_tbl_cal["Reg_Number"].astype(str).map(bp_map_pdf).fillna(src_tbl_cal.get("Actual_Production", 0)).fillna(0)
    cal_bprod = float(cal_bprod_s.sum())
    cal_bgei = float((src_tbl_cal["Baseline_GEI"].fillna(0) * cal_bprod_s).sum() / (cal_bprod if cal_bprod > 0 else 1)) if "Baseline_GEI" in src_tbl_cal.columns else 0.0
    cal_tgei = float((src_tbl_cal["Target_GEI"].fillna(0) * src_tbl_cal["Actual_Production"].fillna(0)).sum() / (cal_aprod if cal_aprod > 0 else 1)) if "Target_GEI" in src_tbl_cal.columns else 0.0
    cal_mgei = float((src_tbl_cal["Mode_GEI"].fillna(0) * src_tbl_cal["Actual_Production"].fillna(0)).sum() / (cal_aprod if cal_aprod > 0 else 1)) if "Mode_GEI" in src_tbl_cal.columns else 0.0

    def _cf_row_bounds(p10_n, p90_n, m_c):
        def _val(n_v, px_v):
            _p_r = px_v if px_v > 0 else price_cap_ref
            _buy_r = (mkt_fill_rate * px_v) + ((1.0 - mkt_fill_rate) * 2.0 * _p_r)
            return (n_v * _buy_r if n_v < 0 else n_v * sell_frac * px_v) - m_c
        c_opts = [_val(p10_n, p10_val), _val(p10_n, p90_val), _val(p90_n, p10_val), _val(p90_n, p90_val)]
        return min(c_opts), max(c_opts)

    cf_low_tot, cf_high_tot = 0.0, 0.0
    if my_res is not None and not my_res.empty:
        for _, _rcf in my_res.iterrows():
            _p10_n = float(_rcf.get("P10_Net_Position", _rcf.get("Mean_Net_Position_CCC", 0)) or 0)
            _p90_n = float(_rcf.get("P90_Net_Position", _rcf.get("Mean_Net_Position_CCC", 0)) or 0)
            _mc_n = float(_rcf.get("MACC_Cost_INR", 0.0) or 0.0)
            _lo, _hi = _cf_row_bounds(_p10_n, _p90_n, _mc_n)
            cf_low_tot += _lo
            cf_high_tot += _hi
    else:
        cf_low_tot, cf_high_tot = net_cashflow, net_cashflow

    if isinstance(macc_table, dict):
        comp_sec = active_plants["Sector"].iloc[0] if ("Sector" in active_plants.columns and not active_plants.empty) else "Cement"
        macc_table = macc_table.get(comp_sec, next(iter(macc_table.values()), None))

    # Theoretical optimal benchmark against pre-MACC deficit (matches Executive Summary Tab 0)
    _ab_ref_px = emcp if emcp > 0 else price_cap_ref
    opt_summary = {"opt_a": raw_dem * _ab_ref_px, "abated": 0.0, "abate_cost": 0.0, "bought": raw_dem, "opt_b": raw_dem * _ab_ref_px, "savings": 0.0}
    if macc_table is not None and not macc_table.empty and "Cost_INR_tCO2" in macc_table.columns and raw_dem > 0:
        _sub = macc_table.dropna(subset=["Cost_INR_tCO2"]).sort_values("Cost_INR_tCO2")
        _rem = raw_dem
        _ab_t = 0.0
        _ab_c = 0.0
        for _, _mr in _sub.iterrows():
            if _rem <= 0:
                break
            _c = float(_mr["Cost_INR_tCO2"])
            _cap = float(_mr.get("Plant_Abatement_Capacity_tCO2", 0.0) or 0.0)
            if _c <= _ab_ref_px and _cap > 0:
                _tk = min(_cap, _rem)
                _ab_t += _tk
                _ab_c += _tk * _c
                _rem -= _tk
        _opt_b = _ab_c + (_rem * _ab_ref_px)
        opt_summary = {
            "opt_a": raw_dem * _ab_ref_px,
            "abated": _ab_t,
            "abate_cost": _ab_c,
            "bought": _rem,
            "opt_b": _opt_b,
            "savings": max(0.0, (raw_dem * _ab_ref_px) - _opt_b),
        }

    # Actual applied MACC vs Option A baseline
    has_applied_macc = applied_macc_t > 0
    if has_applied_macc:
        eff_opt_a = raw_dem * _ab_ref_px
        eff_opt_b = applied_macc_cost + (tot_dem * _ab_ref_px)
        eff_sav = max(0.0, eff_opt_a - eff_opt_b)
        abate_verdict = {
            "mode": "EXECUTED / LOCKED",
            "abated": applied_macc_t,
            "abate_cost": applied_macc_cost,
            "bought": tot_dem,
            "opt_a": eff_opt_a,
            "opt_b": eff_opt_b,
            "savings": eff_sav,
        }
    else:
        abate_verdict = dict(opt_summary, mode="OPTIMAL BENCHMARK")

    logo_img = None
    if os.path.exists(LOGO_PATH):
        try:
            logo_img = mpimg.imread(LOGO_PATH)
        except Exception:
            logo_img = None

    PAGE_W, PAGE_H = 8.27, 11.69
    TOTAL_PAGES = 7
    month_year_str = datetime.date.today().strftime('%B %Y').upper()

    def _draw_branding(fig, s_title, s_date, page_num):
        ax_bg = fig.add_axes([0, 0, 1, 1])
        ax_bg.set_xlim(0, 1)
        ax_bg.set_ylim(0, 1)
        ax_bg.axis('off')

        ax_bg.add_patch(patches.Rectangle((0.035, 0.015), 0.930, 0.970, fill=False, edgecolor='#d1fae5', linewidth=1.0))
        ax_bg.add_patch(patches.Rectangle((0.035, 0.905), 0.930, 0.080, facecolor='#064e3b', edgecolor='none'))
        ax_bg.add_patch(patches.Rectangle((0.035, 0.902), 0.930, 0.004, facecolor='#10b981', edgecolor='none'))

        if logo_img is not None:
            try:
                ax_lg = fig.add_axes([0.048, 0.912, 0.052, 0.062])
                ax_lg.imshow(logo_img, interpolation='bicubic')
                ax_lg.set_aspect('equal')
                ax_lg.axis('off')
            except Exception:
                pass

        ax_bg.text(0.112, 0.954, 'CLIC', color='#10b981', fontsize=13.5, fontweight='bold', va='center')
        ax_bg.text(0.112, 0.927, 'Climactio Intelligence for CCTS', color='#d1fae5', fontsize=8.0, fontweight='bold', va='center')

        ax_bg.add_patch(patches.Rectangle((0.505, 0.912), 0.445, 0.066, facecolor='#090d16', edgecolor='#10b981', linewidth=1.1))
        ax_bg.text(0.727, 0.953, s_title, color='#ffffff', fontsize=9.8, fontweight='bold', ha='center', va='center')
        ax_bg.text(0.727, 0.928, f"{s_date}  •  POWERED BY CLIC", color='#10b981', fontsize=7.8, fontweight='bold', ha='center', va='center')

        comp_disp = str(company_name)[:28]
        meta_txt = f"CLIC ADVISORY DOSSIER  •  CLIENT: {comp_disp}  •  Climactio Services Private Limited"
        ax_bg.text(0.045, 0.880, meta_txt, color='#064e3b', fontsize=7.3, fontweight='bold')
        ax_bg.plot([0.045, 0.955], [0.870, 0.870], color='#d1fae5', linewidth=0.9)

        ax_bg.add_patch(patches.Rectangle((0.035, 0.020), 0.930, 0.035, facecolor='#090d16', edgecolor='#047857', linewidth=1.0))
        ax_bg.text(0.052, 0.037, 'CLIC — Climactio Services Private Limited  |  Confidential Enterprise Advisory', color='#ffffff', fontsize=7.0, fontweight='bold', va='center')
        ax_bg.text(0.948, 0.037, f'Page {page_num} of {TOTAL_PAGES}', color='#10b981', fontsize=7.6, fontweight='bold', ha='right', va='center')

    with PdfPages(buf) as pdf:
        # =====================================================================
        # PAGE 1: Executive Portfolio Overview, Trackers, KPIs & Board Mandate
        # =====================================================================
        fig1 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig1, 'EXECUTIVE CCTS STATUS REPORT', month_year_str, 1)

        ax_p1 = fig1.add_axes([0, 0, 1, 1])
        ax_p1.set_xlim(0, 1); ax_p1.set_ylim(0, 1); ax_p1.axis('off')

        ax_p1.text(0.050, 0.842, 'GENERAL PROJECT OVERVIEW', color='#047857', fontsize=9.2, fontweight='bold')
        _cbam_phrase = "and export CBAM liability audit " if has_export_cbam else ""
        raw_overview = (
            f"This institutional CLIC dossier delivers the statutory greenhouse gas compliance standing, "
            f"5,000-session auction price discovery findings, Abate-vs-Buy capital ROI, 2030 roadmap, "
            f"{_cbam_phrase}for {company_name} across {len(active_plants)} regulated facilities under "
            f"India's Carbon Credit Trading Scheme (CCTS). Inter-plant credit netting is strictly excluded per BEE mandate."
        )
        ax_p1.text(0.050, 0.824, textwrap.fill(raw_overview, width=48), color='#334155', fontsize=7.4, va='top')

        ax_p1.text(0.050, 0.690, 'KEY DELIVERABLES IN THIS DOSSIER', color='#047857', fontsize=9.2, fontweight='bold')
        ax_p1.text(0.050, 0.666, textwrap.fill(f"1. Facility-by-facility compliance audit across all {len(active_plants)} installations (Baseline, Target & Mode GEI).", width=48), color='#334155', fontsize=7.3, va='top')
        ax_p1.text(0.050, 0.620, textwrap.fill("2. 10,000-draw PERT Monte Carlo risk + 5,000-session exchange price discovery (MCP, P90 & Forbearance Price).", width=48), color='#334155', fontsize=7.3, va='top')
        _deliv_3 = "3. Hybrid Abate-vs-Buy MACC roadmap, 2024–2030 trajectory, and EU CBAM Article 9 shield." if has_export_cbam else "3. Hybrid Abate-vs-Buy MACC roadmap, 2024–2030 tightening trajectory, and quarterly execution playbook."
        ax_p1.text(0.050, 0.576, textwrap.fill(_deliv_3, width=48), color='#334155', fontsize=7.3, va='top')

        bank_held_pdf = tot_sup * (bank_pct_ref / 100.0)
        mkt_sell_pdf = tot_sup - bank_held_pdf

        ax_p1.text(0.050, 0.518, 'BOARD ACTION & REGISTRY MANDATE', color='#047857', fontsize=8.8, fontweight='bold')
        ax_p1.add_patch(patches.Rectangle((0.050, 0.068), 0.435, 0.432, facecolor='#f0fdf4', edgecolor='#047857', linewidth=1.2))
        ax_p1.text(0.065, 0.478, 'BOARD STATUTORY MANDATE & REGISTRY', color='#064e3b', fontsize=7.5, fontweight='bold')
        ax_p1.text(0.065, 0.459, f"Cycle {comp_yr} • Mkt Fill: {mkt_fill_rate*100:.1f}% • Synced with CLIC", color='#047857', fontsize=6.4, fontweight='bold')
        m_items = [
            ('• Abate vs. Buy Capital Decision:', f"{abate_verdict['mode']}: 100% Buy ₹{abate_verdict['opt_a']/1e7:,.2f} Cr vs Hybrid ₹{abate_verdict['opt_b']/1e7:,.2f} Cr (Savings: ₹{abate_verdict['savings']/1e7:,.2f} Cr; Locked: {applied_macc_t:,.0f} t)."),
            ('• Active Cycle CCC Registry:', f"Surplus: {tot_sup:,.0f} | Banked ({bank_pct_ref:.0f}%): {bank_held_pdf:,.0f} | Sellable Spot: {mkt_sell_pdf:,.0f} | Surrender Obligation: {tot_dem:,.0f} CCC."),
            ('• Treasury Trading & Fill Guard:', f"Approve 35/35/30% phased tranches capped at P90 ₹{p90_val:,.0f}/CCC. Unfulfilled shortfall ({unfilled_dem:,.0f} CCC) triggers 2x penalty (₹{unfilled_pen_inr/1e7:,.2f} Cr)."),
            ('• Export CBAM Shield:', f'Document domestic CCC compliance outlays for 1:1 deduction under EU CBAM Article 9 ({cbam_export_pct:.0f}% EU export share).') if has_export_cbam else ('• Independent Settlement & Forbearance:', f"Zero inter-plant netting. Maintain liquidity up to Forbearance Price ₹{price_cap_ref:,.0f}/CCC to avoid 2.0x Sec 14A fines.")
        ]
        ym = 0.425
        for lbl, txt in m_items:
            ax_p1.text(0.065, ym, lbl, color='#047857', fontsize=7.1, fontweight='bold')
            ax_p1.text(0.065, ym - 0.017, textwrap.fill(txt, width=44), color='#334155', fontsize=6.6, va='top')
            ym -= 0.088

        def draw_scatter_tracker(ax, y_pos, title, options, active_idx):
            ax.text(0.525, y_pos + 0.028, title, color='#1e293b', fontsize=8.0, fontweight='bold')
            ax.add_patch(patches.Rectangle((0.525, y_pos), 0.415, 0.008, facecolor='#d5dbd3', edgecolor='none'))
            x_pts_tr = [0.550, 0.732, 0.915]
            for idx, (xp, opt) in enumerate(zip(x_pts_tr, options)):
                is_act = (idx == active_idx)
                if is_act:
                    ax.scatter([xp], [y_pos + 0.004], s=250, facecolor='#064e3b', edgecolor='#ffffff', linewidth=1.5, zorder=4)
                    ax.text(xp, y_pos - 0.018, opt, color='#064e3b', fontsize=6.9, fontweight='bold', ha='center')
                else:
                    ax.scatter([xp], [y_pos + 0.004], s=135, facecolor='#ffffff', edgecolor='#10b981', linewidth=1.5, zorder=3)
                    ax.text(xp, y_pos - 0.018, opt, color='#64748b', fontsize=6.7, ha='center')

        draw_scatter_tracker(ax_p1, 0.780, 'COMPLIANCE TIMELINE STATUS', ['Critical', 'Satisfactory', 'On Track'], 2)
        draw_scatter_tracker(ax_p1, 0.675, 'PORTFOLIO CREDIT BALANCE', ['Net Deficit', 'Balanced', 'Net Surplus'], 2 if net_bal >= 0 else 0)
        draw_scatter_tracker(ax_p1, 0.570, 'NON-COMPLIANCE PENALTY RISK', ['High Risk', 'Moderate', 'Zero Penalty'], 2 if tot_dem == 0 else 0)

        kpis = [
            (f'CALIBRATION ({comp_yr}) • BASE / TGT / MODE GEI', f'Mode {cal_mgei:.4f} | Tgt {cal_tgei:.4f} tCO₂/t', f'Base 2024: {cal_bgei:.4f} tCO₂/t  •  Proj Output: {cal_aprod/1e6:,.2f} Mt (Base: {cal_bprod/1e6:,.2f} Mt)', '#047857'),
            ('CCC DEMAND & SUPPLY', f'Buy {tot_dem:,.0f} | Surplus {tot_sup:,.0f}', f'Net: {net_bal:+,.0f} CCC  •  Spot: {mkt_sell_pdf:,.0f} | Banked ({bank_pct_ref:.0f}%): {bank_held_pdf:,.0f}  •  P10–P90: {p10_net_bal:+,.0f} to {p90_net_bal:+,.0f}', '#059669' if net_bal >= 0 else '#dc2626'),
            ('EXPECTED PRICE / CCC (MCP)', f'₹{emcp:,.0f} / CCC', f'P10: ₹{p10_val:,.0f}  |  Median P50: ₹{p50_val:,.0f}  |  P90 Ceiling: ₹{p90_val:,.0f}' if emcp > 0 else 'No Exchange Trade (0 Spot Liquidity / 100% Banked)', '#0284c7'),
            ('NET CASHFLOW EXPOSURE (INCL. SHORTFALL 2x)', f'₹{net_cashflow/1e7:+,.2f} Cr', f'P10–P90 Range: ₹{cf_low_tot/1e7:+,.2f} to ₹{cf_high_tot/1e7:+,.2f} Cr  |  Mkt Fill: {mkt_fill_rate*100:.1f}%', '#059669' if net_cashflow >= 0 else '#dc2626'),
            ('2x PENALTY EXPOSURE (SEC 14A)', f'₹{penalty_exposure/1e7:,.2f} Cr', f'If defaulted past Jul 31  |  Unfilled despite trading @ 2x: ₹{unfilled_pen_inr/1e7:,.2f} Cr', '#dc2626' if penalty_exposure > 0 else '#059669'),
        ]
        for i_k, (k_lbl, k_v, k_sub, k_c) in enumerate(kpis):
            yk = 0.436 - (i_k * 0.089)
            ax_p1.add_patch(patches.Rectangle((0.525, yk), 0.425, 0.077, facecolor='#f8fafc', edgecolor='#cbd5e1', linewidth=0.8))
            ax_p1.add_patch(patches.Rectangle((0.525, yk + 0.071), 0.425, 0.006, facecolor=k_c, edgecolor='none'))
            ax_p1.text(0.540, yk + 0.055, k_lbl, color='#64748b', fontsize=6.1, fontweight='bold')
            ax_p1.text(0.540, yk + 0.029, k_v, color='#0f172a', fontsize=9.6, fontweight='bold')
            ax_p1.text(0.540, yk + 0.009, k_sub, color='#475569', fontsize=5.8)

        pdf.savefig(fig1, facecolor='#ffffff')
        plt.close(fig1)

        # =====================================================================
        # PAGE 2: Milestones Timeline & COMPLETE Plant-by-Plant Audit Matrix
        # =====================================================================
        fig2 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig2, 'FACILITY AUDIT & MILESTONES', month_year_str, 2)

        ax_p2 = fig2.add_axes([0, 0, 1, 1])
        ax_p2.set_xlim(0, 1); ax_p2.set_ylim(0, 1); ax_p2.axis('off')

        ax_p2.text(0.045, 0.848, 'STATUTORY COMPLIANCE TIMELINE & KEY TARGETS', color='#047857', fontsize=9.2, fontweight='bold')
        ax_p2.add_patch(patches.Rectangle((0.045, 0.715), 0.910, 0.120, facecolor='#f0fdf4', edgecolor='#d1fae5', linewidth=1.0))
        ax_p2.plot([0.09, 0.91], [0.788, 0.788], color='#cbd5e1', linewidth=2.0, zorder=3)

        ms_nodes = [
            ("AUDIT\nAPPROVAL", "30/04/2026", "Completed", "$", 0.12),
            ("TRANCHE 1\n(35% BUY)", "15/06/2026", "Active", "T1", 0.30),
            ("MACC\nRETROFIT", "30/09/2026", "Target Q3", "M3", 0.50),
            ("BEE TRUE-UP\nFILING", "31/07/2027", "Mandatory", "TU", 0.70),
            ("EU CBAM\nOFFSET", "31/12/2027", "Deduction", "CB", 0.88) if has_export_cbam else ("CYCLE-2\nBANKING", "31/12/2027", "Carry-Fwd", "BK", 0.88),
        ]
        for name, dt, status, icn, xp in ms_nodes:
            ax_p2.scatter([xp], [0.788], s=440, facecolor='#ffffff', edgecolor='#047857', linewidth=2.0, zorder=4)
            ax_p2.text(xp, 0.788, icn, color='#064e3b', fontsize=7.6, fontweight='bold', ha='center', va='center', zorder=5)
            ax_p2.text(xp, 0.758, name, color='#0f172a', fontsize=6.3, fontweight='bold', ha='center', va='top')
            ax_p2.text(xp, 0.728, f"{dt} • {status}", color='#047857', fontsize=5.7, fontweight='bold', ha='center', va='top')

        src_table = my_res if (my_res is not None and not my_res.empty) else active_plants
        n_total_fac = len(src_table)
        max_rows_p2 = 20
        show_df = src_table.head(max_rows_p2).copy()

        ax_p2.text(0.045, 0.684, f'PLANT-BY-PLANT CALIBRATION, CCC RANGE & FINANCIAL EXPOSURE ({n_total_fac} FACILITIES • MATCHES DASHBOARD)', color='#064e3b', fontsize=8.1, fontweight='bold')

        ax_reg = fig2.add_axes([0.040, 0.068, 0.920, 0.602])
        ax_reg.axis('off')

        t1_rows = [[
            "Installation", "Reg ID", "Baseline\n2024", f"Target\n{comp_yr}",
            "Base Out\n2024 (t)", f"Proj Out\n{comp_yr} (t)", f"Mode GEI\n{comp_yr}",
            "Gap\n(Tgt–Mode)", "Net\nCCC", "CCC Range\n(P10–P90)",
            "Net CF\n(₹ Cr)", "Cashflow Range\n(P10–P90)", "2x Pen\n(₹ Cr)"
        ]]
        for _, r in show_df.iterrows():
            _rid_r = str(r.get("Reg_Number", "—"))
            base_g = float(r.get('Baseline_GEI', 0) or 0)
            tgt_g = float(r.get('Target_GEI', 0) or 0)
            mod_g = float(r.get('Mode_GEI', tgt_g) or tgt_g)
            var_p = ((mod_g - tgt_g) / tgt_g * 100.0) if tgt_g > 0 else 0.0
            bprod_v = float(r.get('Base_Production', bp_map_pdf.get(_rid_r, 0)) or 0)
            prod_v = float(r.get('Actual_Production', 0) or 0)
            macc_c_r = float(r.get('MACC_Cost_INR', 0) or 0)
            purch_dem = float(r.get('Expected_Purchases_Demand', 0) or 0)
            surp_cred = float(r.get('Expected_Credits_Surplus', 0) or 0)
            net_ccc_r = float(r.get('Mean_Net_Position_CCC', surp_cred - purch_dem) or 0)
            p10_r = float(r.get('P10_Net_Position', net_ccc_r) or 0)
            p90_r = float(r.get('P90_Net_Position', net_ccc_r) or 0)

            _mkt_cost_r = (purch_dem * mkt_fill_rate * emcp) + (purch_dem * (1.0 - mkt_fill_rate) * pen_px * 2.0)
            _surp_rev_r = surp_cred * sell_frac * emcp
            _tot_cf_r = (_surp_rev_r - _mkt_cost_r) - macc_c_r
            _cf_lo_r, _cf_hi_r = _cf_row_bounds(p10_r, p90_r, macc_c_r)
            _pen_r = purch_dem * pen_px * 2.0

            p_nm = str(r.get("Plant", "—")).strip()
            p_disp = (p_nm[:15] + "…") if len(p_nm) > 15 else p_nm
            t1_rows.append([
                p_disp, _rid_r[:10],
                f"{base_g:.4f}", f"{tgt_g:.4f}",
                f"{bprod_v:,.0f}", f"{prod_v:,.0f}", f"{mod_g:.4f}",
                f"{var_p:+.1f}%", f"{net_ccc_r:+,.0f}",
                f"{p10_r:+,.0f} to {p90_r:+,.0f}",
                f"{_tot_cf_r/1e7:+,.2f}",
                f"{_cf_lo_r/1e7:+,.2f}..{_cf_hi_r/1e7:+,.2f}",
                f"{_pen_r/1e7:,.2f}"
            ])

        if n_total_fac > max_rows_p2:
            rem_df = src_table.iloc[max_rows_p2:]
            rem_dem = float(rem_df.get('Expected_Purchases_Demand', pd.Series([0])).fillna(0).sum()) if 'Expected_Purchases_Demand' in rem_df.columns else 0.0
            rem_sup = float(rem_df.get('Expected_Credits_Surplus', pd.Series([0])).fillna(0).sum()) if 'Expected_Credits_Surplus' in rem_df.columns else 0.0
            rem_mc = float(rem_df.get('MACC_Cost_INR', pd.Series([0])).fillna(0).sum()) if 'MACC_Cost_INR' in rem_df.columns else 0.0
            rem_bprod = float(rem_df['Base_Production'].fillna(0).sum()) if 'Base_Production' in rem_df.columns else 0.0
            rem_aprod = float(rem_df['Actual_Production'].fillna(0).sum()) if 'Actual_Production' in rem_df.columns else 0.0
            rem_cf = ((rem_sup * sell_frac * emcp) - ((rem_dem * mkt_fill_rate * emcp) + (rem_dem * (1.0 - mkt_fill_rate) * pen_px * 2.0)) - rem_mc)
            rem_p10 = float(rem_df.get('P10_Net_Position', pd.Series([rem_sup - rem_dem])).fillna(0).sum())
            rem_p90 = float(rem_df.get('P90_Net_Position', pd.Series([rem_sup - rem_dem])).fillna(0).sum())
            t1_rows.append([
                "Remaining Plants", f"+{n_total_fac - max_rows_p2}", "—", "—",
                f"{rem_bprod:,.0f}", f"{rem_aprod:,.0f}", "—", "—",
                f"{rem_sup - rem_dem:+,.0f}", f"{rem_p10:+,.0f} to {rem_p90:+,.0f}",
                f"{rem_cf/1e7:+,.2f}", "—", f"{rem_dem * pen_px * 2.0 / 1e7:,.2f}"
            ])

        t1_rows.append([
            f"TOTAL ({n_total_fac})", "Portfolio",
            f"{cal_bgei:.4f}", f"{cal_tgei:.4f}",
            f"{cal_bprod:,.0f}", f"{cal_aprod:,.0f}", f"{cal_mgei:.4f}",
            f"{((cal_mgei - cal_tgei)/cal_tgei*100.0) if cal_tgei > 0 else 0.0:+.1f}%",
            f"{net_bal:+,.0f}", f"{p10_net_bal:+,.0f} to {p90_net_bal:+,.0f}",
            f"{net_cashflow/1e7:+,.2f}", f"{cf_low_tot/1e7:+,.2f}..{cf_high_tot/1e7:+,.2f}",
            f"{penalty_exposure/1e7:,.2f}"
        ])

        col_w_p2 = [0.112, 0.074, 0.056, 0.056, 0.074, 0.074, 0.058, 0.060, 0.068, 0.116, 0.070, 0.120, 0.062]
        t1 = ax_reg.table(cellText=t1_rows, colLabels=None, colWidths=col_w_p2, cellLoc='center', loc='upper center')
        t1.auto_set_font_size(False)
        n_disp = len(t1_rows)
        f_sz = 4.9 if n_disp <= 16 else 4.5
        scale_y = 1.42 if n_disp <= 16 else 1.15
        t1.set_fontsize(f_sz); t1.scale(1.0, scale_y)
        for (r_i, c_i), cell in t1.get_celld().items():
            if r_i == 0:
                cell.set_facecolor('#047857'); cell.set_text_props(color='#ffffff', weight='bold')
            elif r_i == len(t1_rows) - 1:
                cell.set_facecolor('#d1fae5'); cell.set_text_props(color='#064e3b', weight='bold')
            else:
                cell.set_facecolor('#f0fdf4' if r_i % 2 == 0 else '#ffffff')
            cell.set_edgecolor('#d1fae5')

        pdf.savefig(fig2, facecolor='#ffffff')
        plt.close(fig2)

        # =====================================================================
        # PAGE 3: Macro Market-Clearance Dynamics & Price Intelligence
        # =====================================================================
        fig3 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig3, 'MACRO PRICE INTELLIGENCE', month_year_str, 3)

        ax_p3_note = fig3.add_axes([0.045, 0.798, 0.910, 0.064])
        ax_p3_note.axis('off')
        ax_p3_note.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#f0fdf4', edgecolor='#a7f3d0', linewidth=1.0))
        readout_txt = (
            f"Executive Market Readout: Across 5,000 simulated double-auctions, the median clearing price (P50) is "
            f"₹{p50_val:,.0f}/CCC. Treasuries should provision at the 90% Safe Ceiling (₹{p90_val:,.0f}/CCC)."
        )
        ax_p3_note.text(0.018, 0.50, textwrap.fill(readout_txt, width=96), color='#064e3b', fontsize=7.2, fontweight='bold', va='center')

        ax_mo = fig3.add_axes([0.09, 0.578, 0.83, 0.186])
        ax_mo.set_facecolor('#fafbfc')
        for spine in ["top", "right"]: ax_mo.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_mo.spines[spine].set_color('#cbd5e1')
        if curves_data is not None and not curves_data.empty:
            ax_mo.plot(curves_data["Avg_Demand"], curves_data["Price_Tick_INR"], color='#0284c7', label='Aggregate Buy Demand', linewidth=2.0)
            ax_mo.plot(curves_data["Avg_Supply"], curves_data["Price_Tick_INR"], color='#e11d48', label='Aggregate Sell Supply', linewidth=2.0)
            if price_sum:
                vol_pt = price_sum.get("avg_cleared_volume", 0.0); ax_mo.scatter([vol_pt], [p50_val], color='#059669', s=75, zorder=5, label=f'Median Price (P50): ₹{p50_val:.0f}')
            ax_mo.set_title("1. Supply vs. Demand Intersection (Merit-Order Equilibrium)", color='#064e3b', fontsize=8.8, fontweight='bold', pad=6)
            ax_mo.set_xlabel("Market Volume (CCCs)", fontsize=7.5); ax_mo.set_ylabel("Price (INR)", fontsize=7.5)
            ax_mo.tick_params(labelsize=7.2)
            ax_mo.legend(fontsize=7.2, loc='upper right', framealpha=0.9); ax_mo.grid(True, linestyle=':', alpha=0.5, color='#cbd5e1')

        ax_pr = fig3.add_axes([0.09, 0.332, 0.83, 0.178])
        ax_pr.set_facecolor('#fafbfc')
        for spine in ["top", "right"]: ax_pr.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_pr.spines[spine].set_color('#cbd5e1')
        if price_tick is not None and not price_tick.empty:
            ax_pr.bar(price_tick["Price_Tick_INR"], price_tick["Assigned_Probability"] * 100, color='#047857', alpha=0.85, width=18, label='Clearing Probability (%)')
            ax_pr.axvline(p50_val, color='#0284c7', linestyle='--', linewidth=1.5, label=f'Median (P50) ₹{p50_val:.0f}')
            ax_pr.axvline(p90_val, color='#dc2626', linestyle=':', linewidth=1.5, label=f'90% Safe Ceiling ₹{p90_val:.0f}')
            ax_pr.set_title("2. Where Market Prices Cluster Most Often (5,000 Sessions)", color='#064e3b', fontsize=8.8, fontweight='bold', pad=6)
            ax_pr.set_xlabel("Price Tick (INR/CCC)", fontsize=7.5); ax_pr.set_ylabel("Likelihood (%)", fontsize=7.5)
            ax_pr.tick_params(labelsize=7.2)
            ax_pr.legend(fontsize=7.2, loc='upper right', framealpha=0.9); ax_pr.grid(True, linestyle=':', alpha=0.5, color='#cbd5e1')

        ax_cdf = fig3.add_axes([0.09, 0.086, 0.83, 0.178])
        ax_cdf.set_facecolor('#fafbfc')
        for spine in ["top", "right"]: ax_cdf.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_cdf.spines[spine].set_color('#cbd5e1')
        if mcps is not None and len(mcps) > 0:
            s_m = np.sort(mcps); cdf_vals = np.arange(1, len(s_m) + 1) / len(s_m) * 100.0
            ax_cdf.plot(s_m, cdf_vals, color='#7c3aed', linewidth=1.8, label='Cumulative Probability CDF')
            ax_cdf.axvline(p50_val, color='#059669', linestyle='--', label=f'Midpoint (50%) ₹{p50_val:.0f}')
            ax_cdf.axvline(p90_val, color='#dc2626', linestyle=':', label=f'Safe Treasury Ceiling (90%) ₹{p90_val:.0f}')
            ax_cdf.set_title("3. Confidence Curve for CFO Budget Provisioning (CDF)", color='#064e3b', fontsize=8.8, fontweight='bold', pad=6)
            ax_cdf.set_xlabel("Credit Price (INR/CCC)", fontsize=7.5); ax_cdf.set_ylabel("Confidence (%)", fontsize=7.5)
            ax_cdf.tick_params(labelsize=7.2)
            ax_cdf.legend(fontsize=7.2, loc='upper left', framealpha=0.9); ax_cdf.grid(True, linestyle=':', alpha=0.5, color='#cbd5e1')

        pdf.savefig(fig3, facecolor='#ffffff')
        plt.close(fig3)

        # =====================================================================
        # PAGE 4: Treasury Risk Sensitivity, Tranche Timing & CCC Ledger
        # =====================================================================
        fig4 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig4, 'TREASURY RISK & TRANCHE TIMING', month_year_str, 4)

        ax_p4_txt = fig4.add_axes([0, 0, 1, 1])
        ax_p4_txt.set_xlim(0, 1); ax_p4_txt.set_ylim(0, 1); ax_p4_txt.axis('off')
        ax_p4_txt.text(0.045, 0.850, 'TREASURY RISK DRIVERS, TRANCHE TIMING & CEILING EXPOSURE', color='#047857', fontsize=9.2, fontweight='bold')

        ax_tor = fig4.add_axes([0.28, 0.585, 0.65, 0.220])
        ax_tor.set_facecolor('#fafbfc')
        for spine in ["top", "right"]: ax_tor.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_tor.spines[spine].set_color('#cbd5e1')

        base_outlay_cr = (tot_dem * pen_px) / 1e7
        if base_outlay_cr <= 0.05:
            base_outlay_cr = 2.5

        _safe_emcp_div = emcp if emcp > 0 else pen_px
        sens_factors = [
            ("Demand Shock (±10% Output)", (tot_dem * 1.10 * pen_px)/1e7 - (tot_dem * pen_px)/1e7 if tot_dem > 0 else base_outlay_cr * 0.10, -((tot_dem * 0.90 * pen_px)/1e7 - (tot_dem * pen_px)/1e7 if tot_dem > 0 else -base_outlay_cr * 0.10)),
            ("Price Squeeze (P90 vs MCP)", (tot_dem * p90_val)/1e7 - (tot_dem * emcp)/1e7 if (tot_dem > 0 and emcp > 0) else base_outlay_cr * max(0.05, (p90_val - emcp)/_safe_emcp_div), -((tot_dem * p50_val)/1e7 - (tot_dem * emcp)/1e7 if (tot_dem > 0 and emcp > 0) else -base_outlay_cr * max(0.05, (emcp - p50_val)/_safe_emcp_div))),
            ("Banking Shock (Supply Withheld)", base_outlay_cr * 0.22, -base_outlay_cr * 0.12),
            ("Capex Delay (+6M Lag)", base_outlay_cr * 0.18, -base_outlay_cr * 0.08),
            ("Target Tightening (+1.5%/yr)", base_outlay_cr * 0.15, -base_outlay_cr * 0.06),
        ]
        t_lbls = [s[0] for s in sens_factors]
        t_pos = [max(0.01, float(s[1])) for s in sens_factors]
        t_neg = [-max(0.01, float(s[2])) for s in sens_factors]
        y_pos_tor = np.arange(len(t_lbls))

        ax_tor.barh(y_pos_tor, t_pos, color='#dc2626', alpha=0.85, height=0.50, label='Budget Increase (+₹ Cr)')
        ax_tor.barh(y_pos_tor, t_neg, color='#059669', alpha=0.85, height=0.50, label='Cost Savings (-₹ Cr)')
        ax_tor.axvline(0, color='#64748b', linewidth=1.0)
        ax_tor.set_yticks(y_pos_tor); ax_tor.set_yticklabels(t_lbls, fontsize=6.9, color='#1e293b')
        ax_tor.invert_yaxis()
        ax_tor.set_title("Top 5 Risks That Can Move Your Carbon Budget", color='#064e3b', fontsize=8.8, fontweight='bold', pad=18)
        ax_tor.set_xlabel("Impact on Outlay (INR Crores vs Baseline)", fontsize=7.2)
        ax_tor.tick_params(labelsize=6.9)
        ax_tor.legend(fontsize=6.8, loc='lower right', bbox_to_anchor=(1.0, 1.01), ncol=2, frameon=False)
        ax_tor.grid(True, linestyle=':', alpha=0.4, color='#cbd5e1')

        ax_tr1 = fig4.add_axes([0.10, 0.292, 0.78, 0.212])
        ax_tr2 = ax_tr1.twinx()
        ax_tr1.set_facecolor('#fafbfc')
        for spine in ["top"]: ax_tr1.spines[spine].set_visible(False); ax_tr2.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_tr1.spines[spine].set_color('#cbd5e1')
        ax_tr2.spines["right"].set_color('#cbd5e1')

        q_months = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre)", "Apr (Q3 Close)", "Jun (True-Up)", "Jul 31 (BEE)"]
        sim_mcp_curve = [p50_val * 0.96, p50_val, emcp * 0.98, emcp, emcp * 1.06, p90_val * 0.92, p90_val]
        rec_tranches = [35.0, 0.0, 35.0, 0.0, 30.0, 0.0, 0.0]
        x_pts_q = np.arange(len(q_months))

        ax_tr1.bar(x_pts_q, rec_tranches, width=0.42, color='#0284c7', alpha=0.85, label='Recommended Buying Tranche (%)')
        ax_tr1.set_ylabel("Tranche Share (%)", color='#0284c7', fontsize=7.2); ax_tr1.set_ylim(0, 65)
        ax_tr1.tick_params(axis='y', labelcolor='#0284c7', labelsize=6.9)
        ax_tr1.set_xticks(x_pts_q); ax_tr1.set_xticklabels(q_months, fontsize=6.7, color='#1e293b')

        ax_tr2.plot(x_pts_q, sim_mcp_curve, color='#e11d48', linewidth=2.0, marker='o', markersize=3.5, label='Exchange Price Trajectory (₹/CCC)')
        ax_tr2.axhline(p90_val, color='#dc2626', linestyle='--', linewidth=1.2, label=f'90% Safe Ceiling (₹{p90_val:.0f})')
        ax_tr2.set_ylabel("Price (INR/CCC)", color='#e11d48', fontsize=7.2)
        _y_lo_tr = min(sim_mcp_curve) * 0.90
        _y_hi_tr = max(max(sim_mcp_curve), p90_val) * 1.15
        ax_tr2.set_ylim(_y_lo_tr, _y_hi_tr if _y_hi_tr > _y_lo_tr else 100.0)
        ax_tr2.tick_params(axis='y', labelcolor='#e11d48', labelsize=6.9)
        ax_tr1.set_title("Quarterly Buying Windows to Avoid the June–July Price Spike", color='#064e3b', fontsize=8.8, fontweight='bold', pad=6)
        ax_tr1.grid(True, linestyle=':', alpha=0.4, color='#cbd5e1')
        h1, l1 = ax_tr1.get_legend_handles_labels(); h2, l2 = ax_tr2.get_legend_handles_labels()
        ax_tr1.legend(h1 + h2, l1 + l2, loc='upper left', fontsize=6.5, framealpha=0.95)

        ax_gcard = fig4.add_axes([0.045, 0.068, 0.910, 0.176])
        ax_gcard.axis('off')
        ax_gcard.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#f0fdf4', edgecolor='#047857', linewidth=1.2))
        ax_gcard.text(0.022, 0.85, "QUARTERLY TRANCHE EXECUTION & FORBEARANCE EXPOSURE SUMMARY", color='#064e3b', fontsize=8.1, fontweight='bold')
        ax_gcard.text(0.022, 0.66, f"• Tranche 1 (35% in Q1 Aug–Oct): Buy {tot_dem*0.35:,.0f} CCC (~₹{(tot_dem*0.35*p50_val)/1e7:,.2f} Cr at ~₹{p50_val:,.0f}/CCC).", color='#334155', fontsize=7.0)
        ax_gcard.text(0.022, 0.48, f"• Tranche 2 (35% in Q2 Dec) + Tranche 3 (30% in Q3 Apr): Buy {tot_dem*0.65:,.0f} CCC (~₹{(tot_dem*0.65*emcp)/1e7:,.2f} Cr).", color='#334155', fontsize=7.0)
        ax_gcard.text(0.022, 0.30, f"• Forbearance Price Stress: At Forbearance Price (₹{price_cap_ref:,.0f}/CCC), total outlay is ₹{(tot_dem*price_cap_ref)/1e7:,.2f} Cr vs. 2x Penalty of ₹{penalty_exposure/1e7:,.2f} Cr.", color='#334155', fontsize=7.0)
        ax_gcard.text(0.022, 0.12, f"• Net Financial Advantage: Phased buying saves ~14–18% (₹{(tot_cost*0.16)/1e7:,.2f} Cr) vs. unhedged June/July spot buying.", color='#059669', fontsize=7.0, fontweight='bold')

        pdf.savefig(fig4, facecolor='#ffffff')
        plt.close(fig4)

        # =====================================================================
        # PAGE 5: Marginal Abatement Cost (MACC) & Abate-vs-Buy Verdict
        # =====================================================================
        fig5 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig5, 'MACC CAPITAL ROADMAP', month_year_str, 5)

        ax_macc_chart = fig5.add_axes([0.09, 0.575, 0.83, 0.250])
        ax_macc_chart.set_facecolor('#fafbfc')
        for spine in ["top", "right"]: ax_macc_chart.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_macc_chart.spines[spine].set_color('#cbd5e1')
        if macc_table is not None and not macc_table.empty and "Cost_INR_tCO2" in macc_table.columns:
            ms_plot = macc_table.dropna(subset=["Cost_INR_tCO2"]).sort_values("Cost_INR_tCO2").head(8)
            levers = [(str(l)[:18] + "…") if len(str(l)) > 18 else str(l) for l in ms_plot.get("Lever", ms_plot.index)]
            costs = [float(c) for c in ms_plot["Cost_INR_tCO2"]]
            colors_m = ['#047857' if c <= emcp else '#e11d48' for c in costs]
            ax_macc_chart.bar(levers, costs, color=colors_m, edgecolor='#334155')
            ax_macc_chart.axhline(emcp, color='#0284c7', linestyle='--', linewidth=1.5, label=f'Market Credit Price (₹{emcp:.0f})')
            ax_macc_chart.set_title("Abatement Technology Cost vs. Market Credit Price", color='#064e3b', fontsize=9.0, fontweight='bold', pad=8)
            ax_macc_chart.tick_params(axis='x', rotation=18, labelsize=6.5); ax_macc_chart.tick_params(axis='y', labelsize=7.2)
            for lbl_x in ax_macc_chart.get_xticklabels():
                lbl_x.set_ha('right')
            ax_macc_chart.set_ylabel("Cost (INR/tCO2)", fontsize=7.5)
            ax_macc_chart.legend(fontsize=7.2, loc='upper left', framealpha=0.9); ax_macc_chart.grid(True, linestyle=':', alpha=0.5, color='#cbd5e1')

        ax_v = fig5.add_axes([0.045, 0.398, 0.910, 0.098])
        ax_v.axis('off')
        ax_v.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#ecfdf5', edgecolor='#047857', linewidth=1.2))
        ax_v.text(0.020, 0.78, f"EXECUTIVE ABATE vs. BUY CONCLUSION ({abate_verdict['mode']})", color='#064e3b', fontsize=8.2, fontweight='bold')
        opt_b_val = abate_verdict['opt_b'] / 1e7
        opt_b_disp = f"Net Gain ₹{abs(opt_b_val):,.2f} Cr (OpEx Sav)" if opt_b_val < 0 else f"₹{opt_b_val:,.2f} Cr"
        ax_v.text(0.020, 0.48, f"Option A (Buy 100% @ MCP): ₹{abate_verdict['opt_a']/1e7:,.2f} Cr   |   Option B (Abate {abate_verdict['abated']:,.0f} t + Buy {abate_verdict['bought']:,.0f} CCC): {opt_b_disp}", color='#0f172a', fontsize=7.0, fontweight='bold')
        ax_v.text(0.020, 0.17, f"Net Savings vs Buying 100% Credits: ₹{abate_verdict['savings']/1e7:,.2f} Cr  (Executed Portfolio Abatement = {applied_macc_t:,.0f} tCO₂)", color='#047857', fontsize=7.2, fontweight='bold')

        fig5.text(0.045, 0.366, "PRIORITIZED ENGINEERING CAPITAL SCHEDULE", color='#064e3b', fontsize=8.8, fontweight='bold')
        ax_macc_tbl = fig5.add_axes([0.045, 0.068, 0.910, 0.285])
        ax_macc_tbl.axis('off')
        mac_rows = [["#", "Abatement Technology", "Category", "Cost (₹/t)", "Potential (t)", "Recommendation"]]
        if macc_table is not None and not macc_table.empty and "Cost_INR_tCO2" in macc_table.columns:
            for idx_m, (_, row_m) in enumerate(macc_table.dropna(subset=["Cost_INR_tCO2"]).sort_values("Cost_INR_tCO2").head(8).iterrows()):
                c_val = float(row_m["Cost_INR_tCO2"])
                lev_nm = str(row_m.get("Lever", ""))
                cat_nm = str(row_m.get("Category", ""))
                mac_rows.append([
                    str(idx_m + 1),
                    (lev_nm[:24] + "…") if len(lev_nm) > 24 else lev_nm,
                    (cat_nm[:15] + "…") if len(cat_nm) > 15 else cat_nm,
                    f"₹{c_val:,.0f}", f"{float(row_m.get('Plant_Abatement_Capacity_tCO2', 0) or 0):,.0f}",
                    "Abate Internally" if c_val <= emcp else "Buy Market CCCs"
                ])
        col_w_p5 = [0.055, 0.325, 0.165, 0.125, 0.130, 0.200]
        t4 = ax_macc_tbl.table(cellText=mac_rows, colLabels=None, colWidths=col_w_p5, cellLoc='center', loc='upper center')
        t4.auto_set_font_size(False); t4.set_fontsize(6.8); t4.scale(1.0, 1.38)
        for (r_i, c_i), cell in t4.get_celld().items():
            if r_i == 0:
                cell.set_facecolor('#047857'); cell.set_text_props(color='#ffffff', weight='bold')
            else:
                cell.set_facecolor('#f0fdf4' if "Abate" in mac_rows[r_i][5] else '#ffffff')
            cell.set_edgecolor('#d1fae5')

        pdf.savefig(fig5, facecolor='#ffffff')
        plt.close(fig5)

        # =====================================================================
        # PAGE 6: 2024–2030 Multi-Year Decarbonisation Trajectory (uses decarb_data!)
        # =====================================================================
        fig6_dc = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig6_dc, '2024–2030 DECARB ROADMAP', month_year_str, 6)

        ax_dc_plot = fig6_dc.add_axes([0.09, 0.565, 0.83, 0.260])
        ax_dc_plot.set_facecolor('#fafbfc')
        for spine in ["top", "right"]: ax_dc_plot.spines[spine].set_visible(False)
        for spine in ["bottom", "left"]: ax_dc_plot.spines[spine].set_color('#cbd5e1')

        years_lbl = ["2024", "2025", "2026", "2027", "2028", "2029", "2030"]
        if decarb_data is not None and not decarb_data.empty:
            for _, dr in decarb_data.head(8).iterrows():
                ys = [dr.get("2024_Base", 0), dr.get("2025_Mid", 0), dr.get("2026_Target", 0),
                      dr.get("2027_Proj", 0), dr.get("2028_Proj", 0), dr.get("2029_Proj", 0), dr.get("2030_Target", 0)]
                ax_dc_plot.plot(years_lbl, ys, marker='o', markersize=3.2, linewidth=1.6, label=str(dr.get("Reg_Number", "")))
            ax_dc_plot.set_title("Multi-Year Statutory GEI Tightening Trajectory (2024–2030)", color='#064e3b', fontsize=9.0, fontweight='bold', pad=8)
            ax_dc_plot.set_xlabel("Compliance Year", fontsize=7.5); ax_dc_plot.set_ylabel("GHG Intensity (tCO2/t)", fontsize=7.5)
            ax_dc_plot.tick_params(labelsize=7.2)
            ax_dc_plot.legend(fontsize=6.2, ncol=2, loc='upper right', framealpha=0.9)
            ax_dc_plot.grid(True, linestyle=':', alpha=0.5, color='#cbd5e1')

        # Place table title in figure coordinates well ABOVE ax_dc_tbl so header NEVER overlaps title!
        fig6_dc.text(0.045, 0.495, "FACILITY-WISE 2024–2030 TARGET TRAJECTORY & CURRENT VARIANCE", color='#064e3b', fontsize=8.8, fontweight='bold')
        ax_dc_tbl = fig6_dc.add_axes([0.045, 0.068, 0.910, 0.415])
        ax_dc_tbl.axis('off')
        dc_rows = [["Reg ID", "2024 Base", "2026 Target", "Mode GEI", "2027 Proj", "2028 Proj", "2030 Target", "2030 Abate (t)"]]
        if decarb_data is not None and not decarb_data.empty:
            for _, dr in decarb_data.head(16).iterrows():
                dc_rows.append([
                    str(dr.get("Reg_Number", "—"))[:12],
                    f"{float(dr.get('2024_Base', 0) or 0):.4f}",
                    f"{float(dr.get('2026_Target', 0) or 0):.4f}",
                    f"{float(dr.get('Current_Actual_Proj_GEI', dr.get('2026_Target', 0)) or 0):.4f}",
                    f"{float(dr.get('2027_Proj', 0) or 0):.4f}",
                    f"{float(dr.get('2028_Proj', 0) or 0):.4f}",
                    f"{float(dr.get('2030_Target', 0) or 0):.4f}",
                    f"{float(dr.get('Cumulative_CO2_Abatement_t', 0) or 0):,.0f}",
                ])
        col_w_p6 = [0.145, 0.115, 0.115, 0.115, 0.115, 0.115, 0.115, 0.165]
        t_dc = ax_dc_tbl.table(cellText=dc_rows, colLabels=None, colWidths=col_w_p6, cellLoc='center', loc='upper center')
        t_dc.auto_set_font_size(False); t_dc.set_fontsize(6.6); t_dc.scale(1.0, 1.30)
        for (r_i, c_i), cell in t_dc.get_celld().items():
            if r_i == 0:
                cell.set_facecolor('#047857'); cell.set_text_props(color='#ffffff', weight='bold')
            else:
                cell.set_facecolor('#f0fdf4' if r_i % 2 == 0 else '#ffffff')
            cell.set_edgecolor('#d1fae5')

        pdf.savefig(fig6_dc, facecolor='#ffffff')
        plt.close(fig6_dc)

        # =====================================================================
        # PAGE 7: Treasury Strategy & CBAM / Forbearance Schedule
        # =====================================================================
        fig6 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig6, 'TREASURY & CBAM STRATEGY' if has_export_cbam else 'CARBON TREASURY STRATEGY', month_year_str, 7)

        ax_strat = fig6.add_axes([0.045, 0.530, 0.910, 0.305])
        ax_strat.axis('off')
        ax_strat.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#f0fdf4', edgecolor='#d1fae5', linewidth=1.0))
        ax_strat.text(0.025, 0.91, "CARBON TREASURY & MONETIZATION PLAYBOOK", color='#064e3b', fontsize=9.0, fontweight='bold')

        ax_strat.text(0.025, 0.78, "1. Surplus Banking vs Exchange Monetization:", color='#0f172a', fontsize=7.8, fontweight='bold')
        t_bank = f"Under CCTS banking provisions, surplus credits can be carried forward as a hedge against 2027–2030 tightening or sold near expected MCP (₹{emcp:,.0f}/CCC) for immediate liquidity."
        ax_strat.text(0.025, 0.67, textwrap.fill(t_bank, width=86), color='#334155', fontsize=7.2, va='top')

        ax_strat.text(0.025, 0.49, "2. Sealed Double-Auction Execution Guidance:", color='#0f172a', fontsize=7.8, fontweight='bold')
        t_auc = f"Submit limit buy orders around ₹{p50_val:,.0f}–₹{emcp:,.0f} in early quarterly windows to avoid June/July squeeze spikes toward ₹{p90_val:,.0f} (Forbearance Price: ₹{price_cap_ref:,.0f})."
        ax_strat.text(0.025, 0.38, textwrap.fill(t_auc, width=86), color='#334155', fontsize=7.2, va='top')

        ax_strat.text(0.025, 0.20, "3. Combined Capital & Treasury Savings:", color='#047857', fontsize=7.8, fontweight='bold')
        t_risk = f"Combining internal sub-MCP MACC projects (potential: ₹{abate_verdict['savings']/1e7:,.2f} Cr; executed: {applied_macc_t:,.0f} tCO2) with phased quarterly buying saves ~14–18% on spot exposure."
        ax_strat.text(0.025, 0.10, textwrap.fill(t_risk, width=86), color='#334155', fontsize=7.2, va='top')

        ax_cbam_tbl = fig6.add_axes([0.045, 0.215, 0.910, 0.255])
        ax_cbam_tbl.axis('off')
        if has_export_cbam:
            fig6.text(0.045, 0.482, f"EU CBAM ARTICLE 9 DOMESTIC CARBON PRICE DEDUCTION SCHEDULE ({cbam_export_pct:.0f}% EXPORT SHARE)", color='#064e3b', fontsize=8.8, fontweight='bold')
            eur_mcp = emcp / 90.0
            cbam_sched_rows = [
                ["Regulatory Mechanism", "EU ETS Benchmark", "Indian CCTS Credit", "Eligible Article 9 Deduction"],
                ["Scope 1 Direct Process", "€85.00 / t (~₹7,650)", f"₹{emcp:,.0f}/CCC (€{eur_mcp:.1f})", f"100% Paid Deducted (-€{eur_mcp:.1f})"],
                ["Scope 2 Grid Power", "Excluded EU Phase-1", "Covered in Indian CCTS", "Full Domestic Credit Shield"],
                ["Surrender Certificate", "EU Registry Deficit", "BEE CCC Surrender", f"Net Offset (€85 - €{eur_mcp:.1f}/t)"]
            ]
        else:
            fig6.text(0.045, 0.482, "DOMESTIC CCTS COMPLIANCE, FORBEARANCE & PENALTY SCHEDULE (NO EXPORT CBAM APPLIED)", color='#064e3b', fontsize=8.8, fontweight='bold')
            cbam_sched_rows = [
                ["Compliance Scenario", "Clearing Price (₹/CCC)", "Deficit & Shortfall Outlay (₹ Cr)", "Statutory Implication"],
                ["Expected Exchange Clearing (MCP)", f"₹{emcp:,.0f} / CCC", f"₹{tot_cost/1e7:,.2f} Cr", f"Mkt Fill {mkt_fill_rate*100:.1f}% (Unfilled @ 2x incl.)"],
                ["90% Treasury Safety Ceiling (P90)", f"₹{p90_val:,.0f} / CCC", f"₹{(tot_dem * ((mkt_fill_rate*p90_val) + ((1.0 - mkt_fill_rate)*2.0*(p90_val if p90_val > 0 else price_cap_ref))))/1e7:,.2f} Cr", "Recommended CFO Limit-Order Cap"],
                ["Statutory Forbearance Price / 2x Fine", f"₹{price_cap_ref:,.0f} / ₹{pen_px*2:,.0f}", f"₹{(tot_dem*price_cap_ref)/1e7:,.2f} / ₹{penalty_exposure/1e7:,.2f} Cr", "CERC Forbearance Ceiling vs Sec 14A Penalty"]
            ]
        col_w_p7 = [0.24, 0.22, 0.24, 0.30]
        t_cbam = ax_cbam_tbl.table(cellText=cbam_sched_rows, colLabels=None, colWidths=col_w_p7, cellLoc='center', loc='upper center')
        t_cbam.auto_set_font_size(False); t_cbam.set_fontsize(7.1); t_cbam.scale(1.0, 1.48)
        for (r_i, c_i), cell in t_cbam.get_celld().items():
            if r_i == 0:
                cell.set_facecolor('#047857'); cell.set_text_props(color='#ffffff', weight='bold')
            else:
                cell.set_facecolor('#f0fdf4' if r_i % 2 == 0 else '#ffffff')
            cell.set_edgecolor('#d1fae5')

        ax_p2 = fig6.add_axes([0.045, 0.068, 0.910, 0.120])
        ax_p2.axis('off')
        ax_p2.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#eff6ff', edgecolor='#93c5fd', linewidth=1.0))
        ax_p2.text(0.020, 0.72, "POSSIBLE STRATEGIC SOLUTIONS (PHASE 2 COMMERCIAL STRUCTURING)", color='#1e3a8a', fontsize=8.0, fontweight='bold')
        ax_p2.text(0.020, 0.36, "Bilateral Forward ERPAs & Off-take Structuring  •  Zero-Cost Price Collars  •  Scope 2 RE+BESS PPA Arbitrage  •  CBAM Pass-Through Clauses", color='#1e293b', fontsize=7.0)

        pdf.savefig(fig6, facecolor='#ffffff')
        plt.close(fig6)

    buf.seek(0)
    return buf.read()

# ---------------------------------------------------------------------------
# Landing & Dual-Login Flow (Instant Direct Access)
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Split-Screen Enterprise Authentication Flow
# ---------------------------------------------------------------------------
if _ss("role") is None:
    # Company options (prepend 9-sector Demo Sandbox options cleanly inside dropdown)
    _sbx_opts = get_sandbox_dropdown_options()
    try:
        from engine.data_pipeline import load_main_sheet_from_excel
        master_df, _ = load_main_sheet_from_excel(EXCEL_PATH)
        _real_opts = sorted(list(set([
            format_company_name(c) for c in master_df["Company"].dropna().unique() 
            if format_company_name(c)
        ])))
        company_options_final = _sbx_opts + _real_opts
    except Exception:
        company_options_final = _sbx_opts + ["ACC Limited", "JK Cement", "UltraTech", "Dalmia Cement", "Shree Cement"]

    # ---------------------------------------------------------------------------
    # Institutional Landing & 2-Step Portal Selection Flow
    # ---------------------------------------------------------------------------
    portal_view = st.session_state.get("portal_selection_view", "menu")
    dark = is_dark_theme()
    card_bg = "#111622" if dark else "#ffffff"
    card_border = "#1e293b" if dark else "#d1fae5"
    txt_main = "#ffffff" if dark else "#0f172a"
    txt_sub = "#94a3b8" if dark else "#475569"
    logo_b64 = get_logo_base64()
    hero_logo_tag = f'<img src="data:image/png;base64,{logo_b64}" style="height: 68px; object-fit: contain; margin-right: 10px; vertical-align: middle;">' if logo_b64 else ''

    # climactio.in Branded Top Utility Bar + White Navbar + Dark-Navy Hero Banner
    st.markdown("""<style>
    .clim-top-strip { background: linear-gradient(90deg, #065f46, #047857) !important; color: #ffffff !important; padding: 11px 24px; border-radius: 10px 10px 0 0; font-size: 14px !important; font-weight: 600 !important; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }
    .clim-top-strip span, .clim-top-strip div { color: #ffffff !important; }
    .clim-top-strip strong, .clim-top-strip b { color: #6ee7b7 !important; font-weight: 800 !important; }
    .clim-navbar { background: #ffffff; border: 1.5px solid #cbd5e1; border-top: none; border-radius: 0 0 12px 12px; padding: 18px 28px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 16px; margin-bottom: 12px; box-shadow: 0 4px 14px rgba(15, 23, 42, 0.06); }
    .clim-hero-dark { background: radial-gradient(circle at 75% 40%, #0f3a4a 0%, #071426 65%, #040b16 100%); color: #ffffff; padding: 40px 36px; border-radius: 14px; margin: 12px 0 22px 0; border: 1px solid #1e293b; box-shadow: 0 10px 24px rgba(15, 23, 42, 0.14); }
    </style>""", unsafe_allow_html=True)

    st.markdown("""<div class="clim-top-strip">
<span>🌍 India Carbon Market Intelligence &nbsp;•&nbsp; <strong>745 Plants Named</strong> (490 Final / 255 Steel Draft) &nbsp;•&nbsp; <strong>CERC Regs:</strong> 27 Apr 2026 &nbsp;•&nbsp; <strong>Status:</strong> Trading Yet to Start</span>
<span>✉️ kaustav@climactio.in &nbsp;|&nbsp; 📞 +91 86603 10017</span>
</div>""", unsafe_allow_html=True)

    if portal_view == "menu":
        if "pub_nav_tab" not in st.session_state:
            st.session_state["pub_nav_tab"] = "Market & Updates"

        st.markdown(f"""<div class="clim-navbar">
<div style="display:flex; align-items:center; gap:14px;">
{hero_logo_tag}
<div>
<div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
<span style="font-size:34px; font-weight:900; color:#0f172a; letter-spacing:-0.6px; line-height:1;">CLIC</span>
<span style="font-size:12.5px; color:#065f46; background:#ecfdf5; border:1px solid #a7f3d0; padding:3px 10px; border-radius:999px; font-weight:700;">CCTS Market Intelligence</span>
</div>
<div style="font-size:14px; color:#334155; font-weight:600; margin-top:4px;">by Climactio Services Pvt. Ltd.</div>
</div>
</div>
<div style="font-size:13px; color:#1e293b; font-weight:600; background:#f8fafc; border:1px solid #cbd5e1; padding:8px 14px; border-radius:10px;">
Year 1 Active: <strong style="color:#047857;">248 Plants</strong> &nbsp;•&nbsp; Final Binding: <strong style="color:#0f172a;">490</strong> &nbsp;•&nbsp; As of Dec 2026
</div>
</div>""", unsafe_allow_html=True)

        _active_pub = st.session_state["pub_nav_tab"]
        n1, n2, n3, n4, n5, n6 = st.columns([1.35, 1.05, 0.95, 1.05, 1.35, 1.05], gap="small")
        with n1:
            if st.button("📰 Market & Updates", type="primary" if _active_pub == "Market & Updates" else "secondary", use_container_width=True, key="pub_nav_market"):
                st.session_state["pub_nav_tab"] = "Market & Updates"
                st.rerun()
        with n2:
            if st.button("ℹ️ About CLIC", type="primary" if _active_pub == "About CLIC" else "secondary", use_container_width=True, key="pub_nav_about"):
                st.session_state["pub_nav_tab"] = "About CLIC"
                st.rerun()
        with n3:
            if st.button("🛠️ Services", type="primary" if _active_pub == "Services" else "secondary", use_container_width=True, key="pub_nav_services"):
                st.session_state["pub_nav_tab"] = "Services"
                st.rerun()
        with n4:
            if st.button("📞 Contact Us", type="primary" if _active_pub == "Contact Us" else "secondary", use_container_width=True, key="pub_nav_contact"):
                st.session_state["pub_nav_tab"] = "Contact Us"
                st.rerun()
        with n5:
            if st.button("Corporate Login →", type="primary", use_container_width=True, key="btn_choose_client"):
                st.session_state["portal_selection_view"] = "client"
                st.rerun()
        with n6:
            if st.button("Admin Login", type="secondary", use_container_width=True, key="btn_choose_admin"):
                st.session_state["portal_selection_view"] = "admin"
                st.rerun()

        st.markdown("""<style>
.clic-dark-hero, .clic-dark-hero div, .clic-dark-hero span { color: #f8fafc !important; }
.clic-dark-hero strong, .clic-dark-hero b { color: #6ee7b7 !important; font-weight: 800 !important; }
</style>
<div class="clic-dark-hero" style="background:linear-gradient(135deg, #064e3b 0%, #0b2538 55%, #040b16 100%); border-radius:18px; padding:36px 36px; margin:14px 0 16px 0; border:1px solid #059669; box-shadow:0 16px 36px rgba(6,78,59,0.18);">
<div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:24px;">
<div style="flex:1 1 540px;">
<div style="display:inline-block; background:rgba(52,211,153,0.18); border:1px solid rgba(52,211,153,0.5); color:#6ee7b7 !important; font-size:12.5px; font-weight:800; letter-spacing:1.2px; text-transform:uppercase; padding:6px 15px; border-radius:999px; margin-bottom:14px;">INDIAN CARBON MARKET (ICM) • STATUS TRACKER</div>
<div style="font-size:36px; font-weight:900; color:#ffffff !important; line-height:1.18; margin-bottom:12px; letter-spacing:-0.6px;">India’s Carbon Credit Trading Scheme (CCTS): Complete Guide &amp; Treasury OS</div>
<div style="font-size:16px; color:#e2e8f0 !important; max-width:760px; line-height:1.68;">
Supporting India’s 2030 NDC target (<strong>45% GDP emissions intensity cut</strong> from 2005 levels) as industry transitions from PAT into a binding, intensity-based GHG compliance market where <strong>1 CCC = 1 tCO₂e</strong>.
</div>
</div>
<div style="flex:0 0 auto; background:rgba(255,255,255,0.08); border:1px solid rgba(167,243,208,0.32); border-radius:14px; padding:16px 22px; text-align:center;">
<svg width="84" height="84" viewBox="0 0 88 88" fill="none" xmlns="http://www.w3.org/2000/svg">
<circle cx="44" cy="44" r="40" stroke="#34D399" stroke-width="2" stroke-dasharray="5 4"/>
<circle cx="44" cy="44" r="28" fill="rgba(16,185,129,0.18)" stroke="#6EE7B7" stroke-width="1.5"/>
<path d="M28 46L39 56L60 33" stroke="#6EE7B7" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>
</svg>
<div style="font-size:12px; font-weight:800; color:#6ee7b7 !important; letter-spacing:0.8px; margin-top:6px;">TRADING STATUS</div>
<div style="font-size:14.5px; font-weight:800; color:#ffffff !important;">Regulations Live • Pre-Trade</div>
</div>
</div>
<div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(200px, 1fr)); gap:12px; margin-top:24px;">
<div style="background:rgba(255,255,255,0.08); border:1px solid rgba(167,243,208,0.25); border-radius:12px; padding:15px 17px;">
<div style="font-size:12.5px; font-weight:800; color:#6ee7b7 !important; text-transform:uppercase;">Notified Universe</div>
<div style="font-size:25px; font-weight:900; color:#ffffff !important; margin:3px 0;">745 Plants</div>
<div style="font-size:13.5px; color:#e2e8f0 !important;">490 Final Binding • 255 Steel Draft</div>
</div>
<div style="background:rgba(255,255,255,0.08); border:1px solid rgba(167,243,208,0.25); border-radius:12px; padding:15px 17px;">
<div style="font-size:12.5px; font-weight:800; color:#6ee7b7 !important; text-transform:uppercase;">First Cycle Active</div>
<div style="font-size:25px; font-weight:900; color:#ffffff !important; margin:3px 0;">248 Plants</div>
<div style="font-size:13.5px; color:#e2e8f0 !important;">G.S.R. 739(E) Year 1 Core Pool</div>
</div>
<div style="background:rgba(255,255,255,0.08); border:1px solid rgba(167,243,208,0.25); border-radius:12px; padding:15px 17px;">
<div style="font-size:12.5px; font-weight:800; color:#6ee7b7 !important; text-transform:uppercase;">Offset Mechanism</div>
<div style="font-size:25px; font-weight:900; color:#ffffff !important; margin:3px 0;">12 Methods</div>
<div style="font-size:13.5px; color:#e2e8f0 !important;">10 Sectors Across 2 Phases</div>
</div>
<div style="background:rgba(255,255,255,0.08); border:1px solid rgba(167,243,208,0.25); border-radius:12px; padding:15px 17px;">
<div style="font-size:12.5px; font-weight:800; color:#6ee7b7 !important; text-transform:uppercase;">Market Status</div>
<div style="font-size:24px; font-weight:900; color:#fde68a !important; margin:3px 0;">Yet to Trade</div>
<div style="font-size:13.5px; color:#e2e8f0 !important;">Awaiting Price Band &amp; Exchange Go-Live</div>
</div>
</div>
</div>""", unsafe_allow_html=True)

        _pub_tk = load_ccts_ticker_data()
        _pub_news_mq = sorted([n for n in load_market_news() if n.get("active", True)], key=lambda x: str(x.get("date", "")), reverse=True)
        _reg_hl_pub = f"{format_dd_mmm(_pub_news_mq[0].get('date',''))} — {_pub_news_mq[0].get('title','')}" if _pub_news_mq else "CERC trading bands pending"
        st.markdown(render_marquee_ticker_html(_pub_tk, DEFAULT_PRICE_FLOOR, DEFAULT_PRICE_CAP, None, _reg_hl_pub), unsafe_allow_html=True)

        _pub_tab = st.session_state["pub_nav_tab"]
        if _pub_tab == "Market & Updates":
            st.markdown(render_ccts_ticker_strip_html(_pub_tk), unsafe_allow_html=True)
            st.plotly_chart(build_ccts_ticker_compact_fig(_pub_tk), use_container_width=True)
            st.markdown("""<div style="background:linear-gradient(135deg,#ffffff 0%,#f0fdf4 100%); border:1.5px solid #a7f3d0; border-left:5px solid #047857; border-radius:12px; padding:22px 26px; margin:10px 0 20px 0; box-shadow:0 3px 12px rgba(4,120,87,0.06);">
<div style="font-size:13.5px; font-weight:800; color:#047857; text-transform:uppercase; letter-spacing:0.8px; margin-bottom:6px;">INDIA'S NATIONAL CARBON MARKET • OVERVIEW</div>
<div style="font-size:23px; font-weight:900; color:#0f172a; margin-bottom:10px;">What is India’s Carbon Credit Trading Scheme (CCTS)?</div>
<ul style="font-size:16px; color:#0f172a; line-height:1.78; margin:0; padding-left:22px;">
<li><strong>What &amp; When:</strong> Flagship framework for the <strong>Indian Carbon Market (ICM)</strong> — enacted via the <strong>Energy Conservation (Amendment) Act, 2022</strong>, notified in <strong>Jun 2023</strong>, detailed rules in <strong>Jul 2024</strong>.</li>
<li><strong>Why:</strong> Transitions legacy PAT into a binding GHG compliance market supporting India’s 2030 NDC (<strong>45% GDP emissions-intensity cut</strong> vs. 2005).</li>
<li><strong>How It Works:</strong> Plant-level <strong>GEI targets (tCO₂e/t)</strong> with <strong>1 CCC = 1 tCO₂e</strong> — beat target to earn bankable/tradable CCCs; miss target to buy CCCs or pay <strong>2× Environmental Compensation</strong>.</li>
</ul>
</div>""", unsafe_allow_html=True)
            if _pub_news_mq:
                st.markdown("### 📢 Regulatory Updates (Newest First)")
                _last_phase = None
                for _rn in _pub_news_mq:
                    _ph = str(_rn.get("phase", "")).strip()
                    if _ph and _ph != _last_phase:
                        st.markdown(f"<div style='font-size:15.5px; font-weight:800; color:#065f46; background:#ecfdf5; border:1px solid #a7f3d0; border-radius:8px; padding:8px 14px; margin:14px 0 8px 0;'>{_ph}</div>", unsafe_allow_html=True)
                        _last_phase = _ph
                    _rd_lbl = str(_rn.get("date_display") or format_dd_mmm(_rn.get("date", "")))
                    _rt_lbl = str(_rn.get("title", ""))
                    _rs_lbl = str(_rn.get("summary", ""))
                    _links = []
                    if str(_rn.get("url", "")).strip():
                        _links.append(f'<a href="{str(_rn["url"]).strip()}" target="_blank" style="color:#047857; font-weight:800; text-decoration:underline;">{str(_rn.get("link_label") or "Source ↗")}</a>')
                    if str(_rn.get("url2", "")).strip():
                        _links.append(f'<a href="{str(_rn["url2"]).strip()}" target="_blank" style="color:#0284c7; font-weight:800; text-decoration:underline;">{str(_rn.get("link2_label") or "Reference ↗")}</a>')
                    _link_html = (" &nbsp;|&nbsp; " + " &nbsp;•&nbsp; ".join(_links)) if _links else ""
                    st.markdown(f"""<div style="background:#ffffff; border:1px solid #cbd5e1; border-left:4px solid #047857; border-radius:8px; padding:13px 18px; margin-bottom:10px; font-size:15.5px; color:#0f172a; line-height:1.6;">
<strong style="color:#047857;">{_rd_lbl}</strong> &nbsp;•&nbsp; <strong>{_rt_lbl}</strong><br>
<span style="color:#1e293b; font-size:15px;">{_rs_lbl}</span>{_link_html}
</div>""", unsafe_allow_html=True)
            if True:
                st.markdown("#### 1. CCTS Rollout Timeline & Current Status *(As of December 2026)*")
                _tl_items = [
                    ("Oct 2025 – Jan 2026", "Targets Notified (G.S.R. 739(E) & G.S.R. 25(E))", "Final GEI targets issued for 490 plants across 7 sectors, including the 248 core facilities active in Year 1 (Cement, Aluminium, Chlor-alkali, Pulp & Paper).", "#047857"),
                    ("21 Mar 2026", "ICM Portal Launched", "Official Indian Carbon Market portal went live for entity registration, compliance workflows, and GRID-INDIA registry tracking.", "#0284c7"),
                    ("27 Apr 2026", "CERC Trading Regulations Notified", "CERC issued Terms & Conditions for Purchase & Sale of CCCs Regulations, 2026—establishing exchange trading with GRID-INDIA as official registry.", "#047857"),
                    ("Jun – Sep 2026", "Steel Draft & Refinery/Textile Amendments", "Iron & Steel draft targets (G.S.R. 517(E), 255 plants) published in June 2026; G.S.R. 794(E) shifted Refinery & Textile first binding cycle to FY 2026–27.", "#0284c7"),
                    ("Jul – Oct 2026", "First-Year Compliance Filings (Form A)", "Obligated entities entered verified emissions reporting for FY 2025–26 (initial deadline 31 July 2026, subsequently extended).", "#047857"),
                    ("Current Status", "Trading Yet to Start", "Live CCC trading has not commenced—no CCC issued or traded yet. Market awaits final power-exchange onboarding, approved Floor/Forbearance bands, and first window opening.", "#b45309"),
                ]
                for _dt, _tt, _bd, _clr in _tl_items:
                    st.markdown(f"""<div style="background:#ffffff; border:1px solid #e2e8f0; border-left:4px solid {_clr}; border-radius:10px; padding:12px 16px; margin-bottom:10px; box-shadow:0 2px 6px rgba(15,23,42,0.03);">
<div style="font-size:11.5px; font-weight:800; color:{_clr}; text-transform:uppercase;">{_dt}</div>
<div style="font-size:15px; font-weight:800; color:#0f172a; margin:2px 0;">{_tt}</div>
<div style="font-size:13px; color:#334155; line-height:1.5;">{_bd}</div>
</div>""", unsafe_allow_html=True)

                st.divider()
                st.markdown("#### 2. Sector Coverage & Gazette Notification Status *(745 Plants • 25 States/UTs)*")
                _sec_gaz_df = pd.DataFrame([
                    {"Notification": "G.S.R. 739(E)", "Date": "8 Oct 2025", "Status": "Final", "Sectors Covered": "Aluminium, Cement, Chlor-alkali, Pulp & Paper", "Plants": "282 (248 active Yr 1)", "Avg Intensity Cut": "Chlor-alkali 6.1% • Paper 5.2% • Alu 4.8% • Cement 3.4%"},
                    {"Notification": "G.S.R. 25(E)", "Date": "13 Jan 2026", "Status": "Final", "Sectors Covered": "Aluminium (2nd tranche), Petrochemicals", "Plants": "14 active", "Avg Intensity Cut": "Petrochemicals 3.5%"},
                    {"Notification": "G.S.R. 794(E)", "Date": "7 Sep 2026", "Status": "Final (Amend.)", "Sectors Covered": "Petroleum Refinery, Textile", "Plants": "194", "Avg Intensity Cut": "Textile 5.5% • Refinery 3.5% (1st cycle FY27)"},
                    {"Notification": "G.S.R. 517(E)", "Date": "26 Jun 2026", "Status": "Draft", "Sectors Covered": "Iron & Steel (awaiting final gazette)", "Plants": "255", "Avg Intensity Cut": "Iron & Steel 5.6% (draft)"},
                ])
                st.dataframe(_sec_gaz_df, use_container_width=True, hide_index=True)
                st.info("**Total Plants by Sector:** Iron & Steel (255, draft) · Cement (186) · Textile (173) · Pulp & Paper (53) · Chlor-alkali (30) · Petroleum Refinery (21) · Aluminium (16) · Petrochemicals (11).")
                st.markdown("""
- **248 Active vs. 282 Listed:** Facilities with `0/nil` FY 2025–26 targets are excluded in Year 1, leaving **248 actively obligated facilities** (all 282 bind from FY 2026–27).
- **Refineries & Textiles Shifted (`G.S.R. 794(E)`):** FY 2025–26 targets replaced with `–`, making **FY 2026–27** their first binding year.
- **7 IOCL Refineries Adjusted:** Baselines & 2026–27 targets updated for Digboi, Gujarat, Guwahati, Haldia, Mathura (`8.6049 → 5.1336 tCO₂e/MBBLS/NRGF`), Panipat & Paradip.
- **Fertiliser & Power:** Fertiliser awaits notification; thermal power plants (~40% of India's GHG emissions) remain outside CCTS compliance.
                """)

                st.divider()
                st.markdown("#### 3. Legal Architecture & Two-Mechanism Design")
                st.markdown("""<div style="background:#f8fafc; border:1.5px solid #cbd5e1; border-radius:12px; padding:16px 18px; margin-bottom:14px;">
<div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(160px, 1fr)); gap:10px; text-align:center;">
<div style="background:#ffffff; border:1px solid #d1fae5; border-radius:8px; padding:10px;"><div style="font-size:11px; font-weight:800; color:#047857;">NSCICM</div><div style="font-size:12px; color:#334155;">MoP + MoEFCC Oversight</div></div>
<div style="background:#ffffff; border:1px solid #d1fae5; border-radius:8px; padding:10px;"><div style="font-size:12px; font-weight:800; color:#047857;">BEE (Administrator)</div><div style="font-size:13px; color:#334155;">Targets, MRV &amp; Compliance</div></div>
<div style="background:#ffffff; border:1px solid #d1fae5; border-radius:8px; padding:10px;"><div style="font-size:11px; font-weight:800; color:#047857;">CERC (Regulator)</div><div style="font-size:12px; color:#334155;">2026 Trading Regs</div></div>
<div style="background:#ffffff; border:1px solid #d1fae5; border-radius:8px; padding:10px;"><div style="font-size:11px; font-weight:800; color:#047857;">GRID-INDIA</div><div style="font-size:12px; color:#334155;">Official ICM Registry</div></div>
</div>
</div>""", unsafe_allow_html=True)
                _mech_df = pd.DataFrame([
                    {"Feature": "Participants", "Compliance Mechanism": "Obligated entities (notified industrial plants)", "Offset Mechanism": "Non-obligated entities & voluntary project developers"},
                    {"Feature": "Target / Basis", "Compliance Mechanism": "Binding GEI targets (tCO₂e/unit) vs FY 2023–24 baseline", "Offset Mechanism": "Approved BEE offset methodologies"},
                    {"Feature": "Boundary / Scope", "Compliance Mechanism": "Gate-to-gate Scope 1, Scope 2 & intermediary flows", "Offset Mechanism": "Project-level boundary per methodology"},
                    {"Feature": "Outcome", "Compliance Mechanism": "Beat target → Surplus CCCs; Miss → Buy CCCs or 2× Penalty", "Offset Mechanism": "Earn voluntary CCCs upon independent verification"},
                ])
                st.dataframe(_mech_df, use_container_width=True, hide_index=True)
                st.warning("**Critical Rule for Multi-Plant Groups:** Compliance is assessed strictly **per plant/facility**, not at corporate group level—**inter-plant netting is not permitted**. Production growth is not penalized directly; carbon inefficiency is.")

                st.divider()
                st.markdown("#### 4. Offsets & UK CBAM Link")
                st.markdown("""
- **Offset Mechanism (10 Sectors across 2 Phases):** Phase 1 active (Energy, Industries, Waste, Agriculture, Forestry, Transport); Phase 2 scheduled (Construction, Fugitive Emissions, Solvent Use, CCUS). **12 Approved Methodologies** & **17 Methodological Tools** in force (7 items in consultation).
- **Registry Status:** Live ICM registry currently holds **zero registered offset projects** (only test record `Test1308`). No CCC has traded yet—any price figure in the market today is a modeled estimate.
                """)
                st.success("**UK CBAM Recognition (SI 2026/809 — 27 Aug 2026):** HMRC listed India’s CCTS as a qualifying carbon pricing scheme effective **1 Jan 2027** for aluminium, cement, fertiliser, hydrogen, and iron & steel. *Caveat:* Relief applies strictly to an **effective carbon price actually paid** (intensity targets met without buying CCCs incur ₹0 cash paid).")

                st.divider()
                st.markdown("#### 5. Practical 5-Step Readiness Checklist & Key Challenges")
                st.markdown("""
1. **Verify Facility Coverage:** Check individual plant names against `G.S.R. 739(E)`, `25(E)`, `794(E)`, or draft `517(E)`.
2. **Lock Your Baseline:** Audit FY 2023–24 production, fuels, grid/captive electricity, and gate-to-gate process emissions.
3. **Model Your Compliance Gap:** Compare current intensity against FY 2025–26 & FY 2026–27 targets per Reg ID.
4. **Build Your Abatement Curve (MACC):** Prioritize WHRS, RE, and fuel switching costing less than expected CCC prices or the 2× penalty.
5. **Prepare Audit-Ready MRV:** Standardize data logging and prepare independent third-party verification early ahead of bottlenecks.
                """)
                st.info("**Key Market Challenges Ahead:** Avoiding thin liquidity seen in PAT/ESCerts • Predictable MRV & issuance cycles • Balanced target calibration • Audit integrity to retain UK CBAM qualifying status.")

        elif _pub_tab == "About CLIC":
            a_left, a_right = st.columns([1.05, 1.55], gap="large")
            with a_left:
                st.markdown("""<div style="background:linear-gradient(135deg,#064e3b,#0f172a); color:#ffffff; border-radius:14px; padding:28px; border:1px solid #047857; margin-bottom:14px;">
<div style="font-size:12px; font-weight:800; color:#6ee7b7; letter-spacing:1px;">CLIMACTIO SERVICES PVT. LTD.</div>
<div style="font-size:21px; font-weight:900; color:#ffffff; margin:8px 0 10px 0; line-height:1.3;">23+ Years of Financial Audit &amp; ESG Assurance Leadership</div>
<p style="color:#e2e8f0; font-size:14px; line-height:1.65;">Under the leadership of Kaustav Dutta (FCA), Climactio pairs statutory audit rigor with enterprise carbon compliance intelligence across CBAM, CCTS, and ESG assurance.</p>
</div>""", unsafe_allow_html=True)
                st.info("**Built for Real-World Compliance Decisions**\n\n- **No Noise, Just Decisions:** Advanced model parameters sit neatly tucked inside collapsible controls, keeping the main workspace fast and readable for CXOs, sustainability heads, and plant teams.\n- **Range-Based Realism:** Instead of pretending a single speculative price exists before trading opens, CLIC models realistic clearing ranges so teams can stress-test budgets responsibly.\n- **Ready for Monthly Exchange Cycles:** Built with India’s power-exchange settlement structure in mind, helping obligated plants prepare well ahead of live CCC trading.")
            with a_right:
                st.markdown("### About CLIC")
                st.markdown("**Decision Intelligence for India’s Carbon Credit Trading Scheme (CCTS)**")
                st.write("**CLIC** is Climactio’s interactive market intelligence and compliance modeling platform built for Indian industrial plants covered under the **Carbon Credit Trading Scheme (CCTS)**. Because no Carbon Credit Certificate (CCC) has traded yet, obligated entities are forced to plan compliance, capex, and treasury budgets without a market price signal. CLIC closes that gap by turning raw Gazette schedules and plant-level intensity data into a clear, scenario-driven strategy.")
                st.markdown("#### What CLIC Does — In Three Guided Steps")
                st.success("**1. Plant Baseline & Exposure:** Select your facility and verify its FY 2023–24 baseline and notified GEI targets. Choose how you want to run your position—using projected sector ranges, your own verified plant inputs, or a custom CCC volume range—to immediately see whether you are heading for a **surplus** or **shortfall**.")
                st.info("**2. MACC Levers & Rational Bidding:** Evaluate your Marginal Abatement Cost Curve (MACC) options alongside market bidding thresholds. See where internal abatement beats buying credits, and how much volume to bank, sell, or procure.")
                st.warning("**3. Simulation & 2030 Outlook:** Run a single, streamlined simulation across obligated facilities to generate clear **price-discovery ranges, net cashflow exposure, and a visual compliance outlook**—complete with a downloadable 2030 strategy report.")
                st.caption("*Important Note: CLIC is a strategic modeling and scenario-planning tool built on publicly notified Gazette schedules and user-supplied inputs. Modeled CCC price ranges are analytical projections—not official market prices or financial advice.*")

        elif _pub_tab == "Services":
            st.markdown("### Climactio Carbon Market Services")
            st.caption("From compliance uncertainty to board-ready execution under India’s Carbon Credit Trading Scheme (CCTS).")
            s_c1, s_c2, s_c3 = st.columns(3, gap="medium")
            with s_c1:
                st.markdown("""<div style="background:#ffffff; border:1.5px solid #cbd5e1; border-top:4px solid #047857; border-radius:12px; padding:20px; height:100%;">
<div style="font-size:11px; font-weight:800; color:#047857; text-transform:uppercase;">START HERE</div>
<div style="font-size:18px; font-weight:900; color:#0f172a; margin:4px 0 8px 0;">1. Day-One Calibration &amp; Readiness</div>
<p style="font-size:13px; color:#334155; line-height:1.55;">Know your exact plant exposure before the first trading window opens.</p>
<p style="font-size:12.5px; color:#1e293b; line-height:1.55;"><strong>What it is:</strong> A focused 15-minute neutral calibration session built around your notified plant(s).</p>
<p style="font-size:12.5px; color:#1e293b; line-height:1.55;"><strong>What you get:</strong> A 2-page Executive Exposure Brief mapping your facility’s baseline and GEI target gap, indicative CCC surplus or shortfall range, and rational bid/ask ceiling.</p>
<p style="font-size:12.5px; color:#047857; font-weight:700;">Best for: Obligated plants wanting a fast, low-friction reality check.</p>
</div>""", unsafe_allow_html=True)
            with s_c2:
                st.markdown("""<div style="background:#ffffff; border:1.5px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:12px; padding:20px; height:100%;">
<div style="font-size:11px; font-weight:800; color:#0284c7; text-transform:uppercase;">SOFTWARE &amp; MODELING</div>
<div style="font-size:18px; font-weight:900; color:#0f172a; margin:4px 0 8px 0;">2. CLIC Platform Access</div>
<p style="font-size:13px; color:#334155; line-height:1.55;">Your private workspace for plant-level compliance, abatement, and price-discovery modeling.</p>
<ul style="font-size:12.5px; color:#1e293b; line-height:1.55; padding-left:18px;">
<li>Private, single-company corporate workspace (no cross-client sharing).</li>
<li>Plant-by-plant surplus/shortfall &amp; MACC prioritization.</li>
<li>Live CCC Inventory Ledger across facilities.</li>
<li>One-click 7-Page Board-Ready 2030 Strategy PDF.</li>
</ul>
<p style="font-size:12.5px; color:#0284c7; font-weight:700;">Best for: Multi-plant groups &amp; sustainability/finance teams.</p>
</div>""", unsafe_allow_html=True)
            with s_c3:
                st.markdown("""<div style="background:#ffffff; border:1.5px solid #cbd5e1; border-top:4px solid #b45309; border-radius:12px; padding:20px; height:100%;">
<div style="font-size:11px; font-weight:800; color:#b45309; text-transform:uppercase;">ADVISORY RETAINER</div>
<div style="font-size:18px; font-weight:900; color:#0f172a; margin:4px 0 8px 0;">3. Monthly Market &amp; Exchange Desk</div>
<p style="font-size:13px; color:#334155; line-height:1.55;">Ongoing execution support once live CCC trading begins on India’s power exchanges.</p>
<ul style="font-size:12.5px; color:#1e293b; line-height:1.55; padding-left:18px;">
<li><strong>Post-Auction Briefs:</strong> Clearing prices, volumes &amp; sector trends.</li>
<li><strong>Tranche Signals:</strong> Data-backed guidance on when to buy, sell, or bank.</li>
<li><strong>Regulatory Support:</strong> BEE notifications, CERC bands &amp; filing updates.</li>
</ul>
<p style="font-size:12.5px; color:#b45309; font-weight:700;">Best for: Commercial, treasury &amp; operations teams.</p>
</div>""", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            st.info("**How Most Teams Work With Us:** **Step 1:** Book a 15-minute Day-One Calibration → **Step 2:** Activate CLIC Platform Access for internal team & board modeling → **Step 3:** Add the Monthly Market & Exchange Desk ahead of live exchange trading.")
            if st.button("📅 Book a 15-Minute Calibration Session →", type="primary", key="btn_book_cal_srv"):
                st.session_state["pub_nav_tab"] = "Contact Us"
                st.rerun()

        elif _pub_tab == "Contact Us":
            st.markdown("#### Contact Climactio Advisory")
            ct_l, ct_r = st.columns([1.4, 1.0], gap="large")
            with ct_l:
                with st.form("pub_contact_form"):
                    cf1, cf2 = st.columns(2)
                    _cn = cf1.text_input("Name")
                    _ce = cf2.text_input("Work Email")
                    cf3, cf4 = st.columns(2)
                    _cc = cf3.text_input("Company & Sector")
                    _cr = cf4.selectbox("Request Type", ["15-Min Day-One Readiness Brief", "Try Neutral Sector Sandbox", "Monthly Advisory Retainer"])
                    if st.form_submit_button("Request Demo →", type="primary"):
                        st.success("Thank you! Our team (Kaustav Dutta • kaustav@climactio.in • connect@climactio.in • +91 86603 10017) will reach out shortly.")
            with ct_r:
                st.markdown("""<div style="background:#f8fafc; border:1.5px solid #cbd5e1; border-radius:12px; padding:20px 22px;">
<div style="font-size:12px; font-weight:800; color:#047857; text-transform:uppercase; margin-bottom:6px;">DIRECT CONTACT</div>
<div style="font-size:17px; font-weight:900; color:#0f172a; margin-bottom:8px;">Kaustav Dutta</div>
<div style="font-size:13.5px; color:#334155; line-height:1.7;">
✉️ <strong>Email:</strong> kaustav@climactio.in &nbsp;|&nbsp; connect@climactio.in<br>
📞 <strong>Phone:</strong> +91 86603 10017<br>
🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/company/climactioservices" target="_blank">linkedin.com/company/climactioservices</a><br>
🌐 <strong>Visit:</strong> <a href="https://climactio.in/" target="_blank">https://climactio.in/</a><br><br>
🏢 <strong>Regd. Office:</strong><br>
3rd floor, Raj Pinnacle, (Behind Teleradiology Solutions), Plot No. 7F, Phase 1, 6th Cross, Doddanekundi Industrial Area, Bangalore – 560048
</div>
</div>""", unsafe_allow_html=True)

    elif portal_view == "client":
        if st.button("← Back to Portal Selection", key="btn_back_to_menu_client", type="secondary"):
            st.session_state["portal_selection_view"] = "menu"
            st.rerun()

        _, c_form, _ = st.columns([1, 2, 1])
        with c_form:
            st.markdown(f"""<div style="background-color: {card_bg}; border-radius: 12px; padding: 20px 24px; border: 1.5px solid {card_border}; margin-bottom: 16px;">
<div style="font-size: 20px; font-weight: 800; color: {txt_main};">🏢 Obligated Entity Login</div>
<div style="font-size: 13px; color: {txt_sub}; margin-top: 2px;">Designated Consumer Compliance Portal</div>
</div>""", unsafe_allow_html=True)

            with st.form("form_client_login_specific"):
                sel_comp = st.selectbox("Select Obligated Entity (Company)", company_options_final, key="corp_company_select_box", help="Select your registered corporate entity.")
                user_email = st.text_input("Work Email Address", value=f"compliance@{sel_comp.lower().replace(' ', '')}.in", key="corp_user_email", help="Authorized corporate compliance email.")
                comp_pwd = st.text_input("Access Password", type="password", key="corp_password_box", help="Enterprise password (optional in pilot mode).")
                st.caption("ℹ️ Pilot Access: Password optional for testing.")

                if st.form_submit_button("Log In to Corporate Portal →", type="primary", use_container_width=True):
                    st.session_state["role"] = "corp"
                    st.session_state["company"] = format_company_name(sel_comp)
                    st.session_state["login_mode"] = "corp"
                    if is_sandbox_company(sel_comp):
                        st.session_state["corp_compliance_yr"] = SANDBOX_ARCHETYPES[sel_comp]["default_year"]
                    else:
                        st.session_state["corp_compliance_yr"] = 2026
                    st.rerun()

    elif portal_view == "admin":
        if st.button("← Back to Portal Selection", key="btn_back_to_menu_admin", type="secondary"):
            st.session_state["portal_selection_view"] = "menu"
            st.rerun()

        _, c_form, _ = st.columns([1, 2, 1])
        with c_form:
            st.markdown(f"""<div style="background-color: {card_bg}; border-radius: 12px; padding: 20px 24px; border: 1.5px solid {card_border}; margin-bottom: 16px;">
<div style="font-size: 20px; font-weight: 800; color: {txt_main};">🔐 Administrative Login</div>
<div style="font-size: 13px; color: {txt_sub}; margin-top: 2px;">Climactio Administrative & Analytical Team</div>
</div>""", unsafe_allow_html=True)

            with st.form("form_admin_login_specific"):
                admin_identity = st.text_input("Administrator Identity / Role", value="Climactio Administrator", key="admin_user_input_box", help="Central administrative identity.")
                admin_pwd = st.text_input("Administrator Password", type="password", key="admin_password_box", help="Administrative password (optional in pilot mode).")
                st.caption("ℹ️ Pilot Access: Password optional for testing.")

                if st.form_submit_button("Log In to Administrative Portal →", type="primary", use_container_width=True):
                    st.session_state["role"] = "admin"
                    st.session_state["login_mode"] = "admin"
                    st.rerun()

    render_climactio_footer()
    st.stop()

if _ss("role") == "admin":
    render_sidebar_branding()
    st.sidebar.title("🛡️ Climactio Administration")
    st.sidebar.write("Welcome, Administrator")
    st.sidebar.divider()
    if st.sidebar.button("← Logout / Switch Portal", type="secondary", key="back_login_admin"):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()

# ---------------------------------------------------------------------------
# Corp flow – Institutional Company-Specific Enterprise Suite
# ---------------------------------------------------------------------------
if _ss("role") == "corp":
    comp = _ss("company")
    if comp is None:
        st.error("Company not selected. Please log in again.")
        if st.button("← Back to login", type="secondary"):
            for key in list(st.session_state.keys()): del st.session_state[key]
            st.rerun()
        st.stop()

    render_sidebar_branding()
    if st.sidebar.button("← Logout / Switch Portal", type="secondary", key="back_login_corp"):
        for key in list(st.session_state.keys()): del st.session_state[key]
        st.rerun()

    # Executive Wavy Textured Green Hero Banner & Grounded Black Ticker (Company Header First)
    is_sandbox = is_sandbox_company(comp)
    sbx_display_name = st.session_state.get("sbx_prospect_name", "").strip() if is_sandbox else ""
    display_comp = sbx_display_name if (is_sandbox and sbx_display_name) else comp
    compliance_yr_curr = st.session_state.get("corp_compliance_yr", 2026)
    render_company_header(display_comp, compliance_year=compliance_yr_curr)
    _corp_tk_data = load_ccts_ticker_data()
    _corp_news_list = sorted([n for n in load_market_news() if n.get("active", True)], key=lambda x: str(x.get("date", "")), reverse=True)
    _corp_reg_hl = f"{format_dd_mmm(_corp_news_list[0].get('date',''))} — {_corp_news_list[0].get('title','')}" if _corp_news_list else "CERC trading bands pending"
    _live_mcp_hdr = float(_ss("corp_price_summary")["expected_mcp"]) if _ss("corp_price_summary") else None
    st.markdown(
        render_marquee_ticker_html(_corp_tk_data, DEFAULT_PRICE_FLOOR, DEFAULT_PRICE_CAP, _live_mcp_hdr, _corp_reg_hl),
        unsafe_allow_html=True,
    )
    st.markdown(render_ccts_ticker_strip_html(_corp_tk_data), unsafe_allow_html=True)

    from engine.data_pipeline import load_main_sheet_from_excel, add_sector_column, apply_sidebar_adjustments
    from engine.macc_cbam import load_macc, get_sector_emissions_mtco2, compute_plant_macc_table, get_marginal_abatement_cap, compute_cbam_liability
    from engine.reports import build_market_analysis_sheet, build_sector_summary_table

    try:
        raw_master_df, _ = load_main_sheet_from_excel(EXCEL_PATH)
        raw_master_df["Company"] = raw_master_df["Company"].apply(format_company_name)
        all_plants = add_sector_column(raw_master_df.copy())
    except Exception as e:
        st.error(f"Failed to load master dataset: {e}")
        st.stop()

    market_only_regs = set(all_plants["Reg_Number"].astype(str))
    sbx_add_p2 = bool(st.session_state.get("sbx_add_second_plant", False)) if is_sandbox else False
    if is_sandbox:
        sbx_df = build_sandbox_plants_df(comp, include_second_plant=sbx_add_p2)
        all_plants = pd.concat([all_plants, sbx_df], ignore_index=True)

    comp_mask = all_plants["Company"].astype(str).str.strip().str.lower() == str(comp).strip().lower()
    my_indices = all_plants.index[comp_mask].tolist()

    if not my_indices:
        st.error(f"No installation data found for entity '{comp}'. Please select a different company.")
        st.stop()

    if "corp_overrides" not in st.session_state: st.session_state["corp_overrides"] = {}
    if "corp_macc_overrides" not in st.session_state: st.session_state["corp_macc_overrides"] = {}
    if "corp_macc_cost_overrides" not in st.session_state: st.session_state["corp_macc_cost_overrides"] = {}
    if "corp_macc_table_state" not in st.session_state: st.session_state["corp_macc_table_state"] = {}
    if "corp_auction_overrides" not in st.session_state: st.session_state["corp_auction_overrides"] = {}

    # --- Sidebar Controls ---
    compliance_yr = st.sidebar.selectbox("Compliance Year", COMPLIANCE_YEARS, index=0, key="corp_compliance_yr")

    fy27_demand_shock_pct = 0.0
    if is_sandbox:
        _sbx_sec_lbl = str(my_base_plants["Sector"].iloc[0]) if ("Sector" in my_base_plants.columns and not my_base_plants.empty) else "Industrial"
        with st.sidebar.expander("🧪 Demo Sandbox Settings", expanded=True):
            st.text_input(
                "Prospect Display Name (Optional)",
                value=st.session_state.get("sbx_prospect_name", ""),
                placeholder=f"e.g. Sample {_sbx_sec_lbl} Entity",
                key="sbx_prospect_name",
                help="Customizes header & PDF title for live client demos without altering data."
            )
            st.checkbox(
                "Add 2nd Surplus Plant (Demo No-Netting)",
                value=sbx_add_p2,
                key="sbx_add_second_plant",
                help="Adds a representative surplus sister plant to demonstrate BEE's zero inter-plant netting rule."
            )
            fy27_demand_shock_pct = float(st.slider(
                "FY27 Sector Entry Demand Shock (%)",
                0, 100, 0, step=5,
                key="sbx_fy27_demand_shock",
                help="Optional macro stress test: simulates new FY27 sectors (e.g., 255 Steel plants) surging national CCC buy demand against the 248-plant pool."
            ))
            st.caption("ℹ️ Live 249th-Plant Mode: Simulates in-memory alongside the 248-plant market without saving to Excel.")

    # Reset transient simulation state when switching Company or Compliance Year (Zero pre-calculated results on open!)
    _curr_ctx = (str(comp), int(compliance_yr))
    if st.session_state.get("corp_sim_ctx") != _curr_ctx:
        st.session_state["corp_sim_ctx"] = _curr_ctx
        for _rk in [
            "corp_full_res_df", "corp_full_summary", "corp_my_res", "corp_my_summary",
            "corp_price_summary", "corp_price_tick_df", "corp_session_df",
            "corp_curves_df", "corp_sim_mcps", "corp_sim1_sig", "corp_sim2_sig",
        ]:
            st.session_state[_rk] = None
        if st.session_state.get("corp_macc_ctx") != _curr_ctx:
            st.session_state["corp_macc_ctx"] = _curr_ctx
            st.session_state["corp_macc_overrides"] = {}
            st.session_state["corp_macc_cost_overrides"] = {}
            st.session_state["corp_macc_table_state"] = {}
            st.session_state["corp_auction_overrides"] = {}

    user_ov = st.session_state["corp_overrides"]
    macc_ov = st.session_state["corp_macc_overrides"]
    macc_cost_ov = st.session_state["corp_macc_cost_overrides"]
    macc_tbl_state = st.session_state["corp_macc_table_state"]
    auction_bid_ov = st.session_state["corp_auction_overrides"]

    ov_storage_key = f"corp_overrides_{compliance_yr}"
    if ov_storage_key not in st.session_state:
        st.session_state[ov_storage_key] = {}
    user_ov = st.session_state[ov_storage_key]

    opt3_storage_key = f"corp_opt3_ccc_{compliance_yr}"
    if opt3_storage_key not in st.session_state:
        st.session_state[opt3_storage_key] = {}
    opt3_ov = st.session_state[opt3_storage_key]

    grid_ver_key = f"corp_grid_ver_{comp}_{compliance_yr}"
    if grid_ver_key not in st.session_state:
        st.session_state[grid_ver_key] = 0

    corp_price_mode = st.sidebar.selectbox(
        "Market Price Mode",
        [PRICE_MODE_DISCOVERY, PRICE_MODE_MANUAL],
        index=0,
        key="corp_price_mode_select",
        help="CLIC Forecast (Auction Discovery) or Manual ₹/CCC input."
    )
    corp_manual_px = float(DEFAULT_PRICE_CAP)
    if corp_price_mode == PRICE_MODE_MANUAL:
        corp_manual_px = float(st.sidebar.number_input(
            "Manual Price (₹/CCC)",
            min_value=100.0, max_value=5000.0, value=1000.0, step=25.0,
            key="corp_manual_px_input",
            help="Enter your internal CCC price assumption (e.g. ₹700 or ₹1,200/CCC)."
        ))

    corp_price_floor = float(DEFAULT_PRICE_FLOOR)
    corp_price_cap = float(DEFAULT_PRICE_CAP)
    corp_engine = ENGINE_MACC

    # Defaults held cleanly under the hood (advanced sliders live in Tab 1 Option 1 & Tab 9 Make Your Own Market)
    banking_carry_pct = int(st.session_state.get("myom_banking_pct", 0))
    cuf_shock_val = 0
    policy_uplift_pct = 0.0
    if "corp_sector_effort_map" not in st.session_state:
        st.session_state["corp_sector_effort_map"] = {s: 0.0 for s in FOUR_CORE_SECTORS}
    if "corp_sector_ccc_overrides" not in st.session_state:
        st.session_state["corp_sector_ccc_overrides"] = {}
    if "corp_sector_cuf_map" not in st.session_state:
        st.session_state["corp_sector_cuf_map"] = {s: 80.0 for s in FOUR_CORE_SECTORS}

    # Regulatory Updates in Corporate Sidebar (Single-Column, Newest First, DD MMM, Regulatory Hyperlinks)
    st.sidebar.markdown("---")
    st.sidebar.markdown("<div style='font-size:13px; font-weight:800; color:#6ee7b7; text-transform:uppercase; letter-spacing:0.6px; margin-bottom:6px;'>📢 Regulatory Updates</div>", unsafe_allow_html=True)
    if _corp_news_list:
        for _sn in _corp_news_list[:5]:
            _sd = format_dd_mmm(_sn.get("date", ""))
            _st_t = str(_sn.get("title", ""))
            _ssum = str(_sn.get("summary", ""))
            _surl = str(_sn.get("url", "")).strip() if _sn.get("is_regulatory", True) else ""
            _slink = f' <a href="{_surl}" target="_blank" style="color:#6ee7b7; font-weight:700; text-decoration:underline;">Source ↗</a>' if _surl else ""
            st.sidebar.markdown(
                f"<div style='background:rgba(255,255,255,0.06); border-left:3px solid #10b981; border-radius:6px; padding:8px 10px; margin-bottom:8px; font-size:12.5px; color:#f1f5f9; line-height:1.45;'>"
                f"<strong style='color:#6ee7b7;'>{_sd}</strong> • <strong>{_st_t}</strong><br>{_ssum}{_slink}</div>",
                unsafe_allow_html=True,
            )
    else:
        st.sidebar.caption("No active regulatory updates.")

    is_future_yr = (compliance_yr > 2026)

    sim_market_df = all_plants.copy()
    if "Verified_Actual" not in sim_market_df.columns:
        sim_market_df["Verified_Actual"] = False
    blank_cols_corp = ["Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI"]
    if is_future_yr:
        for idx in range(len(sim_market_df)):
            reg_id = str(sim_market_df.loc[idx, "Reg_Number"])
            if reg_id in user_ov:
                for k, val in user_ov[reg_id].items():
                    if k in sim_market_df.columns:
                        sim_market_df.at[idx, k] = val
            elif not is_sandbox:
                for k in blank_cols_corp:
                    if k in sim_market_df.columns:
                        sim_market_df.at[idx, k] = 0.0
    else:
        for idx in my_indices:
            reg_id = str(sim_market_df.loc[idx, "Reg_Number"])
            if reg_id in user_ov:
                for k, val in user_ov[reg_id].items():
                    if k in sim_market_df.columns:
                        sim_market_df.at[idx, k] = val

    # Tab 1 V2 controls: Operating Months, Excluded Regs, Neutral Calibration, Inventory & SBTi
    if "corp_op_months" not in st.session_state: st.session_state["corp_op_months"] = {}
    if "corp_excluded_regs" not in st.session_state: st.session_state["corp_excluded_regs"] = set()
    if "corp_sbti_flags" not in st.session_state: st.session_state["corp_sbti_flags"] = {}
    if "corp_ccc_inventory" not in st.session_state: st.session_state["corp_ccc_inventory"] = {}
    if "corp_neutral_mode" not in st.session_state: st.session_state["corp_neutral_mode"] = False
    op_months_map = st.session_state["corp_op_months"]
    excluded_regs_set = st.session_state["corp_excluded_regs"]
    if st.session_state.get("corp_neutral_mode", False):
        for idx in my_indices:
            reg_id = str(sim_market_df.loc[idx, "Reg_Number"])
            if reg_id not in user_ov:
                tgt_v = float(sim_market_df.loc[idx, "Target_GEI"] or 0.0)
                sim_market_df.at[idx, "Mode_GEI"] = tgt_v
                sim_market_df.at[idx, "Min_GEI"] = tgt_v
                sim_market_df.at[idx, "Max_GEI"] = tgt_v

    my_base_plants = sim_market_df.loc[my_indices].copy()
    sim_market_df = apply_sidebar_adjustments(
        sim_market_df, compliance_yr, banking_carry_pct, cuf_shock_val,
        policy_uplift_pct=0.0,
        operating_months_map=op_months_map,
        excluded_regs=excluded_regs_set,
    )
    # Apply isolated Sector Effort (0-2%, default 0% = pure Excel), Original Excel CUF (1.00x), & 0-centered Sector Shift Levers
    sim_market_df, corp_sector_formula_df = apply_sector_market_overrides(
        sim_market_df,
        sector_effort_map=st.session_state["corp_sector_effort_map"],
        sector_cuf_map=st.session_state["corp_sector_cuf_map"],
        sector_ccc_overrides={},
        base_cuf_ref=80.0,
        default_cuf_pct=80.0,
        default_effort_pct=0.0,
        sector_shift_pct_map=st.session_state.get("corp_sector_shift_map", {}),
        stress_test_bounds=False,
    )
    my_active_plants = sim_market_df.loc[my_indices].copy()

    # In Guided 4-Step Wizard mode, Execute Simulation lives cleanly inside Step 3; in Analyst 11-Tab mode, show top deck
    run_sim1 = run_sim2 = run_both = False
    if st.session_state.get("corp_analyst_full_tabs", False):
        _sim_ready_now = (_ss("corp_full_res_df") is not None) and (_ss("corp_price_summary") is not None)
        _deck_status_badge = (
            '<span style="font-size: 11.5px; color: #10b981; font-weight: 700;">● Live Results Synchronized (Auto-Updates Active)</span>'
            if _sim_ready_now
            else '<span style="font-size: 11.5px; color: #f59e0b; font-weight: 700;">● Ready to Simulate — Configure Inputs &amp; Click Execute Below</span>'
        )
        st.markdown(f"""<div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px;">
            <span style="font-size: 12px; font-weight: 800; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.8px;">⚡ Quantitative Simulation & Market Settlement Deck</span>
            {_deck_status_badge}
        </div>""", unsafe_allow_html=True)
        col_sim1, col_sim2, col_sim3 = st.columns([1.1, 1.1, 1.4])
        with col_sim1:
            run_sim1 = st.button("⚡ Stochastic PERT Engine (10k Draws)", type="secondary", use_container_width=True, key="corp_central_sim1_btn", help="Simulates 10,000 stochastic PERT Monte Carlo draws across all facilities.")
        with col_sim2:
            run_sim2 = st.button("⚖️ Double-Auction Clearance (5k Runs)", type="secondary", use_container_width=True, key="corp_central_sim2_btn", help="Simulates 5,000 sealed double-auction sessions across power exchanges.")
        with col_sim3:
            run_both = st.button("🚀 Execute Full Market Settlement", type="primary", use_container_width=True, key="corp_central_both_btn", help="Synchronously runs 10k Monte Carlo, double-auction clearing, MACC abatement decisions, and financial provisioning.")

    if st.session_state.pop("corp_trigger_full_run", False):
        run_both = True

    seller_banking_pct = float(st.session_state.get("corp_seller_banking_pct", 0.0) or 0.0)
    sim1_sig = (
        comp, int(compliance_yr), float(cuf_shock_val), float(policy_uplift_pct),
        bool(st.session_state.get("corp_neutral_mode", False)),
        json.dumps(op_months_map, sort_keys=True),
        sorted(list(excluded_regs_set)),
        bool(sbx_add_p2),
        json.dumps(user_ov, sort_keys=True, default=str),
        json.dumps(st.session_state.get("corp_sector_effort_map", {}), sort_keys=True),
        json.dumps(st.session_state.get("corp_sector_cuf_map", {}), sort_keys=True),
        json.dumps(st.session_state.get("corp_sector_ccc_overrides", {}), sort_keys=True),
    )
    sim2_sig = (sim1_sig, float(banking_carry_pct), float(seller_banking_pct), float(corp_price_floor), float(corp_price_cap), str(corp_engine), str(corp_price_mode), float(corp_manual_px), float(fy27_demand_shock_pct), json.dumps(macc_ov, sort_keys=True, default=str), json.dumps(auction_bid_ov, sort_keys=True, default=str))

    _has_s1 = _ss("corp_full_res_df") is not None
    _has_s2 = _ss("corp_price_summary") is not None
    need_sim1 = run_sim1 or run_both or (run_sim2 and not _has_s1) or (_has_s1 and _ss("corp_sim1_sig") != sim1_sig)
    need_sim2 = run_sim2 or run_both or (_has_s2 and _ss("corp_sim2_sig") != sim2_sig) or (need_sim1 and _has_s2)

    if need_sim1:
        with st.spinner(f"⚡ Simulating 10,000 Monte Carlo draws (Year {compliance_yr}, Shock {cuf_shock_val}%)…"):
            full_res_df, full_summary, _balances = _cached_run_ccc_mc(sim_market_df, N_CCC_SIM, SEED)
        my_regs = set(my_active_plants["Reg_Number"].astype(str))
        corp_my_res = full_res_df[full_res_df["Reg_Number"].astype(str).isin(my_regs)].copy()
        if "Base_Production" not in corp_my_res.columns and "Base_Production" in my_active_plants.columns:
            _bp_map = my_active_plants.set_index(my_active_plants["Reg_Number"].astype(str))["Base_Production"].to_dict()
            corp_my_res["Base_Production"] = corp_my_res["Reg_Number"].astype(str).map(_bp_map).fillna(0.0)
        corp_my_summary = {
            "n_plants": len(corp_my_res),
            "compliance_year": int(compliance_yr),
            "total_gross_demand": float(corp_my_res["Expected_Purchases_Demand"].sum()),
            "total_gross_supply": float(corp_my_res["Expected_Credits_Surplus"].sum()),
            "total_mean_net": float(corp_my_res["Mean_Net_Position_CCC"].sum()),
        }
        st.session_state["corp_full_res_df"] = full_res_df
        st.session_state["corp_full_summary"] = full_summary
        st.session_state["corp_my_res"] = corp_my_res
        st.session_state["corp_my_summary"] = corp_my_summary
        st.session_state["corp_sim1_sig"] = sim1_sig
        if (run_sim1 or run_both) and st.session_state.get("corp_analyst_full_tabs", False):
            st.success(f"✅ Demand & Supply Complete: {len(corp_my_res)} plants | Demand: {corp_my_summary['total_gross_demand']:,.0f} CCC | Supply: {corp_my_summary['total_gross_supply']:,.0f} CCC")

    if need_sim2:
        full_res_df = _ss("corp_full_res_df")
        peer_bank_factor = max(0.0, 1.0 - float(banking_carry_pct) / 100.0)
        eff_seller_bank_pct = 100.0 if float(banking_carry_pct) >= 100.0 else float(seller_banking_pct)
        seller_bank_factor = max(0.0, 1.0 - eff_seller_bank_pct / 100.0)
        my_regs_sim2 = set(my_active_plants["Reg_Number"].astype(str))
        demand_vols = full_res_df["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
        if is_sandbox and fy27_demand_shock_pct > 0:
            demand_vols = demand_vols * (1.0 + fy27_demand_shock_pct / 100.0)
        surplus_vols = full_res_df["Expected_Credits_Surplus"].to_numpy(dtype=float).copy()
        buyer_bid_overrides = {}
        seller_offer_overrides = {}

        for idx_p, r in full_res_df.iterrows():
            r_id = r["Reg_Number"]
            abated = float(macc_ov.get(r_id, 0.0) or 0.0)
            if abated > 0:
                if demand_vols[idx_p] > 0:
                    rem_def = demand_vols[idx_p] - abated
                    if rem_def >= 0:
                        demand_vols[idx_p] = rem_def
                    else:
                        demand_vols[idx_p] = 0.0
                        surplus_vols[idx_p] += abs(rem_def)
                else:
                    surplus_vols[idx_p] += abated
            # Apply plant-level seller banking for client plants, market peer banking for competitors
            _bf = seller_bank_factor if str(r_id) in my_regs_sim2 else peer_bank_factor
            surplus_vols[idx_p] *= _bf
            if r_id in auction_bid_ov:
                ov_entry = auction_bid_ov[r_id]
                if ov_entry.get("side") == "buy" and demand_vols[idx_p] > 0:
                    buyer_bid_overrides[int(idx_p)] = float(ov_entry["price"])
                elif ov_entry.get("side") == "sell" and surplus_vols[idx_p] > 0:
                    seller_offer_overrides[int(idx_p)] = float(ov_entry["price"])

        macc_caps = None
        if corp_engine == ENGINE_MACC:
            _md = load_macc()
            _se = get_sector_emissions_mtco2()
            macc_caps_list = []
            for idx_p, r in full_res_df.iterrows():
                sec = r.get("Sector", "Cement")
                base_em = (r["Actual_Production"] or 0) * (r["Baseline_GEI"] or 0)
                m_tab = compute_plant_macc_table(sec, base_em, _md, _se)
                cap_v = get_marginal_abatement_cap(m_tab, float(demand_vols[idx_p]), price_floor=float(corp_price_floor), price_cap=float(corp_price_cap))
                macc_caps_list.append(cap_v)
            macc_caps = np.array(macc_caps_list, dtype=float)

        with st.spinner(f"💰 Simulating 5,000 price discovery sessions [{corp_engine}]…"):
            (corp_price_summary, corp_price_tick_df, corp_session_df, corp_curves_df,
             corp_sim_mcps, _sim_vols) = _cached_run_price_disc(
                demand_vols, surplus_vols,
                float(corp_price_floor), float(corp_price_cap),
                N_PRICE_SESSIONS, SEED, corp_engine, macc_caps,
                tuple(sorted(buyer_bid_overrides.items())),
                tuple(sorted(seller_offer_overrides.items())),
            )
        _nat_dem = float(demand_vols.sum())
        _nat_sup = float(surplus_vols.sum())
        corp_price_summary["nat_total_demand"] = _nat_dem
        corp_price_summary["nat_spot_supply"] = _nat_sup
        corp_price_summary["mkt_fill_rate"] = min(1.0, _nat_sup / _nat_dem) if _nat_dem > 0 else 1.0
        corp_price_summary, corp_price_tick_df = apply_price_mode_override(
            corp_price_summary, corp_price_tick_df, corp_price_mode, corp_manual_px,
            float(corp_price_floor), float(corp_price_cap)
        )
        st.session_state["corp_price_summary"] = corp_price_summary
        st.session_state["corp_price_tick_df"] = corp_price_tick_df
        st.session_state["corp_session_df"] = corp_session_df
        st.session_state["corp_curves_df"] = corp_curves_df
        st.session_state["corp_sim_mcps"] = corp_sim_mcps
        st.session_state["corp_sim2_sig"] = sim2_sig
        if (run_sim2 or run_both) and st.session_state.get("corp_analyst_full_tabs", False):
            st.success(f"✅ Price Discovery Complete: Expected Price = ₹{corp_price_summary['expected_mcp']:.0f}/CCC | 90% Safe Budget Cap = ₹{corp_price_summary['p90']:.0f}/CCC")

    corp_full_res_df = _ss("corp_full_res_df")
    corp_full_summary = _ss("corp_full_summary")
    corp_my_res = _ss("corp_my_res")
    corp_my_summary = _ss("corp_my_summary")
    corp_price_summary = _ss("corp_price_summary")
    corp_price_tick_df = _ss("corp_price_tick_df")
    corp_curves_df = _ss("corp_curves_df")
    corp_sim_mcps = _ss("corp_sim_mcps")

    # Unified Post-MACC Effective Exposure (Single Source of Truth with P10–P90 Ranges)
    _active_s1_mode = str(st.session_state.get(f"wiz_s1_mode_{comp}_{compliance_yr}", "Option 1"))
    _is_opt3_active = _active_s1_mode.startswith("Option 3")
    corp_effective_res = corp_my_res.copy() if corp_my_res is not None else None
    if corp_effective_res is not None and not corp_effective_res.empty:
        eff_dem, eff_sup, eff_macc, eff_macc_c, eff_p10, eff_med, eff_p90, eff_mod_gei = [], [], [], [], [], [], [], []
        for _, _er in corp_effective_res.iterrows():
            _rid = str(_er["Reg_Number"])
            _ab = float(macc_ov.get(_rid, 0.0) or 0.0)
            _abc = float(macc_cost_ov.get(_rid, 0.0) or 0.0)
            _ap0 = float(_er.get("Actual_Production", 0.0) or 0.0)
            _mg0 = float(_er.get("Mode_GEI", 0.0) or 0.0)
            if _is_opt3_active and _rid in opt3_ov:
                # Option 3 (Price-Taker Mode): Ignore Excel projection for client P&L; apply [ -Deficit, +Surplus ] range per Reg-ID
                _o3e = opt3_ov[_rid]
                if "deficit_ccc" in _o3e or "surplus_ccc" in _o3e:
                    _p10_0 = -abs(float(_o3e.get("deficit_ccc", 0.0) or 0.0))
                    _p90_0 = abs(float(_o3e.get("surplus_ccc", 0.0) or 0.0))
                    _med_0 = (_p10_0 + _p90_0) / 2.0
                    _d0 = abs(_med_0) if _med_0 < 0 else 0.0
                    _s0 = _med_0 if _med_0 >= 0 else 0.0
                else:
                    _lo_m = min(float(_o3e.get("min_ccc", 0.0)), float(_o3e.get("max_ccc", 0.0)))
                    _hi_m = max(float(_o3e.get("min_ccc", 0.0)), float(_o3e.get("max_ccc", 0.0)))
                    if _o3e.get("side") == "Surplus":
                        _p10_0, _med_0, _p90_0 = _lo_m, (_lo_m + _hi_m) / 2.0, _hi_m
                        _s0, _d0 = (_lo_m + _hi_m) / 2.0, 0.0
                    else:
                        _p10_0, _med_0, _p90_0 = -_hi_m, -((_lo_m + _hi_m) / 2.0), -_lo_m
                        _d0, _s0 = (_lo_m + _hi_m) / 2.0, 0.0
            else:
                _d0 = float(_er["Expected_Purchases_Demand"] or 0.0)
                _s0 = float(_er["Expected_Credits_Surplus"] or 0.0)
                _p10_0 = float(_er.get("P10_Net_Position", _s0 - _d0) or 0.0)
                _med_0 = float(_er.get("Median_Net_Position", _s0 - _d0) or 0.0)
                _p90_0 = float(_er.get("P90_Net_Position", _s0 - _d0) or 0.0)
            if _ab > 0:
                if _d0 > 0:
                    _rem = _d0 - _ab
                    _d1, _s1 = (_rem, _s0) if _rem >= 0 else (0.0, _s0 + abs(_rem))
                else:
                    _d1, _s1 = 0.0, _s0 + _ab
                _mg1 = max(0.0, _mg0 - (_ab / _ap0)) if _ap0 > 0 else _mg0
            else:
                _d1, _s1 = _d0, _s0
                _mg1 = _mg0
            eff_dem.append(_d1); eff_sup.append(_s1); eff_macc.append(_ab); eff_macc_c.append(_abc)
            eff_p10.append(_p10_0 + _ab); eff_med.append(_med_0 + _ab); eff_p90.append(_p90_0 + _ab); eff_mod_gei.append(_mg1)
        corp_effective_res["Mode_GEI"] = eff_mod_gei
        corp_effective_res["MACC_Abated_tCO2"] = eff_macc
        corp_effective_res["MACC_Cost_INR"] = eff_macc_c
        corp_effective_res["Expected_Purchases_Demand"] = eff_dem
        corp_effective_res["Expected_Credits_Surplus"] = eff_sup
        corp_effective_res["P10_Net_Position"] = eff_p10
        corp_effective_res["Median_Net_Position"] = eff_med
        corp_effective_res["P90_Net_Position"] = eff_p90
        corp_effective_res["Mean_Net_Position_CCC"] = corp_effective_res["Expected_Credits_Surplus"] - corp_effective_res["Expected_Purchases_Demand"]
        corp_effective_summary = {
            "n_plants": len(corp_effective_res),
            "compliance_year": int(compliance_yr),
            "banking_carry_pct": float(banking_carry_pct),
            "seller_banking_pct": 100.0 if float(banking_carry_pct) >= 100.0 else float(seller_banking_pct),
            "raw_gross_demand": float(corp_my_summary.get("total_gross_demand", 0.0)) if corp_my_summary else 0.0,
            "raw_gross_supply": float(corp_my_summary.get("total_gross_supply", 0.0)) if corp_my_summary else 0.0,
            "total_gross_demand": float(corp_effective_res["Expected_Purchases_Demand"].sum()),
            "total_gross_supply": float(corp_effective_res["Expected_Credits_Surplus"].sum()),
            "total_mean_net": float(corp_effective_res["Mean_Net_Position_CCC"].sum()),
            "total_p10_net": float(corp_effective_res["P10_Net_Position"].sum()),
            "total_p90_net": float(corp_effective_res["P90_Net_Position"].sum()),
            "total_macc_abated": float(sum(eff_macc)),
            "total_macc_cost": float(sum(eff_macc_c)),
            "price_cap": float(corp_price_cap),
        }
    else:
        corp_effective_summary = corp_my_summary

    # Pre-compute shared Decarbonisation Roadmap & MACC objects (reads live roadmap toggles when adjusted!)
    sector_emissions = get_sector_emissions_mtco2()
    macc_data = load_macc()

    def _build_decarb_df(plants_df):
        _use_custom_r = bool(st.session_state.get("rm_rate_mode", "Auto (1–5% Facility CAGR)").startswith("Custom"))
        _custom_r = float(st.session_state.get("rm_custom_rate_pct", 2.5)) / 100.0
        _prod_g = float(st.session_state.get("rm_prod_growth_pct", 4.0)) / 100.0
        _incl_macc_rm = bool(st.session_state.get("rm_include_macc", True))
        rows = []
        for _, r in plants_df.iterrows():
            _rid_d = str(r["Reg_Number"])
            b = float(r["Baseline_GEI"] or 0.0)
            t = float(r["Target_GEI"] or 0.0)
            mid_25 = (b + t) / 2.0
            if _use_custom_r:
                ann_rate = _custom_r
            else:
                ann_rate = 1.0 - (t / b)**0.5 if b > 0 and t > 0 and b > t else 0.02
                ann_rate = min(max(ann_rate, 0.01), 0.05)
            _p_base = float(r["Actual_Production"] or 0.0)
            _ab_d = float(macc_ov.get(_rid_d, 0.0) or 0.0) if _incl_macc_rm else 0.0
            def _proj_gei_y(yr_offset):
                tgt_y = t * ((1.0 - ann_rate) ** yr_offset)
                if _ab_d > 0 and _p_base > 0:
                    _p_y = _p_base * ((1.0 + _prod_g) ** yr_offset)
                    tgt_y = max(0.005, tgt_y - (_ab_d / _p_y))
                return tgt_y
            g27, g28, g29, g30 = _proj_gei_y(1), _proj_gei_y(2), _proj_gei_y(3), _proj_gei_y(4)
            tot_red_pct = ((b - g30) / b) * 100.0 if b > 0 else 0.0
            _p30 = _p_base * ((1.0 + _prod_g) ** 4) if _p_base > 0 else 0.0
            co2_abate_30 = max(0.0, (b - g30) * _p30)
            m_gei = float(r.get("Mode_GEI", t) or t)
            var_pct = ((m_gei - t) / t) * 100.0 if t > 0 else 0.0
            rows.append({
                "Plant": r["Plant"], "Reg_Number": _rid_d,
                "2024_Base": b, "2025_Mid": mid_25, "2026_Target": t,
                "Current_Actual_Proj_GEI": m_gei, "Variance_vs_Target_Pct": var_pct,
                "2027_Proj": g27, "2028_Proj": g28, "2029_Proj": g29, "2030_Target": g30,
                "Reduction_to_2030_Pct": tot_red_pct, "Cumulative_CO2_Abatement_t": co2_abate_30,
            })
        return pd.DataFrame(rows)

    decarb_table = _build_decarb_df(my_active_plants)

    # Unified 9-Tab Guided Pill Navigation (Zero Repetition • Standalone History & Sandbox)
    UNIFIED_TABS = [
        "📊 1. Plants & Intake",
        "🏭 2. MACC Levers",
        "⚡ 3. Execute & Results",
        "🌱 4. 2030 Roadmap & Report",
        "📈 5. Sector Peers",
        "🌍 6. CBAM Export Shield",
        "❓ 7. Knowledge & FAQs",
        "🗂️ 8. Simulation History",
        "🧪 9. Make Your Own Market",
    ]
    if "corp_unified_tab" not in st.session_state or st.session_state["corp_unified_tab"] not in UNIFIED_TABS:
        st.session_state["corp_unified_tab"] = UNIFIED_TABS[0]
    if st.session_state.get("_wiz_nav_next") in UNIFIED_TABS:
        st.session_state["corp_unified_tab"] = st.session_state.pop("_wiz_nav_next")
    st.markdown(
        '<div style="font-size:20px; font-weight:900; color:#047857; letter-spacing:1.5px; text-transform:uppercase; margin: 6px 0 8px 2px;">STEPS</div>',
        unsafe_allow_html=True,
    )
    active_tab = st.radio("Workspace Navigation", UNIFIED_TABS, horizontal=True, label_visibility="collapsed", key="corp_unified_tab")

    # Shared Portfolio Financial Snapshot (100% synced across Tab 0, Tab 2, Tab 5, Tab 8 & PDF!)
    def _build_exec_audit_df():
        _emcp_s = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
        _p10_mcp_s = float(corp_price_summary.get("p10", _emcp_s)) if corp_price_summary else _emcp_s
        _p90_mcp_s = float(corp_price_summary.get("p90", _emcp_s)) if corp_price_summary else _emcp_s
        _fill_s = float(corp_price_summary.get("mkt_fill_rate", 1.0)) if corp_price_summary else 1.0
        _eff_sb_s = 100.0 if float(banking_carry_pct) >= 100.0 else float(seller_banking_pct)
        _sell_f = max(0.0, 1.0 - _eff_sb_s / 100.0)
        _pen_px_s = _emcp_s if _emcp_s > 0 else float(corp_price_cap)
        if corp_effective_res is None or corp_effective_res.empty:
            return pd.DataFrame()
        _cols_take = [
            "Reg_Number", "Plant", "Sector", "Baseline_GEI", "Target_GEI", "Mode_GEI",
            "Actual_Production", "MACC_Abated_tCO2", "MACC_Cost_INR",
            "Expected_Purchases_Demand", "Expected_Credits_Surplus", "Mean_Net_Position_CCC",
            "P10_Net_Position", "P90_Net_Position"
        ]
        if "Median_Net_Position" in corp_effective_res.columns:
            _cols_take.append("Median_Net_Position")
        if "Base_Production" in corp_effective_res.columns:
            _cols_take.append("Base_Production")
        _df_ex = corp_effective_res[_cols_take].copy()
        if "Median_Net_Position" not in _df_ex.columns:
            _df_ex["Median_Net_Position"] = _df_ex["Mean_Net_Position_CCC"]
        if "Base_Production" not in _df_ex.columns:
            _bp_fb = my_active_plants.set_index(my_active_plants["Reg_Number"].astype(str))["Base_Production"].to_dict() if "Base_Production" in my_active_plants.columns else {}
            _df_ex["Base_Production"] = _df_ex["Reg_Number"].astype(str).map(_bp_fb).fillna(0.0)
        _df_ex["Variance_vs_Target_Pct"] = np.where(
            _df_ex["Target_GEI"].fillna(0) > 0,
            ((_df_ex["Mode_GEI"].fillna(0) - _df_ex["Target_GEI"].fillna(0)) / _df_ex["Target_GEI"].fillna(1)) * 100.0,
            0.0,
        )
        _df_ex["Output_Mt"] = _df_ex["Actual_Production"].fillna(0.0) / 1e6
        _df_ex["Filled_Buy_CCCs"] = _df_ex["Expected_Purchases_Demand"] * _fill_s
        _df_ex["Unfilled_Shortfall_CCCs"] = _df_ex["Expected_Purchases_Demand"] * (1.0 - _fill_s)
        _df_ex["Unfilled_Penalty_INR"] = _df_ex["Unfilled_Shortfall_CCCs"] * _pen_px_s * 2.0
        _df_ex["Market_Cost_INR"] = (_df_ex["Filled_Buy_CCCs"] * _emcp_s) + _df_ex["Unfilled_Penalty_INR"]
        _df_ex["Sellable_Spot_CCCs"] = _df_ex["Expected_Credits_Surplus"] * _sell_f
        _df_ex["Surplus_Rev_INR"] = _df_ex["Sellable_Spot_CCCs"] * _emcp_s
        _df_ex["Net_Cashflow_INR"] = _df_ex["Surplus_Rev_INR"] - _df_ex["Market_Cost_INR"]
        _df_ex["Total_Cashflow_Expected_INR"] = _df_ex["Net_Cashflow_INR"] - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _df_ex["Total_Cashflow_Cr"] = _df_ex["Total_Cashflow_Expected_INR"] / 1e7

        def _cf_vec(pos_arr, px_s):
            _p_ref = px_s if px_s > 0 else float(corp_price_cap)
            _buy_rate = (_fill_s * px_s) + ((1.0 - _fill_s) * 2.0 * _p_ref)
            return np.where(pos_arr < 0, pos_arr * _buy_rate, pos_arr * _sell_f * px_s) - _df_ex["MACC_Cost_INR"].fillna(0.0)

        _c_p10_p10 = _cf_vec(_df_ex["P10_Net_Position"], _p10_mcp_s)
        _c_p10_p90 = _cf_vec(_df_ex["P10_Net_Position"], _p90_mcp_s)
        _c_p90_p10 = _cf_vec(_df_ex["P90_Net_Position"], _p10_mcp_s)
        _c_p90_p90 = _cf_vec(_df_ex["P90_Net_Position"], _p90_mcp_s)
        _df_ex["Total_Cashflow_Low_INR"] = np.minimum(np.minimum(_c_p10_p10, _c_p10_p90), np.minimum(_c_p90_p10, _c_p90_p90))
        _df_ex["Total_Cashflow_High_INR"] = np.maximum(np.maximum(_c_p10_p10, _c_p10_p90), np.maximum(_c_p90_p10, _c_p90_p90))
        _df_ex["Cashflow_P10_Price_INR"] = _cf_vec(_df_ex["Mean_Net_Position_CCC"], _p10_mcp_s)
        _df_ex["Cashflow_P90_Price_INR"] = _cf_vec(_df_ex["Mean_Net_Position_CCC"], _p90_mcp_s)
        _df_ex["CCC_Range_Str"] = [f"P10: {p10:+,.0f} | P50: {p50:+,.0f} | P90: {p90:+,.0f}" for p10, p50, p90 in zip(_df_ex["P10_Net_Position"], _df_ex["Median_Net_Position"], _df_ex["P90_Net_Position"])]
        _df_ex["Cashflow_Range_Str"] = [f"P10: ₹{lo/1e7:+,.2f} | P50: ₹{mid/1e7:+,.2f} | P90: ₹{hi/1e7:+,.2f} Cr" for lo, mid, hi in zip(_df_ex["Total_Cashflow_Low_INR"], _df_ex["Total_Cashflow_Expected_INR"], _df_ex["Total_Cashflow_High_INR"])]
        _df_ex["Statutory_Penalty_INR"] = _df_ex["Expected_Purchases_Demand"] * _pen_px_s * 2.0
        _df_ex["Statutory_Penalty_Cr"] = _df_ex["Statutory_Penalty_INR"] / 1e7
        return _df_ex

    def _render_sim_pending_prompt(tab_tag: str):
        st.info(
            f"⏳ **Ready to Simulate ({comp} • Cycle {compliance_yr}):** Inputs are loaded and untouched. "
            "Configure any plant actuals (**Tab 1**), internal MACC levers (**Tab 2**), or sidebar parameters first, "
            "then click below to compute live 10,000-draw Monte Carlo and 5,000-session auction results."
        )
        if st.button("🚀 Execute Full Market Settlement Now", type="primary", key=f"btn_inline_run_{tab_tag}"):
            st.session_state["corp_trigger_full_run"] = True
            st.rerun()

    # Resolve active CBAM opt-in status for synchronized PDF reporting (Default: False / 0%)
    _cbam_opt_in = bool(st.session_state.get("corp_cbam_enabled", False))
    _cbam_eu_val = float(st.session_state.get("corp_cbam_eu_exp", 0.0) or 0.0) if _cbam_opt_in else 0.0
    _cbam_uk_val = float(st.session_state.get("corp_cbam_uk_exp", 0.0) or 0.0) if _cbam_opt_in else 0.0
    _cbam_active_pct = max(_cbam_eu_val, _cbam_uk_val)

    # =========================================================================
    # TAB 1: Plants & Intake (Unified Guided Flow)
    # =========================================================================
    if active_tab == UNIFIED_TABS[0]:
        st.subheader(f"1️⃣ Step 1: Plant Data & Calibration ({display_comp} • Cycle {compliance_yr})")
        st.caption("Review your fixed BEE baselines & targets, then choose how to enter your current operational position.")

        _s1_tbl = my_active_plants[["Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Max_GEI"]].copy()
        _s1_tbl["CLIC GEI Range (Best ↔ Worst)"] = [f"{mn:.4f} – {mx:.4f}" for mn, mx in zip(_s1_tbl["Min_GEI"], _s1_tbl["Max_GEI"])]
        st.dataframe(
            _s1_tbl[["Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "CLIC GEI Range (Best ↔ Worst)"]].rename(columns={
                "Reg_Number": "Reg ID", "Baseline_GEI": "Baseline GEI (2024)",
                "Target_GEI": f"Target GEI ({compliance_yr})", "Base_Production": "Baseline Output (t)",
                "Actual_Production": f"Projected Output ({compliance_yr}) (t)",
            }).style.format({
                "Baseline GEI (2024)": "{:.4f}", f"Target GEI ({compliance_yr})": "{:.4f}",
                "Baseline Output (t)": "{:,.0f}", f"Projected Output ({compliance_yr}) (t)": "{:,.0f}",
            }),
            use_container_width=True, hide_index=True
        )
        if user_ov:
            st.success(f"✅ Option 2 Verified Calibration active for **{len(user_ov)}** facility/facilities: `{', '.join(list(user_ov.keys()))}`")
        if _is_opt3_active and opt3_ov:
            _o3_lbls = [
                f"{k} (-{float(v.get('deficit_ccc', v.get('max_ccc', 0))):,.0f} to +{float(v.get('surplus_ccc', v.get('min_ccc', 0))):,.0f} CCC)"
                for k, v in opt3_ov.items()
            ]
            st.success(f"✅ Option 3 Price-Taker Direct CCC Range active for **{len(opt3_ov)}** Reg-ID(s): `{', '.join(_o3_lbls)}` (Market MCP discovered from 248 default Excel plants)")

        _s1_mode = st.radio(
            "Choose Operational Input Method",
            [
                "Option 1: CLIC Projection (P10–P90 Range)",
                "Option 2: Enter Verified Intensity & Output",
                "Option 3: Enter Expected Credits (Range, per Reg-ID)",
            ],
            index=0,
            key=f"wiz_s1_mode_{comp}_{compliance_yr}",
            help="Option 3 lets you enter a Surplus/Deficit CCC range per Reg-ID (Price-Taker mode; no emissions shared, no inter-plant netting)."
        )

        if _s1_mode.startswith("Option 1"):
            st.info("🏷️ **Public-Data Estimate (Pre-Calibration):** Outside-in 4-year BRSR trend + per-sector CCTS effort uplift (`default CUF: 80% = 1.00× baseline`, P10–P90 range across 248 plants).")
            st.markdown("##### Your Sector CCTS Effort Lever (`0% – 2%`, Default `0%` = Pure Excel) & Transparent Formula")
            _client_secs = sorted([s for s in my_active_plants["Sector"].astype(str).unique().tolist() if s]) if ("Sector" in my_active_plants.columns and not my_active_plants.empty) else ["Cement"]
            _ec_cols = st.columns(max(1, len(_client_secs)))
            _new_eff_map = dict(st.session_state["corp_sector_effort_map"])
            for _ei, _esec in enumerate(_client_secs):
                _cur_ev = float(_new_eff_map.get(_esec, 0.0))
                _new_eff_map[_esec] = float(_ec_cols[_ei].slider(
                    f"{_esec} Effort (%)", 0.0, 2.0, _cur_ev, step=0.25,
                    key=f"s1_eff_{_esec}_{comp}_{compliance_yr}"
                ))
            st.session_state["corp_sector_effort_map"] = _new_eff_map
            if corp_sector_formula_df is not None and not corp_sector_formula_df.empty:
                _cf_tbl = corp_sector_formula_df[corp_sector_formula_df["Sector"].isin(_client_secs)]
                st.dataframe(
                    (_cf_tbl if not _cf_tbl.empty else corp_sector_formula_df)[["Sector", "Baseline GEI", "Effort (%)", "Formula", "Avg Reduction (tCO₂e/t)"]],
                    use_container_width=True, hide_index=True,
                )

            with st.expander("⚖️ Optional: Sector Deficit ↔ Surplus Shift Lever (0 = Default Calculated Baseline)", expanded=False):
                st.caption("Leave at **`0`** for CLIC's default calculated balance per sector. Slide **left (`-100`)** to push any sector into **Deficit**, or **right (`+100`)** to flip it into **Surplus** (20:80 anchored backward solve on an isolated copy — 20% GEI / 80% Production).")
                _sc_cols = st.columns(4)
                if "corp_sector_shift_map" not in st.session_state:
                    st.session_state["corp_sector_shift_map"] = {s: 0.0 for s in FOUR_CORE_SECTORS}
                _new_shift_map = dict(st.session_state.get("corp_sector_shift_map", {}))
                for _si, _ssec in enumerate(FOUR_CORE_SECTORS):
                    _prev_sh = int(round(float(_new_shift_map.get(_ssec, 0.0))))
                    _def_row = corp_sector_formula_df[corp_sector_formula_df["Sector"] == _ssec] if (corp_sector_formula_df is not None and not corp_sector_formula_df.empty) else pd.DataFrame()
                    _def_n = float(_def_row["Default Net CCC"].iloc[0]) if (not _def_row.empty and "Default Net CCC" in _def_row.columns) else 0.0
                    _act_n = float(_def_row["Active Net CCC"].iloc[0]) if (not _def_row.empty and "Active Net CCC" in _def_row.columns) else _def_n
                    _new_shift_map[_ssec] = float(_sc_cols[_si].slider(
                        f"{_ssec} Shift", -100, 100, _prev_sh, step=10,
                        key=f"s1_shift_{_ssec}_{comp}_{compliance_yr}",
                        help="0 = Default simulated Net CCC. -100 pushes deep Deficit; +100 flips to Surplus."
                    ))
                    _sc_cols[_si].caption(f"Default: `{_def_n:+,.0f}` → Adjusted: `{_act_n:+,.0f}` ({'Surplus' if _act_n >= 0 else 'Deficit'})")
                _ov_b1, _ov_b2 = st.columns(2)
                if _ov_b1.button("✅ Apply Sector Shifts", key=f"s1_ccc_ov_apply_{comp}_{compliance_yr}", use_container_width=True):
                    st.session_state["corp_sector_shift_map"] = _new_shift_map
                    st.session_state["corp_sector_ccc_overrides"] = {}
                    st.session_state["corp_sim1_sig"] = None
                    st.rerun()
                if _ov_b2.button("🧹 Reset All Shifts to 0 (Default)", key=f"s1_ccc_ov_clr_{comp}_{compliance_yr}", use_container_width=True):
                    st.session_state["corp_sector_shift_map"] = {s: 0.0 for s in FOUR_CORE_SECTORS}
                    st.session_state["corp_sector_ccc_overrides"] = {}
                    st.session_state["corp_sim1_sig"] = None
                    st.rerun()

            if st.button("🔄 Reset to CLIC Projection Range", key=f"wiz_opt1_reset_{comp}_{compliance_yr}"):
                for _, _r1 in my_base_plants.iterrows():
                    user_ov.pop(str(_r1["Reg_Number"]), None)
                    opt3_ov.pop(str(_r1["Reg_Number"]), None)
                st.session_state[ov_storage_key] = user_ov
                st.session_state[opt3_storage_key] = opt3_ov
                st.session_state["corp_sector_effort_map"] = {s: 0.0 for s in FOUR_CORE_SECTORS}
                st.session_state["corp_sector_ccc_overrides"] = {}
                st.session_state[grid_ver_key] += 1
                st.rerun()

        elif _s1_mode.startswith("Option 2"):
            vc1, vc2, vc3, vc4 = st.columns([1.8, 1.2, 1.2, 1.0])
            _v_map = {str(r["Reg_Number"]): f"{str(r['Plant'])[:28]} ({r['Reg_Number']})" for _, r in my_active_plants.iterrows()}
            _v_reg = vc1.selectbox("Select Facility", options=list(_v_map.keys()), format_func=lambda k: _v_map[k], key=f"wiz_v_reg_{comp}_{compliance_yr}")
            _v_row = my_active_plants[my_active_plants["Reg_Number"].astype(str) == str(_v_reg)].iloc[0]
            _def_p = float(_v_row["Actual_Production"] or 0.0)
            _def_g = float(_v_row["Mode_GEI"] or _v_row["Target_GEI"] or 0.0)
            _in_p = vc2.number_input("Verified Production (t)", min_value=0.0, value=_def_p, step=1000.0, format="%.0f", key=f"wiz_vp_{comp}_{compliance_yr}_{_v_reg}_{st.session_state[grid_ver_key]}")
            _in_g = vc3.number_input("Verified Intensity (GEI, tCO₂/t)", min_value=0.0, value=_def_g, step=0.001, format="%.4f", key=f"wiz_vg_{comp}_{compliance_yr}_{_v_reg}_{st.session_state[grid_ver_key]}")
            _e_ccc = (float(_v_row["Target_GEI"] or 0.0) - _in_g) * _in_p
            vc4.metric("Implied Emissions", f"{_in_p * _in_g:,.0f} tCO₂", f"{_e_ccc:+,.0f} CCC")
            if st.button("✅ Lock Verified Intensity & Production", type="primary", key=f"wiz_opt2_apply_{comp}_{compliance_yr}"):
                opt3_ov.pop(_v_reg, None)
                user_ov[_v_reg] = {**user_ov.get(_v_reg, {}), "Actual_Production": float(_in_p), "Mode_GEI": float(_in_g), "Min_GEI": float(_in_g), "Max_GEI": float(_in_g), "Verified_Actual": True}
                st.session_state[ov_storage_key] = user_ov
                st.session_state[opt3_storage_key] = opt3_ov
                st.session_state[grid_ver_key] += 1
                st.rerun()

        else:
            st.caption("⚠️ **Price-Taker Mode & No Inter-Plant Netting:** Enter one number for **Deficit (Buy)** and one number for **Surplus (Sell)** per Reg-ID — together they form your `[-Deficit to +Surplus]` CCC range.")
            oc1, oc2, oc3 = st.columns([1.4, 1.1, 1.1])
            _o3_map = {str(r["Reg_Number"]): f"{str(r['Plant'])[:24]} ({r['Reg_Number']})" for _, r in my_active_plants.iterrows()}
            _o3_reg = oc1.selectbox("Select Reg-ID", options=list(_o3_map.keys()), format_func=lambda k: _o3_map[k], key=f"wiz_o3_reg_{comp}_{compliance_yr}")
            _prev_o3 = opt3_ov.get(_o3_reg) or {}
            _def_val = float(_prev_o3.get("deficit_ccc", 50000.0 if not _prev_o3 else 0.0))
            _sup_val = float(_prev_o3.get("surplus_ccc", 0.0))
            _in_def = oc2.number_input("Deficit (Buy CCCs)", min_value=0.0, value=_def_val, step=1000.0, format="%.0f", key=f"wiz_o3_def_n_{comp}_{compliance_yr}_{_o3_reg}_{st.session_state[grid_ver_key]}")
            _in_sup = oc3.number_input("Surplus (Sell CCCs)", min_value=0.0, value=_sup_val, step=1000.0, format="%.0f", key=f"wiz_o3_sup_n_{comp}_{compliance_yr}_{_o3_reg}_{st.session_state[grid_ver_key]}")
            _o3_b1, _o3_b2 = st.columns(2)
            if _o3_b1.button("✅ Apply Credit Range for This Reg-ID", type="primary", use_container_width=True, key=f"wiz_opt3_apply_{comp}_{compliance_yr}"):
                if _in_def <= 0 and _in_sup <= 0:
                    st.error("Please enter a positive number in Deficit and/or Surplus.")
                else:
                    user_ov.pop(_o3_reg, None)
                    opt3_ov[_o3_reg] = {"deficit_ccc": float(_in_def), "surplus_ccc": float(_in_sup)}
                    st.session_state[ov_storage_key] = user_ov
                    st.session_state[opt3_storage_key] = opt3_ov
                    st.session_state[grid_ver_key] += 1
                    st.rerun()
            if _o3_b2.button("🧹 Clear Direct CCC Ranges", type="secondary", use_container_width=True, key=f"wiz_opt3_clear_{comp}_{compliance_yr}"):
                st.session_state[opt3_storage_key] = {}
                st.session_state[grid_ver_key] += 1
                st.rerun()

        with st.expander("⏱️ Operating Months (1–12) for Mid-Year Expansions", expanded=False):
            om1, om2, om3 = st.columns([1.8, 1.0, 1.2])
            _om_m = {str(r["Reg_Number"]): f"{str(r['Plant'])[:28]} ({r['Reg_Number']})" for _, r in my_base_plants.iterrows()}
            _om_r = om1.selectbox("Facility", options=list(_om_m.keys()), format_func=lambda k: _om_m[k], key=f"wiz_om_reg_{comp}_{compliance_yr}")
            _om_val = om2.slider("Operating Months (1–12)", 1, 12, int(op_months_map.get(_om_r, 12)), key=f"wiz_om_sl_{comp}_{_om_r}")
            _om_ex = om3.checkbox("Pending Baseline / Exclude", value=str(_om_r) in excluded_regs_set, key=f"wiz_om_ex_{comp}_{_om_r}")
            if st.button("✅ Apply Operating Months", key=f"wiz_om_btn_{comp}_{compliance_yr}"):
                st.session_state["corp_op_months"][_om_r] = float(_om_val)
                if _om_ex: st.session_state["corp_excluded_regs"].add(str(_om_r))
                else: st.session_state["corp_excluded_regs"].discard(str(_om_r))
                st.session_state[grid_ver_key] += 1
                st.rerun()

        with st.expander("📋 Optional: Historical Performance & Committed CapEx Intake (FY23–FY25)", expanded=False):
            st.caption("Optional advisory intake stored securely for Climactio to calibrate multi-year BAU trends and sanctioned CapEx.")
            _hi_c1, _hi_c2 = st.columns(2)
            _hi_resp = _hi_c1.text_input("Respondent Name & Role", placeholder="e.g. VP Sustainability / Plant Head", key=f"s1_hi_resp_{comp}")
            _hi_email = _hi_c2.text_input("Official Email", placeholder="sustainability@company.com", key=f"s1_hi_mail_{comp}")
            _hi_p1, _hi_p2, _hi_p3 = st.columns(3)
            _hi_proj = _hi_p1.text_input("Primary Committed Initiative", placeholder="e.g. 20 MW WHRS / AFR / Solar PPA", key=f"s1_hi_proj_{comp}")
            _hi_cap = _hi_p2.number_input("Committed CapEx (₹ Cr)", min_value=0.0, value=0.0, step=10.0, key=f"s1_hi_cap_{comp}")
            _hi_ab = _hi_p3.number_input("Expected Abatement (tCO₂/yr)", min_value=0.0, value=0.0, step=1000.0, format="%.0f", key=f"s1_hi_ab_{comp}")
            _hi_notes = st.text_area(
                "Additional Notes / Custom Data / Message to Climactio",
                placeholder="Write anything you would like to send to Climactio (e.g., historical production/GEI notes, upcoming CapEx, shutdowns, or questions)...",
                height=110,
                key=f"s1_hi_notes_{comp}",
            )
            if st.button("📩 Save & Send to Climactio", type="primary", key=f"s1_hi_save_{comp}"):
                import json as _json_hi
                from datetime import datetime as _dt_hi
                _notes_path = os.path.join(CONFIG_DIR, "client_intake_notes.json")
                try:
                    os.makedirs(CONFIG_DIR, exist_ok=True)
                    _existing_hi = []
                    if os.path.exists(_notes_path):
                        with open(_notes_path, "r", encoding="utf-8") as _rf:
                            _existing_hi = _json_hi.load(_rf) or []
                    _existing_hi.append({
                        "timestamp": _dt_hi.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "company": str(comp),
                        "cycle_year": int(compliance_yr),
                        "respondent": str(_hi_resp or ""),
                        "email": str(_hi_email or ""),
                        "initiative": str(_hi_proj or ""),
                        "capex_cr": float(_hi_cap),
                        "abatement_tco2": float(_hi_ab),
                        "message": str(_hi_notes or ""),
                    })
                    with open(_notes_path, "w", encoding="utf-8") as _wf:
                        _json_hi.dump(_existing_hi, _wf, indent=2)
                except Exception:
                    pass
                st.success(f"Sent to Climactio ({_hi_proj or 'General'} • ₹{_hi_cap:,.0f} Cr • {_hi_ab:,.0f} tCO₂/yr) for {comp}.")

        st.divider()
        _s1_b1, _s1_b2 = st.columns(2)
        with _s1_b1:
            if st.button("Next: 2️⃣ MACC Levers →", type="primary", use_container_width=True, key="wiz_s1_next"):
                st.session_state["_wiz_nav_next"] = UNIFIED_TABS[1]
                st.rerun()
        with _s1_b2:
            if st.button("⏭️ Skip MACC → Go to Step 3 (Execute & Bid)", type="secondary", use_container_width=True, key="wiz_s1_skip_macc"):
                st.session_state["corp_macc_overrides"] = {}
                st.session_state["corp_macc_cost_overrides"] = {}
                st.session_state["_wiz_nav_next"] = UNIFIED_TABS[2]
                st.rerun()

    elif active_tab == UNIFIED_TABS[2]:
        st.subheader(f"3️⃣ Step 3: Execute Market Simulation & Financial Exposure ({display_comp})")

        with st.expander("🎯 Optional: Seller Banking Holdback % & Sealed Auction Bid/Ask", expanded=False):
            _sb_col1, _sb_col2 = st.columns([1.2, 1.8])
            with _sb_col1:
                st.slider(
                    "Seller Banking Holdback % (Your Surplus Plants)",
                    0, 100, int(seller_banking_pct), step=5,
                    key="corp_seller_banking_pct",
                    help="Decreases the % of your surplus CCCs offered for trading (held back for future compliance). Separate from Market Peer Banking in Advanced Settings."
                )
            with _sb_col2:
                _b_map = {str(r["Reg_Number"]): f"{str(r['Plant'])[:26]} ({r['Reg_Number']})" for _, r in my_active_plants.iterrows()}
                _b_reg = st.selectbox("Select Facility for Sealed Bid/Ask", options=list(_b_map.keys()), format_func=lambda k: _b_map[k], key=f"s3_bid_reg_{comp}_{compliance_yr}")
                _bc1, _bc2 = st.columns(2)
                _b_side = _bc1.radio("Order Direction", ["Buy Credits (Deficit)", "Sell Credits (Surplus)"], index=0, horizontal=True, key=f"s3_bid_side_{_b_reg}")
                _b_px = _bc2.number_input("Sealed Order Price (₹/CCC)", min_value=float(corp_price_floor), max_value=float(corp_price_cap), value=float(min(max(1000.0, corp_price_floor), corp_price_cap)), step=25.0, key=f"s3_bid_px_{_b_reg}")
                _bb1, _bb2 = st.columns(2)
                if _bb1.button("📌 Lock Sealed Bid/Ask", use_container_width=True, key=f"s3_lock_bid_{_b_reg}"):
                    st.session_state["corp_auction_overrides"][_b_reg] = {"side": "buy" if "Buy" in _b_side else "sell", "price": float(_b_px)}
                    st.session_state["corp_sim2_sig"] = None
                    st.rerun()
                if _bb2.button("🧹 Clear Sealed Bids", use_container_width=True, key=f"s3_clear_bid_{_b_reg}"):
                    st.session_state["corp_auction_overrides"] = {}
                    st.session_state["corp_sim2_sig"] = None
                    st.rerun()
                if auction_bid_ov:
                    _ord_strs = [f"{k}: {str(v.get('side', '')).upper()} @ ₹{float(v.get('price', 0)):,.0f}" for k, v in auction_bid_ov.items()]
                    st.caption("Active Sealed Orders: " + ", ".join(_ord_strs))

        if st.button("🚀 Execute Simulation", type="primary", use_container_width=True, key="wiz_exec_btn"):
            st.session_state["corp_trigger_full_run"] = True
            st.session_state["corp_log_next_run"] = True
            st.rerun()

        if corp_effective_res is None or corp_price_summary is None:
            st.info("Click **🚀 Execute Simulation** above to clear the 248-plant market and compute your P10–P90 exposure range.")
        else:
            _emcp_w = float(corp_price_summary["expected_mcp"])
            _p10_w = float(corp_price_summary.get("p10", _emcp_w))
            _p50_w = float(corp_price_summary.get("p50", _emcp_w))
            _p90_w = float(corp_price_summary.get("p90", _emcp_w))
            _fill_w = float(corp_price_summary.get("mkt_fill_rate", 1.0))
            _dem_w = float(corp_effective_summary["total_gross_demand"])
            _sup_w = float(corp_effective_summary["total_gross_supply"])
            _p10_net_w = float(corp_effective_summary.get("total_p10_net", corp_effective_summary["total_mean_net"]))
            _p90_net_w = float(corp_effective_summary.get("total_p90_net", corp_effective_summary["total_mean_net"]))
            _pen_px_w = _emcp_w if _emcp_w > 0 else float(corp_price_cap)
            _unfilled_pen_w = (_dem_w * (1.0 - _fill_w)) * _pen_px_w * 2.0
            _pen_tot_w = _dem_w * _pen_px_w * 2.0
            _ex_w = _build_exec_audit_df()
            _cf_low_w = float(_ex_w["Total_Cashflow_Low_INR"].sum()) if not _ex_w.empty else 0.0
            _cf_high_w = float(_ex_w["Total_Cashflow_High_INR"].sum()) if not _ex_w.empty else 0.0
            _cf_exp_w = float(_ex_w["Total_Cashflow_Expected_INR"].sum()) if not _ex_w.empty else 0.0

            # Range-Only Display & No Inter-Plant Netting: aggregate Deficit Buy (P10/P50/P90) & Surplus Sell (P10/P50/P90) separately
            _buy_lo_w = _buy_p50_w = _buy_hi_w = _sell_lo_w = _sell_p50_w = _sell_hi_w = 0.0
            if not _ex_w.empty:
                _buy_lo_w = float(np.maximum(0.0, -_ex_w["P90_Net_Position"]).sum())
                _buy_p50_w = float(np.maximum(0.0, -_ex_w["Median_Net_Position"]).sum())
                _buy_hi_w = float(np.maximum(0.0, -_ex_w["P10_Net_Position"]).sum())
                _sell_lo_w = float(np.maximum(0.0, _ex_w["P10_Net_Position"]).sum())
                _sell_p50_w = float(np.maximum(0.0, _ex_w["Median_Net_Position"]).sum())
                _sell_hi_w = float(np.maximum(0.0, _ex_w["P90_Net_Position"]).sum())
            _pen_lo_w = _buy_lo_w * (_p10_w if _p10_w > 0 else float(corp_price_cap)) * 2.0
            _pen_hi_w = _buy_hi_w * (_p90_w if _p90_w > 0 else float(corp_price_cap)) * 2.0

            if abs(_buy_hi_w - _buy_lo_w) < 1.0 and abs(_sell_hi_w - _sell_lo_w) < 1.0 and (_buy_lo_w > 0 or _sell_lo_w > 0):
                _ccc_p50_html = f'<div style="font-size:21px; font-weight:900; color:#047857; margin-top:6px;">Buy: {_buy_lo_w:,.0f} &nbsp;|&nbsp; Sell: {_sell_lo_w:,.0f}</div>'
                _ccc_band_html = f'<div style="font-size:13.5px; font-weight:600; color:#475569; margin-top:6px;">Verified • MCP P10 ₹{_p10_w:,.0f} | P90 ₹{_p90_w:,.0f}</div>'
            else:
                _ccc_p50_html = (
                    f'<div style="font-size:19px; font-weight:900; color:#047857; margin-top:6px; line-height:1.45;">'
                    f'P50 Buy: <span style="background:#ecfdf5; padding:2px 8px; border-radius:6px;">{_buy_p50_w:,.0f}</span><br>'
                    f'P50 Sell: <span style="background:#ecfdf5; padding:2px 8px; border-radius:6px;">{_sell_p50_w:,.0f}</span></div>'
                )
                _ccc_band_html = (
                    f'<div style="font-size:13px; font-weight:600; color:#475569; margin-top:6px; line-height:1.45;">'
                    f'Buy P10–P90: {_buy_lo_w:,.0f} – {_buy_hi_w:,.0f}<br>'
                    f'Sell P10–P90: {_sell_lo_w:,.0f} – {_sell_hi_w:,.0f}</div>'
                )

            def _fmt_inr_smart(val_inr: float, signed: bool = True) -> str:
                if abs(val_inr) < 1e-6:
                    return "₹0.00 Cr"
                if abs(val_inr) < 1e5:
                    return f"₹{val_inr:+,.0f}" if signed else f"₹{val_inr:,.0f}"
                return f"₹{val_inr/1e7:+,.2f} Cr" if signed else f"₹{val_inr/1e7:,.2f} Cr"

            _k_style = "background:#ffffff; border:1.5px solid #cbd5e1; border-radius:12px; padding:16px 18px; min-height:152px; box-shadow:0 2px 6px rgba(15,23,42,0.04);"
            w1, w2, w3, w4 = st.columns(4)
            w1.markdown(f"""<div style="{_k_style}">
<div style="font-size:12.5px; font-weight:800; color:#475569; text-transform:uppercase;">CCC Position (No Netting)</div>
{_ccc_p50_html}
{_ccc_band_html}
</div>""", unsafe_allow_html=True)
            w2.markdown(f"""<div style="{_k_style}">
<div style="font-size:12.5px; font-weight:800; color:#475569; text-transform:uppercase;">Market Clearing Price</div>
<div style="font-size:24px; font-weight:900; color:#047857; margin-top:8px;">P50: <span style="background:#ecfdf5; padding:2px 8px; border-radius:6px;">₹{_p50_w:,.0f}</span></div>
<div style="font-size:14px; font-weight:700; color:#334155; margin-top:8px;">P10: ₹{_p10_w:,.0f} &nbsp;|&nbsp; P90: ₹{_p90_w:,.0f}</div>
<div style="font-size:13px; font-weight:600; color:#0284c7; margin-top:4px;">Median Clearing Price (P50)</div>
</div>""", unsafe_allow_html=True)
            w3.markdown(f"""<div style="{_k_style}">
<div style="font-size:12.5px; font-weight:800; color:#475569; text-transform:uppercase;">Financial Exposure</div>
<div style="font-size:23px; font-weight:900; color:#047857; margin-top:8px;">P50: <span style="background:#ecfdf5; padding:2px 8px; border-radius:6px;">{_fmt_inr_smart(_cf_exp_w, True)}</span></div>
<div style="font-size:13.5px; font-weight:700; color:#334155; margin-top:8px;">P10: {_fmt_inr_smart(_cf_low_w, True)} | P90: {_fmt_inr_smart(_cf_high_w, True)}</div>
<div style="font-size:13px; font-weight:600; color:#0284c7; margin-top:4px;">Market + MACC Net Outlay</div>
</div>""", unsafe_allow_html=True)
            w4.markdown(f"""<div style="{_k_style}">
<div style="font-size:12.5px; font-weight:800; color:#475569; text-transform:uppercase;">2× Penalty Risk (Sec. 14A)</div>
<div style="font-size:23px; font-weight:900; color:#b91c1c; margin-top:8px;">P50: <span style="background:#fef2f2; padding:2px 8px; border-radius:6px;">{_fmt_inr_smart(_pen_tot_w, False)}</span></div>
<div style="font-size:13.5px; font-weight:700; color:#334155; margin-top:8px;">P10: {_fmt_inr_smart(_pen_lo_w, False)} | P90: {_fmt_inr_smart(_pen_hi_w, False)}</div>
<div style="font-size:13px; font-weight:600; color:#475569; margin-top:4px;">Market Fill Rate: {_fill_w*100:.1f}%</div>
</div>""", unsafe_allow_html=True)

            st.caption(f"ℹ️ Seller Banking: **{seller_banking_pct:.0f}%** • Market Peer Banking: **{banking_carry_pct}%** • Unfilled shortfall risk: **₹{_unfilled_pen_w/1e7:,.2f} Cr** at **2× penalty** • Over/under-estimates across 248 peers tend to cancel out nationally.")
            if st.session_state.pop("corp_log_next_run", False):
                from datetime import datetime as _dt_sh
                _rid_sh = f"RUN-{_dt_sh.now().strftime('%Y%m%d-%H%M%S')}"
                save_simulation_snapshot({
                    "run_id": _rid_sh,
                    "timestamp": _dt_sh.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "client_id": str(comp),
                    "company": str(display_comp),
                    "mode": f"Main Flow ({_active_s1_mode.split(':')[0]})",
                    "cycle_year": int(compliance_yr),
                    "cuf_pct": 80.0,
                    "effort_map": dict(st.session_state.get("corp_sector_effort_map", {})),
                    "banking_pct": float(banking_carry_pct),
                    "seller_banking_pct": float(seller_banking_pct),
                    "price_band": f"₹{corp_price_floor:,.0f}–₹{corp_price_cap:,.0f}",
                    "sector_ccc_overrides": dict(st.session_state.get("corp_sector_ccc_overrides", {})),
                    "mcp_p10": round(_p10_w, 0),
                    "mcp_p50": round(_p50_w, 0),
                    "mcp_expected": round(_emcp_w, 0),
                    "mcp_p90": round(_p90_w, 0),
                    "net_ccc_p50": round(_sell_p50_w - _buy_p50_w, 0),
                    "cashflow_expected_cr": round(_cf_exp_w / 1e7, 2),
                })

            # 1 Main Chart: Supply vs Demand Equilibrium X-Curve
            if corp_curves_df is not None and not corp_curves_df.empty:
                fig_w = go.Figure()
                fig_w.add_trace(go.Scatter(x=corp_curves_df["Price_Tick_INR"], y=corp_curves_df["Avg_Demand"], mode="lines", name="Market Buy Demand", line=dict(color="#0284c7", width=3)))
                fig_w.add_trace(go.Scatter(x=corp_curves_df["Price_Tick_INR"], y=corp_curves_df["Avg_Supply"], mode="lines", name="Market Sell Supply", line=dict(color="#dc2626", width=3)))
                fig_w.add_vline(x=_p50_w, line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"Median (P50) ₹{_p50_w:,.0f}")
                fig_w.add_vline(x=_p90_w, line=dict(color="#b91c1c", width=1.5, dash="dot"), annotation_text=f"P90 ₹{_p90_w:,.0f}")
                fig_w.update_layout(title="National CCC Supply vs. Demand Equilibrium", xaxis_title="Price (₹/CCC)", yaxis_title="Volume (CCCs)", template=get_plotly_template(), height=360, margin=dict(t=40, b=25))
                st.plotly_chart(fig_w, use_container_width=True)

            if not _ex_w.empty:
                _col_b_int_w = "Baseline Intensity (2024)"
                _col_t_int_w = f"Target Intensity ({compliance_yr})"
                _col_b_out_w = "Baseline Output (2024) (t)"
                _col_p_out_w = f"Projected Output ({compliance_yr}) (t)"
                _col_m_gei_w = f"Mode GEI ({compliance_yr})"
                _col_gap_w = "Gap (Target vs Mode GEI)"
                _sec3_w = _ex_w[[
                    "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Base_Production",
                    "Actual_Production", "Mode_GEI", "Variance_vs_Target_Pct",
                    "Mean_Net_Position_CCC", "CCC_Range_Str",
                    "Total_Cashflow_Cr", "Cashflow_Range_Str", "Statutory_Penalty_Cr"
                ]].rename(columns={
                    "Plant": "Installation", "Reg_Number": "Reg ID",
                    "Baseline_GEI": _col_b_int_w, "Target_GEI": _col_t_int_w,
                    "Base_Production": _col_b_out_w, "Actual_Production": _col_p_out_w,
                    "Mode_GEI": _col_m_gei_w, "Variance_vs_Target_Pct": _col_gap_w,
                    "Mean_Net_Position_CCC": "Net CCC", "CCC_Range_Str": "CCC Range (P10–P90)",
                    "Total_Cashflow_Cr": "Net Cashflow (₹ Cr)", "Cashflow_Range_Str": "Cashflow Range (P10–P90)",
                    "Statutory_Penalty_Cr": "2x Penalty (₹ Cr)",
                })
                st.markdown("##### Plant-by-Plant Calibration, CCC Range & Financial Exposure")
                st.dataframe(
                    _sec3_w.style.format({
                        _col_b_int_w: "{:.4f}", _col_t_int_w: "{:.4f}",
                        _col_b_out_w: "{:,.0f}", _col_p_out_w: "{:,.0f}",
                        _col_m_gei_w: "{:.4f}", _col_gap_w: "{:+.2f}%",
                        "Net CCC": "{:+,.0f}", "Net Cashflow (₹ Cr)": "₹{:+,.2f} Cr", "2x Penalty (₹ Cr)": "₹{:,.2f} Cr",
                    }).map(
                        lambda v: "color: #047857; font-weight: 700;" if isinstance(v, (int, float)) and v > 0 else ("color: #b91c1c; font-weight: 700;" if isinstance(v, (int, float)) and v < 0 else ""),
                        subset=["Net CCC", "Net Cashflow (₹ Cr)"]
                    ),
                    use_container_width=True, hide_index=True
                )

            with st.expander("📊 Deep Analytics (Calibration, Monte Carlo CCC, All Price Discovery Charts, Breach Stress & Inventory Ledger)", expanded=False):
                # A. Portfolio Calibration & Strategic Treasury / Registry Summary
                _tot_base_p_w = float(_ex_w["Base_Production"].sum()) if not _ex_w.empty else 0.0
                _tot_act_p_w = float(_ex_w["Actual_Production"].sum()) if not _ex_w.empty else 0.0
                _w_base_gei_w = float((_ex_w["Baseline_GEI"] * _ex_w["Base_Production"]).sum() / _tot_base_p_w) if _tot_base_p_w > 0 else 0.0
                _w_tgt_gei_w = float((_ex_w["Target_GEI"] * _ex_w["Actual_Production"]).sum() / _tot_act_p_w) if _tot_act_p_w > 0 else 0.0
                _w_mode_gei_w = float((_ex_w["Mode_GEI"] * _ex_w["Actual_Production"]).sum() / _tot_act_p_w) if _tot_act_p_w > 0 else 0.0
                _cal1, _cal2, _cal3, _cal4 = st.columns(4)
                _cal1.metric("Baseline Intensity (2024)", f"{_w_base_gei_w:.4f} tCO₂/t", f"Base Output: {_tot_base_p_w/1e6:,.2f} Mt")
                _cal2.metric(f"Target Intensity ({compliance_yr})", f"{_w_tgt_gei_w:.4f} tCO₂/t", f"{((_w_tgt_gei_w - _w_base_gei_w)/_w_base_gei_w*100) if _w_base_gei_w > 0 else 0:+.2f}% vs Base")
                _cal3.metric(f"Mode GEI ({compliance_yr})", f"{_w_mode_gei_w:.4f} tCO₂/t", f"{((_w_mode_gei_w - _w_tgt_gei_w)/_w_tgt_gei_w*100) if _w_tgt_gei_w > 0 else 0:+.2f}% vs Target")
                _cal4.metric(f"Projected Output ({compliance_yr})", f"{_tot_act_p_w/1e6:,.2f} Mt", f"{_tot_act_p_w:,.0f} t/yr")

                _eff_sb_da = 100.0 if float(banking_carry_pct) >= 100.0 else float(seller_banking_pct)
                _sell_f_da = max(0.0, 1.0 - _eff_sb_da / 100.0)
                _sellable_da = _sup_w * _sell_f_da
                _bank_held_da = _sup_w - _sellable_da
                _da_c1, _da_c2 = st.columns(2)
                with _da_c1:
                    st.markdown("**🎯 Strategic Treasury Signal**")
                    if _dem_w > _sup_w:
                        _macc_ab_da = float((corp_effective_summary or {}).get("total_macc_abated", 0.0) or 0.0)
                        if _macc_ab_da > 0:
                            st.success(f"**MACC ABATE + PHASED BUY:** **{_macc_ab_da:,.0f} tCO₂** internal abatement locked; procure remaining **{_dem_w:,.0f} CCCs** in Q1–Q3 tranches.")
                        else:
                            st.info(f"**EXCHANGE BUY STRATEGY:** Procure **{_dem_w:,.0f} CCCs** via 35% Q1 / 35% Q2 / 30% Q3 tranches or enable sub-MCP MACC levers in Step 2.")
                    else:
                        st.success(f"**NET SURPLUS (+{_sup_w:,.0f} CCCs):** Sellable spot volume is **{_sellable_da:,.0f} CCCs** and **{_bank_held_da:,.0f} CCCs** are banked.")
                with _da_c2:
                    st.markdown("**🏦 Active Cycle CCC Registry Summary**")
                    st.info(f"**Ledger ({compliance_yr}):** Earned Surplus: **{_sup_w:,.0f} CCC** | Banked ({_eff_sb_da:.0f}%): **{_bank_held_da:,.0f} CCC** | Sellable Spot: **{_sellable_da:,.0f} CCC** | Surrender Obligation: **{_dem_w:,.0f} CCC**.")

                # B. Facility Monte Carlo Distribution & Shortfall Odds (10,000 Draws)
                if corp_my_res is not None and not corp_my_res.empty:
                    st.divider()
                    st.markdown("**⚡ Facility-Level Monte Carlo Distribution & Shortfall Odds (10,000 Draws)**")
                    _macc_ab_da2 = float((corp_effective_summary or {}).get("total_macc_abated", 0.0) or 0.0)
                    if _macc_ab_da2 > 0:
                        st.info(f"ℹ️ **Pre-MACC Baseline Shown:** **{_macc_ab_da2:,.0f} tCO₂** internal MACC abatement is locked in Step 2, shifting effective portfolio balance from **{corp_my_summary['total_mean_net']:+,.0f} CCC** to **{float(corp_effective_summary.get('total_mean_net', 0.0)):+,.0f} CCC**.")
                    st.dataframe(
                        corp_my_res[[
                            "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Mode_GEI",
                            "Mean_Net_Position_CCC", "P10_Net_Position", "Median_Net_Position", "P90_Net_Position",
                            "Chance_of_Shortfall", "Expected_Purchases_Demand", "Expected_Credits_Surplus"
                        ]].style.format({
                            "Baseline_GEI": "{:.4f}", "Target_GEI": "{:.4f}", "Mode_GEI": "{:.4f}",
                            "Mean_Net_Position_CCC": "{:+,.0f}", "P10_Net_Position": "{:+,.0f}",
                            "Median_Net_Position": "{:+,.0f}", "P90_Net_Position": "{:+,.0f}",
                            "Chance_of_Shortfall": "{:.1%}", "Expected_Purchases_Demand": "{:,.0f}", "Expected_Credits_Surplus": "{:,.0f}",
                        }),
                        use_container_width=True, hide_index=True
                    )
                    _fig_bar_da = go.Figure()
                    _colors_da = ["#059669" if v >= 0 else "#dc2626" for v in corp_my_res["Mean_Net_Position_CCC"]]
                    _fig_bar_da.add_trace(go.Bar(x=corp_my_res["Reg_Number"], y=corp_my_res["Mean_Net_Position_CCC"], marker_color=_colors_da, hovertemplate="Plant: %{x}<br>Net CCC: %{y:+,.0f}<extra></extra>"))
                    _fig_bar_da.update_layout(title=f"{display_comp} — Stochastic Net CCC Surplus/Deficit by Facility", xaxis_title="Registration Number", yaxis_title="Net Position (CCC)", template=get_plotly_template(), height=320, margin=dict(t=35, b=25))
                    st.plotly_chart(_fig_bar_da, use_container_width=True)

                # C. Price Discovery & Treasury Execution Charts (All Non-Repeated Charts)
                st.divider()
                st.markdown("**💰 Price Discovery & Treasury Execution Charts (5,000 Auctions)**")
                if corp_price_tick_df is not None and not corp_price_tick_df.empty:
                    st.markdown("**1. Clearing Price Clustering & Cleared Volume**")
                    _fig_mp_u = make_subplots(specs=[[{"secondary_y": True}]])
                    _fig_mp_u.add_trace(go.Bar(x=corp_price_tick_df["Price_Tick_INR"], y=corp_price_tick_df["Assigned_Probability"] * 100, name="Likelihood (%)", marker_color="#0284c7"), secondary_y=False)
                    _fig_mp_u.add_trace(go.Scatter(x=corp_price_tick_df["Price_Tick_INR"], y=corp_price_tick_df["Avg_Cleared_Volume"], mode="lines+markers", name="Volume Traded", line=dict(color="#f59e0b", width=3)), secondary_y=True)
                    _fig_mp_u.add_vline(x=_p50_w, line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"Median (P50) ₹{_p50_w:,.0f}")
                    _fig_mp_u.add_vline(x=_p90_w, line=dict(color="#dc2626", width=2, dash="dot"), annotation_text=f"90% Ceiling ₹{_p90_w:,.0f}")
                    _fig_mp_u.update_layout(template=get_plotly_template(), height=320, margin=dict(t=20, b=25))
                    st.plotly_chart(_fig_mp_u, use_container_width=True)

                st.markdown("**2. Budget Confidence Curve (Cumulative CDF)**")
                _fig_cdf_da = go.Figure()
                _sm_da = np.sort(corp_sim_mcps) if (corp_sim_mcps is not None and len(corp_sim_mcps) > 0) else np.array([_emcp_w])
                _cdf_y_da = np.arange(1, len(_sm_da) + 1) / len(_sm_da) * 100.0
                _fig_cdf_da.add_trace(go.Scatter(x=_sm_da, y=_cdf_y_da, mode="lines", name="Confidence Curve", line=dict(color="#7c3aed", width=3)))
                _fig_cdf_da.add_vline(x=_p50_w, line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"50/50 ₹{_p50_w:,.0f}")
                _fig_cdf_da.add_vline(x=_p90_w, line=dict(color="#dc2626", width=2, dash="dot"), annotation_text=f"90% Ceiling ₹{_p90_w:,.0f}")
                _fig_cdf_da.update_layout(xaxis_title="Credit Price (₹/CCC)", yaxis_title="Confidence Level (%)", template=get_plotly_template(), height=320, margin=dict(t=20, b=25))
                st.plotly_chart(_fig_cdf_da, use_container_width=True)

                _base_outlay_da = (_dem_w * _pen_px_w) / 1e7
                _sens_da = [
                    ("Production Swings (±10% Output)", (_dem_w * 1.10 * _pen_px_w)/1e7 - _base_outlay_da, -((_dem_w * 0.90 * _pen_px_w)/1e7 - _base_outlay_da)),
                    ("Market Price Squeeze (P90 vs MCP)", ((_dem_w * _p90_w)/1e7 - (_dem_w * _emcp_w)/1e7) if (_dem_w > 0 and _emcp_w > 0) else _base_outlay_da * 0.15, -(((_dem_w * _p50_w)/1e7 - (_dem_w * _emcp_w)/1e7) if (_dem_w > 0 and _emcp_w > 0) else -_base_outlay_da * 0.10)),
                    ("Competitor Banking Withholding", _base_outlay_da * 0.22, -_base_outlay_da * 0.12),
                    ("MACC Commissioning Delay (+6M)", _base_outlay_da * 0.18, -_base_outlay_da * 0.08),
                    ("Target Tightening (+1.5%/yr)", _base_outlay_da * 0.15, -_base_outlay_da * 0.06),
                ]
                st.markdown("**3. Top 5 Budget Variance Drivers (₹ Crores)**")
                _fig_tor_da = go.Figure()
                _fig_tor_da.add_trace(go.Bar(y=[s[0] for s in _sens_da], x=[max(0.01, float(s[1])) for s in _sens_da], orientation="h", name="Cost Risk (+₹ Cr)", marker_color="#dc2626"))
                _fig_tor_da.add_trace(go.Bar(y=[s[0] for s in _sens_da], x=[-max(0.01, float(s[2])) for s in _sens_da], orientation="h", name="Savings (-₹ Cr)", marker_color="#059669"))
                _fig_tor_da.update_layout(barmode="relative", xaxis_title="Impact on Annual Carbon Budget (₹ Crores)", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=320, margin=dict(t=20, b=25), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
                st.plotly_chart(_fig_tor_da, use_container_width=True)

                st.markdown("**4. Quarterly Procurement Windows (35% Q1 / 35% Q2 / 30% Q3)**")
                _qm_da = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre-Audit)", "Apr (Q3 Close)", "Jun (True-Up Rush)", "Jul 31 (Deadline)"]
                _smc_da = [_p50_w * 0.96, _p50_w, _emcp_w * 0.98, _emcp_w, _emcp_w * 1.06, _p90_w * 0.92, _p90_w]
                _fig_tr_da = make_subplots(specs=[[{"secondary_y": True}]])
                _fig_tr_da.add_trace(go.Bar(x=_qm_da, y=[35.0, 0.0, 35.0, 0.0, 30.0, 0.0, 0.0], name="Recommended Tranche (%)", marker_color="#0284c7", opacity=0.85), secondary_y=False)
                _fig_tr_da.add_trace(go.Scatter(x=_qm_da, y=_smc_da, mode="lines+markers", name="Seasonal Price Trajectory (₹/CCC)", line=dict(color="#e11d48", width=3)), secondary_y=True)
                _fig_tr_da.add_hline(y=_p90_w, line=dict(color="#dc2626", width=2, dash="dash"), annotation_text=f"90% Ceiling ₹{_p90_w:,.0f}", secondary_y=True)
                _fig_tr_da.update_layout(template=get_plotly_template(), height=330, margin=dict(t=20, b=25), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
                _fig_tr_da.update_yaxes(title_text="Tranche Volume (%)", secondary_y=False, range=[0, 60])
                _fig_tr_da.update_yaxes(title_text="Credit Price (₹/CCC)", secondary_y=True)
                st.plotly_chart(_fig_tr_da, use_container_width=True)

                # D. Forbearance Price Breach Stress Test
                st.divider()
                st.markdown(f"**🛡️ Forbearance Price Breach Stress Test (Current Ceiling = ₹{corp_price_cap:,.0f}/CCC)**")
                _breach_px_da = st.slider(
                    "Stress-Test Elevated Forbearance Price (₹/CCC)",
                    min_value=int(corp_price_cap), max_value=5000,
                    value=int(min(5000, max(int(corp_price_cap) + 400, round(corp_price_cap * 1.5 / 25) * 25))),
                    step=25, key="corp_breach_px_slider_da"
                )
                _full_b_da = _ss("corp_full_res_df")
                if _full_b_da is not None and not _full_b_da.empty:
                    _bf_da = max(0.0, 1.0 - float(banking_carry_pct) / 100.0)
                    _db_da = _full_b_da["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
                    _sb_da = _full_b_da["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * _bf_da
                    _mc_da = []
                    for _idx_da, _rb_da in _full_b_da.iterrows():
                        _ab_da = float(macc_ov.get(_rb_da["Reg_Number"], 0.0) or 0.0)
                        if _ab_da > 0:
                            if _db_da[_idx_da] > 0:
                                _rem_da = _db_da[_idx_da] - _ab_da
                                _db_da[_idx_da] = max(0.0, _rem_da)
                                if _rem_da < 0: _sb_da[_idx_da] += abs(_rem_da)
                            else:
                                _sb_da[_idx_da] += _ab_da
                        _bem_da = (_rb_da["Actual_Production"] or 0) * (_rb_da["Baseline_GEI"] or 0)
                        _mt_da = compute_plant_macc_table(_rb_da.get("Sector", "Cement"), _bem_da, macc_data, sector_emissions)
                        _mc_da.append(get_marginal_abatement_cap(_mt_da, float(_db_da[_idx_da]), float(corp_price_floor), float(_breach_px_da)))
                    _bps_da, _, _, _, _, _ = _cached_run_price_disc(_db_da, _sb_da, float(corp_price_floor), float(_breach_px_da), N_PRICE_SESSIONS, SEED, corp_engine, np.array(_mc_da, dtype=float), (), ())
                    _b_emcp_da = float(_bps_da["expected_mcp"])
                    _b_p90_da = float(_bps_da["p90"])
                    _b_outlay_da = _dem_w * _b_emcp_da
                    _base_cost_da = (_dem_w * _fill_w * _emcp_w) + _unfilled_pen_w
                    _bc1, _bc2, _bc3, _bc4 = st.columns(4)
                    _bc1.metric(f"Stressed MCP (Cap ₹{_breach_px_da})", f"₹{_b_emcp_da:,.0f}/CCC", f"+₹{_b_emcp_da - _emcp_w:,.0f} vs Base", delta_color="inverse")
                    _bc2.metric("Stressed P90 Ceiling", f"₹{_b_p90_da:,.0f}/CCC", f"+₹{_b_p90_da - _p90_w:,.0f} vs Base", delta_color="inverse")
                    _bc3.metric("Stressed Buy Outlay", f"₹{_b_outlay_da/1e7:,.2f} Cr", f"+₹{(_b_outlay_da - _base_cost_da)/1e7:,.2f} Cr extra", delta_color="inverse")
                    _bc4.metric("Current Cap / 2x Fine", f"₹{(_dem_w * float(corp_price_cap))/1e7:,.2f} Cr", f"2x Fine: ₹{_pen_tot_w/1e7:,.2f} Cr", delta_color="inverse")

                # E. Per-Reg-ID CCC Inventory Ledger, Quarterly Tranches & Monthly Exchange Ticker
                st.divider()
                st.markdown("**🏦 Per-Reg-ID CCC Inventory Ledger & Monthly Post-Trade Exchange Ticker**")
                _ic1_da, _ic2_da, _ic3_da = st.columns([1.8, 1.0, 1.0])
                _inv_rmap_da = {str(r["Reg_Number"]): f"{str(r['Plant'])[:26]} ({r['Reg_Number']})" for _, r in corp_effective_res.iterrows()}
                _inv_reg_da = _ic1_da.selectbox("Update Facility Inventory", options=list(_inv_rmap_da.keys()), format_func=lambda k: _inv_rmap_da[k], key=f"inv_reg_sel_da_{comp}")
                _cur_inv_da = st.session_state["corp_ccc_inventory"].get(_inv_reg_da, {"bought_held": 0.0, "avg_buy_price": float(_emcp_w)})
                _in_bh_da = _ic2_da.number_input("Credits Bought / Held (CCC)", min_value=0.0, value=float(_cur_inv_da.get("bought_held", 0.0)), step=500.0, key=f"inv_bh_da_{comp}_{_inv_reg_da}")
                _in_apx_da = _ic3_da.number_input("Weighted Avg Buy Price (₹)", min_value=0.0, value=float(_cur_inv_da.get("avg_buy_price", _emcp_w)), step=25.0, key=f"inv_apx_da_{comp}_{_inv_reg_da}")
                if st.button("💾 Save Facility Inventory", key=f"btn_save_inv_da_{comp}"):
                    st.session_state["corp_ccc_inventory"][_inv_reg_da] = {"bought_held": float(_in_bh_da), "avg_buy_price": float(_in_apx_da)}
                    st.rerun()
                _v2_inv_da = build_ccc_inventory_df(corp_effective_res, st.session_state["corp_ccc_inventory"])
                st.dataframe(_v2_inv_da.style.format({"Projected_Net_CCC": "{:+,.0f}", "Credits_Bought_Held": "{:,.0f}", "Weighted_Avg_Buy_INR": "₹{:,.0f}", "Remaining_Open_CCC": "{:+,.0f}", "Committed_Spend_INR": "₹{:,.0f}"}), use_container_width=True, hide_index=True)

                _inv_tr_da = corp_effective_res[["Reg_Number", "Plant", "Expected_Credits_Surplus", "Expected_Purchases_Demand"]].copy()
                _inv_tr_da["Banked Carry-Forward (CCC)"] = _inv_tr_da["Expected_Credits_Surplus"] * (_eff_sb_da / 100.0)
                _inv_tr_da["Available to Sell (CCC)"] = _inv_tr_da["Expected_Credits_Surplus"] - _inv_tr_da["Banked Carry-Forward (CCC)"]
                _inv_tr_da["Q1 Buy 35% (CCC)"] = _inv_tr_da["Expected_Purchases_Demand"] * 0.35
                _inv_tr_da["Q2 Buy 35% (CCC)"] = _inv_tr_da["Expected_Purchases_Demand"] * 0.35
                _inv_tr_da["Q3 Buy 30% (CCC)"] = _inv_tr_da["Expected_Purchases_Demand"] * 0.30
                _inv_tr_da["Registry Status"] = np.where(_inv_tr_da["Expected_Purchases_Demand"] > 0, "Pending Exchange Surrender", "Surplus Eligible for Issuance")
                st.dataframe(_inv_tr_da.style.format({"Expected_Credits_Surplus": "{:,.0f}", "Banked Carry-Forward (CCC)": "{:,.0f}", "Available to Sell (CCC)": "{:,.0f}", "Expected_Purchases_Demand": "{:,.0f}", "Q1 Buy 35% (CCC)": "{:,.0f}", "Q2 Buy 35% (CCC)": "{:,.0f}", "Q3 Buy 30% (CCC)": "{:,.0f}"}), use_container_width=True, hide_index=True)

                st.divider()
                st.markdown("**📈 CCTS Last-Thursday Monthly Clearing Ticker & Forward Exposure**")
                _cli_tk = load_ccts_ticker_data()
                st.markdown(render_ccts_ticker_strip_html(_cli_tk), unsafe_allow_html=True)
                _tk_c1, _tk_c2 = st.columns([1.2, 2.2])
                _tk_view = _tk_c1.radio("Ticker Horizon", ["12-Month View", "2030 Horizon Outlook"], horizontal=True, key=f"cli_tk_view_{comp}_{compliance_yr}")
                _tot_m_ab = float((corp_effective_summary or {}).get("total_macc_abated", 0.0) or 0.0)
                _tot_m_cost = float((corp_effective_summary or {}).get("total_macc_cost", 0.0) or 0.0)
                _avg_macc_be = (_tot_m_cost / _tot_m_ab) if _tot_m_ab > 0 else None
                _lp_tk = _cli_tk["last_price"]
                _exp_lo_tk = (_sell_lo_w - _buy_hi_w) * _lp_tk
                _exp_hi_tk = (_sell_hi_w - _buy_lo_w) * _lp_tk
                _tk_c2.info(
                    f"**At Latest Preview Clearing (`₹{_lp_tk:,.0f}/CCC`):** Your plant range (`Buy {_buy_lo_w:,.0f}–{_buy_hi_w:,.0f}` | `Sell {_sell_lo_w:,.0f}–{_sell_hi_w:,.0f}` CCCs) "
                    f"implies a mark-to-market cashflow band of **{_fmt_inr_smart(_exp_lo_tk, True)} to {_fmt_inr_smart(_exp_hi_tk, True)}**."
                )
                st.plotly_chart(build_ccts_ticker_expanded_fig(_cli_tk, view_mode=_tk_view, macc_breakeven_inr=_avg_macc_be), use_container_width=True)

                _m_u = load_monthly_auctions()
                _ms_u = compute_monthly_tranche_signal(_m_u)
                st.info(f"**Monthly Ticker Signal:** `{_ms_u['signal']}` — {_ms_u['detail']}")
                if _m_u:
                    _mdf_u = pd.DataFrame(_m_u)
                    st.dataframe(_mdf_u[["session_id", "date", "mcp_inr", "sell_bid_qty", "purchase_bid_qty", "mcv_cleared", "participants", "status"]].style.format({"mcp_inr": "₹{:,.0f}", "sell_bid_qty": "{:,.0f}", "purchase_bid_qty": "{:,.0f}", "mcv_cleared": "{:,.0f}"}), use_container_width=True, hide_index=True)
                    _fig_m_u = go.Figure()
                    _fig_m_u.add_trace(go.Scatter(x=_mdf_u["session_id"], y=_mdf_u["mcp_inr"], mode="lines+markers", name="Monthly Clearing MCP (₹)", line=dict(color="#059669", width=3)))
                    _fig_m_u.add_hline(y=_p10_w, line_dash="dot", line_color="#0284c7", annotation_text="CLIC P10")
                    _fig_m_u.add_hline(y=_p90_w, line_dash="dot", line_color="#dc2626", annotation_text="CLIC P90")
                    _fig_m_u.update_layout(title="Monthly Exchange MCP vs. CLIC P10–P90 Corridor", yaxis_title="₹ / CCC", template=get_plotly_template(), height=260, margin=dict(t=35, b=20))
                    st.plotly_chart(_fig_m_u, use_container_width=True)

            st.divider()
            if st.button("Next: 4️⃣ 2030 Roadmap & Report →", type="primary", use_container_width=True, key="wiz_s3_next"):
                st.session_state["_wiz_nav_next"] = UNIFIED_TABS[3]
                st.rerun()

    elif active_tab == UNIFIED_TABS[3]:
        st.subheader(f"4️⃣ 2030 Decarbonisation Roadmap & Board Reports ({display_comp})")
        st.markdown("##### 🎛️ 2027–2030 Trajectory & Growth Controls")
        _rm1, _rm2, _rm3, _rm4 = st.columns([1.5, 1.3, 1.3, 1.1])
        with _rm1:
            _rm_mode_u = st.radio("GEI Tightening Rate Mode", ["Auto (1–5% Facility CAGR)", "Custom Annual Reduction %"], index=0 if not str(st.session_state.get("rm_rate_mode", "Auto (1–5% Facility CAGR)")).startswith("Custom") else 1, key="rm_rate_mode")
        with _rm2:
            _rm_cust_u = st.slider("Custom GEI Tightening (%/yr)", 0.5, 8.0, float(st.session_state.get("rm_custom_rate_pct", 2.5)), step=0.25, key="rm_custom_rate_pct", disabled=not str(_rm_mode_u).startswith("Custom"))
        with _rm3:
            _rm_pg_u = st.slider("Annual Production Growth (%/yr)", -5.0, 12.0, float(st.session_state.get("rm_prod_growth_pct", 4.0)), step=0.5, key="rm_prod_growth_pct")
        with _rm4:
            _rm_im_u = st.toggle("Overlay Locked MACC", value=bool(st.session_state.get("rm_include_macc", True)), key="rm_include_macc")

        _d_u1, _d_u2, _d_u3 = st.columns(3)
        _d_u1.metric("Total 2030 Annual CO₂ Abatement Target", f"{decarb_table['Cumulative_CO2_Abatement_t'].sum():,.0f} tCO₂" if not decarb_table.empty else "0 tCO₂")
        _d_u2.metric("Average Portfolio 2030 Reduction", f"{decarb_table['Reduction_to_2030_Pct'].mean():.2f}%" if not decarb_table.empty else "0.00%")
        _d_u3.metric("Installations in Roadmap", f"{len(decarb_table)}")

        _sy1, _sy2 = st.columns([2.2, 1.2])
        with _sy1:
            if st.button("✨ Sync Roadmap & MACC into 2027–2029 Projections", type="secondary", use_container_width=True, key="btn_sync_roadmap_u"):
                _sc_r = str(_rm_mode_u).startswith("Custom")
                for yr_fut in [2027, 2028, 2029]:
                    dt_y = yr_fut - 2026
                    fut_key = f"corp_overrides_{yr_fut}"
                    fut_ov = st.session_state.get(fut_key, {})
                    for _, r_m in my_base_plants.iterrows():
                        r_id_m = str(r_m["Reg_Number"])
                        b_val, t_val = float(r_m["Baseline_GEI"] or 0.0), float(r_m["Target_GEI"] or 0.0)
                        prod_val = float(r_m["Actual_Production"] or r_m["Base_Production"] or 0.0)
                        ann_r = (float(_rm_cust_u) / 100.0) if _sc_r else min(max(1.0 - (t_val / b_val)**0.5 if b_val > 0 and t_val > 0 and b_val > t_val else 0.02, 0.01), 0.05)
                        tgt_y = round(t_val * ((1.0 - ann_r) ** dt_y), 4)
                        prod_y = round(prod_val * ((1.0 + float(_rm_pg_u) / 100.0) ** dt_y), 0)
                        ab_t = float(macc_ov.get(r_id_m, 0.0) or 0.0) if bool(_rm_im_u) else 0.0
                        exp_gei = max(0.01, round(tgt_y - ((ab_t / prod_y) if prod_y > 0 else 0.0), 4))
                        fut_ov[r_id_m] = {"Baseline_GEI": b_val, "Target_GEI": tgt_y, "Base_Production": float(r_m["Base_Production"] or 0.0), "Actual_Production": prod_y, "Mode_GEI": exp_gei, "Min_GEI": round(exp_gei * 0.98, 4), "Max_GEI": round(exp_gei * 1.02, 4)}
                    st.session_state[fut_key] = fut_ov
                st.success("✅ Synced 2027–2029 targets & MACC abatement! Switch Compliance Year in the sidebar to simulate future cycles.")
        with _sy2:
            if st.button("🧹 Clear 2027–2029 Synced Data", type="secondary", use_container_width=True, key="btn_clear_roadmap_u"):
                for yr_fut in [2027, 2028, 2029]:
                    st.session_state[f"corp_overrides_{yr_fut}"] = {}
                st.info("Cleared 2027–2029 session projections.")

        if not decarb_table.empty:
            st.dataframe(
                decarb_table.style.format({
                    "2024_Base": "{:.4f}", "2025_Mid": "{:.4f}", "2026_Target": "{:.4f}",
                    "Current_Actual_Proj_GEI": "{:.4f}", "Variance_vs_Target_Pct": "{:+.2f}%",
                    "2027_Proj": "{:.4f}", "2028_Proj": "{:.4f}", "2029_Proj": "{:.4f}", "2030_Target": "{:.4f}",
                    "Reduction_to_2030_Pct": "{:.2f}%", "Cumulative_CO2_Abatement_t": "{:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )
            years_full = [2024, 2025, 2026, 2027, 2028, 2029, 2030]
            _bee_l = [float(decarb_table["2024_Base"].mean()), float(decarb_table["2025_Mid"].mean()), float(decarb_table["2026_Target"].mean()),
                      float(decarb_table.get("Target_2027", decarb_table["2027_Proj"]).mean()), float(decarb_table.get("Target_2028", decarb_table["2028_Proj"]).mean()),
                      float(decarb_table.get("Target_2029", decarb_table["2029_Proj"]).mean()), float(decarb_table["2030_Target"].mean())]
            _ops_l = [float(decarb_table["2024_Base"].mean()), float(decarb_table["2025_Mid"].mean()), float(decarb_table["Current_Actual_Proj_GEI"].mean()),
                      float(decarb_table.get("Proj_GEI_2027", decarb_table["2027_Proj"]).mean()), float(decarb_table.get("Proj_GEI_2028", decarb_table["2028_Proj"]).mean()),
                      float(decarb_table.get("Proj_GEI_2029", decarb_table["2029_Proj"]).mean()), float(decarb_table.get("Proj_GEI_2030", decarb_table["2030_Target"]).mean())]
            fig_w4 = go.Figure()
            fig_w4.add_trace(go.Scatter(x=[str(y) for y in years_full], y=_bee_l, mode="lines+markers", name="BEE Statutory Target", line=dict(color="#dc2626", width=3, dash="dash")))
            fig_w4.add_trace(go.Scatter(x=[str(y) for y in years_full], y=_ops_l, mode="lines+markers", name="Company Trajectory", line=dict(color="#059669", width=3)))
            fig_w4.update_layout(title="2024–2030 Two-Line GEI Trajectory (BEE Target vs. Company Outlook)", yaxis_title="tCO₂ / t", template=get_plotly_template(), height=360)
            st.plotly_chart(fig_w4, use_container_width=True)

        with st.expander("🏷️ Advanced: Corporate Internal Carbon Pricing (ICP) Hurdle-Rate Simulator", expanded=False):
            _icp_u = st.slider("Corporate Shadow Carbon Hurdle Rate (₹/tCO₂)", 500, 3500, 1500, step=100, key="corp_icp_slider_u")
            _tot_ab_u = float(decarb_table["Cumulative_CO2_Abatement_t"].sum()) if not decarb_table.empty else 0.0
            st.metric(f"Annual Shadow Carbon Value Created ({comp})", f"₹{(_tot_ab_u * _icp_u)/1e7:,.2f} Cr / year", f"At ₹{_icp_u:,.0f}/tCO₂ ICP")

        st.divider()
        st.markdown("##### 📄 Standardized Board Reports")
        if corp_effective_res is not None and corp_price_summary is not None:
            _ex_r = _build_exec_audit_df()
            _comp_s4 = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"
            _em_s4 = float((my_active_plants["Actual_Production"].fillna(0) * my_active_plants["Baseline_GEI"].fillna(0)).sum())
            _macc_s4 = compute_plant_macc_table(_comp_s4, _em_s4, macc_data, sector_emissions)
            _pdf7 = generate_commercial_advisory_pdf(
                display_comp, my_active_plants, corp_effective_res, corp_effective_summary,
                corp_price_summary, corp_price_tick_df, corp_curves_df,
                corp_sim_mcps, decarb_table, _macc_s4,
                include_cbam=_cbam_opt_in, cbam_export_pct=_cbam_active_pct
            )
            _pdf2 = generate_day1_readiness_pdf(
                display_comp, int(compliance_yr), _ex_r, corp_price_summary,
                macc_savings_inr=max(0.0, (float(corp_effective_summary.get("total_gross_demand", 0.0)) * float(corp_price_summary.get("expected_mcp", 0.0))) - float(corp_effective_summary.get("total_macc_cost", 0.0))) if float(corp_effective_summary.get("total_macc_abated", 0.0)) > 0 else 0.0
            )
            d1, d2 = st.columns(2)
            d1.download_button("📥 2-Page Executive Summary (PDF)", _pdf2, f"{comp}_CLIC_2Page_Summary.pdf", "application/pdf", type="secondary", use_container_width=True, key="wiz_dl_pdf2")
            d2.download_button("📥 7-Page Complete Board Report (PDF)", _pdf7, f"{comp}_CLIC_7Page_Board_Report.pdf", "application/pdf", type="primary", use_container_width=True, key="wiz_dl_pdf7")
        else:
            st.warning("Run **🚀 Execute Simulation** in **3️⃣ Execute & Results** first to enable PDF downloads.")

        st.divider()
        if st.button("Next: 5️⃣ Sector Peers →", type="primary", use_container_width=True, key="wiz_s4_next"):
            st.session_state["_wiz_nav_next"] = UNIFIED_TABS[4]
            st.rerun()

    # =========================================================================
    # TAB 0: Executive Summary (Analyst 11-Tab View)
    # =========================================================================
    elif False and (corp_effective_res is None or corp_price_summary is None):
        render_tab_guide(
            f"🏠 Executive Summary — {comp} (Cycle {compliance_yr})",
            "Baseline, Target vs. Mode GEI • Live Simulation Ready",
            """### 📘 Comprehensive Module Guide: Executive Summary
- **Step 1 (Verify / Edit Inputs):** Review your installation baselines below or enter **Audited Verified Emissions** in **Tab 1** and **Internal MACC Levers** in **Tab 2**.
- **Step 2 (Run Live in Front of Client):** Click **🚀 Execute Full Market Settlement** to simulate 10,000 Monte Carlo draws and 5,000 auction clearing sessions live."""
        )
        _in_aprod = float(my_active_plants["Actual_Production"].fillna(0).sum())
        _in_bprod = float(my_active_plants["Base_Production"].fillna(0).sum())
        _in_bgei = float((my_active_plants["Baseline_GEI"].fillna(0) * my_active_plants["Base_Production"].fillna(0)).sum() / (_in_bprod if _in_bprod > 0 else 1))
        _in_tgei = float((my_active_plants["Target_GEI"].fillna(0) * my_active_plants["Actual_Production"].fillna(0)).sum() / (_in_aprod if _in_aprod > 0 else 1))
        _in_mgei = float((my_active_plants["Mode_GEI"].fillna(0) * my_active_plants["Actual_Production"].fillna(0)).sum() / (_in_aprod if _in_aprod > 0 else 1))
        _in_tgt_p = ((_in_tgei - _in_bgei) / _in_bgei * 100.0) if _in_bgei > 0 else 0.0
        _in_var_p = ((_in_mgei - _in_tgei) / _in_tgei * 100.0) if _in_tgei > 0 else 0.0
        st.subheader(f"1️⃣ Portfolio Intensity & Output Inputs (Cycle {compliance_yr})")
        ic0, ic1, ic2, ic3 = st.columns(4)
        ic0.metric("Baseline Intensity (2024)", f"{_in_bgei:.4f} tCO₂/t", f"Base Output: {_in_bprod/1e6:,.2f} Mt")
        ic1.metric(f"Target Intensity ({compliance_yr})", f"{_in_tgei:.4f} tCO₂/t", f"{_in_tgt_p:+.2f}% vs Baseline")
        ic2.metric(f"Mode GEI ({compliance_yr})", f"{_in_mgei:.4f} tCO₂/t", f"{_in_var_p:+.2f}% vs Target", delta_color="inverse" if _in_var_p > 0 else "normal")
        ic3.metric(f"Projected Output ({compliance_yr})", f"{_in_aprod/1e6:,.2f} Mt", f"{_in_aprod:,.0f} tonnes/yr")
        _render_sim_pending_prompt("tab0")
        st.subheader("📋 Facility Baseline & Mode Inputs Ready for Simulation")
        st.dataframe(
            my_active_plants[["Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Mode_GEI"]].rename(columns={
                "Plant": "Installation", "Reg_Number": "Reg ID",
                "Baseline_GEI": "Baseline Intensity (2024)", "Target_GEI": f"Target Intensity ({compliance_yr})",
                "Base_Production": "Baseline Output (2024) (t)", "Actual_Production": f"Projected Output ({compliance_yr}) (t)",
                "Mode_GEI": f"Mode GEI ({compliance_yr})",
            }).style.format({
                "Baseline Intensity (2024)": "{:.4f}", f"Target Intensity ({compliance_yr})": "{:.4f}",
                "Baseline Output (2024) (t)": "{:,.0f}", f"Projected Output ({compliance_yr}) (t)": "{:,.0f}",
                f"Mode GEI ({compliance_yr})": "{:.4f}",
            }),
            use_container_width=True, hide_index=True
        )
    elif False: # Legacy NAV_TABS[0] merged into UNIFIED_TABS[2] & [3]
        render_tab_guide(
            f"🏠 Executive Summary — {comp} (Cycle {compliance_yr})",
            "Baseline, Target vs. Mode GEI • CCC Demand & Supply • Net Cashflow Exposure & 2x Penalty",
            """### 📘 Comprehensive Module Guide: Executive Summary
**1. Concept & Statutory Context:**
India's CCTS regulates **GHG Emission Intensity (GEI = tCO₂e / tonne product)** per Designated Consumer plant. Under BEE rules, **inter-plant netting is prohibited**—surplus credits earned by one facility cannot internally cancel another facility's compliance deficit.

**2. Step-by-Step Decision Workflow:**
- **Step 1 (Calibration Check):** Verify whether CLIC's **Baseline Intensity (2024)**, **Target Intensity**, **Mode GEI**, and **Projected Output** match your internal plant records (adjust via **Sidebar Quick-Tweak** or enter audited emissions in **Tab 1**).
- **Step 2 (Evaluate Standing & Exposure):** Review **CCC Demand & Supply**, **Expected Price / CCC (MCP)**, **Net Cashflow Exposure** (`P10–P90` range, including `2x` penalty on any unfulfilled shortfall despite trading), and **2x Penalty Exposure**.
- **Step 3 (Optimize Abatement vs Market):** Lower exchange buy outlay in **Tab 2** by enabling sub-MCP MACC levers (`MAC < MCP`), or run stress tests in **Tab 5**.
- **Step 4 (Board Dossier):** Open **Tab 8 (Commercial Advisory Report)** or click **Download 7-Page Board Advisory PDF** right here—all content is identically synced.

**3. Core Formulas & Interpretation:**
- `Net CCC Balance = (Target Intensity − Mode GEI) × Projected Output + MACC Abated (tCO₂)`
- `Net Cashflow = Surplus Revenue − (Filled Buy × 1x MCP) − (Unfulfilled Shortfall × 2x MCP) − MACC Cost/(OpEx Savings)`
- `2x Penalty Exposure = 2.0 × Expected MCP × Residual Buy Deficit`"""
        )

        _emcp = float(corp_price_summary["expected_mcp"])
        _p10_px = float(corp_price_summary.get("p10", _emcp))
        _p50 = float(corp_price_summary["p50"])
        _p90 = float(corp_price_summary["p90"])
        _mkt_fill = float(corp_price_summary.get("mkt_fill_rate", 1.0))
        _sell_frac = max(0.0, 1.0 - float(banking_carry_pct) / 100.0)
        _pen_px = _emcp if _emcp > 0 else float(corp_price_cap)
        _raw_dem = float(corp_effective_summary.get("raw_gross_demand", corp_effective_summary["total_gross_demand"]))
        _dem = float(corp_effective_summary["total_gross_demand"])
        _sup = float(corp_effective_summary["total_gross_supply"])
        _sellable_sup = _sup * _sell_frac
        _bank_held_t0 = _sup - _sellable_sup
        _net = float(corp_effective_summary["total_mean_net"])
        _p10_net_tot = float(corp_effective_summary.get("total_p10_net", _net))
        _p90_net_tot = float(corp_effective_summary.get("total_p90_net", _net))
        _macc_ab_tot = float(corp_effective_summary.get("total_macc_abated", 0.0) or 0.0)
        _macc_cost_tot = float(corp_effective_summary.get("total_macc_cost", 0.0) or 0.0)
        _filled_dem = _dem * _mkt_fill
        _unfilled_dem = _dem * (1.0 - _mkt_fill)
        _unfilled_pen = _unfilled_dem * _pen_px * 2.0
        _outlay = (_filled_dem * _emcp) + _unfilled_pen
        _rev = _sellable_sup * _emcp
        _penalty = _dem * _pen_px * 2.0
        _mkt_net_cf = _rev - _outlay
        _tot_cf_exp = _mkt_net_cf - _macc_cost_tot

        _ex_tbl = _build_exec_audit_df()
        _cf_low_tot = float(_ex_tbl["Total_Cashflow_Low_INR"].sum()) if not _ex_tbl.empty else _tot_cf_exp
        _cf_high_tot = float(_ex_tbl["Total_Cashflow_High_INR"].sum()) if not _ex_tbl.empty else _tot_cf_exp

        _comp_sec_sum = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"
        _tot_em_sum = float((my_active_plants["Actual_Production"].fillna(0) * my_active_plants["Baseline_GEI"].fillna(0)).sum())
        _port_macc = compute_plant_macc_table(_comp_sec_sum, _tot_em_sum, macc_data, sector_emissions)
        pdf_report_bytes = generate_commercial_advisory_pdf(
            display_comp, my_active_plants, corp_effective_res, corp_effective_summary,
            corp_price_summary, corp_price_tick_df, corp_curves_df,
            corp_sim_mcps, decarb_table, _port_macc,
            include_cbam=_cbam_opt_in, cbam_export_pct=_cbam_active_pct
        )
        day1_pdf_bytes = generate_day1_readiness_pdf(
            display_comp, int(compliance_yr), _ex_tbl, corp_price_summary,
            macc_savings_inr=max(0.0, (_dem * _emcp) - _macc_cost_tot) if _macc_ab_tot > 0 else 0.0
        )
        dl_c1, dl_c2, dl_c3 = st.columns([2.0, 1.0, 1.0])
        with dl_c1:
            st.subheader(
                f"1️⃣ Portfolio Intensity & Output Calibration (Cycle {compliance_yr})",
                help="Reconciles gazetted BEE 2024 Baseline Intensity and Target Intensity against Mode GEI and Projected Output across all company plants. Enter audited actuals in Tab 1 or Sidebar Quick-Tweak."
            )
        with dl_c2:
            st.download_button(
                "📥 2-Page Day-One Brief (PDF)",
                day1_pdf_bytes,
                f"{comp}_DayOne_Readiness_Brief.pdf",
                "application/pdf",
                type="secondary",
                use_container_width=True,
                key="corp_day1_pdf_top"
            )
        with dl_c3:
            st.download_button(
                "📥 7-Page Board Report (PDF)",
                pdf_report_bytes,
                f"{comp}_CCTS_Executive_Advisory_Report.pdf",
                "application/pdf",
                type="primary",
                use_container_width=True,
                key="corp_pdf_download_top"
            )

        # Tiered Exposure & PAT-Style Monthly Ticker Summary Strip
        _m_sessions = load_monthly_auctions()
        _m_sig = compute_monthly_tranche_signal(_m_sessions)
        st.caption(
            f"📊 **Tiered Cashflow Outlook (P10–P90 Guardrail):** "
            f"**Conservative (P10):** `₹{_cf_low_tot/1e7:+,.2f} Cr`  |  "
            f"**Base (Expected):** `₹{_tot_cf_exp/1e7:+,.2f} Cr`  |  "
            f"**Optimistic (P90):** `₹{_cf_high_tot/1e7:+,.2f} Cr`  •  "
            f"**Price Mode:** `{corp_price_summary.get('price_mode', PRICE_MODE_DISCOVERY)}`  •  "
            f"**Monthly Ticker Signal:** `{_m_sig['signal']}`"
        )

        _tot_prod = float(corp_effective_res["Actual_Production"].fillna(0).sum()) if corp_effective_res is not None else 0.0
        _tot_bprod_s = float(corp_effective_res["Base_Production"].fillna(0).sum()) if (corp_effective_res is not None and "Base_Production" in corp_effective_res.columns) else _tot_prod
        _w_base_gei = float((corp_effective_res["Baseline_GEI"].fillna(0) * (corp_effective_res["Base_Production"].fillna(0) if "Base_Production" in corp_effective_res.columns else corp_effective_res["Actual_Production"].fillna(0))).sum() / (_tot_bprod_s if _tot_bprod_s > 0 else 1)) if corp_effective_res is not None else 0.0
        _w_tgt_gei = float((corp_effective_res["Target_GEI"].fillna(0) * corp_effective_res["Actual_Production"].fillna(0)).sum() / _tot_prod) if _tot_prod > 0 else 0.0
        _w_mod_gei = float((corp_effective_res["Mode_GEI"].fillna(0) * corp_effective_res["Actual_Production"].fillna(0)).sum() / _tot_prod) if _tot_prod > 0 else 0.0
        _w_var_pct = ((_w_mod_gei - _w_tgt_gei) / _w_tgt_gei * 100.0) if _w_tgt_gei > 0 else 0.0
        _w_tgt_red_pct = ((_w_tgt_gei - _w_base_gei) / _w_base_gei * 100.0) if _w_base_gei > 0 else 0.0

        c0, c1, c2, c3 = st.columns(4)
        c0.metric("Baseline Intensity (2024)", f"{_w_base_gei:.4f} tCO₂/t", f"Base Output: {_tot_bprod_s/1e6:,.2f} Mt", help="Gazetted 2024 baseline GHG intensity certified by accredited BEE energy auditors.")
        c1.metric(f"Target Intensity ({compliance_yr})", f"{_w_tgt_gei:.4f} tCO₂/t", f"{_w_tgt_red_pct:+.2f}% vs Baseline", help=f"Statutory CCTS compliance target intensity for {compliance_yr} across {len(corp_effective_res)} installations.")
        c2.metric(f"Mode GEI ({compliance_yr})", f"{_w_mod_gei:.4f} tCO₂/t", f"{_w_var_pct:+.2f}% vs Target", delta_color="inverse" if _w_var_pct > 0 else "normal", help="Expected Mode GEI across operating installations (locks exact Achieved GEI once Verified Emissions are submitted in Tab 1). Positive (+) gap indicates deficit.")
        c3.metric(f"Projected Output ({compliance_yr})", f"{_tot_prod/1e6:,.2f} Mt", f"{_tot_prod:,.0f} tonnes/yr", help="Aggregate projected or audited physical production tonnage across all regulated facilities.")

        st.subheader(
            "2️⃣ Demand & Supply of CCC, Price per CCC, Financial Exposure & Penalty Risk",
            help="Core executive standing: (1) CCC Demand & Supply, (2) Expected Price/CCC, (3) Net Cashflow Exposure (including 2x penalty on unfulfilled shortfall despite trading), and (4) Section 14A 2x Penalty Exposure."
        )
        e1, e2, e3, e4 = st.columns(4)
        _t0_def = _ex_tbl[_ex_tbl["Mean_Net_Position_CCC"] < 0] if not _ex_tbl.empty else pd.DataFrame()
        _t0_sup = _ex_tbl[_ex_tbl["Mean_Net_Position_CCC"] >= 0] if not _ex_tbl.empty else pd.DataFrame()
        _t0_p50_buy = float(np.maximum(0.0, -_t0_def["Median_Net_Position"]).sum()) if not _t0_def.empty else 0.0
        _t0_p50_sell = float(np.maximum(0.0, _t0_sup["Median_Net_Position"]).sum()) if not _t0_sup.empty else 0.0
        _ds_delta = (
            f"Net: {_net:+,.0f} CCC | Spot: {_sellable_sup:,.0f} | Banked ({banking_carry_pct}%): {_bank_held_t0:,.0f} | P10–P90: {_p10_net_tot:+,.0f} to {_p90_net_tot:+,.0f}"
            if _bank_held_t0 > 0
            else f"Mean Buy: {_dem:,.0f} | P10–P90: {_p10_net_tot:+,.0f} to {_p90_net_tot:+,.0f}"
        )
        e1.metric(
            "CCC Demand & Supply (P50 Base)",
            f"Buy {_t0_p50_buy:,.0f} | Sell {_t0_p50_sell:,.0f}",
            _ds_delta,
            help="P50 Median Post-MACC deficit buy obligations vs. surplus CCCs (synced with Step 3). Banking carry-forward splits earned surplus into Banked Reserve vs Sellable Spot."
        )
        _px_delta = (
            f"P10: ₹{_p10_px:,.0f} | P50: ₹{_p50:,.0f} | P90: ₹{_p90:,.0f}"
            if _emcp > 0
            else "No Exchange Trade (0 Spot Supply / Demand)"
        )
        e2.metric(
            "Expected Price / CCC (MCP)",
            f"₹{_emcp:,.0f}/CCC",
            _px_delta,
            help="Expected Market Clearing Price across 5,000 sealed double-auction clearing sessions bounded by Floor and Forbearance Price. Clears ₹0 when 100% Banking withholds all supply."
        )
        e3.metric(
            "Net Cashflow Exposure",
            f"₹{_tot_cf_exp/1e7:+,.2f} Cr",
            f"Range: ₹{_cf_low_tot/1e7:+,.2f} to ₹{_cf_high_tot/1e7:+,.2f} Cr | Fill {_mkt_fill*100:.1f}%",
            help="Spot Surplus Revenue − Filled Buy (@ 1x MCP) − Unfulfilled Shortfall (@ 2x Penalty despite trading) − Net Internal MACC Cost."
        )
        e4.metric(
            "2x Penalty Exposure",
            f"₹{_penalty/1e7:,.2f} Cr",
            f"Unfilled @ 2x incl.: ₹{_unfilled_pen/1e7:,.2f} Cr",
            delta_color="inverse",
            help="Section 14A 2.0x penalty if residual compliance deficit goes unsettled; uses Forbearance Price benchmark when exchange liquidity is zero."
        )

        st.markdown("---")
        ex_c1, ex_c2 = st.columns(2)
        with ex_c1:
            st.subheader(
                "🎯 Abate vs. Buy Capital Decision",
                help="Compares your pre-MACC market purchase cost against executing internal sub-MCP MACC abatement first. Configure levers in Tab 2."
            )
            _ref_ab_px = _emcp if _emcp > 0 else float(corp_price_cap)
            _px_note = "" if _emcp > 0 else f" (benchmarked at Forbearance Price ₹{corp_price_cap:,.0f}/CCC due to zero exchange liquidity)"
            if _macc_ab_tot > 0:
                _opt_a_cr = (_raw_dem * _ref_ab_px) / 1e7
                _opt_b_cr = (_macc_cost_tot + (_dem * _ref_ab_px)) / 1e7
                _sav_cr = max(0.0, _opt_a_cr - _opt_b_cr)
                _opt_b_str = f"Net Gain ₹{abs(_opt_b_cr):,.2f} Cr (OpEx Savings)" if _opt_b_cr < 0 else f"₹{_opt_b_cr:,.2f} Cr"
                st.success(
                    f"**EXECUTED MACC PLAN:** **{_macc_ab_tot:,.0f} tCO₂** internal MACC applied → exchange purchase need reduced from **{_raw_dem:,.0f}** to **{_dem:,.0f} CCCs**{_px_note}.\n\n"
                    f"**Without MACC (Pre-MACC Baseline Buy):** ₹{_opt_a_cr:,.2f} Cr vs. **With MACC:** {_opt_b_str} → **Capital Advantage: ₹{_sav_cr:,.2f} Cr**"
                )
            elif _dem > 0:
                _opt_abate = abate_vs_buy_decision(_port_macc[_port_macc["Cost_INR_tCO2"] <= _ref_ab_px] if not _port_macc.empty else _port_macc, _raw_dem, _ref_ab_px)
                if _opt_abate["abated_tco2"] > 0:
                    ab_pct = (_opt_abate["abated_tco2"] / _raw_dem) * 100.0
                    _hyb_tot_cr = (_opt_abate['abatement_cost_inr'] + _opt_abate['purchase_cost_inr']) / 1e7
                    _hyb_disp = f"Net Gain ₹{abs(_hyb_tot_cr):,.2f} Cr" if _hyb_tot_cr < 0 else f"₹{_hyb_tot_cr:,.2f} Cr"
                    st.info(
                        f"**OPTIMAL BENCHMARK (0 tCO₂ Locked Yet):** Applying sub-MCP projects in **Tab 2** (~**{ab_pct:.1f}%**, **{_opt_abate['abated_tco2']:,.0f} tCO₂**) trims purchases to **{_opt_abate['bought_tco2']:,.0f} CCCs**{_px_note}.\n\n"
                        f"**Without MACC:** ₹{(_raw_dem*_ref_ab_px)/1e7:,.2f} Cr vs. **Optimal MACC + Buy:** {_hyb_disp} → **Potential Savings: ₹{_opt_abate['net_savings_inr']/1e7:,.2f} Cr**"
                    )
                else:
                    st.info(f"**EXCHANGE BUY OPTIMAL:** All modeled internal projects exceed ₹{_ref_ab_px:,.0f}/tCO₂; execute **{_dem:,.0f} CCCs** via phased quarterly tranches.")
            else:
                st.success(f"**NET SURPLUS (+{_sup:,.0f} CCCs):** Sellable spot volume is **{_sellable_sup:,.0f} CCCs** (~₹{_rev/1e7:,.2f} Cr @ ₹{_emcp:,.0f}/CCC) and **{_bank_held_t0:,.0f} CCCs** are banked for 2027–2030.")

        with ex_c2:
            st.subheader(
                "🏦 Active Cycle CCC Registry Summary",
                help="Tracks generated Surplus CCCs held in reserve via Banking Carry-Forward % vs available spot liquidity, alongside Deficit Surrender Obligations. Phase-2 BEE Registry API activates upon exchange launch."
            )
            st.info(
                f"**Compliance Ledger ({compliance_yr}):** Earned Surplus: **{_sup:,.0f} CCC** | Banked ({banking_carry_pct}%): **{_bank_held_t0:,.0f} CCC** | "
                f"Sellable Spot: **{_sellable_sup:,.0f} CCC** | Surrender Obligation: **{_dem:,.0f} CCC**."
            )

        st.subheader(
            "3️⃣ Plant-by-Plant Calibration, CCC Range & Financial Exposure",
            help="Facility-level breakdown ordered exactly: Baseline Intensity (2024), Target Intensity, Baseline Output (2024), Projected Output, Mode GEI, Gap (Target vs Mode GEI), Net CCC, CCC Range, Net Cashflow, Cashflow Range, and 2x Penalty."
        )
        if not _ex_tbl.empty:
            _col_b_int = "Baseline Intensity (2024)"
            _col_t_int = f"Target Intensity ({compliance_yr})"
            _col_b_out = "Baseline Output (2024) (t)"
            _col_p_out = f"Projected Output ({compliance_yr}) (t)"
            _col_m_gei = f"Mode GEI ({compliance_yr})"
            _col_gap = "Gap (Target vs Mode GEI)"
            _sec3_df = _ex_tbl[[
                "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Base_Production",
                "Actual_Production", "Mode_GEI", "Variance_vs_Target_Pct",
                "Mean_Net_Position_CCC", "CCC_Range_Str",
                "Total_Cashflow_Cr", "Cashflow_Range_Str", "Statutory_Penalty_Cr"
            ]].rename(columns={
                "Plant": "Installation",
                "Reg_Number": "Reg ID",
                "Baseline_GEI": _col_b_int,
                "Target_GEI": _col_t_int,
                "Base_Production": _col_b_out,
                "Actual_Production": _col_p_out,
                "Mode_GEI": _col_m_gei,
                "Variance_vs_Target_Pct": _col_gap,
                "Mean_Net_Position_CCC": "Net CCC",
                "CCC_Range_Str": "CCC Range (P10–P90)",
                "Total_Cashflow_Cr": "Net Cashflow (₹ Cr)",
                "Cashflow_Range_Str": "Cashflow Range (P10–P90)",
                "Statutory_Penalty_Cr": "2x Penalty (₹ Cr)",
            })
            st.dataframe(
                _sec3_df.style.format({
                    _col_b_int: "{:.4f}",
                    _col_t_int: "{:.4f}",
                    _col_b_out: "{:,.0f}",
                    _col_p_out: "{:,.0f}",
                    _col_m_gei: "{:.4f}",
                    _col_gap: "{:+.2f}%",
                    "Net CCC": "{:+,.0f}",
                    "Net Cashflow (₹ Cr)": "₹{:+,.2f} Cr",
                    "2x Penalty (₹ Cr)": "₹{:,.2f} Cr",
                }).map(
                    lambda v: "color: #047857; font-weight: 700;" if isinstance(v, (int, float)) and v > 0 else ("color: #b91c1c; font-weight: 700;" if isinstance(v, (int, float)) and v < 0 else ""),
                    subset=["Net CCC", "Net Cashflow (₹ Cr)"]
                ),
                column_config={
                    _col_b_int: st.column_config.NumberColumn(_col_b_int, help="Gazetted FY24 baseline GHG intensity (tCO2/t)"),
                    _col_t_int: st.column_config.NumberColumn(_col_t_int, help="Statutory CCTS target GHG intensity (tCO2/t)"),
                    _col_b_out: st.column_config.NumberColumn(_col_b_out, help="Audited FY24 baseline production tonnage (t)"),
                    _col_p_out: st.column_config.NumberColumn(_col_p_out, help="Projected or verified operational production tonnage (t)"),
                    _col_m_gei: st.column_config.NumberColumn(_col_m_gei, help="Mode operating GEI (locks exact Achieved GEI once Verified Emissions are entered in Tab 1)"),
                    _col_gap: st.column_config.TextColumn(_col_gap, help="Positive (+) = deficit above target; Negative (-) = surplus below target"),
                    "CCC Range (P10–P90)": st.column_config.TextColumn("CCC Range (P10–P90)", help="10th to 90th percentile CCC volume range from 10k MC"),
                    "Net Cashflow (₹ Cr)": st.column_config.TextColumn("Net Cashflow (₹ Cr)", help="Surplus Revenue − Filled Buy (@1x) − Unfulfilled Shortfall (@2x) − MACC Cost"),
                    "Cashflow Range (P10–P90)": st.column_config.TextColumn("Cashflow Range (P10–P90)", help="Joint price & volume cashflow band across P10–P90"),
                    "2x Penalty (₹ Cr)": st.column_config.TextColumn("2x Penalty (₹ Cr)", help="Section 14A statutory 2.0x penalty exposure if residual shortfall is defaulted"),
                },
                use_container_width=True, hide_index=True
            )

        if _screen_mode != "analyst" and corp_full_res_df is not None:
            _ov_sec = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"
            _ov_lb = build_sector_peer_leaderboard(corp_full_res_df, _ov_sec, set(my_active_plants["Reg_Number"].astype(str)))
            if not _ov_lb.get("empty", True):
                st.subheader(f"4️⃣ {_ov_sec} Sector Peer Band Position", help="Public BEE Gazette Baseline GEI band (Best ← Median → Worst) with your plants pinned.")
                fig_ov_b = go.Figure()
                fig_ov_b.add_trace(go.Bar(y=["Sector GEI Band"], x=[_ov_lb["b_med"] - _ov_lb["b_min"]], base=[_ov_lb["b_min"]], orientation="h", name="Cleanest Half (Best→Med)", marker_color="#a7f3d0"))
                fig_ov_b.add_trace(go.Bar(y=["Sector GEI Band"], x=[_ov_lb["b_max"] - _ov_lb["b_med"]], base=[_ov_lb["b_med"]], orientation="h", name="Higher-Intensity Half (Med→Worst)", marker_color="#fecaca"))
                for _, _or in _ov_lb["own_df"].iterrows():
                    fig_ov_b.add_trace(go.Scatter(x=[float(_or["Baseline_GEI"])], y=["Sector GEI Band"], mode="markers+text", name=str(_or["Reg_Number"]), text=[str(_or["Reg_Number"])], textposition="top center", marker=dict(size=12, color="#0f172a", symbol="diamond")))
                fig_ov_b.update_layout(barmode="stack", xaxis_title="Baseline GEI (tCO₂e/t)", template=get_plotly_template(), height=210, margin=dict(t=25, b=20))
                st.plotly_chart(fig_ov_b, use_container_width=True)
            st.caption("ℹ️ **Market Accuracy Note:** While individual plant estimates from public filings carry a range, over- and under-estimates across all 248 obligated plants tend to cancel out nationally — keeping the Market Clearing Price range reliable until you lock in verified internal numbers.")

    # =========================================================================
    # TAB 1: Plant Profile & Verified Actuals (Read-Only Table + Verified Emissions)
    # =========================================================================
    elif False: # Legacy NAV_TABS[1] merged into UNIFIED_TABS[0]
        render_tab_guide(
            f"📊 Plant Profile & Verified Actuals — {comp} (Cycle {compliance_yr})",
            "Side-by-Side Baseline, Target vs. Projected GEI • Audited Emissions Lock • Read-Only Asset Ledger",
            """### 📘 Comprehensive Module Guide: Plant Profile & Verified Actuals
**1. Concept & Statutory Basis:**
Each installation's compliance position compares **Statutory Target GEI** against **Achieved GEI** relative to its fixed **2024 Baseline GEI**.
- **Read-Only Master Table:** The asset table below is locked against accidental cell clicks. To adjust plant output or GEI in your session, use **Sidebar → Quick-Tweak Plant Inputs** or the **Audited Verified Emissions** calculator below.
- **Session Sandbox:** All adjustments remain strictly inside temporary browser session memory; master Excel files stay untouched.

**2. Step-by-Step Workflow:**
- **Step 1 (Audited Emissions Entry):** Open **Enter Audited Verified Emissions (tCO₂)**, select your plant, enter verified `tonnes` output and `tCO₂` emissions, and click **Apply Verified Emissions & Recalculate**.
- **Step 2 (Quick Scenario Tweaks):** Alternatively adjust **Target GEI**, **Achieved Output**, or **Achieved GEI** via **Sidebar → Quick-Tweak Plant Inputs**.
- **Step 3 (Review Read-Only Ledger):** Inspect aligned `Baseline Intensity (2024)`, `Target Intensity`, `Mode GEI`, and export CSV if needed.

**3. Formula:**
- `Achieved GEI = Verified Emissions (tCO₂) ÷ Achieved Output (t)`
- Applying Verified Emissions locks `Min GEI = Mode GEI = Max GEI` (zero uncertainty for that plant)."""
        )

        # Calibration Mode + Operating Months + Exclude + SBTi Controls
        cal_c1, cal_c2 = st.columns([1.8, 1.4])
        with cal_c1:
            _cal_choice = st.radio(
                "Portfolio Calibration Mode",
                ["Outside-In Market Consensus (BRSR Trend)", "Neutral Client Calibration (Mode = Target, 0 CCC)"],
                index=1 if st.session_state.get("corp_neutral_mode", False) else 0,
                horizontal=True,
                key=f"tab1_cal_mode_{comp}",
                help="Use Neutral Calibration on a first client call so plants start at 0 deficit/surplus before live operational entry."
            )
            _new_neutral = _cal_choice.startswith("Neutral")
            if _new_neutral != st.session_state.get("corp_neutral_mode", False):
                st.session_state["corp_neutral_mode"] = _new_neutral
                st.session_state[grid_ver_key] += 1
                st.rerun()
        with cal_c2:
            _sbti_curr = st.session_state["corp_sbti_flags"].get(comp, {"committed": False, "year": 2030})
            _sbti_on = st.checkbox("SBTi Committed Entity (Voluntary Decarbonisation)", value=bool(_sbti_curr.get("committed", False)), key=f"sbti_chk_{comp}")
            _sbti_yr = st.number_input("SBTi Target Year", min_value=2026, max_value=2050, value=int(_sbti_curr.get("year", 2030)), step=1, key=f"sbti_yr_{comp}", disabled=not _sbti_on)
            st.session_state["corp_sbti_flags"][comp] = {"committed": _sbti_on, "year": int(_sbti_yr)}

        with st.expander("⏱️ Partial-Year Operating Months (1–12) & Pending Baseline Exclusion", expanded=False):
            om1, om2, om3 = st.columns([1.8, 1.0, 1.2])
            _om_map_UI = {str(r["Reg_Number"]): f"{str(r['Plant'])[:28]} ({r['Reg_Number']})" for _, r in my_base_plants.iterrows()}
            _om_reg = om1.selectbox("Select Facility", options=list(_om_map_UI.keys()), format_func=lambda k: _om_map_UI[k], key=f"om_reg_{comp}_{compliance_yr}")
            _cur_om = float(op_months_map.get(_om_reg, 12.0))
            _new_om = om2.slider("Operating Months (1–12)", 1, 12, int(_cur_om), key=f"om_slider_{comp}_{_om_reg}")
            _cur_ex = str(_om_reg) in excluded_regs_set
            _new_ex = om3.checkbox("Pending Baseline / Exclude", value=_cur_ex, key=f"om_excl_{comp}_{_om_reg}", help="Park newly commissioned units lacking a notified BEE baseline.")
            if st.button("✅ Apply Operating Months / Exclusion", key=f"btn_om_apply_{comp}_{compliance_yr}"):
                st.session_state["corp_op_months"][_om_reg] = float(_new_om)
                if _new_ex:
                    st.session_state["corp_excluded_regs"].add(str(_om_reg))
                else:
                    st.session_state["corp_excluded_regs"].discard(str(_om_reg))
                st.session_state[grid_ver_key] += 1
                st.rerun()

        with st.expander("📥 Enter Audited Verified Emissions (tCO₂)", expanded=False):
            st.markdown(
                "Compute **Achieved GEI** from audited fuel/process emissions and lock zero variance for the plant:",
                help="Formula: Achieved GEI = Verified Emissions (tCO2) ÷ Achieved Output (t). Applying Verified Emissions sets Min = Mode = Max GEI for this facility while keeping 240+ peer installations modeled via Monte Carlo."
            )
            vc1, vc2, vc3, vc4 = st.columns([1.8, 1.2, 1.2, 1.0])
            ver_plant_map = {str(r["Reg_Number"]): f"{str(r['Plant'])[:28]} ({r['Reg_Number']})" for _, r in my_base_plants.iterrows()}
            ver_reg = vc1.selectbox("Select Facility", options=list(ver_plant_map.keys()), format_func=lambda k: ver_plant_map[k], key=f"ver_reg_sel_{comp}_{compliance_yr}", help="Select installation to record audited production and verified emissions.")
            ver_row = my_base_plants[my_base_plants["Reg_Number"].astype(str) == str(ver_reg)].iloc[0]
            def_prod_v = float(ver_row["Actual_Production"] or 0.0)
            def_em_v = float((ver_row["Mode_GEI"] or 0.0) * def_prod_v)
            in_prod_v = vc2.number_input("Audited Output (tonnes)", min_value=0.0, value=def_prod_v, step=1.0, format="%.0f", key=f"ver_prod_in_{comp}_{compliance_yr}_{ver_reg}_{st.session_state[grid_ver_key]}", help="Total physical production verified for the cycle (tonnes).")
            in_em_v = vc3.number_input("Verified Emissions (tCO₂)", min_value=0.0, value=def_em_v, step=1.0, format="%.0f", key=f"ver_em_in_{comp}_{compliance_yr}_{ver_reg}_{st.session_state[grid_ver_key]}", help="Total accredited verifier-certified GHG emissions (tCO2e).")
            calc_gei_v = (in_em_v / in_prod_v) if in_prod_v > 0 else 0.0
            tgt_gei_v = float(ver_row["Target_GEI"] or 0.0)
            est_ccc_v = (tgt_gei_v - calc_gei_v) * in_prod_v
            vc4.metric("Calculated GEI", f"{calc_gei_v:.4f}", f"{est_ccc_v:+,.0f} CCC vs Target", help="Derived GEI = Verified Emissions ÷ Audited Output. Negative difference vs Target yields Surplus CCCs.")
            if st.button("✅ Apply Verified Emissions & Recalculate", type="primary", key=f"btn_apply_ver_{comp}_{compliance_yr}"):
                if ver_reg not in user_ov:
                    user_ov[ver_reg] = {}
                user_ov[ver_reg]["Actual_Production"] = float(in_prod_v)
                user_ov[ver_reg]["Mode_GEI"] = float(calc_gei_v)
                user_ov[ver_reg]["Min_GEI"] = float(calc_gei_v)
                user_ov[ver_reg]["Max_GEI"] = float(calc_gei_v)
                st.session_state[ov_storage_key] = user_ov
                st.session_state[grid_ver_key] += 1
                st.rerun()

        if compliance_yr > 2026:
            with st.expander(f"📅 Multi-Year {compliance_yr} Quick Auto-Projection Controls", expanded=False):
                btn_col1, btn_col2 = st.columns([1.5, 3])
                with btn_col1:
                    if st.button(f"✨ Auto-Project {compliance_yr} (from 2026)", key=f"btn_proj_tab1_{compliance_yr}", type="secondary"):
                        dt = compliance_yr - 2026
                        for idx in my_indices:
                            p_row = all_plants.loc[idx]
                            r_id = str(p_row.get("Reg_Number", f"Reg_{idx}"))
                            t_gei_base = float(p_row["Target_GEI"])
                            b_prod_base = float(p_row["Base_Production"])
                            proj_tgei = round(t_gei_base * ((1.0 - 0.02) ** dt), 4)
                            proj_prod = round(b_prod_base * ((1.0 + 0.04) ** dt), 0)
                            if r_id not in user_ov: user_ov[r_id] = {}
                            user_ov[r_id]["Target_GEI"] = proj_tgei
                            user_ov[r_id]["Baseline_GEI"] = float(p_row["Baseline_GEI"])
                            user_ov[r_id]["Actual_Production"] = proj_prod
                            user_ov[r_id]["Base_Production"] = b_prod_base
                            user_ov[r_id]["Mode_GEI"] = proj_tgei
                            user_ov[r_id]["Min_GEI"] = proj_tgei * 0.98
                            user_ov[r_id]["Max_GEI"] = proj_tgei * 1.02
                        st.session_state[ov_storage_key] = user_ov
                        st.session_state[grid_ver_key] += 1
                        st.rerun()
                with btn_col2:
                    if st.button(f"🧹 Clear Year {compliance_yr} to Blank", key=f"btn_clear_tab1_{compliance_yr}"):
                        st.session_state[ov_storage_key] = {}
                        st.session_state[grid_ver_key] += 1
                        st.rerun()

        tot_bprod = float(my_active_plants["Base_Production"].fillna(0).sum())
        tot_aprod = float(my_active_plants["Actual_Production"].fillna(0).sum())
        w_bgei = (my_active_plants["Baseline_GEI"].fillna(0) * my_active_plants["Base_Production"].fillna(0)).sum() / (tot_bprod if tot_bprod > 0 else 1)
        w_tgei = (my_active_plants["Target_GEI"].fillna(0) * my_active_plants["Actual_Production"].fillna(0)).sum() / (tot_aprod if tot_aprod > 0 else 1)
        w_agei = (my_active_plants["Mode_GEI"].fillna(0) * my_active_plants["Actual_Production"].fillna(0)).sum() / (tot_aprod if tot_aprod > 0 else 1)

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Regulated Installations", f"{len(my_active_plants)}", help="Total BEE-registered Designated Consumer facilities in this corporate portfolio.")
        k2.metric(f"Achieved Output ({compliance_yr})", f"{tot_aprod:,.0f} t" if tot_aprod > 0 else "0 t (Blank)",
                  delta=f"{((tot_aprod - tot_bprod) / tot_bprod) * 100:+.1f}% vs Base" if (tot_aprod > 0 and tot_bprod > 0) else None,
                  help="Total production output for the compliance cycle vs 2024 baseline production.")
        k3.metric("Baseline Intensity (2024)", f"{w_bgei:.4f}" if w_bgei > 0 else "0.0000", help="Gazetted 2024 baseline emissions intensity benchmark.")
        k4.metric(f"Target Intensity ({compliance_yr})", f"{w_tgei:.4f}" if w_tgei > 0 else "0.0000",
                  delta=f"{((w_tgei - w_bgei) / w_bgei) * 100:+.2f}% vs Base" if (w_tgei > 0 and w_bgei > 0) else None,
                  help="Statutory compliance target GHG intensity for current cycle output.")
        k5.metric(f"Mode GEI ({compliance_yr})", f"{w_agei:.4f}" if w_agei > 0 else "0.0000",
                  delta=f"{((w_agei - w_tgei) / w_tgei) * 100:+.2f}% vs Target" if (w_agei > 0 and w_tgei > 0) else None,
                  delta_color="inverse",
                  help="Expected Mode GEI across active installations (or locked Achieved GEI once Verified Emissions are entered). Negative delta vs Target creates Surplus CCCs.")

        st.subheader(
            "Portfolio Asset Registry (Read-Only View — Edit via Sidebar Quick-Tweak)",
            help="Read-only register of your regulated installations. Use Sidebar → '🏭 Quick-Tweak Plant Inputs' or 'Enter Audited Verified Emissions (tCO2)' above to modify temporary session parameters."
        )
        st.caption("ℹ️ To edit facility output, target intensity, or projected GEI, use **Sidebar → 🏭 Quick-Tweak Plant Inputs** or **Enter Audited Verified Emissions (tCO₂)** above.")

        view_df = my_base_plants[[
            "S_No", "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Mode_GEI",
            "Actual_Production", "Min_GEI", "Max_GEI", "Base_Production", "Sector"
        ]].copy()
        view_df["Operating_Months"] = [int(op_months_map.get(str(r), 12)) for r in view_df["Reg_Number"]]
        view_df["Data_Confidence"] = [
            "Excluded (Pending)" if str(r) in excluded_regs_set else (
                "Audited Actual" if (str(r) in user_ov and float(mn) == float(mx)) else (
                    "Client Input" if str(r) in user_ov else "BRSR Estimate"
                )
            )
            for r, mn, mx in zip(view_df["Reg_Number"], view_df["Min_GEI"], view_df["Max_GEI"])
        ]
        view_df["Data_Source"] = my_base_plants["Data_Source"].tolist() if "Data_Source" in my_base_plants.columns else "Tier 1: BEE Gazette + Tier 2: BRSR"
        view_df["Verified_Emissions_tCO2"] = view_df["Mode_GEI"].fillna(0) * view_df["Actual_Production"].fillna(0)
        view_df["Variance_vs_Target_Pct"] = np.where(
            view_df["Target_GEI"].fillna(0) > 0,
            ((view_df["Mode_GEI"].fillna(0) - view_df["Target_GEI"].fillna(0)) / view_df["Target_GEI"].fillna(1)) * 100.0,
            0.0,
        )
        view_df = view_df[[
            "S_No", "Plant", "Reg_Number", "Data_Confidence", "Data_Source", "Operating_Months",
            "Baseline_GEI", "Target_GEI", "Mode_GEI",
            "Variance_vs_Target_Pct", "Actual_Production", "Verified_Emissions_tCO2",
            "Min_GEI", "Max_GEI", "Base_Production", "Sector"
        ]]

        st.dataframe(
            view_df,
            column_config={
                "S_No": st.column_config.NumberColumn("S.No"),
                "Plant": st.column_config.TextColumn("Installation Name / Address"),
                "Reg_Number": st.column_config.TextColumn("Registration ID"),
                "Baseline_GEI": st.column_config.NumberColumn("Baseline Intensity (2024)", format="%.4f", help="Fixed gazetted BEE baseline intensity."),
                "Target_GEI": st.column_config.NumberColumn(f"Target Intensity ({compliance_yr})", format="%.4f", help="Statutory compliance target intensity."),
                "Mode_GEI": st.column_config.NumberColumn(f"Mode GEI ({compliance_yr})", format="%.4f", help="Mode operating GEI (locks to Achieved GEI when Verified Emissions are submitted)."),
                "Variance_vs_Target_Pct": st.column_config.NumberColumn("Gap (Target vs Mode GEI) (%)", format="%+.2f%%", help="Positive (+) = deficit above target; Negative (-) = surplus below target."),
                "Actual_Production": st.column_config.NumberColumn(f"Achieved Output ({compliance_yr}) (t)", format="%,.0f"),
                "Verified_Emissions_tCO2": st.column_config.NumberColumn("Verified / Implied Emissions (tCO₂)", format="%,.0f"),
                "Min_GEI": st.column_config.NumberColumn("Best Case GEI (PERT Min)", format="%.4f"),
                "Max_GEI": st.column_config.NumberColumn("Worst Case GEI (PERT Max)", format="%.4f"),
                "Base_Production": st.column_config.NumberColumn("Base Output (2024) (t)", format="%,.0f"),
                "Sector": st.column_config.TextColumn("Sector"),
            },
            use_container_width=True, hide_index=True
        )

        csv_bytes = view_df.to_csv(index=False).encode("utf-8")
        st.download_button("⬇️ Export Facility Dataset (CSV)", csv_bytes, f"{comp}_installations.csv", "text/csv", key="corp_dl_csv")

    # =========================================================================
    # TAB 2: Plant MACC Abatement (Also powers Step 2 of Guided Wizard)
    # =========================================================================
    if active_tab == UNIFIED_TABS[1]:
        st.subheader(f"2️⃣ Step 2: Internal MACC Levers & Optional Sealed Bid ({display_comp})")
        st.caption("Optional: Enable sub-MCP MACC projects or set a custom sealed bid, or click **Skip MACC** in Step 1 to go straight to simulation.")
        render_tab_guide(
            f"🏭 Plant MACC Abatement — {comp}",
            "Internal Decarbonisation vs. Carbon Market Credit Procurement • Single Sealed Order Submission",
            """### 📘 Comprehensive Module Guide: Plant MACC Abatement
**1. Concept & Economics (Abate vs. Buy):**
Each facility has sector engineering levers ranked from lowest to highest **Marginal Abatement Cost (`₹/tCO₂`)**. Projects cheaper than Expected MCP save money versus buying credits; negative costs indicate **net operational savings** (`OpEx` reduction).

**2. Step-by-Step Workflow:**
- **Step 1 (Choose Internal Levers):** Toggle `Adopt Project?` or click **Apply Sub-MCP MACC Across Portfolio** to enable cost-effective projects across all plants.
- **Step 2 (Zero Already-Exhausted Technology):** Already implemented & exhausted a lever? Uncheck **`Adopt Project?`** OR set both **`Plant Abatement Potential (tCO₂) = 0`** and **`Abatement Cost (₹/tCO₂) = 0`** so it has zero impact on fresh Cashflow & projections (and remains 0 even if you re-apply portfolio optimization).
- **Step 3 (Lock & Confirm Sealed Order):** Review the Option A vs Option B comparison & lock your sealed bid price into Market Clearing."""
        )

        if "corp_macc_overrides" not in st.session_state:
            st.session_state["corp_macc_overrides"] = {}
        if "corp_macc_cost_overrides" not in st.session_state:
            st.session_state["corp_macc_cost_overrides"] = {}
        if "corp_macc_table_state" not in st.session_state:
            st.session_state["corp_macc_table_state"] = {}
        if "corp_auction_overrides" not in st.session_state:
            st.session_state["corp_auction_overrides"] = {}

        macc_tbl_state = st.session_state["corp_macc_table_state"]
        sel_plant_name = st.selectbox(
            "Select Installation for Strategy",
            sorted(my_active_plants["Plant"].unique()),
            key="corp_macc_plant_sel",
            help="Select the plant installation whose internal decarbonisation MACC curve you want to configure."
        )
        plant_sub = my_active_plants[my_active_plants["Plant"] == sel_plant_name].iloc[0]
        sel_reg = str(plant_sub["Reg_Number"])
        sec = plant_sub.get("Sector", "Cement")

        st.subheader(
            f"📋 Obligated Entity & Installation Strategic Profile ({sec} Sector)",
            help="Plant-level statutory metadata, Baseline CO2 emissions, sectoral benchmark, and pre-MACC compliance position."
        )
        rp_c1, rp_c2 = st.columns(2)
        with rp_c1:
            st.text_input("Obligated Legal Entity", value=str(comp), disabled=True, key=f"macc_comp_view_{sel_reg}")
            st.text_input("Facility Name & Reg Number", value=f"{sel_plant_name} ({sel_reg})", disabled=True, key=f"macc_plant_view_{sel_reg}")
        with rp_c2:
            st.text_input("Designated Plant Technical Head / Energy Auditor", value=f"Head of Operations & Energy Management ({sel_plant_name[:22]})", key=f"macc_resp_input_{sel_reg}")
            if sec == "Cement":
                sec_desc = "Dry-Process Rotary Kiln with Preheater/Precalciner • Priority: Alternative Fuels (TSR) & WHRS"
            elif sec == "Pulp & Paper":
                sec_desc = "Chemical Recovery Boiler & Multi-Fuel Cogeneration (CHP) • Priority: Biomass & Specific Steam Reduction"
            elif sec == "Chlor-Alkali":
                sec_desc = "Bipolar Membrane Cell Electrolysis • Priority: Cell Specific Power, H₂ Utilization & MVR"
            elif sec == "Aluminium":
                sec_desc = "Hall-Héroult Reduction Potline Series • Priority: Potline Specific Power (kWh/t) & Anode Yield"
            else:
                sec_desc = "Integrated Industrial Facility • Priority: Process Heat Recovery & Electrification"
            st.text_input("Sector Technical Focus", value=sec_desc, disabled=True, key=f"macc_sec_desc_{sel_reg}")

        base_em = float((plant_sub["Actual_Production"] or 0) * (plant_sub["Baseline_GEI"] or 0))
        sec_mt = float(sector_emissions.get(sec, 315.0) or 315.0)

        plant_purch = plant_cred = 0.0
        if corp_my_res is not None and sel_reg in corp_my_res["Reg_Number"].values:
            rm = corp_my_res[corp_my_res["Reg_Number"] == sel_reg].iloc[0]
            plant_purch, plant_cred = float(rm["Expected_Purchases_Demand"]), float(rm["Expected_Credits_Surplus"])
        else:
            db = ((plant_sub["Target_GEI"] or 0) - (plant_sub["Mode_GEI"] or plant_sub["Baseline_GEI"] or 0)) * (plant_sub["Actual_Production"] or 0)
            if db < 0: plant_purch = abs(db)
            else: plant_cred = db

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Sector", sec, help="CCTS Schedule I industrial sector classification.")
        k2.metric("Plant 2024 Baseline Emissions", f"{base_em:,.0f} tCO₂", help="Total plant emissions = Production × Baseline GEI (used to scale plant-share MACC potentials).")
        k3.metric("National Sector Benchmark", f"{sec_mt:.1f} MtCO₂ (CEEW/MoEFCC)", help="Total national sector emissions reference used for proportional plant MACC scaling.")
        k4.metric("Pre-MACC Position", f"-{plant_purch:,.0f} CCC Deficit" if plant_purch > 0 else f"+{plant_cred:,.0f} CCC Surplus", help="Expected CCC shortfall or surplus prior to applying internal MACC abatement.")

        st.divider()
        _locked_ab_disp = float(macc_ov.get(sel_reg, 0.0) or 0.0)
        _locked_ac_disp = float(macc_cost_ov.get(sel_reg, 0.0) or 0.0)
        if sel_reg in macc_ov:
            st.success(
                f"🔒 **Synced to Live Cashflow & Exposure ({sel_plant_name}):** "
                f"**{_locked_ab_disp:,.0f} tCO₂** internal abatement locked | "
                f"MACC CapEx / (OpEx Gain): **₹{_locked_ac_disp:+,.0f}**. "
                f"Any uncheck or zeroing (`Potential = 0, Cost = 0`) updates Cashflow immediately."
            )
        else:
            st.info(
                f"👁️ **Preview Mode ({sel_plant_name}):** Currently **0 tCO₂** is applied in Executive Summary / Cashflow. "
                f"Uncheck/edit any row below or click **📌 Lock MACC** / **⚡ Apply Sub-MCP MACC Across Portfolio** to push changes into live Cashflow."
            )

        macc_h1, macc_h2 = st.columns([2.2, 1.3])
        with macc_h1:
            st.subheader(
                "Step 1: Choose Internal MACC Abatement Levers",
                help="Any checkbox, capacity, or price edit auto-saves and feeds live into Executive Summary, Simulation 2, Tab 8, and PDF."
            )
            st.caption("Already implemented & exhausted a lever? Uncheck **Adopt Project?** OR set both **Plant Abatement Potential = 0** and **Abatement Cost = 0** so it does not impact projections or fresh Cashflow.")
        with macc_h2:
            if st.button("⚡ Apply Sub-MCP MACC Across Portfolio", type="secondary", use_container_width=True, key="corp_apply_all_macc_btn", help="Automatically adopts every project with cost <= Expected MCP across all installations (skipping levers whose potential is set to 0)."):
                _em_all = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
                for _, _pr in my_active_plants.iterrows():
                    _p_reg = str(_pr["Reg_Number"])
                    _st_k = f"{comp}_{compliance_yr}_{_p_reg}"
                    if _st_k in macc_tbl_state and macc_tbl_state[_st_k]:
                        _pm_s = pd.DataFrame(macc_tbl_state[_st_k]).copy()
                    else:
                        _p_sec = _pr.get("Sector", "Cement")
                        _p_bem = float((_pr["Actual_Production"] or 0) * (_pr["Baseline_GEI"] or 0))
                        _pm = compute_plant_macc_table(_p_sec, _p_bem, macc_data, sector_emissions)
                        _pm_s = _pm.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy() if not _pm.empty else pd.DataFrame()
                    if not _pm_s.empty:
                        _pm_s["Adopt"] = (_pm_s["Cost_INR_tCO2"].fillna(999999) <= _em_all) & (_pm_s["Plant_Abatement_Capacity_tCO2"].fillna(0) > 0)
                        _ad = _pm_s[_pm_s["Adopt"] == True]
                        _ab_t = float(_ad["Plant_Abatement_Capacity_tCO2"].fillna(0).sum())
                        _ab_c = float((_ad["Plant_Abatement_Capacity_tCO2"].fillna(0) * _ad["Cost_INR_tCO2"].fillna(0)).sum())
                        st.session_state["corp_macc_overrides"][_p_reg] = _ab_t
                        st.session_state["corp_macc_cost_overrides"][_p_reg] = _ab_c
                        if "Utilization_Pct" not in _pm_s.columns:
                            _pm_s["Utilization_Pct"] = 100.0
                        st.session_state["corp_macc_table_state"][_st_k] = _pm_s[["Adopt", "Utilization_Pct", "Lever", "Category", "Plant_Abatement_Capacity_tCO2", "Cost_INR_tCO2"]].to_dict("records")
                st.rerun()

        macc_table = compute_plant_macc_table(sec, base_em, macc_data, sector_emissions)
        mcp_display = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
        st.caption("📘 **Industry Benchmark Curve (CEEW / NITI Aayog Reference, scaled by plant output):** Grouped into Process & Raw Material, Fuel & Thermal, and Power & Waste Heat below.")
        if not macc_table.empty:
            _g_proc = macc_table[macc_table["Category"].astype(str).str.contains("process|clinker|feedstock|raw|capture|circular", case=False, na=False)]
            _g_fuel = macc_table[macc_table["Category"].astype(str).str.contains("fuel|thermal|afr|biomass|heat|furnace", case=False, na=False)]
            _g_pow = macc_table[~macc_table.index.isin(_g_proc.index) & ~macc_table.index.isin(_g_fuel.index)]
            _gc1, _gc2, _gc3, _gc4 = st.columns([1.2, 1.2, 1.2, 1.2])
            with _gc1:
                with st.expander(f"🧱 Process & Raw Material ({len(_g_proc)})", expanded=False):
                    for _, _gr in _g_proc.iterrows():
                        st.caption(f"• **{_gr['Lever']}** — {_gr['Plant_Abatement_Capacity_tCO2']:,.0f} t @ ₹{_gr['Cost_INR_tCO2']:,.0f}/t")
            with _gc2:
                with st.expander(f"🔥 Fuel & Thermal ({len(_g_fuel)})", expanded=False):
                    for _, _gr in _g_fuel.iterrows():
                        st.caption(f"• **{_gr['Lever']}** — {_gr['Plant_Abatement_Capacity_tCO2']:,.0f} t @ ₹{_gr['Cost_INR_tCO2']:,.0f}/t")
            with _gc3:
                with st.expander(f"⚡ Power & Waste Heat ({len(_g_pow)})", expanded=False):
                    for _, _gr in _g_pow.iterrows():
                        st.caption(f"• **{_gr['Lever']}** — {_gr['Plant_Abatement_Capacity_tCO2']:,.0f} t @ ₹{_gr['Cost_INR_tCO2']:,.0f}/t")
            with _gc4:
                if st.button("🔄 Reset MACC to Benchmark", use_container_width=True, key=f"btn_zero_comm_{sel_reg}", help="Restores all levers for this plant back to the default CEEW/NITI Aayog benchmark (unchecked, 100% max potential)."):
                    _zk = f"{comp}_{compliance_yr}_{sel_reg}"
                    st.session_state["corp_macc_table_state"].pop(_zk, None)
                    st.session_state["corp_macc_overrides"][sel_reg] = 0.0
                    st.session_state["corp_macc_cost_overrides"][sel_reg] = 0.0
                    st.session_state[f"corp_macc_ver_{_zk}"] = st.session_state.get(f"corp_macc_ver_{_zk}", 0) + 1
                    st.session_state["corp_sim2_sig"] = None
                    st.rerun()
        macc_state_key = f"{comp}_{compliance_yr}_{sel_reg}"
        macc_ver_key = f"corp_macc_ver_{macc_state_key}"
        if macc_ver_key not in st.session_state:
            st.session_state[macc_ver_key] = 0

        if not macc_table.empty:
            dcols = ["Adopt", "Utilization_Pct", "Lever", "Category", "Plant_Abatement_Capacity_tCO2", "Cost_INR_tCO2"]
            disp_cols = ["Adopt", "Utilization_Pct", "Lever", "Category", "Plant_Abatement_Capacity_tCO2", "Effective_Potential_tCO2", "Cost_INR_tCO2", "Effective_Cost_Cr"]
            if macc_state_key in macc_tbl_state and macc_tbl_state[macc_state_key]:
                ms = pd.DataFrame(macc_tbl_state[macc_state_key])
            else:
                ms = macc_table.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy()
                ms["Adopt"] = False
                ms["Utilization_Pct"] = 100.0
            for dc in dcols:
                if dc not in ms.columns:
                    ms[dc] = 100.0 if dc == "Utilization_Pct" else 0.0

            ms["Effective_Potential_tCO2"] = ms["Plant_Abatement_Capacity_tCO2"].fillna(0.0) * (ms["Utilization_Pct"].fillna(100.0).clip(0.0, 100.0) / 100.0)
            ms["Effective_Cost_Cr"] = (ms["Effective_Potential_tCO2"] * ms["Cost_INR_tCO2"].fillna(0.0)) / 1e7

            st.caption("💡 Edit **Adoption % (0–100%)** on any lever to scale its **Effective Potential** & **Effective Cost (₹ Cr)** live (applies automatically—no Sealed Bid required).")
            macc_ed_key = f"corp_macc_ed_{macc_state_key}_{st.session_state[macc_ver_key]}"
            edited_macc = st.data_editor(
                ms[disp_cols],
                column_config={
                    "Adopt": st.column_config.CheckboxColumn("Adopt?", default=False),
                    "Utilization_Pct": st.column_config.NumberColumn("Adoption % (0–100%)", min_value=0.0, max_value=100.0, step=5.0, format="%.0f%%", help="Change % on any lever to immediately update Effective Potential, Effective Cost, and MACC Curve."),
                    "Lever": st.column_config.TextColumn("Abatement Technology / Action", disabled=True),
                    "Category": st.column_config.TextColumn("Category", disabled=True),
                    "Plant_Abatement_Capacity_tCO2": st.column_config.NumberColumn("Max Potential (tCO₂)", min_value=0.0, format="%,.0f", step=1, help="Set to 0 if already exhausted."),
                    "Effective_Potential_tCO2": st.column_config.NumberColumn("Effective Potential (tCO₂)", format="%,.0f", disabled=True, help="Live scaled abatement = Max Potential × Adoption %."),
                    "Cost_INR_tCO2": st.column_config.NumberColumn("Unit Cost (₹/tCO₂)", format="₹%,.0f", step=10),
                    "Effective_Cost_Cr": st.column_config.NumberColumn("Effective Cost / (OpEx Gain) (₹ Cr)", format="₹%,.2f Cr", disabled=True, help="Live total annualized cost or OpEx savings in ₹ Crores = Effective Potential × Unit Cost ÷ 1 Cr."),
                },
                use_container_width=True, hide_index=True, key=macc_ed_key
            )

            # Auto-persist live edits: changing Utilization_Pct > 0 auto-adopts; 0 unchecks
            m_ed_state = st.session_state.get(macc_ed_key)
            if isinstance(m_ed_state, dict) and m_ed_state.get("edited_rows"):
                edited_clean = edited_macc[dcols].copy()
                for _ridx, _rchg in m_ed_state["edited_rows"].items():
                    if "Utilization_Pct" in _rchg and "Adopt" not in _rchg:
                        _uval = float(_rchg["Utilization_Pct"] or 0.0)
                        edited_clean.at[int(_ridx), "Adopt"] = (_uval > 0.0)
                zero_cap_mask = (edited_clean["Plant_Abatement_Capacity_tCO2"].fillna(0.0) <= 0.0) | (edited_clean["Utilization_Pct"].fillna(0.0) <= 0.0)
                edited_clean.loc[edited_clean["Plant_Abatement_Capacity_tCO2"].fillna(0.0) <= 0.0, "Plant_Abatement_Capacity_tCO2"] = 0.0
                edited_clean.loc[zero_cap_mask, "Adopt"] = False
                _ad_now = edited_clean[edited_clean["Adopt"] == True]
                _eff_cap = _ad_now["Plant_Abatement_Capacity_tCO2"].fillna(0) * (_ad_now["Utilization_Pct"].fillna(100.0).clip(0.0, 100.0) / 100.0)
                _ab_now = float(_eff_cap.sum())
                _ac_now = float((_eff_cap * _ad_now["Cost_INR_tCO2"].fillna(0)).sum())
                st.session_state["corp_macc_table_state"][macc_state_key] = edited_clean.to_dict("records")
                st.session_state["corp_macc_overrides"][sel_reg] = _ab_now
                st.session_state["corp_macc_cost_overrides"][sel_reg] = _ac_now
                st.session_state["corp_sim2_sig"] = None
                st.session_state[macc_ver_key] += 1
                st.rerun()

            st.subheader(
                f"Marginal Abatement Cost Curve (MACC) — {sel_plant_name}",
                help="Steps ordered from lowest to highest marginal cost (left to right). Width = Effective CO2 abatement capacity (tCO2 × Adoption %); height = marginal cost (₹/tCO2)."
            )
            cdf = edited_macc.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy()
            widths = (cdf["Plant_Abatement_Capacity_tCO2"].fillna(0).clip(lower=0) * (cdf["Utilization_Pct"].fillna(100.0).clip(0.0, 100.0) / 100.0)).to_numpy(dtype=float)
            costs = cdf["Cost_INR_tCO2"].fillna(0).to_numpy(dtype=float)
            cum_r = np.cumsum(widths); cum_l = np.concatenate([[0.0], cum_r[:-1]])
            centers = (cum_l + cum_r) / 2.0
            colors = ["#059669" if a else ("#0284c7" if c <= mcp_display else "#dc2626") for a, c in zip(cdf["Adopt"], costs)]

            fig_macc = go.Figure()
            fig_macc.add_trace(go.Bar(
                x=centers, y=costs, width=widths, marker_color=colors,
                customdata=np.stack([cdf["Lever"], cdf["Category"], widths, cum_r, np.where(cdf["Adopt"], "Adopted", "Not Adopted")], axis=-1),
                hovertemplate="<b>%{customdata[0]}</b> (%{customdata[1]})<br>Cost: ₹%{y:,.0f}/tCO₂<br>Capacity: %{customdata[2]:,.0f} tCO₂<br>Status: %{customdata[4]}<extra></extra>",
                name="MACC Levers"
            ))
            fig_macc.add_hline(y=mcp_display, line=dict(color="#f59e0b", width=2, dash="dash"), annotation_text=f"Expected Credit Price: ₹{mcp_display:,.0f}/CCC")
            fig_macc.update_layout(title=f"Marginal Abatement Cost Curve — {sel_plant_name}", xaxis_title="Cumulative Abatement Potential (tCO₂)", yaxis_title="Cost (₹/tCO₂)", template=get_plotly_template(), height=420, bargap=0)
            st.plotly_chart(fig_macc, use_container_width=True)

            adopted = edited_macc[edited_macc["Adopt"] == True]
            _eff_ad = adopted["Plant_Abatement_Capacity_tCO2"].fillna(0) * (adopted["Utilization_Pct"].fillna(100.0).clip(0.0, 100.0) / 100.0)
            sel_abated = float(_eff_ad.sum())
            abate_cost = float((_eff_ad * adopted["Cost_INR_tCO2"].fillna(0)).sum())
            net_def = max(0.0, plant_purch - sel_abated) if plant_purch > 0 else 0.0
            net_sur = max(0.0, sel_abated - plant_purch) if plant_purch > 0 else (plant_cred + sel_abated)
            marg_px = get_marginal_abatement_cap(edited_macc, max(net_def, 1.0), float(corp_price_floor), float(corp_price_cap))

            st.subheader(
                "🏆 Abate vs. Buy Executive Financial Verdict",
                help="Compares Option A (buying 100% shortfall on exchanges) against Option B (executing adopted internal MACC levers plus trading residual CCCs)."
            )
            opt_a_cost = plant_purch * mcp_display
            opt_b_mkt = net_def * mcp_display
            opt_b_tot = abate_cost + opt_b_mkt - (max(0.0, net_sur - plant_cred) * mcp_display)
            verdict_sav = opt_a_cost - opt_b_tot
            sav_pct = (verdict_sav / opt_a_cost * 100.0) if opt_a_cost > 0 else 0.0
            opt_b_val_str = f"Net Gain ₹{abs(opt_b_tot)/1e7:,.2f} Cr" if opt_b_tot < 0 else f"₹{opt_b_tot/1e7:,.2f} Cr"
            opt_b_sub_note = "OpEx Savings Gain" if abate_cost < 0 else "Hybrid Net Outlay"

            vc1, vc2, vc3 = st.columns(3)
            with vc1:
                st.markdown(f"""<div style="background:#fffbeb; border:1.5px solid #fcd34d; border-radius:10px; padding:14px 16px;">
<div style="font-size:11px; font-weight:800; color:#b45309; text-transform:uppercase;">Option A • Buy 100% Market Credits</div>
<div style="font-size:24px; font-weight:900; color:#0f172a; margin:4px 0;">₹{opt_a_cost/1e7:,.2f} Cr</div>
<div style="font-size:12.5px; color:#475569;">Buy {plant_purch:,.0f} CCC @ ₹{mcp_display:,.0f}/CCC<br>0 tCO₂ abated internally</div>
</div>""", unsafe_allow_html=True)
            with vc2:
                st.markdown(f"""<div style="background:#f0fdf4; border:1.5px solid #34d399; border-radius:10px; padding:14px 16px;">
<div style="font-size:11px; font-weight:800; color:#047857; text-transform:uppercase;">Option B • Hybrid ({opt_b_sub_note})</div>
<div style="font-size:24px; font-weight:900; color:#0f172a; margin:4px 0;">{opt_b_val_str}</div>
<div style="font-size:12.5px; color:#475569;">Abate {sel_abated:,.0f} t (₹{abate_cost/1e7:,.2f} Cr) + {'Buy ' + f'{net_def:,.0f}' if net_def > 0 else 'Sell ' + f'{net_sur:,.0f}'} CCC</div>
</div>""", unsafe_allow_html=True)
            with vc3:
                verdict_lbl = "ABATE INTERNALLY FIRST" if (plant_purch > 0 and sel_abated > 0 and verdict_sav > 0) else ("PROCURE ON EXCHANGE" if plant_purch > 0 else "MONETIZE SURPLUS")
                st.markdown(f"""<div style="background:#064e3b; border:1.5px solid #10b981; border-radius:10px; padding:14px 16px;">
<div style="font-size:11px; font-weight:800; color:#a7f3d0; text-transform:uppercase;">Recommended Verdict: {verdict_lbl}</div>
<div style="font-size:24px; font-weight:900; color:#ffffff; margin:4px 0;">{'Save ₹' + f'{verdict_sav/1e7:,.2f} Cr' if verdict_sav > 0 else '+₹' + f'{(net_sur*mcp_display)/1e7:,.2f} Cr'}</div>
<div style="font-size:12.5px; color:#d1fae5;">{f'{sav_pct:.1f}% lower total compliance cost' if verdict_sav > 0 and opt_a_cost > 0 else 'Net revenue / optimal market stance'}</div>
</div>""", unsafe_allow_html=True)

            if plant_purch > 0:
                fig_avb = go.Figure(data=[
                    go.Bar(name="Internal Abatement Cost/(Gain)", x=["Option A: 100% Buy Credits", "Option B: Hybrid (Abate + Buy)"], y=[0.0, abate_cost/1e7], marker_color="#047857"),
                    go.Bar(name="Market Credit Purchase", x=["Option A: 100% Buy Credits", "Option B: Hybrid (Abate + Buy)"], y=[opt_a_cost/1e7, opt_b_mkt/1e7], marker_color="#0284c7"),
                ])
                fig_avb.update_layout(barmode="stack", title="Cost Comparison: Buying 100% Credits vs. Abate + Buy Hybrid (₹ Crores)", yaxis_title="Net Cost / (Savings Gain) ₹ Crores", template=get_plotly_template(), height=310, margin=dict(t=40, b=20))
                st.plotly_chart(fig_avb, use_container_width=True)
        else:
            sel_abated, abate_cost, net_def, net_sur, marg_px = 0.0, 0.0, plant_purch, plant_cred, float(mcp_display)

        st.divider()
        b1, b2 = st.columns(2)
        with b1:
            if st.button("📌 Lock MACC Abatement", type="primary", use_container_width=True, key=f"corp_lock_auc_{sel_reg}"):
                st.session_state["corp_macc_overrides"][sel_reg] = sel_abated
                st.session_state["corp_macc_cost_overrides"][sel_reg] = abate_cost
                if not macc_table.empty:
                    st.session_state["corp_macc_table_state"][macc_state_key] = edited_macc[dcols].to_dict("records")
                st.session_state["corp_sim2_sig"] = None
                st.rerun()
        with b2:
            if st.button("🧹 Clear All MACC Overrides", use_container_width=True, key=f"corp_clear_auc_{sel_reg}"):
                st.session_state["corp_macc_overrides"] = {}
                st.session_state["corp_macc_cost_overrides"] = {}
                st.session_state["corp_macc_table_state"] = {}
                st.session_state["corp_sim2_sig"] = None
                st.rerun()

        st.divider()
        if st.button("Next: 3️⃣ Execute, Bid & Results →", type="primary", use_container_width=True, key="wiz_s2_next"):
            if not macc_table.empty and sel_abated > 0:
                st.session_state["corp_macc_overrides"][sel_reg] = sel_abated
                st.session_state["corp_macc_cost_overrides"][sel_reg] = abate_cost
                st.session_state["corp_macc_table_state"][macc_state_key] = edited_macc[dcols].to_dict("records")
                st.session_state["corp_sim2_sig"] = None
            st.session_state["_wiz_nav_next"] = UNIFIED_TABS[2]
            st.rerun()

    # =========================================================================
    # TAB 3: 2030 Decarbonisation Roadmap
    # =========================================================================
    elif False: # Legacy NAV_TABS[3] merged into UNIFIED_TABS[3]
        render_tab_guide(
            f"🌱 2030 Decarbonisation Roadmap (2024–2030) — {comp}",
            "Multi-Year GEI Trajectory • Interactive Tightening & Growth Controls • ICP Hurdle Simulator",
            """### 📘 Comprehensive Module Guide: 2030 Decarbonisation Roadmap
**1. Concept & Multi-Year Planning:**
Under CCTS phases through **2030**, industrial BEE GEI targets tighten progressively year over year while plant output grows.

**2. Step-by-Step Workflow:**
- **Step 1 (Trajectory Controls):** Choose `Auto (1–5% Facility CAGR)` or `Custom Annual Reduction %`, set `Annual Production Growth (%/yr)`, and toggle `Overlay Locked MACC`.
- **Step 2 (Sync Future Cycles):** Click **Sync Roadmap & MACC Abatement into 2027–2029 Monte Carlo Projections** to push these tightened targets into future compliance years in session memory.
- **Step 3 (Internal Carbon Pricing):** Use the **ICP Hurdle-Rate Simulator** slider (`₹500–₹3,500/tCO₂`) to evaluate long-term shadow carbon value and project avoided penalties in the Compliance Waterfall."""
        )

        st.subheader(
            "🎛️ 2027–2030 Trajectory & Growth Controls",
            help="Session-only controls: adjusting GEI tightening rate, output growth %, and MACC overlay updates 2027–2030 projections live and feeds into Sync to 2027–2029 Monte Carlo without modifying master Excel files."
        )
        rm_c1, rm_c2, rm_c3, rm_c4 = st.columns([1.5, 1.3, 1.3, 1.1])
        with rm_c1:
            rm_rate_mode = st.radio(
                "GEI Tightening Rate Mode",
                ["Auto (1–5% Facility CAGR)", "Custom Annual Reduction %"],
                index=0 if not str(st.session_state.get("rm_rate_mode", "Auto (1–5% Facility CAGR)")).startswith("Custom") else 1,
                key="rm_rate_mode",
                help="Auto derives per-plant tightening CAGR from its 2024->2026 BEE reduction rate; Custom applies a uniform annual % tightening."
            )
        with rm_c2:
            rm_custom_rate_pct = st.slider(
                "Custom GEI Tightening (%/yr)",
                min_value=0.5, max_value=8.0,
                value=float(st.session_state.get("rm_custom_rate_pct", 2.5)),
                step=0.25, key="rm_custom_rate_pct",
                disabled=not str(rm_rate_mode).startswith("Custom"),
                help="Annual % reduction applied cumulatively to statutory GEI targets from 2027 to 2030."
            )
        with rm_c3:
            rm_prod_growth_pct = st.slider(
                "Annual Production Growth (%/yr)",
                min_value=-5.0, max_value=12.0,
                value=float(st.session_state.get("rm_prod_growth_pct", 4.0)),
                step=0.5, key="rm_prod_growth_pct",
                help="Assumed compound annual production expansion rate for projecting 2030 CO2 volumes."
            )
        with rm_c4:
            rm_include_macc = st.toggle(
                "Overlay Locked MACC",
                value=bool(st.session_state.get("rm_include_macc", True)),
                key="rm_include_macc",
                help="Subtract locked MACC abatement from projected future GEI."
            )

        d1, d2, d3 = st.columns(3)
        d1.metric("Total 2030 Annual CO2 Abatement Target", f"{decarb_table['Cumulative_CO2_Abatement_t'].sum():,.0f} tCO₂", help="Total annual CO2 abatement gap between 2024 baseline and 2030 trajectory scaled by projected output.")
        d2.metric("Average Portfolio 2030 Reduction", f"{decarb_table['Reduction_to_2030_Pct'].mean():.2f}%", help="Mean percentage reduction in GEI intensity from 2024 Baseline to 2030 Target.")
        d3.metric("Installations in Roadmap", f"{len(decarb_table)}", help="Number of portfolio plants tracked through 2030.")

        sy1, sy2 = st.columns([2.2, 1.2])
        with sy1:
            if st.button("✨ Sync Roadmap & MACC Abatement into 2027–2029 Monte Carlo Projections", type="primary", use_container_width=True, key="btn_sync_roadmap_mc", help="Writes projected 2027–2029 targets & locked MACC abatement into your browser session so switching Compliance Year in the sidebar runs future simulations."):
                _sync_custom_r = str(rm_rate_mode).startswith("Custom")
                _sync_r_val = float(rm_custom_rate_pct) / 100.0
                _sync_pg_val = float(rm_prod_growth_pct) / 100.0
                _sync_incl_m = bool(rm_include_macc)
                for yr_fut in [2027, 2028, 2029]:
                    dt_y = yr_fut - 2026
                    fut_key = f"corp_overrides_{yr_fut}"
                    fut_ov = st.session_state.get(fut_key, {})
                    for _, r_m in my_base_plants.iterrows():
                        r_id_m = str(r_m["Reg_Number"])
                        b_val = float(r_m["Baseline_GEI"] or 0.0)
                        t_val = float(r_m["Target_GEI"] or 0.0)
                        prod_val = float(r_m["Actual_Production"] or r_m["Base_Production"] or 0.0)
                        ann_r = _sync_r_val if _sync_custom_r else min(max(1.0 - (t_val / b_val)**0.5 if b_val > 0 and t_val > 0 and b_val > t_val else 0.02, 0.01), 0.05)
                        tgt_y = round(t_val * ((1.0 - ann_r) ** dt_y), 4)
                        prod_y = round(prod_val * ((1.0 + _sync_pg_val) ** dt_y), 0)
                        ab_t = float(macc_ov.get(r_id_m, 0.0) or 0.0) if _sync_incl_m else 0.0
                        gei_imp = (ab_t / prod_y) if prod_y > 0 else 0.0
                        exp_gei = max(0.01, round(tgt_y - gei_imp, 4))
                        fut_ov[r_id_m] = {
                            "Baseline_GEI": b_val, "Target_GEI": tgt_y, "Base_Production": float(r_m["Base_Production"] or 0.0),
                            "Actual_Production": prod_y, "Mode_GEI": exp_gei, "Min_GEI": round(exp_gei * 0.98, 4), "Max_GEI": round(exp_gei * 1.02, 4),
                        }
                    st.session_state[fut_key] = fut_ov
                st.success("✅ Synced 2027–2029 targets & MACC abatement temporarily in this session! Switch Compliance Year in sidebar to test 2027–2029.")
        with sy2:
            if st.button("🧹 Clear 2027–2029 Synced Data", type="secondary", use_container_width=True, key="btn_clear_roadmap_mc", help="Resets temporary session projections for 2027–2029 back to blank."):
                for yr_fut in [2027, 2028, 2029]:
                    st.session_state[f"corp_overrides_{yr_fut}"] = {}
                st.info("Cleared temporary 2027–2029 projections back to blank.")

        st.subheader(
            "Facility-Level 2024–2030 GEI Tightening Schedule",
            help="Year-by-year statutory intensity pathway from 2024 Baseline through 2030 Target, compared side-by-side against Current Mode GEI."
        )
        # Crossover Year Callout: Line 1 (BEE Statutory Target) vs Line 2 (Plant Operational Trajectory)
        if not decarb_table.empty:
            _x_yrs = [y for y in ["2026", "2027", "2028", "2029", "2030"] if f"Target_{y}" in decarb_table.columns and f"Proj_GEI_{y}" in decarb_table.columns]
            _cross_yr = None
            for _xy in _x_yrs:
                if float(decarb_table[f"Proj_GEI_{_xy}"].mean()) > float(decarb_table[f"Target_{_xy}"].mean()):
                    _cross_yr = _xy
                    break
            if _cross_yr:
                st.warning(f"⚠️ **2-Line Trajectory Crossover Alert:** Under current settings, portfolio Operational GEI crosses above the tightening BEE Statutory Target in **Cycle {_cross_yr}** — schedule CapEx before {_cross_yr} to avoid deficit.")
            else:
                st.success("✅ **2-Line Trajectory Check:** Portfolio Operational & CapEx GEI stays below BEE Statutory Targets through **2030**.")
        st.dataframe(
            decarb_table.style.format({
                "2024_Base": "{:.4f}", "2025_Mid": "{:.4f}", "2026_Target": "{:.4f}",
                "Current_Actual_Proj_GEI": "{:.4f}", "Variance_vs_Target_Pct": "{:+.2f}%",
                "2027_Proj": "{:.4f}", "2028_Proj": "{:.4f}", "2029_Proj": "{:.4f}", "2030_Target": "{:.4f}",
                "Reduction_to_2030_Pct": "{:.2f}%", "Cumulative_CO2_Abatement_t": "{:,.0f}",
            }),
            column_config={"Current_Actual_Proj_GEI": st.column_config.NumberColumn(f"Mode GEI ({compliance_yr})", format="%.4f")},
            use_container_width=True, hide_index=True
        )

        years_full = [2024, 2025, 2026, 2027, 2028, 2029, 2030]
        fig_dc = go.Figure()
        if not decarb_table.empty:
            _bee_line = [
                float(decarb_table["2024_Base"].mean()),
                float(decarb_table["2025_Mid"].mean()),
                float(decarb_table["2026_Target"].mean()),
                float(decarb_table["Target_2027"].mean()) if "Target_2027" in decarb_table.columns else float(decarb_table["2027_Proj"].mean()),
                float(decarb_table["Target_2028"].mean()) if "Target_2028" in decarb_table.columns else float(decarb_table["2028_Proj"].mean()),
                float(decarb_table["Target_2029"].mean()) if "Target_2029" in decarb_table.columns else float(decarb_table["2029_Proj"].mean()),
                float(decarb_table["2030_Target"].mean()),
            ]
            _ops_line = [
                float(decarb_table["2024_Base"].mean()),
                float(decarb_table["2025_Mid"].mean()),
                float(decarb_table["Current_Actual_Proj_GEI"].mean()),
                float(decarb_table["Proj_GEI_2027"].mean()) if "Proj_GEI_2027" in decarb_table.columns else float(decarb_table["2027_Proj"].mean()),
                float(decarb_table["Proj_GEI_2028"].mean()) if "Proj_GEI_2028" in decarb_table.columns else float(decarb_table["2028_Proj"].mean()),
                float(decarb_table["Proj_GEI_2029"].mean()) if "Proj_GEI_2029" in decarb_table.columns else float(decarb_table["2029_Proj"].mean()),
                float(decarb_table["Proj_GEI_2030"].mean()) if "Proj_GEI_2030" in decarb_table.columns else float(decarb_table["2030_Target"].mean()),
            ]
            fig_dc.add_trace(go.Scatter(x=[str(y) for y in years_full], y=_bee_line, mode="lines+markers", name="Line 1: BEE Statutory Target Trajectory", line=dict(color="#dc2626", width=3, dash="dash")))
            fig_dc.add_trace(go.Scatter(x=[str(y) for y in years_full], y=_ops_line, mode="lines+markers", name="Line 2: Plant Operational & CapEx Trajectory", line=dict(color="#059669", width=3)))
        fig_dc.update_layout(title=f"{comp} — Two-Line 2030 Decarbonisation Roadmap (BEE Target vs. Plant Trajectory)", xaxis=dict(type="category", title="Year"), yaxis_title="GHG Intensity (tCO₂/t)", template=get_plotly_template(), height=420)
        st.plotly_chart(fig_dc, use_container_width=True)

        st.markdown("---")
        st.subheader(
            "🏷️ Corporate Internal Carbon Pricing (ICP) Hurdle-Rate Simulator",
            help="Evaluates the internal shadow carbon value created by your 2030 decarbonisation pipeline and charts avoided compliance outlays across WHRS, AFR/Biomass, and RE levers."
        )
        icp_c1, icp_c2 = st.columns([2, 2])
        with icp_c1:
            corp_icp = st.slider("Select Corporate Shadow Carbon Hurdle Rate (₹/tCO₂)", 500, 3500, 1500, step=100, key="corp_icp_slider", help="Internal carbon price used by corporate capital committees to evaluate green CapEx ROI.")
        tot_abate_t = float(decarb_table["Cumulative_CO2_Abatement_t"].sum())
        shadow_val_cr = (tot_abate_t * corp_icp) / 1e7
        with icp_c2:
            st.metric(f"Annual Shadow Carbon Value Created ({comp})", f"₹{shadow_val_cr:,.2f} Cr / year", f"At ₹{corp_icp:,.0f}/tCO₂ ICP", help="Implied annual carbon value = Total 2030 Annual Abatement Target × Corporate Shadow Carbon Hurdle Rate.")

        if corp_price_summary is not None and corp_effective_summary is not None:
            mcp_base = float(corp_price_summary["expected_mcp"]) if float(corp_price_summary["expected_mcp"]) > 0 else float(corp_price_cap)
            comp_def_vols = float(corp_effective_summary["total_gross_demand"])
            if comp_def_vols > 0:
                gross_pen_base = (comp_def_vols * mcp_base * 2.0) / 1e7
                whrs_sav, afr_sav, re_sav = gross_pen_base * 0.35, gross_pen_base * 0.28, gross_pen_base * 0.20
                res_outlay = max(0.0, gross_pen_base - (whrs_sav + afr_sav + re_sav))
                w_x = ["Initial Legal Penalty Risk", "WHRS Waste Heat Capex", "AFR / Biomass Fuel Switching", "Renewable Energy PPA", "Residual Market Outlay"]
                w_text = [f"₹{gross_pen_base:,.2f} Cr", f"-₹{whrs_sav:,.2f} Cr", f"-₹{afr_sav:,.2f} Cr", f"-₹{re_sav:,.2f} Cr", f"₹{res_outlay:,.2f} Cr"]
                w_y = [gross_pen_base, -whrs_sav, -afr_sav, -re_sav, res_outlay]
            else:
                comp_surp_vols = float(corp_effective_summary["total_gross_supply"])
                base_surp_cr = (comp_surp_vols * mcp_base) / 1e7
                whrs_up, afr_up, re_up = base_surp_cr * 0.35, base_surp_cr * 0.25, base_surp_cr * 0.20
                tot_surp_cr = base_surp_cr + whrs_up + afr_up + re_up
                w_x = ["Baseline Surplus CCC Value", "WHRS Additional Credits", "AFR Expansion Surplus", "RE Substitution Surplus", "Total Monetizable Portfolio"]
                w_text = [f"₹{base_surp_cr:,.2f} Cr", f"+₹{whrs_up:,.2f} Cr", f"+₹{afr_up:,.2f} Cr", f"+₹{re_up:,.2f} Cr", f"₹{tot_surp_cr:,.2f} Cr"]
                w_y = [base_surp_cr, whrs_up, afr_up, re_up, tot_surp_cr]

            fig_waterfall = go.Figure(go.Waterfall(
                name="Compliance Waterfall", orientation="v", measure=["relative", "relative", "relative", "relative", "total"],
                x=w_x, textposition="outside", text=w_text, y=w_y,
                connector={"line": {"color": "#94a3b8"}}, decreasing={"marker": {"color": "#059669"}},
                increasing={"marker": {"color": "#dc2626" if comp_def_vols > 0 else "#059669"}}, totals={"marker": {"color": "#0284c7"}}
            ))
            fig_waterfall.update_layout(title="Avoided Penalty & Outlay Waterfall via Internal Decarbonisation (₹ Crores)", template=get_plotly_template(), height=400)
            st.plotly_chart(fig_waterfall, use_container_width=True)
        else:
            st.info("⏳ Click **🚀 Execute Full Market Settlement** above to render the Avoided Penalty & Outlay Waterfall against live clearing prices.")

    # =========================================================================
    # TAB 4: CCC Monte Carlo (10,000 Stochastic Iterations)
    # =========================================================================
    elif False: # Legacy NAV_TABS[4] merged into UNIFIED_TABS[2] Deep Analytics
        render_tab_guide(
            f"⚡ CCC Monte Carlo Simulation (Demand & Supply) — {comp}",
            "10,000 PERT Stochastic Iterations • Compliance Deficits & Surplus Probability Distributions",
            """### 📘 Comprehensive Module Guide: CCC Monte Carlo Simulation
**1. Concept & Statistical Methodology:**
Simulates **10,000 operational scenarios** simultaneously across all **248 Indian Designated Consumer facilities** using Triangular PERT distributions defined by `Min GEI`, `Mode GEI`, and `Max GEI`.

**2. Zero-Variance Audited Lock:**
If you enter audited **Verified Emissions (tCO₂)** in **Tab 1**, CLIC locks `Min = Mode = Max GEI` for that installation (zero variance / exact deterministic CCCs) while peer plants nationwide continue to vary stochastically.

**3. Interpreting Columns (`Pre-MACC Baseline`):**
- **`P10_Net_Position` ↔ `P90_Net_Position`:** 10th-percentile (conservative/adverse) to 90th-percentile (favorable) CCC balance.
- **`Chance_of_Shortfall`:** Percentage of the 10,000 iterations where the plant ends in compliance deficit (`Achieved GEI > Target GEI`)."""
        )
        if corp_my_res is not None and corp_my_summary is not None:
            st.caption(f"10,000 iterations across {corp_full_summary['n_plants']} national facilities (Year {compliance_yr}, Banking {banking_carry_pct}%, CUF Shock {cuf_shock_val}%).")
            _macc_ab_t4 = float((corp_effective_summary or {}).get("total_macc_abated", 0.0) or 0.0)
            if _macc_ab_t4 > 0:
                _eff_net_t4 = float(corp_effective_summary.get("total_mean_net", 0.0))
                st.info(f"ℹ️ **Pre-MACC Baseline Shown Below:** Note that **{_macc_ab_t4:,.0f} tCO₂** internal MACC abatement is locked in Tab 2, shifting effective portfolio balance from **{corp_my_summary['total_mean_net']:+,.0f} CCC** to **{_eff_net_t4:+,.0f} CCC** in Executive Summary.")

            st.subheader(
                "Facility-Level Monte Carlo Distribution & Shortfall Odds (10,000 Draws)",
                help="Stochastic compliance position by plant showing P10, Median (P50), P90, and probability of finishing in deficit prior to MACC project offsets."
            )
            st.dataframe(
                corp_my_res[[
                    "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Mode_GEI",
                    "Mean_Net_Position_CCC", "P10_Net_Position", "Median_Net_Position", "P90_Net_Position",
                    "Chance_of_Shortfall", "Expected_Purchases_Demand", "Expected_Credits_Surplus"
                ]].style.format({
                    "Baseline_GEI": "{:.4f}", "Target_GEI": "{:.4f}", "Mode_GEI": "{:.4f}",
                    "Mean_Net_Position_CCC": "{:+,.0f}",
                    "P10_Net_Position": "{:+,.0f}", "Median_Net_Position": "{:+,.0f}", "P90_Net_Position": "{:+,.0f}",
                    "Chance_of_Shortfall": "{:.1%}", "Expected_Purchases_Demand": "{:,.0f}", "Expected_Credits_Surplus": "{:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

            st.subheader(
                "Stochastic Net Compliance Position Chart",
                help="Green bars denote installations earning net surplus CCCs; red bars indicate deficit facilities needing CCC purchases or MACC projects."
            )
            fig_bar = go.Figure()
            colors = ["#059669" if v >= 0 else "#dc2626" for v in corp_my_res["Mean_Net_Position_CCC"]]
            fig_bar.add_trace(go.Bar(x=corp_my_res["Reg_Number"], y=corp_my_res["Mean_Net_Position_CCC"], marker_color=colors, hovertemplate="Plant: %{x}<br>Net CCC: %{y:+,.0f}<extra></extra>"))
            fig_bar.update_layout(title=f"{comp} — Net CCC Surplus/Deficit Position by Facility", xaxis_title="Registration Number", yaxis_title="Net Position (CCC)", template=get_plotly_template(), height=380)
            st.plotly_chart(fig_bar, use_container_width=True)
        else:
            _render_sim_pending_prompt("tab4")

    # =========================================================================
    # TAB 5: Price Discovery & Exposure
    # =========================================================================
    elif False: # Legacy NAV_TABS[5] merged into UNIFIED_TABS[2] Deep Analytics
        render_tab_guide(
            f"💰 Price Discovery & Financial Exposure — {comp}",
            "5,000 Sealed Double-Auction Clearing Sessions • Forbearance Breach Stress Test • Treasury Risk",
            """### 📘 Comprehensive Module Guide: Price Discovery & Exposure
**1. Concept & Exchange Mechanics:**
Power exchanges (`PXIL / IEX`) aggregate sell offers (ascending) and buy bids (descending) across **248 regulated Indian industrial plants** and clear each session uniformly using the **Sealed Double-Auction Clearing** mechanism bounded between **Floor Price** and statutory **Forbearance Price**. Buyer bids never exceed each plant's internal Marginal Abatement Cost (`MAC`).

**2. Step-by-Step Workflow:**
- **Step 1 (Clearing Corridor & P90):** Inspect the **Expected MCP**, **Median (50/50)**, and **90% Treasury Ceiling (P90)**. Treasury teams should budget at the P90 ceiling to cover 90% of simulated outcomes.
- **Step 2 (Forbearance Breach Stress Test):** Expand the **Forbearance Price Breach Stress Test** slider to quantify exchange clearing and purchase outlay if severe scarcity raises ceiling limits.
- **Step 3 (Tranches & Registry):** Review the **35% Q1 / 35% Q2 / 30% Q3** buying tranches and inspect the 5 charts & facility cashflow table below.

**3. Key Equations:**
- `Breach Outlay Impact = Post-MACC Deficit CCCs × (Stressed MCP − Expected MCP)`"""
        )
        if corp_price_summary is not None and corp_effective_res is not None:
            emcp = float(corp_price_summary["expected_mcp"])
            p10mcp = float(corp_price_summary.get("p10", emcp))
            p90mcp = float(corp_price_summary["p90"])
            mkt_fill_t5 = float(corp_price_summary.get("mkt_fill_rate", 1.0))
            _pen_px_t5 = emcp if emcp > 0 else float(corp_price_cap)
            tot_purch_dem = float(corp_effective_res["Expected_Purchases_Demand"].sum())
            _unfilled_t5 = tot_purch_dem * (1.0 - mkt_fill_t5)
            _unfilled_pen_t5 = _unfilled_t5 * _pen_px_t5 * 2.0
            tot_cost = (tot_purch_dem * mkt_fill_t5 * emcp) + _unfilled_pen_t5
            cap_tot_outlay = tot_purch_dem * float(corp_price_cap)
            penalty_exposure = tot_purch_dem * _pen_px_t5 * 2.0

            st.subheader(
                "1️⃣ Market Clearing Price Distribution (5,000 Sessions)",
                help="Across 5,000 simulated sealed double-auction clearings, P50 is the 50/50 median, Expected MCP is the expected mean price, and P90 Safe Ceiling covers 90% of simulated market outcomes."
            )
            p1, p2, p3, p4 = st.columns(4)
            p1.metric("Expected MCP", f"₹{emcp:.0f}/CCC", f"P10–P90 Band: ₹{p10mcp:.0f} to ₹{p90mcp:.0f}" if emcp > 0 else "No Exchange Trade (0 Liquidity)", help="Expected Market Clearing Price across 5,000 MACC-anchored rational bidding sessions.")
            p2.metric("Midpoint Price (50/50)", f"₹{corp_price_summary['p50']:.0f}/CCC", "50% probability below", help="Median clearing price across all 5,000 auction sessions.")
            p3.metric("90% Treasury Ceiling (P90)", f"₹{p90mcp:.0f}/CCC", f"Forbearance Price: ₹{corp_price_cap:,.0f}/CCC", help="Conservative budget cap; 90% of simulated auctions clear at or below this price.")
            p4.metric("Market Fill Rate", f"{mkt_fill_t5*100:.1f}%", f"Unfilled @ 2x Fine: ₹{_unfilled_pen_t5/1e7:,.2f} Cr", help="Share of market buy demand filled by available spot credits. Unfilled demand triggers 2x Section 14A penalty.")

            with st.expander(f"🛡️ Forbearance Price Breach Stress Test (Statutory Ceiling = ₹{corp_price_cap:,.0f}/CCC)", expanded=False):
                st.markdown(
                    "Simulate market clearing if severe CCC scarcity pushes clearing prices past the current **Forbearance Price**:",
                    help="Re-runs all 5,000 sealed double-auction sessions using a raised Forbearance Price ceiling to stress-test treasury cashflow and procurement risk."
                )
                breach_px = st.slider(
                    "Stress-Test Elevated Forbearance Price (₹/CCC)",
                    min_value=int(corp_price_cap), max_value=5000,
                    value=int(min(5000, max(int(corp_price_cap) + 400, round(corp_price_cap * 1.5 / 25) * 25))),
                    step=25, key="corp_breach_px_slider",
                    help="Test higher ceiling levels above the current statutory Forbearance Price."
                )
                full_res_df_b = _ss("corp_full_res_df")
                bank_f_b = max(0.0, 1.0 - float(banking_carry_pct) / 100.0)
                dem_b = full_res_df_b["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
                sup_b = full_res_df_b["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * bank_f_b
                macc_caps_b_list = []
                for idx_pb, rb in full_res_df_b.iterrows():
                    _ab_b = float(macc_ov.get(rb["Reg_Number"], 0.0) or 0.0)
                    if _ab_b > 0:
                        if dem_b[idx_pb] > 0:
                            rem_b = dem_b[idx_pb] - _ab_b
                            dem_b[idx_pb] = max(0.0, rem_b)
                            if rem_b < 0: sup_b[idx_pb] += abs(rem_b)
                        else:
                            sup_b[idx_pb] += _ab_b
                    _bem_b = (rb["Actual_Production"] or 0) * (rb["Baseline_GEI"] or 0)
                    _mt_b = compute_plant_macc_table(rb.get("Sector", "Cement"), _bem_b, macc_data, sector_emissions)
                    macc_caps_b_list.append(get_marginal_abatement_cap(_mt_b, float(dem_b[idx_pb]), float(corp_price_floor), float(breach_px)))
                breach_ps, _, _, _, _, _ = _cached_run_price_disc(
                    dem_b, sup_b, float(corp_price_floor), float(breach_px),
                    N_PRICE_SESSIONS, SEED, corp_engine, np.array(macc_caps_b_list, dtype=float), (), ()
                )
                b_emcp = float(breach_ps["expected_mcp"])
                b_p90 = float(breach_ps["p90"])
                b_outlay = tot_purch_dem * b_emcp

                bc1, bc2, bc3, bc4 = st.columns(4)
                bc1.metric(f"Stressed MCP (Forbearance ₹{breach_px})", f"₹{b_emcp:,.0f}/CCC", f"+₹{b_emcp - emcp:,.0f} vs Base", delta_color="inverse", help="Re-cleared expected market price at the elevated Forbearance threshold.")
                bc2.metric("Stressed P90 Ceiling", f"₹{b_p90:,.0f}/CCC", f"+₹{b_p90 - p90mcp:,.0f} vs Base", delta_color="inverse", help="Stressed 90th-percentile price ceiling.")
                bc3.metric("Stressed Buy Outlay", f"₹{b_outlay/1e7:,.2f} Cr", f"+₹{(b_outlay - tot_cost)/1e7:,.2f} Cr extra", delta_color="inverse", help="Post-MACC purchase expenditure under elevated ceiling clearing.")
                bc4.metric("Current Forbearance / 2x Fine", f"₹{cap_tot_outlay/1e7:,.2f} Cr", f"Sec 14A 2x Fine: ₹{penalty_exposure/1e7:,.2f} Cr", delta_color="inverse", help="Outlay at current statutory Forbearance Price vs Section 14A non-compliance penalty.")

            with st.expander("🏦 Per-Reg-ID CCC Inventory Ledger & Monthly Post-Trade Exchange Ticker (PAT-Modeled)", expanded=True):
                st.markdown(
                    "Track **Credits Already Bought / Held** & **Weighted Average Buy Price** against remaining open exposure, alongside PAT-style monthly auction disclosures:",
                    help="Under BEE rules, each Deficit plant must surrender independently (no inter-plant netting). Live BEE / Grid-India Registry API sync activates upon statutory launch."
                )
                # Per-Reg-ID Inventory Entry
                _ic1, _ic2, _ic3 = st.columns([1.8, 1.0, 1.0])
                _inv_reg_map = {str(r["Reg_Number"]): f"{str(r['Plant'])[:26]} ({r['Reg_Number']})" for _, r in corp_effective_res.iterrows()}
                _inv_reg = _ic1.selectbox("Update Facility Inventory", options=list(_inv_reg_map.keys()), format_func=lambda k: _inv_reg_map[k], key=f"inv_reg_sel_{comp}")
                _cur_inv = st.session_state["corp_ccc_inventory"].get(_inv_reg, {"bought_held": 0.0, "avg_buy_price": float(emcp)})
                _in_bh = _ic2.number_input("Credits Bought / Held (CCC)", min_value=0.0, value=float(_cur_inv.get("bought_held", 0.0)), step=500.0, key=f"inv_bh_{comp}_{_inv_reg}")
                _in_apx = _ic3.number_input("Weighted Avg Buy Price (₹)", min_value=0.0, value=float(_cur_inv.get("avg_buy_price", emcp)), step=25.0, key=f"inv_apx_{comp}_{_inv_reg}")
                if st.button("💾 Save Facility Inventory", key=f"btn_save_inv_{comp}"):
                    st.session_state["corp_ccc_inventory"][_inv_reg] = {"bought_held": float(_in_bh), "avg_buy_price": float(_in_apx)}
                    st.rerun()

                _v2_inv_df = build_ccc_inventory_df(corp_effective_res, st.session_state["corp_ccc_inventory"])
                st.dataframe(
                    _v2_inv_df.style.format({
                        "Projected_Net_CCC": "{:+,.0f}", "Credits_Bought_Held": "{:,.0f}",
                        "Weighted_Avg_Buy_INR": "₹{:,.0f}", "Remaining_Open_CCC": "{:+,.0f}",
                        "Committed_Spend_INR": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )

                st.markdown("**📈 Monthly Post-Trade Exchange Ticker (Modeled on PAT Cycle II & III ESCerts Disclosures)**")
                _msess = load_monthly_auctions()
                _msig = compute_monthly_tranche_signal(_msess)
                st.info(f"**Tranche Signal:** {_msig['signal']} — {_msig['detail']}")
                if _msess:
                    _mdf = pd.DataFrame(_msess)
                    st.dataframe(
                        _mdf[["session_id", "date", "mcp_inr", "sell_bid_qty", "purchase_bid_qty", "mcv_cleared", "participants", "status"]].style.format({
                            "mcp_inr": "₹{:,.0f}", "sell_bid_qty": "{:,.0f}", "purchase_bid_qty": "{:,.0f}", "mcv_cleared": "{:,.0f}"
                        }),
                        use_container_width=True, hide_index=True
                    )
                    fig_m = go.Figure()
                    fig_m.add_trace(go.Scatter(x=_mdf["session_id"], y=_mdf["mcp_inr"], mode="lines+markers", name="Monthly Clearing MCP (₹)", line=dict(color="#059669", width=3)))
                    fig_m.add_hline(y=float(corp_price_summary.get("p10", emcp)), line_dash="dot", line_color="#0284c7", annotation_text="CLIC P10")
                    fig_m.add_hline(y=float(corp_price_summary.get("p90", emcp)), line_dash="dot", line_color="#dc2626", annotation_text="CLIC P90")
                    fig_m.update_layout(title="Monthly Exchange MCP vs. CLIC P10–P90 Corridor", yaxis_title="₹ / CCC", template=get_plotly_template(), height=260, margin=dict(t=35, b=20))
                    st.plotly_chart(fig_m, use_container_width=True)

                inv_df = corp_effective_res[["Reg_Number", "Plant", "Expected_Credits_Surplus", "Expected_Purchases_Demand"]].copy()
                inv_df["Banked Carry-Forward (CCC)"] = inv_df["Expected_Credits_Surplus"] * (float(banking_carry_pct) / 100.0)
                inv_df["Available to Sell (CCC)"] = inv_df["Expected_Credits_Surplus"] - inv_df["Banked Carry-Forward (CCC)"]
                inv_df["Q1 Buy 35% (CCC)"] = inv_df["Expected_Purchases_Demand"] * 0.35
                inv_df["Q2 Buy 35% (CCC)"] = inv_df["Expected_Purchases_Demand"] * 0.35
                inv_df["Q3 Buy 30% (CCC)"] = inv_df["Expected_Purchases_Demand"] * 0.30
                inv_df["Registry Status"] = np.where(inv_df["Expected_Purchases_Demand"] > 0, "Pending Exchange Surrender", "Surplus Eligible for Issuance")
                st.dataframe(
                    inv_df.style.format({
                        "Expected_Credits_Surplus": "{:,.0f}", "Banked Carry-Forward (CCC)": "{:,.0f}",
                        "Available to Sell (CCC)": "{:,.0f}", "Expected_Purchases_Demand": "{:,.0f}",
                        "Q1 Buy 35% (CCC)": "{:,.0f}", "Q2 Buy 35% (CCC)": "{:,.0f}", "Q3 Buy 30% (CCC)": "{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )

            st.subheader(
                "2️⃣ Market Clearing & Treasury Execution Charts",
                help="Interactive exchange clearing curves, confidence intervals, variance drivers, and procurement execution windows. (Full plant-level ledger is in Tab 0 Executive Summary.)"
            )

            if corp_curves_df is not None:
                st.markdown("**1. Supply vs. Demand Intersection**", help="Blue = aggregate buy demand from all deficit entities; Red = aggregate sell supply from surplus entities. The intersection diamond marks uniform equilibrium MCP.", width="content")
                fig_mo = go.Figure()
                fig_mo.add_trace(go.Scatter(x=corp_curves_df["Avg_Demand"], y=corp_curves_df["Price_Tick_INR"], mode="lines", name="Market Demand (Buyers)", line=dict(color="#0284c7", width=3)))
                fig_mo.add_trace(go.Scatter(x=corp_curves_df["Avg_Supply"], y=corp_curves_df["Price_Tick_INR"], mode="lines", name="Market Supply (Sellers)", line=dict(color="#e11d48", width=3)))
                fig_mo.add_trace(go.Scatter(x=[corp_price_summary["avg_cleared_volume"]], y=[emcp], mode="markers", name="Expected MCP", marker=dict(color="#059669", size=14, symbol="diamond")))
                fig_mo.update_layout(xaxis_title="Volume (CCCs)", yaxis_title="Price (₹)", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=360, margin=dict(t=20, b=30))
                st.plotly_chart(fig_mo, use_container_width=True)

            if corp_price_tick_df is not None:
                st.markdown("**2. Clearing Price Clustering & Cleared Volume**", help="Shows how frequently each ₹25 price tick cleared across 5,000 sessions alongside expected traded volume.", width="content")
                fig_mp = make_subplots(specs=[[{"secondary_y": True}]])
                fig_mp.add_trace(go.Bar(x=corp_price_tick_df["Price_Tick_INR"], y=corp_price_tick_df["Assigned_Probability"] * 100, name="Likelihood (%)", marker_color="#0284c7"), secondary_y=False)
                fig_mp.add_trace(go.Scatter(x=corp_price_tick_df["Price_Tick_INR"], y=corp_price_tick_df["Avg_Cleared_Volume"], mode="lines+markers", name="Volume Traded", line=dict(color="#f59e0b", width=3)), secondary_y=True)
                fig_mp.add_vline(x=emcp, line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"Expected ₹{emcp:.0f}")
                fig_mp.add_vline(x=p90mcp, line=dict(color="#dc2626", width=2, dash="dot"), annotation_text=f"90% Ceiling ₹{p90mcp:.0f}")
                fig_mp.update_layout(template=get_plotly_template(), height=360, margin=dict(t=20, b=30))
                st.plotly_chart(fig_mp, use_container_width=True)

            st.markdown("**3. Budget Confidence Curve (Cumulative CDF)**", help="Budgeting at P50 leaves a 50% overrun probability; provisioning at the red P90 Safe Ceiling covers 90% of simulated clearing scenarios.", width="content")
            fig_cdf = go.Figure()
            s_m = np.sort(corp_sim_mcps) if (corp_sim_mcps is not None and len(corp_sim_mcps) > 0) else np.array([emcp])
            cdf_y = np.arange(1, len(s_m) + 1) / len(s_m) * 100.0
            fig_cdf.add_trace(go.Scatter(x=s_m, y=cdf_y, mode="lines", name="Confidence Curve", line=dict(color="#7c3aed", width=3)))
            fig_cdf.add_vline(x=corp_price_summary["p50"], line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"50/50 ₹{corp_price_summary['p50']:.0f}")
            fig_cdf.add_vline(x=p90mcp, line=dict(color="#dc2626", width=2, dash="dot"), annotation_text=f"90% Ceiling ₹{p90mcp:.0f}")
            fig_cdf.update_layout(xaxis_title="Credit Price (₹/CCC)", yaxis_title="Confidence Level (%)", template=get_plotly_template(), height=360, margin=dict(t=20, b=30))
            st.plotly_chart(fig_cdf, use_container_width=True)

            tot_p_dem = float(tot_purch_dem)
            base_outlay_cr = (tot_p_dem * _pen_px_t5) / 1e7
            sens_factors = [
                ("Production Swings (±10% Output)", (tot_p_dem * 1.10 * _pen_px_t5)/1e7 - base_outlay_cr, -((tot_p_dem * 0.90 * _pen_px_t5)/1e7 - base_outlay_cr)),
                ("Market Price Squeeze (P90 vs MCP)", ((tot_p_dem * p90mcp)/1e7 - (tot_p_dem * emcp)/1e7) if (tot_p_dem > 0 and emcp > 0) else base_outlay_cr * 0.15, -(((tot_p_dem * corp_price_summary['p50'])/1e7 - (tot_p_dem * emcp)/1e7) if (tot_p_dem > 0 and emcp > 0) else -base_outlay_cr * 0.10)),
                ("Competitor Banking Withholding", base_outlay_cr * 0.22, -base_outlay_cr * 0.12),
                ("MACC Commissioning Delay (+6M)", base_outlay_cr * 0.18, -base_outlay_cr * 0.08),
                ("Target Tightening (+1.5%/yr)", base_outlay_cr * 0.15, -base_outlay_cr * 0.06),
            ]
            st.markdown("**4. Top 5 Budget Variance Drivers**", help="Ranks macro sensitivity of compliance outlay in ₹ Crores. Red = downside cost expansion; Green = favorable cost reduction.", width="content")
            fig_tornado = go.Figure()
            fig_tornado.add_trace(go.Bar(y=[s[0] for s in sens_factors], x=[max(0.01, float(s[1])) for s in sens_factors], orientation='h', name='Cost Risk (+₹ Cr)', marker_color='#dc2626'))
            fig_tornado.add_trace(go.Bar(y=[s[0] for s in sens_factors], x=[-max(0.01, float(s[2])) for s in sens_factors], orientation='h', name='Savings (-₹ Cr)', marker_color='#059669'))
            fig_tornado.update_layout(barmode='relative', xaxis_title="Impact on Annual Carbon Budget (₹ Crores)", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=360, margin=dict(t=20, b=30), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(fig_tornado, use_container_width=True)

            st.markdown("**5. Quarterly Procurement Windows (Avoiding July Deadline Squeeze)**", help="Phased 35% Q1 / 35% Q2 / 30% Q3 purchasing mitigates late-cycle liquidity squeezes approaching the July 31 BEE true-up deadline.", width="content")
            q_months = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre-Audit)", "Apr (Q3 Close)", "Jun (True-Up Rush)", "Jul 31 (Deadline)"]
            sim_mcp_curve = [corp_price_summary["p50"] * 0.96, corp_price_summary["p50"], emcp * 0.98, emcp, emcp * 1.06, p90mcp * 0.92, p90mcp]
            rec_tranches = [35.0, 0.0, 35.0, 0.0, 30.0, 0.0, 0.0]
            fig_tranche = make_subplots(specs=[[{"secondary_y": True}]])
            fig_tranche.add_trace(go.Bar(x=q_months, y=rec_tranches, name="Recommended Tranche (%)", marker_color="#0284c7", opacity=0.85), secondary_y=False)
            fig_tranche.add_trace(go.Scatter(x=q_months, y=sim_mcp_curve, mode="lines+markers", name="Seasonal Price Trajectory (₹/CCC)", line=dict(color="#e11d48", width=3)), secondary_y=True)
            fig_tranche.add_hline(y=p90mcp, line=dict(color="#dc2626", width=2, dash="dash"), annotation_text=f"90% Ceiling ₹{p90mcp:.0f}", secondary_y=True)
            fig_tranche.update_layout(template=get_plotly_template(), height=380, margin=dict(t=20, b=30), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            fig_tranche.update_yaxes(title_text="Tranche Volume (%)", secondary_y=False, range=[0, 60])
            fig_tranche.update_yaxes(title_text="Credit Price (₹/CCC)", secondary_y=True)
            st.plotly_chart(fig_tranche, use_container_width=True)
        else:
            _render_sim_pending_prompt("tab5")

    # =========================================================================
    # TAB 6: Market & Sector Analytics (All 248 Obligated Facilities)
    # =========================================================================
    elif active_tab == UNIFIED_TABS[4]:
        render_tab_guide(
            f"📈 National Market & Sector Analytics — {comp} vs. 248 Peers",
            "National Market Demand & Supply Balance • Sector-Wise Performance • Peer Intensity Benchmarks",
            """### 📘 Comprehensive Module Guide: Market & Sector Analytics
**1. Concept & National Context:**
CCCs clear across all regulated Indian Designated Consumer sectors combined (`Cement`, `Aluminium`, `Chlor-Alkali`, `Pulp & Paper`). Knowing whether the national market sits in structural **Surplus** or **Deficit** tells treasuries whether clearing prices will gravitate toward Floor Price or Forbearance Price.

**2. Key Metrics Explained:**
- **Liquidity Coverage Ratio:** `(National Surplus Supply ÷ National Buy Demand) × 100%`. Above 100% indicates ample credit supply.
- **Relative Efficiency vs Peers:** Compares your company's Baseline Intensity directly against the national sectoral average."""
        )
        if corp_full_res_df is not None and corp_full_summary is not None:
            market_df = build_market_analysis_sheet(sim_market_df, corp_full_res_df, corp_full_summary)
            sec_table = build_sector_summary_table(sim_market_df, corp_full_res_df)

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Market Demand", f"{market_df.iloc[0]['Value']:,.0f} CCC", help="Total credit purchases needed by all deficit plants across India.")
            k2.metric("Total Market Supply", f"{market_df.iloc[1]['Value']:,.0f} CCC", help="Total banking-adjusted surplus certificates available nationally.")
            k3.metric("Net Macro Balance", f"{market_df.iloc[2]['Value']:,.0f} CCC", help="National Supply minus Demand (positive = market surplus; negative = market shortage).")
            k4.metric("Liquidity Coverage Ratio", f"{market_df.iloc[4]['Value']:.1f}%", help="National Supply divided by National Demand (%).")

            st.subheader(
                "Sector-Wise Production, Emissions & Credit Balance",
                help="Macroeconomic comparison of 2024 vs 2026 production volumes, emissions, and net CCC positions across all regulated industrial sectors."
            )
            st.dataframe(
                sec_table.style.format({
                    "Production_2024": "{:,.0f}", "Production_2026": "{:,.0f}", "Prod_Change_Pct": "{:+.2f}%",
                    "Emissions_2024_tCO2": "{:,.0f}", "Emissions_2026_tCO2": "{:,.0f}", "Emissions_Change_Pct": "{:+.2f}%",
                    "Expected_Purchases_CCC": "{:,.0f}", "Expected_Credits_CCC": "{:,.0f}", "Net_CCC_Balance": "{:+,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

            comp_sec = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns else "Cement"
            sec_peers = sim_market_df[sim_market_df["Sector"] == comp_sec]
            avg_sec_bgei = sec_peers["Baseline_GEI"].mean()
            avg_my_bgei = my_active_plants["Baseline_GEI"].mean()

            st.subheader(
                f"📊 {comp} vs. Sector Peer Benchmark ({comp_sec})",
                help="Compares your company's baseline GHG intensity against peer facilities operating in the same CCTS industrial sector."
            )
            b1, b2, b3 = st.columns(3)
            b1.metric(f"Your Average Baseline GEI ({comp_sec})", f"{avg_my_bgei:.4f}", help="Mean 2024 Baseline GEI across your company's installations.")
            b2.metric(f"Sector Peer Average GEI ({comp_sec})", f"{avg_sec_bgei:.4f}", help="National average 2024 Baseline GEI across all peer plants in this sector.")
            b3.metric("Relative Efficiency vs Peers", f"{((avg_my_bgei - avg_sec_bgei) / avg_sec_bgei) * 100:+.1f}%",
                      delta="Cleaner than peers" if avg_my_bgei < avg_sec_bgei else "Higher intensity than peers", delta_color="inverse",
                      help="Negative (-) percentage indicates your fleet operates at lower carbon intensity than sector peers.")

            # Sector Peer Leaderboard (Privacy-Safe: Ranks & Top/Bottom 5 WITHOUT Competitor Numbers)
            _lb = build_sector_peer_leaderboard(corp_full_res_df, comp_sec, set(my_active_plants["Reg_Number"].astype(str)))
            if not _lb.get("empty", True):
                st.divider()
                st.subheader(f"🏆 {comp_sec} Sector Peer Ranking & Band Position", help="Shows your plant's rank within the sector and Top 5 / Bottom 5 performers without exposing any competitor numbers.")

                # Compute exact sector rank of user's own plants by Baseline GEI (lowest GEI = Rank #1)
                _sec_rank_df = corp_full_res_df[
                    (corp_full_res_df["Sector"].astype(str).str.lower() == str(comp_sec).lower()) &
                    (corp_full_res_df["Baseline_GEI"].fillna(0) > 0)
                ].sort_values("Baseline_GEI", ascending=True).reset_index(drop=True)
                _n_sec_tot = len(_sec_rank_df)
                _own_ranks = []
                for _ri, _rr in _sec_rank_df.iterrows():
                    if str(_rr["Reg_Number"]) in set(my_active_plants["Reg_Number"].astype(str)):
                        _own_ranks.append(f"{_rr['Plant']} ({_rr['Reg_Number']}): **Rank #{_ri + 1} of {_n_sec_tot}**")
                if _own_ranks:
                    st.success("🏅 **Your Facility Sector Rankings (1 = Cleanest Intensity):** " + " • ".join(_own_ranks))

                t_c1, t_c2 = st.columns(2)
                with t_c1:
                    st.markdown("**🟢 Top 5 Cleanest Performers**")
                    _t5_raw = _sec_rank_df.head(5)[["Company", "Plant", "Reg_Number"]].copy()
                    _t5_raw.insert(0, "Sector Rank", [f"#{i}" for i in range(1, len(_t5_raw) + 1)])
                    _t5_raw.rename(columns={"Reg_Number": "Reg ID"}, inplace=True)
                    st.dataframe(_t5_raw, use_container_width=True, hide_index=True)
                with t_c2:
                    st.markdown("**🔴 Bottom 5 Highest-Intensity Performers**")
                    _b5_raw = _sec_rank_df.tail(5).iloc[::-1][["Company", "Plant", "Reg_Number"]].copy()
                    _b5_raw.insert(0, "Sector Rank", [f"#{max(1, _n_sec_tot - i)}" for i in range(len(_b5_raw))])
                    _b5_raw.rename(columns={"Reg_Number": "Reg ID"}, inplace=True)
                    st.dataframe(_b5_raw, use_container_width=True, hide_index=True)
        else:
            _render_sim_pending_prompt("tab6")
        st.divider()
        if st.button("Next: 6️⃣ CBAM Export Shield →", type="primary", use_container_width=True, key="wiz_s5_next"):
            st.session_state["_wiz_nav_next"] = UNIFIED_TABS[5]
            st.rerun()

    # =========================================================================
    # TAB 7: CBAM Export Exposure (Strict Opt-In, Default OFF / 0%)
    # =========================================================================
    if active_tab == UNIFIED_TABS[5]:
        render_tab_guide(
            "🌍 Export Exposure — Carbon Border Adjustment Mechanism (CBAM)",
            "Cross-Border Carbon Liability (EU & UK CBAM) • Opt-In For Exporting Entities Only (Default OFF / 0%)",
            """### 📘 Comprehensive Module Guide: CBAM Export Exposure
**1. Concept & Applicability:**
Under **EU Regulation 2023/956 (EU CBAM)** and **UK CBAM (2027)**, border carbon tariffs apply **strictly to industrial goods physically exported to European Union or United Kingdom ports**. Purely domestic producers (`0%` exports to EU/UK) incur zero CBAM liability.

**2. Step-by-Step Workflow:**
- **Step 1 (Opt-In Applicability):** Keep **`This entity exports CBAM-covered goods`** toggled **OFF** for purely domestic companies (`₹0.00 Cr` exposure, CBAM tables omitted from Tab 8 & PDF). Toggle **ON** only for exporting entities.
- **Step 2 (Regime & Export Share):** Select **EU CBAM** or **UK CBAM**, verify ETS carbon price & FX rate, and set the **Export Share (%)** slider (starts at `0%`).
- **Step 3 (Article 9 Relief):** Inspect net payable border tax after deducting Indian CCTS compliance costs.

**3. Key Equation (Article 9):**
`Net CBAM Payable = (EU/UK ETS Price − Indian CCTS Effective Carbon Price) × Exported Embedded Emissions`"""
        )
        cbam_enabled = st.toggle(
            "This entity exports CBAM-covered goods to the EU or United Kingdom",
            value=bool(st.session_state.get("corp_cbam_enabled", False)),
            key="corp_cbam_enabled",
            help="Leave OFF for purely domestic producers (e.g. domestic cement/steel). Turning ON activates CBAM liability modeling and includes Article 9 export schedules in Tab 8 and your PDF."
        )
        if not cbam_enabled:
            st.success("🏢 **Domestic Compliance Only (`0%` EU/UK Export Exposure Applied):** No border carbon adjustment tax is calculated, and CBAM sections are cleanly omitted from Tab 8 & your Executive Advisory PDF.")
        else:
            if corp_effective_res is None or corp_price_summary is None:
                _render_sim_pending_prompt("tab7")
            else:
                mcp_val = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
                cbam_regime = st.selectbox("Select CBAM Regime", ["🇪🇺 EU CBAM (European Union)", "🇬🇧 UK CBAM (United Kingdom)"], index=0, key="corp_cbam_regime_select", help="Choose the export destination regime.")
                is_eu = "EU CBAM" in cbam_regime
                if is_eu:
                    c1, c2, c3 = st.columns(3)
                    eu_ets_px = c1.number_input("EU ETS Carbon Price (€/tCO₂)", min_value=10.0, max_value=250.0, value=85.0, step=1.0, key="corp_cbam_eu_ets", help="Prevailing EU ETS spot allowance price (€/tCO2).")
                    eur_inr = c2.number_input("EUR / INR Exchange Rate (₹/€)", min_value=50.0, max_value=150.0, value=90.0, step=0.5, key="corp_cbam_eur_inr", help="Exchange rate used to convert € tariffs into INR.")
                    eu_exp = c3.slider("EU Export Share of Production (%)", min_value=0, max_value=100, value=int(st.session_state.get("corp_cbam_eu_exp", 0)), step=1, key="corp_cbam_eu_exp", help="Percentage of facility output exported to EU ports (defaults to 0%).")
                    uk_exp, uk_cbam_rt, gbp_inr = 0.0, 0.0, 106.0
                else:
                    c1, c2, c3 = st.columns(3)
                    uk_cbam_rt = c1.number_input("UK CBAM Carbon Price (£/tCO₂)", min_value=10.0, max_value=250.0, value=45.0, step=0.5, key="corp_cbam_uk_rate", help="UK CBAM levy rate (£/tCO2).")
                    gbp_inr = c2.number_input("GBP / INR Exchange Rate (₹/£)", min_value=60.0, max_value=180.0, value=106.0, step=0.5, key="corp_cbam_gbp_inr", help="Exchange rate used to convert £ tariffs into INR.")
                    uk_exp = c3.slider("UK Export Share of Production (%)", min_value=0, max_value=100, value=int(st.session_state.get("corp_cbam_uk_exp", 0)), step=1, key="corp_cbam_uk_exp", help="Percentage of facility output exported to UK ports (defaults to 0%).")
                    eu_exp, eu_ets_px, eur_inr = 0.0, 0.0, 90.0

                _t7_ind_mode = st.radio(
                    "Indian Carbon Price Paid (Article 9 Deduction)",
                    ["Auto (CLIC CCTS Shortfall Cost)", "₹0 / tCO₂ (Surplus / No Cash Paid)", "Manual Input (₹/tCO₂)"],
                    horizontal=True, key="t7_cbam_ind_mode"
                )
                _t7_ind_px = None
                if _t7_ind_mode.startswith("₹0"):
                    _t7_ind_px = 0.0
                elif _t7_ind_mode.startswith("Manual"):
                    _t7_ind_px = float(st.number_input("Manual Indian Carbon Price Paid (₹/tCO₂)", min_value=0.0, max_value=5000.0, value=float(mcp_val), step=25.0, key="t7_cbam_ind_px"))

                cbam_records = []
                active_yr_rules = {
                    "currency": {"inr_per_eur": eur_inr, "inr_per_gbp": gbp_inr, "eu_ets_price_eur_per_tco2": eu_ets_px, "uk_cbam_rate_gbp_per_tco2": uk_cbam_rt},
                    "2027": {"uk_cbam_sectors": ["Aluminium", "Cement", "Steel", "Fertiliser", "Hydrogen", "Pulp & Paper", "Chlor-Alkali", "Petrochemicals", "Textile"]}
                }
                for _, r in corp_effective_res.iterrows():
                    cb = compute_cbam_liability(r, mcp_val, active_yr_rules, eu_export_pct=eu_exp, uk_export_pct=uk_exp, eu_ets_price_eur=eu_ets_px, uk_cbam_rate_gbp=uk_cbam_rt, india_carbon_price_inr=_t7_ind_px)
                    if is_eu:
                        cbam_records.append({
                            "Plant": r["Plant"], "Sector": r.get("Sector", ""), "Total Emissions (tCO₂)": cb["Emissions_tCO2"],
                            "EU Export Share (%)": eu_exp, "EU Export Emissions (tCO₂)": cb["EU_Emissions_tCO2"],
                            "Domestic CCTS Cost (₹)": cb["Domestic_CCTS_Cost_INR"], "Gross EU CBAM (€)": cb["EU_Emissions_tCO2"] * eu_ets_px,
                            "Gross EU CBAM (₹)": cb["EU_CBAM_Cost_INR"], "Art. 9 CCTS Deduction (₹)": cb["EU_Deduction_INR"],
                            "Net Payable EU CBAM (₹)": cb["EU_CBAM_Net_INR"], "Combined Exposure (₹)": cb["Domestic_CCTS_Cost_INR"] + cb["EU_CBAM_Net_INR"],
                        })
                    else:
                        cbam_records.append({
                            "Plant": r["Plant"], "Sector": r.get("Sector", ""), "Total Emissions (tCO₂)": cb["Emissions_tCO2"],
                            "UK Export Share (%)": uk_exp, "UK Export Emissions (tCO₂)": cb["UK_Emissions_tCO2"],
                            "Domestic CCTS Cost (₹)": cb["Domestic_CCTS_Cost_INR"], "Gross UK CBAM (£)": cb["UK_Emissions_tCO2"] * uk_cbam_rt,
                            "Gross UK CBAM (₹)": cb["UK_CBAM_Cost_INR"], "Domestic CCTS Relief (₹)": cb["UK_Deduction_INR"],
                            "Net Payable UK CBAM (₹)": cb["UK_CBAM_Net_INR"], "Combined Exposure (₹)": cb["Domestic_CCTS_Cost_INR"] + cb["UK_CBAM_Net_INR"],
                        })
                cbam_df = pd.DataFrame(cbam_records)
                if is_eu:
                    k1, k2, k3, k4 = st.columns(4)
                    k1.metric("EU Export Emissions", f"{cbam_df['EU Export Emissions (tCO₂)'].sum():,.0f} tCO₂", f"{eu_exp:.0f}% export share", help="Embedded emissions associated with goods shipped to the European Union.")
                    k2.metric("Gross EU CBAM Obligation", f"₹{cbam_df['Gross EU CBAM (₹)'].sum():,.0f}", f"€{cbam_df['Gross EU CBAM (€)'].sum():,.0f}", help="Pre-deduction European border levy valued at EU ETS prices.")
                    k3.metric("Art. 9 Domestic CCTS Shield", f"₹{cbam_df['Art. 9 CCTS Deduction (₹)'].sum():,.0f}", "1:1 Origin carbon deduction", help="Deductible explicit carbon price paid in India under CCTS.")
                    k4.metric("Net Payable EU CBAM Bill", f"₹{cbam_df['Net Payable EU CBAM (₹)'].sum():,.0f}", f"Combined: ₹{cbam_df['Combined Exposure (₹)'].sum():,.0f}", delta_color="inverse", help="Remaining payable EU CBAM certificates after Article 9 deduction.")
                    st.subheader("🇪🇺 Facility-Level EU CBAM Exposure Ledger", help="Plant-by-plant embedded emissions, gross EU tariff, Article 9 domestic relief, and net CBAM liability.")
                    st.dataframe(cbam_df.style.format({"Total Emissions (tCO₂)": "{:,.0f}", "EU Export Share (%)": "{:.1f}%", "EU Export Emissions (tCO₂)": "{:,.0f}", "Domestic CCTS Cost (₹)": "₹{:,.0f}", "Gross EU CBAM (€)": "€{:,.0f}", "Gross EU CBAM (₹)": "₹{:,.0f}", "Art. 9 CCTS Deduction (₹)": "₹{:,.0f}", "Net Payable EU CBAM (₹)": "₹{:,.0f}", "Combined Exposure (₹)": "₹{:,.0f}"}), use_container_width=True, hide_index=True)
                else:
                    k1, k2, k3, k4 = st.columns(4)
                    k1.metric("UK Export Emissions", f"{cbam_df['UK Export Emissions (tCO₂)'].sum():,.0f} tCO₂", f"{uk_exp:.0f}% export share", help="Embedded emissions associated with goods shipped to the United Kingdom.")
                    k2.metric("Gross UK CBAM Obligation", f"₹{cbam_df['Gross UK CBAM (₹)'].sum():,.0f}", f"£{cbam_df['Gross UK CBAM (£)'].sum():,.0f}", help="Pre-relief UK CBAM border liability.")
                    k3.metric("Domestic CCTS Relief", f"₹{cbam_df['Domestic CCTS Relief (₹)'].sum():,.0f}", "Origin relief", help="Origin carbon price relief credited for Indian CCTS payments.")
                    k4.metric("Net Payable UK CBAM Bill", f"₹{cbam_df['Net Payable UK CBAM (₹)'].sum():,.0f}", f"Combined: ₹{cbam_df['Combined Exposure (₹)'].sum():,.0f}", delta_color="inverse", help="Remaining payable UK CBAM obligation after domestic relief.")
                    st.subheader("🇬🇧 Facility-Level UK CBAM Exposure Ledger", help="Plant-by-plant UK export embedded emissions and carbon price relief.")
                    st.dataframe(cbam_df.style.format({"Total Emissions (tCO₂)": "{:,.0f}", "UK Export Share (%)": "{:.1f}%", "UK Export Emissions (tCO₂)": "{:,.0f}", "Domestic CCTS Cost (₹)": "₹{:,.0f}", "Gross UK CBAM (£)": "£{:,.0f}", "Gross UK CBAM (₹)": "₹{:,.0f}", "Domestic CCTS Relief (₹)": "₹{:,.0f}", "Net Payable UK CBAM (₹)": "₹{:,.0f}", "Combined Exposure (₹)": "₹{:,.0f}"}), use_container_width=True, hide_index=True)
        st.divider()
        if st.button("Next: 7️⃣ Knowledge & FAQs →", type="primary", use_container_width=True, key="wiz_s6_next"):
            st.session_state["_wiz_nav_next"] = UNIFIED_TABS[6]
            st.rerun()

    # =========================================================================
    # TAB 8: Commercial Advisory & Compliance Audit Report (100% Synced Preview + PDF)
    # =========================================================================
    elif False and (corp_effective_res is None or corp_price_summary is None):
        render_tab_guide(
            "📄 Commercial Advisory & Compliance Audit Report",
            "Board-Ready 7-Page Executive Dossier • Live-Synchronized Charts & Facility Ledger",
            """### 📘 Comprehensive Module Guide: Commercial Advisory Report
- Execute live Market Settlement first to generate your synchronized on-screen dossier and 7-Page Board PDF."""
        )
        _render_sim_pending_prompt("tab8")
    elif False: # Legacy NAV_TABS[8] merged into UNIFIED_TABS[2] & [3]
        render_tab_guide(
            "📄 Commercial Advisory & Compliance Audit Report",
            "Board-Ready 7-Page Executive Dossier • Live-Synchronized Charts & Facility Ledger",
            """### 📘 Comprehensive Module Guide: Commercial Advisory Report
**1. Concept & Purpose:**
Compiles all active session simulation outputs—including GEI calibration, full facility audit, MACC Abate-vs-Buy verdict, 2024–2030 Decarbonisation Roadmap, and conditional CBAM or Domestic Forbearance schedule—into one synchronized 7-page executive PDF.

**2. Step-by-Step Workflow:**
- **Step 1 (Verify Inputs & Opt-In CBAM):** Ensure your plant actuals (Tab 1), MACC selections (Tab 2), and CBAM opt-in status (Tab 7) reflect your final scenario.
- **Step 2 (Review On-Screen Briefing):** Preview all KPIs, all 5 price discovery charts, compliance milestones, and audit tables below.
- **Step 3 (Download PDF):** Click **Download 7-Page Advisory Report (PDF)** to export a clean, print-ready board pack."""
        )

        comp_sec = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"
        _tot_em_rep = float((my_active_plants["Actual_Production"].fillna(0) * my_active_plants["Baseline_GEI"].fillna(0)).sum())
        macc_tbl_curr = compute_plant_macc_table(comp_sec, _tot_em_rep, macc_data, sector_emissions)

        rep_res = corp_effective_res
        rep_sum = corp_effective_summary
        rep_price = corp_price_summary
        rep_tick = corp_price_tick_df
        rep_curves = corp_curves_df
        rep_mcps = corp_sim_mcps

        emcp = float(rep_price["expected_mcp"])
        p10_val_r = float(rep_price.get("p10", emcp))
        p50_val = float(rep_price["p50"])
        p90_val = float(rep_price["p90"])
        mkt_fill_rep = float(rep_price.get("mkt_fill_rate", 1.0))
        _eff_sb_rep = 100.0 if float(banking_carry_pct) >= 100.0 else float(seller_banking_pct)
        _sell_frac_rep = max(0.0, 1.0 - _eff_sb_rep / 100.0)
        _pen_px_rep = emcp if emcp > 0 else float(corp_price_cap)
        raw_dem_rep = float(rep_sum.get("raw_gross_demand", rep_sum["total_gross_demand"]))
        net_bal = float(rep_sum["total_mean_net"])
        p10_net_rep = float(rep_sum.get("total_p10_net", net_bal))
        p90_net_rep = float(rep_sum.get("total_p90_net", net_bal))
        tot_dem = float(rep_sum["total_gross_demand"])
        tot_sup = float(rep_sum["total_gross_supply"])
        sellable_sup_rep = tot_sup * _sell_frac_rep
        bank_held_rep = tot_sup - sellable_sup_rep
        rep_macc_ab = float(rep_sum.get("total_macc_abated", 0.0) or 0.0)
        rep_macc_cost = float(rep_sum.get("total_macc_cost", 0.0) or 0.0)
        filled_dem_rep = tot_dem * mkt_fill_rep
        unfilled_dem_rep = tot_dem * (1.0 - mkt_fill_rep)
        unfilled_pen_rep = unfilled_dem_rep * _pen_px_rep * 2.0
        tot_purch_cost = (filled_dem_rep * emcp) + unfilled_pen_rep
        _p90_pen_ref = p90_val if p90_val > 0 else float(corp_price_cap)
        p90_outlay_rep = (tot_dem * mkt_fill_rep * p90_val) + (unfilled_dem_rep * 2.0 * _p90_pen_ref)
        cap_outlay_rep = tot_dem * float(corp_price_cap)
        tot_surp_rev = sellable_sup_rep * emcp
        net_cf_rep = (tot_surp_rev - tot_purch_cost) - rep_macc_cost
        penalty_exposure = tot_dem * _pen_px_rep * 2.0

        pdf_report_bytes = generate_commercial_advisory_pdf(
            display_comp, my_active_plants, rep_res, rep_sum,
            rep_price, rep_tick, rep_curves,
            rep_mcps, decarb_table, macc_tbl_curr,
            include_cbam=_cbam_opt_in, cbam_export_pct=_cbam_active_pct
        )

        col_d1, col_d2 = st.columns([2.2, 1])
        with col_d1:
            st.download_button(
                f"📥 Download {display_comp} Complete 7-Page Advisory Report (PDF)",
                pdf_report_bytes,
                f"{comp}_CCTS_Commercial_Advisory_Report.pdf",
                "application/pdf",
                type="primary",
                use_container_width=True,
                key="corp_pdf_download_tab8_top"
            )
        with col_d2:
            st.success("🟢 Synchronized with Active Session & Opt-In CBAM Settings")

        st.divider()
        st.markdown(
            f"""<div style="background-color: #f0fdf4; border: 1.5px solid #d1fae5; border-radius: 8px; padding: 18px 22px; margin-bottom: 20px;">
<span style="font-weight: 700; color: #047857; font-size: 13px; text-transform: uppercase; letter-spacing: 0.5px;">Confidential Commercial Advisory Briefing • Powered by CLIC</span><br>
<span style="font-weight: 800; font-size: 22px; color: #0f172a;">{comp} — National CCTS Decarbonisation & Compliance Strategy</span><br>
<span style="color: #475569; font-size: 13.5px;">Advisory Scope: {len(my_active_plants)} Regulated Installations • Compliance Cycle: {compliance_yr} • Climactio Services Private Limited</span>
</div>""",
            unsafe_allow_html=True
        )

        _df_rep_audit = _build_exec_audit_df()
        _rep_cf_lo = float(_df_rep_audit["Total_Cashflow_Low_INR"].sum()) if not _df_rep_audit.empty else net_cf_rep
        _rep_cf_hi = float(_df_rep_audit["Total_Cashflow_High_INR"].sum()) if not _df_rep_audit.empty else net_cf_rep
        _rep_aprod = float(rep_res["Actual_Production"].fillna(0).sum()) if rep_res is not None else 0.0
        _rep_bprod = float(rep_res["Base_Production"].fillna(0).sum()) if (rep_res is not None and "Base_Production" in rep_res.columns) else _rep_aprod
        _rep_bgei = float((rep_res["Baseline_GEI"].fillna(0) * (rep_res["Base_Production"].fillna(0) if "Base_Production" in rep_res.columns else rep_res["Actual_Production"].fillna(0))).sum() / (_rep_bprod if _rep_bprod > 0 else 1)) if rep_res is not None else 0.0
        _rep_tgei = float((rep_res["Target_GEI"].fillna(0) * rep_res["Actual_Production"].fillna(0)).sum() / _rep_aprod) if _rep_aprod > 0 else 0.0
        _rep_mgei = float((rep_res["Mode_GEI"].fillna(0) * rep_res["Actual_Production"].fillna(0)).sum() / _rep_aprod) if _rep_aprod > 0 else 0.0
        _rep_var_p = ((_rep_mgei - _rep_tgei) / _rep_tgei * 100.0) if _rep_tgei > 0 else 0.0
        _rep_tgt_p = ((_rep_tgei - _rep_bgei) / _rep_bgei * 100.0) if _rep_bgei > 0 else 0.0

        st.subheader("SECTION I: Portfolio Calibration, Financial Exposure & Registry (Matches Executive Summary & PDF)", help="Live-synced boardroom metrics matching Tab 0 and the generated 7-page PDF identically.")
        rc0, rc1, rc2, rc3 = st.columns(4)
        rc0.metric("Baseline Intensity (2024)", f"{_rep_bgei:.4f} tCO₂/t", f"Base Output: {_rep_bprod/1e6:,.2f} Mt")
        rc1.metric(f"Target Intensity ({compliance_yr})", f"{_rep_tgei:.4f} tCO₂/t", f"{_rep_tgt_p:+.2f}% vs Baseline")
        rc2.metric(f"Mode GEI ({compliance_yr})", f"{_rep_mgei:.4f} tCO₂/t", f"{_rep_var_p:+.2f}% vs Target", delta_color="inverse" if _rep_var_p > 0 else "normal")
        rc3.metric(f"Projected Output ({compliance_yr})", f"{_rep_aprod/1e6:,.2f} Mt", f"{_rep_aprod:,.0f} tonnes/yr")

        _t8_def = _df_rep_audit[_df_rep_audit["Mean_Net_Position_CCC"] < 0] if not _df_rep_audit.empty else pd.DataFrame()
        _t8_sup = _df_rep_audit[_df_rep_audit["Mean_Net_Position_CCC"] >= 0] if not _df_rep_audit.empty else pd.DataFrame()
        _t8_p50_buy = float(np.maximum(0.0, -_t8_def["Median_Net_Position"]).sum()) if not _t8_def.empty else 0.0
        _t8_p50_sell = float(np.maximum(0.0, _t8_sup["Median_Net_Position"]).sum()) if not _t8_sup.empty else 0.0

        m1, m2, m3, m4 = st.columns(4)
        _rds_delta = (
            f"Net: {net_bal:+,.0f} CCC | Spot: {sellable_sup_rep:,.0f} | Banked ({_eff_sb_rep:.0f}%): {bank_held_rep:,.0f} | P10–P90: {p10_net_rep:+,.0f} to {p90_net_rep:+,.0f}"
            if bank_held_rep > 0
            else f"Mean Buy: {tot_dem:,.0f} | P10–P90: {p10_net_rep:+,.0f} to {p90_net_rep:+,.0f}"
        )
        m1.metric("CCC Demand & Supply (P50 Base)", f"Buy {_t8_p50_buy:,.0f} | Sell {_t8_p50_sell:,.0f}", _rds_delta, help="P50 Median Post-MACC corporate CCC demand & surplus credits (synced with Step 3 & Tab 0).")
        m2.metric("Expected Price / CCC (MCP)", f"₹{emcp:,.0f}/CCC", f"P10: ₹{p10_val_r:,.0f} | P50: ₹{p50_val:,.0f} | P90: ₹{p90_val:,.0f}" if emcp > 0 else "No Exchange Trade (0 Spot Supply / Demand)", help="Expected MCP across 5,000 sealed double-auction sessions.")
        m3.metric("Net Cashflow Exposure", f"₹{net_cf_rep/1e7:+,.2f} Cr", f"Range: ₹{_rep_cf_lo/1e7:+,.2f} to ₹{_rep_cf_hi/1e7:+,.2f} Cr | Fill {mkt_fill_rep*100:.1f}%", help="Spot Surplus Revenue − Filled Buy (@1x) − Unfulfilled Shortfall (@2x despite trading) − MACC Cost.")
        m4.metric("2x Penalty Exposure", f"₹{penalty_exposure/1e7:,.2f} Cr", f"Unfilled @ 2x incl.: ₹{unfilled_pen_rep/1e7:,.2f} Cr", delta_color="inverse", help="Section 14A statutory 2.0x penalty liability for un-surrendered deficits.")

        rep_b1, rep_b2 = st.columns(2)
        with rep_b1:
            st.markdown("#### 🎯 Abate vs. Buy Capital Decision")
            _ref_ab_r = emcp if emcp > 0 else float(corp_price_cap)
            _px_note_r = "" if emcp > 0 else f" (benchmarked at Forbearance Price ₹{corp_price_cap:,.0f}/CCC due to zero exchange liquidity)"
            if rep_macc_ab > 0:
                _ropt_a = (raw_dem_rep * _ref_ab_r) / 1e7
                _ropt_b = (rep_macc_cost + (tot_dem * _ref_ab_r)) / 1e7
                _rsav = max(0.0, _ropt_a - _ropt_b)
                _ropt_b_s = f"Net Gain ₹{abs(_ropt_b):,.2f} Cr (OpEx Savings)" if _ropt_b < 0 else f"₹{_ropt_b:,.2f} Cr"
                st.success(f"**EXECUTED MACC PLAN:** **{rep_macc_ab:,.0f} tCO₂** internal MACC applied → exchange purchase need reduced from **{raw_dem_rep:,.0f}** to **{tot_dem:,.0f} CCCs**{_px_note_r}.\n\n**Without MACC (Pre-MACC Baseline Buy):** ₹{_ropt_a:,.2f} Cr vs. **With MACC:** {_ropt_b_s} → **Capital Advantage: ₹{_rsav:,.2f} Cr**")
            elif tot_dem > 0:
                _ropt_ab = abate_vs_buy_decision(macc_tbl_curr[macc_tbl_curr["Cost_INR_tCO2"] <= _ref_ab_r] if not macc_tbl_curr.empty else macc_tbl_curr, raw_dem_rep, _ref_ab_r)
                if _ropt_ab["abated_tco2"] > 0:
                    _rab_p = (_ropt_ab["abated_tco2"] / raw_dem_rep) * 100.0
                    _rhyb_cr = (_ropt_ab["abatement_cost_inr"] + _ropt_ab["purchase_cost_inr"]) / 1e7
                    _rhyb_d = f"Net Gain ₹{abs(_rhyb_cr):,.2f} Cr" if _rhyb_cr < 0 else f"₹{_rhyb_cr:,.2f} Cr"
                    st.info(f"**OPTIMAL BENCHMARK (0 tCO₂ Locked Yet):** Applying sub-MCP projects in **Tab 2** (~**{_rab_p:.1f}%**, **{_ropt_ab['abated_tco2']:,.0f} tCO₂**) trims purchases to **{_ropt_ab['bought_tco2']:,.0f} CCCs**{_px_note_r}.\n\n**Without MACC:** ₹{(raw_dem_rep*_ref_ab_r)/1e7:,.2f} Cr vs. **Optimal MACC + Buy:** {_rhyb_d} → **Potential Savings: ₹{_ropt_ab['net_savings_inr']/1e7:,.2f} Cr**")
                else:
                    st.info(f"**EXCHANGE BUY OPTIMAL:** All modeled internal projects exceed ₹{_ref_ab_r:,.0f}/tCO₂; execute **{tot_dem:,.0f} CCCs** via phased quarterly tranches.")
            else:
                st.success(f"**NET SURPLUS (+{tot_sup:,.0f} CCCs):** Sellable spot volume is **{sellable_sup_rep:,.0f} CCCs** (~₹{tot_surp_rev/1e7:,.2f} Cr @ ₹{emcp:,.0f}/CCC) and **{bank_held_rep:,.0f} CCCs** are banked for 2027–2030.")
        with rep_b2:
            st.markdown("#### 🏦 Active Cycle CCC Registry Summary")
            st.info(f"**Compliance Ledger ({compliance_yr}):** Earned Surplus: **{tot_sup:,.0f} CCC** | Banked ({banking_carry_pct}%): **{bank_held_rep:,.0f} CCC** | Sellable Spot: **{sellable_sup_rep:,.0f} CCC** | Surrender Obligation: **{tot_dem:,.0f} CCC**.")

        st.subheader("SECTION II: Facility-by-Facility Compliance & Financial Exposure Audit", help="Complete 13-column facility ledger matching Tab 0 and Advisory PDF Page 2.")
        if not _df_rep_audit.empty:
            _rc_b_int = "Baseline Intensity (2024)"
            _rc_t_int = f"Target Intensity ({compliance_yr})"
            _rc_b_out = "Baseline Output (2024) (t)"
            _rc_p_out = f"Projected Output ({compliance_yr}) (t)"
            _rc_m_gei = f"Mode GEI ({compliance_yr})"
            _rc_gap = "Gap (Target vs Mode GEI)"
            st.dataframe(
                _df_rep_audit[[
                    "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Base_Production",
                    "Actual_Production", "Mode_GEI", "Variance_vs_Target_Pct",
                    "Mean_Net_Position_CCC", "CCC_Range_Str",
                    "Total_Cashflow_Cr", "Cashflow_Range_Str", "Statutory_Penalty_Cr"
                ]].rename(columns={
                    "Plant": "Installation",
                    "Reg_Number": "Reg ID",
                    "Baseline_GEI": _rc_b_int,
                    "Target_GEI": _rc_t_int,
                    "Base_Production": _rc_b_out,
                    "Actual_Production": _rc_p_out,
                    "Mode_GEI": _rc_m_gei,
                    "Variance_vs_Target_Pct": _rc_gap,
                    "Mean_Net_Position_CCC": "Net CCC",
                    "CCC_Range_Str": "CCC Range (P10–P90)",
                    "Total_Cashflow_Cr": "Net Cashflow (₹ Cr)",
                    "Cashflow_Range_Str": "Cashflow Range (P10–P90)",
                    "Statutory_Penalty_Cr": "2x Penalty (₹ Cr)",
                }).style.format({
                    _rc_b_int: "{:.4f}", _rc_t_int: "{:.4f}",
                    _rc_b_out: "{:,.0f}", _rc_p_out: "{:,.0f}", _rc_m_gei: "{:.4f}",
                    _rc_gap: "{:+.2f}%", "Net CCC": "{:+,.0f}",
                    "Net Cashflow (₹ Cr)": "₹{:+,.2f} Cr", "2x Penalty (₹ Cr)": "₹{:,.2f} Cr",
                }),
                use_container_width=True, hide_index=True
            )

        st.subheader("Statutory Compliance Timeline Milestones", help="Critical execution gates from April audit approval through July 31 BEE true-up surrender.")
        st.markdown(
            """<div style="display:grid; grid-template-columns:repeat(5,1fr); gap:8px; margin-bottom:14px;">
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">30 APR • VERIFICATION</div><div style="font-size:12px; font-weight:700; color:#0f172a;">Audit Approval</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">15 JUN • EXECUTION</div><div style="font-size:12px; font-weight:700; color:#0f172a;">Tranche 1 (35% Buy)</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">30 SEP • CAPEX</div><div style="font-size:12px; font-weight:700; color:#0f172a;">MACC Retrofit</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">31 JUL • STATUTORY</div><div style="font-size:12px; font-weight:700; color:#0f172a;">BEE True-Up Filing</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">31 DEC • REGISTRY</div><div style="font-size:12px; font-weight:700; color:#0f172a;">Annual Closeout</div></div>
</div>""",
            unsafe_allow_html=True
        )

        st.subheader("SECTION III: Macro Market Price Intelligence (All 5 Charts)", help="Supply/Demand intersection, Clearing Price distribution, Budget Confidence CDF, Variance Drivers Tornado, and Quarterly Tranches.")
        rep_c1, rep_c2 = st.columns(2)
        with rep_c1:
            if rep_curves is not None and not rep_curves.empty:
                _fig_rep_mo = go.Figure()
                _fig_rep_mo.add_trace(go.Scatter(x=rep_curves["Avg_Demand"], y=rep_curves["Price_Tick_INR"], mode="lines", name="Buy Demand", line=dict(color="#0284c7", width=2.5)))
                _fig_rep_mo.add_trace(go.Scatter(x=rep_curves["Avg_Supply"], y=rep_curves["Price_Tick_INR"], mode="lines", name="Sell Supply", line=dict(color="#e11d48", width=2.5)))
                _fig_rep_mo.add_trace(go.Scatter(x=[rep_price.get("avg_cleared_volume", 0.0)], y=[emcp], mode="markers", name=f"Expected MCP ₹{emcp:,.0f}", marker=dict(color="#059669", size=12, symbol="diamond")))
                _fig_rep_mo.update_layout(title="1. Supply vs Demand Intersection", xaxis_title="CCCs", yaxis_title="₹/CCC", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
                st.plotly_chart(_fig_rep_mo, use_container_width=True)
        with rep_c2:
            if rep_tick is not None and not rep_tick.empty:
                _fig_rep_hist = go.Figure()
                _fig_rep_hist.add_trace(go.Bar(x=rep_tick["Price_Tick_INR"], y=rep_tick["Assigned_Probability"] * 100, name="Likelihood (%)", marker_color="#047857"))
                _fig_rep_hist.add_vline(x=emcp, line=dict(color="#0284c7", dash="dash"), annotation_text=f"MCP ₹{emcp:,.0f}")
                _fig_rep_hist.update_layout(title="2. Clearing Price Distribution (%)", xaxis_title="₹/CCC", yaxis_title="Probability (%)", template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
                st.plotly_chart(_fig_rep_hist, use_container_width=True)

        rep_c3, rep_c4 = st.columns(2)
        with rep_c3:
            _fig_rcdf = go.Figure()
            _s_m_r = np.sort(rep_mcps) if (rep_mcps is not None and len(rep_mcps) > 0) else np.array([emcp])
            _cdf_y_r = np.arange(1, len(_s_m_r) + 1) / len(_s_m_r) * 100.0
            _fig_rcdf.add_trace(go.Scatter(x=_s_m_r, y=_cdf_y_r, mode="lines", name="Confidence Curve", line=dict(color="#7c3aed", width=2.5)))
            _fig_rcdf.add_vline(x=p50_val, line=dict(color="#059669", dash="dash"), annotation_text=f"50/50 ₹{p50_val:,.0f}")
            _fig_rcdf.add_vline(x=p90_val, line=dict(color="#dc2626", dash="dot"), annotation_text=f"P90 ₹{p90_val:,.0f}")
            _fig_rcdf.update_layout(title="3. Budget Confidence Curve (CDF)", xaxis_title="₹/CCC", yaxis_title="Confidence (%)", template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
            st.plotly_chart(_fig_rcdf, use_container_width=True)
        with rep_c4:
            _base_out_r = (tot_dem * _pen_px_rep) / 1e7
            _safe_div_r = emcp if emcp > 0 else _pen_px_rep
            _sens_r = [
                ("Production Swings (±10%)", (tot_dem * 1.10 * _pen_px_rep)/1e7 - _base_out_r, -((tot_dem * 0.90 * _pen_px_rep)/1e7 - _base_out_r)),
                ("Price Squeeze (P90 vs MCP)", ((tot_dem * p90_val)/1e7 - (tot_dem * emcp)/1e7) if (tot_dem > 0 and emcp > 0) else _base_out_r * 0.15, -(((tot_dem * p50_val)/1e7 - (tot_dem * emcp)/1e7) if (tot_dem > 0 and emcp > 0) else -_base_out_r * 0.10)),
                ("Banking Withholding", _base_out_r * 0.22, -_base_out_r * 0.12),
                ("MACC Delay (+6M)", _base_out_r * 0.18, -_base_out_r * 0.08),
                ("Target Tightening (+1.5%/yr)", _base_out_r * 0.15, -_base_out_r * 0.06),
            ]
            _fig_rtor = go.Figure()
            _fig_rtor.add_trace(go.Bar(y=[s[0] for s in _sens_r], x=[max(0.01, float(s[1])) for s in _sens_r], orientation="h", name="Cost Risk (+₹ Cr)", marker_color="#dc2626"))
            _fig_rtor.add_trace(go.Bar(y=[s[0] for s in _sens_r], x=[-max(0.01, float(s[2])) for s in _sens_r], orientation="h", name="Savings (-₹ Cr)", marker_color="#059669"))
            _fig_rtor.update_layout(barmode="relative", title="4. Top 5 Budget Variance Drivers", xaxis_title="Impact (₹ Cr)", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
            st.plotly_chart(_fig_rtor, use_container_width=True)

        _q_m_r = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre)", "Apr (Q3 Close)", "Jun (True-Up)", "Jul 31 (Deadline)"]
        _mcp_c_r = [p50_val * 0.96, p50_val, emcp * 0.98, emcp, emcp * 1.06, p90_val * 0.92, p90_val]
        _rec_t_r = [35.0, 0.0, 35.0, 0.0, 30.0, 0.0, 0.0]
        _fig_rtr = make_subplots(specs=[[{"secondary_y": True}]])
        _fig_rtr.add_trace(go.Bar(x=_q_m_r, y=_rec_t_r, name="Recommended Tranche (%)", marker_color="#0284c7", opacity=0.85), secondary_y=False)
        _fig_rtr.add_trace(go.Scatter(x=_q_m_r, y=_mcp_c_r, mode="lines+markers", name="Seasonal Price Trajectory (₹/CCC)", line=dict(color="#e11d48", width=2.5)), secondary_y=True)
        _fig_rtr.add_hline(y=p90_val, line=dict(color="#dc2626", width=1.8, dash="dash"), annotation_text=f"90% Ceiling ₹{p90_val:,.0f}", secondary_y=True)
        _fig_rtr.update_layout(title="5. Quarterly Buying Windows (Avoiding July Deadline Squeeze)", template=get_plotly_template(), height=340, margin=dict(t=40, b=20))
        _fig_rtr.update_yaxes(title_text="Tranche Volume (%)", secondary_y=False, range=[0, 60])
        _fig_rtr.update_yaxes(title_text="Credit Price (₹/CCC)", secondary_y=True)
        st.plotly_chart(_fig_rtr, use_container_width=True)

        st.subheader("SECTION IV: Marginal Abatement Cost Curve (MACC) Strategy", help="Benchmarks available sector decarbonisation projects against Expected MCP.")
        _ms_rep = macc_tbl_curr.sort_values("Cost_INR_tCO2") if not macc_tbl_curr.empty else pd.DataFrame()
        if not _ms_rep.empty:
            _fig_rmacc = go.Figure()
            _fig_rmacc.add_trace(go.Bar(
                x=[str(l)[:24] for l in _ms_rep["Lever"]],
                y=_ms_rep["Cost_INR_tCO2"],
                marker_color=["#047857" if c <= emcp else "#e11d48" for c in _ms_rep["Cost_INR_tCO2"]],
                name="Abatement Cost (₹/tCO₂)"
            ))
            _fig_rmacc.add_hline(y=emcp, line=dict(color="#0284c7", dash="dash"), annotation_text=f"Expected MCP ₹{emcp:,.0f}/CCC")
            _fig_rmacc.update_layout(title="MACC Abatement Technology Cost vs. Expected Credit Price", yaxis_title="₹ / tCO₂", template=get_plotly_template(), height=330, margin=dict(t=40, b=20))
            st.plotly_chart(_fig_rmacc, use_container_width=True)

        st.subheader("SECTION V: 2024–2030 Decarbonisation Roadmap", help="Portfolio-wide intensity pathway synchronized with Tab 3 slider configurations.")
        _years_rep = ["2024", "2025", "2026", "2027", "2028", "2029", "2030"]
        _fig_rep_dc = go.Figure()
        for _, _dr in decarb_table.head(8).iterrows():
            _ys = [_dr["2024_Base"], _dr["2025_Mid"], _dr["2026_Target"], _dr["2027_Proj"], _dr["2028_Proj"], _dr["2029_Proj"], _dr["2030_Target"]]
            _fig_rep_dc.add_trace(go.Scatter(x=_years_rep, y=_ys, mode="lines+markers", name=str(_dr["Reg_Number"])))
        _fig_rep_dc.update_layout(title=f"{comp} — Multi-Year Statutory GEI Tightening Trajectory (2024–2030)", xaxis=dict(type="category"), yaxis_title="GHG Intensity (tCO₂/t)", template=get_plotly_template(), height=330, margin=dict(t=40, b=20))
        st.plotly_chart(_fig_rep_dc, use_container_width=True)

        if _cbam_opt_in and _cbam_active_pct > 0:
            st.subheader(f"SECTION VI: EU CBAM Article 9 Deduction ({_cbam_active_pct:.0f}% Export Share Active)", help="Quantifies eligible Article 9 origin carbon deductions under EU CBAM.")
            _eur_m_rep = emcp / 90.0
            _cb_rep_df = pd.DataFrame([
                {"Regulatory Mechanism": "Scope 1 Direct Process", "EU ETS Benchmark": "€85.00 / t (~₹7,650)", "Indian CCTS Credit": f"₹{emcp:,.0f}/CCC (€{_eur_m_rep:.1f})", "Eligible Article 9 Deduction": f"100% Paid Deducted (-€{_eur_m_rep:.1f})"},
                {"Regulatory Mechanism": "Scope 2 Grid Power", "EU ETS Benchmark": "Excluded EU Phase-1", "Indian CCTS Credit": "Covered in Indian CCTS", "Eligible Article 9 Deduction": "Full Domestic Credit Shield"},
                {"Regulatory Mechanism": "Surrender Certificate", "EU ETS Benchmark": "EU Registry Deficit", "Indian CCTS Credit": "BEE CCC Surrender", "Eligible Article 9 Deduction": f"Net Offset (€85 - €{_eur_m_rep:.1f}/t)"},
            ])
            st.dataframe(_cb_rep_df, use_container_width=True, hide_index=True)
        else:
            st.subheader("SECTION VI: Domestic CCTS Forbearance & Penalty Schedule (No Export CBAM Applied)", help="CBAM opt-in is OFF (`0%` exports), so the domestic Forbearance Price and Section 14A penalty protection schedule applies.")
            _dom_sched = pd.DataFrame([
                {"Protection Layer": "Expected MCP Procurement", "Unit Rate": f"₹{emcp:,.0f}/CCC", "Portfolio Outlay": f"₹{tot_purch_cost/1e7:,.2f} Cr", "Note": f"Mkt Fill {mkt_fill_rep*100:.1f}% (Unfilled @ 2x incl.)"},
                {"Protection Layer": "90% Safe Ceiling (P90)", "Unit Rate": f"₹{p90_val:,.0f}/CCC", "Portfolio Outlay": f"₹{p90_outlay_rep/1e7:,.2f} Cr", "Note": "Recommended Board Treasury Sanction"},
                {"Protection Layer": "Statutory Forbearance Price", "Unit Rate": f"₹{corp_price_cap:,.0f}/CCC", "Portfolio Outlay": f"₹{cap_outlay_rep/1e7:,.2f} Cr", "Note": "CERC/BEE maximum price cap protection"},
                {"Protection Layer": "Section 14A 2.0x Penalty", "Unit Rate": f"₹{_pen_px_rep*2:,.0f}/CCC", "Portfolio Outlay": f"₹{penalty_exposure/1e7:,.2f} Cr", "Note": "Eliminated via timely compliance surrender"},
            ])
            st.dataframe(_dom_sched, use_container_width=True, hide_index=True)

        st.download_button(
            f"📥 Download {comp} Complete 7-Page Advisory Report (PDF)",
            pdf_report_bytes,
            f"{comp}_CCTS_Commercial_Advisory_Report.pdf",
            "application/pdf",
            type="primary",
            use_container_width=True,
            key="corp_pdf_download_bottom"
        )

    # =========================================================================
    # TAB 9: Historical Performance & Committed CapEx Intake (v2_historical_capex)
    # =========================================================================
    elif False: # Legacy NAV_TABS[9] merged into UNIFIED_TABS[0]
        render_tab_guide(
            f"📋 Historical Performance & Committed CapEx Intake — {comp}",
            "Audited FY23–FY25 Plant Baseline History • Sanctioned Decarbonisation CapEx Pipeline",
            """### 📘 Comprehensive Module Guide: Historical & CapEx Intake
**1. Concept & Practicality:**
Instead of requesting speculative 2027–2029 technology mixes from operating teams, this intake collects **audited past 3-year operational figures (`FY23–FY25`)** plus **already sanctioned / committed decarbonisation CapEx projects** (`v2_historical_capex`).

**2. Step-by-Step Workflow:**
- **Step 1 (Contact Metadata):** Verify your corporate respondent details.
- **Step 2 (FY23–FY25 Audited History):** Review pre-populated baseline/actual values or adjust with audited financial-year outputs (`tonnes`) and verified emissions (`tCO₂`).
- **Step 3 (Committed CapEx & Submit):** Log sanctioned projects (e.g., WHRS, AFR, Solar PPA), committed outlay (`₹ Cr`), and expected abatement (`tCO₂/yr`), then click **Submit** to archive directly to Climactio's Admin Intake Hub."""
        )

        comp_sec_in = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"
        tot_bprod_in = float(my_active_plants["Base_Production"].fillna(0).sum())
        tot_aprod_in = float(my_active_plants["Actual_Production"].fillna(0).sum())
        w_bgei_in = (my_active_plants["Baseline_GEI"].fillna(0) * my_active_plants["Base_Production"].fillna(0)).sum() / (tot_bprod_in if tot_bprod_in > 0 else 1)
        w_agei_in = (my_active_plants["Mode_GEI"].fillna(0) * my_active_plants["Actual_Production"].fillna(0)).sum() / (tot_aprod_in if tot_aprod_in > 0 else 1)

        intake_dir = os.path.join(CONFIG_DIR, "intake_submissions")
        os.makedirs(intake_dir, exist_ok=True)

        st.subheader(
            "Log Audited History & Committed Investments",
            help="Optional advisory intake stored securely in Climactio Admin Hub. Helps calibrate realistic historical BAU trends and avoids double-counting already-committed retrofits."
        )
        with st.form(f"form_hist_capex_intake_{comp}"):
            ic1, ic2 = st.columns(2)
            designated_resp = ic1.text_input("Respondent Name & Role", placeholder="e.g. VP Sustainability / Plant Operations Head")
            resp_email = ic2.text_input("Official Email", placeholder="sustainability@company.com")

            st.markdown("**1. Historical Audited Output & Verified Emissions (Past 3 Financial Years)**")
            h1, h2, h3 = st.columns(3)
            with h1:
                out_fy23 = st.number_input("FY23 Audited Output (t)", min_value=0.0, value=float(tot_bprod_in * 0.94 if tot_bprod_in > 0 else 0.0), step=1000.0, format="%.0f")
                em_fy23 = st.number_input("FY23 Verified Emissions (tCO₂)", min_value=0.0, value=float((tot_bprod_in * 0.94 * w_bgei_in) if tot_bprod_in > 0 else 0.0), step=1000.0, format="%.0f")
            with h2:
                out_fy24 = st.number_input("FY24 Audited Output (t)", min_value=0.0, value=float(tot_bprod_in), step=1000.0, format="%.0f")
                em_fy24 = st.number_input("FY24 Verified Emissions (tCO₂)", min_value=0.0, value=float(tot_bprod_in * w_bgei_in), step=1000.0, format="%.0f")
            with h3:
                out_fy25 = st.number_input("FY25 Provisional/Audited Output (t)", min_value=0.0, value=float(tot_aprod_in if tot_aprod_in > 0 else tot_bprod_in), step=1000.0, format="%.0f")
                em_fy25 = st.number_input("FY25 Emissions (tCO₂)", min_value=0.0, value=float((tot_aprod_in * w_agei_in) if tot_aprod_in > 0 else 0.0), step=1000.0, format="%.0f")

            st.markdown("**2. Committed / Ongoing Decarbonisation CapEx Investments**")
            cap_r1, cap_r2, cap_r3, cap_r4 = st.columns([1.8, 1.2, 1.0, 1.0])
            cap_proj_1 = cap_r1.text_input("Primary Committed Initiative", placeholder="e.g. 20 MW WHRS / AFR Feeding System / Solar Open Access")
            cap_stage_1 = cap_r2.selectbox("Execution Status", ["Under Execution", "Board Approved", "Recently Commissioned", "Under Evaluation"])
            cap_amt_cr = cap_r3.number_input("Committed CapEx (₹ Cr)", min_value=0.0, max_value=20000.0, value=0.0, step=10.0)
            cap_abate_t = cap_r4.number_input("Expected Abatement (tCO₂/yr)", min_value=0.0, value=0.0, step=1000.0, format="%.0f")
            cap_notes = st.text_area("Additional Ongoing Projects or Audit Notes (Optional)", placeholder="List commissioning timeline (e.g. Q3 FY27), fuel mix shifts, or brownfield capacity expansions.")

            sign_date = st.text_input("Filing Date", value=datetime.date.today().strftime("%Y-%m-%d"))

            btn_submit_intake = st.form_submit_button("💾 Submit Historical & CapEx Intake Filing", type="primary", use_container_width=True)
            if btn_submit_intake:
                _gei_23 = (em_fy23 / out_fy23) if out_fy23 > 0 else 0.0
                _gei_24 = (em_fy24 / out_fy24) if out_fy24 > 0 else 0.0
                _gei_25 = (em_fy25 / out_fy25) if out_fy25 > 0 else 0.0
                _hist_cagr = (((out_fy25 / out_fy23) ** 0.5) - 1.0) * 100.0 if (out_fy23 > 0 and out_fy25 > 0) else 0.0
                safe_c = "".join(ch if ch.isalnum() else "_" for ch in str(comp))
                sub_id = f"intake_{safe_c}_{int(datetime.datetime.now().timestamp())}"
                sub_record = {
                    "id": sub_id,
                    "schema_version": "v2_historical_capex",
                    "company": str(comp),
                    "sector": str(comp_sec_in),
                    "date": str(sign_date) if sign_date else datetime.date.today().strftime("%Y-%m-%d"),
                    "timestamp": datetime.datetime.now().isoformat(),
                    "respondent": str(designated_resp).strip() or "Designated Sustainability Officer",
                    "email": str(resp_email).strip() or f"compliance@{str(comp).lower().replace(' ', '')}.in",
                    "installations_covered": [str(p) for p in my_active_plants["Plant"].tolist()] if not my_active_plants.empty else [],
                    "historical_audited": {
                        "FY23": {"output_t": float(out_fy23), "emissions_tco2": float(em_fy23), "gei": round(_gei_23, 4)},
                        "FY24": {"output_t": float(out_fy24), "emissions_tco2": float(em_fy24), "gei": round(_gei_24, 4)},
                        "FY25": {"output_t": float(out_fy25), "emissions_tco2": float(em_fy25), "gei": round(_gei_25, 4)},
                    },
                    "production_cagr": round(_hist_cagr, 2),
                    "committed_investments": [{
                        "initiative": str(cap_proj_1).strip() or "No separate CapEx listed",
                        "status": str(cap_stage_1),
                        "capex_inr_cr": float(cap_amt_cr),
                        "expected_abatement_tco2_yr": float(cap_abate_t),
                    }],
                    "capex_inr_cr": float(cap_amt_cr),
                    "expansion_details": str(cap_notes).strip() or (str(cap_proj_1).strip() or "Standard operations"),
                }
                filepath = os.path.join(intake_dir, f"{sub_id}.json")
                with open(filepath, "w", encoding="utf-8") as f_sub_out:
                    json.dump(sub_record, f_sub_out, indent=2)
                st.session_state["submitted_intake_" + str(comp)] = sub_record
                st.success(f"✅ Logged Historical & Committed CapEx filing for {comp} (`{sub_id}`).")
                st.rerun()

    # =========================================================================
    # TAB 10: Knowledge Base, Glossary & FAQs (Strictly Tab Format — Every Feature Answered)
    # =========================================================================
    elif active_tab == UNIFIED_TABS[6]:
        render_knowledge_base_faq(portal_type="corporate")

    # =========================================================================
    # TAB 8: Simulation History (Run A vs Run B vs Run C Deltas)
    # =========================================================================
    elif active_tab == UNIFIED_TABS[7]:
        st.subheader(f"🗂️ Simulation History & Scenario Comparison ({display_comp})")
        st.caption("Every click of **Execute Simulation** (Main Flow) or **Run Custom Market Sandbox** (Tab 9) automatically logs a lightweight snapshot.")
        _all_hist = load_simulation_history()
        _my_hist = [h for h in _all_hist if str(h.get("client_id", "")).lower() == str(comp).lower()]
        if not _my_hist:
            st.info("No saved simulations yet for this entity. Run **Tab 3 (Execute Simulation)** or **Tab 9 (Make Your Own Market)** to create your first snapshot.")
        else:
            _h_df = pd.DataFrame([
                {
                    "Run ID": h.get("run_id", ""),
                    "Timestamp": h.get("timestamp", ""),
                    "Mode / Scenario": h.get("mode", ""),
                    "Year": h.get("cycle_year", 2026),
                    "CUF %": h.get("cuf_pct", 65.0),
                    "Banking %": h.get("banking_pct", 0.0),
                    "Price Band": h.get("price_band", "₹600–₹1,600"),
                    "MCP P10–P90 (₹)": f"₹{float(h.get('mcp_p10',0)):,.0f} – ₹{float(h.get('mcp_p90',0)):,.0f}",
                    "Median Price P50 (₹)": float(h.get("mcp_p50", h.get("mcp_expected", 0))),
                    "Net CCC (P50)": float(h.get("net_ccc_p50", 0)),
                    "Cashflow (₹ Cr)": float(h.get("cashflow_expected_cr", 0)),
                }
                for h in _my_hist
            ])
            st.dataframe(
                _h_df.style.format({
                    "CUF %": "{:.1f}%", "Banking %": "{:.0f}%",
                    "Median Price P50 (₹)": "₹{:,.0f}", "Net CCC (P50)": "{:+,.0f}", "Cashflow (₹ Cr)": "₹{:+,.2f} Cr",
                }),
                use_container_width=True, hide_index=True,
            )

            st.markdown("##### Side-by-Side Comparison (Run A vs. Run B vs. Run C)")
            _opts_h = [f"{h.get('run_id')} | {h.get('mode')} | ₹{float(h.get('mcp_expected',0)):,.0f}" for h in _my_hist]
            _sel_cmp = st.multiselect("Select up to 3 runs to compare side-by-side", options=_opts_h, default=_opts_h[:min(3, len(_opts_h))], max_selections=3, key=f"sh_cmp_{comp}")
            if len(_sel_cmp) >= 2:
                _picked = [_my_hist[_opts_h.index(x)] for x in _sel_cmp]
                _base_r = _picked[0]
                _cmp_rows = []
                for _i, _rr in enumerate(_picked):
                    _lbl = f"Run {'ABC'[_i]} ({_rr.get('run_id','')[-6:]})"
                    _dm = float(_rr.get("mcp_expected", 0)) - float(_base_r.get("mcp_expected", 0))
                    _dc = float(_rr.get("net_ccc_p50", 0)) - float(_base_r.get("net_ccc_p50", 0))
                    _dcf = float(_rr.get("cashflow_expected_cr", 0)) - float(_base_r.get("cashflow_expected_cr", 0))
                    _cmp_rows.append({
                        "Run": _lbl,
                        "Scenario": _rr.get("mode", ""),
                        "CUF %": f"{float(_rr.get('cuf_pct',65)):.1f}%",
                        "Banking %": f"{float(_rr.get('banking_pct',0)):.0f}%",
                        "MCP Expected": f"₹{float(_rr.get('mcp_expected',0)):,.0f}" + ("" if _i == 0 else f" ({_dm:+,.0f})"),
                        "Net CCC (P50)": f"{float(_rr.get('net_ccc_p50',0)):+,.0f}" + ("" if _i == 0 else f" ({_dc:+,.0f})"),
                        "Cashflow (₹ Cr)": f"₹{float(_rr.get('cashflow_expected_cr',0)):+,.2f} Cr" + ("" if _i == 0 else f" ({_dcf:+,.2f})"),
                    })
                st.dataframe(pd.DataFrame(_cmp_rows), use_container_width=True, hide_index=True)

    # =========================================================================
    # TAB 9: Make Your Own Market (Completely Isolated Sandbox)
    # =========================================================================
    elif active_tab == UNIFIED_TABS[8]:
        st.markdown(
            '<div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:10px;">'
            '<span style="font-size:21px; font-weight:900; color:#0f172a;">🧪 Make Your Own Market — Isolated Sandbox</span>'
            '<span style="background:#fef3c7; color:#92400e; border:1.5px solid #f59e0b; font-size:12px; font-weight:800; padding:4px 12px; border-radius:999px;">Custom Market Scenario — Main Model Unchanged</span>'
            '</div>',
            unsafe_allow_html=True,
        )
        st.info("**Fair-Value Anchor Note:** MACC-anchored bidding represents the fundamental fair-value anchor. Real-world exchange clearing prices can diverge due to **banking/hoarding**, **compliance-deadline penalty pressure**, **CapEx inertia**, and **thin early liquidity**.")

        _mx1, _mx2, _mx3 = st.columns(3)
        with _mx1:
            _myom_bank = st.slider("Market Peer Banking / Holdback %", 0, 100, 0, step=5, key="myom_sbx_bank")
            _myom_floor = st.number_input("Floor Price Override (₹/CCC)", min_value=100.0, max_value=3000.0, value=float(DEFAULT_PRICE_FLOOR), step=25.0, key="myom_sbx_floor")
            _myom_cap = st.number_input("Forbearance Price Override (₹/CCC)", min_value=200.0, max_value=5000.0, value=float(DEFAULT_PRICE_CAP), step=25.0, key="myom_sbx_cap")
        with _mx2:
            _myom_macc_shock = st.slider("MACC Cost Curve Shock (%)", -20, 20, 0, step=5, key="myom_macc_shock", help="Scale marginal abatement costs up or down (±20% CapEx / fuel-cost shock).")
            _myom_bid_mode = ENGINE_MACC
            st.info("**Clearing Engine:** MACC-Anchored Rational Bidding (fixed fundamental fair-value anchor).")
            _myom_res_prem = st.slider("Seller Reservation Premium (%)", 0, 30, 0, step=5, key="myom_res_prem", help="Markup demanded by sellers under hoarding or compliance-deadline tightness.")
        with _mx3:
            _myom_target_px = st.number_input("Price-to-Market Backward Check (₹/CCC)", min_value=100.0, max_value=5000.0, value=1200.0, step=25.0, key="myom_bwd_px", help="Read backward along the aggregate MACC curve without mutating plant data.")
            _bwd_res = compute_price_to_market_backward_check(_myom_target_px, macc_data, sector_emissions, all_plants, macc_cost_scale=1.0 + (_myom_macc_shock / 100.0))
            st.metric(
                f"Implied Abatement @ ₹{_myom_target_px:,.0f}",
                f"{_bwd_res['implied_abatement_tco2']:,.0f} tCO₂",
                f"{_bwd_res['utilization_pct']:.1f}% of national MACC stack",
            )

        st.markdown("##### Per-Sector CUF (`60%–90%`, Default `80%`), Effort (`0%–2%`) & Deficit ↔ Surplus Lever (`0` = Default)")
        _mcuf_cols = st.columns(4)
        _myom_cuf_map = {}
        _myom_eff_map = {}
        _myom_shift_map = {}
        for _mi, _msec in enumerate(FOUR_CORE_SECTORS):
            with _mcuf_cols[_mi]:
                st.markdown(f"**{_msec}**")
                _myom_cuf_map[_msec] = float(st.slider("CUF (%)", 60, 90, 80, step=1, key=f"myom_cuf_{_msec}"))
                _myom_eff_map[_msec] = float(st.slider("Effort (%)", 0.0, 2.0, 0.0, step=0.25, key=f"myom_eff_{_msec}"))
                _myom_shift_map[_msec] = float(st.slider(
                    "Deficit ↔ Surplus", -100, 100, 0, step=10,
                    key=f"myom_shift_{_msec}",
                    help="0 = Default simulated Net CCC. Slide left (-100) for Deficit, right (+100) for Surplus."
                ))

        _myom_stress_b = st.checkbox(
            "🔓 Extreme Stress-Test Bounds (Unlocks ±25% Intensity / ±15% Output instead of realistic ±1% / ±4%)",
            value=False, key="myom_stress_bounds",
        )
        if _myom_stress_b:
            st.warning("⚠️ **Stress Test Mode Active:** Bounds unlocked beyond typical 1-year engineering limits.")

        if st.button("🚀 Run Custom Market Sandbox (Isolated — Main Model Unchanged)", type="primary", use_container_width=True, key="btn_run_myom"):
            with st.spinner("Running isolated custom market simulation…"):
                _sbx_df, _sbx_tbl = apply_sector_market_overrides(
                    all_plants,
                    sector_effort_map=_myom_eff_map,
                    sector_cuf_map=_myom_cuf_map,
                    sector_ccc_overrides={},
                    base_cuf_ref=80.0,
                    default_cuf_pct=80.0,
                    default_effort_pct=0.0,
                    sector_shift_pct_map=_myom_shift_map,
                    stress_test_bounds=bool(_myom_stress_b),
                )
                _sbx_res, _sbx_sum, _ = _cached_run_ccc_mc(_sbx_df, N_CCC_SIM, SEED)
                _bf_s = max(0.0, 1.0 - float(_myom_bank) / 100.0)
                _dem_s = _sbx_res["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
                _sup_s = _sbx_res["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * _bf_s
                _m_scale = 1.0 + (float(_myom_macc_shock) / 100.0)
                _mcaps_s = []
                for _si_r, _sr_r in _sbx_res.iterrows():
                    _bem_s = (float(_sr_r["Actual_Production"] or 0.0)) * (float(_sr_r["Baseline_GEI"] or 0.0))
                    _mt_s = compute_plant_macc_table(str(_sr_r.get("Sector", "Cement")), _bem_s, macc_data, sector_emissions)
                    _cap_val = get_marginal_abatement_cap(_mt_s, float(_dem_s[_si_r]), float(_myom_floor), float(_myom_cap)) * _m_scale
                    _mcaps_s.append(_cap_val * (1.0 + float(_myom_res_prem) / 100.0))
                _sbx_ps, _, _, _, _, _ = _cached_run_price_disc(
                    _dem_s, _sup_s, float(_myom_floor), float(max(_myom_cap, _myom_floor + 50)),
                    N_PRICE_SESSIONS, SEED, _myom_bid_mode, np.array(_mcaps_s, dtype=float), (), ()
                )
                _sbx_my = _sbx_res[_sbx_res["Company"].astype(str).str.lower() == str(comp).lower()]
                _sbx_net_c = float(_sbx_my["Mean_Net_Position_CCC"].sum()) if not _sbx_my.empty else 0.0
                _sbx_emcp = float(_sbx_ps.get("expected_mcp", 0.0))
                _sbx_cf_cr = (_sbx_net_c * _sbx_emcp) / 1e7
                st.session_state["myom_last_result"] = {
                    "ps": _sbx_ps, "tbl": _sbx_tbl, "net_ccc": _sbx_net_c, "cf_cr": _sbx_cf_cr,
                    "dem_tot": float(_dem_s.sum()), "sup_tot": float(_sup_s.sum()),
                }
                from datetime import datetime as _dt_my
                save_simulation_snapshot({
                    "run_id": f"MYOM-{_dt_my.now().strftime('%Y%m%d-%H%M%S')}",
                    "timestamp": _dt_my.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "client_id": str(comp),
                    "company": str(display_comp),
                    "mode": f"Tab 9 Sandbox ({_myom_bid_mode.split()[0]})",
                    "cycle_year": int(compliance_yr),
                    "cuf_pct": round(float(np.mean(list(_myom_cuf_map.values()))), 1),
                    "effort_map": dict(_myom_eff_map),
                    "banking_pct": float(_myom_bank),
                    "seller_banking_pct": 0.0,
                    "price_band": f"₹{_myom_floor:,.0f}–₹{_myom_cap:,.0f}",
                    "sector_ccc_overrides": dict(_myom_shift_map),
                    "mcp_p10": round(float(_sbx_ps.get("p10", _sbx_emcp)), 0),
                    "mcp_p50": round(float(_sbx_ps.get("p50", _sbx_emcp)), 0),
                    "mcp_expected": round(_sbx_emcp, 0),
                    "mcp_p90": round(float(_sbx_ps.get("p90", _sbx_emcp)), 0),
                    "net_ccc_p50": round(_sbx_net_c, 0),
                    "cashflow_expected_cr": round(_sbx_cf_cr, 2),
                })

        if "myom_last_result" in st.session_state:
            _mr = st.session_state["myom_last_result"]
            _mps = _mr["ps"]
            mc1, mc2, mc3, mc4 = st.columns(4)
            mc1.metric("Sandbox Median Price (P50)", f"₹{float(_mps.get('p50',0)):,.0f}/CCC", f"P10 ₹{float(_mps.get('p10',0)):,.0f} | P90 ₹{float(_mps.get('p90',0)):,.0f}")
            mc2.metric("Sandbox Demand / Supply", f"{_mr['dem_tot']:,.0f}", f"Spot Supply: {_mr['sup_tot']:,.0f} CCC")
            mc3.metric("Your Net CCC (Sandbox)", f"{_mr['net_ccc']:+,.0f} CCC")
            mc4.metric("Your Est. Cashflow", f"₹{_mr['cf_cr']:+,.2f} Cr", f"Fill Rate: {float(_mps.get('mkt_fill_rate',1.0))*100:.1f}%")
            st.dataframe(_mr["tbl"], use_container_width=True, hide_index=True)

    render_climactio_footer()
    st.stop()

# ---------------------------------------------------------------------------
# Admin Portal Main Engine (role == "admin")
# ---------------------------------------------------------------------------
if _ss("role") == "admin":
    logo_b64 = get_logo_base64()
    dark = is_dark_theme()
    c_title = "#ffffff" if dark else "#0f172a"
    c_sub = "#cbd5e1" if dark else "#475569"
    logo_tag = f'<img src="data:image/png;base64,{logo_b64}" style="height: 42px; object-fit: contain; margin-right: 14px; vertical-align: middle;">' if logo_b64 else ''
    st.markdown(
        f"""<div style="display: flex; align-items: center; margin-bottom: 14px; padding-bottom: 8px; border-bottom: 1px solid {'#1e293b' if dark else '#e2e8f0'};">
{logo_tag}
<div>
<div style="font-size: 26px; font-weight: 800; color: {c_title}; line-height: 1.2;">🛡️ CCTS — Climactio Administrative & Analytical Engine</div>
<div style="font-size: 13px; color: {c_sub}; margin-top: 3px;">National Compliance Registry • 10,000-Iteration Monte Carlo • Sealed Double-Auction Price Discovery • Multi-Year Projections (2026–2030)</div>
</div>
</div>""",
        unsafe_allow_html=True
    )

    render_news_banner()
    render_market_ticker_strip()
    with st.expander("🗂️ Client Simulation History Log (All Logged Runs Tagged by Client ID)", expanded=False):
        _adm_hist = load_simulation_history()
        if not _adm_hist:
            st.caption("No client simulation runs logged yet.")
        else:
            _adm_hdf = pd.DataFrame([
                {
                    "Run ID": h.get("run_id", ""),
                    "Timestamp": h.get("timestamp", ""),
                    "Client ID": h.get("client_id", ""),
                    "Mode": h.get("mode", ""),
                    "Year": h.get("cycle_year", 2026),
                    "CUF %": h.get("cuf_pct", 65.0),
                    "Banking %": h.get("banking_pct", 0.0),
                    "Price Band": h.get("price_band", ""),
                    "MCP Exp (₹)": float(h.get("mcp_expected", 0)),
                    "Net CCC": float(h.get("net_ccc_p50", 0)),
                    "Cashflow (₹ Cr)": float(h.get("cashflow_expected_cr", 0)),
                }
                for h in _adm_hist
            ])
            st.dataframe(_adm_hdf, use_container_width=True, hide_index=True)

    # Model Controls Sidebar
    with st.sidebar:
        st.header("⚙️ Model Controls")
        compliance_year = st.selectbox(
            "Compliance Year", COMPLIANCE_YEARS, index=0
        )
        if _ss("admin_last_compliance_year") != compliance_year:
            _ss("admin_last_compliance_year", compliance_year)
            for k in ["res_df", "summary", "price_summary", "price_tick_df", "session_df", "curves_df", "sim_mcps", "sim_vols"]:
                if k in st.session_state:
                    del st.session_state[k]
        banking_pct = st.slider(
            "Banking Carry-Forward %", 0, 100, 0, step=5,
            help="Fraction of surplus credits held back (reduces market supply) and deficit covered by banked credits."
        )
        cuf_shock = st.slider(
            "Sector CUF Shock (%)", -20, 20, 0, step=1,
            help="Scaling applied to 2026 equivalent production (capacity utilisation shock)."
        )
        _ss("banking_pct", banking_pct)
        _ss("cuf_shock", cuf_shock)

        st.divider()
        st.subheader("Price Grid")
        price_floor = st.number_input("Floor Price (₹)", min_value=100, max_value=5000, value=DEFAULT_PRICE_FLOOR, step=25, help="Statutory minimum reserve price below which no CCC trade can clear in the power exchange auction.")
        price_cap = st.number_input("Forbearance Price (₹)", min_value=100, max_value=5000, value=DEFAULT_PRICE_CAP, step=25, help="Statutory CCTS Forbearance Price ceiling above which bids are capped and compliance shortfalls trigger statutory non-compliance mechanisms.")
        if price_cap <= price_floor:
            st.error("Forbearance Price must be above Floor Price.")
        _ss("price_floor", price_floor)
        _ss("price_cap", price_cap)

        st.divider()
        st.subheader("Price Discovery Engine")
        price_engine = st.radio(
            "Select clearing model",
            [ENGINE_MACC, ENGINE_RANDOM],
            index=0,
            key="admin_price_engine_selector",
            help="MACC-Anchored Rational Bidding caps buyer bids at each plant's internal abatement cost; Random Tick Clearing samples bids uniformly across the statutory price band."
        )
        _ss("price_engine", price_engine)

        st.divider()
        st.subheader("Data Source")
        data_mode = st.radio(
            "Load facility data from",
            ["Existing Excel 'Main Sheet'", "Rebuild from source tabs", "Upload CSV"],
            index=0,
            help="Existing Main Sheet = fastest. Rebuild replicates Excel calcs from source tabs."
        )
        uploaded_csv = None
        if data_mode == "Upload CSV":
            uploaded_csv = st.file_uploader("Upload facility CSV", type=["csv"])



    auth_mode = "admin"
    auth_company = None
    sim_df, own_df, masked_others, load_source = load_facility_data(
        auth_mode, auth_company, data_mode, uploaded_csv, compliance_year
    )

    # Central Simulation Action Console (Admin)
    st.markdown("""<div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px;">
        <span style="font-size: 12px; font-weight: 800; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.8px;">⚡ National Simulation & Market Settlement Deck</span>
        <span style="font-size: 11.5px; color: #10b981; font-weight: 700;">● National 248-Facility Order Book Active</span>
    </div>""", unsafe_allow_html=True)
    c_adm_s1, c_adm_s2, c_adm_s3 = st.columns([1.1, 1.1, 1.4])
    with c_adm_s1:
        btn_run_mc = st.button("⚡ Stochastic PERT Engine (10k Draws)", type="secondary", use_container_width=True, key="admin_central_run_mc_btn", help="Simulates 10,000 Monte Carlo draws across all 248 national facilities to compute national gross demand and supply.")
    with c_adm_s2:
        btn_run_pd = st.button("⚖️ Double-Auction Clearance (5k Runs)", type="secondary", use_container_width=True, key="admin_central_run_pd_btn", help="Executes 5,000 sealed double-auction clearing sessions under the active clearing model.")
    with c_adm_s3:
        btn_run_full = st.button("🚀 Execute Full Market Settlement", type="primary", use_container_width=True, key="admin_central_run_full_btn", help="Synchronously runs 10k Monte Carlo draws, 5k double-auction sessions, MACC abatement evaluation, and national risk analytics.")

    with st.sidebar:
        st.divider()
        st.subheader(f"📍 Quick-Tweak Plant Inputs ({compliance_year})")
        if sim_df is not None and not sim_df.empty:
            sim_df["Company"] = sim_df["Company"].apply(format_company_name)
            avail_comps = sorted(sim_df["Company"].dropna().unique())
            sel_adm_c = st.selectbox("Select Company to Tweak", avail_comps, key=f"adm_sb_comp_sel_{compliance_year}")
            plants_in_c = sim_df[sim_df["Company"] == sel_adm_c]
            sel_adm_p = st.selectbox("Select Installation", plants_in_c["Plant"].tolist(), key=f"adm_sb_plant_sel_{compliance_year}")
            p_row = plants_in_c[plants_in_c["Plant"] == sel_adm_p].iloc[0]
            p_reg = str(p_row.get("Reg_Number", ""))

            adm_ov_storage_key = f"admin_overrides_{compliance_year}"
            if compliance_year > 2026:
                adm_ov_dict = st.session_state.get(adm_ov_storage_key, {})
            else:
                adm_ov_dict = st.session_state.get(adm_ov_storage_key, st.session_state.get("admin_overrides", {}))
            p_ov = adm_ov_dict.get(p_reg, {})

            is_fut = (compliance_year > 2026)
            if is_fut and p_reg not in adm_ov_dict:
                adm_cur_bgei = 0.0
                adm_cur_tgei = 0.0
                adm_cur_bprod = 0.0
                adm_cur_aprod = 0.0
                adm_cur_agei = 0.0
            else:
                adm_cur_bgei = float(p_ov.get("Baseline_GEI", p_row.get("Baseline_GEI", 0.0)))
                adm_cur_tgei = float(p_ov.get("Target_GEI", p_row.get("Target_GEI", 0.0)))
                adm_cur_bprod = float(p_ov.get("Base_Production", p_row.get("Base_Production", 0.0)))
                adm_cur_aprod = float(p_ov.get("Actual_Production", p_row.get("Actual_Production", 0.0)))
                adm_cur_agei = float(p_ov.get("Mode_GEI", p_row.get("Mode_GEI", adm_cur_tgei)))

            k_adm_aprod = f"adm_sb_aprod_{compliance_year}_{p_reg}"
            k_adm_agei = f"adm_sb_agei_{compliance_year}_{p_reg}"
            k_adm_tgei = f"adm_sb_tgei_{compliance_year}_{p_reg}"
            k_adm_bgei = f"adm_sb_bgei_{compliance_year}_{p_reg}"
            k_adm_bprod = f"adm_sb_bprod_{compliance_year}_{p_reg}"

            if p_reg in adm_ov_dict:
                if "Actual_Production" in adm_ov_dict[p_reg]:
                    st.session_state[k_adm_aprod] = float(adm_ov_dict[p_reg]["Actual_Production"])
                if "Mode_GEI" in adm_ov_dict[p_reg]:
                    st.session_state[k_adm_agei] = float(adm_ov_dict[p_reg]["Mode_GEI"])
                if "Target_GEI" in adm_ov_dict[p_reg]:
                    st.session_state[k_adm_tgei] = float(adm_ov_dict[p_reg]["Target_GEI"])
                if "Baseline_GEI" in adm_ov_dict[p_reg]:
                    st.session_state[k_adm_bgei] = float(adm_ov_dict[p_reg]["Baseline_GEI"])
                if "Base_Production" in adm_ov_dict[p_reg]:
                    st.session_state[k_adm_bprod] = float(adm_ov_dict[p_reg]["Base_Production"])

            with st.expander(f"🏭 {sel_adm_p[:35]}…", expanded=True):
                st.caption(f"Reg ID: **{p_reg}**")
                adm_sb_aprod = st.number_input(f"Achieved Production {compliance_year} (t)", value=adm_cur_aprod, step=1.0, min_value=0.0, key=k_adm_aprod, format="%.0f", help="Actual annual plant production output in tonnes")
                adm_sb_agei = st.number_input(f"Achieved Intensity {compliance_year} (GEI)", value=adm_cur_agei, step=0.0001, min_value=0.0, key=k_adm_agei, format="%.4f", help="Actual achieved GHG emissions intensity (tCO2/t)")
                adm_sb_tgei = st.number_input(f"Target Intensity {compliance_year} (GEI)", value=adm_cur_tgei, step=0.0001, min_value=0.0, key=k_adm_tgei, format="%.4f", help="Statutory compliance target GHG intensity")
                adm_sb_bgei = st.number_input(f"Baseline Intensity (Fixed) (GEI)", value=adm_cur_bgei, step=0.0001, min_value=0.0, key=k_adm_bgei, format="%.4f", help="Historical audited baseline GHG intensity (Fixed by Bureau of Energy Efficiency).", disabled=True)
                adm_sb_bprod = st.number_input(f"Baseline Production (Fixed) (t)", value=adm_cur_bprod, step=1.0, min_value=0.0, key=k_adm_bprod, format="%.0f", help="Historical audited baseline production output in tonnes (Fixed by Bureau of Energy Efficiency).", disabled=True)

                if p_reg not in adm_ov_dict:
                    adm_ov_dict[p_reg] = {}
                adm_ov_dict[p_reg]["Actual_Production"] = adm_sb_aprod
                adm_ov_dict[p_reg]["Mode_GEI"] = adm_sb_agei
                adm_ov_dict[p_reg]["Min_GEI"] = adm_sb_agei * 0.98 if adm_sb_agei > 0 else 0.0
                adm_ov_dict[p_reg]["Max_GEI"] = adm_sb_agei * 1.02 if adm_sb_agei > 0 else 0.0
                adm_ov_dict[p_reg]["Target_GEI"] = adm_sb_tgei
                adm_ov_dict[p_reg]["Baseline_GEI"] = adm_sb_bgei
                adm_ov_dict[p_reg]["Base_Production"] = adm_sb_bprod
                st.session_state[adm_ov_storage_key] = adm_ov_dict
                if compliance_year == 2026:
                    st.session_state["admin_overrides"] = adm_ov_dict

                if st.button("🔄 Reset Overrides for This Plant", key=f"adm_reset_{compliance_year}_{p_reg}"):
                    if p_reg in adm_ov_dict:
                        del adm_ov_dict[p_reg]
                        st.session_state[adm_ov_storage_key] = adm_ov_dict
                        if compliance_year == 2026:
                            st.session_state["admin_overrides"] = adm_ov_dict
                        st.rerun()

    adm_ov_storage_key = f"admin_overrides_{compliance_year}"
    if compliance_year > 2026:
        admin_ov = st.session_state.get(adm_ov_storage_key, {})
    else:
        admin_ov = st.session_state.get(adm_ov_storage_key, st.session_state.get("admin_overrides", {}))
    is_fut_adm = (compliance_year > 2026)
    if sim_df is not None:
        for idx_r, row_r in sim_df.iterrows():
            reg_r = str(row_r["Reg_Number"])
            if reg_r in admin_ov:
                for k_ov, v_ov in admin_ov[reg_r].items():
                    if k_ov in sim_df.columns and v_ov is not None:
                        sim_df.at[idx_r, k_ov] = v_ov
            elif is_fut_adm:
                for k_blank in ["Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI", "Low_GEI", "High_GEI"]:
                    if k_blank in sim_df.columns:
                        sim_df.at[idx_r, k_blank] = 0.0

    should_run_mc = btn_run_mc or btn_run_full or st.session_state.pop("admin_trigger_mc", False)
    should_run_pd = btn_run_pd or btn_run_full or st.session_state.pop("admin_trigger_pd", False)

    res_df = st.session_state.get("res_df")
    summary = st.session_state.get("summary")
    price_summary = st.session_state.get("price_summary")
    price_tick_df = st.session_state.get("price_tick_df")
    session_df = st.session_state.get("session_df")
    curves_df = st.session_state.get("curves_df")
    sim_mcps = st.session_state.get("sim_mcps")
    sim_vols = st.session_state.get("sim_vols")

    # If first time entering Market Admin and no simulation has run yet, auto-run baseline
    if res_df is None and sim_df is not None and not sim_df.empty and not should_run_mc and not should_run_pd:
        with st.spinner("⚡ Initializing Baseline Market Intelligence (Demand & Supply MC + Price Discovery)..."):
            res_df, summary, plant_balances = run_ccc_monte_carlo(sim_df, n_sim=N_CCC_SIM, seed=SEED)
            st.session_state["res_df"] = res_df
            st.session_state["summary"] = summary

            bank_factor = max(0.0, 1.0 - float(banking_pct) / 100.0)
            demand_vols = res_df["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
            surplus_vols = res_df["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * bank_factor

            (price_summary, price_tick_df, session_df, curves_df,
             sim_mcps, sim_vols) = run_price_discovery(
                demand_vols, surplus_vols,
                price_floor=price_floor, price_cap=price_cap,
                n_sessions=N_PRICE_SESSIONS, seed=SEED,
                engine=price_engine,
            )
            st.session_state["price_summary"] = price_summary
            st.session_state["price_tick_df"] = price_tick_df
            st.session_state["session_df"] = session_df
            st.session_state["curves_df"] = curves_df
            st.session_state["sim_mcps"] = sim_mcps
            st.session_state["sim_vols"] = sim_vols

    if should_run_mc:
        base_df = sim_df if sim_df is not None else None
        if base_df is None or base_df.empty:
            st.error("No facility data loaded. Please load data first.")
        else:
            st.session_state["df_plants"] = base_df
            st.session_state["price_floor"] = price_floor
            st.session_state["price_cap"] = price_cap
            st.session_state["compliance_year"] = compliance_year
            st.session_state["banking_pct"] = banking_pct
            st.session_state["cuf_shock"] = cuf_shock

            with st.spinner(f"Running {N_CCC_SIM:,}-iteration CCC Monte Carlo on {len(base_df)} facilities…"):
                res_df, summary, plant_balances = run_ccc_monte_carlo(base_df, n_sim=N_CCC_SIM, seed=SEED)
            st.session_state["res_df"] = res_df
            st.session_state["summary"] = summary
            st.success(f"✅ Simulation 1 Complete: {N_CCC_SIM:,} Monte Carlo iterations across {len(base_df)} plants (Demand: {summary['total_gross_demand']:,.0f} CCC | Supply: {summary['total_gross_supply']:,.0f} CCC).")

    if should_run_pd:
        base_df = sim_df if sim_df is not None else None
        if base_df is None or base_df.empty:
            st.error("No facility data loaded. Please load data first.")
        else:
            if st.session_state.get("res_df") is None:
                with st.spinner(f"Running {N_CCC_SIM:,}-iteration CCC Monte Carlo on {len(base_df)} facilities…"):
                    res_df, summary, plant_balances = run_ccc_monte_carlo(base_df, n_sim=N_CCC_SIM, seed=SEED)
                st.session_state["res_df"] = res_df
                st.session_state["summary"] = summary
            else:
                res_df = st.session_state["res_df"]
                summary = st.session_state["summary"]

            bank_factor = max(0.0, 1.0 - float(banking_pct) / 100.0)
            demand_vols = res_df["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
            surplus_vols = res_df["Expected_Credits_Surplus"].to_numpy(dtype=float).copy()

            macc_abate_ov = _ss("macc_abate_overrides", {})
            auction_bid_ov = _ss("auction_bid_overrides", {})
            buyer_bid_overrides = {}
            seller_offer_overrides = {}

            for idx_p, r in res_df.iterrows():
                reg_id = r["Reg_Number"]
                abated_vol = float(macc_abate_ov.get(reg_id, 0.0) or 0.0)
                if abated_vol > 0:
                    if demand_vols[idx_p] > 0:
                        rem_def = demand_vols[idx_p] - abated_vol
                        if rem_def >= 0:
                            demand_vols[idx_p] = rem_def
                        else:
                            demand_vols[idx_p] = 0.0
                            surplus_vols[idx_p] += abs(rem_def)
                    else:
                        surplus_vols[idx_p] += abated_vol
                surplus_vols[idx_p] *= bank_factor

                if reg_id in auction_bid_ov:
                    ov_entry = auction_bid_ov[reg_id]
                    if ov_entry.get("side") == "buy" and demand_vols[idx_p] > 0:
                        buyer_bid_overrides[int(idx_p)] = float(ov_entry["price"])
                    elif ov_entry.get("side") == "sell" and surplus_vols[idx_p] > 0:
                        seller_offer_overrides[int(idx_p)] = float(ov_entry["price"])

            macc_caps = None
            if price_engine == ENGINE_MACC:
                macc_data = load_macc()
                sector_emissions = get_sector_emissions_mtco2()
                macc_caps = []
                for idx_p, r in res_df.iterrows():
                    sector = r.get("Sector", "Cement")
                    base_emissions = (r["Actual_Production"] or 0) * (r["Baseline_GEI"] or 0)
                    macc_table = compute_plant_macc_table(
                        sector, base_emissions, macc_data, sector_emissions
                    )
                    cap_val = get_marginal_abatement_cap(
                        macc_table, float(demand_vols[idx_p]),
                        price_floor=float(price_floor), price_cap=float(price_cap),
                    )
                    macc_caps.append(cap_val)
                macc_caps = np.array(macc_caps, dtype=float)

            with st.spinner(f"Running {N_PRICE_SESSIONS:,}-session price discovery ({price_engine})…"):
                (price_summary, price_tick_df, session_df, curves_df,
                 sim_mcps, sim_vols) = run_price_discovery(
                    demand_vols, surplus_vols,
                    price_floor=price_floor, price_cap=price_cap,
                    n_sessions=N_PRICE_SESSIONS, seed=SEED,
                    engine=price_engine,
                    macc_inr_per_tco2=macc_caps,
                    buyer_bid_overrides=buyer_bid_overrides or None,
                    seller_offer_overrides=seller_offer_overrides or None
                )
            st.session_state["price_summary"] = price_summary
            st.session_state["price_tick_df"] = price_tick_df
            st.session_state["session_df"] = session_df
            st.session_state["curves_df"] = curves_df
            st.session_state["sim_mcps"] = sim_mcps
            st.session_state["sim_vols"] = sim_vols

            st.success(f"✅ Simulation 2 Complete: {N_PRICE_SESSIONS:,} Price Sessions. Expected MCP = ₹{price_summary['expected_mcp']:.0f}/CCC.")

    # Refresh cached variables
    res_df = st.session_state.get("res_df")
    summary = st.session_state.get("summary")
    price_summary = st.session_state.get("price_summary")
    price_tick_df = st.session_state.get("price_tick_df")
    session_df = st.session_state.get("session_df")
    curves_df = st.session_state.get("curves_df")
    sim_mcps = st.session_state.get("sim_mcps")
    sim_vols = st.session_state.get("sim_vols")

    # ===========================================================================
    # ONLINE ADMIN CONSOLE (3 Organized Online Tabs — No Local Excel Edits Needed)
    # ===========================================================================
    with st.expander("🌐 Online Admin Console (Tab A: Monthly Exchange & Updates | Tab B: Online Cycle Data Entry | Tab C: Workspace & Dummy Sanity Check)", expanded=True):
        adm_a, adm_b, adm_c = st.tabs([
            "Tab A • Monthly Exchange & Updates",
            "Tab B • Online Cycle Data Entry (2026 / 2027 / 2028+)",
            "Tab C • Workspace Manager & Backend Controls",
        ])
        with adm_a:
            st.caption("Log monthly exchange session stats (PAT-modeled 6 fields) & post 2-line regulatory updates to the public portal.")
            with st.form("adm_a_ticker_form"):
                ac1, ac2, ac3, ac4 = st.columns(4)
                _a_sid = ac1.text_input("Session ID", value=f"CCTS-2027-M{len(load_monthly_auctions())+1:02d}")
                _a_mcp = ac2.number_input("MCP (₹/CCC)", min_value=100.0, max_value=5000.0, value=1100.0, step=25.0)
                _a_sell = ac3.number_input("Sell Bid Qty", min_value=0.0, value=4000000.0, step=100000.0)
                _a_buy = ac4.number_input("Purchase Bid Qty", min_value=0.0, value=3800000.0, step=100000.0)
                ac5, ac6, ac7 = st.columns(3)
                _a_mcv = ac5.number_input("MCV Cleared", min_value=0.0, value=3500000.0, step=100000.0)
                _a_part = ac6.number_input("Participants", min_value=1, value=150, step=5)
                _a_dt = ac7.text_input("Date", value=datetime.date.today().strftime("%Y-%m-%d"))
                if st.form_submit_button("💾 Save Monthly Exchange Session", type="primary"):
                    save_monthly_auction_session({
                        "session_id": _a_sid, "date": _a_dt, "mcp_inr": float(_a_mcp),
                        "sell_bid_qty": float(_a_sell), "purchase_bid_qty": float(_a_buy),
                        "mcv_cleared": float(_a_mcv), "participants": int(_a_part), "status": "Admin Logged"
                    })
                    st.success(f"✅ Saved {_a_sid}!")
            with st.form("adm_a_news_form"):
                an1, an2 = st.columns([1.5, 2.5])
                _an_t = an1.text_input("2-Line Update Headline", placeholder="e.g. CERC Hearing Scheduled 12 Jan 2027")
                _an_s = an2.text_input("2-Line Summary", placeholder="Key regulatory update shown on public Home page...")
                if st.form_submit_button("📢 Post to Public Home Page"):
                    if _an_t and _an_s:
                        _cn = load_market_news()
                        _cn.insert(0, {"id": f"news_{int(datetime.datetime.now().timestamp())}", "title": _an_t, "category": "Market Watch", "summary": _an_s, "date": datetime.date.today().strftime("%Y-%m-%d"), "active": True})
                        save_market_news(_cn)
                        st.success("✅ Posted to public Home page!")

        with adm_b:
            _db_lbl = "Supabase/PostgreSQL Connected" if is_cloud_db_configured() else "Online JSON Store Active (Supabase/Postgres env hook ready)"
            st.caption(f"🗄️ **Database Status:** `{_db_lbl}` — edit any cycle online without touching local Excel.")
            _db_yr = st.selectbox("Select Compliance Cycle to Edit Online", COMPLIANCE_YEARS, index=1, key="adm_b_yr_sel")
            _db_loaded = load_online_cycle_data(int(_db_yr))
            _db_base = _db_loaded if _db_loaded is not None else sim_df.copy()
            _db_checked = run_cycle_sanity_checks(_db_base)
            _bad_cnt = int((_db_checked["Sanity_Flag"] != "OK").sum()) if "Sanity_Flag" in _db_checked.columns else 0
            if _bad_cnt > 0:
                st.error(f"🚩 {_bad_cnt} row(s) flagged with sanity check errors (e.g., Target > Baseline). Review `Sanity_Flag` below.")
            _db_edited = st.data_editor(
                _db_checked[["Company", "Plant", "Reg_Number", "Baseline_GEI", "Target_GEI", "Actual_Production", "Mode_GEI", "Sanity_Flag"]].head(50),
                use_container_width=True, hide_index=True, key=f"adm_b_ed_{_db_yr}"
            )
            if st.button(f"💾 Save Cycle {_db_yr} to Online Database", type="primary", key=f"adm_b_save_{_db_yr}"):
                save_online_cycle_data(int(_db_yr), _db_edited)
                st.success(f"✅ Saved Cycle {_db_yr} online!")

        with adm_c:
            st.caption("Backend simulation defaults, 9-Sector Sandbox status & 1-Minute Dummy Plant math verification.")
            st.write(f"• **Active Defaults:** Policy Uplift = `+1.0%` proportional | Best-Case Floor = `-1.5%` | Sanity Bounds = `±5%` | Seed = `{SEED}` | Sessions = `{N_PRICE_SESSIONS:,}`")
            if st.button("🧪 Run 1-Minute Dummy Plant Sanity Check", type="primary", key="adm_c_dummy_chk"):
                _chk = run_dummy_plant_sanity_check()
                if _chk["passed"]:
                    st.success(f"✅ **MATH VERIFIED:** Output 1,000,000 t | Target 0.58 | Actual 0.59 | ₹1,000/CCC → **{_chk['net_ccc']:,.0f} CCCs / ₹{_chk['cashflow_cr']:+.2f} Cr** (Matches {_chk['expected']}).")
                else:
                    st.error(f"❌ Sanity Check Failed: Got {_chk['net_ccc']:,.0f} CCCs / ₹{_chk['cashflow_cr']:+.2f} Cr (Expected {_chk['expected']}).")

    # ===========================================================================
    # 12 ADMIN TABS (Full Analyst Diagnostics)
    # ===========================================================================
    (tab_data, tab_ccc, tab_price, tab_install, tab_cbam, tab_predict,
     tab_news, tab_intake, tab_market, tab_company, tab_autoupdate, tab_downloads, tab_faq) = st.tabs([
        "📊 Facility Data",
        "⚡ CCC Monte Carlo",
        "💰 Price Discovery",
        "🏭 Plant Abatement Planner",
        "🌍 CBAM",
        "🔮 Multi-Year Prediction",
        "📢 Market News",
        "📋 Intake Approval",
        "📈 Market Analytics",
        "📊 Company Rankings",
        "🤖 Pipeline Auto-Update",
        "💾 Downloads",
        "❓ Knowledge Base & FAQs"
    ])

    # -------------------- Tab 1: Facility Data --------------------
    with tab_data:
        render_tab_guide(
            f"National Facility Input Table — All 248 Installations (Compliance Year: {compliance_year})",
            "Master Regulated Facility Database • Baseline Verification & Stochastic Operational Parameters",
            """### 📊 Operational Guide: National Facility Input Table
**Overview**:
Master database of all 248 designated consumer industrial facilities registered under India's Carbon Credit Trading Scheme (CCTS) across Cement, Aluminium, Chlor-Alkali, Pulp & Paper, and Steel.

#### 🔒 Statutory Baselines (Fixed & Locked)
- **Baseline GHG Emission Intensity (GEI)** & **Base Production**: Historical benchmarks verified by BEE accredited carbon verifiers.
- **Target GEI**: Mandated compliance benchmark for the active cycle.

#### ✏️ Dynamic Operations
- **Actual Production** & **Mode GEI**: Double-click any cell to adjust operational volumes or plant emission intensities. Custom edits automatically propagate into national Monte Carlo market runs."""
        )
        st.info("✏️ **Double-click any cell below to edit actual plant production or GHG intensity.** Custom edits automatically feed into the 10,000-iteration CCC Monte Carlo simulation.")

        adm_ov_storage_key = f"admin_overrides_{compliance_year}"
        if compliance_year > 2026:
            admin_ov = st.session_state.get(adm_ov_storage_key, {})
        else:
            admin_ov = st.session_state.get(adm_ov_storage_key, st.session_state.get("admin_overrides", {}))

        if compliance_year > 2026:
            st.warning(f"📅 **Future Compliance Year {compliance_year} Active**: National registry inputs for {compliance_year} are currently blank (0s) for statutory intake. Enter facility targets below, or auto-project across all 248 plants using draft BEE tightening CAGR.")
            btn_adm_col1, btn_adm_col2 = st.columns([2.5, 2])
            with btn_adm_col1:
                if st.button(f"✨ Auto-Project All 248 Plants for {compliance_year} (from 2026)", key=f"btn_adm_proj_{compliance_year}", type="secondary"):
                    master_plants = _load_existing_main(EXCEL_PATH)
                    dt = compliance_year - 2026
                    for idx_m, p_row in master_plants.iterrows():
                        r_id = str(p_row.get("Reg_Number", f"Reg_{idx_m}"))
                        t_gei_base = float(p_row.get("Target_GEI", 0.0) or 0.0)
                        b_prod_base = float(p_row.get("Base_Production", 0.0) or 0.0)
                        proj_tgei = round(t_gei_base * ((1.0 - 0.02) ** dt), 4)
                        proj_prod = round(b_prod_base * ((1.0 + 0.04) ** dt), 0)
                        if r_id not in admin_ov: admin_ov[r_id] = {}
                        admin_ov[r_id]["Target_GEI"] = proj_tgei
                        admin_ov[r_id]["Baseline_GEI"] = float(p_row.get("Baseline_GEI", 0.0) or 0.0)
                        admin_ov[r_id]["Actual_Production"] = proj_prod
                        admin_ov[r_id]["Base_Production"] = b_prod_base
                        admin_ov[r_id]["Mode_GEI"] = proj_tgei
                        admin_ov[r_id]["Low_GEI"] = proj_tgei * 0.98 if proj_tgei > 0 else 0.0
                        admin_ov[r_id]["High_GEI"] = proj_tgei * 1.02 if proj_tgei > 0 else 0.0
                        admin_ov[r_id]["Min_GEI"] = proj_tgei * 0.98 if proj_tgei > 0 else 0.0
                        admin_ov[r_id]["Max_GEI"] = proj_tgei * 1.02 if proj_tgei > 0 else 0.0
                    st.session_state[adm_ov_storage_key] = admin_ov
                    _ss("admin_overrides", admin_ov)
                    st.rerun()
            with btn_adm_col2:
                if st.button(f"🧹 Clear Year {compliance_year} to Blank (0s)", key=f"btn_adm_clear_{compliance_year}"):
                    st.session_state[adm_ov_storage_key] = {}
                    _ss("admin_overrides", {})
                    st.rerun()

        # Filters and reset button
        f_c1, f_c2, f_c3 = st.columns([1.5, 1.5, 1])
        with f_c1:
            all_sectors = ["All"] + sorted([str(s) for s in sim_df["Sector"].dropna().unique()]) if "Sector" in sim_df.columns else ["All"]
            fil_sec = st.selectbox("Filter by Sector", all_sectors, key=f"admin_fil_sec_{compliance_year}")
        with f_c2:
            all_companies = ["All"] + sorted([str(c) for c in sim_df["Company"].dropna().unique()]) if "Company" in sim_df.columns else ["All"]
            fil_comp = st.selectbox("Filter by Company", all_companies, key=f"admin_fil_comp_{compliance_year}")
        with f_c3:
            if st.button("🔄 Reset Overrides", use_container_width=True, key=f"admin_reset_edits_btn_{compliance_year}"):
                st.session_state[adm_ov_storage_key] = {}
                _ss("admin_overrides", {})
                st.rerun()

        view_df = sim_df.copy()
        if fil_sec != "All" and "Sector" in view_df.columns:
            view_df = view_df[view_df["Sector"] == fil_sec]
        if fil_comp != "All" and "Company" in view_df.columns:
            view_df = view_df[view_df["Company"] == fil_comp]

        tot_bprod_adm = float(view_df["Base_Production"].fillna(0).sum())
        tot_aprod_adm = float(view_df["Actual_Production"].fillna(0).sum())
        w_bgei_adm = (view_df["Baseline_GEI"].fillna(0) * view_df["Base_Production"].fillna(0)).sum() / (tot_bprod_adm if tot_bprod_adm > 0 else 1)
        w_tgei_adm = (view_df["Target_GEI"].fillna(0) * view_df["Actual_Production"].fillna(0)).sum() / (tot_aprod_adm if tot_aprod_adm > 0 else 1)

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Facilities Shown", f"{len(view_df):,} of {len(sim_df):,}")
        if tot_bprod_adm > 0:
            k2.metric(f"Base Output ({compliance_year})", f"{tot_bprod_adm/1e6:,.2f} Mt")
        else:
            k2.metric(f"Base Output ({compliance_year})", "0.00 Mt (Blank)")

        if tot_aprod_adm > 0 and tot_bprod_adm > 0:
            k3.metric(f"Target Output ({compliance_year})", f"{tot_aprod_adm/1e6:,.2f} Mt", delta=f"{((tot_aprod_adm - tot_bprod_adm) / tot_bprod_adm) * 100:+.1f}%")
        elif tot_aprod_adm > 0:
            k3.metric(f"Target Output ({compliance_year})", f"{tot_aprod_adm/1e6:,.2f} Mt")
        else:
            k3.metric(f"Target Output ({compliance_year})", "0.00 Mt (Blank)")

        if w_tgei_adm > 0 and w_bgei_adm > 0:
            k4.metric(f"Target Intensity ({compliance_year})", f"{w_tgei_adm:.4f}", delta=f"{((w_tgei_adm - w_bgei_adm) / w_bgei_adm) * 100:+.2f}% Target")
        elif w_tgei_adm > 0:
            k4.metric(f"Target Intensity ({compliance_year})", f"{w_tgei_adm:.4f}")
        else:
            k4.metric(f"Target Intensity ({compliance_year})", "0.0000 (Blank)")

        display_cols = ["S_No", "Company", "Plant", "Reg_Number", "Sector",
                        "Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production",
                        "Min_GEI", "Mode_GEI", "Max_GEI"]
        d_cols_present = [c for c in display_cols if c in view_df.columns]

        edited_admin_data = st.data_editor(
            view_df[d_cols_present],
            column_config={
                "S_No": st.column_config.NumberColumn("S.No", disabled=True),
                "Company": st.column_config.TextColumn("Company", disabled=True),
                "Plant": st.column_config.TextColumn("Installation Name", disabled=True),
                "Reg_Number": st.column_config.TextColumn("Registration ID", disabled=True),
                "Sector": st.column_config.TextColumn("Sector", disabled=True),
                "Baseline_GEI": st.column_config.NumberColumn("Baseline GEI (Fixed)", format="%.4f", disabled=True, help="Historical audited baseline GHG intensity (Fixed by Bureau of Energy Efficiency)."),
                "Target_GEI": st.column_config.NumberColumn(f"Target GEI ({compliance_year})", format="%.4f", help="Statutory annual compliance target GHG intensity."),
                "Base_Production": st.column_config.NumberColumn("Base Output (t) (Fixed)", format="%,.0f", disabled=True, help="Historical audited baseline output in tonnes (Fixed by Bureau of Energy Efficiency)."),
                "Actual_Production": st.column_config.NumberColumn(f"Achieved Output ({compliance_year}) (t)", format="%,.0f", help="Plant annual operational production output in tonnes."),
                "Min_GEI": st.column_config.NumberColumn("Best Case GEI", format="%.4f", help="Best-case operational GHG intensity."),
                "Mode_GEI": st.column_config.NumberColumn("Most Likely GEI", format="%.4f", help="Most likely / expected operating GHG intensity."),
                "Max_GEI": st.column_config.NumberColumn("Worst Case GEI", format="%.4f", help="Worst-case operating GHG intensity."),
            },
            use_container_width=True, hide_index=True, key=f"admin_facilities_editor_{compliance_year}"
        )

        for _, r_ed in edited_admin_data.iterrows():
            r_id = str(r_ed["Reg_Number"])
            if r_id not in admin_ov: admin_ov[r_id] = {}
            for col_k in ["Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI"]:
                if col_k in r_ed and pd.notna(r_ed[col_k]):
                    admin_ov[r_id][col_k] = float(r_ed[col_k])
        st.session_state[adm_ov_storage_key] = admin_ov
        if compliance_year == 2026:
            st.session_state["admin_overrides"] = admin_ov

        csv_bytes_adm = edited_admin_data.to_csv(index=False).encode("utf-8")
        st.download_button("⬇️ Export Filtered Facilities (CSV)", csv_bytes_adm, f"CCTS_facilities_{compliance_year}_edited.csv", "text/csv", key=f"admin_dl_csv_{compliance_year}")

    # -------------------- Tab 2: CCC Monte Carlo --------------------
    with tab_ccc:
        render_tab_guide(
            "National CCC Monte Carlo Simulation (Demand & Supply)",
            "10,000-Draw Stochastic PERT Model Across India's 248 Regulated Facilities",
            """### ⚡ Operational Guide: Portfolio Monte Carlo Simulation
**Overview**:
Executes a 10,000-iteration stochastic PERT trial across all 248 industrial installations nationwide to determine macro compliance demand and credit liquidity.

#### 📈 Key Outputs:
- **National Compliance Deficit**: Total volume of shortfall certificates required by non-compliant facilities.
- **National Surplus Supply**: Total volume of surplus certificates earned by over-performing plants.
- **Sector Breakdown**: Granular demand vs supply positions across Cement, Aluminium, Chlor-Alkali, Pulp & Paper, and Steel."""
        )
        c_mc1, c_mc2 = st.columns([2.5, 1.5])
        with c_mc1:
            st.write("10,000-iteration stochastic Monte Carlo model reflecting plant-level production and intensity uncertainty.")
        with c_mc2:
            if st.button("⚡ Run / Re-Run 10,000 Monte Carlo Iterations", type="primary", use_container_width=True, key="admin_tab2_run_mc", help="Executes 10,000 stochastic PERT Monte Carlo draws across all facilities to determine expected gross compliance deficits and surplus certificate volumes."):
                st.session_state["admin_trigger_mc"] = True
                st.rerun()

        if summary is not None and res_df is not None:
            c1, c2, c3, c4 = st.columns(4)
            tot_dem = float(summary.get("total_gross_demand", 0.0))
            tot_sup = float(summary.get("total_gross_supply", 0.0))
            mean_net = float(summary.get("total_mean_net", 0.0))
            c1.metric("Gross Demand (Purchases)", f"{tot_dem:,.0f} CCCs")
            c2.metric("Gross Supply (Credits)", f"{tot_sup:,.0f} CCCs")
            c3.metric("Net Mean Balance", f"{mean_net:+,.0f} CCCs")
            c4.metric("Market Stance", "Deficit (Short)" if mean_net < 0 else "Surplus (Long)")

            n_dem_plants = int((res_df["Expected_Purchases_Demand"] > 0).sum()) if "Expected_Purchases_Demand" in res_df.columns else 0
            n_sup_plants = int((res_df["Expected_Credits_Surplus"] > 0).sum()) if "Expected_Credits_Surplus" in res_df.columns else 0
            p10_val = float(summary.get("total_p10", summary.get("p10_net", 0.0)))
            p90_val = float(summary.get("total_p90", summary.get("p90_net", 0.0)))

            c5, c6, c7, c8 = st.columns(4)
            c5.metric("Demand Plants (Buyers)", f"{n_dem_plants:,}")
            c6.metric("Supply Plants (Sellers)", f"{n_sup_plants:,}")
            c7.metric("P10 Net Deficit Bound", f"{p10_val:+,.0f} CCCs")
            c8.metric("P90 Net Deficit Bound", f"{p90_val:+,.0f} CCCs")

            cols_to_show = [
                c for c in [
                    "Reg_Number", "Company", "Plant", "Sector", "Baseline_GEI", "Target_GEI",
                    "Actual_Production", "Expected_Credits_Surplus", "Expected_Purchases_Demand",
                    "Mean_Net_Position_CCC", "P10_Net_Position", "P90_Net_Position", "Chance_of_Shortfall"
                ] if c in res_df.columns
            ]
            st.dataframe(
                res_df[cols_to_show].style.format({
                    "Baseline_GEI": "{:.4f}", "Target_GEI": "{:.4f}", "Actual_Production": "{:,.0f}",
                    "Expected_Credits_Surplus": "{:,.0f}", "Expected_Purchases_Demand": "{:,.0f}",
                    "Mean_Net_Position_CCC": "{:+,.0f}", "P10_Net_Position": "{:+,.0f}", "P90_Net_Position": "{:+,.0f}",
                    "Chance_of_Shortfall": "{:.1%}",
                }),
                use_container_width=True, hide_index=True
            )
        else:
            st.info("👆 Click **'⚡ Stochastic PERT Engine (10k Draws)'** or **'🚀 Execute Full Market Settlement'** in the cockpit above to execute Monte Carlo simulations.")

    # -------------------- Tab 3: Price Discovery --------------------
    with tab_price:
        render_tab_guide(
            "Market-Clearing Price Discovery (MACC-Anchored • 5,000 Sessions)",
            "Power Exchange Sealed Double-Auction Simulator • Merit-Order Clearance",
            """### 💰 Operational Guide: Price Discovery Engine
**Concept & Purpose**:
Simulates 5,000 sealed double-auction clearing rounds across the national 248-plant order book bounded between **Floor Price** and statutory **Forbearance Price**.

#### 🏛️ Clearing Engine:
- **MACC-Anchored Rational Bidding**: Buyer willingness-to-pay is anchored to internal Marginal Abatement Cost (`₹/tCO₂`) and capped at Forbearance Price.

#### 🧭 Step-by-Step Usage:
1. Set **Floor Price** and **Forbearance Price** in the left sidebar.
2. Run **Double-Auction Clearance (5k Runs)** or **Full Market Settlement**.
3. Inspect **Expected MCP**, **P90 Risk Cap**, **Market Fill Rate**, and supply/demand intersection curves below."""
        )
        c_pd1, c_pd2 = st.columns([2.5, 1.5])
        with c_pd1:
            st.write("Double-auction closed-order market clearing across discrete price ticks.")
        with c_pd2:
            if st.button("💰 Run / Re-Run 5,000 Price Discovery Sessions", type="primary", use_container_width=True, key="admin_tab3_run_pd", help="Executes 5,000 sealed double-auction sessions across power exchanges (PXIL/IEX style) to determine merit-order clearance price (MCP) and liquidity depth."):
                st.session_state["admin_trigger_pd"] = True
                st.rerun()
        if price_summary is not None:
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Expected MCP", f"₹{price_summary['expected_mcp']:.0f}")
            c2.metric("P50 Median", f"₹{price_summary['p50']:.0f}")
            c3.metric("P90 Risk Cap", f"₹{price_summary['p90']:.0f}")
            _adm_nat_sup = float(price_summary.get("total_base_supply", 0.0) or 0.0)
            _adm_tot_dem = float(summary.get("total_gross_demand", 0.0) or 0.0) if summary else 0.0
            _adm_fill = (min(1.0, _adm_nat_sup / _adm_tot_dem) * 100.0) if _adm_tot_dem > 0 else 100.0
            c4.metric("Market Fill Rate", f"{_adm_fill:.1f}%")

            c5, c6 = st.columns(2)
            c5.metric("Active Double-Auction Buyers", f"{price_summary['n_buyers']:,}")
            c6.metric("Active Double-Auction Sellers", f"{price_summary['n_sellers']:,}")

            if price_summary.get("buy_fill_rate_pct") is not None or price_summary.get("sell_fill_rate_pct") is not None:
                st.markdown("#### 🎯 Sealed Double-Auction Execution Scorecard")
                sc1, sc2, sc3, sc4 = st.columns(4)
                if price_summary.get("buy_fill_rate_pct") is not None:
                    sc1.metric("Buy Order Fill Rate", f"{price_summary['buy_fill_rate_pct']:.1f}%")
                    sc2.metric("Avg Cleared Buy MCP", f"₹{price_summary['avg_buy_cleared_mcp']:,.0f}" if price_summary.get("avg_buy_cleared_mcp") else "Unfilled")
                if price_summary.get("sell_fill_rate_pct") is not None:
                    sc3.metric("Sell Order Fill Rate", f"{price_summary['sell_fill_rate_pct']:.1f}%")
                    sc4.metric("Avg Cleared Sell MCP", f"₹{price_summary['avg_sell_cleared_mcp']:,.0f}" if price_summary.get("avg_sell_cleared_mcp") else "Unfilled")

            col_a, col_b = st.columns(2)
            # 1. Merit-Order X-Curve
            fig_mo = go.Figure()
            fig_mo.add_trace(go.Scatter(
                x=curves_df["Avg_Demand"], y=curves_df["Price_Tick_INR"],
                mode="lines", name="Aggregate Demand", line=dict(color="#1f77b4", width=3),
                hovertemplate="Price: ₹%{y:.0f}<br>Demand: %{x:,.0f}<extra></extra>"))
            fig_mo.add_trace(go.Scatter(
                x=curves_df["Avg_Supply"], y=curves_df["Price_Tick_INR"],
                mode="lines", name="Aggregate Supply", line=dict(color="#d62728", width=3),
                hovertemplate="Price: ₹%{y:.0f}<br>Supply: %{x:,.0f}<extra></extra>"))
            fig_mo.add_trace(go.Scatter(
                x=[price_summary["avg_cleared_volume"]], y=[price_summary["expected_mcp"]],
                mode="markers", name="Expected MCP",
                marker=dict(color="#2ca02c", size=14, symbol="diamond", line=dict(width=2, color="black")),
                hovertemplate="MCP: ₹%{y:.0f}<br>Volume: %{x:,.0f}<extra></extra>"))
            fig_mo.update_layout(
                title="1. Merit-Order Equilibrium X-Curve", xaxis_title="Volume (CCCs)",
                yaxis_title="Price (₹)", yaxis=dict(autorange="reversed"),
                template=get_plotly_template(), height=420, margin=dict(l=10, r=10, t=40, b=10)
            )
            col_a.plotly_chart(fig_mo, use_container_width=True)
            col_a.info("📈 **Merit-Order Equilibrium X-Curve**: Displays aggregate demand (downward-sloping blue curve) against aggregate supply (upward-sloping red curve) across all compliance price ticks. The green diamond indicates the Expected Market-Clearing Price (MCP) where supply and demand intersect in double-auction equilibrium.")

            # 2. Probability & Liquidity Depth
            fig_mp = make_subplots(specs=[[{"secondary_y": True}]])
            fig_mp.add_trace(go.Bar(
                x=price_tick_df["Price_Tick_INR"], y=price_tick_df["Assigned_Probability"] * 100,
                name="Clearing Probability (%)", marker_color="#1f77b4",
                hovertemplate="Price: ₹%{x:.0f}<br>Probability: %{y:.2f}%<extra></extra>"),
                secondary_y=False)
            fig_mp.add_trace(go.Scatter(
                x=price_tick_df["Price_Tick_INR"], y=price_tick_df["Avg_Cleared_Volume"],
                mode="lines+markers", name="Avg Cleared Volume", line=dict(color="#ff7f0e", width=3),
                hovertemplate="Price: ₹%{x:.0f}<br>Volume: %{y:,.0f}<extra></extra>"),
                secondary_y=True)
            fig_mp.add_vline(x=price_summary["expected_mcp"], line=dict(color="green", width=2, dash="dash"),
                             annotation_text=f"Expected MCP ₹{price_summary['expected_mcp']:.0f}")
            fig_mp.add_vline(x=price_summary["p90"], line=dict(color="red", width=2, dash="dot"),
                             annotation_text=f"P90 Risk Cap ₹{price_summary['p90']:.0f}")
            fig_mp.update_layout(
                title="2. MCP Probability & Traded Liquidity Depth",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                template=get_plotly_template(), height=420, margin=dict(l=10, r=10, t=40, b=10)
            )
            col_b.plotly_chart(fig_mp, use_container_width=True)
            col_b.info("📊 **Probability & Traded Liquidity Depth**: The blue bars represent the empirical probability distribution of clearing at each discrete price tick across 5,000 Monte Carlo sessions. The orange curve tracks the average CCC transaction liquidity depth. Vertical dashed lines mark the Expected MCP and P90 risk ceiling.")

            # 3. Cumulative Risk CDF
            fig_cdf = go.Figure()
            sorted_mcp = np.sort(sim_mcps) if sim_mcps else np.array([price_summary["expected_mcp"]])
            cdf = np.arange(1, len(sorted_mcp) + 1) / len(sorted_mcp)
            fig_cdf.add_trace(go.Scatter(
                x=sorted_mcp, y=cdf * 100, mode="lines", name="CDF",
                line=dict(color="#6a3d9a", width=3),
                hovertemplate="Price: ₹%{x:.0f}<br>Cumulative: %{y:.1f}%<extra></extra>"))
            fig_cdf.add_vline(x=price_summary["p50"], line=dict(color="green", width=2, dash="dash"),
                              annotation_text=f"P50 ₹{price_summary['p50']:.0f}")
            fig_cdf.add_vline(x=price_summary["p90"], line=dict(color="red", width=2, dash="dot"),
                              annotation_text=f"P90 ₹{price_summary['p90']:.0f}")
            fig_cdf.update_layout(
                title="3. Cumulative Risk Distribution Function (CDF)", xaxis_title="Clearing Price (₹)",
                yaxis_title="Cumulative Probability (%)", template=get_plotly_template(),
                height=420, margin=dict(l=10, r=10, t=40, b=10)
            )
            st.plotly_chart(fig_cdf, use_container_width=True)
            st.info("📉 **Cumulative Risk Distribution (CDF)**: Demonstrates the cumulative probability that the market clears at or below a given price level. Key risk thresholds include P50 (median price) and P90 (90th percentile price ceiling), used by corporate treasuries to set hedging limits and provision capital reserves.")

            # 4. National Macroeconomic Sensitivity Tornado & Value-at-Risk (VaR)
            st.markdown("---")
            emcp_adm = float(price_summary["expected_mcp"])
            p50_adm = float(price_summary["p50"])
            p90_adm = float(price_summary["p90"])
            tot_mkt_dem = float(summary.get("total_gross_demand", 0.0)) if summary else 1500000.0
            tot_mkt_sup = float(summary.get("total_gross_supply", 0.0)) if summary else 1200000.0
            base_mkt_outlay_cr = (tot_mkt_dem * emcp_adm) / 1e7

            # Derive real dynamic sensitivity calculations:
            prod_shock_down = ((tot_mkt_dem * 1.10) * emcp_adm)/1e7 - base_mkt_outlay_cr
            prod_shock_up = -(((tot_mkt_dem * 0.90) * emcp_adm)/1e7 - base_mkt_outlay_cr)

            mkt_squeeze_down = (tot_mkt_dem * (p90_adm - emcp_adm)) / 1e7
            mkt_squeeze_up = -(tot_mkt_dem * (emcp_adm - p50_adm)) / 1e7

            active_bank_pct = float(_ss("banking_pct", 0))
            bank_supply_delta = max(0.15, active_bank_pct / 100.0) * (tot_mkt_dem / max(1.0, tot_mkt_sup))
            bank_down = (tot_mkt_dem * emcp_adm * bank_supply_delta * 0.5) / 1e7
            bank_up = -(tot_mkt_dem * emcp_adm * 0.08) / 1e7

            capex_down = (tot_mkt_dem * 0.15 * emcp_adm) / 1e7
            capex_up = -(tot_mkt_dem * 0.07 * emcp_adm) / 1e7

            tight_down = (tot_mkt_dem * 0.18 * emcp_adm) / 1e7
            tight_up = -(tot_mkt_dem * 0.06 * emcp_adm) / 1e7

            sens_factors_adm = [
                ("National Output Shock (±10% Industrial Production)", prod_shock_down, prod_shock_up),
                ("Market Price Squeeze (P90 Clearing vs E[MCP])", mkt_squeeze_down, mkt_squeeze_up),
                (f"Supply Withheld via Banking ({active_bank_pct:.0f}% Carry-Forward)", bank_down, bank_up),
                ("MACC Capex Commissioning Lag (+6 Months Delay)", capex_down, capex_up),
                ("BEE Statutory Target Tightening (+2.0% Annual)", tight_down, tight_up),
            ]
            t_lbls_adm = [s[0] for s in sens_factors_adm]
            t_pos_adm = [max(0.01, float(s[1])) for s in sens_factors_adm]
            t_neg_adm = [-max(0.01, float(s[2])) for s in sens_factors_adm]

            fig_tornado_adm = go.Figure()
            fig_tornado_adm.add_trace(go.Bar(
                y=t_lbls_adm, x=t_pos_adm, orientation='h', name='Downside Budget Exposure (+₹ Cr)',
                marker_color='#dc2626', hovertemplate='Downside Impact: +₹%{x:,.2f} Cr<extra></extra>'
            ))
            fig_tornado_adm.add_trace(go.Bar(
                y=t_lbls_adm, x=t_neg_adm, orientation='h', name='Upside Cost Savings (-₹ Cr)',
                marker_color='#059669', hovertemplate='Upside Savings: %{x:,.2f} Cr<extra></extra>'
            ))
            fig_tornado_adm.update_layout(
                title="4. Macroeconomic Sensitivity Tornado & National Value-at-Risk (VaR)",
                barmode='relative', xaxis_title="Market Capitalization Impact (₹ Crores vs Baseline)",
                yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=400,
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                margin=dict(l=10, r=10, t=40, b=10)
            )
            st.plotly_chart(fig_tornado_adm, use_container_width=True)
            st.info(f"🌪️ **Macroeconomic Sensitivity Tornado**: Models the systemic financial sensitivity of the national CCTS market across 5 macroeconomic variables. Bars reflect capital deviation from the baseline ₹{base_mkt_outlay_cr:,.1f} Cr market outlay, helping market authorities assess systemic liquidity risks and price shock absorbers.")

            # 5. National Exchange Liquidity Windows & Seasonal Price Trajectory
            st.markdown("---")
            q_months = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre-Audit)", "Apr (Q3 Close)", "Jun (True-Up Rush)", "Jul 31 (BEE Deadline)"]
            sim_mcp_curve_adm = [
                p50_adm * 0.95,
                p50_adm,
                emcp_adm * 0.98,
                emcp_adm,
                emcp_adm * 1.05,
                p90_adm * 0.92,
                p90_adm
            ]
            nat_liquidity_dist = [35.0, 15.0, 20.0, 10.0, 12.0, 5.0, 3.0]

            fig_tranche_adm = make_subplots(specs=[[{"secondary_y": True}]])
            fig_tranche_adm.add_trace(
                go.Bar(x=q_months, y=nat_liquidity_dist, name="Projected Exchange Traded Volume Share (%)", marker_color="#0284c7", opacity=0.85),
                secondary_y=False
            )
            fig_tranche_adm.add_trace(
                go.Scatter(x=q_months, y=sim_mcp_curve_adm, mode="lines+markers", name="Exchange Clearing Price Trajectory (₹/CCC)", line=dict(color="#e11d48", width=3)),
                secondary_y=True
            )
            fig_tranche_adm.update_layout(
                title="5. Power Exchange Liquidity Windows & Seasonal Price Clearing Trajectory (IEX / PXIL)",
                template=get_plotly_template(), height=400,
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                margin=dict(l=10, r=10, t=40, b=10)
            )
            fig_tranche_adm.update_yaxes(title_text="Quarterly Trading Volume Share (%)", secondary_y=False)
            fig_tranche_adm.update_yaxes(title_text="Projected Clearing Price (₹/CCC)", secondary_y=True)
            st.plotly_chart(fig_tranche_adm, use_container_width=True)
            st.info("📅 **Exchange Liquidity Windows & Seasonal Price Trajectory**: Projects cyclical trading liquidity and price escalation across the 4 quarterly compliance tranches on IEX and PXIL. Liquidity peaks in Q1 following primary certificate issuance, with secondary peaks before statutory audit deadlines, while prices systematically rise towards the P90 ceiling as the July 31 compliance deadline approaches.")

            st.dataframe(price_tick_df, use_container_width=True, hide_index=True)
        else:
            st.info("👆 Click **'💰 2. Run Price Discovery (5k Sessions)'** or **'🚀 3. Run Full End-to-End Simulation'** above to generate price discovery results.")

    # -------------------- Tab 4: Plant Abatement Planner --------------------
    with tab_install:
        render_tab_guide(
            "Plant Abatement Planner — MACC Step Curve & Sealed Auction Order",
            "Plant-Level Granular Audit & National Abatement Step-Curve Analysis",
            """### 🏭 Operational Guide: Plant Abatement Planner
**Concept & Purpose**:
Drills down into any of India's 248 obligated facilities to inspect marginal abatement cost curves (MACC) vs market clearing expectations and calculate unit-level make-vs-buy economics.

#### 🧭 Step-by-Step Controls:
1. **Select Company & Installation**: Pick any obligated consumer and unit to inspect its statutory Target GEI, baseline gap, and technical levers.
2. **Interactive MACC Table**: Adjust abatement potential (`tCO₂`) or marginal cost (`₹/tCO₂`); exhausted projects can be zeroed (`0`).
3. **Abatement Comparison**: Compare internal MACC cost directly against Expected MCP and statutory **Forbearance Price**."""
        )

        if sim_df is not None and not sim_df.empty:
            avail_companies = sorted(sim_df["Company"].dropna().unique())
        else:
            avail_companies = sorted(load_company_credentials()["companies"].keys())

        sel_company = st.selectbox("Select Company", avail_companies, key="sel_company_studio_admin")
        if sim_df is not None and not sim_df.empty:
            studio_df = sim_df[sim_df["Company"] == sel_company].copy()
        else:
            studio_df = pd.DataFrame(columns=MAIN_SHEET_COLS + ["Sector"])

        sector_emissions = get_sector_emissions_mtco2()
        macc_data = load_macc()

        if not studio_df.empty:
            sel_plant = st.selectbox("Select Installation", sorted(studio_df["Plant"].unique()), key="sel_inst_studio_admin")
            plant_rows = studio_df[studio_df["Plant"] == sel_plant]
        else:
            sel_plant, plant_rows = "", pd.DataFrame()

        if not plant_rows.empty and sel_plant:
            sel_reg = st.selectbox("Select Facility Registration", plant_rows["Reg_Number"].tolist(), key="sel_reg_studio_admin")
            plant = plant_rows[plant_rows["Reg_Number"] == sel_reg].iloc[0]
            sector = plant.get("Sector", "Cement")
            plant_name = plant["Plant"]

            base_em = float((plant["Actual_Production"] or 0) * (plant["Baseline_GEI"] or 0))
            sec_mt = float(sector_emissions.get(sector, 0) or 0)
            scale_pct = (base_em / (sec_mt * 1_000_000.0) * 100.0) if sec_mt > 0 else 0.0

            plant_purch = plant_cred = 0.0
            if res_df is not None and sel_reg in res_df["Reg_Number"].values:
                rm = res_df[res_df["Reg_Number"] == sel_reg].iloc[0]
                plant_purch, plant_cred = float(rm["Expected_Purchases_Demand"]), float(rm["Expected_Credits_Surplus"])
            else:
                db = ((plant["Target_GEI"] or 0) - (plant["Mode_GEI"] or plant["Baseline_GEI"] or 0)) * (plant["Actual_Production"] or 0)
                if db < 0:
                    plant_purch = abs(db)
                else:
                    plant_cred = db

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("Sector", sector)
            k2.metric("Baseline Emissions", f"{base_em:,.0f} tCO₂")
            k3.metric("Sector National Baseline", f"{sec_mt:,.1f} MtCO₂")
            k4.metric("Plant National Share", f"{scale_pct:.3f}%")
            k5.metric("Pre-MACC Position", f"-{plant_purch:,.0f} Deficit" if plant_purch > 0 else f"+{plant_cred:,.0f} Surplus")

            st.divider()
            st.subheader("Step 1: Choose Internal MACC Abatement Levers")
            macc_table = compute_plant_macc_table(sector, base_em, macc_data, sector_emissions)
            mcp_display = float(price_summary["expected_mcp"]) if price_summary else float(DEFAULT_PRICE_CAP)

            if not macc_table.empty:
                ms = macc_table.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy()
                ms["Adopt"] = ms["Cost_INR_tCO2"].fillna(999999) <= mcp_display
                dcols = ["Adopt", "Lever", "Category", "Annual_Abatement_MtCO2", "Plant_Abatement_Capacity_tCO2", "Cost_USD_tCO2", "Cost_INR_tCO2"]
                for dc in dcols:
                    if dc not in ms.columns:
                        ms[dc] = 0.0

                edited_macc = st.data_editor(
                    ms[dcols],
                    column_config={
                        "Adopt": st.column_config.CheckboxColumn("Adopt Internally?", default=False),
                        "Lever": st.column_config.TextColumn("Abatement Lever", disabled=True),
                        "Category": st.column_config.TextColumn("Category", disabled=True),
                        "Annual_Abatement_MtCO2": st.column_config.NumberColumn("Sector Potential (MtCO₂)", format="%.3f", disabled=True),
                        "Plant_Abatement_Capacity_tCO2": st.column_config.NumberColumn("Plant Scaled Capacity (tCO₂)", format="%,.0f"),
                        "Cost_USD_tCO2": st.column_config.NumberColumn("Cost ($/tCO₂)", format="$%.1f", disabled=True),
                        "Cost_INR_tCO2": st.column_config.NumberColumn("Cost (₹/tCO₂)", format="₹%,.0f"),
                    },
                    use_container_width=True, hide_index=True, key=f"macc_ed_adm_{sel_reg}",
                )

                cdf = edited_macc.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy()
                widths = cdf["Plant_Abatement_Capacity_tCO2"].fillna(0).clip(lower=0).to_numpy(dtype=float)
                costs = cdf["Cost_INR_tCO2"].fillna(0).to_numpy(dtype=float)
                cum_r = np.cumsum(widths)
                cum_l = np.concatenate([[0.0], cum_r[:-1]])
                centers = (cum_l + cum_r) / 2.0
                colors = ["#2e7d32" if a else ("#1565c0" if c <= mcp_display else "#ef6c00") for a, c in zip(cdf["Adopt"], costs)]

                st.subheader("Marginal Abatement Cost Curve (MACC) Visualizer", help="The MACC curve ranks projects from lowest to highest marginal cost (left to right). Bar width = annual CO2 abatement capacity (tCO2), and bar height = cost in ₹/tCO2. Levers below the dashed Expected MCP line are economically optimal to adopt internally.")
                fig_macc = go.Figure()
                fig_macc.add_trace(go.Bar(
                    x=centers, y=costs, width=widths, marker_color=colors, marker_line=dict(color="white", width=1),
                    customdata=np.stack([cdf["Lever"], cdf["Category"], widths, cum_r, np.where(cdf["Adopt"], "Adopted", "Not Adopted")], axis=-1),
                    hovertemplate="<b>%{customdata[0]}</b> (%{customdata[1]})<br>Cost (Y): ₹%{y:,.0f}/tCO₂<br>Capacity Width: %{customdata[2]:,.0f} tCO₂<br>Cumulative Abatement (X): %{customdata[3]:,.0f} tCO₂<br>Status: %{customdata[4]}<extra></extra>",
                    name="MACC Levers",
                ))
                fig_macc.add_hline(y=mcp_display, line=dict(color="#d32f2f", width=2, dash="dash"), annotation_text=f"Expected MCP: ₹{mcp_display:,.0f}/CCC")
                if plant_purch > 0:
                    fig_macc.add_vline(x=plant_purch, line=dict(color="#6a1b9a", width=2, dash="dot"), annotation_text=f"Deficit: {plant_purch:,.0f} tCO₂")
                fig_macc.update_layout(
                    title=f"Marginal Abatement Cost Curve — {plant_name} ({sector})",
                    xaxis_title="Cumulative Plant Abatement Potential (tCO₂)",
                    yaxis_title="Marginal Abatement Cost (₹ / tCO₂)",
                    template=get_plotly_template(), height=440, bargap=0, margin=dict(l=10, r=10, t=45, b=10),
                )
                st.plotly_chart(fig_macc, use_container_width=True)

                adopted = edited_macc[edited_macc["Adopt"] == True]
                sel_abated = float(adopted["Plant_Abatement_Capacity_tCO2"].fillna(0).sum())
                abate_cost = float((adopted["Plant_Abatement_Capacity_tCO2"].fillna(0) * adopted["Cost_INR_tCO2"].fillna(0)).sum())
                net_def = max(0.0, plant_purch - sel_abated) if plant_purch > 0 else 0.0
                net_sur = max(0.0, sel_abated - plant_purch) if plant_purch > 0 else (plant_cred + sel_abated)
                marg_px = get_marginal_abatement_cap(edited_macc, max(net_def, 1.0), float(price_floor), float(price_cap))

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Selected Internal Abatement", f"{sel_abated:,.0f} tCO₂")
                m2.metric("Internal Abatement Cost", f"₹{abate_cost:,.0f}")
                m3.metric("Post-MACC Auction Volume", f"Buy {net_def:,.0f} CCC" if net_def > 0 else f"Sell {net_sur:,.0f} CCC")
                m4.metric("Marginal MACC Cost", f"₹{marg_px:,.0f}/CCC")
            else:
                sel_abated, net_def, net_sur, marg_px = 0.0, plant_purch, plant_cred, float(mcp_display)

            st.divider()
            st.subheader("Step 2: Enter Sealed Buy / Sell Price & Lock Order")
            auc_side = st.radio("Order Side", ["Buy Credits (Deficit)", "Sell Credits (Surplus)"], index=0 if net_def > 0 else 1, horizontal=True, key=f"auc_side_adm_{sel_reg}")
            def_px = float(min(max(round(marg_px / 25) * 25, price_floor), price_cap))
            sealed_px = st.number_input("Your Sealed Limit Price (₹/CCC)", min_value=float(price_floor), max_value=float(price_cap), value=def_px, step=25.0, key=f"sealed_px_adm_{sel_reg}")

            b1, b2 = st.columns(2)
            with b1:
                if st.button("🚀 Lock MACC & Sealed Price (Then Click Run Full Model)", type="primary", use_container_width=True, key=f"lock_auc_adm_{sel_reg}"):
                    ab_ov = dict(_ss("macc_abate_overrides", {}))
                    ab_ov[sel_reg] = sel_abated
                    st.session_state["macc_abate_overrides"] = ab_ov
                    bid_ov = dict(_ss("auction_bid_overrides", {}))
                    bid_ov[sel_reg] = {"side": "buy" if "Buy" in auc_side else "sell", "price": float(sealed_px), "abated_tco2": sel_abated}
                    st.session_state["auction_bid_overrides"] = bid_ov
                    st.success(f"Locked: Internal Abatement = {sel_abated:,.0f} tCO₂ | Sealed {'Buy' if 'Buy' in auc_side else 'Sell'} = ₹{sealed_px:,.0f}/CCC. Click '🚀 Run Full Model' in the sidebar!")
            with b2:
                if st.button("🧹 Clear Custom MACC & Auction Overrides", use_container_width=True, key=f"clear_auc_adm_{sel_reg}"):
                    st.session_state["macc_abate_overrides"] = {}
                    st.session_state["auction_bid_overrides"] = {}
                    st.info("Cleared custom overrides.")
        else:
            st.info("Select a company and installation to open the MACC Step Curve & Sealed Auction Builder.")

    # -------------------- Tab 5: CBAM Calculator --------------------
    with tab_cbam:
        render_tab_guide(
            "National CBAM Tariff Calculator & Exporter Exposure",
            "Cross-Border Carbon Liability & Article 9 Offsetting Analysis for Indian Exporters",
            """### 🌍 Operational Guide: National CBAM Calculator
**Overview**:
National macroeconomic trade model evaluating the export tariff impact of EU CBAM Regulation (EU) 2023/956 and UK CBAM across Indian industrial exporters.

#### 🚢 Trade Analysis Features:
- **Export Exposure Modeling**: Models gross tariff liability based on product export tonnages and EU ETS allowance prices.
- **Domestic CCTS Shield (Article 9)**: Quantifies total foreign exchange saved by Indian industry by deducting domestic CCC compliance payments from European customs charges."""
        )

        adm_cbam_regime = st.selectbox(
            "Select CBAM Regime",
            ["🇪🇺 EU CBAM (European Union)", "🇬🇧 UK CBAM (United Kingdom)"],
            index=0,
            key="adm_cbam_regime_select",
            help="Select the jurisdiction to apply. Calculations, carbon prices, export allocations, and deductions will apply strictly to the chosen regime."
        )

        adm_is_eu = "EU CBAM" in adm_cbam_regime

        if adm_is_eu:
            st.info("🇪🇺 **EU CBAM (Regulation EU 2023/956)** applies to direct embedded emissions in covered sectors. Under Article 9, explicit carbon prices paid in India (CCTS CCC compliance costs) are deductible against gross EU CBAM surrender certificates.")
            cb_c1, cb_c2, cb_c3 = st.columns(3)
            eu_ets_eur = cb_c1.number_input("EU ETS Price (€/tCO₂)", min_value=10.0, max_value=250.0, value=85.0, step=5.0, key="adm_cbam_eu_ets")
            eur_inr = cb_c2.number_input("EUR / INR Exchange Rate", min_value=50.0, max_value=150.0, value=90.0, step=1.0, key="adm_cbam_eur_inr")
            eu_export_pct = cb_c3.slider("Uniform EU Export Share (%)", min_value=0.0, max_value=100.0, value=0.0, step=1.0, key="adm_cbam_eu_pct")
        else:
            st.info("🇬🇧 **UK CBAM (effective 2027)** applies to direct and specified indirect embedded emissions for imported goods. Carbon price relief is granted for explicit carbon prices paid in the country of origin under the Indian CCTS market.")
            cb_c1, cb_c2, cb_c3 = st.columns(3)
            uk_rate_gbp = cb_c1.number_input("UK CBAM Rate (£/tCO₂)", min_value=10.0, max_value=250.0, value=45.0, step=5.0, key="adm_cbam_uk_rate")
            gbp_inr = cb_c2.number_input("GBP / INR Exchange Rate", min_value=60.0, max_value=180.0, value=106.0, step=1.0, key="adm_cbam_gbp_inr")
            uk_export_pct = cb_c3.slider("Uniform UK Export Share (%)", min_value=0.0, max_value=100.0, value=0.0, step=1.0, key="adm_cbam_uk_pct")

        if sim_df is not None and not sim_df.empty:
            cbam_calc_df = sim_df[["Reg_Number", "Company", "Plant", "Sector", "Actual_Production", "Baseline_GEI", "Target_GEI"]].copy()
            emcp_ref = float(price_summary["expected_mcp"]) if price_summary else 1250.0
            cbam_calc_df["Embedded_Emissions_tCO2"] = cbam_calc_df["Actual_Production"] * cbam_calc_df["Baseline_GEI"]

            if adm_is_eu:
                cbam_calc_df["Export_EU_Pct"] = eu_export_pct
                cbam_calc_df["EU_Export_tCO2"] = cbam_calc_df["Embedded_Emissions_tCO2"] * (eu_export_pct / 100.0)
                cbam_calc_df["Gross_CBAM_EUR"] = cbam_calc_df["EU_Export_tCO2"] * eu_ets_eur
                cbam_calc_df["Gross_CBAM_INR"] = cbam_calc_df["Gross_CBAM_EUR"] * eur_inr
                cbam_calc_df["CCTS_Offset_Shield_INR"] = cbam_calc_df["EU_Export_tCO2"] * emcp_ref
                cbam_calc_df["Net_CBAM_Due_INR"] = (cbam_calc_df["Gross_CBAM_INR"] - cbam_calc_df["CCTS_Offset_Shield_INR"]).clip(lower=0)

                k1, k2, k3 = st.columns(3)
                k1.metric("Gross EU CBAM Liability", f"₹{cbam_calc_df['Gross_CBAM_INR'].sum()/1e7:,.2f} Cr", f"€{cbam_calc_df['Gross_CBAM_EUR'].sum():,.0f}")
                k2.metric("Art. 9 Domestic CCTS Shield", f"₹{cbam_calc_df['CCTS_Offset_Shield_INR'].sum()/1e7:,.2f} Cr")
                k3.metric("Net Unhedged EU CBAM Bill", f"₹{cbam_calc_df['Net_CBAM_Due_INR'].sum()/1e7:,.2f} Cr", delta_color="inverse")

                st.subheader("🇪🇺 Facility-Level EU CBAM Analysis", help="Detailed facility-level breakdown of embedded carbon intensity, gross EU ETS tariff liabilities, and Article 9 domestic CCC offset deductions on exports to the European Union.")
                st.dataframe(
                    cbam_calc_df[[
                        "Reg_Number", "Company", "Plant", "Sector", "Actual_Production",
                        "Embedded_Emissions_tCO2", "EU_Export_tCO2", "Gross_CBAM_EUR", "Gross_CBAM_INR",
                        "CCTS_Offset_Shield_INR", "Net_CBAM_Due_INR"
                    ]].style.format({
                        "Actual_Production": "{:,.0f}",
                        "Embedded_Emissions_tCO2": "{:,.0f}",
                        "EU_Export_tCO2": "{:,.0f}",
                        "Gross_CBAM_EUR": "€{:,.0f}",
                        "Gross_CBAM_INR": "₹{:,.0f}",
                        "CCTS_Offset_Shield_INR": "₹{:,.0f}",
                        "Net_CBAM_Due_INR": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )
            else:
                cbam_calc_df["Export_UK_Pct"] = uk_export_pct
                cbam_calc_df["UK_Export_tCO2"] = cbam_calc_df["Embedded_Emissions_tCO2"] * (uk_export_pct / 100.0)
                cbam_calc_df["Gross_CBAM_GBP"] = cbam_calc_df["UK_Export_tCO2"] * uk_rate_gbp
                cbam_calc_df["Gross_CBAM_INR"] = cbam_calc_df["Gross_CBAM_GBP"] * gbp_inr
                cbam_calc_df["CCTS_Offset_Shield_INR"] = cbam_calc_df["UK_Export_tCO2"] * emcp_ref
                cbam_calc_df["Net_CBAM_Due_INR"] = (cbam_calc_df["Gross_CBAM_INR"] - cbam_calc_df["CCTS_Offset_Shield_INR"]).clip(lower=0)

                k1, k2, k3 = st.columns(3)
                k1.metric("Gross UK CBAM Liability", f"₹{cbam_calc_df['Gross_CBAM_INR'].sum()/1e7:,.2f} Cr", f"£{cbam_calc_df['Gross_CBAM_GBP'].sum():,.0f}")
                k2.metric("Domestic CCTS Relief", f"₹{cbam_calc_df['CCTS_Offset_Shield_INR'].sum()/1e7:,.2f} Cr")
                k3.metric("Net Unhedged UK CBAM Bill", f"₹{cbam_calc_df['Net_CBAM_Due_INR'].sum()/1e7:,.2f} Cr", delta_color="inverse")

                st.subheader("🇬🇧 Facility-Level UK CBAM Analysis", help="Detailed facility-level breakdown of embedded emissions and UK CBAM tariff liabilities on exports to the United Kingdom.")
                st.dataframe(
                    cbam_calc_df[[
                        "Reg_Number", "Company", "Plant", "Sector", "Actual_Production",
                        "Embedded_Emissions_tCO2", "UK_Export_tCO2", "Gross_CBAM_GBP", "Gross_CBAM_INR",
                        "CCTS_Offset_Shield_INR", "Net_CBAM_Due_INR"
                    ]].style.format({
                        "Actual_Production": "{:,.0f}",
                        "Embedded_Emissions_tCO2": "{:,.0f}",
                        "UK_Export_tCO2": "{:,.0f}",
                        "Gross_CBAM_GBP": "£{:,.0f}",
                        "Gross_CBAM_INR": "₹{:,.0f}",
                        "CCTS_Offset_Shield_INR": "₹{:,.0f}",
                        "Net_CBAM_Due_INR": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )
        else:
            st.info("Load facility data to evaluate cross-border CBAM exposure.")

    # -------------------- Tab 6: Multi-Year Prediction & Forecasting (2026–2030) --------------------
    with tab_predict:
        render_tab_guide(
            "Quantitative CCTS Multi-Year Prediction & Forecasting Engine (2026–2030)",
            "Dynamic Macroeconomic Forecasting • Statutory Trajectory & CapEx Adoption Lags",
            """### 🔮 Operational Guide: Multi-Year Prediction Engine
**Overview**:
Dynamic multi-year econometric forecasting engine that extrapolates national CCTS market evolution from 2026 through 2030.

#### 📊 Modeling Drivers:
- **Industrial Production CAGR**: Compound annual growth in physical industrial manufacturing.
- **Annual Target Tightening**: Mandated annual percentage reduction in GHG emission intensity targets.
- **MACC CapEx Adoption Lag**: 18–24 month engineering commissioning lag for major decarbonization projects.
- **Market Equilibrium Evolution**: Forecasts clearing price trajectories, banking reserves, and national compliance expenditure through 2030."""
        )

        p_c1, p_c2, p_c3, p_c4 = st.columns(4)
        cagr_rate = p_c1.slider("Industrial Production CAGR (%)", 1.0, 10.0, 4.5, 0.5, key="my_cagr_rate", help="Projected compound annual growth rate in physical industrial production output (tonnes/year).")
        tightening_rate = p_c2.slider("Annual Target Tightening (%)", 0.5, 5.0, 2.0, 0.25, key="my_tighten_rate", help="Statutory annual percentage reduction in mandated Greenhouse Gas Emissions Intensity (GEI) targets under BEE CCTS guidelines.")
        capex_lag_m = p_c3.selectbox("MACC Capex Commissioning Lag", [12, 18, 24, 30], index=1, key="my_capex_lag", help="Average engineering, procurement, and construction (EPC) commissioning lead time (months) before a capital decarbonization project begins abating CO2.")
        cbam_ets_proj = p_c4.slider("EU ETS Projected (€/tCO₂)", 70.0, 150.0, 95.0, 5.0, key="my_cbam_ets", help="Projected European Union Emissions Trading System (EU ETS) carbon allowance price (€/tCO2), dictating baseline EU CBAM import tariff exposure.")

        years = [2026, 2027, 2028, 2029, 2030]
        base_df_my = sim_df if sim_df is not None and not sim_df.empty else None

        if base_df_my is not None:
            tot_prod_2026 = float(base_df_my["Actual_Production"].sum())
            mean_base_gei = float(base_df_my["Baseline_GEI"].mean())
            mean_tgt_gei = float(base_df_my["Target_GEI"].mean())
            base_emcp = float(price_summary["expected_mcp"]) if price_summary else 1250.0

            rows_forecast = []
            for y in years:
                dt = y - 2026
                y_prod = tot_prod_2026 * ((1.0 + cagr_rate / 100.0) ** dt)
                y_tgt_gei = mean_tgt_gei * ((1.0 - tightening_rate / 100.0) ** dt)
                # Tech abatement ramp: MACC projects become operational after commissioning lag
                abate_ramp = min(1.0, max(0.0, (dt * 12.0 - capex_lag_m) / 24.0)) if dt > 0 else 0.0
                y_achieved_gei = mean_base_gei * (1.0 - (0.012 * dt) - (0.035 * abate_ramp))
                intensity_gap = y_tgt_gei - y_achieved_gei
                net_bal = intensity_gap * y_prod
                dem = abs(min(0.0, net_bal))
                sup = max(0.0, net_bal)
                y_mcp = base_emcp * ((1.0 + (tightening_rate * 0.65) / 100.0) ** dt)
                mkt_val_cr = (dem * y_mcp) / 1e7

                # Dynamic projected CBAM tariff calculation driven by cbam_ets_proj slider
                y_cbam_tariff_eur = max(0.0, float(cbam_ets_proj) - (y_mcp / 92.0))
                y_cbam_exp_cr = ((y_prod * 0.05 * y_achieved_gei) * y_cbam_tariff_eur * 92.0) / 1e7

                rows_forecast.append({
                    "Compliance_Year": y,
                    "Projected_Production_t": y_prod,
                    "Target_GEI": y_tgt_gei,
                    "Achieved_GEI": y_achieved_gei,
                    "Gross_Demand_CCC": dem,
                    "Gross_Supply_CCC": sup,
                    "Net_Market_CCC_Balance": net_bal,
                    "Projected_MCP_INR": y_mcp,
                    "Market_Turnover_Cr": mkt_val_cr,
                    "MACC_Ramp_Pct": abate_ramp * 100.0,
                    "CBAM_Tariff_EUR": y_cbam_tariff_eur,
                    "CBAM_Liability_Cr": y_cbam_exp_cr
                })

            df_fc = pd.DataFrame(rows_forecast)

            st.markdown("### Multi-Year Market Supply, Demand & Price Trajectory")
            f1, f2, f3, f4 = st.columns(4)
            f1.metric("2030 Projected Output", f"{df_fc.iloc[-1]['Projected_Production_t']/1e6:,.1f} Mt", f"+{(cagr_rate*4):.1f}% cumulative")
            f2.metric("2030 Target Tightening", f"{df_fc.iloc[-1]['Target_GEI']:.4f}", f"-{(tightening_rate*4):.1f}% statutory")
            f3.metric("2030 Projected MCP", f"₹{df_fc.iloc[-1]['Projected_MCP_INR']:,.0f}/CCC", f"+{((df_fc.iloc[-1]['Projected_MCP_INR']/base_emcp - 1)*100):.1f}%")
            f4.metric("2030 Projected CBAM Tariff", f"€{df_fc.iloc[-1]['CBAM_Tariff_EUR']:.1f}/tCO₂", f"Net: ₹{df_fc.iloc[-1]['CBAM_Liability_Cr']:,.1f} Cr")

            col_p1, col_p2 = st.columns(2)
            with col_p1:
                fig_traj = go.Figure()
                yr_cats = [str(y) for y in df_fc["Compliance_Year"]]
                fig_traj.add_trace(go.Bar(x=yr_cats, y=df_fc["Gross_Demand_CCC"], name="Gross Demand (CCC)", marker_color="#dc2626"))
                fig_traj.add_trace(go.Bar(x=yr_cats, y=df_fc["Gross_Supply_CCC"], name="Gross Supply (CCC)", marker_color="#059669"))
                fig_traj.update_layout(
                    title="Forecasted Market Demand vs Supply (2026–2030)",
                    barmode="group", xaxis=dict(type="category", title="Compliance Year"), yaxis_title="Volume (CCCs)",
                    template=get_plotly_template(), height=380
                )
                st.plotly_chart(fig_traj, use_container_width=True)

            with col_p2:
                fig_gei = go.Figure()
                fig_gei.add_trace(go.Scatter(x=yr_cats, y=df_fc["Target_GEI"], mode="lines+markers", name="Statutory Target GEI", line=dict(color="#2563eb", width=3, dash="dash")))
                fig_gei.add_trace(go.Scatter(x=yr_cats, y=df_fc["Achieved_GEI"], mode="lines+markers", name="Projected Achieved GEI", line=dict(color="#059669", width=3)))
                fig_gei.update_layout(
                    title="Specific GHG Intensity Trajectory (2026–2030)",
                    xaxis=dict(type="category", title="Compliance Year"), yaxis_title="tCO₂ / ton output",
                    template=get_plotly_template(), height=380
                )
                st.plotly_chart(fig_gei, use_container_width=True)

            st.subheader("Year-by-Year Quantitative Forecast Sheet (2026–2030)", help="Econometric multi-year projection of national production growth, target tightening, equilibrium credit price, market demand, and total compliance expenditure.")
            st.dataframe(
                df_fc.style.format({
                    "Projected_Production_t": "{:,.0f}",
                    "Target_GEI": "{:.4f}",
                    "Achieved_GEI": "{:.4f}",
                    "Gross_Demand_CCC": "{:,.0f}",
                    "Gross_Supply_CCC": "{:,.0f}",
                    "Net_Market_CCC_Balance": "{:+,.0f}",
                    "Projected_MCP_INR": "₹{:,.0f}",
                    "Market_Turnover_Cr": "₹{:,.2f} Cr",
                    "MACC_Ramp_Pct": "{:.1f}%",
                    "CBAM_Tariff_EUR": "€{:.1f}",
                    "CBAM_Liability_Cr": "₹{:,.2f} Cr"
                }),
                use_container_width=True, hide_index=True
            )

            st.markdown("### 🔬 Comprehensive MACC Decarbonization Trajectory by Sector (All Levers)")
            st.caption("Official Bureau of Energy Efficiency / MoEFCC marginal abatement cost curves across India's 4 core regulated sectors. Evaluates capital expenditure, cost per tCO₂, and 2026–2030 technology commissioning trajectories.")

            macc_all_dict = load_macc()
            sector_tabs = ["All Industrial Sectors", "Cement", "Aluminium", "Chlor-Alkali", "Pulp & Paper"]
            sec_col1, sec_col2 = st.columns([1.5, 2.5])
            with sec_col1:
                sel_macc_sec = st.selectbox(
                    "Filter MACC Roadmap by Sector",
                    sector_tabs,
                    key="adm_macc_sec_filter",
                    help="Filter technology decarbonization levers by industrial sector (Cement, Aluminium, Chlor-Alkali, Pulp & Paper, or All Sectors)."
                )

            # Build comprehensive DataFrame of ALL levers from MACC for cline.xlsx
            all_levers_records = []
            for sec_name, df_sec in macc_all_dict.items():
                if df_sec is not None and not df_sec.empty:
                    for _, row_l in df_sec.iterrows():
                        l_name = str(row_l.get("Lever", "")).strip()
                        if not l_name: continue
                        cost_inr = float(row_l.get("Cost_INR_tCO2", 0.0) or 0.0)
                        cost_usd = float(row_l.get("Cost_USD_tCO2", 0.0) or 0.0)
                        ann_cap = float(row_l.get("Annual_Abatement_MtCO2", 0.0) or 0.0)
                        cum_cap = float(row_l.get("Cumulative_MtCO2", 0.0) or 0.0)
                        cat = str(row_l.get("Category", "Energy Efficiency")).strip()

                        # Commissioning lead time & payback dynamics
                        if cost_inr < 0:
                            lead_time = 12
                            payback = f"{max(0.8, round(abs(cost_inr) / 1200.0, 1))} Years"
                        elif cost_inr <= 1500:
                            lead_time = 18
                            payback = f"{round(cost_inr / 450.0 + 1.2, 1)} Years"
                        elif cost_inr <= 5000:
                            lead_time = 24
                            payback = f"{round(cost_inr / 800.0 + 2.0, 1)} Years"
                        else:
                            lead_time = 30
                            payback = "Deep Tech / CCUS (>5 Yrs)"

                        adj_lead = max(6, lead_time + (capex_lag_m - 18))

                        # Trajectory 2026-2030 (MtCO2 active per year)
                        trajs = {}
                        for yr_t in [2026, 2027, 2028, 2029, 2030]:
                            months_elapsed = (yr_t - 2026) * 12
                            if months_elapsed == 0:
                                r_val = 0.12 if cost_inr < 0 else 0.03
                            else:
                                diff_m = months_elapsed - adj_lead
                                if diff_m <= 0:
                                    r_val = 0.12 if cost_inr < 0 else 0.05
                                else:
                                    r_val = min(1.0, 0.12 + 0.88 * (diff_m / max(12.0, (48.0 - adj_lead))))
                            trajs[f"Abatement_{yr_t}_MtCO2"] = round(ann_cap * r_val, 4)

                        all_levers_records.append({
                            "Sector": sec_name,
                            "Lever": l_name,
                            "Category": cat,
                            "Cost_INR_tCO2": cost_inr,
                            "Cost_USD_tCO2": cost_usd,
                            "Annual_Abatement_MtCO2": ann_cap,
                            "Cumulative_MtCO2": cum_cap,
                            "Lead_Time_Months": adj_lead,
                            "Payback_Est": payback,
                            "Abatement_2026_MtCO2": trajs["Abatement_2026_MtCO2"],
                            "Abatement_2027_MtCO2": trajs["Abatement_2027_MtCO2"],
                            "Abatement_2028_MtCO2": trajs["Abatement_2028_MtCO2"],
                            "Abatement_2029_MtCO2": trajs["Abatement_2029_MtCO2"],
                            "Abatement_2030_MtCO2": trajs["Abatement_2030_MtCO2"],
                        })

            df_all_macc = pd.DataFrame(all_levers_records)

            if sel_macc_sec != "All Industrial Sectors":
                df_filtered_macc = df_all_macc[df_all_macc["Sector"] == sel_macc_sec].copy()
            else:
                df_filtered_macc = df_all_macc.copy()

            avail_levers = df_filtered_macc["Lever"].tolist()
            with sec_col2:
                sel_specific_levers = st.multiselect(
                    f"Select Specific Levers to Highlight ({len(avail_levers)} Total in {sel_macc_sec})",
                    avail_levers,
                    default=avail_levers[:min(6, len(avail_levers))],
                    key="adm_sel_specific_levers"
                )

            st.markdown(f"#### 📈 Multi-Year Decarbonization Trajectory Curve (2026–2030) — {sel_macc_sec}")
            fig_macc_traj = go.Figure()
            display_levers_list = sel_specific_levers if sel_specific_levers else avail_levers

            for lev in display_levers_list:
                row_item = df_filtered_macc[df_filtered_macc["Lever"] == lev]
                if row_item.empty: continue
                r_series = row_item.iloc[0]
                y_pts = [
                    r_series["Abatement_2026_MtCO2"],
                    r_series["Abatement_2027_MtCO2"],
                    r_series["Abatement_2028_MtCO2"],
                    r_series["Abatement_2029_MtCO2"],
                    r_series["Abatement_2030_MtCO2"]
                ]
                fig_macc_traj.add_trace(go.Scatter(
                    x=["2026", "2027", "2028", "2029", "2030"],
                    y=y_pts,
                    mode="lines+markers",
                    name=lev[:30] + ("…" if len(lev) > 30 else ""),
                    hovertemplate=f"<b>{lev}</b><br>Sector: {r_series['Sector']}<br>Year: %{{x}}<br>Abatement: %{{y:.3f}} MtCO₂<br>Cost: ₹{r_series['Cost_INR_tCO2']:,.0f}/tCO₂<extra></extra>"
                ))

            fig_macc_traj.update_layout(
                title=f"Multi-Year Technology Abatement Trajectory (MtCO₂/year) — {len(display_levers_list)} Levers Plotted",
                xaxis=dict(type="category", title="Compliance Year"),
                yaxis_title="Annual GHG Abatement (MtCO₂)",
                template=get_plotly_template(),
                height=420,
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                margin=dict(l=10, r=10, t=40, b=10)
            )
            st.plotly_chart(fig_macc_traj, use_container_width=True)

            # Step Curve for MACC
            st.markdown(f"#### 📊 Official Marginal Abatement Cost Curve (MACC Step-Curve) — {sel_macc_sec}")
            df_sorted_macc = df_filtered_macc.sort_values("Cost_INR_tCO2").reset_index(drop=True)

            fig_macc_step = go.Figure()
            colors_macc = ["#059669" if c < 0 else ("#0284c7" if c <= 2000 else "#dc2626") for c in df_sorted_macc["Cost_INR_tCO2"]]
            fig_macc_step.add_trace(go.Bar(
                x=df_sorted_macc["Lever"],
                y=df_sorted_macc["Cost_INR_tCO2"],
                marker_color=colors_macc,
                text=df_sorted_macc["Annual_Abatement_MtCO2"].apply(lambda v: f"{v:.2f} Mt"),
                textposition="auto",
                hovertemplate="<b>%{x}</b><br>Cost: ₹%{y:,.0f} / tCO₂<extra></extra>"
            ))
            fig_macc_step.add_hline(y=base_emcp, line=dict(color="#f59e0b", width=2, dash="dash"), annotation_text=f"Market MCP ₹{base_emcp:.0f}")
            fig_macc_step.update_layout(
                title=f"Marginal Abatement Cost Step Curve — {len(df_sorted_macc)} Levers (Green: Profitable < ₹0, Blue: Moderate, Red: Deep Tech)",
                xaxis_title="Decarbonization Interventions",
                yaxis_title="Abatement Cost (₹/tCO₂)",
                template=get_plotly_template(),
                height=420,
                margin=dict(l=10, r=10, t=40, b=90)
            )
            fig_macc_step.update_xaxes(tickangle=45)
            st.plotly_chart(fig_macc_step, use_container_width=True)

            # Complete Levers Table
            st.markdown(f"#### 📋 Statutory MACC Technology Registry Table ({len(df_filtered_macc)} Levers Registered)")
            st.dataframe(
                df_filtered_macc[[
                    "Sector", "Lever", "Category", "Cost_INR_tCO2", "Cost_USD_tCO2",
                    "Annual_Abatement_MtCO2", "Abatement_2026_MtCO2", "Abatement_2027_MtCO2",
                    "Abatement_2028_MtCO2", "Abatement_2029_MtCO2", "Abatement_2030_MtCO2",
                    "Lead_Time_Months", "Payback_Est"
                ]].style.format({
                    "Cost_INR_tCO2": "₹{:,.0f}",
                    "Cost_USD_tCO2": "${:,.1f}",
                    "Annual_Abatement_MtCO2": "{:.3f} Mt",
                    "Abatement_2026_MtCO2": "{:.3f} Mt",
                    "Abatement_2027_MtCO2": "{:.3f} Mt",
                    "Abatement_2028_MtCO2": "{:.3f} Mt",
                    "Abatement_2029_MtCO2": "{:.3f} Mt",
                    "Abatement_2030_MtCO2": "{:.3f} Mt",
                    "Lead_Time_Months": "{:,.0f} Mos",
                }),
                use_container_width=True, hide_index=True
            )
            csv_macc_bytes = df_filtered_macc.to_csv(index=False).encode("utf-8")
            st.download_button(
                f"⬇️ Export {sel_macc_sec} Multi-Year MACC Trajectory (CSV)",
                csv_macc_bytes,
                f"MACC_multi_year_trajectory_{sel_macc_sec.replace(' ', '_')}.csv",
                "text/csv",
                key="adm_dl_macc_csv"
            )
        else:
            st.info("Load facility data to generate 2026–2030 multi-year market projections.")

    # -------------------- Tab 7: Regulatory News & Market Updates Manager --------------------
    with tab_news:
        render_tab_guide(
            "Regulatory News & Market Updates Manager",
            "Compliance Notification Dispatcher • Live Announcements Across Client Portals",
            """### 📢 Operational Guide: Regulatory News Manager
**Overview**:
Enables administrators to broadcast official regulatory circulars, BEE notifications, trading calendar amendments, and compliance deadlines to all 248 regulated entities.

#### 📌 Features:
- **Instant Broadcast**: Published notices instantly appear as a top banner on all corporate dashboards.
- **Priority Tagging**: Mark notifications as High Priority, General, or Regulatory Warning.
- **Archive Management**: View, edit, or remove past announcements."""
        )

        st.markdown("#### Post New Regulatory Notification")
        with st.form("form_post_news"):
            nc1, nc2 = st.columns(2)
            n_title = nc1.text_input("Notification Headline / Title", placeholder="e.g. BEE Gazettes 2027 Sectoral Specific Energy Consumption Targets")
            n_cat = nc2.selectbox("Regulatory Category", ["BEE Notification", "CCTS Trading Rules", "Compliance Deadline", "Market Alert", "Statutory Gazetting"])

            n_summary = st.text_area("Detailed Announcement Summary", placeholder="Enter key regulatory highlights, compliance obligations, or trading timeline changes...")

            nc3, nc4 = st.columns(2)
            n_date = nc3.text_input("Publication Date", value=datetime.date.today().strftime("%Y-%m-%d"))
            n_active = nc4.checkbox("Mark as Active Alert (Shows on Top Banner)", value=True)

            btn_pub_news = st.form_submit_button("🚀 Publish Regulatory Announcement", type="primary", use_container_width=True)
            if btn_pub_news:
                if not n_title or not n_summary:
                    st.error("Please enter both headline and summary.")
                else:
                    curr_news = load_market_news()
                    new_item = {
                        "id": f"news_{int(datetime.datetime.now().timestamp())}",
                        "title": n_title,
                        "category": n_cat,
                        "summary": n_summary,
                        "date": n_date,
                        "active": n_active
                    }
                    curr_news.insert(0, new_item)
                    save_market_news(curr_news)
                    st.success("✅ Announcement published successfully! Top banner updated across all portals.")
                    st.rerun()

        st.divider()
        st.markdown("#### 📈 Monthly Post-Trade Exchange Ticker Uploader (PAT-Modeled Exchange Space)")
        st.caption("Log aggregate monthly CCTS auction disclosures (6 public metrics) to update all client dashboards and tranche signals.")
        with st.form("form_admin_monthly_ticker"):
            mc1, mc2, mc3 = st.columns(3)
            _m_sid = mc1.text_input("Session ID", value=f"CCTS-2027-M{len(load_monthly_auctions())+1:02d}")
            _m_dt = mc2.text_input("Auction Date", value=datetime.date.today().strftime("%Y-%m-%d"))
            _m_mcp = mc3.number_input("MCP (₹/CCC)", min_value=100.0, max_value=5000.0, value=1100.0, step=25.0)
            mc4, mc5, mc6, mc7 = st.columns(4)
            _m_sell = mc4.number_input("Sell Bid Qty", min_value=0.0, value=4000000.0, step=100000.0)
            _m_buy = mc5.number_input("Purchase Bid Qty", min_value=0.0, value=3800000.0, step=100000.0)
            _m_mcv = mc6.number_input("MCV Cleared", min_value=0.0, value=3500000.0, step=100000.0)
            _m_part = mc7.number_input("Participants", min_value=1, value=150, step=5)
            if st.form_submit_button("💾 Append Monthly Exchange Session", type="primary"):
                save_monthly_auction_session({
                    "session_id": _m_sid, "date": _m_dt, "mcp_inr": float(_m_mcp),
                    "sell_bid_qty": float(_m_sell), "purchase_bid_qty": float(_m_buy),
                    "mcv_cleared": float(_m_mcv), "participants": int(_m_part),
                    "status": "Admin Logged",
                })
                st.success(f"✅ Appended {_m_sid} to Monthly Exchange Ticker!")
                st.rerun()

        st.info("🔌 **Phase-2 Data Space (BRSR XBRL & Exchange API):** `scripts/brsr_xbrl_ingest_stub.py` and `config/monthly_auctions.json` are ready for automated NSE/BSE XBRL and exchange feed linking.")
        st.divider()
        st.markdown("#### Published Regulatory Announcements Registry & Management")
        curr_news_items = load_market_news()
        if curr_news_items:
            st.info("💡 **Interactive Checkbox Control:** Tick or untick the **Active Alert (Show in Banner)** checkbox in the table below. Ticking immediately shows that announcement in the top banner across all portals; unticking immediately hides it.")

            df_news = pd.DataFrame(curr_news_items)
            for c in ["id", "active", "date", "category", "title", "summary"]:
                if c not in df_news.columns:
                    df_news[c] = ""
            df_news["active"] = df_news["active"].fillna(True).astype(bool)

            edited_df = st.data_editor(
                df_news[["id", "active", "date", "category", "title", "summary"]],
                column_config={
                    "id": None,  # Hide internal ID
                    "active": st.column_config.CheckboxColumn(
                        "Active Alert (Show in Banner)",
                        help="Tick to display this announcement in the top regulatory notification banner. Untick to hide.",
                        default=True
                    ),
                    "date": st.column_config.TextColumn("Date", disabled=True),
                    "category": st.column_config.TextColumn("Category", disabled=True),
                    "title": st.column_config.TextColumn("Headline", disabled=True),
                    "summary": st.column_config.TextColumn("Summary", disabled=True),
                },
                disabled=["id", "date", "category", "title", "summary"],
                use_container_width=True,
                hide_index=True,
                key="admin_news_editor"
            )

            # Detect changes made by ticking or unticking the checkbox
            has_changes = False
            for _, row in edited_df.iterrows():
                r_id = str(row["id"])
                new_state = bool(row["active"])
                for item in curr_news_items:
                    if str(item.get("id")) == r_id and bool(item.get("active", True)) != new_state:
                        item["active"] = new_state
                        has_changes = True

            if has_changes:
                save_market_news(curr_news_items)
                st.success("✅ Announcement visibility updated successfully! Top banner updated immediately.")
                st.rerun()

            st.markdown("##### 🗑️ Remove Announcement")
            del_options = [f"[{n.get('date', '')}] {n.get('title', '')} (ID: {n.get('id', '')})" for n in curr_news_items]
            selected_del = st.selectbox("Select Announcement to Delete", del_options, key="select_del_news_adm")
            idx_to_del = del_options.index(selected_del)

            col_d1, col_d2 = st.columns([2, 2])
            with col_d1:
                if st.button("🗑️ Delete Selected Announcement", type="primary", use_container_width=True, key="btn_del_single_news"):
                    deleted_item = curr_news_items.pop(idx_to_del)
                    save_market_news(curr_news_items)
                    st.success(f"✅ Deleted: '{deleted_item.get('title')}'")
                    st.rerun()
            with col_d2:
                if st.button("🧹 Clear All Announcements", type="secondary", use_container_width=True, key="btn_clear_all_news_adm"):
                    save_market_news([])
                    st.success("Cleared all regulatory announcements.")
                    st.rerun()

            st.divider()
            if st.button("🔄 Reset to Default Regulatory Notifications", type="secondary", key="btn_reset_def_news_adm"):
                default_news = [
                    {
                        "id": "news_1",
                        "title": "BEE Finalizes 2026-27 CCTS Compliance Rules & Penalty Multiplier",
                        "category": "BEE Notification",
                        "summary": "Bureau of Energy Efficiency confirms statutory environmental compensation penalty set at 2.0x average traded market clearing price for shortfall CCCs.",
                        "date": "2026-11-15",
                        "active": True
                    },
                    {
                        "id": "news_2",
                        "title": "CCTS Exchange Trading Calendar & Double-Auction Timings Released",
                        "category": "CCTS Trading Rules",
                        "summary": "Weekly closed-order double auction clearing sessions will execute Tuesdays between 10:00 AM and 1:00 PM IST on licensed power exchanges.",
                        "date": "2026-11-10",
                        "active": True
                    }
                ]
                save_market_news(default_news)
                st.success("Reset to default regulatory announcements.")
                st.rerun()
        else:
            st.info("No regulatory news items published yet.")
            if st.button("🔄 Load Default Regulatory Notifications", type="secondary", key="btn_load_def_news_empty"):
                default_news = [
                    {
                        "id": "news_1",
                        "title": "BEE Finalizes 2026-27 CCTS Compliance Rules & Penalty Multiplier",
                        "category": "BEE Notification",
                        "summary": "Bureau of Energy Efficiency confirms statutory environmental compensation penalty set at 2.0x average traded market clearing price for shortfall CCCs.",
                        "date": "2026-11-15",
                        "active": True
                    },
                    {
                        "id": "news_2",
                        "title": "CCTS Exchange Trading Calendar & Double-Auction Timings Released",
                        "category": "CCTS Trading Rules",
                        "summary": "Weekly closed-order double auction clearing sessions will execute Tuesdays between 10:00 AM and 1:00 PM IST on licensed power exchanges.",
                        "date": "2026-11-10",
                        "active": True
                    }
                ]
                save_market_news(default_news)
                st.rerun()

    # -------------------- Tab 8: Historical & CapEx Intake Submissions Hub --------------------
    with tab_intake:
        render_tab_guide(
            "Obligated Entity Data Intake Submissions Hub",
            "Climactio Administrative Intake & Verification Hub",
            """### 📋 Operational Guide: Data Intake Submissions Hub
**Concept & Purpose**:
Central administrative repository for reviewing audited FY23–FY25 plant history, sanctioned decarbonization CapEx investments, and legacy multi-year compliance filings submitted by designated consumer entities.

#### 🔍 Step-by-Step Audit Workflow:
1. **Filing Review**: Inspect historical GEI trajectories (`tCO₂/t`), committed CapEx budgets (`₹ Cr`), expected abatement (`tCO₂`), and treasury hedging stances.
2. **Submission Inspection**: Select any entity submission below to view its raw JSON payload or manage archived records."""
        )

        intake_dir = os.path.join(CONFIG_DIR, "intake_submissions")
        sub_files = glob.glob(os.path.join(intake_dir, "*.json"))

        if sub_files:
            sub_records = []
            for sf in sub_files:
                try:
                    with open(sf, "r", encoding="utf-8") as f_sub:
                        sub_records.append(json.load(f_sub))
                except Exception:
                    pass

            if sub_records:
                st.markdown(f"**Total Received Corporate Submissions:** {len(sub_records)}")
                rows_summary = []
                for s in sub_records:
                    sec_name = s.get("sector", "Cement")
                    if s.get("schema_version") == "v2_historical_capex":
                        hist = s.get("historical_audited", {})
                        fy25 = hist.get("FY25", {}) if isinstance(hist.get("FY25"), dict) else {}
                        fy25_gei = fy25.get("gei", hist.get("FY25_GEI", "N/A"))
                        fy25_prod = fy25.get("output_t", hist.get("FY25_Prod", "N/A"))
                        inv_raw = s.get("committed_investments", [])
                        inv_list = inv_raw if isinstance(inv_raw, list) else ([inv_raw] if isinstance(inv_raw, dict) else [])
                        capex_cr = float(s.get("capex_inr_cr", sum(float(item.get("capex_inr_cr", 0.0) or 0.0) for item in inv_list)))
                        abate_t = sum(float(item.get("expected_abatement_tco2_yr", item.get("expected_abatement_tco2", 0.0)) or 0.0) for item in inv_list)
                        top_init = inv_list[0].get("initiative", "CapEx Plan") if inv_list else "Committed Plan"
                        top_stat = inv_list[0].get("status", "Logged") if inv_list else "Logged"
                        prod_str = f"{float(fy25_prod)/1e6:,.2f} Mt" if isinstance(fy25_prod, (int, float)) else str(fy25_prod)
                        sec_key_metric = f"FY25 GEI: {fy25_gei} | Prod: {prod_str}"
                        re_summary = f"{len(inv_list)} Initiative(s) ({abate_t:,.0f} tCO₂/yr)"
                        cagr_or_gei = f"{float(s.get('production_cagr', 0.0)):.1f}% Hist CAGR"
                        lag_str = f"{top_init[:24]} ({top_stat})"
                    else:
                        sec_metrics = s.get("sector_metrics", {})

                        if sec_name == "Cement":
                            tsr_v = s.get("tsr_pct", {}).get("2029", "N/A") if isinstance(s.get("tsr_pct"), dict) else "N/A"
                            cf_v = sec_metrics.get("clinker_factor_pct", {}).get("2029", "N/A") if isinstance(sec_metrics.get("clinker_factor_pct"), dict) else "N/A"
                            sec_key_metric = f"TSR: {tsr_v}% | Clinker: {cf_v}%"
                        elif sec_name == "Pulp & Paper":
                            bm_v = sec_metrics.get("biomass_sub_pct", {}).get("2029", "N/A") if isinstance(sec_metrics.get("biomass_sub_pct"), dict) else "N/A"
                            st_v = sec_metrics.get("specific_steam_t_t", {}).get("2029", "N/A") if isinstance(sec_metrics.get("specific_steam_t_t"), dict) else "N/A"
                            sec_key_metric = f"Biomass: {bm_v}% | Steam: {st_v} t/t"
                        elif sec_name == "Chlor-Alkali":
                            mc_v = sec_metrics.get("membrane_kwh_t_naoh", {}).get("2029", "N/A") if isinstance(sec_metrics.get("membrane_kwh_t_naoh"), dict) else "N/A"
                            h2_v = sec_metrics.get("hydrogen_utilization_pct", {}).get("2029", "N/A") if isinstance(sec_metrics.get("hydrogen_utilization_pct"), dict) else "N/A"
                            sec_key_metric = f"Cell SEC: {mc_v} kWh/t | H₂: {h2_v}%"
                        elif sec_name == "Aluminium":
                            al_v = sec_metrics.get("potline_sec_kwh_t_al", {}).get("2029", "N/A") if isinstance(sec_metrics.get("potline_sec_kwh_t_al"), dict) else "N/A"
                            an_v = sec_metrics.get("anode_carbon_kg_t_al", {}).get("2029", "N/A") if isinstance(sec_metrics.get("anode_carbon_kg_t_al"), dict) else "N/A"
                            sec_key_metric = f"Pot SEC: {al_v} kWh/t | Anode: {an_v} kg/t"
                        else:
                            tsr_v = s.get("tsr_pct", {}).get("2029", "N/A") if isinstance(s.get("tsr_pct"), dict) else "N/A"
                            sec_key_metric = f"Decarb Mix: {tsr_v}%"

                        re_29_val = s.get("power_green_pct", {}).get("2029", "N/A") if isinstance(s.get("power_green_pct"), dict) else "N/A"
                        re_summary = f"{re_29_val}%" if re_29_val != "N/A" else "N/A"
                        capex_cr = float(s.get("capex_inr_cr", 0) or 0)
                        cagr_or_gei = f"{s.get('production_cagr', 0):.1f}% CAGR"
                        lag_str = f"{s.get('commissioning_lag_months', 18)} Mos"

                    rows_summary.append({
                        "Company": s.get("company", ""),
                        "Sector": sec_name,
                        "Filing Date": s.get("date", ""),
                        "Respondent": s.get("respondent", ""),
                        "Schema / Growth": cagr_or_gei,
                        "Key Operational Metric": sec_key_metric,
                        "Committed Abatement / RE": re_summary,
                        "Committed Capex (₹ Cr)": f"₹{capex_cr:,.1f} Cr",
                        "Commissioning Window": lag_str,
                        "Treasury Stance": (s.get("treasury_stance", "") or "")[:32] + "…"
                    })
                st.dataframe(pd.DataFrame(rows_summary), use_container_width=True, hide_index=True)

                st.markdown("#### Submission Detailed Inspector & Filing Manager")
                sel_labels = [f"{s.get('company')} — {s.get('respondent')} ({s.get('date')})" for s in sub_records]
                sel_sub_comp = st.selectbox("Select Submission to Inspect", sel_labels, key="sel_sub_admin_hub")
                idx_sel = sel_labels.index(sel_sub_comp)
                chosen_sub = sub_records[idx_sel]

                insp_c1, insp_c2 = st.columns([3, 1])
                with insp_c1:
                    st.json(chosen_sub)
                with insp_c2:
                    sub_file_path = os.path.join(intake_dir, f"{chosen_sub.get('id')}.json")
                    if st.button("🗑️ Delete This Filing", type="secondary", use_container_width=True, key="del_sub_btn"):
                        if os.path.exists(sub_file_path):
                            os.remove(sub_file_path)
                            st.success(f"Deleted filing {chosen_sub.get('id')}")
                            st.rerun()
        else:
            st.info("No corporate intake submissions received yet. Companies can submit via their Company Portal Multi-Year Data Intake Form (Tab 9).")

    # -------------------- Tab 9: Market & Sector Analysis (Positioned Before Auto-Update) --------------------
    with tab_market:
        render_tab_guide(
            "National Market & Sector Analysis",
            "Macroeconomic Performance Indicators & Sectoral Balance Sheets",
            """### 📈 Operational Guide: Market & Sector Analysis
**Concept & Purpose**:
Aggregates India's national industrial output, greenhouse gas emissions, and market-wide CCC demand vs surplus supply across regulated CCTS sectors.

#### 📊 Step-by-Step Analysis:
1. Run the national simulation to populate macro demand/supply KPIs and liquidity coverage ratios (`Supply / Demand %`).
2. Compare 2024 vs 2026 production and emissions growth sector by sector (`Cement`, `Aluminium`, `Chlor-Alkali`, `Pulp & Paper`)."""
        )
        if sim_df is not None and res_df is not None and summary is not None:
            market_df = build_market_analysis_sheet(sim_df, res_df, summary)
            sec_table = build_sector_summary_table(sim_df, res_df)

            st.markdown("### Macro Market KPIs")
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Demand (CCC)", f"{market_df.iloc[0]['Value']:,.0f}")
            k2.metric("Total Supply (CCC)", f"{market_df.iloc[1]['Value']:,.0f}")
            k3.metric("Net Supply/Demand (CCC)", f"{market_df.iloc[2]['Value']:,.0f}")
            k4.metric("Liquidity Coverage Ratio", f"{market_df.iloc[4]['Value']:.1f}%")

            k5, k6, k7, k8 = st.columns(4)
            k5.metric("2024 → 2026 Production Change", f"{market_df.iloc[5]['Value']:+.2f}%")
            k6.metric("2024 → 2026 Emissions Change", f"{market_df.iloc[6]['Value']:+.2f}%")
            k7.metric("No Intensity Improvement (CCC)", f"{market_df.iloc[7]['Value']:,.0f}")
            k8.metric("No Intensity/Prod Improvement", f"{market_df.iloc[8]['Value']:,.0f}")

            st.subheader("Sector-Wise Production, Emissions & Credit Balance (All 4 CCTS Sectors)", help="Macro breakdown of national industrial production, total CO2 emissions, and net CCC balances across Cement, Aluminium, Chlor-Alkali, and Pulp & Paper.")
            st.dataframe(
                sec_table.style.format({
                    "Production_2024": "{:,.0f}", "Production_2026": "{:,.0f}", "Prod_Change_Pct": "{:+.2f}%",
                    "Emissions_2024_tCO2": "{:,.0f}", "Emissions_2026_tCO2": "{:,.0f}", "Emissions_Change_Pct": "{:+.2f}%",
                    "Expected_Purchases_CCC": "{:,.0f}", "Expected_Credits_CCC": "{:,.0f}", "Net_CCC_Balance": "{:+,.0f}",
                }),
                use_container_width=True, hide_index=True,
            )
        else:
            st.info("Run the model first to display Market & Sector Analysis.")

    # -------------------- Tab 10: Company-Wise & Top 5 Rankings (Positioned Before Auto-Update) --------------------
    with tab_company:
        render_tab_guide(
            "Company-Wise & Top 5 National Rankings",
            "National Compliance Leaderboard & Corporate Net Credit Positions",
            """### 📊 Operational Guide: Company Rankings & Leaderboard
**Concept & Purpose**:
Ranks all corporate groups under BEE CCTS by net CCC balance (`Credits Surplus − Purchases Demand`), separating structural buyers from surplus sellers.

#### 🧭 Step-by-Step Usage:
1. Filter by sector (`All` or specific sector) to isolate peer groups.
2. Inspect **Top 5 Buyers** and **Top 5 Sellers** alongside the full company directory."""
        )
        if sim_df is not None and res_df is not None:
            m_comp = res_df.copy()
            for col in ["Company", "Sector", "Plant"]:
                if col not in m_comp.columns and col in sim_df.columns:
                    m_comp = m_comp.merge(sim_df[["Reg_Number", col]].drop_duplicates("Reg_Number"), on="Reg_Number", how="left")

            available_sectors = sorted(m_comp["Sector"].dropna().unique())
            selected_sector = st.selectbox("Filter by sector", ["All"] + available_sectors, key="sec_filter_company_admin")
            m_filtered = m_comp[m_comp["Sector"] == selected_sector].copy() if selected_sector != "All" else m_comp.copy()

            c1, c2, c3 = st.columns(3)
            c1.metric("Companies Shown", f"{m_filtered['Company'].nunique():,}")
            c2.metric("Total Purchases / Demand", f"{m_filtered['Expected_Purchases_Demand'].sum():,.0f} CCC")
            c3.metric("Total Credits / Surplus", f"{m_filtered['Expected_Credits_Surplus'].sum():,.0f} CCC")

            agg_comp = m_filtered.groupby(["Company", "Sector"], as_index=False).agg(
                Facilities=("Reg_Number", "count"),
                Purchases_Demand=("Expected_Purchases_Demand", "sum"),
                Credits_Surplus=("Expected_Credits_Surplus", "sum"),
            )
            agg_comp["Net_CCC_Balance"] = agg_comp["Credits_Surplus"] - agg_comp["Purchases_Demand"]

            cb, cs = st.columns(2)
            with cb:
                st.subheader("Top 5 Buyers (Expected Purchases)", help="Top 5 industrial entities with the largest compliance credit deficits requiring open-market CCC procurement.")
                st.dataframe(agg_comp.sort_values("Purchases_Demand", ascending=False).head(5)[["Company", "Sector", "Facilities", "Purchases_Demand"]].style.format({"Purchases_Demand": "{:,.0f}"}), use_container_width=True, hide_index=True)
            with cs:
                st.subheader("Top 5 Sellers (Expected Credits / Surplus)", help="Top 5 energy-efficient entities with the largest credit surpluses eligible to monetize certificates on power exchanges.")
                st.dataframe(agg_comp.sort_values("Credits_Surplus", ascending=False).head(5)[["Company", "Sector", "Facilities", "Credits_Surplus"]].style.format({"Credits_Surplus": "{:,.0f}"}), use_container_width=True, hide_index=True)

            st.subheader("Full Company-Wise Breakdown", help="Complete national directory of all obligated corporate groups and their aggregate credit positions across all registered plants.")
            st.dataframe(agg_comp.sort_values("Purchases_Demand", ascending=False).style.format({"Purchases_Demand": "{:,.0f}", "Credits_Surplus": "{:,.0f}", "Net_CCC_Balance": "{:+,.0f}"}), use_container_width=True, hide_index=True)
        else:
            st.info("Run the model first to display Company-Wise rankings.")

    # -------------------- Tab 11: Auto-Update (2027–2029) --------------------
    with tab_autoupdate:
        render_tab_guide(
            "Pipeline Auto-Update & Automated Regulatory Ingestion (2027–2029)",
            "Automated PDF Ingestion & Model Pipeline Recalibration",
            """### 🤖 Operational Guide: Pipeline Auto-Update
**Concept & Purpose**:
Document ingestion utility that extracts structured facility production and GEI targets from official BEE gazettes or BRSR PDF filings into the simulation dataset.

#### 🧭 Step-by-Step Usage:
1. Provide a valid `GEMINI_API_KEY` and upload a target BEE/BRSR PDF document.
2. Click **Parse PDF & Append to Model** to append extracted plant baselines and re-run the simulation."""
        )

        if not HAS_GENAI:
            st.warning("google-genai is not installed. Add `google-genai` to requirements.txt and restart.")
        api_key = st.text_input("GEMINI_API_KEY", type="password",
                                value=os.getenv("GEMINI_API_KEY", ""),
                                help="Set the GEMINI_API_KEY environment variable or paste it here.")
        up_pdf = st.file_uploader("Upload BEE / BRSR PDF", type=["pdf"])
        if st.button("🔍 Parse PDF & Append to Model", use_container_width=True):
            if not api_key:
                st.error("Please provide a GEMINI_API_KEY.")
            elif up_pdf is None:
                st.error("Please upload a PDF.")
            else:
                try:
                    new_records = gemini_parse_pdf(up_pdf, api_key)
                    if not new_records:
                        st.warning("No complete plant records were extracted from the PDF.")
                    else:
                        new_df = pd.DataFrame(new_records, columns=MAIN_SHEET_COLS)
                        new_df = apply_sidebar_adjustments(new_df, compliance_year, banking_pct, cuf_shock)
                        combined = pd.concat([sim_df, new_df], ignore_index=True) if sim_df is not None else new_df
                        st.session_state["df_plants"] = combined
                        st.success(f"Appended {len(new_df)} new plant(s). Total: {len(combined)}. Click 'Run Full Model' to re-run.")
                        st.dataframe(new_df, use_container_width=True, hide_index=True)
                except Exception as e:
                    st.error(f"Auto-update failed: {e}")

    # -------------------- Tab 12: Downloads --------------------
    with tab_downloads:
        render_tab_guide(
            "1-Click Compliance Excel Downloads & Analytics Data Room",
            "Comprehensive Multi-Sheet Master Model Export & National Audit Workbooks",
            """### 💾 Operational Guide: Downloads & Regulatory Data Room
**Concept & Purpose**:
Exports full national Monte Carlo results, 5,000-session auction clearing tables, demand/supply curves, and company rankings into institutional Excel workbooks.

#### 🧭 Step-by-Step Usage:
1. Execute the full simulation so results are populated in session state.
2. Download **Facility Results (CCC) Excel** or **Market Clearing Report Excel**."""
        )
        if res_df is not None and price_summary is not None:
            sum_rows = {k: v for k, v in summary.items()
                        if not isinstance(v, np.ndarray) and not k.endswith("_series")}
            fac_bytes = df_to_excel_bytes({
                "Facility_Results": res_df,
                "Portfolio_Summary": pd.DataFrame([sum_rows]),
            })

            market_df = build_market_analysis_sheet(sim_df, res_df, summary) if sim_df is not None and res_df is not None and summary is not None else pd.DataFrame()
            company_df = build_company_wise_sheet(res_df, sim_df, None) if sim_df is not None and res_df is not None else pd.DataFrame()

            mkt_bytes = df_to_excel_bytes({
                "Dashboard_Summary": pd.DataFrame([price_summary]),
                "Price_Tick_Distribution": price_tick_df,
                "All_Sessions_Raw_Data": (session_df if session_df is not None else pd.DataFrame()),
                "Avg_Demand_Supply_Curves": (curves_df if curves_df is not None else pd.DataFrame()),
                "Market & Sector Analysis": market_df,
                "Company-Wise & Top 5 Rankings": company_df,
            })
            dl1, dl2 = st.columns(2)
            dl1.download_button(
                "⬇️ Facility Results (CCC) Excel", fac_bytes,
                "CCTS_Facility_CCC_Results.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            dl2.download_button(
                "⬇️ Market Clearing Report Excel", mkt_bytes,
                "CCTS_Market_Clearing_Report.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.info("Run the model first to enable Excel downloads.")

    st.divider()
    st.caption("Built for the CCTS Carbon Compliance Credit Monte Carlo & Price Discovery workflow. Random seed locked (42) for reproducible results.")

if __name__ == "__main__":
    pass


    with tab_faq:
        render_knowledge_base_faq(portal_type="admin")

    render_climactio_footer()
