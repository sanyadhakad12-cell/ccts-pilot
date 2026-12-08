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
    return st.session_state.get("theme_mode", "☀️ Nordic Clean Eco (Palette 2)")

def is_dark_theme():
    return "Dark" in get_current_theme()

def get_plotly_template():
    return "plotly_dark" if is_dark_theme() else "plotly_white"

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
            font-size: 26px !important;
            letter-spacing: -0.5px !important;
        }
        [data-testid="stMetricLabel"], [data-testid="stMetricLabel"] p {
            color: #334155 !important;
            font-weight: 700 !important;
            font-size: 12.5px !important;
            text-transform: uppercase !important;
            letter-spacing: 0.5px !important;
        }
        [data-testid="stMetricDelta"], [data-testid="stMetricDelta"] div, [data-testid="stMetricDelta"] svg {
            font-weight: 700 !important;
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
        div[role="radiogroup"][aria-label="Workspace Navigation"] {
            display: flex !important;
            flex-wrap: wrap !important;
            gap: 6px !important;
            background: #f0fdf4 !important;
            border: 1.5px solid #d1fae5 !important;
            padding: 8px 10px !important;
            border-radius: 12px !important;
            margin-bottom: 14px !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label {
            background: #ffffff !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 8px !important;
            padding: 6px 12px !important;
            margin: 0 !important;
            cursor: pointer !important;
            transition: all 0.15s ease !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label:has(input:checked) {
            background: #047857 !important;
            border-color: #064e3b !important;
            box-shadow: 0 2px 6px rgba(4, 120, 87, 0.22) !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label:has(input:checked) * {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        div[role="radiogroup"][aria-label="Workspace Navigation"] label > div:first-child {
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
    return f"""<span title="{clean_text}" style="cursor:help; display:inline-flex; align-items:center; justify-content:center; width:16px; height:16px; border-radius:50%; background:#94a3b8; color:#ffffff; font-size:11px; font-weight:700; margin-left:6px; vertical-align:middle; user-select:none;">?</span>"""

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
# Comprehensive Institutional Knowledge Base & FAQs Component
# ---------------------------------------------------------------------------
def render_knowledge_base_faq(portal_type: str = "corporate"):
    st.markdown("""
    ### ❓ CLIC Knowledge Base & Comprehensive FAQs
    **Climactio Intelligence for CCTS (CLIC)** • Operational, Economic, and Statutory Guidance.
    """)
    st.info("💡 **Interactive Search**: Use the search bar below or browse categorized sections to explore the mathematical models, policy levers, bidding engines, and statutory CCTS rules.")
    
    search_q = st.text_input("🔍 Search Knowledge Base / Enter keyword (e.g. 'intensity', 'cap and trade', 'inter-netting', 'shock', 'banking', 'MACC', 'CBAM', 'Monte Carlo', 'penalty'):", key=f"faq_search_{portal_type}").strip().lower()

    faqs = [
        # Category 1: Statutory Regime & Architecture
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "What is CLIC and what is its role in CCTS?",
            "a": """**CLIC** stands for **Climactio Intelligence for CCTS**, developed and operated by **Climactio Services Private Limited**.
            It is Climactio's proprietary enterprise simulation, pricing, and compliance risk analytics platform designed specifically for the Indian Carbon Credit Trading Scheme (CCTS). It enables corporate treasuries, sustainability directors, plant heads, and compliance officers to model 10,000-draw Monte Carlo compliance risks, execute merit-order double-auction price discovery, evaluate MACC decarbonization levers, and assess EU CBAM Article 9 export deductions."""
        },
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "What is the Carbon Credit Trading Scheme (CCTS) and how does it differ fundamentally from Cap-and-Trade?",
            "a": """The **Carbon Credit Trading Scheme (CCTS)** is India's national statutory carbon compliance market established under the **Energy Conservation (Amendment) Act 2022**, administered by the **Bureau of Energy Efficiency (BEE)**, and regulated by the **Central Electricity Regulatory Commission (CERC)**.

**Crucially, CCTS is an INTENSITY-BASED (Baseline-and-Credit) scheme, NOT an absolute Cap-and-Trade system:**
1. **No Absolute Cap on Industrial Output:** Traditional Cap-and-Trade systems (such as the EU ETS) enforce an aggregate national cap on gross emissions (MtCO₂e), meaning overall industrial production can be constrained. In contrast, CCTS regulates **Greenhouse Gas Emission Intensity (GEI)** per unit of equivalent product (measured in $\\text{tCO}_2\\text{e} / \\text{tonne of product}$).
2. **Growth-Compatible Framework:** Indian industrial plants are free to expand their production capacity without penalty, provided their operational emissions intensity is at or below the prescribed statutory target.
3. **Ex-Post Credit Issuance:** Carbon Credit Certificates (CCCs) are not distributed upfront as free tradeable allowances. Rather, they are generated and issued *ex-post* into BEE registry accounts after annual energy and production audits are verified by Accredited Carbon Verifiers (ACVs)."""
        },
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "What is the Core Compliance Equation used to calculate CCC Surplus or Deficit?",
            "a": """The statutory volume of Carbon Credit Certificates (CCCs) is governed by the official CCTS compliance equation:
$$\\text{CCC} = (\\text{Target GEI} - \\text{Achieved GEI}) \\times \\text{Actual Production}$$
- **Positive Balance (Achieved GEI < Target GEI):** The facility beats its efficiency benchmark and is issued **Surplus CCCs** (where $1\\text{ CCC} = 1\\text{ metric tonne of CO}_2\\text{e}$ abated) into its official BEE registry account, which can be monetized on power exchanges.
- **Negative Balance (Achieved GEI > Target GEI):** The facility fails to meet its intensity benchmark, incurs a **Compliance Deficit**, and is legally mandated to purchase and surrender equivalent CCCs on accredited power exchanges."""
        },
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "What is the Strict Statutory 'No Inter-Netting' Mandate under BEE Rules?",
            "a": """Under Bureau of Energy Efficiency (BEE) statutory rules, **corporate inter-netting across separate designated consumer (DC) facilities is strictly PROHIBITED**.
- Even within the same corporate conglomerate (e.g. ACC, UltraTech, JSW), each facility is assigned an independent statutory registration ID (`Reg_Number`) and is audited as a standalone legal entity.
- A corporate group **cannot** use surplus credits generated by Plant A to cancel out the compliance deficit of Plant B internally.
- Every shortfall installation must independently procure and surrender its required CCCs on the accredited power exchange (PXIL / IEX). CLIC models compliance strictly at the facility level to mirror this statutory requirement."""
        },
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "Who are the Obligated Entities (OEs) and which industrial sectors are covered?",
            "a": """CLIC covers all **248 designated major industrial installations** across 4 hard-to-abate sectors:
- **Iron & Steel:** 137 facilities (integrated blast furnaces, DRI sponge iron, electric arc furnaces).
- **Cement:** 82 facilities (integrated clinkerization and grinding units).
- **Pulp & Paper:** 19 facilities (wood, agro-residue, and recycled fiber mills).
- **Chlor-Alkali:** 10 facilities (caustic soda and chlorine membrane cell units).
Together, these installations account for over 1,120 Million Tonnes of CO₂ equivalent ($\\text{MtCO}_2\\text{e}$), representing ~35% of India's aggregate industrial GHG footprint."""
        },
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "What are the Statutory Non-Compliance Penalties under Section 14A?",
            "a": """Under Section 14A of the **Energy Conservation (Amendment) Act 2022**, facilities that fail to surrender required CCCs before the annual statutory verification deadline face severe penalties:
- **Financial Penalty Multiplier:** Up to **2.0× the average Market Clearing Price (MCP)** of CCCs traded during the compliance year.
- **Environmental Compensation Ceiling:** Up to **₹2,000 / tCO₂e** for unabated shortfall emissions.
- **Continuing Default Fine:** Additional ongoing daily financial penalties until full compliance surrender is confirmed by the regulator."""
        },
        {
            "cat": "🏛️ CCTS Statutory Regime & Core Architecture",
            "q": "Why are Baseline GEI, Base Production, and Registration ID locked / read-only?",
            "a": """In both Client and Administrative portals, **Baseline GHG Emission Intensity (GEI)**, **Base Output (tonnes)**, and **Registration ID** are permanently fixed and read-only.
**Statutory Rationale:** Baseline benchmarks represent formal, third-party audited figures gazetted by BEE and the Ministry of Power following formal baseline audits. An entity cannot alter historical baseline benchmarks arbitrarily during annual compliance trading cycles; only annual targets, operational production, and achieved intensities can fluctuate."""
        },

        # Category 2: Operational & Policy Levers
        {
            "cat": "⚙️ Operational & Macro Policy Levers",
            "q": "What is the Capacity Utilization Factor (CUF) Shock Factor (%) and how is it calculated?",
            "a": """Industrial operations fluctuate due to grid outages, coal calorific deficits, raw material shortages, or macroeconomic demand slowdowns. The **Sector CUF Shock (%)** slider simulates macro operational stress across the sector.
**Mathematical Formula:**
$$\\text{Operational Production} = \\text{Base Production} \\times \\left(1 + \\frac{\\text{CUF Shock \\%}}{100}\\right)$$
- **Negative CUF Shock (e.g. -10%):** Plant throughput falls by 10%. Lower aggregate throughput lowers total fuel combustion and absolute emissions, reducing gross deficit volume across shortfall plants while simultaneously reducing surplus credits earned by efficient plants.
- **Positive CUF Shock (e.g. +10%):** Higher industrial utilization increases aggregate emissions and drives up deficit demand for CCCs."""
        },
        {
            "cat": "⚙️ Operational & Macro Policy Levers",
            "q": "What is Banking and Carry-Forward (%) and how does it impact market clearance?",
            "a": """Under CCTS regulations, surplus entities are not required to liquidate 100% of their earned credits immediately. Entities can choose to **bank** a statutory percentage (e.g. 10%–50%) for surrender in subsequent compliance cycles ($T+1$ or $T+2$) as a hedge against future tightening.
**Mathematical Impact in Simulation:**
$$\\text{Market Available Supply} = \\text{Gross Surplus Credits} \\times \\left(1 - \\frac{\\text{Banking Carry-Forward \\%}}{100}\\right)$$
**Market Dynamics:** When banking retention rises, circulating sell orders on the spot exchange decrease. This restricted liquidity tightens supply, shifting the merit-order intersection upward and driving up the Market Clearing Price (MCP)."""
        },
        {
            "cat": "⚙️ Operational & Macro Policy Levers",
            "q": "What are Min GEI, Mode GEI, and Max GEI in the 10,000-Draw Monte Carlo PERT Model?",
            "a": """Real-world plant emissions fluctuate due to variable coal ash content, limestone quality, and operational stability. Rather than using an unrealistic single deterministic number, CLIC models facility intensity as a **Triangular Stochastic PERT Distribution**:
- **Min GEI:** Best-case operational scenario (optimal raw materials, 98%+ uptime).
- **Mode GEI:** Most likely / expected operating emissions intensity (historical CAGR trajectory).
- **Max GEI:** Worst-case scenario (poor fuel grade, unplanned shutdowns, equipment degradation).
CLIC draws 10,000 independent samples per plant across these bounds to calculate true compliance probability and financial Value at Risk (VaR)."""
        },

        # Category 3: Price Discovery & Bidding Models
        {
            "cat": "💰 Price Discovery Engines & Bidding Mechanics",
            "q": "How does the Sealed Double-Auction Price Discovery Engine work on Power Exchanges?",
            "a": """CLIC replicates the uniform-price double auction mechanics utilized by accredited power exchanges (PXIL / IEX):
1. **Order Book Aggregation:** Collects supply bids from surplus facilities (ascending by price) and demand bids from deficit facilities (descending by price).
2. **Merit-Order Matching:** Discretizes the market across 41 price ticks from ₹600 (Price Floor) to ₹1,600 (Price Cap) with a ₹25 tick step.
3. **Equilibrium Settlement:** At the exact price tick where the absolute volume mismatch between aggregate demand and aggregate supply is minimized, the market clears at a single uniform **Market Clearing Price (MCP)**."""
        },
        {
            "cat": "💰 Price Discovery Engines & Bidding Mechanics",
            "q": "What are the 5 Institutional Price Discovery Models in CLIC?",
            "a": """CLIC provides 5 distinct micro-economic clearing models:
1. **Empirical Sealed Double-Auction:** Power exchange equilibrium (PXIL/IEX style). Supply bids are arranged ascendingly and demand bids descendingly to find equilibrium.
2. **MACC-Anchored Rational Bidding:** Deficit facilities set their bid ceiling at their internal marginal abatement cost. If market CCCs exceed their internal technology abatement cost, rational plants drop their bids and abate internally.
3. **Random Tick / Stochastic Bidding:** Simulates bidding noise, bid-ask dispersion, and speculative market behavior around baseline price expectations.
4. **Statutory Penalty Arbitrage Model:** Under Section 14A of the Energy Conservation Act, non-compliant entities face penalties up to 2.0x market price. This engine sets demand bid ceilings at the statutory penalty boundary.
5. **Liquidity-Discounted / Spread-Adjusted Model:** Adjusts clearance prices for market illiquidity, exchange transaction fees, and bid-ask slippage during thin trading sessions."""
        },
        {
            "cat": "💰 Price Discovery Engines & Bidding Mechanics",
            "q": "What do Price Floor (₹600) and Price Cap (₹1,600) mean?",
            "a": """To prevent market collapse or predatory speculative price spikes, the regulatory framework institutes a statutory **Price Band**:
- **Price Floor (Default ₹600 / CCC):** The reserve price below which sell bids will not execute, guaranteeing clean project investors a minimum revenue benchmark.
- **Price Cap (Default ₹1,600 / CCC):** The maximum price ceiling above which buy bids will not clear, shielding obligated entities from run-away compliance inflation."""
        },
        {
            "cat": "💰 Price Discovery Engines & Bidding Mechanics",
            "q": "What is the Tranche Procurement Timing Strategy (Q1–Q4 Dollar-Cost Averaging)?",
            "a": """Under CCTS, waiting until the final June–July statutory true-up rush causes severe illiquidity and price spikes. CLIC formulates an institutional dollar-cost averaging schedule across 4 quarterly sessions:
- **Q1 (August):** Procure 30% of projected shortfall (captures early liquidity post-gazette).
- **Q2 (December):** Procure 35% of projected shortfall (mid-year surplus monetization).
- **Q3 (April):** Procure 25% of projected shortfall (pre-audit adjustments).
- **Q4 (June–July):** Procure maximum 10% (strict avoidance of spot-market true-up squeeze)."""
        },

        # Category 4: MACC Decision Studio
        {
            "cat": "🏭 MACC Decision Studio & Abatement Economics",
            "q": "What is a Marginal Abatement Cost Curve (MACC) and the 'Abate vs. Buy' Golden Rule?",
            "a": """A MACC ranks internal decarbonization projects by Levelized Cost of Abatement per tonne of CO₂ avoided (₹ / tCO₂e).
**The Golden Rule of Carbon Economics:**
- If Project Abatement Cost ($\\text{MAC}$) < Market Clearing Price ($\\text{MCP}$): **ABATE INTERNALLY**. It is cheaper to execute internal capex than purchasing certificates on the exchange.
- If Project Abatement Cost ($\\text{MAC}$) > Market Clearing Price ($\\text{MCP}$): **COMPLY VIA MARKET**. It is economically superior to purchase CCCs on PXIL/IEX than undertaking expensive, low-return capital projects.
**Levers Modeled in CLIC:** Waste Heat Recovery (WHR), Alternative Fuel Resources (AFR), Biomass Co-firing, Solar PPAs, Kiln Electrification, and CCUS."""
        },
        {
            "cat": "🏭 MACC Decision Studio & Abatement Economics",
            "q": "What does 'Lock MACC Abatement & Sealed Order' do?",
            "a": """When you select decarbonization projects in the Installation Decision Studio, clicking **Lock MACC Abatement & Sealed Order** commits your chosen abatement volume. It deducts the achieved abatement from your compliance deficit, establishes your maximum willingness-to-pay ceiling, and automatically places your residual demand/supply into the market clearing double auction."""
        },

        # Category 5: EU CBAM Integration
        {
            "cat": "🌍 CBAM (Carbon Border Adjustment Mechanism)",
            "q": "How does EU CBAM Article 9 interact with Indian CCTS?",
            "a": """The EU CBAM levies a carbon tariff on steel, aluminum, and cement imported into Europe.
**EU CBAM Regulation Article 9 (Carbon Price Paid in Origin):**
Importers into the EU are legally entitled to deduct the explicit carbon price paid in the exporting country.
- If an Indian steel exporter pays ₹800/tCO₂ under CCTS or retires verified CCCs, this amount (~€8.80/t) is **deducted 1:1** from their EU CBAM liability at European customs.
- CLIC calculates your plant's export exposure, net CBAM savings, and net landed European cost."""
        },

        # Category 6: Simulation Controls & Workflow
        {
            "cat": "🚀 Simulation Controls & Execution Workflow",
            "q": "What does '🚀 Execute Full Market Settlement' do?",
            "a": """It executes the complete end-to-end analytics pipeline in a synchronized multi-stage workflow:
1. Ingests all 248 plant inputs and compliance year overrides.
2. Runs 10,000 Monte Carlo draws across all facilities.
3. Feeds stochastic supply and demand volumes into the 5 double-auction price discovery engines.
4. Resolves merit-order equilibrium, clearing price (MCP), traded volume, and VaR.
5. Evaluates MACC abatement decisions and updates balance sheet exposure and corporate reports."""
        },
        {
            "cat": "🚀 Simulation Controls & Execution Workflow",
            "q": "What is the difference between the Stochastic PERT Engine and Double-Auction Clearance?",
            "a": """- **Stochastic PERT Engine (10,000 Monte Carlo Draws):** Focuses on engineering and operational uncertainty to compute plant-level and national gross demand (deficits) and gross supply (surplus credits).
- **Double-Auction Clearance (5,000 Sessions):** Focuses on market clearing, matching supply and demand curves across 5 auction engines to establish the equilibrium Market Clearing Price (MCP).
- **Full Market Settlement:** Runs both engines synchronously, piping Monte Carlo outcomes directly into auction clearing and MACC financial trade-offs."""
        },
        {
            "cat": "🚀 Simulation Controls & Execution Workflow",
            "q": "What do P10, P50 (Median), and P90 Net Position mean?",
            "a": """From the 10,000 Monte Carlo iterations, CLIC computes probabilistic confidence intervals:
- **P10 (Optimistic):** 10th percentile outcome — lowest deficit or highest surplus.
- **P50 (Median / Expected):** The 50th percentile most probable central outcome.
- **P90 (Conservative / Downside Risk):** 90th percentile stress scenario — highest deficit or lowest surplus. Treasuries use P90 for conservative balance-sheet provisioning."""
        },

        # Category 7: Multi-Year Forecasting
        {
            "cat": "🔮 Multi-Year Forecasting (2026–2030)",
            "q": "How does Multi-Year Forecasting and 'Auto-Project Trajectory' work?",
            "a": """India's Nationally Determined Contributions (NDCs) require industrial emissions intensity to decrease annually. CLIC incorporates sector-specific Compound Annual Growth Rates (CAGR) (typically 1.5%–3.5% per annum) to project target tightening from 2026 through 2030. Clicking **Auto-Project Trajectory** applies these statutory tightening factors across your facilities automatically."""
        },

        # Category 8: Data Governance & Support
        {
            "cat": "📋 Data Governance & Support",
            "q": "How do facilities submit verified compliance data in the Intake Form?",
            "a": """Authorized plant energy managers navigate to the **Multi-Year Data Intake Form (2027–2029)**, select their industrial sector, enter verified production, energy, and emissions audit data, and sign the digital declaration. The submission is securely recorded in the Climactio Administrative database for corporate portfolio compliance analysis."""
        },
        {
            "cat": "📋 Data Governance & Support",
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
        st.warning(f"No FAQ entries found matching '{search_q}'. Try a different keyword like 'intensity', 'inter-netting', 'shock', 'MACC', 'banking', or 'CBAM'.")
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
_ss("price_engine", ENGINE_RANDOM)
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

    html = f"""<div class="clic-market-ticker" style="background:{bg}; border: 1.5px solid {border}; border-radius: 12px; padding: 10px 20px; margin-bottom: 20px; display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 14px; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; box-shadow: 0 4px 12px rgba(0,0,0,0.18);">
<div style="display: flex; align-items: center; gap: 12px; flex-wrap: wrap;">
    <span style="display: inline-flex; align-items: center; gap: 6px; background: rgba(16,185,129,0.20); border: 1px solid rgba(52,211,153,0.55); padding: 4px 12px; border-radius: 20px; font-size: 11.5px; font-weight: 800; color: {accent_green}; letter-spacing: 0.5px;">
        <span style="width: 7px; height: 7px; border-radius: 50%; background: {accent_green}; box-shadow: 0 0 8px {accent_green};"></span>
        CCTS CYCLE {compliance_year} ACTIVE
    </span>
    <span style="color: #334155;">|</span>
    <span style="font-size: 11.5px; color: {txt_lbl}; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">STATUTORY REGIME:</span>
    <span style="font-size: 12.5px; font-weight: 800; color: #a7f3d0;">INTENSITY-BASED (BASELINE &amp; CREDIT)</span>
</div>
<div style="display: flex; align-items: center; gap: 18px; font-family: 'JetBrains Mono', 'Roboto Mono', Menlo, monospace; font-size: 12px; flex-wrap: wrap;">
    {mcp_chip}
    <div><span style="color: {txt_lbl}; font-size: 11px;">PRICE BAND: </span><span style="color: {txt_val}; font-weight: 800;">₹{int(pf):,} – ₹{int(pc):,}</span></div>
    <div><span style="color: {txt_lbl}; font-size: 11px;">SETTLEMENT: </span><span style="color: #7dd3fc; font-weight: 800;">T+2 UNIFORM DOUBLE AUCTION</span></div>
    <div><span style="color: {txt_lbl}; font-size: 11px;">INTER-NETTING: </span><span style="color: #fda4af; background: rgba(244,63,94,0.24); border: 1px solid rgba(251,113,133,0.45); padding: 2px 8px; border-radius: 4px; font-weight: 800;">PROHIBITED (BEE)</span></div>
</div>
</div>"""
    st.markdown(html, unsafe_allow_html=True)

def render_sidebar_branding():
    if os.path.exists(LOGO_PATH):
        st.sidebar.image(LOGO_PATH, width=80)
    dark = is_dark_theme()
    c_title = "#ffffff" if dark else "#0f172a"
    c_sub = "#cbd5e1" if dark else "#475569"
    st.sidebar.markdown(
        f"""<div style="margin-top: -6px; margin-bottom: 12px; padding: 10px 12px; background: rgba(16,185,129,0.08); border: 1px solid rgba(16,185,129,0.25); border-radius: 10px;">
<div style="font-size: 20px; font-weight: 900; color: #10b981; letter-spacing: 0.5px; line-height: 1.1;">CLIC</div>
<div style="font-size: 12.5px; font-weight: 800; color: {c_title}; line-height: 1.25; margin-top: 3px;">Climactio Intelligence for CCTS</div>
<div style="font-size: 10.5px; color: {c_sub}; margin-top: 2px;">Climactio Services Private Limited</div>
</div>""",
        unsafe_allow_html=True
    )
    theme_choice = st.sidebar.radio(
        "🎨 Interface Theme",
        ["☀️ Nordic Clean Eco (Palette 2)", "🌙 High-Contrast Dark"],
        index=0 if not is_dark_theme() else 1,
        horizontal=True,
        key="app_theme_sidebar_toggle",
        help="Palette 2: The Nordic Clean Eco (High-End Crisp White + Jet Black + Forest Green) and High-Contrast Dark."
    )
    if theme_choice != st.session_state.get("theme_mode"):
        st.session_state["theme_mode"] = theme_choice
        st.rerun()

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
def generate_commercial_advisory_pdf(company_name, active_plants, my_res, my_sum, price_sum, price_tick, curves_data, mcps, decarb_data, macc_table):
    buf = io.BytesIO()
    emcp = float(price_sum['expected_mcp']) if price_sum else float(DEFAULT_PRICE_CAP)
    p50_val = float(price_sum['p50']) if price_sum else emcp
    p90_val = float(price_sum['p90']) if price_sum else emcp
    price_cap_ref = float((price_sum or {}).get('price_cap', (my_sum or {}).get('price_cap', DEFAULT_PRICE_CAP)))
    net_bal = float(my_sum['total_mean_net']) if my_sum else 0.0
    tot_dem = float(my_sum['total_gross_demand']) if my_sum else 0.0
    tot_sup = float(my_sum['total_gross_supply']) if my_sum else 0.0
    applied_macc_t = float((my_sum or {}).get('total_macc_abated', 0.0) or 0.0)
    applied_macc_cost = float((my_sum or {}).get('total_macc_cost', 0.0) or 0.0)
    if applied_macc_t == 0.0 and my_res is not None and not my_res.empty and "MACC_Abated_tCO2" in my_res.columns:
        applied_macc_t = float(my_res["MACC_Abated_tCO2"].fillna(0).sum())
    raw_dem = float((my_sum or {}).get('raw_gross_demand', tot_dem + applied_macc_t))

    tot_cost = tot_dem * emcp
    tot_rev = tot_sup * emcp
    net_cashflow = tot_rev - tot_cost
    penalty_exposure = tot_dem * emcp * 2.0

    if isinstance(macc_table, dict):
        comp_sec = active_plants["Sector"].iloc[0] if ("Sector" in active_plants.columns and not active_plants.empty) else "Cement"
        macc_table = macc_table.get(comp_sec, next(iter(macc_table.values()), None))

    # Theoretical optimal benchmark against pre-MACC deficit (matches Executive Summary Tab 0)
    opt_summary = {"opt_a": raw_dem * emcp, "abated": 0.0, "abate_cost": 0.0, "bought": raw_dem, "opt_b": raw_dem * emcp, "savings": 0.0}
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
            if _c <= emcp and _cap > 0:
                _tk = min(_cap, _rem)
                _ab_t += _tk
                _ab_c += _tk * _c
                _rem -= _tk
        _opt_b = _ab_c + (_rem * emcp)
        opt_summary = {
            "opt_a": raw_dem * emcp,
            "abated": _ab_t,
            "abate_cost": _ab_c,
            "bought": _rem,
            "opt_b": _opt_b,
            "savings": max(0.0, (raw_dem * emcp) - _opt_b),
        }

    # Actual applied MACC vs Option A baseline
    has_applied_macc = applied_macc_t > 0
    if has_applied_macc:
        eff_opt_a = raw_dem * emcp
        eff_opt_b = applied_macc_cost + tot_cost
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
        raw_overview = (
            f"This institutional CLIC dossier delivers the statutory greenhouse gas compliance standing, "
            f"5,000-session auction price discovery findings, Abate-vs-Buy capital ROI, 2030 roadmap, and "
            f"CBAM liability audit for {company_name} across {len(active_plants)} regulated facilities under "
            f"India's Carbon Credit Trading Scheme (CCTS). Inter-plant credit netting is strictly excluded per BEE mandate."
        )
        ax_p1.text(0.050, 0.824, textwrap.fill(raw_overview, width=48), color='#334155', fontsize=7.4, va='top')

        ax_p1.text(0.050, 0.690, 'KEY DELIVERABLES IN THIS DOSSIER', color='#047857', fontsize=9.2, fontweight='bold')
        ax_p1.text(0.050, 0.666, textwrap.fill(f"1. Facility-by-facility compliance audit across all {len(active_plants)} installations (Target GEI, Proj GEI & MACC Abated).", width=48), color='#334155', fontsize=7.3, va='top')
        ax_p1.text(0.050, 0.620, textwrap.fill("2. 10,000-draw PERT Monte Carlo risk + 5,000-session exchange price discovery (MCP & P90 ceiling).", width=48), color='#334155', fontsize=7.3, va='top')
        ax_p1.text(0.050, 0.576, textwrap.fill("3. Hybrid Abate-vs-Buy MACC roadmap, 2024–2030 tightening trajectory, and EU CBAM Article 9 shield.", width=48), color='#334155', fontsize=7.3, va='top')

        ax_p1.text(0.050, 0.518, 'BOARD OF DIRECTORS ACTION MEMORANDUM', color='#047857', fontsize=9.2, fontweight='bold')
        ax_p1.add_patch(patches.Rectangle((0.050, 0.075), 0.435, 0.425, facecolor='#f0fdf4', edgecolor='#047857', linewidth=1.2))
        ax_p1.text(0.065, 0.476, 'BOARD STATUTORY RESOLUTION MANDATE', color='#064e3b', fontsize=7.8, fontweight='bold')
        ax_p1.text(0.065, 0.456, 'Synchronized with Live CLIC Executive Summary', color='#047857', fontsize=6.8, fontweight='bold')
        m_items = [
            ('• Statutory Compliance Directive:', 'Authorize CFO & Head of Sustainability to settle plant-level deficits independently (no inter-plant netting).'),
            ('• Abate-vs-Buy CapEx Mandate:', f"Locked MACC: {applied_macc_t:,.0f} tCO2 abated | Optimal Sub-MCP Savings Potential: ₹{abate_verdict['savings']/1e7:,.2f} Cr."),
            ('• Treasury Trading Ceiling:', f"Approve phased quarterly buying (35/35/30%) capped at ₹{p90_val:,.0f}/CCC (P90 safe ceiling)."),
            ('• Export CBAM Shield:', 'Document domestic CCC compliance outlays for 1:1 deduction under EU CBAM Article 9.')
        ]
        ym = 0.422
        for lbl, txt in m_items:
            ax_p1.text(0.065, ym, lbl, color='#047857', fontsize=7.3, fontweight='bold')
            ax_p1.text(0.065, ym - 0.018, textwrap.fill(txt, width=42), color='#334155', fontsize=6.9, va='top')
            ym -= 0.084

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

        macc_kpi_lbl = 'EXECUTED MACC ABATEMENT' if has_applied_macc else 'OPTIMAL MACC SAVINGS BENCHMARK'
        macc_kpi_val = f'{applied_macc_t:,.0f} tCO₂' if has_applied_macc else f'₹{opt_summary["savings"]/1e7:,.2f} Cr'
        macc_kpi_sub = f'Net Savings vs 100% Buy: ₹{abate_verdict["savings"]/1e7:,.2f} Cr' if has_applied_macc else f'Opt potential: {opt_summary["abated"]:,.0f} tCO₂ below MCP'

        kpis = [
            ('EFFECTIVE NET POSITION', f'{net_bal:+,.0f} CCCs', f'Buy: {tot_dem:,.0f} | Surplus: {tot_sup:,.0f}', '#059669' if net_bal >= 0 else '#dc2626'),
            ('EXPECTED CREDIT PRICE (MCP)', f'₹{emcp:,.0f} / CCC', f'P50: ₹{p50_val:,.0f} | P90 Safe Cap: ₹{p90_val:,.0f}', '#0284c7'),
            ('PURCHASE OUTLAY @ MCP', f'₹{tot_cost/1e7:,.2f} Cr', f'At P90 Cap: ₹{(tot_dem*p90_val)/1e7:,.2f} Cr | Cap: ₹{(tot_dem*price_cap_ref)/1e7:,.2f} Cr', '#047857'),
            ('2.0x PENALTY EXPOSURE', f'₹{penalty_exposure/1e7:,.2f} Cr', 'If residual shortfall missed past Jul 31', '#dc2626' if penalty_exposure > 0 else '#059669'),
            (macc_kpi_lbl, macc_kpi_val, macc_kpi_sub, '#059669'),
        ]
        for i_k, (k_lbl, k_v, k_sub, k_c) in enumerate(kpis):
            yk = 0.430 - (i_k * 0.088)
            ax_p1.add_patch(patches.Rectangle((0.525, yk), 0.420, 0.074, facecolor='#f8fafc', edgecolor='#cbd5e1', linewidth=0.8))
            ax_p1.add_patch(patches.Rectangle((0.525, yk + 0.068), 0.420, 0.006, facecolor=k_c, edgecolor='none'))
            ax_p1.text(0.542, yk + 0.050, k_lbl, color='#64748b', fontsize=6.5, fontweight='bold')
            ax_p1.text(0.542, yk + 0.022, k_v, color='#0f172a', fontsize=10.5, fontweight='bold')
            ax_p1.text(0.933, yk + 0.022, k_sub, color='#475569', fontsize=6.1, ha='right')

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
            ("EU CBAM\nOFFSET", "31/12/2027", "Deduction", "CB", 0.88),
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

        ax_p2.text(0.045, 0.684, f'PLANT-BY-PLANT COMPLIANCE, MACC & FINANCIAL EXPOSURE ({n_total_fac} FACILITIES • MATCHES EXECUTIVE SUMMARY)', color='#064e3b', fontsize=8.4, fontweight='bold')

        ax_reg = fig2.add_axes([0.045, 0.068, 0.910, 0.602])
        ax_reg.axis('off')

        t1_rows = [["Reg ID", "Facility Name", "Target", "Proj GEI", "Var %", "Output (t)", "MACC (t)", "Net CCC", "Cost/Rev", "2x Penalty"]]
        for _, r in show_df.iterrows():
            tgt_g = float(r.get('Target_GEI', 0) or 0)
            mod_g = float(r.get('Mode_GEI', tgt_g) or tgt_g)
            var_p = ((mod_g - tgt_g) / tgt_g * 100.0) if tgt_g > 0 else 0.0
            prod_v = float(r.get('Actual_Production', 0) or 0)
            macc_ab = float(r.get('MACC_Abated_tCO2', 0) or 0)
            purch_dem = float(r.get('Expected_Purchases_Demand', 0) or 0)
            surp_cred = float(r.get('Expected_Credits_Surplus', 0) or 0)

            if purch_dem > 0:
                bal_str = f"-{purch_dem:,.0f}"
                cost_str = f"-₹{purch_dem * emcp / 1e7:,.2f} Cr"
                pen_str = f"₹{purch_dem * emcp * 2.0 / 1e7:,.2f} Cr"
            elif surp_cred > 0:
                bal_str = f"+{surp_cred:,.0f}"
                cost_str = f"+₹{surp_cred * emcp / 1e7:,.2f} Cr"
                pen_str = "₹0.00 Cr"
            else:
                bal_str = "0"
                cost_str = "₹0.00 Cr"
                pen_str = "₹0.00 Cr"

            p_nm = str(r.get("Plant", "—")).strip()
            p_disp = (p_nm[:17] + "…") if len(p_nm) > 17 else p_nm
            t1_rows.append([
                str(r.get("Reg_Number", "—"))[:11], p_disp,
                f"{tgt_g:.4f}", f"{mod_g:.4f}", f"{var_p:+.1f}%",
                f"{prod_v:,.0f}", f"{macc_ab:,.0f}", bal_str, cost_str, pen_str
            ])

        if n_total_fac > max_rows_p2:
            rem_df = src_table.iloc[max_rows_p2:]
            rem_macc = float(rem_df.get('MACC_Abated_tCO2', pd.Series([0])).fillna(0).sum()) if 'MACC_Abated_tCO2' in rem_df.columns else 0.0
            rem_dem = float(rem_df.get('Expected_Purchases_Demand', pd.Series([0])).fillna(0).sum()) if 'Expected_Purchases_Demand' in rem_df.columns else 0.0
            rem_sup = float(rem_df.get('Expected_Credits_Surplus', pd.Series([0])).fillna(0).sum()) if 'Expected_Credits_Surplus' in rem_df.columns else 0.0
            t1_rows.append([
                f"+{n_total_fac - max_rows_p2}", "Remaining Plants", "—", "—", "—",
                f"{float(rem_df['Actual_Production'].fillna(0).sum()):,.0f}",
                f"{rem_macc:,.0f}", f"{rem_sup - rem_dem:+,.0f}",
                f"{((rem_sup - rem_dem) * emcp / 1e7):+,.2f} Cr",
                f"₹{rem_dem * emcp * 2.0 / 1e7:,.2f} Cr"
            ])

        t1_rows.append([
            "TOTAL", f"{n_total_fac} Facilities", "—", "—", "—",
            f"{float(src_table['Actual_Production'].fillna(0).sum()):,.0f}" if 'Actual_Production' in src_table.columns else "—",
            f"{applied_macc_t:,.0f}",
            f"{net_bal:+,.0f}",
            f"₹{(tot_rev - tot_cost)/1e7:+,.2f} Cr",
            f"₹{penalty_exposure/1e7:,.2f} Cr"
        ])

        col_w_p2 = [0.105, 0.175, 0.072, 0.072, 0.062, 0.098, 0.088, 0.098, 0.115, 0.115]
        t1 = ax_reg.table(cellText=t1_rows, colLabels=None, colWidths=col_w_p2, cellLoc='center', loc='upper center')
        t1.auto_set_font_size(False)
        n_disp = len(t1_rows)
        f_sz = 6.2 if n_disp <= 16 else 5.5
        scale_y = 1.32 if n_disp <= 16 else 1.08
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
            f"Plain-English Market Readout: Across 5,000 simulated double-auctions, fair credit price averages "
            f"₹{emcp:,.0f}/CCC (50/50 midpoint: ₹{p50_val:,.0f}). CFOs should budget at the 90% Safe Ceiling (₹{p90_val:,.0f}/CCC)."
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
                vol_pt = price_sum.get("avg_cleared_volume", 0.0); ax_mo.scatter([vol_pt], [emcp], color='#059669', s=75, zorder=5, label=f'Expected MCP: ₹{emcp:.0f}')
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
            ax_pr.axvline(emcp, color='#0284c7', linestyle='--', linewidth=1.5, label=f'Expected MCP ₹{emcp:.0f}')
            ax_pr.axvline(p90_val, color='#dc2626', linestyle=':', linewidth=1.5, label=f'90% Safe Cap ₹{p90_val:.0f}')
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
            ax_cdf.axvline(p90_val, color='#dc2626', linestyle=':', label=f'Safe Budget Cap (90%) ₹{p90_val:.0f}')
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

        base_outlay_cr = (tot_dem * emcp) / 1e7
        if base_outlay_cr <= 0.05:
            base_outlay_cr = 2.5

        sens_factors = [
            ("Demand Shock (±10% Output)", (tot_dem * 1.10 * emcp)/1e7 - (tot_dem * emcp)/1e7 if tot_dem > 0 else base_outlay_cr * 0.10, -((tot_dem * 0.90 * emcp)/1e7 - (tot_dem * emcp)/1e7 if tot_dem > 0 else -base_outlay_cr * 0.10)),
            ("Price Squeeze (P90 vs MCP)", (tot_dem * p90_val)/1e7 - (tot_dem * emcp)/1e7 if tot_dem > 0 else base_outlay_cr * (p90_val - emcp)/emcp, -((tot_dem * p50_val)/1e7 - (tot_dem * emcp)/1e7 if tot_dem > 0 else -base_outlay_cr * (emcp - p50_val)/emcp)),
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
        ax_tr2.axhline(p90_val, color='#dc2626', linestyle='--', linewidth=1.2, label=f'90% Safe Cap (₹{p90_val:.0f})')
        ax_tr2.set_ylabel("Price (INR/CCC)", color='#e11d48', fontsize=7.2)
        ax_tr2.set_ylim(min(sim_mcp_curve) * 0.90, max(max(sim_mcp_curve), p90_val) * 1.15)
        ax_tr2.tick_params(axis='y', labelcolor='#e11d48', labelsize=6.9)
        ax_tr1.set_title("Quarterly Buying Windows to Avoid the June–July Price Spike", color='#064e3b', fontsize=8.8, fontweight='bold', pad=6)
        ax_tr1.grid(True, linestyle=':', alpha=0.4, color='#cbd5e1')
        h1, l1 = ax_tr1.get_legend_handles_labels(); h2, l2 = ax_tr2.get_legend_handles_labels()
        ax_tr1.legend(h1 + h2, l1 + l2, loc='upper left', fontsize=6.5, framealpha=0.95)

        ax_gcard = fig4.add_axes([0.045, 0.068, 0.910, 0.176])
        ax_gcard.axis('off')
        ax_gcard.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#f0fdf4', edgecolor='#047857', linewidth=1.2))
        ax_gcard.text(0.022, 0.85, "QUARTERLY TRANCHE EXECUTION & CEILING EXPOSURE SUMMARY", color='#064e3b', fontsize=8.1, fontweight='bold')
        ax_gcard.text(0.022, 0.66, f"• Tranche 1 (35% in Q1 Aug–Oct): Buy {tot_dem*0.35:,.0f} CCC (~₹{(tot_dem*0.35*p50_val)/1e7:,.2f} Cr at ~₹{p50_val:,.0f}/CCC).", color='#334155', fontsize=7.0)
        ax_gcard.text(0.022, 0.48, f"• Tranche 2 (35% in Q2 Dec) + Tranche 3 (30% in Q3 Apr): Buy {tot_dem*0.65:,.0f} CCC (~₹{(tot_dem*0.65*emcp)/1e7:,.2f} Cr).", color='#334155', fontsize=7.0)
        ax_gcard.text(0.022, 0.30, f"• Statutory Ceiling Stress: At Cap Price (₹{price_cap_ref:,.0f}/CCC), total outlay is ₹{(tot_dem*price_cap_ref)/1e7:,.2f} Cr vs. 2x Penalty of ₹{penalty_exposure/1e7:,.2f} Cr.", color='#334155', fontsize=7.0)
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
        dc_rows = [["Reg ID", "2024 Base", "2026 Target", "Current GEI", "2027 Proj", "2028 Proj", "2030 Target", "2030 Abate (t)"]]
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
        # PAGE 7: Treasury Strategy, Cross-Border CBAM & Board Sign-Off
        # =====================================================================
        fig6 = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=150, facecolor='#ffffff')
        _draw_branding(fig6, 'TREASURY, CBAM & SIGN-OFF', month_year_str, 7)

        ax_strat = fig6.add_axes([0.045, 0.530, 0.910, 0.305])
        ax_strat.axis('off')
        ax_strat.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#f0fdf4', edgecolor='#d1fae5', linewidth=1.0))
        ax_strat.text(0.025, 0.91, "CARBON TREASURY & MONETIZATION PLAYBOOK", color='#064e3b', fontsize=9.0, fontweight='bold')

        ax_strat.text(0.025, 0.78, "1. Surplus Banking vs Exchange Monetization:", color='#0f172a', fontsize=7.8, fontweight='bold')
        t_bank = f"Under CCTS banking provisions, surplus credits can be carried forward as a hedge against 2027–2030 tightening or sold near expected MCP (₹{emcp:,.0f}/CCC) for immediate liquidity."
        ax_strat.text(0.025, 0.67, textwrap.fill(t_bank, width=86), color='#334155', fontsize=7.2, va='top')

        ax_strat.text(0.025, 0.49, "2. Sealed Double-Auction Execution Guidance:", color='#0f172a', fontsize=7.8, fontweight='bold')
        t_auc = f"Submit limit buy orders around ₹{p50_val:,.0f}–₹{emcp:,.0f} in early quarterly windows to avoid June/July squeeze spikes toward ₹{p90_val:,.0f}."
        ax_strat.text(0.025, 0.38, textwrap.fill(t_auc, width=86), color='#334155', fontsize=7.2, va='top')

        ax_strat.text(0.025, 0.20, "3. Combined Capital & Treasury Savings:", color='#047857', fontsize=7.8, fontweight='bold')
        t_risk = f"Combining internal sub-MCP MACC projects (potential: ₹{abate_verdict['savings']/1e7:,.2f} Cr; executed: {applied_macc_t:,.0f} tCO2) with phased quarterly buying saves ~14–18% on spot exposure."
        ax_strat.text(0.025, 0.10, textwrap.fill(t_risk, width=86), color='#334155', fontsize=7.2, va='top')

        fig6.text(0.045, 0.482, "EU CBAM ARTICLE 9 DOMESTIC CARBON PRICE DEDUCTION SCHEDULE", color='#064e3b', fontsize=8.8, fontweight='bold')
        ax_cbam_tbl = fig6.add_axes([0.045, 0.215, 0.910, 0.255])
        ax_cbam_tbl.axis('off')

        eur_mcp = emcp / 90.0
        cbam_sched_rows = [
            ["Regulatory Mechanism", "EU ETS Benchmark", "Indian CCTS Credit", "Eligible Article 9 Deduction"],
            ["Scope 1 Direct Process", "€85.00 / t (~₹7,650)", f"₹{emcp:,.0f}/CCC (€{eur_mcp:.1f})", f"100% Paid Deducted (-€{eur_mcp:.1f})"],
            ["Scope 2 Grid Power", "Excluded EU Phase-1", "Covered in Indian CCTS", "Full Domestic Credit Shield"],
            ["Surrender Certificate", "EU Registry Deficit", "BEE CCC Surrender", f"Net Offset (€85 - €{eur_mcp:.1f}/t)"]
        ]
        col_w_p7 = [0.22, 0.23, 0.24, 0.31]
        t_cbam = ax_cbam_tbl.table(cellText=cbam_sched_rows, colLabels=None, colWidths=col_w_p7, cellLoc='center', loc='upper center')
        t_cbam.auto_set_font_size(False); t_cbam.set_fontsize(7.1); t_cbam.scale(1.0, 1.48)
        for (r_i, c_i), cell in t_cbam.get_celld().items():
            if r_i == 0:
                cell.set_facecolor('#047857'); cell.set_text_props(color='#ffffff', weight='bold')
            else:
                cell.set_facecolor('#f0fdf4' if r_i % 2 == 0 else '#ffffff')
            cell.set_edgecolor('#d1fae5')

        ax_seal = fig6.add_axes([0.045, 0.068, 0.910, 0.115])
        ax_seal.axis('off')
        ax_seal.add_patch(patches.Rectangle((0, 0), 1, 1, facecolor='#f0fdf4', edgecolor='#047857', linewidth=1.2))
        ax_seal.text(0.025, 0.80, "EXECUTIVE BOARD SIGN-OFF & AUDIT CLEARANCE (CLIMACTIO SERVICES PRIVATE LIMITED)", color='#064e3b', fontsize=7.6, fontweight='bold')

        ax_seal.text(0.025, 0.54, "CHIEF FINANCIAL OFFICER (CFO)", color='#0f172a', fontsize=7.0, fontweight='bold')
        ax_seal.text(0.025, 0.36, f"Sanctioned Cap: ₹{p90_val:,.0f}/CCC", color='#64748b', fontsize=6.4)
        ax_seal.text(0.025, 0.16, "Sign: __________________", color='#334155', fontsize=6.8)

        ax_seal.text(0.360, 0.54, "HEAD OF ESG & OPERATIONS", color='#0f172a', fontsize=7.0, fontweight='bold')
        ax_seal.text(0.360, 0.36, "DC Surrender Compliance Directive", color='#64748b', fontsize=6.4)
        ax_seal.text(0.360, 0.16, "Sign: __________________", color='#334155', fontsize=6.8)

        ax_seal.text(0.700, 0.54, "ACCREDITED CARBON AUDITOR", color='#0f172a', fontsize=7.0, fontweight='bold')
        ax_seal.text(0.700, 0.36, "BEE Verification Protocol Clear", color='#64748b', fontsize=6.4)
        ax_seal.text(0.700, 0.16, "Sign: __________________", color='#334155', fontsize=6.8)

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
    # Company options
    try:
        from engine.data_pipeline import load_main_sheet_from_excel
        master_df, _ = load_main_sheet_from_excel(EXCEL_PATH)
        company_options_final = sorted(list(set([
            format_company_name(c) for c in master_df["Company"].dropna().unique() 
            if format_company_name(c)
        ])))
    except Exception:
        company_options_final = ["ACC Limited", "JK Cement", "UltraTech", "Dalmia Cement", "Shree Cement"]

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
    hero_logo_tag = f'<img src="data:image/png;base64,{logo_b64}" style="height: 44px; object-fit: contain; margin-right: 6px; vertical-align: middle;">' if logo_b64 else ''

    # High-Visibility Header Banner (Zero dark-blue box obscurity)
    hero_html = f"""<div style="background-color: {card_bg}; border-radius: 14px; padding: 30px 36px; border: 1.5px solid {card_border}; margin-bottom: 24px; box-shadow: 0 2px 8px rgba(0,0,0,0.04);">
<div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 20px;">
<div>
<div style="display: flex; align-items: center; gap: 12px; margin-bottom: 8px;">
{hero_logo_tag}
<span style="font-size: 34px; font-weight: 900; letter-spacing: -0.5px; color: #059669;">CLIC</span>
<span style="background: rgba(16,185,129,0.15); border: 1px solid rgba(16,185,129,0.35); color: #059669; font-size: 12.5px; font-weight: 800; padding: 3px 12px; border-radius: 20px;">CCTS Intelligence OS</span>
</div>
<div style="font-size: 22px; font-weight: 800; color: {txt_main};">
Climactio Intelligence for CCTS (Carbon Credit Trading Scheme)
</div>
</div>
<div style="text-align: right;">
<div style="font-size: 11.5px; font-weight: 700; color: {txt_sub}; text-transform: uppercase; letter-spacing: 0.8px;">DEVELOPED & OPERATED BY</div>
<div style="font-size: 16px; font-weight: 800; color: {txt_main}; margin-top: 3px;">Climactio Services Private Limited</div>
<div style="font-size: 12.5px; color: #059669; font-weight: 700; margin-top: 4px;">● Climactio Platform Operational</div>
</div>
</div>
</div>"""
    st.markdown(hero_html, unsafe_allow_html=True)

    if portal_view == "menu":
        st.markdown("### 🔐 Select Access Portal")
        st.write("Choose your authorized portal to proceed:")

        col_opt1, col_opt2 = st.columns(2, gap="large")

        # Administrative Login on LEFT (col_opt1)
        with col_opt1:
            admin_box_html = f"""<div style="background-color: {card_bg}; border-radius: 12px; padding: 24px; border: 1.5px solid {card_border}; min-height: 190px; display: flex; flex-direction: column; justify-content: space-between;">
<div>
<div style="display: flex; align-items: center; gap: 10px; margin-bottom: 10px;">
<span style="font-size: 26px;">🔐</span>
<div>
<div style="font-size: 19px; font-weight: 800; color: {txt_main};">Administrative Login</div>
<div style="font-size: 12.5px; color: {txt_sub};">Climactio Administrative & Analytical Team</div>
</div>
</div>
<div style="font-size: 13.5px; color: {txt_sub}; line-height: 1.5;">
Central administration portal for Climactio team to oversee national registry facilities, run market double auctions, and forecast multi-year trajectories.
</div>
</div>
</div>"""
            st.markdown(admin_box_html, unsafe_allow_html=True)
            if st.button("Proceed to Administrative Login →", type="primary", use_container_width=True, key="btn_choose_admin"):
                st.session_state["portal_selection_view"] = "admin"
                st.rerun()

        # Client Specific Login on RIGHT (col_opt2)
        with col_opt2:
            corp_box_html = f"""<div style="background-color: {card_bg}; border-radius: 12px; padding: 24px; border: 1.5px solid {card_border}; min-height: 190px; display: flex; flex-direction: column; justify-content: space-between;">
<div>
<div style="display: flex; align-items: center; gap: 10px; margin-bottom: 10px;">
<span style="font-size: 26px;">🏢</span>
<div>
<div style="font-size: 19px; font-weight: 800; color: {txt_main};">Client Specific Login</div>
<div style="font-size: 12.5px; color: {txt_sub};">Obligated Entity Compliance Suite (Designated Consumers)</div>
</div>
</div>
<div style="font-size: 13.5px; color: {txt_sub}; line-height: 1.5;">
Access plant-specific baseline data, evaluate internal MACC decarbonisation investments, and submit sealed single-price double auction orders.
</div>
</div>
</div>"""
            st.markdown(corp_box_html, unsafe_allow_html=True)
            if st.button("Proceed to Client Specific Login →", type="primary", use_container_width=True, key="btn_choose_client"):
                st.session_state["portal_selection_view"] = "client"
                st.rerun()

    elif portal_view == "client":
        if st.button("← Back to Portal Selection", key="btn_back_to_menu_client", type="secondary"):
            st.session_state["portal_selection_view"] = "menu"
            st.rerun()

        _, c_form, _ = st.columns([1, 2, 1])
        with c_form:
            st.markdown(f"""<div style="background-color: {card_bg}; border-radius: 12px; padding: 20px 24px; border: 1.5px solid {card_border}; margin-bottom: 16px;">
<div style="font-size: 20px; font-weight: 800; color: {txt_main};">🏢 Client Specific Login</div>
<div style="font-size: 13px; color: {txt_sub}; margin-top: 2px;">Obligated Entity Designated Consumer Portal</div>
</div>""", unsafe_allow_html=True)

            with st.form("form_client_login_specific"):
                sel_comp = st.selectbox("Select Obligated Entity (Company)", company_options_final, key="corp_company_select_box", help="Select your registered corporate entity.")
                user_email = st.text_input("Work Email Address", value=f"compliance@{sel_comp.lower().replace(' ', '')}.in", key="corp_user_email", help="Authorized corporate compliance email.")
                comp_pwd = st.text_input("Access Password", type="password", key="corp_password_box", help="Enterprise password (optional in pilot mode).")
                st.caption("ℹ️ Pilot Access: Password optional for testing.")

                if st.form_submit_button("Log In to Client Portal →", type="primary", use_container_width=True):
                    st.session_state["role"] = "corp"
                    st.session_state["company"] = format_company_name(sel_comp)
                    st.session_state["login_mode"] = "corp"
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

    # Dedicated Regulatory Box (Remains Prominently as Requested)
    render_news_banner()

    # Executive Wavy Textured Green Hero Banner & Grounded Black Ticker
    compliance_yr_curr = st.session_state.get("corp_compliance_yr", 2026)
    render_company_header(comp, compliance_year=compliance_yr_curr)
    corp_ticker_slot = st.empty()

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

    user_ov = st.session_state["corp_overrides"]
    macc_ov = st.session_state["corp_macc_overrides"]
    macc_cost_ov = st.session_state["corp_macc_cost_overrides"]
    macc_tbl_state = st.session_state["corp_macc_table_state"]
    auction_bid_ov = st.session_state["corp_auction_overrides"]


    # --- Sidebar Controls ---
    st.sidebar.header("⚙️ Macro Policy & Market Levers")
    compliance_yr = st.sidebar.selectbox("Compliance Year", COMPLIANCE_YEARS, index=0, key="corp_compliance_yr")

    ov_storage_key = f"corp_overrides_{compliance_yr}"
    if ov_storage_key not in st.session_state:
        st.session_state[ov_storage_key] = {}
    user_ov = st.session_state[ov_storage_key]

    grid_ver_key = f"corp_grid_ver_{comp}_{compliance_yr}"
    if grid_ver_key not in st.session_state:
        st.session_state[grid_ver_key] = 0

    # Snapshot dataframe for st.data_editor (only refreshed when grid_ver bumps)
    grid_snap_key = f"corp_grid_snap_{comp}_{compliance_yr}_{st.session_state[grid_ver_key]}"

    # Ingest pending table editor edits immediately
    corp_ed_key = f"corp_inline_editor_{comp}_{compliance_yr}_{st.session_state[grid_ver_key]}"
    if corp_ed_key in st.session_state:
        c_ed_state = st.session_state[corp_ed_key]
        if isinstance(c_ed_state, dict) and "edited_rows" in c_ed_state and c_ed_state["edited_rows"]:
            for r_i_raw, chgs in c_ed_state["edited_rows"].items():
                r_i = int(r_i_raw)
                if 0 <= r_i < len(my_indices):
                    r_idx = my_indices[r_i]
                    r_reg = str(all_plants.loc[r_idx, "Reg_Number"])
                    if r_reg not in user_ov:
                        user_ov[r_reg] = {}
                    for col_k, val in chgs.items():
                        if col_k in ("Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI"):
                            user_ov[r_reg][col_k] = float(val) if val is not None else 0.0
                    if "Verified_Emissions_tCO2" in chgs and chgs["Verified_Emissions_tCO2"] is not None:
                        ver_em = float(chgs["Verified_Emissions_tCO2"])
                        cur_prod_v = float(user_ov[r_reg].get("Actual_Production", all_plants.loc[r_idx, "Actual_Production"]) or 0.0)
                        if cur_prod_v > 0 and ver_em >= 0:
                            ver_gei = ver_em / cur_prod_v
                            user_ov[r_reg]["Mode_GEI"] = ver_gei
                            user_ov[r_reg]["Min_GEI"] = ver_gei
                            user_ov[r_reg]["Max_GEI"] = ver_gei
                    elif "Mode_GEI" in chgs:
                        m_val = float(chgs["Mode_GEI"]) if chgs["Mode_GEI"] is not None else 0.0
                        if "Min_GEI" not in chgs:
                            user_ov[r_reg]["Min_GEI"] = m_val * 0.98 if m_val > 0 else 0.0
                        if "Max_GEI" not in chgs:
                            user_ov[r_reg]["Max_GEI"] = m_val * 1.02 if m_val > 0 else 0.0
            st.session_state[ov_storage_key] = user_ov

    banking_carry_pct = st.sidebar.slider("Banking Carry-Forward %", 0, 100, 0, step=5, key="corp_banking_slider", help="Percentage of surplus CCCs carried forward into future compliance cycles or used to cover deficits.")
    cuf_shock_val = st.sidebar.slider("Sector CUF Shock (%)", -20, 20, 0, step=1, key="corp_cuf_shock_slider", help="Capacity Utilisation Factor shock applied to plant production volumes to stress-test capacity swings and fuel shortages.")

    st.sidebar.divider()
    st.sidebar.subheader("Price Discovery Grid")
    corp_price_floor = st.sidebar.number_input("Floor Price (₹/CCC)", min_value=100, max_value=5000, value=DEFAULT_PRICE_FLOOR, step=25, key="corp_pfloor", help="Statutory minimum reserve price below which no CCC trade can clear in the power exchange auction.")
    corp_price_cap = st.sidebar.number_input("Cap Price (₹/CCC)", min_value=100, max_value=5000, value=DEFAULT_PRICE_CAP, step=25, key="corp_pcap", help="Statutory maximum safety ceiling price above which bids are rejected or capped to prevent market squeeze.")
    corp_engine = st.sidebar.selectbox(
        "Price Clearing Engine",
        [ENGINE_RANDOM, ENGINE_MACC],
        index=0,
        key="corp_engine_sel",
        help="Select algorithmic auction matching mechanism:\n\n• Random Tick Clearing: Empirical double-auction order matching randomized across discrete ticks between floor and cap.\n\n• MACC-Anchored Rational Bidding: Bidders cap their willingness-to-pay at their internal marginal abatement cost (MAC)."
    )

    st.sidebar.divider()
    is_future_yr = (compliance_yr > 2026)
    with st.sidebar.expander(f"🏭 Quick-Tweak Plant Inputs ({len(my_indices)} facilities)", expanded=False):
        plant_options = {i: f"{all_plants.loc[i].get('Plant', f'Plant {i}')[:32]} ({all_plants.loc[i].get('Reg_Number', '')})" for i in my_indices}
        chosen_idx = st.selectbox(
            "Select Installation to Tweak",
            options=my_indices,
            format_func=lambda i: plant_options[i],
            key=f"sb_chosen_plant_{compliance_yr}",
            help="Choose an installation to tweak its operational output or emissions intensity."
        )

        idx = chosen_idx
        plant_row = all_plants.loc[idx]
        reg_id = str(plant_row.get("Reg_Number", f"Reg_{idx}"))
        plant_name = str(plant_row.get("Plant", reg_id))

        if is_future_yr and reg_id not in user_ov:
            cur_bgei = cur_tgei = cur_bprod = cur_aprod = cur_agei = 0.0
        else:
            cur_bgei = float(user_ov.get(reg_id, {}).get("Baseline_GEI", plant_row["Baseline_GEI"]))
            cur_tgei = float(user_ov.get(reg_id, {}).get("Target_GEI", plant_row["Target_GEI"]))
            cur_bprod = float(user_ov.get(reg_id, {}).get("Base_Production", plant_row["Base_Production"]))
            cur_aprod = float(user_ov.get(reg_id, {}).get("Actual_Production", plant_row["Actual_Production"]))
            cur_agei = float(user_ov.get(reg_id, {}).get("Mode_GEI", plant_row.get("Mode_GEI", cur_tgei)))

        # Only initialize sidebar widget values once per (company, year, plant, grid_ver) so user edits NEVER revert!
        sb_sync_key = f"sb_init_{comp}_{compliance_yr}_{idx}_{st.session_state[grid_ver_key]}"
        k_aprod = f"sb_aprod_{compliance_yr}_{idx}"
        k_agei = f"sb_agei_{compliance_yr}_{idx}"
        k_tgei = f"sb_tgei_{compliance_yr}_{idx}"
        k_bgei = f"sb_bgei_{compliance_yr}_{idx}"
        k_bprod = f"sb_bprod_{compliance_yr}_{idx}"

        if sb_sync_key not in st.session_state:
            st.session_state[k_aprod] = cur_aprod
            st.session_state[k_agei] = cur_agei
            st.session_state[k_tgei] = cur_tgei
            st.session_state[k_bgei] = cur_bgei
            st.session_state[k_bprod] = cur_bprod
            st.session_state[sb_sync_key] = True

        st.caption(f"Reg ID: **{reg_id}** • {plant_name}")
        sb_aprod = st.number_input(f"Achieved Output {compliance_yr} (t)", min_value=0.0, step=1.0, key=k_aprod, format="%.0f", help="Plant annual production output in tonnes")
        sb_agei = st.number_input(f"Achieved Intensity {compliance_yr} (GEI)", min_value=0.0, step=0.001, key=k_agei, format="%.4f", help="Achieved GHG emissions intensity (tCO2/t)")
        sb_tgei = st.number_input(f"Target Intensity {compliance_yr} (GEI)", min_value=0.0, step=0.001, key=k_tgei, format="%.4f", help="Statutory compliance target GHG intensity")
        sb_bgei = st.number_input("Baseline Intensity (Fixed) (GEI)", min_value=0.0, step=0.001, key=k_bgei, format="%.4f", disabled=True)
        sb_bprod = st.number_input("Baseline Output (Fixed) (t)", min_value=0.0, step=1.0, key=k_bprod, format="%.0f", disabled=True)

        if st.button("✅ Apply Sidebar Plant Changes", key=f"sb_apply_{compliance_yr}_{idx}", use_container_width=True):
            if reg_id not in user_ov: user_ov[reg_id] = {}
            user_ov[reg_id]["Actual_Production"] = float(sb_aprod)
            user_ov[reg_id]["Mode_GEI"] = float(sb_agei)
            user_ov[reg_id]["Min_GEI"] = float(sb_agei) * 0.98 if sb_agei > 0 else 0.0
            user_ov[reg_id]["Max_GEI"] = float(sb_agei) * 1.02 if sb_agei > 0 else 0.0
            user_ov[reg_id]["Target_GEI"] = float(sb_tgei)
            user_ov[reg_id]["Baseline_GEI"] = float(sb_bgei)
            user_ov[reg_id]["Base_Production"] = float(sb_bprod)
            st.session_state[ov_storage_key] = user_ov
            st.session_state[grid_ver_key] += 1
            st.rerun()

        if st.sidebar.button(f"🔄 Reset {compliance_yr} Inputs to Master", type="secondary", key="reset_all_ov"):
            st.session_state[ov_storage_key] = {}
            st.session_state[grid_ver_key] += 1
            st.rerun()

    sim_market_df = all_plants.copy()
    blank_cols_corp = ["Baseline_GEI", "Target_GEI", "Base_Production", "Actual_Production", "Min_GEI", "Mode_GEI", "Max_GEI"]
    if is_future_yr:
        for idx in range(len(sim_market_df)):
            reg_id = str(sim_market_df.loc[idx, "Reg_Number"])
            if reg_id in user_ov:
                for k, val in user_ov[reg_id].items():
                    if k in sim_market_df.columns:
                        sim_market_df.at[idx, k] = val
            else:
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

    my_base_plants = sim_market_df.loc[my_indices].copy()
    sim_market_df = apply_sidebar_adjustments(sim_market_df, compliance_yr, banking_carry_pct, cuf_shock_val)
    my_active_plants = sim_market_df.loc[my_indices].copy()

    # Quantitative Simulation & Market Settlement Deck
    st.markdown("""<div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px;">
        <span style="font-size: 12px; font-weight: 800; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.8px;">⚡ Quantitative Simulation & Market Settlement Deck (Live Auto-Sync Enabled)</span>
        <span style="font-size: 11.5px; color: #10b981; font-weight: 700;">● Monte Carlo + Auction Engines Synchronized</span>
    </div>""", unsafe_allow_html=True)
    col_sim1, col_sim2, col_sim3 = st.columns([1.1, 1.1, 1.4])
    with col_sim1:
        run_sim1 = st.button("⚡ Stochastic PERT Engine (10k Draws)", type="secondary", use_container_width=True, key="corp_central_sim1_btn", help="Simulates 10,000 stochastic PERT Monte Carlo draws across all facilities.")
    with col_sim2:
        run_sim2 = st.button("⚖️ Double-Auction Clearance (5k Runs)", type="secondary", use_container_width=True, key="corp_central_sim2_btn", help="Simulates 5,000 sealed double-auction sessions across power exchanges.")
    with col_sim3:
        run_both = st.button("🚀 Execute Full Market Settlement", type="primary", use_container_width=True, key="corp_central_both_btn", help="Synchronously runs 10k Monte Carlo, double-auction clearing, MACC abatement decisions, and financial provisioning.")

    sim1_sig = (comp, int(compliance_yr), float(cuf_shock_val), json.dumps(user_ov, sort_keys=True, default=str))
    sim2_sig = (sim1_sig, float(banking_carry_pct), float(corp_price_floor), float(corp_price_cap), str(corp_engine), json.dumps(macc_ov, sort_keys=True, default=str), json.dumps(auction_bid_ov, sort_keys=True, default=str))

    need_sim1 = run_sim1 or run_both or (_ss("corp_full_res_df") is None) or (_ss("corp_sim1_sig") != sim1_sig)
    need_sim2 = run_sim2 or run_both or (_ss("corp_price_summary") is None) or (_ss("corp_sim2_sig") != sim2_sig)

    if need_sim1:
        with st.spinner(f"⚡ Simulating 10,000 Monte Carlo draws (Year {compliance_yr}, Shock {cuf_shock_val}%)…"):
            full_res_df, full_summary, _balances = _cached_run_ccc_mc(sim_market_df, N_CCC_SIM, SEED)
        my_regs = set(my_active_plants["Reg_Number"].astype(str))
        corp_my_res = full_res_df[full_res_df["Reg_Number"].astype(str).isin(my_regs)].copy()
        corp_my_summary = {
            "n_plants": len(corp_my_res),
            "total_gross_demand": float(corp_my_res["Expected_Purchases_Demand"].sum()),
            "total_gross_supply": float(corp_my_res["Expected_Credits_Surplus"].sum()),
            "total_mean_net": float(corp_my_res["Mean_Net_Position_CCC"].sum()),
        }
        st.session_state["corp_full_res_df"] = full_res_df
        st.session_state["corp_full_summary"] = full_summary
        st.session_state["corp_my_res"] = corp_my_res
        st.session_state["corp_my_summary"] = corp_my_summary
        st.session_state["corp_sim1_sig"] = sim1_sig
        if run_sim1 or run_both:
            st.success(f"✅ Demand & Supply Complete: {len(corp_my_res)} plants | Demand: {corp_my_summary['total_gross_demand']:,.0f} CCC | Supply: {corp_my_summary['total_gross_supply']:,.0f} CCC")

    if need_sim2:
        full_res_df = _ss("corp_full_res_df")
        bank_factor = max(0.0, 1.0 - float(banking_carry_pct) / 100.0)
        demand_vols = full_res_df["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
        surplus_vols = full_res_df["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * bank_factor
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
        st.session_state["corp_price_summary"] = corp_price_summary
        st.session_state["corp_price_tick_df"] = corp_price_tick_df
        st.session_state["corp_session_df"] = corp_session_df
        st.session_state["corp_curves_df"] = corp_curves_df
        st.session_state["corp_sim_mcps"] = corp_sim_mcps
        st.session_state["corp_sim2_sig"] = sim2_sig
        if run_sim2 or run_both:
            st.success(f"✅ Price Discovery Complete: Expected Price = ₹{corp_price_summary['expected_mcp']:.0f}/CCC | 90% Safe Budget Cap = ₹{corp_price_summary['p90']:.0f}/CCC")

    corp_full_res_df = _ss("corp_full_res_df")
    corp_full_summary = _ss("corp_full_summary")
    corp_my_res = _ss("corp_my_res")
    corp_my_summary = _ss("corp_my_summary")
    corp_price_summary = _ss("corp_price_summary")
    corp_price_tick_df = _ss("corp_price_tick_df")
    corp_curves_df = _ss("corp_curves_df")
    corp_sim_mcps = _ss("corp_sim_mcps")

    with corp_ticker_slot.container():
        render_market_ticker_strip(comp_name=comp, compliance_year=compliance_yr)

    # Unified Post-MACC Effective Exposure (Single Source of Truth with P10–P90 Ranges)
    corp_effective_res = corp_my_res.copy() if corp_my_res is not None else None
    if corp_effective_res is not None and not corp_effective_res.empty:
        eff_dem, eff_sup, eff_macc, eff_macc_c, eff_p10, eff_p90 = [], [], [], [], [], []
        for _, _er in corp_effective_res.iterrows():
            _rid = str(_er["Reg_Number"])
            _ab = float(macc_ov.get(_rid, 0.0) or 0.0)
            _abc = float(macc_cost_ov.get(_rid, 0.0) or 0.0)
            _d0 = float(_er["Expected_Purchases_Demand"] or 0.0)
            _s0 = float(_er["Expected_Credits_Surplus"] or 0.0)
            _p10_0 = float(_er.get("P10_Net_Position", _s0 - _d0) or 0.0)
            _p90_0 = float(_er.get("P90_Net_Position", _s0 - _d0) or 0.0)
            if _ab > 0:
                if _d0 > 0:
                    _rem = _d0 - _ab
                    _d1, _s1 = (_rem, _s0) if _rem >= 0 else (0.0, _s0 + abs(_rem))
                else:
                    _d1, _s1 = 0.0, _s0 + _ab
            else:
                _d1, _s1 = _d0, _s0
            eff_dem.append(_d1); eff_sup.append(_s1); eff_macc.append(_ab); eff_macc_c.append(_abc)
            eff_p10.append(_p10_0 + _ab); eff_p90.append(_p90_0 + _ab)
        corp_effective_res["MACC_Abated_tCO2"] = eff_macc
        corp_effective_res["MACC_Cost_INR"] = eff_macc_c
        corp_effective_res["Expected_Purchases_Demand"] = eff_dem
        corp_effective_res["Expected_Credits_Surplus"] = eff_sup
        corp_effective_res["P10_Net_Position"] = eff_p10
        corp_effective_res["P90_Net_Position"] = eff_p90
        corp_effective_res["Mean_Net_Position_CCC"] = corp_effective_res["Expected_Credits_Surplus"] - corp_effective_res["Expected_Purchases_Demand"]
        corp_effective_summary = {
            "n_plants": len(corp_effective_res),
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

    # Guided 5-Step Workflow Stepper
    has_macc_lock = len(macc_ov) > 0
    has_intake = len(glob.glob(os.path.join(CONFIG_DIR, "intake_submissions", f"intake_{''.join(ch if ch.isalnum() else '_' for ch in str(comp))}*.json"))) > 0
    stepper_html = f"""<div style="display: grid; grid-template-columns: repeat(5, 1fr); gap: 8px; margin: 10px 0 12px 0;">
<div style="background:#ecfdf5; border:1px solid #a7f3d0; border-radius:8px; padding:7px 10px;">
<div style="font-size:10px; font-weight:800; color:#047857;">STEP 1 • VERIFY</div>
<div style="font-size:12px; font-weight:700; color:#0f172a;">✓ Plant & Verified Inputs</div>
</div>
<div style="background:{'#ecfdf5' if has_macc_lock else '#f8fafc'}; border:1px solid {'#a7f3d0' if has_macc_lock else '#e2e8f0'}; border-radius:8px; padding:7px 10px;">
<div style="font-size:10px; font-weight:800; color:{'#047857' if has_macc_lock else '#475569'};">STEP 2 • ENGINEER</div>
<div style="font-size:12px; font-weight:700; color:#0f172a;">{'✓' if has_macc_lock else '→'} MACC & 2030 Roadmap</div>
</div>
<div style="background:#ecfdf5; border:1px solid #a7f3d0; border-radius:8px; padding:7px 10px;">
<div style="font-size:10px; font-weight:800; color:#047857;">STEP 3 • SIMULATE</div>
<div style="font-size:12px; font-weight:700; color:#0f172a;">✓ 10k MC & Price Discovery</div>
</div>
<div style="background:#ecfdf5; border:1px solid #a7f3d0; border-radius:8px; padding:7px 10px;">
<div style="font-size:10px; font-weight:800; color:#047857;">STEP 4 • TRADE & EXPORT</div>
<div style="font-size:12px; font-weight:700; color:#0f172a;">✓ Market & CBAM Shield</div>
</div>
<div style="background:{'#ecfdf5' if has_intake else '#f8fafc'}; border:1px solid {'#a7f3d0' if has_intake else '#e2e8f0'}; border-radius:8px; padding:7px 10px;">
<div style="font-size:10px; font-weight:800; color:{'#047857' if has_intake else '#475569'};">STEP 5 • BOARD DOSSIER</div>
<div style="font-size:12px; font-weight:700; color:#0f172a;">→ Advisory PDF & Intake</div>
</div>
</div>"""
    st.markdown(stepper_html, unsafe_allow_html=True)

    # Persistent View Mode + Pill Navigation (Client Focus View simplifies to 6 core tabs; Full Suite keeps all 11)
    NAV_TABS = [
        "🏠 0. Executive Summary",
        "📊 1. Plant Profile & Inputs",
        "🏭 2. MACC Abatement Studio",
        "🌱 3. 2030 Decarb Roadmap",
        "⚡ 4. CCC Monte Carlo",
        "💰 5. Price Discovery & Exposure",
        "📈 6. Market & Sector Analytics",
        "🌍 7. CBAM Shield",
        "📄 8. Commercial Advisory Report",
        "📋 9. Multi-Year Data Intake",
        "❓ 10. Knowledge Base & FAQs"
    ]
    CLIENT_FOCUS_TABS = [
        NAV_TABS[0],
        NAV_TABS[1],
        NAV_TABS[2],
        NAV_TABS[3],
        NAV_TABS[5],
        NAV_TABS[8],
    ]
    if "corp_view_mode" not in st.session_state:
        st.session_state["corp_view_mode"] = "🎯 Client Focus View (6 Core Tabs)"
    view_mode = st.radio(
        "Workspace View",
        ["🎯 Client Focus View (6 Core Tabs)", "🔬 Full Analytics Suite (All 11 Tabs)"],
        horizontal=True,
        label_visibility="collapsed",
        key="corp_view_mode"
    )
    VISIBLE_TABS = CLIENT_FOCUS_TABS if str(view_mode).startswith("🎯") else NAV_TABS
    if "corp_active_tab" not in st.session_state or st.session_state["corp_active_tab"] not in VISIBLE_TABS:
        st.session_state["corp_active_tab"] = VISIBLE_TABS[0]
    active_tab = st.radio(
        "Workspace Navigation",
        VISIBLE_TABS,
        horizontal=True,
        label_visibility="collapsed",
        key="corp_active_tab"
    )

    # Shared Executive Summary / Advisory Audit Snapshot (100% synced across Tab 0, Tab 5, Tab 8, and PDF!)
    def _build_exec_audit_df():
        _emcp_s = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
        _p10_mcp_s = float(corp_price_summary.get("p10", _emcp_s)) if corp_price_summary else _emcp_s
        _p90_mcp_s = float(corp_price_summary.get("p90", _emcp_s)) if corp_price_summary else _emcp_s
        if corp_effective_res is None or corp_effective_res.empty:
            return pd.DataFrame()
        _df_ex = corp_effective_res[[
            "Reg_Number", "Plant", "Sector", "Baseline_GEI", "Target_GEI", "Mode_GEI",
            "Actual_Production", "MACC_Abated_tCO2", "MACC_Cost_INR",
            "Expected_Purchases_Demand", "Expected_Credits_Surplus", "Mean_Net_Position_CCC",
            "P10_Net_Position", "P90_Net_Position"
        ]].copy()
        _df_ex["Variance_vs_Target_Pct"] = np.where(
            _df_ex["Target_GEI"].fillna(0) > 0,
            ((_df_ex["Mode_GEI"].fillna(0) - _df_ex["Target_GEI"].fillna(0)) / _df_ex["Target_GEI"].fillna(1)) * 100.0,
            0.0,
        )
        _df_ex["Market_Cost_INR"] = _df_ex["Expected_Purchases_Demand"] * _emcp_s
        _df_ex["Surplus_Rev_INR"] = _df_ex["Expected_Credits_Surplus"] * _emcp_s
        _df_ex["Net_Cashflow_INR"] = _df_ex["Surplus_Rev_INR"] - _df_ex["Market_Cost_INR"]
        _df_ex["Total_Cashflow_Expected_INR"] = _df_ex["Net_Cashflow_INR"] - _df_ex["MACC_Cost_INR"].fillna(0.0)
        # Combined volume (P10..P90 Net CCC) x price (P10..P90 MCP) minus MACC CapEx/OpEx
        _c_p10_p10 = _df_ex["P10_Net_Position"] * _p10_mcp_s - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _c_p10_p90 = _df_ex["P10_Net_Position"] * _p90_mcp_s - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _c_p90_p10 = _df_ex["P90_Net_Position"] * _p10_mcp_s - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _c_p90_p90 = _df_ex["P90_Net_Position"] * _p90_mcp_s - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _df_ex["Total_Cashflow_Low_INR"] = np.minimum(np.minimum(_c_p10_p10, _c_p10_p90), np.minimum(_c_p90_p10, _c_p90_p90))
        _df_ex["Total_Cashflow_High_INR"] = np.maximum(np.maximum(_c_p10_p10, _c_p10_p90), np.maximum(_c_p90_p10, _c_p90_p90))
        _df_ex["Cashflow_P10_Price_INR"] = _df_ex["Mean_Net_Position_CCC"] * _p10_mcp_s - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _df_ex["Cashflow_P90_Price_INR"] = _df_ex["Mean_Net_Position_CCC"] * _p90_mcp_s - _df_ex["MACC_Cost_INR"].fillna(0.0)
        _df_ex["CCC_Range_Str"] = [f"{p10:+,.0f} to {p90:+,.0f}" for p10, p90 in zip(_df_ex["P10_Net_Position"], _df_ex["P90_Net_Position"])]
        _df_ex["Cashflow_Range_Str"] = [f"₹{lo/1e7:+,.2f} to ₹{hi/1e7:+,.2f} Cr" for lo, hi in zip(_df_ex["Total_Cashflow_Low_INR"], _df_ex["Total_Cashflow_High_INR"])]
        _df_ex["Statutory_Penalty_INR"] = _df_ex["Expected_Purchases_Demand"] * _emcp_s * 2.0
        return _df_ex

    # =========================================================================
    # TAB 0: Executive Summary Dashboard (Client-First: Intensity Check + CCC & Cashflow Ranges)
    # =========================================================================
    if active_tab == NAV_TABS[0]:
        st.markdown(f"### 🏠 Client Executive Command Summary — {comp} (Cycle {compliance_yr})")
        st.caption("Focused on the three boardroom essentials: (1) Are our GEI & Production numbers aligned with yours? (2) Corporate & Plant CCC Demand/Supply Ranges, and (3) Corporate & Plant Financial Exposure & Cashflow Ranges.")

        _emcp = float(corp_price_summary["expected_mcp"])
        _p10_px = float(corp_price_summary.get("p10", _emcp))
        _p50 = float(corp_price_summary["p50"])
        _p90 = float(corp_price_summary["p90"])
        _raw_dem = float(corp_effective_summary.get("raw_gross_demand", corp_effective_summary["total_gross_demand"]))
        _dem = float(corp_effective_summary["total_gross_demand"])
        _sup = float(corp_effective_summary["total_gross_supply"])
        _net = float(corp_effective_summary["total_mean_net"])
        _p10_net_tot = float(corp_effective_summary.get("total_p10_net", _net))
        _p90_net_tot = float(corp_effective_summary.get("total_p90_net", _net))
        _macc_ab_tot = float(corp_effective_summary.get("total_macc_abated", 0.0) or 0.0)
        _macc_cost_tot = float(corp_effective_summary.get("total_macc_cost", 0.0) or 0.0)
        _outlay = _dem * _emcp
        _rev = _sup * _emcp
        _p90_outlay = _dem * _p90
        _cap_outlay = _dem * float(corp_price_cap)
        _penalty = _dem * _emcp * 2.0
        _mkt_net_cf = _rev - _outlay
        _tot_cf_exp = _mkt_net_cf - _macc_cost_tot

        _ex_tbl = _build_exec_audit_df()
        _cf_low_tot = float(_ex_tbl["Total_Cashflow_Low_INR"].sum()) if not _ex_tbl.empty else _tot_cf_exp
        _cf_high_tot = float(_ex_tbl["Total_Cashflow_High_INR"].sum()) if not _ex_tbl.empty else _tot_cf_exp
        _cf_p10px_tot = float(_ex_tbl["Cashflow_P10_Price_INR"].sum()) if not _ex_tbl.empty else _tot_cf_exp
        _cf_p90px_tot = float(_ex_tbl["Cashflow_P90_Price_INR"].sum()) if not _ex_tbl.empty else _tot_cf_exp
        _cf_px_lo = min(_cf_p10px_tot, _cf_p90px_tot)
        _cf_px_hi = max(_cf_p10px_tot, _cf_p90px_tot)

        # A. Calibration Check: Projected vs Target GEI & Production
        _tot_prod = float(corp_effective_res["Actual_Production"].fillna(0).sum()) if corp_effective_res is not None else 0.0
        _w_tgt_gei = float((corp_effective_res["Target_GEI"].fillna(0) * corp_effective_res["Actual_Production"].fillna(0)).sum() / _tot_prod) if _tot_prod > 0 else 0.0
        _w_mod_gei = float((corp_effective_res["Mode_GEI"].fillna(0) * corp_effective_res["Actual_Production"].fillna(0)).sum() / _tot_prod) if _tot_prod > 0 else 0.0
        _w_var_pct = ((_w_mod_gei - _w_tgt_gei) / _w_tgt_gei * 100.0) if _w_tgt_gei > 0 else 0.0
        _n_surplus = int((corp_effective_res["Mean_Net_Position_CCC"] >= 0).sum()) if corp_effective_res is not None else 0
        _n_deficit = int((corp_effective_res["Mean_Net_Position_CCC"] < 0).sum()) if corp_effective_res is not None else 0

        st.markdown("#### 1️⃣ Calibration Check: Projected Intensity (GEI) & Production Alignment")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Weighted Target GEI (BEE)", f"{_w_tgt_gei:.4f} tCO₂/t", f"{len(corp_effective_res)} installations")
        c2.metric("CLIC Projected / Actual GEI", f"{_w_mod_gei:.4f} tCO₂/t", f"{_w_var_pct:+.2f}% vs Target", delta_color="inverse" if _w_var_pct > 0 else "normal")
        c3.metric("Portfolio Output Volume", f"{_tot_prod/1e6:,.2f} Mt", f"{_tot_prod:,.0f} tonnes/yr")
        c4.metric("Facility Split (Post-MACC)", f"{_n_surplus} Surplus / {_n_deficit} Deficit", "Edit plant actuals in Tab 1 anytime")

        st.markdown("#### 2️⃣ Corporate CCC Range (Demand & Supply) & Financial Exposure Range")
        e1, e2, e3, e4, e5 = st.columns(5)
        e1.metric(
            "Corporate Net CCC Range (P10 ↔ P90)",
            f"{_net:+,.0f} CCC",
            f"Range: {_p10_net_tot:+,.0f} to {_p90_net_tot:+,.0f} CCC"
        )
        e2.metric(
            "Demand & Supply Breakdown",
            f"Buy {_dem:,.0f} | Sell {_sup:,.0f}",
            f"MACC Abated: {_macc_ab_tot:,.0f} tCO₂ (Pre-MACC Buy: {_raw_dem:,.0f})"
        )
        e3.metric(
            "MCP Clearing Range (P10 ↔ P90)",
            f"₹{_emcp:,.0f}/CCC",
            f"Band: ₹{_p10_px:,.0f} to ₹{_p90:,.0f} (50/50: ₹{_p50:,.0f})"
        )
        e4.metric(
            "Total Cashflow (Market + MACC)",
            f"₹{_tot_cf_exp/1e7:+,.2f} Cr",
            f"Price Band: ₹{_cf_px_lo/1e7:+,.2f} to ₹{_cf_px_hi/1e7:+,.2f} Cr | Full P10–P90: ₹{_cf_low_tot/1e7:+,.2f} to ₹{_cf_high_tot/1e7:+,.2f} Cr"
        )
        e5.metric(
            "Gross Buy Outlay & 2x Penalty",
            f"₹{_outlay/1e7:,.2f} Cr",
            f"P90 Budget: ₹{_p90_outlay/1e7:,.2f} Cr | Cap: ₹{_cap_outlay/1e7:,.2f} Cr | 2x Pen: ₹{_penalty/1e7:,.2f} Cr",
            delta_color="inverse"
        )

        st.markdown("---")
        ex_c1, ex_c2 = st.columns(2)
        with ex_c1:
            st.markdown("#### 🎯 Executed MACC & Abate-vs-Buy Strategy")
            if _macc_ab_tot > 0:
                _opt_a_cr = (_raw_dem * _emcp) / 1e7
                _opt_b_cr = (_macc_cost_tot + _outlay) / 1e7
                _sav_cr = max(0.0, _opt_a_cr - _opt_b_cr)
                _opt_b_str = f"Net Gain ₹{abs(_opt_b_cr):,.2f} Cr (OpEx Savings)" if _opt_b_cr < 0 else f"₹{_opt_b_cr:,.2f} Cr"
                st.success(
                    f"**EXECUTED HYBRID STRATEGY:** You applied **{_macc_ab_tot:,.0f} tCO₂** of internal MACC abatement across your plants, cutting exchange purchases from **{_raw_dem:,.0f}** to **{_dem:,.0f} CCCs**.\n\n"
                    f"**Option A (100% Market Buy):** ₹{_opt_a_cr:,.2f} Cr vs. **Option B (Your Hybrid):** {_opt_b_str} → **Savings vs 100% Buy: ₹{_sav_cr:,.2f} Cr**"
                )
            elif _dem > 0:
                _comp_sec_sum = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"
                _tot_em_sum = float((my_active_plants["Actual_Production"].fillna(0) * my_active_plants["Baseline_GEI"].fillna(0)).sum())
                _port_macc = compute_plant_macc_table(_comp_sec_sum, _tot_em_sum, macc_data, sector_emissions)
                _opt_abate = abate_vs_buy_decision(_port_macc[_port_macc["Cost_INR_tCO2"] <= _emcp] if not _port_macc.empty else _port_macc, _raw_dem, _emcp)
                if _opt_abate["abated_tco2"] > 0:
                    ab_pct = (_opt_abate["abated_tco2"] / _raw_dem) * 100.0
                    _hyb_tot_cr = (_opt_abate['abatement_cost_inr'] + _opt_abate['purchase_cost_inr']) / 1e7
                    _hyb_disp = f"Net Gain ₹{abs(_hyb_tot_cr):,.2f} Cr" if _hyb_tot_cr < 0 else f"₹{_hyb_tot_cr:,.2f} Cr"
                    st.info(
                        f"**RECOMMENDED HYBRID BENCHMARK (0 tCO₂ Applied Yet):** Go to **Tab 2 (MACC Abatement Studio)** to apply sub-MCP projects (~**{ab_pct:.1f}%**, **{_opt_abate['abated_tco2']:,.0f} tCO₂**) and reduce exchange buying to **{_opt_abate['bought_tco2']:,.0f} CCCs**.\n\n"
                        f"**Option A (100% Buy):** ₹{(_raw_dem*_emcp)/1e7:,.2f} Cr vs. **Option B (Optimal Hybrid):** {_hyb_disp} → **Potential Savings: ₹{_opt_abate['net_savings_inr']/1e7:,.2f} Cr**"
                    )
                else:
                    st.info(f"**RECOMMENDED MARKET BUY:** All internal projects cost above ₹{_emcp:,.0f}/tCO₂; buy **{_dem:,.0f} CCCs** in 35% / 35% / 30% quarterly tranches.")
            else:
                st.success(f"**NET SURPLUS (+{_sup:,.0f} CCCs):** Monetize surplus on PXIL/IEX at ~₹{_emcp:,.0f}/CCC (₹{_rev/1e7:,.2f} Cr revenue) or bank against 2027–30 tightening.")

        with ex_c2:
            st.markdown("#### 🏦 CCC Inventory & Registry Readiness")
            bank_held = _sup * (float(banking_carry_pct) / 100.0)
            mkt_sell = _sup - bank_held
            st.info(
                f"**Active Cycle Ledger ({compliance_yr}):** Earned Surplus: **{_sup:,.0f} CCC** | Banked ({banking_carry_pct}%): **{bank_held:,.0f} CCC** | "
                f"Available to Sell: **{mkt_sell:,.0f} CCC** | Surrender Obligation: **{_dem:,.0f} CCC**.\n\n"
                f"*Phase-2 BEE / Grid-India Registry API sync activates upon statutory exchange launch.*"
            )

        st.markdown("#### 3️⃣ Plant-by-Plant Intensity Calibration, CCC Range & Cashflow Exposure")
        if not _ex_tbl.empty:
            st.dataframe(
                _ex_tbl[[
                    "Reg_Number", "Plant", "Target_GEI", "Mode_GEI", "Variance_vs_Target_Pct",
                    "Actual_Production", "MACC_Abated_tCO2", "Mean_Net_Position_CCC", "CCC_Range_Str",
                    "Expected_Purchases_Demand", "Expected_Credits_Surplus",
                    "Total_Cashflow_Expected_INR", "Cashflow_Range_Str", "Statutory_Penalty_INR"
                ]].rename(columns={
                    "Mode_GEI": "Proj/Actual GEI",
                    "Variance_vs_Target_Pct": "Var vs Target %",
                    "Actual_Production": "Output (t)",
                    "MACC_Abated_tCO2": "MACC Abated (t)",
                    "Mean_Net_Position_CCC": "Expected Net CCC",
                    "CCC_Range_Str": "CCC Range (P10 to P90)",
                    "Expected_Purchases_Demand": "Buy CCCs",
                    "Expected_Credits_Surplus": "Surplus CCCs",
                    "Total_Cashflow_Expected_INR": "Total Cashflow (₹)",
                    "Cashflow_Range_Str": "Cashflow Range (P10 to P90)",
                    "Statutory_Penalty_INR": "2x Penalty Risk (₹)",
                }).style.format({
                    "Target_GEI": "{:.4f}", "Proj/Actual GEI": "{:.4f}", "Var vs Target %": "{:+.2f}%",
                    "Output (t)": "{:,.0f}", "MACC Abated (t)": "{:,.0f}", "Expected Net CCC": "{:+,.0f}",
                    "Buy CCCs": "{:,.0f}", "Surplus CCCs": "{:,.0f}",
                    "Total Cashflow (₹)": "₹{:+,.0f}", "2x Penalty Risk (₹)": "₹{:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

    # =========================================================================
    # TAB 1: Plant Profile, Verified Emissions Entry & Live Grid
    # =========================================================================
    elif active_tab == NAV_TABS[1]:
        st.markdown(f"### 📊 Portfolio Asset Registry — {comp} (Compliance Year: {compliance_yr}) {qmark('Official register of all company installations. Target GEI and Projected/Actual GEI sit side-by-side. Enter Verified Emissions (tCO2) directly above or in the table to lock audited FY26 compliance.')}", unsafe_allow_html=True)
        st.caption("🔒 **Session-Only Sandbox:** Any edits, verified emissions, or 2027–2030 projections live strictly in your current browser session. Master Excel files and base code remain untouched and read-only.")

        # Dedicated Verified Emissions Entry Box + Formula Connection
        with st.expander("📥 Enter Audited Verified Emissions (tCO₂) & See How CCTS Connects Everything", expanded=True):
            st.markdown(
                "**How Verified Emissions Connects to CCTS:**  "
                "`Achieved GEI = Verified Emissions (tCO₂) ÷ Achieved Output (t)`  →  "
                "`Net CCC Balance = (Target GEI − Achieved GEI) × Achieved Output (t)`  "
                "*(Entering verified emissions sets Min = Mode = Max GEI with zero uncertainty for your plant, while keeping 240+ competitors modeled via Monte Carlo.)*"
            )
            vc1, vc2, vc3, vc4 = st.columns([1.8, 1.2, 1.2, 1.0])
            ver_plant_map = {str(r["Reg_Number"]): f"{str(r['Plant'])[:28]} ({r['Reg_Number']})" for _, r in my_base_plants.iterrows()}
            ver_reg = vc1.selectbox("Select Facility", options=list(ver_plant_map.keys()), format_func=lambda k: ver_plant_map[k], key=f"ver_reg_sel_{comp}_{compliance_yr}")
            ver_row = my_base_plants[my_base_plants["Reg_Number"].astype(str) == str(ver_reg)].iloc[0]
            def_prod_v = float(ver_row["Actual_Production"] or 0.0)
            def_em_v = float((ver_row["Mode_GEI"] or 0.0) * def_prod_v)
            in_prod_v = vc2.number_input("Audited Output (tonnes)", min_value=0.0, value=def_prod_v, step=1.0, format="%.0f", key=f"ver_prod_in_{comp}_{compliance_yr}_{ver_reg}_{st.session_state[grid_ver_key]}")
            in_em_v = vc3.number_input("Verified Emissions (tCO₂)", min_value=0.0, value=def_em_v, step=1.0, format="%.0f", key=f"ver_em_in_{comp}_{compliance_yr}_{ver_reg}_{st.session_state[grid_ver_key]}")
            calc_gei_v = (in_em_v / in_prod_v) if in_prod_v > 0 else 0.0
            tgt_gei_v = float(ver_row["Target_GEI"] or 0.0)
            est_ccc_v = (tgt_gei_v - calc_gei_v) * in_prod_v
            vc4.metric("Calculated GEI", f"{calc_gei_v:.4f}", f"{est_ccc_v:+,.0f} CCC vs Target")
            if st.button("✅ Apply Verified Emissions to Plant & Re-Run Simulations", type="primary", key=f"btn_apply_ver_{comp}_{compliance_yr}"):
                if ver_reg not in user_ov:
                    user_ov[ver_reg] = {}
                user_ov[ver_reg]["Actual_Production"] = float(in_prod_v)
                user_ov[ver_reg]["Mode_GEI"] = float(calc_gei_v)
                user_ov[ver_reg]["Min_GEI"] = float(calc_gei_v)
                user_ov[ver_reg]["Max_GEI"] = float(calc_gei_v)
                st.session_state[ov_storage_key] = user_ov
                st.session_state[grid_ver_key] += 1
                st.rerun()

        with st.expander("💡 Live Grid Guidance & Multi-Year Auto-Projection", expanded=False):
            st.markdown("✏️ **Live Grid Editing:** Double-click any editable cell in the table below (`Target GEI`, `Projected / Actual GEI`, `Achieved Output`, or `Verified Emissions`) and press Enter. Your edits persist immediately and update Simulation 1 & 2 automatically.")
            if compliance_yr > 2026:
                st.write(f"📅 **Future Compliance Year {compliance_yr} Active**: Auto-project targets using BEE tightening CAGR or enter custom values.")
                btn_col1, btn_col2 = st.columns([1.5, 3])
                with btn_col1:
                    if st.button(f"✨ Auto-Project {compliance_yr} Trajectory (from 2026)", key=f"btn_proj_tab1_{compliance_yr}", type="secondary"):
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

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Regulated Installations", f"{len(my_active_plants)}")
        k2.metric(f"Achieved Output ({compliance_yr})", f"{tot_aprod:,.0f} t" if tot_aprod > 0 else "0 t (Blank)",
                  delta=f"{((tot_aprod - tot_bprod) / tot_bprod) * 100:+.1f}% vs Base" if (tot_aprod > 0 and tot_bprod > 0) else None)
        k3.metric("Weighted Target GEI", f"{w_tgei:.4f}" if w_tgei > 0 else "0.0000",
                  delta=f"{((w_tgei - w_bgei) / w_bgei) * 100:+.2f}% vs Base" if (w_tgei > 0 and w_bgei > 0) else None)
        k4.metric("Weighted Projected/Actual GEI", f"{w_agei:.4f}" if w_agei > 0 else "0.0000",
                  delta=f"{((w_agei - w_tgei) / w_tgei) * 100:+.2f}% vs Target" if (w_agei > 0 and w_tgei > 0) else None, delta_color="inverse")

        # Keep stable snapshot per grid_ver so inline edits in st.data_editor NEVER revert!
        if grid_snap_key not in st.session_state:
            snap = my_base_plants[[
                "S_No", "Plant", "Reg_Number", "Target_GEI", "Mode_GEI",
                "Actual_Production", "Baseline_GEI", "Min_GEI", "Max_GEI", "Base_Production", "Sector"
            ]].copy()
            snap["Verified_Emissions_tCO2"] = snap["Mode_GEI"].fillna(0) * snap["Actual_Production"].fillna(0)
            snap["Variance_vs_Target_Pct"] = np.where(
                snap["Target_GEI"].fillna(0) > 0,
                ((snap["Mode_GEI"].fillna(0) - snap["Target_GEI"].fillna(0)) / snap["Target_GEI"].fillna(1)) * 100.0,
                0.0,
            )
            st.session_state[grid_snap_key] = snap[[
                "S_No", "Plant", "Reg_Number", "Target_GEI", "Mode_GEI",
                "Variance_vs_Target_Pct", "Actual_Production", "Verified_Emissions_tCO2",
                "Baseline_GEI", "Min_GEI", "Max_GEI", "Base_Production", "Sector"
            ]]
        edit_df = st.session_state[grid_snap_key]

        edited_data = st.data_editor(
            edit_df,
            column_config={
                "S_No": st.column_config.NumberColumn("S.No", disabled=True),
                "Plant": st.column_config.TextColumn("Installation Name / Address", disabled=True),
                "Reg_Number": st.column_config.TextColumn("Registration ID", disabled=True),
                "Target_GEI": st.column_config.NumberColumn(f"Target GEI ({compliance_yr})", format="%.4f", help="Statutory annual compliance target GHG intensity."),
                "Mode_GEI": st.column_config.NumberColumn("Projected / Actual GEI", format="%.4f", help="Side-by-side with Target GEI: expected or verified operational GHG intensity (tCO2/t)."),
                "Variance_vs_Target_Pct": st.column_config.NumberColumn("GEI Gap vs Target", format="%+.2f%%", disabled=True, help="Positive (+) = emitting above target (deficit risk); Negative (-) = cleaner than target (surplus)."),
                "Actual_Production": st.column_config.NumberColumn(f"Achieved Output ({compliance_yr}) (t)", format="%,.0f", step=1, help="Plant annual operational production output in tonnes."),
                "Verified_Emissions_tCO2": st.column_config.NumberColumn("Verified Emissions (tCO₂)", format="%,.0f", step=1, help="Edit to auto-compute Achieved GEI and lock Min=Mode=Max."),
                "Baseline_GEI": st.column_config.NumberColumn("Baseline GEI (Fixed)", format="%.4f", disabled=True),
                "Min_GEI": st.column_config.NumberColumn("Best Case GEI", format="%.4f"),
                "Max_GEI": st.column_config.NumberColumn("Worst Case GEI", format="%.4f"),
                "Base_Production": st.column_config.NumberColumn("Base Output (Fixed)", format="%,.0f", step=1, disabled=True),
                "Sector": st.column_config.TextColumn("Sector", disabled=True),
            },
            use_container_width=True, hide_index=True, key=corp_ed_key
        )

        csv_bytes = edited_data.to_csv(index=False).encode("utf-8")
        st.download_button("⬇️ Export My Plant Data (CSV)", csv_bytes, f"{comp}_installations.csv", "text/csv", key="corp_dl_csv")

    # =========================================================================
    # TAB 2: MACC Abatement Studio (Step 2 - Engineer)
    # =========================================================================
    elif active_tab == NAV_TABS[2]:
        render_tab_guide(
            "Marginal Abatement Cost Curve (MACC) Studio — Abate vs Buy Strategy",
            "Internal Decarbonization vs Carbon Market Credit Procurement • Single Sealed Order Submission",
            """### 🏭 Operational Guide: MACC Abatement Studio
1. **Step 1: Adopt Internal Decarbonisation Levers**: Check technologies costing below Expected Credit Price to generate net savings vs. buying market credits.
2. **Step 2: Review Executive Abate vs. Buy Conclusion**: Compare Option A (100% Market Buy) vs. Option B (Hybrid Abate + Residual Buy).
3. **Step 3: Lock MACC & Sealed Order**: Feeds your engineering reductions straight into Simulation 2 & Tab 3 (2030 Roadmap)."""
        )

        sel_plant_name = st.selectbox("Select Installation for Strategy", sorted(my_active_plants["Plant"].unique()), key="corp_macc_plant_sel")
        plant_sub = my_active_plants[my_active_plants["Plant"] == sel_plant_name].iloc[0]
        sel_reg = str(plant_sub["Reg_Number"])
        sec = plant_sub.get("Sector", "Cement")

        st.markdown(f"#### 📋 Obligated Entity & Installation Strategic Profile ({sec} Sector)")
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
        k1.metric("Sector", sec)
        k2.metric("Plant 2024 Baseline Emissions", f"{base_em:,.0f} tCO₂")
        k3.metric("National Sector Benchmark", f"{sec_mt:.1f} MtCO₂ (CEEW/MoEFCC)")
        k4.metric("Pre-MACC Position", f"-{plant_purch:,.0f} CCC Deficit" if plant_purch > 0 else f"+{plant_cred:,.0f} CCC Surplus")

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
                f"Uncheck/edit any row below or click **📌 Lock MACC** / **⚡ Apply Sub-MCP MACC** to push changes into live Cashflow."
            )

        macc_h1, macc_h2 = st.columns([2.2, 1.3])
        with macc_h1:
            st.markdown(f"#### Step 1: Choose Internal MACC Abatement Levers {qmark('Any checkbox or capacity edits auto-save and feed live into Executive Summary, Simulation 2, Tab 8, and PDF.')}", unsafe_allow_html=True)
            st.caption("Already implemented & exhausted a lever? Uncheck **Adopt Project?** OR set both **Plant Abatement Potential = 0** and **Abatement Cost = 0** so it is excluded from fresh Cashflow.")
        with macc_h2:
            if st.button("⚡ Apply Sub-MCP MACC Across Portfolio", type="secondary", use_container_width=True, key="corp_apply_all_macc_btn"):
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
                        st.session_state["corp_macc_table_state"][_st_k] = _pm_s[["Adopt", "Lever", "Category", "Plant_Abatement_Capacity_tCO2", "Cost_INR_tCO2"]].to_dict("records")
                st.rerun()

        macc_table = compute_plant_macc_table(sec, base_em, macc_data, sector_emissions)
        mcp_display = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
        macc_state_key = f"{comp}_{compliance_yr}_{sel_reg}"
        macc_ver_key = f"corp_macc_ver_{macc_state_key}"
        if macc_ver_key not in st.session_state:
            st.session_state[macc_ver_key] = 0

        if not macc_table.empty:
            dcols = ["Adopt", "Lever", "Category", "Plant_Abatement_Capacity_tCO2", "Cost_INR_tCO2"]
            if macc_state_key in macc_tbl_state and macc_tbl_state[macc_state_key]:
                ms = pd.DataFrame(macc_tbl_state[macc_state_key])
            else:
                ms = macc_table.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy()
                ms["Adopt"] = ms["Cost_INR_tCO2"].fillna(999999) <= mcp_display
            for dc in dcols:
                if dc not in ms.columns: ms[dc] = 0.0

            macc_ed_key = f"corp_macc_ed_{macc_state_key}_{st.session_state[macc_ver_key]}"
            edited_macc = st.data_editor(
                ms[dcols],
                column_config={
                    "Adopt": st.column_config.CheckboxColumn("Adopt Project?", default=False),
                    "Lever": st.column_config.TextColumn("Abatement Technology / Action", disabled=True),
                    "Category": st.column_config.TextColumn("Category", disabled=True),
                    "Plant_Abatement_Capacity_tCO2": st.column_config.NumberColumn("Plant Abatement Potential (tCO₂)", min_value=0.0, format="%,.0f", step=1),
                    "Cost_INR_tCO2": st.column_config.NumberColumn("Abatement Cost (₹/tCO₂)", format="₹%,.0f", step=10),
                },
                use_container_width=True, hide_index=True, key=macc_ed_key
            )

            # Auto-persist any live edits in the MACC grid so Executive Summary, Simulation 2, Tab 8, and PDF stay 100% synced!
            m_ed_state = st.session_state.get(macc_ed_key)
            if isinstance(m_ed_state, dict) and m_ed_state.get("edited_rows"):
                _ad_now = edited_macc[edited_macc["Adopt"] == True]
                _ab_now = float(_ad_now["Plant_Abatement_Capacity_tCO2"].fillna(0).sum())
                _ac_now = float((_ad_now["Plant_Abatement_Capacity_tCO2"].fillna(0) * _ad_now["Cost_INR_tCO2"].fillna(0)).sum())
                st.session_state["corp_macc_table_state"][macc_state_key] = edited_macc[dcols].to_dict("records")
                st.session_state["corp_macc_overrides"][sel_reg] = _ab_now
                st.session_state["corp_macc_cost_overrides"][sel_reg] = _ac_now
                st.session_state[macc_ver_key] += 1
                st.rerun()

            cdf = edited_macc.sort_values("Cost_INR_tCO2").reset_index(drop=True).copy()
            widths = cdf["Plant_Abatement_Capacity_tCO2"].fillna(0).clip(lower=0).to_numpy(dtype=float)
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
            fig_macc.update_layout(title=f"Marginal Abatement Cost Curve — {sel_plant_name}", xaxis_title="Cumulative Abatement Potential (tCO₂)", yaxis_title="Cost (₹/tCO₂)", template=get_plotly_template(), height=380, bargap=0)
            st.plotly_chart(fig_macc, use_container_width=True)

            adopted = edited_macc[edited_macc["Adopt"] == True]
            sel_abated = float(adopted["Plant_Abatement_Capacity_tCO2"].fillna(0).sum())
            abate_cost = float((adopted["Plant_Abatement_Capacity_tCO2"].fillna(0) * adopted["Cost_INR_tCO2"].fillna(0)).sum())
            net_def = max(0.0, plant_purch - sel_abated) if plant_purch > 0 else 0.0
            net_sur = max(0.0, sel_abated - plant_purch) if plant_purch > 0 else (plant_cred + sel_abated)
            marg_px = get_marginal_abatement_cap(edited_macc, max(net_def, 1.0), float(corp_price_floor), float(corp_price_cap))

            st.markdown("#### 🏆 Abate vs. Buy Executive Financial Verdict")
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
                fig_avb.update_layout(barmode="stack", title="Cost Comparison: Buying 100% Credits vs. Abate + Buy Hybrid (₹ Crores)", yaxis_title="Net Cost / (Savings Gain) ₹ Crores", template=get_plotly_template(), height=290, margin=dict(t=40, b=20))
                st.plotly_chart(fig_avb, use_container_width=True)
        else:
            sel_abated, abate_cost, net_def, net_sur, marg_px = 0.0, 0.0, plant_purch, plant_cred, float(mcp_display)

        st.divider()
        st.markdown(f"#### Step 2: Confirm Plant MACC & Sealed Order Price {qmark('Locks both your selected MACC abatement and custom auction bid into Simulation 2 & Executive Summary.')}", unsafe_allow_html=True)
        auc_side = st.radio("Order Direction", ["Buy Credits (Deficit)", "Sell Credits (Surplus)"], index=0 if net_def > 0 else 1, horizontal=True, key=f"corp_auc_side_{sel_reg}")
        def_px = float(min(max(round(marg_px / 25) * 25, corp_price_floor), corp_price_cap))
        sealed_px = st.number_input("Sealed Order Price (₹/CCC)", min_value=float(corp_price_floor), max_value=float(corp_price_cap), value=def_px, step=25.0, key=f"corp_sealed_single_px_{sel_reg}")

        b1, b2 = st.columns(2)
        with b1:
            if st.button("📌 Lock MACC Abatement & Sealed Order", type="primary", use_container_width=True, key=f"corp_lock_auc_{sel_reg}"):
                st.session_state["corp_macc_overrides"][sel_reg] = sel_abated
                st.session_state["corp_macc_cost_overrides"][sel_reg] = abate_cost
                if not macc_table.empty:
                    st.session_state["corp_macc_table_state"][macc_state_key] = edited_macc[dcols].to_dict("records")
                st.session_state["corp_auction_overrides"][sel_reg] = {"side": "buy" if "Buy" in auc_side else "sell", "price": float(sealed_px), "abated_tco2": sel_abated}
                st.rerun()
        with b2:
            if st.button("🧹 Clear All MACC & Order Overrides", use_container_width=True, key=f"corp_clear_auc_{sel_reg}"):
                st.session_state["corp_macc_overrides"] = {}
                st.session_state["corp_macc_cost_overrides"] = {}
                st.session_state["corp_macc_table_state"] = {}
                st.session_state["corp_auction_overrides"] = {}
                st.rerun()

    # =========================================================================
    # TAB 3: 2030 Decarbonisation Roadmap (Now placed right beside MACC!)
    # =========================================================================
    elif active_tab == NAV_TABS[3]:
        render_tab_guide(
            f"Decarbonisation Investment Roadmap (2024–2030) — {comp}",
            "Multi-Year Trajectory • Interactive Intensity & Growth Controls • Sync to 2027–2029 Monte Carlo",
            """### 🌱 Operational Guide: Decarbonisation Roadmap
- **Interactive Trajectory Controls**: Adjust annual GEI tightening rates, production growth %, and MACC overlay dynamically to stress-test 2027–2030 pathways.
- **Side-by-Side Comparison**: View 2026 Statutory Target GEI directly next to Current Projected/Actual GEI and Variance %.
- **Sync to Future Monte Carlo**: Click the button below to push tightened 2027–2029 targets AND your locked MACC abatement straight into future-year Monte Carlo simulations."""
        )

        st.markdown("#### 🎛️ Interactive 2027–2030 Trajectory & Growth Controls")
        st.caption("Adjusting these controls updates the 2027–2030 intensity table & trajectory chart live, and feeds directly into Sync to 2027–2029 Monte Carlo.")
        rm_c1, rm_c2, rm_c3, rm_c4 = st.columns([1.5, 1.3, 1.3, 1.1])
        with rm_c1:
            rm_rate_mode = st.radio(
                "GEI Tightening Rate Mode",
                ["Auto (1–5% Facility CAGR)", "Custom Annual Reduction %"],
                index=0 if not str(st.session_state.get("rm_rate_mode", "Auto (1–5% Facility CAGR)")).startswith("Custom") else 1,
                key="rm_rate_mode",
            )
        with rm_c2:
            rm_custom_rate_pct = st.slider(
                "Custom GEI Tightening (%/yr)",
                min_value=0.5, max_value=8.0,
                value=float(st.session_state.get("rm_custom_rate_pct", 2.5)),
                step=0.25, key="rm_custom_rate_pct",
                disabled=not str(rm_rate_mode).startswith("Custom"),
            )
        with rm_c3:
            rm_prod_growth_pct = st.slider(
                "Annual Production Growth (%/yr)",
                min_value=-5.0, max_value=12.0,
                value=float(st.session_state.get("rm_prod_growth_pct", 4.0)),
                step=0.5, key="rm_prod_growth_pct",
            )
        with rm_c4:
            rm_include_macc = st.toggle(
                "Overlay Locked MACC",
                value=bool(st.session_state.get("rm_include_macc", True)),
                key="rm_include_macc",
                help="Subtract locked Tab 2 MACC abatement from projected future GEI.",
            )

        d1, d2, d3 = st.columns(3)
        d1.metric("Total 2030 Annual CO2 Abatement Target", f"{decarb_table['Cumulative_CO2_Abatement_t'].sum():,.0f} tCO₂")
        d2.metric("Average Portfolio 2030 Reduction", f"{decarb_table['Reduction_to_2030_Pct'].mean():.2f}%")
        d3.metric("Installations in Roadmap", f"{len(decarb_table)}")

        st.info("🔒 **Session-Only Simulation:** Syncing 2027–2029 projections updates only temporary in-memory session state (`st.session_state`). Your base code and master Excel spreadsheets are read-only and never overwritten.")
        sy1, sy2 = st.columns([2.2, 1.2])
        with sy1:
            if st.button("✨ Sync Roadmap & MACC Abatement into 2027–2029 Monte Carlo Projections", type="primary", use_container_width=True, key="btn_sync_roadmap_mc"):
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
            if st.button("🧹 Clear 2027–2029 Synced Data", type="secondary", use_container_width=True, key="btn_clear_roadmap_mc"):
                for yr_fut in [2027, 2028, 2029]:
                    st.session_state[f"corp_overrides_{yr_fut}"] = {}
                st.info("Cleared temporary 2027–2029 projections back to blank.")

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
        fig_dc = go.Figure()
        for _, r in decarb_table.iterrows():
            p_reg = str(r["Reg_Number"])
            vals = [r["2024_Base"], r["2025_Mid"], r["2026_Target"], r["2027_Proj"], r["2028_Proj"], r["2029_Proj"], r["2030_Target"]]
            fig_dc.add_trace(go.Scatter(x=[str(y) for y in years_full], y=vals, mode="lines+markers", name=p_reg))
        fig_dc.update_layout(title=f"{comp} — Multi-Year Decarbonisation Roadmap (2024–2030)", xaxis=dict(type="category", title="Year"), yaxis_title="GHG Intensity (tCO₂/t)", template=get_plotly_template(), height=420)
        st.plotly_chart(fig_dc, use_container_width=True)

        st.markdown("---")
        st.subheader("🏷️ Corporate Internal Carbon Pricing (ICP) Hurdle-Rate Simulator")
        icp_c1, icp_c2 = st.columns([2, 2])
        with icp_c1:
            corp_icp = st.slider("Select Corporate Shadow Carbon Hurdle Rate (₹/tCO₂)", 500, 3500, 1500, step=100, key="corp_icp_slider")
        tot_abate_t = float(decarb_table["Cumulative_CO2_Abatement_t"].sum())
        shadow_val_cr = (tot_abate_t * corp_icp) / 1e7
        with icp_c2:
            st.metric(f"Annual Shadow Carbon Value Created ({comp})", f"₹{shadow_val_cr:,.2f} Cr / year", f"At ₹{corp_icp:,.0f}/tCO₂ ICP")

        mcp_base = float(corp_price_summary["expected_mcp"]) if corp_price_summary else float(DEFAULT_PRICE_CAP)
        comp_def_vols = float(corp_effective_summary["total_gross_demand"]) if corp_effective_summary else 0.0
        if comp_def_vols > 0:
            gross_pen_base = (comp_def_vols * mcp_base * 2.0) / 1e7
            whrs_sav, afr_sav, re_sav = gross_pen_base * 0.35, gross_pen_base * 0.28, gross_pen_base * 0.20
            res_outlay = max(0.0, gross_pen_base - (whrs_sav + afr_sav + re_sav))
            w_x = ["Initial Legal Penalty Risk", "WHRS Waste Heat Capex", "AFR / Biomass Fuel Switching", "Renewable Energy PPA", "Residual Market Outlay"]
            w_text = [f"₹{gross_pen_base:,.2f} Cr", f"-₹{whrs_sav:,.2f} Cr", f"-₹{afr_sav:,.2f} Cr", f"-₹{re_sav:,.2f} Cr", f"₹{res_outlay:,.2f} Cr"]
            w_y = [gross_pen_base, -whrs_sav, -afr_sav, -re_sav, res_outlay]
        else:
            comp_surp_vols = float(corp_effective_summary["total_gross_supply"]) if corp_effective_summary else 0.0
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
        fig_waterfall.update_layout(title="Avoided Penalty & Outlay Waterfall via Internal Decarbonization (₹ Crores)", template=get_plotly_template(), height=400)
        st.plotly_chart(fig_waterfall, use_container_width=True)

    # =========================================================================
    # TAB 4: CCC Monte Carlo (Step 3)
    # =========================================================================
    elif active_tab == NAV_TABS[4]:
        render_tab_guide(
            f"CCC Monte Carlo Compliance Position (Demand & Supply) — {comp}",
            "10,000 PERT Stochastic Iterations • Compliance Deficits & Surplus Probability Distributions",
            """### ⚡ Operational Guide: Monte Carlo Risk Simulation
Simulates 10,000 operational scenarios across all 248 Indian facilities. If you entered audited Verified Emissions in Tab 1, your plant's variance is zero while competitor uncertainty continues to be modeled."""
        )
        if corp_my_res is not None and corp_my_summary is not None:
            st.caption(f"10,000 iterations across {corp_full_summary['n_plants']} facilities (Year {compliance_yr}, Banking {banking_carry_pct}%, Shock {cuf_shock_val}%).")
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Obligated Installations", f"{corp_my_summary['n_plants']}")
            c2.metric("Credits Needed (Deficit)", f"{corp_my_summary['total_gross_demand']:,.0f} CCC")
            c3.metric("Credits Earned (Surplus)", f"{corp_my_summary['total_gross_supply']:,.0f} CCC")
            net_pos = corp_my_summary['total_mean_net']
            c4.metric("Net Portfolio Balance", f"{net_pos:+,.0f} CCC", delta="Net Seller" if net_pos >= 0 else "Net Buyer")

            st.dataframe(
                corp_my_res[["Plant", "Reg_Number", "Target_GEI", "Mode_GEI", "Mean_Net_Position_CCC",
                             "P10_Net_Position", "Median_Net_Position", "P90_Net_Position",
                             "Chance_of_Shortfall", "Expected_Purchases_Demand",
                             "Expected_Credits_Surplus"]].style.format({
                    "Target_GEI": "{:.4f}", "Mode_GEI": "{:.4f}",
                    "Mean_Net_Position_CCC": "{:+,.0f}",
                    "P10_Net_Position": "{:+,.0f}", "Median_Net_Position": "{:+,.0f}", "P90_Net_Position": "{:+,.0f}",
                    "Chance_of_Shortfall": "{:.1%}", "Expected_Purchases_Demand": "{:,.0f}", "Expected_Credits_Surplus": "{:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

            fig_bar = go.Figure()
            colors = ["#059669" if v >= 0 else "#dc2626" for v in corp_my_res["Mean_Net_Position_CCC"]]
            fig_bar.add_trace(go.Bar(x=corp_my_res["Reg_Number"], y=corp_my_res["Mean_Net_Position_CCC"], marker_color=colors, hovertemplate="Plant: %{x}<br>Net CCC: %{y:+,.0f}<extra></extra>"))
            fig_bar.update_layout(title=f"{comp} — Net CCC Surplus/Deficit Position by Facility", xaxis_title="Registration Number", yaxis_title="Net Position (CCC)", template=get_plotly_template(), height=380)
            st.plotly_chart(fig_bar, use_container_width=True)

    # =========================================================================
    # TAB 5: Price Discovery & Plain-English Financial Exposure + Real Ceiling Breach
    # =========================================================================
    elif active_tab == NAV_TABS[5]:
        render_tab_guide(
            "Price Discovery & Plain-English Financial Exposure",
            "5,000 Sealed Double-Auction Sessions • Simple CFO Cost Breakdown & Ceiling Breach Check",
            """### 💰 Simple Guide to These Numbers:
- **Expected Credit Price:** Average market price across 5,000 simulated auction rounds.
- **Most Common Price:** The single price tick seen most frequently.
- **Midpoint Price (50/50):** Half of market outcomes clear at or below this price.
- **Safe Budget Ceiling (90% Confidence):** 9 out of 10 times, the market clears below this cap—use this for conservative CFO budgeting."""
        )
        if corp_price_summary is not None and corp_effective_res is not None:
            emcp = float(corp_price_summary["expected_mcp"])
            p10mcp = float(corp_price_summary.get("p10", emcp))
            p90mcp = float(corp_price_summary["p90"])

            exposure_df = corp_effective_res[[
                "Plant", "Reg_Number", "MACC_Abated_tCO2", "MACC_Cost_INR",
                "Expected_Purchases_Demand", "Expected_Credits_Surplus",
                "P10_Net_Position", "P90_Net_Position"
            ]].copy()
            exposure_df.rename(columns={
                "MACC_Abated_tCO2": "Abated Internally (tCO₂)",
                "MACC_Cost_INR": "MACC Cost / (OpEx Gain) (₹)",
                "Expected_Purchases_Demand": "Credits to Buy (CCC)",
                "Expected_Credits_Surplus": "Surplus Credits to Sell (CCC)",
            }, inplace=True)
            exposure_df["CCC Range (P10 to P90)"] = [
                f"{p10:+,.0f} to {p90:+,.0f}"
                for p10, p90 in zip(exposure_df["P10_Net_Position"], exposure_df["P90_Net_Position"])
            ]
            exposure_df["Cost to Buy @ Expected Price (₹)"] = exposure_df["Credits to Buy (CCC)"] * emcp
            exposure_df["Cash Earned from Surplus (₹)"] = exposure_df["Surplus Credits to Sell (CCC)"] * emcp
            exposure_df["Market Net Cashflow (₹)"] = exposure_df["Cash Earned from Surplus (₹)"] - exposure_df["Cost to Buy @ Expected Price (₹)"]
            exposure_df["Total Cashflow incl. MACC (₹)"] = exposure_df["Market Net Cashflow (₹)"] - exposure_df["MACC Cost / (OpEx Gain) (₹)"].fillna(0.0)
            _t5_c1 = exposure_df["P10_Net_Position"] * p10mcp - exposure_df["MACC Cost / (OpEx Gain) (₹)"].fillna(0.0)
            _t5_c2 = exposure_df["P10_Net_Position"] * p90mcp - exposure_df["MACC Cost / (OpEx Gain) (₹)"].fillna(0.0)
            _t5_c3 = exposure_df["P90_Net_Position"] * p10mcp - exposure_df["MACC Cost / (OpEx Gain) (₹)"].fillna(0.0)
            _t5_c4 = exposure_df["P90_Net_Position"] * p90mcp - exposure_df["MACC Cost / (OpEx Gain) (₹)"].fillna(0.0)
            _t5_lo = np.minimum(np.minimum(_t5_c1, _t5_c2), np.minimum(_t5_c3, _t5_c4))
            _t5_hi = np.maximum(np.maximum(_t5_c1, _t5_c2), np.maximum(_t5_c3, _t5_c4))
            exposure_df["Cashflow Range (P10 to P90)"] = [f"₹{lo/1e7:+,.2f} to ₹{hi/1e7:+,.2f} Cr" for lo, hi in zip(_t5_lo, _t5_hi)]
            exposure_df["Safe Budget @ 90% Ceiling (₹)"] = exposure_df["Credits to Buy (CCC)"] * p90mcp
            exposure_df["Cost @ Price Cap (₹)"] = exposure_df["Credits to Buy (CCC)"] * float(corp_price_cap)

            tot_purch_dem = float(exposure_df["Credits to Buy (CCC)"].sum())
            tot_surp_cred = float(exposure_df["Surplus Credits to Sell (CCC)"].sum())
            tot_macc_cost_t5 = float(exposure_df["MACC Cost / (OpEx Gain) (₹)"].fillna(0).sum())
            tot_cost = float(exposure_df["Cost to Buy @ Expected Price (₹)"].sum())
            tot_rev = float(exposure_df["Cash Earned from Surplus (₹)"].sum())
            net_mkt_cf = tot_rev - tot_cost
            tot_cf_incl_macc = net_mkt_cf - tot_macc_cost_t5
            tot_cf_rng_lo = float(_t5_lo.sum())
            tot_cf_rng_hi = float(_t5_hi.sum())
            p90_tot_outlay = float(exposure_df["Safe Budget @ 90% Ceiling (₹)"].sum())
            cap_tot_outlay = float(exposure_df["Cost @ Price Cap (₹)"].sum())
            penalty_exposure = tot_purch_dem * emcp * 2.0

            st.info(
                f"💡 **Bottom Line in Plain English:** Across 5,000 market auctions, 1 Carbon Credit clears in a range of **₹{p10mcp:,.0f}–₹{p90mcp:,.0f}** "
                f"(expected **₹{emcp:,.0f}**). Deficit plants buy **{tot_purch_dem:,.0f} CCCs** (**₹{tot_cost/1e7:,.2f} Cr**), "
                f"surplus plants earn **₹{tot_rev/1e7:,.2f} Cr**, MACC net CapEx/(Gain) is **₹{tot_macc_cost_t5/1e7:+,.2f} Cr**, "
                f"giving a **Total Portfolio Cashflow of ₹{tot_cf_incl_macc/1e7:+,.2f} Cr** (P10–P90 Risk Band: **₹{tot_cf_rng_lo/1e7:+,.2f} Cr to ₹{tot_cf_rng_hi/1e7:+,.2f} Cr**)."
            )

            p1, p2, p3, p4 = st.columns(4)
            p1.metric("Expected Credit Price", f"₹{emcp:.0f}/CCC", f"P10–P90 Band: ₹{p10mcp:.0f} to ₹{p90mcp:.0f}")
            p2.metric("Most Common Price", f"₹{corp_price_summary['most_likely_mcp']:.0f}/CCC", "Highest-probability tick")
            p3.metric("Midpoint Price (50/50)", f"₹{corp_price_summary['p50']:.0f}/CCC", "50% chance price is lower")
            p4.metric("Safe Budget Ceiling (90%)", f"₹{p90mcp:.0f}/CCC", "90% confidence cap for CFO")

            st.warning("⚖️ **No Inter-Plant Netting Rule:** Under BEE regulations, Plant A's surplus cannot offset Plant B's deficit on paper. Each deficit plant must buy credits independently.")

            f1, f2, f3, f4 = st.columns(4)
            f1.metric("Cost to Buy Required Credits", f"₹{tot_cost/1e7:,.2f} Cr", f"{tot_purch_dem:,.0f} CCCs @ ₹{emcp:,.0f}")
            f2.metric("Cash Earned from Surplus", f"₹{tot_rev/1e7:,.2f} Cr", f"{tot_surp_cred:,.0f} CCCs @ ₹{emcp:,.0f}")
            f3.metric("Total Cashflow (Market + MACC)", f"₹{tot_cf_incl_macc/1e7:+,.2f} Cr", f"Range: ₹{tot_cf_rng_lo/1e7:+,.2f} to ₹{tot_cf_rng_hi/1e7:+,.2f} Cr")
            f4.metric("90% Safe Buy Reserve", f"₹{p90_tot_outlay/1e7:,.2f} Cr", f"Cap: ₹{cap_tot_outlay/1e7:,.2f} Cr @ ₹{corp_price_cap:,.0f}")

            # REAL Ceiling Price Breach Stress Simulator (re-runs auction with breached cap!)
            with st.expander(f"🛡️ What Happens If the Market Breaches the Ceiling Price? (Current Cap = ₹{corp_price_cap:,.0f}/CCC)", expanded=True):
                breach_px = st.slider(
                    "Test Higher / Breached Ceiling Price (₹/CCC)",
                    min_value=int(corp_price_cap), max_value=5000,
                    value=int(min(5000, max(int(corp_price_cap) + 400, round(corp_price_cap * 1.5 / 25) * 25))),
                    step=25, key="corp_breach_px_slider"
                )
                # Compute real auction MCP under the higher breached ceiling!
                full_res_df_b = _ss("corp_full_res_df")
                bank_f_b = max(0.0, 1.0 - float(banking_carry_pct) / 100.0)
                dem_b = full_res_df_b["Expected_Purchases_Demand"].to_numpy(dtype=float).copy()
                sup_b = full_res_df_b["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * bank_f_b
                for idx_pb, rb in full_res_df_b.iterrows():
                    _ab_b = float(macc_ov.get(rb["Reg_Number"], 0.0) or 0.0)
                    if _ab_b > 0:
                        if dem_b[idx_pb] > 0:
                            rem_b = dem_b[idx_pb] - _ab_b
                            dem_b[idx_pb] = max(0.0, rem_b)
                            if rem_b < 0: sup_b[idx_pb] += abs(rem_b)
                        else:
                            sup_b[idx_pb] += _ab_b
                breach_ps, _, _, _, _, _ = _cached_run_price_disc(
                    dem_b, sup_b, float(corp_price_floor), float(breach_px),
                    N_PRICE_SESSIONS, SEED, corp_engine, None, (), ()
                )
                b_emcp = float(breach_ps["expected_mcp"])
                b_p90 = float(breach_ps["p90"])
                b_outlay = tot_purch_dem * b_emcp
                b_p90_outlay = tot_purch_dem * b_p90

                bc1, bc2, bc3, bc4 = st.columns(4)
                bc1.metric(f"New Expected MCP (Cap ₹{breach_px})", f"₹{b_emcp:,.0f}/CCC", f"+₹{b_emcp - emcp:,.0f} vs Current Cap", delta_color="inverse")
                bc2.metric(f"New 90% Safe Cap", f"₹{b_p90:,.0f}/CCC", f"+₹{b_p90 - p90mcp:,.0f} vs Current", delta_color="inverse")
                bc3.metric("New Purchase Outlay @ MCP", f"₹{b_outlay/1e7:,.2f} Cr", f"+₹{(b_outlay - tot_cost)/1e7:,.2f} Cr extra", delta_color="inverse")
                bc4.metric("If Cap Hit / 2x Penalty", f"₹{cap_tot_outlay/1e7:,.2f} Cr", f"2x Penalty: ₹{penalty_exposure/1e7:,.2f} Cr", delta_color="inverse")

            _disp_exp_cols = [
                "Plant", "Reg_Number", "Abated Internally (tCO₂)", "MACC Cost / (OpEx Gain) (₹)",
                "CCC Range (P10 to P90)", "Credits to Buy (CCC)", "Surplus Credits to Sell (CCC)",
                "Cost to Buy @ Expected Price (₹)", "Cash Earned from Surplus (₹)",
                "Total Cashflow incl. MACC (₹)", "Cashflow Range (P10 to P90)",
                "Safe Budget @ 90% Ceiling (₹)", "Cost @ Price Cap (₹)"
            ]
            st.dataframe(
                exposure_df[_disp_exp_cols].style.format({
                    "Abated Internally (tCO₂)": "{:,.0f}",
                    "MACC Cost / (OpEx Gain) (₹)": "₹{:+,.0f}",
                    "Credits to Buy (CCC)": "{:,.0f}", "Surplus Credits to Sell (CCC)": "{:,.0f}",
                    "Cost to Buy @ Expected Price (₹)": "₹{:,.0f}", "Cash Earned from Surplus (₹)": "₹{:,.0f}",
                    "Total Cashflow incl. MACC (₹)": "₹{:+,.0f}",
                    "Safe Budget @ 90% Ceiling (₹)": "₹{:,.0f}",
                    "Cost @ Price Cap (₹)": "₹{:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

            with st.expander("🏦 Facility-Level CCC Inventory Ledger & Registry Interface (Phase-2 Sync Ready)", expanded=False):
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
                st.caption("🔌 **Registry Interface Roadmap:** Live serial-number CCC wallet reconciliation & automated API settlement with BEE / Grid-India CCTS Registry & IEX/PXIL exchanges activate upon statutory API launch.")

            st.markdown("### 📊 Market Clearing Price Graphs (5 Views)")

            if corp_curves_df is not None:
                fig_mo = go.Figure()
                fig_mo.add_trace(go.Scatter(x=corp_curves_df["Avg_Demand"], y=corp_curves_df["Price_Tick_INR"], mode="lines", name="Market Demand (Buyers)", line=dict(color="#0284c7", width=3)))
                fig_mo.add_trace(go.Scatter(x=corp_curves_df["Avg_Supply"], y=corp_curves_df["Price_Tick_INR"], mode="lines", name="Market Supply (Sellers)", line=dict(color="#e11d48", width=3)))
                fig_mo.add_trace(go.Scatter(x=[corp_price_summary["avg_cleared_volume"]], y=[emcp], mode="markers", name="Expected Price", marker=dict(color="#059669", size=14, symbol="diamond")))
                fig_mo.update_layout(title="1. Supply vs. Demand Intersection (How Fair Credit Price is Discovered)", xaxis_title="Volume (CCCs)", yaxis_title="Price (₹)", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=400)
                st.plotly_chart(fig_mo, use_container_width=True)
                st.markdown("""<div class="graph-desc-card"><b>📘 In Simple Words:</b> Blue = all companies needing to buy credits; Red = all companies selling surplus credits. Where they cross (the green diamond) is the fair expected price (MCP).</div>""", unsafe_allow_html=True)

            if corp_price_tick_df is not None:
                fig_mp = make_subplots(specs=[[{"secondary_y": True}]])
                fig_mp.add_trace(go.Bar(x=corp_price_tick_df["Price_Tick_INR"], y=corp_price_tick_df["Assigned_Probability"] * 100, name="Likelihood (%)", marker_color="#0284c7"), secondary_y=False)
                fig_mp.add_trace(go.Scatter(x=corp_price_tick_df["Price_Tick_INR"], y=corp_price_tick_df["Avg_Cleared_Volume"], mode="lines+markers", name="Volume Traded", line=dict(color="#f59e0b", width=3)), secondary_y=True)
                fig_mp.add_vline(x=emcp, line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"Expected ₹{emcp:.0f}")
                fig_mp.add_vline(x=p90mcp, line=dict(color="#dc2626", width=2, dash="dot"), annotation_text=f"90% Safe Cap ₹{p90mcp:.0f}")
                fig_mp.update_layout(title="2. Most Likely Price Range & Market Volume", template=get_plotly_template(), height=400)
                st.plotly_chart(fig_mp, use_container_width=True)
                st.markdown("""<div class="graph-desc-card"><b>📘 In Simple Words:</b> Taller blue bars show the prices seen most often across 5,000 simulated market days. Put your buy orders near the tallest bars.</div>""", unsafe_allow_html=True)

            fig_cdf = go.Figure()
            s_m = np.sort(corp_sim_mcps) if corp_sim_mcps is not None else np.array([emcp])
            cdf_y = np.arange(1, len(s_m) + 1) / len(s_m) * 100.0
            fig_cdf.add_trace(go.Scatter(x=s_m, y=cdf_y, mode="lines", name="Confidence Curve", line=dict(color="#7c3aed", width=3)))
            fig_cdf.add_vline(x=corp_price_summary["p50"], line=dict(color="#059669", width=2, dash="dash"), annotation_text=f"50/50 Price ₹{corp_price_summary['p50']:.0f}")
            fig_cdf.add_vline(x=p90mcp, line=dict(color="#dc2626", width=2, dash="dot"), annotation_text=f"90% Safe Cap ₹{p90mcp:.0f}")
            fig_cdf.update_layout(title="3. Budget Confidence Curve (How Safe Is Your Budget?)", xaxis_title="Credit Price (₹/CCC)", yaxis_title="Confidence Level (%)", template=get_plotly_template(), height=400)
            st.plotly_chart(fig_cdf, use_container_width=True)
            st.markdown("""<div class="graph-desc-card"><b>📘 In Simple Words:</b> Budgeting at the 50/50 line leaves a 50% chance of overrun. Budgeting at the red 90% line protects your CFO in 9 out of 10 scenarios.</div>""", unsafe_allow_html=True)

            tot_p_dem = float(exposure_df["Credits to Buy (CCC)"].sum())
            base_outlay_cr = (tot_p_dem * emcp) / 1e7
            sens_factors = [
                ("Production Swings (±10% Output)", (tot_p_dem * 1.10 * emcp)/1e7 - base_outlay_cr, -((tot_p_dem * 0.90 * emcp)/1e7 - base_outlay_cr)),
                ("Market Price Spike (90% Cap vs Expected)", (tot_p_dem * p90mcp)/1e7 - base_outlay_cr, -((tot_p_dem * corp_price_summary['p50'])/1e7 - base_outlay_cr)),
                ("Competitors Hoarding Credits (Banking Shock)", base_outlay_cr * 0.22, -base_outlay_cr * 0.12),
                ("Machinery Project Delay (+6 Months)", base_outlay_cr * 0.18, -base_outlay_cr * 0.08),
                ("Tougher Govt Target (+1.5%/yr)", base_outlay_cr * 0.15, -base_outlay_cr * 0.06),
            ]
            fig_tornado = go.Figure()
            fig_tornado.add_trace(go.Bar(y=[s[0] for s in sens_factors], x=[max(0.01, float(s[1])) for s in sens_factors], orientation='h', name='Extra Cost Risk (+₹ Cr)', marker_color='#dc2626'))
            fig_tornado.add_trace(go.Bar(y=[s[0] for s in sens_factors], x=[-max(0.01, float(s[2])) for s in sens_factors], orientation='h', name='Potential Savings (-₹ Cr)', marker_color='#059669'))
            fig_tornado.update_layout(title="4. Top 5 Financial Risks That Impact Your Budget", barmode='relative', xaxis_title="Impact on Annual Carbon Budget (₹ Crores)", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=390, legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(fig_tornado, use_container_width=True)
            st.markdown("""<div class="graph-desc-card"><b>📘 In Simple Words:</b> Ranks the biggest risks to your budget from top to bottom. Red = extra cost if things go wrong; Green = savings if conditions are favorable.</div>""", unsafe_allow_html=True)

            q_months = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre-Audit)", "Apr (Q3 Close)", "Jun (True-Up Rush)", "Jul 31 (Deadline)"]
            sim_mcp_curve = [corp_price_summary["p50"] * 0.96, corp_price_summary["p50"], emcp * 0.98, emcp, emcp * 1.06, p90mcp * 0.92, p90mcp]
            rec_tranches = [35.0, 0.0, 35.0, 0.0, 30.0, 0.0, 0.0]
            fig_tranche = make_subplots(specs=[[{"secondary_y": True}]])
            fig_tranche.add_trace(go.Bar(x=q_months, y=rec_tranches, name="Recommended Buying (%)", marker_color="#0284c7", opacity=0.85), secondary_y=False)
            fig_tranche.add_trace(go.Scatter(x=q_months, y=sim_mcp_curve, mode="lines+markers", name="Expected Price Over the Year (₹/CCC)", line=dict(color="#e11d48", width=3)), secondary_y=True)
            fig_tranche.add_hline(y=p90mcp, line=dict(color="#dc2626", width=2, dash="dash"), annotation_text=f"90% Ceiling ₹{p90mcp:.0f}", secondary_y=True)
            fig_tranche.update_layout(title="5. Best Months to Buy Credits (Avoid July Deadline Spike)", template=get_plotly_template(), height=410, legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            fig_tranche.update_yaxes(title_text="Tranche Volume (%)", secondary_y=False, range=[0, 60])
            fig_tranche.update_yaxes(title_text="Credit Price (₹/CCC)", secondary_y=True)
            st.plotly_chart(fig_tranche, use_container_width=True)
            st.markdown(f"""<div class="graph-desc-card"><b>📘 In Simple Words:</b> Buying in 3 calm quarterly batches (<b>35% Q1, 35% Q2, 30% Q3</b>) avoids the June–July panic squeeze and typically saves <b>14–18%</b> (~₹{(tot_cost * 0.16)/1e7:,.2f} Cr).</div>""", unsafe_allow_html=True)

    # =========================================================================
    # TAB 6: Market & Sector Analytics
    # =========================================================================
    # Tab 5: Market & Sector Analytics
    elif active_tab == NAV_TABS[6]:
        render_tab_guide(
            "Macro Market Intelligence & Sector Benchmarks",
            "National CCTS Supply-Demand Balance & Cross-Sector Peer Comparison",
            """### 📈 Operational Guide: Market & Sector Analytics
**Overview**:
Provides macro-level visibility into national CCTS market fundamentals across all 248 regulated facilities and 5 industrial sectors (Cement, Aluminium, Chlor-Alkali, Pulp & Paper, Steel).

#### 🔍 Key Metrics & Insights:
- **Total Market Demand**: Aggregate compliance credit shortfall across all non-compliant facilities nationwide.
- **Total Market Supply**: Aggregate surplus certificates generated by energy-efficient plants.
- **Net Macro Balance**: National market balance (Surplus vs Deficit regime).
- **Liquidity Coverage Ratio**: Ratio of total market sell supply to buy demand.
- **Sector Peer Benchmarks**: Compares your company's average GHG intensity against the national sectoral average to establish cost defensibility and competitive positioning."""
        )
        if corp_full_res_df is not None and corp_full_summary is not None:
            market_df = build_market_analysis_sheet(sim_market_df, corp_full_res_df, corp_full_summary)
            sec_table = build_sector_summary_table(sim_market_df, corp_full_res_df)

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Market Demand", f"{market_df.iloc[0]['Value']:,.0f} CCC")
            k2.metric("Total Market Supply", f"{market_df.iloc[1]['Value']:,.0f} CCC")
            k3.metric("Net Macro Balance", f"{market_df.iloc[2]['Value']:,.0f} CCC")
            k4.metric("Liquidity Coverage Ratio", f"{market_df.iloc[4]['Value']:.1f}%")

            st.markdown(f"#### Sector-Wise Credit Balance & Production Changes {qmark('Macroeconomic comparison of baseline vs compliance year production volumes, emissions, and net CCC positions across all 5 regulated sectors.')}", unsafe_allow_html=True)
            st.dataframe(
                sec_table.style.format({
                    "Production_2024": "{:,.0f}", "Production_2026": "{:,.0f}", "Prod_Change_Pct": "{:+.2f}%",
                    "Emissions_2024_tCO2": "{:,.0f}", "Emissions_2026_tCO2": "{:,.0f}", "Emissions_Change_Pct": "{:+.2f}%",
                    "Expected_Purchases_CCC": "{:,.0f}", "Expected_Credits_CCC": "{:,.0f}", "Net_CCC_Balance": "{:+,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

            st.markdown(f"#### 📊 {comp} vs Sector Peer Benchmark")
            comp_sec = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns else "Cement"
            sec_peers = sim_market_df[sim_market_df["Sector"] == comp_sec]
            avg_sec_bgei = sec_peers["Baseline_GEI"].mean()
            avg_my_bgei = my_active_plants["Baseline_GEI"].mean()

            b1, b2, b3 = st.columns(3)
            b1.metric(f"Your Average Baseline GEI ({comp_sec})", f"{avg_my_bgei:.4f}")
            b2.metric(f"Sector Peer Average GEI ({comp_sec})", f"{avg_sec_bgei:.4f}")
            b3.metric("Relative Efficiency", f"{((avg_my_bgei - avg_sec_bgei) / avg_sec_bgei) * 100:+.1f}%",
                      delta="Cleaner than peers" if avg_my_bgei < avg_sec_bgei else "Higher emissions than peers", delta_color="inverse")
        else:
            st.info("👆 Click **'⚡ Stochastic PERT Engine (10k Draws)'** or **'🚀 Execute Full Market Settlement'** in the cockpit above to view macro market intelligence.")


    # =========================================================================
    # TAB 7: CBAM Shield
    # =========================================================================
    # Tab 6: CBAM
    elif active_tab == NAV_TABS[7]:
        render_tab_guide(
            "EU Carbon Border Adjustment Mechanism (CBAM) Studio",
            "Cross-Border Carbon Liability, Export Exposure & Article 9 Domestic Credit Deductions",
            """### 🌍 Operational Guide: EU CBAM Studio
**Overview**:
Quantifies export tariff exposure under the European Union Carbon Border Adjustment Mechanism (CBAM) for industrial products exported to the EU-27.

#### ⚖️ Regulatory Mechanics:
- **Direct & Indirect Specific Emissions**: Embedded carbon intensity (tCO2e / t product) of exported goods.
- **EU ETS Benchmark Price**: Weekly average auction price of European Union Allowances (EUA) in €/tCO2.
- **Article 9 Statutory Deduction**:
  Net Tariff Payable = (EU ETS Price - Domestic Carbon Price Paid in India) × Embedded Emissions
  - Compliance purchases of Carbon Credit Certificates (CCCs) under India CCTS serve as verifiable proof of domestic carbon price paid, directly reducing EU CBAM import tax at European customs."""
        )

        cbam_regime = st.selectbox(
            "Select CBAM Regime",
            ["🇪🇺 EU CBAM (European Union)", "🇬🇧 UK CBAM (United Kingdom)"],
            index=0,
            key="corp_cbam_regime_select",
            help="Select the jurisdiction to apply. Calculations, carbon prices, export allocations, and deductions will apply strictly to the chosen regime."
        )

        is_eu = "EU CBAM" in cbam_regime

        if is_eu:
            st.info("🇪🇺 **EU CBAM (Regulation EU 2023/956)** applies to direct embedded emissions in covered sectors. Under Article 9, explicit carbon prices paid in India (CCTS CCC compliance costs) are deductible against gross EU CBAM surrender certificates.")
            c1, c2, c3 = st.columns(3)
            eu_ets_px = c1.number_input("EU ETS Carbon Price (€/tCO₂)", min_value=10.0, max_value=250.0, value=85.0, step=1.0, key="corp_cbam_eu_ets", help="Prevailing EU ETS spot allowance price (€/tCO2) determining the gross European border carbon tariff.")
            eur_inr = c2.number_input("EUR / INR Exchange Rate (₹/€)", min_value=50.0, max_value=150.0, value=90.0, step=0.5, key="corp_cbam_eur_inr", help="EUR to INR conversion exchange rate applied to convert foreign currency liabilities.")
            eu_exp = c3.slider("EU Export Share of Production (%)", min_value=0, max_value=100, value=10, step=1, key="corp_cbam_eu_exp", help="Percentage share of annual facility physical production destined for export to European Union ports (Rotterdam, Antwerp, Hamburg).")
            uk_exp = 0.0
            uk_cbam_rt = 0.0
            gbp_inr = 106.0
        else:
            st.info("🇬🇧 **UK CBAM (effective 2027)** applies to direct and specified indirect embedded emissions for imported goods. Carbon price relief is granted for explicit carbon prices paid in the country of origin under the Indian CCTS market.")
            c1, c2, c3 = st.columns(3)
            uk_cbam_rt = c1.number_input("UK CBAM Carbon Price (£/tCO₂)", min_value=10.0, max_value=250.0, value=45.0, step=0.5, key="corp_cbam_uk_rate", help="Projected UK CBAM statutory levy (£/tCO2) applicable to direct and indirect embedded industrial emissions.")
            gbp_inr = c2.number_input("GBP / INR Exchange Rate (₹/£)", min_value=60.0, max_value=180.0, value=106.0, step=0.5, key="corp_cbam_gbp_inr", help="GBP to INR conversion exchange rate applied to convert foreign currency liabilities.")
            uk_exp = c3.slider("UK Export Share of Production (%)", min_value=0, max_value=100, value=5, step=1, key="corp_cbam_uk_exp", help="Percentage share of annual facility physical production exported to the United Kingdom.")
            eu_exp = 0.0
            eu_ets_px = 0.0
            eur_inr = 90.0

        cbam_src_res = corp_effective_res if (corp_effective_res is not None and not corp_effective_res.empty) else corp_my_res
        if cbam_src_res is not None:
            cbam_records = []
            mcp_val = corp_price_summary["expected_mcp"] if corp_price_summary else DEFAULT_PRICE_CAP
            active_yr_rules = {
                "currency": {
                    "inr_per_eur": eur_inr,
                    "inr_per_gbp": gbp_inr,
                    "eu_ets_price_eur_per_tco2": eu_ets_px,
                    "uk_cbam_rate_gbp_per_tco2": uk_cbam_rt
                },
                "2027": {
                    "uk_cbam_sectors": [
                        "Aluminium", "Cement", "Steel", "Fertiliser", "Hydrogen",
                        "Pulp & Paper", "Chlor-Alkali", "Petrochemicals", "Textile"
                    ]
                }
            }

            for _, r in cbam_src_res.iterrows():
                cb = compute_cbam_liability(
                    r, mcp_val, active_yr_rules,
                    eu_export_pct=eu_exp, uk_export_pct=uk_exp,
                    eu_ets_price_eur=eu_ets_px, uk_cbam_rate_gbp=uk_cbam_rt
                )
                if is_eu:
                    gross_eur = (cb["EU_Emissions_tCO2"] * eu_ets_px)
                    gross_inr = cb["EU_CBAM_Cost_INR"]
                    deduction_inr = cb["Domestic_CCTS_Cost_INR"] * (eu_exp / 100.0)
                    net_inr = cb["EU_CBAM_Net_INR"]
                    comb_inr = cb["Domestic_CCTS_Cost_INR"] + net_inr

                    cbam_records.append({
                        "Plant": r["Plant"],
                        "Reg_Number": r["Reg_Number"],
                        "Sector": r.get("Sector", ""),
                        "Total Emissions (tCO₂)": cb["Emissions_tCO2"],
                        "EU Export Share (%)": eu_exp,
                        "EU Export Emissions (tCO₂)": cb["EU_Emissions_tCO2"],
                        "Domestic CCTS Cost (₹)": cb["Domestic_CCTS_Cost_INR"],
                        "Gross EU CBAM (€)": gross_eur,
                        "Gross EU CBAM (₹)": gross_inr,
                        "Art. 9 CCTS Deduction (₹)": deduction_inr,
                        "Net Payable EU CBAM (₹)": net_inr,
                        "Combined Exposure (₹)": comb_inr,
                    })
                else:
                    gross_gbp = (cb["UK_Emissions_tCO2"] * uk_cbam_rt)
                    gross_inr = cb["UK_CBAM_Cost_INR"]
                    deduction_inr = cb["Domestic_CCTS_Cost_INR"] * (uk_exp / 100.0)
                    net_inr = cb["UK_CBAM_Net_INR"]
                    comb_inr = cb["Domestic_CCTS_Cost_INR"] + net_inr

                    cbam_records.append({
                        "Plant": r["Plant"],
                        "Reg_Number": r["Reg_Number"],
                        "Sector": r.get("Sector", ""),
                        "Total Emissions (tCO₂)": cb["Emissions_tCO2"],
                        "UK Export Share (%)": uk_exp,
                        "UK Export Emissions (tCO₂)": cb["UK_Emissions_tCO2"],
                        "Domestic CCTS Cost (₹)": cb["Domestic_CCTS_Cost_INR"],
                        "Gross UK CBAM (£)": gross_gbp,
                        "Gross UK CBAM (₹)": gross_inr,
                        "Domestic CCTS Relief (₹)": deduction_inr,
                        "Net Payable UK CBAM (₹)": net_inr,
                        "Combined Exposure (₹)": comb_inr,
                    })

            cbam_df = pd.DataFrame(cbam_records)

            if is_eu:
                tot_exp_emis = cbam_df["EU Export Emissions (tCO₂)"].sum()
                tot_gross_inr = cbam_df["Gross EU CBAM (₹)"].sum()
                tot_gross_eur = cbam_df["Gross EU CBAM (€)"].sum()
                tot_deduct_inr = cbam_df["Art. 9 CCTS Deduction (₹)"].sum()
                tot_net_inr = cbam_df["Net Payable EU CBAM (₹)"].sum()
                tot_comb_inr = cbam_df["Combined Exposure (₹)"].sum()

                k1, k2, k3, k4 = st.columns(4)
                k1.metric("EU Export Emissions", f"{tot_exp_emis:,.0f} tCO₂", f"{eu_exp:.0f}% of portfolio")
                k2.metric("Gross EU CBAM Obligation", f"₹{tot_gross_inr:,.0f}", f"€{tot_gross_eur:,.0f}")
                k3.metric("Art. 9 Domestic CCTS Shield", f"₹{tot_deduct_inr:,.0f}", "Deduction against EU bill")
                k4.metric("Net Payable EU CBAM Bill", f"₹{tot_net_inr:,.0f}", f"Total Exposure: ₹{tot_comb_inr:,.0f}", delta_color="inverse")

                st.markdown(f"#### 🇪🇺 Facility-Level EU CBAM Exposure Ledger {qmark('Detailed facility-level breakdown of embedded carbon intensity, gross EU ETS tariff liabilities, and Article 9 domestic CCC offset deductions on exports to the European Union.')}", unsafe_allow_html=True)
                st.dataframe(
                    cbam_df.style.format({
                        "Total Emissions (tCO₂)": "{:,.0f}",
                        "EU Export Share (%)": "{:.1f}%",
                        "EU Export Emissions (tCO₂)": "{:,.0f}",
                        "Domestic CCTS Cost (₹)": "₹{:,.0f}",
                        "Gross EU CBAM (€)": "€{:,.0f}",
                        "Gross EU CBAM (₹)": "₹{:,.0f}",
                        "Art. 9 CCTS Deduction (₹)": "₹{:,.0f}",
                        "Net Payable EU CBAM (₹)": "₹{:,.0f}",
                        "Combined Exposure (₹)": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )
            else:
                tot_exp_emis = cbam_df["UK Export Emissions (tCO₂)"].sum()
                tot_gross_inr = cbam_df["Gross UK CBAM (₹)"].sum()
                tot_gross_gbp = cbam_df["Gross UK CBAM (£)"].sum()
                tot_deduct_inr = cbam_df["Domestic CCTS Relief (₹)"].sum()
                tot_net_inr = cbam_df["Net Payable UK CBAM (₹)"].sum()
                tot_comb_inr = cbam_df["Combined Exposure (₹)"].sum()

                k1, k2, k3, k4 = st.columns(4)
                k1.metric("UK Export Emissions", f"{tot_exp_emis:,.0f} tCO₂", f"{uk_exp:.0f}% of portfolio")
                k2.metric("Gross UK CBAM Obligation", f"₹{tot_gross_inr:,.0f}", f"£{tot_gross_gbp:,.0f}")
                k3.metric("Domestic CCTS Relief", f"₹{tot_deduct_inr:,.0f}", "Relief against UK bill")
                k4.metric("Net Payable UK CBAM Bill", f"₹{tot_net_inr:,.0f}", f"Total Exposure: ₹{tot_comb_inr:,.0f}", delta_color="inverse")

                st.markdown(f"#### 🇬🇧 Facility-Level UK CBAM Exposure Ledger {qmark('Detailed facility-level breakdown of embedded emissions and UK CBAM tariff liabilities on exports to the United Kingdom.')}", unsafe_allow_html=True)
                st.dataframe(
                    cbam_df.style.format({
                        "Total Emissions (tCO₂)": "{:,.0f}",
                        "UK Export Share (%)": "{:.1f}%",
                        "UK Export Emissions (tCO₂)": "{:,.0f}",
                        "Domestic CCTS Cost (₹)": "₹{:,.0f}",
                        "Gross UK CBAM (£)": "£{:,.0f}",
                        "Gross UK CBAM (₹)": "₹{:,.0f}",
                        "Domestic CCTS Relief (₹)": "₹{:,.0f}",
                        "Net Payable UK CBAM (₹)": "₹{:,.0f}",
                        "Combined Exposure (₹)": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )
        else:
            st.info("👆 Click **'⚡ Stochastic PERT Engine (10k Draws)'** or **'🚀 Execute Full Market Settlement'** in the cockpit above to calculate CBAM exposure.")


    # =========================================================================
    # TAB 8: Commercial Advisory Report & PDF Download
    # =========================================================================
    elif active_tab == NAV_TABS[8]:
        render_tab_guide(
            "Commercial Advisory & Compliance Audit Report",
            "Board-Ready 7-Page Executive Dossier & Statutory Verification Documentation",
            """### 📄 Operational Guide: Commercial Advisory Report
Compiles all simulation outputs, full facility audit, MACC Abate-vs-Buy verdict, 2024–2030 roadmap, and EU CBAM schedule into one synchronized 7-page executive PDF."""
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
        p50_val = float(rep_price["p50"])
        p90_val = float(rep_price["p90"])
        raw_dem_rep = float(rep_sum.get("raw_gross_demand", rep_sum["total_gross_demand"]))
        net_bal = float(rep_sum["total_mean_net"])
        tot_dem = float(rep_sum["total_gross_demand"])
        tot_sup = float(rep_sum["total_gross_supply"])
        rep_macc_ab = float(rep_sum.get("total_macc_abated", 0.0) or 0.0)
        rep_macc_cost = float(rep_sum.get("total_macc_cost", 0.0) or 0.0)
        tot_purch_cost = tot_dem * emcp
        p90_outlay_rep = tot_dem * p90_val
        cap_outlay_rep = tot_dem * float(corp_price_cap)
        tot_surp_rev = tot_sup * emcp
        net_cashflow = tot_surp_rev - tot_purch_cost
        penalty_exposure = tot_dem * emcp * 2.0

        pdf_report_bytes = generate_commercial_advisory_pdf(
            comp, my_active_plants, rep_res, rep_sum,
            rep_price, rep_tick, rep_curves,
            rep_mcps, decarb_table, macc_tbl_curr
        )

        col_d1, col_d2 = st.columns([2, 1])
        with col_d1:
            st.download_button(
                f"📥 Download {comp} Complete 7-Page Advisory Report (PDF) — CLIC Engine",
                pdf_report_bytes,
                f"{comp}_CCTS_Commercial_Advisory_Report.pdf",
                "application/pdf",
                type="primary",
                use_container_width=True,
                key="corp_pdf_download_top"
            )
        with col_d2:
            st.success("🟢 100% Synced: Executive Summary + Tab 8 + PDF")

        st.divider()
        st.markdown(
            f"""
            <div style="background-color: {'#161e2c' if is_dark_theme() else '#f0fdf4'}; border: 1.5px solid {'#2d3848' if is_dark_theme() else '#d1fae5'}; border-radius: 8px; padding: 18px 22px; margin-bottom: 24px;">
                <span style="font-weight: 700; color: #10b981; font-size: 13px; text-transform: uppercase; letter-spacing: 0.5px;">Confidential Commercial Advisory Briefing • Powered by CLIC</span><br>
                <span style="font-weight: 800; font-size: 22px; color: {'#ffffff' if is_dark_theme() else '#0f172a'};">{comp} — National CCTS Decarbonization & Compliance Strategy</span><br>
                <span style="color: {'#cbd5e1' if is_dark_theme() else '#64748b'}; font-size: 13.5px;">Advisory Scope: {len(my_active_plants)} Regulated Installations • Compliance Cycle: {compliance_yr} • Climactio Services Private Limited</span>
            </div>
            """,
            unsafe_allow_html=True
        )

        st.markdown("### SECTION I: Executive Summary & Financial Exposure")
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Net Portfolio CCC Balance", f"{net_bal:+,.0f} CCC", f"Buy: {tot_dem:,.0f} | Surplus: {tot_sup:,.0f}")
        m2.metric("MACC Abated Internally", f"{rep_macc_ab:,.0f} tCO₂", f"Pre-MACC Buy: {raw_dem_rep:,.0f} CCC")
        m3.metric("Expected Credit Price", f"₹{emcp:,.0f}/CCC", f"50/50: ₹{p50_val:,.0f} | P90: ₹{p90_val:,.0f}")
        m4.metric("Post-MACC Credit Cost", f"₹{tot_purch_cost/1e7:,.2f} Cr", f"P90 Budget: ₹{p90_outlay_rep/1e7:,.2f} Cr | Cap: ₹{cap_outlay_rep/1e7:,.2f} Cr")
        m5.metric("2x Non-Compliance Penalty", f"₹{penalty_exposure/1e7:,.2f} Cr", f"Surplus Rev: ₹{tot_surp_rev/1e7:,.2f} Cr", delta_color="inverse")

        _opt_abate_rep = abate_vs_buy_decision(macc_tbl_curr[macc_tbl_curr["Cost_INR_tCO2"] <= emcp] if not macc_tbl_curr.empty else macc_tbl_curr, raw_dem_rep, emcp)
        rep_s1, rep_s2 = st.columns(2)
        with rep_s1:
            if rep_macc_ab > 0:
                _oa = (raw_dem_rep * emcp) / 1e7
                _ob = (rep_macc_cost + tot_purch_cost) / 1e7
                _sv = max(0.0, _oa - _ob)
                _ob_str = f"Net Gain ₹{abs(_ob):,.2f} Cr (OpEx Savings)" if _ob < 0 else f"₹{_ob:,.2f} Cr"
                st.success(f"**Executed Hybrid MACC ({rep_macc_ab:,.0f} tCO₂ abated):** Option A (100% Buy): ₹{_oa:,.2f} Cr vs. Option B (Hybrid): {_ob_str} → **Savings: ₹{_sv:,.2f} Cr**")
            elif tot_dem > 0 and _opt_abate_rep["abated_tco2"] > 0:
                _hyb_r = (_opt_abate_rep['abatement_cost_inr'] + _opt_abate_rep['purchase_cost_inr']) / 1e7
                _hyb_r_s = f"Net Gain ₹{abs(_hyb_r):,.2f} Cr" if _hyb_r < 0 else f"₹{_hyb_r:,.2f} Cr"
                st.info(f"**Optimal Sub-MCP MACC Benchmark (0 tCO₂ Locked Yet):** Potential to abate **{_opt_abate_rep['abated_tco2']:,.0f} tCO₂** in Tab 2; Option A ₹{(raw_dem_rep*emcp)/1e7:,.2f} Cr vs. Option B {_hyb_r_s} → **Potential Savings: ₹{_opt_abate_rep['net_savings_inr']/1e7:,.2f} Cr**")
        with rep_s2:
            _bank_rep = tot_sup * (float(banking_carry_pct) / 100.0)
            st.info(f"**CCC Inventory ({compliance_yr}):** Surplus: **{tot_sup:,.0f} CCC** | Banked ({banking_carry_pct}%): **{_bank_rep:,.0f} CCC** | Sellable: **{tot_sup - _bank_rep:,.0f} CCC** | Buy Needed: **{tot_dem:,.0f} CCC**")

        st.markdown("### SECTION II: Plant-by-Plant Compliance, MACC & Penalty Audit")
        df_audit = _build_exec_audit_df()
        if not df_audit.empty:
            st.dataframe(
                df_audit[[
                    "Reg_Number", "Plant", "Target_GEI", "Mode_GEI", "Variance_vs_Target_Pct",
                    "Actual_Production", "MACC_Abated_tCO2", "Mean_Net_Position_CCC",
                    "Expected_Purchases_Demand", "Expected_Credits_Surplus",
                    "Market_Cost_INR", "Surplus_Rev_INR", "Statutory_Penalty_INR"
                ]].rename(columns={
                    "Mode_GEI": "Proj/Actual GEI",
                    "Variance_vs_Target_Pct": "Var vs Target %",
                    "Actual_Production": "Output (t)",
                    "MACC_Abated_tCO2": "MACC Abated (t)",
                    "Mean_Net_Position_CCC": "Net CCC Balance",
                    "Expected_Purchases_Demand": "Buy CCCs",
                    "Expected_Credits_Surplus": "Surplus CCCs",
                    "Market_Cost_INR": "Buy Cost @ MCP (₹)",
                    "Surplus_Rev_INR": "Surplus Rev (₹)",
                    "Statutory_Penalty_INR": "2x Penalty Risk (₹)",
                }).style.format({
                    "Target_GEI": "{:.4f}", "Proj/Actual GEI": "{:.4f}", "Var vs Target %": "{:+.2f}%",
                    "Output (t)": "{:,.0f}", "MACC Abated (t)": "{:,.0f}", "Net CCC Balance": "{:+,.0f}",
                    "Buy CCCs": "{:,.0f}", "Surplus CCCs": "{:,.0f}",
                    "Buy Cost @ MCP (₹)": "₹{:,.0f}", "Surplus Rev (₹)": "₹{:,.0f}", "2x Penalty Risk (₹)": "₹{:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

        if not df_audit.empty:
            _tot_row_df = pd.DataFrame([{
                "Reg_Number": "PORTFOLIO TOTAL",
                "Plant": f"{len(df_audit)} Facilities",
                "Target_GEI": None, "Mode_GEI": None, "Variance_vs_Target_Pct": None,
                "Actual_Production": float(df_audit["Actual_Production"].sum()),
                "MACC_Abated_tCO2": float(df_audit["MACC_Abated_tCO2"].sum()),
                "Mean_Net_Position_CCC": float(df_audit["Mean_Net_Position_CCC"].sum()),
                "Expected_Purchases_Demand": float(df_audit["Expected_Purchases_Demand"].sum()),
                "Expected_Credits_Surplus": float(df_audit["Expected_Credits_Surplus"].sum()),
                "Market_Cost_INR": float(df_audit["Market_Cost_INR"].sum()),
                "Surplus_Rev_INR": float(df_audit["Surplus_Rev_INR"].sum()),
                "Statutory_Penalty_INR": float(df_audit["Statutory_Penalty_INR"].sum()),
            }])
            st.caption(f"**Portfolio Totals:** Output `{df_audit['Actual_Production'].sum():,.0f} t` | MACC Abated `{df_audit['MACC_Abated_tCO2'].sum():,.0f} tCO₂` | Net CCCs `{net_bal:+,.0f}` | Buy Outlay `₹{tot_purch_cost/1e7:,.2f} Cr` | Surplus Rev `₹{tot_surp_rev/1e7:,.2f} Cr` | 2x Penalty `₹{penalty_exposure/1e7:,.2f} Cr`")

        st.markdown("#### Statutory Compliance Timeline Milestones")
        st.markdown(
            """<div style="display:grid; grid-template-columns:repeat(5,1fr); gap:8px; margin-bottom:14px;">
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">30 APR 2026 • COMPLETED</div><div style="font-size:12px; font-weight:700; color:#0f172a;">Audit Approval</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">15 JUN 2026 • ACTIVE</div><div style="font-size:12px; font-weight:700; color:#0f172a;">Tranche 1 (35% Buy)</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">30 SEP 2026 • Q3 TARGET</div><div style="font-size:12px; font-weight:700; color:#0f172a;">MACC Retrofit</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">31 JUL 2027 • MANDATORY</div><div style="font-size:12px; font-weight:700; color:#0f172a;">BEE True-Up Filing</div></div>
<div style="background:#f0fdf4; border:1px solid #a7f3d0; border-radius:8px; padding:8px; text-align:center;"><div style="font-size:10px; font-weight:800; color:#047857;">31 DEC 2027 • DEDUCTION</div><div style="font-size:12px; font-weight:700; color:#0f172a;">EU CBAM Offset</div></div>
</div>""",
            unsafe_allow_html=True
        )

        st.markdown("### SECTION III: Macro Market Price Intelligence")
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
                _fig_rep_hist.add_vline(x=p90_val, line=dict(color="#dc2626", dash="dot"), annotation_text=f"P90 ₹{p90_val:,.0f}")
                _fig_rep_hist.update_layout(title="2. Clearing Price Clustering (5,000 Auctions)", xaxis_title="Price Tick (₹)", yaxis_title="Probability (%)", template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
                st.plotly_chart(_fig_rep_hist, use_container_width=True)

        if rep_mcps is not None and len(rep_mcps) > 0:
            _s_m_rep = np.sort(rep_mcps)
            _cdf_rep = np.arange(1, len(_s_m_rep) + 1) / len(_s_m_rep) * 100.0
            _fig_rep_cdf = go.Figure()
            _fig_rep_cdf.add_trace(go.Scatter(x=_s_m_rep, y=_cdf_rep, mode="lines", name="Confidence Curve", line=dict(color="#7c3aed", width=2.8)))
            _fig_rep_cdf.add_vline(x=p50_val, line=dict(color="#059669", dash="dash"), annotation_text=f"50/50 Price ₹{p50_val:,.0f}")
            _fig_rep_cdf.add_vline(x=p90_val, line=dict(color="#dc2626", dash="dot"), annotation_text=f"90% Safe Cap ₹{p90_val:,.0f}")
            _fig_rep_cdf.update_layout(title="3. Budget Confidence Curve (Cumulative CDF for CFO Provisioning)", xaxis_title="Credit Price (₹/CCC)", yaxis_title="Confidence Level (%)", template=get_plotly_template(), height=310, margin=dict(t=40, b=20))
            st.plotly_chart(_fig_rep_cdf, use_container_width=True)

        st.markdown("### SECTION IV: Treasury Risk Drivers, Tranches & Ceiling Exposure")
        _base_o = (tot_dem * emcp) / 1e7
        _sens_r = [
            ("Demand Shock (±10% Output)", (tot_dem * 1.10 * emcp)/1e7 - _base_o if tot_dem > 0 else 0.25, -(_base_o - (tot_dem * 0.90 * emcp)/1e7) if tot_dem > 0 else -0.25),
            ("Price Squeeze (P90 vs MCP)", (tot_dem * p90_val)/1e7 - _base_o if tot_dem > 0 else 0.2, -(_base_o - (tot_dem * p50_val)/1e7) if tot_dem > 0 else -0.1),
            ("Banking Shock (Supply Withheld)", max(_base_o, 0.5) * 0.22, -max(_base_o, 0.5) * 0.12),
            ("Capex Delay (+6M Lag)", max(_base_o, 0.5) * 0.18, -max(_base_o, 0.5) * 0.08),
            ("Target Tightening (+1.5%/yr)", max(_base_o, 0.5) * 0.15, -max(_base_o, 0.5) * 0.06),
        ]
        tr_c1, tr_c2 = st.columns(2)
        with tr_c1:
            _fig_rtor = go.Figure()
            _fig_rtor.add_trace(go.Bar(y=[x[0] for x in _sens_r], x=[max(0.01, float(x[1])) for x in _sens_r], orientation="h", name="Risk (+₹ Cr)", marker_color="#dc2626"))
            _fig_rtor.add_trace(go.Bar(y=[x[0] for x in _sens_r], x=[-max(0.01, abs(float(x[2]))) for x in _sens_r], orientation="h", name="Savings (-₹ Cr)", marker_color="#059669"))
            _fig_rtor.update_layout(title="4. Top 5 Treasury Budget Drivers", barmode="relative", xaxis_title="₹ Crores", yaxis=dict(autorange="reversed"), template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
            st.plotly_chart(_fig_rtor, use_container_width=True)
        with tr_c2:
            _qm_rep = ["Aug (Q1 Open)", "Oct (Q1 Close)", "Dec (Q2 Mid)", "Feb (Q3 Pre)", "Apr (Q3 Close)", "Jun (True-Up)", "Jul 31 (BEE)"]
            _smcp_rep = [p50_val * 0.96, p50_val, emcp * 0.98, emcp, emcp * 1.06, p90_val * 0.92, p90_val]
            _tr_rep = [35.0, 0.0, 35.0, 0.0, 30.0, 0.0, 0.0]
            _fig_rtr = make_subplots(specs=[[{"secondary_y": True}]])
            _fig_rtr.add_trace(go.Bar(x=_qm_rep, y=_tr_rep, name="Buying Tranche (%)", marker_color="#0284c7", opacity=0.85), secondary_y=False)
            _fig_rtr.add_trace(go.Scatter(x=_qm_rep, y=_smcp_rep, mode="lines+markers", name="Exchange Price (₹/CCC)", line=dict(color="#e11d48", width=2.5)), secondary_y=True)
            _fig_rtr.add_hline(y=p90_val, line=dict(color="#dc2626", dash="dash"), annotation_text=f"P90 ₹{p90_val:.0f}", secondary_y=True)
            _fig_rtr.update_layout(title="5. Quarterly Buying Windows (35% / 35% / 30%)", template=get_plotly_template(), height=320, margin=dict(t=40, b=20))
            _fig_rtr.update_yaxes(title_text="Tranche %", secondary_y=False, range=[0, 60])
            _fig_rtr.update_yaxes(title_text="₹/CCC", secondary_y=True)
            st.plotly_chart(_fig_rtr, use_container_width=True)

        st.markdown(
            f"""<div style="background:#f0fdf4; border:1.5px solid #047857; border-radius:10px; padding:14px 18px; margin-bottom:14px;">
<div style="font-size:13px; font-weight:800; color:#064e3b; margin-bottom:6px;">QUARTERLY TRANCHE &amp; CEILING STRESS SUMMARY</div>
<div style="font-size:13px; color:#1e293b; line-height:1.6;">
• <b>Tranche 1 (35% Q1 Aug–Oct):</b> Buy <b>{tot_dem*0.35:,.0f} CCC</b> (~₹{(tot_dem*0.35*p50_val)/1e7:,.2f} Cr @ ~₹{p50_val:,.0f})  |  
<b>Tranches 2 &amp; 3 (35% Q2 + 30% Q3):</b> Buy <b>{tot_dem*0.65:,.0f} CCC</b> (~₹{(tot_dem*0.65*emcp)/1e7:,.2f} Cr @ ~₹{emcp:,.0f})<br>
• <b>At Price Ceiling (₹{corp_price_cap:,.0f}/CCC):</b> Max capped outlay = <b>₹{cap_outlay_rep/1e7:,.2f} Cr</b> vs. 2x Penalty <b>₹{penalty_exposure/1e7:,.2f} Cr</b>  |  
<b>Phased Buying Savings:</b> ~14–18% (~₹{(tot_purch_cost*0.16)/1e7:,.2f} Cr) vs. June/July spot scramble.
</div>
</div>""",
            unsafe_allow_html=True
        )

        st.markdown("### SECTION V: MACC Capital Roadmap & Prioritized Schedule")
        if macc_tbl_curr is not None and not macc_tbl_curr.empty:
            _ms_rep = macc_tbl_curr.dropna(subset=["Cost_INR_tCO2"]).sort_values("Cost_INR_tCO2").head(8).copy()
            _ms_rep["Recommendation"] = np.where(_ms_rep["Cost_INR_tCO2"] <= emcp, "Abate Internally", "Buy Market CCCs")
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
            st.dataframe(
                _ms_rep[["Lever", "Category", "Cost_INR_tCO2", "Plant_Abatement_Capacity_tCO2", "Recommendation"]].rename(columns={
                    "Lever": "Abatement Technology",
                    "Cost_INR_tCO2": "Cost (₹/tCO₂)",
                    "Plant_Abatement_Capacity_tCO2": "Portfolio Capacity (tCO₂)",
                }).style.format({"Cost (₹/tCO₂)": "₹{:,.0f}", "Portfolio Capacity (tCO₂)": "{:,.0f}"}),
                use_container_width=True, hide_index=True
            )

        st.markdown("### SECTION VI: 2024–2030 Decarbonisation Roadmap")
        _years_rep = ["2024", "2025", "2026", "2027", "2028", "2029", "2030"]
        _fig_rep_dc = go.Figure()
        for _, _dr in decarb_table.head(8).iterrows():
            _ys = [_dr["2024_Base"], _dr["2025_Mid"], _dr["2026_Target"], _dr["2027_Proj"], _dr["2028_Proj"], _dr["2029_Proj"], _dr["2030_Target"]]
            _fig_rep_dc.add_trace(go.Scatter(x=_years_rep, y=_ys, mode="lines+markers", name=str(_dr["Reg_Number"])))
        _fig_rep_dc.update_layout(title=f"{comp} — Multi-Year Statutory GEI Tightening Trajectory (2024–2030)", xaxis=dict(type="category"), yaxis_title="GHG Intensity (tCO₂/t)", template=get_plotly_template(), height=340, margin=dict(t=40, b=20))
        st.plotly_chart(_fig_rep_dc, use_container_width=True)
        st.dataframe(
            decarb_table.style.format({
                "2024_Base": "{:.4f}", "2025_Mid": "{:.4f}", "2026_Target": "{:.4f}",
                "Current_Actual_Proj_GEI": "{:.4f}", "Variance_vs_Target_Pct": "{:+.2f}%",
                "2027_Proj": "{:.4f}", "2028_Proj": "{:.4f}", "2029_Proj": "{:.4f}", "2030_Target": "{:.4f}",
                "Reduction_to_2030_Pct": "{:.2f}%", "Cumulative_CO2_Abatement_t": "{:,.0f}",
            }),
            use_container_width=True, hide_index=True
        )

        st.markdown("### SECTION VII: EU CBAM Article 9 Deduction & Executive Sign-Off")
        _eur_m_rep = emcp / 90.0
        _cb_rep_df = pd.DataFrame([
            {"Regulatory Mechanism": "Scope 1 Direct Process", "EU ETS Benchmark": "€85.00 / t (~₹7,650)", "Indian CCTS Credit": f"₹{emcp:,.0f}/CCC (€{_eur_m_rep:.1f})", "Eligible Article 9 Deduction": f"100% Paid Deducted (-€{_eur_m_rep:.1f})"},
            {"Regulatory Mechanism": "Scope 2 Grid Power", "EU ETS Benchmark": "Excluded EU Phase-1", "Indian CCTS Credit": "Covered in Indian CCTS", "Eligible Article 9 Deduction": "Full Domestic Credit Shield"},
            {"Regulatory Mechanism": "Surrender Certificate", "EU ETS Benchmark": "EU Registry Deficit", "Indian CCTS Credit": "BEE CCC Surrender", "Eligible Article 9 Deduction": f"Net Offset (€85 - €{_eur_m_rep:.1f}/t)"},
        ])
        st.dataframe(_cb_rep_df, use_container_width=True, hide_index=True)
        st.markdown(
            f"""<div style="background:#f0fdf4; border:1.5px solid #047857; border-radius:10px; padding:14px 18px; margin-top:10px; margin-bottom:14px;">
<div style="font-size:12px; font-weight:800; color:#064e3b; margin-bottom:8px;">EXECUTIVE BOARD SIGN-OFF &amp; AUDIT CLEARANCE (CLIMACTIO SERVICES PRIVATE LIMITED)</div>
<div style="display:grid; grid-template-columns:repeat(3,1fr); gap:12px; font-size:12px; color:#334155;">
<div><b>CHIEF FINANCIAL OFFICER (CFO)</b><br>Sanctioned Cap: ₹{p90_val:,.0f}/CCC<br>Sign: _____________________</div>
<div><b>HEAD OF ESG &amp; OPERATIONS</b><br>DC Surrender Compliance Directive<br>Sign: _____________________</div>
<div><b>ACCREDITED CARBON AUDITOR</b><br>BEE Verification Protocol Clear<br>Sign: _____________________</div>
</div></div>""",
            unsafe_allow_html=True
        )

        st.download_button(
            f"📥 Download {comp} Complete 7-Page Advisory Report (PDF)",
            pdf_report_bytes,
            f"{comp}_CCTS_Commercial_Advisory_Report.pdf",
            "application/pdf",
            type="primary",
            use_container_width=True,
            key="corp_pdf_download_bottom"
        )

    # Tab 9: Multi-Year Decarbonization & CCTS Compliance Data Intake Form (2027–2029)
    elif active_tab == NAV_TABS[9]:
        comp_sec = my_active_plants["Sector"].iloc[0] if "Sector" in my_active_plants.columns and not my_active_plants.empty else "Cement"

        render_tab_guide(
            f"Multi-Year Decarbonization & CCTS Compliance Data Intake Form (2027–2029) — {comp_sec} Sector",
            f"Official Data Intake & Trajectory Filing Protocol — {comp_sec} Industrial Benchmark Template",
            """### 📋 Operational Guide: Data Intake Protocol
**Overview**:
Official digital submission interface for plant energy managers, chief engineers, and accredited energy auditors to submit verified annual operational data.

#### 📝 Submission Scope:
- **Facility Identification**: Verification of BEE registration number, sector, and commercial capacity.
- **Operational Figures**: Annual raw production volume, specific power consumption, and thermal energy consumption.
- **Decarbonisation Milestones**: Planned commissioning dates for WHR, biomass boilers, solar PPAs, or process optimization.
- **Sync to Admin Vault**: Submissions are cryptographically stamped and automatically routed to the Climactio Administrative Intake Hub for analysis and filing."""
        )
        st.caption(f"Official Data Intake & Trajectory Filing Protocol — {comp_sec} Industrial Benchmark Template")
        st.info(f"ℹ️ Complete this official template tailored for the **{comp_sec}** sector to submit multi-year production forecasts, technology decarbonization milestones, capex commissioning pipelines, and treasury compliance strategy. Submitted filings automatically sync with the Climactio Administrative Intake Hub.")

        intake_dir = os.path.join(CONFIG_DIR, "intake_submissions")
        os.makedirs(intake_dir, exist_ok=True)

        # Check if already submitted
        safe_c_check = "".join(ch if ch.isalnum() else "_" for ch in str(comp))
        comp_subs = [f for f in glob.glob(os.path.join(intake_dir, "*.json")) if f"intake_{safe_c_check}" in f]
        latest_sub_data = {}
        if comp_subs:
            try:
                with open(sorted(comp_subs)[-1], "r", encoding="utf-8") as f_curr_sub:
                    latest_sub_data = json.load(f_curr_sub)
            except Exception:
                latest_sub_data = {}

        # BEE Statutory Compliance Readiness Assessment
        readiness_score = 45  # baseline registration credit
        if not my_active_plants.empty:
            readiness_score += 15
        if comp_subs:
            readiness_score += 20
            if latest_sub_data.get("capex_inr_cr", 0) > 0:
                readiness_score += 10
            if latest_sub_data.get("signature"):
                readiness_score += 10
        readiness_score = min(readiness_score, 100)

        if readiness_score >= 85:
            tier_badge = "🟢 AAA — Fully Compliance Ready & Protected"
            tier_color = "#059669"
            tier_desc = "Official compliance dossier active. Zero non-compliance penalty exposure under CCTS Gazette Schedule II."
        elif readiness_score >= 60:
            tier_badge = "🟡 AA — Substantially Compliant (Pending Final Board Sign-off)"
            tier_color = "#d97706"
            tier_desc = "Baseline data established. Multi-year capex and authorized executive sign-off required to finalize readiness."
        else:
            tier_badge = "🔴 BB — Preliminary Regulatory Filing Stage"
            tier_color = "#dc2626"
            tier_desc = "Incomplete submission on record. Submit multi-year trajectory to establish verified compliance status."

        st.markdown("---")
        rg_c1, rg_c2 = st.columns([1.2, 2.8])
        with rg_c1:
            st.metric("BEE Statutory Readiness Rating", f"{readiness_score}%", help="Calculated based on Bureau of Energy Efficiency (BEE) statutory reporting and verification audit readiness.")
            st.progress(readiness_score / 100.0)
        with rg_c2:
            st.markdown(f"**Regulatory Certification Tier:** <span style='color:{tier_color}; font-weight:700; font-size:1.05rem;'>{tier_badge}</span>", unsafe_allow_html=True)
            st.caption(tier_desc)

        # Board Submission Dossier Export
        tot_active_prod = float(my_active_plants["Actual_Production"].sum() if "Actual_Production" in my_active_plants.columns else (my_active_plants["Base_Production"].sum() if "Base_Production" in my_active_plants.columns else 0.0))
        net_pos_val = float(my_active_plants["Net_Credits"].sum()) if "Net_Credits" in my_active_plants.columns else (float(rep_sum.get("total_mean_net", 0.0)) if "rep_sum" in locals() and rep_sum else 0.0)

        dossier_rows = [
            {"Parameter": "Obligated Entity (Company)", "Statutory Value": str(comp)},
            {"Parameter": "Industrial Sector", "Statutory Value": f"{comp_sec} (Schedule I)"},
            {"Parameter": "BEE Compliance Readiness Score", "Statutory Value": f"{readiness_score}% ({tier_badge})"},
            {"Parameter": "Number of Registered Facilities", "Statutory Value": str(len(my_active_plants))},
            {"Parameter": "Cumulative Annual Baseline Production", "Statutory Value": f"{tot_active_prod:,.2f} Units"},
            {"Parameter": "Net CCTS Position (2026)", "Statutory Value": f"{net_pos_val:+,.0f} CCCs"},
            {"Parameter": "Projected Capex Commitment (2027-2029)", "Statutory Value": f"₹{latest_sub_data.get('capex_inr_cr', 'Pending')} Cr"},
            {"Parameter": "Abatement Technology Pipeline", "Statutory Value": str(latest_sub_data.get('expansion_details', 'Pending submission'))},
            {"Parameter": "Authorized Submitting Official", "Statutory Value": str(latest_sub_data.get('signature', 'Pending executive sign-off'))},
            {"Parameter": "Statutory Filing Reference", "Statutory Value": latest_sub_data.get('id', 'DRAFT_STATUS_PENDING_SUBMISSION')},
            {"Parameter": "Audit Readiness Verification Date", "Statutory Value": datetime.date.today().strftime("%Y-%m-%d")}
        ]
        df_dossier = pd.DataFrame(dossier_rows)
        dossier_csv = df_dossier.to_csv(index=False).encode("utf-8")

        st.download_button(
            "📥 Download Official Board Submission Dossier (CSV)",
            dossier_csv,
            f"{comp}_Official_Board_Submission_Dossier_2026.csv",
            "text/csv",
            key="btn_download_board_dossier",
            use_container_width=True
        )

        if comp_subs:
            st.success(f"🟢 **Active Submission On Record**: Found {len(comp_subs)} filing(s) for **{comp}** in the Climactio Administrative Registry.")
            with st.expander("📄 View Most Recent Intake Submission on File"):
                try:
                    with open(sorted(comp_subs)[-1], "r", encoding="utf-8") as f_curr_sub:
                        curr_sub_json = json.load(f_curr_sub)
                        st.json(curr_sub_json)
                except Exception:
                    pass

        st.markdown("---")
        with st.form("form_company_intake_template"):
            st.markdown(f"#### Client & Obligated Entity Profile — {comp_sec} Sector")
            p_c1, p_c2 = st.columns(2)
            p_c1.text_input("Client / Company Name", value=str(comp), disabled=True)
            p_c2.text_input("Industrial Sector", value=f"{comp_sec} Industry (CCTS Schedule I)", disabled=True)
            
            p_c3, p_c4 = st.columns(2)
            designated_resp = p_c3.text_input("Designated Respondent (Name & Title)", placeholder="e.g. Vikram Sharma, Chief Sustainability Officer")
            resp_email = p_c4.text_input("Official Corporate Email", placeholder="e.g. sustainability@company.com")
            
            rep_plants_list = [f"{r['Plant']} ({r['Reg_Number']})" for _, r in my_active_plants.iterrows()]
            st.text_input("Reporting Installations Covered", value=", ".join(rep_plants_list[:3]) + (f" (+{len(rep_plants_list)-3} more)" if len(rep_plants_list) > 3 else ""), disabled=True)

            st.markdown("#### Section 1: Production & Capacity Growth Outlook")
            if comp_sec == "Cement":
                cap_unit = "Mtpa Clinker / Cement"
                exp_placeholder = "e.g. Line-3 Brownfield Expansion: 2.2 Mtpa clinker capacity, Commercial Operations Date: Q3 2028."
            elif comp_sec == "Pulp & Paper":
                cap_unit = "ktpa Finished Paper & Board"
                exp_placeholder = "e.g. Machine 4 Modernization: 150 ktpa packaging board, Commissioning: Q2 2028."
            elif comp_sec == "Chlor-Alkali":
                cap_unit = "TPD / ktpa Caustic Soda (100% NaOH basis)"
                exp_placeholder = "e.g. Cell House Expansion: 350 TPD caustic soda capacity, Commissioning: Q1 2028."
            elif comp_sec == "Aluminium":
                cap_unit = "ktpa Primary Aluminium Ingot"
                exp_placeholder = "e.g. Potline 3 Brownfield Expansion: 250 ktpa primary ingot, Commissioning: Q4 2028."
            else:
                cap_unit = "Mtpa Crude Steel / Output"
                exp_placeholder = "e.g. DRI-EAF Line 2: 1.5 Mtpa crude steel capacity, Commissioning: Q3 2028."

            st.caption(f"Scale future production output ({cap_unit}) and accurately calculate baseline intensity trajectories.")
            s1_c1, s1_c2 = st.columns(2)
            prod_cagr_val = s1_c1.slider("1. Projected Compound Annual Growth Rate (CAGR % for 2026–2029)", 0.0, 15.0, 4.5, 0.25)
            annual_growth_pct = s1_c2.number_input("2. Target 2027 Production Growth (% over 2026)", min_value=-10.0, max_value=30.0, value=5.0, step=0.5)

            expansions_text = st.text_area(
                f"3. Planned Greenfield or Brownfield Expansions (Installation ID / Location, Additional Capacity in {cap_unit}, Expected COD)",
                placeholder=exp_placeholder
            )

            # Section 2: Decarbonization Roadmap (Sector-Specific)
            sector_metrics_collected = {}

            if comp_sec == "Cement":
                st.markdown("#### Section 2: Decarbonization Roadmap — Alternative Fuels & Energy Efficiency (Cement Sector)")
                st.caption("Thermal Substitution Rate (TSR %), Clinker Factor Optimization, WHRS, and Renewable Energy integration.")
                
                st.markdown("**A. Thermal Substitution Rate (TSR % from Alternative Fuels & Raw Materials):**")
                tsr_c1, tsr_c2, tsr_c3, tsr_c4 = st.columns(4)
                tsr_26 = tsr_c1.number_input("Current 2026 TSR (%)", min_value=0.0, max_value=100.0, value=12.0, step=0.5)
                tsr_27 = tsr_c2.number_input("2027 Projected TSR (%)", min_value=0.0, max_value=100.0, value=16.0, step=0.5)
                tsr_28 = tsr_c3.number_input("2028 Projected TSR (%)", min_value=0.0, max_value=100.0, value=20.0, step=0.5)
                tsr_29 = tsr_c4.number_input("2029 Projected TSR (%)", min_value=0.0, max_value=100.0, value=25.0, step=0.5)

                st.markdown("**B. Clinker Factor Trajectory (% Clinker in Cement — Blended Cements PPC/PSC):**")
                cf_c1, cf_c2, cf_c3, cf_c4 = st.columns(4)
                cf_26 = cf_c1.number_input("2026 Clinker Factor (%)", min_value=40.0, max_value=95.0, value=74.0, step=0.5)
                cf_27 = cf_c2.number_input("2027 Clinker Factor (%)", min_value=40.0, max_value=95.0, value=71.0, step=0.5)
                cf_28 = cf_c3.number_input("2028 Clinker Factor (%)", min_value=40.0, max_value=95.0, value=68.0, step=0.5)
                cf_29 = cf_c4.number_input("2029 Clinker Factor (%)", min_value=40.0, max_value=95.0, value=65.0, step=0.5)

                w_c1, w_c2 = st.columns(2)
                whrs_mw = w_c1.number_input("Planned Waste Heat Recovery (WHRS) Capacity Additions (MW)", min_value=0.0, max_value=250.0, value=25.0, step=1.0)
                whrs_cod = w_c2.selectbox("WHRS Commissioning Target Horizon", ["2026/27", "2027/28", "2028/29", "2029/30"])

                re_c1, re_c2, re_c3 = st.columns(3)
                re_27 = re_c1.slider("2027 Renewable Power Target (%)", 0.0, 100.0, 35.0, 5.0)
                re_28 = re_c2.slider("2028 Renewable Power Target (%)", 0.0, 100.0, 50.0, 5.0)
                re_29 = re_c3.slider("2029 Renewable Power Target (%)", 0.0, 100.0, 65.0, 5.0)

                sector_metrics_collected = {
                    "tsr_pct": {"2026": float(tsr_26), "2027": float(tsr_27), "2028": float(tsr_28), "2029": float(tsr_29)},
                    "clinker_factor_pct": {"2026": float(cf_26), "2027": float(cf_27), "2028": float(cf_28), "2029": float(cf_29)},
                    "whrs_mw": float(whrs_mw), "whrs_cod": str(whrs_cod),
                    "power_green_pct": {"2027": float(re_27), "2028": float(re_28), "2029": float(re_29)}
                }

            elif comp_sec == "Pulp & Paper":
                st.markdown("#### Section 2: Decarbonization Roadmap — Biomass, Recovery Boiler & Steam (Pulp & Paper Sector)")
                st.caption("Biomass fuel substitution, recovery boiler efficiency, specific steam consumption, and CHP cogeneration.")

                st.markdown("**A. Boiler Biomass & Agro-Residue Fuel Substitution Rate (% in Multi-Fuel Boilers):**")
                bm_c1, bm_c2, bm_c3, bm_c4 = st.columns(4)
                bm_26 = bm_c1.number_input("Current 2026 Biomass Mix (%)", min_value=0.0, max_value=100.0, value=25.0, step=1.0)
                bm_27 = bm_c2.number_input("2027 Projected Biomass (%)", min_value=0.0, max_value=100.0, value=35.0, step=1.0)
                bm_28 = bm_c3.number_input("2028 Projected Biomass (%)", min_value=0.0, max_value=100.0, value=50.0, step=1.0)
                bm_29 = bm_c4.number_input("2029 Projected Biomass (%)", min_value=0.0, max_value=100.0, value=65.0, step=1.0)

                st.markdown("**B. Specific Steam Consumption Reduction (t Steam / t Paper Target):**")
                st_c1, st_c2, st_c3, st_c4 = st.columns(4)
                st_26 = st_c1.number_input("2026 Specific Steam (t/t)", min_value=2.0, max_value=12.0, value=6.8, step=0.1)
                st_27 = st_c2.number_input("2027 Specific Steam (t/t)", min_value=2.0, max_value=12.0, value=6.2, step=0.1)
                st_28 = st_c3.number_input("2028 Specific Steam (t/t)", min_value=2.0, max_value=12.0, value=5.7, step=0.1)
                st_29 = st_c4.number_input("2029 Specific Steam (t/t)", min_value=2.0, max_value=12.0, value=5.2, step=0.1)

                chp_c1, chp_c2 = st.columns(2)
                chp_mw = chp_c1.number_input("Planned High-Efficiency CHP / Turbine Cogeneration (MW)", min_value=0.0, max_value=150.0, value=20.0, step=1.0)
                chp_cod = chp_c2.selectbox("CHP Commissioning Target Horizon", ["2026/27", "2027/28", "2028/29", "2029/30"])

                re_c1, re_c2, re_c3 = st.columns(3)
                re_27 = re_c1.slider("2027 Green Power / Solar PPA Target (%)", 0.0, 100.0, 30.0, 5.0)
                re_28 = re_c2.slider("2028 Green Power / Solar PPA Target (%)", 0.0, 100.0, 45.0, 5.0)
                re_29 = re_c3.slider("2029 Green Power / Solar PPA Target (%)", 0.0, 100.0, 60.0, 5.0)

                sector_metrics_collected = {
                    "biomass_sub_pct": {"2026": float(bm_26), "2027": float(bm_27), "2028": float(bm_28), "2029": float(bm_29)},
                    "specific_steam_t_t": {"2026": float(st_26), "2027": float(st_27), "2028": float(st_28), "2029": float(st_29)},
                    "chp_mw": float(chp_mw), "chp_cod": str(chp_cod),
                    "power_green_pct": {"2027": float(re_27), "2028": float(re_28), "2029": float(re_29)},
                    "tsr_pct": {"2026": float(bm_26), "2027": float(bm_27), "2028": float(bm_28), "2029": float(bm_29)},
                    "whrs_mw": float(chp_mw)
                }

            elif comp_sec == "Chlor-Alkali":
                st.markdown("#### Section 2: Decarbonization Roadmap — Membrane Cell Efficiency & Hydrogen (Chlor-Alkali Sector)")
                st.caption("Membrane cell specific electrical consumption, byproduct hydrogen utilization, and MVR evaporation.")

                st.markdown("**A. Membrane Cell Specific Power Consumption Target (kWh / t NaOH):**")
                mc_c1, mc_c2, mc_c3, mc_c4 = st.columns(4)
                mc_26 = mc_c1.number_input("Current 2026 Cell SEC (kWh/t)", min_value=1600.0, max_value=3000.0, value=2180.0, step=10.0)
                mc_27 = mc_c2.number_input("2027 Target SEC (kWh/t)", min_value=1600.0, max_value=3000.0, value=2120.0, step=10.0)
                mc_28 = mc_c3.number_input("2028 Target SEC (kWh/t)", min_value=1600.0, max_value=3000.0, value=2060.0, step=10.0)
                mc_29 = mc_c4.number_input("2029 Target SEC (kWh/t)", min_value=1600.0, max_value=3000.0, value=2010.0, step=10.0)

                st.markdown("**B. Byproduct Hydrogen (H₂) Utilization Rate (% Utilized in Boilers/Chemicals vs Vented):**")
                h2_c1, h2_c2, h2_c3, h2_c4 = st.columns(4)
                h2_26 = h2_c1.number_input("2026 H₂ Utilization (%)", min_value=50.0, max_value=100.0, value=80.0, step=1.0)
                h2_27 = h2_c2.number_input("2027 H₂ Utilization (%)", min_value=50.0, max_value=100.0, value=86.0, step=1.0)
                h2_28 = h2_c3.number_input("2028 H₂ Utilization (%)", min_value=50.0, max_value=100.0, value=92.0, step=1.0)
                h2_29 = h2_c4.number_input("2029 H₂ Utilization (%)", min_value=50.0, max_value=100.0, value=98.0, step=1.0)

                mvr_c1, mvr_c2 = st.columns(2)
                mvr_mw = mvr_c1.number_input("Planned Mechanical Vapor Recompression (MVR) / Evaporation Heat Recovery (t steam saved/hr)", min_value=0.0, max_value=100.0, value=15.0, step=1.0)
                mvr_cod = mvr_c2.selectbox("MVR Commissioning Target Horizon", ["2026/27", "2027/28", "2028/29", "2029/30"])

                re_c1, re_c2, re_c3 = st.columns(3)
                re_27 = re_c1.slider("2027 Renewable Open Access Power Target (%)", 0.0, 100.0, 40.0, 5.0)
                re_28 = re_c2.slider("2028 Renewable Open Access Power Target (%)", 0.0, 100.0, 55.0, 5.0)
                re_29 = re_c3.slider("2029 Renewable Open Access Power Target (%)", 0.0, 100.0, 70.0, 5.0)

                sector_metrics_collected = {
                    "membrane_kwh_t_naoh": {"2026": float(mc_26), "2027": float(mc_27), "2028": float(mc_28), "2029": float(mc_29)},
                    "hydrogen_utilization_pct": {"2026": float(h2_26), "2027": float(h2_27), "2028": float(h2_28), "2029": float(h2_29)},
                    "mvr_steam_saved_t_hr": float(mvr_mw), "mvr_cod": str(mvr_cod),
                    "power_green_pct": {"2027": float(re_27), "2028": float(re_28), "2029": float(re_29)},
                    "tsr_pct": {"2026": float(h2_26), "2027": float(h2_27), "2028": float(h2_28), "2029": float(h2_29)},
                    "whrs_mw": float(mvr_mw)
                }

            elif comp_sec == "Aluminium":
                st.markdown("#### Section 2: Decarbonization Roadmap — Smelting Potline & Anode Efficiency (Aluminium Sector)")
                st.caption("Potline specific electrical power, anode carbon consumption rate, refinery WHRS, and round-the-clock green power.")

                st.markdown("**A. Smelting Potline Specific Electrical Energy Consumption (kWh / t Aluminium):**")
                al_c1, al_c2, al_c3, al_c4 = st.columns(4)
                al_26 = al_c1.number_input("Current 2026 Potline SEC (kWh/t)", min_value=11000.0, max_value=17000.0, value=14300.0, step=50.0)
                al_27 = al_c2.number_input("2027 Target Potline SEC (kWh/t)", min_value=11000.0, max_value=17000.0, value=14000.0, step=50.0)
                al_28 = al_c3.number_input("2028 Target Potline SEC (kWh/t)", min_value=11000.0, max_value=17000.0, value=13700.0, step=50.0)
                al_29 = al_c4.number_input("2029 Target Potline SEC (kWh/t)", min_value=11000.0, max_value=17000.0, value=13400.0, step=50.0)

                st.markdown("**B. Net Anode Carbon Consumption Rate (kg Carbon / t Aluminium):**")
                an_c1, an_c2, an_c3, an_c4 = st.columns(4)
                an_26 = an_c1.number_input("2026 Anode Carbon (kg/t)", min_value=350.0, max_value=550.0, value=435.0, step=1.0)
                an_27 = an_c2.number_input("2027 Anode Carbon (kg/t)", min_value=350.0, max_value=550.0, value=425.0, step=1.0)
                an_28 = an_c3.number_input("2028 Anode Carbon (kg/t)", min_value=350.0, max_value=550.0, value=415.0, step=1.0)
                an_29 = an_c4.number_input("2029 Anode Carbon (kg/t)", min_value=350.0, max_value=550.0, value=408.0, step=1.0)

                ref_c1, ref_c2 = st.columns(2)
                ref_mw = ref_c1.number_input("Planned Alumina Refinery WHRS / Heat Recovery Additions (MW eq)", min_value=0.0, max_value=200.0, value=30.0, step=1.0)
                ref_cod = ref_c2.selectbox("Refinery WHRS Commissioning Target Horizon", ["2026/27", "2027/28", "2028/29", "2029/30"])

                re_c1, re_c2, re_c3 = st.columns(3)
                re_27 = re_c1.slider("2027 Round-the-Clock (RTC) Green Power Target (%)", 0.0, 100.0, 25.0, 5.0)
                re_28 = re_c2.slider("2028 RTC Green Power Target (%)", 0.0, 100.0, 40.0, 5.0)
                re_29 = re_c3.slider("2029 RTC Green Power Target (%)", 0.0, 100.0, 55.0, 5.0)

                sector_metrics_collected = {
                    "potline_sec_kwh_t_al": {"2026": float(al_26), "2027": float(al_27), "2028": float(al_28), "2029": float(al_29)},
                    "anode_carbon_kg_t_al": {"2026": float(an_26), "2027": float(an_27), "2028": float(an_28), "2029": float(an_29)},
                    "refinery_whrs_mw": float(ref_mw), "refinery_cod": str(ref_cod),
                    "power_green_pct": {"2027": float(re_27), "2028": float(re_28), "2029": float(re_29)},
                    "tsr_pct": {"2026": 0.0, "2027": 0.0, "2028": 0.0, "2029": 0.0},
                    "whrs_mw": float(ref_mw)
                }

            else:
                st.markdown("#### Section 2: Decarbonization Roadmap — Process Efficiency & Heat Recovery")
                st.caption("Low-carbon charge mix, process specific energy consumption, top gas/waste heat recovery, and green power.")

                st.markdown("**A. Low-Carbon Process / Charge Mix Improvement (%):**")
                sc_c1, sc_c2, sc_c3, sc_c4 = st.columns(4)
                sc_26 = sc_c1.number_input("Current 2026 Mix (%)", min_value=0.0, max_value=100.0, value=15.0, step=1.0)
                sc_27 = sc_c2.number_input("2027 Target Mix (%)", min_value=0.0, max_value=100.0, value=22.0, step=1.0)
                sc_28 = sc_c3.number_input("2028 Target Mix (%)", min_value=0.0, max_value=100.0, value=30.0, step=1.0)
                sc_29 = sc_c4.number_input("2029 Target Mix (%)", min_value=0.0, max_value=100.0, value=40.0, step=1.0)

                st.markdown("**B. Specific Energy Consumption Target (Gcal / t Output):**")
                sec_c1, sec_c2, sec_c3, sec_c4 = st.columns(4)
                sec_26 = sec_c1.number_input("2026 SEC (Gcal/t)", min_value=1.0, max_value=20.0, value=6.2, step=0.1)
                sec_27 = sec_c2.number_input("2027 SEC (Gcal/t)", min_value=1.0, max_value=20.0, value=5.9, step=0.1)
                sec_28 = sec_c3.number_input("2028 SEC (Gcal/t)", min_value=1.0, max_value=20.0, value=5.6, step=0.1)
                sec_29 = sec_c4.number_input("2029 SEC (Gcal/t)", min_value=1.0, max_value=20.0, value=5.3, step=0.1)

                wh_c1, wh_c2 = st.columns(2)
                wh_mw = wh_c1.number_input("Planned Waste Heat Recovery / Top Gas Turbine (MW)", min_value=0.0, max_value=200.0, value=20.0, step=1.0)
                wh_cod = wh_c2.selectbox("WHRS Commissioning Horizon", ["2026/27", "2027/28", "2028/29", "2029/30"])

                re_c1, re_c2, re_c3 = st.columns(3)
                re_27 = re_c1.slider("2027 Renewable Energy Target (%)", 0.0, 100.0, 30.0, 5.0)
                re_28 = re_c2.slider("2028 Renewable Energy Target (%)", 0.0, 100.0, 45.0, 5.0)
                re_29 = re_c3.slider("2029 Renewable Energy Target (%)", 0.0, 100.0, 60.0, 5.0)

                sector_metrics_collected = {
                    "process_charge_mix_pct": {"2026": float(sc_26), "2027": float(sc_27), "2028": float(sc_28), "2029": float(sc_29)},
                    "specific_energy_gcal_t": {"2026": float(sec_26), "2027": float(sec_27), "2028": float(sec_28), "2029": float(sec_29)},
                    "whrs_mw": float(wh_mw), "whrs_cod": str(wh_cod),
                    "power_green_pct": {"2027": float(re_27), "2028": float(re_28), "2029": float(re_29)},
                    "tsr_pct": {"2026": float(sc_26), "2027": float(sc_27), "2028": float(sc_28), "2029": float(sc_29)}
                }

            st.markdown("#### Section 3: Capital Expenditure (Capex) Pipeline & Commissioning Lag")
            st.caption("Internal technology readiness and capex timeline schedule.")
            cap_c1, cap_c2 = st.columns(2)
            capex_val_cr = cap_c1.number_input("Total Dedicated Decarbonization Capex (2027–2029) in ₹ Crores", min_value=0.0, max_value=10000.0, value=350.0, step=10.0)
            comm_lag_m = cap_c2.selectbox("Expected Technical Commissioning Lag (Months from board sanction to operations)", [12, 18, 24, 30, 36], index=1)

            tech_risks = st.text_input(
                "Critical Technology Risks / Supply Chain Constraints",
                placeholder="e.g. Availability of biomass/RDF, grid curtailment for solar open access, membrane lead time."
            )

            st.markdown("#### Section 4: Treasury Stance & Cross-Border CBAM Exposure")
            treas_philosophy = st.radio(
                "Preferred CCTS Compliance Philosophy",
                [
                    "Aggressive Internal Abatement (Prioritize capex, minimize market purchasing)",
                    "Market-Clearing Optimization (Procure on exchange when clearing price < internal MACC)",
                    "Surplus Banking Stance (Maximize banking for 2030 target steepening)"
                ],
                index=1
            )

            cbam_c1, cbam_c2 = st.columns(2)
            eu_exp_share = cbam_c1.slider("Proportion of Output Exported to EU / UK (%)", 0.0, 100.0, 10.0, 1.0)
            cbam_provisions = cbam_c2.radio("Dedicated EU ETS / CBAM Carbon Border Tax Provisions in Place?", ["Yes", "In Progress", "No"], index=0)

            st.markdown("#### Section 5: Authorized Executive Sign-Off")
            sign_c1, sign_c2 = st.columns(2)
            sign_official = sign_c1.text_input("Submitting Official Full Name", placeholder="e.g. Dr. Rajesh K. Mehta")
            sign_date = sign_c2.text_input("Submission Date", value=datetime.date.today().strftime("%Y-%m-%d"))
            confirm_box = st.checkbox("I hereby confirm that the multi-year projections, technical milestones, and treasury assumptions provided herein represent an authentic filing for statutory CCTS compliance and decarbonization planning.", value=True)

            btn_submit_intake = st.form_submit_button("🚀 Submit Multi-Year Decarbonization & Compliance Filing", type="primary", use_container_width=True)

            if btn_submit_intake:
                resp_name = str(designated_resp).strip() if designated_resp else "Designated Sustainability Officer"
                resp_mail = str(resp_email).strip() if resp_email else f"compliance@{str(comp).lower().replace(' ', '')}.com"
                sign_name = str(sign_official).strip() if sign_official else "Authorized Corporate Signatory"

                safe_c = "".join(ch if ch.isalnum() else "_" for ch in str(comp))
                sub_id = f"intake_{safe_c}_{int(datetime.datetime.now().timestamp())}"
                sub_record = {
                    "id": sub_id,
                    "company": str(comp),
                    "sector": str(comp_sec),
                    "date": str(sign_date) if sign_date else datetime.date.today().strftime("%Y-%m-%d"),
                    "timestamp": datetime.datetime.now().isoformat(),
                    "respondent": resp_name,
                    "email": resp_mail,
                    "installations_covered": [str(p) for p in my_active_plants["Plant"].tolist()] if not my_active_plants.empty else [],
                    "production_cagr": float(prod_cagr_val) if 'prod_cagr_val' in locals() and prod_cagr_val is not None else 0.0,
                    "target_2027_growth_pct": float(annual_growth_pct) if 'annual_growth_pct' in locals() and annual_growth_pct is not None else 0.0,
                    "expansion_details": str(expansions_text) if 'expansions_text' in locals() and expansions_text else "None reported / Draft filing",
                    "sector_metrics": sector_metrics_collected,
                    "tsr_pct": sector_metrics_collected.get("tsr_pct", {"2026": 0.0, "2027": 0.0, "2028": 0.0, "2029": 0.0}),
                    "whrs_mw": float(sector_metrics_collected.get("whrs_mw", 0.0)),
                    "power_green_pct": sector_metrics_collected.get("power_green_pct", {"2027": 0.0, "2028": 0.0, "2029": 0.0}),
                    "capex_inr_cr": float(capex_val_cr) if 'capex_val_cr' in locals() and capex_val_cr is not None else 0.0,
                    "commissioning_lag_months": int(comm_lag_m) if 'comm_lag_m' in locals() and comm_lag_m is not None else 18,
                    "tech_constraints": str(tech_risks) if 'tech_risks' in locals() and tech_risks else "Standard operating conditions",
                    "treasury_stance": str(treas_philosophy) if 'treas_philosophy' in locals() and treas_philosophy else "Market-Clearing Optimization",
                    "eu_export_pct": float(eu_exp_share) if 'eu_exp_share' in locals() and eu_exp_share is not None else 0.0,
                    "cbam_provisions": str(cbam_provisions) if 'cbam_provisions' in locals() and cbam_provisions else "In Progress",
                    "signature": f"{sign_name} ({resp_name})"
                }

                filepath = os.path.join(intake_dir, f"{sub_id}.json")
                with open(filepath, "w", encoding="utf-8") as f_sub_out:
                    json.dump(sub_record, f_sub_out, indent=2)

                st.session_state["submitted_intake_" + str(comp)] = sub_record
                st.success(f"🎉 Multi-Year Compliance Filing Logged for {comp} ({comp_sec} Sector)! It is now active across all policy modeling engines.")
                st.rerun()

    elif active_tab == NAV_TABS[10]:
        render_knowledge_base_faq(portal_type="corporate")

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
        price_floor = st.number_input("Floor (₹)", min_value=100, max_value=5000, value=DEFAULT_PRICE_FLOOR, step=25, help="Statutory minimum reserve price below which no CCC trade can clear in the power exchange auction.")
        price_cap = st.number_input("Cap (₹)", min_value=100, max_value=5000, value=DEFAULT_PRICE_CAP, step=25, help="Statutory maximum safety ceiling price above which bids are rejected or capped to prevent market squeeze.")
        if price_cap <= price_floor:
            st.error("Price cap must be above floor.")
        _ss("price_floor", price_floor)
        _ss("price_cap", price_cap)

        st.divider()
        st.subheader("Price Discovery Engine")
        selected_engine = st.session_state.get("price_engine_select_admin", _ss("price_engine"))
        if selected_engine not in [ENGINE_RANDOM, ENGINE_MACC]:
            selected_engine = ENGINE_RANDOM

        price_engine = st.selectbox(
            "Clearing Engine",
            [ENGINE_RANDOM, ENGINE_MACC],
            index=0 if selected_engine == ENGINE_RANDOM else 1,
            key="price_engine_select_admin",
            help="Select algorithmic auction matching mechanism:\n\n• Random Tick Clearing: Empirical double-auction order matching randomized across discrete ticks between floor and cap.\n\n• MACC-Anchored Rational Bidding: Bidders cap their willingness-to-pay at their internal marginal abatement cost (MAC)."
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
        btn_run_pd = st.button("⚖️ Double-Auction Clearance (5k Runs)", type="secondary", use_container_width=True, key="admin_central_run_pd_btn", help="Executes 5,000 double-auction clearing sessions across 5 institutional pricing models.")
    with c_adm_s3:
        btn_run_full = st.button("🚀 Execute Full Market Settlement", type="primary", use_container_width=True, key="admin_central_run_full_btn", help="Synchronously runs 10k Monte Carlo, 5 double-auction engines, MACC abatement evaluation, and national risk analytics.")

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
            surplus_vols = res_df["Expected_Credits_Surplus"].to_numpy(dtype=float).copy() * bank_factor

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
    # 12 ADMIN TABS
    # ===========================================================================
    (tab_data, tab_ccc, tab_price, tab_install, tab_cbam, tab_predict,
     tab_news, tab_intake, tab_market, tab_company, tab_autoupdate, tab_downloads, tab_faq) = st.tabs([
        "📊 Facility Data",
        "⚡ CCC Monte Carlo",
        "💰 Price Discovery",
        "🏭 Decision Studio",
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
            k4.metric("Weighted Target GEI", f"{w_tgei_adm:.4f}", delta=f"{((w_tgei_adm - w_bgei_adm) / w_bgei_adm) * 100:+.2f}% Target")
        elif w_tgei_adm > 0:
            k4.metric("Weighted Target GEI", f"{w_tgei_adm:.4f}")
        else:
            k4.metric("Weighted Target GEI", "0.0000 (Blank)")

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
            if st.button("⚡ Run / Re-Run 10,000 Monte Carlo Iterations", type="primary", use_container_width=True, key="admin_tab2_run_mc", help="Executes 10,000 stochastic PERT Monte Carlo draws across all facilities to determine probability-weighted gross compliance deficits and surplus certificate volumes."):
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
            "Market-Clearing Price Discovery (All 5 Institutional Models • 5,000 Sessions)",
            "Power Exchange Sealed Double-Auction Simulator • Merit-Order Order Matching",
            """### 💰 Operational Guide: Price Discovery Engine
**Overview**:
Simulates 5,000 sealed double-auction clearing rounds across power exchange order books (IEX / PXIL) comparing 5 institutional pricing mechanisms.

#### 🏛️ Institutional Models:
1. **Random-Tick Double Auction**: Empirical order matching where bids and asks clear at discrete price ticks.
2. **MACC-Anchored Rational Bidding**: Game-theoretic auction where buyer bids are rationalized and capped at internal marginal abatement costs.
3. **Uniform Marginal Pricing**: All cleared trades settle at a single market-clearing equilibrium price.
4. **Pay-as-Bid Matching**: Discriminatory auction where buyers pay their exact bid price.
5. **Volume-Weighted Average**: Econometric price discovery weighted by trade volumes."""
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
            c2.metric("Most Likely MCP", f"₹{price_summary['most_likely_mcp']:.0f}")
            c3.metric("P50 Median", f"₹{price_summary['p50']:.0f}")
            c4.metric("P90 Risk Cap", f"₹{price_summary['p90']:.0f}")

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

    # -------------------- Tab 4: Installation Decision Studio --------------------
    with tab_install:
        render_tab_guide(
            "Installation Decision Studio — MACC Step Curve & Sealed Auction Order",
            "Plant-Level Granular Audit & National Abatement Step-Curve Analysis",
            """### 🏭 Operational Guide: Installation Decision Studio
**Overview**:
Allows administrators and market regulators to drill down into any of India's 248 facilities to evaluate internal technology decarbonization levers, marginal costs, and sealed auction orders.

#### 🛠️ Controls:
- **Select Company & Installation**: Filter by any entity to inspect its baseline emissions, abatement capacity, and compliance deficit.
- **Interactive MACC Table**: Test technology adoption and view dynamic step-curve responses.
- **Sealed Auction Order Injection**: Test sensitivity of exchange clearing prices to individual facility bids or offers."""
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

                st.markdown(f"#### Marginal Abatement Cost Curve (MACC) Visualizer {qmark('The MACC curve ranks projects from lowest to highest marginal cost (left to right). The horizontal width of each bar represents annual CO2 abatement capacity (tCO2), and the vertical height represents cost in ₹/tCO2. Levers falling below the dashed orange line (Market Clearing Price) are economically optimal to adopt internally.')}", unsafe_allow_html=True)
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
            eu_export_pct = cb_c3.slider("Uniform EU Export Share (%)", min_value=0.0, max_value=100.0, value=10.0, step=1.0, key="adm_cbam_eu_pct")
        else:
            st.info("🇬🇧 **UK CBAM (effective 2027)** applies to direct and specified indirect embedded emissions for imported goods. Carbon price relief is granted for explicit carbon prices paid in the country of origin under the Indian CCTS market.")
            cb_c1, cb_c2, cb_c3 = st.columns(3)
            uk_rate_gbp = cb_c1.number_input("UK CBAM Rate (£/tCO₂)", min_value=10.0, max_value=250.0, value=45.0, step=5.0, key="adm_cbam_uk_rate")
            gbp_inr = cb_c2.number_input("GBP / INR Exchange Rate", min_value=60.0, max_value=180.0, value=106.0, step=1.0, key="adm_cbam_gbp_inr")
            uk_export_pct = cb_c3.slider("Uniform UK Export Share (%)", min_value=0.0, max_value=100.0, value=5.0, step=1.0, key="adm_cbam_uk_pct")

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

                st.markdown(f"#### 🇪🇺 Facility-Level EU CBAM Analysis {qmark('Detailed facility-level breakdown of embedded carbon intensity, gross EU ETS tariff liabilities, and Article 9 domestic CCC offset deductions on exports to the European Union.')}", unsafe_allow_html=True)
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

                st.markdown(f"#### 🇬🇧 Facility-Level UK CBAM Analysis {qmark('Detailed facility-level breakdown of embedded emissions and UK CBAM tariff liabilities on exports to the United Kingdom.')}", unsafe_allow_html=True)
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

            st.markdown(f"### Year-by-Year Quantitative Forecast Sheet (2026–2030) {qmark('Econometric multi-year projection of national production growth, target tightening, equilibrium credit price, market demand, and total compliance expenditure.')}", unsafe_allow_html=True)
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

    # -------------------- Tab 8: Multi-Year Data Intake Submissions (2027–2029) --------------------
    with tab_intake:
        render_tab_guide(
            "Multi-Year Data Intake Submissions (2027–2029)",
            "Climactio Administrative Intake & Filing Hub",
            """### 📋 Operational Guide: Data Intake Submissions Hub
**Overview**:
Central administrative repository for reviewing, auditing, and approving multi-year compliance data intake filings submitted by designated consumer companies.

#### 🔍 Audit Workflow:
- **Filing Review**: Inspect uploaded production forecasts, planned alternative fuel (TSR) projects, and verified emission figures.
- **Verification Sign-Off**: Formally approve or flag submissions for accredited auditor review."""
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
                    rows_summary.append({
                        "Company": s.get("company", ""),
                        "Sector": sec_name,
                        "Filing Date": s.get("date", ""),
                        "Respondent": s.get("respondent", ""),
                        "Production CAGR": f"{s.get('production_cagr', 0):.1f}%",
                        "Key 2029 Decarb Milestone": sec_key_metric,
                        "2029 RE Power": f"{re_29_val}%" if re_29_val != "N/A" else "N/A",
                        "Capex (₹ Cr)": f"₹{s.get('capex_inr_cr', 0):,.0f} Cr",
                        "Commissioning Lag": f"{s.get('commissioning_lag_months', 18)} Mos",
                        "Treasury Stance": s.get("treasury_stance", "")[:32] + "…",
                        "Sign-Off": s.get("signature", "")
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
**Overview**:
Comprehensive national summary of industrial output, total greenhouse gas emissions, and market-wide carbon credit balances aggregated across all 5 regulated sectors."""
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

            st.markdown(f"### Sector-Wise Production, Emissions & Credit Balance (All 4 CCTS Sectors) {qmark('Macro breakdown of national industrial production, total CO2 emissions, and net CCC balances across Cement, Aluminium, Chlor-Alkali, and Pulp & Paper.')}", unsafe_allow_html=True)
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
**Overview**:
National compliance leaderboard ranking regulated corporate groups by net surplus certificate generation, compliance deficit liability, and emission reduction performance."""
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
                st.markdown(f"### Top 5 Buyers (Expected Purchases) {qmark('Top 5 industrial entities with the largest compliance credit deficits requiring open-market CCC procurement.')}", unsafe_allow_html=True)
                st.dataframe(agg_comp.sort_values("Purchases_Demand", ascending=False).head(5)[["Company", "Sector", "Facilities", "Purchases_Demand"]].style.format({"Purchases_Demand": "{:,.0f}"}), use_container_width=True, hide_index=True)
            with cs:
                st.markdown(f"### Top 5 Sellers (Expected Credits / Surplus) {qmark('Top 5 energy-efficient entities with the largest credit surpluses eligible to monetize certificates on power exchanges.')}", unsafe_allow_html=True)
                st.dataframe(agg_comp.sort_values("Credits_Surplus", ascending=False).head(5)[["Company", "Sector", "Facilities", "Credits_Surplus"]].style.format({"Credits_Surplus": "{:,.0f}"}), use_container_width=True, hide_index=True)

            st.markdown(f"### Full Company-Wise Breakdown {qmark('Complete national directory of all obligated corporate groups and their aggregate credit positions across all registered plants.')}", unsafe_allow_html=True)
            st.dataframe(agg_comp.sort_values("Purchases_Demand", ascending=False).style.format({"Purchases_Demand": "{:,.0f}", "Credits_Surplus": "{:,.0f}", "Net_CCC_Balance": "{:+,.0f}"}), use_container_width=True, hide_index=True)
        else:
            st.info("Run the model first to display Company-Wise rankings.")

    # -------------------- Tab 11: Auto-Update (2027–2029) --------------------
    with tab_autoupdate:
        render_tab_guide(
            "Pipeline Auto-Update & Automated Regulatory Ingestion (2027–2029)",
            "Automated PDF Ingestion & Model Pipeline Recalibration",
            """### 🤖 Operational Guide: Pipeline Auto-Update
**Overview**:
AI-powered document ingestion engine that extracts target intensity schedules and production parameters from official BEE regulatory gazettes or corporate BRSR disclosures and automatically recalibrates simulation data pipelines."""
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
**Overview**:
Export complete national compliance datasets, Monte Carlo trial results, auction clearing matrices, and multi-year projections into institutional audit-ready Excel spreadsheets with live formulas."""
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
