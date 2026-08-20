import faulthandler
faulthandler.enable()

import io
import json
import pandas as pd
import streamlit as st
import altair as alt
import requests
from requests.auth import HTTPBasicAuth
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

from clean_engine import clean_tenable_export
from openpages_mapper import (
    build_openpages_export,
    KNOWN_TYPE_IDS,
)

# ---------------------------------------------------------------------------
# IBM Carbon Design System — Color Tokens (v11)
# ---------------------------------------------------------------------------
C_BLUE_60       = "#0f62fe"   # interactive / primary
C_BLUE_70       = "#0043ce"   # interactive hover
C_BLUE_10       = "#edf5ff"   # selected background
C_BLUE_20       = "#d0e2ff"   # selected border
C_BLUE_40       = "#78a9ff"   # focus ring / accent text on dark

C_GRAY_100      = "#161616"   # text primary / shell bg
C_GRAY_90       = "#262626"   # sidebar / nav bg
C_GRAY_80       = "#393939"   # card header row
C_GRAY_70       = "#525252"   # secondary text on dark
C_GRAY_60       = "#6f6f6f"   # muted text
C_GRAY_30       = "#c6c6c6"   # divider subtle
C_GRAY_20       = "#e0e0e0"   # border subtle
C_GRAY_10       = "#f4f4f4"   # layer-01 background
C_GRAY_10_HOVER = "#e8e8e8"   # layer-01 hover

C_WHITE         = "#ffffff"

C_RED_60        = "#da1e28"   # support-error
C_RED_50        = "#fa4d56"   # critical badge bg
C_ORANGE_40     = "#ff832b"   # high severity
C_YELLOW_30     = "#f1c21b"   # medium severity / warning
C_GREEN_50      = "#198038"   # success
C_GREEN_40      = "#42be65"   # support-success light

C_TEAL_50       = "#009d9a"   # info accent
C_PURPLE_60     = "#8a3ffc"   # tag / secondary accent

# ---------------------------------------------------------------------------
# Page config — must be first Streamlit call
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Vulnerability Intelligence · IBM OpenPages",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="collapsed",   # sidebar nativo siempre oculto
)

# ---------------------------------------------------------------------------
# Full IBM Carbon / Cloud Pak for Data CSS injection
# ---------------------------------------------------------------------------
CPD_CSS = f"""
<style>
/* ── IBM Plex Typography ───────────────────────────────────────────────── */
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:ital,wght@0,300;0,400;0,500;0,600;1,400&family=IBM+Plex+Mono:wght@400;500&display=swap');

*, *::before, *::after {{
    box-sizing: border-box;
}}

html, body, [class*="css"], [data-testid] {{
    font-family: 'IBM Plex Sans', -apple-system, BlinkMacSystemFont, 'Helvetica Neue', Arial, sans-serif !important;
    color: {C_GRAY_100};
    -webkit-font-smoothing: antialiased;
}}

/* ── Shell / page background ──────────────────────────────────────────── */
.stApp {{
    background-color: {C_GRAY_10} !important;
}}

/* ── Global: zero border-radius (Carbon rule) ──────────────────────────── */
button, input, textarea {{
    border-radius: 0 !important;
}}
.stButton>button, .stDownloadButton>button,
[data-testid="stFileUploadDropzone"] {{
    border-radius: 0 !important;
}}

/* ── Kill bold on ALL headings injected by Streamlit markdown ─────────── */
h1, h2, h3, h4, h5, h6 {{
    font-weight: 300 !important;
}}
.cpd-section-title {{
    font-weight: 400 !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   TOP NAVIGATION BAR  —  Carbon UI Shell Header
   48px high, #161616 bg, 1px border-bottom.
──────────────────────────────────────────────────────────────────────── */
.cpd-topbar {{
    position: fixed;
    top: 0; left: 0; right: 0;
    height: 48px;
    z-index: 9000;
    display: flex;
    align-items: center;
    background-color: {C_GRAY_100};
    border-bottom: 1px solid {C_GRAY_80};
    padding: 0;
    gap: 0;
}}
.cpd-topbar-logo {{
    display: flex;
    align-items: center;
    gap: 0.5rem;
    padding: 0 1rem;
    border-right: 1px solid {C_GRAY_80};
    height: 100%;
    text-decoration: none;
}}
.cpd-topbar-logo svg {{ flex-shrink: 0; }}
.cpd-topbar-product {{
    padding: 0 1rem;
    font-size: 0.875rem;
    font-weight: 400;
    color: {C_WHITE};
    letter-spacing: 0.01em;
    height: 100%;
    display: flex;
    align-items: center;
}}
.cpd-topbar-product strong {{
    font-weight: 600;
    color: {C_WHITE};
    margin-right: 0.35rem;
}}
.cpd-topbar-spacer {{ flex: 1; }}
.cpd-topbar-env {{
    display: flex;
    align-items: center;
    gap: 0.5rem;
    padding: 0 1rem;
    height: 100%;
    font-size: 0.75rem;
    color: {C_GRAY_30};
    border-left: 1px solid {C_GRAY_80};
}}
.cpd-topbar-env-dot {{
    width: 6px; height: 6px;
    border-radius: 50%;
    background: {C_GREEN_40};
    flex-shrink: 0;
}}

/* ── Push main content below topbar; always full-width ─────────────────── */
section.main > div:first-child {{
    padding-top: 48px !important;
}}
.block-container {{
    padding-top: 60px !important;
    padding-left: 2rem !important;
    padding-right: 2rem !important;
    max-width: 1440px !important;
}}

/* ── Completely hide Streamlit's native sidebar in all states ───────────── */
[data-testid="stSidebar"],
[data-testid="collapsedControl"],
[data-testid="stSidebarNav"],
section[data-testid="stSidebar"] {{
    display: none !important;
    width: 0 !important;
    min-width: 0 !important;
    max-width: 0 !important;
    overflow: hidden !important;
    visibility: hidden !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   PAGE HEADER  —  Cloud Pak for Data style hero band
   Negative margins compensate for .block-container padding so the header
   stretches edge-to-edge against the gris background.
──────────────────────────────────────────────────────────────────────── */
.cpd-page-header {{
    background-color: {C_WHITE};
    border-bottom: 1px solid {C_GRAY_20};
    border-top: none;
    padding: 1.5rem 2rem 1.25rem 2rem;
    margin: -1rem -2rem 1.5rem -2rem;
}}
.cpd-page-breadcrumb {{
    font-size: 0.75rem;
    color: {C_GRAY_60};
    margin-bottom: 0.375rem;
    display: flex;
    align-items: center;
    gap: 0.375rem;
}}
.cpd-page-breadcrumb a {{
    color: {C_BLUE_60};
    text-decoration: none;
}}
.cpd-page-breadcrumb a:hover {{
    text-decoration: underline;
}}
.cpd-page-title {{
    font-size: 1.75rem;
    font-weight: 300;
    line-height: 1.28571;
    color: {C_GRAY_100};
    letter-spacing: 0;
    margin: 0 0 0.5rem 0;
}}
.cpd-page-subtitle {{
    font-size: 0.875rem;
    color: {C_GRAY_60};
    margin: 0;
    max-width: 640px;
    line-height: 1.5;
}}
.cpd-page-tags {{
    display: flex;
    flex-wrap: wrap;
    gap: 0.375rem;
    margin-top: 0.75rem;
}}
.cpd-tag {{
    display: inline-flex;
    align-items: center;
    height: 1.5rem;
    padding: 0 0.5rem;
    font-size: 0.75rem;
    font-weight: 400;
    background-color: {C_BLUE_10};
    color: {C_BLUE_60};
    border: 1px solid transparent;
    white-space: nowrap;
}}
.cpd-tag-red {{
    background-color: #fff1f1;
    color: {C_RED_60};
}}
.cpd-tag-green {{
    background-color: #defbe6;
    color: {C_GREEN_50};
}}
.cpd-tag-purple {{
    background-color: #f6f2ff;
    color: {C_PURPLE_60};
}}
.cpd-tag-gray {{
    background-color: {C_GRAY_20};
    color: {C_GRAY_90};
}}

/* ────────────────────────────────────────────────────────────────────────
   SECTION LABELS  —  Carbon productive heading / eyebrow
──────────────────────────────────────────────────────────────────────── */
.cpd-section-label {{
    display: flex;
    align-items: flex-start;
    gap: 0.75rem;
    margin-bottom: 1rem;
}}
.cpd-eyebrow {{
    font-size: 0.6875rem;
    font-weight: 600;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    color: {C_GRAY_60};
}}
.cpd-section-title {{
    font-size: 1.125rem;
    font-weight: 400 !important;
    color: {C_GRAY_100};
    margin: 0 0 0.2rem 0;
    line-height: 1.4;
}}
.cpd-section-desc {{
    font-size: 0.875rem;
    color: {C_GRAY_60};
    margin: 0;
    line-height: 1.5;
}}
.cpd-step-badge {{
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 20px;
    height: 20px;
    min-width: 20px;
    background-color: {C_BLUE_60};
    color: {C_WHITE};
    font-size: 0.6875rem;
    font-weight: 600;
    flex-shrink: 0;
    margin-top: 0.15rem;
}}

/* ────────────────────────────────────────────────────────────────────────
   DIVIDER
──────────────────────────────────────────────────────────────────────── */
.cpd-rule {{
    border: none;
    border-top: 1px solid {C_GRAY_20};
    margin: 2rem 0;
}}

/* ────────────────────────────────────────────────────────────────────────
   FILE UPLOADER  —  Carbon FileUploader tile style
──────────────────────────────────────────────────────────────────────── */
[data-testid="stFileUploadDropzone"] {{
    background-color: {C_WHITE} !important;
    border: 1px dashed {C_GRAY_30} !important;
    padding: 1.5rem 1.25rem !important;
    transition: border-color 0.1s ease, background-color 0.1s ease;
}}
[data-testid="stFileUploadDropzone"]:hover {{
    background-color: {C_GRAY_10} !important;
    border-color: {C_BLUE_60} !important;
}}
[data-testid="stFileUploadDropzone"] p,
[data-testid="stFileUploadDropzone"] span,
[data-testid="stFileUploadDropzone"] small {{
    font-size: 0.875rem !important;
    color: {C_GRAY_60} !important;
}}
[data-testid="stFileUploaderFileName"] {{
    font-size: 0.875rem !important;
    font-weight: 500 !important;
    color: {C_GRAY_100} !important;
}}
[data-testid="stFileUploaderFileName"] + div small {{
    color: {C_GRAY_60} !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   BUTTONS  —  Carbon Button (Primary + Ghost)
──────────────────────────────────────────────────────────────────────── */
.stButton>button, .stDownloadButton>button {{
    background-color: {C_BLUE_60} !important;
    color: {C_WHITE} !important;
    border: none !important;
    font-family: 'IBM Plex Sans', sans-serif !important;
    font-weight: 400 !important;
    font-size: 0.875rem !important;
    padding: 0.6875rem 4rem 0.6875rem 1rem !important;
    min-height: 3rem !important;
    transition: background-color 70ms cubic-bezier(0,0,0.38,0.9) !important;
    display: inline-flex !important;
    align-items: center !important;
    position: relative !important;
}}
.stButton>button:hover, .stDownloadButton>button:hover {{
    background-color: {C_BLUE_70} !important;
    color: {C_WHITE} !important;
}}
.stButton>button:active, .stDownloadButton>button:active {{
    background-color: #002399 !important;
    color: {C_WHITE} !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   METRIC CARDS  —  Carbon Data / KPI Tile
──────────────────────────────────────────────────────────────────────── */
[data-testid="stMetric"] {{
    background-color: {C_WHITE} !important;
    border: 1px solid {C_GRAY_20} !important;
    padding: 1.25rem 1rem 1rem 1rem !important;
    position: relative !important;
}}
[data-testid="stMetric"]::after {{
    content: '';
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 3px;
    background-color: {C_BLUE_60};
}}
[data-testid="stMetricLabel"] {{
    font-size: 0.75rem !important;
    font-weight: 400 !important;
    color: {C_GRAY_60} !important;
    text-transform: none !important;
    letter-spacing: 0 !important;
}}
[data-testid="stMetricValue"] {{
    font-size: 2rem !important;
    font-weight: 300 !important;
    color: {C_GRAY_100} !important;
    line-height: 1.28 !important;
}}
[data-testid="stMetricDelta"] {{
    font-size: 0.75rem !important;
    color: {C_GRAY_60} !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   EXPANDER  —  Carbon Accordion
   The summary element already has its own layout (icon + text) managed by
   Streamlit/BaseWeb. We only tweak colors and spacing, never touch display
   or position so we don't break the native arrow icon alignment.
──────────────────────────────────────────────────────────────────────── */
[data-testid="stExpander"] {{
    background-color: {C_WHITE} !important;
    border: 1px solid {C_GRAY_20} !important;
    border-radius: 0 !important;
    margin-bottom: 0.125rem !important;
}}
[data-testid="stExpander"] details {{
    border-radius: 0 !important;
}}
[data-testid="stExpander"] summary {{
    font-size: 0.875rem !important;
    font-weight: 400 !important;
    color: {C_GRAY_100} !important;
    background-color: {C_WHITE} !important;
    border-bottom: 1px solid transparent !important;
    border-radius: 0 !important;
    /* Do NOT override padding here — let Streamlit's own layout handle
       the icon+text spacing to avoid text overlapping the arrow */
}}
[data-testid="stExpander"] summary:hover {{
    background-color: {C_GRAY_10} !important;
}}
[data-testid="stExpander"] summary p,
[data-testid="stExpander"] summary span {{
    font-size: 0.875rem !important;
    font-weight: 400 !important;
    color: {C_GRAY_100} !important;
}}
details[open] > summary {{
    border-bottom: 1px solid {C_GRAY_20} !important;
    background-color: {C_GRAY_10} !important;
}}
[data-testid="stExpander"] .stMarkdown li {{
    font-size: 0.875rem !important;
    line-height: 1.6 !important;
    color: {C_GRAY_100} !important;
    padding: 0.25rem 0 !important;
}}
[data-testid="stExpander"] .stMarkdown {{
    padding: 0.75rem 1rem !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   TABS  —  Carbon Tabs (line variant)
──────────────────────────────────────────────────────────────────────── */
.stTabs [data-baseweb="tab-list"] {{
    gap: 0 !important;
    background-color: transparent !important;
    border-bottom: 1px solid {C_GRAY_20} !important;
    padding: 0 !important;
}}
.stTabs [data-baseweb="tab"] {{
    font-family: 'IBM Plex Sans', sans-serif !important;
    font-size: 0.875rem !important;
    font-weight: 400 !important;
    color: {C_GRAY_60} !important;
    background-color: transparent !important;
    padding: 0.75rem 1rem !important;
    border-bottom: 2px solid transparent !important;
    border-radius: 0 !important;
    transition: color 70ms, border-color 70ms, background-color 70ms;
    margin: 0 !important;
}}
.stTabs [data-baseweb="tab"]:hover {{
    background-color: {C_GRAY_10} !important;
    color: {C_GRAY_100} !important;
}}
.stTabs [aria-selected="true"] {{
    border-bottom: 2px solid {C_BLUE_60} !important;
    color: {C_GRAY_100} !important;
    font-weight: 600 !important;
    background-color: transparent !important;
}}
.stTabs [data-baseweb="tab-highlight"] {{
    display: none !important;
}}
.stTabs [data-baseweb="tab-panel"] {{
    background-color: {C_WHITE} !important;
    border: 1px solid {C_GRAY_20} !important;
    border-top: none !important;
    padding: 1.25rem !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   DATA TABLE  —  Carbon Data Table
──────────────────────────────────────────────────────────────────────── */
[data-testid="stDataFrame"],
[data-testid="stDataFrameResizable"] {{
    border: 1px solid {C_GRAY_20} !important;
    background-color: {C_WHITE} !important;
}}
.dvn-scroller {{
    font-size: 0.875rem !important;
    font-family: 'IBM Plex Sans', sans-serif !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   ALERTS / NOTIFICATIONS  —  Carbon InlineNotification
──────────────────────────────────────────────────────────────────────── */
[data-testid="stAlert"] {{
    border-radius: 0 !important;
    border: none !important;
    border-left: 3px solid !important;
    font-size: 0.875rem !important;
    padding: 0.875rem 1rem !important;
}}
[data-testid="stAlert"][data-type="warning"] {{
    background-color: #fdf6dd !important;
    border-color: {C_YELLOW_30} !important;
    color: {C_GRAY_100} !important;
}}
[data-testid="stAlert"][data-type="error"] {{
    background-color: #fff1f1 !important;
    border-color: {C_RED_60} !important;
    color: {C_GRAY_100} !important;
}}
[data-testid="stAlert"][data-type="info"] {{
    background-color: #edf5ff !important;
    border-color: {C_BLUE_60} !important;
    color: {C_GRAY_100} !important;
}}
[data-testid="stAlert"][data-type="success"] {{
    background-color: #defbe6 !important;
    border-color: {C_GREEN_50} !important;
    color: {C_GRAY_100} !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   CAPTION / HELPER TEXT
──────────────────────────────────────────────────────────────────────── */
.stCaption, [data-testid="stCaption"] {{
    font-size: 0.75rem !important;
    color: {C_GRAY_60} !important;
    line-height: 1.6 !important;
}}

/* ────────────────────────────────────────────────────────────────────────
   INFO EMPTY STATE CARD  —  Carbon Tile
──────────────────────────────────────────────────────────────────────── */
.cpd-empty-state {{
    background-color: {C_WHITE};
    border: 1px solid {C_GRAY_20};
    padding: 3rem 2rem;
    display: flex;
    flex-direction: column;
    align-items: center;
    text-align: center;
    gap: 0.75rem;
}}
.cpd-empty-state-icon {{
    width: 48px; height: 48px;
    color: {C_GRAY_30};
}}
.cpd-empty-state-title {{
    font-size: 1rem;
    font-weight: 600;
    color: {C_GRAY_100};
    margin: 0;
}}
.cpd-empty-state-desc {{
    font-size: 0.875rem;
    color: {C_GRAY_60};
    margin: 0;
    max-width: 380px;
}}

/* ────────────────────────────────────────────────────────────────────────
   SEVERITY BADGES  —  inline use
──────────────────────────────────────────────────────────────────────── */
.sev-critical  {{ background:{C_RED_50}; color:#fff; padding:0.15rem 0.5rem; font-size:0.6875rem; font-weight:600; }}
.sev-high      {{ background:{C_ORANGE_40}; color:#fff; padding:0.15rem 0.5rem; font-size:0.6875rem; font-weight:600; }}
.sev-medium    {{ background:{C_YELLOW_30}; color:{C_GRAY_100}; padding:0.15rem 0.5rem; font-size:0.6875rem; font-weight:600; }}
.sev-low       {{ background:{C_BLUE_60}; color:#fff; padding:0.15rem 0.5rem; font-size:0.6875rem; font-weight:600; }}
.sev-info      {{ background:{C_GRAY_20}; color:{C_GRAY_100}; padding:0.15rem 0.5rem; font-size:0.6875rem; font-weight:600; }}

/* ────────────────────────────────────────────────────────────────────────
   DOWNLOAD AREA  —  Carbon Tile with contrast border
──────────────────────────────────────────────────────────────────────── */
.cpd-download-tile {{
    background-color: {C_WHITE};
    border: 1px solid {C_GRAY_20};
    padding: 1.5rem;
    display: flex;
    flex-direction: column;
    gap: 0.5rem;
}}
.cpd-download-title {{
    font-size: 0.875rem;
    font-weight: 600;
    color: {C_GRAY_100};
    margin: 0;
}}
.cpd-download-desc {{
    font-size: 0.75rem;
    color: {C_GRAY_60};
    margin: 0 0 0.5rem 0;
    line-height: 1.5;
}}

/* ────────────────────────────────────────────────────────────────────────
   CHART CONTAINER
──────────────────────────────────────────────────────────────────────── */
.cpd-chart-container {{
    background-color: {C_WHITE};
    border: 1px solid {C_GRAY_20};
    padding: 1.25rem 1.25rem 0.5rem 1.25rem;
}}
.cpd-chart-title {{
    font-size: 0.875rem;
    font-weight: 600;
    color: {C_GRAY_100};
    margin: 0 0 0.25rem 0;
}}
.cpd-chart-subtitle {{
    font-size: 0.75rem;
    color: {C_GRAY_60};
    margin: 0 0 1rem 0;
}}

/* ────────────────────────────────────────────────────────────────────────
   OPENPAGES LOADER FORM  —  Carbon TextInput + Form tile
──────────────────────────────────────────────────────────────────────── */
.cpd-form-tile {{
    background-color: {C_WHITE};
    border: 1px solid {C_GRAY_20};
    padding: 1.5rem;
    display: flex;
    flex-direction: column;
    gap: 1rem;
}}
.cpd-form-label {{
    font-size: 0.75rem;
    font-weight: 600;
    color: {C_GRAY_100};
    letter-spacing: 0.02em;
    margin: 0 0 0.25rem 0;
    display: block;
}}
.cpd-form-helper {{
    font-size: 0.75rem;
    color: {C_GRAY_60};
    margin: 0.2rem 0 0 0;
}}
/* Carbon TextInput style for st.text_input */
[data-testid="stTextInput"] input,
[data-testid="stTextInput"] input:focus {{
    border-radius: 0 !important;
    border: none !important;
    border-bottom: 1px solid {C_GRAY_30} !important;
    background-color: {C_GRAY_10} !important;
    font-family: 'IBM Plex Sans', sans-serif !important;
    font-size: 0.875rem !important;
    color: {C_GRAY_100} !important;
    padding: 0.6875rem 1rem !important;
    height: 2.5rem !important;
    outline: none !important;
    box-shadow: none !important;
}}
[data-testid="stTextInput"] input:focus {{
    border-bottom: 2px solid {C_BLUE_60} !important;
    background-color: {C_GRAY_10} !important;
}}
[data-testid="stTextInput"] label {{
    font-size: 0.75rem !important;
    font-weight: 600 !important;
    color: {C_GRAY_100} !important;
    letter-spacing: 0.02em !important;
    margin-bottom: 0.25rem !important;
}}
/* Progress bar — Carbon inline loader color */
.stProgress > div > div > div > div {{
    background-color: {C_BLUE_60} !important;
}}
/* Loader result tile */
.cpd-loader-result {{
    background-color: {C_WHITE};
    border: 1px solid {C_GRAY_20};
    border-left: 3px solid {C_GREEN_50};
    padding: 1.25rem 1.5rem;
    font-size: 0.875rem;
    color: {C_GRAY_100};
}}
.cpd-loader-result-error {{
    border-left-color: {C_RED_60};
}}
.cpd-loader-result-title {{
    font-weight: 600;
    margin: 0 0 0.5rem 0;
}}
.cpd-loader-result-stat {{
    font-size: 0.8125rem;
    color: {C_GRAY_60};
    margin: 0.15rem 0;
}}

/* ────────────────────────────────────────────────────────────────────────
   HIDE all Streamlit chrome — header, footer, hamburger, deploy button
──────────────────────────────────────────────────────────────────────── */
#MainMenu,
header[data-testid="stHeader"],
footer,
[data-testid="collapsedControl"],
[data-testid="stToolbar"],
[data-testid="stDecoration"] {{
    display: none !important;
    visibility: hidden !important;
}}
</style>
"""
st.markdown(CPD_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# IBM UI Shell — Top Navigation Bar (sin drawer, sin hamburguesa)
# ---------------------------------------------------------------------------
st.markdown(
    f"""
    <nav class="cpd-topbar">
        <a class="cpd-topbar-logo" href="#" aria-label="IBM">
            <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"
                 width="20" height="20" fill="{C_WHITE}" aria-hidden="true">
                <path d="M0 22h32v2H0zm0-6h32v2H0zm0-6h32v2H0zm0-6h32v2H0z"/>
                <path d="M12 4h8v2h-8zm0 6h8v2h-8zm0 6h8v2h-8zm0 6h8v2h-8z"/>
            </svg>
        </a>
        <span class="cpd-topbar-product">
            <strong>IBM OpenPages</strong> Limpieza de archivo de Tenable
        </span>
        <div class="cpd-topbar-spacer"></div>
        <div class="cpd-topbar-env">
            <div class="cpd-topbar-env-dot"></div>
            <span>Production</span>
        </div>
    </nav>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Page Header — Cloud Pak for Data "Page header" pattern
# ---------------------------------------------------------------------------
st.markdown(
    """
    <div class="cpd-page-header">
        <div class="cpd-page-breadcrumb">
            <a href="#">OpenPages</a>
            <span>/</span>
            <a href="#">Vulnerability Management</a>
            <span>/</span>
            <span>Limpieza de exportación Tenable</span>
        </div>
        <h1 class="cpd-page-title">Limpieza de Vulnerabilidades</h1>
        <p class="cpd-page-subtitle">
            Consolida activos duplicados, resuelve inconsistencias de sistema operativo y genera un
            artefacto listo para ingestión en IBM OpenPages (API REST v2).
        </p>
        <div class="cpd-page-tags">
            <span class="cpd-tag">Tenable</span>
            <span class="cpd-tag cpd-tag-purple">IBM OpenPages</span>
            <span class="cpd-tag cpd-tag-gray">GRC Automation</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Reglas de limpieza — Accordion
# ---------------------------------------------------------------------------
with st.expander("Reglas de limpieza aplicadas en esta versión"):
    st.markdown(
        """
- **Identidad del activo** — se agrupan las filas por `asset.host_name`. Si no hay nombre registrado, se usa `asset.ipv4_addresses`.
- **Sistema operativo** — cuando el mismo activo registra más de un SO, se conserva el **más específico** (p. ej. "Windows Server 2012 R2 Build 9600" > "Windows Server 2012").
- **Deduplicación de vulnerabilidades** — igual activo + `definition.name` + `port`. Si aparece más de una vez se conserva la de mayor severidad y fecha más reciente.
- **Auditoría total** — cada fusión queda registrada en la hoja *Auditoría* del archivo de salida.
- **Joya de la Corona** — se cruza `asset.ipv4_addresses` con el listado externo de IPs críticas. Las IPs presentes sin la etiqueta `01.ACT.JOYAS` se marcan como inconsistencia.
        """
    )

st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# STEP 1 — Carga de archivos
# ---------------------------------------------------------------------------
st.markdown(
    """
    <div class="cpd-section-label">
        <span class="cpd-step-badge">1</span>
        <div>
            <h2 class="cpd-section-title">Carga de archivos</h2>
            <p class="cpd-section-desc">Selecciona el export de Tenable y, opcionalmente, el listado de IPs críticas.</p>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

col_a, col_b = st.columns(2)
with col_a:
    uploaded = st.file_uploader(
        "Exportación Tenable (.xlsx)",
        type=["xlsx"],
        help="Archivo .xlsx generado por Tenable con el listado de vulnerabilidades.",
    )
with col_b:
    joyas_uploaded = st.file_uploader(
        "Listado IPs Joya de la Corona (.xlsx) — opcional",
        type=["xlsx"],
        help="Debe tener una columna llamada 'Joyas' con las IPs críticas.",
    )

# ---------------------------------------------------------------------------
# OpenPages loader — helper function (in-memory, no file I/O)
# ---------------------------------------------------------------------------

def _get_all_types(session, base_url):
    """Resuelve {type_name: type_definition_id} contra la instancia real."""
    resp = session.get(f"{base_url}/types")
    resp.raise_for_status()
    data = resp.json()
    if isinstance(data, dict):
        for key in ("types", "items"):
            if key in data:
                return {t["name"]: t["id"] for t in data[key]}
    if isinstance(data, list):
        return {t["name"]: t["id"] for t in data}
    return {}


def _post_object(session, base_url, payload, verify_ssl):
    resp = session.post(
        f"{base_url}/contents",
        data=json.dumps(payload),
        verify=verify_ssl,
    )
    if resp.status_code in (200, 201):
        body = resp.json()
        return {"ok": True, "id": body.get("id")}
    return {"ok": False, "status": resp.status_code, "error": resp.text[:300]}


def _run_openpages_load(export, base_url, op_user, op_pass, verify_ssl=True):
    """
    Carga los payloads de `export` (dict con claves "assets" y
    "vulnerabilities") hacia la instancia de OpenPages indicada.
    Devuelve un dict con el resumen de la operación.
    """
    assets         = export.get("assets", [])
    vulnerabilities = export.get("vulnerabilities", [])
    errors         = []
    mapping        = {}   # asset_id_canonical -> ID real en OpenPages
    vuln_mapping   = {}   # vuln name           -> ID real en OpenPages

    sess = requests.Session()
    sess.auth    = HTTPBasicAuth(op_user, op_pass)
    sess.headers.update({"Content-Type": "application/json"})
    sess.verify  = verify_ssl

    # 1. Resolver type_definition_id
    try:
        types = _get_all_types(sess, base_url)
    except Exception as exc:
        return {
            "ok": False,
            "assets_ok": 0, "assets_total": len(assets),
            "vulns_ok": 0,  "vulns_total": len(vulnerabilities),
            "errors": [f"No se pudo conectar con OpenPages: {exc}"],
        }

    vuln_type_id  = types.get("Vulnerability") or KNOWN_TYPE_IDS.get("Vulnerability")
    asset_type_id = types.get("Asset")         or KNOWN_TYPE_IDS.get("Asset")

    if not vuln_type_id or not asset_type_id:
        return {
            "ok": False,
            "assets_ok": 0, "assets_total": len(assets),
            "vulns_ok": 0,  "vulns_total": len(vulnerabilities),
            "errors": [
                f"No se encontraron los tipos 'Vulnerability' o 'Asset' en la instancia. "
                f"Tipos disponibles: {list(types.keys())}"
            ],
        }

    # 2. Cargar Assets
    assets_ok = 0
    progress_ph = st.empty()
    for i, asset in enumerate(assets):
        canonical_id = asset.get("_asset_id_canonical", f"asset_{i}")
        payload = {k: v for k, v in asset.items() if k != "_asset_id_canonical"}
        payload["type_definition_id"] = asset_type_id
        res = _post_object(sess, base_url, payload, verify_ssl)
        if res["ok"] and res.get("id"):
            mapping[canonical_id] = res["id"]
            assets_ok += 1
        else:
            errors.append(f"Asset {canonical_id}: {res.get('error', res.get('status'))}")
        progress_ph.progress(
            (i + 1) / max(len(assets), 1),
            text=f"Cargando assets… {i + 1}/{len(assets)}",
        )
    progress_ph.empty()

    # 3. Cargar Vulnerabilities
    vulns_ok = 0
    for i, vuln in enumerate(vulnerabilities):
        canonical_id   = vuln.get("_pending_asset_lookup")
        vuln_canonical = vuln.get("name")
        real_asset_id  = mapping.get(canonical_id)
        if not real_asset_id:
            errors.append(f"Vuln '{vuln_canonical}': sin ID de Asset para '{canonical_id}', omitida.")
            continue
        payload = {k: v for k, v in vuln.items() if k != "_pending_asset_lookup"}
        payload["type_definition_id"] = vuln_type_id
        payload["primary_parent_id"]  = real_asset_id
        res = _post_object(sess, base_url, payload, verify_ssl)
        if res["ok"] and res.get("id"):
            vuln_mapping[vuln_canonical] = res["id"]
            vulns_ok += 1
        else:
            errors.append(f"Vuln '{vuln_canonical}': {res.get('error', res.get('status'))}")
        progress_ph.progress(
            (i + 1) / max(len(vulnerabilities), 1),
            text=f"Cargando vulnerabilities… {i + 1}/{len(vulnerabilities)}",
        )
    progress_ph.empty()

    return {
        "ok": len(errors) == 0,
        "assets_ok":    assets_ok,
        "assets_total": len(assets),
        "vulns_ok":     vulns_ok,
        "vulns_total":  len(vulnerabilities),
        "errors":       errors,
    }


# ---------------------------------------------------------------------------
# Processing
# ---------------------------------------------------------------------------
if uploaded is not None:
    try:
        joyas_df = pd.read_excel(joyas_uploaded) if joyas_uploaded is not None else None
        result = clean_tenable_export(pd.read_excel(uploaded), joyas_df)
    except Exception as e:
        st.error(f"No se pudo procesar el archivo. Detalle: {e}")
        st.stop()

    ins = result.insights

    st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)

    # -------------------------------------------------------------------------
    # STEP 2 — Resumen ejecutivo (KPI tiles)
    # -------------------------------------------------------------------------
    st.markdown(
        """
        <div class="cpd-section-label">
            <span class="cpd-step-badge">2</span>
            <div>
                <h2 class="cpd-section-title">Resumen ejecutivo</h2>
                <p class="cpd-section-desc">Métricas clave generadas por el motor de limpieza.</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Filas originales", f"{ins['filas_originales']:,}")
    c2.metric("Filas limpias", f"{ins['filas_limpias']:,}")
    c3.metric("Duplicados eliminados", f"{ins['filas_eliminadas_por_duplicado']:,}")
    c4.metric("Reducción total", f"{ins['pct_reduccion']}%")

    c5, c6, c7 = st.columns(3)
    c5.metric("Activos únicos", f"{ins['activos_unicos']:,}")
    c6.metric("Activos con SO inconsistente", f"{ins['activos_con_multiples_os_registrados']:,}")
    c7.metric("Vulnerabilidades críticas", f"{ins['severidad_criticas_conservadas']:,}")

    if joyas_uploaded is not None:
        c8, c9 = st.columns(2)
        c8.metric("Activos 'Joya de la Corona'", f"{ins['activos_joya_corona']:,}")
        c9.metric(
            "Joyas SIN tag 01.ACT.JOYAS",
            f"{ins['activos_joya_sin_tag']:,}",
            help="IP está en el listado de Joyas pero asset.tags no trae la etiqueta 01.ACT.JOYAS",
        )
        if ins["activos_joya_sin_tag"] > 0:
            st.warning(
                f"{ins['activos_joya_sin_tag']} activo(s) están clasificados como "
                "'Joya de la Corona' pero no tienen la etiqueta 01.ACT.JOYAS en asset.tags. "
                "Revisar en la pestaña 'Joyas de la Corona'."
            )

    st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)

    # -------------------------------------------------------------------------
    # STEP 3 — Exploración de datos (Tabs)
    # -------------------------------------------------------------------------
    st.markdown(
        """
        <div class="cpd-section-label">
            <span class="cpd-step-badge">3</span>
            <div>
                <h2 class="cpd-section-title">Exploración de datos</h2>
                <p class="cpd-section-desc">Navega entre los datos limpios, el log de auditoría y la distribución de severidad.</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tab_names = ["Datos limpios", "Auditoría de fusiones", "Distribución de severidad"]
    if joyas_uploaded is not None:
        tab_names.append("Joyas de la Corona")
    tabs = st.tabs(tab_names)
    tab1, tab2, tab3 = tabs[0], tabs[1], tabs[2]

    with tab1:
        st.dataframe(result.clean_df, use_container_width=True, height=420)

    with tab2:
        if result.audit_df.empty:
            st.markdown(
                """
                <div class="cpd-empty-state">
                    <svg class="cpd-empty-state-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" fill="currentColor">
                        <path d="M16 2a14 14 0 1 0 14 14A14 14 0 0 0 16 2zm0 26a12 12 0 1 1 12-12 12 12 0 0 1-12 12zm-1-8h2v2h-2zm0-14h2v12h-2z"/>
                    </svg>
                    <p class="cpd-empty-state-title">Sin duplicados detectados</p>
                    <p class="cpd-empty-state-desc">No se encontraron filas duplicadas que requirieran fusión en este archivo.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.dataframe(result.audit_df, use_container_width=True, height=420)

    if joyas_uploaded is not None:
        with tabs[3]:
            joyas_rows = result.clean_df[result.clean_df["es_joya_corona"]]
            if joyas_rows.empty:
                st.markdown(
                    """
                    <div class="cpd-empty-state">
                        <p class="cpd-empty-state-title">Sin coincidencias</p>
                        <p class="cpd-empty-state-desc">Ninguna IP del archivo coincidió con el listado de Joyas de la Corona.</p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            else:
                sin_tag = joyas_rows[~joyas_rows["tiene_tag_joyas"]]
                if not sin_tag.empty:
                    st.markdown(
                        f'<p style="font-size:0.875rem; font-weight:600; color:{C_RED_60}; margin-bottom:0.5rem;">'
                        "⚠ Inconsistencias — IP en listado de Joyas, sin tag <code>01.ACT.JOYAS</code>:</p>",
                        unsafe_allow_html=True,
                    )
                    st.dataframe(
                        sin_tag[
                            ["asset_id_canonical", "asset.host_name", "asset.ipv4_addresses",
                             "asset.tags", "clasificacion_joyas"]
                        ],
                        use_container_width=True,
                    )
                st.markdown(
                    f'<p style="font-size:0.875rem; font-weight:600; color:{C_GRAY_100}; margin: 1rem 0 0.5rem 0;">'
                    "Todos los activos clasificados como Joya de la Corona:</p>",
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    joyas_rows[
                        ["asset_id_canonical", "asset.host_name", "asset.ipv4_addresses",
                         "tiene_tag_joyas", "clasificacion_joyas"]
                    ],
                    use_container_width=True,
                )

    with tab3:
        sev_order = ["Critical", "High", "Medium", "Low", "Info"]
        sev_colors = {
            "Critical": C_RED_50,
            "High": C_ORANGE_40,
            "Medium": C_YELLOW_30,
            "Low": C_BLUE_60,
            "Info": C_GRAY_20,
        }
        sev_counts = (
            result.clean_df["severity"]
            .value_counts()
            .reindex(sev_order)
            .dropna()
            .reset_index()
        )
        sev_counts.columns = ["severity", "count"]
        st.markdown(
            """
            <div class="cpd-chart-container">
                <p class="cpd-chart-title">Distribución de vulnerabilidades por severidad</p>
                <p class="cpd-chart-subtitle">Post-deduplicación. Datos listos para OpenPages.</p>
            """,
            unsafe_allow_html=True,
        )
        chart = (
            alt.Chart(sev_counts)
            .mark_bar(width={"band": 0.6})
            .encode(
                x=alt.X(
                    "severity:O",
                    sort=sev_order,
                    title=None,
                    axis=alt.Axis(
                        labelFont="IBM Plex Sans",
                        labelFontSize=12,
                        labelColor=C_GRAY_60,
                        domainColor=C_GRAY_20,
                        tickColor=C_GRAY_20,
                    ),
                ),
                y=alt.Y(
                    "count:Q",
                    title="Vulnerabilidades",
                    axis=alt.Axis(
                        labelFont="IBM Plex Sans",
                        labelFontSize=12,
                        labelColor=C_GRAY_60,
                        titleFont="IBM Plex Sans",
                        titleFontSize=12,
                        titleColor=C_GRAY_60,
                        gridColor=C_GRAY_20,
                        domainColor=C_GRAY_20,
                    ),
                ),
                color=alt.Color(
                    "severity:O",
                    sort=sev_order,
                    scale=alt.Scale(
                        domain=sev_order,
                        range=[sev_colors[s] for s in sev_order],
                    ),
                    legend=alt.Legend(
                        orient="bottom",
                        labelFont="IBM Plex Sans",
                        labelFontSize=11,
                        titleFont="IBM Plex Sans",
                        titleFontSize=11,
                        title="Severidad",
                        symbolType="square",
                    ),
                ),
                tooltip=[
                    alt.Tooltip("severity:O", title="Severidad"),
                    alt.Tooltip("count:Q", title="Vulnerabilidades", format=","),
                ],
            )
            .properties(height=300, background="white")
            .configure_view(strokeWidth=0)
        )
        st.altair_chart(chart, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # -------------------------------------------------------------------------
    # STEP 4 — Descarga
    # -------------------------------------------------------------------------
    st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)
    st.markdown(
        """
        <div class="cpd-section-label">
            <span class="cpd-step-badge">4</span>
            <div>
                <h2 class="cpd-section-title">Descarga del archivo limpio</h2>
                <p class="cpd-section-desc">Excel con tres hojas: datos limpios, auditoría de fusiones e insights.</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="cpd-download-tile">', unsafe_allow_html=True)
    st.markdown(
        f'<p class="cpd-download-title">Archivo de vulnerabilidades consolidado</p>'
        f'<p class="cpd-download-desc">Hojas incluidas: <strong>Limpio</strong>, <strong>Auditoría</strong>, <strong>Insights</strong>. '
        f'Encabezados con formato IBM Blue 60 · fuente Arial.</p>',
        unsafe_allow_html=True,
    )

    try:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            result.clean_df.to_excel(writer, sheet_name="Limpio", index=False)
            result.audit_df.to_excel(writer, sheet_name="Auditoria", index=False)
            pd.DataFrame(list(ins.items()), columns=["Metrica", "Valor"]).to_excel(
                writer, sheet_name="Insights", index=False
            )
        buffer.seek(0)

        wb = load_workbook(buffer)
        header_fill = PatternFill("solid", start_color="0F62FE")
        header_font = Font(bold=True, color="FFFFFF", name="Arial")
        body_font = Font(name="Arial")
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font = body_font
            for col in ws.columns:
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 10), 45)
            ws.freeze_panes = "A2"

        final_buffer = io.BytesIO()
        wb.save(final_buffer)
        final_buffer.seek(0)

        st.download_button(
            label="⬇  Descargar vulnerabilidades_limpio.xlsx",
            data=final_buffer,
            file_name="vulnerabilidades_limpio.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as _e4:
        st.error(f"Error generando el archivo Excel (Paso 4): {_e4}")
    st.markdown("</div>", unsafe_allow_html=True)

    # -------------------------------------------------------------------------
    # STEP 5 — Exportar a OpenPages (descarga JSON)
    # -------------------------------------------------------------------------
    st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)
    st.markdown(
        """
        <div class="cpd-section-label">
            <span class="cpd-step-badge">5</span>
            <div>
                <h2 class="cpd-section-title">Exportar a IBM OpenPages</h2>
                <p class="cpd-section-desc">Payloads JSON conformes con la API REST v2 de OpenPages 9.2 — listos para POST a <code>/openpages/api/v2/contents</code>.</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="cpd-download-tile">', unsafe_allow_html=True)
    st.markdown(
        f'<p class="cpd-download-title">Payloads OpenPages (Assets + Vulnerabilities)</p>'
        f'<p class="cpd-download-desc">'
        f'<code>type_definition_id</code> y <code>primary_parent_id</code> se resuelven en tiempo de ejecución '
        f'(<code>get_all_types</code> + tabla asset_id_canonical ↔ ID OpenPages). '
        f'Nombres de campo configurables en <code>openpages_mapper.py</code>.'
        f'</p>',
        unsafe_allow_html=True,
    )
    try:
        openpages_export = build_openpages_export(result.clean_df)
    except Exception as _e5:
        st.error(f"Error generando los payloads de OpenPages (Paso 5): {_e5}")
        openpages_export = None

    if openpages_export is not None:
        openpages_json = json.dumps(openpages_export, indent=2, default=str, ensure_ascii=False)
        st.download_button(
            label="⬇  Descargar openpages_payloads.json",
            data=openpages_json,
            file_name="openpages_payloads.json",
            mime="application/json",
        )
    st.markdown("</div>", unsafe_allow_html=True)

    # -------------------------------------------------------------------------
    # STEP 6 — Carga directa a OpenPages (API REST v2)
    # -------------------------------------------------------------------------
    st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)
    st.markdown(
        """
        <div class="cpd-section-label">
            <span class="cpd-step-badge">6</span>
            <div>
                <h2 class="cpd-section-title">Cargar directamente en IBM OpenPages</h2>
                <p class="cpd-section-desc">
                    Ingresa las credenciales de tu instancia de OpenPages para enviar los payloads
                    generados directamente vía API REST v2 — sin necesidad de descargar el JSON ni
                    ejecutar un script local.
                </p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="cpd-form-tile">', unsafe_allow_html=True)
    st.markdown(
        f'<p class="cpd-download-title">Conexión a IBM OpenPages</p>'
        f'<p class="cpd-download-desc">'
        f'Las credenciales se usan exclusivamente en esta sesión y <strong>no se almacenan</strong> en ningún lugar.'
        f'</p>',
        unsafe_allow_html=True,
    )

    col_op1, col_op2 = st.columns([2, 1])
    with col_op1:
        op_url = st.text_input(
            "URL base de la instancia OpenPages",
            value="http://",
            placeholder="http://hostname:puerto/openpages/api/v2",
            help="Incluye el path completo hasta /api/v2, sin barra final.",
            key="op_url",
        )
    with col_op2:
        op_ssl = st.checkbox(
            "Verificar SSL",
            value=True,
            help="Desmarca solo si la instancia usa un certificado auto-firmado de prueba.",
            key="op_ssl",
        )

    col_op3, col_op4 = st.columns(2)
    with col_op3:
        op_user = st.text_input(
            "Usuario",
            placeholder="admin",
            key="op_user",
        )
    with col_op4:
        op_pass = st.text_input(
            "Contraseña",
            type="password",
            placeholder="••••••••",
            key="op_pass",
        )

    st.markdown("</div>", unsafe_allow_html=True)

    # Botón de carga — solo activo cuando los tres campos tienen valor y los payloads están disponibles
    _creds_ok = bool(
        openpages_export is not None
        and op_url.strip() and op_user.strip() and op_pass.strip()
        and op_url.strip() != "http://"
    )
    if not _creds_ok:
        if openpages_export is None:
            st.caption("Los payloads de OpenPages no están disponibles (revisa el error del Paso 5).")
        else:
            st.caption("Completa la URL, usuario y contraseña para habilitar la carga directa.")

    if st.button(
        "▶  Cargar en OpenPages",
        disabled=not _creds_ok,
        key="btn_load_op",
    ):
        _op_load_result = _run_openpages_load(
            export=openpages_export,
            base_url=op_url.strip().rstrip("/"),
            op_user=op_user.strip(),
            op_pass=op_pass,
            verify_ssl=op_ssl,
        )
        st.session_state["op_load_result"] = _op_load_result

    # Muestra el resultado si ya corrió en esta sesión
    if "op_load_result" in st.session_state:
        _res = st.session_state["op_load_result"]
        _ok = _res.get("ok", False)
        _tile_extra = "" if _ok else " cpd-loader-result-error"
        _title = "Carga completada" if _ok else "Carga finalizada con errores"
        _assets_ok   = _res.get("assets_ok", 0)
        _assets_tot  = _res.get("assets_total", 0)
        _vulns_ok    = _res.get("vulns_ok", 0)
        _vulns_tot   = _res.get("vulns_total", 0)
        _errors      = _res.get("errors", [])
        st.markdown(
            f'<div class="cpd-loader-result{_tile_extra}">'
            f'<p class="cpd-loader-result-title">{_title}</p>'
            f'<p class="cpd-loader-result-stat">Assets cargados: <strong>{_assets_ok} / {_assets_tot}</strong></p>'
            f'<p class="cpd-loader-result-stat">Vulnerabilities cargadas: <strong>{_vulns_ok} / {_vulns_tot}</strong></p>'
            + (
                "".join(
                    f'<p class="cpd-loader-result-stat" style="color:{C_RED_60};">⚠ {e}</p>'
                    for e in _errors[:10]
                )
                + (f'<p class="cpd-loader-result-stat" style="color:{C_RED_60};">… y {len(_errors)-10} error(es) más</p>' if len(_errors) > 10 else "")
                if _errors else ""
            )
            + "</div>",
            unsafe_allow_html=True,
        )

else:
    # -------------------------------------------------------------------------
    # Empty state — waiting for file upload
    # -------------------------------------------------------------------------
    st.markdown('<hr class="cpd-rule">', unsafe_allow_html=True)
    st.markdown(
        f"""
        <div class="cpd-empty-state">
            <svg class="cpd-empty-state-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" fill="{C_GRAY_30}">
                <path d="M26 24v4H6v-4H4v4a2 2 0 0 0 2 2h20a2 2 0 0 0 2-2v-4zm-11-5.17-4.24-4.25-1.42 1.42L16 22l6.66-6.01-1.42-1.42L17 18.83V6h-2z"/>
            </svg>
            <p class="cpd-empty-state-title">Carga un archivo para comenzar</p>
            <p class="cpd-empty-state-desc">
                Selecciona el archivo <strong>.xlsx</strong> exportado de Tenable en el Paso 1.
                Los resultados aparecerán aquí de forma inmediata.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
