"""
India Bond Maturity Tracker — Streamlit app.

Data is pulled directly from the NSDL public API and cached for 24 hours;
if NSDL is down the app serves the saved copy in data/nsdl_active_snapshot.csv
(refreshed daily by snapshot_nsdl.py) with a banner saying so.
MF yield enrichment (Yield / As of / Holders) comes from data/mf_yields.csv
in this repo, built fortnightly from the debt-scheme portfolio disclosures
of HDFC, SBI, ICICI Prudential, Aditya Birla SL, Axis, Nippon, Kotak, UTI
and Tata mutual funds (see build_mf_yields.py). Holders shows each AMC's
market value in INR crore, e.g. "HDFC (50), SBI (100)". Where a more recent BSE/NSE
secondary-market trade exists (data/secondary_yields.csv, built by the
secondary-trades-refresh workflow), it overrides the MF mark.

Deploy: push this repo to GitHub, then connect it at share.streamlit.io
"""

import io
import json
import re
import time
import urllib.parse
import warnings
from datetime import date, datetime
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

# ------------------------------------------------------------------ #
# Page config
# ------------------------------------------------------------------ #
st.set_page_config(
    page_title="India Bond Maturity Tracker",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ------------------------------------------------------------------ #
# Design system (mirrors ratings-tool app.py — Snazzy Indigo)
# ------------------------------------------------------------------ #
_CSS = """
<style>
/* ═══════════════════════════════════════════════
   Snazzy Indigo design system — DM Sans · Indigo · Frosted Glass
   ═══════════════════════════════════════════════ */
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:ital,opsz,wght@0,9..40,300;0,9..40,400;0,9..40,500;0,9..40,600;0,9..40,700;1,9..40,400&display=swap');

/* ── Design tokens ── */
:root {
    --bg:           #FFFFFF;
    --surface:      #FFFFFF;
    --surface-glass:rgba(255,255,255,0.72);
    --border:       #DCE5E1;
    --border-soft:  #E6F0EC;
    --text:         #111827;
    --text-muted:   #6B7280;
    --accent:       #006A4E;
    --accent-hov:   #00523C;
    --accent-light: #F1F7F4;
    --accent-dim:   rgba(0,106,78,0.12);
    --secondary:    #F3F4F6;
    --secondary-hov:#E5E7EB;
    --shadow-xs:    0 1px 3px rgba(0,106,78,0.08);
    --shadow-sm:    0 4px 16px rgba(0,106,78,0.12);
    --shadow-md:    0 8px 32px rgba(0,106,78,0.16);
    --radius-sm:    8px;
    --radius-md:    12px;
    --radius-lg:    16px;
    --font:         'DM Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
}

/* ── Hide Streamlit chrome ── */
#MainMenu, footer, .stDeployButton { visibility: hidden; }

/* ── Global background & font ── */
html, body {
    background-color: var(--bg) !important;
    font-family: var(--font) !important;
    color: var(--text);
}
[data-testid="stApp"],
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
[data-testid="stMainBlockContainer"],
[data-testid="stVerticalBlock"],
.main, .main .block-container,
section.main > div,
.stMainBlockContainer {
    background-color: var(--bg) !important;
    font-family: var(--font) !important;
}
/* Markdown text */
[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] li,
[data-testid="stMarkdownContainer"] span {
    color: var(--text) !important;
    font-family: var(--font) !important;
}

/* ── Use the full width for the table (default side padding is 5rem) ── */
[data-testid="stMainBlockContainer"] {
    padding-left: 2rem !important;
    padding-right: 2rem !important;
    padding-top: 3rem !important;
    max-width: 100% !important;
}
/* ── Viewer-facing: no Fork / GitHub / developer menu ── */
[data-testid="stToolbarActions"],
[data-testid="stMainMenu"],
[data-testid="stAppDeployButton"] { display: none !important; }

/* ── Top header bar ── */
[data-testid="stHeader"] {
    background-color: var(--bg) !important;
    border-bottom: 1px solid var(--border);
}

/* ═══════════════ SIDEBAR — FROSTED GLASS ═══════════════ */
[data-testid="stSidebar"],
[data-testid="stSidebarContent"],
section[data-testid="stSidebar"] > div {
    background: var(--surface-glass) !important;
    backdrop-filter: blur(24px) saturate(180%) !important;
    -webkit-backdrop-filter: blur(24px) saturate(180%) !important;
    border-right: 1px solid rgba(0,106,78,0.15) !important;
}
/* Sidebar section header */
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: var(--accent) !important;
    font-family: var(--font) !important;
    font-size: 0.68rem !important;
    font-weight: 700 !important;
    letter-spacing: 0.1em !important;
    text-transform: uppercase !important;
}
/* All sidebar text */
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span,
[data-testid="stSidebar"] label {
    color: var(--text) !important;
    font-family: var(--font) !important;
}
/* Sidebar widget labels */
[data-testid="stSidebar"] .stTextInput label,
[data-testid="stSidebar"] .stSelectbox label,
[data-testid="stSidebar"] .stMultiSelect label,
[data-testid="stSidebar"] .stSlider label,
[data-testid="stSidebar"] .stNumberInput label,
[data-testid="stSidebar"] .stRadio label,
[data-testid="stSidebar"] .stCheckbox label {
    color: var(--text-muted) !important;
    font-size: 0.73rem !important;
    font-weight: 500 !important;
    letter-spacing: 0.02em;
}
/* Sidebar buttons */
[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"],
[data-testid="stSidebar"] button {
    border-radius: var(--radius-sm) !important;
    font-size: 0.8rem !important;
    background: rgba(255,255,255,0.8) !important;
    border: 1px solid var(--border) !important;
    color: var(--text) !important;
    font-weight: 500 !important;
    font-family: var(--font) !important;
    transition: all 0.15s ease;
}
[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"]:hover,
[data-testid="stSidebar"] button:hover {
    background: white !important;
    border-color: var(--accent) !important;
    color: var(--accent) !important;
    box-shadow: 0 0 0 3px var(--accent-dim) !important;
}
/* Sidebar dividers */
[data-testid="stSidebar"] hr { border-color: var(--border-soft) !important; }

/* ═══════════════ METRIC CARDS ═══════════════ */
[data-testid="stMetric"] {
    background: var(--surface) !important;
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-lg) !important;
    padding: 1.1rem 1.4rem !important;
    box-shadow: var(--shadow-xs) !important;
    transition: box-shadow 0.2s ease, transform 0.2s ease;
    position: relative;
    overflow: hidden;
}
[data-testid="stMetric"]:hover {
    box-shadow: var(--shadow-sm) !important;
    transform: translateY(-1px);
}
[data-testid="stMetric"]::before {
    content: '';
    position: absolute;
    top: 0; left: 0;
    width: 3px; height: 100%;
    background: linear-gradient(180deg, var(--accent), #1F8A6B);
    border-radius: 2px 0 0 2px;
}
[data-testid="stMetricLabel"] p {
    font-size: 0.67rem !important;
    color: var(--text-muted) !important;
    font-weight: 600 !important;
    letter-spacing: 0.08em !important;
    text-transform: uppercase !important;
    font-family: var(--font) !important;
}
[data-testid="stMetricValue"] {
    font-size: 1.6rem !important;
    font-weight: 700 !important;
    color: var(--text) !important;
    letter-spacing: -0.025em !important;
    font-family: var(--font) !important;
}
[data-testid="stMetricDelta"] { font-size: 0.78rem; }

/* ═══════════════ EXPANDERS ═══════════════ */
[data-testid="stExpander"],
[data-testid="stExpanderDetails"] {
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-md) !important;
    background: var(--surface) !important;
    overflow: hidden;
}
[data-testid="stExpander"] details {
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-md) !important;
    background: var(--surface) !important;
    overflow: hidden;
}
[data-testid="stExpanderToggle"],
[data-testid="stExpander"] summary {
    color: var(--text) !important;
    font-weight: 500 !important;
    font-size: 0.83rem !important;
    font-family: var(--font) !important;
    padding: 0.65rem 1rem !important;
    background: var(--surface) !important;
}
[data-testid="stExpanderToggle"]:hover,
[data-testid="stExpander"] summary:hover { background: var(--secondary) !important; }
[data-testid="stExpanderToggle"] p,
[data-testid="stExpander"] summary > span,
[data-testid="stExpander"] summary p { color: var(--text) !important; }

/* ═══════════════ DIVIDERS ═══════════════ */
hr { border-color: var(--border) !important; opacity: 1 !important; }
[data-testid="stDivider"] hr { border-color: var(--border) !important; }

/* ═══════════════ BUTTONS ═══════════════ */
/* Primary — indigo fill */
[data-testid="stBaseButton-primary"],
[data-testid="stDownloadButton"] button {
    border-radius: var(--radius-sm) !important;
    background: linear-gradient(135deg, var(--accent) 0%, #1F8A6B 100%) !important;
    color: #FFFFFF !important;
    border: none !important;
    font-weight: 600 !important;
    font-family: var(--font) !important;
    letter-spacing: 0.01em !important;
    box-shadow: 0 2px 8px var(--accent-dim) !important;
    transition: all 0.2s ease !important;
}
[data-testid="stBaseButton-primary"]:hover,
[data-testid="stDownloadButton"] button:hover {
    background: linear-gradient(135deg, var(--accent-hov) 0%, var(--accent) 100%) !important;
    box-shadow: 0 4px 16px rgba(0,106,78,0.35) !important;
    transform: translateY(-1px);
}
/* Secondary */
[data-testid="stBaseButton-secondary"] {
    border-radius: var(--radius-sm) !important;
    background: var(--accent-light) !important;
    color: var(--accent) !important;
    border: 1px solid rgba(0,106,78,0.25) !important;
    font-weight: 600 !important;
    font-family: var(--font) !important;
    transition: all 0.15s ease !important;
}
[data-testid="stBaseButton-secondary"]:hover {
    background: #D9EBE4 !important;
    border-color: var(--accent) !important;
    box-shadow: 0 0 0 3px var(--accent-dim) !important;
}
/* Minimal */
[data-testid="stBaseButton-minimal"],
[data-testid="stBaseButton-borderless"] {
    border-radius: var(--radius-sm) !important;
    background: transparent !important;
    color: var(--accent) !important;
    border: none !important;
    font-weight: 500 !important;
    font-family: var(--font) !important;
}
[data-testid="stBaseButton-minimal"]:hover,
[data-testid="stBaseButton-borderless"]:hover {
    background: var(--accent-light) !important;
}

/* ═══════════════ DATA TABLE ═══════════════ */
[data-testid="stDataEditor"],
[data-testid="stDataFrame"] {
    border-radius: var(--radius-lg) !important;
    border: 1px solid rgba(0,106,78,0.2) !important;
    box-shadow: var(--shadow-xs) !important;
    overflow: hidden;
    background: var(--surface) !important;
}

/* ═══════════════ INPUTS ═══════════════ */
[data-testid="stTextInput"] input,
[data-testid="stNumberInput"] input {
    background: var(--surface) !important;
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-sm) !important;
    color: var(--text) !important;
    font-family: var(--font) !important;
    font-size: 0.85rem !important;
    transition: border-color 0.15s ease, box-shadow 0.15s ease;
}
[data-testid="stTextInput"] input:focus,
[data-testid="stNumberInput"] input:focus {
    border-color: var(--accent) !important;
    box-shadow: 0 0 0 3px var(--accent-dim) !important;
    outline: none;
}
/* Selectbox */
[data-testid="stSelectbox"] [data-baseweb="select"] > div:first-child,
[data-testid="stMultiSelect"] [data-baseweb="select"] > div:first-child {
    background: var(--surface) !important;
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-sm) !important;
    font-family: var(--font) !important;
    font-size: 0.85rem !important;
}
/* Dropdown menus */
[data-baseweb="popover"] ul,
[data-baseweb="menu"],
[data-baseweb="popover"] [data-baseweb="menu-item"] {
    background: var(--surface) !important;
    font-family: var(--font) !important;
    font-size: 0.83rem !important;
    color: var(--text) !important;
}
[data-baseweb="option"]:hover,
[role="option"]:hover {
    background: var(--secondary) !important;
}
/* Multiselect tags — indigo pill */
[data-baseweb="tag"] {
    background: linear-gradient(135deg, var(--accent), #1F8A6B) !important;
    border-radius: 20px !important;
    border: none !important;
}
[data-baseweb="tag"] span { color: #FFFFFF !important; font-size: 0.78rem !important; font-weight: 500 !important; }

/* ═══════════════ SLIDERS ═══════════════ */
[data-testid="stSlider"] label,
[data-testid="stSlider"] p {
    color: var(--text-muted) !important;
    font-size: 0.75rem !important;
    font-weight: 500 !important;
}
[data-testid="stSlider"] [data-testid="stTickBarMin"],
[data-testid="stSlider"] [data-testid="stTickBarMax"] {
    color: var(--text-muted) !important;
    font-size: 0.7rem !important;
}

/* ═══════════════ CHECKBOXES & RADIOS ═══════════════ */
[data-testid="stCheckbox"] label p,
[data-testid="stCheckbox"] span {
    color: var(--text) !important;
    font-size: 0.83rem !important;
    font-family: var(--font) !important;
}
[data-testid="stRadio"] label p,
[data-testid="stRadio"] > div > label {
    color: var(--text) !important;
    font-size: 0.83rem !important;
    font-family: var(--font) !important;
}
[data-testid="stRadio"] > div > label > div {
    color: var(--text) !important;
}

/* ═══════════════ TOGGLE ═══════════════ */
[data-testid="stToggle"] label,
[data-testid="stToggle"] p {
    color: var(--text) !important;
    font-size: 0.83rem !important;
    font-family: var(--font) !important;
}

/* ═══════════════ TYPOGRAPHY ═══════════════ */
h1, h2, h3, h4 {
    color: var(--text) !important;
    font-family: var(--font) !important;
    font-weight: 700 !important;
    letter-spacing: -0.025em !important;
}
h1 { font-size: 1.65rem !important; line-height: 1.25; }
h2 { font-size: 1.15rem !important; }
h3 { font-size: 0.97rem !important; }
p, li { font-family: var(--font) !important; }

/* Caption / muted text */
[data-testid="stCaptionContainer"] p,
.stCaption p, small {
    color: var(--text-muted) !important;
    font-size: 0.76rem !important;
    font-family: var(--font) !important;
}

/* ═══════════════ ALERTS / INFO ═══════════════ */
[data-testid="stAlert"],
[data-testid="stNotification"],
[data-testid="stAlertContentInfo"],
[data-testid="stAlertContentWarning"],
[data-testid="stAlertContentError"],
[data-testid="stAlertContentSuccess"] {
    border-radius: var(--radius-md) !important;
    font-family: var(--font) !important;
}
[data-testid="stAlert"] p,
[data-testid="stAlertContentInfo"] p { color: var(--text) !important; }

/* ═══════════════ SUBHEADER ═══════════════ */
[data-testid="stSubheader"] h2,
[data-testid="stSubheader"] p {
    color: var(--text) !important;
    font-family: var(--font) !important;
    font-weight: 600 !important;
    font-size: 1.0rem !important;
    letter-spacing: -0.015em !important;
}

/* ═══════════════ SPINNER ═══════════════ */
.stSpinner > div { border-top-color: var(--primary) !important; }

/* ═══════════════ TOAST ═══════════════ */
[data-testid="stToast"] {
    background: var(--surface) !important;
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-md) !important;
    color: var(--text) !important;
    box-shadow: var(--shadow-sm) !important;
    font-family: var(--font) !important;
}

/* ═══════════════ MATERIAL ICON GLYPHS ═══════════════
   Streamlit renders expander arrows / widget icons via the Material Symbols
   ligature font. The DM Sans overrides above must NOT apply to them, or the
   ligature text ("keyboard_arrow_right", …) renders as literal characters
   overlapping the labels. */
[data-testid="stIconMaterial"],
span[data-testid="stIconMaterial"],
[data-testid="stExpanderToggleIcon"],
span[class*="material-symbols"],
i[class*="material-symbols"] {
    font-family: "Material Symbols Rounded" !important;
    font-weight: normal !important;
    letter-spacing: normal !important;
    text-transform: none !important;
}
</style>
"""

# ------------------------------------------------------------------ #
# Constants
# ------------------------------------------------------------------ #
BASE_API = "https://www.indiabondinfo.nsdl.com/bds-service/v1/public/bdsinfo"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Referer": "https://www.indiabondinfo.nsdl.com/CBDServices/",
    "Accept": "*/*",
}

# Saved copy of NSDL's active list, committed daily by the secondary-trades
# workflow (snapshot_nsdl.py). Served when NSDL's own server is down or
# refusing the app (it returned 503 on 2026-12-02, which used to take the
# whole dashboard down).
NSDL_SNAPSHOT_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/nsdl_active_snapshot.csv"
)
NSDL_SNAPSHOT_META_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/nsdl_snapshot_meta.json"
)
NSDL_RETRY_SECONDS = 900   # after a failed live download, wait before retrying

MF_YIELDS_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/mf_yields.csv"
)
MF_HISTORY_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/mf_yields_history.csv"
)
SECONDARY_YIELDS_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/secondary_yields.csv"
)
SECONDARY_HISTORY_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/secondary_yields_history.csv"
)
SECONDARY_META_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/secondary_meta.json"
)
HOLDINGS_MIX_URL = (
    "https://raw.githubusercontent.com/k13-spec/bond-tracker"
    "/main/data/holdings_mix.csv"
)
# GitHub Actions workflow dispatched by the sidebar "Refresh Secondary Trades" button
GH_DISPATCH_URL = (
    "https://api.github.com/repos/k13-spec/bond-tracker"
    "/actions/workflows/secondary-trades-refresh.yml/dispatches"
)
# Self-URL used to make ISINs clickable (deep link to the yield-history view)
APP_BASE_URL = "https://creditnexus-bonds.streamlit.app"

RATING_GRADES = [
    "AAA", "AA+", "AA", "AA-",
    "A+", "A", "A-",
    "BBB+", "BBB", "BBB-",
    "BB+", "BB", "BB-",
    "B+", "B", "B-",
    "CCC+", "CCC", "CCC-", "CC", "C", "D",
    "A1+", "A1", "A2+", "A2", "A3", "A4",
]
# Longest-first alternation + custom boundaries so "AA-" / "AA+" / "BBB-"
# match as themselves instead of collapsing to "AA" / "BBB" (\b treats
# +/- as a boundary, so the old pattern could never return modifier grades).
GRADE_PATTERN = re.compile(
    r"(?<![A-Za-z0-9])("
    + "|".join(re.escape(g)
               for g in sorted(RATING_GRADES, key=len, reverse=True))
    + r")(?![A-Za-z0-9])"
)

# grade integer (ratings DB) -> long-term symbol, most reliable for cross-ref
GRADE_INT2SYM = {
    1: "AAA", 2: "AA+", 3: "AA", 4: "AA-", 5: "A+", 6: "A", 7: "A-",
    8: "BBB+", 9: "BBB", 10: "BBB-", 11: "BB+", 12: "BB", 13: "BB-",
    14: "B+", 15: "B", 16: "B-", 17: "CCC+", 18: "CCC", 19: "CCC-", 20: "D",
}


# ------------------------------------------------------------------ #
# Data loading (cached 24 hours)
# ------------------------------------------------------------------ #

def _parse_date(s) -> str | None:
    if not s:
        return None
    s = str(s).strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def _parse_size_cr(raw) -> float | None:
    """NSDL 'Issue Size(in Rs.)' -> INR crore.

    The field is rupees, but a small tail of filings uses other units
    (units/lakhs/crores) with no way to tell reliably. Values below
    Rs. 1 lakh are treated as unreliable and dropped rather than shown
    as absurd crore figures (the old heuristic let e.g. a raw 500000
    through as "500,000 Cr", wrecking any size-based sort).
    """
    if raw is None or raw == "":
        return None
    try:
        val = float(str(raw).replace(",", "").strip())
        if val < 1e5:          # < Rs. 1 lakh: zero, garbage, or unknown unit
            return None
        return round(val / 1e7, 2)
    except (ValueError, TypeError):
        return None


_COUPON_ZERO_RE = re.compile(r"^(zero\s*coupon|zero|nil)$", re.I)

# NCD-only universe (2026-08-06): drop convertibles and preference-share-style
# instruments. NSDL's Type of Instrument only says "Debentures"/"Bonds", so
# detection is from the Security Description. Plain bonds (bank Tier-2, PSU,
# deep-discount) are non-convertible debt and stay.
_CONVERTIBLE_RE = re.compile(
    r"\b(CCD|OCD|PCD|FCD)S?\b|COMPULSOR\w* CONVERT|OPTIONAL\w* CONVERT|"
    r"PARTLY CONVERT|FULLY CONVERT", re.I)
_PREF_RE = re.compile(
    r"\bNCRPS\b|\bCRPS\b|\bOCRPS\b|\bRPS\b|\bNCPS\b|PREFERENCE SHARE|PREF\.? SHARE",
    re.I)


def _parse_coupon(raw) -> tuple[float | None, str]:
    """NSDL 'Coupon Rate (%)' -> (numeric rate or None, detail text).

    NSDL mixes plain numbers with text: zero-coupon markers, floating-rate
    formulas ("SBI BASE RATE+300 BASIS POINT", "RESET RATE"), and
    market-linked debenture underlyings ("NIFTY 50 INDEX LINKED", "SENSEX").
    The numeric column stays sortable; the text moves to Coupon Detail.
    """
    if not raw:
        return None, ""
    s = str(raw).strip()
    num = s.rstrip("%").strip().replace(",", "")
    try:
        val = float(num)
        if val == 0:
            return 0.0, "Zero Coupon"
        return round(val, 4), ""
    except ValueError:
        pass
    if _COUPON_ZERO_RE.match(s):
        return 0.0, "Zero Coupon"
    if s.upper() in ("N.A", "N.A.", "NA", "-"):
        return None, ""
    return None, re.sub(r"\s+", " ", s)


def _primary_rating(raw: str | None) -> str | None:
    if not raw:
        return None
    grades = GRADE_PATTERN.findall(str(raw))
    return grades[0] if grades else None


def _listing(mode: str | None) -> str:
    if not mode:
        return "Unknown"
    m = str(mode).lower()
    if "public" in m:
        return "Listed"
    if "private" in m:
        return "Unlisted"
    return "Unknown"


PERP_YEAR = 9999     # NSDL's placeholder redemption year for perpetuals


class NSDLUnavailable(RuntimeError):
    """NSDL's live list failed AND no saved copy could be loaded."""


def _download_nsdl_active() -> tuple[list, list]:
    """Live download of NSDL's active list -> (headers, data rows).

    Three attempts with a short back-off: NSDL's server throws transient
    5xx errors and dropped connections.
    """
    last = None
    for attempt in range(3):
        try:
            session = requests.Session()
            session.headers.update(HEADERS)
            try:      # cookie-priming visit; best-effort
                session.get("https://www.indiabondinfo.nsdl.com/CBDServices/",
                            timeout=15)
            except requests.RequestException:
                pass
            time.sleep(0.3)

            resp = session.get(
                f"{BASE_API}/listofsecurities?type=Active",
                timeout=(15, 120),
                stream=True,
            )
            resp.raise_for_status()
            data = resp.content

            warnings.filterwarnings("ignore", category=UserWarning)
            wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True,
                                        data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            if len(rows) < 2:
                raise ValueError("NSDL returned an empty list")
            return list(rows[0]), rows[1:]
        except Exception as e:
            last = e
            if attempt < 2:
                time.sleep(2 * (attempt + 1))
    raise last


def _parse_nsdl_rows(headers, rows) -> pd.DataFrame:
    """NSDL active-list rows (live download or saved copy) -> bond table."""
    col = {h: i for i, h in enumerate(headers) if h}
    isin_idx = col.get("ISIN", 1)

    def g(row, *names):
        for n in names:
            idx = col.get(n)
            if idx is not None and idx < len(row) and row[idx] is not None:
                v = str(row[idx]).strip()
                if v and v not in ("-", "N.A.", "NA"):
                    return v
        return None

    today = date.today().isoformat()
    records = []
    for row in rows:
        if not row or len(row) <= isin_idx or not row[isin_idx]:
            continue
        isin = str(row[isin_idx] or "").strip()
        if not isin or not isin.startswith("IN"):
            continue

        maturity_date = _parse_date(g(row, "Date of Redemption/Conversion"))
        if not maturity_date or maturity_date < today:
            continue

        # NCD-only universe: purge convertibles (CCD/OCD/PCD) and
        # preference-share-style instruments
        _desc = g(row, "Security Description") or ""
        if _CONVERTIBLE_RE.search(_desc) or _PREF_RE.search(_desc):
            continue

        issue_date    = _parse_date(g(row, "Date of Allotment"))
        raw_rating    = g(row, "Credit Rating")
        mode_of_issue = g(row, "Mode of Issue") or ""
        coupon_val, coupon_detail = _parse_coupon(g(row, "Coupon Rate (%)"))

        records.append({
            "ISIN":            isin,
            "Issuer":          g(row, "Name of Issuer"),
            "Type":            g(row, "Type of Instrument"),
            "Series":          g(row, "Series"),
            "Description":     g(row, "Security Description"),
            "Mode of Issue":   mode_of_issue,
            "Coupon Rate (%)": coupon_val,
            "Coupon Detail":   coupon_detail,
            "Coupon Type":     g(row, "Coupon Type"),
            "Coupon Freq":     g(row, "Frequency of Interest Payment"),
            "Issue Date":      issue_date,
            "Maturity Date":   maturity_date,
            "Issue Size (Cr)": _parse_size_cr(g(row, "Issue Size(in Rs.)")),
            "Rating":          _primary_rating(raw_rating),
            "Rating (Full)":   raw_rating,
            "Listing Status":  _listing(mode_of_issue),
            "Sector":          (g(row, "Business Sector") or "").split("(")[0].strip(),
            "Issuer Type":     g(row, "Type of Issuer-Ownership"),
        })

    df = pd.DataFrame(records)
    if not df.empty:
        df["Issue Date"]    = pd.to_datetime(df["Issue Date"], errors="coerce")
        df["Maturity Date"] = pd.to_datetime(df["Maturity Date"], errors="coerce")
        df["Coupon Rate (%)"] = pd.to_numeric(df["Coupon Rate (%)"], errors="coerce")
        df["Issue Size (Cr)"] = pd.to_numeric(df["Issue Size (Cr)"], errors="coerce")
        today_dt = pd.Timestamp(date.today())
        df["Days to Maturity"] = (df["Maturity Date"] - today_dt).dt.days.astype("Int64")
        # Renewable-energy issuers (power producers, not their lenders) get
        # their own sub-sector under Infrastructure — NSDL lumps them into
        # Electric Utilities / Energy / Power etc.
        _renew = (df["Issuer"].str.contains(_RENEW_RE, na=False)
                  & (df["Sector"].map(_sector_group) != "Financial Institutions"))
        df.loc[_renew, "Sector"] = "Renewable Energy"
        # Effective PSU flag: NSDL's Type of Issuer-Ownership field where
        # filled, else name-based detection (the field is blank for ~10%
        # of rows and NSDL sometimes misfiles well-known PSUs).
        _own_psu = df["Issuer Type"].fillna("").str.startswith("Public Sector")
        df["PSU"] = (_own_psu | df["Issuer"].apply(_is_psu)).map(
            {True: "PSU", False: "Non-PSU"})
        # Perpetuals: NSDL files instruments with no redemption date (bank
        # AT1s, NBFC perpetual debt, corporate perps) with the placeholder
        # 31/12/9999. The date is kept as the sort key, so they rank as the
        # longest maturity, but they are shown as "Perp" and have no
        # days-to-maturity.
        _perp = df["Maturity Date"].dt.year >= PERP_YEAR
        df["Perpetual"] = _perp.map({True: "Yes", False: "No"})
        df.loc[_perp, "Days to Maturity"] = pd.NA
    return df


@st.cache_data(ttl=86400, show_spinner=False)   # cache 24 hours
def _load_bonds_live() -> pd.DataFrame:
    """Download and parse the active bond list from NSDL. Cached 24 h.

    Raises on any failure (so a failure is never cached)."""
    headers, rows = _download_nsdl_active()
    df = _parse_nsdl_rows(headers, rows)
    if df.empty:
        raise ValueError("NSDL's list parsed to zero bonds")
    return df


@st.cache_data(ttl=3600, show_spinner=False)
def _load_bonds_snapshot() -> tuple[pd.DataFrame, str]:
    """Saved copy of NSDL's active list from this repo -> (bonds, as-of).

    Same raw NSDL columns as the live file, run through the same parser.
    Cached 1 h. Also accepts local file paths in the two URLs (tests).
    """
    raw = pd.read_csv(NSDL_SNAPSHOT_URL, dtype=str, keep_default_na=False)
    rows = [tuple(v if v != "" else None for v in r)
            for r in raw.itertuples(index=False, name=None)]
    df = _parse_nsdl_rows(list(raw.columns), rows)
    if df.empty:
        raise ValueError("saved NSDL copy parsed to zero bonds")
    as_of = ""
    try:
        if NSDL_SNAPSHOT_META_URL.startswith("http"):
            r = requests.get(NSDL_SNAPSHOT_META_URL, timeout=15)
            r.raise_for_status()
            meta = json.loads(r.text)
        else:
            with open(NSDL_SNAPSHOT_META_URL, encoding="utf-8") as f:
                meta = json.load(f)
        as_of = str(meta.get("as_of") or "")
    except Exception:
        pass
    return df, as_of


@st.cache_resource
def _nsdl_state() -> dict:
    """Process-wide note of where the bond list last came from.

    source: "live" or "snapshot"; as_of: snapshot date (ISO) when on the
    saved copy; error: last live-download error; retry_after: epoch seconds
    before which the live download is not re-attempted (so an NSDL outage
    doesn't make every click wait on a dead server).
    """
    return {"source": "live", "as_of": "", "error": "", "retry_after": 0.0}


def load_bonds() -> pd.DataFrame:
    """Active bond list: live from NSDL, else the saved copy in this repo."""
    state = _nsdl_state()
    if time.time() >= state["retry_after"]:
        try:
            df = _load_bonds_live()
            state.update(source="live", as_of="", error="", retry_after=0.0)
            return df
        except Exception as e:
            state["error"] = str(e)
            state["retry_after"] = time.time() + NSDL_RETRY_SECONDS
    try:
        df, as_of = _load_bonds_snapshot()
    except Exception as snap_err:
        state["retry_after"] = 0.0     # nothing to show: retry live next visit
        raise NSDLUnavailable(
            f"{state['error']} (saved copy also unavailable: {snap_err})"
        ) from snap_err
    state.update(source="snapshot", as_of=as_of)
    return df


# ------------------------------------------------------------------ #
# MF fortnightly yield enrichment (cached 1 hour)
# ------------------------------------------------------------------ #

@st.cache_data(ttl=3600, show_spinner=False)
def _load_mf_latest_raw() -> pd.DataFrame:
    """Download mf_yields.csv (latest fortnightly snapshot), as-is. Cached 1 h."""
    try:
        mf = pd.read_csv(MF_YIELDS_URL)
        mf["isin"] = mf["isin"].astype(str).str.strip()
        return mf.drop_duplicates(subset="isin", keep="first")
    except Exception:
        return pd.DataFrame(
            columns=["isin", "yield", "as_of", "holders", "source",
                     "mf_rating", "instrument_name"])


def _load_mf_yields() -> pd.DataFrame:
    """Latest MF yields shaped for the table merge (ISIN / Yield / As of / Src / Holders)."""
    mf = _load_mf_latest_raw().copy()
    if mf.empty:
        return pd.DataFrame(columns=["ISIN", "Yield (%)", "As of", "Src", "Holders"])
    mf["as_of"] = pd.to_datetime(mf["as_of"], errors="coerce").dt.strftime("%d/%m/%Y")
    return mf.rename(columns={
        "isin":    "ISIN",
        "yield":   "Yield (%)",
        "as_of":   "As of",
        "source":  "Src",
        "holders": "Holders",
    })[["ISIN", "Yield (%)", "As of", "Src", "Holders"]]


@st.cache_data(ttl=3600, show_spinner=False)
def _load_mf_history() -> pd.DataFrame:
    """Download mf_yields_history.csv — every (isin, as_of) yield ever collected.

    One row per ISIN per fortnightly disclosure; grows by one date each refresh.
    Cached 1 h. Columns: isin, as_of (datetime), yield, source, holders.
    """
    try:
        h = pd.read_csv(MF_HISTORY_URL)
        h["isin"] = h["isin"].astype(str).str.strip()
        h["as_of"] = pd.to_datetime(h["as_of"], errors="coerce")
        h = h.dropna(subset=["as_of", "yield"])
        return h.sort_values(["isin", "as_of"])
    except Exception:
        return pd.DataFrame(columns=["isin", "as_of", "yield", "source", "holders"])


# ------------------------------------------------------------------ #
# Secondary-market trade enrichment (BSE/NSE, cached 10 minutes)
# ------------------------------------------------------------------ #

@st.cache_data(ttl=600, show_spinner=False)
def _load_secondary_yields() -> pd.DataFrame:
    """Download secondary_yields.csv — one chosen best BSE/NSE trade per ISIN.

    Cached 10 min (shorter than MF, so a pushed refresh shows up quickly).
    Columns: isin, yield, as_of (datetime), source ("BSE"/"NSE"), trade_value_cr.
    """
    try:
        sec = pd.read_csv(SECONDARY_YIELDS_URL)
        sec["isin"] = sec["isin"].astype(str).str.strip()
        sec["as_of"] = pd.to_datetime(sec["as_of"], errors="coerce")
        sec = sec.dropna(subset=["as_of", "yield"])
        return sec.drop_duplicates(subset="isin", keep="first")
    except Exception:
        return pd.DataFrame(
            columns=["isin", "yield", "as_of", "source", "trade_value_cr"])


@st.cache_data(ttl=600, show_spinner=False)
def _load_secondary_history() -> pd.DataFrame:
    """Download secondary_yields_history.csv — every captured trade, append-only.

    Cached 10 min. Columns: isin, yield, as_of (datetime), source, trade_value_cr.
    """
    try:
        h = pd.read_csv(SECONDARY_HISTORY_URL)
        h["isin"] = h["isin"].astype(str).str.strip()
        h["as_of"] = pd.to_datetime(h["as_of"], errors="coerce")
        h = h.dropna(subset=["as_of", "yield"])
        return h.sort_values(["isin", "as_of"])
    except Exception:
        return pd.DataFrame(
            columns=["isin", "yield", "as_of", "source", "trade_value_cr"])


# ------------------------------------------------------------------ #
# Spread vs NABARD benchmark
# ------------------------------------------------------------------ #
NABARD_ISIN_RE = r"^INE261F(08|16)"   # NABARD bonds only (INE261F14… = CPs, excluded)
NABARD_MAX_GAP_DAYS = 10              # benchmark maturity must be within ±10 days
NABARD_AGE_WEIGHT = 2.0               # cost = |maturity gap days| + 2 × (yield age days)
NABARD_MIN_TRADE_CR = 50.0            # exchange trades count only if ≥ ₹50 cr


def _attach_nabard_spread(df: pd.DataFrame, mf_hist: pd.DataFrame,
                          sec_hist: pd.DataFrame, today) -> pd.DataFrame:
    """Add Spread (bps) and NABARD Ref* columns to every bond that has a yield.

    Benchmark candidates = every dated NABARD bond observation in the MF
    history plus every BSE/NSE trade of ≥ ₹50 cr in the trade history, joined
    to the NSDL universe for the maturity date. For each bond the candidate
    with the lowest cost wins, where
        cost = |benchmark maturity − bond maturity| in days
               + NABARD_AGE_WEIGHT × (today − benchmark as-of) in days,
    subject to the maturity gap being ≤ NABARD_MAX_GAP_DAYS; ties go to the
    smaller gap. Freshness is measured against today (not the bond's own
    as-of). Bonds with no candidate inside the window, and NABARD's own
    bonds, are left blank.
    """
    out_cols = ["Spread (bps)", "NABARD Ref", "NABARD Mat",
                "NABARD Yield (%)", "NABARD As of", "NABARD Src"]
    for c in out_cols:
        df[c] = None

    parts = []
    if not mf_hist.empty:
        m = mf_hist[mf_hist["isin"].str.match(NABARD_ISIN_RE)]
        parts.append(m[["isin", "yield", "as_of", "source"]])
    if not sec_hist.empty:
        s = sec_hist[sec_hist["isin"].str.match(NABARD_ISIN_RE)]
        s = s[pd.to_numeric(s["trade_value_cr"], errors="coerce") >= NABARD_MIN_TRADE_CR]
        parts.append(s[["isin", "yield", "as_of", "source"]])
    if not parts:
        return df
    cand = pd.concat(parts, ignore_index=True)
    cand["yield"] = pd.to_numeric(cand["yield"], errors="coerce")
    cand = cand.dropna(subset=["yield", "as_of"])

    mats = df.loc[df["ISIN"].str.match(NABARD_ISIN_RE), ["ISIN", "Maturity Date"]]
    mats = mats.dropna(subset=["Maturity Date"]).drop_duplicates("ISIN")
    cand = cand.merge(mats, left_on="isin", right_on="ISIN", how="inner")
    if cand.empty:
        return df

    today_ts = pd.Timestamp(today)
    cand["age"] = (today_ts - cand["as_of"]).dt.days.clip(lower=0)
    # keep one row per (isin, as_of): the latest source wins ties trivially
    cand = cand.sort_values(["isin", "as_of"]).drop_duplicates(
        ["isin", "as_of"], keep="last").reset_index(drop=True)

    target = df["Yield (%)"].notna() & df["Maturity Date"].notna() \
        & ~df["ISIN"].str.match(NABARD_ISIN_RE)
    idx = np.flatnonzero(target.to_numpy())
    if idx.size == 0:
        return df

    b_mat = df["Maturity Date"].to_numpy(dtype="datetime64[D]")[idx].astype("int64")
    c_mat = cand["Maturity Date"].to_numpy(dtype="datetime64[D]").astype("int64")
    gap = np.abs(b_mat[:, None] - c_mat[None, :])                     # bonds × cands
    cost = gap + NABARD_AGE_WEIGHT * cand["age"].to_numpy()[None, :]
    cost = np.where(gap <= NABARD_MAX_GAP_DAYS, cost, np.inf)
    # tie-break on smaller gap: add a sub-unit nudge so equal costs prefer it
    cost = cost + gap * 1e-6
    best = cost.argmin(axis=1)
    ok = np.isfinite(cost[np.arange(idx.size), best])
    rows = idx[ok]
    picks = cand.iloc[best[ok]].reset_index(drop=True)

    bond_yld = pd.to_numeric(df["Yield (%)"].iloc[rows], errors="coerce").to_numpy()
    df.loc[df.index[rows], "Spread (bps)"] = np.round(
        (bond_yld - picks["yield"].to_numpy()) * 100.0, 0)
    df.loc[df.index[rows], "NABARD Ref"] = picks["isin"].to_numpy()
    df.loc[df.index[rows], "NABARD Mat"] = picks["Maturity Date"].to_numpy()
    df.loc[df.index[rows], "NABARD Yield (%)"] = picks["yield"].to_numpy()
    df.loc[df.index[rows], "NABARD As of"] = picks["as_of"].to_numpy()
    df.loc[df.index[rows], "NABARD Src"] = picks["source"].to_numpy()
    df["Spread (bps)"] = pd.to_numeric(df["Spread (bps)"], errors="coerce")
    df["NABARD Yield (%)"] = pd.to_numeric(df["NABARD Yield (%)"], errors="coerce")
    df["NABARD Mat"] = pd.to_datetime(df["NABARD Mat"], errors="coerce")
    df["NABARD As of"] = pd.to_datetime(df["NABARD As of"], errors="coerce")
    return df


@st.cache_data(ttl=21600, show_spinner=False)
def _load_holdings_mix() -> pd.DataFrame:
    """Quarterly investor-category holdings mix per ISIN (NSDL statement).

    Built by fetch_holdings.py (holdings-refresh workflow, quarterly) for
    yield-covered bonds. Columns: isin, as_of, mix — e.g.
    "MF 88%, Banks 8%, FPI 4%". Cached 6 h.
    """
    try:
        h = pd.read_csv(HOLDINGS_MIX_URL)
        h["isin"] = h["isin"].astype(str).str.strip()
        return h.drop_duplicates(subset="isin", keep="first")
    except Exception:
        return pd.DataFrame(columns=["isin", "as_of", "mix"])


@st.cache_data(ttl=600, show_spinner=False)
def _load_secondary_meta() -> dict:
    """Download secondary_meta.json ({"last_refresh": ISO datetime}). Cached 10 min.

    Also accepts a local file path in SECONDARY_META_URL (used by tests).
    """
    try:
        if SECONDARY_META_URL.startswith("http"):
            r = requests.get(SECONDARY_META_URL, timeout=15)
            r.raise_for_status()
            return json.loads(r.text)
        with open(SECONDARY_META_URL, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


# ------------------------------------------------------------------ #
# Sector grouping (mirrors ratings tool)
# ------------------------------------------------------------------ #
_SECTOR_GROUPS = {
    "Corporate": [
        "Auto", "Auto Components", "Automobiles", "2/3 Wheelers",
        "Passenger Cars & Utility Vehicles", "Commercial Vehicles", "Tractors",
        "Tyres & Rubber Products", "Batteries - Automobile",
        "Aerospace & Defense", "Bearings", "Castings & Forgings",
        "Cement & Cement Products", "Chemicals", "Chemicals & Petrochemicals",
        "Specialty Chemicals", "Commodity Chemicals", "Carbon Black",
        "Dyes And Pigments", "Explosives", "Fertilizers  ",
        "Petrochemicals", "Petroleum Products", "Consumable Fuels",
        "Consumer Durables", "Consumer Electronics", "Household Appliances",
        "Household Products", "Personal Care", "Personal Products",
        "Gems, Jewellery And Watches", "Diversified Consumer Products",
        "Diversified FMCG", "FMCG", "Cigarettes & Tobacco Products",
        "Food Products", "Dairy Products", "Packaged Foods",
        "Other Food Products", "Edible Oil", "Sugar", "Tea & Coffee",
        "Other Beverages", "Breweries & Distilleries", "Agriculture",
        "Animal Feed", "Other Agricultural Products",
        "Healthcare", "Pharmaceuticals", "Pharmaceuticals ",
        "Biotechnology", "Hospital", "Healthcare Service Provider",
        "Healthcare Research, Analytics & Technology",
        "Medical Equipment & Supplies",
        "Technology", "Information Technology",
        "Computers - Software & Consulting", "Computers Hardware & Equipments",
        "IT Enabled Services", "Software Products", "Data Processing Services",
        "E-Learning", "Business Process Outsourcing (BPO) / Knowledge Process Outsourcing (KPO)",
        "Digital Entertainment", "Media & Entertainment",
        "Film Production, Distribution & Exhibition",
        "TV Broadcasting & Software Production", "Electronic Media",
        "Advertising & Media Agencies",
        "Retail", "Diversified Retail", "Speciality Retail",
        "E-Retail/ E- Commerce", "Distributors", "Trading & Distributors",
        "Education", "Hotels & Resorts", "Restaurants",
        "Amusement Parks/ Other Recreation", "Tour, Travel Related Services",
        "Construction", "Civil Construction", "Real Estate",
        "Residential, Commercial Projects", "Real Estate Investment Trusts (REITs)",
        "Real Estate related services",
        "Textiles & Apparels", "Garments & Apparels",
        "Cotton Textiles - Composite", "Other Textile Products",
        "Iron & Steel", "Iron & Steel Products", "Ferrous Metals",
        "Diversified Metals", "Aluminium, Copper & Zinc Products",
        "Minerals & Mining", "Coal",
        "Cement & Cement Products", "Other Construction Materials",
        "Paper & Paper Products", "Forest Products", "Printing & Publication",
        "Packaging", "Plastic Products - Consumer",
        "Industrial Manufacturing", "Industrial Products",
        "Heavy Electrical Equipment", "Electrical Equipment",
        "Industrial Electronics", "Industrial Machinery",
        "Engineering, Designing & Construction",
        "Diversified", "Multi-Product Companies", "Holding Company",
        "Trading - Chemicals", "Trading - Metals", "Trading - Minerals",
        "Consumer Services", "Commercial Services & Supplies",
        "Diversified Commercial Services", "Consulting Services",
        "Wellness", "Other Consumer Services",
    ],
    "Infrastructure": [
        "Infrastructure", "Civil Construction",
        "Renewable Energy",   # derived sub-sector (issuer-name based)
        "Energy", "Power", "Other Utilities",
        "Electric Utilities", "Electricity Generation", "Power Trading",
        "Power - Transmission", "Power - Distribution", "Multi Utilities", "Utilities",
        "Oil Exploration & Production", "Refineries & Marketing",
        "Oil Storage & Transportation", "Gas Transmission/ Marketing",
        "LPG/CNG/PN G/LNG Supplier", "Industrial Gas",
        "Airport & Airport services", "Airline",
        "Port & Port services", "Dredging", "Shipping",
        "Railways", "Road Transport", "Toll bridge operator",
        "Logistics Solution Provider", "Transport Related Services",
        "Waste Management", "Water Supply & Management",
        "Telecom - Cellular & Fixed line services",
        "Telecom - Equipment & Accessories", "Telecom - Infrastructure",
        "Other Telecom Services",
    ],
    "Financial Institutions": [
        "Finance", "Financial Institution",
        # NSDL sector strings arrive with a "(...)" suffix that the app
        # strips for display — both variants must be listed, otherwise
        # e.g. NBFCs fall through to the default (Corporate) bucket.
        "Non-Banking Financial Company (NBFC)", "Non-Banking Financial Company",
        "NBFC", "Housing Finance Company",
        "Private Sector Bank", "Public Sector Bank", "Other Bank",
        "Asset Management Company", "Investment Company",
        "Life Insurance", "General Insurance", "Other Insurance Companies",
        "Insurance Distributors",
        "Financial Technology (Fintech)", "Financial Technology",
        "Stockbroking & Allied",
        "Depositories, Clearing Houses and Other Intermediaries",
        "Other Capital Market related Services", "Other Financial Services",
    ],
}

# Renewable-energy issuer detection (power producers / IPPs). Lenders to the
# sector (IREDA, cleantech NBFCs) stay under Financial Institutions — the
# override in load_bonds() skips issuers whose NSDL sector is financial.
_RENEW_RE = re.compile(
    r"renewab|solar|\bwind\b|windpower|wind power|windfarm|green energy|"
    r"green power|greenko|clean ?energy|cleantech|clean ?max|hydro ?power|"
    r"hydroelectric|photovolta|\brenew\b|suzlon|inox wind|avaada|"
    r"azure power|juniper green|serentica|ayana renewable|amp energy|"
    r"fourth partner|o2 power|radiance renew|virescent|adani green|"
    r"tata power renewable|continuum green|vena energy|sael\b",
    re.I,
)

_PSU_FRAGMENTS = [
    "ntpc ", "bhel ", " sail ", "ongc", "iocl", "gail ",
    "nalco", "nmdc", "nhpc", "npcil", "powergrid", "power grid",
    "irfc", "nhai ", "hudco", "sidbi", "nabard",
    "coal india", "indian oil", "bharat petroleum",
    "hindustan petroleum", "oil and natural gas",
    "gas authority", "steel authority",
    "national aluminium", "national mineral development",
    "national thermal power", "national highways authority",
    "bharat heavy electricals", "bharat electronics",
    "bharat dynamics", "hindustan aeronautics",
    "state bank of india", "punjab national bank",
    "bank of baroda", "bank of india", "bank of maharashtra",
    "canara bank", "union bank of india", "central bank of india",
    "indian bank ", "uco bank", "jammu and kashmir bank",
    "life insurance corporation",
    "power finance corp", "rural electrification corp",
    "housing and urban development", "national bank for agriculture",
    "export import bank", "exim bank",
    "rec limited", "pfc limited",
    "food corporation of india", "oil india", "mrpl", "bpcl", "hpcl",
    # verified against NSDL's Type of Issuer-Ownership field, 2026-08-05
    "indian railway finance", "india infrastructure finance",
    "indian renewable energy development", "nuclear power corporation",
    "national housing bank", "financing infrastructure and development",
    "thdc ", "mtnl", "bsnl", "bharat sanchar", "mahanagar telephone",
    "pnb housing", "ircon", "rites ", "nbcc ", "moil ",
    "mazagon dock", "garden reach ship", "goa shipyard",
    "engineers india", "rashtriya chemicals", "national fertilizers",
    "seci ", "solar energy corporation",
    # state-government entities: discoms/transcos, state FIs, civic bodies
    "power corporation", "energy corporation", "electricity board",
    "state electricity", "rajya vidyut", "prasaran nigam", "vidyut nigam",
    "power distribution company", "power generation co",
    "municipal corporation", "nagar nigam",
    "metropolitan development authority", "capital region development",
    "infrastructure development board", "state beverages",
    "kerala financial corporation", "kerala infrastructure investment",
    "mineral development corporation", "industrial infrastructure corporation",
]


def _is_psu(name) -> bool:
    # NaN / None / non-string issuer names must not crash the filter
    if not isinstance(name, str):
        return False
    n = (" " + name.lower() + " ")
    return any(f in n for f in _PSU_FRAGMENTS)


def _sector_group(sector: str) -> str:
    for grp, members in _SECTOR_GROUPS.items():
        if sector in members:
            return grp
    return "Corporate"


# ------------------------------------------------------------------
# Ratings-DB enrichment (optional, cached)
# ------------------------------------------------------------------
_CO_STOP_RT = {"limited","ltd","private","pvt","llp","corporation",
              "corp","inc","co","bank","finance","financial"}


def _normalize_co_rt(name: str) -> str:
    words = [w.strip('.,&') for w in name.lower().split()]
    return " ".join(w for w in words if w not in _CO_STOP_RT).strip()


@st.cache_data(ttl=3600, show_spinner=False)
def _load_ratings_lookup() -> dict:
    """Download ratings_current.csv from ratings-tool repo. Cached 1h."""
    url = ("https://raw.githubusercontent.com/k13-spec/ratings-tool"
           "/master/data/ratings_current.csv")
    try:
        df = pd.read_csv(url)
        lookup = {}
        for _, row in df.iterrows():
            key = _normalize_co_rt(str(row.get("company_name", "")))
            if key:
                lookup[key] = {
                    "rating":  str(row.get("rating", "") or ""),
                    "grade":   int(row["grade"]) if pd.notna(row.get("grade")) else None,
                    "agency":  str(row.get("agency", "") or ""),
                    "outlook": str(row.get("outlook", "") or ""),
                    "date":    str(row.get("rating_date", "") or ""),
                }
        return lookup
    except Exception:
        return {}


@st.cache_data(ttl=3600, show_spinner=False)
def _load_prefix_map() -> dict:
    """ISIN issuer-prefix (first 7 chars) -> ratings-DB company name.

    Built by ratings-tool/build_isin_map.py from NSDL issuer codes — turns the
    fuzzy name join into an exact ISIN lookup. Cached 1 h; empty dict if the
    map isn't published yet.
    """
    url = ("https://raw.githubusercontent.com/k13-spec/ratings-tool"
           "/master/data/issuer_prefix_map.csv")
    try:
        df = pd.read_csv(url)
        return {str(p): str(c) for p, c in
                zip(df["isin_prefix"], df["company_name"])}
    except Exception:
        return {}



# ------------------------------------------------------------------ #
# App UI
# ------------------------------------------------------------------ #

st.markdown(_CSS, unsafe_allow_html=True)


# ------------------------------------------------------------------ #
# Yield-history view (deep link: ?isin=INE...)
# Clicking an ISIN in the main table lands here. Rendered INSTEAD of the
# main table, and before the NSDL load so it opens instantly.
# ------------------------------------------------------------------ #

def _render_yield_history(isin: str) -> None:
    import altair as alt

    meta = _load_mf_latest_raw()
    row = meta[meta["isin"] == isin]
    name = str(row["instrument_name"].iloc[0]) if not row.empty and pd.notna(row["instrument_name"].iloc[0]) else ""
    rating = str(row["mf_rating"].iloc[0]) if not row.empty and pd.notna(row["mf_rating"].iloc[0]) else ""

    st.markdown(
        f"""
        <div style="background:linear-gradient(135deg,#006A4E 0%,#1F8A6B 50%,#3FA384 100%);
                    border-radius:16px;padding:24px 32px;margin-bottom:16px;
                    box-shadow:0 8px 32px rgba(0,106,78,0.22);">
            <div style="font-family:'DM Sans',sans-serif;font-size:0.78rem;font-weight:600;
                        color:rgba(255,255,255,0.75);letter-spacing:0.08em;margin-bottom:4px;">
                YIELD HISTORY</div>
            <div style="font-family:'DM Sans',sans-serif;font-size:1.45rem;font-weight:700;
                        color:#FFFFFF;letter-spacing:-0.02em;line-height:1.25;">{isin}</div>
            <div style="font-family:'DM Sans',sans-serif;font-size:0.9rem;
                        color:rgba(255,255,255,0.85);margin-top:2px;">
                {name}{(" &middot; " + rating) if rating else ""}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(f'<a href="{APP_BASE_URL}" target="_self" style="font-family:\'DM Sans\','
                'sans-serif;font-size:13px;font-weight:600;color:#006A4E;'
                'text-decoration:none;">← Back to all bonds</a>',
                unsafe_allow_html=True)

    mf_hist = _load_mf_history()
    sec_hist = _load_secondary_history()
    hm = mf_hist[mf_hist["isin"] == isin].copy()
    hs = sec_hist[sec_hist["isin"] == isin].copy()
    if not hm.empty:
        hm["kind"] = hm["source"].astype(str)                # AMC name
    if not hs.empty:
        hs["kind"] = hs["source"].astype(str) + " trade"     # "BSE trade" / "NSE trade"
    h = pd.concat([hm, hs], ignore_index=True).sort_values("as_of")
    for _c in ("holders", "trade_value_cr", "kind"):
        if _c not in h.columns:
            h[_c] = float("nan")
    if h.empty:
        st.info("No yield history for this ISIN yet. History builds up one "
                "point per fortnightly MF disclosure (refreshed on the 5th and "
                "20th of each month) plus any captured BSE/NSE trades.")
        return

    latest, first = h.iloc[-1], h.iloc[0]
    prev = h.iloc[-2] if len(h) > 1 else None
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Latest yield", f"{latest['yield']:.2f}%",
              help=f"As of {latest['as_of']:%d %b %Y} ({latest['source']})")
    c2.metric("vs previous fortnight",
              f"{(latest['yield'] - prev['yield']) * 100:+.0f} bps"
              if prev is not None else "—",
              help=f"Previous: {prev['yield']:.2f}% as of {prev['as_of']:%d %b %Y}"
              if prev is not None else "Only one data point so far")
    c3.metric("Data points", f"{len(h)}",
              help=f"{first['as_of']:%d %b %Y} → {latest['as_of']:%d %b %Y}")
    c4.metric("Holders (latest)",
              f"{len(str(latest['holders']).split(';'))}" if pd.notna(latest["holders"]) else "0",
              help=str(latest["holders"]))

    # ---- Overlay: compare against another ISIN (e.g. a NABARD benchmark) ----
    _mat_re = re.compile(r"\((\d{2}/\d{2}/\d{4})\)")

    def _mat_of(n):
        m = _mat_re.search(str(n or ""))
        return (pd.to_datetime(m.group(1), format="%d/%m/%Y", errors="coerce")
                if m else pd.NaT)

    _my_mat = _mat_of(name)
    _hist_isins = set(mf_hist["isin"]) | set(sec_hist["isin"])
    _nab = meta[meta["isin"].str.match(NABARD_ISIN_RE)
                & meta["isin"].isin(_hist_isins)
                & (meta["isin"] != isin)].copy()
    _nab["mat"] = _nab["instrument_name"].apply(_mat_of)
    if pd.notna(_my_mat):
        _nab["gap"] = (_nab["mat"] - _my_mat).abs().dt.days
        _nab = _nab.sort_values(["gap", "isin"], na_position="last")
    else:
        _nab["gap"] = float("nan")
        _nab = _nab.sort_values(["mat", "isin"], na_position="last")

    def _nab_label(r):
        mat = f" · {r['mat']:%d/%m/%Y}" if pd.notna(r["mat"]) else ""
        gap = f" · Δ{int(r['gap'])}d" if pd.notna(r["gap"]) else ""
        return f"{r['isin']}{mat}{gap}"

    _nab_opts = {_nab_label(r): r["isin"] for _, r in _nab.iterrows()}

    _qp_overlay = st.query_params.get("overlay", "").strip().upper()
    oc1, oc2 = st.columns(2)
    _typed = oc1.text_input(
        "Overlay another ISIN", value=_qp_overlay, placeholder="e.g. INE261F08691",
        help="Plot a second bond's yield history on the same chart — e.g. the "
             "closest-maturity NABARD benchmark. Any ISIN with MF-mark or BSE/NSE "
             "trade history works. Typed ISIN takes precedence over the picker.",
    ).strip().upper()
    _pick = oc2.selectbox(
        "…or pick a NABARD benchmark (closest maturity first)",
        options=["—"] + list(_nab_opts.keys()), index=0,
        help="NABARD bonds with yield history, sorted by maturity gap (Δ days) "
             "to this bond where its maturity is known.",
    )
    overlay = _typed or (_nab_opts.get(_pick, "") if _pick != "—" else "")
    if overlay == isin:
        overlay = ""
    if overlay:
        st.query_params["overlay"] = overlay
    elif "overlay" in st.query_params:
        del st.query_params["overlay"]

    h["series"] = isin
    ho = pd.DataFrame()
    if overlay:
        om = mf_hist[mf_hist["isin"] == overlay].copy()
        os_ = sec_hist[sec_hist["isin"] == overlay].copy()
        if not om.empty:
            om["kind"] = om["source"].astype(str)
        if not os_.empty:
            os_["kind"] = os_["source"].astype(str) + " trade"
        ho = pd.concat([om, os_], ignore_index=True).sort_values("as_of")
        for _c in ("holders", "trade_value_cr", "kind"):
            if _c not in ho.columns:
                ho[_c] = float("nan")
        if ho.empty:
            st.warning(f"No yield history found for {overlay} — it needs at least "
                       "one MF mark or a ≥₹1cr BSE/NSE trade.")
        else:
            ho["series"] = overlay
            _orow = meta[meta["isin"] == overlay]
            _oname = (str(_orow["instrument_name"].iloc[0])
                      if not _orow.empty and pd.notna(_orow["instrument_name"].iloc[0])
                      else "")
            ol = ho.iloc[-1]
            sp = (latest["yield"] - ol["yield"]) * 100
            k1, k2, k3 = st.columns(3)
            k1.metric(f"Overlay latest ({overlay})", f"{ol['yield']:.2f}%",
                      help=f"{_oname or overlay} · as of {ol['as_of']:%d %b %Y} ({ol['source']})")
            k2.metric("Spread vs overlay (latest)", f"{sp:+.0f} bps",
                      help=f"{isin} {latest['yield']:.2f}% ({latest['as_of']:%d %b %Y}) minus "
                           f"{overlay} {ol['yield']:.2f}% ({ol['as_of']:%d %b %Y}) — "
                           "latest observations, which may be on different dates")
            k3.metric("Overlay data points", f"{len(ho)}",
                      help=f"{ho.iloc[0]['as_of']:%d %b %Y} → {ol['as_of']:%d %b %Y}")

    plot = pd.concat([h, ho], ignore_index=True) if not ho.empty else h
    plot = plot.assign(**{"Yield (%)": plot["yield"]})
    _domain = [isin] + ([overlay] if not ho.empty else [])
    chart = (
        alt.Chart(plot)
        .mark_line(strokeWidth=2.5, point=alt.OverlayMarkDef(size=90, filled=True))
        .encode(
            x=alt.X("as_of:T", title="Date",
                    axis=alt.Axis(format="%d %b %y", labelAngle=0)),
            y=alt.Y("Yield (%):Q", scale=alt.Scale(zero=False)),
            color=alt.Color("series:N", title=None,
                            scale=alt.Scale(domain=_domain, range=["#006A4E", "#F59E0B"]),
                            legend=alt.Legend(orient="top") if not ho.empty else None),
            tooltip=[
                alt.Tooltip("series:N", title="ISIN"),
                alt.Tooltip("as_of:T", title="As of", format="%d %b %Y"),
                alt.Tooltip("Yield (%):Q", format=".2f"),
                alt.Tooltip("kind:N", title="Source"),
            ],
        )
        .properties(height=380)
    )
    st.altair_chart(chart, use_container_width=True)
    if len(h) == 1:
        st.caption("One data point so far — the trendline builds up with every "
                   "fortnightly disclosure (5th and 20th of each month).")

    # ---- Excel export of the plotted series (the chart menu only saves PNG/SVG).
    # Real dates and numbers (not display strings) so it sorts/charts in Excel.
    _xl = plot.sort_values(["series", "as_of"]).copy()
    _xl["as_of"] = pd.to_datetime(_xl["as_of"]).dt.date
    _xl["trade_value_cr"] = pd.to_numeric(_xl["trade_value_cr"], errors="coerce")
    _xl = _xl.rename(columns={"series": "ISIN", "as_of": "As of", "kind": "Source",
                              "trade_value_cr": "Trade Value (Cr)",
                              "holders": "Holders"})
    _xl = _xl[["ISIN", "As of", "Yield (%)", "Source", "Trade Value (Cr)", "Holders"]]
    _xbuf = io.BytesIO()
    with pd.ExcelWriter(_xbuf, engine="openpyxl") as _xw:
        _xl.to_excel(_xw, sheet_name="Yield series", index=False)
        _ws = _xw.sheets["Yield series"]
        for _r in _ws.iter_rows(min_row=2, min_col=2, max_col=5):
            _r[0].number_format = "DD-MMM-YYYY"
            _r[1].number_format = "0.00"
            _r[3].number_format = "#,##0.00"
        for _col, _w in zip("ABCDEF", (16, 14, 11, 34, 17, 60)):
            _ws.column_dimensions[_col].width = _w
        _ws.freeze_panes = "A2"
    _xname = f"yield_history_{isin}" + (f"_vs_{overlay}" if not ho.empty else "")
    st.download_button(
        label=f"Download yield series ({len(_xl):,} points) as Excel",
        data=_xbuf.getvalue(),
        file_name=f"{_xname}_{date.today().isoformat()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    shown = plot.drop(columns=["Yield (%)"]).rename(columns={"as_of": "As of", "yield": "Yield (%)",
                                 "kind": "Source", "holders": "Holders",
                                 "series": "ISIN"})
    shown = shown.sort_values("As of")
    shown["As of"] = shown["As of"].dt.strftime("%d/%m/%Y")
    shown["Trade Value (Cr)"] = shown["trade_value_cr"].apply(
        lambda x: f"{x:,.2f}" if pd.notna(x) else "—")
    shown["Holders"] = shown["Holders"].fillna("—")
    _cols = (["ISIN"] if not ho.empty else []) + ["As of", "Yield (%)", "Source",
                                                  "Trade Value (Cr)", "Holders"]
    st.dataframe(shown[_cols].iloc[::-1], hide_index=True, use_container_width=True)


_qp_isin = st.query_params.get("isin", "").strip().upper()
if _qp_isin:
    _render_yield_history(_qp_isin)
    st.stop()
st.markdown(
    """
    <div style="
        background: linear-gradient(135deg, #006A4E 0%, #1F8A6B 50%, #3FA384 100%);
        border-radius: 16px;
        padding: 28px 32px 22px 32px;
        margin-bottom: 8px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        box-shadow: 0 8px 32px rgba(0,106,78,0.22);
    ">
        <div>
            <div style="font-family:'DM Sans',sans-serif;font-size:1.65rem;font-weight:700;
                        color:#FFFFFF;letter-spacing:-0.025em;line-height:1.2;margin-bottom:6px;">
                India Bond Maturity Tracker
            </div>
            <div style="font-family:'DM Sans',sans-serif;font-size:0.83rem;font-weight:400;
                        color:rgba(255,255,255,0.8);letter-spacing:0.01em;">
                NSDL India Bond Info &middot; Refreshed every 24 hours &nbsp;&nbsp;|&nbsp;&nbsp;
                Yields from MF fortnightly disclosures and BSE/NSE trades
            </div>
        </div>
        <div>
            <a href="https://creditnexus.streamlit.app/" target="_blank"
               rel="noopener noreferrer"
               style="font-family:'DM Sans',sans-serif;font-size:13px;font-weight:600;
                      color:#006A4E;background:#FFFFFF;border-radius:8px;
                      padding:7px 16px;text-decoration:none;white-space:nowrap;
                      box-shadow:0 2px 8px rgba(0,0,0,0.12);display:inline-block;">
                ↗ Credit Ratings
            </a>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# Load + enrich the bond universe.
# 2026-11-12: the whole enrichment (yield merges, NABARD spread, the ~22k-row
# ratings join and date parsing) used to run at module level on EVERY rerun,
# i.e. on every click of any filter. It is now built once and cached; the
# "Refresh Data" button (cache clear) and the 10-minute TTL pick up new data.
@st.cache_data(ttl=600, show_spinner=False)
def _build_universe(today_iso: str) -> pd.DataFrame:
    df = load_bonds()
    if df.empty:
        return df
    # MF yield enrichment (Yield / As of / Src / Holders), merged by ISIN
    _mf_yields = _load_mf_yields()
    if not _mf_yields.empty:
        df = df.merge(_mf_yields, on="ISIN", how="left")
    else:
        df["Yield (%)"] = None
        df["As of"] = None
        df["Src"] = None
        df["Holders"] = None

    # Secondary-trade override (BSE/NSE): where an exchange trade exists and is
    # strictly more recent than the MF mark (or the bond has no MF mark at all),
    # show the traded yield / trade date instead, with Src = exchange name.
    _secondary = _load_secondary_yields()
    if not _secondary.empty:
        _sec = _secondary.rename(columns={
            "isin":   "ISIN",
            "yield":  "_sec_yield",
            "as_of":  "_sec_as_of",
            "source": "_sec_src",
        })[["ISIN", "_sec_yield", "_sec_as_of", "_sec_src"]]
        df = df.merge(_sec, on="ISIN", how="left")
        _mf_as_of = pd.to_datetime(df["As of"], format="%d/%m/%Y", errors="coerce")
        _override = df["_sec_yield"].notna() & (
            df["Yield (%)"].isna() | (df["_sec_as_of"] > _mf_as_of)
        )
        df.loc[_override, "Yield (%)"] = df.loc[_override, "_sec_yield"]
        df.loc[_override, "As of"] = df.loc[_override, "_sec_as_of"].dt.strftime("%d/%m/%Y")
        df.loc[_override, "Src"] = df.loc[_override, "_sec_src"]
        df = df.drop(columns=["_sec_yield", "_sec_as_of", "_sec_src"])

    # Spread vs the closest-maturity, freshest NABARD benchmark (see
    # _attach_nabard_spread for the selection rule). Needs Maturity Date + Yield.
    df = _attach_nabard_spread(df, _load_mf_history(), _load_secondary_history(),
                               date.today())

    # ------------------------------------------------------------------ #
    # Latest-rating cross-reference (ratings tool DB)
    # NSDL's Credit Rating field is as filed at issuance and often stale.
    # Where the issuer is found in the ratings DB (creditnexus ratings
    # tracker), Rating shows the current rating and Rating Src the agency;
    # otherwise it falls back to the NSDL at-issuance rating.
    # ------------------------------------------------------------------ #
    df["Rating (NSDL)"] = df["Rating"]
    df["Rating Src"] = "NSDL"
    df["Rated On"] = pd.NaT
    _rt_lookup = _load_ratings_lookup()
    if _rt_lookup:
        _pfx_map = _load_prefix_map()
        _db_syms, _db_agencies, _db_dates = [], [], []
        for _isin, _issuer in zip(df["ISIN"], df["Issuer"]):
            # 1) exact join via the ISIN issuer-prefix map (immune to name quirks)
            _rec = None
            _cname = _pfx_map.get(str(_isin)[:7])
            if _cname:
                _rec = _rt_lookup.get(_normalize_co_rt(_cname))
            # 2) fall back to the normalized-name join
            if _rec is None:
                _rec = _rt_lookup.get(
                    _normalize_co_rt(_issuer) if isinstance(_issuer, str) else "")
            # Prefer the DB's parsed grade integer (exact, incl. +/- modifiers);
            # fall back to parsing the rating string.
            _sym = (GRADE_INT2SYM.get(_rec.get("grade"))
                    or _primary_rating(_rec.get("rating"))) if _rec else None
            _db_syms.append(_sym)
            _db_agencies.append((_rec.get("agency") or "").strip() if _rec else "")
            _db_dates.append((_rec.get("date") or "") if _rec else "")
        df["_db_rating"] = _db_syms
        _has_db = df["_db_rating"].notna()
        df.loc[_has_db, "Rating"] = df.loc[_has_db, "_db_rating"]
        df["_db_agency"] = _db_agencies
        df.loc[_has_db, "Rating Src"] = df.loc[_has_db, "_db_agency"]
        # rating_date strings mix formats ("2026-01-29", "July 04, 2025",
        # "2026-03-30T00:00:00+05:30", …); parse per unique value and strip any
        # timezone — pandas 3.x raises on mixed formats in one vectorised
        # to_datetime call, and mixing tz-aware with naive Timestamps degrades
        # the Series to object dtype, which .loc/assignment then rejects.
        _dcache = {}
        def _pdate(s):
            if not s or s in ("nan", "None"):
                return pd.NaT
            if s not in _dcache:
                try:
                    _ts = pd.to_datetime(s, errors="coerce")
                    if _ts is not pd.NaT and getattr(_ts, "tzinfo", None) is not None:
                        _ts = _ts.tz_localize(None)
                    _dcache[s] = _ts
                except (ValueError, TypeError):
                    _dcache[s] = pd.NaT
            return _dcache[s]
        _dates = pd.to_datetime(
            pd.Series([_pdate(d) for d in _db_dates], index=df.index),
            errors="coerce")
        df["Rated On"] = _dates.where(_has_db)
        df = df.drop(columns=["_db_rating", "_db_agency"])

    # Market-linked debentures: identified from the Coupon Detail text (index /
    # equity / commodity / G-sec linked underlyings, as filed with NSDL)
    _MLD_RE = re.compile(r"nifty|sensex|index|leap|gold|silver|mcx|basket|"
                         r"underlying|linked|revenue of", re.I)
    df["MLD"] = df["Coupon Detail"].fillna("").str.contains(_MLD_RE).map(
        {True: "Yes", False: "No"})

    # Quarterly investor-category holdings mix (NSDL per-ISIN statement),
    # available for yield-covered bonds
    _hm = _load_holdings_mix()
    if not _hm.empty:
        df = df.merge(_hm.rename(columns={"isin": "ISIN", "mix": "Holders Mix",
                                          "as_of": "Holders Mix As Of"}),
                      on="ISIN", how="left")
    else:
        df["Holders Mix"] = None
        df["Holders Mix As Of"] = None
    return df


with st.spinner("Loading bond data from NSDL… (first load takes ~30 seconds)"):
    try:
        df = _build_universe(date.today().isoformat())
    except NSDLUnavailable as e:
        st.error("NSDL's bond data service is not responding right now, and "
                 "no saved copy of the bond list is available yet. Please "
                 "try again in a few minutes.")
        st.caption(f"Technical detail: {e}")
        st.stop()
    except Exception as e:
        st.error(f"Failed to load data from NSDL: {e}")
        st.stop()

if df.empty:
    st.warning("No upcoming bond maturities found.")
    st.stop()

# NSDL down: say so plainly, and date the bond list honestly
_nsdl = _nsdl_state()
_bonds_as_of = date.today().strftime("%d %b %Y")
if _nsdl.get("source") == "snapshot":
    _snap_txt = ""
    try:
        _bonds_as_of = (datetime.fromisoformat(_nsdl.get("as_of") or "")
                        .strftime("%d %b %Y"))
        _snap_txt = f" from {_bonds_as_of}"
    except ValueError:
        _bonds_as_of = "Saved copy"
    st.warning(
        "NSDL's bond data service is not responding right now, so the bond "
        f"list below is the saved copy{_snap_txt}. Yields and trades are "
        "unaffected. The live list returns on its own once NSDL is back.")

# Stats row
today = date.today()
col1, col2, col3, col4 = st.columns(4)
col1.metric("Upcoming Bonds", f"{len(df):,}")
col2.metric("Maturing in 30 days",  f"{(df['Days to Maturity'] <= 30).sum():,}")
col3.metric("With Yield", f"{df['Yield (%)'].notna().sum():,}")
col4.metric("Data as of", _bonds_as_of)

# ------------------------------------------------------------------ #
# Views (presets), table controls and sidebar filters
# ------------------------------------------------------------------ #
# A "view" is a named set of filter defaults. Picking one re-mounts every
# filter widget with that view's defaults (same epoch mechanism as Reset
# Filters); the user can then adjust any filter from there.
GRADE_OPTIONS = {
    "AAA only":       ["AAA"],
    "AA+ or better":  ["AAA", "AA+"],
    "AA or better":   ["AAA", "AA+", "AA"],
    "AA- or better":  ["AAA", "AA+", "AA", "AA-"],
    "A+ or better":   ["AAA", "AA+", "AA", "AA-", "A+"],
    "A or better":    ["AAA", "AA+", "AA", "AA-", "A+", "A"],
    "A- or better":   ["AAA", "AA+", "AA", "AA-", "A+", "A", "A-"],
    "BBB+ or better": ["AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+"],
    "All rated":      RATING_GRADES,
    "All (inc. unrated)": None,
}
SORT_OPTIONS = [
    "Maturity Date", "Issue Date", "Issue Size (Cr)", "Coupon Rate (%)",
    "Rating", "Issuer", "Days to Maturity", "Yield (%)", "Spread (bps)",
]
PSU_OPTIONS = ["All", "Exclude PSU", "PSU only"]
MLD_OPTIONS = ["All", "Exclude MLDs", "Only MLDs"]

PRESETS = {
    "High grade": {
        "grade": "A+ or better", "with_yield": True, "mld": "Exclude MLDs",
        "help": "A+ and above, bonds with a yield (MF mark or exchange trade), MLDs excluded",
    },
    "AAA/AA+ · 90 days": {
        "grade": "AA+ or better", "days": 90, "mld": "Exclude MLDs",
        "help": "Top-rated paper redeeming in the next 90 days",
    },
    "Refi pipeline · 12m": {
        "grade": "A+ or better", "days": 360, "mld": "Exclude MLDs",
        "help": "A+ and above redeeming within ~12 months, with or without a yield",
    },
    "PSU vs NABARD": {
        "psu": "PSU only", "with_yield": True, "mld": "Exclude MLDs",
        "sort": "Spread (bps)", "asc": False,
        "help": "PSU bonds with a yield, widest spread over the NABARD benchmark first",
    },
    "All bonds": {
        "help": "The full NSDL universe of outstanding NCDs and bonds, no filters",
    },
}
DEFAULT_PRESET = "High grade"

if "flt_epoch" not in st.session_state:
    st.session_state.flt_epoch = 0
if "preset" not in st.session_state:
    # A deep link from the ratings dashboard (?issuer=...) should show every
    # bond of that issuer, not only the high-grade, yield-covered ones.
    st.session_state.preset = ("All bonds" if st.query_params.get("issuer", "")
                               else DEFAULT_PRESET)
_fe = st.session_state.flt_epoch
_P = PRESETS.get(st.session_state.preset, PRESETS[DEFAULT_PRESET])


def _apply_preset(name: str, clear_query: bool = False) -> None:
    """Switch view: drop every filter widget's state and re-mount them
    (bumping the epoch changes their keys) with the view's defaults."""
    if clear_query:
        st.query_params.clear()        # also clears an ?issuer= pre-fill
    for _k in list(st.session_state.keys()):
        if _k.startswith(("flt_", "bchk_")) and _k != "flt_epoch":
            del st.session_state[_k]
    st.session_state.preset = name
    st.session_state.flt_epoch = st.session_state.get("flt_epoch", 0) + 1
    st.rerun()


# ------------------------------------------------------------------ #
# Column picker — which table columns are shown. Remembered per browser
# in localStorage through a tiny bidirectional component (col_store/):
# the "get" instance (below) reports the stored value to Python on first
# render, the "set" instance (after the controls) writes the current choice.
# The choice is also mirrored into the URL (?cols=A|B|C, or ?cols=* for
# every column) so a view can be bookmarked/shared. Deliberately NOT
# epoch-keyed: switching views / Reset Filters leaves the columns alone.
# A first-time visitor gets the Core set. (Earlier attempts: reload-with-
# ?cols= from a components.html iframe is blocked by the iframe sandbox; a
# cookie is not forwarded to the server by Streamlit Cloud's proxy.)
# ------------------------------------------------------------------ #
ALL_DISPLAY_COLS = [
    "ISIN", "Issuer", "Coupon Rate (%)", "Coupon Detail", "Issue Date",
    "Maturity Date", "Days to Maturity", "Issue Size (Cr)", "Rating",
    "Rating Src", "Rated On", "Yield (%)", "As of", "Src",
    "Spread (bps)", "NABARD Ref", "NABARD Mat", "NABARD Yield (%)", "NABARD As of",
    "Holders", "Holders Mix", "Sector"
]
CORE_DISPLAY_COLS = [
    "ISIN", "Issuer", "Coupon Rate (%)", "Maturity Date", "Issue Size (Cr)",
    "Rating", "Yield (%)", "As of", "Spread (bps)", "Holders",
]
_COLS_LS_KEY = "bt_visible_cols"   # localStorage key (per browser)
_col_store = components.declare_component(
    "bt_col_store", path=str(Path(__file__).parent / "col_store"))


def _cols_from_param(raw: str) -> list:
    if raw == "*":
        return list(ALL_DISPLAY_COLS)
    return [c for c in raw.split("|") if c in ALL_DISPLAY_COLS] if raw else []


if "col_picker" not in st.session_state:
    st.session_state.col_picker = (_cols_from_param(st.query_params.get("cols", ""))
                                   or list(CORE_DISPLAY_COLS))
    st.session_state.cols_restored = "cols" in st.query_params
if not st.session_state.get("cols_restored"):
    # Ask the browser what it remembers; None until the component reports.
    _stored = _col_store(mode="get", name=_COLS_LS_KEY, default=None, key="col_store_get")
    if _stored is not None:
        st.session_state.cols_restored = True
        _stored_cols = _cols_from_param(str(_stored))
        if _stored_cols:
            st.session_state.col_picker = _stored_cols

# ---- Views row ----
st.markdown(
    '<div style="font-size:0.72rem;font-weight:600;letter-spacing:0.08em;'
    'text-transform:uppercase;color:#6B7280;margin:2px 0 6px 2px">Views</div>',
    unsafe_allow_html=True,
)
_pcols = st.columns(len(PRESETS))
for _pc, _pname in zip(_pcols, PRESETS):
    if _pc.button(
        _pname, key=f"preset_btn_{_pname}", use_container_width=True,
        type="primary" if _pname == st.session_state.preset else "secondary",
        help=PRESETS[_pname]["help"],
    ):
        _apply_preset(_pname, clear_query=True)

# ---- Table controls (search, rating, sort, columns) ----
_k1, _k2, _k3, _k4, _k5 = st.columns([3, 1.6, 1.6, 1.3, 1.2])
_qp_issuer = st.query_params.get("issuer", "")     # deep-link pre-fill
search_query = _k1.text_input(
    "Search by ISIN or issuer", placeholder="e.g. INE002A07HF3, Tata, HDFC",
    value=_qp_issuer, key=f"flt_search_{_fe}",
).strip()
grade_choice = _k2.selectbox(
    "Minimum rating", options=list(GRADE_OPTIONS.keys()),
    index=list(GRADE_OPTIONS.keys()).index(_P.get("grade", "All (inc. unrated)")),
    key=f"flt_grade_{_fe}",
)
selected_grade_set = GRADE_OPTIONS[grade_choice]
sort_col = _k3.selectbox(
    "Sort by", SORT_OPTIONS,
    index=SORT_OPTIONS.index(_P.get("sort", "Maturity Date")),
    key=f"flt_sort_{_fe}",
)
sort_asc = _k4.selectbox(
    "Order", ["Ascending", "Descending"],
    index=0 if _P.get("asc", True) else 1,
    key=f"flt_order_{_fe}",
) == "Ascending"
with _k5:
    # spacer so the button lines up with the labelled inputs beside it
    st.markdown('<div style="height:1.75rem"></div>', unsafe_allow_html=True)
    with st.popover("Columns", use_container_width=True):
        st.caption("Choose which columns the table shows. Remembered in this "
                   "browser for next time. The CSV export always has every column.")
        _cb1, _cb2 = st.columns(2)
        if _cb1.button("All", use_container_width=True, key="cols_all"):
            st.session_state.col_picker = list(ALL_DISPLAY_COLS)
        if _cb2.button("Core", use_container_width=True, key="cols_core",
                       help="ISIN, Issuer, Coupon, Maturity, Size, Rating, Yield, As of, Spread, Holders"):
            st.session_state.col_picker = list(CORE_DISPLAY_COLS)
        visible_cols = st.multiselect(
            "Visible columns", ALL_DISPLAY_COLS, key="col_picker",
            label_visibility="collapsed",
        )

# Resolve + persist the column choice (blank selection = show everything)
visible_cols = [c for c in ALL_DISPLAY_COLS if c in (visible_cols or ALL_DISPLAY_COLS)]
if len(visible_cols) == len(ALL_DISPLAY_COLS):
    _cols_value = "*"
else:
    _cols_value = "|".join(visible_cols)
# Keep the URL clean for the default (Core) view
_cols_param = "" if visible_cols == CORE_DISPLAY_COLS else _cols_value
if _cols_param:
    if st.query_params.get("cols", "") != _cols_param:
        st.query_params["cols"] = _cols_param
elif "cols" in st.query_params:
    del st.query_params["cols"]
# Persist to localStorage once the stored value has been consulted (never
# before, or the default would overwrite the remembered view).
if st.session_state.get("cols_restored"):
    _col_store(mode="set", name=_COLS_LS_KEY, value=_cols_value, default=True,
               key="col_store_set")


def _sector_multiselects(available_sectors: list) -> list:
    """One searchable multiselect per sector group; blank = no sector filter."""
    grouped: dict[str, list] = {"Corporate": [], "Infrastructure": [],
                                "Financial Institutions": []}
    for _s in available_sectors:
        grouped[_sector_group(_s)].append(_s)
    chosen: list = []
    for _grp, _members in grouped.items():
        if not _members:
            continue
        chosen += st.multiselect(
            _grp, sorted(_members), key=f"flt_sec_{_grp}_{_fe}",
            placeholder="All",
        )
    return chosen


with st.sidebar:
    st.header("Filters")

    if st.button("✕  Reset Filters", type="secondary", use_container_width=True,
                 help="Clear the search box and return to the default view "
                      f"({DEFAULT_PRESET}). Does not re-fetch any data."):
        _apply_preset(DEFAULT_PRESET, clear_query=True)

    # ---- Maturity ----
    maturity_years = sorted(df["Maturity Date"].dt.year.dropna().unique().astype(int).tolist())
    selected_years = st.multiselect(
        "Maturity year", maturity_years, placeholder="All",
        format_func=lambda y: "Perp" if y >= PERP_YEAR else str(y),
        key=f"flt_years_{_fe}")
    max_days = st.slider(
        "Maturing within N days (0 = no limit)",
        min_value=0, max_value=3650, value=int(_P.get("days", 0)), step=30,
        key=f"flt_days_{_fe}",
    )

    # ---- Rating ----
    exact_ratings = st.multiselect(
        "Exact ratings",
        options=RATING_GRADES,
        default=[],
        placeholder="Any (uses Minimum rating)",
        key=f"flt_exact_{_fe}",
        help="Show only bonds whose current rating is one of the ticked "
             "grades (e.g. tick just AA-). Overrides Minimum rating. "
             "Ratings are cross-referenced against the ratings tracker DB "
             "where the issuer is covered; otherwise the NSDL rating is used.",
    )

    # ---- Yield / MF holdings ----
    only_with_yield = st.checkbox(
        "Only bonds with a yield",
        value=bool(_P.get("with_yield", False)),
        key=f"flt_yld_{_fe}",
        help="Show only bonds that have a yield: an MF valuation mark from "
             "the latest fortnightly disclosures or a recent BSE/NSE trade.",
    )
    only_mf_held = st.checkbox(
        "Only MF-held bonds",
        key=f"flt_mf_{_fe}",
        help="Show only bonds appearing in the latest fortnightly debt-scheme "
             "disclosures of HDFC / SBI / ICICI Pru / Aditya Birla / Axis / "
             "Nippon / Kotak / UTI / Tata MF",
    )

    # ---- Issue size ----
    sc1, sc2 = st.columns(2)
    min_size = sc1.number_input("Min size (₹ cr)", min_value=0.0, value=0.0, step=50.0,
                                format="%.0f", key=f"flt_szmin_{_fe}")
    max_size = sc2.number_input("Max size (₹ cr)", min_value=0.0, value=0.0, step=500.0,
                                format="%.0f", key=f"flt_szmax_{_fe}",
                                help="0 = no limit")

    st.divider()

    # ---- Issuer / instrument ----
    psu_choice = st.radio(
        "PSU / sovereign",
        options=PSU_OPTIONS,
        index=PSU_OPTIONS.index(_P.get("psu", "All")),
        horizontal=True,
        key=f"flt_psu_{_fe}",
        help="Government-owned / public sector issuers. Uses NSDL's "
             "Type of Issuer-Ownership field, backed up by name-based "
             "detection where NSDL leaves it blank or misfiles it.",
    )
    mld_choice = st.radio(
        "Market-linked debentures",
        options=MLD_OPTIONS,
        index=MLD_OPTIONS.index(_P.get("mld", "All")),
        horizontal=True,
        key=f"flt_mld_{_fe}",
        help="MLDs are detected from the coupon text filed with NSDL "
             "(Nifty/Sensex/index/gold/G-sec-linked underlyings — see the "
             "Coupon Detail column).",
    )
    listed_choice = st.radio(
        "Listing status",
        options=["All", "Listed only", "Unlisted only"],
        index=0,
        horizontal=True,
        key=f"flt_listed_{_fe}",
    )
    all_types = sorted(df["Type"].dropna().unique().tolist())
    selected_types = st.multiselect("Instrument type", all_types,
                                    placeholder="All", key=f"flt_types_{_fe}")

    st.divider()

    # ---- Sectors ----
    st.markdown("**Sectors**")
    available_sectors = sorted(df["Sector"].dropna().unique().tolist())
    available_sectors = [s for s in available_sectors if s]
    selected_sectors = _sector_multiselects(available_sectors)

    st.divider()

    # ---- Data refresh (maintenance; kept out of the way of the filters) ----
    with st.expander("Data refresh", expanded=False):
        if st.button("↺  Refresh Data", type="secondary", use_container_width=True,
                     help="Clear cached data and reload NSDL, yields and ratings"):
            st.cache_data.clear()
            _nsdl_state()["retry_after"] = 0.0   # try NSDL live again now
            st.rerun()

        # ---- Secondary trades refresh (BSE/NSE) ----
        _sec_meta = _load_secondary_meta()
        _last_ref = str(_sec_meta.get("last_refresh") or "")
        if _last_ref:
            try:
                _last_ref = (datetime.fromisoformat(_last_ref)
                             .strftime("%d %b %Y, %H:%M IST"))
            except ValueError:
                pass
        st.caption(f"Secondary trades last refreshed: {_last_ref or 'never'}")

        if st.button("⟳  Refresh Secondary Trades (BSE/NSE)", type="secondary",
                     use_container_width=True):
            try:
                from gh_app_auth import get_installation_token
                _gh_token = get_installation_token()
                _gh_err = ""
            except Exception as e:
                _gh_token = ""
                _gh_err = str(e)
            if not _gh_token:
                st.error("Couldn't get a GitHub App token to start the refresh. "
                         "Check that GH_APP_PRIVATE_KEY is set in Streamlit secrets. "
                         f"({_gh_err})")
            else:
                try:
                    _resp = requests.post(
                        GH_DISPATCH_URL,
                        json={"ref": "main"},
                        headers={
                            "Authorization": f"Bearer {_gh_token}",
                            "Accept": "application/vnd.github+json",
                            "X-GitHub-Api-Version": "2022-11-28",
                            "User-Agent": "creditnexus-bonds-app",
                        },
                        timeout=20,
                    )
                    if _resp.status_code == 204:
                        st.success("Refresh started — new trades will appear in "
                                   "~2 minutes. Click '↺ Refresh Data' after that.")
                    else:
                        st.error(f"Workflow dispatch failed "
                                 f"({_resp.status_code}): {_resp.text[:200]}")
                except Exception as e:
                    st.error(f"Workflow dispatch failed: {e}")


# ------------------------------------------------------------------ #
# Apply filters
# ------------------------------------------------------------------ #
filtered = df

# ISIN / Issuer search (literal match — a "(" or "+" in a name is not a regex)
if search_query:
    filtered = filtered[
        filtered["ISIN"].str.contains(search_query, case=False, na=False, regex=False) |
        filtered["Issuer"].str.contains(search_query, case=False, na=False, regex=False)
    ]

# Maturity year
if selected_years:
    filtered = filtered[filtered["Maturity Date"].dt.year.isin(selected_years)]

# Rating filter — exact ticked grades take precedence over the preset
if exact_ratings:
    filtered = filtered[filtered["Rating"].isin(set(exact_ratings))]
elif selected_grade_set is not None:
    grade_set = set(selected_grade_set)
    filtered = filtered[filtered["Rating"].isin(grade_set)]

# Yield-covered only
if only_with_yield:
    filtered = filtered[pd.to_numeric(filtered["Yield (%)"], errors="coerce").notna()]

# MF-held only
if only_mf_held and "Holders" in filtered.columns:
    filtered = filtered[filtered["Holders"].notna()]

# Issue size
if min_size > 0:
    filtered = filtered[filtered["Issue Size (Cr)"].fillna(0) >= min_size]
if max_size > 0:
    filtered = filtered[filtered["Issue Size (Cr)"].fillna(0) <= max_size]

# Listing
if listed_choice == "Listed only":
    filtered = filtered[filtered["Listing Status"] == "Listed"]
elif listed_choice == "Unlisted only":
    filtered = filtered[filtered["Listing Status"] == "Unlisted"]

# PSU — effective flag from NSDL ownership field + name heuristic
if psu_choice == "Exclude PSU":
    filtered = filtered[filtered["PSU"] != "PSU"]
elif psu_choice == "PSU only":
    filtered = filtered[filtered["PSU"] == "PSU"]

# Market-linked debentures
if mld_choice == "Exclude MLDs":
    filtered = filtered[filtered["MLD"] != "Yes"]
elif mld_choice == "Only MLDs":
    filtered = filtered[filtered["MLD"] == "Yes"]

# Instrument type
if selected_types:
    filtered = filtered[filtered["Type"].isin(selected_types)]

# Maturity window
if max_days > 0:
    filtered = filtered[filtered["Days to Maturity"] <= max_days]

# Sectors — blank = all
if selected_sectors:
    filtered = filtered[filtered["Sector"].isin(selected_sectors)]

# Sort
filtered = filtered.sort_values(sort_col, ascending=sort_asc, na_position="last")

# ------------------------------------------------------------------ #
# Display table
# ------------------------------------------------------------------ #
_n_yield = int(pd.to_numeric(filtered["Yield (%)"], errors="coerce").notna().sum())
st.markdown(
    f'<div style="font-size:0.9rem;color:#374151;margin:4px 0 6px 2px">'
    f'<b>{len(filtered):,} bonds</b> &nbsp;·&nbsp; {_n_yield:,} with a yield '
    f'&nbsp;·&nbsp; {filtered["Issuer"].nunique():,} issuers</div>',
    unsafe_allow_html=True,
)

DISPLAY_COLS = visible_cols          # user's column choice (Columns button)
display_df = filtered[DISPLAY_COLS].copy()
# ISIN becomes a link into the yield-history view (?isin=...)
if "ISIN" in display_df.columns:
    display_df["ISIN"] = display_df["ISIN"].apply(
        lambda i: f"{APP_BASE_URL}/?isin={i}"
    )
# Dates and sizes keep their native dtypes (datetime64 / float) so that
# clicking a column header sorts chronologically / numerically — the old
# code formatted them into dd/mm/yyyy and "1,234.00" strings, which made
# header-click sorting lexicographic and effectively random.
if "As of" in display_df.columns:
    display_df["As of"] = pd.to_datetime(display_df["As of"],
                                         format="%d/%m/%Y", errors="coerce")
for _c in ("NABARD Mat", "NABARD As of"):
    if _c in display_df.columns:
        display_df[_c] = pd.to_datetime(display_df[_c], errors="coerce")
for _c in ("Coupon Rate (%)", "Issue Size (Cr)", "Yield (%)", "Spread (bps)",
           "NABARD Yield (%)"):
    if _c in display_df.columns:
        display_df[_c] = pd.to_numeric(display_df[_c], errors="coerce")
if "Holders" in display_df.columns:
    display_df["Holders"] = display_df["Holders"].str.replace("; ", ", ", regex=False)
# Text cells: blank rather than the grid's grey "None"
for _c in ("Coupon Detail", "Rating", "Rating Src", "Src", "NABARD Ref",
           "Holders", "Holders Mix", "Sector", "Issuer"):
    if _c in display_df.columns:
        display_df[_c] = display_df[_c].fillna("").astype(str)

# Number/date text comes from a pandas Styler (thousands separators,
# dd/mm/yyyy) while the underlying values stay numeric, so header-click
# sorting is unaffected. Note: the grid still shows a grey "None" for a
# missing number (e.g. the coupon of a floating-rate bond); the Styler's
# na_rep does not reach null cells. The Styler also renders perpetuals'
# placeholder date as "Perp", so it is applied to every view size.
_NUM_FMT = {"Coupon Rate (%)": "{:.2f}", "Issue Size (Cr)": "{:,.0f}",
            "Yield (%)": "{:.2f}", "Spread (bps)": "{:.0f}",
            "NABARD Yield (%)": "{:.2f}", "Days to Maturity": "{:.0f}"}
_DATE_COLS = ("Issue Date", "Maturity Date", "Rated On", "As of",
              "NABARD Mat", "NABARD As of")
def _fmt_date(d):
    return "Perp" if d.year >= PERP_YEAR else d.strftime("%d/%m/%Y")


_table_data = display_df
try:
    pd.set_option("styler.render.max_elements", 2_000_000)
    _fmt = {c: f for c, f in _NUM_FMT.items() if c in display_df.columns}
    _fmt.update({c: _fmt_date for c in _DATE_COLS if c in display_df.columns})
    _table_data = display_df.style.format(_fmt, na_rep="")
except Exception:
    _table_data = display_df

_COLCFG = {
        "ISIN":           st.column_config.LinkColumn(
                              width="medium",
                              display_text=r"isin=(.*)$",
                              help="Click to see this bond's MF yield trendline over time"),
        "Issuer":         st.column_config.TextColumn(width="medium"),
        "Coupon Rate (%)": st.column_config.NumberColumn("Coupon (%)", format="%.2f",
                                                         help="Fixed coupon rate. Blank for floating-rate / market-linked bonds — see Coupon Detail. 0.00 = zero-coupon."),
        "Coupon Detail":  st.column_config.TextColumn("Coupon Detail", width="medium",
                                                      help="Zero Coupon, floating-rate formula, or market-linked underlying (from NSDL's coupon field)"),
        "Issue Date":     st.column_config.DateColumn("Issue Date", format="DD/MM/YYYY"),
        "Maturity Date":  st.column_config.DateColumn("Maturity Date", format="DD/MM/YYYY", help="Perp = perpetual (no redemption date; sorts as the longest maturity)"),
        "Days to Maturity": st.column_config.NumberColumn("Days Left", format="%d"),
        "Issue Size (Cr)": st.column_config.NumberColumn("Size (Cr)", format="%.0f",
                                                         help="Issue size in INR crore (from NSDL, filed in rupees). Blank where NSDL's figure is unreliable."),
        "Rating":         st.column_config.TextColumn(width="small",
                                                      help="Current rating — from the ratings tracker DB where the issuer is covered, else NSDL at-issuance"),
        "Rating Src":     st.column_config.TextColumn("Rating Src",
                                                      help="Agency of the latest rating from the ratings tracker DB; NSDL = at-issuance rating from NSDL"),
        "Rated On":       st.column_config.DateColumn("Rated On", format="DD/MM/YYYY",
                                                      help="Date of the rating shown — blank where the rating is NSDL's at-issuance value (date unknown, possibly years old)"),
        "Yield (%)":      st.column_config.NumberColumn("Yield (%)", format="%.2f",
                                                        help="YTM as marked in the latest MF fortnightly debt-scheme disclosure"),
        "As of":          st.column_config.DateColumn("As of", format="DD/MM/YYYY",
                                                      help="Date of the MF disclosure or BSE/NSE trade the yield is taken from"),
        "Src":            st.column_config.TextColumn("Src", width="small",
                                                      help="Where the yield comes from: AMC name = MF valuation mark; BSE/NSE = actual exchange trade"),
        "Spread (bps)":   st.column_config.NumberColumn("Spread (bps)", format="%.0f",
                                                        help="Bond yield minus the yield of the NABARD bond chosen as benchmark, in basis points. Benchmark = NABARD bond maturing within ±10 days with the best trade-off of maturity match vs yield freshness (cost = maturity gap in days + 2 × age of the NABARD yield in days, lowest wins). Blank when no NABARD bond matures within ±10 days."),
        "NABARD Ref":     st.column_config.TextColumn("NABARD Ref",
                                                      help="ISIN of the NABARD bond used as the spread benchmark"),
        "NABARD Mat":     st.column_config.DateColumn("NABARD Mat", format="DD/MM/YYYY",
                                                      help="Maturity date of the benchmark NABARD bond"),
        "NABARD Yield (%)": st.column_config.NumberColumn("NABARD Yld (%)", format="%.2f",
                                                          help="Benchmark NABARD yield — MF valuation mark or BSE/NSE trade of ≥ ₹50 cr"),
        "NABARD As of":   st.column_config.DateColumn("NABARD As of", format="DD/MM/YYYY",
                                                      help="Date of the benchmark NABARD yield observation"),
        "Holders":        st.column_config.TextColumn("Holders", width="medium",
                                                      help="Mutual funds holding this bond, with each AMC's total market value in INR crore, e.g. HDFC (50), SBI (100)"),
        "Holders Mix":    st.column_config.TextColumn("Holders Mix (Qtr)", width="medium",
                                                      help="Investor-category split of holders from NSDL's quarterly Statement of Debenture/Bond Holders (latest reported quarter-end, % of units; non-zero categories only). Fetched for yield-covered bonds."),
        "Sector":         st.column_config.TextColumn(width="medium"),
    }
if _table_data is not display_df:
    # Styler active: it supplies the text for numbers and dates.
    for _c, _lbl in [("Coupon Rate (%)", "Coupon (%)"), ("Issue Size (Cr)", "Size (Cr)"),
                     ("Yield (%)", "Yield (%)"), ("Spread (bps)", "Spread (bps)"),
                     ("NABARD Yield (%)", "NABARD Yld (%)"), ("Days to Maturity", "Days Left")]:
        _COLCFG[_c] = st.column_config.NumberColumn(_lbl)
    for _c in _DATE_COLS:
        _COLCFG[_c] = st.column_config.DateColumn(
            _c, help=("Perp = perpetual (no redemption date); sorts as the "
                      "longest maturity" if _c == "Maturity Date" else None))

st.dataframe(
    _table_data,
    use_container_width=True,
    height=620,
    hide_index=True,
    column_config=_COLCFG,
)

# ------------------------------------------------------------------ #
# CSV export
# ------------------------------------------------------------------ #
EXPORT_COLS = [
    "ISIN", "Issuer", "Type", "Series", "Coupon Rate (%)", "Coupon Detail",
    "MLD", "Coupon Type", "Coupon Freq", "Issue Date", "Maturity Date",
    "Days to Maturity", "Perpetual",
    "Issue Size (Cr)", "Rating", "Rating Src", "Rated On", "Rating (NSDL)",
    "Rating (Full)", "Yield (%)", "As of",
    "Src", "Spread (bps)", "NABARD Ref", "NABARD Mat", "NABARD Yield (%)",
    "NABARD As of", "NABARD Src", "Holders", "Holders Mix", "Holders Mix As Of", "Listing Status",
    "Sector", "PSU", "Issuer Type",
    "Mode of Issue",
]
export_df = filtered[[c for c in EXPORT_COLS if c in filtered.columns]].copy()
export_df["Issue Date"]    = export_df["Issue Date"].dt.strftime("%d/%m/%Y")
_exp_perp = export_df["Maturity Date"].dt.year >= PERP_YEAR
export_df["Maturity Date"] = export_df["Maturity Date"].dt.strftime("%d/%m/%Y")
export_df.loc[_exp_perp, "Maturity Date"] = "Perpetual"
export_df["Rated On"]      = export_df["Rated On"].dt.strftime("%d/%m/%Y")
for _c in ("NABARD Mat", "NABARD As of"):
    if _c in export_df.columns:
        export_df[_c] = pd.to_datetime(export_df[_c], errors="coerce").dt.strftime("%d/%m/%Y")

csv_bytes = export_df.to_csv(index=False).encode("utf-8")
st.download_button(
    label=f"Download filtered list ({len(filtered):,} bonds) as CSV",
    data=csv_bytes,
    file_name=f"bond_maturities_{today.isoformat()}.csv",
    mime="text/csv",
    use_container_width=True,
)

st.caption(
    "NCDs and bonds only (convertibles and preference-style instruments "
    "excluded). Yields are MF valuation marks or exchange trades, not "
    "executable levels; ratings come from the ratings tracker where the "
    "issuer is covered, else NSDL's at-issuance rating."
)
with st.expander("Methodology and data sources"):
    st.caption(
        "⚠️ Universe: non-convertible debentures and bonds only — convertibles "
        "(CCD/OCD/PCD) and preference-share-style instruments are excluded. "
        "Rating shows the latest rating from the ratings tracker DB (Rating Src "
        "= agency) where the issuer is covered; otherwise the NSDL at-issuance "
        "rating (Rating Src = NSDL), which can be dated. "
        "Yield / As of / Holders come from the fortnightly debt-scheme portfolio "
        "disclosures of HDFC, SBI, ICICI Prudential, Aditya Birla SL, Axis, Nippon, "
        "Kotak, UTI and Tata mutual funds; the figure in brackets after each holder "
        "is that AMC's total market value across its schemes in INR crore. Yields "
        "are as per each fund's valuation methodology and are not exchange-traded "
        "levels. Where Src shows BSE/NSE, the yield is a recent exchange trade "
        "that post-dates the MF mark. Spread (bps) = bond yield minus the yield of "
        "the NABARD bond maturing within ±10 days that best balances maturity "
        "match against yield freshness (NABARD Ref / Mat / Yld / As of show the "
        "benchmark used); blank where no NABARD bond matures within ±10 days."
    )



# ---- Contact footer ----
st.markdown(
    '<div style="text-align:center;margin-top:40px;padding-bottom:16px;'
    'font-size:12px;font-family:\'DM Sans\',sans-serif;color:var(--text-muted,#6B7280)">'
    '<a href="https://www.linkedin.com/in/saxenakriti/" target="_blank"'
    ' style="color:#006A4E;text-decoration:none;font-weight:500">Contact</a></div>',
    unsafe_allow_html=True,
)
