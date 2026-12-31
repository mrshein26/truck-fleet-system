import base64
from datetime import date, datetime
import hashlib
import html
import io
import json
import os
import subprocess
import tempfile
import warnings
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import psycopg2
from psycopg2 import pool
from psycopg2.extras import execute_values
import streamlit as st
import streamlit.components.v1 as components

warnings.filterwarnings(
    "ignore", message="pandas only supports SQLAlchemy connectable"
)


# ---------------------------------------------------------
# HTML Renderer Helper (Fixes Streamlit Markdown Code Block Bug)
# ---------------------------------------------------------
def render_html(html_str: str):
  clean_html = "\n".join(line.strip() for line in html_str.splitlines())
  st.markdown(clean_html, unsafe_allow_html=True)


# ---------------------------------------------------------
# Logo Helper (Auto-detects logo.png / logo.jpg)
# ---------------------------------------------------------
def get_logo_path():
  for fname in ["logo.png", "logo.jpg", "logo.jpeg", "IMG_5608.jpeg"]:
    if os.path.exists(fname):
      return fname
  return None


def get_logo_base64(path):
  if not path or not os.path.exists(path):
    return None
  ext = os.path.splitext(path)[1].lower().lstrip(".")
  mime = "image/png" if ext == "png" else "image/jpeg"
  with open(path, "rb") as f:
    b64 = base64.b64encode(f.read()).decode("utf-8")
  return f"data:{mime};base64,{b64}"


LOGO_PATH = get_logo_path()
LOGO_DATA_URI = get_logo_base64(LOGO_PATH)

# ---------------------------------------------------------
# Page Configuration & Session State Initialization
# ---------------------------------------------------------
st.set_page_config(
    page_title="Genius Truck Portal — Cloud Enterprise Fleet System",
    page_icon=LOGO_PATH if LOGO_PATH else "🚛",
    layout="wide",
    initial_sidebar_state="expanded",
)

if "sidebar_mini" not in st.session_state:
  st.session_state["sidebar_mini"] = False
if "nav_page" not in st.session_state:
  st.session_state["nav_page"] = "Executive Dashboard"
if "sel_month" not in st.session_state:
  st.session_state["sel_month"] = "Dec"
if "sel_year" not in st.session_state:
  st.session_state["sel_year"] = 2026
if "selected_vehicle" not in st.session_state:
  st.session_state["selected_vehicle"] = "6D-6342"

is_mini = st.session_state["sidebar_mini"]
sidebar_width = "68px" if is_mini else "268px"

render_html(
    f"""
<style>
    /* Force exact colors on screen & in browser Print-to-PDF */
    * {{
        -webkit-print-color-adjust: exact !important;
        print-color-adjust: exact !important;
    }}

    /* Fix: Prevent Streamlit rerun ghosting / overlap flickering */
    [data-testid="stAppViewContainer"] .main .block-container,
    [data-testid="stMainBlockContainer"],
    [data-testid="stAppViewContainer"] [data-stale="true"] {{
        transition: none !important;
        animation: none !important;
    }}
    [data-testid="stAppViewContainer"] [data-stale="true"] {{
        opacity: 0 !important;
        visibility: hidden !important;
    }}

    /* =====================================================================
       HIDE STREAMLIT / GITHUB TOOLBAR, FOOTER & "MANAGE APP" BUTTON
       ===================================================================== */
    #MainMenu {{visibility: hidden !important; display: none !important;}}
    footer {{visibility: hidden !important; display: none !important;}}
    [data-testid="stToolbar"],
    [data-testid="stDecoration"],
    [data-testid="stStatusWidget"],
    [data-testid="manage-app-button"],
    .stAppDeployButton,
    .stDeployButton,
    .viewerBadge_container__1QSob,
    .viewerBadge_link__qRIco {{
        display: none !important;
        visibility: hidden !important;
    }}

    /* Force Light Mode for Main Area regardless of OS/Browser Dark Mode */
    .stApp,
    [data-testid="stAppViewContainer"] {{
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }}

    /* =====================================================================
       RESPONSIVE SIDEBAR CONTROL (DESKTOP UNCHANGED, MOBILE ACCESSIBLE)
       ===================================================================== */
    @media (min-width: 769px) {{
        [data-testid="stHeader"] {{
            background: transparent !important;
            visibility: hidden !important;
            height: 0px !important;
            display: none !important;
        }}
        [data-testid="stSidebarCollapseButton"],
        [data-testid="stExpandSidebarButton"],
        [data-testid="collapsedControl"] {{
            display: none !important;
        }}
        section[data-testid="stSidebar"] {{
            min-width: {sidebar_width} !important;
            max-width: {sidebar_width} !important;
            width: {sidebar_width} !important;
            transition: width 0.25s ease, min-width 0.25s ease, max-width 0.25s ease !important;
        }}
    }}

    @media (max-width: 768px) {{
        [data-testid="stHeader"] {{
            visibility: visible !important;
            display: flex !important;
            height: 48px !important;
            background: transparent !important;
            z-index: 999998 !important;
        }}
        [data-testid="collapsedControl"],
        [data-testid="stExpandSidebarButton"],
        [data-testid="stSidebarCollapseButton"] {{
            display: flex !important;
            visibility: visible !important;
            background-color: #12151C !important;
            color: #F97316 !important;
            border-radius: 8px !important;
            margin: 6px !important;
            z-index: 999999 !important;
        }}
        [data-testid="collapsedControl"] svg,
        [data-testid="stExpandSidebarButton"] svg,
        [data-testid="stSidebarCollapseButton"] svg {{
            color: #F97316 !important;
            fill: #F97316 !important;
        }}
        section[data-testid="stSidebar"] {{
            min-width: 268px !important;
            max-width: 85vw !important;
            width: 268px !important;
        }}
        [data-testid="stAppViewContainer"] .main .block-container,
        [data-testid="stMainBlockContainer"] {{
            padding-left: 0.75rem !important;
            padding-right: 0.75rem !important;
            padding-top: 3.2rem !important;
            padding-bottom: 2rem !important;
        }}
    }}

    /* Main Area Readable Labels & Text */
    [data-testid="stAppViewContainer"] label,
    [data-testid="stAppViewContainer"] p,
    [data-testid="stAppViewContainer"] span,
    [data-testid="stWidgetLabel"] p {{
        color: #0F172A !important;
    }}

    /* Main Area Inputs, Textareas & Dropdowns */
    [data-testid="stAppViewContainer"] input,
    [data-testid="stAppViewContainer"] textarea,
    [data-testid="stAppViewContainer"] div[data-baseweb="select"] > div {{
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
    }}
    [data-testid="stAppViewContainer"] div[data-baseweb="select"] span {{
        color: #0F172A !important;
    }}

    /* Expander Header & Body (Always Light & Crisp) */
    [data-testid="stExpander"] {{
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 10px !important;
        margin-bottom: 14px !important;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03) !important;
    }}
    [data-testid="stExpander"] summary,
    [data-testid="stExpander"] summary p {{
        background-color: #F1F5F9 !important;
        color: #0F172A !important;
        font-weight: 600 !important;
        border-radius: 9px !important;
    }}

    /* === FORCE BUTTON COLORS ON SCREEN & IN PDF PRINT === */
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button {{
        background-color: #059669 !important;
        color: #FFFFFF !important;
        border: 1px solid #047857 !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.15s ease;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button:hover {{
        background-color: #047857 !important;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button p,
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button span,
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button div {{
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }}

    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button {{
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: 1px solid #1D4ED8 !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.15s ease;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button:hover {{
        background-color: #1D4ED8 !important;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button p,
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button span,
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button div {{
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }}

    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button {{
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: 1px solid #1D4ED8 !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.15s ease;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button:hover {{
        background-color: #1D4ED8 !important;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button p,
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button span {{
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }}

    /* Semantic Button Overrides via Marker Divs */
    div.btn-amber-marker ~ div[data-testid="stFormSubmitButton"] > button,
    div.element-container:has(.btn-amber-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-amber-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #D97706 !important;
        color: #FFFFFF !important;
        border: 1px solid #B45309 !important;
    }}
    div.element-container:has(.btn-amber-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button:hover,
    div.stElementContainer:has(.btn-amber-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button:hover {{
        background-color: #B45309 !important;
    }}
    div.element-container:has(.btn-amber-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button p,
    div.stElementContainer:has(.btn-amber-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button p {{
        color: #FFFFFF !important;
    }}

    div.element-container:has(.btn-emerald-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-emerald-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #059669 !important;
        color: #FFFFFF !important;
        border: 1px solid #047857 !important;
    }}
    div.element-container:has(.btn-emerald-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button:hover,
    div.stElementContainer:has(.btn-emerald-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button:hover {{
        background-color: #047857 !important;
    }}
    div.element-container:has(.btn-emerald-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button p,
    div.stElementContainer:has(.btn-emerald-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button p {{
        color: #FFFFFF !important;
    }}

    div.element-container:has(.btn-danger-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-danger-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #FEF2F2 !important;
        color: #DC2626 !important;
        border: 1px solid #DC2626 !important;
    }}
    div.element-container:has(.btn-danger-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button:hover,
    div.stElementContainer:has(.btn-danger-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button:hover {{
        background-color: #FEE2E2 !important;
        border-color: #B91C1C !important;
    }}
    div.element-container:has(.btn-danger-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button p,
    div.stElementContainer:has(.btn-danger-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button p {{
        color: #DC2626 !important;
        font-weight: 600 !important;
    }}

    div.element-container:has(.btn-royal-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-royal-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: 1px solid #1D4ED8 !important;
    }}
    div.element-container:has(.btn-royal-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button:hover,
    div.stElementContainer:has(.btn-royal-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button:hover {{
        background-color: #1D4ED8 !important;
    }}

    /* Modern Clean Tabs Styling */
    button[data-baseweb="tab"] {{
        font-weight: 600 !important;
        font-size: 0.94rem !important;
        color: #64748B !important;
        padding: 10px 18px !important;
    }}
    button[data-baseweb="tab"][aria-selected="true"] {{
        color: #2563EB !important;
        border-bottom: 2px solid #2563EB !important;
    }}

    /* =====================================================================
       SIDEBAR: DEEP CHARCOAL & DARK SLATE BUTTONS/DROPDOWNS
       ===================================================================== */
    section[data-testid="stSidebar"],
    section[data-testid="stSidebar"] > div,
    section[data-testid="stSidebar"] [data-testid="stSidebarContent"],
    section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {{
        background-color: #12151C !important;
        color: #E2E8F0 !important;
    }}
    section[data-testid="stSidebar"] {{
        border-right: 1px solid #262C3A !important;
    }}
    section[data-testid="stSidebar"] > div:first-child {{
        padding: {"14px 8px" if is_mini else "18px 16px"} !important;
    }}
    section[data-testid="stSidebar"] .stMarkdown,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] div {{
        color: #E2E8F0 !important;
    }}
    section[data-testid="stSidebar"] hr {{
        border-color: #2A3344 !important;
        margin: 12px 0 !important;
    }}

    /* Force ALL secondary/default sidebar buttons to Dark Slate (#1E293B) */
    section[data-testid="stSidebar"] button[kind="secondary"],
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"],
    section[data-testid="stSidebar"] [data-testid="stButton"] > button,
    section[data-testid="stSidebar"] .stButton > button {{
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 9px !important;
        font-weight: 500 !important;
        padding: {"8px 0px" if is_mini else "8px 12px"} !important;
        justify-content: {"center" if is_mini else "flex-start"} !important;
        box-shadow: none !important;
        transition: all 0.15s ease !important;
        min-height: 38px !important;
    }}
    section[data-testid="stSidebar"] button[kind="secondary"]:hover,
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"]:hover,
    section[data-testid="stSidebar"] [data-testid="stButton"] > button:hover,
    section[data-testid="stSidebar"] .stButton > button:hover {{
        background-color: #273549 !important;
        color: #FFFFFF !important;
        border-color: #F97316 !important;
    }}
    section[data-testid="stSidebar"] button[kind="secondary"] p,
    section[data-testid="stSidebar"] button[kind="secondary"] span,
    section[data-testid="stSidebar"] button[kind="secondary"] svg,
    section[data-testid="stSidebar"] [data-testid="stButton"] > button p,
    section[data-testid="stSidebar"] [data-testid="stButton"] > button span,
    section[data-testid="stSidebar"] [data-testid="stButton"] > button svg {{
        color: #F8FAFC !important;
        fill: #F8FAFC !important;
        font-size: 0.88rem !important;
    }}

    /* Active Navigation Pill (Bright Orange) */
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.nav-active-marker) + :is(div.stElementContainer, div.element-container) button {{
        background-color: #F97316 !important;
        color: #FFFFFF !important;
        border: 1px solid #EA580C !important;
        font-weight: 700 !important;
    }}
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.nav-active-marker) + :is(div.stElementContainer, div.element-container) button :is(p, span, svg) {{
        color: #FFFFFF !important;
        fill: #FFFFFF !important;
        font-weight: 700 !important;
    }}

    /* Outline Utility Buttons (Backup) */
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.util-backup-marker) + :is(div.stElementContainer, div.element-container) button,
    section[data-testid="stSidebar"] .stDownloadButton > button {{
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #475569 !important;
        border-radius: 9px !important;
        font-weight: 600 !important;
    }}
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.util-backup-marker) + :is(div.stElementContainer, div.element-container) button:hover,
    section[data-testid="stSidebar"] .stDownloadButton > button:hover {{
        background-color: #273549 !important;
        border-color: #F97316 !important;
        color: #FFFFFF !important;
    }}

    /* Logout Button */
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.util-logout-marker) + :is(div.stElementContainer, div.element-container) button {{
        background-color: #2A1518 !important;
        color: #FCA5A5 !important;
        border: 1px solid #991B1B !important;
        border-radius: 9px !important;
        font-weight: 600 !important;
    }}
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.util-logout-marker) + :is(div.stElementContainer, div.element-container) button :is(p, span, svg) {{
        color: #FCA5A5 !important;
        fill: #FCA5A5 !important;
    }}
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.util-logout-marker) + :is(div.stElementContainer, div.element-container) button:hover {{
        background-color: #450A0A !important;
        border-color: #EF4444 !important;
        color: #FECACA !important;
    }}

    /* Collapse / Expand Toggle Button */
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.sb-toggle-marker) + :is(div.stElementContainer, div.element-container) button {{
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #475569 !important;
        border-radius: 8px !important;
        padding: 4px 6px !important;
        min-height: 32px !important;
        justify-content: center !important;
    }}
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(.sb-toggle-marker) + :is(div.stElementContainer, div.element-container) button:hover {{
        background-color: #273549 !important;
        border-color: #F97316 !important;
        color: #F97316 !important;
    }}

    /* Dark Container Card inside Sidebar */
    section[data-testid="stSidebar"] div[data-testid="stVerticalBlockBorderWrapper"] {{
        background-color: #1A2232 !important;
        border: 1px solid #334155 !important;
        border-radius: 12px !important;
        padding: 8px 10px !important;
        box-shadow: none !important;
    }}

    /* Dark Dropdowns inside Sidebar */
    section[data-testid="stSidebar"] div[data-baseweb="select"],
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div > div {{
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border-color: #475569 !important;
        border-radius: 8px !important;
        transition: border-color 0.15s ease !important;
    }}
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div:hover {{
        border-color: #F97316 !important;
    }}
    section[data-testid="stSidebar"] div[data-baseweb="select"] span,
    section[data-testid="stSidebar"] div[data-baseweb="select"] div,
    section[data-testid="stSidebar"] div[data-baseweb="select"] svg {{
        color: #F8FAFC !important;
        fill: #E2E8F0 !important;
    }}

    /* Sidebar Labels & Branding */
    .sidebar-section-lbl {{
        font-size: 0.70rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #CBD5E1 !important;
        margin: 6px 0 6px 4px;
    }}
    .sidebar-brand-wrap {{
        display: flex;
        align-items: center;
        gap: 10px;
    }}
    .sidebar-brand-badge {{
        background: #F97316;
        color: #FFFFFF;
        width: 36px;
        height: 36px;
        border-radius: 9px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-weight: 800;
        font-size: 17px;
        flex-shrink: 0;
        box-shadow: 0 2px 6px rgba(249, 115, 22, 0.3);
    }}
    .sidebar-logo-img {{
        width: 36px;
        height: 36px;
        object-fit: cover;
        border-radius: 9px;
        border: 1px solid #475569;
        background-color: #FFFFFF;
        flex-shrink: 0;
    }}
    .sidebar-brand-title {{
        font-size: 0.94rem;
        font-weight: 800;
        color: #FFFFFF !important;
        line-height: 1.15;
    }}
    .sidebar-brand-sub {{
        font-size: 0.70rem;
        color: #CBD5E1 !important;
        margin-top: 1px;
    }}
    .mini-vehicle-badge {{
        background-color: #1E293B;
        border: 1px solid #F97316;
        border-radius: 8px;
        padding: 6px 2px;
        text-align: center;
        font-size: 0.62rem;
        font-weight: 700;
        color: #F97316 !important;
        margin: 10px 0;
    }}
    .sidebar-user-row {{
        display: flex;
        align-items: center;
        gap: 6px;
        font-size: 0.78rem;
        color: #E2E8F0 !important;
        margin-top: 8px;
    }}
    .sidebar-user-badge {{
        background-color: #1E293B;
        color: #F8FAFC !important;
        border: 1px solid #475569;
        padding: 1px 7px;
        border-radius: 5px;
        font-family: monospace;
        font-size: 0.74rem;
        font-weight: 700;
    }}
    .sidebar-live-dot {{
        display: inline-block;
        width: 9px;
        height: 9px;
        border-radius: 50%;
        background-color: #10B981;
        box-shadow: 0 0 8px #10B981;
        margin-right: 2px;
        flex-shrink: 0;
    }}
    .sidebar-live-text {{
        color: #34D399 !important;
        font-weight: 600;
    }}

    /* Hide tiny marker containers so they don't add vertical gaps in Sidebar */
    section[data-testid="stSidebar"] :is(div.stElementContainer, div.element-container):has(:is(.nav-active-marker, .util-backup-marker, .util-logout-marker, .sb-toggle-marker)) {{
        display: none !important;
        margin: 0 !important;
        padding: 0 !important;
    }}

    /* =====================================================================
       CUSTOM EXECUTIVE ACCOUNTING TABLES (DARK NAVY HEADER & COLOR COLUMNS)
       ===================================================================== */
    .exec-table-wrap {{
        overflow-x: auto;
        border-radius: 10px;
        border: 1px solid #E2E8F0;
        background: #FFFFFF;
    }}
    .exec-table {{
        width: 100%;
        border-collapse: collapse;
        font-size: 0.82rem;
        font-variant-numeric: tabular-nums;
        color: #0F172A;
    }}
    .exec-table thead th {{
        background-color: #0F172A;
        color: #FFFFFF !important;
        font-weight: 700;
        padding: 10px 8px;
        text-align: right;
        border-right: 1px solid #1E293B;
        white-space: nowrap;
        font-size: 0.78rem;
    }}
    .exec-table thead th.left {{ text-align: left; }}
    .exec-table thead th.center {{ text-align: center; }}
    .exec-table thead th:last-child {{ border-right: none; }}
    .exec-table tbody td {{
        padding: 8px 8px;
        border-bottom: 1px solid #E2E8F0;
        border-right: 1px solid #F1F5F9;
        text-align: right;
        white-space: nowrap;
    }}
    .exec-table tbody td.left {{ text-align: left; }}
    .exec-table tbody td.center {{ text-align: center; }}
    .exec-table tbody td:last-child {{ border-right: none; }}
    .exec-table tbody tr:hover {{ background-color: #F8FAFC; }}
    .exec-table tfoot td {{
        background-color: #F1F5F9;
        font-weight: 800;
        padding: 10px 8px;
        border-top: 2px solid #0F172A;
        border-bottom: 3px double #0F172A;
        text-align: right;
        white-space: nowrap;
    }}
    .exec-table tfoot td.left {{ text-align: left; }}
    .exec-table tfoot td.center {{ text-align: center; }}
    .col-blue {{ background-color: #EFF6FF !important; color: #1D4ED8 !important; font-weight: 600; }}
    .col-amber {{ background-color: #FFFBEB !important; color: #B45309 !important; font-weight: 600; }}
    .col-red {{ background-color: #FEF2F2 !important; color: #DC2626 !important; font-weight: 600; }}
    .col-green {{ background-color: #ECFDF5 !important; color: #15803D !important; font-weight: 700; }}
    .col-slate {{ color: #334155 !important; font-weight: 600; }}
    .trip-pill {{
        display: inline-block;
        background-color: #DCFCE7;
        color: #166534;
        border: 1px solid #BBF7D0;
        padding: 2px 8px;
        border-radius: 999px;
        font-size: 0.72rem;
        font-weight: 700;
    }}
    .maint-pill {{
        display: inline-block;
        background-color: #FEF3C7;
        color: #92400E;
        border: 1px solid #FDE68A;
        padding: 2px 8px;
        border-radius: 999px;
        font-size: 0.72rem;
        font-weight: 700;
    }}
    .off-pill {{
        display: inline-block;
        background-color: #F1F5F9;
        color: #475569;
        border: 1px solid #CBD5E1;
        padding: 2px 8px;
        border-radius: 999px;
        font-size: 0.72rem;
        font-weight: 700;
    }}

    /* Bottom Summary Cards for Daily Trip Log */
    .log-sum-card {{
        border-radius: 10px;
        padding: 12px 16px;
        display: flex;
        align-items: center;
        gap: 12px;
        border: 1px solid #E2E8F0;
        margin-top: 10px;
    }}
    .log-sum-icon {{
        width: 38px;
        height: 38px;
        border-radius: 8px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 1.05rem;
        font-weight: 800;
        flex-shrink: 0;
    }}
    .log-sum-lbl {{ font-size: 0.74rem; color: #64748B; font-weight: 600; }}
    .log-sum-val {{ font-size: 1.08rem; font-weight: 800; font-variant-numeric: tabular-nums; }}

    /* =====================================================================
       MAIN CONTENT (TABLES, KPI CARDS, BADGES & SECTION BOXES)
       ===================================================================== */
    div[data-testid="stDataFrame"] [role="columnheader"],
    div[data-testid="stDataEditor"] [role="columnheader"] {{
        text-align: center !important;
        justify-content: center !important;
    }}
    div[data-testid="stDataFrame"] [role="columnheader"] > div,
    div[data-testid="stDataEditor"] [role="columnheader"] > div {{
        justify-content: center !important;
        text-align: center !important;
        width: 100% !important;
    }}

    /* Accounting Total Bar under st.data_editor */
    .acc-total-wrap {{
        overflow-x: auto;
        margin-top: -10px;
        margin-bottom: 10px;
        border-radius: 0 0 8px 8px;
    }}
    .acc-total-table {{
        width: 100%;
        border-collapse: collapse;
        font-size: 0.80rem;
        font-variant-numeric: tabular-nums;
        background-color: #F1F5F9;
        border-top: 2px solid #1E293B;
        border-bottom: 3px double #1E293B;
    }}
    .acc-total-table td {{
        padding: 7px 8px;
        border-right: 1px solid #CBD5E1;
        white-space: nowrap;
        font-weight: 700;
    }}
    .acc-total-table td:last-child {{
        border-right: none;
    }}
    .acc-lbl {{
        color: #0F172A;
        text-align: left;
    }}
    .acc-income {{
        color: #1D4ED8;
        text-align: right;
    }}
    .acc-expense {{
        color: #DC2626;
        text-align: right;
    }}
    .acc-profit {{
        color: #166534;
        background-color: #DCFCE7;
        text-align: right;
    }}
    .acc-loss {{
        color: #991B1B;
        background-color: #FEE2E2;
        text-align: right;
    }}
    .acc-neutral {{
        color: #334155;
        text-align: right;
    }}

    .kpi-card {{
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 16px 18px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        margin-bottom: 10px;
    }}
    .kpi-title {{
        font-size: 0.74rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #64748B;
        margin-bottom: 6px;
    }}
    .kpi-value {{
        font-size: 1.38rem;
        font-weight: 800;
        color: #0F172A;
        font-variant-numeric: tabular-nums;
        line-height: 1.2;
    }}
    .kpi-sub {{
        font-size: 0.76rem;
        margin-top: 6px;
        font-weight: 500;
    }}
    .badge-green {{
        background-color: #DCFCE7;
        color: #166534;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }}
    .badge-blue {{
        background-color: #DBEAFE;
        color: #1E40AF;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }}
    .badge-amber {{
        background-color: #FEF3C7;
        color: #92400E;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }}
    .badge-red {{
        background-color: #FEE2E2;
        color: #991B1B;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }}
    .ready-pdf-badge {{
        background-color: #DCFCE7;
        color: #166534;
        border: 1px solid #86EFAC;
        border-radius: 7px;
        padding: 6px 10px;
        font-size: 0.80rem;
        font-weight: 700;
        text-align: center;
        margin-top: 6px;
        margin-bottom: 6px;
    }}
    .section-box {{
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 18px 22px;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
        margin-bottom: 16px;
    }}
    .section-header {{
        font-size: 0.98rem;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 12px;
        padding-bottom: 8px;
        border-bottom: 1px solid #F1F5F9;
        display: flex;
        align-items: center;
        gap: 8px;
    }}

    div[data-testid="stVerticalBlockBorderWrapper"] {{
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 12px !important;
        padding: 6px 8px !important;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04) !important;
    }}

    /* Force background colors during Print-to-PDF */
    @media print {{
        * {{
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
        }}
        section[data-testid="stSidebar"],
        section[data-testid="stSidebar"] > div {{
            background-color: #12151C !important;
        }}
    }}
</style>
"""
)


# ---------------------------------------------------------
# Authentication Gate (SHA-256 Hash Support + Backward Compat)
# ---------------------------------------------------------
def hash_password(pwd: str) -> str:
  return hashlib.sha256(pwd.encode("utf-8")).hexdigest()


def verify_password(input_pwd: str, stored_val: str) -> bool:
  s = str(stored_val)
  if len(s) == 64 and all(c in "0123456789abcdef" for c in s.lower()):
    return hash_password(input_pwd) == s.lower()
  return input_pwd == s


def check_authentication():
  if "authenticated_user" not in st.session_state:
    st.session_state["authenticated_user"] = None

  if st.session_state["authenticated_user"]:
    return True

  default_users = {
      "admin": hash_password("AdminPass@2026"),
      "user01": hash_password("User01@2026"),
      "user02": hash_password("User02@2026"),
  }
  users_dict = dict(st.secrets.get("users", default_users))

  render_html(
      """
    <style>
        header[data-testid="stHeader"] {
            background: transparent !important;
        }
        [data-testid="stAppViewContainer"] .main .block-container,
        [data-testid="stMainBlockContainer"] {
            max-width: 390px !important;
            width: 390px !important;
            margin: 0 auto !important;
            padding-top: 0rem !important;
            padding-left: 1rem !important;
            padding-right: 1rem !important;
        }
        div[data-testid="stForm"] {
            background-color: #FFFFFF !important;
            border: 1px solid #E2E8F0 !important;
            border-radius: 14px !important;
            padding: 28px 26px 26px 26px !important;
            box-shadow: 0 6px 20px rgba(15, 23, 42, 0.06) !important;
            margin-top: 15vh !important;
        }
        div[data-testid="stFormSubmitButton"] > button {
            background-color: #2563EB !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            padding: 0.55rem 1rem !important;
            margin-top: 6px !important;
        }
        div[data-testid="stFormSubmitButton"] > button:hover {
            background-color: #1D4ED8 !important;
        }
        div[data-testid="stFormSubmitButton"] > button p {
            color: #FFFFFF !important;
            font-weight: 600 !important;
        }
        .login-logo-box {
            text-align: center !important;
            margin-bottom: 14px;
            padding-bottom: 14px;
            border-bottom: 1px solid #F1F5F9;
        }
        .login-logo-box h2 {
            text-align: center !important;
            padding: 0 !important;
            margin: 0 0 4px 0 !important;
        }
        .login-logo-box img {
            width: 96px;
            height: 96px;
            object-fit: contain;
            margin: 0 auto 8px auto;
            display: block;
        }
    </style>
    """
  )

  if LOGO_DATA_URI:
    logo_html = (
        f'<img src="{LOGO_DATA_URI}" alt="Genius Truck Portal Logo"'
        ' style="width:96px !important; height:96px !important;'
        ' max-width:96px !important; object-fit:contain; margin:0 auto 8px'
        ' auto; display:block;" />'
    )
  else:
    logo_html = (
        '<div style="background:#2563EB;color:#FFF;width:56px;height:56px;'
        "border-radius:14px;display:flex;align-items:center;"
        "justify-content:center;font-weight:800;font-size:26px;"
        'margin:0 auto 10px auto;">G</div>'
    )

  with st.form("login_form"):
    render_html(
        f"""
        <div class="login-logo-box">
            {logo_html}
            <h2 style="margin:0 0 4px 0; font-size:1.45rem; font-weight:800; color:#0F172A;">Genius Truck Portal</h2>
            <p style="color:#64748B; font-size:0.82rem; margin:0;">Enterprise Fleet Trip, Expense & Payroll System</p>
        </div>
        """
    )

    u_in = (
        st.text_input("Username", placeholder="Enter username")
        .strip()
        .lower()
    )
    p_in = st.text_input("Password", type="password", placeholder="••••••••")
    if st.form_submit_button(
            "Sign In", use_container_width=True
        ):
            with st.spinner("အကောင့်ဝင်နေပါသည်..."):
                if u_in in users_dict and verify_password(p_in, users_dict[u_in]):
                    st.session_state["authenticated_user"] = u_in
                    st.session_state["nav_page"] = (
                        "Executive Dashboard" if u_in == "admin" else "Daily Operations"
                    )
                    st.rerun()
                else:
                    st.error("Username သို့မဟုတ် Password မှားယွင်းနေပါသည်။")
  return False


if not check_authentication():
  st.stop()


# ---------------------------------------------------------
# Supabase (PostgreSQL) Connection Pooling & Stale Conn Recovery
# ---------------------------------------------------------
@st.cache_resource
def get_db_pool():
  db_url = st.secrets.get("DATABASE_URL", os.environ.get("DATABASE_URL", ""))
  if not db_url:
    st.error(
        "`DATABASE_URL` မတွေ့ရှိပါ။ Streamlit Cloud Settings -> Secrets ထဲတွင်"
        " Supabase Connection URI ထည့်သွင်းပေးပါ။"
    )
    st.stop()
  kwargs = {"dsn": db_url}
  if "sslmode=" not in db_url:
    kwargs["sslmode"] = "require"
  return pool.SimpleConnectionPool(minconn=1, maxconn=10, **kwargs)


def get_conn():
  p = get_db_pool()
  conn = p.getconn()
  try:
    if conn.closed:
      raise psycopg2.InterfaceError("Connection closed")
    with conn.cursor() as cur:
      cur.execute("SELECT 1")
  except Exception:
    try:
      p.putconn(conn, close=True)
    except Exception:
      pass
    db_url = st.secrets.get("DATABASE_URL", os.environ.get("DATABASE_URL", ""))
    kwargs = {"dsn": db_url}
    if "sslmode=" not in db_url:
      kwargs["sslmode"] = "require"
    conn = psycopg2.connect(**kwargs)
  return conn


def release_conn(conn):
  if conn:
    try:
      get_db_pool().putconn(conn, close=bool(conn.closed))
    except Exception:
      try:
        conn.close()
      except Exception:
        pass


@st.cache_resource
def init_db():
  conn = get_conn()
  try:
    cur = conn.cursor()

    cur.execute("""
            CREATE TABLE IF NOT EXISTS vehicles (
                vehicle_no TEXT PRIMARY KEY,
                vehicle_type TEXT,
                owner_name TEXT,
                default_driver TEXT,
                basic_salary INTEGER
            )
        """)

    cur.execute("""
            CREATE TABLE IF NOT EXISTS routes_master (
                route_name TEXT PRIMARY KEY,
                base_rate DOUBLE PRECISION,
                fuel_extra DOUBLE PRECISION,
                driver_comm DOUBLE PRECISION
            )
        """)

    cur.execute("""
            CREATE TABLE IF NOT EXISTS expense_presets (
                preset_name TEXT PRIMARY KEY,
                category TEXT,
                description TEXT,
                default_amount DOUBLE PRECISION
            )
        """)

    cur.execute("""
            CREATE TABLE IF NOT EXISTS trips (
                id SERIAL PRIMARY KEY,
                month_year TEXT,
                vehicle_no TEXT,
                driver_name TEXT,
                trip_date TEXT,
                status TEXT,
                route TEXT,
                base_rate DOUBLE PRECISION,
                fuel_extra DOUBLE PRECISION,
                empty_fee DOUBLE PRECISION,
                empty_night DOUBLE PRECISION,
                night_over DOUBLE PRECISION,
                day_over DOUBLE PRECISION,
                diesel DOUBLE PRECISION,
                driver_comm DOUBLE PRECISION,
                remark TEXT,
                updated_by TEXT,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

    cur.execute("""
            CREATE TABLE IF NOT EXISTS expenses (
                id SERIAL PRIMARY KEY,
                month_year TEXT,
                vehicle_no TEXT,
                exp_date TEXT,
                category TEXT,
                description TEXT,
                voucher_no TEXT,
                amount DOUBLE PRECISION,
                updated_by TEXT,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

    for tbl in ["trips", "expenses"]:
      cur.execute(
          f"ALTER TABLE {tbl} ADD COLUMN IF NOT EXISTS updated_by TEXT"
      )
      cur.execute(
          f"ALTER TABLE {tbl} ADD COLUMN IF NOT EXISTS updated_at TIMESTAMP"
          " DEFAULT CURRENT_TIMESTAMP"
      )

    cur.execute("""
            CREATE TABLE IF NOT EXISTS salary_settings (
                month_year TEXT,
                vehicle_no TEXT,
                driver_name TEXT,
                owner_name TEXT,
                basic_salary INTEGER,
                deductions INTEGER,
                PRIMARY KEY (month_year, vehicle_no)
            )
        """)

    cur.execute("SELECT COUNT(*) FROM vehicles")
    if cur.fetchone()[0] == 0:
      seed_vehicles = [
          (
              "6D-6342",
              "Container Truck (40ft)",
              "Ko Shein Mon",
              "Ko Wai Phyo Aung",
              200000,
          ),
          (
              "7E-1234",
              "Container Truck (40ft)",
              "Ko Shein Mon",
              "Ko Pyae Phyo Aung",
              200000,
          ),
          (
              "9F-5678",
              "Box Truck (6-Wheel)",
              "Ko Shein Mon",
              "Ko Myo Lay",
              180000,
          ),
      ]
      execute_values(
          cur,
          "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name,"
          " default_driver, basic_salary) VALUES %s",
          seed_vehicles,
      )

    cur.execute("SELECT COUNT(*) FROM routes_master")
    if cur.fetchone()[0] == 0:
      seed_routes = [
          ("Hlaing Tharyar -> Asia World Port", 180000, 35000, 15000),
          ("Shwe Pyi Thar -> MIP Port", 195000, 40000, 15000),
          ("Mingaladon Ind. Zone -> Thilawa Port", 240000, 55000, 20000),
          ("South Dagon -> Asia World Port", 175000, 30000, 15000),
          ("Maersk Warehouse -> Yangon Airport", 120000, 20000, 10000),
      ]
      execute_values(
          cur,
          "INSERT INTO routes_master (route_name, base_rate, fuel_extra,"
          " driver_comm) VALUES %s",
          seed_routes,
      )

    cur.execute("SELECT COUNT(*) FROM expense_presets")
    if cur.fetchone()[0] == 0:
      seed_exp_presets = [
          (
              "Engine Oil & Filter Change (အင်ဂျင်ဝိုင်နှင့် ဆီစစ်လဲခြင်း)",
              "Repair/Service",
              "Engine Oil & Oil Filter Change",
              120000,
          ),
          (
              "Tyre Puncture / Patch Repair (တာယာဖာခြင်း)",
              "Spare Parts/Tyre",
              "Tyre Puncture Repair",
              15000,
          ),
          (
              "YCDC City Entry & Toll Gate (မြို့ဝင်ကြေး / ဂိတ်ကြေး)",
              "YCDC/Gate Fee",
              "YCDC City Entry & Toll Fee",
              10000,
          ),
          (
              "Grease & Wash Service (ဂရီးထိုး / ကားရေဆေး)",
              "Repair/Service",
              "Full Chassis Grease & Wash",
              25000,
          ),
          (
              "Brake Pad / Lining Replacement (ဘရိတ်ရှူးလဲခြင်း)",
              "Spare Parts/Tyre",
              "Brake Lining Replacement",
              85000,
          ),
      ]
      execute_values(
          cur,
          "INSERT INTO expense_presets (preset_name, category, description,"
          " default_amount) VALUES %s",
          seed_exp_presets,
      )

    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  return True


def safe_int(val, default=0):
  num = pd.to_numeric(val, errors="coerce")
  if pd.isna(num):
    return int(default)
  return int(num)


def safe_str(val, default=""):
  if val is None or pd.isna(val):
    return default
  s = str(val).strip()
  if s.lower() in ["nan", "none", "nat"]:
    return default
  return s


def esc_html(val, default=""):
  return html.escape(safe_str(val, default))


def fmt_acc(v):
  return f"{v:,.0f}" if v != 0 else "-"


def fmt_neg_acc(v):
  return f"({v:,.0f})" if v > 0 else (f"{abs(v):,.0f}" if v < 0 else "-")


def dfs_are_equal(df1, df2):
  if df1 is None and df2 is None:
    return True
  if df1 is None or df2 is None:
    return False
  if list(df1.columns) != list(df2.columns) or len(df1) != len(df2):
    return False
  d1 = df1.copy().reset_index(drop=True)
  d2 = df2.copy().reset_index(drop=True)
  for col in d1.columns:
    if pd.api.types.is_numeric_dtype(d1[col]) or pd.api.types.is_numeric_dtype(
        d2[col]
    ):
      n1 = pd.to_numeric(d1[col], errors="coerce").fillna(0.0).round(2)
      n2 = pd.to_numeric(d2[col], errors="coerce").fillna(0.0).round(2)
      if not n1.equals(n2):
        return False
    else:
      s1 = d1[col].fillna("").astype(str).str.strip()
      s2 = d2[col].fillna("").astype(str).str.strip()
      if not s1.equals(s2):
        return False
  return True


def filter_entry_trips(df):
  if df is None or df.empty:
    return pd.DataFrame(
        columns=[
            "Date",
            "Status",
            "Route (Warehouse)",
            "Base Rate",
            "Fuel Extra",
            "Empty",
            "Empty Night",
            "Night Over",
            "Day Over",
            "Diesel",
            "Driver Comm.",
            "Remark",
        ]
    )
  d = df.copy()
  num_cols = [
      "Base Rate",
      "Fuel Extra",
      "Empty",
      "Empty Night",
      "Night Over",
      "Day Over",
      "Diesel",
      "Driver Comm.",
  ]
  for c in num_cols:
    if c not in d.columns:
      d[c] = 0.0
    d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
  route_clean = (
      d["Route (Warehouse)"].apply(lambda x: safe_str(x, ""))
      if "Route (Warehouse)" in d.columns
      else ""
  )
  remark_clean = (
      d["Remark"].apply(lambda x: safe_str(x, ""))
      if "Remark" in d.columns
      else ""
  )
  has_money = d[num_cols].sum(axis=1) > 0
  has_text = (route_clean != "") | (remark_clean != "")
  return d[has_money | has_text].reset_index(drop=True)


def filter_entry_expenses(df):
  if df is None or df.empty:
    return pd.DataFrame(
        columns=["Date", "Category", "Description", "Voucher No.", "Amount"]
    )
  d = df.copy()
  d["Amount"] = pd.to_numeric(d.get("Amount", 0), errors="coerce").fillna(0.0)
  desc_clean = (
      d["Description"].apply(lambda x: safe_str(x, ""))
      if "Description" in d.columns
      else ""
  )
  vouch_clean = (
      d["Voucher No."].apply(lambda x: safe_str(x, ""))
      if "Voucher No." in d.columns
      else ""
  )
  return d[
      (desc_clean != "") | (vouch_clean != "") | (d["Amount"] > 0)
  ].reset_index(drop=True)


# ---------------------------------------------------------
# Cached Master Loaders & Database CRUD Functions
# ---------------------------------------------------------
@st.cache_data(ttl=60, show_spinner=False)
def load_vehicles_df():
  conn = get_conn()
  try:
    return pd.read_sql_query(
        'SELECT vehicle_no AS "Vehicle No.", vehicle_type AS "Vehicle Type",'
        ' owner_name AS "Owner Name", default_driver AS "Default Driver",'
        ' basic_salary AS "Basic Salary" FROM vehicles ORDER BY vehicle_no ASC',
        conn,
    )
  finally:
    release_conn(conn)


def sync_vehicle_master_to_salary_settings(df, target_month_year=None):
  conn = get_conn()
  try:
    cur = conn.cursor()
    for _, r in df.iterrows():
      v_no = safe_str(r.get("Vehicle No."))
      if v_no and target_month_year:
        cur.execute(
            "UPDATE salary_settings SET driver_name = %s, owner_name = %s,"
            " basic_salary = %s WHERE vehicle_no = %s AND month_year = %s",
            (
                safe_str(r.get("Default Driver")),
                safe_str(r.get("Owner Name"), "Ko Shein Mon"),
                safe_int(r.get("Basic Salary", 200000), 200000),
                v_no,
                target_month_year,
            ),
        )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_salary_setting.clear()
  load_all_salary_settings_for_month.clear()


def save_vehicles_df(df, active_month_year=None):
  conn = get_conn()
  try:
    cur = conn.cursor()
    rows = []
    valid_keys = []
    for _, r in df.iterrows():
      v_no = safe_str(r.get("Vehicle No."))
      if v_no:
        valid_keys.append(v_no)
        rows.append((
            v_no,
            safe_str(r.get("Vehicle Type")),
            safe_str(r.get("Owner Name"), "Ko Shein Mon"),
            safe_str(r.get("Default Driver")),
            safe_int(r.get("Basic Salary", 200000), 200000),
        ))
    if rows:
      execute_values(
          cur,
          """
          INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary)
          VALUES %s
          ON CONFLICT (vehicle_no) DO UPDATE SET
              vehicle_type = EXCLUDED.vehicle_type,
              owner_name = EXCLUDED.owner_name,
              default_driver = EXCLUDED.default_driver,
              basic_salary = EXCLUDED.basic_salary
          """,
          rows,
      )
    if valid_keys:
      cur.execute(
          "DELETE FROM vehicles WHERE vehicle_no NOT IN %s", (tuple(valid_keys),)
      )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_vehicles_df.clear()
  if active_month_year:
    sync_vehicle_master_to_salary_settings(df, active_month_year)


@st.cache_data(ttl=60, show_spinner=False)
def load_routes_df():
  conn = get_conn()
  try:
    return pd.read_sql_query(
        'SELECT route_name AS "Route Name", base_rate AS "Base Rate",'
        ' fuel_extra AS "Fuel Extra", driver_comm AS "Driver Comm." FROM'
        " routes_master ORDER BY route_name ASC",
        conn,
    )
  finally:
    release_conn(conn)


def save_routes_df(df):
  conn = get_conn()
  try:
    cur = conn.cursor()
    rows = []
    valid_keys = []
    for _, r in df.iterrows():
      r_name = safe_str(r.get("Route Name"))
      if r_name:
        valid_keys.append(r_name)
        rows.append((
            r_name,
            float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0),
            float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0),
            float(
                pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0
            ),
        ))
    if rows:
      execute_values(
          cur,
          """
          INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm)
          VALUES %s
          ON CONFLICT (route_name) DO UPDATE SET
              base_rate = EXCLUDED.base_rate,
              fuel_extra = EXCLUDED.fuel_extra,
              driver_comm = EXCLUDED.driver_comm
          """,
          rows,
      )
    if valid_keys:
      cur.execute(
          "DELETE FROM routes_master WHERE route_name NOT IN %s",
          (tuple(valid_keys),),
      )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_routes_df.clear()


@st.cache_data(ttl=60, show_spinner=False)
def load_expense_presets_df():
  conn = get_conn()
  try:
    return pd.read_sql_query(
        'SELECT preset_name AS "Preset Name", category AS "Category",'
        ' description AS "Description", default_amount AS "Default Amount" FROM'
        " expense_presets ORDER BY preset_name ASC",
        conn,
    )
  finally:
    release_conn(conn)


def save_expense_presets_df(df):
  conn = get_conn()
  try:
    cur = conn.cursor()
    rows = []
    valid_keys = []
    for _, r in df.iterrows():
      p_name = safe_str(r.get("Preset Name"))
      if p_name:
        valid_keys.append(p_name)
        rows.append((
            p_name,
            safe_str(r.get("Category"), "Repair/Service"),
            safe_str(r.get("Description")),
            float(
                pd.to_numeric(r.get("Default Amount", 0), errors="coerce") or 0
            ),
        ))
    if rows:
      execute_values(
          cur,
          """
          INSERT INTO expense_presets (preset_name, category, description, default_amount)
          VALUES %s
          ON CONFLICT (preset_name) DO UPDATE SET
              category = EXCLUDED.category,
              description = EXCLUDED.description,
              default_amount = EXCLUDED.default_amount
          """,
          rows,
      )
    if valid_keys:
      cur.execute(
          "DELETE FROM expense_presets WHERE preset_name NOT IN %s",
          (tuple(valid_keys),),
      )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_expense_presets_df.clear()


def insert_single_expense(m_yr, veh, exp_dict, actor="system"):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        """
            INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by, updated_at)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
        """,
        (
            m_yr,
            veh,
            exp_dict["Date"].strftime("%Y-%m-%d"),
            safe_str(exp_dict.get("Category"), "Repair/Service"),
            safe_str(exp_dict.get("Description")),
            safe_str(exp_dict.get("Voucher No.")),
            float(exp_dict.get("Amount") or 0),
            actor,
        ),
    )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_expenses_df.clear()


@st.cache_data(ttl=30, show_spinner="ခရီးစဉ်စာရင်းများ ရယူနေပါသည်...")
def load_trips_df(m_yr=None, veh=None):
  conn = get_conn()
  try:
    query = """
            SELECT month_year AS "Month/Year", vehicle_no AS "Vehicle No.", driver_name AS "Driver Name",
                   trip_date AS "Date", status AS "Status", route AS "Route (Warehouse)",
                   base_rate AS "Base Rate", fuel_extra AS "Fuel Extra", empty_fee AS "Empty",
                   empty_night AS "Empty Night", night_over AS "Night Over", day_over AS "Day Over",
                   diesel AS "Diesel", driver_comm AS "Driver Comm.", remark AS "Remark"
            FROM trips
        """
    params = []
    if m_yr and veh:
      query += " WHERE month_year = %s AND vehicle_no = %s"
      params = [m_yr, veh]
    elif m_yr:
      query += " WHERE month_year = %s"
      params = [m_yr]
    query += " ORDER BY trip_date ASC, id ASC"
    df = pd.read_sql_query(query, conn, params=params)
    if not df.empty:
      df["Date"] = pd.to_datetime(df["Date"]).dt.date
      df["Status"] = df["Status"].apply(lambda x: safe_str(x, "Trip"))
      df["Route (Warehouse)"] = df["Route (Warehouse)"].apply(
          lambda x: safe_str(x, "")
      )
      df["Remark"] = df["Remark"].apply(lambda x: safe_str(x, ""))
      for num_col in [
          "Base Rate",
          "Fuel Extra",
          "Empty",
          "Empty Night",
          "Night Over",
          "Day Over",
          "Diesel",
          "Driver Comm.",
      ]:
        df[num_col] = pd.to_numeric(df[num_col], errors="coerce").fillna(0.0)
    return df
  finally:
    release_conn(conn)


def insert_single_trip(m_yr, veh, driver_name, trip_dict, actor="system"):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        """
            INSERT INTO trips (
                month_year, vehicle_no, driver_name, trip_date, status, route,
                base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                diesel, driver_comm, remark, updated_by, updated_at
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
        """,
        (
            m_yr,
            veh,
            driver_name,
            trip_dict["Date"].strftime("%Y-%m-%d"),
            safe_str(trip_dict.get("Status"), "Trip"),
            safe_str(trip_dict.get("Route (Warehouse)")),
            float(trip_dict.get("Base Rate") or 0),
            float(trip_dict.get("Fuel Extra") or 0),
            float(trip_dict.get("Empty") or 0),
            float(trip_dict.get("Empty Night") or 0),
            float(trip_dict.get("Night Over") or 0),
            float(trip_dict.get("Day Over") or 0),
            float(trip_dict.get("Diesel") or 0),
            float(trip_dict.get("Driver Comm.") or 0),
            safe_str(trip_dict.get("Remark")),
            actor,
        ),
    )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_trips_df.clear()


def save_trips_for_vehicle_month(
    m_yr, veh, driver_name, edited_df, actor="system"
):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        "DELETE FROM trips WHERE month_year = %s AND vehicle_no = %s",
        (m_yr, veh),
    )
    rows = []
    for _, r in edited_df.iterrows():
      dt_val = r.get("Date")
      st_val = safe_str(r.get("Status"))
      rt_val = safe_str(r.get("Route (Warehouse)"))
      rem_val = safe_str(r.get("Remark"))
      b_val = float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0)
      f_val = float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0)
      e_val = float(pd.to_numeric(r.get("Empty", 0), errors="coerce") or 0)
      en_val = float(
          pd.to_numeric(r.get("Empty Night", 0), errors="coerce") or 0
      )
      no_val = float(
          pd.to_numeric(r.get("Night Over", 0), errors="coerce") or 0
      )
      do_val = float(pd.to_numeric(r.get("Day Over", 0), errors="coerce") or 0)
      d_val = float(pd.to_numeric(r.get("Diesel", 0), errors="coerce") or 0)
      c_val = float(
          pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0
      )

      has_money = (
          b_val + f_val + e_val + en_val + no_val + do_val + d_val + c_val
      ) > 0
      if not rt_val and not rem_val and not has_money:
        continue

      dt_str = (
          pd.to_datetime(dt_val).strftime("%Y-%m-%d")
          if pd.notna(dt_val)
          else date.today().strftime("%Y-%m-%d")
      )
      rows.append((
          m_yr,
          veh,
          driver_name,
          dt_str,
          st_val or "Trip",
          rt_val,
          b_val,
          f_val,
          e_val,
          en_val,
          no_val,
          do_val,
          d_val,
          c_val,
          rem_val,
          actor,
      ))
    if rows:
      execute_values(
          cur,
          """
                INSERT INTO trips (
                    month_year, vehicle_no, driver_name, trip_date, status, route,
                    base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                    diesel, driver_comm, remark, updated_by
                ) VALUES %s
            """,
          rows,
      )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_trips_df.clear()


@st.cache_data(ttl=60, show_spinner="ကားပြင်စရိတ်များ ရယူနေပါသည်...")
def load_expenses_df(m_yr=None, veh=None):
  conn = get_conn()
  try:
    query = """
            SELECT month_year AS "Month/Year", vehicle_no AS "Vehicle No.",
                   exp_date AS "Date", category AS "Category", description AS "Description",
                   voucher_no AS "Voucher No.", amount AS "Amount"
            FROM expenses
        """
    params = []
    if m_yr and veh:
      query += " WHERE month_year = %s AND vehicle_no = %s"
      params = [m_yr, veh]
    elif m_yr:
      query += " WHERE month_year = %s"
      params = [m_yr]
    query += " ORDER BY exp_date ASC, id ASC"
    df = pd.read_sql_query(query, conn, params=params)
    if not df.empty:
      df["Date"] = pd.to_datetime(df["Date"]).dt.date
      df["Category"] = df["Category"].apply(
          lambda x: safe_str(x, "Repair/Service")
      )
      df["Description"] = df["Description"].apply(lambda x: safe_str(x, ""))
      df["Voucher No."] = df["Voucher No."].apply(lambda x: safe_str(x, ""))
      df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0.0)
      df = df[
          ~(
              (df["Description"] == "")
              & (df["Voucher No."] == "")
              & (df["Amount"] == 0.0)
          )
      ].reset_index(drop=True)
    return df
  finally:
    release_conn(conn)


def save_expenses_for_vehicle_month(m_yr, veh, edited_df, actor="system"):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        "DELETE FROM expenses WHERE month_year = %s AND vehicle_no = %s",
        (m_yr, veh),
    )
    rows = []
    for _, r in edited_df.iterrows():
      desc = safe_str(r.get("Description"))
      vouch = safe_str(r.get("Voucher No."))
      cat = safe_str(r.get("Category"), "Repair/Service")
      amt = float(pd.to_numeric(r.get("Amount", 0), errors="coerce") or 0)
      if not desc and not vouch and amt == 0:
        continue
      dt_val = r.get("Date")
      dt_str = (
          pd.to_datetime(dt_val).strftime("%Y-%m-%d")
          if pd.notna(dt_val)
          else date.today().strftime("%Y-%m-%d")
      )
      rows.append((m_yr, veh, dt_str, cat, desc, vouch, amt, actor))
    if rows:
      execute_values(
          cur,
          """
                INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by)
                VALUES %s
            """,
          rows,
      )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_expenses_df.clear()


@st.cache_data(ttl=60, show_spinner=False)
def load_all_salary_settings_for_month(m_yr):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        "SELECT vehicle_no, driver_name, owner_name, basic_salary, deductions"
        " FROM salary_settings WHERE month_year = %s",
        (m_yr,),
    )
    rows = cur.fetchall()
    cur.close()
    return {
        row[0]: {
            "Driver Name": safe_str(row[1]),
            "Owner Name": safe_str(row[2]),
            "Basic Salary": safe_int(row[3], 200000),
            "Deductions": safe_int(row[4], 0),
        }
        for row in rows
    }
  finally:
    release_conn(conn)


@st.cache_data(ttl=60, show_spinner=False)
def load_salary_setting(m_yr, veh, default_driver, default_owner, default_sal):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        "SELECT driver_name, owner_name, basic_salary, deductions FROM"
        " salary_settings WHERE month_year = %s AND vehicle_no = %s",
        (m_yr, veh),
    )
    row = cur.fetchone()
    cur.close()
    if row:
      return {
          "Driver Name": safe_str(row[0], default_driver),
          "Owner Name": safe_str(row[1], default_owner),
          "Basic Salary": safe_int(row[2], default_sal),
          "Deductions": safe_int(row[3], 0),
      }
    return {
        "Driver Name": default_driver,
        "Owner Name": default_owner,
        "Basic Salary": int(default_sal),
        "Deductions": 0,
    }
  finally:
    release_conn(conn)


def save_salary_setting(
    m_yr, veh, driver_name, owner_name, basic_sal, deductions
):
  conn = get_conn()
  try:
    cur = conn.cursor()
    cur.execute(
        """
            INSERT INTO salary_settings (month_year, vehicle_no, driver_name, owner_name, basic_salary, deductions)
            VALUES (%s, %s, %s, %s, %s, %s)
            ON CONFLICT (month_year, vehicle_no) DO UPDATE SET
                driver_name = EXCLUDED.driver_name,
                owner_name = EXCLUDED.owner_name,
                basic_salary = EXCLUDED.basic_salary,
                deductions = EXCLUDED.deductions
        """,
        (
            m_yr,
            veh,
            safe_str(driver_name),
            safe_str(owner_name),
            int(basic_sal),
            int(deductions),
        ),
    )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  load_salary_setting.clear()
  load_all_salary_settings_for_month.clear()


def export_full_json_backup():
  conn = get_conn()
  try:
    backup_data = {
        "exported_at": datetime.now().isoformat(),
        "vehicles": pd.read_sql_query("SELECT * FROM vehicles", conn).to_dict(
            orient="records"
        ),
        "routes_master": pd.read_sql_query(
            "SELECT * FROM routes_master", conn
        ).to_dict(orient="records"),
        "expense_presets": pd.read_sql_query(
            "SELECT * FROM expense_presets", conn
        ).to_dict(orient="records"),
        "trips": pd.read_sql_query("SELECT * FROM trips", conn).to_dict(
            orient="records"
        ),
        "expenses": pd.read_sql_query("SELECT * FROM expenses", conn).to_dict(
            orient="records"
        ),
        "salary_settings": pd.read_sql_query(
            "SELECT * FROM salary_settings", conn
        ).to_dict(orient="records"),
    }
    return json.dumps(backup_data, ensure_ascii=False, indent=2, default=str)
  finally:
    release_conn(conn)


def restore_full_json_backup(json_bytes):
  data = json.loads(json_bytes.decode("utf-8"))
  conn = get_conn()
  try:
    cur = conn.cursor()
    if "vehicles" in data:
      cur.execute("DELETE FROM vehicles")
      rows = [
          (
              r.get("vehicle_no"),
              r.get("vehicle_type"),
              r.get("owner_name"),
              r.get("default_driver"),
              safe_int(r.get("basic_salary"), 200000),
          )
          for r in data["vehicles"]
          if r.get("vehicle_no")
      ]
      if rows:
        execute_values(
            cur,
            "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name,"
            " default_driver, basic_salary) VALUES %s",
            rows,
        )
    if "routes_master" in data:
      cur.execute("DELETE FROM routes_master")
      rows = [
          (
              r.get("route_name"),
              float(r.get("base_rate") or 0),
              float(r.get("fuel_extra") or 0),
              float(r.get("driver_comm") or 0),
          )
          for r in data["routes_master"]
          if r.get("route_name")
      ]
      if rows:
        execute_values(
            cur,
            "INSERT INTO routes_master (route_name, base_rate, fuel_extra,"
            " driver_comm) VALUES %s",
            rows,
        )
    if "expense_presets" in data:
      cur.execute("DELETE FROM expense_presets")
      rows = [
          (
              r.get("preset_name"),
              r.get("category"),
              r.get("description"),
              float(r.get("default_amount") or 0),
          )
          for r in data["expense_presets"]
          if r.get("preset_name")
      ]
      if rows:
        execute_values(
            cur,
            "INSERT INTO expense_presets (preset_name, category, description,"
            " default_amount) VALUES %s",
            rows,
        )
    if "trips" in data:
      cur.execute("DELETE FROM trips")
      rows = [
          (
              r.get("month_year"),
              r.get("vehicle_no"),
              r.get("driver_name"),
              r.get("trip_date"),
              r.get("status"),
              r.get("route"),
              float(r.get("base_rate") or 0),
              float(r.get("fuel_extra") or 0),
              float(r.get("empty_fee") or 0),
              float(r.get("empty_night") or 0),
              float(r.get("night_over") or 0),
              float(r.get("day_over") or 0),
              float(r.get("diesel") or 0),
              float(r.get("driver_comm") or 0),
              r.get("remark"),
              r.get("updated_by", "restore"),
          )
          for r in data["trips"]
      ]
      if rows:
        execute_values(
            cur,
            """
            INSERT INTO trips (
                month_year, vehicle_no, driver_name, trip_date, status, route,
                base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                diesel, driver_comm, remark, updated_by
            ) VALUES %s
            """,
            rows,
        )
    if "expenses" in data:
      cur.execute("DELETE FROM expenses")
      rows = [
          (
              r.get("month_year"),
              r.get("vehicle_no"),
              r.get("exp_date"),
              r.get("category"),
              r.get("description"),
              r.get("voucher_no"),
              float(r.get("amount") or 0),
              r.get("updated_by", "restore"),
          )
          for r in data["expenses"]
      ]
      if rows:
        execute_values(
            cur,
            "INSERT INTO expenses (month_year, vehicle_no, exp_date, category,"
            " description, voucher_no, amount, updated_by) VALUES %s",
            rows,
        )
    if "salary_settings" in data:
      cur.execute("DELETE FROM salary_settings")
      rows = [
          (
              r.get("month_year"),
              r.get("vehicle_no"),
              r.get("driver_name"),
              r.get("owner_name"),
              safe_int(r.get("basic_salary"), 200000),
              safe_int(r.get("deductions"), 0),
          )
          for r in data["salary_settings"]
      ]
      if rows:
        execute_values(
            cur,
            "INSERT INTO salary_settings (month_year, vehicle_no, driver_name,"
            " owner_name, basic_salary, deductions) VALUES %s",
            rows,
        )
    conn.commit()
    cur.close()
  except Exception:
    conn.rollback()
    raise
  finally:
    release_conn(conn)
  st.cache_data.clear()


init_db()


# ---------------------------------------------------------
# Driver Pay Slip Data Builder & 2-Up A4 Portrait Sheet
# ---------------------------------------------------------
def collect_driver_payslips_from_db(m_yr, target_veh=None, preloaded_trips=None):
  reg_df = load_vehicles_df()
  sal_map = load_all_salary_settings_for_month(m_yr)
  t_all = preloaded_trips if preloaded_trips is not None else load_trips_df(m_yr)
  vehicles_to_build = (
      [target_veh] if target_veh else reg_df["Vehicle No."].dropna().tolist()
  )
  payslips = []

  for idx, veh in enumerate(vehicles_to_build, start=1):
    v_row = reg_df[reg_df["Vehicle No."] == veh]
    def_own = (
        str(v_row.iloc[0]["Owner Name"]) if not v_row.empty else "Ko Shein Mon"
    )
    def_drv = (
        str(v_row.iloc[0]["Default Driver"]) if not v_row.empty else "Driver"
    )
    def_sal = int(v_row.iloc[0]["Basic Salary"]) if not v_row.empty else 200000

    sal_s = sal_map.get(
        veh,
        {
            "Driver Name": def_drv,
            "Owner Name": def_own,
            "Basic Salary": def_sal,
            "Deductions": 0,
        },
    )
    t_sub = (
        filter_entry_trips(t_all[t_all["Vehicle No."] == veh])
        if not t_all.empty
        else pd.DataFrame()
    )

    valid_trips = (
        t_sub[t_sub["Status"] == "Trip"].copy()
        if not t_sub.empty
        else pd.DataFrame()
    )
    total_trips = int(len(valid_trips))
    total_comm = (
        float(t_sub["Driver Comm."].fillna(0).sum()) if not t_sub.empty else 0.0
    )

    route_summary = []
    if not valid_trips.empty:
      valid_trips["RouteClean"] = (
          valid_trips["Route (Warehouse)"]
          .fillna("")
          .replace("", "Unspecified Route")
      )
      valid_trips["CommClean"] = pd.to_numeric(
          valid_trips["Driver Comm."], errors="coerce"
      ).fillna(0)
      grp = valid_trips.groupby("RouteClean", as_index=False, sort=False).agg(
          trip_count=("RouteClean", "count"), total_comm=("CommClean", "sum")
      )
      for _, r in grp.iterrows():
        cnt = int(r["trip_count"])
        amt = float(r["total_comm"])
        rate = int(amt / cnt) if cnt > 0 else 0
        route_summary.append({
            "route": str(r["RouteClean"]),
            "count": cnt,
            "rate": rate,
            "amount": amt,
        })

    basic_sal = float(sal_s["Basic Salary"])
    deductions = float(sal_s["Deductions"])
    gross_pay = basic_sal + total_comm
    net_pay = gross_pay - deductions

    payslips.append({
        "slip_no": f"{idx:02d}",
        "month": m_yr,
        "vehicle_no": veh,
        "driver_name": sal_s["Driver Name"] or def_drv,
        "owner_name": sal_s["Owner Name"] or def_own,
        "total_trips": total_trips,
        "basic_salary": basic_sal,
        "total_comm": total_comm,
        "gross_pay": gross_pay,
        "deductions": deductions,
        "net_pay": net_pay,
        "routes": route_summary,
    })

  return payslips


def add_driver_payslip_sheet(wb, payslips):
  if not payslips:
    return

  ws = wb.create_sheet(title="Driver_PaySlips")
  ws.views.sheetView[0].showGridLines = True

  ws.page_setup.paperSize = ws.PAPERSIZE_A4
  ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
  ws.sheet_properties.pageSetUpPr.fitToPage = True
  ws.page_setup.fitToWidth = 1
  ws.page_setup.fitToHeight = 0
  ws.page_margins.left = 0.3
  ws.page_margins.right = 0.3
  ws.page_margins.top = 0.3
  ws.page_margins.bottom = 0.3
  ws.print_options.horizontalCentered = True

  NAVY_DARK = "1E293B"
  SUB_BG = "F1F5F9"
  TOT_BG = "E2E8F0"
  NET_BG = "DCFCE7"
  BORDER_CLR = "CBD5E1"

  thin_s = Side(border_style="thin", color=BORDER_CLR)
  med_navy = Side(border_style="medium", color=NAVY_DARK)
  box_b = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
  net_b = Border(left=thin_s, right=thin_s, top=med_navy, bottom=med_navy)

  f_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
  f_sec = Font(name="Calibri", size=9.5, bold=True, color="0F172A")
  f_reg = Font(name="Calibri", size=9.5, color="1E293B")
  f_bld = Font(name="Calibri", size=9.5, bold=True, color="0F172A")
  f_net = Font(name="Calibri", size=11, bold=True, color="166534")

  fill_navy = PatternFill(
      start_color=NAVY_DARK, end_color=NAVY_DARK, fill_type="solid"
  )
  fill_sub = PatternFill(
      start_color=SUB_BG, end_color=SUB_BG, fill_type="solid"
  )
  fill_tot = PatternFill(
      start_color=TOT_BG, end_color=TOT_BG, fill_type="solid"
  )
  fill_net = PatternFill(
      start_color=NET_BG, end_color=NET_BG, fill_type="solid"
  )
  num_fmt = '#,##0;[Red](#,##0);"-"'

  col_widths = {1: 27, 2: 14, 3: 2.5, 4: 30, 5: 8, 6: 11, 7: 13}
  for ci, w in col_widths.items():
    ws.column_dimensions[get_column_letter(ci)].width = w

  cur_r = 1
  for i, p in enumerate(payslips):
    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
    c_h = ws.cell(
        row=cur_r,
        column=1,
        value=(
            f"GENIUS TRUCK PORTAL  |  DRIVER PAY SLIP ({p['month']})  |  Slip"
            f" #{p['slip_no']}"
        ),
    )
    c_h.font = f_banner
    c_h.fill = fill_navy
    c_h.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[cur_r].height = 23
    cur_r += 1

    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=3)
    c_m1 = ws.cell(
        row=cur_r,
        column=1,
        value=f"Driver: {p['driver_name']}  ({p['vehicle_no']})",
    )
    c_m1.font = f_bld
    c_m1.fill = fill_sub
    c_m1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=7)
    c_m2 = ws.cell(
        row=cur_r,
        column=4,
        value=(
            f"Total Completed Trips: {p['total_trips']}   |   Issue Date:"
            f" {date.today().strftime('%d-%b-%Y')}"
        ),
    )
    c_m2.font = f_bld
    c_m2.fill = fill_sub
    c_m2.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[cur_r].height = 20
    cur_r += 1

    c_lh1 = ws.cell(row=cur_r, column=1, value="1. SALARY & DEDUCTIONS")
    c_lh1.font = f_sec
    c_lh1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    c_lh2 = ws.cell(row=cur_r, column=2, value="Amount (MMK)")
    c_lh2.font = f_sec
    c_lh2.alignment = Alignment(horizontal="right", vertical="center")

    c_rh1 = ws.cell(row=cur_r, column=4, value="2. TRIP COMMISSION BY ROUTE")
    c_rh1.font = f_sec
    c_rh1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    c_rh2 = ws.cell(row=cur_r, column=5, value="Trips")
    c_rh2.font = f_sec
    c_rh2.alignment = Alignment(horizontal="center", vertical="center")

    c_rh3 = ws.cell(row=cur_r, column=6, value="Rate")
    c_rh3.font = f_sec
    c_rh3.alignment = Alignment(horizontal="right", vertical="center")

    c_rh4 = ws.cell(row=cur_r, column=7, value="Total")
    c_rh4.font = f_sec
    c_rh4.alignment = Alignment(horizontal="right", vertical="center")

    for ci in [1, 2, 4, 5, 6, 7]:
      cell = ws.cell(row=cur_r, column=ci)
      cell.fill = fill_sub
      cell.border = box_b
    ws.row_dimensions[cur_r].height = 20
    cur_r += 1

    routes_list = p["routes"][:10]
    if len(p["routes"]) > 10:
      extra_cnt = sum(r["count"] for r in p["routes"][10:])
      extra_amt = sum(r["amount"] for r in p["routes"][10:])
      routes_list.append({
          "route": "Additional Routes",
          "count": extra_cnt,
          "rate": 0,
          "amount": extra_amt,
      })

    body_rows = max(6, len(routes_list) + 1)
    left_items = [
        ("Basic Salary", p["basic_salary"], False),
        ("Trip Commission", p["total_comm"], False),
        ("Gross Pay", p["gross_pay"], True),
        ("(-) Deductions / Fines", -p["deductions"], False),
    ]

    for r_idx in range(body_rows):
      rn = cur_r + r_idx
      ws.row_dimensions[rn].height = 17.5

      if r_idx < len(left_items):
        lbl, val, is_b = left_items[r_idx]
        c1 = ws.cell(row=rn, column=1, value=lbl)
        c2 = ws.cell(row=rn, column=2, value=val)
        c1.font = f_bld if is_b else f_reg
        c2.font = f_bld if is_b else f_reg
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.number_format = num_fmt
        if is_b:
          c1.fill = fill_sub
          c2.fill = fill_sub
      else:
        c1 = ws.cell(row=rn, column=1, value="")
        c2 = ws.cell(row=rn, column=2, value="")

      c1.border = box_b
      c2.border = box_b

      if r_idx < len(routes_list):
        rt = routes_list[r_idx]
        c_rt_name = ws.cell(row=rn, column=4, value=rt["route"])
        c_rt_name.font = f_reg
        c_rt_name.alignment = Alignment(
            horizontal="left", vertical="center", indent=1, shrink_to_fit=True
        )

        c_cnt = ws.cell(row=rn, column=5, value=rt["count"])
        c_cnt.font = f_reg
        c_cnt.alignment = Alignment(horizontal="center", vertical="center")

        c_rt = ws.cell(
            row=rn, column=6, value=rt["rate"] if rt["rate"] > 0 else "-"
        )
        c_rt.font = f_reg
        if rt["rate"] > 0:
          c_rt.number_format = num_fmt
        c_rt.alignment = Alignment(horizontal="right", vertical="center")

        c_amt = ws.cell(row=rn, column=7, value=rt["amount"])
        c_amt.font = f_reg
        c_amt.number_format = num_fmt
        c_amt.alignment = Alignment(horizontal="right", vertical="center")

      elif r_idx == body_rows - 1:
        c_tot_lbl = ws.cell(row=rn, column=4, value="Total Trips & Commission")
        c_tot_lbl.font = f_bld
        c_tot_lbl.alignment = Alignment(
            horizontal="left", vertical="center", indent=1
        )

        c_tcnt = ws.cell(row=rn, column=5, value=p["total_trips"])
        c_tcnt.font = f_bld
        c_tcnt.alignment = Alignment(horizontal="center", vertical="center")

        c_blank = ws.cell(row=rn, column=6, value="")
        c_blank.font = f_bld

        c_tamt = ws.cell(row=rn, column=7, value=p["total_comm"])
        c_tamt.font = f_bld
        c_tamt.number_format = num_fmt
        c_tamt.alignment = Alignment(horizontal="right", vertical="center")

        for ci in [4, 5, 6, 7]:
          ws.cell(row=rn, column=ci).fill = fill_tot

      for ci in [4, 5, 6, 7]:
        ws.cell(row=rn, column=ci).border = box_b

    cur_r += body_rows

    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
    c_net = ws.cell(
        row=cur_r,
        column=1,
        value=f"NET PAYABLE AMOUNT :   {p['net_pay']:,.0f} MMK",
    )
    c_net.font = f_net
    c_net.fill = fill_net
    c_net.alignment = Alignment(horizontal="center", vertical="center")
    for ci in range(1, 8):
      ws.cell(row=cur_r, column=ci).border = net_b
    ws.row_dimensions[cur_r].height = 23
    cur_r += 1

    ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=7)
    c_s2 = ws.cell(
        row=cur_r,
        column=4,
        value=f"Received By ({p['driver_name']}): ______________________",
    )
    c_s2.font = f_reg
    c_s2.alignment = Alignment(horizontal="right", vertical="bottom")
    ws.row_dimensions[cur_r].height = 28
    cur_r += 1

    if i % 2 == 0 and i < len(payslips) - 1:
      ws.merge_cells(
          start_row=cur_r, start_column=1, end_row=cur_r, end_column=7
      )
      c_cut = ws.cell(
          row=cur_r,
          column=1,
          value=(
              "- - - - - - - - - - - - - - - - - - - - - - - - - -  CUT HERE  -"
              " - - - - - - - - - - - - - - - - - - - - - - - - -"
          ),
      )
      c_cut.font = Font(name="Calibri", size=8.5, color="64748B")
      c_cut.alignment = Alignment(horizontal="center", vertical="center")
      ws.row_dimensions[cur_r].height = 22
      cur_r += 1
    elif i % 2 == 1 and i < len(payslips) - 1:
      ws.row_breaks.append(Break(id=cur_r - 1))


# ---------------------------------------------------------
# Excel & PDF Export Engine
# ---------------------------------------------------------
def populate_vehicle_sheet(
    ws, veh, m_yr, owner, driver, trips_df, exp_df, basic_sal, drv_ded
):
  trips_df = filter_entry_trips(trips_df)
  exp_df = filter_entry_expenses(exp_df)

  ws.views.sheetView[0].showGridLines = True
  ws.page_setup.paperSize = ws.PAPERSIZE_A4
  ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
  ws.sheet_properties.pageSetUpPr.fitToPage = True
  ws.page_setup.fitToWidth = 1
  ws.page_setup.fitToHeight = 1
  ws.page_margins.left = 0.25
  ws.page_margins.right = 0.25
  ws.page_margins.top = 0.3
  ws.page_margins.bottom = 0.3
  ws.print_options.horizontalCentered = True

  NAVY_DARK = "1E293B"
  SLATE_MED = "334155"
  ZEBRA_FILL = "F8FAFC"
  TOTAL_FILL = "E2E8F0"
  INPUT_BG = "FFFBEB"
  BORDER_COLOR = "CBD5E1"

  thin_s = Side(border_style="thin", color=BORDER_COLOR)
  double_b = Side(border_style="double", color=NAVY_DARK)
  top_t = Side(border_style="thin", color=NAVY_DARK)

  grid_b = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
  total_b = Border(left=thin_s, right=thin_s, top=top_t, bottom=double_b)

  f_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
  f_hdr = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
  f_reg = Font(name="Calibri", size=9, bold=False, color="0F172A")
  f_bld = Font(name="Calibri", size=9, bold=True, color="0F172A")

  fill_navy = PatternFill(
      start_color=NAVY_DARK, end_color=NAVY_DARK, fill_type="solid"
  )
  fill_slate = PatternFill(
      start_color=SLATE_MED, end_color=SLATE_MED, fill_type="solid"
  )
  fill_zebra = PatternFill(
      start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid"
  )
  fill_total = PatternFill(
      start_color=TOTAL_FILL, end_color=TOTAL_FILL, fill_type="solid"
  )
  fill_meta = PatternFill(
      start_color=INPUT_BG, end_color=INPUT_BG, fill_type="solid"
  )
  num_fmt = '#,##0;[Red](#,##0);"-"'

  ws.merge_cells("A1:P1")
  ws["A1"] = f"VEHICLE TRIP & EXPENSE LOG — {m_yr.upper()} ({veh})"
  ws["A1"].font = f_title
  ws["A1"].fill = fill_navy
  ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
  ws.row_dimensions[1].height = 24

  ws.row_dimensions[2].height = 18
  metas = [
      ("A2", "Vehicle:", "B2", veh),
      ("D2", "Month/Year:", "E2", m_yr),
      ("G2", "Owner:", "H2", owner),
      ("K2", "Driver:", "L2", driver),
  ]
  for lc, lt, vc, vt in metas:
    ws[lc] = lt
    ws[lc].font = f_bld
    ws[lc].alignment = Alignment(horizontal="right", vertical="center")
    ws[vc] = vt
    ws[vc].font = f_reg
    ws[vc].fill = fill_meta
    ws[vc].border = grid_b
    ws[vc].alignment = Alignment(horizontal="left", vertical="center")

  ws.row_dimensions[3].height = 6

  headers = [
      "SR",
      "Date",
      "Status",
      "Route (Warehouse)",
      "Base Rate",
      "Fuel Extra",
      "Total Rate",
      "Empty",
      "Empty Night",
      "Night Over",
      "Day Over",
      "Gross Total",
      "Diesel",
      "Net Balance",
      "Driver Comm.",
      "Remark",
  ]
  ws.row_dimensions[4].height = 24
  for ci, ht in enumerate(headers, start=1):
    c = ws.cell(row=4, column=ci, value=ht)
    c.font = f_hdr
    c.fill = fill_slate
    c.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    c.border = grid_b

  start_r = 5
  max_rows = max(1, len(trips_df))
  end_r = start_r + max_rows - 1

  if len(trips_df) == 0:
    ws.merge_cells(f"A{start_r}:P{start_r}")
    c_empty = ws.cell(
        row=start_r,
        column=1,
        value="No trip entries recorded for this period.",
    )
    c_empty.font = Font(name="Calibri", size=9, italic=True, color="64748B")
    c_empty.alignment = Alignment(horizontal="center", vertical="center")
    for ci in range(1, 17):
      ws.cell(row=start_r, column=ci).border = grid_b
    ws.row_dimensions[start_r].height = 20
  else:
    for idx in range(len(trips_df)):
      r = start_r + idx
      ws.row_dimensions[r].height = 17.5
      r_fill = fill_zebra if idx % 2 == 1 else PatternFill(fill_type=None)

      ws.cell(
          row=r,
          column=1,
          value=f'=IF(C{r}="Trip", COUNTIF($C$5:C{r}, "Trip"), "")',
      ).alignment = Alignment(horizontal="center", vertical="center")
      c_dt = ws.cell(row=r, column=2)
      c_dt.number_format = "DD-MM-YYYY"
      c_dt.alignment = Alignment(horizontal="center", vertical="center")
      ws.cell(row=r, column=3).alignment = Alignment(
          horizontal="center", vertical="center"
      )
      ws.cell(row=r, column=4).alignment = Alignment(
          horizontal="left", vertical="center"
      )

      for ci in [5, 6, 8, 9, 10, 11, 13, 15]:
        c = ws.cell(row=r, column=ci)
        c.number_format = num_fmt
        c.alignment = Alignment(horizontal="right", vertical="center")

      c_tr = ws.cell(
          row=r, column=7, value=f'=IF(SUM(E{r}:F{r})=0, "", SUM(E{r}:F{r}))'
      )
      c_tr.number_format = num_fmt
      c_tr.alignment = Alignment(horizontal="right", vertical="center")

      c_gr = ws.cell(
          row=r,
          column=12,
          value=(
              f'=IF((N(G{r})+SUM(H{r}:K{r}))=0, "", N(G{r})+SUM(H{r}:K{r}))'
          ),
      )
      c_gr.number_format = num_fmt
      c_gr.alignment = Alignment(horizontal="right", vertical="center")

      c_nb = ws.cell(
          row=r,
          column=14,
          value=f'=IF(AND(L{r}="", M{r}=""), "", N(L{r})-N(M{r}))',
      )
      c_nb.number_format = num_fmt
      c_nb.alignment = Alignment(horizontal="right", vertical="center")

      ws.cell(row=r, column=16).alignment = Alignment(
          horizontal="left", vertical="center"
      )

      row_d = trips_df.iloc[idx]
      if pd.notna(row_d.get("Date")):
        ws.cell(row=r, column=2, value=pd.to_datetime(row_d["Date"]).date())
      ws.cell(row=r, column=3, value=row_d.get("Status", ""))
      ws.cell(row=r, column=4, value=row_d.get("Route (Warehouse)", ""))
      col_map = {
          5: "Base Rate",
          6: "Fuel Extra",
          8: "Empty",
          9: "Empty Night",
          10: "Night Over",
          11: "Day Over",
          13: "Diesel",
          15: "Driver Comm.",
      }
      for ci, col_n in col_map.items():
        val = row_d.get(col_n, 0)
        if pd.notna(val) and float(val) != 0:
          ws.cell(row=r, column=ci, value=float(val))
      ws.cell(row=r, column=16, value=row_d.get("Remark", ""))

      for ci in range(1, 17):
        c = ws.cell(row=r, column=ci)
        c.font = f_reg
        if r_fill.fill_type:
          c.fill = r_fill
        c.border = grid_b

  ws.conditional_formatting.add(
      f"C{start_r}:C{end_r}",
      CellIsRule(
          operator="equal",
          formula=['"Trip"'],
          fill=PatternFill(
              start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"
          ),
          font=Font(name="Calibri", size=9, bold=True, color="166534"),
      ),
  )
  ws.conditional_formatting.add(
      f"C{start_r}:C{end_r}",
      CellIsRule(
          operator="equal",
          formula=['"Maintenance"'],
          fill=PatternFill(
              start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"
          ),
          font=Font(name="Calibri", size=9, bold=True, color="92400E"),
      ),
  )
  ws.conditional_formatting.add(
      f"C{start_r}:C{end_r}",
      CellIsRule(
          operator="equal",
          formula=['"Off/Leave"'],
          fill=PatternFill(
              start_color="F1F5F9", end_color="F1F5F9", fill_type="solid"
          ),
          font=Font(name="Calibri", size=9, italic=True, color="475569"),
      ),
  )

  tot_r = end_r + 1
  ws.row_dimensions[tot_r].height = 20
  ws.cell(
      row=tot_r,
      column=1,
      value=f"=IF(COUNT(A{start_r}:A{end_r})=0,0,MAX(A{start_r}:A{end_r}))",
  ).alignment = Alignment(horizontal="center", vertical="center")
  ws.cell(row=tot_r, column=2, value="TOTAL TRIPS").alignment = Alignment(
      horizontal="left", vertical="center"
  )
  for ci in [5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]:
    cl = get_column_letter(ci)
    c = ws.cell(row=tot_r, column=ci, value=f"=SUM({cl}{start_r}:{cl}{end_r})")
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
  for ci in range(1, 17):
    c = ws.cell(row=tot_r, column=ci)
    c.font = f_bld
    c.fill = fill_total
    c.border = total_b

  ws.row_dimensions[tot_r + 1].height = 10
  exp_hdr_r = tot_r + 2
  ws.row_dimensions[exp_hdr_r].height = 20

  ws.merge_cells(f"A{exp_hdr_r}:G{exp_hdr_r}")
  ws[f"A{exp_hdr_r}"] = "MAINTENANCE & OTHER EXPENSES"
  ws[f"A{exp_hdr_r}"].font = f_hdr
  ws[f"A{exp_hdr_r}"].fill = fill_navy
  ws[f"A{exp_hdr_r}"].alignment = Alignment(
      horizontal="left", vertical="center", indent=1
  )

  exp_sub_r = exp_hdr_r + 1
  ws.row_dimensions[exp_sub_r].height = 18
  ws.cell(row=exp_sub_r, column=1, value="No.").alignment = Alignment(
      horizontal="center", vertical="center"
  )
  ws.cell(row=exp_sub_r, column=2, value="Date").alignment = Alignment(
      horizontal="center", vertical="center"
  )
  ws.cell(row=exp_sub_r, column=3, value="Category").alignment = Alignment(
      horizontal="center", vertical="center"
  )
  ws.merge_cells(f"D{exp_sub_r}:E{exp_sub_r}")
  ws.cell(row=exp_sub_r, column=4, value="Description").alignment = Alignment(
      horizontal="center", vertical="center"
  )
  ws.cell(row=exp_sub_r, column=6, value="Voucher").alignment = Alignment(
      horizontal="center", vertical="center"
  )
  ws.cell(row=exp_sub_r, column=7, value="Amount").alignment = Alignment(
      horizontal="center", vertical="center"
  )
  for ci in range(1, 8):
    c = ws.cell(row=exp_sub_r, column=ci)
    c.font = f_hdr
    c.fill = fill_slate
    c.border = grid_b

  exp_s = exp_sub_r + 1
  exp_rows_cnt = max(1, len(exp_df))
  exp_e = exp_s + exp_rows_cnt - 1

  if len(exp_df) == 0:
    ws.merge_cells(f"A{exp_s}:G{exp_s}")
    c_eempty = ws.cell(
        row=exp_s, column=1, value="No maintenance expenses recorded."
    )
    c_eempty.font = Font(name="Calibri", size=9, italic=True, color="64748B")
    c_eempty.alignment = Alignment(horizontal="center", vertical="center")
    for ci in range(1, 8):
      ws.cell(row=exp_s, column=ci).border = grid_b
    ws.row_dimensions[exp_s].height = 18
  else:
    for idx in range(len(exp_df)):
      r = exp_s + idx
      ws.row_dimensions[r].height = 17.5
      ws.cell(row=r, column=1, value=idx + 1).alignment = Alignment(
          horizontal="center", vertical="center"
      )
      cdt = ws.cell(row=r, column=2)
      cdt.number_format = "DD-MM-YYYY"
      cdt.alignment = Alignment(horizontal="center", vertical="center")
      ws.cell(row=r, column=3).alignment = Alignment(
          horizontal="center", vertical="center"
      )
      ws.merge_cells(f"D{r}:E{r}")
      ws.cell(row=r, column=4).alignment = Alignment(
          horizontal="left", vertical="center"
      )
      ws.cell(row=r, column=6).alignment = Alignment(
          horizontal="center", vertical="center"
      )
      camt = ws.cell(row=r, column=7)
      camt.number_format = num_fmt
      camt.alignment = Alignment(horizontal="right", vertical="center")

      er = exp_df.iloc[idx]
      if pd.notna(er.get("Date")):
        ws.cell(row=r, column=2, value=pd.to_datetime(er["Date"]).date())
      ws.cell(row=r, column=3, value=er.get("Category", ""))
      ws.cell(row=r, column=4, value=er.get("Description", ""))
      ws.cell(row=r, column=6, value=er.get("Voucher No.", ""))
      if pd.notna(er.get("Amount")) and float(er["Amount"]) != 0:
        ws.cell(row=r, column=7, value=float(er["Amount"]))

      for ci in range(1, 8):
        c = ws.cell(row=r, column=ci)
        c.font = f_reg
        c.border = grid_b

  exp_tot_r = exp_e + 1
  ws.row_dimensions[exp_tot_r].height = 20
  ws.merge_cells(f"A{exp_tot_r}:F{exp_tot_r}")
  ws[f"A{exp_tot_r}"] = "TOTAL MAINTENANCE & OTHER EXPENSES"
  ws[f"A{exp_tot_r}"].alignment = Alignment(
      horizontal="right", vertical="center"
  )
  ws[f"G{exp_tot_r}"] = f"=SUM(G{exp_s}:G{exp_e})"
  ws[f"G{exp_tot_r}"].number_format = num_fmt
  ws[f"G{exp_tot_r}"].alignment = Alignment(
      horizontal="right", vertical="center"
  )
  for ci in range(1, 8):
    c = ws.cell(row=exp_tot_r, column=ci)
    c.font = f_bld
    c.fill = fill_total
    c.border = total_b

  ws.merge_cells(f"K{exp_hdr_r}:P{exp_hdr_r}")
  ws[f"K{exp_hdr_r}"] = "MONTHLY FINANCIAL SUMMARY"
  ws[f"K{exp_hdr_r}"].font = f_hdr
  ws[f"K{exp_hdr_r}"].fill = fill_navy
  ws[f"K{exp_hdr_r}"].alignment = Alignment(
      horizontal="left", vertical="center", indent=1
  )

  r0 = exp_sub_r
  sum_defs = [
      (r0, "1. Total Gross Trip Income", f"=L{tot_r}", False, False),
      (r0 + 1, "2. (-) Total Diesel Cost", f"=M{tot_r}", False, False),
      (r0 + 2, "3. Net Operating Balance", f"=P{r0}-P{r0+1}", True, False),
      (r0 + 3, "4. (-) Driver Trip Commission", f"=O{tot_r}", False, False),
      (r0 + 4, "5. (-) Driver Basic Salary", float(basic_sal), False, True),
      (r0 + 5, "6. (-) Driver Deductions / Fines", float(drv_ded), False, True),
      (
          r0 + 6,
          "7. Total Driver Net Pay",
          f"=P{r0+3}+P{r0+4}-P{r0+5}",
          True,
          False,
      ),
      (
          r0 + 7,
          "8. (-) Maintenance & Other Expenses",
          f"=G{exp_tot_r}",
          False,
          False,
      ),
      (
          r0 + 8,
          "9. OWNER NET BALANCE",
          f"=P{r0+2}-P{r0+6}-P{r0+7}",
          True,
          False,
      ),
  ]
  for ri, lbl, f_val, is_b, is_in in sum_defs:
    ws.merge_cells(f"K{ri}:O{ri}")
    ws[f"K{ri}"] = lbl
    ws[f"K{ri}"].alignment = Alignment(
        horizontal="left", vertical="center", indent=1
    )
    ws[f"P{ri}"] = f_val
    ws[f"P{ri}"].number_format = num_fmt
    ws[f"P{ri}"].alignment = Alignment(horizontal="right", vertical="center")
    for ci in range(11, 17):
      c = ws.cell(row=ri, column=ci)
      c.font = f_bld if is_b else f_reg
      if ri == r0 + 8:
        c.fill = fill_total
        c.border = total_b
      elif is_b:
        c.fill = fill_zebra
        c.border = grid_b
      elif is_in:
        c.fill = fill_meta
        c.border = grid_b
      else:
        c.border = grid_b

  last_print_row = max(exp_tot_r, r0 + 8)
  ws.print_area = f"A1:P{last_print_row}"
  col_widths = {
      1: 8,
      2: 11.5,
      3: 12,
      4: 21,
      5: 11,
      6: 10.5,
      7: 11.5,
      8: 10,
      9: 10.5,
      10: 10,
      11: 10,
      12: 12.5,
      13: 11,
      14: 12.5,
      15: 11.5,
      16: 22,
  }
  for ci, w in col_widths.items():
    ws.column_dimensions[get_column_letter(ci)].width = w

  return tot_r, exp_tot_r, r0 + 6, r0 + 8


def build_fleet_workbook_from_db(
    m_yr, target_veh=None, include_trip_sheets=True, include_payslips=True
):
  wb = openpyxl.Workbook()
  default_ws = wb.active

  reg_df = load_vehicles_df()
  sal_map = load_all_salary_settings_for_month(m_yr)
  t_all = load_trips_df(m_yr, target_veh) if target_veh else load_trips_df(m_yr)
  e_all = (
      load_expenses_df(m_yr, target_veh)
      if target_veh
      else load_expenses_df(m_yr)
  )

  vehicles_to_build = (
      [target_veh] if target_veh else reg_df["Vehicle No."].dropna().tolist()
  )
  sheet_refs = []

  if include_trip_sheets:
    for veh in vehicles_to_build:
      v_row = reg_df[reg_df["Vehicle No."] == veh]
      def_own = (
          str(v_row.iloc[0]["Owner Name"])
          if not v_row.empty
          else "Ko Shein Mon"
      )
      def_drv = str(v_row.iloc[0]["Default Driver"]) if not v_row.empty else ""
      def_sal = (
          int(v_row.iloc[0]["Basic Salary"]) if not v_row.empty else 200000
      )

      sal_s = sal_map.get(
          veh,
          {
              "Driver Name": def_drv,
              "Owner Name": def_own,
              "Basic Salary": def_sal,
              "Deductions": 0,
          },
      )
      t_sub = (
          t_all[t_all["Vehicle No."] == veh].copy()
          if not t_all.empty
          else pd.DataFrame()
      )
      e_sub = (
          e_all[e_all["Vehicle No."] == veh].copy()
          if not e_all.empty
          else pd.DataFrame()
      )

      safe_sheet_name = veh.replace("/", "-")[:31]
      ws = wb.create_sheet(title=safe_sheet_name)
      tot_r, exp_tot_r, driver_net_r, owner_net_r = populate_vehicle_sheet(
          ws,
          veh,
          m_yr,
          sal_s["Owner Name"],
          sal_s["Driver Name"],
          t_sub,
          e_sub,
          sal_s["Basic Salary"],
          sal_s["Deductions"],
      )
      sheet_refs.append((
          veh,
          safe_sheet_name,
          sal_s["Driver Name"],
          tot_r,
          exp_tot_r,
          driver_net_r,
          owner_net_r,
      ))

    if target_veh is None and len(sheet_refs) > 0:
      ws_sum = wb.create_sheet(title="Fleet_Summary", index=0)
      ws_sum.views.sheetView[0].showGridLines = True
      ws_sum.page_setup.paperSize = ws_sum.PAPERSIZE_A4
      ws_sum.page_setup.orientation = ws_sum.ORIENTATION_LANDSCAPE
      ws_sum.sheet_properties.pageSetUpPr.fitToPage = True
      ws_sum.page_setup.fitToWidth = 1
      ws_sum.page_setup.fitToHeight = 1

      NAVY = "1E293B"
      SLATE = "334155"
      TOT_F = "E2E8F0"
      thin_s = Side(border_style="thin", color="CBD5E1")
      grid_b = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
      tot_b = Border(
          left=thin_s,
          right=thin_s,
          top=Side(border_style="thin", color=NAVY),
          bottom=Side(border_style="double", color=NAVY),
      )

      ws_sum.merge_cells("A1:I1")
      ws_sum["A1"] = f"ALL-FLEET MONTHLY SUMMARY REPORT — {m_yr.upper()}"
      ws_sum["A1"].font = Font(
          name="Calibri", size=14, bold=True, color="FFFFFF"
      )
      ws_sum["A1"].fill = PatternFill(
          start_color=NAVY, end_color=NAVY, fill_type="solid"
      )
      ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
      ws_sum.row_dimensions[1].height = 26

      hdrs = [
          "Vehicle No.",
          "Driver Name",
          "Total Trips",
          "Gross Income",
          "Diesel Cost",
          "Driver Net Pay",
          "Maint. & Vouchers",
          "Owner Net Balance",
          "Profit Margin %",
      ]
      ws_sum.row_dimensions[3].height = 24
      for ci, ht in enumerate(hdrs, start=1):
        c = ws_sum.cell(row=3, column=ci, value=ht)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill(
            start_color=SLATE, end_color=SLATE, fill_type="solid"
        )
        c.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        c.border = grid_b

      num_fmt = '#,##0;[Red](#,##0);"-"'
      for idx, (
          veh,
          s_name,
          drv,
          tot_r,
          exp_tot_r,
          driver_net_r,
          owner_net_r,
      ) in enumerate(sheet_refs):
        r = 4 + idx
        ws_sum.row_dimensions[r].height = 20
        q_s = f"'{s_name}'"
        ws_sum.cell(row=r, column=1, value=veh).alignment = Alignment(
            horizontal="center", vertical="center"
        )
        ws_sum.cell(row=r, column=2, value=drv).alignment = Alignment(
            horizontal="left", vertical="center"
        )
        ws_sum.cell(
            row=r, column=3, value=f"={q_s}!A{tot_r}"
        ).alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.cell(
            row=r, column=4, value=f"={q_s}!L{tot_r}"
        ).number_format = num_fmt
        ws_sum.cell(
            row=r, column=5, value=f"={q_s}!M{tot_r}"
        ).number_format = num_fmt
        ws_sum.cell(
            row=r, column=6, value=f"={q_s}!P{driver_net_r}"
        ).number_format = num_fmt
        ws_sum.cell(
            row=r, column=7, value=f"={q_s}!G{exp_tot_r}"
        ).number_format = num_fmt
        ws_sum.cell(
            row=r, column=8, value=f"={q_s}!P{owner_net_r}"
        ).number_format = num_fmt
        ws_sum.cell(
            row=r, column=9, value=f"=IF(D{r}=0, 0, H{r}/D{r})"
        ).number_format = "0.0%"

        for ci in range(1, 10):
          c = ws_sum.cell(row=r, column=ci)
          c.font = Font(name="Calibri", size=10)
          c.border = grid_b

      end_sum_r = 4 + len(sheet_refs)
      ws_sum.row_dimensions[end_sum_r].height = 22
      ws_sum.cell(
          row=end_sum_r, column=1, value="FLEET TOTAL"
      ).alignment = Alignment(horizontal="center", vertical="center")
      ws_sum.cell(
          row=end_sum_r, column=2, value=f"{len(sheet_refs)} Vehicles"
      ).alignment = Alignment(horizontal="left", vertical="center")
      ws_sum.cell(
          row=end_sum_r, column=3, value=f"=SUM(C4:C{end_sum_r-1})"
      ).alignment = Alignment(horizontal="center", vertical="center")
      for ci in range(4, 9):
        cl = get_column_letter(ci)
        c = ws_sum.cell(
            row=end_sum_r, column=ci, value=f"=SUM({cl}4:{cl}{end_sum_r-1})"
        )
        c.number_format = num_fmt
      ws_sum.cell(
          row=end_sum_r,
          column=9,
          value=f"=IF(D{end_sum_r}=0, 0, H{end_sum_r}/D{end_sum_r})",
      ).number_format = "0.0%"

      for ci in range(1, 10):
        c = ws_sum.cell(row=end_sum_r, column=ci)
        c.font = Font(name="Calibri", size=10, bold=True)
        c.fill = PatternFill(
            start_color=TOT_F, end_color=TOT_F, fill_type="solid"
        )
        c.border = tot_b

      chart = BarChart()
      chart.type = "col"
      chart.grouping = "clustered"
      chart.title = f"Fleet Financial Comparison ({m_yr})"
      chart.y_axis.title = "Amount (MMK)"
      chart.x_axis.title = "Vehicle"
      chart.width = 18
      chart.height = 9.5
      data_ref = Reference(
          ws_sum, min_col=4, min_row=3, max_col=8, max_row=end_sum_r - 1
      )
      cats_ref = Reference(ws_sum, min_col=1, min_row=4, max_row=end_sum_r - 1)
      chart.add_data(data_ref, titles_from_data=True)
      chart.set_categories(cats_ref)
      ws_sum.add_chart(chart, f"A{end_sum_r + 2}")

      for ci, w in {
          1: 14,
          2: 22,
          3: 13,
          4: 16,
          5: 15,
          6: 17,
          7: 18,
          8: 19,
          9: 15,
      }.items():
        ws_sum.column_dimensions[get_column_letter(ci)].width = w

  if include_payslips:
    payslips = collect_driver_payslips_from_db(
        m_yr, target_veh=target_veh, preloaded_trips=t_all
    )
    add_driver_payslip_sheet(wb, payslips)

  if len(wb.sheetnames) > 1:
    wb.remove(default_ws)
  bio = io.BytesIO()
  wb.save(bio)
  bio.seek(0)
  return bio.getvalue()


def convert_excel_bytes_to_pdf(xlsx_bytes, base_filename):
  with tempfile.TemporaryDirectory() as tmpdir:
    xlsx_path = os.path.join(tmpdir, f"{base_filename}.xlsx")
    with open(xlsx_path, "wb") as f:
      f.write(xlsx_bytes)
    soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if not os.path.exists(soffice):
      soffice = "libreoffice"
    result = subprocess.run(
        [
            soffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            tmpdir,
            xlsx_path,
        ],
        capture_output=True,
        text=True,
        timeout=60,
    )
    if result.returncode != 0:
      raise RuntimeError(
          f"LibreOffice PDF conversion failed: {result.stderr or result.stdout}"
      )
    pdf_path = os.path.join(tmpdir, f"{base_filename}.pdf")
    if not os.path.exists(pdf_path):
      raise FileNotFoundError("PDF file was not created by LibreOffice.")
    with open(pdf_path, "rb") as pf:
      return pf.read()


# ---------------------------------------------------------
# Sidebar Navigation & Mini Icon Rail
# ---------------------------------------------------------
vehicles_df = load_vehicles_df()
routes_df = load_routes_df()
exp_presets_df = load_expense_presets_df()

current_user = st.session_state["authenticated_user"]
is_admin = current_user == "admin"
role_badge = "ADMIN" if is_admin else "STAFF"

months_list = [
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
]
years_list = list(range(2025, 2041))
vehicle_list = vehicles_df["Vehicle No."].dropna().tolist()
if not vehicle_list:
  vehicle_list = ["6D-6342"]

if st.session_state["selected_vehicle"] not in vehicle_list:
  st.session_state["selected_vehicle"] = vehicle_list[0]
if st.session_state["sel_month"] not in months_list:
  st.session_state["sel_month"] = "Dec"
if st.session_state["sel_year"] not in years_list:
  st.session_state["sel_year"] = 2026

NAV_ITEMS = [
    ("Executive Dashboard", ":material/dashboard:"),
    ("Daily Operations", ":material/assignment:"),
    ("Fleet & Rate Master", ":material/tune:"),
    ("Reports & Export", ":material/assessment:"),
]
allowed_nav = (
    NAV_ITEMS
    if is_admin
    else [
        x for x in NAV_ITEMS if x[0] in ["Daily Operations", "Reports & Export"]
    ]
)
allowed_nav_names = [x[0] for x in allowed_nav]
if st.session_state["nav_page"] not in allowed_nav_names:
  st.session_state["nav_page"] = allowed_nav_names[0]

with st.sidebar:
  if is_mini:
    logo_html_mini = (
        f'<img src="{LOGO_DATA_URI}" class="sidebar-logo-img" alt="G"/>'
        if LOGO_DATA_URI
        else '<div class="sidebar-brand-badge">G</div>'
    )
    render_html(
        '<div style="display:flex; justify-content:center;'
        f' margin-bottom:8px;">{logo_html_mini}</div>'
    )
    render_html('<div class="sb-toggle-marker"></div>')
    if st.button(
        "",
        icon=":material/chevron_right:",
        help="Expand Sidebar",
        use_container_width=True,
        key="btn_sb_expand",
    ):
      st.session_state["sidebar_mini"] = False
      st.rerun()
  else:
    hc1, hc2 = st.columns([4.4, 1], vertical_alignment="center")
    with hc1:
      logo_html_full = (
          f'<img src="{LOGO_DATA_URI}" class="sidebar-logo-img" alt="Logo"/>'
          if LOGO_DATA_URI
          else '<div class="sidebar-brand-badge">G</div>'
      )
      render_html(
          f"""
            <div class="sidebar-brand-wrap">
                {logo_html_full}
                <div>
                    <div class="sidebar-brand-title">Genius Truck Portal</div>
                    <div class="sidebar-brand-sub">Cloud Enterprise Fleet</div>
                </div>
            </div>
            """
      )
    with hc2:
      render_html('<div class="sb-toggle-marker"></div>')
      if st.button(
          "",
          icon=":material/chevron_left:",
          help="Collapse to Shortcut Bar",
          key="btn_sb_collapse",
      ):
        st.session_state["sidebar_mini"] = True
        st.rerun()

    render_html(
        f"""
        <div class="sidebar-user-row">
            <span>User:</span>
            <span class="sidebar-user-badge">{esc_html(current_user)}</span>
            <span>({role_badge})</span>
        </div>
        """
    )

  st.divider()

  if not is_mini:
    render_html('<div class="sidebar-section-lbl">NAVIGATION</div>')

  for label, icon_name in allowed_nav:
    if st.session_state["nav_page"] == label:
      render_html('<div class="nav-active-marker"></div>')
    btn_label = "" if is_mini else label
    if st.button(
        btn_label,
        icon=icon_name,
        help=label,
        use_container_width=True,
        key=f"nav_btn_{label}",
    ):
      st.session_state["nav_page"] = label
      st.rerun()

  st.divider()

  if is_mini:
    cur_veh_short = esc_html(st.session_state["selected_vehicle"])
    render_html(
        f'<div class="mini-vehicle-badge" title="Active: {cur_veh_short}'
        f' ({st.session_state["sel_month"]}-{st.session_state["sel_year"]})">{cur_veh_short}</div>'
    )
    sel_month = st.session_state["sel_month"]
    sel_year = st.session_state["sel_year"]
    selected_vehicle = st.session_state["selected_vehicle"]
  else:
    render_html(
        '<div class="sidebar-section-lbl">ACTIVE PERIOD & VEHICLE</div>'
    )
    with st.container(border=True):
      mc_1, mc_2 = st.columns([1, 1])
      with mc_1:
        sel_month = st.selectbox(
            "Month",
            options=months_list,
            index=months_list.index(st.session_state["sel_month"]),
            key="sb_month_select",
        )
        st.session_state["sel_month"] = sel_month
      with mc_2:
        sel_year = st.selectbox(
            "Year",
            options=years_list,
            index=years_list.index(st.session_state["sel_year"]),
            key="sb_year_select",
        )
        st.session_state["sel_year"] = sel_year

      selected_vehicle = st.selectbox(
          "Selected Vehicle",
          options=vehicle_list,
          index=vehicle_list.index(st.session_state["selected_vehicle"]),
          key="sb_veh_select",
      )
      st.session_state["selected_vehicle"] = selected_vehicle

      v_match_sb = vehicles_df[vehicles_df["Vehicle No."] == selected_vehicle]
      sb_drv = (
          str(v_match_sb.iloc[0]["Default Driver"])
          if not v_match_sb.empty
          else "-"
      )
      render_html(
          f"""
            <div style="font-size:0.78rem; color:#CBD5E1; margin-top:4px; padding-top:6px; border-top:1px solid #262C3A;">
                <span style="color:#94A3B8;">Default Driver:</span> <b style="color:#F8FAFC;">{esc_html(sb_drv or '-')}</b>
            </div>
            """
      )

  month_year = f"{sel_month}-{sel_year}"
  veh_info = vehicles_df[vehicles_df["Vehicle No."] == selected_vehicle]
  if not veh_info.empty:
    default_owner = str(veh_info.iloc[0]["Owner Name"])
    default_driver = str(veh_info.iloc[0]["Default Driver"])
    default_sal = int(veh_info.iloc[0]["Basic Salary"])
  else:
    default_owner, default_driver, default_sal = "Ko Shein Mon", "", 200000

  st.divider()

  if not is_mini:
    render_html(
        """
        <div style="display:flex; align-items:center; gap:7px; font-size:0.78rem; color:#CBD5E1; margin-bottom:10px;">
            <span class="sidebar-live-dot"></span>
            <span class="sidebar-live-text">Live</span>
            <span style="color:#94A3B8;">• Supabase PostgreSQL</span>
        </div>
        """
    )

  if is_admin:
    render_html('<div class="util-backup-marker"></div>')
    if st.button(
        "" if is_mini else "Prepare Cloud JSON Backup",
        icon=":material/cloud_upload:",
        help="Prepare Cloud JSON Backup",
        use_container_width=True,
        key="btn_sb_backup",
    ):
      st.session_state["json_backup_ready"] = export_full_json_backup()

    if "json_backup_ready" in st.session_state and not is_mini:
      st.download_button(
          label="Download JSON Backup",
          data=st.session_state["json_backup_ready"],
          file_name=f"fleet_cloud_backup_{date.today().strftime('%Y%m%d')}.json",
          mime="application/json",
          use_container_width=True,
      )

    if not is_mini:
      with st.expander("Restore JSON Backup", expanded=False):
        up_json = st.file_uploader(
            "Upload Backup JSON", type=["json"], key="sb_restore_uploader"
        )
        if up_json is not None:
          if st.button(
              "Confirm Restore",
              use_container_width=True,
              key="btn_sb_confirm_restore",
          ):
            try:
              restore_full_json_backup(up_json.getvalue())
              st.success("Backup ပြန်လည်တင်သွင်းပြီးပါပြီ!")
              st.rerun()
            except Exception as e:
              st.error(f"Restore Failed: {e}")

  render_html('<div class="util-logout-marker"></div>')
  if st.button(
      "" if is_mini else "Logout",
      icon=":material/logout:",
      help="Logout",
      use_container_width=True,
      key="btn_sb_logout",
  ):
    st.session_state["authenticated_user"] = None
    st.rerun()

nav_page = st.session_state["nav_page"]


# ---------------------------------------------------------
# Helper: Aggregate All-Fleet Metrics for Selected Month
# ---------------------------------------------------------
def get_fleet_summary_df(m_yr):
  rows = []
  t_all = load_trips_df(m_yr).fillna(0)
  e_all = load_expenses_df(m_yr).fillna(0)
  sal_map = load_all_salary_settings_for_month(m_yr)

  for _, vrow in vehicles_df.iterrows():
    v_no = vrow["Vehicle No."]
    sal_d = sal_map.get(
        v_no,
        {
            "Driver Name": vrow["Default Driver"],
            "Owner Name": vrow["Owner Name"],
            "Basic Salary": int(vrow["Basic Salary"]),
            "Deductions": 0,
        },
    )
    t_v = (
        filter_entry_trips(t_all[t_all["Vehicle No."] == v_no])
        if not t_all.empty
        else pd.DataFrame()
    )
    e_v = (
        filter_entry_expenses(e_all[e_all["Vehicle No."] == v_no])
        if not e_all.empty
        else pd.DataFrame()
    )

    t_cnt = int((t_v["Status"] == "Trip").sum()) if not t_v.empty else 0
    g_inc = (
        float(
            t_v[[
                "Base Rate",
                "Fuel Extra",
                "Empty",
                "Empty Night",
                "Night Over",
                "Day Over",
            ]]
            .sum()
            .sum()
        )
        if not t_v.empty
        else 0.0
    )
    dsl = float(t_v["Diesel"].sum()) if not t_v.empty else 0.0
    comm = float(t_v["Driver Comm."].sum()) if not t_v.empty else 0.0
    mnt = float(e_v["Amount"].sum()) if not e_v.empty else 0.0

    is_active = (
        (t_cnt > 0) or (g_inc > 0) or (dsl > 0) or (mnt > 0) or (comm > 0)
    )
    if is_active:
      drv_net = float(comm + sal_d["Basic Salary"] - sal_d["Deductions"])
    else:
      drv_net = 0.0

    tot_cost = dsl + drv_net + mnt
    net_b = g_inc - tot_cost
    margin = (net_b / g_inc * 100) if g_inc > 0 else 0.0

    rows.append({
        "Vehicle No.": v_no,
        "Vehicle Type": vrow["Vehicle Type"],
        "Driver": sal_d["Driver Name"],
        "Trips": t_cnt,
        "Gross Income": g_inc,
        "Diesel Cost": dsl,
        "Driver Net Pay": drv_net,
        "Maint. & Vouchers": mnt,
        "Total Operating Cost": tot_cost,
        "Owner Net Balance": net_b,
        "Margin %": margin,
    })
  df_res = pd.DataFrame(rows)
  if not df_res.empty:
    df_res.insert(0, "Sr. No.", range(1, len(df_res) + 1))
  return df_res


# ---------------------------------------------------------
# Helper: Aggregate All-Fleet Yearly Metrics (Jan - Dec)
# ---------------------------------------------------------
def get_fleet_yearly_summary_df(yr):
  yr_str = str(yr)
  t_all = load_trips_df()
  e_all = load_expenses_df()

  t_yr = (
      t_all[t_all["Month/Year"].astype(str).str.endswith(f"-{yr_str}")].copy()
      if not t_all.empty
      else pd.DataFrame()
  )
  e_yr = (
      e_all[e_all["Month/Year"].astype(str).str.endswith(f"-{yr_str}")].copy()
      if not e_all.empty
      else pd.DataFrame()
  )

  months_order = [
      "Jan", "Feb", "Mar", "Apr", "May", "Jun",
      "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
  ]
  monthly_rows = []
  for m in months_order:
    m_yr = f"{m}-{yr_str}"
    t_m = (
        filter_entry_trips(t_yr[t_yr["Month/Year"] == m_yr])
        if not t_yr.empty
        else pd.DataFrame()
    )
    e_m = (
        filter_entry_expenses(e_yr[e_yr["Month/Year"] == m_yr])
        if not e_yr.empty
        else pd.DataFrame()
    )
    sal_map = load_all_salary_settings_for_month(m_yr)

    t_cnt = int((t_m["Status"] == "Trip").sum()) if not t_m.empty else 0
    g_inc = (
        float(
            t_m[[
                "Base Rate", "Fuel Extra", "Empty",
                "Empty Night", "Night Over", "Day Over",
            ]]
            .sum()
            .sum()
        )
        if not t_m.empty
        else 0.0
    )
    dsl = float(t_m["Diesel"].sum()) if not t_m.empty else 0.0
    comm = float(t_m["Driver Comm."].sum()) if not t_m.empty else 0.0
    mnt = float(e_m["Amount"].sum()) if not e_m.empty else 0.0

    drv_sal_total = 0.0
    for _, vrow in vehicles_df.iterrows():
      v_no = vrow["Vehicle No."]
      t_v = t_m[t_m["Vehicle No."] == v_no] if not t_m.empty else pd.DataFrame()
      e_v = e_m[e_m["Vehicle No."] == v_no] if not e_m.empty else pd.DataFrame()
      if not t_v.empty or not e_v.empty:
        sal_d = sal_map.get(
            v_no,
            {
                "Basic Salary": int(vrow["Basic Salary"]),
                "Deductions": 0,
            },
        )
        drv_sal_total += float(sal_d["Basic Salary"] - sal_d["Deductions"])

    drv_net = comm + drv_sal_total
    tot_cost = dsl + drv_net + mnt
    net_b = g_inc - tot_cost
    margin = (net_b / g_inc * 100) if g_inc > 0 else 0.0

    monthly_rows.append({
        "Month": m_yr,
        "Trips": t_cnt,
        "Gross Income": g_inc,
        "Diesel Cost": dsl,
        "Driver Net Pay": drv_net,
        "Maint. & Vouchers": mnt,
        "Total Operating Cost": tot_cost,
        "Owner Net Balance": net_b,
        "Margin %": margin,
    })

  return pd.DataFrame(monthly_rows)


# =========================================================
# PAGE 1: EXECUTIVE DASHBOARD
# =========================================================
if nav_page == "Executive Dashboard" and is_admin:
  render_html(
      f"""
    <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:16px 22px; margin-bottom:14px; box-shadow:0 2px 6px rgba(15,23,42,0.03);">
        <div style="display:flex; align-items:center; gap:14px;">
            <div style="background:linear-gradient(135deg, #2563EB, #1D4ED8); width:44px; height:44px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#FFFFFF; flex-shrink:0; box-shadow:0 4px 10px rgba(37,99,235,0.22);">
                <svg xmlns="http://www.w3.org/2000/svg" width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                    <line x1="18" y1="20" x2="18" y2="10"/>
                    <line x1="12" y1="20" x2="12" y2="4"/>
                    <line x1="6" y1="20" x2="6" y2="14"/>
                </svg>
            </div>
            <div>
                <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
                    <span style="font-size:1.3rem; font-weight:800; color:#0F172A; line-height:1.2;">Executive Fleet Dashboard</span>
                    <span style="background:#EFF6FF; color:#1D4ED8; border:1px solid #BFDBFE; padding:2px 10px; border-radius:999px; font-weight:700; font-size:0.78rem;">{month_year}</span>
                </div>
                <div style="font-size:0.84rem; color:#64748B; margin-top:4px;">
                    ယာဉ်အားလုံး၏ လစဉ် / နှစ်စဉ် ဝင်ငွေ၊ လည်ပတ်မှုကုန်ကျစရိတ်နှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက်
                </div>
            </div>
        </div>
    </div>
    """
  )

  dash_mode = st.radio(
      "Statement Period",
      options=["Monthly Statement", f"Yearly Statement ({sel_year})"],
      horizontal=True,
      key="dash_period_mode",
  )

  if dash_mode.startswith("Yearly"):
    df_yr = get_fleet_yearly_summary_df(sel_year)
    tot_trips = int(df_yr["Trips"].sum())
    tot_gross = float(df_yr["Gross Income"].sum())
    tot_diesel = float(df_yr["Diesel Cost"].sum())
    tot_driver = float(df_yr["Driver Net Pay"].sum())
    tot_maint = float(df_yr["Maint. & Vouchers"].sum())
    tot_cost = tot_diesel + tot_driver + tot_maint
    tot_net = float(df_yr["Owner Net Balance"].sum())
    overall_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0
    cost_ratio = (tot_cost / tot_gross * 100) if tot_gross > 0 else 0.0

    yk1, yk2, yk3, yk4 = st.columns(4)
    with yk1:
      render_html(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Active Fleet & Trips ({sel_year})</div>
              <div class="kpi-value" style="color:#1D4ED8;">{tot_trips:,} Trips</div>
              <div class="kpi-sub"><span class="badge-blue">{len(vehicles_df)} Vehicles Registered</span></div>
          </div>
          """
      )
    with yk2:
      render_html(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Total Gross Revenue ({sel_year})</div>
              <div class="kpi-value">{tot_gross:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
              <div class="kpi-sub"><span class="badge-blue">Trip + Extra Charges</span></div>
          </div>
          """
      )
    with yk3:
      render_html(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Total Operating Cost</div>
              <div class="kpi-value" style="color:#D97706;">{tot_cost:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
              <div class="kpi-sub"><span class="badge-amber">{cost_ratio:.1f}% of Gross Revenue</span></div>
          </div>
          """
      )
    with yk4:
      badge_cls = "badge-green" if tot_net >= 0 else "badge-red"
      val_clr = "#059669" if tot_net >= 0 else "#DC2626"
      render_html(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Owner Net Profit</div>
              <div class="kpi-value" style="color:{val_clr};">{tot_net:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
              <div class="kpi-sub"><span class="{badge_cls}">Net Margin: {overall_margin:.1f}%</span></div>
          </div>
          """
      )

    yr_rows_html = ""
    for _, r in df_yr.iterrows():
      m_pct_str = f"{r['Margin %']:.1f}%" if r["Gross Income"] > 0 else "-"
      net_cell_cls = "col-green" if r["Owner Net Balance"] > 0 else (
          "col-red" if r["Owner Net Balance"] < 0 else ""
      )
      yr_rows_html += (
          f"<tr>"
          f"<td class=\"left\" style=\"font-weight:600;\">{esc_html(r['Month'])}</td>"
          f"<td class=\"center\">{int(r['Trips'])}</td>"
          f"<td class=\"{'col-blue' if r['Gross Income']>0 else ''}\">{fmt_acc(r['Gross Income'])}</td>"
          f"<td class=\"{'col-amber' if r['Diesel Cost']>0 else ''}\">{fmt_neg_acc(r['Diesel Cost'])}</td>"
          f"<td class=\"{'col-slate' if r['Driver Net Pay']>0 else ''}\">{fmt_neg_acc(r['Driver Net Pay'])}</td>"
          f"<td class=\"{'col-red' if r['Maint. & Vouchers']>0 else ''}\">{fmt_neg_acc(r['Maint. & Vouchers'])}</td>"
          f"<td style=\"font-weight:600;\">{fmt_neg_acc(r['Total Operating Cost'])}</td>"
          f"<td class=\"{net_cell_cls}\">{fmt_acc(r['Owner Net Balance'])}</td>"
          f"<td class=\"center\" style=\"font-weight:600;\">{m_pct_str}</td>"
          f"</tr>"
      )

    render_html(
        f"""
        <div class="section-box">
            <div class="section-header" style="margin-bottom:4px; border-bottom:none; padding-bottom:0;">
                Yearly Financial Summary — YTD Income Statement (Jan - Dec {sel_year})
            </div>
            <div style="font-size:0.78rem; color:#64748B; margin-bottom:12px;">
                နှစ်စဉ် လအလိုက် စုစုပေါင်း ဝင်ငွေနှင့် အသားတင်အမြတ် စာရင်းချုပ်
            </div>
            <div class="exec-table-wrap">
                <table class="exec-table">
                    <thead>
                        <tr>
                            <th class="left">Month</th>
                            <th class="center">Trips</th>
                            <th>Gross Income (MMK)</th>
                            <th>(-) Diesel Cost (MMK)</th>
                            <th>(-) Driver Net Pay (MMK)</th>
                            <th>(-) Maint. &amp; Vouchers (MMK)</th>
                            <th>Total Operating Cost</th>
                            <th>Owner Net Balance (MMK)</th>
                            <th class="center">Margin %</th>
                        </tr>
                    </thead>
                    <tbody>
                        {yr_rows_html}
                    </tbody>
                    <tfoot>
                        <tr>
                            <td class="left">YTD Total ({sel_year})</td>
                            <td class="center">{tot_trips:,}</td>
                            <td class="col-blue">{fmt_acc(tot_gross)}</td>
                            <td class="col-amber">{fmt_neg_acc(tot_diesel)}</td>
                            <td class="col-slate">{fmt_neg_acc(tot_driver)}</td>
                            <td class="col-red">{fmt_neg_acc(tot_maint)}</td>
                            <td>{fmt_neg_acc(tot_cost)}</td>
                            <td class="col-green">{fmt_acc(tot_net)}</td>
                            <td class="center">{overall_margin:.1f}%</td>
                        </tr>
                    </tfoot>
                </table>
            </div>
        </div>
        """
    )

    with st.container(border=True):
      render_html(
          f'<div class="section-header">Yearly Financial Performance Comparison (Jan - Dec {sel_year})</div>'
      )
      fig_yr = go.Figure()
      fig_yr.add_trace(
          go.Bar(
              name="Gross Income",
              x=df_yr["Month"],
              y=df_yr["Gross Income"],
              marker_color="#2563EB",
          )
      )
      fig_yr.add_trace(
          go.Bar(
              name="Total Cost",
              x=df_yr["Month"],
              y=df_yr["Total Operating Cost"],
              marker_color="#F59E0B",
          )
      )
      fig_yr.add_trace(
          go.Bar(
              name="Owner Net Balance",
              x=df_yr["Month"],
              y=df_yr["Owner Net Balance"],
              marker_color="#10B981",
          )
      )
      fig_yr.update_layout(
          barmode="group",
          height=320,
          margin=dict(l=10, r=10, t=10, b=10),
          paper_bgcolor="rgba(0,0,0,0)",
          plot_bgcolor="rgba(0,0,0,0)",
          legend=dict(
              orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1
          ),
      )
      st.plotly_chart(fig_yr, use_container_width=True)
  else:
    df_sum = get_fleet_summary_df(month_year)

    tot_trips = int(df_sum["Trips"].sum()) if not df_sum.empty else 0
    tot_gross = float(df_sum["Gross Income"].sum()) if not df_sum.empty else 0.0
    tot_diesel = float(df_sum["Diesel Cost"].sum()) if not df_sum.empty else 0.0
    tot_driver = (
        float(df_sum["Driver Net Pay"].sum()) if not df_sum.empty else 0.0
    )
    tot_maint = (
        float(df_sum["Maint. & Vouchers"].sum()) if not df_sum.empty else 0.0
    )
    tot_cost = tot_diesel + tot_driver + tot_maint
    tot_net = (
        float(df_sum["Owner Net Balance"].sum()) if not df_sum.empty else 0.0
    )
    overall_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0
    cost_ratio = (tot_cost / tot_gross * 100) if tot_gross > 0 else 0.0

    k1, k2, k3, k4 = st.columns(4)
    with k1:
      render_html(
          f"""
          <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between;">
              <div>
                  <div class="kpi-title">Active Fleet & Trips</div>
                  <div class="kpi-value">{tot_trips} Trips</div>
                  <div class="kpi-sub"><span class="badge-blue">{len(vehicles_df)} Vehicles Registered</span></div>
              </div>
              <div style="background:#EFF6FF; border:1px solid #BFDBFE; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#2563EB; flex-shrink:0;">
                  <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                      <path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/>
                      <path d="M15 18H9"/>
                      <path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/>
                      <circle cx="17" cy="18" r="2"/>
                      <circle cx="7" cy="18" r="2"/>
                  </svg>
              </div>
          </div>
          """
      )
    with k2:
      render_html(
          f"""
          <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between;">
              <div>
                  <div class="kpi-title">Total Gross Revenue</div>
                  <div class="kpi-value">{tot_gross:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
                  <div class="kpi-sub"><span class="badge-blue">Trip + Extra Charges</span></div>
              </div>
              <div style="background:#EFF6FF; border:1px solid #BFDBFE; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#2563EB; flex-shrink:0;">
                  <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                      <rect x="2" y="6" width="20" height="12" rx="2"/>
                      <circle cx="12" cy="12" r="2"/>
                  </svg>
              </div>
          </div>
          """
      )
    with k3:
      render_html(
          f"""
          <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between;">
              <div>
                  <div class="kpi-title">Total Operating Cost</div>
                  <div class="kpi-value">{tot_cost:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
                  <div class="kpi-sub"><span class="badge-amber">{cost_ratio:.1f}% of Gross Revenue</span></div>
              </div>
              <div style="background:#FFFBEB; border:1px solid #FDE68A; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#D97706; flex-shrink:0;">
                  <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                      <path d="M21 12V7H5a2 2 0 0 1 0-4h14v4"/>
                      <path d="M3 5v14a2 2 0 0 0 2 2h16v-5"/>
                      <path d="M18 12a2 2 0 0 0 0 4h4v-4Z"/>
                  </svg>
              </div>
          </div>
          """
      )
    with k4:
      badge_cls = "badge-green" if tot_net >= 0 else "badge-red"
      render_html(
          f"""
          <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between;">
              <div>
                  <div class="kpi-title">Owner Net Profit</div>
                  <div class="kpi-value">{tot_net:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
                  <div class="kpi-sub"><span class="{badge_cls}">Net Margin: {overall_margin:.1f}%</span></div>
              </div>
              <div style="background:#ECFDF5; border:1px solid #A7F3D0; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#10B981; flex-shrink:0;">
                  <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                      <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10"/>
                      <path d="m9 12 2 2 4-4"/>
                  </svg>
              </div>
          </div>
          """
      )

    ch1, ch2 = st.columns([1.45, 1])
    with ch1:
      with st.container(border=True):
        render_html(
            '<div class="section-header">Vehicle Performance (ယာဉ်တစ်စီးချင်း'
            " ဝင်ငွေနှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက်)</div>"
        )
        if not df_sum.empty and df_sum["Gross Income"].sum() > 0:
          fig_bar = go.Figure()
          fig_bar.add_trace(
              go.Bar(
                  name="Gross Income",
                  x=df_sum["Vehicle No."],
                  y=df_sum["Gross Income"],
                  marker_color="#2563EB",
                  text=[
                      f"{v/1e6:.1f}M" if v >= 1e6 else (f"{v/1e3:.0f}K" if v > 0 else "")
                      for v in df_sum["Gross Income"]
                  ],
                  textposition="outside",
              )
          )
          fig_bar.add_trace(
              go.Bar(
                  name="Diesel Cost",
                  x=df_sum["Vehicle No."],
                  y=df_sum["Diesel Cost"],
                  marker_color="#F59E0B",
                  text=[
                      f"{v/1e6:.1f}M" if v >= 1e6 else (f"{v/1e3:.0f}K" if v > 0 else "")
                      for v in df_sum["Diesel Cost"]
                  ],
                  textposition="outside",
              )
          )
          fig_bar.add_trace(
              go.Bar(
                  name="Owner Net Balance",
                  x=df_sum["Vehicle No."],
                  y=df_sum["Owner Net Balance"],
                  marker_color="#10B981",
                  text=[
                      f"{v/1e6:.1f}M" if v >= 1e6 else (f"{v/1e3:.0f}K" if v > 0 else "")
                      for v in df_sum["Owner Net Balance"]
                  ],
                  textposition="outside",
              )
          )
          fig_bar.update_layout(
              barmode="group",
              height=310,
              margin=dict(l=10, r=10, t=20, b=10),
              paper_bgcolor="rgba(0,0,0,0)",
              plot_bgcolor="rgba(0,0,0,0)",
              legend=dict(
                  orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5
              ),
          )
          st.plotly_chart(fig_bar, use_container_width=True)
        else:
          st.info(
              "ဂရပ်ဖစ်ပြသရန် Daily Operations တွင် ခရီးစဉ်စာရင်းများ"
              " စတင်ဖြည့်သွင်းပါ။"
          )

    with ch2:
      with st.container(border=True):
        render_html(
            '<div class="section-header">Cost Breakdown (ကုန်ကျစရိတ်'
            " အချိုးအစားခွဲခြမ်းစိတ်ဖြာမှု)</div>"
        )
        if tot_cost > 0:
          cost_df = pd.DataFrame({
              "Category": [
                  "Diesel Cost",
                  "Driver Pay & Comm.",
                  "Maint. & Vouchers",
              ],
              "Amount": [tot_diesel, tot_driver, tot_maint],
          })
          fig_pie = px.pie(
              cost_df,
              names="Category",
              values="Amount",
              hole=0.62,
              color_discrete_sequence=["#F59E0B", "#3B82F6", "#EF4444"],
          )
          fig_pie.update_traces(textposition="inside", textinfo="percent")
          fig_pie.update_layout(
              height=310,
              margin=dict(l=10, r=10, t=10, b=10),
              paper_bgcolor="rgba(0,0,0,0)",
              legend=dict(
                  orientation="h",
                  yanchor="bottom",
                  y=-0.15,
                  xanchor="center",
                  x=0.5,
              ),
              annotations=[
                  dict(
                      text=f"<b>{tot_cost:,.0f} MMK</b><br><span style='font-size:11px;color:#64748B;'>Total Cost</span>",
                      x=0.5,
                      y=0.5,
                      font_size=13,
                      showarrow=False,
                  )
              ],
          )
          st.plotly_chart(fig_pie, use_container_width=True)
        else:
          st.info("ကုန်ကျစရိတ် အချက်အလက် မရှိသေးပါ။")

    fm_rows_html = ""
    for _, r in df_sum.iterrows():
      m_pct_str = f"{r['Margin %']:.1f}%" if r["Gross Income"] > 0 else "-"
      net_cell_cls = "col-green" if r["Owner Net Balance"] > 0 else (
          "col-red" if r["Owner Net Balance"] < 0 else ""
      )
      fm_rows_html += (
          f"<tr>"
          f"<td class=\"center\">{int(r['Sr. No.'])}</td>"
          f"<td class=\"left\" style=\"font-weight:700;\">{esc_html(r['Vehicle No.'])}</td>"
          f"<td class=\"left\">{esc_html(r['Vehicle Type'] or '-')}</td>"
          f"<td class=\"left\">{esc_html(r['Driver'] or '-')}</td>"
          f"<td class=\"center\">{int(r['Trips'])}</td>"
          f"<td class=\"{'col-blue' if r['Gross Income']>0 else ''}\">{fmt_acc(r['Gross Income'])}</td>"
          f"<td class=\"{'col-amber' if r['Diesel Cost']>0 else ''}\">{fmt_neg_acc(r['Diesel Cost'])}</td>"
          f"<td class=\"{'col-slate' if r['Driver Net Pay']>0 else ''}\">{fmt_neg_acc(r['Driver Net Pay'])}</td>"
          f"<td class=\"{'col-red' if r['Maint. & Vouchers']>0 else ''}\">{fmt_neg_acc(r['Maint. & Vouchers'])}</td>"
          f"<td style=\"font-weight:600;\">{fmt_neg_acc(r['Total Operating Cost'])}</td>"
          f"<td class=\"{net_cell_cls}\">{fmt_acc(r['Owner Net Balance'])}</td>"
          f"<td class=\"center\" style=\"font-weight:600;\">{m_pct_str}</td>"
          f"</tr>"
      )

    render_html(
        f"""
        <div class="section-box" style="margin-top:8px;">
            <div class="section-header" style="margin-bottom:4px; border-bottom:none; padding-bottom:0;">
                Fleet Summary Matrix — Monthly Statement (Accounting P&amp;L Format)
            </div>
            <div style="font-size:0.78rem; color:#64748B; margin-bottom:12px;">
                ယာဉ်အားလုံး လစဉ်စာရင်းချုပ်ဇယား
            </div>
            <div class="exec-table-wrap">
                <table class="exec-table">
                    <thead>
                        <tr>
                            <th class="center">Sr.</th>
                            <th class="left">Vehicle No.</th>
                            <th class="left">Vehicle Type</th>
                            <th class="left">Driver</th>
                            <th class="center">Trips</th>
                            <th>Gross Income (MMK)</th>
                            <th>(-) Diesel Cost (MMK)</th>
                            <th>(-) Driver Net Pay (MMK)</th>
                            <th>(-) Maint. &amp; Vouchers (MMK)</th>
                            <th>Total Operating Cost</th>
                            <th>Owner Net Balance (MMK)</th>
                            <th class="center">Margin %</th>
                        </tr>
                    </thead>
                    <tbody>
                        {fm_rows_html}
                    </tbody>
                    <tfoot>
                        <tr>
                            <td colspan="4" class="left">Total Fleet ({len(df_sum)} Vehicles)</td>
                            <td class="center">{tot_trips:,}</td>
                            <td class="col-blue">{fmt_acc(tot_gross)}</td>
                            <td class="col-amber">{fmt_neg_acc(tot_diesel)}</td>
                            <td class="col-slate">{fmt_neg_acc(tot_driver)}</td>
                            <td class="col-red">{fmt_neg_acc(tot_maint)}</td>
                            <td>{fmt_neg_acc(tot_cost)}</td>
                            <td class="col-green">{fmt_acc(tot_net)}</td>
                            <td class="center">{overall_margin:.1f}%</td>
                        </tr>
                    </tfoot>
                </table>
            </div>
        </div>
        """
    )


# =========================================================
# PAGE 2: DAILY OPERATIONS (Standard Tables + CRUD Buttons)
# =========================================================
elif nav_page == "Daily Operations":
  sal_setting = load_salary_setting(
      month_year, selected_vehicle, default_driver, default_owner, default_sal
  )

  render_html(
      f"""
    <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:14px 20px; margin-bottom:14px; box-shadow:0 2px 6px rgba(15,23,42,0.04);">
        <div style="display:flex; align-items:center; gap:14px;">
            <div style="background:linear-gradient(135deg, #2563EB, #1D4ED8); width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#FFFFFF; box-shadow:0 4px 10px rgba(37,99,235,0.25);">
                <svg xmlns="http://www.w3.org/2000/svg" width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/>
                    <path d="M15 18H9"/>
                    <path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/>
                    <circle cx="17" cy="18" r="2"/>
                    <circle cx="7" cy="18" r="2"/>
                </svg>
            </div>
            <div>
                <div style="font-size:1.3rem; font-weight:800; color:#0F172A; line-height:1.2;">Daily Operations</div>
                <div style="font-size:0.8rem; color:#64748B; margin-top:2px;">Billing Period: <b style="color:#334155;">{month_year}</b></div>
            </div>
        </div>
        <div style="display:flex; align-items:center; gap:10px;">
            <span style="background:#EFF6FF; color:#1D4ED8; border:1px solid #BFDBFE; padding:6px 14px; border-radius:8px; font-weight:700; font-size:0.95rem; letter-spacing:0.03em;">
                {esc_html(selected_vehicle)}
            </span>
        </div>
    </div>
    """
  )

  db_trips_raw = load_trips_df(month_year, selected_vehicle).drop(
      columns=["Month/Year", "Vehicle No.", "Driver Name"], errors="ignore"
  )
  db_exp_raw = load_expenses_df(month_year, selected_vehicle).drop(
      columns=["Month/Year", "Vehicle No."], errors="ignore"
  )

  with st.container(border=True):
    m_c1, m_c2, m_c3, m_c4 = st.columns([1.2, 1.2, 1.2, 1])
    with m_c1:
      owner_input = st.text_input(
          "Owner Name",
          value=sal_setting["Owner Name"],
          key=f"own_{selected_vehicle}_{month_year}",
          disabled=not is_admin,
      )
    with m_c2:
      driver_input = st.text_input(
          "Driver Name",
          value=sal_setting["Driver Name"],
          key=f"drv_{selected_vehicle}_{month_year}",
          disabled=not is_admin,
      )
    with m_c3:
      b_sal_in = st.number_input(
          "Driver Basic Salary (MMK)",
          min_value=0,
          value=int(sal_setting["Basic Salary"]),
          step=10000,
          key=f"bs_{selected_vehicle}_{month_year}",
          disabled=not is_admin,
      )
    with m_c4:
      d_ded_in = st.number_input(
          "Deductions / Fines",
          min_value=0,
          value=int(sal_setting["Deductions"]),
          step=10000,
          key=f"dd_{selected_vehicle}_{month_year}",
      )

  if (
      owner_input != sal_setting["Owner Name"]
      or driver_input != sal_setting["Driver Name"]
      or int(b_sal_in) != int(sal_setting["Basic Salary"])
      or int(d_ded_in) != int(sal_setting["Deductions"])
  ):
    save_salary_setting(
        month_year,
        selected_vehicle,
        driver_input,
        owner_input,
        b_sal_in,
        d_ded_in,
    )
    st.rerun()

  # ---------------------------------------------------------
  # 1. DAILY TRIP LOG (Read-Only Standard Table)
  # ---------------------------------------------------------
  t_log_df = filter_entry_trips(db_trips_raw)
  t_cnt_tot = int((t_log_df["Status"] == "Trip").sum()) if not t_log_df.empty else 0
  t_base_tot = float(t_log_df["Base Rate"].sum()) if not t_log_df.empty else 0.0
  t_fuel_tot = float(t_log_df["Fuel Extra"].sum()) if not t_log_df.empty else 0.0
  t_emp_tot = float(t_log_df["Empty"].sum()) if not t_log_df.empty else 0.0
  t_empn_tot = float(t_log_df["Empty Night"].sum()) if not t_log_df.empty else 0.0
  t_no_tot = float(t_log_df["Night Over"].sum()) if not t_log_df.empty else 0.0
  t_do_tot = float(t_log_df["Day Over"].sum()) if not t_log_df.empty else 0.0
  t_gross_tot = t_base_tot + t_fuel_tot + t_emp_tot + t_empn_tot + t_no_tot + t_do_tot
  t_dsl_tot = float(t_log_df["Diesel"].sum()) if not t_log_df.empty else 0.0
  t_comm_tot = float(t_log_df["Driver Comm."].sum()) if not t_log_df.empty else 0.0
  t_net_tot = t_gross_tot - t_dsl_tot

  log_rows_html = ""
  if t_log_df.empty:
    log_rows_html = (
        '<tr><td colspan="15" class="center" style="padding:18px; color:#64748B;">'
        "ယခုလအတွက် ခရီးစဉ်မှတ်တမ်း မရှိသေးပါ။ (အောက်ပါ ➕ Add Trip ခလုတ်မှ ထည့်သွင်းနိုင်ပါသည်)</td></tr>"
    )
  else:
    for idx, r in t_log_df.iterrows():
      st_val = safe_str(r.get("Status"), "Trip")
      pill_cls = (
          "trip-pill" if st_val == "Trip"
          else ("maint-pill" if st_val == "Maintenance" else "off-pill")
      )
      dt_val = r.get("Date")
      dt_str = dt_val.strftime("%d-%m-%Y") if hasattr(dt_val, "strftime") else str(dt_val or "")
      b_v = float(r.get("Base Rate", 0) or 0)
      f_v = float(r.get("Fuel Extra", 0) or 0)
      e_v = float(r.get("Empty", 0) or 0)
      en_v = float(r.get("Empty Night", 0) or 0)
      no_v = float(r.get("Night Over", 0) or 0)
      do_v = float(r.get("Day Over", 0) or 0)
      g_v = b_v + f_v + e_v + en_v + no_v + do_v
      d_v = float(r.get("Diesel", 0) or 0)
      n_v = g_v - d_v
      c_v = float(r.get("Driver Comm.", 0) or 0)

      log_rows_html += (
          f"<tr>"
          f'<td class="center">{idx + 1}</td>'
          f'<td class="center">{esc_html(dt_str)}</td>'
          f'<td class="center"><span class="{pill_cls}">{esc_html(st_val)}</span></td>'
          f'<td class="left">{esc_html(r.get("Route (Warehouse)") or "-")}</td>'
          f"<td>{fmt_acc(b_v)}</td>"
          f"<td>{fmt_acc(f_v)}</td>"
          f"<td>{fmt_acc(e_v)}</td>"
          f"<td>{fmt_acc(en_v)}</td>"
          f"<td>{fmt_acc(no_v)}</td>"
          f"<td>{fmt_acc(do_v)}</td>"
          f'<td class="col-blue">{fmt_acc(g_v)}</td>'
          f'<td class="{"col-red" if d_v > 0 else ""}">{fmt_neg_acc(d_v)}</td>'
          f'<td class="{"col-green" if n_v >= 0 else "col-red"}">{fmt_acc(n_v)}</td>'
          f"<td>{fmt_acc(c_v)}</td>"
          f'<td class="left">{esc_html(r.get("Remark") or "-")}</td>'
          f"</tr>"
      )

  quick_xlsx_bytes = build_fleet_workbook_from_db(
      month_year, target_veh=selected_vehicle, include_trip_sheets=True, include_payslips=False
  )
  m_clean_op = month_year.replace("/", "-")
  with st.container(border=True):
    hdr_l, hdr_r1, hdr_r2 = st.columns([3.2, 0.9, 0.9], vertical_alignment="center")
    with hdr_l:
      render_html(
          f"""
          <div style="display:flex; align-items:center; gap:10px;">
              <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#2563EB" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                  <rect x="3" y="4" width="18" height="18" rx="2" ry="2"/>
                  <line x1="16" y1="2" x2="16" y2="6"/>
                  <line x1="8" y1="2" x2="8" y2="6"/>
                  <line x1="3" y1="10" x2="21" y2="10"/>
              </svg>
              <span style="font-size:1.08rem; font-weight:800; color:#0F172A;">နေ့စဉ် ခရီးစဉ်မှတ်တမ်းဇယား (Daily Trip Log)</span>
              <span style="font-size:0.80rem; color:#64748B; font-weight:600; margin-left:6px;">{t_cnt_tot} Trips recorded</span>
          </div>
          """
      )
    with hdr_r1:
      st.download_button(
          "Export Excel",
          data=quick_xlsx_bytes,
          file_name=f"{selected_vehicle}_{m_clean_op}_Trip_Log.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          use_container_width=True,
          key="btn_op_export_xlsx",
      )
    with hdr_r2:
      if st.button("Print PDF", use_container_width=True, key="btn_op_print_pdf"):
        st.session_state["nav_page"] = "Reports & Export"
        st.rerun()

    render_html(
        f"""
        <div class="exec-table-wrap" style="margin-top:8px;">
            <table class="exec-table">
                <thead>
                    <tr>
                        <th class="center">No.</th>
                        <th class="center">Date</th>
                        <th class="center">Status</th>
                        <th class="left">Route (Warehouse)</th>
                        <th>Base Rate</th>
                        <th>Fuel Extra</th>
                        <th>Empty</th>
                        <th>Empty Night</th>
                        <th>Night Over</th>
                        <th>Day Over</th>
                        <th>Gross Total</th>
                        <th>Diesel</th>
                        <th>Net Balance</th>
                        <th>Driver Comm.</th>
                        <th class="left">Remark</th>
                    </tr>
                </thead>
                <tbody>
                    {log_rows_html}
                </tbody>
                <tfoot>
                    <tr>
                        <td class="center">{t_cnt_tot}</td>
                        <td colspan="3" class="left">TOTAL (MMK)</td>
                        <td>{fmt_acc(t_base_tot)}</td>
                        <td>{fmt_acc(t_fuel_tot)}</td>
                        <td>{fmt_acc(t_emp_tot)}</td>
                        <td>{fmt_acc(t_empn_tot)}</td>
                        <td>{fmt_acc(t_no_tot)}</td>
                        <td>{fmt_acc(t_do_tot)}</td>
                        <td class="col-blue">{fmt_acc(t_gross_tot)}</td>
                        <td class="col-red">{fmt_neg_acc(t_dsl_tot)}</td>
                        <td class="col-green">{fmt_acc(t_net_tot)}</td>
                        <td>{fmt_acc(t_comm_tot)}</td>
                        <td class="left">-</td>
                    </tr>
                </tfoot>
            </table>
        </div>
        """
    )

  # --- TRIP CRUD CONTROL PANEL ---
  with st.container(border=True):
    trip_action = st.radio(
        "Trip Action",
        options=["➕ Add Trip", "✏️ Edit / Update Trip", "🗑️ Delete Trip"],
        horizontal=True,
        key=f"trip_crud_mode_{selected_vehicle}_{month_year}",
        label_visibility="collapsed",
    )

    if trip_action == "➕ Add Trip":
      route_options = ["Custom Route (ကိုယ်တိုင်ရိုက်ထည့်ရန်)"] + routes_df["Route Name"].tolist()
      sel_route_preset = st.selectbox("Select Warehouse Route Preset", options=route_options, key="add_t_preset")

      preset_base, preset_fuel, preset_comm = 0, 0, 0
      preset_route_text = ""
      if sel_route_preset != "Custom Route (ကိုယ်တိုင်ရိုက်ထည့်ရန်)":
        r_match = routes_df[routes_df["Route Name"] == sel_route_preset].iloc[0]
        preset_base = int(r_match["Base Rate"])
        preset_fuel = int(r_match["Fuel Extra"])
        preset_comm = int(r_match["Driver Comm."])
        preset_route_text = sel_route_preset

      with st.form("quick_trip_form", clear_on_submit=True):
        qc1, qc2, qc3, qc4 = st.columns([1, 1, 2, 1])
        q_date = qc1.date_input("Date", value=date.today())
        q_status = qc2.selectbox("Status", options=["Trip", "Maintenance", "Off/Leave"])
        q_route = qc3.text_input("Route (Warehouse)", value=preset_route_text)
        q_diesel = qc4.number_input("Diesel (MMK)", min_value=0, step=5000, value=0)

        qf1, qf2, qf3, qf4, qf5, qf6 = st.columns(6)
        q_base = qf1.number_input("Base Rate", min_value=0, step=5000, value=preset_base)
        q_fuel = qf2.number_input("Fuel Extra", min_value=0, step=5000, value=preset_fuel)
        q_emp = qf3.number_input("Empty", min_value=0, step=5000, value=0)
        q_emp_n = qf4.number_input("Empty Night", min_value=0, step=5000, value=0)
        q_night = qf5.number_input("Night Over", min_value=0, step=5000, value=0)
        q_day = qf6.number_input("Day Over", min_value=0, step=5000, value=0)

        qb1, qb2 = st.columns([1, 3])
        q_comm = qb1.number_input("Driver Comm.", min_value=0, step=5000, value=preset_comm)
        q_rem = qb2.text_input("Remark", placeholder="ဥပမာ - ညအိပ်စောင့်၊ ဂိတ်ကြေး...")

        render_html('<div class="btn-emerald-marker"></div>')
        if st.form_submit_button("💾 Save New Trip", use_container_width=True):
          insert_single_trip(
              month_year,
              selected_vehicle,
              driver_input,
              {
                  "Date": q_date,
                  "Status": q_status,
                  "Route (Warehouse)": q_route,
                  "Base Rate": q_base,
                  "Fuel Extra": q_fuel,
                  "Empty": q_emp,
                  "Empty Night": q_emp_n,
                  "Night Over": q_night,
                  "Day Over": q_day,
                  "Diesel": q_diesel,
                  "Driver Comm.": q_comm,
                  "Remark": q_rem,
              },
              actor=current_user,
          )
          st.toast("ခရီးစဉ်အသစ်ကို Cloud ထဲသို့ သိမ်းဆည်းပြီးပါပြီ!")
          st.rerun()

    elif trip_action == "✏️ Edit / Update Trip":
      if t_log_df.empty:
        st.info("ပြင်ဆင်ရန် ခရီးစဉ်မှတ်တမ်း မရှိသေးပါ။")
      else:
        t_labels = [
            f"#{i+1} | {r['Date'].strftime('%d-%m-%Y') if hasattr(r['Date'], 'strftime') else r['Date']} | {safe_str(r['Route (Warehouse)'], '-')} | Base: {float(r['Base Rate']):,.0f}"
            for i, r in t_log_df.iterrows()
        ]
        sel_t_idx = st.selectbox(
            "ပြင်ဆင်လိုသော ခရီးစဉ်ကို ရွေးပါ",
            options=range(len(t_labels)),
            format_func=lambda i: t_labels[i],
            key=f"sel_t_edit_{selected_vehicle}_{month_year}",
        )
        tr = t_log_df.iloc[sel_t_idx]
        st_opts = ["Trip", "Maintenance", "Off/Leave"]
        cur_st = safe_str(tr.get("Status"), "Trip")
        st_idx = st_opts.index(cur_st) if cur_st in st_opts else 0

        with st.form("form_edit_trip"):
          ec1, ec2, ec3, ec4 = st.columns([1, 1, 2, 1])
          e_date = ec1.date_input("Date", value=tr.get("Date") or date.today())
          e_status = ec2.selectbox("Status", options=st_opts, index=st_idx)
          e_route = ec3.text_input("Route (Warehouse)", value=safe_str(tr.get("Route (Warehouse)")))
          e_diesel = ec4.number_input("Diesel (MMK)", min_value=0, step=5000, value=int(float(tr.get("Diesel", 0) or 0)))

          ef1, ef2, ef3, ef4, ef5, ef6 = st.columns(6)
          e_base = ef1.number_input("Base Rate", min_value=0, step=5000, value=int(float(tr.get("Base Rate", 0) or 0)))
          e_fuel = ef2.number_input("Fuel Extra", min_value=0, step=5000, value=int(float(tr.get("Fuel Extra", 0) or 0)))
          e_emp = ef3.number_input("Empty", min_value=0, step=5000, value=int(float(tr.get("Empty", 0) or 0)))
          e_emp_n = ef4.number_input("Empty Night", min_value=0, step=5000, value=int(float(tr.get("Empty Night", 0) or 0)))
          e_night = ef5.number_input("Night Over", min_value=0, step=5000, value=int(float(tr.get("Night Over", 0) or 0)))
          e_day = ef6.number_input("Day Over", min_value=0, step=5000, value=int(float(tr.get("Day Over", 0) or 0)))

          eb1, eb2 = st.columns([1, 3])
          e_comm = eb1.number_input("Driver Comm.", min_value=0, step=5000, value=int(float(tr.get("Driver Comm.", 0) or 0)))
          e_rem = eb2.text_input("Remark", value=safe_str(tr.get("Remark")))

          render_html('<div class="btn-royal-marker"></div>')
          if st.form_submit_button("🔄 Update Trip", use_container_width=True):
            updated_t = t_log_df.copy()
            updated_t.at[sel_t_idx, "Date"] = e_date
            updated_t.at[sel_t_idx, "Status"] = e_status
            updated_t.at[sel_t_idx, "Route (Warehouse)"] = e_route
            updated_t.at[sel_t_idx, "Base Rate"] = float(e_base)
            updated_t.at[sel_t_idx, "Fuel Extra"] = float(e_fuel)
            updated_t.at[sel_t_idx, "Empty"] = float(e_emp)
            updated_t.at[sel_t_idx, "Empty Night"] = float(e_emp_n)
            updated_t.at[sel_t_idx, "Night Over"] = float(e_night)
            updated_t.at[sel_t_idx, "Day Over"] = float(e_day)
            updated_t.at[sel_t_idx, "Diesel"] = float(e_diesel)
            updated_t.at[sel_t_idx, "Driver Comm."] = float(e_comm)
            updated_t.at[sel_t_idx, "Remark"] = e_rem
            save_trips_for_vehicle_month(month_year, selected_vehicle, driver_input, updated_t, actor=current_user)
            st.toast(f"ခရီးစဉ် #{sel_t_idx+1} ကို Update လုပ်ပြီးပါပြီ!")
            st.rerun()

    else:
      if t_log_df.empty:
        st.info("ဖျက်ရန် ခရီးစဉ်မှတ်တမ်း မရှိသေးပါ။")
      else:
        t_labels = [
            f"#{i+1} | {r['Date'].strftime('%d-%m-%Y') if hasattr(r['Date'], 'strftime') else r['Date']} | {safe_str(r['Route (Warehouse)'], '-')} | Base: {float(r['Base Rate']):,.0f}"
            for i, r in t_log_df.iterrows()
        ]
        sel_t_del = st.selectbox(
            "ဖျက်လိုသော ခရီးစဉ်ကို ရွေးပါ",
            options=range(len(t_labels)),
            format_func=lambda i: t_labels[i],
            key=f"sel_t_del_{selected_vehicle}_{month_year}",
        )
        confirm_t_del = st.checkbox(
            f"⚠️ ခရီးစဉ် #{sel_t_del+1} ကို အပြီးအပိုင် ဖျက်ရန် သေချာပါသည်",
            key="chk_t_del_confirm",
        )
        with st.form("form_del_trip"):
          render_html('<div class="btn-danger-marker"></div>')
          if st.form_submit_button("🗑️ Confirm Delete Trip", use_container_width=True):
            if not confirm_t_del:
              st.warning("ကျေးဇူးပြု၍ အတည်ပြု အမှန်ခြစ်ကို အရင်ခြစ်ပေးပါ။")
            else:
              updated_t = t_log_df.drop(index=sel_t_del).reset_index(drop=True)
              save_trips_for_vehicle_month(month_year, selected_vehicle, driver_input, updated_t, actor=current_user)
              st.toast(f"ခရီးစဉ် #{sel_t_del+1} ကို ဖျက်ပြီးပါပြီ!")
              st.rerun()

  # ---------------------------------------------------------
  # 2. MAINTENANCE & VOUCHERS + MONTHLY STATEMENT
  # ---------------------------------------------------------
  e_calc = filter_entry_expenses(db_exp_raw)
  e_cnt_tot = len(e_calc)
  e_amt_tot = float(e_calc["Amount"].sum()) if not e_calc.empty else 0.0
  tot_drv = t_comm_tot + b_sal_in - d_ded_in
  own_net = t_net_tot - tot_drv - e_amt_tot

  exp_rows_html = ""
  if e_calc.empty:
    exp_rows_html = (
        '<tr><td colspan="6" class="center" style="padding:16px; color:#64748B;">'
        "ကားပြင်စရိတ် မှတ်တမ်း မရှိသေးပါ။</td></tr>"
    )
  else:
    for idx, r in e_calc.iterrows():
      dt_val = r.get("Date")
      dt_str = dt_val.strftime("%d-%m-%Y") if hasattr(dt_val, "strftime") else str(dt_val or "")
      amt = float(r.get("Amount", 0) or 0)
      exp_rows_html += (
          f"<tr>"
          f'<td class="center">{idx + 1}</td>'
          f'<td class="center">{esc_html(dt_str)}</td>'
          f'<td class="center"><span class="maint-pill">{esc_html(r.get("Category"))}</span></td>'
          f'<td class="left">{esc_html(r.get("Description") or "-")}</td>'
          f'<td class="center">{esc_html(r.get("Voucher No.") or "-")}</td>'
          f'<td class="col-red">{fmt_neg_acc(amt)}</td>'
          f"</tr>"
      )

  col_exp, col_fin = st.columns([1.45, 1])
  with col_exp:
    with st.container(border=True):
      render_html(
          """
          <div class="section-header">
              <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#D97706" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                  <path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>
              </svg>
              ကားပြင်စရိတ်နှင့် ဘောက်ချာများ (Maintenance & Vouchers)
          </div>
          """
      )
      render_html(
          f"""
          <div class="exec-table-wrap" style="margin-bottom:12px;">
              <table class="exec-table">
                  <thead>
                      <tr>
                          <th class="center">No.</th>
                          <th class="center">Date</th>
                          <th class="center">Category</th>
                          <th class="left">Description</th>
                          <th class="center">Voucher No.</th>
                          <th>Amount (MMK)</th>
                      </tr>
                  </thead>
                  <tbody>
                      {exp_rows_html}
                  </tbody>
                  <tfoot>
                      <tr>
                          <td class="center">{e_cnt_tot}</td>
                          <td colspan="4" class="left">TOTAL MAINTENANCE &amp; OTHER EXPENSES (MMK)</td>
                          <td class="col-red">{fmt_neg_acc(e_amt_tot)}</td>
                      </tr>
                  </tfoot>
              </table>
          </div>
          """
      )

      # --- EXPENSE CRUD CONTROL PANEL ---
      cat_list = ["Repair/Service", "Spare Parts/Tyre", "YCDC/Gate Fee", "Other Expense"]
      exp_action = st.radio(
          "Expense Action",
          options=["➕ Add Expense", "✏️ Edit Expense", "🗑️ Delete Expense"],
          horizontal=True,
          key=f"exp_crud_mode_{selected_vehicle}_{month_year}",
          label_visibility="collapsed",
      )

      if exp_action == "➕ Add Expense":
        ep_opts = ["Custom Expense (ကိုယ်တိုင်ရိုက်ထည့်ရန်)"] + exp_presets_df["Preset Name"].tolist()
        sel_ep = st.selectbox("Select Expense Preset", options=ep_opts, key="add_e_preset")
        p_cat, p_desc, p_amt = "Repair/Service", "", 0
        if sel_ep != "Custom Expense (ကိုယ်တိုင်ရိုက်ထည့်ရန်)":
          em = exp_presets_df[exp_presets_df["Preset Name"] == sel_ep].iloc[0]
          p_cat, p_desc, p_amt = str(em["Category"]), str(em["Description"]), int(em["Default Amount"])
        c_idx = cat_list.index(p_cat) if p_cat in cat_list else 0

        with st.form("quick_expense_form", clear_on_submit=True):
          ec1, ec2, ec3 = st.columns([1, 1.2, 2])
          e_date = ec1.date_input("Date", value=date.today())
          e_cat = ec2.selectbox("Category", options=cat_list, index=c_idx)
          e_desc = ec3.text_input("Description", value=p_desc)
          eb1, eb2 = st.columns([1, 1])
          e_vouch = eb1.text_input("Voucher No.", placeholder="ဥပမာ - V-001")
          e_amt = eb2.number_input("Amount (MMK)", min_value=0, step=1000, value=p_amt)

          render_html('<div class="btn-emerald-marker"></div>')
          if st.form_submit_button("💾 Save New Expense", use_container_width=True):
            insert_single_expense(
                month_year,
                selected_vehicle,
                {
                    "Date": e_date,
                    "Category": e_cat,
                    "Description": e_desc,
                    "Voucher No.": e_vouch,
                    "Amount": e_amt,
                },
                actor=current_user,
            )
            st.toast("ကားပြင်စရိတ်အသစ်ကို သိမ်းဆည်းပြီးပါပြီ!")
            st.rerun()

      elif exp_action == "✏️ Edit Expense":
        if e_calc.empty:
          st.info("ပြင်ဆင်ရန် ကားပြင်စရိတ် မှတ်တမ်း မရှိသေးပါ။")
        else:
          e_labels = [
              f"#{i+1} | {r['Date'].strftime('%d-%m-%Y') if hasattr(r['Date'], 'strftime') else r['Date']} | {safe_str(r['Description'], '-')} | {float(r['Amount']):,.0f}"
              for i, r in e_calc.iterrows()
          ]
          sel_e_idx = st.selectbox(
              "ပြင်ဆင်လိုသော ဘောက်ချာကို ရွေးပါ",
              options=range(len(e_labels)),
              format_func=lambda i: e_labels[i],
              key=f"sel_e_edit_{selected_vehicle}_{month_year}",
          )
          er = e_calc.iloc[sel_e_idx]
          cur_cat = safe_str(er.get("Category"), "Repair/Service")
          c_idx = cat_list.index(cur_cat) if cur_cat in cat_list else 0

          with st.form("form_edit_expense"):
            ec1, ec2, ec3 = st.columns([1, 1.2, 2])
            ed_date = ec1.date_input("Date", value=er.get("Date") or date.today())
            ed_cat = ec2.selectbox("Category", options=cat_list, index=c_idx)
            ed_desc = ec3.text_input("Description", value=safe_str(er.get("Description")))
            eb1, eb2 = st.columns([1, 1])
            ed_vouch = eb1.text_input("Voucher No.", value=safe_str(er.get("Voucher No.")))
            ed_amt = eb2.number_input("Amount (MMK)", min_value=0, step=1000, value=int(float(er.get("Amount", 0) or 0)))

            render_html('<div class="btn-royal-marker"></div>')
            if st.form_submit_button("🔄 Update Expense", use_container_width=True):
              updated_e = e_calc.copy()
              updated_e.at[sel_e_idx, "Date"] = ed_date
              updated_e.at[sel_e_idx, "Category"] = ed_cat
              updated_e.at[sel_e_idx, "Description"] = ed_desc
              updated_e.at[sel_e_idx, "Voucher No."] = ed_vouch
              updated_e.at[sel_e_idx, "Amount"] = float(ed_amt)
              save_expenses_for_vehicle_month(month_year, selected_vehicle, updated_e, actor=current_user)
              st.toast(f"ဘောက်ချာ #{sel_e_idx+1} ကို Update လုပ်ပြီးပါပြီ!")
              st.rerun()

      else:
        if e_calc.empty:
          st.info("ဖျက်ရန် ကားပြင်စရိတ် မှတ်တမ်း မရှိသေးပါ။")
        else:
          e_labels = [
              f"#{i+1} | {r['Date'].strftime('%d-%m-%Y') if hasattr(r['Date'], 'strftime') else r['Date']} | {safe_str(r['Description'], '-')} | {float(r['Amount']):,.0f}"
              for i, r in e_calc.iterrows()
          ]
          sel_e_del = st.selectbox(
              "ဖျက်လိုသော ဘောက်ချာကို ရွေးပါ",
              options=range(len(e_labels)),
              format_func=lambda i: e_labels[i],
              key=f"sel_e_del_{selected_vehicle}_{month_year}",
          )
          confirm_e_del = st.checkbox(
              f"⚠️ ဘောက်ချာ #{sel_e_del+1} ကို ဖျက်ရန် သေချာပါသည်",
              key="chk_e_del_confirm",
          )
          with st.form("form_del_expense"):
            render_html('<div class="btn-danger-marker"></div>')
            if st.form_submit_button("🗑️ Confirm Delete Expense", use_container_width=True):
              if not confirm_e_del:
                st.warning("ကျေးဇူးပြု၍ အတည်ပြု အမှန်ခြစ်ကို အရင်ခြစ်ပေးပါ။")
              else:
                updated_e = e_calc.drop(index=sel_e_del).reset_index(drop=True)
                save_expenses_for_vehicle_month(month_year, selected_vehicle, updated_e, actor=current_user)
                st.toast(f"ဘောက်ချာ #{sel_e_del+1} ကို ဖျက်ပြီးပါပြီ!")
                st.rerun()

  with col_fin:
    render_html(
        f"""
        <div class="section-box">
            <div class="section-header">
                <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#059669" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10"/>
                    <path d="m9 12 2 2 4-4"/>
                </svg>
                Monthly Statement — {esc_html(selected_vehicle)}
            </div>
            <table style="width:100%; border-collapse:collapse; font-size:0.92rem;">
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">Total Completed Trips</td>
                    <td style="padding:7px 0; text-align:right; font-weight:600;">{t_cnt_tot} Trips</td>
                </tr>
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">1. Gross Trip Income</td>
                    <td style="padding:7px 0; text-align:right; font-weight:600;">{t_gross_tot:,.0f} MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">2. (-) Total Diesel Cost</td>
                    <td style="padding:7px 0; text-align:right; color:#DC2626;">({t_dsl_tot:,.0f}) MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #E2E8F0; background:#F8FAFC;">
                    <td style="padding:7px 4px; font-weight:700;">3. Net Operating Balance</td>
                    <td style="padding:7px 4px; text-align:right; font-weight:700;">{t_net_tot:,.0f} MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">4. (-) Driver Net Pay (Comm + Sal - Ded)</td>
                    <td style="padding:7px 0; text-align:right; color:#DC2626;">({tot_drv:,.0f}) MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #E2E8F0;">
                    <td style="padding:7px 0; color:#475569;">5. (-) Maintenance & Vouchers</td>
                    <td style="padding:7px 0; text-align:right; color:#DC2626;">({e_amt_tot:,.0f}) MMK</td>
                </tr>
                <tr style="background:#ECFDF5;">
                    <td style="padding:11px 6px; font-weight:800; color:#15803D; font-size:0.98rem;">OWNER NET BALANCE</td>
                    <td style="padding:11px 6px; text-align:right; font-weight:800; color:#15803D; font-size:1.08rem;">{own_net:,.0f} MMK</td>
                </tr>
            </table>
        </div>
        """
    )


# =========================================================
# PAGE 3: FLEET & RATE MASTER (Standard Table + CRUD Buttons)
# =========================================================
elif nav_page == "Fleet & Rate Master" and is_admin:
  render_html(
      f"""
    <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:16px 22px; margin-bottom:18px; box-shadow:0 2px 6px rgba(15,23,42,0.03);">
        <div style="display:flex; align-items:center; gap:14px;">
            <div style="background:linear-gradient(135deg, #2563EB, #1D4ED8); width:44px; height:44px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#FFFFFF; flex-shrink:0; box-shadow:0 4px 10px rgba(37,99,235,0.22);">
                <svg xmlns="http://www.w3.org/2000/svg" width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/>
                    <circle cx="12" cy="12" r="3"/>
                </svg>
            </div>
            <div>
                <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
                    <span style="font-size:1.3rem; font-weight:800; color:#0F172A; line-height:1.2;">Fleet & Rate Master Configuration</span>
                    <span style="background:#EFF6FF; color:#1D4ED8; border:1px solid #BFDBFE; padding:2px 10px; border-radius:999px; font-weight:700; font-size:0.78rem;">{month_year}</span>
                </div>
                <div style="font-size:0.84rem; color:#64748B; margin-top:4px;">
                    ယာဉ်စာရင်းနှင့် အခြေခံလစာ ပြင်ဆင်ပါက လက်ရှိရွေးထားသော Billing Month (<b style="color:#0F172A;">{month_year}</b>) အတွက်သာ Sync လုပ်ပေးပါမည် (အရင်လဟောင်းများ မပြောင်းလဲပါ)
                </div>
            </div>
        </div>
    </div>
    """
  )

  mk1, mk2, mk3 = st.columns(3, gap="medium")
  with mk1:
    render_html(
        f"""
        <div class="kpi-card" style="padding:16px 20px;">
            <div class="kpi-title" style="margin-bottom:4px;">Registered Vehicles</div>
            <div class="kpi-value" style="font-size:1.45rem;">{len(vehicles_df)} Vehicles</div>
            <div class="kpi-sub" style="color:#64748B; margin-top:3px;">Active in Fleet</div>
        </div>
        """
    )
  with mk2:
    render_html(
        f"""
        <div class="kpi-card" style="padding:16px 20px;">
            <div class="kpi-title" style="margin-bottom:4px;">Active Route Rates</div>
            <div class="kpi-value" style="font-size:1.45rem;">{len(routes_df)} Routes</div>
            <div class="kpi-sub" style="color:#64748B; margin-top:3px;">Warehouse presets</div>
        </div>
        """
    )
  with mk3:
    render_html(
        f"""
        <div class="kpi-card" style="padding:16px 20px;">
            <div class="kpi-title" style="margin-bottom:4px;">Expense Presets</div>
            <div class="kpi-value" style="font-size:1.45rem;">{len(exp_presets_df)} Presets</div>
            <div class="kpi-sub" style="color:#64748B; margin-top:3px;">Standard maintenance</div>
        </div>
        """
    )

  tab_veh, tab_routes, tab_exp = st.tabs([
      f"Vehicles & Salary ({len(vehicles_df)})",
      f"Warehouse Routes ({len(routes_df)})",
      f"Expense Presets ({len(exp_presets_df)})",
  ])

  # ---------------------------------------------------------
  # TAB 1: VEHICLES & SALARY
  # ---------------------------------------------------------
  with tab_veh:
    v_rows_html = ""
    total_basic_sal = 0
    if vehicles_df.empty:
      v_rows_html = (
          '<tr><td colspan="6" class="center" style="padding:16px; color:#64748B;">'
          "ယာဉ်စာရင်း မရှိသေးပါ။</td></tr>"
      )
    else:
      for idx, r in vehicles_df.iterrows():
        sal_val = int(r.get("Basic Salary", 0) or 0)
        total_basic_sal += sal_val
        v_rows_html += (
            f"<tr>"
            f'<td class="center">{idx + 1}</td>'
            f'<td class="left" style="font-weight:700;">{esc_html(r.get("Vehicle No."))}</td>'
            f'<td class="left">{esc_html(r.get("Vehicle Type") or "-")}</td>'
            f'<td class="left">{esc_html(r.get("Owner Name") or "-")}</td>'
            f'<td class="left">{esc_html(r.get("Default Driver") or "-")}</td>'
            f'<td class="col-blue">{sal_val:,.0f}</td>'
            f"</tr>"
        )

    render_html(
        f"""
        <div class="exec-table-wrap" style="margin-bottom:14px;">
            <table class="exec-table">
                <thead>
                    <tr>
                        <th class="center" style="width:60px;">Sr. No.</th>
                        <th class="left">Vehicle No.</th>
                        <th class="left">Vehicle Type</th>
                        <th class="left">Owner Name</th>
                        <th class="left">Default Driver</th>
                        <th>Basic Salary (MMK)</th>
                    </tr>
                </thead>
                <tbody>
                    {v_rows_html}
                </tbody>
                <tfoot>
                    <tr>
                        <td colspan="5" class="left">Total Vehicles: {len(vehicles_df)}</td>
                        <td class="col-blue">{total_basic_sal:,.0f}</td>
                    </tr>
                </tfoot>
            </table>
        </div>
        """
    )

    with st.container(border=True):
      v_action = st.radio(
          "Action",
          options=["➕ Add New Vehicle", "✏️ Edit / Update Salary", "🗑️ Delete Vehicle"],
          horizontal=True,
          key="veh_crud_action",
          label_visibility="collapsed",
      )

      if v_action == "➕ Add New Vehicle":
        with st.form("form_add_vehicle", clear_on_submit=True):
          c1, c2, c3 = st.columns(3)
          new_vno = c1.text_input("Vehicle No. *", placeholder="ဥပမာ - 7E-1234").strip()
          new_vtype = c2.text_input("Vehicle Type", value="Container Truck")
          new_owner = c3.text_input("Owner Name", value="KO YE")
          c4, c5 = st.columns(2)
          new_drv = c4.text_input("Default Driver", placeholder="ယာဉ်မောင်းအမည်")
          new_sal = c5.number_input("Basic Salary (MMK)", min_value=0, value=200000, step=10000)

          render_html('<div class="btn-emerald-marker"></div>')
          if st.form_submit_button("💾 Save New Vehicle", use_container_width=True):
            if not new_vno:
              st.error("Vehicle No. ထည့်သွင်းပေးပါ။")
            elif new_vno in vehicles_df["Vehicle No."].values:
              st.warning(f"{new_vno} သည် စာရင်းထဲတွင် ရှိပြီးသားဖြစ်ပါသည်။ Edit ကို အသုံးပြုပါ။")
            else:
              new_row = pd.DataFrame([{
                  "Vehicle No.": new_vno,
                  "Vehicle Type": new_vtype,
                  "Owner Name": new_owner,
                  "Default Driver": new_drv,
                  "Basic Salary": int(new_sal),
              }])
              updated_df = pd.concat([vehicles_df, new_row], ignore_index=True)
              save_vehicles_df(updated_df, active_month_year=month_year)
              st.toast(f"{new_vno} ကို အောင်မြင်စွာ ထည့်သွင်းပြီးပါပြီ!")
              st.rerun()

      elif v_action == "✏️ Edit / Update Salary":
        if vehicles_df.empty:
          st.info("ပြင်ဆင်ရန် ယာဉ်စာရင်း မရှိသေးပါ။")
        else:
          sel_v_edit = st.selectbox(
              "ပြင်ဆင်လိုသော ယာဉ်ကို ရွေးပါ (Select Vehicle)",
              options=vehicles_df["Vehicle No."].tolist(),
              key="sel_v_edit_box",
          )
          vr = vehicles_df[vehicles_df["Vehicle No."] == sel_v_edit].iloc[0]
          with st.form("form_edit_vehicle"):
            c1, c2, c3 = st.columns(3)
            c1.text_input("Vehicle No.", value=sel_v_edit, disabled=True)
            ed_vtype = c2.text_input("Vehicle Type", value=safe_str(vr.get("Vehicle Type")))
            ed_owner = c3.text_input("Owner Name", value=safe_str(vr.get("Owner Name")))
            c4, c5 = st.columns(2)
            ed_drv = c4.text_input("Default Driver", value=safe_str(vr.get("Default Driver")))
            ed_sal = c5.number_input(
                "Basic Salary (MMK)",
                min_value=0,
                value=int(vr.get("Basic Salary", 200000) or 0),
                step=10000,
            )

            render_html('<div class="btn-royal-marker"></div>')
            if st.form_submit_button(
                f"🔄 Update Vehicle & Sync ({month_year})", use_container_width=True
            ):
              updated_df = vehicles_df.copy()
              mask = updated_df["Vehicle No."] == sel_v_edit
              updated_df.loc[mask, "Vehicle Type"] = ed_vtype
              updated_df.loc[mask, "Owner Name"] = ed_owner
              updated_df.loc[mask, "Default Driver"] = ed_drv
              updated_df.loc[mask, "Basic Salary"] = int(ed_sal)
              save_vehicles_df(updated_df, active_month_year=month_year)
              st.toast(f"{sel_v_edit} အချက်အလက်နှင့် လစာကို Update လုပ်ပြီးပါပြီ!")
              st.rerun()

      else:
        if vehicles_df.empty:
          st.info("ဖျက်ရန် ယာဉ်စာရင်း မရှိသေးပါ။")
        else:
          sel_v_del = st.selectbox(
              "ဖျက်လိုသော ယာဉ်ကို ရွေးပါ (Select Vehicle to Delete)",
              options=vehicles_df["Vehicle No."].tolist(),
              key="sel_v_del_box",
          )
          confirm_v_del = st.checkbox(
              f"⚠️ {sel_v_del} ကို Master စာရင်းမှ ဖျက်ရန် သေချာပါသည်",
              key="chk_v_del_confirm",
          )
          with st.form("form_del_vehicle"):
            render_html('<div class="btn-danger-marker"></div>')
            if st.form_submit_button("🗑️ Confirm Delete Vehicle", use_container_width=True):
              if not confirm_v_del:
                st.warning("ကျေးဇူးပြု၍ အပေါ်က အတည်ပြု အမှန်ခြစ်ကို အရင်ခြစ်ပေးပါ။")
              else:
                updated_df = vehicles_df[vehicles_df["Vehicle No."] != sel_v_del].reset_index(drop=True)
                save_vehicles_df(updated_df)
                st.toast(f"{sel_v_del} ကို ဖျက်ပြီးပါပြီ!")
                st.rerun()

  # ---------------------------------------------------------
  # TAB 2: WAREHOUSE ROUTES
  # ---------------------------------------------------------
  with tab_routes:
    rt_rows_html = ""
    if routes_df.empty:
      rt_rows_html = (
          '<tr><td colspan="5" class="center" style="padding:16px; color:#64748B;">'
          "လမ်းကြောင်းစာရင်း မရှိသေးပါ။</td></tr>"
      )
    else:
      for idx, r in routes_df.iterrows():
        rt_rows_html += (
            f"<tr>"
            f'<td class="center">{idx + 1}</td>'
            f'<td class="left" style="font-weight:600;">{esc_html(r.get("Route Name"))}</td>'
            f'<td class="col-blue">{float(r.get("Base Rate", 0) or 0):,.0f}</td>'
            f'<td class="col-amber">{float(r.get("Fuel Extra", 0) or 0):,.0f}</td>'
            f'<td class="col-green">{float(r.get("Driver Comm.", 0) or 0):,.0f}</td>'
            f"</tr>"
        )

    render_html(
        f"""
        <div class="exec-table-wrap" style="margin-bottom:14px;">
            <table class="exec-table">
                <thead>
                    <tr>
                        <th class="center" style="width:60px;">Sr. No.</th>
                        <th class="left">Route Name (Warehouse)</th>
                        <th>Base Rate (MMK)</th>
                        <th>Fuel Extra (MMK)</th>
                        <th>Driver Comm. (MMK)</th>
                    </tr>
                </thead>
                <tbody>
                    {rt_rows_html}
                </tbody>
                <tfoot>
                    <tr>
                        <td colspan="5" class="left">Total Active Routes: {len(routes_df)}</td>
                    </tr>
                </tfoot>
            </table>
        </div>
        """
    )

    with st.container(border=True):
      r_action = st.radio(
          "Action",
          options=["➕ Add New Route", "✏️ Edit / Update Rate", "🗑️ Delete Route"],
          horizontal=True,
          key="route_crud_action",
          label_visibility="collapsed",
      )

      if r_action == "➕ Add New Route":
        with st.form("form_add_route", clear_on_submit=True):
          new_rname = st.text_input(
              "Route Name *", placeholder="ဥပမာ - Hlaing Tharyar -> Asia World Port"
          ).strip()
          c1, c2, c3 = st.columns(3)
          new_base = c1.number_input("Base Rate (MMK)", min_value=0, step=5000, value=0)
          new_fuel = c2.number_input("Fuel Extra (MMK)", min_value=0, step=5000, value=0)
          new_comm = c3.number_input("Driver Comm. (MMK)", min_value=0, step=1000, value=0)

          render_html('<div class="btn-emerald-marker"></div>')
          if st.form_submit_button("💾 Save New Route", use_container_width=True):
            if not new_rname:
              st.error("Route Name ထည့်သွင်းပေးပါ။")
            elif new_rname in routes_df["Route Name"].values:
              st.warning("ဒီလမ်းကြောင်း ရှိပြီးသားဖြစ်ပါသည်။ Edit ကို အသုံးပြုပါ။")
            else:
              new_row = pd.DataFrame([{
                  "Route Name": new_rname,
                  "Base Rate": float(new_base),
                  "Fuel Extra": float(new_fuel),
                  "Driver Comm.": float(new_comm),
              }])
              updated_df = pd.concat([routes_df, new_row], ignore_index=True)
              save_routes_df(updated_df)
              st.toast("လမ်းကြောင်းအသစ်ကို ထည့်သွင်းပြီးပါပြီ!")
              st.rerun()

      elif r_action == "✏️ Edit / Update Rate":
        if routes_df.empty:
          st.info("ပြင်ဆင်ရန် လမ်းကြောင်း မရှိသေးပါ။")
        else:
          sel_r_edit = st.selectbox(
              "ပြင်ဆင်လိုသော လမ်းကြောင်းကို ရွေးပါ",
              options=routes_df["Route Name"].tolist(),
              key="sel_r_edit_box",
          )
          rr = routes_df[routes_df["Route Name"] == sel_r_edit].iloc[0]
          with st.form("form_edit_route"):
            st.text_input("Route Name", value=sel_r_edit, disabled=True)
            c1, c2, c3 = st.columns(3)
            ed_base = c1.number_input(
                "Base Rate (MMK)", min_value=0, step=5000, value=int(rr.get("Base Rate", 0) or 0)
            )
            ed_fuel = c2.number_input(
                "Fuel Extra (MMK)", min_value=0, step=5000, value=int(rr.get("Fuel Extra", 0) or 0)
            )
            ed_comm = c3.number_input(
                "Driver Comm. (MMK)", min_value=0, step=1000, value=int(rr.get("Driver Comm.", 0) or 0)
            )

            render_html('<div class="btn-royal-marker"></div>')
            if st.form_submit_button("🔄 Update Route Rate", use_container_width=True):
              updated_df = routes_df.copy()
              mask = updated_df["Route Name"] == sel_r_edit
              updated_df.loc[mask, "Base Rate"] = float(ed_base)
              updated_df.loc[mask, "Fuel Extra"] = float(ed_fuel)
              updated_df.loc[mask, "Driver Comm."] = float(ed_comm)
              save_routes_df(updated_df)
              st.toast("လမ်းကြောင်းနှုန်းထား Update လုပ်ပြီးပါပြီ!")
              st.rerun()

      else:
        if routes_df.empty:
          st.info("ဖျက်ရန် လမ်းကြောင်း မရှိသေးပါ။")
        else:
          sel_r_del = st.selectbox(
              "ဖျက်လိုသော လမ်းကြောင်းကို ရွေးပါ",
              options=routes_df["Route Name"].tolist(),
              key="sel_r_del_box",
          )
          confirm_r_del = st.checkbox(
              f"⚠️ {sel_r_del} ကို ဖျက်ရန် သေချာပါသည်",
              key="chk_r_del_confirm",
          )
          with st.form("form_del_route"):
            render_html('<div class="btn-danger-marker"></div>')
            if st.form_submit_button("🗑️ Confirm Delete Route", use_container_width=True):
              if not confirm_r_del:
                st.warning("ကျေးဇူးပြု၍ အတည်ပြု အမှန်ခြစ်ကို အရင်ခြစ်ပေးပါ။")
              else:
                updated_df = routes_df[routes_df["Route Name"] != sel_r_del].reset_index(drop=True)
                save_routes_df(updated_df)
                st.toast("လမ်းကြောင်းကို ဖျက်ပြီးပါပြီ!")
                st.rerun()

  # ---------------------------------------------------------
  # TAB 3: EXPENSE PRESETS
  # ---------------------------------------------------------
  with tab_exp:
    ep_rows_html = ""
    if exp_presets_df.empty:
      ep_rows_html = (
          '<tr><td colspan="5" class="center" style="padding:16px; color:#64748B;">'
          "Expense Preset မရှိသေးပါ။</td></tr>"
      )
    else:
      for idx, r in exp_presets_df.iterrows():
        ep_rows_html += (
            f"<tr>"
            f'<td class="center">{idx + 1}</td>'
            f'<td class="left" style="font-weight:600;">{esc_html(r.get("Preset Name"))}</td>'
            f'<td class="center"><span class="maint-pill">{esc_html(r.get("Category"))}</span></td>'
            f'<td class="left">{esc_html(r.get("Description") or "-")}</td>'
            f'<td class="col-amber">{float(r.get("Default Amount", 0) or 0):,.0f}</td>'
            f"</tr>"
        )

    render_html(
        f"""
        <div class="exec-table-wrap" style="margin-bottom:14px;">
            <table class="exec-table">
                <thead>
                    <tr>
                        <th class="center" style="width:60px;">Sr. No.</th>
                        <th class="left">Preset Name</th>
                        <th class="center">Category</th>
                        <th class="left">Description</th>
                        <th>Default Amount (MMK)</th>
                    </tr>
                </thead>
                <tbody>
                    {ep_rows_html}
                </tbody>
                <tfoot>
                    <tr>
                        <td colspan="5" class="left">Total Expense Presets: {len(exp_presets_df)}</td>
                    </tr>
                </tfoot>
            </table>
        </div>
        """
    )

    cat_options = ["Repair/Service", "Spare Parts/Tyre", "YCDC/Gate Fee", "Other Expense"]
    with st.container(border=True):
      ep_action = st.radio(
          "Action",
          options=["➕ Add New Preset", "✏️ Edit / Update Preset", "🗑️ Delete Preset"],
          horizontal=True,
          key="ep_crud_action",
          label_visibility="collapsed",
      )

      if ep_action == "➕ Add New Preset":
        with st.form("form_add_ep", clear_on_submit=True):
          c1, c2 = st.columns([2, 1])
          new_ep_name = c1.text_input("Preset Name *", placeholder="ဥပမာ - Engine Oil Change").strip()
          new_ep_cat = c2.selectbox("Category", options=cat_options)
          c3, c4 = st.columns([2, 1])
          new_ep_desc = c3.text_input("Description", placeholder="အသေးစိတ် ဖော်ပြချက်")
          new_ep_amt = c4.number_input("Default Amount (MMK)", min_value=0, step=1000, value=0)

          render_html('<div class="btn-emerald-marker"></div>')
          if st.form_submit_button("💾 Save New Preset", use_container_width=True):
            if not new_ep_name:
              st.error("Preset Name ထည့်သွင်းပေးပါ။")
            elif new_ep_name in exp_presets_df["Preset Name"].values:
              st.warning("ဒီ Preset ရှိပြီးသားဖြစ်ပါသည်။ Edit ကို အသုံးပြုပါ။")
            else:
              new_row = pd.DataFrame([{
                  "Preset Name": new_ep_name,
                  "Category": new_ep_cat,
                  "Description": new_ep_desc,
                  "Default Amount": float(new_ep_amt),
              }])
              updated_df = pd.concat([exp_presets_df, new_row], ignore_index=True)
              save_expense_presets_df(updated_df)
              st.toast("Expense Preset အသစ် ထည့်သွင်းပြီးပါပြီ!")
              st.rerun()

      elif ep_action == "✏️ Edit / Update Preset":
        if exp_presets_df.empty:
          st.info("ပြင်ဆင်ရန် Preset မရှိသေးပါ။")
        else:
          sel_ep_edit = st.selectbox(
              "ပြင်ဆင်လိုသော Preset ကို ရွေးပါ",
              options=exp_presets_df["Preset Name"].tolist(),
              key="sel_ep_edit_box",
          )
          epr = exp_presets_df[exp_presets_df["Preset Name"] == sel_ep_edit].iloc[0]
          cur_cat = safe_str(epr.get("Category"), "Repair/Service")
          cat_idx = cat_options.index(cur_cat) if cur_cat in cat_options else 0
          with st.form("form_edit_ep"):
            c1, c2 = st.columns([2, 1])
            c1.text_input("Preset Name", value=sel_ep_edit, disabled=True)
            ed_ep_cat = c2.selectbox("Category", options=cat_options, index=cat_idx)
            c3, c4 = st.columns([2, 1])
            ed_ep_desc = c3.text_input("Description", value=safe_str(epr.get("Description")))
            ed_ep_amt = c4.number_input(
                "Default Amount (MMK)",
                min_value=0,
                step=1000,
                value=int(epr.get("Default Amount", 0) or 0),
            )

            render_html('<div class="btn-royal-marker"></div>')
            if st.form_submit_button("🔄 Update Preset", use_container_width=True):
              updated_df = exp_presets_df.copy()
              mask = updated_df["Preset Name"] == sel_ep_edit
              updated_df.loc[mask, "Category"] = ed_ep_cat
              updated_df.loc[mask, "Description"] = ed_ep_desc
              updated_df.loc[mask, "Default Amount"] = float(ed_ep_amt)
              save_expense_presets_df(updated_df)
              st.toast("Expense Preset Update လုပ်ပြီးပါပြီ!")
              st.rerun()

      else:
        if exp_presets_df.empty:
          st.info("ဖျက်ရန် Preset မရှိသေးပါ။")
        else:
          sel_ep_del = st.selectbox(
              "ဖျက်လိုသော Preset ကို ရွေးပါ",
              options=exp_presets_df["Preset Name"].tolist(),
              key="sel_ep_del_box",
          )
          confirm_ep_del = st.checkbox(
              f"⚠️ {sel_ep_del} ကို ဖျက်ရန် သေချာပါသည်",
              key="chk_ep_del_confirm",
          )
          with st.form("form_del_ep"):
            render_html('<div class="btn-danger-marker"></div>')
            if st.form_submit_button("🗑️ Confirm Delete Preset", use_container_width=True):
              if not confirm_ep_del:
                st.warning("ကျေးဇူးပြု၍ အတည်ပြု အမှန်ခြစ်ကို အရင်ခြစ်ပေးပါ။")
              else:
                updated_df = exp_presets_df[exp_presets_df["Preset Name"] != sel_ep_del].reset_index(drop=True)
                save_expense_presets_df(updated_df)
                st.toast("Expense Preset ကို ဖျက်ပြီးပါပြီ!")
                st.rerun()


# =========================================================
# PAGE 4: REPORTS & EXPORT
# =========================================================
elif nav_page == "Reports & Export":
  render_html(
      f"""
        <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:16px 22px; margin-bottom:18px; box-shadow:0 2px 6px rgba(15,23,42,0.03);">
            <div>
                <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
                    <span style="font-size:1.3rem; font-weight:800; color:#0F172A; line-height:1.2;">Reports & Export Builder — Live A4 Preview</span>
                    <span style="background:#2563EB; color:#FFFFFF; padding:3px 11px; border-radius:999px; font-weight:700; font-size:0.78rem;">{esc_html(month_year)}</span>
                    <span style="background:#2563EB; color:#FFFFFF; padding:3px 11px; border-radius:999px; font-weight:700; font-size:0.78rem;">Active: {esc_html(selected_vehicle)}</span>
                </div>
                <div style="font-size:0.84rem; color:#64748B; margin-top:4px;">
                    Entry Data အစစ်အမှန်များသာ (အလွတ်တန်းမပါဘဲ) Accounting Standard ဖြင့် တိုက်ရိုက် Live Preview စစ်ဆေးပြီး Excel / PDF ထုတ်ယူနိုင်ပါသည်။
                </div>
            </div>
        </div>
        """
  )

  m_clean = month_year.replace("/", "-")
  sal_s = load_salary_setting(
      month_year, selected_vehicle, default_driver, default_owner, default_sal
  )
  valid_trips = filter_entry_trips(load_trips_df(month_year, selected_vehicle))
  valid_maint = filter_entry_expenses(
      load_expenses_df(month_year, selected_vehicle)
  )

  def fmt_num(v):
    return f"{v:,.0f}" if v != 0 else ""

  def fmt_ded(v):
    if v > 0:
      return f'<span style="color:#DC2626; font-weight:600;">({v:,.0f})</span>'
    elif v < 0:
      return f"{abs(v):,.0f}"
    return "0"

  col_ctrl, col_prev = st.columns([0.36, 0.64], gap="large")

  with col_ctrl:
    with st.container(border=True):
      st.markdown("#### Export Configuration")
      report_options = [
          "Trip & Expense Report (A4 Landscape)",
          "Driver Pay Slip (A4 Portrait)",
          "Combined Full Report (2-in-1)",
      ]
      if is_admin:
        report_options.append("All-Fleet Consolidated Master")

      report_type = st.selectbox(
          "Report Type", options=report_options, key="opt3_report_type"
      )
      ps_scope = "Single Driver"
      if report_type in [
          "Driver Pay Slip (A4 Portrait)",
          "Combined Full Report (2-in-1)",
      ]:
        ps_scope = st.radio(
            "Pay Slip Scope",
            options=["Single Driver", "All Drivers (2/pg)"],
            horizontal=True,
            key="opt3_ps_scope",
        )

      st.markdown("**Include Preview Sections**")
      show_trips = st.checkbox(
          "Monthly Trip Log (Entry Data Only)",
          value=True,
          key="opt3_chk_trips",
          disabled=(report_type == "Driver Pay Slip (A4 Portrait)"),
      )
      show_maint = st.checkbox(
          "Maintenance & Other Expenses",
          value=True,
          key="opt3_chk_maint",
          disabled=(report_type == "Driver Pay Slip (A4 Portrait)"),
      )
      show_summary = st.checkbox(
          "Monthly Financial Summary",
          value=True,
          key="opt3_chk_summary",
          disabled=(report_type == "Driver Pay Slip (A4 Portrait)"),
      )
      show_sig = st.checkbox(
          "Received By Signature Line", value=True, key="opt3_chk_sig"
      )

      st.divider()

      if report_type == "Trip & Expense Report (A4 Landscape)":
        target_v, inc_t, inc_p = selected_vehicle, True, False
        fname = f"{selected_vehicle}_{m_clean}_Trip_Expense_Report"
      elif report_type == "Driver Pay Slip (A4 Portrait)":
        is_single = ps_scope == "Single Driver"
        target_v = selected_vehicle if is_single else None
        inc_t, inc_p = False, True
        fname = (
            f"{selected_vehicle}_{m_clean}_PaySlip"
            if is_single
            else f"All_Drivers_{m_clean}_PaySlips"
        )
      elif report_type == "Combined Full Report (2-in-1)":
        target_v, inc_t, inc_p = selected_vehicle, True, True
        fname = f"{selected_vehicle}_{m_clean}_Full_Report_And_PaySlip"
      else:
        target_v, inc_t, inc_p = None, True, True
        fname = f"All_Fleet_Master_Report_{m_clean}"

      xlsx_cache_key = f"{month_year}|{target_v}|{inc_t}|{inc_p}|{len(valid_trips)}|{len(valid_maint)}"
      if st.session_state.get("opt3_xlsx_cache_key") != xlsx_cache_key:
        st.session_state["opt3_xlsx_bytes"] = build_fleet_workbook_from_db(
            month_year,
            target_veh=target_v,
            include_trip_sheets=inc_t,
            include_payslips=inc_p,
        )
        st.session_state["opt3_xlsx_cache_key"] = xlsx_cache_key

      export_xlsx = st.session_state["opt3_xlsx_bytes"]

      b1, b2 = st.columns(2, gap="small")
      with b1:
        st.download_button(
            label="Download Excel",
            data=export_xlsx,
            file_name=f"{fname}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
      with b2:
        if st.button("Generate PDF", key="opt3_btn_pdf", use_container_width=True):
          with st.spinner("Generating PDF..."):
            try:
              st.session_state["opt3_pdf_bytes"] = convert_excel_bytes_to_pdf(
                  export_xlsx, fname
              )
              st.session_state["opt3_pdf_name"] = f"{fname}.pdf"
              st.toast("PDF ဖိုင် အသင့်ဖြစ်ပါပြီ!")
            except Exception as e:
              st.error(f"PDF Error: {e}")

      if (
          "opt3_pdf_bytes" in st.session_state
          and st.session_state.get("opt3_pdf_name") == f"{fname}.pdf"
      ):
        render_html('<div class="ready-pdf-badge">✓ Ready: Download PDF</div>')
        st.download_button(
            label="Save PDF File",
            data=st.session_state["opt3_pdf_bytes"],
            file_name=st.session_state["opt3_pdf_name"],
            mime="application/pdf",
            key="opt3_dl_pdf",
            use_container_width=True,
        )

  with col_prev:
    trips_rows_html = ""
    sum_base = sum_fuel = sum_rate = sum_empty = sum_enight = sum_nover = (
        sum_dover
    ) = sum_gross = sum_diesel = sum_net = sum_comm = 0.0
    trip_count = 0

    if len(valid_trips) == 0:
      trips_rows_html = (
          '<tr><td colspan="15" style="text-align:center; padding:12px;'
          ' color:#64748B; font-style:italic;">No trip entries'
          " recorded.</td></tr>"
      )
    else:
      for idx, r in valid_trips.iterrows():
        is_trip = safe_str(r.get("Status"), "Trip") == "Trip"
        if is_trip:
          trip_count += 1
        b = float(r.get("Base Rate", 0) or 0)
        f = float(r.get("Fuel Extra", 0) or 0)
        tr = b + f
        e = float(r.get("Empty", 0) or 0)
        en = float(r.get("Empty Night", 0) or 0)
        no = float(r.get("Night Over", 0) or 0)
        do = float(r.get("Day Over", 0) or 0)
        g = tr + e + en + no + do
        d = float(r.get("Diesel", 0) or 0)
        nb = g - d
        cm = float(r.get("Driver Comm.", 0) or 0)

        sum_base += b
        sum_fuel += f
        sum_rate += tr
        sum_empty += e
        sum_enight += en
        sum_nover += no
        sum_dover += do
        sum_gross += g
        sum_diesel += d
        sum_net += nb
        sum_comm += cm

        dt_val = r.get("Date")
        dt_str = (
            dt_val.strftime("%d-%m-%Y")
            if hasattr(dt_val, "strftime")
            else str(dt_val or "")
        )

        trips_rows_html += (
            f"<tr>"
            f"<td style=\"text-align:center; border:1px solid #CBD5E1; padding:4px;\">{trip_count if is_trip else ''}</td>"
            f"<td style=\"text-align:center; border:1px solid #CBD5E1; padding:4px; white-space:nowrap;\">{esc_html(dt_str)}</td>"
            f"<td style=\"border:1px solid #CBD5E1; padding:4px;\">{esc_html(r.get('Route (Warehouse)'))}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(b)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(f)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(tr)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(e)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(en)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(no)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(do)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px; font-weight:600;\">{fmt_num(g)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px; color:#DC2626;\">{fmt_num(d)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px; font-weight:600;\">{fmt_num(nb)}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{fmt_num(cm)}</td>"
            f"<td style=\"border:1px solid #CBD5E1; padding:4px;\">{esc_html(r.get('Remark'))}</td>"
            f"</tr>"
        )

    maint_rows_html = ""
    sum_maint = 0.0
    if len(valid_maint) == 0:
      maint_rows_html = (
          '<tr><td colspan="5" style="text-align:center; padding:10px;'
          ' color:#64748B; font-style:italic;">No maintenance expenses'
          " recorded.</td></tr>"
      )
    else:
      for idx, r in valid_maint.iterrows():
        amt = float(r.get("Amount", 0) or 0)
        sum_maint += amt
        dt_val = r.get("Date")
        dt_str = (
            dt_val.strftime("%d-%m-%Y")
            if hasattr(dt_val, "strftime")
            else str(dt_val or "")
        )
        maint_rows_html += (
            f"<tr>"
            f"<td style=\"text-align:center; border:1px solid #CBD5E1; padding:4px;\">{idx+1}</td>"
            f"<td style=\"text-align:center; border:1px solid #CBD5E1; padding:4px; white-space:nowrap;\">{esc_html(dt_str)}</td>"
            f"<td style=\"border:1px solid #CBD5E1; padding:4px;\">{esc_html(r.get('Description'))} ({esc_html(r.get('Category'))})</td>"
            f"<td style=\"text-align:center; border:1px solid #CBD5E1; padding:4px;\">{esc_html(r.get('Voucher No.'))}</td>"
            f"<td style=\"text-align:right; border:1px solid #CBD5E1; padding:4px;\">{amt:,.0f}</td>"
            f"</tr>"
        )

    basic_sal_val = float(sal_s.get("Basic Salary", 0) or 0)
    ded_val = float(sal_s.get("Deductions", 0) or 0)
    total_driver_pay = sum_comm + basic_sal_val - ded_val
    owner_net = sum_net - total_driver_pay - sum_maint

    net_bg = "#ECFDF5" if owner_net >= 0 else "#FEF2F2"
    net_color = "#166534" if owner_net >= 0 else "#DC2626"
    net_border = "#16A34A" if owner_net >= 0 else "#DC2626"
    net_str = f"{owner_net:,.0f}" if owner_net >= 0 else f"({abs(owner_net):,.0f})"

    if report_type == "Driver Pay Slip (A4 Portrait)":
      sig_html = ""
      if show_sig:
        sig_html = (
            '<div style="margin-top:26px; text-align:right; font-size:11px;'
            f' color:#1E293B;">Received By ({esc_html(sal_s["Driver Name"])}):'
            " ___________________________</div>"
        )
      ps_list = collect_driver_payslips_from_db(
          month_year,
          target_veh=(
              selected_vehicle if ps_scope == "Single Driver" else None
          ),
      )
      cards_html = ""
      for p in ps_list:
        rt_rows = ""
        for rt in p["routes"]:
          rt_rows += (
              f"<tr>"
              f"<td style=\"border:1px solid #CBD5E1; padding:4px 6px;\">{esc_html(rt['route'])}</td>"
              f"<td style=\"border:1px solid #CBD5E1; padding:4px; text-align:center;\">{rt['count']}</td>"
              f"<td style=\"border:1px solid #CBD5E1; padding:4px 6px; text-align:right;\">{rt['rate']:,.0f}</td>"
              f"<td style=\"border:1px solid #CBD5E1; padding:4px 6px; text-align:right;\">{rt['amount']:,.0f}</td>"
              f"</tr>"
          )
        if not rt_rows:
          rt_rows = (
              '<tr><td colspan="4" style="border:1px solid #CBD5E1;'
              ' padding:8px; text-align:center; color:#64748B;">No'
              " completed trips</td></tr>"
          )

        p_ded_html = (
            f'<span style="color:#DC2626; font-weight:600;">({p["deductions"]:,.0f})</span>'
            if p["deductions"] > 0
            else "0"
        )
        cards_html += f"""
        <div style="border:1px solid #94A3B8; border-radius:4px; padding:12px; margin-bottom:16px; background:#FFFFFF;">
            <div style="background:#1E293B; color:#FFFFFF; padding:7px 12px; font-weight:700; font-size:12px; border-radius:2px;">
                GENIUS TRUCK PORTAL &nbsp;|&nbsp; DRIVER PAY SLIP ({esc_html(p['month'])}) &nbsp;|&nbsp; Slip #{esc_html(p['slip_no'])}
            </div>
            <div style="background:#F1F5F9; padding:5px 10px; font-size:11px; font-weight:600; display:flex; justify-content:space-between; border:1px solid #CBD5E1; border-top:none;">
                <span>Driver: {esc_html(p['driver_name'])} ({esc_html(p['vehicle_no'])})</span>
                <span>Total Completed Trips: {p['total_trips']} &nbsp;|&nbsp; Date: {date.today().strftime('%d-%b-%Y')}</span>
            </div>
            <div style="display:flex; gap:12px; margin-top:8px;">
                <div style="flex:0.42;">
                    <table style="width:100%; border-collapse:collapse; font-size:10.5px;">
                        <tr style="background:#E2E8F0; font-weight:700;">
                            <th style="border:1px solid #CBD5E1; padding:4px 6px; text-align:left;">1. SALARY &amp; DEDUCTIONS</th>
                            <th style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">MMK</th>
                        </tr>
                        <tr><td style="border:1px solid #CBD5E1; padding:4px 6px;">Basic Salary</td><td style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">{p['basic_salary']:,.0f}</td></tr>
                        <tr><td style="border:1px solid #CBD5E1; padding:4px 6px;">Trip Commission</td><td style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">{p['total_comm']:,.0f}</td></tr>
                        <tr style="background:#F1F5F9; font-weight:700;"><td style="border:1px solid #CBD5E1; padding:4px 6px;">Gross Pay</td><td style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">{p['gross_pay']:,.0f}</td></tr>
                        <tr><td style="border:1px solid #CBD5E1; padding:4px 6px; color:#DC2626;">(-) Deductions / Fines</td><td style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">{p_ded_html}</td></tr>
                    </table>
                </div>
                <div style="flex:0.58;">
                    <table style="width:100%; border-collapse:collapse; font-size:10.5px;">
                        <tr style="background:#E2E8F0; font-weight:700;">
                            <th style="border:1px solid #CBD5E1; padding:4px 6px; text-align:left;">2. TRIP COMMISSION BY ROUTE</th>
                            <th style="border:1px solid #CBD5E1; padding:4px; text-align:center;">Trips</th>
                            <th style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">Rate</th>
                            <th style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">Total</th>
                        </tr>
                        {rt_rows}
                        <tr style="background:#E2E8F0; font-weight:700;">
                            <td style="border:1px solid #CBD5E1; padding:4px 6px;">Total Trips &amp; Commission</td>
                            <td style="border:1px solid #CBD5E1; padding:4px; text-align:center;">{p['total_trips']}</td>
                            <td style="border:1px solid #CBD5E1; padding:4px;"></td>
                            <td style="border:1px solid #CBD5E1; padding:4px 6px; text-align:right;">{p['total_comm']:,.0f}</td>
                        </tr>
                    </table>
                </div>
            </div>
            <div style="margin-top:8px; background:#DCFCE7; border:1.5px solid #16A34A; color:#166534; font-weight:800; font-size:12.5px; text-align:center; padding:6px;">
                NET PAYABLE AMOUNT : &nbsp; {p['net_pay']:,.0f} MMK
            </div>
            {sig_html}
        </div>
        """

      preview_html = f"""
      <!DOCTYPE html><html><head><meta charset="utf-8"><style>
          body {{ font-family: Arial, sans-serif; margin:0; padding:12px; background:#E2E8F0; color:#0F172A; }}
          .sheet {{ background:#FFFFFF; padding:18px; border-radius:4px; box-shadow:0 4px 12px rgba(0,0,0,0.12); max-width:740px; margin:0 auto; }}
      </style></head><body><div class="sheet">{cards_html}</div></body></html>
      """
      components.html(preview_html, height=760, scrolling=True)
    else:
      trips_section = ""
      if show_trips:
        trips_section = f"""
        <table style="width:100%; border-collapse:collapse; font-size:8.6px; margin-bottom:14px;">
            <thead>
                <tr style="background:#334155; color:#FFFFFF;">
                    <th style="border:1px solid #1E293B; padding:5px 3px;">SR</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px;">Date</th>
                    <th style="border:1px solid #1E293B; padding:5px 4px; text-align:left;">Route (Warehouse)</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Base Rate</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Fuel Extra</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Total Rate</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Empty</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Empty N.</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Night O.</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Day O.</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Gross Total</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Diesel</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Net Bal.</th>
                    <th style="border:1px solid #1E293B; padding:5px 3px; text-align:right;">Comm.</th>
                    <th style="border:1px solid #1E293B; padding:5px 4px; text-align:left;">Remark</th>
                </tr>
            </thead>
            <tbody>{trips_rows_html}</tbody>
            <tfoot>
                <tr style="background:#E2E8F0; font-weight:700; border-top:2px solid #1E293B; border-bottom:3px double #1E293B;">
                    <td style="text-align:center; border:1px solid #CBD5E1; padding:5px 3px;">{trip_count}</td>
                    <td colspan="2" style="border:1px solid #CBD5E1; padding:5px 4px;">TOTAL TRIPS</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_base:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_fuel:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_rate:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_empty:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_enight:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_nover:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_dover:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px; color:#1D4ED8;">{sum_gross:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px; color:#DC2626;">({sum_diesel:,.0f})</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_net:,.0f}</td>
                    <td style="text-align:right; border:1px solid #CBD5E1; padding:5px 3px;">{sum_comm:,.0f}</td>
                    <td style="border:1px solid #CBD5E1; padding:5px 3px;"></td>
                </tr>
            </tfoot>
        </table>
        """

      maint_section = ""
      if show_maint:
        maint_section = f"""
        <div style="flex:0.55;">
            <div style="background:#1E293B; color:#FFFFFF; font-size:9.5px; font-weight:700; padding:5px 8px;">MAINTENANCE &amp; OTHER EXPENSES</div>
            <table style="width:100%; border-collapse:collapse; font-size:9px;">
                <thead>
                    <tr style="background:#334155; color:#FFFFFF;">
                        <th style="border:1px solid #CBD5E1; padding:4px; width:28px;">No.</th>
                        <th style="border:1px solid #CBD5E1; padding:4px; width:64px;">Date</th>
                        <th style="border:1px solid #CBD5E1; padding:4px; text-align:left;">Description</th>
                        <th style="border:1px solid #CBD5E1; padding:4px; width:58px;">Voucher</th>
                        <th style="border:1px solid #CBD5E1; padding:4px; text-align:right; width:74px;">Amount</th>
                    </tr>
                </thead>
                <tbody>{maint_rows_html}</tbody>
                <tfoot>
                    <tr style="background:#E2E8F0; font-weight:700;">
                        <td colspan="4" style="text-align:right; border:1px solid #CBD5E1; padding:5px;">TOTAL MAINTENANCE &amp; OTHER EXPENSES</td>
                        <td style="text-align:right; border:1px solid #CBD5E1; padding:5px; color:#DC2626;">({sum_maint:,.0f})</td>
                    </tr>
                </tfoot>
            </table>
        </div>
        """

      summary_section = ""
      if show_summary:
        summary_section = f"""
        <div style="flex:0.45;">
            <div style="background:#1E293B; color:#FFFFFF; font-size:9.5px; font-weight:700; padding:5px 8px;">MONTHLY FINANCIAL SUMMARY (MMK)</div>
            <table style="width:100%; border-collapse:collapse; font-size:9.5px;">
                <tr><td style="border:1px solid #CBD5E1; padding:4px 7px;">1. Total Gross Trip Income</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right; font-weight:600;">{sum_gross:,.0f}</td></tr>
                <tr><td style="border:1px solid #CBD5E1; padding:4px 7px;">2. (-) Total Diesel Cost</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right; color:#DC2626;">({sum_diesel:,.0f})</td></tr>
                <tr style="background:#F8FAFC; font-weight:700;"><td style="border:1px solid #CBD5E1; padding:4px 7px;">3. Net Operating Balance</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right;">{sum_net:,.0f}</td></tr>
                <tr><td style="border:1px solid #CBD5E1; padding:4px 7px;">4. (-) Driver Trip Commission</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right; color:#DC2626;">({sum_comm:,.0f})</td></tr>
                <tr><td style="border:1px solid #CBD5E1; padding:4px 7px;">5. (-) Driver Basic Salary</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right; color:#DC2626;">({basic_sal_val:,.0f})</td></tr>
                <tr><td style="border:1px solid #CBD5E1; padding:4px 7px;">6. (-) Driver Deductions / Fines</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right;">{fmt_ded(ded_val)}</td></tr>
                <tr style="background:#F8FAFC; font-weight:700;"><td style="border:1px solid #CBD5E1; padding:4px 7px;">7. Total Driver Net Pay</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right; color:#DC2626;">({total_driver_pay:,.0f})</td></tr>
                <tr><td style="border:1px solid #CBD5E1; padding:4px 7px;">8. (-) Maintenance &amp; Other Expenses</td><td style="border:1px solid #CBD5E1; padding:4px 7px; text-align:right; color:#DC2626;">({sum_maint:,.0f})</td></tr>
                <tr style="background:{net_bg}; border-top:2px solid {net_border}; border-bottom:3px double {net_border};">
                    <td style="border:1px solid #CBD5E1; padding:6px 7px; font-weight:800; color:{net_color};">9. OWNER NET BALANCE</td>
                    <td style="border:1px solid #CBD5E1; padding:6px 7px; text-align:right; font-weight:800; color:{net_color}; font-size:10.5px;">{net_str}</td>
                </tr>
            </table>
        </div>
        """

      bottom_sig = ""
      if show_sig:
        bottom_sig = f"""
        <div style="margin-top:22px; display:flex; justify-content:space-between; font-size:10px; color:#334155;">
            <div>Prepared By: _______________________</div>
            <div>Received By ({esc_html(sal_s['Driver Name'])}): _______________________</div>
            <div>Approved By (Owner): _______________________</div>
        </div>
        """

      preview_html = f"""
      <!DOCTYPE html><html><head><meta charset="utf-8"><style>
          body {{ font-family: Arial, sans-serif; margin:0; padding:12px; background:#E2E8F0; color:#0F172A; }}
          .sheet {{ background:#FFFFFF; padding:18px 20px; border-radius:4px; box-shadow:0 4px 14px rgba(0,0,0,0.12); min-width:860px; margin:0 auto; }}
          .title {{ background:#1E293B; color:#FFFFFF; text-align:center; font-weight:700; font-size:13.5px; padding:8px; letter-spacing:0.4px; margin-bottom:6px; }}
          .meta {{ display:flex; justify-content:space-between; font-size:10px; margin-bottom:10px; padding:5px 8px; background:#FFFBEB; border:1px solid #FDE68A; }}
          .bottom {{ display:flex; gap:14px; align-items:flex-start; }}
      </style></head><body>
          <div class="sheet">
              <div class="title">VEHICLE TRIP &amp; EXPENSE LOG — {esc_html(month_year.upper())} ({esc_html(selected_vehicle)})</div>
              <div class="meta">
                  <span><b>Vehicle:</b> {esc_html(selected_vehicle)}</span>
                  <span><b>Month/Year:</b> {esc_html(month_year)}</span>
                  <span><b>Owner:</b> {esc_html(sal_s['Owner Name'])}</span>
                  <span><b>Driver:</b> {esc_html(sal_s['Driver Name'])}</span>
              </div>
              {trips_section}
              <div class="bottom">
                  {maint_section}
                  {summary_section}
              </div>
              {bottom_sig}
          </div>
      </body></html>
      """
      components.html(preview_html, height=760, scrolling=True)
