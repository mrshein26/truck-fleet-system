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

st.markdown(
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
       SIDEBAR: DEEP CHARCOAL & DARK SLATE BUTTONS/DROPDOWNS (FIXED)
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
       ACCOUNTING STANDARD TABLES (MATCHING EXECUTIVE P&L & TRIP LOG IMAGES)
       ===================================================================== */
    .pnl-table-wrap {{
        width: 100%;
        overflow-x: auto;
        border-radius: 10px;
        border: 1px solid #CBD5E1;
        background: #FFFFFF;
        margin-top: 6px;
        margin-bottom: 10px;
    }}
    .pnl-table {{
        width: 100%;
        border-collapse: collapse;
        font-size: 0.80rem;
        font-variant-numeric: tabular-nums;
        color: #0F172A;
    }}
    .pnl-table thead tr {{
        background-color: #1E293B;
        color: #FFFFFF;
    }}
    .pnl-table th {{
        padding: 9px 8px;
        font-weight: 700;
        text-align: center;
        border-right: 1px solid #334155;
        white-space: nowrap;
        font-size: 0.78rem;
    }}
    .pnl-table th:last-child {{
        border-right: none;
    }}
    .pnl-table td {{
        padding: 7px 8px;
        border-bottom: 1px solid #E2E8F0;
        border-right: 1px solid #F1F5F9;
        white-space: nowrap;
        vertical-align: middle;
    }}
    .pnl-table td:last-child {{
        border-right: none;
    }}
    .pnl-table tbody tr:nth-child(even) {{
        background-color: #F8FAFC;
    }}
    .pnl-table tbody tr:hover {{
        background-color: #EFF6FF;
    }}
    .pnl-num {{
        text-align: right;
    }}
    .pnl-center {{
        text-align: center;
    }}
    .pnl-left {{
        text-align: left;
    }}
    .pnl-gross {{
        background-color: #EFF6FF !important;
        color: #1D4ED8 !important;
        font-weight: 600;
    }}
    .pnl-ded {{
        color: #DC2626 !important;
    }}
    .pnl-ded-bg {{
        background-color: #FEF2F2 !important;
        color: #DC2626 !important;
        font-weight: 600;
    }}
    .pnl-net {{
        background-color: #ECFDF5 !important;
        color: #166534 !important;
        font-weight: 700;
    }}
    .pnl-loss {{
        background-color: #FEF2F2 !important;
        color: #991B1B !important;
        font-weight: 700;
    }}
    .pnl-cost-tot {{
        background-color: #F1F5F9 !important;
        color: #0F172A !important;
        font-weight: 700;
    }}
    .pnl-table tfoot tr {{
        background-color: #E2E8F0 !important;
        border-top: 2px solid #1E293B;
        border-bottom: 3px double #1E293B;
        font-weight: 800;
    }}
    .pnl-table tfoot td {{
        padding: 9px 8px;
        border-right: 1px solid #CBD5E1;
        color: #0F172A;
    }}
    .status-pill-trip {{
        background-color: #DCFCE7;
        color: #166534;
        padding: 2px 9px;
        border-radius: 999px;
        font-weight: 700;
        font-size: 0.72rem;
        display: inline-block;
    }}
    .status-pill-maint {{
        background-color: #FEF3C7;
        color: #92400E;
        padding: 2px 9px;
        border-radius: 999px;
        font-weight: 700;
        font-size: 0.72rem;
        display: inline-block;
    }}
    .status-pill-off {{
        background-color: #F1F5F9;
        color: #475569;
        padding: 2px 9px;
        border-radius: 999px;
        font-weight: 600;
        font-size: 0.72rem;
        display: inline-block;
    }}

    /* Bottom Summary Strip Cards (Daily Trip Log) */
    .strip-card {{
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 12px 16px;
        display: flex;
        align-items: center;
        gap: 12px;
        margin-top: 10px;
    }}
    .strip-card-blue {{
        background: #EFF6FF;
        border-color: #BFDBFE;
    }}
    .strip-card-red {{
        background: #FEF2F2;
        border-color: #FECACA;
    }}
    .strip-card-green {{
        background: #ECFDF5;
        border-color: #A7F3D0;
    }}
    .strip-lbl {{
        font-size: 0.74rem;
        font-weight: 600;
        color: #64748B;
        margin-bottom: 2px;
    }}
    .strip-val {{
        font-size: 1.05rem;
        font-weight: 800;
        color: #0F172A;
        font-variant-numeric: tabular-nums;
    }}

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
        font-size: 0.76rem;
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
        font-size: 1.0rem;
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
""",
    unsafe_allow_html=True,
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

  st.markdown(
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
    """,
      unsafe_allow_html=True,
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
    st.markdown(
        f"""
        <div class="login-logo-box">
            {logo_html}
            <h2 style="margin:0 0 4px 0; font-size:1.45rem; font-weight:800; color:#0F172A;">Genius Truck Portal</h2>
            <p style="color:#64748B; font-size:0.82rem; margin:0;">Enterprise Fleet Trip, Expense & Payroll System</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    u_in = (
        st.text_input("Username", placeholder="admin / user01 / user02")
        .strip()
        .lower()
    )
    p_in = st.text_input("Password", type="password", placeholder="••••••••")
    if st.form_submit_button(
        "Sign In to Genius Truck Portal", use_container_width=True
    ):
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
  """Positive or zero formatting for Accounting tables."""
  return f"{v:,.0f}" if v != 0 else "-"


def fmt_acc_ded(v):
  """Deduction / Negative formatting in accounting parentheses."""
  if v > 0:
    return f"({v:,.0f})"
  elif v < 0:
    return f"{abs(v):,.0f}"
  return "-"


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


@st.cache_data(ttl=60, show_spinner=False)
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


@st.cache_data(ttl=60, show_spinner=False)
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
    st.markdown(
        '<div style="display:flex; justify-content:center;'
        f' margin-bottom:8px;">{logo_html_mini}</div>',
        unsafe_allow_html=True,
    )
    st.markdown('<div class="sb-toggle-marker"></div>', unsafe_allow_html=True)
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
      st.markdown(
          f"""
            <div class="sidebar-brand-wrap">
                {logo_html_full}
                <div>
                    <div class="sidebar-brand-title">Genius Truck Portal</div>
                    <div class="sidebar-brand-sub">Cloud Enterprise Fleet</div>
                </div>
            </div>
            """,
          unsafe_allow_html=True,
      )
    with hc2:
      st.markdown(
          '<div class="sb-toggle-marker"></div>', unsafe_allow_html=True
      )
      if st.button(
          "",
          icon=":material/chevron_left:",
          help="Collapse to Shortcut Bar",
          key="btn_sb_collapse",
      ):
        st.session_state["sidebar_mini"] = True
        st.rerun()

    st.markdown(
        f"""
        <div class="sidebar-user-row">
            <span>User:</span>
            <span class="sidebar-user-badge">{esc_html(current_user)}</span>
            <span>({role_badge})</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

  st.divider()

  if not is_mini:
    st.markdown(
        '<div class="sidebar-section-lbl">NAVIGATION</div>',
        unsafe_allow_html=True,
    )

  for label, icon_name in allowed_nav:
    if st.session_state["nav_page"] == label:
      st.markdown(
          '<div class="nav-active-marker"></div>', unsafe_allow_html=True
      )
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
    st.markdown(
        f'<div class="mini-vehicle-badge" title="Active: {cur_veh_short}'
        f' ({st.session_state["sel_month"]}-{st.session_state["sel_year"]})">{cur_veh_short}</div>',
        unsafe_allow_html=True,
    )
    sel_month = st.session_state["sel_month"]
    sel_year = st.session_state["sel_year"]
    selected_vehicle = st.session_state["selected_vehicle"]
  else:
    st.markdown(
        '<div class="sidebar-section-lbl">ACTIVE PERIOD & VEHICLE</div>',
        unsafe_allow_html=True,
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
      st.markdown(
          f"""
            <div style="font-size:0.78rem; color:#CBD5E1; margin-top:4px; padding-top:6px; border-top:1px solid #262C3A;">
                <span style="color:#94A3B8;">Default Driver:</span> <b style="color:#F8FAFC;">{esc_html(sb_drv or '-')}</b>
            </div>
            """,
          unsafe_allow_html=True,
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
    st.markdown(
        """
        <div style="display:flex; align-items:center; gap:7px; font-size:0.78rem; color:#CBD5E1; margin-bottom:10px;">
            <span class="sidebar-live-dot"></span>
            <span class="sidebar-live-text">Live</span>
            <span style="color:#94A3B8;">• Supabase PostgreSQL</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

  if is_admin:
    st.markdown('<div class="util-backup-marker"></div>', unsafe_allow_html=True)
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

  st.markdown('<div class="util-logout-marker"></div>', unsafe_allow_html=True)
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

    tot_op_cost = dsl + drv_net + mnt
    net_b = g_inc - tot_op_cost
    margin = (net_b / g_inc * 100) if g_inc > 0 else 0.0

    rows.append({
        "Vehicle No.": v_no,
        "Vehicle Type": vrow["Vehicle Type"] if is_active else "-",
        "Driver": sal_d["Driver Name"] if is_active else "-",
        "Trips": t_cnt,
        "Gross Income": g_inc,
        "Diesel Cost": dsl,
        "Driver Net Pay": drv_net,
        "Maint. & Vouchers": mnt,
        "Total Operating Cost": tot_op_cost,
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
    tot_op_cost = dsl + drv_net + mnt
    net_b = g_inc - tot_op_cost
    margin = (net_b / g_inc * 100) if g_inc > 0 else 0.0

    monthly_rows.append({
        "Month": m_yr,
        "Trips": t_cnt,
        "Gross Income": g_inc,
        "Diesel Cost": dsl,
        "Driver Net Pay": drv_net,
        "Maint. & Vouchers": mnt,
        "Total Operating Cost": tot_op_cost,
        "Owner Net Balance": net_b,
        "Margin %": margin,
    })

  return pd.DataFrame(monthly_rows)


# ---------------------------------------------------------
# HTML Table Renderers (Accounting Standard Design)
# ---------------------------------------------------------
def render_fleet_summary_html(df_sum):
  rows_html = ""
  tot_trips = int(df_sum["Trips"].sum()) if not df_sum.empty else 0
  tot_gross = float(df_sum["Gross Income"].sum()) if not df_sum.empty else 0.0
  tot_dsl = float(df_sum["Diesel Cost"].sum()) if not df_sum.empty else 0.0
  tot_drv = float(df_sum["Driver Net Pay"].sum()) if not df_sum.empty else 0.0
  tot_mnt = (
      float(df_sum["Maint. & Vouchers"].sum()) if not df_sum.empty else 0.0
  )
  tot_cost = (
      float(df_sum["Total Operating Cost"].sum()) if not df_sum.empty else 0.0
  )
  tot_net = (
      float(df_sum["Owner Net Balance"].sum()) if not df_sum.empty else 0.0
  )
  tot_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0

  for _, r in df_sum.iterrows():
    net_val = float(r["Owner Net Balance"])
    net_cls = (
        "pnl-net" if net_val > 0 else ("pnl-loss" if net_val < 0 else "pnl-num")
    )
    net_str = fmt_acc(net_val) if net_val >= 0 else fmt_acc_ded(abs(net_val))
    margin_str = f"{r['Margin %']:.1f}%" if r["Gross Income"] > 0 else "-"

    rows_html += f"""
        <tr>
            <td class="pnl-center">{int(r['Sr. No.'])}</td>
            <td class="pnl-center" style="font-weight:700;">{esc_html(r['Vehicle No.'])}</td>
            <td class="pnl-left">{esc_html(r['Vehicle Type'])}</td>
            <td class="pnl-left">{esc_html(r['Driver'])}</td>
            <td class="pnl-center">{int(r['Trips'])}</td>
            <td class="pnl-num pnl-gross">{fmt_acc(r['Gross Income'])}</td>
            <td class="pnl-num pnl-ded">{fmt_acc_ded(r['Diesel Cost'])}</td>
            <td class="pnl-num pnl-ded">{fmt_acc_ded(r['Driver Net Pay'])}</td>
            <td class="pnl-num pnl-ded">{fmt_acc_ded(r['Maint. & Vouchers'])}</td>
            <td class="pnl-num pnl-cost-tot">{fmt_acc_ded(r['Total Operating Cost'])}</td>
            <td class="pnl-num {net_cls}">{net_str}</td>
            <td class="pnl-center" style="font-weight:600;">{margin_str}</td>
        </tr>
    """

  tot_net_cls = "pnl-net" if tot_net >= 0 else "pnl-loss"
  tot_net_str = fmt_acc(tot_net) if tot_net >= 0 else fmt_acc_ded(abs(tot_net))
  tot_margin_str = f"{tot_margin:.1f}%" if tot_gross > 0 else "0.0%"

  return f"""
    <div class="pnl-table-wrap">
        <table class="pnl-table">
            <thead>
                <tr>
                    <th style="width:40px;">Sr.</th>
                    <th>Vehicle No.</th>
                    <th>Vehicle Type</th>
                    <th>Driver</th>
                    <th>Trips</th>
                    <th>Gross Income (MMK)</th>
                    <th>(-) Diesel Cost (MMK)</th>
                    <th>(-) Driver Net Pay (MMK)</th>
                    <th>(-) Maint. &amp; Vouchers (MMK)</th>
                    <th>Total Operating Cost (MMK)</th>
                    <th>Owner Net Balance (MMK)</th>
                    <th>Margin %</th>
                </tr>
            </thead>
            <tbody>{rows_html}</tbody>
            <tfoot>
                <tr>
                    <td class="pnl-center" colspan="2">Total Fleet</td>
                    <td class="pnl-left" colspan="2">{len(df_sum)} Vehicles</td>
                    <td class="pnl-center">{tot_trips}</td>
                    <td class="pnl-num pnl-gross">{fmt_acc(tot_gross)}</td>
                    <td class="pnl-num pnl-ded">{fmt_acc_ded(tot_dsl)}</td>
                    <td class="pnl-num pnl-ded">{fmt_acc_ded(tot_drv)}</td>
                    <td class="pnl-num pnl-ded">{fmt_acc_ded(tot_mnt)}</td>
                    <td class="pnl-num pnl-cost-tot">{fmt_acc_ded(tot_cost)}</td>
                    <td class="pnl-num {tot_net_cls}">{tot_net_str}</td>
                    <td class="pnl-center">{tot_margin_str}</td>
                </tr>
            </tfoot>
        </table>
    </div>
    """


def render_yearly_summary_html(df_yr, yr):
  rows_html = ""
  tot_trips = int(df_yr["Trips"].sum()) if not df_yr.empty else 0
  tot_gross = float(df_yr["Gross Income"].sum()) if not df_yr.empty else 0.0
  tot_dsl = float(df_yr["Diesel Cost"].sum()) if not df_yr.empty else 0.0
  tot_drv = float(df_yr["Driver Net Pay"].sum()) if not df_yr.empty else 0.0
  tot_mnt = float(df_yr["Maint. & Vouchers"].sum()) if not df_yr.empty else 0.0
  tot_cost = (
      float(df_yr["Total Operating Cost"].sum()) if not df_yr.empty else 0.0
  )
  tot_net = float(df_yr["Owner Net Balance"].sum()) if not df_yr.empty else 0.0
  tot_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0

  for _, r in df_yr.iterrows():
    net_val = float(r["Owner Net Balance"])
    net_cls = (
        "pnl-net" if net_val > 0 else ("pnl-loss" if net_val < 0 else "pnl-num")
    )
    net_str = fmt_acc(net_val) if net_val >= 0 else fmt_acc_ded(abs(net_val))
    margin_str = f"{r['Margin %']:.1f}%" if r["Gross Income"] > 0 else "-"

    rows_html += f"""
        <tr>
            <td class="pnl-left" style="font-weight:600;">{esc_html(r['Month'])}</td>
            <td class="pnl-center">{int(r['Trips'])}</td>
            <td class="pnl-num pnl-gross">{fmt_acc(r['Gross Income'])}</td>
            <td class="pnl-num pnl-ded">{fmt_acc_ded(r['Diesel Cost'])}</td>
            <td class="pnl-num pnl-ded">{fmt_acc_ded(r['Driver Net Pay'])}</td>
            <td class="pnl-num pnl-ded">{fmt_acc_ded(r['Maint. & Vouchers'])}</td>
            <td class="pnl-num pnl-cost-tot">{fmt_acc_ded(r['Total Operating Cost'])}</td>
            <td class="pnl-num {net_cls}">{net_str}</td>
            <td class="pnl-center" style="font-weight:600;">{margin_str}</td>
        </tr>
    """

  tot_net_cls = "pnl-net" if tot_net >= 0 else "pnl-loss"
  tot_net_str = fmt_acc(tot_net) if tot_net >= 0 else fmt_acc_ded(abs(tot_net))
  tot_margin_str = f"{tot_margin:.1f}%" if tot_gross > 0 else "0.0%"

  return f"""
    <div class="pnl-table-wrap">
        <table class="pnl-table">
            <thead>
                <tr>
                    <th style="text-align:left; padding-left:12px;">Month</th>
                    <th>Trips</th>
                    <th>Gross Income (MMK)</th>
                    <th>(-) Diesel Cost (MMK)</th>
                    <th>(-) Driver Net Pay (MMK)</th>
                    <th>(-) Maint. &amp; Vouchers (MMK)</th>
                    <th>Total Operating Cost (MMK)</th>
                    <th>Owner Net Balance (MMK)</th>
                    <th>Margin %</th>
                </tr>
            </thead>
            <tbody>{rows_html}</tbody>
            <tfoot>
                <tr>
                    <td class="pnl-left" style="padding-left:12px;">YTD Total ({yr})</td>
                    <td class="pnl-center">{tot_trips}</td>
                    <td class="pnl-num pnl-gross">{fmt_acc(tot_gross)}</td>
                    <td class="pnl-num pnl-ded">{fmt_acc_ded(tot_dsl)}</td>
                    <td class="pnl-num pnl-ded">{fmt_acc_ded(tot_drv)}</td>
                    <td class="pnl-num pnl-ded">{fmt_acc_ded(tot_mnt)}</td>
                    <td class="pnl-num pnl-cost-tot">{fmt_acc_ded(tot_cost)}</td>
                    <td class="pnl-num {tot_net_cls}">{tot_net_str}</td>
                    <td class="pnl-center">{tot_margin_str}</td>
                </tr>
            </tfoot>
        </table>
    </div>
    """


def render_daily_trip_log_html(df_t):
  t_calc = filter_entry_trips(df_t)
  rows_html = ""
  t_cnt = 0
  s_base = s_fuel = s_emp = s_empn = s_no = s_do = s_gross = s_dsl = s_net = (
      s_comm
  ) = 0.0

  if t_calc.empty:
    rows_html = (
        '<tr><td colspan="15" class="pnl-center" style="padding:18px;'
        ' color:#64748B;">No trip entries recorded yet.</td></tr>'
    )
  else:
    for idx, r in t_calc.iterrows():
      st_val = safe_str(r.get("Status"), "Trip")
      is_trip = st_val == "Trip"
      if is_trip:
        t_cnt += 1
        pill = '<span class="status-pill-trip">Trip</span>'
      elif st_val == "Maintenance":
        pill = '<span class="status-pill-maint">Maint.</span>'
      else:
        pill = '<span class="status-pill-off">Off</span>'

      b = float(r.get("Base Rate", 0) or 0)
      f = float(r.get("Fuel Extra", 0) or 0)
      e = float(r.get("Empty", 0) or 0)
      en = float(r.get("Empty Night", 0) or 0)
      no = float(r.get("Night Over", 0) or 0)
      do = float(r.get("Day Over", 0) or 0)
      g = b + f + e + en + no + do
      d = float(r.get("Diesel", 0) or 0)
      nb = g - d
      cm = float(r.get("Driver Comm.", 0) or 0)

      s_base += b
      s_fuel += f
      s_emp += e
      s_empn += en
      s_no += no
      s_do += do
      s_gross += g
      s_dsl += d
      s_net += nb
      s_comm += cm

      dt_v = r.get("Date")
      dt_str = (
          dt_v.strftime("%d-%m-%Y")
          if hasattr(dt_v, "strftime")
          else str(dt_v or "")
      )
      nb_cls = "pnl-net" if nb >= 0 else "pnl-loss"
      nb_str = fmt_acc(nb) if nb >= 0 else fmt_acc_ded(abs(nb))

      rows_html += f"""
            <tr>
                <td class="pnl-center">{idx + 1}</td>
                <td class="pnl-center">{esc_html(dt_str)}</td>
                <td class="pnl-center">{pill}</td>
                <td class="pnl-left" style="white-space:normal; min-width:140px;">{esc_html(r.get('Route (Warehouse)'))}</td>
                <td class="pnl-num">{fmt_acc(b)}</td>
                <td class="pnl-num">{fmt_acc(f)}</td>
                <td class="pnl-num">{fmt_acc(e)}</td>
                <td class="pnl-num">{fmt_acc(en)}</td>
                <td class="pnl-num">{fmt_acc(no)}</td>
                <td class="pnl-num">{fmt_acc(do)}</td>
                <td class="pnl-num pnl-gross">{fmt_acc(g)}</td>
                <td class="pnl-num pnl-ded-bg">{fmt_acc_ded(d)}</td>
                <td class="pnl-num {nb_cls}">{nb_str}</td>
                <td class="pnl-num">{fmt_acc(cm)}</td>
                <td class="pnl-left" style="white-space:normal; min-width:100px;">{esc_html(r.get('Remark') or '-')}</td>
            </tr>
      """

  tot_nb_cls = "pnl-net" if s_net >= 0 else "pnl-loss"
  tot_nb_str = fmt_acc(s_net) if s_net >= 0 else fmt_acc_ded(abs(s_net))

  table_html = f"""
    <div class="pnl-table-wrap">
        <table class="pnl-table">
            <thead>
                <tr>
                    <th style="width:36px;">No.</th>
                    <th>Date</th>
                    <th>Status</th>
                    <th style="text-align:left;">Route (Warehouse)</th>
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
                    <th style="text-align:left;">Remark</th>
                </tr>
            </thead>
            <tbody>{rows_html}</tbody>
            <tfoot>
                <tr>
                    <td class="pnl-center">{t_cnt}</td>
                    <td class="pnl-left" colspan="3">TOTAL (MMK)</td>
                    <td class="pnl-num">{fmt_acc(s_base)}</td>
                    <td class="pnl-num">{fmt_acc(s_fuel)}</td>
                    <td class="pnl-num">{fmt_acc(s_emp)}</td>
                    <td class="pnl-num">{fmt_acc(s_empn)}</td>
                    <td class="pnl-num">{fmt_acc(s_no)}</td>
                    <td class="pnl-num">{fmt_acc(s_do)}</td>
                    <td class="pnl-num pnl-gross">{fmt_acc(s_gross)}</td>
                    <td class="pnl-num pnl-ded-bg">{fmt_acc_ded(s_dsl)}</td>
                    <td class="pnl-num {tot_nb_cls}">{tot_nb_str}</td>
                    <td class="pnl-num">{fmt_acc(s_comm)}</td>
                    <td class="pnl-left">-</td>
                </tr>
            </tfoot>
        </table>
    </div>
    <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap:12px; margin-bottom:14px;">
        <div class="strip-card">
            <div>
                <div class="strip-lbl">Total Trips</div>
                <div class="strip-val">{t_cnt} Trips</div>
            </div>
        </div>
        <div class="strip-card strip-card-blue">
            <div>
                <div class="strip-lbl" style="color:#1E40AF;">Gross Income</div>
                <div class="strip-val" style="color:#1D4ED8;">{s_gross:,.0f} MMK</div>
            </div>
        </div>
        <div class="strip-card strip-card-red">
            <div>
                <div class="strip-lbl" style="color:#991B1B;">Diesel Cost</div>
                <div class="strip-val" style="color:#DC2626;">({s_dsl:,.0f}) MMK</div>
            </div>
        </div>
        <div class="strip-card strip-card-green">
            <div>
                <div class="strip-lbl" style="color:#166534;">Net Op Balance</div>
                <div class="strip-val" style="color:#15803D;">{tot_nb_str} MMK</div>
            </div>
        </div>
    </div>
    """
  return table_html


# =========================================================
# PAGE 1: EXECUTIVE DASHBOARD
# =========================================================
if nav_page == "Executive Dashboard" and is_admin:
  st.markdown(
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
                    ယာဉ်အားလုံး၏ လစဉ် / နှစ်စဉ် ဝင်ငွေ၊ လည်ပတ်မှုကုန်ကျစရိတ်နှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက် (Accounting Structure)
                </div>
            </div>
        </div>
    </div>
    """,
      unsafe_allow_html=True,
  )

  dash_mode = st.radio(
      "Statement Period",
      options=["Monthly Statement", f"Yearly Statement ({sel_year})"],
      horizontal=True,
      key="dash_period_mode",
  )

  df_yr = get_fleet_yearly_summary_df(sel_year)

  if dash_mode.startswith("Yearly"):
    tot_trips = int(df_yr["Trips"].sum())
    tot_gross = float(df_yr["Gross Income"].sum())
    tot_diesel = float(df_yr["Diesel Cost"].sum())
    tot_driver = float(df_yr["Driver Net Pay"].sum())
    tot_maint = float(df_yr["Maint. & Vouchers"].sum())
    tot_cost = tot_diesel + tot_driver + tot_maint
    tot_net = float(df_yr["Owner Net Balance"].sum())
    overall_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0

    yk1, yk2, yk3, yk4 = st.columns(4)
    with yk1:
      st.markdown(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Total Trips ({sel_year})</div>
              <div class="kpi-value">{tot_trips:,} Trips</div>
              <div class="kpi-sub"><span class="badge-blue">Active across all vehicles</span></div>
          </div>
          """,
          unsafe_allow_html=True,
      )
    with yk2:
      st.markdown(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Gross Revenue ({sel_year})</div>
              <div class="kpi-value">{tot_gross:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
              <div class="kpi-sub"><span class="badge-green">Trip + Extra Charges</span></div>
          </div>
          """,
          unsafe_allow_html=True,
      )
    with yk3:
      cost_ratio = (tot_cost / tot_gross * 100) if tot_gross > 0 else 0.0
      st.markdown(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Total Operating Cost</div>
              <div class="kpi-value">{tot_cost:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
              <div class="kpi-sub"><span class="badge-amber">{cost_ratio:.1f}% of Gross Revenue</span></div>
          </div>
          """,
          unsafe_allow_html=True,
      )
    with yk4:
      badge_cls = "badge-green" if tot_net >= 0 else "badge-red"
      st.markdown(
          f"""
          <div class="kpi-card">
              <div class="kpi-title">Owner Net Profit</div>
              <div class="kpi-value" style="color:#059669;">{tot_net:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
              <div class="kpi-sub"><span class="{badge_cls}">Margin: {overall_margin:.1f}%</span></div>
          </div>
          """,
          unsafe_allow_html=True,
      )

    with st.container(border=True):
      st.markdown(
          f'<div class="section-header">Yearly Financial Performance Comparison (Jan - Dec {sel_year})</div>',
          unsafe_allow_html=True,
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

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
      st.markdown(
          f'<div class="section-header">Yearly Financial Summary — YTD Income Statement (Jan - Dec {sel_year})</div>',
          unsafe_allow_html=True,
      )
      st.markdown(
          render_yearly_summary_html(df_yr, sel_year), unsafe_allow_html=True
      )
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

    k1, k2, k3, k4 = st.columns(4)
    with k1:
      st.markdown(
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
          """,
          unsafe_allow_html=True,
      )
    with k2:
      st.markdown(
          f"""
          <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between;">
              <div>
                  <div class="kpi-title">Total Gross Revenue</div>
                  <div class="kpi-value">{tot_gross:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
                  <div class="kpi-sub"><span class="badge-green">Trip + Extra Charges</span></div>
              </div>
              <div style="background:#ECFDF5; border:1px solid #A7F3D0; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#059669; flex-shrink:0;">
                  <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                      <polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/>
                      <polyline points="16 7 22 7 22 13"/>
                  </svg>
              </div>
          </div>
          """,
          unsafe_allow_html=True,
      )
    with k3:
      cost_ratio = (tot_cost / tot_gross * 100) if tot_gross > 0 else 0.0
      st.markdown(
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
          """,
          unsafe_allow_html=True,
      )
    with k4:
      badge_cls = "badge-green" if tot_net >= 0 else "badge-red"
      st.markdown(
          f"""
          <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between;">
              <div>
                  <div class="kpi-title">Owner Net Profit</div>
                  <div class="kpi-value" style="color:#059669;">{tot_net:,.0f} <span style="font-size:0.85rem;color:#64748B;">MMK</span></div>
                  <div class="kpi-sub"><span class="{badge_cls}">Net Margin: {overall_margin:.1f}%</span></div>
              </div>
              <div style="background:#ECFDF5; border:1px solid #A7F3D0; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#10B981; flex-shrink:0;">
                  <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                      <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10"/>
                      <path d="m9 12 2 2 4-4"/>
                  </svg>
              </div>
          </div>
          """,
          unsafe_allow_html=True,
      )

    ch1, ch2 = st.columns([1.45, 1])
    with ch1:
      with st.container(border=True):
        st.markdown(
            '<div class="section-header">Vehicle Performance (ယာဉ်တစ်စီးချင်း'
            " ဝင်ငွေနှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက်)</div>",
            unsafe_allow_html=True,
        )
        if not df_sum.empty and df_sum["Gross Income"].sum() > 0:
          fig_bar = go.Figure()
          fig_bar.add_trace(
              go.Bar(
                  name="Gross Income",
                  x=df_sum["Vehicle No."],
                  y=df_sum["Gross Income"],
                  marker_color="#2563EB",
              )
          )
          fig_bar.add_trace(
              go.Bar(
                  name="Diesel Cost",
                  x=df_sum["Vehicle No."],
                  y=df_sum["Diesel Cost"],
                  marker_color="#F59E0B",
              )
          )
          fig_bar.add_trace(
              go.Bar(
                  name="Owner Net Balance",
                  x=df_sum["Vehicle No."],
                  y=df_sum["Owner Net Balance"],
                  marker_color="#10B981",
              )
          )
          fig_bar.update_layout(
              barmode="group",
              height=310,
              margin=dict(l=10, r=10, t=10, b=10),
              paper_bgcolor="rgba(0,0,0,0)",
              plot_bgcolor="rgba(0,0,0,0)",
              legend=dict(
                  orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1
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
        st.markdown(
            '<div class="section-header">Cost Breakdown (ကုန်ကျစရိတ်'
            " အချိုးအစားခွဲခြမ်းစိတ်ဖြာမှု)</div>",
            unsafe_allow_html=True,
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
              hole=0.60,
              color_discrete_sequence=["#F59E0B", "#3B82F6", "#EF4444"],
          )
          fig_pie.update_layout(
              height=310,
              margin=dict(l=10, r=10, t=10, b=10),
              paper_bgcolor="rgba(0,0,0,0)",
              annotations=[
                  dict(
                      text=f"<b>{tot_cost:,.0f} MMK</b><br><span style='font-size:11px;color:#64748B;'>Total Cost</span>",
                      x=0.5,
                      y=0.5,
                      font_size=13,
                      showarrow=False,
                  )
              ],
              legend=dict(
                  orientation="h",
                  yanchor="bottom",
                  y=-0.15,
                  xanchor="center",
                  x=0.5,
              ),
          )
          st.plotly_chart(fig_pie, use_container_width=True)
        else:
          st.info("ကုန်ကျစရိတ် အချက်အလက် မရှိသေးပါ။")

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
      st.markdown(
          '<div class="section-header">Fleet Summary Matrix — Monthly'
          " Statement (Accounting P&amp;L Format)</div>",
          unsafe_allow_html=True,
      )
      st.markdown(render_fleet_summary_html(df_sum), unsafe_allow_html=True)

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
      st.markdown(
          f'<div class="section-header">Yearly Financial Summary — YTD Income Statement (Jan - Dec {sel_year})</div>',
          unsafe_allow_html=True,
      )
      st.markdown(
          render_yearly_summary_html(df_yr, sel_year), unsafe_allow_html=True
      )


# =========================================================
# PAGE 2: DAILY OPERATIONS
# =========================================================
elif nav_page == "Daily Operations":
  sal_setting = load_salary_setting(
      month_year, selected_vehicle, default_driver, default_owner, default_sal
  )

  st.markdown(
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
    """,
      unsafe_allow_html=True,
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

  trips_ed_key = f"trips_ed_{selected_vehicle}_{month_year}"
  exp_ed_key = f"exp_ed_{selected_vehicle}_{month_year}"

  with st.expander(
      "+ Quick Add Trip (ဂိုဒေါင်လမ်းကြောင်း ရွေးရုံဖြင့် နှုန်းထား"
      " အလိုအလျောက်ဖြည့်ရန်)",
      expanded=False,
  ):
    route_options = [
        "Custom Route (ကိုယ်တိုင်ရိုက်ထည့်ရန်)"
    ] + routes_df["Route Name"].tolist()
    sel_route_preset = st.selectbox(
        "Select Warehouse Route Preset", options=route_options
    )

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
      q_status = qc2.selectbox(
          "Status", options=["Trip", "Maintenance", "Off/Leave"]
      )
      q_route = qc3.text_input("Route (Warehouse)", value=preset_route_text)
      q_diesel = qc4.number_input(
          "Diesel (MMK)", min_value=0, step=5000, value=0
      )

      qf1, qf2, qf3, qf4, qf5, qf6 = st.columns(6)
      q_base = qf1.number_input(
          "Base Rate", min_value=0, step=5000, value=preset_base
      )
      q_fuel = qf2.number_input(
          "Fuel Extra", min_value=0, step=5000, value=preset_fuel
      )
      q_emp = qf3.number_input("Empty", min_value=0, step=5000, value=0)
      q_emp_n = qf4.number_input("Empty Night", min_value=0, step=5000, value=0)
      q_night = qf5.number_input("Night Over", min_value=0, step=5000, value=0)
      q_day = qf6.number_input("Day Over", min_value=0, step=5000, value=0)

      qb1, qb2 = st.columns([1, 3])
      q_comm = qb1.number_input(
          "Driver Comm.", min_value=0, step=5000, value=preset_comm
      )
      q_rem = qb2.text_input(
          "Remark", placeholder="ဥပမာ - ညအိပ်စောင့်၊ ဂိတ်ကြေး..."
      )

      st.markdown('<div class="btn-royal-marker"></div>', unsafe_allow_html=True)
      if st.form_submit_button(
          "+ Add Trip & Save to Cloud", use_container_width=True
      ):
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
        st.session_state.pop(trips_ed_key, None)
        st.toast("ခရီးစဉ်အသစ်ကို Cloud Database ထဲသို့ သိမ်းဆည်းပြီးပါပြီ!")
        st.rerun()

  db_trips = db_trips_raw.copy()
  if db_trips.empty:
    db_trips = pd.DataFrame([{
        "Date": date.today(),
        "Status": "Trip",
        "Route (Warehouse)": "",
        "Base Rate": 0.0,
        "Fuel Extra": 0.0,
        "Empty": 0.0,
        "Empty Night": 0.0,
        "Night Over": 0.0,
        "Day Over": 0.0,
        "Diesel": 0.0,
        "Driver Comm.": 0.0,
        "Remark": "",
    }])
  db_trips_view = db_trips.copy()
  db_trips_view.insert(0, "Sr. No.", range(1, len(db_trips_view) + 1))

  with st.container(border=True):
    st.markdown(
        """
        <div class="section-header">
            <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563EB" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                <rect x="3" y="4" width="18" height="18" rx="2" ry="2"/>
                <line x1="16" y1="2" x2="16" y2="6"/>
                <line x1="8" y1="2" x2="8" y2="6"/>
                <line x1="3" y1="10" x2="21" y2="10"/>
            </svg>
            နေ့စဉ် ခရီးစဉ်မှတ်တမ်းဇယား (Daily Trip Log — Accounting View)
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(render_daily_trip_log_html(db_trips_raw), unsafe_allow_html=True)

    with st.expander("✏️ Edit Daily Trip Log Table (Spreadsheet Editor)", expanded=False):
      edited_t_raw = st.data_editor(
          db_trips_view,
          num_rows="dynamic",
          use_container_width=True,
          hide_index=True,
          column_config={
              "Sr. No.": st.column_config.NumberColumn(
                  "Sr. No.", disabled=True, width="small"
              ),
              "Date": st.column_config.DateColumn(
                  "Date", format="DD-MM-YYYY", required=True
              ),
              "Status": st.column_config.SelectboxColumn(
                  "Status",
                  options=["Trip", "Maintenance", "Off/Leave"],
                  required=True,
              ),
              "Route (Warehouse)": st.column_config.TextColumn(
                  "Route (Warehouse)", width="medium"
              ),
              "Base Rate": st.column_config.NumberColumn(
                  "Base Rate", min_value=0, step=1000, format="localized"
              ),
              "Fuel Extra": st.column_config.NumberColumn(
                  "Fuel Extra", min_value=0, step=1000, format="localized"
              ),
              "Empty": st.column_config.NumberColumn(
                  "Empty", min_value=0, step=1000, format="localized"
              ),
              "Empty Night": st.column_config.NumberColumn(
                  "Empty Night", min_value=0, step=1000, format="localized"
              ),
              "Night Over": st.column_config.NumberColumn(
                  "Night Over", min_value=0, step=1000, format="localized"
              ),
              "Day Over": st.column_config.NumberColumn(
                  "Day Over", min_value=0, step=1000, format="localized"
              ),
              "Diesel": st.column_config.NumberColumn(
                  "Diesel", min_value=0, step=1000, format="localized"
              ),
              "Driver Comm.": st.column_config.NumberColumn(
                  "Driver Comm.", min_value=0, step=1000, format="localized"
              ),
              "Remark": st.column_config.TextColumn("Remark", width="medium"),
          },
          key=trips_ed_key,
      )
      edited_t = edited_t_raw.drop(columns=["Sr. No."], errors="ignore")

    if len(edited_t) > 0:
      with st.expander("Edit / Delete Selected Trip Line", expanded=False):
        trip_row_labels = [
            f"Sr. {idx + 1}: {r.get('Date', '')} |"
            f" {safe_str(r.get('Status'))} |"
            f" {safe_str(r.get('Route (Warehouse)')) or '(No Route)'} (Base:"
            f" {safe_int(r.get('Base Rate', 0), 0):,})"
            for idx, r in edited_t.iterrows()
        ]
        sel_trip_idx = st.selectbox(
            "Select Trip Line to Edit",
            options=list(range(len(edited_t))),
            format_func=lambda i: trip_row_labels[i],
            key=f"sel_edit_trip_{selected_vehicle}_{month_year}",
        )
        sel_trip_idx = min(sel_trip_idx, len(edited_t) - 1)
        sel_row = edited_t.iloc[sel_trip_idx]

        with st.form(
            f"edit_selected_trip_form_{selected_vehicle}_{month_year}_{sel_trip_idx}"
        ):
          ec1, ec2, ec3, ec4 = st.columns([1, 1, 2, 1])
          cur_dt = (
              pd.to_datetime(sel_row.get("Date")).date()
              if pd.notna(sel_row.get("Date"))
              else date.today()
          )
          ed_date = ec1.date_input("Date", value=cur_dt)
          st_opts = ["Trip", "Maintenance", "Off/Leave"]
          cur_st = safe_str(sel_row.get("Status"), "Trip")
          ed_status = ec2.selectbox(
              "Status",
              options=st_opts,
              index=st_opts.index(cur_st) if cur_st in st_opts else 0,
          )
          ed_route = ec3.text_input(
              "Route (Warehouse)",
              value=safe_str(sel_row.get("Route (Warehouse)")),
          )
          ed_diesel = ec4.number_input(
              "Diesel (MMK)",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Diesel", 0), 0),
          )

          ef1, ef2, ef3, ef4, ef5, ef6 = st.columns(6)
          ed_base = ef1.number_input(
              "Base Rate",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Base Rate", 0), 0),
          )
          ed_fuel = ef2.number_input(
              "Fuel Extra",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Fuel Extra", 0), 0),
          )
          ed_emp = ef3.number_input(
              "Empty",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Empty", 0), 0),
          )
          ed_emp_n = ef4.number_input(
              "Empty Night",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Empty Night", 0), 0),
          )
          ed_night = ef5.number_input(
              "Night Over",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Night Over", 0), 0),
          )
          ed_day = ef6.number_input(
              "Day Over",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Day Over", 0), 0),
          )

          eb1, eb2 = st.columns([1, 3])
          ed_comm = eb1.number_input(
              "Driver Comm.",
              min_value=0,
              step=5000,
              value=safe_int(sel_row.get("Driver Comm.", 0), 0),
          )
          ed_rem = eb2.text_input(
              "Remark", value=safe_str(sel_row.get("Remark"))
          )

          btn_c1, btn_c2 = st.columns([3, 1])
          with btn_c1:
            st.markdown(
                '<div class="btn-amber-marker"></div>', unsafe_allow_html=True
            )
            update_btn = st.form_submit_button(
                "✓ Update Selected Line", use_container_width=True
            )
          with btn_c2:
            st.markdown(
                '<div class="btn-danger-marker"></div>', unsafe_allow_html=True
            )
            delete_btn = st.form_submit_button(
                "Delete Line", use_container_width=True
            )

          if update_btn:
            updated_df = edited_t.copy()
            updated_df.iloc[sel_trip_idx] = {
                "Date": ed_date,
                "Status": ed_status,
                "Route (Warehouse)": ed_route,
                "Base Rate": ed_base,
                "Fuel Extra": ed_fuel,
                "Empty": ed_emp,
                "Empty Night": ed_emp_n,
                "Night Over": ed_night,
                "Day Over": ed_day,
                "Diesel": ed_diesel,
                "Driver Comm.": ed_comm,
                "Remark": ed_rem,
            }
            save_trips_for_vehicle_month(
                month_year,
                selected_vehicle,
                driver_input,
                updated_df,
                actor=current_user,
            )
            st.session_state.pop(trips_ed_key, None)
            st.toast(f"Sr. {sel_trip_idx + 1} ကို ပြင်ဆင်ပြီးပါပြီ!")
            st.rerun()

          if delete_btn:
            updated_df = edited_t.drop(
                edited_t.index[sel_trip_idx]
            ).reset_index(drop=True)
            save_trips_for_vehicle_month(
                month_year,
                selected_vehicle,
                driver_input,
                updated_df,
                actor=current_user,
            )
            st.session_state.pop(trips_ed_key, None)
            st.toast(f"Sr. {sel_trip_idx + 1} ကို ဖျက်လိုက်ပါပြီ!")
            st.rerun()

  st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
  with st.expander("+ Quick Add Maintenance & Voucher", expanded=False):
    exp_preset_options = [
        "Custom Expense (ကိုယ်တိုင်ရိုက်ထည့်ရန်)"
    ] + exp_presets_df["Preset Name"].tolist()
    sel_exp_preset = st.selectbox(
        "Select Expense / Maintenance Preset", options=exp_preset_options
    )

    preset_cat, preset_desc, preset_amt = "Repair/Service", "", 0
    if sel_exp_preset != "Custom Expense (ကိုယ်တိုင်ရိုက်ထည့်ရန်)":
      e_match = exp_presets_df[
          exp_presets_df["Preset Name"] == sel_exp_preset
      ].iloc[0]
      preset_cat = str(e_match["Category"])
      preset_desc = str(e_match["Description"])
      preset_amt = int(e_match["Default Amount"])

    cat_list = [
        "Repair/Service",
        "Spare Parts/Tyre",
        "YCDC/Gate Fee",
        "Other Expense",
    ]
    default_cat_idx = cat_list.index(preset_cat) if preset_cat in cat_list else 0

    with st.form("quick_expense_form", clear_on_submit=True):
      ec1, ec2, ec3 = st.columns([1, 1.2, 2])
      e_date = ec1.date_input("Date", value=date.today())
      e_cat = ec2.selectbox("Category", options=cat_list, index=default_cat_idx)
      e_desc = ec3.text_input(
          "Description",
          value=preset_desc,
          placeholder="ဥပမာ - အင်ဂျင်ဝိုင်လဲခြင်း၊ တာယာဖာခြင်း...",
      )

      eb1, eb2 = st.columns([1, 1])
      e_voucher = eb1.text_input("Voucher No.", placeholder="ဥပမာ - V-001")
      e_amount = eb2.number_input(
          "Amount (MMK)", min_value=0, step=1000, value=preset_amt
      )

      st.markdown('<div class="btn-royal-marker"></div>', unsafe_allow_html=True)
      if st.form_submit_button(
          "Add Expense & Save to Cloud", use_container_width=True
      ):
        insert_single_expense(
            month_year,
            selected_vehicle,
            {
                "Date": e_date,
                "Category": e_cat,
                "Description": e_desc,
                "Voucher No.": e_voucher,
                "Amount": e_amount,
            },
            actor=current_user,
        )
        st.session_state.pop(exp_ed_key, None)
        st.toast("ကားပြင်စရိတ် / ဘောက်ချာအသစ်ကို သိမ်းဆည်းပြီးပါပြီ!")
        st.rerun()

  col_exp, col_fin = st.columns([1.45, 1])
  with col_exp:
    with st.container(border=True):
      st.markdown(
          """
            <div class="section-header">
                <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#D97706" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>
                </svg>
                ကားပြင်စရိတ်နှင့် ဘောက်ချာများ (Maintenance & Vouchers)
            </div>
            """,
          unsafe_allow_html=True,
      )
      db_exp = db_exp_raw.copy()
      if db_exp.empty:
        db_exp = pd.DataFrame([{
            "Date": date.today(),
            "Category": "Repair/Service",
            "Description": "",
            "Voucher No.": "",
            "Amount": 0.0,
        }])
      db_exp_view = db_exp.copy()
      db_exp_view.insert(0, "Sr. No.", range(1, len(db_exp_view) + 1))

      edited_e_raw = st.data_editor(
          db_exp_view,
          num_rows="dynamic",
          use_container_width=True,
          hide_index=True,
          column_config={
              "Sr. No.": st.column_config.NumberColumn(
                  "Sr. No.", disabled=True, width="small"
              ),
              "Date": st.column_config.DateColumn("Date", format="DD-MM-YYYY"),
              "Category": st.column_config.SelectboxColumn(
                  "Category",
                  options=[
                      "Repair/Service",
                      "Spare Parts/Tyre",
                      "YCDC/Gate Fee",
                      "Other Expense",
                  ],
              ),
              "Description": st.column_config.TextColumn("Description"),
              "Voucher No.": st.column_config.TextColumn("Voucher No."),
              "Amount": st.column_config.NumberColumn(
                  "Amount (MMK)", min_value=0, step=1000, format="localized"
              ),
          },
          key=exp_ed_key,
      )
      edited_e = edited_e_raw.drop(columns=["Sr. No."], errors="ignore")

      # Accounting Total Line for Maintenance & Vouchers
      e_calc = filter_entry_expenses(edited_e)
      e_cnt_tot = len(e_calc)
      e_amt_tot = float(e_calc["Amount"].sum()) if not e_calc.empty else 0.0

      st.markdown(
          f"""
          <div class="acc-total-wrap">
              <table class="acc-total-table">
                  <tr>
                      <td class="acc-lbl" style="text-align:center; width:110px;">{e_cnt_tot} Vouchers</td>
                      <td class="acc-lbl" style="text-align:right;">TOTAL MAINTENANCE &amp; OTHER EXPENSES (MMK)</td>
                      <td class="acc-expense" style="background:#FEF2F2; width:160px;">({e_amt_tot:,.0f}) MMK</td>
                  </tr>
              </table>
          </div>
          """,
          unsafe_allow_html=True,
      )

      if len(edited_e) > 0:
        with st.expander("Edit / Delete Selected Voucher Line", expanded=False):
          exp_row_labels = [
              f"Sr. {idx + 1}: {r.get('Date', '')} |"
              f" {safe_str(r.get('Description')) or '(No Desc)'}"
              f" ({safe_int(r.get('Amount', 0), 0):,} MMK)"
              for idx, r in edited_e.iterrows()
          ]
          sel_exp_idx = st.selectbox(
              "Select Voucher Line",
              options=list(range(len(edited_e))),
              format_func=lambda i: exp_row_labels[i],
              key=f"sel_edit_exp_{selected_vehicle}_{month_year}",
          )
          sel_exp_idx = min(sel_exp_idx, len(edited_e) - 1)
          sel_erow = edited_e.iloc[sel_exp_idx]
          with st.form(
              f"edit_selected_exp_form_{selected_vehicle}_{month_year}_{sel_exp_idx}"
          ):
            xc1, xc2 = st.columns(2)
            cur_edt = (
                pd.to_datetime(sel_erow.get("Date")).date()
                if pd.notna(sel_erow.get("Date"))
                else date.today()
            )
            xe_date = xc1.date_input("Date", value=cur_edt)
            xcat_opts = [
                "Repair/Service",
                "Spare Parts/Tyre",
                "YCDC/Gate Fee",
                "Other Expense",
            ]
            cur_xcat = safe_str(sel_erow.get("Category"), "Repair/Service")
            xe_cat = xc2.selectbox(
                "Category",
                options=xcat_opts,
                index=xcat_opts.index(cur_xcat) if cur_xcat in xcat_opts else 0,
            )

            xe_desc = st.text_input(
                "Description", value=safe_str(sel_erow.get("Description"))
            )
            xb1, xb2 = st.columns(2)
            xe_vouch = xb1.text_input(
                "Voucher No.", value=safe_str(sel_erow.get("Voucher No."))
            )
            xe_amt = xb2.number_input(
                "Amount (MMK)",
                min_value=0,
                step=1000,
                value=safe_int(sel_erow.get("Amount", 0), 0),
            )

            u_eb1, u_eb2 = st.columns([3, 1])
            with u_eb1:
              st.markdown(
                  '<div class="btn-amber-marker"></div>',
                  unsafe_allow_html=True,
              )
              up_ebtn = st.form_submit_button(
                  "Update Voucher", use_container_width=True
              )
            with u_eb2:
              st.markdown(
                  '<div class="btn-danger-marker"></div>',
                  unsafe_allow_html=True,
              )
              del_ebtn = st.form_submit_button(
                  "Delete", use_container_width=True
              )

            if up_ebtn:
              up_edf = edited_e.copy()
              up_edf.iloc[sel_exp_idx] = {
                  "Date": xe_date,
                  "Category": xe_cat,
                  "Description": xe_desc,
                  "Voucher No.": xe_vouch,
                  "Amount": xe_amt,
              }
              save_expenses_for_vehicle_month(
                  month_year, selected_vehicle, up_edf, actor=current_user
              )
              st.session_state.pop(exp_ed_key, None)
              st.toast("ဘောက်ချာလိုင်းကို ပြင်ဆင်ပြီးပါပြီ!")
              st.rerun()
            if del_ebtn:
              up_edf = edited_e.drop(edited_e.index[sel_exp_idx]).reset_index(
                  drop=True
              )
              save_expenses_for_vehicle_month(
                  month_year, selected_vehicle, up_edf, actor=current_user
              )
              st.session_state.pop(exp_ed_key, None)
              st.toast("ဘောက်ချာလိုင်းကို ဖျက်လိုက်ပါပြီ!")
              st.rerun()

  data_changed = False
  if not dfs_are_equal(edited_t, db_trips):
    save_trips_for_vehicle_month(
        month_year, selected_vehicle, driver_input, edited_t, actor=current_user
    )
    st.session_state.pop(trips_ed_key, None)
    data_changed = True
  if not dfs_are_equal(edited_e, db_exp):
    save_expenses_for_vehicle_month(
        month_year, selected_vehicle, edited_e, actor=current_user
    )
    st.session_state.pop(exp_ed_key, None)
    data_changed = True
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
    data_changed = True

  if data_changed:
    st.rerun()

  df_t_num = filter_entry_trips(edited_t)
  trips_cnt = (
      int((df_t_num["Status"] == "Trip").sum()) if not df_t_num.empty else 0
  )
  gross_inc = (
      float(
          df_t_num[[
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
      if not df_t_num.empty
      else 0.0
  )
  tot_dsl = float(df_t_num["Diesel"].sum()) if not df_t_num.empty else 0.0
  net_op = gross_inc - tot_dsl
  tot_comm = (
      float(df_t_num["Driver Comm."].sum()) if not df_t_num.empty else 0.0
  )
  tot_drv = tot_comm + b_sal_in - d_ded_in
  tot_mnt = float(filter_entry_expenses(edited_e)["Amount"].sum())
  own_net = net_op - tot_drv - tot_mnt

  with col_fin:
    st.markdown(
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
                    <td style="padding:7px 0; text-align:right; font-weight:600;">{trips_cnt} Trips</td>
                </tr>
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">1. Gross Trip Income</td>
                    <td style="padding:7px 0; text-align:right; font-weight:600;">{gross_inc:,.0f} MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">2. (-) Total Diesel Cost</td>
                    <td style="padding:7px 0; text-align:right; color:#DC2626;">({tot_dsl:,.0f}) MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #E2E8F0; background:#F8FAFC;">
                    <td style="padding:7px 4px; font-weight:700;">3. Net Operating Balance</td>
                    <td style="padding:7px 4px; text-align:right; font-weight:700;">{net_op:,.0f} MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #F1F5F9;">
                    <td style="padding:7px 0; color:#475569;">4. (-) Driver Net Pay (Comm + Sal - Ded)</td>
                    <td style="padding:7px 0; text-align:right; color:#DC2626;">({tot_drv:,.0f}) MMK</td>
                </tr>
                <tr style="border-bottom:1px solid #E2E8F0;">
                    <td style="padding:7px 0; color:#475569;">5. (-) Maintenance & Vouchers</td>
                    <td style="padding:7px 0; text-align:right; color:#DC2626;">({tot_mnt:,.0f}) MMK</td>
                </tr>
                <tr style="background:#ECFDF5;">
                    <td style="padding:11px 6px; font-weight:800; color:#166534; font-size:0.98rem;">OWNER NET BALANCE</td>
                    <td style="padding:11px 6px; text-align:right; font-weight:800; color:#166534; font-size:1.08rem;">{own_net:,.0f} MMK</td>
                </tr>
            </table>
        </div>
        """,
        unsafe_allow_html=True,
    )


# =========================================================
# PAGE 3: FLEET & RATE MASTER
# =========================================================
elif nav_page == "Fleet & Rate Master" and is_admin:
  st.markdown(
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
    """,
      unsafe_allow_html=True,
  )

  mk1, mk2, mk3 = st.columns(3, gap="medium")
  with mk1:
    st.markdown(
        f"""
        <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between; padding:16px 20px;">
            <div>
                <div class="kpi-title" style="margin-bottom:4px;">Registered Vehicles</div>
                <div class="kpi-value" style="font-size:1.45rem;">{len(vehicles_df)} Vehicles</div>
                <div class="kpi-sub" style="color:#64748B; margin-top:3px;">Active in Fleet</div>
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
        """,
        unsafe_allow_html=True,
    )

  with mk2:
    st.markdown(
        f"""
        <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between; padding:16px 20px;">
            <div>
                <div class="kpi-title" style="margin-bottom:4px;">Active Route Rates</div>
                <div class="kpi-value" style="font-size:1.45rem;">{len(routes_df)} Routes</div>
                <div class="kpi-sub" style="color:#64748B; margin-top:3px;">Warehouse presets</div>
            </div>
            <div style="background:#ECFDF5; border:1px solid #A7F3D0; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#059669; flex-shrink:0;">
                <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/>
                    <circle cx="12" cy="10" r="3"/>
                </svg>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

  with mk3:
    st.markdown(
        f"""
        <div class="kpi-card" style="display:flex; align-items:center; justify-content:space-between; padding:16px 20px;">
            <div>
                <div class="kpi-title" style="margin-bottom:4px;">Expense Presets</div>
                <div class="kpi-value" style="font-size:1.45rem;">{len(exp_presets_df)} Presets</div>
                <div class="kpi-sub" style="color:#64748B; margin-top:3px;">Standard maintenance</div>
            </div>
            <div style="background:#FFFBEB; border:1px solid #FDE68A; width:42px; height:42px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#D97706; flex-shrink:0;">
                <svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>
                </svg>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

  tab_veh, tab_routes, tab_exp = st.tabs([
      f"Vehicles & Salary ({len(vehicles_df)})",
      f"Warehouse Routes ({len(routes_df)})",
      f"Expense Presets ({len(exp_presets_df)})",
  ])

  with tab_veh:
    with st.container(border=True):
      sv_c1, sv_c2 = st.columns([2, 1], vertical_alignment="center")
      with sv_c1:
        veh_search = st.text_input(
            "Search vehicles",
            placeholder="Search vehicle no., owner, or driver...",
            label_visibility="collapsed",
            key="search_veh_master",
        )
      with sv_c2:
        st.markdown(
            "<div style='text-align:right; color:#64748B;"
            f" font-size:0.84rem;'>Showing <b>{len(vehicles_df)}</b>"
            " registered vehicles</div>",
            unsafe_allow_html=True,
        )

      with st.expander("+ Add New Vehicle", expanded=False):
        with st.form("add_veh_master_form", clear_on_submit=True):
          vc1, vc2 = st.columns(2)
          nv_no = vc1.text_input("Vehicle No. (ဥပမာ - 6D-6342)")
          nv_type = vc2.text_input("Vehicle Type (ဥပမာ - Container Truck)")
          vc3, vc4, vc5 = st.columns([1.2, 1.2, 1])
          nv_own = vc3.text_input("Owner Name", value="Ko Shein Mon")
          nv_drv = vc4.text_input("Default Driver")
          nv_sal = vc5.number_input(
              "Basic Salary (MMK)", min_value=0, step=10000, value=200000
          )
          st.markdown(
              '<div class="btn-royal-marker"></div>', unsafe_allow_html=True
          )
          if st.form_submit_button(
              "+ Save New Vehicle", use_container_width=True
          ):
            if nv_no.strip():
              conn = get_conn()
              try:
                cur = conn.cursor()
                cur.execute(
                    """
                                    INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary)
                                    VALUES (%s, %s, %s, %s, %s)
                                    ON CONFLICT (vehicle_no) DO UPDATE SET
                                        vehicle_type = EXCLUDED.vehicle_type,
                                        owner_name = EXCLUDED.owner_name,
                                        default_driver = EXCLUDED.default_driver,
                                        basic_salary = EXCLUDED.basic_salary
                                """,
                    (
                        nv_no.strip(),
                        nv_type.strip(),
                        nv_own.strip(),
                        nv_drv.strip(),
                        int(nv_sal),
                    ),
                )
                conn.commit()
                cur.close()
              except Exception:
                conn.rollback()
                raise
              finally:
                release_conn(conn)
              load_vehicles_df.clear()
              st.toast(f"ယာဉ်အမှတ် {nv_no.strip()} ထည့်သွင်းပြီးပါပြီ!")
              st.rerun()

      if veh_search.strip():
        q_v = veh_search.strip().lower()
        veh_display_df = vehicles_df[
            vehicles_df["Vehicle No."].astype(str).str.lower().str.contains(q_v)
            | vehicles_df["Vehicle Type"]
            .astype(str)
            .str.lower()
            .str.contains(q_v)
            | vehicles_df["Owner Name"]
            .astype(str)
            .str.lower()
            .str.contains(q_v)
            | vehicles_df["Default Driver"]
            .astype(str)
            .str.lower()
            .str.contains(q_v)
        ].copy()
      else:
        veh_display_df = vehicles_df.copy()

      veh_view = veh_display_df.copy()
      veh_view.insert(0, "Sr. No.", range(1, len(veh_view) + 1))

      if veh_search.strip():
        st.dataframe(
            veh_view,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn(
                    "Sr. No.", width="small"
                ),
                "Basic Salary": st.column_config.NumberColumn(
                    "Basic Salary (MMK)", format="localized"
                ),
            },
        )
      else:
        edited_v_raw = st.data_editor(
            veh_view,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn(
                    "Sr. No.", disabled=True, width="small"
                ),
                "Vehicle No.": st.column_config.TextColumn(
                    "Vehicle No.", required=True
                ),
                "Vehicle Type": st.column_config.TextColumn("Vehicle Type"),
                "Owner Name": st.column_config.TextColumn("Owner Name"),
                "Default Driver": st.column_config.TextColumn("Default Driver"),
                "Basic Salary": st.column_config.NumberColumn(
                    "Basic Salary (MMK)",
                    min_value=0,
                    step=10000,
                    format="localized",
                ),
            },
            key="master_veh_editor",
        )
        edited_v_master = edited_v_raw.drop(
            columns=["Sr. No."], errors="ignore"
        )
        if not dfs_are_equal(edited_v_master, vehicles_df):
          save_vehicles_df(edited_v_master, active_month_year=month_year)
          st.session_state.pop("master_veh_editor", None)
          st.toast("ယာဉ်စာရင်းနှင့် လစာနှုန်းထား ချက်ချင်း Updated ဖြစ်ပါပြီ!")
          st.rerun()

      if len(vehicles_df) > 0:
        with st.expander("Edit / Delete Vehicle & Driver Salary", expanded=False):
          v_labels = [
              f"Sr. {idx + 1}: {r['Vehicle No.']} | Driver:"
              f" {r['Default Driver'] or '-'} (Salary:"
              f" {safe_int(r['Basic Salary'], 0):,} MMK)"
              for idx, r in vehicles_df.iterrows()
          ]
          sel_v_idx = st.selectbox(
              "Select Vehicle to Edit",
              options=list(range(len(vehicles_df))),
              format_func=lambda i: v_labels[i],
              key="sel_v_master_edit",
          )
          sel_v_idx = min(sel_v_idx, len(vehicles_df) - 1)
          v_sel_row = vehicles_df.iloc[sel_v_idx]
          with st.form(f"edit_veh_master_form_{sel_v_idx}"):
            ev1, ev2 = st.columns(2)
            ev_no = ev1.text_input(
                "Vehicle No.", value=str(v_sel_row["Vehicle No."]), disabled=True
            )
            ev_type = ev2.text_input(
                "Vehicle Type", value=str(v_sel_row["Vehicle Type"] or "")
            )
            ev3, ev4, ev5 = st.columns([1.2, 1.2, 1])
            ev_own = ev3.text_input(
                "Owner Name", value=str(v_sel_row["Owner Name"] or "")
            )
            ev_drv = ev4.text_input(
                "Default Driver", value=str(v_sel_row["Default Driver"] or "")
            )
            ev_sal = ev5.number_input(
                "Basic Salary (MMK)",
                min_value=0,
                step=10000,
                value=safe_int(v_sel_row["Basic Salary"], 200000),
            )
            vb1, vb2 = st.columns([3, 1])
            with vb1:
              st.markdown(
                  '<div class="btn-emerald-marker"></div>',
                  unsafe_allow_html=True,
              )
              up_v = st.form_submit_button(
                  "Update & Sync Salary Immediately", use_container_width=True
              )
            with vb2:
              st.markdown(
                  '<div class="btn-danger-marker"></div>',
                  unsafe_allow_html=True,
              )
              del_v = st.form_submit_button("Delete", use_container_width=True)
            if up_v:
              up_vdf = vehicles_df.copy()
              up_vdf.iloc[sel_v_idx] = {
                  "Vehicle No.": ev_no,
                  "Vehicle Type": ev_type,
                  "Owner Name": ev_own,
                  "Default Driver": ev_drv,
                  "Basic Salary": ev_sal,
              }
              save_vehicles_df(up_vdf, active_month_year=month_year)
              st.session_state.pop("master_veh_editor", None)
              st.toast(
                  f"{ev_no} ၏ ယာဉ်မောင်းနှင့် လစာနှုန်းထား ({month_year}) Updated"
                  " ဖြစ်ပါပြီ!"
              )
              st.rerun()
            if del_v:
              up_vdf = vehicles_df.drop(vehicles_df.index[sel_v_idx]).reset_index(
                  drop=True
              )
              save_vehicles_df(up_vdf, active_month_year=month_year)
              st.session_state.pop("master_veh_editor", None)
              st.toast(f"{ev_no} ကို ဖျက်လိုက်ပါပြီ!")
              st.rerun()

  with tab_routes:
    with st.container(border=True):
      sr_c1, sr_c2 = st.columns([2, 1], vertical_alignment="center")
      with sr_c1:
        route_search = st.text_input(
            "Search routes",
            placeholder="Search warehouse or port route...",
            label_visibility="collapsed",
            key="search_route_master",
        )
      with sr_c2:
        st.markdown(
            "<div style='text-align:right; color:#64748B;"
            f" font-size:0.84rem;'>Showing <b>{len(routes_df)}</b> route rate"
            " cards</div>",
            unsafe_allow_html=True,
        )

      with st.expander("+ Add New Warehouse Route", expanded=False):
        with st.form("add_route_master_form", clear_on_submit=True):
          nr_name = st.text_input(
              "Route Name (ဥပမာ - East Dagon -> Asia World Port)"
          )
          rc1, rc2, rc3 = st.columns(3)
          nr_base = rc1.number_input(
              "Base Rate", min_value=0, step=5000, value=180000
          )
          nr_fuel = rc2.number_input(
              "Fuel Extra", min_value=0, step=5000, value=30000
          )
          nr_comm = rc3.number_input(
              "Driver Comm.", min_value=0, step=1000, value=15000
          )
          st.markdown(
              '<div class="btn-royal-marker"></div>', unsafe_allow_html=True
          )
          if st.form_submit_button("+ Save New Route", use_container_width=True):
            if nr_name.strip():
              conn = get_conn()
              try:
                cur = conn.cursor()
                cur.execute(
                    """
                                    INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm)
                                    VALUES (%s, %s, %s, %s)
                                    ON CONFLICT (route_name) DO UPDATE SET
                                        base_rate = EXCLUDED.base_rate,
                                        fuel_extra = EXCLUDED.fuel_extra,
                                        driver_comm = EXCLUDED.driver_comm
                                """,
                    (
                        nr_name.strip(),
                        float(nr_base),
                        float(nr_fuel),
                        float(nr_comm),
                    ),
                )
                conn.commit()
                cur.close()
              except Exception:
                conn.rollback()
                raise
              finally:
                release_conn(conn)
              load_routes_df.clear()
              st.toast(f"လမ်းကြောင်း '{nr_name.strip()}' ထည့်သွင်းပြီးပါပြီ!")
              st.rerun()

      if route_search.strip():
        q_r = route_search.strip().lower()
        routes_display_df = routes_df[
            routes_df["Route Name"].astype(str).str.lower().str.contains(q_r)
        ].copy()
      else:
        routes_display_df = routes_df.copy()

      routes_view = routes_display_df.copy()
      routes_view.insert(0, "Sr. No.", range(1, len(routes_view) + 1))

      if route_search.strip():
        st.dataframe(
            routes_view,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn(
                    "Sr. No.", width="small"
                ),
                "Base Rate": st.column_config.NumberColumn(
                    "Base Rate", format="localized"
                ),
                "Fuel Extra": st.column_config.NumberColumn(
                    "Fuel Extra", format="localized"
                ),
                "Driver Comm.": st.column_config.NumberColumn(
                    "Driver Comm.", format="localized"
                ),
            },
        )
      else:
        edited_r_raw = st.data_editor(
            routes_view,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn(
                    "Sr. No.", disabled=True, width="small"
                ),
                "Route Name": st.column_config.TextColumn(
                    "Route Name (Warehouse -> Port)", required=True
                ),
                "Base Rate": st.column_config.NumberColumn(
                    "Base Rate", min_value=0, step=5000, format="localized"
                ),
                "Fuel Extra": st.column_config.NumberColumn(
                    "Fuel Extra", min_value=0, step=5000, format="localized"
                ),
                "Driver Comm.": st.column_config.NumberColumn(
                    "Driver Comm.", min_value=0, step=1000, format="localized"
                ),
            },
            key="master_route_editor",
        )
        edited_r_master = edited_r_raw.drop(
            columns=["Sr. No."], errors="ignore"
        )
        if not dfs_are_equal(edited_r_master, routes_df):
          save_routes_df(edited_r_master)
          st.session_state.pop("master_route_editor", None)
          st.toast("လမ်းကြောင်း နှုန်းထားများ ချက်ချင်း Updated ဖြစ်ပါပြီ!")
          st.rerun()

      if len(routes_df) > 0:
        with st.expander("Edit / Delete Route Rate", expanded=False):
          r_labels = [
              f"Sr. {idx + 1}: {r['Route Name']} (Base:"
              f" {safe_int(r['Base Rate'], 0):,} MMK)"
              for idx, r in routes_df.iterrows()
          ]
          sel_r_idx = st.selectbox(
              "Select Route to Edit",
              options=list(range(len(routes_df))),
              format_func=lambda i: r_labels[i],
              key="sel_r_master_edit",
          )
          sel_r_idx = min(sel_r_idx, len(routes_df) - 1)
          r_sel_row = routes_df.iloc[sel_r_idx]
          with st.form(f"edit_route_master_form_{sel_r_idx}"):
            er_name = st.text_input(
                "Route Name", value=str(r_sel_row["Route Name"])
            )
            erc1, erc2, erc3 = st.columns(3)
            er_base = erc1.number_input(
                "Base Rate",
                min_value=0,
                step=5000,
                value=safe_int(r_sel_row["Base Rate"], 0),
            )
            er_fuel = erc2.number_input(
                "Fuel Extra",
                min_value=0,
                step=5000,
                value=safe_int(r_sel_row["Fuel Extra"], 0),
            )
            er_comm = erc3.number_input(
                "Driver Comm.",
                min_value=0,
                step=1000,
                value=safe_int(r_sel_row["Driver Comm."], 0),
            )
            rb1, rb2 = st.columns([3, 1])
            with rb1:
              st.markdown(
                  '<div class="btn-amber-marker"></div>',
                  unsafe_allow_html=True,
              )
              up_r = st.form_submit_button(
                  "Update Route Rate", use_container_width=True
              )
            with rb2:
              st.markdown(
                  '<div class="btn-danger-marker"></div>',
                  unsafe_allow_html=True,
              )
              del_r = st.form_submit_button("Delete", use_container_width=True)
            if up_r:
              up_rdf = routes_df.copy()
              up_rdf.iloc[sel_r_idx] = {
                  "Route Name": er_name,
                  "Base Rate": er_base,
                  "Fuel Extra": er_fuel,
                  "Driver Comm.": er_comm,
              }
              save_routes_df(up_rdf)
              st.session_state.pop("master_route_editor", None)
              st.toast("လမ်းကြောင်းနှုန်းထား ပြင်ဆင်ပြီးပါပြီ!")
              st.rerun()
            if del_r:
              up_rdf = routes_df.drop(routes_df.index[sel_r_idx]).reset_index(
                  drop=True
              )
              save_routes_df(up_rdf)
              st.session_state.pop("master_route_editor", None)
              st.toast("လမ်းကြောင်းကို ဖျက်လိုက်ပါပြီ!")
              st.rerun()

  with tab_exp:
    with st.container(border=True):
      se_c1, se_c2 = st.columns([2, 1], vertical_alignment="center")
      with se_c1:
        exp_search = st.text_input(
            "Search expense presets",
            placeholder="Search preset name, category, or description...",
            label_visibility="collapsed",
            key="search_exp_master",
        )
      with se_c2:
        st.markdown(
            "<div style='text-align:right; color:#64748B;"
            f" font-size:0.84rem;'>Showing <b>{len(exp_presets_df)}</b> expense"
            " presets</div>",
            unsafe_allow_html=True,
        )

      with st.expander("+ Add New Expense Preset", expanded=False):
        with st.form("add_exp_preset_form", clear_on_submit=True):
          ep_c1, ep_c2 = st.columns(2)
          np_name = ep_c1.text_input(
              "Preset Name (ဥပမာ - Wheel Alignment / ဝီးလ်အလိုင်းမန့်)"
          )
          np_cat = ep_c2.selectbox(
              "Category",
              options=[
                  "Repair/Service",
                  "Spare Parts/Tyre",
                  "YCDC/Gate Fee",
                  "Other Expense",
              ],
          )
          ep_c3, ep_c4 = st.columns([2, 1])
          np_desc = ep_c3.text_input("Default Description")
          np_amt = ep_c4.number_input(
              "Default Amount (MMK)", min_value=0, step=5000, value=30000
          )
          st.markdown(
              '<div class="btn-royal-marker"></div>', unsafe_allow_html=True
          )
          if st.form_submit_button(
              "+ Save New Expense Preset", use_container_width=True
          ):
            if np_name.strip():
              conn = get_conn()
              try:
                cur = conn.cursor()
                cur.execute(
                    """
                                    INSERT INTO expense_presets (preset_name, category, description, default_amount)
                                    VALUES (%s, %s, %s, %s)
                                    ON CONFLICT (preset_name) DO UPDATE SET
                                        category = EXCLUDED.category,
                                        description = EXCLUDED.description,
                                        default_amount = EXCLUDED.default_amount
                                """,
                    (np_name.strip(), np_cat, np_desc.strip(), float(np_amt)),
                )
                conn.commit()
                cur.close()
              except Exception:
                conn.rollback()
                raise
              finally:
                release_conn(conn)
              load_expense_presets_df.clear()
              st.toast(f"Preset '{np_name.strip()}' ထည့်သွင်းပြီးပါပြီ!")
              st.rerun()

      if exp_search.strip():
        q_e = exp_search.strip().lower()
        exp_display_df = exp_presets_df[
            exp_presets_df["Preset Name"]
            .astype(str)
            .str.lower()
            .str.contains(q_e)
            | exp_presets_df["Category"]
            .astype(str)
            .str.lower()
            .str.contains(q_e)
            | exp_presets_df["Description"]
            .astype(str)
            .str.lower()
            .str.contains(q_e)
        ].copy()
      else:
        exp_display_df = exp_presets_df.copy()

      exp_p_view = exp_display_df.copy()
      exp_p_view.insert(0, "Sr. No.", range(1, len(exp_p_view) + 1))

      if exp_search.strip():
        st.dataframe(
            exp_p_view,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn(
                    "Sr. No.", width="small"
                ),
                "Default Amount": st.column_config.NumberColumn(
                    "Default Amount (MMK)", format="localized"
                ),
            },
        )
      else:
        edited_ep_raw = st.data_editor(
            exp_p_view,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn(
                    "Sr. No.", disabled=True, width="small"
                ),
                "Preset Name": st.column_config.TextColumn(
                    "Preset Name", required=True
                ),
                "Category": st.column_config.SelectboxColumn(
                    "Category",
                    options=[
                        "Repair/Service",
                        "Spare Parts/Tyre",
                        "YCDC/Gate Fee",
                        "Other Expense",
                    ],
                ),
                "Description": st.column_config.TextColumn(
                    "Default Description"
                ),
                "Default Amount": st.column_config.NumberColumn(
                    "Default Amount (MMK)",
                    min_value=0,
                    step=1000,
                    format="localized",
                ),
            },
            key="master_exp_editor",
        )
        edited_ep_master = edited_ep_raw.drop(
            columns=["Sr. No."], errors="ignore"
        )
        if not dfs_are_equal(edited_ep_master, exp_presets_df):
          save_expense_presets_df(edited_ep_master)
          st.session_state.pop("master_exp_editor", None)
          st.toast("Expense Presets ချက်ချင်း Updated ဖြစ်ပါပြီ!")
          st.rerun()

      if len(exp_presets_df) > 0:
        with st.expander("Edit / Delete Expense Preset", expanded=False):
          ep_labels = [
              f"Sr. {idx + 1}: {r['Preset Name']}"
              f" ({safe_int(r['Default Amount'], 0):,} MMK)"
              for idx, r in exp_presets_df.iterrows()
          ]
          sel_ep_idx = st.selectbox(
              "Select Preset to Edit",
              options=list(range(len(exp_presets_df))),
              format_func=lambda i: ep_labels[i],
              key="sel_ep_master_edit",
          )
          sel_ep_idx = min(sel_ep_idx, len(exp_presets_df) - 1)
          ep_sel_row = exp_presets_df.iloc[sel_ep_idx]
          with st.form(f"edit_ep_master_form_{sel_ep_idx}"):
            ee_c1, ee_c2 = st.columns(2)
            eep_name = ee_c1.text_input(
                "Preset Name", value=str(ep_sel_row["Preset Name"])
            )
            cat_opts = [
                "Repair/Service",
                "Spare Parts/Tyre",
                "YCDC/Gate Fee",
                "Other Expense",
            ]
            cur_ep_cat = safe_str(ep_sel_row["Category"], "Repair/Service")
            eep_cat = ee_c2.selectbox(
                "Category",
                options=cat_opts,
                index=cat_opts.index(cur_ep_cat)
                if cur_ep_cat in cat_opts
                else 0,
            )
            ee_c3, ee_c4 = st.columns([2, 1])
            eep_desc = ee_c3.text_input(
                "Default Description", value=str(ep_sel_row["Description"])
            )
            eep_amt = ee_c4.number_input(
                "Default Amount (MMK)",
                min_value=0,
                step=1000,
                value=safe_int(ep_sel_row["Default Amount"], 0),
            )
            eb1, eb2 = st.columns([3, 1])
            with eb1:
              st.markdown(
                  '<div class="btn-amber-marker"></div>',
                  unsafe_allow_html=True,
              )
              up_ep = st.form_submit_button(
                  "Update Preset", use_container_width=True
              )
            with eb2:
              st.markdown(
                  '<div class="btn-danger-marker"></div>',
                  unsafe_allow_html=True,
              )
              del_ep = st.form_submit_button("Delete", use_container_width=True)
            if up_ep:
              up_epdf = exp_presets_df.copy()
              up_epdf.iloc[sel_ep_idx] = {
                  "Preset Name": eep_name,
                  "Category": eep_cat,
                  "Description": eep_desc,
                  "Default Amount": eep_amt,
              }
              save_expense_presets_df(up_epdf)
              st.session_state.pop("master_exp_editor", None)
              st.toast("Expense Preset ပြင်ဆင်ပြီးပါပြီ!")
              st.rerun()
            if del_ep:
              up_epdf = exp_presets_df.drop(
                  exp_presets_df.index[sel_ep_idx]
              ).reset_index(drop=True)
              save_expense_presets_df(up_epdf)
              st.session_state.pop("master_exp_editor", None)
              st.toast("Expense Preset ကို ဖျက်လိုက်ပါပြီ!")
              st.rerun()


# =========================================================
# PAGE 4: REPORTS & EXPORT (WITH PAY SLIP CARDS & 2-UP A4 EXPORT)
# =========================================================
elif nav_page == "Reports & Export":
  st.markdown(
      f"""
    <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:16px 22px; margin-bottom:18px; box-shadow:0 2px 6px rgba(15,23,42,0.03);">
        <div style="display:flex; align-items:center; gap:14px;">
            <div style="background:linear-gradient(135deg, #2563EB, #1D4ED8); width:44px; height:44px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#FFFFFF; flex-shrink:0; box-shadow:0 4px 10px rgba(37,99,235,0.22);">
                <svg xmlns="http://www.w3.org/2000/svg" width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                    <polyline points="14 2 14 8 20 8"/>
                    <line x1="16" y1="13" x2="8" y2="13"/>
                    <line x1="16" y1="17" x2="8" y2="17"/>
                    <polyline points="10 9 9 9 8 9"/>
                </svg>
            </div>
            <div>
                <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
                    <span style="font-size:1.3rem; font-weight:800; color:#0F172A; line-height:1.2;">Reports, Driver Pay Slips & PDF Export</span>
                    <span style="background:#EFF6FF; color:#1D4ED8; border:1px solid #BFDBFE; padding:2px 10px; border-radius:999px; font-weight:700; font-size:0.78rem;">{month_year}</span>
                </div>
                <div style="font-size:0.84rem; color:#64748B; margin-top:4px;">
                    A4 Landscape ဇယားများနှင့် Driver Pay Slip (A4 တစ်ရွက်လျှင် ၂ စောင် — 2-Up Portrait) တို့ကို Excel & PDF ထုတ်ယူနိုင်ပါသည်။
                </div>
            </div>
        </div>
    </div>
    """,
      unsafe_allow_html=True,
  )

  # --- SECTION 1: REPORT DOWNLOAD CARDS ---
  col_r1, col_r2, col_r3 = st.columns(3, gap="medium")

  with col_r1:
    with st.container(border=True):
      st.markdown(
          f"""
            <div style="display:flex; align-items:center; gap:12px; margin-bottom:10px;">
                <div style="background:#EFF6FF; border:1px solid #BFDBFE; width:40px; height:40px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#2563EB; flex-shrink:0;">
                    <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                        <path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/>
                        <path d="M15 18H9"/>
                        <path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/>
                        <circle cx="17" cy="18" r="2"/>
                        <circle cx="7" cy="18" r="2"/>
                    </svg>
                </div>
                <div>
                    <div style="font-size:1.0rem; font-weight:700; color:#0F172A; line-height:1.2;">1. Vehicle Report ({esc_html(selected_vehicle)})</div>
                    <div style="font-size:0.78rem; color:#64748B;">Trip Log + Expenses + Pay Slip</div>
                </div>
            </div>
            """,
          unsafe_allow_html=True,
      )
      b_ex_1, b_pf_1 = st.columns(2)
      with b_ex_1:
        if st.button(
            "Prepare Excel", key="prep_v_ex", use_container_width=True
        ):
          st.session_state["v_xlsx"] = build_fleet_workbook_from_db(
              month_year,
              target_veh=selected_vehicle,
              include_trip_sheets=True,
              include_payslips=True,
          )
          st.session_state["v_xlsx_tag"] = f"{selected_vehicle}_{month_year}"
      with b_pf_1:
        if st.button("Prepare PDF", key="prep_v_pf", use_container_width=True):
          try:
            xlsx_b = build_fleet_workbook_from_db(
                month_year,
                target_veh=selected_vehicle,
                include_trip_sheets=True,
                include_payslips=True,
            )
            st.session_state["v_pdf"] = convert_excel_bytes_to_pdf(
                xlsx_b, f"Vehicle_{selected_vehicle}_{month_year}"
            )
            st.session_state["v_pdf_tag"] = f"{selected_vehicle}_{month_year}"
          except Exception as e:
            st.error(f"PDF Error: {e}")

      if (
          st.session_state.get("v_xlsx_tag")
          == f"{selected_vehicle}_{month_year}"
      ):
        st.download_button(
            "Download Excel",
            data=st.session_state["v_xlsx"],
            file_name=f"TripReport_{selected_vehicle}_{month_year}.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            use_container_width=True,
        )
      if (
          st.session_state.get("v_pdf_tag")
          == f"{selected_vehicle}_{month_year}"
      ):
        st.markdown(
            '<div class="ready-pdf-badge">✓ PDF Ready</div>',
            unsafe_allow_html=True,
        )
        st.download_button(
            "Download PDF",
            data=st.session_state["v_pdf"],
            file_name=f"TripReport_{selected_vehicle}_{month_year}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

  with col_r2:
    with st.container(border=True):
      st.markdown(
          f"""
            <div style="display:flex; align-items:center; gap:12px; margin-bottom:10px;">
                <div style="background:#ECFDF5; border:1px solid #A7F3D0; width:40px; height:40px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#059669; flex-shrink:0;">
                    <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                        <rect x="2" y="5" width="20" height="14" rx="2"/>
                        <line x1="2" y1="10" x2="22" y2="10"/>
                    </svg>
                </div>
                <div>
                    <div style="font-size:1.0rem; font-weight:700; color:#0F172A; line-height:1.2;">2. Driver Pay Slips (2-Up A4)</div>
                    <div style="font-size:0.78rem; color:#64748B;">ယာဉ်မောင်းအားလုံး လစာဖြတ်ပိုင်း ({month_year})</div>
                </div>
            </div>
            """,
          unsafe_allow_html=True,
      )
      b_ex_2, b_pf_2 = st.columns(2)
      with b_ex_2:
        if st.button(
            "Prepare Excel", key="prep_p_ex", use_container_width=True
        ):
          st.session_state["p_xlsx"] = build_fleet_workbook_from_db(
              month_year,
              target_veh=None,
              include_trip_sheets=False,
              include_payslips=True,
          )
          st.session_state["p_xlsx_tag"] = month_year
      with b_pf_2:
        if st.button("Prepare PDF", key="prep_p_pf", use_container_width=True):
          try:
            xlsx_b = build_fleet_workbook_from_db(
                month_year,
                target_veh=None,
                include_trip_sheets=False,
                include_payslips=True,
            )
            st.session_state["p_pdf"] = convert_excel_bytes_to_pdf(
                xlsx_b, f"Driver_PaySlips_{month_year}"
            )
            st.session_state["p_pdf_tag"] = month_year
          except Exception as e:
            st.error(f"PDF Error: {e}")

      if st.session_state.get("p_xlsx_tag") == month_year:
        st.download_button(
            "Download Pay Slips Excel",
            data=st.session_state["p_xlsx"],
            file_name=f"Driver_PaySlips_{month_year}.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            use_container_width=True,
        )
      if st.session_state.get("p_pdf_tag") == month_year:
        st.markdown(
            '<div class="ready-pdf-badge">✓ Pay Slips PDF Ready</div>',
            unsafe_allow_html=True,
        )
        st.download_button(
            "Download Pay Slips PDF",
            data=st.session_state["p_pdf"],
            file_name=f"Driver_PaySlips_{month_year}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

  with col_r3:
    with st.container(border=True):
      st.markdown(
          f"""
            <div style="display:flex; align-items:center; gap:12px; margin-bottom:10px;">
                <div style="background:#FFFBEB; border:1px solid #FDE68A; width:40px; height:40px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:#D97706; flex-shrink:0;">
                    <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                        <path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/>
                        <rect x="8" y="2" width="8" height="4" rx="1" ry="1"/>
                    </svg>
                </div>
                <div>
                    <div style="font-size:1.0rem; font-weight:700; color:#0F172A; line-height:1.2;">3. All-Fleet Master Pack</div>
                    <div style="font-size:0.78rem; color:#64748B;">Summary + All Cars + Pay Slips</div>
                </div>
            </div>
            """,
          unsafe_allow_html=True,
      )
      b_ex_3, b_pf_3 = st.columns(2)
      with b_ex_3:
        if st.button(
            "Prepare Excel", key="prep_f_ex", use_container_width=True
        ):
          st.session_state["f_xlsx"] = build_fleet_workbook_from_db(
              month_year,
              target_veh=None,
              include_trip_sheets=True,
              include_payslips=True,
          )
          st.session_state["f_xlsx_tag"] = month_year
      with b_pf_3:
        if st.button("Prepare PDF", key="prep_f_pf", use_container_width=True):
          try:
            xlsx_b = build_fleet_workbook_from_db(
                month_year,
                target_veh=None,
                include_trip_sheets=True,
                include_payslips=True,
            )
            st.session_state["f_pdf"] = convert_excel_bytes_to_pdf(
                xlsx_b, f"AllFleet_{month_year}"
            )
            st.session_state["f_pdf_tag"] = month_year
          except Exception as e:
            st.error(f"PDF Error: {e}")

      if st.session_state.get("f_xlsx_tag") == month_year:
        st.download_button(
            "Download Master Excel",
            data=st.session_state["f_xlsx"],
            file_name=f"AllFleet_MasterReport_{month_year}.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            use_container_width=True,
        )
      if st.session_state.get("f_pdf_tag") == month_year:
        st.markdown(
            '<div class="ready-pdf-badge">✓ Master PDF Ready</div>',
            unsafe_allow_html=True,
        )
        st.download_button(
            "Download Master PDF",
            data=st.session_state["f_pdf"],
            file_name=f"AllFleet_MasterReport_{month_year}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

  # --- SECTION 2: LIVE DRIVER PAY SLIP PREVIEW CARDS ---
  st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
  st.markdown(
      f"""
    <div style="display:flex; align-items:center; justify-content:space-between; margin-bottom:10px;">
        <div style="font-size:1.1rem; font-weight:800; color:#0F172A; display:flex; align-items:center; gap:8px;">
            <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#059669" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                <rect x="2" y="5" width="20" height="14" rx="2"/>
                <line x1="2" y1="10" x2="22" y2="10"/>
            </svg>
            Driver Pay Slip Live Preview ({month_year})
        </div>
        <div style="font-size:0.82rem; color:#64748B;">Print ထုတ်လျှင် A4 Portrait တစ်ရွက်လျှင် ၂ စောင် အလိုအလျောက် စီပေးပါသည်</div>
    </div>
    """,
      unsafe_allow_html=True,
  )

  payslips_preview = collect_driver_payslips_from_db(
      month_year, target_veh=None
  )
  filter_opt = st.radio(
      "Show Pay Slips For:",
      options=[
          f"All Vehicles ({len(payslips_preview)})",
          f"Selected Vehicle Only ({selected_vehicle})",
      ],
      horizontal=True,
      label_visibility="collapsed",
  )

  slips_to_show = (
      payslips_preview
      if filter_opt.startswith("All")
      else [p for p in payslips_preview if p["vehicle_no"] == selected_vehicle]
  )

  for p in slips_to_show:
    routes_rows_html = ""
    if p["routes"]:
      for rt in p["routes"]:
        rate_str = f"{rt['rate']:,}" if rt["rate"] > 0 else "-"
        routes_rows_html += (
            f'<tr style="border-bottom:1px solid #E2E8F0;"><td'
            f' style="padding:5px 8px; color:#1E293B;">{esc_html(rt["route"])}</td><td'
            f' style="padding:5px 8px; text-align:center;">{rt["count"]}</td><td'
            f' style="padding:5px 8px; text-align:right;'
            f' font-variant-numeric:tabular-nums;">{rate_str}</td><td'
            f' style="padding:5px 8px; text-align:right; font-weight:600;'
            f' font-variant-numeric:tabular-nums;">{rt["amount"]:,.0f}</td></tr>'
        )
    else:
      routes_rows_html = (
          '<tr><td colspan="4" style="padding:10px; text-align:center;'
          ' color:#94A3B8; font-style:italic;">No trips recorded for this'
          " month</td></tr>"
      )

    card_html = (
        '<div style="background:#FFFFFF; border:1px solid #CBD5E1;'
        ' border-radius:10px; overflow:hidden; margin-bottom:16px;'
        ' box-shadow:0 2px 6px rgba(15,23,42,0.04);">'
        '<div style="background:#1E293B; color:#FFFFFF; padding:10px 16px;'
        ' display:flex; justify-content:space-between; align-items:center;">'
        '<div style="font-weight:800; font-size:0.95rem;'
        ' letter-spacing:0.02em;">'
        f'GENIUS TRUCK PORTAL &nbsp;|&nbsp; DRIVER PAY SLIP ({esc_html(p["month"])}) &nbsp;|&nbsp; Slip #{esc_html(p["slip_no"])}'
        '</div>'
        f'<div style="font-size:0.82rem; color:#CBD5E1;">Issue Date: {date.today().strftime("%d-%b-%Y")}</div>'
        '</div>'
        '<div style="background:#F1F5F9; padding:8px 16px;'
        ' border-bottom:1px solid #CBD5E1; display:flex;'
        ' justify-content:space-between; font-size:0.88rem;">'
        f'<div><b>Driver:</b> {esc_html(p["driver_name"])} &nbsp;<span style="background:#DBEAFE; color:#1E40AF; padding:1px 8px; border-radius:6px; font-weight:700; font-size:0.8rem;">{esc_html(p["vehicle_no"])}</span></div>'
        f'<div><b>Total Completed Trips:</b> <span style="font-weight:800; color:#0F172A;">{p["total_trips"]} Trips</span></div>'
        '</div>'
        '<div style="display:grid; grid-template-columns: 1fr 1.45fr;'
        ' gap:16px; padding:14px 16px;">'
        '<div>'
        '<div style="font-size:0.78rem; font-weight:700; color:#475569;'
        ' text-transform:uppercase; margin-bottom:6px;">1. Salary &'
        ' Deductions</div>'
        '<table style="width:100%; border-collapse:collapse;'
        ' font-size:0.86rem; border:1px solid #E2E8F0;">'
        f'<tr style="border-bottom:1px solid #E2E8F0;"><td style="padding:6px 8px;">Basic Salary</td><td style="padding:6px 8px; text-align:right; font-variant-numeric:tabular-nums;">{p["basic_salary"]:,.0f}</td></tr>'
        f'<tr style="border-bottom:1px solid #E2E8F0;"><td style="padding:6px 8px;">Trip Commission</td><td style="padding:6px 8px; text-align:right; font-variant-numeric:tabular-nums;">{p["total_comm"]:,.0f}</td></tr>'
        f'<tr style="border-bottom:1px solid #E2E8F0; background:#F8FAFC; font-weight:700;"><td style="padding:6px 8px;">Gross Pay</td><td style="padding:6px 8px; text-align:right; font-variant-numeric:tabular-nums;">{p["gross_pay"]:,.0f}</td></tr>'
        f'<tr><td style="padding:6px 8px; color:#DC2626;">(-) Deductions / Fines</td><td style="padding:6px 8px; text-align:right; color:#DC2626; font-variant-numeric:tabular-nums;">({p["deductions"]:,.0f})</td></tr>'
        '</table>'
        '</div>'
        '<div>'
        '<div style="font-size:0.78rem; font-weight:700; color:#475569;'
        ' text-transform:uppercase; margin-bottom:6px;">2. Trip Commission by'
        ' Route</div>'
        '<table style="width:100%; border-collapse:collapse;'
        ' font-size:0.84rem; border:1px solid #E2E8F0;">'
        '<tr style="background:#F8FAFC; border-bottom:1px solid #CBD5E1;'
        ' font-weight:700; color:#334155;">'
        '<th style="padding:5px 8px; text-align:left;">Route</th>'
        '<th style="padding:5px 8px; text-align:center;">Trips</th>'
        '<th style="padding:5px 8px; text-align:right;">Rate</th>'
        '<th style="padding:5px 8px; text-align:right;">Total</th>'
        '</tr>'
        f'{routes_rows_html}'
        '<tr style="background:#E2E8F0; font-weight:700; border-top:1px solid'
        ' #94A3B8;">'
        '<td style="padding:5px 8px;">Total Trips &amp; Commission</td>'
        f'<td style="padding:5px 8px; text-align:center;">{p["total_trips"]}</td>'
        '<td style="padding:5px 8px;"></td>'
        f'<td style="padding:5px 8px; text-align:right; font-variant-numeric:tabular-nums;">{p["total_comm"]:,.0f}</td>'
        '</tr>'
        '</table>'
        '</div>'
        '</div>'
        '<div style="background:#DCFCE7; border-top:2px solid #1E293B;'
        ' border-bottom:1px solid #86EFAC; padding:10px 16px;'
        ' text-align:center; font-size:1.05rem; font-weight:800;'
        ' color:#166534;">'
        f'NET PAYABLE AMOUNT : &nbsp;&nbsp;{p["net_pay"]:,.0f} MMK'
        '</div>'
        '<div style="padding:14px 20px; text-align:right; font-size:0.84rem;'
        ' color:#475569; background:#FFFFFF;">'
        f'Received By ({esc_html(p["driver_name"])}): ______________________'
        '</div>'
        '</div>'
    )
    st.markdown(card_html, unsafe_allow_html=True)

  # --- SECTION 3: LIVE DATA AUDIT PREVIEW ---
  st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
  with st.expander(
      f"Live Data Audit Preview — {month_year} ({selected_vehicle})",
      expanded=False,
  ):
    t_prev = load_trips_df(month_year, selected_vehicle)
    e_prev = load_expenses_df(month_year, selected_vehicle)
    st.markdown("**Trip Entries**")
    st.dataframe(
        t_prev.drop(columns=["Month/Year", "Vehicle No."], errors="ignore"),
        use_container_width=True,
        hide_index=True,
    )
    st.markdown("**Maintenance & Voucher Entries**")
    st.dataframe(
        e_prev.drop(columns=["Month/Year", "Vehicle No."], errors="ignore"),
        use_container_width=True,
        hide_index=True,
    )
