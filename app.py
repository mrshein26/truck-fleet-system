import base64
from datetime import date, datetime
import html
import io
import json
import os
import subprocess
import tempfile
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
  st.session_state["nav_page"] = "Daily Operations"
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
    [data-testid="stHeader"] {{
        background: transparent !important;
        visibility: hidden !important;
        height: 0px !important;
        display: none !important;
    }}

    /* Force Light Mode for Main Area regardless of OS/Browser Dark Mode */
    .stApp,
    [data-testid="stAppViewContainer"] {{
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }}

    /* Hide default Streamlit collapse button so our Mini Rail toggle works cleanly */
    [data-testid="stSidebarCollapseButton"],
    [data-testid="collapsedControl"] {{
        display: none !important;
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
    /* 1. Download Excel Buttons -> Emerald Green (#059669) */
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

    /* 2. Generate PDF & Standard Action Buttons -> Royal Blue (#2563EB) */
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

    /* 3. Form Submit Buttons -> Royal Blue (#2563EB) */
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
       DEEP CHARCOAL & AMBER ACCENT SIDEBAR (STRICT STREAMLIT 1.40+ OVERRIDE)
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
        min-width: {sidebar_width} !important;
        max-width: {sidebar_width} !important;
        width: {sidebar_width} !important;
        transition: width 0.25s ease, min-width 0.25s ease, max-width 0.25s ease !important;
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
        border-color: #262C3A !important;
        margin: 12px 0 !important;
    }}

    /* Force ALL sidebar buttons to Dark Slate (#1E293B) */
    section[data-testid="stSidebar"] button,
    section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"],
    section[data-testid="stSidebar"] .stButton > button,
    section[data-testid="stSidebar"] .stDownloadButton > button {{
        background-color: #1E293B !important;
        background: #1E293B !important;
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
    section[data-testid="stSidebar"] button:hover,
    section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"]:hover,
    section[data-testid="stSidebar"] .stButton > button:hover,
    section[data-testid="stSidebar"] .stDownloadButton > button:hover {{
        background-color: #273549 !important;
        background: #273549 !important;
        color: #FFFFFF !important;
        border-color: #F97316 !important;
    }}
    section[data-testid="stSidebar"] button p,
    section[data-testid="stSidebar"] button span,
    section[data-testid="stSidebar"] button svg,
    section[data-testid="stSidebar"] .stButton > button * {{
        color: #F8FAFC !important;
        fill: #F8FAFC !important;
        opacity: 1 !important;
        font-size: 0.88rem !important;
    }}

    /* Active Navigation Pill (Orange #F97316) */
    section[data-testid="stSidebar"] div:has(> .nav-active-marker) + div button,
    section[data-testid="stSidebar"] div.stElementContainer:has(.nav-active-marker) + div.stElementContainer button,
    section[data-testid="stSidebar"] div.element-container:has(.nav-active-marker) + div.element-container button {{
        background-color: #F97316 !important;
        background: #F97316 !important;
        color: #FFFFFF !important;
        border: 1px solid #EA580C !important;
        font-weight: 700 !important;
    }}
    section[data-testid="stSidebar"] div:has(> .nav-active-marker) + div button *,
    section[data-testid="stSidebar"] div.stElementContainer:has(.nav-active-marker) + div.stElementContainer button *,
    section[data-testid="stSidebar"] div.element-container:has(.nav-active-marker) + div.element-container button * {{
        color: #FFFFFF !important;
        fill: #FFFFFF !important;
        opacity: 1 !important;
        font-weight: 700 !important;
    }}

    /* Outline Utility Buttons (Backup) */
    section[data-testid="stSidebar"] div:has(> .util-backup-marker) + div button,
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-backup-marker) + div.stElementContainer button,
    section[data-testid="stSidebar"] div.element-container:has(.util-backup-marker) + div.element-container button,
    section[data-testid="stSidebar"] .stDownloadButton > button {{
        background-color: #1E293B !important;
        background: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 9px !important;
        font-weight: 600 !important;
    }}
    section[data-testid="stSidebar"] div:has(> .util-backup-marker) + div button:hover,
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-backup-marker) + div.stElementContainer button:hover,
    section[data-testid="stSidebar"] div.element-container:has(.util-backup-marker) + div.element-container button:hover,
    section[data-testid="stSidebar"] .stDownloadButton > button:hover {{
        background-color: #273549 !important;
        background: #273549 !important;
        border-color: #F97316 !important;
        color: #FFFFFF !important;
    }}

    /* Logout Button */
    section[data-testid="stSidebar"] div:has(> .util-logout-marker) + div button,
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-logout-marker) + div.stElementContainer button,
    section[data-testid="stSidebar"] div.element-container:has(.util-logout-marker) + div.element-container button {{
        background-color: #2A1518 !important;
        background: #2A1518 !important;
        color: #FCA5A5 !important;
        border: 1px solid #991B1B !important;
        border-radius: 9px !important;
        font-weight: 600 !important;
    }}
    section[data-testid="stSidebar"] div:has(> .util-logout-marker) + div button *,
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-logout-marker) + div.stElementContainer button *,
    section[data-testid="stSidebar"] div.element-container:has(.util-logout-marker) + div.element-container button * {{
        color: #FCA5A5 !important;
        fill: #FCA5A5 !important;
        opacity: 1 !important;
    }}
    section[data-testid="stSidebar"] div:has(> .util-logout-marker) + div button:hover,
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-logout-marker) + div.stElementContainer button:hover,
    section[data-testid="stSidebar"] div.element-container:has(.util-logout-marker) + div.element-container button:hover {{
        background-color: #450A0A !important;
        background: #450A0A !important;
        border-color: #EF4444 !important;
        color: #FECACA !important;
    }}

    /* Collapse / Expand Toggle Button */
    section[data-testid="stSidebar"] div:has(> .sb-toggle-marker) + div button,
    section[data-testid="stSidebar"] div.stElementContainer:has(.sb-toggle-marker) + div.stElementContainer button,
    section[data-testid="stSidebar"] div.element-container:has(.sb-toggle-marker) + div.element-container button {{
        background-color: #1E293B !important;
        background: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
        padding: 4px 6px !important;
        min-height: 32px !important;
        justify-content: center !important;
    }}
    section[data-testid="stSidebar"] div:has(> .sb-toggle-marker) + div button:hover,
    section[data-testid="stSidebar"] div.stElementContainer:has(.sb-toggle-marker) + div.stElementContainer button:hover,
    section[data-testid="stSidebar"] div.element-container:has(.sb-toggle-marker) + div.element-container button:hover {{
        background-color: #273549 !important;
        background: #273549 !important;
        border-color: #F97316 !important;
        color: #F97316 !important;
    }}

    /* Dark Container Card inside Sidebar */
    section[data-testid="stSidebar"] div[data-testid="stVerticalBlockBorderWrapper"] {{
        background-color: #161B24 !important;
        border: 1px solid #2A3344 !important;
        border-radius: 12px !important;
        padding: 8px 10px !important;
        box-shadow: none !important;
    }}

    /* Dark Dropdowns inside Sidebar */
    section[data-testid="stSidebar"] [data-baseweb="select"] > div,
    section[data-testid="stSidebar"] [data-baseweb="select"] > div > div,
    section[data-testid="stSidebar"] [data-baseweb="popover"] div {{
        background-color: #1E293B !important;
        background: #1E293B !important;
        color: #F8FAFC !important;
        border-color: #334155 !important;
        border-radius: 8px !important;
    }}
    section[data-testid="stSidebar"] [data-baseweb="select"] span,
    section[data-testid="stSidebar"] [data-baseweb="select"] svg {{
        color: #F8FAFC !important;
        fill: #CBD5E1 !important;
    }}

    .sidebar-section-lbl {{
        font-size: 0.70rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #94A3B8 !important;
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
        border: 1px solid #334155;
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
        color: #94A3B8 !important;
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
        color: #CBD5E1 !important;
        margin-top: 8px;
    }}
    .sidebar-user-badge {{
        background-color: #1E293B;
        color: #F8FAFC !important;
        border: 1px solid #334155;
        padding: 1px 7px;
        border-radius: 5px;
        font-family: monospace;
        font-size: 0.74rem;
        font-weight: 700;
    }}
    /* Clean Circular Live Dot */
    .sidebar-live-dot {{
        display: inline-block !important;
        width: 9px !important;
        height: 9px !important;
        min-width: 9px !important;
        border-radius: 9999px !important;
        background-color: #10B981 !important;
        box-shadow: 0 0 8px #10B981 !important;
        padding: 0 !important;
        margin: 0 4px 0 0 !important;
        flex-shrink: 0 !important;
    }}
    .sidebar-live-text {{
        color: #34D399 !important;
        font-weight: 600;
    }}

    /* Hide tiny marker containers so they don't add vertical gaps in Sidebar */
    section[data-testid="stSidebar"] div.stElementContainer:has(.nav-active-marker),
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-backup-marker),
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-logout-marker),
    section[data-testid="stSidebar"] div.stElementContainer:has(.sb-toggle-marker),
    section[data-testid="stSidebar"] div.element-container:has(.nav-active-marker),
    section[data-testid="stSidebar"] div.element-container:has(.util-backup-marker),
    section[data-testid="stSidebar"] div.element-container:has(.util-logout-marker),
    section[data-testid="stSidebar"] div.element-container:has(.sb-toggle-marker) {{
        display: none !important;
        margin: 0 !important;
        padding: 0 !important;
    }}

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
