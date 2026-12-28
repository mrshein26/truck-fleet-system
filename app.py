import streamlit as st
import pandas as pd
import psycopg2
from psycopg2 import pool
from psycopg2.extras import execute_values
import plotly.express as px
import plotly.graph_objects as go
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.pagebreak import Break
from datetime import date, datetime
import io
import os
import base64
import subprocess
import tempfile
import json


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
# Page Configuration & Enterprise SaaS Styling (Force Light Mode + Pyidaungsu)
# ---------------------------------------------------------
st.set_page_config(
    page_title="Genius Truck Portal — Cloud Enterprise Fleet System",
    page_icon=LOGO_PATH if LOGO_PATH else "🚛",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+Myanmar:wght@400;500;600;700;800&display=swap');

    /* Global Font: Pyidaungsu for Myanmar + clean fallback */
    html, body, [class*="css"], .stApp, p, span, div, label, input, textarea, button, td, th {
        font-family: "Pyidaungsu", "Noto Sans Myanmar", "Inter", -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    /* Hide Streamlit Default Chrome (Share, Star, GitHub, Manage App, Footer) */
    #MainMenu, footer, [data-testid="stToolbar"], [data-testid="stStatusWidget"], [data-testid="stDecoration"] {
        visibility: hidden !important;
        display: none !important;
    }
    [data-testid="stHeader"] {
        background: transparent !important;
        height: 0.5rem !important;
    }

    /* Force Light Mode for Main Area regardless of OS/Browser Dark Mode */
    .stApp,
    [data-testid="stAppViewContainer"] {
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }

    /* Main Area Readable Labels & Text */
    .main label, .main p, .main span,
    [data-testid="stWidgetLabel"] p {
        color: #0F172A !important;
    }

    /* Main Area Inputs, Textareas & Dropdowns */
    .main input, .main textarea,
    .main div[data-baseweb="select"] > div {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
    }
    .main div[data-baseweb="select"] span {
        color: #0F172A !important;
    }

    /* Expander Header & Body (Always Light & Crisp) */
    [data-testid="stExpander"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 10px !important;
        margin-bottom: 12px !important;
    }
    [data-testid="stExpander"] summary,
    [data-testid="stExpander"] summary p {
        background-color: #F1F5F9 !important;
        color: #0F172A !important;
        font-weight: 600 !important;
        border-radius: 9px !important;
    }

    /* =========================================================
       SEMANTIC BUTTON COLOR SYSTEM (PRO ENTERPRISE)
       ========================================================= */
    .main button {
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.18s ease !important;
    }
    .main button:hover {
        filter: brightness(0.93) !important;
        transform: translateY(-1px) !important;
    }

    /* Default Form Submit & Download Buttons (Royal Blue) */
    .main div[data-testid="stFormSubmitButton"] > button,
    .main div[data-testid="stDownloadButton"] > button {
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: none !important;
    }
    .main div[data-testid="stFormSubmitButton"] > button p,
    .main div[data-testid="stDownloadButton"] > button p {
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }

    /* Secondary Outlined Buttons in Main Area (Generate PDF, etc.) */
    .main div[data-testid="stButton"] > button {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #CBD5E1 !important;
    }
    .main div[data-testid="stButton"] > button:hover {
        background-color: #F8FAFC !important;
        border-color: #94A3B8 !important;
    }
    .main div[data-testid="stButton"] > button p {
        color: #0F172A !important;
        font-weight: 600 !important;
    }

    /* 1. Save / Add New (Royal Blue #2563EB) */
    div[class*="st-key-save_"] button,
    div[class*="st-key-add_"] button,
    div[class*="st-key-btn_pdf_"] button,
    div[class*="st-key-dl_pdf_"] button {
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: none !important;
        box-shadow: 0 2px 4px rgba(37, 99, 235, 0.2) !important;
    }
    div[class*="st-key-save_"] button p,
    div[class*="st-key-add_"] button p,
    div[class*="st-key-btn_pdf_"] button p,
    div[class*="st-key-dl_pdf_"] button p {
        color: #FFFFFF !important;
    }

    /* 2. Update & Sync / Excel Download (Emerald Green #059669) */
    div[class*="st-key-sync_"] button,
    div[class*="st-key-dl_xlsx_"] button {
        background-color: #059669 !important;
        color: #FFFFFF !important;
        border: none !important;
        box-shadow: 0 2px 4px rgba(5, 150, 105, 0.2) !important;
    }
    div[class*="st-key-sync_"] button p,
    div[class*="st-key-dl_xlsx_"] button p {
        color: #FFFFFF !important;
    }

    /* 3. Update Only: Route / Expense / Trip Line (Amber Orange #D97706) */
    div[class*="st-key-update_"] button {
        background-color: #D97706 !important;
        color: #FFFFFF !important;
        border: none !important;
        box-shadow: 0 2px 4px rgba(217, 119, 6, 0.2) !important;
    }
    div[class*="st-key-update_"] button p {
        color: #FFFFFF !important;
    }

    /* 4. Delete / Danger Action (Soft Red #FEF2F2 / #DC2626) */
    div[class*="st-key-delete_"] button {
        background-color: #FEF2F2 !important;
        color: #DC2626 !important;
        border: 1px solid #FCA5A5 !important;
        box-shadow: none !important;
    }
    div[class*="st-key-delete_"] button:hover {
        background-color: #FEE2E2 !important;
        border-color: #EF4444 !important;
    }
    div[class*="st-key-delete_"] button p {
        color: #DC2626 !important;
    }

    /* Modern Clean Tabs Styling */
    button[data-baseweb="tab"] {
        font-weight: 600 !important;
        font-size: 0.94rem !important;
        color: #64748B !important;
        padding: 10px 18px !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        color: #2563EB !important;
        border-bottom: 2px solid #2563EB !important;
    }

    /* Sidebar Dark Navy Theme (Modern SaaS) */
    section[data-testid="stSidebar"] {
        background-color: #0F172A !important;
        color: #F8FAFC !important;
        border-right: 1px solid #1E293B;
    }
    section[data-testid="stSidebar"] .stMarkdown,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p {
        color: #CBD5E1 !important;
    }
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {
        color: #F8FAFC !important;
    }
    section[data-testid="stSidebar"] hr {
        border-color: #1E293B !important;
        margin: 14px 0 !important;
    }

    /* Sidebar Navigation Radio -> Clean Active Pill Buttons with Left Accent Bar */
    section[data-testid="stSidebar"] div[role="radiogroup"] {
        gap: 6px;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label {
        background-color: transparent;
        padding: 10px 14px;
        border-radius: 9px;
        border: 1px solid transparent;
        border-left: 3px solid transparent;
        transition: all 0.15s ease;
        margin-bottom: 2px;
        cursor: pointer;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {
        background-color: #1E293B;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label[data-checked="true"],
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
        background-color: rgba(59, 130, 246, 0.15) !important;
        border-color: rgba(59, 130, 246, 0.25) !important;
        border-left: 3px solid #3B82F6 !important;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.25);
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label p {
        font-size: 0.92rem !important;
        font-weight: 500 !important;
        color: #CBD5E1 !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label[data-checked="true"] p,
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) p {
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }
    /* Hide default radio circle */
    section[data-testid="stSidebar"] div[role="radiogroup"] > label > div:first-child {
        display: none !important;
    }

    /* Dark Slate Dropdowns in Sidebar (No harsh white boxes) */
    section[data-testid="stSidebar"] input {
        color: #F8FAFC !important;
        background-color: #1E293B !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
        font-weight: 500 !important;
    }
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
    }
    section[data-testid="stSidebar"] div[data-baseweb="select"] span,
    section[data-testid="stSidebar"] div[data-baseweb="select"] svg {
        color: #F8FAFC !important;
        fill: #94A3B8 !important;
        font-weight: 500 !important;
    }
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div:hover {
        border-color: #475569 !important;
    }

    /* Sidebar Section Labels & User Profile Card */
    .sidebar-section-lbl {
        font-size: 0.72rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #64748B;
        margin-bottom: 8px;
    }
    .sidebar-user-card {
        display: flex;
        align-items: center;
        gap: 10px;
        background-color: #1E293B;
        border: 1px solid #334155;
        border-radius: 10px;
        padding: 10px 12px;
        margin-top: 8px;
    }
    .sidebar-user-avatar {
        width: 34px;
        height: 34px;
        border-radius: 50%;
        background-color: #2563EB;
        color: #FFFFFF;
        display: flex;
        align-items: center;
        justify-content: center;
        font-weight: 700;
        font-size: 0.85rem;
        flex-shrink: 0;
        position: relative;
    }
    .sidebar-live-dot-abs {
        position: absolute;
        bottom: 0px;
        right: 0px;
        width: 9px;
        height: 9px;
        border-radius: 50%;
        background-color: #10B981;
        border: 1.5px solid #1E293B;
    }

    /* Sidebar Buttons */
    section[data-testid="stSidebar"] .stDownloadButton > button,
    section[data-testid="stSidebar"] .stButton > button {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
    }
    section[data-testid="stSidebar"] .stDownloadButton > button:hover,
    section[data-testid="stSidebar"] .stButton > button:hover {
        background-color: #334155 !important;
        border-color: #475569 !important;
    }
    section[data-testid="stSidebar"] .stDownloadButton > button p,
    section[data-testid="stSidebar"] .stButton > button p {
        color: #F8FAFC !important;
    }

    /* Center Table Headers across Dataframes & Data Editors */
    div[data-testid="stDataFrame"] [role="columnheader"],
    div[data-testid="stDataEditor"] [role="columnheader"] {
        text-align: center !important;
        justify-content: center !important;
    }
    div[data-testid="stDataFrame"] [role="columnheader"] > div,
    div[data-testid="stDataEditor"] [role="columnheader"] > div {
        justify-content: center !important;
        text-align: center !important;
        width: 100% !important;
    }

    /* Sidebar Brand Logo + Title */
    .sidebar-brand-wrap {
        display: flex;
        align-items: center;
        gap: 11px;
        margin-bottom: 6px;
    }
    .sidebar-logo-img {
        width: 44px;
        height: 44px;
        object-fit: cover;
        border-radius: 50%;
        border: 1.5px solid #334155;
        background-color: #FFFFFF;
        flex-shrink: 0;
    }
    .sidebar-brand-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #F8FAFC;
        line-height: 1.25;
    }

    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 18px 20px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        margin-bottom: 10px;
    }
    .kpi-title {
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #64748B;
        margin-bottom: 6px;
    }
    .kpi-value {
        font-size: 1.45rem;
        font-weight: 800;
        color: #0F172A;
        font-variant-numeric: tabular-nums;
        line-height: 1.2;
    }
    .kpi-sub {
        font-size: 0.78rem;
        margin-top: 6px;
        font-weight: 500;
    }
    .badge-green {
        background-color: #DCFCE7;
        color: #166534;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }
    .badge-blue {
        background-color: #DBEAFE;
        color: #1E40AF;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }
    .badge-amber {
        background-color: #FEF3C7;
        color: #92400E;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }
    .badge-red {
        background-color: #FEE2E2;
        color: #991B1B;
        padding: 2px 8px;
        border-radius: 999px;
        font-weight: 600;
    }
    .section-box {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 18px 22px;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
        margin-bottom: 16px;
    }
    .section-header {
        font-size: 1.0rem;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 12px;
        padding-bottom: 8px;
        border-bottom: 1px solid #F1F5F9;
        display: flex;
        align-items: center;
        gap: 8px;
    }

    /* Reports & Export Cards (Clean Uniform Height & Badges) */
    .report-num-badge {
        display: inline-block;
        background-color: #EFF6FF;
        color: #2563EB;
        border: 1px solid #BFDBFE;
        font-size: 0.78rem;
        font-weight: 800;
        padding: 2px 8px;
        border-radius: 6px;
        margin-right: 8px;
        letter-spacing: 0.03em;
    }
    .report-card-title {
        font-size: 1.05rem;
        font-weight: 700;
        color: #0F172A;
        display: flex;
        align-items: center;
        margin-bottom: 10px;
    }
    .report-card-desc {
        font-size: 0.86rem;
        color: #475569;
        line-height: 1.5;
        min-height: 66px;
        margin-bottom: 8px;
    }
    .report-divider {
        border: none;
        border-top: 1px solid #F1F5F9;
        margin: 12px 0;
    }
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 12px !important;
        padding: 6px 8px !important;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04) !important;
    }
</style>
""", unsafe_allow_html=True)


# ---------------------------------------------------------
# Authentication Gate (Compact 380px Single Card + Logo)
# ---------------------------------------------------------
def check_authentication():
    if "authenticated_user" not in st.session_state:
        st.session_state["authenticated_user"] = None

    if st.session_state["authenticated_user"]:
        return True

    default_users = {
        "admin": "AdminPass@2026",
        "user01": "User01@2026",
        "user02": "User02@2026",
    }
    users_dict = dict(st.secrets.get("users", default_users))

    st.markdown("""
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
            background-color: #1D63B8 !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            padding: 0.55rem 1rem !important;
            margin-top: 6px !important;
        }
        div[data-testid="stFormSubmitButton"] > button:hover {
            background-color: #1E40AF !important;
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
    """, unsafe_allow_html=True)

    if LOGO_DATA_URI:
        logo_html = f'<img src="{LOGO_DATA_URI}" alt="Genius Truck Portal Logo"/>'
    else:
        logo_html = '<div style="font-size:3rem; margin-bottom:6px;">🚛</div>'

    with st.form("login_form"):
        st.markdown(f"""
        <div class="login-logo-box">
            {logo_html}
            <h2 style="margin:0 0 4px 0; font-size:1.45rem; font-weight:800; color:#0F172A;">Genius Truck Portal</h2>
            <p style="color:#64748B; font-size:0.82rem; margin:0;">Enterprise Fleet Trip, Expense & Payroll System</p>
        </div>
        """, unsafe_allow_html=True)

        u_in = st.text_input("Username", placeholder="admin / user01 / user02").strip().lower()
        p_in = st.text_input("Password", type="password", placeholder="••••••••")
        if st.form_submit_button("Sign In to Genius Truck Portal", use_container_width=True):
            if u_in in users_dict and str(users_dict[u_in]) == p_in:
                st.session_state["authenticated_user"] = u_in
                st.rerun()
            else:
                st.error("Username သို့မဟုတ် Password မှားယွင်းနေပါသည်။")
    return False


if not check_authentication():
    st.stop()


# ---------------------------------------------------------
# Supabase (PostgreSQL) Connection Pooling & Schema Init
# ---------------------------------------------------------
@st.cache_resource
def get_db_pool():
    db_url = st.secrets.get("DATABASE_URL", os.environ.get("DATABASE_URL", ""))
    if not db_url:
        st.error("`DATABASE_URL` မတွေ့ရှိပါ။ Streamlit Cloud Settings -> Secrets ထဲတွင် Supabase Connection URI ထည့်သွင်းပေးပါ။")
        st.stop()
    return pool.SimpleConnectionPool(minconn=1, maxconn=10, dsn=db_url, sslmode="require")


def get_conn():
    return get_db_pool().getconn()


def release_conn(conn):
    if conn:
        try:
            get_db_pool().putconn(conn)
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
                remark TEXT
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
                amount DOUBLE PRECISION
            )
        """)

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
                ("6D-6342", "Container Truck (40ft)", "Ko Shein Mon", "Ko Wai Phyo Aung", 200000),
                ("7E-1234", "Container Truck (40ft)", "Ko Shein Mon", "Ko Pyae Phyo Aung", 200000),
                ("9F-5678", "Box Truck (6-Wheel)", "Ko Shein Mon", "Ko Myo Lay", 180000),
            ]
            execute_values(
                cur,
                "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary) VALUES %s",
                seed_vehicles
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
                "INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm) VALUES %s",
                seed_routes
            )

        cur.execute("SELECT COUNT(*) FROM expense_presets")
        if cur.fetchone()[0] == 0:
            seed_exp_presets = [
                ("Engine Oil & Filter Change (အင်ဂျင်ဝိုင်နှင့် ဆီစစ်လဲခြင်း)", "Repair/Service", "Engine Oil & Oil Filter Change", 120000),
                ("Tyre Puncture / Patch Repair (တာယာဖာခြင်း)", "Spare Parts/Tyre", "Tyre Puncture Repair", 15000),
                ("YCDC City Entry & Toll Gate (မြို့ဝင်ကြေး / ဂိတ်ကြေး)", "YCDC/Gate Fee", "YCDC City Entry & Toll Fee", 10000),
                ("Grease & Wash Service (ဂရီးထိုး / ကားရေဆေး)", "Repair/Service", "Full Chassis Grease & Wash", 25000),
                ("Brake Pad / Lining Replacement (ဘရိတ်ရှူးလဲခြင်း)", "Spare Parts/Tyre", "Brake Lining Replacement", 85000),
            ]
            execute_values(
                cur,
                "INSERT INTO expense_presets (preset_name, category, description, default_amount) VALUES %s",
                seed_exp_presets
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


def load_vehicles_df():
    conn = get_conn()
    try:
        df = pd.read_sql_query(
            'SELECT vehicle_no AS "Vehicle No.", vehicle_type AS "Vehicle Type", owner_name AS "Owner Name", default_driver AS "Default Driver", basic_salary AS "Basic Salary" FROM vehicles ORDER BY vehicle_no ASC',
            conn
        )
        return df
    finally:
        release_conn(conn)


def sync_vehicle_master_to_salary_settings(df, target_month_year=None):
    """Only updates salary_settings for the active month so historical months remain intact."""
    conn = get_conn()
    try:
        cur = conn.cursor()
        for _, r in df.iterrows():
            v_no = str(r.get("Vehicle No.", "")).strip()
            if v_no and v_no.lower() != "nan":
                if target_month_year:
                    cur.execute(
                        "UPDATE salary_settings SET driver_name = %s, owner_name = %s, basic_salary = %s WHERE vehicle_no = %s AND month_year = %s",
                        (
                            str(r.get("Default Driver", "")),
                            str(r.get("Owner Name", "Ko Shein Mon")),
                            safe_int(r.get("Basic Salary", 200000), 200000),
                            v_no,
                            target_month_year
                        )
                    )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def save_vehicles_df(df, active_month_year=None):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM vehicles")
        rows = []
        for _, r in df.iterrows():
            v_no = str(r.get("Vehicle No.", "")).strip()
            if v_no and v_no.lower() != "nan":
                rows.append((
                    v_no,
                    str(r.get("Vehicle Type", "")),
                    str(r.get("Owner Name", "Ko Shein Mon")),
                    str(r.get("Default Driver", "")),
                    safe_int(r.get("Basic Salary", 200000), 200000)
                ))
        if rows:
            execute_values(
                cur,
                "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary) VALUES %s",
                rows
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    if active_month_year:
        sync_vehicle_master_to_salary_settings(df, active_month_year)


def load_routes_df():
    conn = get_conn()
    try:
        df = pd.read_sql_query(
            'SELECT route_name AS "Route Name", base_rate AS "Base Rate", fuel_extra AS "Fuel Extra", driver_comm AS "Driver Comm." FROM routes_master ORDER BY route_name ASC',
            conn
        )
        return df
    finally:
        release_conn(conn)


def save_routes_df(df):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM routes_master")
        rows = []
        for _, r in df.iterrows():
            r_name = str(r.get("Route Name", "")).strip()
            if r_name and r_name.lower() != "nan":
                rows.append((
                    r_name,
                    float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0),
                    float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0),
                    float(pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0),
                ))
        if rows:
            execute_values(
                cur,
                "INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm) VALUES %s",
                rows
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def load_expense_presets_df():
    conn = get_conn()
    try:
        df = pd.read_sql_query(
            'SELECT preset_name AS "Preset Name", category AS "Category", description AS "Description", default_amount AS "Default Amount" FROM expense_presets ORDER BY preset_name ASC',
            conn
        )
        return df
    finally:
        release_conn(conn)


def save_expense_presets_df(df):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM expense_presets")
        rows = []
        for _, r in df.iterrows():
            p_name = str(r.get("Preset Name", "")).strip()
            if p_name and p_name.lower() != "nan":
                rows.append((
                    p_name,
                    str(r.get("Category", "Repair/Service") or "Repair/Service"),
                    str(r.get("Description", "") or ""),
                    float(pd.to_numeric(r.get("Default Amount", 0), errors="coerce") or 0),
                ))
        if rows:
            execute_values(
                cur,
                "INSERT INTO expense_presets (preset_name, category, description, default_amount) VALUES %s",
                rows
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def insert_single_expense(m_yr, veh, exp_dict):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
        """, (
            m_yr, veh,
            exp_dict["Date"].strftime("%Y-%m-%d"),
            exp_dict["Category"],
            exp_dict["Description"],
            exp_dict["Voucher No."],
            float(exp_dict["Amount"])
        ))
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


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
        return df
    finally:
        release_conn(conn)


def insert_single_trip(m_yr, veh, driver_name, trip_dict):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO trips (
                month_year, vehicle_no, driver_name, trip_date, status, route,
                base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                diesel, driver_comm, remark
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """, (
            m_yr, veh, driver_name,
            trip_dict["Date"].strftime("%Y-%m-%d"),
            trip_dict["Status"],
            trip_dict["Route (Warehouse)"],
            float(trip_dict["Base Rate"]),
            float(trip_dict["Fuel Extra"]),
            float(trip_dict["Empty"]),
            float(trip_dict["Empty Night"]),
            float(trip_dict["Night Over"]),
            float(trip_dict["Day Over"]),
            float(trip_dict["Diesel"]),
            float(trip_dict["Driver Comm."]),
            trip_dict["Remark"]
        ))
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def save_trips_for_vehicle_month(m_yr, veh, driver_name, edited_df):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM trips WHERE month_year = %s AND vehicle_no = %s", (m_yr, veh))
        rows = []
        for _, r in edited_df.iterrows():
            dt_val = r.get("Date")
            st_val = str(r.get("Status", "")).strip()
            if pd.isna(dt_val) and not st_val:
                continue
            dt_str = pd.to_datetime(dt_val).strftime("%Y-%m-%d") if pd.notna(dt_val) else date.today().strftime("%Y-%m-%d")
            rows.append((
                m_yr, veh, driver_name, dt_str, st_val or "Trip",
                str(r.get("Route (Warehouse)", "") or ""),
                float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Empty", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Empty Night", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Night Over", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Day Over", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Diesel", 0), errors="coerce") or 0),
                float(pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0),
                str(r.get("Remark", "") or "")
            ))
        if rows:
            execute_values(cur, """
                INSERT INTO trips (
                    month_year, vehicle_no, driver_name, trip_date, status, route,
                    base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                    diesel, driver_comm, remark
                ) VALUES %s
            """, rows)
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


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
        return df
    finally:
        release_conn(conn)


def save_expenses_for_vehicle_month(m_yr, veh, edited_df):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM expenses WHERE month_year = %s AND vehicle_no = %s", (m_yr, veh))
        rows = []
        for _, r in edited_df.iterrows():
            desc = str(r.get("Description", "") or "").strip()
            amt = float(pd.to_numeric(r.get("Amount", 0), errors="coerce") or 0)
            if not desc and amt == 0:
                continue
            dt_val = r.get("Date")
            dt_str = pd.to_datetime(dt_val).strftime("%Y-%m-%d") if pd.notna(dt_val) else date.today().strftime("%Y-%m-%d")
            rows.append((
                m_yr, veh, dt_str,
                str(r.get("Category", "Repair/Service") or "Repair/Service"),
                desc,
                str(r.get("Voucher No.", "") or ""),
                amt
            ))
        if rows:
            execute_values(cur, """
                INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount)
                VALUES %s
            """, rows)
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def load_salary_setting(m_yr, veh, default_driver, default_owner, default_sal):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT driver_name, owner_name, basic_salary, deductions FROM salary_settings WHERE month_year = %s AND vehicle_no = %s",
            (m_yr, veh)
        )
        row = cur.fetchone()
        cur.close()
        if row:
            return {
                "Driver Name": row[0] if row[0] else default_driver,
                "Owner Name": row[1] if row[1] else default_owner,
                "Basic Salary": int(row[2]),
                "Deductions": int(row[3])
            }
        return {
            "Driver Name": default_driver,
            "Owner Name": default_owner,
            "Basic Salary": int(default_sal),
            "Deductions": 0
        }
    finally:
        release_conn(conn)


def save_salary_setting(m_yr, veh, driver_name, owner_name, basic_sal, deductions):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO salary_settings (month_year, vehicle_no, driver_name, owner_name, basic_salary, deductions)
            VALUES (%s, %s, %s, %s, %s, %s)
            ON CONFLICT (month_year, vehicle_no) DO UPDATE SET
                driver_name = EXCLUDED.driver_name,
                owner_name = EXCLUDED.owner_name,
                basic_salary = EXCLUDED.basic_salary,
                deductions = EXCLUDED.deductions
        """, (m_yr, veh, driver_name, owner_name, int(basic_sal), int(deductions)))
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def export_full_json_backup():
    conn = get_conn()
    try:
        backup_data = {
            "exported_at": datetime.now().isoformat(),
            "vehicles": pd.read_sql_query("SELECT * FROM vehicles", conn).to_dict(orient="records"),
            "routes_master": pd.read_sql_query("SELECT * FROM routes_master", conn).to_dict(orient="records"),
            "expense_presets": pd.read_sql_query("SELECT * FROM expense_presets", conn).to_dict(orient="records"),
            "trips": pd.read_sql_query("SELECT * FROM trips", conn).to_dict(orient="records"),
            "expenses": pd.read_sql_query("SELECT * FROM expenses", conn).to_dict(orient="records"),
            "salary_settings": pd.read_sql_query("SELECT * FROM salary_settings", conn).to_dict(orient="records"),
        }
        return json.dumps(backup_data, ensure_ascii=False, indent=2)
    finally:
        release_conn(conn)


init_db()


# ---------------------------------------------------------
# Driver Pay Slip Data Builder & 2-Up A4 Portrait Sheet
# ---------------------------------------------------------
def collect_driver_payslips_from_db(m_yr, target_veh=None):
    reg_df = load_vehicles_df()
    vehicles_to_build = [target_veh] if target_veh else reg_df["Vehicle No."].dropna().tolist()
    payslips = []

    for idx, veh in enumerate(vehicles_to_build, start=1):
        v_row = reg_df[reg_df["Vehicle No."] == veh]
        def_own = str(v_row.iloc[0]["Owner Name"]) if not v_row.empty else "Ko Shein Mon"
        def_drv = str(v_row.iloc[0]["Default Driver"]) if not v_row.empty else "Driver"
        def_sal = int(v_row.iloc[0]["Basic Salary"]) if not v_row.empty else 200000

        sal_s = load_salary_setting(m_yr, veh, def_drv, def_own, def_sal)
        t_sub = load_trips_df(m_yr, veh)

        valid_trips = t_sub[t_sub["Status"] == "Trip"].copy() if not t_sub.empty else pd.DataFrame()
        total_trips = int(len(valid_trips))
        total_comm = float(t_sub["Driver Comm."].fillna(0).sum()) if not t_sub.empty else 0.0

        route_summary = []
        if not valid_trips.empty:
            valid_trips["RouteClean"] = valid_trips["Route (Warehouse)"].fillna("").replace("", "Unspecified Route")
            valid_trips["CommClean"] = pd.to_numeric(valid_trips["Driver Comm."], errors="coerce").fillna(0)
            grp = valid_trips.groupby("RouteClean", as_index=False, sort=False).agg(
                trip_count=("RouteClean", "count"),
                total_comm=("CommClean", "sum")
            )
            for _, r in grp.iterrows():
                cnt = int(r["trip_count"])
                amt = float(r["total_comm"])
                rate = int(amt / cnt) if cnt > 0 else 0
                route_summary.append({
                    "route": str(r["RouteClean"]),
                    "count": cnt,
                    "rate": rate,
                    "amount": amt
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
            "routes": route_summary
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

    fill_navy = PatternFill(start_color=NAVY_DARK, end_color=NAVY_DARK, fill_type="solid")
    fill_sub = PatternFill(start_color=SUB_BG, end_color=SUB_BG, fill_type="solid")
    fill_tot = PatternFill(start_color=TOT_BG, end_color=TOT_BG, fill_type="solid")
    fill_net = PatternFill(start_color=NET_BG, end_color=NET_BG, fill_type="solid")
    num_fmt = "#,##0"

    col_widths = {1: 27, 2: 14, 3: 2.5, 4: 30, 5: 8, 6: 11, 7: 13}
    for ci, w in col_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    cur_r = 1
    for i, p in enumerate(payslips):
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
        c_h = ws.cell(
            row=cur_r, column=1,
            value=f"GENIUS TRUCK PORTAL  |  DRIVER PAY SLIP ({p['month']})  |  Slip #{p['slip_no']}"
        )
        c_h.font = f_banner
        c_h.fill = fill_navy
        c_h.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[cur_r].height = 23
        cur_r += 1

        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=3)
        c_m1 = ws.cell(row=cur_r, column=1, value=f"Driver: {p['driver_name']}  ({p['vehicle_no']})")
        c_m1.font = f_bld
        c_m1.fill = fill_sub
        c_m1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=7)
        c_m2 = ws.cell(
            row=cur_r, column=4,
            value=f"Total Completed Trips: {p['total_trips']}   |   Issue Date: {date.today().strftime('%d-%b-%Y')}"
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
            routes_list.append({"route": "Additional Routes", "count": extra_cnt, "rate": 0, "amount": extra_amt})

        body_rows = max(7, len(routes_list) + 1)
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
                c_rt_name.alignment = Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=True)

                c_cnt = ws.cell(row=rn, column=5, value=rt["count"])
                c_cnt.font = f_reg
                c_cnt.alignment = Alignment(horizontal="center", vertical="center")

                c_rt = ws.cell(row=rn, column=6, value=rt["rate"] if rt["rate"] > 0 else "-")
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
                c_tot_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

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
            row=cur_r, column=1,
            value=f"NET PAYABLE AMOUNT :   {p['net_pay']:,.0f} MMK"
        )
        c_net.font = f_net
        c_net.fill = fill_net
        c_net.alignment = Alignment(horizontal="center", vertical="center")
        for ci in range(1, 8):
            ws.cell(row=cur_r, column=ci).border = net_b
        ws.row_dimensions[cur_r].height = 23
        cur_r += 1

        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=3)
        c_s1 = ws.cell(row=cur_r, column=1, value=f"Paid By ({p['owner_name']}): ______________________")
        c_s1.font = f_reg
        c_s1.alignment = Alignment(horizontal="left", vertical="bottom")

        ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=7)
        c_s2 = ws.cell(row=cur_r, column=4, value=f"Received By ({p['driver_name']}): ______________________")
        c_s2.font = f_reg
        c_s2.alignment = Alignment(horizontal="right", vertical="bottom")
        ws.row_dimensions[cur_r].height = 26
        cur_r += 1

        if i % 2 == 0 and i < len(payslips) - 1:
            ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
            c_cut = ws.cell(
                row=cur_r, column=1,
                value="- - - - - - - - - - - - - - - - - - - - - - - - - -  CUT HERE  - - - - - - - - - - - - - - - - - - - - - - - - - -"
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
def populate_vehicle_sheet(ws, veh, m_yr, owner, driver, trips_df, exp_df, basic_sal, drv_ded):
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

    fill_navy = PatternFill(start_color=NAVY_DARK, end_color=NAVY_DARK, fill_type="solid")
    fill_slate = PatternFill(start_color=SLATE_MED, end_color=SLATE_MED, fill_type="solid")
    fill_zebra = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
    fill_total = PatternFill(start_color=TOTAL_FILL, end_color=TOTAL_FILL, fill_type="solid")
    fill_meta = PatternFill(start_color=INPUT_BG, end_color=INPUT_BG, fill_type="solid")
    num_fmt = "#,##0"

    ws.merge_cells("A1:P1")
    ws["A1"] = f"VEHICLE TRIP & EXPENSE LOG — {m_yr.upper()} ({veh})"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_navy
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.row_dimensions[2].height = 18
    metas = [("A2", "Vehicle:", "B2", veh), ("D2", "Month/Year:", "E2", m_yr),
             ("G2", "Owner:", "H2", owner), ("K2", "Driver:", "L2", driver)]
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
        "SR", "Date", "Status", "Route (Warehouse)",
        "Base Rate", "Fuel Extra", "Total Rate",
        "Empty", "Empty Night", "Night Over", "Day Over",
        "Gross Total", "Diesel", "Net Balance", "Driver Comm.", "Remark"
    ]
    ws.row_dimensions[4].height = 24
    for ci, ht in enumerate(headers, start=1):
        c = ws.cell(row=4, column=ci, value=ht)
        c.font = f_hdr
        c.fill = fill_slate
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = grid_b

    start_r = 5
    max_rows = max(31, len(trips_df))
    end_r = start_r + max_rows - 1

    for idx in range(max_rows):
        r = start_r + idx
        ws.row_dimensions[r].height = 16.5
        r_fill = fill_zebra if idx % 2 == 1 else PatternFill(fill_type=None)

        ws.cell(row=r, column=1, value=f'=IF(C{r}="Trip", COUNTIF($C$5:C{r}, "Trip"), "")').alignment = Alignment(horizontal="center", vertical="center")
        c_dt = ws.cell(row=r, column=2)
        c_dt.number_format = "DD-MM-YYYY"
        c_dt.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=4).alignment = Alignment(horizontal="left", vertical="center")

        for ci in [5, 6, 8, 9, 10, 11, 13, 15]:
            c = ws.cell(row=r, column=ci)
            c.number_format = num_fmt
            c.alignment = Alignment(horizontal="right", vertical="center")

        c_tr = ws.cell(row=r, column=7, value=f'=IF(SUM(E{r}:F{r})=0, "", SUM(E{r}:F{r}))')
        c_tr.number_format = num_fmt
        c_tr.alignment = Alignment(horizontal="right", vertical="center")

        c_gr = ws.cell(row=r, column=12, value=f'=IF((N(G{r})+SUM(H{r}:K{r}))=0, "", N(G{r})+SUM(H{r}:K{r}))')
        c_gr.number_format = num_fmt
        c_gr.alignment = Alignment(horizontal="right", vertical="center")

        c_nb = ws.cell(row=r, column=14, value=f'=IF(AND(L{r}="", M{r}=""), "", N(L{r})-N(M{r}))')
        c_nb.number_format = num_fmt
        c_nb.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=r, column=16).alignment = Alignment(horizontal="left", vertical="center")

        if idx < len(trips_df):
            row_d = trips_df.iloc[idx]
            if pd.notna(row_d.get("Date")):
                ws.cell(row=r, column=2, value=pd.to_datetime(row_d["Date"]).date())
            ws.cell(row=r, column=3, value=row_d.get("Status", ""))
            ws.cell(row=r, column=4, value=row_d.get("Route (Warehouse)", ""))
            col_map = {
                5: "Base Rate", 6: "Fuel Extra", 8: "Empty", 9: "Empty Night",
                10: "Night Over", 11: "Day Over", 13: "Diesel", 15: "Driver Comm."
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

    ws.conditional_formatting.add(f"C{start_r}:C{end_r}", CellIsRule(operator="equal", formula=['"Trip"'],
        fill=PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
        font=Font(name="Calibri", size=9, bold=True, color="166534")))
    ws.conditional_formatting.add(f"C{start_r}:C{end_r}", CellIsRule(operator="equal", formula=['"Maintenance"'],
        fill=PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
        font=Font(name="Calibri", size=9, bold=True, color="92400E")))
    ws.conditional_formatting.add(f"C{start_r}:C{end_r}", CellIsRule(operator="equal", formula=['"Off/Leave"'],
        fill=PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid"),
        font=Font(name="Calibri", size=9, italic=True, color="475569")))

    tot_r = end_r + 1
    ws.row_dimensions[tot_r].height = 20
    ws.cell(row=tot_r, column=1, value=f"=MAX(A{start_r}:A{end_r})").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=tot_r, column=2, value="TOTAL TRIPS").alignment = Alignment(horizontal="left", vertical="center")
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

    ws.row_dimensions[tot_r + 1].height = 8
    exp_hdr_r = tot_r + 2
    ws.row_dimensions[exp_hdr_r].height = 20

    ws.merge_cells(f"A{exp_hdr_r}:G{exp_hdr_r}")
    ws[f"A{exp_hdr_r}"] = "MAINTENANCE & OTHER EXPENSES"
    ws[f"A{exp_hdr_r}"].font = f_hdr
    ws[f"A{exp_hdr_r}"].fill = fill_navy
    ws[f"A{exp_hdr_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    exp_sub_r = exp_hdr_r + 1
    ws.row_dimensions[exp_sub_r].height = 18
    ws.cell(row=exp_sub_r, column=1, value="No.").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=exp_sub_r, column=2, value="Date").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=exp_sub_r, column=3, value="Category").alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"D{exp_sub_r}:E{exp_sub_r}")
    ws.cell(row=exp_sub_r, column=4, value="Description").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=exp_sub_r, column=6, value="Voucher").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=exp_sub_r, column=7, value="Amount").alignment = Alignment(horizontal="center", vertical="center")
    for ci in range(1, 8):
        c = ws.cell(row=exp_sub_r, column=ci)
        c.font = f_hdr
        c.fill = fill_slate
        c.border = grid_b

    exp_s = exp_sub_r + 1
    exp_rows_cnt = max(8, len(exp_df))
    exp_e = exp_s + exp_rows_cnt - 1

    for idx in range(exp_rows_cnt):
        r = exp_s + idx
        ws.row_dimensions[r].height = 17
        ws.cell(row=r, column=1, value=idx + 1).alignment = Alignment(horizontal="center", vertical="center")
        cdt = ws.cell(row=r, column=2)
        cdt.number_format = "DD-MM-YYYY"
        cdt.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(f"D{r}:E{r}")
        ws.cell(row=r, column=4).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r, column=6).alignment = Alignment(horizontal="center", vertical="center")
        camt = ws.cell(row=r, column=7)
        camt.number_format = num_fmt
        camt.alignment = Alignment(horizontal="right", vertical="center")

        if idx < len(exp_df):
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
    ws[f"A{exp_tot_r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"G{exp_tot_r}"] = f"=SUM(G{exp_s}:G{exp_e})"
    ws[f"G{exp_tot_r}"].number_format = num_fmt
    ws[f"G{exp_tot_r}"].alignment = Alignment(horizontal="right", vertical="center")
    for ci in range(1, 8):
        c = ws.cell(row=exp_tot_r, column=ci)
        c.font = f_bld
        c.fill = fill_total
        c.border = total_b

    ws.merge_cells(f"K{exp_hdr_r}:P{exp_hdr_r}")
    ws[f"K{exp_hdr_r}"] = "MONTHLY FINANCIAL SUMMARY"
    ws[f"K{exp_hdr_r}"].font = f_hdr
    ws[f"K{exp_hdr_r}"].fill = fill_navy
    ws[f"K{exp_hdr_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    r0 = exp_sub_r
    sum_defs = [
        (r0, "1. Total Gross Trip Income", f"=L{tot_r}", False, False),
        (r0 + 1, "2. (-) Total Diesel Cost", f"=M{tot_r}", False, False),
        (r0 + 2, "3. Net Operating Balance", f"=P{r0}-P{r0+1}", True, False),
        (r0 + 3, "4. (-) Driver Trip Commission", f"=O{tot_r}", False, False),
        (r0 + 4, "5. (-) Driver Basic Salary", float(basic_sal), False, True),
        (r0 + 5, "6. (-) Driver Deductions / Fines", float(drv_ded), False, True),
        (r0 + 6, "7. Total Driver Net Pay", f"=P{r0+3}+P{r0+4}-P{r0+5}", True, False),
        (r0 + 7, "8. (-) Maintenance & Other Expenses", f"=G{exp_tot_r}", False, False),
        (r0 + 8, "9. OWNER NET BALANCE", f"=P{r0+2}-P{r0+6}-P{r0+7}", True, False),
    ]
    for ri, lbl, f_val, is_b, is_in in sum_defs:
        ws.merge_cells(f"K{ri}:O{ri}")
        ws[f"K{ri}"] = lbl
        ws[f"K{ri}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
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

    ws.print_area = f"A1:P{exp_tot_r}"
    col_widths = {
        1: 8, 2: 11.5, 3: 12, 4: 21, 5: 11, 6: 10.5, 7: 11.5,
        8: 10, 9: 10.5, 10: 10, 11: 10, 12: 12.5, 13: 11, 14: 12.5, 15: 11.5, 16: 22
    }
    for ci, w in col_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    return tot_r, exp_tot_r, r0 + 8


def build_fleet_workbook_from_db(m_yr, target_veh=None, include_trip_sheets=True, include_payslips=True):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    reg_df = load_vehicles_df()
    vehicles_to_build = [target_veh] if target_veh else reg_df["Vehicle No."].dropna().tolist()
    sheet_refs = []

    if include_trip_sheets:
        for veh in vehicles_to_build:
            v_row = reg_df[reg_df["Vehicle No."] == veh]
            def_own = str(v_row.iloc[0]["Owner Name"]) if not v_row.empty else "Ko Shein Mon"
            def_drv = str(v_row.iloc[0]["Default Driver"]) if not v_row.empty else ""
            def_sal = int(v_row.iloc[0]["Basic Salary"]) if not v_row.empty else 200000

            sal_s = load_salary_setting(m_yr, veh, def_drv, def_own, def_sal)
            t_sub = load_trips_df(m_yr, veh)
            e_sub = load_expenses_df(m_yr, veh)

            safe_sheet_name = veh.replace("/", "-")[:31]
            ws = wb.create_sheet(title=safe_sheet_name)
            tot_r, exp_tot_r, owner_net_r = populate_vehicle_sheet(
                ws, veh, m_yr, sal_s["Owner Name"], sal_s["Driver Name"],
                t_sub, e_sub, sal_s["Basic Salary"], sal_s["Deductions"]
            )
            sheet_refs.append((veh, safe_sheet_name, sal_s["Driver Name"], tot_r, exp_tot_r, owner_net_r))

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
            tot_b = Border(left=thin_s, right=thin_s, top=Side(border_style="thin", color=NAVY), bottom=Side(border_style="double", color=NAVY))

            ws_sum.merge_cells("A1:I1")
            ws_sum["A1"] = f"ALL-FLEET MONTHLY SUMMARY REPORT — {m_yr.upper()}"
            ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
            ws_sum["A1"].fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
            ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
            ws_sum.row_dimensions[1].height = 26

            hdrs = [
                "Vehicle No.", "Driver Name", "Total Trips", "Gross Income",
                "Diesel Cost", "Driver Net Pay", "Maint. & Vouchers",
                "Owner Net Balance", "Profit Margin %"
            ]
            ws_sum.row_dimensions[3].height = 24
            for ci, ht in enumerate(hdrs, start=1):
                c = ws_sum.cell(row=3, column=ci, value=ht)
                c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                c.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c.border = grid_b

            for idx, (veh, s_name, drv, tot_r, exp_tot_r, owner_net_r) in enumerate(sheet_refs):
                r = 4 + idx
                ws_sum.row_dimensions[r].height = 20
                q_s = f"'{s_name}'"
                ws_sum.cell(row=r, column=1, value=veh).alignment = Alignment(horizontal="center", vertical="center")
                ws_sum.cell(row=r, column=2, value=drv).alignment = Alignment(horizontal="left", vertical="center")
                ws_sum.cell(row=r, column=3, value=f"={q_s}!A{tot_r}").alignment = Alignment(horizontal="center", vertical="center")
                ws_sum.cell(row=r, column=4, value=f"={q_s}!L{tot_r}").number_format = "#,##0"
                ws_sum.cell(row=r, column=5, value=f"={q_s}!M{tot_r}").number_format = "#,##0"
                ws_sum.cell(row=r, column=6, value=f"={q_s}!P{owner_net_r - 2}").number_format = "#,##0"
                ws_sum.cell(row=r, column=7, value=f"={q_s}!G{exp_tot_r}").number_format = "#,##0"
                ws_sum.cell(row=r, column=8, value=f"={q_s}!P{owner_net_r}").number_format = "#,##0"
                ws_sum.cell(row=r, column=9, value=f"=IF(D{r}=0, 0, H{r}/D{r})").number_format = "0.0%"

                for ci in range(1, 10):
                    c = ws_sum.cell(row=r, column=ci)
                    c.font = Font(name="Calibri", size=10)
                    c.border = grid_b

            end_sum_r = 4 + len(sheet_refs)
            ws_sum.row_dimensions[end_sum_r].height = 22
            ws_sum.cell(row=end_sum_r, column=1, value="FLEET TOTAL").alignment = Alignment(horizontal="center", vertical="center")
            ws_sum.cell(row=end_sum_r, column=2, value=f"{len(sheet_refs)} Vehicles").alignment = Alignment(horizontal="left", vertical="center")
            ws_sum.cell(row=end_sum_r, column=3, value=f"=SUM(C4:C{end_sum_r-1})").alignment = Alignment(horizontal="center", vertical="center")
            for ci in range(4, 9):
                cl = get_column_letter(ci)
                c = ws_sum.cell(row=end_sum_r, column=ci, value=f"=SUM({cl}4:{cl}{end_sum_r-1})")
                c.number_format = "#,##0"
            ws_sum.cell(row=end_sum_r, column=9, value=f"=IF(D{end_sum_r}=0, 0, H{end_sum_r}/D{end_sum_r})").number_format = "0.0%"

            for ci in range(1, 10):
                c = ws_sum.cell(row=end_sum_r, column=ci)
                c.font = Font(name="Calibri", size=10, bold=True)
                c.fill = PatternFill(start_color=TOT_F, end_color=TOT_F, fill_type="solid")
                c.border = tot_b

            chart = BarChart()
            chart.type = "col"
            chart.grouping = "clustered"
            chart.title = f"Fleet Financial Comparison ({m_yr})"
            chart.y_axis.title = "Amount (MMK)"
            chart.x_axis.title = "Vehicle"
            chart.width = 18
            chart.height = 9.5
            data_ref = Reference(ws_sum, min_col=4, min_row=3, max_col=8, max_row=end_sum_r - 1)
            cats_ref = Reference(ws_sum, min_col=1, min_row=4, max_row=end_sum_r - 1)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            ws_sum.add_chart(chart, f"A{end_sum_r + 2}")

            for ci, w in {1: 14, 2: 22, 3: 13, 4: 16, 5: 15, 6: 17, 7: 18, 8: 19, 9: 15}.items():
                ws_sum.column_dimensions[get_column_letter(ci)].width = w

    if include_payslips:
        payslips = collect_driver_payslips_from_db(m_yr, target_veh=target_veh)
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
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, xlsx_path], check=True)
        with open(os.path.join(tmpdir, f"{base_filename}.pdf"), "rb") as pf:
            return pf.read()


# ---------------------------------------------------------
# Sidebar Navigation & Context Selectors (Role-Based + Profile Card)
# ---------------------------------------------------------
vehicles_df = load_vehicles_df()
routes_df = load_routes_df()
exp_presets_df = load_expense_presets_df()

current_user = st.session_state["authenticated_user"]
is_admin = (current_user == "admin")
role_badge = "ADMIN" if is_admin else "STAFF"
user_initial = current_user[0].upper() if current_user else "U"

with st.sidebar:
    if LOGO_DATA_URI:
        st.markdown(f"""
        <div class="sidebar-brand-wrap">
            <img src="{LOGO_DATA_URI}" class="sidebar-logo-img" alt="Logo"/>
            <div class="sidebar-brand-title">Genius Truck Portal</div>
        </div>
        """, unsafe_allow_html=True)
    else:
        st.markdown("## **Genius Truck Portal**")

    st.markdown(f"""
    <div class="sidebar-user-card">
        <div class="sidebar-user-avatar">
            {user_initial}
            <div class="sidebar-live-dot-abs"></div>
        </div>
        <div style="overflow:hidden;">
            <div style="font-size:0.88rem; font-weight:700; color:#F8FAFC; line-height:1.2;">{current_user} <span style="font-size:0.72rem; color:#94A3B8; font-weight:600;">({role_badge})</span></div>
            <div style="font-size:0.74rem; color:#10B981; font-weight:600; margin-top:2px;">● Cloud DB • Online</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.divider()
    st.markdown('<div class="sidebar-section-lbl">NAVIGATION</div>', unsafe_allow_html=True)

    if is_admin:
        nav_options = [
            "Executive Dashboard",
            "Daily Operations",
            "Fleet & Rate Master",
            "Reports & Export"
        ]
    else:
        nav_options = [
            "Daily Operations",
            "Reports & Export"
        ]

    nav_page = st.radio(
        "NAVIGATION",
        nav_options,
        label_visibility="collapsed"
    )

    st.divider()
    st.markdown('<div class="sidebar-section-lbl">ACTIVE PERIOD & VEHICLE</div>', unsafe_allow_html=True)
    months_list = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    years_list = [2025, 2026, 2027, 2028, 2029, 2030]
    mc_1, mc_2 = st.columns([1, 1])
    with mc_1:
        sel_month = st.selectbox("Month", options=months_list, index=11)
    with mc_2:
        sel_year = st.selectbox("Year", options=years_list, index=1)
    month_year = f"{sel_month}-{sel_year}"

    vehicle_list = vehicles_df["Vehicle No."].dropna().tolist()
    if not vehicle_list:
        vehicle_list = ["6D-6342"]
    selected_vehicle = st.selectbox("Selected Vehicle", options=vehicle_list)

    veh_info = vehicles_df[vehicles_df["Vehicle No."] == selected_vehicle]
    if not veh_info.empty:
        default_owner = str(veh_info.iloc[0]["Owner Name"])
        default_driver = str(veh_info.iloc[0]["Default Driver"])
        default_sal = int(veh_info.iloc[0]["Basic Salary"])
        veh_type = str(veh_info.iloc[0]["Vehicle Type"])
    else:
        default_owner, default_driver, default_sal, veh_type = "Ko Shein Mon", "", 200000, ""

    st.divider()
    st.caption("● Live Connection • Supabase PostgreSQL")
    if is_admin:
        if st.button("Prepare Cloud JSON Backup", use_container_width=True):
            st.session_state["json_backup_ready"] = export_full_json_backup()

        if "json_backup_ready" in st.session_state:
            st.download_button(
                label="Download JSON Backup",
                data=st.session_state["json_backup_ready"],
                file_name=f"fleet_cloud_backup_{date.today().strftime('%Y%m%d')}.json",
                mime="application/json",
                use_container_width=True
            )

    if st.button("Logout", use_container_width=True):
        st.session_state["authenticated_user"] = None
        st.rerun()


# ---------------------------------------------------------
# Helper: Aggregate All-Fleet Metrics for Selected Month
# ---------------------------------------------------------
def get_fleet_summary_df(m_yr):
    rows = []
    t_all = load_trips_df(m_yr).fillna(0)
    e_all = load_expenses_df(m_yr).fillna(0)

    for _, vrow in vehicles_df.iterrows():
        v_no = vrow["Vehicle No."]
        sal_d = load_salary_setting(m_yr, v_no, vrow["Default Driver"], vrow["Owner Name"], int(vrow["Basic Salary"]))
        t_v = t_all[t_all["Vehicle No."] == v_no] if not t_all.empty else pd.DataFrame()
        e_v = e_all[e_all["Vehicle No."] == v_no] if not e_all.empty else pd.DataFrame()

        t_cnt = int((t_v["Status"] == "Trip").sum()) if not t_v.empty else 0
        g_inc = float(t_v[["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over"]].sum().sum()) if not t_v.empty else 0.0
        dsl = float(t_v["Diesel"].sum()) if not t_v.empty else 0.0
        comm = float(t_v["Driver Comm."].sum()) if not t_v.empty else 0.0
        drv_net = (comm + sal_d["Basic Salary"] - sal_d["Deductions"]) if (t_cnt > 0 or comm > 0 or not t_v.empty) else 0.0
        mnt = float(e_v["Amount"].sum()) if not e_v.empty else 0.0
        net_b = g_inc - dsl - drv_net - mnt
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
            "Owner Net Balance": net_b,
            "Margin %": margin
        })
    df_res = pd.DataFrame(rows)
    if not df_res.empty:
        df_res.insert(0, "Sr. No.", range(1, len(df_res) + 1))
    return df_res


# =========================================================
# PAGE 1: EXECUTIVE DASHBOARD (ADMIN ONLY — SVG SaaS UI)
# =========================================================
if nav_page == "Executive Dashboard" and is_admin:
    st.markdown(f"""
    <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:16px 22px; margin-bottom:18px; box-shadow:0 2px 6px rgba(15,23,42,0.03);">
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
                    ယာဉ်အားလုံး၏ လစဉ်ဝင်ငွေ၊ လည်ပတ်မှုကုန်ကျစရိတ်နှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက်
                </div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    df_sum = get_fleet_summary_df(month_year)

    tot_trips = int(df_sum["Trips"].sum()) if not df_sum.empty else 0
    tot_gross = float(df_sum["Gross Income"].sum()) if not df_sum.empty else 0.0
    tot_diesel = float(df_sum["Diesel Cost"].sum()) if not df_sum.empty else 0.0
    tot_driver = float(df_sum["Driver Net Pay"].sum()) if not df_sum.empty else 0.0
    tot_maint = float(df_sum["Maint. & Vouchers"].sum()) if not df_sum.empty else 0.0
    tot_cost = tot_diesel + tot_driver + tot_maint
    tot_net = float(df_sum["Owner Net Balance"].sum()) if not df_sum.empty else 0.0
    overall_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.markdown(f"""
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
        """, unsafe_allow_html=True)
    with k2:
        st.markdown(f"""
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
        """, unsafe_allow_html=True)
    with k3:
        cost_ratio = (tot_cost / tot_gross * 100) if tot_gross > 0 else 0.0
        st.markdown(f"""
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
        """, unsafe_allow_html=True)
    with k4:
        badge_cls = "badge-green" if tot_net >= 0 else "badge-red"
        st.markdown(f"""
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
        """, unsafe_allow_html=True)

    ch1, ch2 = st.columns([1.45, 1])
    with ch1:
        with st.container(border=True):
            st.markdown('<div class="section-header">ယာဉ်တစ်စီးချင်း ဝင်ငွေနှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက် (Vehicle Performance)</div>', unsafe_allow_html=True)
            if not df_sum.empty and df_sum["Gross Income"].sum() > 0:
                fig_bar = go.Figure()
                fig_bar.add_trace(go.Bar(name="Gross Income", x=df_sum["Vehicle No."], y=df_sum["Gross Income"], marker_color="#2563EB"))
                fig_bar.add_trace(go.Bar(name="Diesel Cost", x=df_sum["Vehicle No."], y=df_sum["Diesel Cost"], marker_color="#F59E0B"))
                fig_bar.add_trace(go.Bar(name="Owner Net Balance", x=df_sum["Vehicle No."], y=df_sum["Owner Net Balance"], marker_color="#10B981"))
                fig_bar.update_layout(
                    barmode="group", height=310, margin=dict(l=10, r=10, t=10, b=10),
                    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                )
                st.plotly_chart(fig_bar, use_container_width=True)
            else:
                st.info("ဂရပ်ဖစ်ပြသရန် Daily Operations တွင် ခရီးစဉ်စာရင်းများ စတင်ဖြည့်သွင်းပါ။")

    with ch2:
        with st.container(border=True):
            st.markdown('<div class="section-header">ကုန်ကျစရိတ် အချိုးအစားခွဲခြမ်းစိတ်ဖြာမှု (Cost Breakdown)</div>', unsafe_allow_html=True)
            if tot_cost > 0:
                cost_df = pd.DataFrame({
                    "Category": ["Diesel Cost", "Driver Pay & Comm.", "Maint. & Vouchers"],
                    "Amount": [tot_diesel, tot_driver, tot_maint]
                })
                fig_pie = px.pie(cost_df, names="Category", values="Amount", hole=0.58, color_discrete_sequence=["#F59E0B", "#3B82F6", "#EF4444"])
                fig_pie.update_layout(
                    height=310, margin=dict(l=10, r=10, t=10, b=10),
                    paper_bgcolor="rgba(0,0,0,0)",
                    legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5),
                    annotations=[dict(text=f"<b>{tot_cost/1e6:.2f}M</b><br><span style='font-size:11px;color:#64748B'>MMK</span>", x=0.5, y=0.5, font_size=18, showarrow=False)]
                )
                st.plotly_chart(fig_pie, use_container_width=True)
            else:
                st.info("ကုန်ကျစရိတ် အချက်အလက် မရှိသေးပါ။")

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown('<div class="section-header">ယာဉ်အားလုံး လစဉ်စာရင်းချုပ်ဇယား (Fleet Summary Matrix)</div>', unsafe_allow_html=True)
        st.dataframe(
            df_sum,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn("Sr. No.", width="small"),
                "Gross Income": st.column_config.NumberColumn("Gross Income (MMK)", format="localized"),
                "Diesel Cost": st.column_config.NumberColumn("Diesel Cost (MMK)", format="localized"),
                "Driver Net Pay": st.column_config.NumberColumn("Driver Net Pay (MMK)", format="localized"),
                "Maint. & Vouchers": st.column_config.NumberColumn("Maint. & Vouchers (MMK)", format="localized"),
                "Owner Net Balance": st.column_config.NumberColumn("Owner Net Balance (MMK)", format="localized"),
                "Margin %": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100),
            }
        )


# =========================================================
# PAGE 2: DAILY OPERATIONS (CLEAN SVG SaaS UI)
# =========================================================
elif nav_page == "Daily Operations":
    sal_setting = load_salary_setting(month_year, selected_vehicle, default_driver, default_owner, default_sal)

    st.markdown(f"""
    <div style="display:flex; align-items:center; justify-content:space-between; background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px; padding:14px 20px; margin-bottom:16px; box-shadow:0 2px 6px rgba(15,23,42,0.04);">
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
                {selected_vehicle}
            </span>
        </div>
    </div>
    """, unsafe_allow_html=True)

    with st.container(border=True):
        m_c1, m_c2, m_c3, m_c4 = st.columns([1.2, 1.2, 1.2, 1])
        with m_c1:
            owner_input = st.text_input("Owner Name", value=sal_setting["Owner Name"], key=f"own_{selected_vehicle}_{month_year}", disabled=not is_admin)
        with m_c2:
            driver_input = st.text_input("Driver Name", value=sal_setting["Driver Name"], key=f"drv_{selected_vehicle}_{month_year}", disabled=not is_admin)
        with m_c3:
            b_sal_in = st.number_input("Driver Basic Salary (MMK)", min_value=0, value=int(sal_setting["Basic Salary"]), step=10000, key=f"bs_{selected_vehicle}_{month_year}", disabled=not is_admin)
        with m_c4:
            d_ded_in = st.number_input("Deductions / Fines", min_value=0, value=int(sal_setting["Deductions"]), step=10000, key=f"dd_{selected_vehicle}_{month_year}")

    with st.expander("+ Quick Add Trip (ဂိုဒေါင်လမ်းကြောင်း ရွေးရုံဖြင့် နှုန်းထား အလိုအလျောက်ဖြည့်ရန်)", expanded=False):
        route_options = ["Custom Route (ကိုယ်တိုင်ရိုက်ထည့်ရန်)"] + routes_df["Route Name"].tolist()
        sel_route_preset = st.selectbox("Select Warehouse Route Preset", options=route_options)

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

            with st.container(key="save_quick_trip"):
                if st.form_submit_button("Add Trip & Save to Cloud", use_container_width=True):
                    insert_single_trip(month_year, selected_vehicle, driver_input, {
                        "Date": q_date, "Status": q_status, "Route (Warehouse)": q_route,
                        "Base Rate": q_base, "Fuel Extra": q_fuel, "Empty": q_emp,
                        "Empty Night": q_emp_n, "Night Over": q_night, "Day Over": q_day,
                        "Diesel": q_diesel, "Driver Comm.": q_comm, "Remark": q_rem
                    })
                    st.toast("ခရီးစဉ်အသစ်ကို Cloud Database ထဲသို့ သိမ်းဆည်းပြီးပါပြီ!")
                    st.rerun()

    db_trips = load_trips_df(month_year, selected_vehicle).drop(columns=["Month/Year", "Vehicle No.", "Driver Name"], errors="ignore")
    if db_trips.empty:
        db_trips = pd.DataFrame([{
            "Date": date.today(), "Status": "Trip", "Route (Warehouse)": "",
            "Base Rate": 0, "Fuel Extra": 0, "Empty": 0, "Empty Night": 0,
            "Night Over": 0, "Day Over": 0, "Diesel": 0, "Driver Comm.": 0, "Remark": ""
        }])
    db_trips_view = db_trips.copy()
    db_trips_view.insert(0, "Sr. No.", range(1, len(db_trips_view) + 1))

    with st.container(border=True):
        st.markdown("""
        <div class="section-header">
            <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563EB" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
                <rect x="3" y="4" width="18" height="18" rx="2" ry="2"/>
                <line x1="16" y1="2" x2="16" y2="6"/>
                <line x1="8" y1="2" x2="8" y2="6"/>
                <line x1="3" y1="10" x2="21" y2="10"/>
            </svg>
            နေ့စဉ် ခရီးစဉ်မှတ်တမ်းဇယား (Daily Trip Log)
        </div>
        """, unsafe_allow_html=True)
        edited_t_raw = st.data_editor(
            db_trips_view,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Sr. No.": st.column_config.NumberColumn("Sr. No.", disabled=True, width="small"),
                "Date": st.column_
