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
# Page Configuration & Enterprise SaaS Styling (Force Light Mode)
# ---------------------------------------------------------
st.set_page_config(
    page_title="Genius Truck Portal — Cloud Enterprise Fleet System",
    page_icon=LOGO_PATH if LOGO_PATH else "🚛",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    /* Force Light Mode for Main Area regardless of OS/Browser Dark Mode */
    .stApp,
    [data-testid="stAppViewContainer"],
    [data-testid="stHeader"] {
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

    /* Primary & Form Submit Buttons in Main Area */
    .main div[data-testid="stFormSubmitButton"] > button,
    .main div[data-testid="stDownloadButton"] > button {
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
    }
    .main div[data-testid="stFormSubmitButton"] > button:hover,
    .main div[data-testid="stDownloadButton"] > button:hover {
        background-color: #1D4ED8 !important;
    }
    .main div[data-testid="stFormSubmitButton"] > button p,
    .main div[data-testid="stDownloadButton"] > button p {
        color: #FFFFFF !important;
        font-weight: 600 !important;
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

    /* Sidebar Navigation Radio -> Clean Active Pill Buttons */
    section[data-testid="stSidebar"] div[role="radiogroup"] {
        gap: 6px;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label {
        background-color: transparent;
        padding: 10px 14px;
        border-radius: 9px;
        border: 1px solid transparent;
        transition: all 0.15s ease;
        margin-bottom: 2px;
        cursor: pointer;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {
        background-color: #1E293B;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label[data-checked="true"],
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
        background-color: #2563EB !important;
        border-color: #3B82F6 !important;
        box-shadow: 0 4px 12px rgba(37, 99, 235, 0.25);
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

    /* Sidebar Section Labels */
    .sidebar-section-lbl {
        font-size: 0.72rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #64748B;
        margin-bottom: 8px;
    }
    .sidebar-user-row {
        display: flex;
        align-items: center;
        gap: 6px;
        font-size: 0.80rem;
        color: #94A3B8;
        margin-top: 2px;
    }
    .sidebar-user-badge {
        background-color: #1E293B;
        color: #E2E8F0;
        border: 1px solid #334155;
        padding: 1px 7px;
        border-radius: 5px;
        font-family: monospace;
        font-size: 0.76rem;
    }
    .sidebar-live-dot {
        display: inline-block;
        width: 7px;
        height: 7px;
        border-radius: 50%;
        background-color: #10B981;
        box-shadow: 0 0 6px #10B981;
        margin: 0 2px 0 4px;
    }
    .sidebar-live-text {
        color: #10B981;
        font-weight: 600;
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
        font-size: 0.80rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #64748B;
        margin-bottom: 6px;
    }
    .kpi-value {
        font-size: 1.55rem;
        font-weight: 700;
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
        font-size: 1.05rem;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 12px;
        padding-bottom: 8px;
        border-bottom: 1px solid #F1F5F9;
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

    # Strict 380px single centered card layout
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
        if st.form_submit_button("🔐 Sign In to Genius Truck Portal", use_container_width=True):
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
        st.error("⚠️ `DATABASE_URL` မတွေ့ရှိပါ။ Streamlit Cloud Settings -> Secrets ထဲတွင် Supabase Connection URI ထည့်သွင်းပေးပါ။")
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


def load_expenses_df(m_yr=None
