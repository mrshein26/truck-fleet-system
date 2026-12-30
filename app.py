import streamlit as st

from core.auth import check_authentication
from core.database import init_db
from core.utils import get_logo_base64, get_logo_path
from services.fleet_service import load_vehicles_df
from views.daily_ops import render_daily_ops
from views.dashboard import render_dashboard
from views.master_config import render_master_config
from views.reports_export import render_reports_export

st.set_page_config(
    page_title="Genius Truck Portal",
    page_icon="🚛",
    layout="wide",
    initial_sidebar_state="expanded",
)

# 1. Database Initialization (Cached)
init_db()

# 2. Logo & Authentication
logo_path = get_logo_path()
logo_data_uri = get_logo_base64(logo_path)

if not check_authentication(logo_data_uri=logo_data_uri):
    st.stop()

current_user = st.session_state["authenticated_user"]
is_admin = current_user == "admin"

# 3. Sidebar UI & Navigation
with st.sidebar:
    if logo_data_uri:
        st.markdown(
            f'<div style="text-align:center; margin-bottom:10px;">'
            f'<img src="{logo_data_uri}" style="width:76px; height:76px; object-fit:contain; border-radius:12px;" />'
            f'<h3 style="margin:6px 0 0 0; font-size:1.15rem; font-weight:800;">Genius Truck Portal</h3>'
            f'<p style="margin:0; font-size:0.78rem; color:#64748B;">User: <b>{current_user}</b></p>'
            f'</div>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown(f"### 🚛 Genius Truck Portal\nUser: **{current_user}**")

    st.markdown("---")

    months = [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December",
    ]
    years = ["2025", "2026", "2027", "2028"]

    c_m, c_y = st.columns(2)
    sel_month = c_m.selectbox("Month", months, index=11, key="global_month")
    sel_year = c_y.selectbox("Year", years, index=1, key="global_year")
    active_month_year = f"{sel_month} {sel_year}"

    st.markdown("---")

    if is_admin:
        nav_options = [
            "Executive Dashboard",
            "Daily Operations",
            "Fleet & Rate Master",
            "Reports & Export",
        ]
    else:
        nav_options = ["Daily Operations"]

    default_page = st.session_state.get("nav_page", nav_options[0])
    if default_page not in nav_options:
        default_page = nav_options[0]

    page = st.radio(
        "Navigation",
        nav_options,
        index=nav_options.index(default_page),
        key="nav_page",
    )

    st.markdown("---")
    if st.button("Sign Out", use_container_width=True):
        st.session_state["authenticated_user"] = None
        st.rerun()

# 4. Load Shared Master Data (Cached)
vehicles_df = load_vehicles_df()

# 5. Route to Selected View
if page == "Executive Dashboard":
    render_dashboard(active_month_year, vehicles_df)
elif page == "Daily Operations":
    render_daily_ops(active_month_year, vehicles_df, current_user)
elif page == "Fleet & Rate Master":
    render_master_config(active_month_year)
elif page == "Reports & Export":
    render_reports_export(active_month_year, vehicles_df)
