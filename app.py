from datetime import date
import hashlib
import warnings
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components

from database import (
    dfs_are_equal, esc_html, export_full_json_backup, filter_entry_expenses, filter_entry_trips,
    get_conn, init_db, insert_single_expense, insert_single_trip, load_all_salary_settings_for_month,
    load_expense_presets_df, load_expenses_df, load_routes_df, load_salary_setting, load_trips_df,
    load_vehicles_df, release_conn, restore_full_json_backup, safe_int, safe_str,
    save_expense_presets_df, save_expenses_for_vehicle_month, save_routes_df, save_salary_setting,
    save_trips_for_vehicle_month, save_vehicles_df,
)
from reports import build_fleet_workbook_from_db, convert_excel_bytes_to_pdf
from styles import get_logo_base64, get_logo_path, inject_main_css

warnings.filterwarnings("ignore", message="pandas only supports SQLAlchemy connectable")

LOGO_PATH = get_logo_path()
LOGO_DATA_URI = get_logo_base64(LOGO_PATH)

st.set_page_config(
    page_title="Genius Truck Portal — Cloud Enterprise Fleet System",
    page_icon=LOGO_PATH if LOGO_PATH else "🚛",
    layout="wide",
    initial_sidebar_state="expanded",
)

for k, v in [("sidebar_mini", False), ("nav_page", "Daily Operations"), ("sel_month", "Dec"), ("sel_year", 2026), ("selected_vehicle", "6D-6342")]:
    if k not in st.session_state:
        st.session_state[k] = v

is_mini = st.session_state["sidebar_mini"]
inject_main_css(is_mini)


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
        """<style>
            [data-testid="stAppViewContainer"] .main .block-container,
            [data-testid="stMainBlockContainer"] { max-width: 390px !important; width: 390px !important; margin: 0 auto !important; padding-top: 0rem !important; }
            div[data-testid="stForm"] { background: #FFF !important; border: 1px solid #E2E8F0 !important; border-radius: 14px !important; padding: 28px 26px !important; margin-top: 15vh !important; }
            .login-logo-box { text-align: center !important; margin-bottom: 14px; padding-bottom: 14px; border-bottom: 1px solid #F1F5F9; }
            .login-logo-box img { width: 96px; height: 96px; object-fit: contain; margin: 0 auto 8px auto; display: block; }
        </style>""",
        unsafe_allow_html=True,
    )
    logo_html = f'<img src="{LOGO_DATA_URI}" alt="Logo"/>' if LOGO_DATA_URI else '<div style="background:#2563EB;color:#FFF;width:56px;height:56px;border-radius:14px;display:flex;align-items:center;justify-content:center;font-weight:800;font-size:26px;margin:0 auto 10px auto;">G</div>'
    with st.form("login_form"):
        st.markdown(f'<div class="login-logo-box">{logo_html}<h2 style="margin:0 0 4px 0;font-size:1.45rem;font-weight:800;color:#0F172A;">Genius Truck Portal</h2><p style="color:#64748B;font-size:0.82rem;margin:0;">Enterprise Fleet Trip, Expense & Payroll System</p></div>', unsafe_allow_html=True)
        u_in = st.text_input("Username", placeholder="admin / user01 / user02").strip().lower()
        p_in = st.text_input("Password", type="password", placeholder="••••••••")
        if st.form_submit_button("Sign In to Genius Truck Portal", use_container_width=True):
            if u_in in users_dict and verify_password(p_in, users_dict[u_in]):
                st.session_state["authenticated_user"] = u_in
                if u_in != "admin":
                    st.session_state["nav_page"] = "Daily Operations"
                st.rerun()
            else:
                st.error("Username သို့မဟုတ် Password မှားယွင်းနေပါသည်။")
    return False


if not check_authentication():
    st.stop()

init_db()

vehicles_df = load_vehicles_df()
routes_df = load_routes_df()
exp_presets_df = load_expense_presets_df()

current_user = st.session_state["authenticated_user"]
is_admin = current_user == "admin"
role_badge = "ADMIN" if is_admin else "STAFF"
months_list = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
years_list = [2025, 2026, 2027, 2028, 2029, 2030]
vehicle_list = vehicles_df["Vehicle No."].dropna().tolist() or ["6D-6342"]

if st.session_state["selected_vehicle"] not in vehicle_list:
    st.session_state["selected_vehicle"] = vehicle_list[0]

NAV_ITEMS = [("Executive Dashboard", ":material/dashboard:"), ("Daily Operations", ":material/assignment:"), ("Fleet & Rate Master", ":material/tune:"), ("Reports & Export", ":material/assessment:")]
allowed_nav = NAV_ITEMS if is_admin else [x for x in NAV_ITEMS if x[0] in ["Daily Operations", "Reports & Export"]]
if st.session_state["nav_page"] not in [x[0] for x in allowed_nav]:
    st.session_state["nav_page"] = allowed_nav[0][0]

with st.sidebar:
    if is_mini:
        logo_html_mini = f'<img src="{LOGO_DATA_URI}" class="sidebar-logo-img" alt="G"/>' if LOGO_DATA_URI else '<div class="sidebar-brand-badge">G</div>'
        st.markdown(f'<div style="display:flex;justify-content:center;margin-bottom:8px;">{logo_html_mini}</div>', unsafe_allow_html=True)
        st.markdown('<div class="sb-toggle-marker"></div>', unsafe_allow_html=True)
        if st.button("", icon=":material/chevron_right:", help="Expand Sidebar", use_container_width=True, key="btn_sb_expand"):
            st.session_state["sidebar_mini"] = False
            st.rerun()
    else:
        hc1, hc2 = st.columns([4.4, 1], vertical_alignment="center")
        with hc1:
            logo_html_full = f'<img src="{LOGO_DATA_URI}" class="sidebar-logo-img" alt="Logo"/>' if LOGO_DATA_URI else '<div class="sidebar-brand-badge">G</div>'
            st.markdown(f'<div class="sidebar-brand-wrap">{logo_html_full}<div><div class="sidebar-brand-title">Genius Truck Portal</div><div class="sidebar-brand-sub">Cloud Enterprise Fleet</div></div></div>', unsafe_allow_html=True)
        with hc2:
            st.markdown('<div class="sb-toggle-marker"></div>', unsafe_allow_html=True)
            if st.button("", icon=":material/chevron_left:", help="Collapse", key="btn_sb_collapse"):
                st.session_state["sidebar_mini"] = True
                st.rerun()
        st.markdown(f'<div class="sidebar-user-row"><span>User:</span><span class="sidebar-user-badge">{esc_html(current_user)}</span><span>({role_badge})</span></div>', unsafe_allow_html=True)

    st.divider()
    if not is_mini:
        st.markdown('<div class="sidebar-section-lbl">NAVIGATION</div>', unsafe_allow_html=True)
    for label, icon_name in allowed_nav:
        if st.session_state["nav_page"] == label:
            st.markdown('<div class="nav-active-marker"></div>', unsafe_allow_html=True)
        if st.button("" if is_mini else label, icon=icon_name, help=label, use_container_width=True, key=f"nav_btn_{label}"):
            st.session_state["nav_page"] = label
            st.rerun()

    st.divider()
    if is_mini:
        cur_veh_short = esc_html(st.session_state["selected_vehicle"])
        st.markdown(f'<div class="mini-vehicle-badge">{cur_veh_short}</div>', unsafe_allow_html=True)
        sel_month, sel_year, selected_vehicle = st.session_state["sel_month"], st.session_state["sel_year"], st.session_state["selected_vehicle"]
    else:
        st.markdown('<div class="sidebar-section-lbl">ACTIVE PERIOD & VEHICLE</div>', unsafe_allow_html=True)
        with st.container(border=True):
            mc_1, mc_2 = st.columns(2)
            sel_month = mc_1.selectbox("Month", options=months_list, index=months_list.index(st.session_state["sel_month"]), key="sb_month_select")
            sel_year = mc_2.selectbox("Year", options=years_list, index=years_list.index(st.session_state["sel_year"]), key="sb_year_select")
            selected_vehicle = st.selectbox("Selected Vehicle", options=vehicle_list, index=vehicle_list.index(st.session_state["selected_vehicle"]), key="sb_veh_select")
            st.session_state["sel_month"], st.session_state["sel_year"], st.session_state["selected_vehicle"] = sel_month, sel_year, selected_vehicle
            v_m = vehicles_df[vehicles_df["Vehicle No."] == selected_vehicle]
            st.markdown(f'<div style="font-size:0.78rem;color:#CBD5E1;margin-top:4px;padding-top:6px;border-top:1px solid #262C3A;"><span style="color:#94A3B8;">Default Driver:</span> <b style="color:#F8FAFC;">{esc_html(str(v_m.iloc[0]["Default Driver"]) if not v_m.empty else "-")}</b></div>', unsafe_allow_html=True)

    month_year = f"{sel_month}-{sel_year}"
    veh_info = vehicles_df[vehicles_df["Vehicle No."] == selected_vehicle]
    default_owner = str(veh_info.iloc[0]["Owner Name"]) if not veh_info.empty else "Ko Shein Mon"
    default_driver = str(veh_info.iloc[0]["Default Driver"]) if not veh_info.empty else ""
    default_sal = int(veh_info.iloc[0]["Basic Salary"]) if not veh_info.empty else 200000

    st.divider()
    if not is_mini:
        st.markdown('<div style="display:flex;align-items:center;gap:7px;font-size:0.78rem;color:#CBD5E1;margin-bottom:10px;"><span class="sidebar-live-dot"></span><span class="sidebar-live-text">Live</span><span style="color:#94A3B8;">• Supabase PostgreSQL</span></div>', unsafe_allow_html=True)

    if is_admin:
        st.markdown('<div class="util-backup-marker"></div>', unsafe_allow_html=True)
        if st.button("" if is_mini else "Prepare Cloud JSON Backup", icon=":material/cloud_upload:", use_container_width=True, key="btn_sb_backup"):
            st.session_state["json_backup_ready"] = export_full_json_backup()
        if "json_backup_ready" in st.session_state and not is_mini:
            st.download_button("Download JSON Backup", st.session_state["json_backup_ready"], f"fleet_cloud_backup_{date.today().strftime('%Y%m%d')}.json", "application/json", use_container_width=True)
        if not is_mini:
            with st.expander("Restore JSON Backup", expanded=False):
                up_json = st.file_uploader("Upload Backup JSON", type=["json"], key="sb_restore_uploader")
                if up_json and st.button("Confirm Restore", use_container_width=True, key="btn_sb_confirm_restore"):
                    try:
                        restore_full_json_backup(up_json.getvalue())
                        st.success("Backup ပြန်လည်တင်သွင်းပြီးပါပြီ!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Restore Failed: {e}")

    st.markdown('<div class="util-logout-marker"></div>', unsafe_allow_html=True)
    if st.button("" if is_mini else "Logout", icon=":material/logout:", use_container_width=True, key="btn_sb_logout"):
        st.session_state["authenticated_user"] = None
        st.rerun()


def get_fleet_summary_df(m_yr):
    rows = []
    t_all, e_all = load_trips_df(m_yr).fillna(0), load_expenses_df(m_yr).fillna(0)
    sal_map = load_all_salary_settings_for_month(m_yr)
    for _, vrow in vehicles_df.iterrows():
        v_no = vrow["Vehicle No."]
        sal_d = sal_map.get(v_no, {"Driver Name": vrow["Default Driver"], "Owner Name": vrow["Owner Name"], "Basic Salary": int(vrow["Basic Salary"]), "Deductions": 0})
        t_v = filter_entry_trips(t_all[t_all["Vehicle No."] == v_no]) if not t_all.empty else pd.DataFrame()
        e_v = filter_entry_expenses(e_all[e_all["Vehicle No."] == v_no]) if not e_all.empty else pd.DataFrame()
        t_cnt = int((t_v["Status"] == "Trip").sum()) if not t_v.empty else 0
        g_inc = float(t_v[["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over"]].sum().sum()) if not t_v.empty else 0.0
        dsl = float(t_v["Diesel"].sum()) if not t_v.empty else 0.0
        comm = float(t_v["Driver Comm."].sum()) if not t_v.empty else 0.0
        drv_net = float(comm + sal_d["Basic Salary"] - sal_d["Deductions"])
        mnt = float(e_v["Amount"].sum()) if not e_v.empty else 0.0
        net_b = g_inc - dsl - drv_net - mnt
        rows.append({"Vehicle No.": v_no, "Vehicle Type": vrow["Vehicle Type"], "Driver": sal_d["Driver Name"], "Trips": t_cnt, "Gross Income": g_inc, "Diesel Cost": dsl, "Driver Net Pay": drv_net, "Maint. & Vouchers": mnt, "Owner Net Balance": net_b, "Margin %": (net_b / g_inc * 100) if g_inc > 0 else 0.0})
    df_res = pd.DataFrame(rows)
    if not df_res.empty:
        df_res.insert(0, "Sr. No.", range(1, len(df_res) + 1))
    return df_res


nav_page = st.session_state["nav_page"]

# --- PAGE 1: EXECUTIVE DASHBOARD ---
if nav_page == "Executive Dashboard" and is_admin:
    st.markdown(f'<h2>Executive Fleet Dashboard <span class="badge-blue">{month_year}</span></h2>', unsafe_allow_html=True)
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
    k1.markdown(f'<div class="kpi-card"><div class="kpi-title">Active Fleet & Trips</div><div class="kpi-value">{tot_trips} Trips</div><div class="kpi-sub"><span class="badge-blue">{len(vehicles_df)} Vehicles</span></div></div>', unsafe_allow_html=True)
    k2.markdown(f'<div class="kpi-card"><div class="kpi-title">Total Gross Revenue</div><div class="kpi-value">{tot_gross:,.0f} MMK</div><div class="kpi-sub"><span class="badge-green">Trip + Extra</span></div></div>', unsafe_allow_html=True)
    k3.markdown(f'<div class="kpi-card"><div class="kpi-title">Total Operating Cost</div><div class="kpi-value">{tot_cost:,.0f} MMK</div><div class="kpi-sub"><span class="badge-amber">{(tot_cost/tot_gross*100) if tot_gross>0 else 0:.1f}% of Gross</span></div></div>', unsafe_allow_html=True)
    k4.markdown(f'<div class="kpi-card"><div class="kpi-title">Owner Net Profit</div><div class="kpi-value">{tot_net:,.0f} MMK</div><div class="kpi-sub"><span class="{"badge-green" if tot_net>=0 else "badge-red"}">Margin: {overall_margin:.1f}%</span></div></div>', unsafe_allow_html=True)

    ch1, ch2 = st.columns([1.45, 1])
    with ch1, st.container(border=True):
        st.markdown('<div class="section-header">ယာဉ်တစ်စီးချင်း ဝင်ငွေနှင့် အသားတင်အမြတ် နှိုင်းယှဉ်ချက်</div>', unsafe_allow_html=True)
        if not df_sum.empty and df_sum["Gross Income"].sum() > 0:
            fig = go.Figure([go.Bar(name="Gross Income", x=df_sum["Vehicle No."], y=df_sum["Gross Income"], marker_color="#2563EB"), go.Bar(name="Diesel Cost", x=df_sum["Vehicle No."], y=df_sum["Diesel Cost"], marker_color="#F59E0B"), go.Bar(name="Owner Net Balance", x=df_sum["Vehicle No."], y=df_sum["Owner Net Balance"], marker_color="#10B981")])
            fig.update_layout(barmode="group", height=310, margin=dict(l=10, r=10, t=10, b=10), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)")
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("Daily Operations တွင် ခရီးစဉ်စာရင်းများ စတင်ဖြည့်သွင်းပါ။")
    with ch2, st.container(border=True):
        st.markdown('<div class="section-header">ကုန်ကျစရိတ် အချိုးအစား</div>', unsafe_allow_html=True)
        if tot_cost > 0:
            fig_p = px.pie(pd.DataFrame({"Category": ["Diesel", "Driver Pay", "Maint."], "Amount": [tot_diesel, tot_driver, tot_maint]}), names="Category", values="Amount", hole=0.58, color_discrete_sequence=["#F59E0B", "#3B82F6", "#EF4444"])
            fig_p.update_layout(height=310, margin=dict(l=10, r=10, t=10, b=10), paper_bgcolor="rgba(0,0,0,0)")
            st.plotly_chart(fig_p, use_container_width=True)
        else:
            st.info("ကုန်ကျစရိတ် အချက်အလက် မရှိသေးပါ။")

    with st.container(border=True):
        st.markdown('<div class="section-header">Fleet Summary Matrix</div>', unsafe_allow_html=True)
        st.dataframe(df_sum, use_container_width=True, hide_index=True, column_config={"Margin %": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100)})

# --- PAGE 2: DAILY OPERATIONS ---
elif nav_page == "Daily Operations":
    sal_setting = load_salary_setting(month_year, selected_vehicle, default_driver, default_owner, default_sal)
    st.markdown(f'<h2>Daily Operations — {esc_html(selected_vehicle)} <span class="badge-blue">{month_year}</span></h2>', unsafe_allow_html=True)

    db_trips_raw = load_trips_df(month_year, selected_vehicle).drop(columns=["Month/Year", "Vehicle No.", "Driver Name"], errors="ignore")
    db_exp_raw = load_expenses_df(month_year, selected_vehicle).drop(columns=["Month/Year", "Vehicle No."], errors="ignore")

    with st.container(border=True):
        mc1, mc2, mc3, mc4 = st.columns([1.2, 1.2, 1.2, 1])
        owner_input = mc1.text_input("Owner Name", value=sal_setting["Owner Name"], disabled=not is_admin)
        driver_input = mc2.text_input("Driver Name", value=sal_setting["Driver Name"], disabled=not is_admin)
        b_sal_in = mc3.number_input("Driver Basic Salary (MMK)", min_value=0, value=int(sal_setting["Basic Salary"]), step=10000, disabled=not is_admin)
        d_ded_in = mc4.number_input("Deductions / Fines", min_value=0, value=int(sal_setting["Deductions"]), step=10000)

    trips_ed_key, exp_ed_key = f"trips_ed_{selected_vehicle}_{month_year}", f"exp_ed_{selected_vehicle}_{month_year}"

    with st.expander("+ Quick Add Trip", expanded=False):
        sel_r = st.selectbox("Select Warehouse Route Preset", ["Custom Route"] + routes_df["Route Name"].tolist())
        p_b, p_f, p_c, p_rt = 0, 0, 0, ""
        if sel_r != "Custom Route":
            rm = routes_df[routes_df["Route Name"] == sel_r].iloc[0]
            p_b, p_f, p_c, p_rt = int(rm["Base Rate"]), int(rm["Fuel Extra"]), int(rm["Driver Comm."]), sel_r
        with st.form("quick_trip_form", clear_on_submit=True):
            qc1, qc2, qc3, qc4 = st.columns([1, 1, 2, 1])
            q_date, q_status, q_route, q_diesel = qc1.date_input("Date", date.today()), qc2.selectbox("Status", ["Trip", "Maintenance", "Off/Leave"]), qc3.text_input("Route (Warehouse)", p_rt), qc4.number_input("Diesel (MMK)", 0, step=5000)
            qf = st.columns(6)
            q_base, q_fuel, q_emp, q_emp_n, q_night, q_day = qf[0].number_input("Base Rate", 0, value=p_b, step=5000), qf[1].number_input("Fuel Extra", 0, value=p_f, step=5000), qf[2].number_input("Empty", 0, step=5000), qf[3].number_input("Empty Night", 0, step=5000), qf[4].number_input("Night Over", 0, step=5000), qf[5].number_input("Day Over", 0, step=5000)
            qb1, qb2 = st.columns([1, 3])
            q_comm, q_rem = qb1.number_input("Driver Comm.", 0, value=p_c, step=5000), qb2.text_input("Remark")
            if st.form_submit_button("+ Add Trip & Save to Cloud", use_container_width=True):
                insert_single_trip(month_year, selected_vehicle, driver_input, {"Date": q_date, "Status": q_status, "Route (Warehouse)": q_route, "Base Rate": q_base, "Fuel Extra": q_fuel, "Empty": q_emp, "Empty Night": q_emp_n, "Night Over": q_night, "Day Over": q_day, "Diesel": q_diesel, "Driver Comm.": q_comm, "Remark": q_rem}, actor=current_user)
                st.session_state.pop(trips_ed_key, None)
                st.toast("ခရီးစဉ်အသစ် သိမ်းဆည်းပြီးပါပြီ!")
                st.rerun()

    db_trips = db_trips_raw.copy() if not db_trips_raw.empty else pd.DataFrame([{"Date": date.today(), "Status": "Trip", "Route (Warehouse)": "", "Base Rate": 0.0, "Fuel Extra": 0.0, "Empty": 0.0, "Empty Night": 0.0, "Night Over": 0.0, "Day Over": 0.0, "Diesel": 0.0, "Driver Comm.": 0.0, "Remark": ""}])
    db_trips_view = db_trips.copy()
    db_trips_view.insert(0, "Sr. No.", range(1, len(db_trips_view) + 1))
    with st.container(border=True):
        st.markdown('<div class="section-header">နေ့စဉ် ခရီးစဉ်မှတ်တမ်းဇယား (Daily Trip Log)</div>', unsafe_allow_html=True)
        edited_t_raw = st.data_editor(db_trips_view, num_rows="dynamic", use_container_width=True, hide_index=True, key=trips_ed_key, column_config={"Sr. No.": st.column_config.NumberColumn(disabled=True, width="small"), "Date": st.column_config.DateColumn(format="DD-MM-YYYY", required=True), "Status": st.column_config.SelectboxColumn(options=["Trip", "Maintenance", "Off/Leave"], required=True)})
        edited_t = edited_t_raw.drop(columns=["Sr. No."], errors="ignore")

    with st.expander("+ Quick Add Maintenance & Voucher", expanded=False):
        sel_ep = st.selectbox("Select Expense Preset", ["Custom Expense"] + exp_presets_df["Preset Name"].tolist())
        p_cat, p_desc, p_amt = "Repair/Service", "", 0
        if sel_ep != "Custom Expense":
            em = exp_presets_df[exp_presets_df["Preset Name"] == sel_ep].iloc[0]
            p_cat, p_desc, p_amt = str(em["Category"]), str(em["Description"]), int(em["Default Amount"])
        cat_list = ["Repair/Service", "Spare Parts/Tyre", "YCDC/Gate Fee", "Other Expense"]
        with st.form("quick_expense_form", clear_on_submit=True):
            ec1, ec2, ec3 = st.columns([1, 1.2, 2])
            e_date, e_cat, e_desc = ec1.date_input("Date", date.today()), ec2.selectbox("Category", cat_list, index=cat_list.index(p_cat) if p_cat in cat_list else 0), ec3.text_input("Description", p_desc)
            eb1, eb2 = st.columns(2)
            e_vouch, e_amt = eb1.text_input("Voucher No."), eb2.number_input("Amount (MMK)", 0, value=p_amt, step=1000)
            if st.form_submit_button("Add Expense & Save to Cloud", use_container_width=True):
                insert_single_expense(month_year, selected_vehicle, {"Date": e_date, "Category": e_cat, "Description": e_desc, "Voucher No.": e_vouch, "Amount": e_amt}, actor=current_user)
                st.session_state.pop(exp_ed_key, None)
                st.toast("ကားပြင်စရိတ် သိမ်းဆည်းပြီးပါပြီ!")
                st.rerun()

    col_exp, col_fin = st.columns([1.45, 1])
    with col_exp, st.container(border=True):
        st.markdown('<div class="section-header">ကားပြင်စရိတ်နှင့် ဘောက်ချာများ</div>', unsafe_allow_html=True)
        db_exp = db_exp_raw.copy() if not db_exp_raw.empty else pd.DataFrame([{"Date": date.today(), "Category": "Repair/Service", "Description": "", "Voucher No.": "", "Amount": 0.0}])
        db_exp_view = db_exp.copy()
        db_exp_view.insert(0, "Sr. No.", range(1, len(db_exp_view) + 1))
        edited_e_raw = st.data_editor(db_exp_view, num_rows="dynamic", use_container_width=True, hide_index=True, key=exp_ed_key, column_config={"Sr. No.": st.column_config.NumberColumn(disabled=True, width="small"), "Date": st.column_config.DateColumn(format="DD-MM-YYYY")})
        edited_e = edited_e_raw.drop(columns=["Sr. No."], errors="ignore")

    changed = False
    if not dfs_are_equal(edited_t, db_trips):
        save_trips_for_vehicle_month(month_year, selected_vehicle, driver_input, edited_t, actor=current_user)
        st.session_state.pop(trips_ed_key, None)
        changed = True
    if not dfs_are_equal(edited_e, db_exp):
        save_expenses_for_vehicle_month(month_year, selected_vehicle, edited_e, actor=current_user)
        st.session_state.pop(exp_ed_key, None)
        changed = True
    if owner_input != sal_setting["Owner Name"] or driver_input != sal_setting["Driver Name"] or int(b_sal_in) != int(sal_setting["Basic Salary"]) or int(d_ded_in) != int(sal_setting["Deductions"]):
        save_salary_setting(month_year, selected_vehicle, driver_input, owner_input, b_sal_in, d_ded_in)
        changed = True
    if changed:
        st.rerun()

    df_t_num = filter_entry_trips(edited_t)
    trips_cnt = int((df_t_num["Status"] == "Trip").sum()) if not df_t_num.empty else 0
    gross_inc = float(df_t_num[["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over"]].sum().sum()) if not df_t_num.empty else 0.0
    tot_dsl = float(df_t_num["Diesel"].sum()) if not df_t_num.empty else 0.0
    tot_comm = float(df_t_num["Driver Comm."].sum()) if not df_t_num.empty else 0.0
    tot_drv = tot_comm + b_sal_in - d_ded_in
    tot_mnt = float(filter_entry_expenses(edited_e)["Amount"].sum())
    own_net = gross_inc - tot_dsl - tot_drv - tot_mnt

    with col_fin:
        st.markdown(f"""<div class="section-box"><div class="section-header">Monthly Statement — {esc_html(selected_vehicle)}</div>
            <table style="width:100%;border-collapse:collapse;font-size:0.92rem;">
                <tr><td style="padding:6px 0;">Completed Trips</td><td style="text-align:right;font-weight:600;">{trips_cnt} Trips</td></tr>
                <tr><td style="padding:6px 0;">1. Gross Income</td><td style="text-align:right;font-weight:600;">{gross_inc:,.0f} MMK</td></tr>
                <tr><td style="padding:6px 0;">2. (-) Diesel</td><td style="text-align:right;color:#DC2626;">-{tot_dsl:,.0f} MMK</td></tr>
                <tr><td style="padding:6px 0;">3. (-) Driver Net Pay</td><td style="text-align:right;color:#DC2626;">-{tot_drv:,.0f} MMK</td></tr>
                <tr><td style="padding:6px 0;">4. (-) Maintenance</td><td style="text-align:right;color:#DC2626;">-{tot_mnt:,.0f} MMK</td></tr>
                <tr style="background:#EFF6FF;"><td style="padding:10px 6px;font-weight:800;color:#1E3A8A;">OWNER NET BALANCE</td><td style="padding:10px 6px;text-align:right;font-weight:800;color:#1E3A8A;">{own_net:,.0f} MMK</td></tr>
            </table></div>""", unsafe_allow_html=True)

# --- PAGE 3: FLEET & RATE MASTER ---
elif nav_page == "Fleet & Rate Master" and is_admin:
    st.markdown(f'<h2>Fleet & Rate Master <span class="badge-blue">{month_year}</span></h2>', unsafe_allow_html=True)
    t_veh, t_rt, t_ep = st.tabs([f"Vehicles ({len(vehicles_df)})", f"Routes ({len(routes_df)})", f"Expense Presets ({len(exp_presets_df)})"])
    with t_veh, st.container(border=True):
        vv = vehicles_df.copy()
        vv.insert(0, "Sr. No.", range(1, len(vv) + 1))
        ed_v = st.data_editor(vv, num_rows="dynamic", use_container_width=True, hide_index=True, key="master_veh_editor").drop(columns=["Sr. No."], errors="ignore")
        if not dfs_are_equal(ed_v, vehicles_df):
            save_vehicles_df(ed_v, active_month_year=month_year)
            st.toast("ယာဉ်စာရင်း Updated ဖြစ်ပါပြီ!")
            st.rerun()
    with t_rt, st.container(border=True):
        rv = routes_df.copy()
        rv.insert(0, "Sr. No.", range(1, len(rv) + 1))
        ed_r = st.data_editor(rv, num_rows="dynamic", use_container_width=True, hide_index=True, key="master_route_editor").drop(columns=["Sr. No."], errors="ignore")
        if not dfs_are_equal(ed_r, routes_df):
            save_routes_df(ed_r)
            st.toast("လမ်းကြောင်းနှုန်းထား Updated ဖြစ်ပါပြီ!")
            st.rerun()
    with t_ep, st.container(border=True):
        ev = exp_presets_df.copy()
        ev.insert(0, "Sr. No.", range(1, len(ev) + 1))
        ed_ep = st.data_editor(ev, num_rows="dynamic", use_container_width=True, hide_index=True, key="master_exp_preset_editor").drop(columns=["Sr. No."], errors="ignore")
        if not dfs_are_equal(ed_ep, exp_presets_df):
            save_expense_presets_df(ed_ep)
            st.toast("Expense Preset Updated ဖြစ်ပါပြီ!")
            st.rerun()

# --- PAGE 4: REPORTS & EXPORT ---
elif nav_page == "Reports & Export":
    st.markdown(f'<h2>Reports & Export Builder <span class="badge-blue">{month_year}</span></h2>', unsafe_allow_html=True)
    m_clean = month_year.replace("/", "-")
    col_ctrl, col_prev = st.columns([0.36, 0.64], gap="large")
    with col_ctrl, st.container(border=True):
        opts = ["Trip & Expense Report (A4 Landscape)", "Driver Pay Slip (A4 Portrait)", "Combined Full Report (2-in-1)"]
        if is_admin:
            opts.append("All-Fleet Consolidated Master")
        rtype = st.selectbox("Report Type", opts)
        ps_scope = st.radio("Pay Slip Scope", ["Single Driver", "All Drivers (2/pg)"], horizontal=True) if rtype in ["Driver Pay Slip (A4 Portrait)", "Combined Full Report (2-in-1)"] else "Single Driver"

        if rtype == "Trip & Expense Report (A4 Landscape)":
            tv, it, ip, fname = selected_vehicle, True, False, f"{selected_vehicle}_{m_clean}_Trip_Expense_Report"
        elif rtype == "Driver Pay Slip (A4 Portrait)":
            is_s = ps_scope == "Single Driver"
            tv, it, ip, fname = (selected_vehicle if is_s else None), False, True, (f"{selected_vehicle}_{m_clean}_PaySlip" if is_s else f"All_Drivers_{m_clean}_PaySlips")
        elif rtype == "Combined Full Report (2-in-1)":
            tv, it, ip, fname = selected_vehicle, True, True, f"{selected_vehicle}_{m_clean}_Full_Report_And_PaySlip"
        else:
            tv, it, ip, fname = None, True, True, f"All_Fleet_Master_Report_{m_clean}"

        xlsx_bytes = build_fleet_workbook_from_db(month_year, target_veh=tv, include_trip_sheets=it, include_payslips=ip)
        b1, b2 = st.columns(2)
        b1.download_button("Download Excel", xlsx_bytes, f"{fname}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        if b2.button("Generate PDF", use_container_width=True):
            with st.spinner("Generating PDF..."):
                try:
                    st.session_state["opt3_pdf_bytes"] = convert_excel_bytes_to_pdf(xlsx_bytes, fname)
                    st.session_state["opt3_pdf_name"] = f"{fname}.pdf"
                    st.toast("PDF ဖိုင် အသင့်ဖြစ်ပါပြီ!")
                except Exception as e:
                    st.error(f"PDF Error: {e}")
        if st.session_state.get("opt3_pdf_name") == f"{fname}.pdf":
            st.markdown('<div class="ready-pdf-badge">✓ Ready: Download PDF</div>', unsafe_allow_html=True)
            st.download_button("Save PDF File", st.session_state["opt3_pdf_bytes"], st.session_state["opt3_pdf_name"], "application/pdf", use_container_width=True)

    with col_prev:
        st.info("Live A4 Preview ကို စစ်ဆေးပြီး ဘယ်ဘက်က Download Excel / Generate PDF ခလုတ်များဖြင့် ထုတ်ယူနိုင်ပါသည်။")
