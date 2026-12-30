from datetime import date
import pandas as pd
import streamlit as st

from core.utils import filter_entry_expenses, filter_entry_trips
from services.fleet_service import load_expense_presets_df, load_routes_df
from services.ops_service import (
    load_expenses_df,
    load_salary_setting,
    load_trips_df,
    save_expenses_for_vehicle_month,
    save_salary_setting,
    save_trips_for_vehicle_month,
)


def render_daily_ops(m_yr, vehicles_df, current_user):
    st.title("Daily Operations")
    if vehicles_df.empty:
        st.warning("ကားစာရင်း မရှိသေးပါ။ 'Fleet & Rate Master' တွင် အရင်ထည့်သွင်းပေးပါ။")
        return

    veh_list = vehicles_df["Vehicle No."].tolist()
    sel_veh = st.selectbox("Select Vehicle", veh_list, key="ops_veh_sel")
    v_row = vehicles_df[vehicles_df["Vehicle No."] == sel_veh].iloc[0]

    sal_d = load_salary_setting(
        m_yr, sel_veh, v_row["Default Driver"], v_row["Owner Name"], v_row["Basic Salary"]
    )

    tab_trips, tab_exp, tab_sal = st.tabs(
        ["Trip & Fuel Logs", "Maintenance & Vouchers", "Driver Salary Setting"]
    )

    with tab_trips:
        routes_df = load_routes_df()
        route_opts = [""] + (routes_df["Route Name"].tolist() if not routes_df.empty else [])

        t_df = load_trips_df(m_yr, sel_veh)
        if t_df.empty:
            t_df = pd.DataFrame(
                columns=[
                    "Date", "Status", "Route (Warehouse)", "Base Rate", "Fuel Extra",
                    "Empty", "Empty Night", "Night Over", "Day Over", "Diesel",
                    "Driver Comm.", "Remark",
                ]
            )
        else:
            t_df = t_df.drop(columns=["Month/Year", "Vehicle No.", "Driver Name"], errors="ignore")

        edited_trips = st.data_editor(
            t_df,
            num_rows="dynamic",
            use_container_width=True,
            key=f"trip_editor_{m_yr}_{sel_veh}",
            column_config={
                "Date": st.column_config.DateColumn("Date", default=date.today()),
                "Status": st.column_config.SelectboxColumn(
                    "Status", options=["Trip", "Standby", "Repair", "Off"], default="Trip"
                ),
                "Route (Warehouse)": st.column_config.SelectboxColumn(
                    "Route (Warehouse)", options=route_opts
                ),
                "Base Rate": st.column_config.NumberColumn("Base Rate", min_value=0, step=5000),
                "Fuel Extra": st.column_config.NumberColumn("Fuel Extra", min_value=0, step=5000),
                "Empty": st.column_config.NumberColumn("Empty", min_value=0, step=5000),
                "Empty Night": st.column_config.NumberColumn("Empty Night", min_value=0, step=5000),
                "Night Over": st.column_config.NumberColumn("Night Over", min_value=0, step=5000),
                "Day Over": st.column_config.NumberColumn("Day Over", min_value=0, step=5000),
                "Diesel": st.column_config.NumberColumn("Diesel", min_value=0, step=5000),
                "Driver Comm.": st.column_config.NumberColumn("Driver Comm.", min_value=0, step=5000),
            },
        )
        if st.button("Save Trips", type="primary", key=f"save_trips_{m_yr}_{sel_veh}"):
            save_trips_for_vehicle_month(
                m_yr, sel_veh, sal_d["Driver Name"], edited_trips, actor=current_user
            )
            st.success(f"{sel_veh} ({m_yr}) အတွက် Trip စာရင်းများကို သိမ်းဆည်းပြီးပါပြီ။")
            st.rerun()

    with tab_exp:
        e_df = load_expenses_df(m_yr, sel_veh)
        if e_df.empty:
            e_df = pd.DataFrame(
                columns=["Date", "Category", "Description", "Voucher No.", "Amount"]
            )
        else:
            e_df = e_df.drop(columns=["Month/Year", "Vehicle No."], errors="ignore")

        edited_exp = st.data_editor(
            e_df,
            num_rows="dynamic",
            use_container_width=True,
            key=f"exp_editor_{m_yr}_{sel_veh}",
            column_config={
                "Date": st.column_config.DateColumn("Date", default=date.today()),
                "Category": st.column_config.SelectboxColumn(
                    "Category",
                    options=["Repair/Service", "Spare Parts/Tyre", "YCDC/Gate Fee", "Other"],
                    default="Repair/Service",
                ),
                "Amount": st.column_config.NumberColumn("Amount (MMK)", min_value=0, step=1000),
            },
        )
        if st.button("Save Expenses", type="primary", key=f"save_exp_{m_yr}_{sel_veh}"):
            save_expenses_for_vehicle_month(m_yr, sel_veh, edited_exp, actor=current_user)
            st.success(f"{sel_veh} ({m_yr}) အတွက် အသုံးစရိတ်များကို သိမ်းဆည်းပြီးပါပြီ။")
            st.rerun()

    with tab_sal:
        with st.form(f"sal_form_{m_yr}_{sel_veh}"):
            d_name = st.text_input("Driver Name", value=sal_d["Driver Name"])
            o_name = st.text_input("Owner Name", value=sal_d["Owner Name"])
            b_sal = st.number_input("Basic Salary (MMK)", value=int(sal_d["Basic Salary"]), step=10000)
            ded = st.number_input("Deductions / Advance (MMK)", value=int(sal_d["Deductions"]), step=5000)
            if st.form_submit_button("Save Salary Setting", type="primary"):
                save_salary_setting(m_yr, sel_veh, d_name, o_name, b_sal, ded)
                st.success("လစာသတ်မှတ်ချက်ကို သိမ်းဆည်းပြီးပါပြီ။")
                st.rerun()
