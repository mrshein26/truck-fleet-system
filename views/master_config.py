import streamlit as st

from services.backup_service import export_full_json_backup, restore_full_json_backup
from services.fleet_service import (
    load_expense_presets_df,
    load_routes_df,
    load_vehicles_df,
    save_expense_presets_df,
    save_routes_df,
    save_vehicles_df,
)


def render_master_config(active_month_year):
    st.title("Fleet & Rate Master")
    tab_v, tab_r, tab_e, tab_b = st.tabs(
        ["Vehicles", "Routes & Rates", "Expense Presets", "Backup / Restore"]
    )

    with tab_v:
        v_df = load_vehicles_df()
        ed_v = st.data_editor(v_df, num_rows="dynamic", use_container_width=True, key="master_veh_ed")
        if st.button("Save Vehicles", type="primary", key="save_master_veh"):
            save_vehicles_df(ed_v, active_month_year=active_month_year)
            st.success("ကားစာရင်းများကို သိမ်းဆည်းပြီးပါပြီ။")
            st.rerun()

    with tab_r:
        r_df = load_routes_df()
        ed_r = st.data_editor(r_df, num_rows="dynamic", use_container_width=True, key="master_rt_ed")
        if st.button("Save Routes", type="primary", key="save_master_rt"):
            save_routes_df(ed_r)
            st.success("လမ်းကြောင်းနှုန်းထားများကို သိမ်းဆည်းပြီးပါပြီ။")
            st.rerun()

    with tab_e:
        ep_df = load_expense_presets_df()
        ed_ep = st.data_editor(ep_df, num_rows="dynamic", use_container_width=True, key="master_ep_ed")
        if st.button("Save Expense Presets", type="primary", key="save_master_ep"):
            save_expense_presets_df(ed_ep)
            st.success("အသုံးစရိတ်ပုံစံများကို သိမ်းဆည်းပြီးပါပြီ။")
            st.rerun()

    with tab_b:
        st.subheader("Export Full Database Backup (JSON)")
        json_str = export_full_json_backup()
        st.download_button(
            "Download JSON Backup",
            data=json_str.encode("utf-8"),
            file_name=f"genius_truck_backup_{active_month_year.replace(' ', '_')}.json",
            mime="application/json",
        )
        st.markdown("---")
        st.subheader("Restore Database from JSON Backup")
        up_file = st.file_uploader("Upload JSON Backup File", type=["json"])
        if up_file and st.button("Restore Backup", type="primary"):
            restore_full_json_backup(up_file.read())
            st.success("Database ကို Backup မှ ပြန်လည်ထည့်သွင်းပြီးပါပြီ။")
            st.rerun()
