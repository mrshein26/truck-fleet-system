import pandas as pd
import streamlit as st

from services.ops_service import get_fleet_summary_df


def render_dashboard(m_yr, vehicles_df):
    st.title("Executive Dashboard")
    st.caption(f"Fleet Performance Overview — **{m_yr}**")

    if vehicles_df.empty:
        st.warning("ကားစာရင်း မရှိသေးပါ။ 'Fleet & Rate Master' တွင် အရင်ထည့်သွင်းပေးပါ။")
        return

    sum_df = get_fleet_summary_df(m_yr, vehicles_df)

    tot_trips = int(sum_df["Trips"].sum()) if not sum_df.empty else 0
    tot_gross = float(sum_df["Gross Income"].sum()) if not sum_df.empty else 0.0
    tot_exp = (
        float(
            sum_df["Diesel Cost"].sum()
            + sum_df["Driver Net Pay"].sum()
            + sum_df["Maint. & Vouchers"].sum()
        )
        if not sum_df.empty
        else 0.0
    )
    tot_net = float(sum_df["Owner Net Balance"].sum()) if not sum_df.empty else 0.0
    avg_margin = (tot_net / tot_gross * 100) if tot_gross > 0 else 0.0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Trips", f"{tot_trips:,}")
    c2.metric("Gross Revenue", f"{tot_gross:,.0f} MMK")
    c3.metric("Total Operating Cost", f"{tot_exp:,.0f} MMK")
    c4.metric("Owner Net Balance", f"{tot_net:,.0f} MMK", f"{avg_margin:.1f}% margin")

    st.markdown("---")
    st.subheader("Vehicle-by-Vehicle Financial Summary")
    st.dataframe(
        sum_df.style.format({
            "Gross Income": "{:,.0f}",
            "Diesel Cost": "{:,.0f}",
            "Driver Net Pay": "{:,.0f}",
            "Maint. & Vouchers": "{:,.0f}",
            "Owner Net Balance": "{:,.0f}",
            "Margin %": "{:.1f}%",
        }),
        use_container_width=True,
        hide_index=True,
    )

    if not sum_df.empty and tot_gross > 0:
        st.markdown("---")
        st.subheader("Revenue vs Owner Net Balance by Vehicle")
        chart_df = sum_df.set_index("Vehicle No.")[["Gross Income", "Owner Net Balance"]]
        st.bar_chart(chart_df)
