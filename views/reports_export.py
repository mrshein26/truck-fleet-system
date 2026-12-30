import streamlit as st

from reports.excel_builder import build_fleet_workbook_from_db
from reports.pdf_converter import convert_xlsx_bytes_to_pdf


def render_reports_export(m_yr, vehicles_df):
    st.title("Reports & Export")
    st.caption(f"Generate Excel & PDF Reports — **{m_yr}**")

    if vehicles_df.empty:
        st.warning("ကားစာရင်း မရှိသေးပါ။")
        return

    all_vehs = vehicles_df["Vehicle No."].tolist()
    sel_vehs = st.multiselect("Select Vehicles to Export", all_vehs, default=all_vehs)
    c1, c2, c3 = st.columns(3)
    inc_sum = c1.checkbox("Include Fleet Summary", value=True)
    inc_pay = c2.checkbox("Include Driver Pay Slips", value=True)
    inc_inact = c3.checkbox("Include Inactive Drivers", value=False)

    if st.button("Prepare Report Files", type="primary"):
        with st.spinner("Excel ဖိုင်ကို ပြင်ဆင်နေပါသည်..."):
            xlsx_bytes = build_fleet_workbook_from_db(
                m_yr,
                vehicles_df,
                selected_vehicles=sel_vehs,
                include_summary=inc_sum,
                include_payslips=inc_pay,
                include_inactive=inc_inact,
            )
            st.session_state["last_xlsx_bytes"] = xlsx_bytes
            st.session_state["last_xlsx_name"] = f"Genius_Truck_Report_{m_yr.replace(' ', '_')}.xlsx"
            st.session_state["last_pdf_bytes"] = None
            st.success("Excel ဖိုင် အဆင်သင့်ဖြစ်ပါပြီ။")

    if st.session_state.get("last_xlsx_bytes"):
        st.download_button(
            "Download Excel (.xlsx)",
            data=st.session_state["last_xlsx_bytes"],
            file_name=st.session_state["last_xlsx_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        if st.button("Convert to PDF"):
            with st.spinner("PDF ပြောင်းလဲနေပါသည်..."):
                pdf_bytes, err = convert_xlsx_bytes_to_pdf(st.session_state["last_xlsx_bytes"])
                if err:
                    st.error(err)
                else:
                    st.session_state["last_pdf_bytes"] = pdf_bytes
                    st.success("PDF ဖိုင် အဆင်သင့်ဖြစ်ပါပြီ။")

    if st.session_state.get("last_pdf_bytes"):
        st.download_button(
            "Download PDF (.pdf)",
            data=st.session_state["last_pdf_bytes"],
            file_name=st.session_state["last_xlsx_name"].replace(".xlsx", ".pdf"),
            mime="application/pdf",
        )
