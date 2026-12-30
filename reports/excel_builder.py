from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from core.utils import filter_entry_expenses, filter_entry_trips
from reports.payslip_builder import build_payslips_2up_sheet, collect_driver_payslips_from_db
from services.ops_service import (
    get_fleet_summary_df,
    load_all_salary_settings_for_month,
    load_expenses_df,
    load_trips_df,
)


def populate_vehicle_sheet(ws, v_no, v_type, m_yr, sal_d, t_v, e_v):
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    thin = Side(border_style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    sub_fill = PatternFill("solid", fgColor="F1F5F9")
    tot_fill = PatternFill("solid", fgColor="DBEAFE")

    ws.merge_cells("A1:L1")
    t_cell = ws["A1"]
    t_cell.value = f"GENIUS TRUCK PORTAL — {v_no} ({v_type}) | {m_yr}"
    t_cell.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    t_cell.fill = hdr_fill
    t_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:L2")
    s_cell = ws["A2"]
    s_cell.value = f"Driver: {sal_d['Driver Name']}   |   Owner: {sal_d['Owner Name']}   |   Basic Salary: {sal_d['Basic Salary']:,} MMK"
    s_cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    s_cell.fill = sub_fill
    s_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20

    headers = [
        "Date", "Status", "Route (Warehouse)", "Base Rate", "Fuel Extra",
        "Empty", "Empty Night", "Night Over", "Day Over", "Diesel", "Driver Comm.", "Remark",
    ]
    r = 4
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(r, ci, h)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr
    ws.row_dimensions[r].height = 22
    r += 1

    start_trip_row = r
    if t_v is not None and not t_v.empty:
        for _, row in t_v.iterrows():
            vals = [
                str(row.get("Date", "")),
                row.get("Status", ""),
                row.get("Route (Warehouse)", ""),
                float(row.get("Base Rate", 0) or 0),
                float(row.get("Fuel Extra", 0) or 0),
                float(row.get("Empty", 0) or 0),
                float(row.get("Empty Night", 0) or 0),
                float(row.get("Night Over", 0) or 0),
                float(row.get("Day Over", 0) or 0),
                float(row.get("Diesel", 0) or 0),
                float(row.get("Driver Comm.", 0) or 0),
                row.get("Remark", ""),
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(r, ci, v)
                c.border = bdr
                c.font = Font(name="Calibri", size=9)
                if 4 <= ci <= 11:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")
            r += 1
    else:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        ws.cell(r, 1, "No trip records for this month.").alignment = Alignment(horizontal="center")
        r += 1

    end_trip_row = r - 1
    ws.cell(r, 1, "TOTAL").font = Font(name="Calibri", size=10, bold=True)
    for ci in range(1, 13):
        c = ws.cell(r, ci)
        c.fill = tot_fill
        c.border = bdr
        if 4 <= ci <= 11 and t_v is not None and not t_v.empty:
            col_ltr = get_column_letter(ci)
            c.value = f"=SUM({col_ltr}{start_trip_row}:{col_ltr}{end_trip_row})"
            c.number_format = "#,##0"
            c.font = Font(name="Calibri", size=10, bold=True)
            c.alignment = Alignment(horizontal="right")
    r += 2

    # Expenses section
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    eh = ws.cell(r, 1, "MAINTENANCE & VOUCHER EXPENSES")
    eh.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    eh.fill = hdr_fill
    eh.alignment = Alignment(horizontal="left", vertical="center")
    r += 1

    exp_headers = ["Date", "Category", "Description", "Voucher No.", "Amount (MMK)"]
    for ci, h in enumerate(exp_headers, start=1):
        c = ws.cell(r, ci, h)
        c.font = Font(name="Calibri", size=9, bold=True)
        c.fill = sub_fill
        c.border = bdr
    r += 1

    if e_v is not None and not e_v.empty:
        for _, row in e_v.iterrows():
            vals = [
                str(row.get("Date", "")),
                row.get("Category", ""),
                row.get("Description", ""),
                row.get("Voucher No.", ""),
                float(row.get("Amount", 0) or 0),
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(r, ci, v)
                c.border = bdr
                c.font = Font(name="Calibri", size=9)
                if ci == 5:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")
            r += 1
    else:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        ws.cell(r, 1, "No expenses recorded.").alignment = Alignment(horizontal="center")
        r += 1

    widths = [12, 10, 30, 12, 12, 10, 11, 10, 10, 12, 13, 20]
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w


def build_fleet_workbook_from_db(
    m_yr,
    vehicles_df,
    selected_vehicles=None,
    include_summary=True,
    include_payslips=True,
    include_inactive=False,
):
    wb = Workbook()
    wb.remove(wb.active)

    if include_summary:
        ws_sum = wb.create_sheet("Fleet Summary")
        sum_df = get_fleet_summary_df(m_yr, vehicles_df)
        headers = list(sum_df.columns)
        hdr_fill = PatternFill("solid", fgColor="1E3A8A")
        thin = Side(border_style="thin", color="CBD5E1")
        bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        t_cell = ws_sum.cell(1, 1, f"GENIUS TRUCK PORTAL — FLEET SUMMARY ({m_yr})")
        t_cell.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        t_cell.fill = hdr_fill
        t_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.row_dimensions[1].height = 26

        for ci, h in enumerate(headers, start=1):
            c = ws_sum.cell(3, ci, h)
            c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            c.fill = hdr_fill
            c.border = bdr
            c.alignment = Alignment(horizontal="center")

        for ri, (_, row) in enumerate(sum_df.iterrows(), start=4):
            for ci, h in enumerate(headers, start=1):
                val = row[h]
                c = ws_sum.cell(ri, ci, val)
                c.border = bdr
                if h in ["Gross Income", "Diesel Cost", "Driver Net Pay", "Maint. & Vouchers", "Owner Net Balance"]:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")
                elif h == "Margin %":
                    c.number_format = '0.0"%"'
                    c.alignment = Alignment(horizontal="right")

        for ci in range(1, len(headers) + 1):
            ws_sum.column_dimensions[get_column_letter(ci)].width = 16

    t_all = load_trips_df(m_yr)
    e_all = load_expenses_df(m_yr)
    sal_map = load_all_salary_settings_for_month(m_yr)

    veh_iter = vehicles_df
    if selected_vehicles:
        veh_iter = vehicles_df[vehicles_df["Vehicle No."].isin(selected_vehicles)]

    for _, vrow in veh_iter.iterrows():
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
        sheet_name = str(v_no)[:31]
        ws_v = wb.create_sheet(sheet_name)
        populate_vehicle_sheet(ws_v, v_no, vrow["Vehicle Type"], m_yr, sal_d, t_v, e_v)

    if include_payslips:
        slips = collect_driver_payslips_from_db(m_yr, veh_iter, include_inactive=include_inactive)
        if slips:
            ws_p = wb.create_sheet("Driver Pay Slips")
            build_payslips_2up_sheet(ws_p, slips)

    if not wb.sheetnames:
        wb.create_sheet("Empty")

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
