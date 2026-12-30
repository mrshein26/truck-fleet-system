from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from core.utils import filter_entry_trips
from services.ops_service import load_all_salary_settings_for_month, load_trips_df


def collect_driver_payslips_from_db(m_yr, vehicles_df, include_inactive=False):
    t_all = load_trips_df(m_yr)
    sal_map = load_all_salary_settings_for_month(m_yr)
    slips = []

    for _, vrow in vehicles_df.iterrows():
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
        trip_count = int((t_v["Status"] == "Trip").sum()) if not t_v.empty else 0
        g_inc = (
            float(
                t_v[["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over"]]
                .sum()
                .sum()
            )
            if not t_v.empty
            else 0.0
        )
        comm = float(t_v["Driver Comm."].sum()) if not t_v.empty else 0.0
        basic = float(sal_d["Basic Salary"])
        ded = float(sal_d["Deductions"])
        is_active = (trip_count > 0) or (g_inc > 0) or (comm > 0)

        if not include_inactive and not is_active:
            continue

        slips.append({
            "vehicle_no": v_no,
            "vehicle_type": vrow["Vehicle Type"],
            "driver_name": sal_d["Driver Name"],
            "owner_name": sal_d["Owner Name"],
            "month_year": m_yr,
            "trip_count": trip_count,
            "basic_salary": basic if is_active else 0.0,
            "driver_comm": comm,
            "deductions": ded if is_active else 0.0,
            "net_pay": (basic + comm - ded) if is_active else 0.0,
        })
    return slips


def build_payslips_2up_sheet(ws, slips):
    ws.views.sheetView[0].showGridLines = False
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    col_widths = [18, 18, 16, 16]
    for idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    thin = Side(border_style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    sub_fill = PatternFill("solid", fgColor="F1F5F9")
    tot_fill = PatternFill("solid", fgColor="DBEAFE")

    r = 1
    for i, s in enumerate(slips):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c_title = ws.cell(r, 1, f"DRIVER PAY SLIP — {s['month_year']}")
        c_title.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        c_title.fill = hdr_fill
        c_title.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 24
        r += 1

        info_rows = [
            ("Vehicle No.", s["vehicle_no"], "Driver Name", s["driver_name"]),
            ("Vehicle Type", s["vehicle_type"], "Owner Name", s["owner_name"]),
            ("Total Trips", s["trip_count"], "Month / Year", s["month_year"]),
        ]
        for lbl1, v1, lbl2, v2 in info_rows:
            for col_i, val in enumerate([lbl1, v1, lbl2, v2], start=1):
                cell = ws.cell(r, col_i, val)
                cell.border = border_all
                cell.font = Font(name="Calibri", size=10, bold=(col_i in [1, 3]))
                if col_i in [1, 3]:
                    cell.fill = sub_fill
            ws.row_dimensions[r].height = 19
            r += 1

        money_rows = [
            ("Basic Salary (MMK)", s["basic_salary"]),
            ("Driver Commission (MMK)", s["driver_comm"]),
            ("Deductions / Advance (MMK)", -s["deductions"]),
            ("NET PAYABLE SALARY (MMK)", s["net_pay"]),
        ]
        for idx_m, (lbl, amt) in enumerate(money_rows):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
            cl = ws.cell(r, 1, lbl)
            cv = ws.cell(r, 3, amt)
            cv.number_format = "#,##0"
            cl.alignment = Alignment(horizontal="left", vertical="center")
            cv.alignment = Alignment(horizontal="right", vertical="center")
            is_tot = idx_m == len(money_rows) - 1
            for ci in range(1, 5):
                ws.cell(r, ci).border = border_all
                if is_tot:
                    ws.cell(r, ci).fill = tot_fill
            cl.font = Font(name="Calibri", size=10, bold=is_tot)
            cv.font = Font(name="Calibri", size=10, bold=is_tot)
            ws.row_dimensions[r].height = 20 if not is_tot else 22
            r += 1

        # Signatures
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        ws.cell(r, 1, "Driver Signature: ________________").alignment = Alignment(
            horizontal="center", vertical="bottom"
        )
        ws.cell(r, 3, "Owner Signature: ________________").alignment = Alignment(
            horizontal="center", vertical="bottom"
        )
        ws.row_dimensions[r].height = 34
        r += 2 if i % 2 == 0 else 3
