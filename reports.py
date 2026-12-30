from datetime import date
import io
import os
import subprocess
import tempfile
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
import pandas as pd

from database import (
    filter_entry_expenses,
    filter_entry_trips,
    load_all_salary_settings_for_month,
    load_expenses_df,
    load_trips_df,
    load_vehicles_df,
)


def collect_driver_payslips_from_db(m_yr, target_veh=None, preloaded_trips=None):
    reg_df = load_vehicles_df()
    sal_map = load_all_salary_settings_for_month(m_yr)
    t_all = preloaded_trips if preloaded_trips is not None else load_trips_df(m_yr)
    vehicles_to_build = [target_veh] if target_veh else reg_df["Vehicle No."].dropna().tolist()
    payslips = []

    for idx, veh in enumerate(vehicles_to_build, start=1):
        v_row = reg_df[reg_df["Vehicle No."] == veh]
        def_own = str(v_row.iloc[0]["Owner Name"]) if not v_row.empty else "Ko Shein Mon"
        def_drv = str(v_row.iloc[0]["Default Driver"]) if not v_row.empty else "Driver"
        def_sal = int(v_row.iloc[0]["Basic Salary"]) if not v_row.empty else 200000

        sal_s = sal_map.get(veh, {"Driver Name": def_drv, "Owner Name": def_own, "Basic Salary": def_sal, "Deductions": 0})
        t_sub = filter_entry_trips(t_all[t_all["Vehicle No."] == veh]) if not t_all.empty else pd.DataFrame()
        valid_trips = t_sub[t_sub["Status"] == "Trip"].copy() if not t_sub.empty else pd.DataFrame()
        total_trips = int(len(valid_trips))
        total_comm = float(t_sub["Driver Comm."].fillna(0).sum()) if not t_sub.empty else 0.0

        route_summary = []
        if not valid_trips.empty:
            valid_trips["RouteClean"] = valid_trips["Route (Warehouse)"].fillna("").replace("", "Unspecified Route")
            valid_trips["CommClean"] = pd.to_numeric(valid_trips["Driver Comm."], errors="coerce").fillna(0)
            grp = valid_trips.groupby("RouteClean", as_index=False, sort=False).agg(trip_count=("RouteClean", "count"), total_comm=("CommClean", "sum"))
            for _, r in grp.iterrows():
                cnt, amt = int(r["trip_count"]), float(r["total_comm"])
                route_summary.append({"route": str(r["RouteClean"]), "count": cnt, "rate": int(amt / cnt) if cnt > 0 else 0, "amount": amt})

        basic_sal, deductions = float(sal_s["Basic Salary"]), float(sal_s["Deductions"])
        gross_pay = basic_sal + total_comm
        payslips.append({
            "slip_no": f"{idx:02d}", "month": m_yr, "vehicle_no": veh,
            "driver_name": sal_s["Driver Name"] or def_drv, "owner_name": sal_s["Owner Name"] or def_own,
            "total_trips": total_trips, "basic_salary": basic_sal, "total_comm": total_comm,
            "gross_pay": gross_pay, "deductions": deductions, "net_pay": gross_pay - deductions, "routes": route_summary,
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
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0.3
    ws.print_options.horizontalCentered = True

    NAVY_DARK, SUB_BG, TOT_BG, NET_BG, BORDER_CLR = "1E293B", "F1F5F9", "E2E8F0", "DCFCE7", "CBD5E1"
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

    for ci, w in {1: 27, 2: 14, 3: 2.5, 4: 30, 5: 8, 6: 11, 7: 13}.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    cur_r = 1
    for i, p in enumerate(payslips):
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
        c_h = ws.cell(row=cur_r, column=1, value=f"GENIUS TRUCK PORTAL  |  DRIVER PAY SLIP ({p['month']})  |  Slip #{p['slip_no']}")
        c_h.font, c_h.fill, c_h.alignment = f_banner, fill_navy, Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[cur_r].height = 23
        cur_r += 1

        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=3)
        c_m1 = ws.cell(row=cur_r, column=1, value=f"Driver: {p['driver_name']}  ({p['vehicle_no']})")
        c_m1.font, c_m1.fill, c_m1.alignment = f_bld, fill_sub, Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=7)
        c_m2 = ws.cell(row=cur_r, column=4, value=f"Total Completed Trips: {p['total_trips']}   |   Issue Date: {date.today().strftime('%d-%b-%Y')}")
        c_m2.font, c_m2.fill, c_m2.alignment = f_bld, fill_sub, Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[cur_r].height = 20
        cur_r += 1

        for col_i, txt, al in [(1, "1. SALARY & DEDUCTIONS", "left"), (2, "Amount (MMK)", "right"), (4, "2. TRIP COMMISSION BY ROUTE", "left"), (5, "Trips", "center"), (6, "Rate", "right"), (7, "Total", "right")]:
            c = ws.cell(row=cur_r, column=col_i, value=txt)
            c.font, c.fill, c.border = f_sec, fill_sub, box_b
            c.alignment = Alignment(horizontal=al, vertical="center", indent=1 if al == "left" else 0)
        ws.row_dimensions[cur_r].height = 20
        cur_r += 1

        routes_list = p["routes"][:10]
        if len(p["routes"]) > 10:
            routes_list.append({"route": "Additional Routes", "count": sum(r["count"] for r in p["routes"][10:]), "rate": 0, "amount": sum(r["amount"] for r in p["routes"][10:])})
        body_rows = max(6, len(routes_list) + 1)
        left_items = [("Basic Salary", p["basic_salary"], False), ("Trip Commission", p["total_comm"], False), ("Gross Pay", p["gross_pay"], True), ("(-) Deductions / Fines", -p["deductions"], False)]

        for r_idx in range(body_rows):
            rn = cur_r + r_idx
            ws.row_dimensions[rn].height = 17.5
            c1, c2 = ws.cell(row=rn, column=1, value=""), ws.cell(row=rn, column=2, value="")
            if r_idx < len(left_items):
                lbl, val, is_b = left_items[r_idx]
                c1.value, c2.value = lbl, val
                c1.font = c2.font = f_bld if is_b else f_reg
                c1.alignment, c2.alignment = Alignment(horizontal="left", vertical="center", indent=1), Alignment(horizontal="right", vertical="center")
                c2.number_format = num_fmt
                if is_b:
                    c1.fill = c2.fill = fill_sub
            c1.border = c2.border = box_b

            if r_idx < len(routes_list):
                rt = routes_list[r_idx]
                ws.cell(row=rn, column=4, value=rt["route"]).alignment = Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=True)
                ws.cell(row=rn, column=5, value=rt["count"]).alignment = Alignment(horizontal="center", vertical="center")
                c_rt = ws.cell(row=rn, column=6, value=rt["rate"] if rt["rate"] > 0 else "-")
                if rt["rate"] > 0:
                    c_rt.number_format = num_fmt
                c_rt.alignment = Alignment(horizontal="right", vertical="center")
                c_amt = ws.cell(row=rn, column=7, value=rt["amount"])
                c_amt.number_format, c_amt.alignment = num_fmt, Alignment(horizontal="right", vertical="center")
                for ci in [4, 5, 6, 7]:
                    ws.cell(row=rn, column=ci).font = f_reg
            elif r_idx == body_rows - 1:
                ws.cell(row=rn, column=4, value="Total Trips & Commission").alignment = Alignment(horizontal="left", vertical="center", indent=1)
                ws.cell(row=rn, column=5, value=p["total_trips"]).alignment = Alignment(horizontal="center", vertical="center")
                c_tamt = ws.cell(row=rn, column=7, value=p["total_comm"])
                c_tamt.number_format, c_tamt.alignment = num_fmt, Alignment(horizontal="right", vertical="center")
                for ci in [4, 5, 6, 7]:
                    ws.cell(row=rn, column=ci).font, ws.cell(row=rn, column=ci).fill = f_bld, fill_tot
            for ci in [4, 5, 6, 7]:
                ws.cell(row=rn, column=ci).border = box_b

        cur_r += body_rows
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
        c_net = ws.cell(row=cur_r, column=1, value=f"NET PAYABLE AMOUNT :   {p['net_pay']:,.0f} MMK")
        c_net.font, c_net.fill, c_net.alignment = f_net, fill_net, Alignment(horizontal="center", vertical="center")
        for ci in range(1, 8):
            ws.cell(row=cur_r, column=ci).border = net_b
        ws.row_dimensions[cur_r].height = 23
        cur_r += 1

        ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=7)
        c_s2 = ws.cell(row=cur_r, column=4, value=f"Received By ({p['driver_name']}): ______________________")
        c_s2.font, c_s2.alignment = f_reg, Alignment(horizontal="right", vertical="bottom")
        ws.row_dimensions[cur_r].height = 28
        cur_r += 1

        if i % 2 == 0 and i < len(payslips) - 1:
            ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
            c_cut = ws.cell(row=cur_r, column=1, value="- - - - - - - - - - - - - - - - - - - - - - - - - -  CUT HERE  - - - - - - - - - - - - - - - - - - - - - - - - - -")
            c_cut.font, c_cut.alignment = Font(name="Calibri", size=8.5, color="64748B"), Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[cur_r].height = 22
            cur_r += 1
        elif i % 2 == 1 and i < len(payslips) - 1:
            ws.row_breaks.append(Break(id=cur_r - 1))


def populate_vehicle_sheet(ws, veh, m_yr, owner, driver, trips_df, exp_df, basic_sal, drv_ded):
    trips_df, exp_df = filter_entry_trips(trips_df), filter_entry_expenses(exp_df)
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.page_margins.left = ws.page_margins.right = 0.25
    ws.page_margins.top = ws.page_margins.bottom = 0.3
    ws.print_options.horizontalCentered = True

    NAVY_DARK, SLATE_MED, ZEBRA_FILL, TOTAL_FILL, INPUT_BG, BORDER_COLOR = "1E293B", "334155", "F8FAFC", "E2E8F0", "FFFBEB", "CBD5E1"
    thin_s = Side(border_style="thin", color=BORDER_COLOR)
    grid_b = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
    total_b = Border(left=thin_s, right=thin_s, top=Side(border_style="thin", color=NAVY_DARK), bottom=Side(border_style="double", color=NAVY_DARK))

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
    ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = f_title, fill_navy, Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18

    for lc, lt, vc, vt in [("A2", "Vehicle:", "B2", veh), ("D2", "Month/Year:", "E2", m_yr), ("G2", "Owner:", "H2", owner), ("K2", "Driver:", "L2", driver)]:
        ws[lc], ws[lc].font, ws[lc].alignment = lt, f_bld, Alignment(horizontal="right", vertical="center")
        ws[vc], ws[vc].font, ws[vc].fill, ws[vc].border, ws[vc].alignment = vt, f_reg, fill_meta, grid_b, Alignment(horizontal="left", vertical="center")

    ws.row_dimensions[3].height = 6
    headers = ["SR", "Date", "Status", "Route (Warehouse)", "Base Rate", "Fuel Extra", "Total Rate", "Empty", "Empty Night", "Night Over", "Day Over", "Gross Total", "Diesel", "Net Balance", "Driver Comm.", "Remark"]
    ws.row_dimensions[4].height = 24
    for ci, ht in enumerate(headers, start=1):
        c = ws.cell(row=4, column=ci, value=ht)
        c.font, c.fill, c.border = f_hdr, fill_slate, grid_b
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    start_r = 5
    max_rows = max(1, len(trips_df))
    end_r = start_r + max_rows - 1

    if len(trips_df) == 0:
        ws.merge_cells(f"A{start_r}:P{start_r}")
        c_e = ws.cell(row=start_r, column=1, value="No trip entries recorded for this period.")
        c_e.font, c_e.alignment = Font(name="Calibri", size=9, italic=True, color="64748B"), Alignment(horizontal="center", vertical="center")
        for ci in range(1, 17):
            ws.cell(row=start_r, column=ci).border = grid_b
    else:
        for idx in range(len(trips_df)):
            r = start_r + idx
            ws.row_dimensions[r].height = 17.5
            r_fill = fill_zebra if idx % 2 == 1 else PatternFill(fill_type=None)
            ws.cell(row=r, column=1, value=f'=IF(C{r}="Trip", COUNTIF($C$5:C{r}, "Trip"), "")').alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=2).number_format = "DD-MM-YYYY"
            ws.cell(row=r, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=3).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=4).alignment = Alignment(horizontal="left", vertical="center")
            for ci in [5, 6, 8, 9, 10, 11, 13, 15]:
                c = ws.cell(row=r, column=ci)
                c.number_format, c.alignment = num_fmt, Alignment(horizontal="right", vertical="center")
            ws.cell(row=r, column=7, value=f'=IF(SUM(E{r}:F{r})=0, "", SUM(E{r}:F{r}))').number_format = num_fmt
            ws.cell(row=r, column=12, value=f'=IF((N(G{r})+SUM(H{r}:K{r}))=0, "", N(G{r})+SUM(H{r}:K{r}))').number_format = num_fmt
            ws.cell(row=r, column=14, value=f'=IF(AND(L{r}="", M{r}=""), "", N(L{r})-N(M{r}))').number_format = num_fmt
            for ci in [7, 12, 14]:
                ws.cell(row=r, column=ci).alignment = Alignment(horizontal="right", vertical="center")
            ws.cell(row=r, column=16).alignment = Alignment(horizontal="left", vertical="center")

            row_d = trips_df.iloc[idx]
            if pd.notna(row_d.get("Date")):
                ws.cell(row=r, column=2, value=pd.to_datetime(row_d["Date"]).date())
            ws.cell(row=r, column=3, value=row_d.get("Status", ""))
            ws.cell(row=r, column=4, value=row_d.get("Route (Warehouse)", ""))
            for ci, col_n in {5: "Base Rate", 6: "Fuel Extra", 8: "Empty", 9: "Empty Night", 10: "Night Over", 11: "Day Over", 13: "Diesel", 15: "Driver Comm."}.items():
                val = row_d.get(col_n, 0)
                if pd.notna(val) and float(val) != 0:
                    ws.cell(row=r, column=ci, value=float(val))
            ws.cell(row=r, column=16, value=row_d.get("Remark", ""))
            for ci in range(1, 17):
                c = ws.cell(row=r, column=ci)
                c.font, c.border = f_reg, grid_b
                if r_fill.fill_type:
                    c.fill = r_fill

    tot_r = end_r + 1
    ws.row_dimensions[tot_r].height = 20
    ws.cell(row=tot_r, column=1, value=f"=IF(COUNT(A{start_r}:A{end_r})=0,0,MAX(A{start_r}:A{end_r}))").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=tot_r, column=2, value="TOTAL TRIPS").alignment = Alignment(horizontal="left", vertical="center")
    for ci in [5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]:
        cl = get_column_letter(ci)
        c = ws.cell(row=tot_r, column=ci, value=f"=SUM({cl}{start_r}:{cl}{end_r})")
        c.number_format, c.alignment = num_fmt, Alignment(horizontal="right", vertical="center")
    for ci in range(1, 17):
        c = ws.cell(row=tot_r, column=ci)
        c.font, c.fill, c.border = f_bld, fill_total, total_b

    exp_hdr_r = tot_r + 2
    ws.merge_cells(f"A{exp_hdr_r}:G{exp_hdr_r}")
    ws[f"A{exp_hdr_r}"] = "MAINTENANCE & OTHER EXPENSES"
    ws[f"A{exp_hdr_r}"].font, ws[f"A{exp_hdr_r}"].fill, ws[f"A{exp_hdr_r}"].alignment = f_hdr, fill_navy, Alignment(horizontal="left", vertical="center", indent=1)
    exp_sub_r = exp_hdr_r + 1
    for ci, txt in [(1, "No."), (2, "Date"), (3, "Category"), (4, "Description"), (6, "Voucher"), (7, "Amount")]:
        ws.cell(row=exp_sub_r, column=ci, value=txt).alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"D{exp_sub_r}:E{exp_sub_r}")
    for ci in range(1, 8):
        c = ws.cell(row=exp_sub_r, column=ci)
        c.font, c.fill, c.border = f_hdr, fill_slate, grid_b

    exp_s = exp_sub_r + 1
    exp_e = exp_s + max(1, len(exp_df)) - 1
    if len(exp_df) == 0:
        ws.merge_cells(f"A{exp_s}:G{exp_s}")
        ws.cell(row=exp_s, column=1, value="No maintenance expenses recorded.").alignment = Alignment(horizontal="center", vertical="center")
        for ci in range(1, 8):
            ws.cell(row=exp_s, column=ci).border = grid_b
    else:
        for idx in range(len(exp_df)):
            r = exp_s + idx
            er = exp_df.iloc[idx]
            ws.cell(row=r, column=1, value=idx + 1).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=2, value=pd.to_datetime(er["Date"]).date() if pd.notna(er.get("Date")) else None).number_format = "DD-MM-YYYY"
            ws.cell(row=r, column=2).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=3, value=er.get("Category", "")).alignment = Alignment(horizontal="center", vertical="center")
            ws.merge_cells(f"D{r}:E{r}")
            ws.cell(row=r, column=4, value=er.get("Description", "")).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=r, column=6, value=er.get("Voucher No.", "")).alignment = Alignment(horizontal="center", vertical="center")
            camt = ws.cell(row=r, column=7, value=float(er["Amount"]) if pd.notna(er.get("Amount")) and float(er["Amount"]) != 0 else None)
            camt.number_format, camt.alignment = num_fmt, Alignment(horizontal="right", vertical="center")
            for ci in range(1, 8):
                ws.cell(row=r, column=ci).font, ws.cell(row=r, column=ci).border = f_reg, grid_b

    exp_tot_r = exp_e + 1
    ws.merge_cells(f"A{exp_tot_r}:F{exp_tot_r}")
    ws[f"A{exp_tot_r}"] = "TOTAL MAINTENANCE & OTHER EXPENSES"
    ws[f"A{exp_tot_r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"G{exp_tot_r}"] = f"=SUM(G{exp_s}:G{exp_e})"
    ws[f"G{exp_tot_r}"].number_format, ws[f"G{exp_tot_r}"].alignment = num_fmt, Alignment(horizontal="right", vertical="center")
    for ci in range(1, 8):
        ws.cell(row=exp_tot_r, column=ci).font, ws.cell(row=exp_tot_r, column=ci).fill, ws.cell(row=exp_tot_r, column=ci).border = f_bld, fill_total, total_b

    ws.merge_cells(f"K{exp_hdr_r}:P{exp_hdr_r}")
    ws[f"K{exp_hdr_r}"] = "MONTHLY FINANCIAL SUMMARY"
    ws[f"K{exp_hdr_r}"].font, ws[f"K{exp_hdr_r}"].fill, ws[f"K{exp_hdr_r}"].alignment = f_hdr, fill_navy, Alignment(horizontal="left", vertical="center", indent=1)
    r0 = exp_sub_r
    for ri, lbl, f_val, is_b, is_in in [
        (r0, "1. Total Gross Trip Income", f"=L{tot_r}", False, False),
        (r0 + 1, "2. (-) Total Diesel Cost", f"=M{tot_r}", False, False),
        (r0 + 2, "3. Net Operating Balance", f"=P{r0}-P{r0+1}", True, False),
        (r0 + 3, "4. (-) Driver Trip Commission", f"=O{tot_r}", False, False),
        (r0 + 4, "5. (-) Driver Basic Salary", float(basic_sal), False, True),
        (r0 + 5, "6. (-) Driver Deductions / Fines", float(drv_ded), False, True),
        (r0 + 6, "7. Total Driver Net Pay", f"=P{r0+3}+P{r0+4}-P{r0+5}", True, False),
        (r0 + 7, "8. (-) Maintenance & Other Expenses", f"=G{exp_tot_r}", False, False),
        (r0 + 8, "9. OWNER NET BALANCE", f"=P{r0+2}-P{r0+6}-P{r0+7}", True, False),
    ]:
        ws.merge_cells(f"K{ri}:O{ri}")
        ws[f"K{ri}"] = lbl
        ws[f"K{ri}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws[f"P{ri}"] = f_val
        ws[f"P{ri}"].number_format, ws[f"P{ri}"].alignment = num_fmt, Alignment(horizontal="right", vertical="center")
        for ci in range(11, 17):
            c = ws.cell(row=ri, column=ci)
            c.font = f_bld if is_b else f_reg
            c.fill = fill_total if ri == r0 + 8 else (fill_zebra if is_b else (fill_meta if is_in else PatternFill(fill_type=None)))
            c.border = total_b if ri == r0 + 8 else grid_b

    ws.print_area = f"A1:P{max(exp_tot_r, r0 + 8)}"
    for ci, w in {1: 8, 2: 11.5, 3: 12, 4: 21, 5: 11, 6: 10.5, 7: 11.5, 8: 10, 9: 10.5, 10: 10, 11: 10, 12: 12.5, 13: 11, 14: 12.5, 15: 11.5, 16: 22}.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    return tot_r, exp_tot_r, r0 + 6, r0 + 8


def build_fleet_workbook_from_db(m_yr, target_veh=None, include_trip_sheets=True, include_payslips=True):
    wb = openpyxl.Workbook()
    default_ws = wb.active
    reg_df = load_vehicles_df()
    sal_map = load_all_salary_settings_for_month(m_yr)
    t_all = load_trips_df(m_yr, target_veh) if target_veh else load_trips_df(m_yr)
    e_all = load_expenses_df(m_yr, target_veh) if target_veh else load_expenses_df(m_yr)
    vehicles_to_build = [target_veh] if target_veh else reg_df["Vehicle No."].dropna().tolist()
    sheet_refs = []

    if include_trip_sheets:
        for veh in vehicles_to_build:
            v_row = reg_df[reg_df["Vehicle No."] == veh]
            def_own = str(v_row.iloc[0]["Owner Name"]) if not v_row.empty else "Ko Shein Mon"
            def_drv = str(v_row.iloc[0]["Default Driver"]) if not v_row.empty else ""
            def_sal = int(v_row.iloc[0]["Basic Salary"]) if not v_row.empty else 200000
            sal_s = sal_map.get(veh, {"Driver Name": def_drv, "Owner Name": def_own, "Basic Salary": def_sal, "Deductions": 0})
            t_sub = t_all[t_all["Vehicle No."] == veh].copy() if not t_all.empty else pd.DataFrame()
            e_sub = e_all[e_all["Vehicle No."] == veh].copy() if not e_all.empty else pd.DataFrame()
            safe_sheet_name = veh.replace("/", "-")[:31]
            ws = wb.create_sheet(title=safe_sheet_name)
            tot_r, exp_tot_r, driver_net_r, owner_net_r = populate_vehicle_sheet(ws, veh, m_yr, sal_s["Owner Name"], sal_s["Driver Name"], t_sub, e_sub, sal_s["Basic Salary"], sal_s["Deductions"])
            sheet_refs.append((veh, safe_sheet_name, sal_s["Driver Name"], tot_r, exp_tot_r, driver_net_r, owner_net_r))

        if target_veh is None and sheet_refs:
            ws_sum = wb.create_sheet(title="Fleet_Summary", index=0)
            ws_sum.views.sheetView[0].showGridLines = True
            ws_sum.page_setup.paperSize = ws_sum.PAPERSIZE_A4
            ws_sum.page_setup.orientation = ws_sum.ORIENTATION_LANDSCAPE
            ws_sum.sheet_properties.pageSetUpPr.fitToPage = True
            ws_sum.page_setup.fitToWidth = ws_sum.page_setup.fitToHeight = 1
            thin_s = Side(border_style="thin", color="CBD5E1")
            grid_b = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
            tot_b = Border(left=thin_s, right=thin_s, top=Side(border_style="thin", color="1E293B"), bottom=Side(border_style="double", color="1E293B"))

            ws_sum.merge_cells("A1:I1")
            ws_sum["A1"] = f"ALL-FLEET MONTHLY SUMMARY REPORT — {m_yr.upper()}"
            ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
            ws_sum["A1"].fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
            ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
            ws_sum.row_dimensions[1].height = 26

            for ci, ht in enumerate(["Vehicle No.", "Driver Name", "Total Trips", "Gross Income", "Diesel Cost", "Driver Net Pay", "Maint. & Vouchers", "Owner Net Balance", "Profit Margin %"], start=1):
                c = ws_sum.cell(row=3, column=ci, value=ht)
                c.font, c.fill, c.border = Font(name="Calibri", size=10, bold=True, color="FFFFFF"), PatternFill(start_color="334155", end_color="334155", fill_type="solid"), grid_b
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for idx, (veh, s_name, drv, tot_r, exp_tot_r, driver_net_r, owner_net_r) in enumerate(sheet_refs):
                r, q_s = 4 + idx, f"'{s_name}'"
                ws_sum.cell(row=r, column=1, value=veh).alignment = Alignment(horizontal="center", vertical="center")
                ws_sum.cell(row=r, column=2, value=drv).alignment = Alignment(horizontal="left", vertical="center")
                ws_sum.cell(row=r, column=3, value=f"={q_s}!A{tot_r}").alignment = Alignment(horizontal="center", vertical="center")
                for ci, ref in [(4, f"L{tot_r}"), (5, f"M{tot_r}"), (6, f"P{driver_net_r}"), (7, f"G{exp_tot_r}"), (8, f"P{owner_net_r}")]:
                    ws_sum.cell(row=r, column=ci, value=f"={q_s}!{ref}").number_format = "#,##0"
                ws_sum.cell(row=r, column=9, value=f"=IF(D{r}=0, 0, H{r}/D{r})").number_format = "0.0%"
                for ci in range(1, 10):
                    ws_sum.cell(row=r, column=ci).font, ws_sum.cell(row=r, column=ci).border = Font(name="Calibri", size=10), grid_b

            end_sum_r = 4 + len(sheet_refs)
            ws_sum.cell(row=end_sum_r, column=1, value="FLEET TOTAL").alignment = Alignment(horizontal="center", vertical="center")
            ws_sum.cell(row=end_sum_r, column=2, value=f"{len(sheet_refs)} Vehicles")
            ws_sum.cell(row=end_sum_r, column=3, value=f"=SUM(C4:C{end_sum_r-1})").alignment = Alignment(horizontal="center", vertical="center")
            for ci in range(4, 9):
                cl = get_column_letter(ci)
                ws_sum.cell(row=end_sum_r, column=ci, value=f"=SUM({cl}4:{cl}{end_sum_r-1})").number_format = "#,##0"
            ws_sum.cell(row=end_sum_r, column=9, value=f"=IF(D{end_sum_r}=0, 0, H{end_sum_r}/D{end_sum_r})").number_format = "0.0%"
            for ci in range(1, 10):
                ws_sum.cell(row=end_sum_r, column=ci).font = Font(name="Calibri", size=10, bold=True)
                ws_sum.cell(row=end_sum_r, column=ci).fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
                ws_sum.cell(row=end_sum_r, column=ci).border = tot_b

            chart = BarChart()
            chart.type, chart.grouping = "col", "clustered"
            chart.title, chart.y_axis.title, chart.x_axis.title = f"Fleet Financial Comparison ({m_yr})", "Amount (MMK)", "Vehicle"
            chart.width, chart.height = 18, 9.5
            chart.add_data(Reference(ws_sum, min_col=4, min_row=3, max_col=8, max_row=end_sum_r - 1), titles_from_data=True)
            chart.set_categories(Reference(ws_sum, min_col=1, min_row=4, max_row=end_sum_r - 1))
            ws_sum.add_chart(chart, f"A{end_sum_r + 2}")
            for ci, w in {1: 14, 2: 22, 3: 13, 4: 16, 5: 15, 6: 17, 7: 18, 8: 19, 9: 15}.items():
                ws_sum.column_dimensions[get_column_letter(ci)].width = w

    if include_payslips:
        add_driver_payslip_sheet(wb, collect_driver_payslips_from_db(m_yr, target_veh=target_veh, preloaded_trips=t_all))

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
        result = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, xlsx_path], capture_output=True, text=True, timeout=60)
        if result.returncode != 0:
            raise RuntimeError(f"LibreOffice PDF conversion failed: {result.stderr or result.stdout}")
        pdf_path = os.path.join(tmpdir, f"{base_filename}.pdf")
        if not os.path.exists(pdf_path):
            raise FileNotFoundError("PDF file was not created by LibreOffice.")
        with open(pdf_path, "rb") as pf:
            return pf.read()
