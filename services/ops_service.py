from datetime import date
import pandas as pd
from psycopg2.extras import execute_values

from core.database import get_conn, release_conn
from core.utils import filter_entry_expenses, filter_entry_trips, safe_int, safe_str


def insert_single_expense(m_yr, veh, exp_dict, actor="system"):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by, updated_at)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
            """,
            (
                m_yr,
                veh,
                exp_dict["Date"].strftime("%Y-%m-%d"),
                safe_str(exp_dict.get("Category"), "Repair/Service"),
                safe_str(exp_dict.get("Description")),
                safe_str(exp_dict.get("Voucher No.")),
                float(exp_dict.get("Amount") or 0),
                actor,
            ),
        )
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
            df["Status"] = df["Status"].apply(lambda x: safe_str(x, "Trip"))
            df["Route (Warehouse)"] = df["Route (Warehouse)"].apply(lambda x: safe_str(x, ""))
            df["Remark"] = df["Remark"].apply(lambda x: safe_str(x, ""))
            for num_col in [
                "Base Rate", "Fuel Extra", "Empty", "Empty Night",
                "Night Over", "Day Over", "Diesel", "Driver Comm.",
            ]:
                df[num_col] = pd.to_numeric(df[num_col], errors="coerce").fillna(0.0)
        return df
    finally:
        release_conn(conn)


def insert_single_trip(m_yr, veh, driver_name, trip_dict, actor="system"):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO trips (
                month_year, vehicle_no, driver_name, trip_date, status, route,
                base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                diesel, driver_comm, remark, updated_by, updated_at
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
            """,
            (
                m_yr,
                veh,
                driver_name,
                trip_dict["Date"].strftime("%Y-%m-%d"),
                safe_str(trip_dict.get("Status"), "Trip"),
                safe_str(trip_dict.get("Route (Warehouse)")),
                float(trip_dict.get("Base Rate") or 0),
                float(trip_dict.get("Fuel Extra") or 0),
                float(trip_dict.get("Empty") or 0),
                float(trip_dict.get("Empty Night") or 0),
                float(trip_dict.get("Night Over") or 0),
                float(trip_dict.get("Day Over") or 0),
                float(trip_dict.get("Diesel") or 0),
                float(trip_dict.get("Driver Comm.") or 0),
                safe_str(trip_dict.get("Remark")),
                actor,
            ),
        )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def save_trips_for_vehicle_month(m_yr, veh, driver_name, edited_df, actor="system"):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        cur.execute(
            "DELETE FROM trips WHERE month_year = %s AND vehicle_no = %s",
            (m_yr, veh),
        )
        rows = []
        for _, r in edited_df.iterrows():
            dt_val = r.get("Date")
            st_val = safe_str(r.get("Status"))
            rt_val = safe_str(r.get("Route (Warehouse)"))
            rem_val = safe_str(r.get("Remark"))
            b_val = float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0)
            f_val = float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0)
            e_val = float(pd.to_numeric(r.get("Empty", 0), errors="coerce") or 0)
            en_val = float(pd.to_numeric(r.get("Empty Night", 0), errors="coerce") or 0)
            no_val = float(pd.to_numeric(r.get("Night Over", 0), errors="coerce") or 0)
            do_val = float(pd.to_numeric(r.get("Day Over", 0), errors="coerce") or 0)
            d_val = float(pd.to_numeric(r.get("Diesel", 0), errors="coerce") or 0)
            c_val = float(pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0)

            has_money = (b_val + f_val + e_val + en_val + no_val + do_val + d_val + c_val) > 0
            if not rt_val and not rem_val and not has_money:
                continue

            dt_str = (
                pd.to_datetime(dt_val).strftime("%Y-%m-%d")
                if pd.notna(dt_val)
                else date.today().strftime("%Y-%m-%d")
            )
            rows.append((
                m_yr, veh, driver_name, dt_str, st_val or "Trip", rt_val,
                b_val, f_val, e_val, en_val, no_val, do_val, d_val, c_val, rem_val, actor,
            ))
        if rows:
            execute_values(
                cur,
                """
                INSERT INTO trips (
                    month_year, vehicle_no, driver_name, trip_date, status, route,
                    base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                    diesel, driver_comm, remark, updated_by
                ) VALUES %s
                """,
                rows,
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def load_expenses_df(m_yr=None, veh=None):
    conn = get_conn()
    try:
        query = """
            SELECT month_year AS "Month/Year", vehicle_no AS "Vehicle No.",
                   exp_date AS "Date", category AS "Category", description AS "Description",
                   voucher_no AS "Voucher No.", amount AS "Amount"
            FROM expenses
        """
        params = []
        if m_yr and veh:
            query += " WHERE month_year = %s AND vehicle_no = %s"
            params = [m_yr, veh]
        elif m_yr:
            query += " WHERE month_year = %s"
            params = [m_yr]
        query += " ORDER BY exp_date ASC, id ASC"
        df = pd.read_sql_query(query, conn, params=params)
        if not df.empty:
            df["Date"] = pd.to_datetime(df["Date"]).dt.date
            df["Category"] = df["Category"].apply(lambda x: safe_str(x, "Repair/Service"))
            df["Description"] = df["Description"].apply(lambda x: safe_str(x, ""))
            df["Voucher No."] = df["Voucher No."].apply(lambda x: safe_str(x, ""))
            df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0.0)
            df = df[
                ~((df["Description"] == "") & (df["Voucher No."] == "") & (df["Amount"] == 0.0))
            ].reset_index(drop=True)
        return df
    finally:
        release_conn(conn)


def save_expenses_for_vehicle_month(m_yr, veh, edited_df, actor="system"):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        cur.execute(
            "DELETE FROM expenses WHERE month_year = %s AND vehicle_no = %s",
            (m_yr, veh),
        )
        rows = []
        for _, r in edited_df.iterrows():
            desc = safe_str(r.get("Description"))
            vouch = safe_str(r.get("Voucher No."))
            cat = safe_str(r.get("Category"), "Repair/Service")
            amt = float(pd.to_numeric(r.get("Amount", 0), errors="coerce") or 0)
            if not desc and not vouch and amt == 0:
                continue
            dt_val = r.get("Date")
            dt_str = (
                pd.to_datetime(dt_val).strftime("%Y-%m-%d")
                if pd.notna(dt_val)
                else date.today().strftime("%Y-%m-%d")
            )
            rows.append((m_yr, veh, dt_str, cat, desc, vouch, amt, actor))
        if rows:
            execute_values(
                cur,
                """
                INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by)
                VALUES %s
                """,
                rows,
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def load_all_salary_settings_for_month(m_yr):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT vehicle_no, driver_name, owner_name, basic_salary, deductions"
            " FROM salary_settings WHERE month_year = %s",
            (m_yr,),
        )
        rows = cur.fetchall()
        cur.close()
        return {
            row[0]: {
                "Driver Name": safe_str(row[1]),
                "Owner Name": safe_str(row[2]),
                "Basic Salary": safe_int(row[3], 200000),
                "Deductions": safe_int(row[4], 0),
            }
            for row in rows
        }
    finally:
        release_conn(conn)


def load_salary_setting(m_yr, veh, default_driver, default_owner, default_sal):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT driver_name, owner_name, basic_salary, deductions FROM"
            " salary_settings WHERE month_year = %s AND vehicle_no = %s",
            (m_yr, veh),
        )
        row = cur.fetchone()
        cur.close()
        if row:
            return {
                "Driver Name": safe_str(row[0], default_driver),
                "Owner Name": safe_str(row[1], default_owner),
                "Basic Salary": safe_int(row[2], default_sal),
                "Deductions": safe_int(row[3], 0),
            }
        return {
            "Driver Name": default_driver,
            "Owner Name": default_owner,
            "Basic Salary": int(default_sal),
            "Deductions": 0,
        }
    finally:
        release_conn(conn)


def save_salary_setting(m_yr, veh, driver_name, owner_name, basic_sal, deductions):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO salary_settings (month_year, vehicle_no, driver_name, owner_name, basic_salary, deductions)
            VALUES (%s, %s, %s, %s, %s, %s)
            ON CONFLICT (month_year, vehicle_no) DO UPDATE SET
                driver_name = EXCLUDED.driver_name,
                owner_name = EXCLUDED.owner_name,
                basic_salary = EXCLUDED.basic_salary,
                deductions = EXCLUDED.deductions
            """,
            (
                m_yr,
                veh,
                safe_str(driver_name),
                safe_str(owner_name),
                int(basic_sal),
                int(deductions),
            ),
        )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def get_fleet_summary_df(m_yr, vehicles_df):
    rows = []
    t_all = load_trips_df(m_yr).fillna(0)
    e_all = load_expenses_df(m_yr).fillna(0)
    sal_map = load_all_salary_settings_for_month(m_yr)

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
        e_v = (
            filter_entry_expenses(e_all[e_all["Vehicle No."] == v_no])
            if not e_all.empty
            else pd.DataFrame()
        )

        t_cnt = int((t_v["Status"] == "Trip").sum()) if not t_v.empty else 0
        g_inc = (
            float(
                t_v[["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over"]]
                .sum()
                .sum()
            )
            if not t_v.empty
            else 0.0
        )
        dsl = float(t_v["Diesel"].sum()) if not t_v.empty else 0.0
        comm = float(t_v["Driver Comm."].sum()) if not t_v.empty else 0.0
        mnt = float(e_v["Amount"].sum()) if not e_v.empty else 0.0

        is_active = (t_cnt > 0) or (g_inc > 0) or (dsl > 0) or (mnt > 0) or (comm > 0)
        drv_net = float(comm + sal_d["Basic Salary"] - sal_d["Deductions"]) if is_active else 0.0
        net_b = g_inc - dsl - drv_net - mnt
        margin = (net_b / g_inc * 100) if g_inc > 0 else 0.0

        rows.append({
            "Vehicle No.": v_no,
            "Vehicle Type": vrow["Vehicle Type"],
            "Driver": sal_d["Driver Name"],
            "Trips": t_cnt,
            "Gross Income": g_inc,
            "Diesel Cost": dsl,
            "Driver Net Pay": drv_net,
            "Maint. & Vouchers": mnt,
            "Owner Net Balance": net_b,
            "Margin %": margin,
        })
    df_res = pd.DataFrame(rows)
    if not df_res.empty:
        df_res.insert(0, "Sr. No.", range(1, len(df_res) + 1))
    return df_res
