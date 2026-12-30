from datetime import date, datetime
import html
import json
import os
import pandas as pd
import psycopg2
from psycopg2 import pool
from psycopg2.extras import execute_values
import streamlit as st


def safe_int(val, default=0):
    num = pd.to_numeric(val, errors="coerce")
    if pd.isna(num):
        return int(default)
    return int(num)


def safe_str(val, default=""):
    if val is None or pd.isna(val):
        return default
    s = str(val).strip()
    if s.lower() in ["nan", "none", "nat"]:
        return default
    return s


def esc_html(val, default=""):
    return html.escape(safe_str(val, default))


def dfs_are_equal(df1, df2):
    if df1 is None and df2 is None:
        return True
    if df1 is None or df2 is None:
        return False
    if list(df1.columns) != list(df2.columns) or len(df1) != len(df2):
        return False
    d1 = df1.copy().reset_index(drop=True)
    d2 = df2.copy().reset_index(drop=True)
    for col in d1.columns:
        if pd.api.types.is_numeric_dtype(d1[col]) or pd.api.types.is_numeric_dtype(d2[col]):
            n1 = pd.to_numeric(d1[col], errors="coerce").fillna(0.0).round(2)
            n2 = pd.to_numeric(d2[col], errors="coerce").fillna(0.0).round(2)
            if not n1.equals(n2):
                return False
        else:
            s1 = d1[col].fillna("").astype(str).str.strip()
            s2 = d2[col].fillna("").astype(str).str.strip()
            if not s1.equals(s2):
                return False
    return True


def filter_entry_trips(df):
    if df is None or df.empty:
        return pd.DataFrame(
            columns=[
                "Date", "Status", "Route (Warehouse)", "Base Rate", "Fuel Extra",
                "Empty", "Empty Night", "Night Over", "Day Over", "Diesel", "Driver Comm.", "Remark",
            ]
        )
    d = df.copy()
    num_cols = ["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over", "Diesel", "Driver Comm."]
    for c in num_cols:
        if c not in d.columns:
            d[c] = 0.0
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
    route_clean = d["Route (Warehouse)"].apply(lambda x: safe_str(x, "")) if "Route (Warehouse)" in d.columns else ""
    remark_clean = d["Remark"].apply(lambda x: safe_str(x, "")) if "Remark" in d.columns else ""
    has_money = d[num_cols].sum(axis=1) > 0
    has_text = (route_clean != "") | (remark_clean != "")
    return d[has_money | has_text].reset_index(drop=True)


def filter_entry_expenses(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=["Date", "Category", "Description", "Voucher No.", "Amount"])
    d = df.copy()
    d["Amount"] = pd.to_numeric(d.get("Amount", 0), errors="coerce").fillna(0.0)
    desc_clean = d["Description"].apply(lambda x: safe_str(x, "")) if "Description" in d.columns else ""
    vouch_clean = d["Voucher No."].apply(lambda x: safe_str(x, "")) if "Voucher No." in d.columns else ""
    return d[(desc_clean != "") | (vouch_clean != "") | (d["Amount"] > 0)].reset_index(drop=True)


@st.cache_resource
def get_db_pool():
    db_url = st.secrets.get("DATABASE_URL", os.environ.get("DATABASE_URL", ""))
    if not db_url:
        st.error("`DATABASE_URL` မတွေ့ရှိပါ။ Streamlit Cloud Settings -> Secrets ထဲတွင် Supabase Connection URI ထည့်သွင်းပေးပါ။")
        st.stop()
    kwargs = {"dsn": db_url}
    if "sslmode=" not in db_url:
        kwargs["sslmode"] = "require"
    return pool.SimpleConnectionPool(minconn=1, maxconn=10, **kwargs)


def get_conn():
    p = get_db_pool()
    conn = p.getconn()
    try:
        if conn.closed:
            raise psycopg2.InterfaceError("Connection closed")
        with conn.cursor() as cur:
            cur.execute("SELECT 1")
    except Exception:
        try:
            p.putconn(conn, close=True)
        except Exception:
            pass
        db_url = st.secrets.get("DATABASE_URL", os.environ.get("DATABASE_URL", ""))
        kwargs = {"dsn": db_url}
        if "sslmode=" not in db_url:
            kwargs["sslmode"] = "require"
        conn = psycopg2.connect(**kwargs)
    return conn


def release_conn(conn):
    if conn:
        try:
            get_db_pool().putconn(conn, close=bool(conn.closed))
        except Exception:
            try:
                conn.close()
            except Exception:
                pass


@st.cache_resource
def init_db():
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS vehicles (
                vehicle_no TEXT PRIMARY KEY,
                vehicle_type TEXT,
                owner_name TEXT,
                default_driver TEXT,
                basic_salary INTEGER
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS routes_master (
                route_name TEXT PRIMARY KEY,
                base_rate DOUBLE PRECISION,
                fuel_extra DOUBLE PRECISION,
                driver_comm DOUBLE PRECISION
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS expense_presets (
                preset_name TEXT PRIMARY KEY,
                category TEXT,
                description TEXT,
                default_amount DOUBLE PRECISION
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS trips (
                id SERIAL PRIMARY KEY,
                month_year TEXT,
                vehicle_no TEXT,
                driver_name TEXT,
                trip_date TEXT,
                status TEXT,
                route TEXT,
                base_rate DOUBLE PRECISION,
                fuel_extra DOUBLE PRECISION,
                empty_fee DOUBLE PRECISION,
                empty_night DOUBLE PRECISION,
                night_over DOUBLE PRECISION,
                day_over DOUBLE PRECISION,
                diesel DOUBLE PRECISION,
                driver_comm DOUBLE PRECISION,
                remark TEXT,
                updated_by TEXT,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS expenses (
                id SERIAL PRIMARY KEY,
                month_year TEXT,
                vehicle_no TEXT,
                exp_date TEXT,
                category TEXT,
                description TEXT,
                voucher_no TEXT,
                amount DOUBLE PRECISION,
                updated_by TEXT,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS salary_settings (
                month_year TEXT,
                vehicle_no TEXT,
                driver_name TEXT,
                owner_name TEXT,
                basic_salary INTEGER,
                deductions INTEGER,
                PRIMARY KEY (month_year, vehicle_no)
            )
        """)

        # Safe Migrations
        for tbl in ["trips", "expenses"]:
            cur.execute(f"ALTER TABLE {tbl} ADD COLUMN IF NOT EXISTS updated_by TEXT")
            cur.execute(f"ALTER TABLE {tbl} ADD COLUMN IF NOT EXISTS updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP")

        # Database Indexes for Fast Querying
        cur.execute("CREATE INDEX IF NOT EXISTS idx_trips_month_veh ON trips (month_year, vehicle_no)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_trips_month ON trips (month_year)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_expenses_month_veh ON expenses (month_year, vehicle_no)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_expenses_month ON expenses (month_year)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_salary_month ON salary_settings (month_year)")

        # Seed defaults if empty
        cur.execute("SELECT COUNT(*) FROM vehicles")
        if cur.fetchone()[0] == 0:
            execute_values(
                cur,
                "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary) VALUES %s",
                [
                    ("6D-6342", "Container Truck (40ft)", "Ko Shein Mon", "Ko Wai Phyo Aung", 200000),
                    ("7E-1234", "Container Truck (40ft)", "Ko Shein Mon", "Ko Pyae Phyo Aung", 200000),
                    ("9F-5678", "Box Truck (6-Wheel)", "Ko Shein Mon", "Ko Myo Lay", 180000),
                ],
            )
        cur.execute("SELECT COUNT(*) FROM routes_master")
        if cur.fetchone()[0] == 0:
            execute_values(
                cur,
                "INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm) VALUES %s",
                [
                    ("Hlaing Tharyar -> Asia World Port", 180000, 35000, 15000),
                    ("Shwe Pyi Thar -> MIP Port", 195000, 40000, 15000),
                    ("Mingaladon Ind. Zone -> Thilawa Port", 240000, 55000, 20000),
                    ("South Dagon -> Asia World Port", 175000, 30000, 15000),
                    ("Maersk Warehouse -> Yangon Airport", 120000, 20000, 10000),
                ],
            )
        cur.execute("SELECT COUNT(*) FROM expense_presets")
        if cur.fetchone()[0] == 0:
            execute_values(
                cur,
                "INSERT INTO expense_presets (preset_name, category, description, default_amount) VALUES %s",
                [
                    ("Engine Oil & Filter Change (အင်ဂျင်ဝိုင်နှင့် ဆီစစ်လဲခြင်း)", "Repair/Service", "Engine Oil & Oil Filter Change", 120000),
                    ("Tyre Puncture / Patch Repair (တာယာဖာခြင်း)", "Spare Parts/Tyre", "Tyre Puncture Repair", 15000),
                    ("YCDC City Entry & Toll Gate (မြို့ဝင်ကြေး / ဂိတ်ကြေး)", "YCDC/Gate Fee", "YCDC City Entry & Toll Fee", 10000),
                    ("Grease & Wash Service (ဂရီးထိုး / ကားရေဆေး)", "Repair/Service", "Full Chassis Grease & Wash", 25000),
                    ("Brake Pad / Lining Replacement (ဘရိတ်ရှူးလဲခြင်း)", "Spare Parts/Tyre", "Brake Lining Replacement", 85000),
                ],
            )

        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    return True


@st.cache_data(ttl=120)
def load_vehicles_df():
    conn = get_conn()
    try:
        return pd.read_sql_query(
            'SELECT vehicle_no AS "Vehicle No.", vehicle_type AS "Vehicle Type",'
            ' owner_name AS "Owner Name", default_driver AS "Default Driver",'
            ' basic_salary AS "Basic Salary" FROM vehicles ORDER BY vehicle_no ASC',
            conn,
        )
    finally:
        release_conn(conn)


def sync_vehicle_master_to_salary_settings(df, target_month_year=None):
    conn = get_conn()
    try:
        cur = conn.cursor()
        for _, r in df.iterrows():
            v_no = safe_str(r.get("Vehicle No."))
            if v_no and target_month_year:
                cur.execute(
                    "UPDATE salary_settings SET driver_name = %s, owner_name = %s, basic_salary = %s WHERE vehicle_no = %s AND month_year = %s",
                    (safe_str(r.get("Default Driver")), safe_str(r.get("Owner Name"), "Ko Shein Mon"), safe_int(r.get("Basic Salary", 200000), 200000), v_no, target_month_year),
                )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def save_vehicles_df(df, active_month_year=None):
    conn = get_conn()
    try:
        cur = conn.cursor()
        rows, valid_keys = [], []
        for _, r in df.iterrows():
            v_no = safe_str(r.get("Vehicle No."))
            if v_no:
                valid_keys.append(v_no)
                rows.append((v_no, safe_str(r.get("Vehicle Type")), safe_str(r.get("Owner Name"), "Ko Shein Mon"), safe_str(r.get("Default Driver")), safe_int(r.get("Basic Salary", 200000), 200000)))
        if rows:
            execute_values(
                cur,
                """INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary)
                   VALUES %s ON CONFLICT (vehicle_no) DO UPDATE SET
                   vehicle_type = EXCLUDED.vehicle_type, owner_name = EXCLUDED.owner_name,
                   default_driver = EXCLUDED.default_driver, basic_salary = EXCLUDED.basic_salary""",
                rows,
            )
        if valid_keys:
            cur.execute("DELETE FROM vehicles WHERE vehicle_no NOT IN %s", (tuple(valid_keys),))
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    load_vehicles_df.clear()
    if active_month_year:
        sync_vehicle_master_to_salary_settings(df, active_month_year)


@st.cache_data(ttl=120)
def load_routes_df():
    conn = get_conn()
    try:
        return pd.read_sql_query(
            'SELECT route_name AS "Route Name", base_rate AS "Base Rate",'
            ' fuel_extra AS "Fuel Extra", driver_comm AS "Driver Comm." FROM routes_master ORDER BY route_name ASC',
            conn,
        )
    finally:
        release_conn(conn)


def save_routes_df(df):
    conn = get_conn()
    try:
        cur = conn.cursor()
        rows, valid_keys = [], []
        for _, r in df.iterrows():
            r_name = safe_str(r.get("Route Name"))
            if r_name:
                valid_keys.append(r_name)
                rows.append((r_name, float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0), float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0), float(pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0)))
        if rows:
            execute_values(
                cur,
                """INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm)
                   VALUES %s ON CONFLICT (route_name) DO UPDATE SET
                   base_rate = EXCLUDED.base_rate, fuel_extra = EXCLUDED.fuel_extra, driver_comm = EXCLUDED.driver_comm""",
                rows,
            )
        if valid_keys:
            cur.execute("DELETE FROM routes_master WHERE route_name NOT IN %s", (tuple(valid_keys),))
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    load_routes_df.clear()


@st.cache_data(ttl=120)
def load_expense_presets_df():
    conn = get_conn()
    try:
        return pd.read_sql_query(
            'SELECT preset_name AS "Preset Name", category AS "Category",'
            ' description AS "Description", default_amount AS "Default Amount" FROM expense_presets ORDER BY preset_name ASC',
            conn,
        )
    finally:
        release_conn(conn)


def save_expense_presets_df(df):
    conn = get_conn()
    try:
        cur = conn.cursor()
        rows, valid_keys = [], []
        for _, r in df.iterrows():
            p_name = safe_str(r.get("Preset Name"))
            if p_name:
                valid_keys.append(p_name)
                rows.append((p_name, safe_str(r.get("Category"), "Repair/Service"), safe_str(r.get("Description")), float(pd.to_numeric(r.get("Default Amount", 0), errors="coerce") or 0)))
        if rows:
            execute_values(
                cur,
                """INSERT INTO expense_presets (preset_name, category, description, default_amount)
                   VALUES %s ON CONFLICT (preset_name) DO UPDATE SET
                   category = EXCLUDED.category, description = EXCLUDED.description, default_amount = EXCLUDED.default_amount""",
                rows,
            )
        if valid_keys:
            cur.execute("DELETE FROM expense_presets WHERE preset_name NOT IN %s", (tuple(valid_keys),))
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    load_expense_presets_df.clear()


def insert_single_expense(m_yr, veh, exp_dict, actor="system"):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(
            """INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by, updated_at)
               VALUES (%s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)""",
            (m_yr, veh, exp_dict["Date"].strftime("%Y-%m-%d"), safe_str(exp_dict.get("Category"), "Repair/Service"), safe_str(exp_dict.get("Description")), safe_str(exp_dict.get("Voucher No.")), float(exp_dict.get("Amount") or 0), actor),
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
            for num_col in ["Base Rate", "Fuel Extra", "Empty", "Empty Night", "Night Over", "Day Over", "Diesel", "Driver Comm."]:
                df[num_col] = pd.to_numeric(df[num_col], errors="coerce").fillna(0.0)
        return df
    finally:
        release_conn(conn)


def insert_single_trip(m_yr, veh, driver_name, trip_dict, actor="system"):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(
            """INSERT INTO trips (
                month_year, vehicle_no, driver_name, trip_date, status, route,
                base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                diesel, driver_comm, remark, updated_by, updated_at
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)""",
            (
                m_yr, veh, driver_name, trip_dict["Date"].strftime("%Y-%m-%d"),
                safe_str(trip_dict.get("Status"), "Trip"), safe_str(trip_dict.get("Route (Warehouse)")),
                float(trip_dict.get("Base Rate") or 0), float(trip_dict.get("Fuel Extra") or 0),
                float(trip_dict.get("Empty") or 0), float(trip_dict.get("Empty Night") or 0),
                float(trip_dict.get("Night Over") or 0), float(trip_dict.get("Day Over") or 0),
                float(trip_dict.get("Diesel") or 0), float(trip_dict.get("Driver Comm.") or 0),
                safe_str(trip_dict.get("Remark")), actor,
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
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM trips WHERE month_year = %s AND vehicle_no = %s", (m_yr, veh))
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
            if not rt_val and not rem_val and (b_val + f_val + e_val + en_val + no_val + do_val + d_val + c_val) == 0:
                continue
            dt_str = pd.to_datetime(dt_val).strftime("%Y-%m-%d") if pd.notna(dt_val) else date.today().strftime("%Y-%m-%d")
            rows.append((m_yr, veh, driver_name, dt_str, st_val or "Trip", rt_val, b_val, f_val, e_val, en_val, no_val, do_val, d_val, c_val, rem_val, actor))
        if rows:
            execute_values(
                cur,
                """INSERT INTO trips (
                    month_year, vehicle_no, driver_name, trip_date, status, route,
                    base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over,
                    diesel, driver_comm, remark, updated_by
                ) VALUES %s""",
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
            df = df[~((df["Description"] == "") & (df["Voucher No."] == "") & (df["Amount"] == 0.0))].reset_index(drop=True)
        return df
    finally:
        release_conn(conn)


def save_expenses_for_vehicle_month(m_yr, veh, edited_df, actor="system"):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM expenses WHERE month_year = %s AND vehicle_no = %s", (m_yr, veh))
        rows = []
        for _, r in edited_df.iterrows():
            desc, vouch = safe_str(r.get("Description")), safe_str(r.get("Voucher No."))
            cat = safe_str(r.get("Category"), "Repair/Service")
            amt = float(pd.to_numeric(r.get("Amount", 0), errors="coerce") or 0)
            if not desc and not vouch and amt == 0:
                continue
            dt_val = r.get("Date")
            dt_str = pd.to_datetime(dt_val).strftime("%Y-%m-%d") if pd.notna(dt_val) else date.today().strftime("%Y-%m-%d")
            rows.append((m_yr, veh, dt_str, cat, desc, vouch, amt, actor))
        if rows:
            execute_values(
                cur,
                "INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by) VALUES %s",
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
        cur.execute("SELECT vehicle_no, driver_name, owner_name, basic_salary, deductions FROM salary_settings WHERE month_year = %s", (m_yr,))
        rows = cur.fetchall()
        cur.close()
        return {
            row[0]: {"Driver Name": safe_str(row[1]), "Owner Name": safe_str(row[2]), "Basic Salary": safe_int(row[3], 200000), "Deductions": safe_int(row[4], 0)}
            for row in rows
        }
    finally:
        release_conn(conn)


def load_salary_setting(m_yr, veh, default_driver, default_owner, default_sal):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute("SELECT driver_name, owner_name, basic_salary, deductions FROM salary_settings WHERE month_year = %s AND vehicle_no = %s", (m_yr, veh))
        row = cur.fetchone()
        cur.close()
        if row:
            return {"Driver Name": safe_str(row[0], default_driver), "Owner Name": safe_str(row[1], default_owner), "Basic Salary": safe_int(row[2], default_sal), "Deductions": safe_int(row[3], 0)}
        return {"Driver Name": default_driver, "Owner Name": default_owner, "Basic Salary": int(default_sal), "Deductions": 0}
    finally:
        release_conn(conn)


def save_salary_setting(m_yr, veh, driver_name, owner_name, basic_sal, deductions):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(
            """INSERT INTO salary_settings (month_year, vehicle_no, driver_name, owner_name, basic_salary, deductions)
               VALUES (%s, %s, %s, %s, %s, %s) ON CONFLICT (month_year, vehicle_no) DO UPDATE SET
               driver_name = EXCLUDED.driver_name, owner_name = EXCLUDED.owner_name,
               basic_salary = EXCLUDED.basic_salary, deductions = EXCLUDED.deductions""",
            (m_yr, veh, safe_str(driver_name), safe_str(owner_name), int(basic_sal), int(deductions)),
        )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def export_full_json_backup():
    conn = get_conn()
    try:
        backup_data = {
            "exported_at": datetime.now().isoformat(),
            "vehicles": pd.read_sql_query("SELECT * FROM vehicles", conn).to_dict(orient="records"),
            "routes_master": pd.read_sql_query("SELECT * FROM routes_master", conn).to_dict(orient="records"),
            "expense_presets": pd.read_sql_query("SELECT * FROM expense_presets", conn).to_dict(orient="records"),
            "trips": pd.read_sql_query("SELECT * FROM trips", conn).to_dict(orient="records"),
            "expenses": pd.read_sql_query("SELECT * FROM expenses", conn).to_dict(orient="records"),
            "salary_settings": pd.read_sql_query("SELECT * FROM salary_settings", conn).to_dict(orient="records"),
        }
        return json.dumps(backup_data, ensure_ascii=False, indent=2, default=str)
    finally:
        release_conn(conn)


def restore_full_json_backup(json_bytes):
    data = json.loads(json_bytes.decode("utf-8"))
    conn = get_conn()
    try:
        cur = conn.cursor()
        if "vehicles" in data:
            cur.execute("DELETE FROM vehicles")
            rows = [(r.get("vehicle_no"), r.get("vehicle_type"), r.get("owner_name"), r.get("default_driver"), safe_int(r.get("basic_salary"), 200000)) for r in data["vehicles"] if r.get("vehicle_no")]
            if rows:
                execute_values(cur, "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary) VALUES %s", rows)
        if "routes_master" in data:
            cur.execute("DELETE FROM routes_master")
            rows = [(r.get("route_name"), float(r.get("base_rate") or 0), float(r.get("fuel_extra") or 0), float(r.get("driver_comm") or 0)) for r in data["routes_master"] if r.get("route_name")]
            if rows:
                execute_values(cur, "INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm) VALUES %s", rows)
        if "expense_presets" in data:
            cur.execute("DELETE FROM expense_presets")
            rows = [(r.get("preset_name"), r.get("category"), r.get("description"), float(r.get("default_amount") or 0)) for r in data["expense_presets"] if r.get("preset_name")]
            if rows:
                execute_values(cur, "INSERT INTO expense_presets (preset_name, category, description, default_amount) VALUES %s", rows)
        if "trips" in data:
            cur.execute("DELETE FROM trips")
            rows = [(r.get("month_year"), r.get("vehicle_no"), r.get("driver_name"), r.get("trip_date"), r.get("status"), r.get("route"), float(r.get("base_rate") or 0), float(r.get("fuel_extra") or 0), float(r.get("empty_fee") or 0), float(r.get("empty_night") or 0), float(r.get("night_over") or 0), float(r.get("day_over") or 0), float(r.get("diesel") or 0), float(r.get("driver_comm") or 0), r.get("remark"), r.get("updated_by", "restore")) for r in data["trips"]]
            if rows:
                execute_values(cur, "INSERT INTO trips (month_year, vehicle_no, driver_name, trip_date, status, route, base_rate, fuel_extra, empty_fee, empty_night, night_over, day_over, diesel, driver_comm, remark, updated_by) VALUES %s", rows)
        if "expenses" in data:
            cur.execute("DELETE FROM expenses")
            rows = [(r.get("month_year"), r.get("vehicle_no"), r.get("exp_date"), r.get("category"), r.get("description"), r.get("voucher_no"), float(r.get("amount") or 0), r.get("updated_by", "restore")) for r in data["expenses"]]
            if rows:
                execute_values(cur, "INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by) VALUES %s", rows)
        if "salary_settings" in data:
            cur.execute("DELETE FROM salary_settings")
            rows = [(r.get("month_year"), r.get("vehicle_no"), r.get("driver_name"), r.get("owner_name"), safe_int(r.get("basic_salary"), 200000), safe_int(r.get("deductions"), 0)) for r in data["salary_settings"]]
            if rows:
                execute_values(cur, "INSERT INTO salary_settings (month_year, vehicle_no, driver_name, owner_name, basic_salary, deductions) VALUES %s", rows)
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    st.cache_data.clear()
