import pandas as pd
from psycopg2.extras import execute_values
import streamlit as st

from core.database import get_conn, release_conn
from core.utils import safe_int, safe_str


@st.cache_data(ttl=60, show_spinner=False)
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
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        for _, r in df.iterrows():
            v_no = safe_str(r.get("Vehicle No."))
            if v_no and target_month_year:
                cur.execute(
                    "UPDATE salary_settings SET driver_name = %s, owner_name = %s,"
                    " basic_salary = %s WHERE vehicle_no = %s AND month_year = %s",
                    (
                        safe_str(r.get("Default Driver")),
                        safe_str(r.get("Owner Name"), "Ko Shein Mon"),
                        safe_int(r.get("Basic Salary", 200000), 200000),
                        v_no,
                        target_month_year,
                    ),
                )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)


def save_vehicles_df(df, active_month_year=None):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        rows = []
        valid_keys = []
        for _, r in df.iterrows():
            v_no = safe_str(r.get("Vehicle No."))
            if v_no:
                valid_keys.append(v_no)
                rows.append((
                    v_no,
                    safe_str(r.get("Vehicle Type")),
                    safe_str(r.get("Owner Name"), "Ko Shein Mon"),
                    safe_str(r.get("Default Driver")),
                    safe_int(r.get("Basic Salary", 200000), 200000),
                ))
        if rows:
            execute_values(
                cur,
                """
                INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary)
                VALUES %s
                ON CONFLICT (vehicle_no) DO UPDATE SET
                    vehicle_type = EXCLUDED.vehicle_type,
                    owner_name = EXCLUDED.owner_name,
                    default_driver = EXCLUDED.default_driver,
                    basic_salary = EXCLUDED.basic_salary
                """,
                rows,
            )
        if valid_keys:
            cur.execute(
                "DELETE FROM vehicles WHERE vehicle_no NOT IN %s",
                (tuple(valid_keys),),
            )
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


@st.cache_data(ttl=60, show_spinner=False)
def load_routes_df():
    conn = get_conn()
    try:
        return pd.read_sql_query(
            'SELECT route_name AS "Route Name", base_rate AS "Base Rate",'
            ' fuel_extra AS "Fuel Extra", driver_comm AS "Driver Comm." FROM'
            " routes_master ORDER BY route_name ASC",
            conn,
        )
    finally:
        release_conn(conn)


def save_routes_df(df):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        rows = []
        valid_keys = []
        for _, r in df.iterrows():
            r_name = safe_str(r.get("Route Name"))
            if r_name:
                valid_keys.append(r_name)
                rows.append((
                    r_name,
                    float(pd.to_numeric(r.get("Base Rate", 0), errors="coerce") or 0),
                    float(pd.to_numeric(r.get("Fuel Extra", 0), errors="coerce") or 0),
                    float(pd.to_numeric(r.get("Driver Comm.", 0), errors="coerce") or 0),
                ))
        if rows:
            execute_values(
                cur,
                """
                INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm)
                VALUES %s
                ON CONFLICT (route_name) DO UPDATE SET
                    base_rate = EXCLUDED.base_rate,
                    fuel_extra = EXCLUDED.fuel_extra,
                    driver_comm = EXCLUDED.driver_comm
                """,
                rows,
            )
        if valid_keys:
            cur.execute(
                "DELETE FROM routes_master WHERE route_name NOT IN %s",
                (tuple(valid_keys),),
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    load_routes_df.clear()


@st.cache_data(ttl=60, show_spinner=False)
def load_expense_presets_df():
    conn = get_conn()
    try:
        return pd.read_sql_query(
            'SELECT preset_name AS "Preset Name", category AS "Category",'
            ' description AS "Description", default_amount AS "Default Amount" FROM'
            " expense_presets ORDER BY preset_name ASC",
            conn,
        )
    finally:
        release_conn(conn)


def save_expense_presets_df(df):
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        rows = []
        valid_keys = []
        for _, r in df.iterrows():
            p_name = safe_str(r.get("Preset Name"))
            if p_name:
                valid_keys.append(p_name)
                rows.append((
                    p_name,
                    safe_str(r.get("Category"), "Repair/Service"),
                    safe_str(r.get("Description")),
                    float(pd.to_numeric(r.get("Default Amount", 0), errors="coerce") or 0),
                ))
        if rows:
            execute_values(
                cur,
                """
                INSERT INTO expense_presets (preset_name, category, description, default_amount)
                VALUES %s
                ON CONFLICT (preset_name) DO UPDATE SET
                    category = EXCLUDED.category,
                    description = EXCLUDED.description,
                    default_amount = EXCLUDED.default_amount
                """,
                rows,
            )
        if valid_keys:
            cur.execute(
                "DELETE FROM expense_presets WHERE preset_name NOT IN %s",
                (tuple(valid_keys),),
            )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    load_expense_presets_df.clear()
