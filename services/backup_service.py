from datetime import datetime
import json
import pandas as pd
from psycopg2.extras import execute_values
import streamlit as st

from core.database import get_conn, release_conn
from core.utils import safe_int


def export_full_json_backup():
    conn = get_conn(check_health=True)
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
    conn = get_conn(check_health=True)
    try:
        cur = conn.cursor()
        if "vehicles" in data:
            cur.execute("DELETE FROM vehicles")
            rows = [
                (
                    r.get("vehicle_no"), r.get("vehicle_type"), r.get("owner_name"),
                    r.get("default_driver"), safe_int(r.get("basic_salary"), 200000),
                )
                for r in data["vehicles"] if r.get("vehicle_no")
            ]
            if rows:
                execute_values(
                    cur,
                    "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary) VALUES %s",
                    rows,
                )
        if "routes_master" in data:
            cur.execute("DELETE FROM routes_master")
            rows = [
                (
                    r.get("route_name"), float(r.get("base_rate") or 0),
                    float(r.get("fuel_extra") or 0), float(r.get("driver_comm") or 0),
                )
                for r in data["routes_master"] if r.get("route_name")
            ]
            if rows:
                execute_values(
                    cur,
                    "INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm) VALUES %s",
                    rows,
                )
        if "expense_presets" in data:
            cur.execute("DELETE FROM expense_presets")
            rows = [
                (
                    r.get("preset_name"), r.get("category"),
                    r.get("description"), float(r.get("default_amount") or 0),
                )
                for r in data["expense_presets"] if r.get("preset_name")
            ]
            if rows:
                execute_values(
                    cur,
                    "INSERT INTO expense_presets (preset_name, category, description, default_amount) VALUES %s",
                    rows,
                )
        if "trips" in data:
            cur.execute("DELETE FROM trips")
            rows = [
                (
                    r.get("month_year"), r.get("vehicle_no"), r.get("driver_name"),
                    r.get("trip_date"), r.get("status"), r.get("route"),
                    float(r.get("base_rate") or 0), float(r.get("fuel_extra") or 0),
                    float(r.get("empty_fee") or 0), float(r.get("empty_night") or 0),
                    float(r.get("night_over") or 0), float(r.get("day_over") or 0),
                    float(r.get("diesel") or 0), float(r.get("driver_comm") or 0),
                    r.get("remark"), r.get("updated_by", "restore"),
                )
                for r in data["trips"]
            ]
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
        if "expenses" in data:
            cur.execute("DELETE FROM expenses")
            rows = [
                (
                    r.get("month_year"), r.get("vehicle_no"), r.get("exp_date"),
                    r.get("category"), r.get("description"), r.get("voucher_no"),
                    float(r.get("amount") or 0), r.get("updated_by", "restore"),
                )
                for r in data["expenses"]
            ]
            if rows:
                execute_values(
                    cur,
                    "INSERT INTO expenses (month_year, vehicle_no, exp_date, category, description, voucher_no, amount, updated_by) VALUES %s",
                    rows,
                )
        if "salary_settings" in data:
            cur.execute("DELETE FROM salary_settings")
            rows = [
                (
                    r.get("month_year"), r.get("vehicle_no"), r.get("driver_name"),
                    r.get("owner_name"), safe_int(r.get("basic_salary"), 200000),
                    safe_int(r.get("deductions"), 0),
                )
                for r in data["salary_settings"]
            ]
            if rows:
                execute_values(
                    cur,
                    "INSERT INTO salary_settings (month_year, vehicle_no, driver_name, owner_name, basic_salary, deductions) VALUES %s",
                    rows,
                )
        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    st.cache_data.clear()
