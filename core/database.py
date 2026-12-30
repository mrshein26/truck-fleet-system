import os
import psycopg2
from psycopg2 import pool
from psycopg2.extras import execute_values
import streamlit as st


@st.cache_resource
def get_db_pool():
    db_url = st.secrets.get("DATABASE_URL", os.environ.get("DATABASE_URL", ""))
    if not db_url:
        st.error(
            "`DATABASE_URL` မတွေ့ရှိပါ။ Streamlit Cloud Settings -> Secrets ထဲတွင်"
            " Supabase Connection URI ထည့်သွင်းပေးပါ။"
        )
        st.stop()
    kwargs = {"dsn": db_url}
    if "sslmode=" not in db_url:
        kwargs["sslmode"] = "require"
    return pool.SimpleConnectionPool(minconn=1, maxconn=10, **kwargs)


def get_conn(check_health=False):
    p = get_db_pool()
    conn = p.getconn()
    try:
        if conn.closed:
            raise psycopg2.InterfaceError("Connection closed")
        if check_health:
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
    conn = get_conn(check_health=True)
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

        for tbl in ["trips", "expenses"]:
            cur.execute(f"ALTER TABLE {tbl} ADD COLUMN IF NOT EXISTS updated_by TEXT")
            cur.execute(
                f"ALTER TABLE {tbl} ADD COLUMN IF NOT EXISTS updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP"
            )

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

        # Query မြန်ဆန်စေရန် Index များ ထည့်သွင်းခြင်း (ရှိပြီးသား data မထိခိုက်ပါ)
        cur.execute("CREATE INDEX IF NOT EXISTS idx_trips_month_veh ON trips (month_year, vehicle_no)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_expenses_month_veh ON expenses (month_year, vehicle_no)")

        cur.execute("SELECT COUNT(*) FROM vehicles")
        if cur.fetchone()[0] == 0:
            seed_vehicles = [
                ("6D-6342", "Container Truck (40ft)", "Ko Shein Mon", "Ko Wai Phyo Aung", 200000),
                ("7E-1234", "Container Truck (40ft)", "Ko Shein Mon", "Ko Pyae Phyo Aung", 200000),
                ("9F-5678", "Box Truck (6-Wheel)", "Ko Shein Mon", "Ko Myo Lay", 180000),
            ]
            execute_values(
                cur,
                "INSERT INTO vehicles (vehicle_no, vehicle_type, owner_name, default_driver, basic_salary) VALUES %s",
                seed_vehicles,
            )

        cur.execute("SELECT COUNT(*) FROM routes_master")
        if cur.fetchone()[0] == 0:
            seed_routes = [
                ("Hlaing Tharyar -> Asia World Port", 180000, 35000, 15000),
                ("Shwe Pyi Thar -> MIP Port", 195000, 40000, 15000),
                ("Mingaladon Ind. Zone -> Thilawa Port", 240000, 55000, 20000),
                ("South Dagon -> Asia World Port", 175000, 30000, 15000),
                ("Maersk Warehouse -> Yangon Airport", 120000, 20000, 10000),
            ]
            execute_values(
                cur,
                "INSERT INTO routes_master (route_name, base_rate, fuel_extra, driver_comm) VALUES %s",
                seed_routes,
            )

        cur.execute("SELECT COUNT(*) FROM expense_presets")
        if cur.fetchone()[0] == 0:
            seed_exp_presets = [
                ("Engine Oil & Filter Change (အင်ဂျင်ဝိုင်နှင့် ဆီစစ်လဲခြင်း)", "Repair/Service", "Engine Oil & Oil Filter Change", 120000),
                ("Tyre Puncture / Patch Repair (တာယာဖာခြင်း)", "Spare Parts/Tyre", "Tyre Puncture Repair", 15000),
                ("YCDC City Entry & Toll Gate (မြို့ဝင်ကြေး / ဂိတ်ကြေး)", "YCDC/Gate Fee", "YCDC City Entry & Toll Fee", 10000),
                ("Grease & Wash Service (ဂရီးထိုး / ကားရေဆေး)", "Repair/Service", "Full Chassis Grease & Wash", 25000),
                ("Brake Pad / Lining Replacement (ဘရိတ်ရှူးလဲခြင်း)", "Spare Parts/Tyre", "Brake Lining Replacement", 85000),
            ]
            execute_values(
                cur,
                "INSERT INTO expense_presets (preset_name, category, description, default_amount) VALUES %s",
                seed_exp_presets,
            )

        conn.commit()
        cur.close()
    except Exception:
        conn.rollback()
        raise
    finally:
        release_conn(conn)
    return True
