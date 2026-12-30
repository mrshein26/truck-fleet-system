import base64
import html
import os
import pandas as pd
import streamlit as st


def get_logo_path():
    for fname in ["logo.png", "logo.jpg", "logo.jpeg", "IMG_5608.jpeg"]:
        if os.path.exists(fname):
            return fname
    return None


@st.cache_data(show_spinner=False)
def get_logo_base64(path):
    if not path or not os.path.exists(path):
        return None
    ext = os.path.splitext(path)[1].lower().lstrip(".")
    mime = "image/png" if ext == "png" else "image/jpeg"
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("utf-8")
    return f"data:{mime};base64,{b64}"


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
                "Empty", "Empty Night", "Night Over", "Day Over", "Diesel",
                "Driver Comm.", "Remark",
            ]
        )
    d = df.copy()
    num_cols = [
        "Base Rate", "Fuel Extra", "Empty", "Empty Night",
        "Night Over", "Day Over", "Diesel", "Driver Comm.",
    ]
    for c in num_cols:
        if c not in d.columns:
            d[c] = 0.0
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
    route_clean = (
        d["Route (Warehouse)"].apply(lambda x: safe_str(x, ""))
        if "Route (Warehouse)" in d.columns else ""
    )
    remark_clean = (
        d["Remark"].apply(lambda x: safe_str(x, ""))
        if "Remark" in d.columns else ""
    )
    has_money = d[num_cols].sum(axis=1) > 0
    has_text = (route_clean != "") | (remark_clean != "")
    return d[has_money | has_text].reset_index(drop=True)


def filter_entry_expenses(df):
    if df is None or df.empty:
        return pd.DataFrame(
            columns=["Date", "Category", "Description", "Voucher No.", "Amount"]
        )
    d = df.copy()
    d["Amount"] = pd.to_numeric(d.get("Amount", 0), errors="coerce").fillna(0.0)
    desc_clean = (
        d["Description"].apply(lambda x: safe_str(x, ""))
        if "Description" in d.columns else ""
    )
    vouch_clean = (
        d["Voucher No."].apply(lambda x: safe_str(x, ""))
        if "Voucher No." in d.columns else ""
    )
    return d[(desc_clean != "") | (vouch_clean != "") | (d["Amount"] > 0)].reset_index(drop=True)
