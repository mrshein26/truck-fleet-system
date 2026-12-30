import base64
import os
import streamlit as st


def get_logo_path():
    for fname in ["logo.png", "logo.jpg", "logo.jpeg", "IMG_5608.jpeg"]:
        if os.path.exists(fname):
            return fname
    return None


def get_logo_base64(path):
    if not path or not os.path.exists(path):
        return None
    ext = os.path.splitext(path)[1].lower().lstrip(".")
    mime = "image/png" if ext == "png" else "image/jpeg"
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("utf-8")
    return f"data:{mime};base64,{b64}"


def inject_main_css(is_mini: bool):
    sidebar_width = "68px" if is_mini else "268px"
    st.markdown(
        f"""
<style>
    /* Force exact colors on screen & in browser Print-to-PDF */
    * {{
        -webkit-print-color-adjust: exact !important;
        print-color-adjust: exact !important;
    }}

    /* HIDE STREAMLIT / GITHUB TOOLBAR, FOOTER & "MANAGE APP" BUTTON */
    #MainMenu {{visibility: hidden !important; display: none !important;}}
    footer {{visibility: hidden !important; display: none !important;}}
    [data-testid="stToolbar"],
    [data-testid="stDecoration"],
    [data-testid="stStatusWidget"],
    [data-testid="manage-app-button"],
    .stAppDeployButton,
    .stDeployButton,
    .viewerBadge_container__1QSob,
    .viewerBadge_link__qRIco {{
        display: none !important;
        visibility: hidden !important;
    }}
    [data-testid="stHeader"] {{
        background: transparent !important;
        visibility: hidden !important;
        height: 0px !important;
        display: none !important;
    }}

    /* Force Light Mode for Main Area */
    .stApp,
    [data-testid="stAppViewContainer"] {{
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }}

    [data-testid="stSidebarCollapseButton"],
    [data-testid="collapsedControl"] {{
        display: none !important;
    }}

    [data-testid="stAppViewContainer"] label,
    [data-testid="stAppViewContainer"] p,
    [data-testid="stAppViewContainer"] span,
    [data-testid="stWidgetLabel"] p {{
        color: #0F172A !important;
    }}

    [data-testid="stAppViewContainer"] input,
    [data-testid="stAppViewContainer"] textarea,
    [data-testid="stAppViewContainer"] div[data-baseweb="select"] > div {{
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
    }}
    [data-testid="stAppViewContainer"] div[data-baseweb="select"] span {{
        color: #0F172A !important;
    }}

    [data-testid="stExpander"] {{
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 10px !important;
        margin-bottom: 14px !important;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03) !important;
    }}
    [data-testid="stExpander"] summary,
    [data-testid="stExpander"] summary p {{
        background-color: #F1F5F9 !important;
        color: #0F172A !important;
        font-weight: 600 !important;
        border-radius: 9px !important;
    }}

    /* Buttons */
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button {{
        background-color: #059669 !important;
        color: #FFFFFF !important;
        border: 1px solid #047857 !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.15s ease;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button:hover {{
        background-color: #047857 !important;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button p,
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button span,
    [data-testid="stAppViewContainer"] [data-testid="stDownloadButton"] > button div {{
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }}

    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button,
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button {{
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: 1px solid #1D4ED8 !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.15s ease;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button:hover,
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button:hover {{
        background-color: #1D4ED8 !important;
    }}
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button p,
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button span,
    [data-testid="stAppViewContainer"] [data-testid="stButton"] > button div,
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button p,
    [data-testid="stAppViewContainer"] [data-testid="stFormSubmitButton"] > button span {{
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }}

    div.element-container:has(.btn-amber-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-amber-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #D97706 !important;
        color: #FFFFFF !important;
        border: 1px solid #B45309 !important;
    }}
    div.element-container:has(.btn-emerald-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-emerald-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #059669 !important;
        color: #FFFFFF !important;
        border: 1px solid #047857 !important;
    }}
    div.element-container:has(.btn-danger-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button,
    div.stElementContainer:has(.btn-danger-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button {{
        background-color: #FEF2F2 !important;
        color: #DC2626 !important;
        border: 1px solid #DC2626 !important;
    }}
    div.element-container:has(.btn-danger-marker) + div.element-container div[data-testid="stFormSubmitButton"] > button p,
    div.stElementContainer:has(.btn-danger-marker) + div.stElementContainer div[data-testid="stFormSubmitButton"] > button p {{
        color: #DC2626 !important;
    }}

    button[data-baseweb="tab"] {{
        font-weight: 600 !important;
        font-size: 0.94rem !important;
        color: #64748B !important;
        padding: 10px 18px !important;
    }}
    button[data-baseweb="tab"][aria-selected="true"] {{
        color: #2563EB !important;
        border-bottom: 2px solid #2563EB !important;
    }}

    /* Sidebar */
    section[data-testid="stSidebar"],
    section[data-testid="stSidebar"] > div,
    section[data-testid="stSidebar"] [data-testid="stSidebarContent"],
    section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {{
        background-color: #12151C !important;
        color: #E2E8F0 !important;
    }}
    section[data-testid="stSidebar"] {{
        border-right: 1px solid #262C3A !important;
        min-width: {sidebar_width} !important;
        max-width: {sidebar_width} !important;
        width: {sidebar_width} !important;
        transition: width 0.25s ease, min-width 0.25s ease, max-width 0.25s ease !important;
    }}
    section[data-testid="stSidebar"] > div:first-child {{
        padding: {"14px 8px" if is_mini else "18px 16px"} !important;
    }}
    section[data-testid="stSidebar"] .stMarkdown,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] div {{
        color: #E2E8F0 !important;
    }}
    section[data-testid="stSidebar"] hr {{
        border-color: #262C3A !important;
        margin: 12px 0 !important;
    }}

    section[data-testid="stSidebar"] .stButton > button {{
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 9px !important;
        font-weight: 500 !important;
        padding: {"8px 0px" if is_mini else "8px 12px"} !important;
        justify-content: {"center" if is_mini else "flex-start"} !important;
        min-height: 38px !important;
    }}
    section[data-testid="stSidebar"] .stButton > button:hover {{
        background-color: #273549 !important;
        border-color: #F97316 !important;
    }}
    section[data-testid="stSidebar"] div.stElementContainer:has(.nav-active-marker) + div.stElementContainer button,
    section[data-testid="stSidebar"] div.element-container:has(.nav-active-marker) + div.element-container button {{
        background-color: #F97316 !important;
        color: #FFFFFF !important;
        border: 1px solid #EA580C !important;
        font-weight: 700 !important;
    }}
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-logout-marker) + div.stElementContainer button,
    section[data-testid="stSidebar"] div.element-container:has(.util-logout-marker) + div.element-container button {{
        background-color: #2A1518 !important;
        color: #FCA5A5 !important;
        border: 1px solid #991B1B !important;
    }}
    section[data-testid="stSidebar"] div[data-testid="stVerticalBlockBorderWrapper"] {{
        background-color: #161B24 !important;
        border: 1px solid #2A3344 !important;
        border-radius: 12px !important;
        padding: 8px 10px !important;
    }}
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
    }}

    .sidebar-section-lbl {{
        font-size: 0.70rem; font-weight: 700; letter-spacing: 0.08em;
        text-transform: uppercase; color: #94A3B8 !important; margin: 6px 0 6px 4px;
    }}
    .sidebar-brand-wrap {{ display: flex; align-items: center; gap: 10px; }}
    .sidebar-brand-badge {{
        background: #F97316; color: #FFFFFF; width: 36px; height: 36px; border-radius: 9px;
        display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 17px; flex-shrink: 0;
    }}
    .sidebar-logo-img {{
        width: 36px; height: 36px; object-fit: cover; border-radius: 9px;
        border: 1px solid #334155; background-color: #FFFFFF; flex-shrink: 0;
    }}
    .sidebar-brand-title {{ font-size: 0.94rem; font-weight: 800; color: #FFFFFF !important; line-height: 1.15; }}
    .sidebar-brand-sub {{ font-size: 0.70rem; color: #94A3B8 !important; margin-top: 1px; }}
    .mini-vehicle-badge {{
        background-color: #1E293B; border: 1px solid #F97316; border-radius: 8px;
        padding: 6px 2px; text-align: center; font-size: 0.62rem; font-weight: 700; color: #F97316 !important; margin: 10px 0;
    }}
    .sidebar-user-row {{ display: flex; align-items: center; gap: 6px; font-size: 0.78rem; color: #CBD5E1 !important; margin-top: 8px; }}
    .sidebar-user-badge {{
        background-color: #1E293B; color: #F8FAFC !important; border: 1px solid #334155;
        padding: 1px 7px; border-radius: 5px; font-family: monospace; font-size: 0.74rem; font-weight: 700;
    }}
    .sidebar-live-dot {{
        display: inline-block; width: 9px; height: 9px; border-radius: 50%;
        background-color: #10B981; box-shadow: 0 0 8px #10B981; margin-right: 2px; flex-shrink: 0;
    }}
    .sidebar-live-text {{ color: #34D399 !important; font-weight: 600; }}

    section[data-testid="stSidebar"] div.stElementContainer:has(.nav-active-marker),
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-backup-marker),
    section[data-testid="stSidebar"] div.stElementContainer:has(.util-logout-marker),
    section[data-testid="stSidebar"] div.stElementContainer:has(.sb-toggle-marker),
    section[data-testid="stSidebar"] div.element-container:has(.nav-active-marker),
    section[data-testid="stSidebar"] div.element-container:has(.util-backup-marker),
    section[data-testid="stSidebar"] div.element-container:has(.util-logout-marker),
    section[data-testid="stSidebar"] div.element-container:has(.sb-toggle-marker) {{
        display: none !important; margin: 0 !important; padding: 0 !important;
    }}

    .kpi-card {{
        background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px;
        padding: 16px 18px; box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05); margin-bottom: 10px;
    }}
    .kpi-title {{
        font-size: 0.76rem; font-weight: 700; text-transform: uppercase;
        letter-spacing: 0.04em; color: #64748B; margin-bottom: 6px;
    }}
    .kpi-value {{ font-size: 1.38rem; font-weight: 800; color: #0F172A; font-variant-numeric: tabular-nums; line-height: 1.2; }}
    .kpi-sub {{ font-size: 0.76rem; margin-top: 6px; font-weight: 500; }}
    .badge-green {{ background-color: #DCFCE7; color: #166534; padding: 2px 8px; border-radius: 999px; font-weight: 600; }}
    .badge-blue {{ background-color: #DBEAFE; color: #1E40AF; padding: 2px 8px; border-radius: 999px; font-weight: 600; }}
    .badge-amber {{ background-color: #FEF3C7; color: #92400E; padding: 2px 8px; border-radius: 999px; font-weight: 600; }}
    .badge-red {{ background-color: #FEE2E2; color: #991B1B; padding: 2px 8px; border-radius: 999px; font-weight: 600; }}
    .ready-pdf-badge {{
        background-color: #DCFCE7; color: #166534; border: 1px solid #86EFAC;
        border-radius: 7px; padding: 6px 10px; font-size: 0.80rem; font-weight: 700;
        text-align: center; margin: 6px 0;
    }}
    .section-box {{
        background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px;
        padding: 18px 22px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03); margin-bottom: 16px;
    }}
    .section-header {{
        font-size: 1.0rem; font-weight: 700; color: #0F172A; margin-bottom: 12px;
        padding-bottom: 8px; border-bottom: 1px solid #F1F5F9; display: flex; align-items: center; gap: 8px;
    }}
    div[data-testid="stVerticalBlockBorderWrapper"] {{
        background-color: #FFFFFF !important; border: 1px solid #E2E8F0 !important;
        border-radius: 12px !important; padding: 6px 8px !important;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04) !important;
    }}

    @media print {{
        * {{
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
        }}
        section[data-testid="stSidebar"],
        section[data-testid="stSidebar"] > div {{
            background-color: #12151C !important;
        }}
    }}
</style>
""",
        unsafe_allow_html=True,
    )
