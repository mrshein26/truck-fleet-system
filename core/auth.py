import hashlib
import streamlit as st


def hash_password(pwd: str) -> str:
    return hashlib.sha256(pwd.encode("utf-8")).hexdigest()


def verify_password(input_pwd: str, stored_val: str) -> bool:
    s = str(stored_val)
    if len(s) == 64 and all(c in "0123456789abcdef" for c in s.lower()):
        return hash_password(input_pwd) == s.lower()
    return input_pwd == s


def check_authentication(logo_data_uri=None):
    if "authenticated_user" not in st.session_state:
        st.session_state["authenticated_user"] = None

    if st.session_state["authenticated_user"]:
        return True

    users_dict = dict(st.secrets.get("users", {}))
    if not users_dict:
        st.error("Streamlit Secrets ထဲတွင် `[users]` configuration မတွေ့ရှိပါ။")
        st.stop()

    st.markdown(
        """
        <style>
            header[data-testid="stHeader"] {
                background: transparent !important;
            }
            [data-testid="stAppViewContainer"] .main .block-container,
            [data-testid="stMainBlockContainer"] {
                max-width: 390px !important;
                width: 390px !important;
                margin: 0 auto !important;
                padding-top: 0rem !important;
                padding-left: 1rem !important;
                padding-right: 1rem !important;
            }
            div[data-testid="stForm"] {
                background-color: #FFFFFF !important;
                border: 1px solid #E2E8F0 !important;
                border-radius: 14px !important;
                padding: 28px 26px 26px 26px !important;
                box-shadow: 0 6px 20px rgba(15, 23, 42, 0.06) !important;
                margin-top: 15vh !important;
            }
            div[data-testid="stFormSubmitButton"] > button {
                background-color: #2563EB !important;
                color: #FFFFFF !important;
                border: none !important;
                border-radius: 8px !important;
                font-weight: 600 !important;
                padding: 0.55rem 1rem !important;
                margin-top: 6px !important;
            }
            div[data-testid="stFormSubmitButton"] > button:hover {
                background-color: #1D4ED8 !important;
            }
            div[data-testid="stFormSubmitButton"] > button p {
                color: #FFFFFF !important;
                font-weight: 600 !important;
            }
            .login-logo-box {
                text-align: center !important;
                margin-bottom: 14px;
                padding-bottom: 14px;
                border-bottom: 1px solid #F1F5F9;
            }
            .login-logo-box h2 {
                text-align: center !important;
                padding: 0 !important;
                margin: 0 0 4px 0 !important;
            }
            .login-logo-box img {
                width: 96px;
                height: 96px;
                object-fit: contain;
                margin: 0 auto 8px auto;
                display: block;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if logo_data_uri:
        logo_html = (
            f'<img src="{logo_data_uri}" alt="Genius Truck Portal Logo"'
            ' style="width:96px !important; height:96px !important;'
            ' max-width:96px !important; object-fit:contain; margin:0 auto 8px'
            ' auto; display:block;" />'
        )
    else:
        logo_html = (
            '<div style="background:#2563EB;color:#FFF;width:56px;height:56px;'
            "border-radius:14px;display:flex;align-items:center;"
            "justify-content:center;font-weight:800;font-size:26px;"
            'margin:0 auto 10px auto;">G</div>'
        )

    with st.form("login_form"):
        st.markdown(
            f"""
            <div class="login-logo-box">
                {logo_html}
                <h2 style="margin:0 0 4px 0; font-size:1.45rem; font-weight:800; color:#0F172A;">Genius Truck Portal</h2>
                <p style="color:#64748B; font-size:0.82rem; margin:0;">Enterprise Fleet Trip, Expense & Payroll System</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        u_in = st.text_input("Username", placeholder="admin / user01 / user02").strip().lower()
        p_in = st.text_input("Password", type="password", placeholder="••••••••")
        if st.form_submit_button("Sign In to Genius Truck Portal", use_container_width=True):
            if u_in in users_dict and verify_password(p_in, users_dict[u_in]):
                st.session_state["authenticated_user"] = u_in
                if u_in != "admin":
                    st.session_state["nav_page"] = "Daily Operations"
                st.rerun()
            else:
                st.error("Username သို့မဟုတ် Password မှားယွင်းနေပါသည်။")
    return False
