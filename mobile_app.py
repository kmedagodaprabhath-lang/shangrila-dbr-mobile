import datetime
import streamlit as st
import pandas as pd
import os

from excel_manager import initialize_excel_files, get_outlets, MASTER_FILE, TRANSACTION_FILE
from auth_manager import verify_controller_access, verify_bartender_outlet_access

# Initialize Excel DB safely
initialize_excel_files()

# =============================================================================
# PAGE CONFIG & LUXURY NEON DARK CSS
# =============================================================================
st.set_page_config(
    page_title="Shangri-La Hambantota — DBR Mobile",
    page_icon="🍸",
    layout="wide",
    initial_sidebar_state="collapsed",
)

NEON_CSS = """
<style>
    .stApp {
        background-color: #060d13;
        color: #ffffff;
    }
    .hero-box {
        background: #0c1a24;
        border: 1px solid #1e3a4c;
        border-radius: 16px;
        padding: 18px 20px;
        text-align: center;
        margin-bottom: 16px;
    }
    .hero-title {
        font-size: 24px;
        font-weight: 800;
        color: #ffffff;
        margin: 0;
        letter-spacing: 0.5px;
    }
    .hero-sub {
        font-size: 13px;
        font-weight: 700;
        color: #00f0ff;
        margin-top: 4px;
    }
    .card-cyan {
        background: #0c1a24;
        border: 2px solid #00f0ff;
        border-radius: 14px;
        padding: 18px;
        text-align: center;
        margin-bottom: 12px;
    }
    .card-gold {
        background: #17140d;
        border: 2px solid #ffb703;
        border-radius: 14px;
        padding: 18px;
        text-align: center;
        margin-bottom: 12px;
    }
    .status-bar {
        background: #0c1a24;
        border: 1px solid #1e3a4c;
        border-radius: 10px;
        padding: 10px 14px;
        color: #06d6a0;
        font-size: 12px;
        font-weight: 700;
        text-align: center;
        margin-top: 18px;
    }
    div.stButton > button {
        width: 100%;
        border-radius: 10px;
        font-weight: 700;
        padding: 10px 16px;
        border: 1px solid #00f0ff;
        background-color: #0e2a38;
        color: #00f0ff;
    }
    div.stButton > button:hover {
        background-color: #164257;
        color: #ffffff;
        border-color: #00f0ff;
    }
    .badge-user {
        background: #09151e;
        border: 1px solid #00f0ff;
        border-radius: 16px;
        padding: 6px 14px;
        font-size: 12px;
        color: #00f0ff;
        font-weight: 700;
        display: inline-block;
        margin-bottom: 10px;
    }
</style>
"""
st.markdown(NEON_CSS, unsafe_allow_html=True)

# =============================================================================
# SESSION STATE NAVIGATION
# =============================================================================
if "page" not in st.session_state:
    st.session_state.page = "landing"
if "user_info" not in st.session_state:
    st.session_state.user_info = None
if "selected_outlet" not in st.session_state:
    st.session_state.selected_outlet = None


def go_to(page_name: str, outlet: str = None):
    st.session_state.page = page_name
    if outlet is not None:
        st.session_state.selected_outlet = outlet
    st.rerun()


def render_header(title: str, subtitle: str = ""):
    st.markdown(
        f"""
        <div class="hero-box">
            <div class="hero-title">{title}</div>
            <div class="hero-sub">{subtitle}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# =============================================================================
# 1. LANDING PORTAL
# =============================================================================
if st.session_state.page == "landing":
    render_header(
        "✦ SHANGRI-LA HAMBANTOTA",
        "DAILY BEVERAGE CONTROL & OUTLET BAR ROUTINE (MOBILE)",
    )

    col1, col2 = st.columns(2)
    with col1:
        st.markdown(
            """
            <div class="card-cyan">
                <div style="font-size:40px;">🍸</div>
                <div style="font-size:18px;font-weight:800;color:#fff;">BARTENDER PORTAL</div>
                <div style="font-size:12px;color:#94a3b8;margin-top:4px;">Daily Routine, Store Issues & Sales</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("ENTER SHIFT ROUTINE →", key="btn_bartender"):
            go_to("outlet_select")

    with col2:
        st.markdown(
            """
            <div class="card-gold">
                <div style="font-size:40px;">🛡️</div>
                <div style="font-size:18px;font-weight:800;color:#fff;">COST & RISK CONTROLLER</div>
                <div style="font-size:12px;color:#94a3b8;margin-top:4px;">Variance, Master Data & Audit Control</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("ENTER CONTROLLER DASHBOARD →", key="btn_controller"):
            go_to("controller_login")

    outlets_count = len(get_outlets())
    st.markdown(
        f"""
        <div class="status-bar">
            ● Active Outlets: {outlets_count} &nbsp;|&nbsp; Master_Data.xlsx: Connected &nbsp;|&nbsp; Transaction_Data.xlsx: Connected
        </div>
        <div style="text-align:center;color:#94a3b8;font-size:11px;margin-top:8px;">
            System Admin: Prabhath Medagoda • Version 2.1 (Mobile Web)
        </div>
        """,
        unsafe_allow_html=True,
    )

# =============================================================================
# 2. BARTENDER OUTLET SELECTION
# =============================================================================
elif st.session_state.page == "outlet_select":
    if st.button("← BACK TO PORTAL"):
        go_to("landing")

    today_str = datetime.date.today().strftime("%Y-%m-%d (%A)")
    render_header("BARTENDER PORTAL — SELECT OUTLET", f"Shift Date: {today_str}")

    outlets = get_outlets()
    cols = st.columns(2)
    for idx, outlet_name in enumerate(outlets):
        with cols[idx % 2]:
            if st.button(f"🍸 {outlet_name}", key=f"out_{idx}"):
                go_to("bartender_login", outlet=outlet_name)

# =============================================================================
# 3. BARTENDER LOGIN
# =============================================================================
elif st.session_state.page == "bartender_login":
    if st.button("← CHANGE OUTLET"):
        go_to("outlet_select")

    outlet_name = st.session_state.selected_outlet
    render_header("🍸 BARTENDER SHIFT LOGIN", outlet_name)

    with st.form("bartender_login_form"):
        emp_no = st.text_input("Employee Number", placeholder="e.g. SLH1045")
        pwd = st.text_input("Password", type="password", placeholder="Enter your password")
        submitted = st.form_submit_button("LOGIN TO BAR →")

        if submitted:
            ok, result = verify_bartender_outlet_access(outlet_name, emp_no, pwd)
            if ok:
                st.session_state.user_info = result
                go_to("outlet_dashboard")
            else:
                st.error(result)

# =============================================================================
# 4. OUTLET DASHBOARD (BARTENDER WORKSPACE)
# =============================================================================
elif st.session_state.page == "outlet_dashboard":
    user = st.session_state.user_info or {}
    outlet_name = st.session_state.selected_outlet

    if st.button("← LOGOUT / CHANGE OUTLET"):
        st.session_state.user_info = None
        go_to("outlet_select")

    st.markdown(
        f'<div class="badge-user">👤 {user.get("full_name", "Bartender")} ({user.get("emp_no", "")}) • {outlet_name}</div>',
        unsafe_allow_html=True,
    )
    render_header(outlet_name, "Mobile Routine & Quick Stock View")

    tab1, tab2, tab3 = st.tabs(["📊 Stock Summary", "📤 Quick Entry", "📋 Today Logs"])

    with tab1:
        st.subheader("Active Beverage Master")
        if os.path.exists(MASTER_FILE):
            try:
                df_bev = pd.read_excel(MASTER_FILE, sheet_name="Beverage_Master")
                st.dataframe(df_bev, use_container_width=True, hide_index=True)
            except Exception as e:
                st.warning(f"Could not read Beverage_Master: {e}")

    with tab2:
        st.info("Quick Transaction Upload (Store Issue / Bottle Sales / Shots) mobile form එක මෙතනට plug කරන්න පුළුවන්.")
        st.date_input("Transaction Date", value=datetime.date.today())
        st.selectbox("Transaction Type", [
            "01. From Beverage Store",
            "02. From Outlet Transfer In",
            "03. To Outlet Transfer Out",
            "04. Inventory Write Off",
            "05. Full Bottle Sales",
            "06. Shot Sales",
            "07. Cocktails Sales",
        ])
        st.number_input("Quantity", min_value=0.0, step=1.0)
        if st.button("SAVE QUICK ENTRY (DEMO)"):
            st.success("Ready to connect to Transaction_Data.xlsx!")

    with tab3:
        if os.path.exists(TRANSACTION_FILE):
            try:
                df_tx = pd.read_excel(TRANSACTION_FILE, sheet_name="Daily_Bar_Routine")
                if not df_tx.empty:
                    outlet_tx = df_tx[df_tx["Outlet_Name"] == outlet_name] if "Outlet_Name" in df_tx.columns else df_tx
                    st.dataframe(outlet_tx, use_container_width=True, hide_index=True)
                else:
                    st.info("No transactions logged yet.")
            except Exception as e:
                st.warning(f"Could not read Transaction_Data.xlsx: {e}")

# =============================================================================
# 5. CONTROLLER LOGIN
# =============================================================================
elif st.session_state.page == "controller_login":
    if st.button("← BACK TO PORTAL"):
        go_to("landing")

    render_header("🔐 CONTROLLER ACCESS LOCK", "Finance Profile (Emp No + Password) or Master Key")

    with st.form("controller_login_form"):
        emp_no = st.text_input("Employee Number", placeholder="Leave blank if using Master Key")
        pwd = st.text_input("Password / Master Key", type="password", placeholder="Enter password or Master Key")
        submitted = st.form_submit_button("UNLOCK DASHBOARD →")

        if submitted:
            ok, msg_or_user = verify_controller_access(emp_no, pwd)
            if ok:
                st.session_state.user_info = {"display": msg_or_user, "role": "Controller"}
                go_to("controller_dashboard")
            else:
                st.error(msg_or_user)

# =============================================================================
# 6. CONTROLLER DASHBOARD
# =============================================================================
elif st.session_state.page == "controller_dashboard":
    if st.button("← LOGOUT TO PORTAL"):
        st.session_state.user_info = None
        go_to("landing")

    user_disp = (st.session_state.user_info or {}).get("display", "Cost Controller")
    st.markdown(f'<div class="badge-user" style="border-color:#ffb703;color:#ffb703;">🛡️ {user_disp}</div>', unsafe_allow_html=True)
    render_header("COST & RISK CONTROLLER", "Master Setup, Stock Control & Audit Modules")

    modules = [
        "01. User Profile Management",
        "02. Product Code Creation",
        "03. Master Product File Upload",
        "04. Monthly Open Stock Update",
        "05. Financial Period Change",
        "06. Bartender Performance Management",
        "07. Inventory Value & Trend Report",
        "08. Beverage Turnover & Residence Report",
        "09. Slow & Non-Moving Stock Report",
        "10. Dynamic Par Stock (Coming Soon)",
    ]

    cols = st.columns(2)
    for idx, mod in enumerate(modules):
        with cols[idx % 2]:
            st.button(f"🛡️ {mod}", key=f"ctrl_{idx}")

    st.divider()
    st.subheader("📦 Quick Master Data Check")
    if os.path.exists(MASTER_FILE):
        try:
            df_out = pd.read_excel(MASTER_FILE, sheet_name="Outlets")
            st.dataframe(df_out, use_container_width=True, hide_index=True)
        except Exception as e:
            st.warning(str(e))