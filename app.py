from google import genai
from google.genai import types
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
import json
import base64
import time
import html
import os
import re
import io
import uuid
import smtplib
import random
from email.message import EmailMessage
from io import BytesIO
from datetime import date, datetime
from num2words import num2words
import openpyxl
import pdfplumber
from PIL import Image
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit

st.set_page_config(page_title="Shiva Group ERP | Smart Mill Management", page_icon="🌾", layout="wide", initial_sidebar_state="collapsed")

# --- EMAIL OTP HELPER (ONLY FOR VIVEK SHARMA) ---
def send_login_otp(to_email, otp_code):
    sender = st.secrets.get("OTP_SENDER_EMAIL", "viveksharmavs124@gmail.com")
    app_pwd = st.secrets["OTP_SENDER_PASSWORD"].replace(" ", "").strip()
    msg = EmailMessage()
    msg.set_content(
        f"Aapka Shiva Group ERP login OTP hai: {otp_code}\n\n"
        "Yeh OTP 5 minute tak valid hai. Agar aapne login nahi kiya, toh apna password turant change karein."
    )
    msg["Subject"] = "Shiva Group ERP - Vivek Sharma Login OTP"
    msg["From"] = sender
    msg["To"] = to_email
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(sender, app_pwd)
        server.send_message(msg)

# --- CLEAN UNIFIED CSS (MOBILE-APP FRAME, NO DUPLICATES, NO HANG) ---
st.markdown("""
    <style>
    #MainMenu {visibility: hidden !important;}
    footer, [data-testid="stBottom"] {display: none !important; visibility: hidden !important;}
    .stDeployButton, div[class*="viewerBadge"] {display: none !important; visibility: hidden !important;}
    [data-testid="stToolbar"] {display: none !important;}
    header {background: transparent !important;}
    div[data-baseweb="select"] input {
        pointer-events: none !important;
        caret-color: transparent !important;
        user-select: none !important;
    }

    /* Clean light app background matching Miller app */
    .stApp, [data-testid="stAppViewContainer"], .main {
        background-color: #f4f7f6 !important;
        color: #111827 !important;
    }

    /* Unified 430px Mobile Frame on Phone & Laptop */
    .block-container {
        padding-top: 14px !important;
        padding-bottom: 95px !important;
        max-width: 430px !important;
        margin: 0 auto !important;
    }

    /* Left Sidebar Open Button (☰) Clearly Visible */
    button[data-testid="stSidebarCollapseButton"],
    button[data-testid="collapsedControl"],
    [data-testid="stSidebarCollapsedControl"] {
        position: fixed !important;
        top: 14px !important;
        left: 12px !important;
        z-index: 9999999 !important;
        background: #007958 !important;
        color: #ffffff !important;
        border-radius: 10px !important;
        width: 40px !important;
        height: 40px !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        box-shadow: 0 4px 12px rgba(0, 121, 88, 0.35) !important;
        visibility: visible !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebarCollapsedControl"] svg {
        fill: #ffffff !important;
        stroke: #ffffff !important;
    }

    /* Left Sidebar Drawer */
    section[data-testid="stSidebar"] {
        width: 32vw !important;
        min-width: 245px !important;
        max-width: 320px !important;
        background: #ffffff !important;
        border-right: 2px solid #007958 !important;
        box-shadow: 4px 0 20px rgba(0,0,0,0.14) !important;
    }

    /* Emerald Top Header Card */
    .miller-header {
        background: #007958;
        color: #ffffff;
        padding: 14px 16px;
        border-radius: 16px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 14px;
        box-shadow: 0 4px 14px rgba(0, 121, 88, 0.25);
    }
    .miller-header-left {
        display: flex;
        align-items: center;
        gap: 12px;
    }
    .miller-icon-box {
        background: rgba(255,255,255,0.18);
        width: 42px;
        height: 42px;
        border-radius: 12px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 20px;
    }
    .miller-title { font-size: 19px; font-weight: 800; line-height: 1.15; margin: 0; color: #ffffff; }
    .miller-sub { font-size: 12px; opacity: 0.9; margin-top: 2px; color: #e6f4ef; }

    /* Season Banner */
    .season-banner {
        background: linear-gradient(135deg, #02543e 0%, #007958 100%);
        color: #ffffff;
        padding: 16px;
        border-radius: 16px;
        display: flex;
        align-items: center;
        gap: 14px;
        margin-bottom: 16px;
        box-shadow: 0 6px 18px rgba(2, 84, 62, 0.22);
    }

    /* Overview Card & 2x2 Grid */
    .overview-card {
        background: #ffffff;
        border: 1px solid #e5ece9;
        border-radius: 18px;
        padding: 16px;
        margin-bottom: 14px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.03);
    }
    .ov-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; }
    .ov-head-left { display: flex; align-items: center; gap: 10px; }
    .ov-icon {
        background: #e6f4ef;
        color: #007958;
        width: 38px;
        height: 38px;
        border-radius: 10px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 18px;
    }
    .ov-title { font-size: 16px; font-weight: 800; color: #111827; margin: 0; }
    .ov-sub { font-size: 12px; color: #6b7280; margin: 0; }
    .grid-2x2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .stat-box {
        background: #f8faf9;
        border: 1px solid #e8efec;
        border-radius: 12px;
        padding: 12px;
    }
    .stat-lbl {
        font-size: 10px;
        font-weight: 700;
        color: #6b7280;
        text-transform: uppercase;
        letter-spacing: 0.4px;
        margin-bottom: 4px;
    }
    .stat-val { font-size: 18px; font-weight: 800; color: #007958; }
    .stat-val-dark { font-size: 18px; font-weight: 800; color: #111827; }
    .stat-val-amber { font-size: 18px; font-weight: 800; color: #d97706; }

    /* Force Light Mode Buttons (Phone Dark Mode Override) */
    .stApp button,
    div[data-testid="stButton"] button {
        background-color: #ffffff !important;
        color: #111827 !important;
        border: 1.5px solid #e2e8f0 !important;
        border-radius: 14px !important;
        font-weight: 700 !important;
    }
    .stApp button[kind="primary"],
    div[data-testid="stButton"] button[kind="primary"],
    [data-testid="stForm"] button,
    [data-testid="stForm"] button[type="submit"] {
        background-color: #007958 !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 12px !important;
        font-weight: 700 !important;
    }

/* --- 1. 2x2 Square Cards on Mobile (ONLY inside Services Grid) --- */
    @media (max-width: 640px) {
        div[data-testid="stHorizontalBlock"]:has(#srv-grid-anchor) {
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            gap: 10px !important;
        }
        div[data-testid="stHorizontalBlock"]:has(#srv-grid-anchor) > div[data-testid="stColumn"] {
            flex: 1 1 50% !important;
            width: 50% !important;
            min-width: 0 !important;
        }
    }
    div[data-testid="stHorizontalBlock"]:has(#srv-grid-anchor) button {
        height: 105px !important;
        display: flex !important;
        flex-direction: column !important;
        align-items: center !important;
        justify-content: center !important;
        white-space: normal !important;
        line-height: 1.25 !important;
        font-size: 13px !important;
        border-radius: 16px !important;
        box-shadow: 0 2px 8px rgba(0,0,0,0.04) !important;
    }

    /* --- 2. Bottom Bar Safe Padding (Avoid Pink Crown Overlap on Right) --- */
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) {
        padding-right: 115px !important;
        padding-left: 6px !important;
        background: #ffffff !important;
        border-top: 1px solid #e5e7eb !important;
        box-shadow: 0 -4px 12px rgba(0,0,0,0.05) !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) button {
        font-size: 11px !important;
        padding: 0 2px !important;
        height: 42px !important;
        border-radius: 12px !important;
    }

    /* --- 3. Left ☰ Sidebar Button Force Visible --- */
    header[data-testid="stHeader"] {
        background: transparent !important;
        display: block !important;
        visibility: visible !important;
        z-index: 999998 !important;
    }
    [data-testid="stSidebarCollapsedControl"] {
        position: fixed !important;
        top: 16px !important;
        left: 10px !important;
        z-index: 9999999 !important;
        display: flex !important;
        visibility: visible !important;
        opacity: 1 !important;
    }
    header[data-testid="stHeader"] button,
    [data-testid="stSidebarCollapsedControl"] button {
        visibility: visible !important;
        opacity: 1 !important;
        background: #007958 !important;
        color: #ffffff !important;
        border-radius: 8px !important;
        margin: 6px !important;
    }
    header[data-testid="stHeader"] svg,
    [data-testid="stSidebarCollapsedControl"] svg {
        fill: #ffffff !important;
        stroke: #ffffff !important;
    }
    /* Fixed Bottom Navigation Bar — Clean & Centered (430px) */
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) {
        position: fixed !important;
        bottom: 0 !important;
        left: 0 !important;
        right: 0 !important;
        width: 100% !important;
        max-width: 430px !important;
        margin: 0 auto !important;
        background: #ffffff !important;
        border-top: 1px solid #e5e7eb !important;
        padding: 8px 10px 14px 10px !important;
        box-shadow: 0 -4px 14px rgba(0, 0, 0, 0.06) !important;
        z-index: 999990 !important;
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        justify-content: space-between !important;
        gap: 6px !important;
        border-radius: 16px 16px 0 0 !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) > div[data-testid="stColumn"] {
        flex: 1 1 33.33% !important;
        width: 33.33% !important;
        min-width: 0 !important;
        padding: 0 !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) button {
        height: 44px !important;
        padding: 0 4px !important;
        font-size: 13px !important;
        border-radius: 12px !important;
        white-space: nowrap !important;
        border: none !important;
        box-shadow: none !important;
    }
    </style>
""", unsafe_allow_html=True)

# --- MOBILE KEYBOARD BLOCKER (ONLY FOR SELECTBOX / DROPDOWNS) ---
components.html("""
<script>
(function() {
    const doc = window.parent.document;

    function lockOne(inp) {
        if (!inp || inp.dataset.kbLocked === "1") return;
        inp.dataset.kbLocked = "1";
        inp.setAttribute("readonly", "readonly");
        inp.setAttribute("inputmode", "none");
        inp.setAttribute("autocomplete", "off");
        inp.setAttribute("tabindex", "-1");
        inp.style.caretColor = "transparent";
        inp.style.pointerEvents = "none";

        inp.addEventListener("focus", function(e) {
            this.setAttribute("readonly", "readonly");
            this.setAttribute("inputmode", "none");
            this.blur();
        }, true);
    }

    function lockAllDropdowns() {
        doc.querySelectorAll('div[data-baseweb="select"] input, div[data-testid="stSelectbox"] input').forEach(lockOne);
    }

    lockAllDropdowns();
    setInterval(lockAllDropdowns, 600);
    new MutationObserver(lockAllDropdowns).observe(doc.body, { childList: true, subtree: true });

    doc.addEventListener("touchstart", function(e) {
        if (e.target.closest('div[data-baseweb="select"], div[data-testid="stSelectbox"]')) {
            const active = doc.activeElement;
            if (active && active.tagName === "INPUT" && active.closest('div[data-baseweb="select"]')) {
                active.blur();
            }
        }
    }, { passive: true, capture: true });
})();
</script>
""", height=0, width=0)

SHEET_API_URL = "https://script.google.com/macros/s/AKfycbzacdy75-J8n2hvu-U5Lx3PgxO1WhbsAbouhqRLc_q-rQeQpwUNP_8zHtIbYxbyVwGy/exec"

USERS = {
    "Birbal Sharma (Owner)": ("birbal2026", "owner"),
    "Vivek Sharma (Owner)": ("Kyubtau@1067", "owner"),
    "Rajesh (Accountant)": ("rajesh2026", "accountant"),
    "Anil (Accountant)": ("anil2026", "accountant"),
    "Pardeep (Munim)": ("9797", "munim"),
    "Ravi (Munim)": ("ravi2026", "munim"),
    "Labour / Contractor": ("labour2026", "labour"),
    "Attendance": ("attendancedone", "attendance")
}

FIRMS = {
    "SHIVA ENTERPRISES": {
        "code": "SE", "prefix": "SE/2026-27/", "addr": "Ladwa Road, Village. Sirsma, Distt. Kurukshetra",
        "tax_id": "GSTIN:- 06ARCPS1616F2Z1", "pan": "ARCPS1616F",
        "email": "birbalsharmabs456@gmail.com", "mob": "94160-35837",
        "bank": "Bank: PUNJAB NATIONAL BANK, THANESAR",
        "ac": "A/C No. 0873008710003326", "ifsc": "IFSC Code:- PUNB0087300",
        "from": "Ladwa Road Village, Sirsma", "sign": "For SHIVA ENTERPRISES"
    },
    "SHIVA AGRO": {
        "code": "SA", "prefix": "SA/2026-27/", "addr": "Anaj Mandi, Lukhi (Kurukshetra)",
        "tax_id": "PAN: MYAPS4685M", "pan": "MYAPS4685M",
        "email": "birbalsharmabs456@gmail.com", "mob": "70157-39095, 94160-35837",
        "bank": "Bank: UNION BANK OF INDIA",
        "ac": "A/C No. 386201010075803", "ifsc": "IFSC Code:- UBIN0538621",
        "from": "Anaj Mandi Lukhi", "sign": "For SHIVA AGRO"
    },
    "RADHEY AGRO INDUSTRIES": {
        "code": "RAI", "prefix": "RAI/2026-27/", "addr": "Ladwa Road Vill. Mathana, Distt Kurukshetra",
        "tax_id": "PAN:- AQPPS9253C", "pan": "AQPPS9253C",
        "email": "birbalsharmabs456@gmail.com", "mob": "70157-39095, 94160-35837",
        "bank": "Bank: PUNJAB NATIONAL BANK, THANESAR",
        "ac": "A/C No. 0873008710004033", "ifsc": "IFSC Code:- PUNB0087300",
        "from": "Ladwa Road MATHANA", "sign": "For Radhey Agro Industries"
    }
}

LABOUR_RATES = {
    "Jeeri Ladai / जीरी लदाई": {"Katta (कट्टा)": 3.00, "Bori (बोरी)": 3.70},
    "Jeeri Utrai / जीरी उतराई": {"Katta (कट्टा)": 3.00, "Bori (बोरी)": 3.70},
    "Paddy Cup, Dhang, Silai, Dara, Bharai etc. / जीरी कप, ढांग, सिलाई, दरा, भराई": {"Katta (कट्टा)": 10.50, "Bori (बोरी)": 12.00},
    "Chawal Ladai / चावल लदाई": {"Standard": 3.70},
    "Chawal Utrai / चावल उतराई": {"Standard": 3.70},
    "Polish Silai + Ladai / पॉलिश सिलाई + लदाई": {"Standard": 4.50},
    "Chawal Bharai, Silai, Dhang / चावल भराई, सिलाई, ढांग": {"Standard": 6.80},
    "Ganth Utrai (Unloading) / गांठ उतराई": {"Standard": 60.00},
    "Ganth Loading / गांठ लदाई": {"Standard": 60.00},
    "Chawal Dara / चावल दरा": {"Standard": 3.70},
    "Chawal Govt. Complete / चावल Govt. Complete": {"Standard": 8.80},
    "Crate Loading / कैरेट लदाई": {"Standard": 5.00},
    "Crate Unloading / कैरेट उतराई": {"Standard": 5.00},
    "Fak Bharai, Silai, Stack / फक भराई, सिलाई, स्टैक": {"Standard": 7.00},
    "Bundle Ladai / बंडल लदाई": {"Standard": 3.00},
    "Bundle Utrai / बंडल उतराई": {"Standard": 3.00},
    "Chawal Katta Packing 25kg (Bharai, Tulai, Cup, Ladai)": {"25kg Katta": 5.50}
}

# --- STRICT SINGLE-DEVICE SESSION LOCK + MASTER PASSWORD + COOLDOWN ---
MASTER_BYPASS_PWD = "SHIVA_MASTER_2026"
SESSION_TIMEOUT_SECONDS = 300
RELOGIN_COOLDOWN_SECONDS = 60

@st.cache_resource
def get_active_sessions():
    return {}

@st.cache_resource
def get_blocked_users():
    return set()

@st.cache_resource
def get_logout_cooldowns():
    return {}

if "session_token" not in st.session_state:
    st.session_state.session_token = str(uuid.uuid4())

if "user" not in st.session_state:
    st.session_state.user = None
    st.session_state.role = None
    _qp_u = st.query_params.get("u")
    _qp_t = st.query_params.get("t")
    if _qp_u and _qp_t and get_active_sessions().get(_qp_u) == _qp_t:
        st.session_state.session_token = _qp_t
        st.session_state.user = _qp_u
        st.session_state.role = USERS.get(_qp_u, ("", ""))[1]
        st.session_state.last_activity = time.time()

if "nav_tab" not in st.session_state:
    st.session_state.nav_tab = "Home"

if "active_firm" not in st.session_state:
    st.session_state.active_firm = list(FIRMS.keys())[0]

if not st.session_state.user:
    st.markdown("""
        <style>
        .stApp, [data-testid="stAppViewContainer"], .main {
            background: linear-gradient(135deg, #d1fae5 0%, #fef3c7 100%) !important;
        }
        [data-testid="stForm"] {
            width: 100% !important;
            background-color: #ffffff !important;
            border-radius: 18px !important;
            padding: 22px 20px !important;
            border: none !important;
            box-shadow: 0 14px 35px rgba(0,0,0,0.18) !important;
        }
        [data-testid="stForm"] label, [data-testid="stForm"] p, [data-testid="stForm"] span {
            color: #111827 !important;
            font-weight: 600 !important;
        }
        [data-testid="stForm"] input, [data-testid="stForm"] div[data-baseweb="select"] > div {
            background-color: #f3f4f6 !important;
            color: #111827 !important;
            border: 1px solid #d1d5db !important;
            border-radius: 10px !important;
        }
        div[data-baseweb="select"] svg { fill: #111827 !important; }
        [data-testid="stExpander"] {
            background-color: #ffffff !important;
            border-radius: 14px !important;
            border: none !important;
            box-shadow: 0 6px 20px rgba(0,0,0,0.12) !important;
        }
        [data-testid="stExpander"] summary, [data-testid="stExpander"] p, [data-testid="stExpander"] li {
            color: #111827 !important;
            font-weight: 500 !important;
        }
        </style>
    """, unsafe_allow_html=True)

    @st.cache_data
    def get_bg_base64(image_file):
        with open(image_file, "rb") as f:
            return base64.b64encode(f.read()).decode()

    try:
        _encoded = get_bg_base64("paddy_bg.jpg")
        st.markdown(
            f"""
            <style>
            [data-testid="stAppViewContainer"], .stApp {{
                background: linear-gradient(rgba(0, 0, 0, 0.40), rgba(0, 0, 0, 0.40)),
                            url("data:image/jpeg;base64,{_encoded}") !important;
                background-size: cover !important;
                background-position: center !important;
                background-attachment: fixed !important;
            }}
            [data-testid="stHeader"] {{ background: transparent !important; }}
            </style>
            """,
            unsafe_allow_html=True
        )
    except FileNotFoundError:
        pass

    st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)
    st.markdown("<h1 style='text-align: center; color: #ffffff; font-weight: 800; text-shadow: 0 2px 6px rgba(0,0,0,0.6);'>🌾 Shiva Group ERP</h1>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #f3f4f6; font-weight: 600; text-shadow: 0 1px 4px rgba(0,0,0,0.6);'>Smart Billing, Stock & Labour Management System</p>", unsafe_allow_html=True)

    col_l1, col_l2, col_l3 = st.columns([0.01, 10, 0.01])
    with col_l2:
        with st.form("login_form"):
            sel_user = st.selectbox("Select User / उपयोगकर्ता चुनें", list(USERS.keys()))
            pwd = st.text_input("Password (Press Enter to Login)", type="password")
            if st.form_submit_button("Sign In / प्रवेश करें", use_container_width=True, type="primary"):
                correct_pwd, role = USERS[sel_user]
                sessions = get_active_sessions()
                blocked = get_blocked_users()
                cooldowns = get_logout_cooldowns()

                if pwd == MASTER_BYPASS_PWD:
                    if sel_user == "Vivek Sharma (Owner)":
                        otp = str(random.randint(100000, 999999))
                        receiver = st.secrets.get("OTP_RECEIVER_EMAIL", "viveksharma61270@gmail.com")
                        try:
                            send_login_otp(receiver, otp)
                            st.session_state.pending_otp = otp
                            st.session_state.pending_otp_time = time.time()
                            st.session_state.pending_user = sel_user
                            st.session_state.pending_role = role
                            st.session_state.pending_bypass = True
                            st.success(f"📧 Master Bypass OTP `{receiver}` par bhej diya gaya hai! Neeche enter karein.")
                        except Exception as e:
                            st.error(f"OTP bhejne mein dikkat aayi: {e}")
                    else:
                        sessions[sel_user] = st.session_state.session_token
                        blocked.discard(sel_user)
                        cooldowns.pop(sel_user, None)
                        st.session_state.user = sel_user
                        st.session_state.role = role
                        st.session_state.last_activity = time.time()
                        st.session_state.nav_tab = "Home"
                        st.query_params["u"] = sel_user
                        st.query_params["t"] = st.session_state.session_token
                        st.rerun()
                elif pwd == correct_pwd:
                    if sel_user in blocked:
                        st.error(f"🔒 '{sel_user}' Owner dwara lock kiya gaya hai. Login allowed nahi hai!")
                    elif (sel_user in cooldowns) and (time.time() < cooldowns[sel_user]):
                        wait_s = int(cooldowns[sel_user] - time.time()) + 1
                        st.warning(f"⏳ '{sel_user}' abhi logout hua hai. Kripya **{wait_s} second** baad login karein.")
                    elif (sel_user in sessions) and (sessions[sel_user] != st.session_state.session_token):
                        st.error(f"⛔ '{sel_user}' abhi kisi aur device par login hai! Jab tak wahan se Logout na ho, login nahi ho sakta.")
                    elif sel_user == "Vivek Sharma (Owner)":
                        otp = str(random.randint(100000, 999999))
                        receiver = st.secrets.get("OTP_RECEIVER_EMAIL", "viveksharma61270@gmail.com")
                        try:
                            send_login_otp(receiver, otp)
                            st.session_state.pending_otp = otp
                            st.session_state.pending_otp_time = time.time()
                            st.session_state.pending_user = sel_user
                            st.session_state.pending_role = role
                            st.success(f"📧 OTP `{receiver}` par bhej diya gaya hai! Neeche enter karein.")
                        except Exception as e:
                            st.error(f"OTP bhejne mein dikkat aayi: {e}")
                    else:
                        sessions[sel_user] = st.session_state.session_token
                        st.session_state.user = sel_user
                        st.session_state.role = role
                        st.session_state.last_activity = time.time()
                        st.session_state.nav_tab = "Home"
                        st.query_params["u"] = sel_user
                        st.query_params["t"] = st.session_state.session_token
                        st.rerun()
                else:
                    st.error("Invalid Password!")

        if st.session_state.get("pending_otp"):
            with st.form("otp_verify_form"):
                entered_otp = st.text_input("Enter 6-digit Email OTP", max_chars=6)
                if st.form_submit_button("✅ Verify OTP & Login", use_container_width=True, type="primary"):
                    if time.time() - st.session_state.get("pending_otp_time", 0) > 300:
                        st.error("⏱️ OTP expire ho gaya! Dobara Sign In karein.")
                        st.session_state.pending_otp = None
                    elif entered_otp.strip() == st.session_state.pending_otp:
                        sessions = get_active_sessions()
                        u = st.session_state.pending_user
                        sessions[u] = st.session_state.session_token
                        get_logout_cooldowns().pop(u, None)
                        st.session_state.user = u
                        st.session_state.role = st.session_state.pending_role
                        st.session_state.last_activity = time.time()
                        st.session_state.nav_tab = "Home"
                        st.session_state.pending_otp = None
                        st.query_params["u"] = u
                        st.query_params["t"] = st.session_state.session_token
                        st.rerun()
                    else:
                        st.error("❌ Galat OTP! Dobara check karein.")

        with st.expander("📱 Install Mobile App (Android / iPhone)"):
            st.markdown("""
* **Android (Chrome):** Upar **3 dots (⋮)** dabayein → **Add to Home screen / Install app** par click karein.
* **iPhone (Safari):** Neeche **Share icon (⬆️)** dabayein → **Add to Home Screen** par click karein.
""")
    st.stop()

# --- KICK-OUT PROTECTION + 5-MINUTE AUTO-LOGOUT ---
_sessions = get_active_sessions()
_blocked = get_blocked_users()
_cooldowns = get_logout_cooldowns()

if (st.session_state.user in _blocked) or (_sessions.get(st.session_state.user) != st.session_state.session_token):
    st.session_state.user = None
    st.query_params.clear()
    st.warning("⚠️ Aapka session Owner dwara band/override kar diya gaya hai. Kripya dobara login karein.")
    st.stop()

if "last_activity" in st.session_state:
    if (time.time() - st.session_state.last_activity) > SESSION_TIMEOUT_SECONDS:
        _cooldowns[st.session_state.user] = time.time() + RELOGIN_COOLDOWN_SECONDS
        _sessions.pop(st.session_state.user, None)
        st.session_state.user = None
        st.query_params.clear()
        st.warning("⏱️ 5 minute tak koi activity na hone ke kaaran aap auto-logout ho gaye hain. 1 minute baad login karein.")
        st.stop()
st.session_state.last_activity = time.time()

# --- Gemini-Style Clean Floating AI Assistant (Bottom bar ke upar) ---
st.markdown(
    """
    <style>
    div[data-testid="stPopover"] {
        position: fixed !important;
        bottom: 76px !important;
        right: 16px !important;
        left: auto !important;
        width: auto !important;
        z-index: 999995 !important;
    }
    div[data-testid="stPopover"] > button {
        width: 52px !important;
        height: 52px !important;
        min-width: 52px !important;
        max-width: 52px !important;
        border-radius: 50% !important;
        padding: 0 !important;
        background: linear-gradient(135deg, #065f46 0%, #10b981 100%) !important;
        color: #ffffff !important;
        font-size: 22px !important;
        box-shadow: 0 8px 24px rgba(6, 95, 70, 0.45) !important;
        border: 2.5px solid #ffffff !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
    }
    div[data-testid="stPopover"] button svg { display: none !important; }
    div[data-testid="stPopover"] button[aria-expanded="true"] {
        background: linear-gradient(135deg, #dc2626 0%, #ef4444 100%) !important;
        box-shadow: 0 8px 24px rgba(220, 38, 38, 0.45) !important;
        font-size: 0 !important;
    }
    div[data-testid="stPopover"] button[aria-expanded="true"]::after {
        content: "✖" !important;
        font-size: 20px !important;
        color: #ffffff !important;
        font-weight: 700 !important;
    }
    div[data-testid="stPopover"] button[aria-expanded="true"] * { display: none !important; }
    div[data-testid="stPopoverBody"] {
        width: min(360px, 92vw) !important;
        max-height: 75vh !important;
        overflow-y: auto !important;
        border-radius: 20px !important;
        padding: 10px 12px !important;
        box-shadow: 0 16px 40px rgba(0, 0, 0, 0.28) !important;
        border: 1px solid #d1d5db !important;
        background: #ffffff !important;
        color: #1e293b !important;
    }
    div[data-testid="stPopoverBody"] label, div[data-testid="stPopoverBody"] p { color: #1e293b !important; }
    div[data-testid="stPopoverBody"] div[data-testid="stChatInput"] {
        border-radius: 24px !important;
        border: 1px solid #cbd5e1 !important;
        background: #f8fafc !important;
    }
    </style>
    """,
    unsafe_allow_html=True
)

if "ai_chat" not in st.session_state:
    st.session_state.ai_chat = []
if "ai_last_active" not in st.session_state:
    st.session_state.ai_last_active = time.time()
if "ai_reminder_sent" not in st.session_state:
    st.session_state.ai_reminder_sent = False
if "ai_chat_ended" not in st.session_state:
    st.session_state.ai_chat_ended = False

def ask_erp_ai(question_text):
    if not question_text or not question_text.strip():
        return
    st.session_state.ai_last_active = time.time()
    st.session_state.ai_reminder_sent = False
    st.session_state.ai_chat_ended = False
    st.session_state.ai_chat.append({"role": "user", "content": question_text})
    try:
        client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
        system_info = """
        Aap Shiva Group RiceMill ERP ke AI Help Assistant hain.
        Simple Hindi ya Hinglish mein chhote, clear jawab dein.
        """
        response = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=f"{system_info}\n\nUser Question: {question_text}"
        )
        reply = response.text
    except Exception as e:
        reply = f"AI se connect karne mein dikkat aayi: {e}"
    st.session_state.ai_chat.append({"role": "assistant", "content": reply})

@st.fragment(run_every=15)
def ai_chat_timer_view():
    if st.session_state.ai_chat and not st.session_state.ai_chat_ended:
        idle = time.time() - st.session_state.ai_last_active
        if idle >= 180:
            st.session_state.ai_chat.append({
                "role": "assistant",
                "content": "⏱️ Koi jawab na milne par yeh chat end ho gayi hai. Naya sawaal poochhne ke liye message bhejein."
            })
            st.session_state.ai_chat_ended = True
        elif idle >= 120 and not st.session_state.ai_reminder_sent:
            st.session_state.ai_chat.append({
                "role": "assistant",
                "content": "👋 Kya aapko aur koi madad chahiye? 1 minute mein reply na milne par chat band ho jayegi."
            })
            st.session_state.ai_reminder_sent = True

    chat_box = st.container(height=240, border=False)
    with chat_box:
        if not st.session_state.ai_chat:
            st.markdown(
                """
                <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:14px 14px 14px 4px; padding:10px 13px; margin:4px 0; font-size:13px; color:#1e293b; line-height:1.45;">
                    <b>Namaste! 🙏</b><br>
                    RiceMill ERP use karne ya entry karne mein koi bhi madad yahan Hindi ya English mein poochein.
                </div>
                """,
                unsafe_allow_html=True
            )
        for msg in st.session_state.ai_chat:
            safe_text = html.escape(msg["content"]).replace("\n", "<br>")
            if msg["role"] == "user":
                st.markdown(
                    f"""
                    <div style="display:flex; justify-content:flex-end; margin:6px 0;">
                        <div style="background:linear-gradient(135deg,#065f46,#059669); color:#ffffff; border-radius:14px 14px 4px 14px; padding:8px 12px; max-width:85%; font-size:13px; line-height:1.4;">
                            {safe_text}
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True
                )
            else:
                st.markdown(
                    f"""
                    <div style="display:flex; justify-content:flex-start; margin:6px 0;">
                        <div style="background:#f1f5f9; color:#1e293b; border:1px solid #e2e8f0; border-radius:14px 14px 14px 4px; padding:8px 12px; max-width:88%; font-size:13px; line-height:1.45;">
                            {safe_text}
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True
                )

with st.popover("💬", help="AI Help Assistant"):
    st.markdown(
        """
        <div style="padding:2px 4px;">
            <div style="font-size:15px; font-weight:700; color:#064e3b; line-height:1.2;">🌾 RiceMill AI Help</div>
            <div style="font-size:11px; color:#10b981; margin-top:1px;">● Online • Hindi / English</div>
        </div>
        """,
        unsafe_allow_html=True
    )
    st.markdown("<hr style='margin:6px 0 8px 0; border:none; border-top:1px solid #e2e8f0;'>", unsafe_allow_html=True)
    ai_chat_timer_view()
    user_input = st.chat_input("Ask RiceMill AI...", key="ai_chat_input", accept_audio=True)
    if user_input:
        if getattr(user_input, "audio", None) is not None:
            audio_bytes = user_input.audio.read()
            if audio_bytes:
                st.session_state.ai_last_active = time.time()
                st.session_state.ai_reminder_sent = False
                st.session_state.ai_chat_ended = False
                st.session_state.ai_chat.append({"role": "user", "content": "🎤 [Voice Message]"})
                try:
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    response = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=[
                            "Aap Shiva Group RiceMill ERP ke AI Help Assistant hain. Is voice message ka jawab simple Hindi ya Hinglish mein chhota aur clear dein.",
                            types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav")
                        ]
                    )
                    reply = response.text
                except Exception as e:
                    reply = f"Voice samajhne mein dikkat aayi: {e}"
                st.session_state.ai_chat.append({"role": "assistant", "content": reply})
                st.rerun()
        elif getattr(user_input, "text", None):
            ask_erp_ai(user_input.text)
            st.rerun()
@st.cache_data(ttl=6000, show_spinner=False)
def load_sheet(sheet_name, firm_filter=None):
    try:
        res = requests.get(SHEET_API_URL, params={"action": "read", "sheet": sheet_name}, timeout=15)
        data = res.json()
        if len(data) > 1:
            df = pd.DataFrame(data[1:], columns=data[0])
            if firm_filter and 'firm' in df.columns:
                return df[df['firm'] == firm_filter].reset_index(drop=True)
            return df
    except Exception:
        pass
    return pd.DataFrame()

# --- OFFLINE QUEUE & AUTO-SYNC SYSTEM ---
if "offline_queue" not in st.session_state:
    st.session_state.offline_queue = []

def sync_offline_queue():
    if not st.session_state.offline_queue:
        return
    remaining = []
    synced_count = 0
    for item in st.session_state.offline_queue:
        try:
            res = requests.get(
                SHEET_API_URL,
                params={"action": "append", "sheet": item["sheet"], "row": json.dumps(item["row"])},
                timeout=8
            )
            if res.status_code == 200:
                synced_count += 1
            else:
                remaining.append(item)
        except Exception:
            remaining.append(item)
    st.session_state.offline_queue = remaining
    if synced_count > 0:
        st.cache_data.clear()
        st.toast(f"✅ Internet wapis aa gaya! {synced_count} offline entries auto-upload ho gayi.", icon="☁️")

def append_sheet(sheet_name, row_list):
    sync_offline_queue()
    try:
        res = requests.get(
            SHEET_API_URL,
            params={"action": "append", "sheet": sheet_name, "row": json.dumps(row_list)},
            timeout=10
        )
        if res.status_code == 200:
            st.cache_data.clear()
            return True
        else:
            raise Exception("Server busy")
    except Exception:
        st.session_state.offline_queue.append({"sheet": sheet_name, "row": row_list})
        st.warning("📡 Internet weak/offline hai! Aapki entry safe rakh li gayi hai — network aate hi khud upload ho jayegi.")
        return False

def delete_bill_sheet(sheet_name, inv_no):
    requests.get(SHEET_API_URL, params={"action": "delete_bill", "sheet": sheet_name, "inv_no": inv_no}, timeout=15)
    st.cache_data.clear()

def amount_in_words(num):
    return num2words(int(round(num)), lang='en_IN').capitalize() + " only"

def safe_write(ws, coord, val):
    for m_range in ws.merged_cells.ranges:
        if coord in m_range:
            ws.cell(row=m_range.min_row, column=m_range.min_col, value=val)
            return
    ws[coord] = val

@st.cache_data(show_spinner=False)
def get_template_bytes():
    with open("template.xlsx", "rb") as f:
        return f.read()

def generate_shiva_excel(data, firm_name):
    f = FIRMS[firm_name]
    wb = openpyxl.load_workbook(io.BytesIO(get_template_bytes()))
    ws = wb["BILL"] if "BILL" in wb.sheetnames else wb.active
    safe_write(ws, 'B2', firm_name)
    safe_write(ws, 'B3', f['addr'])
    safe_write(ws, 'G6', f['tax_id'])
    safe_write(ws, 'H13', f['bank'])
    safe_write(ws, 'H14', f['ac'])
    safe_write(ws, 'H15', f['ifsc'])
    safe_write(ws, 'C17', f['from'])
    safe_write(ws, 'J45', f['sign'])

    safe_write(ws, 'C9', data['party_name'])
    addr_lines = [line.strip() for line in str(data['address']).split('\n') if line.strip()]
    safe_write(ws, 'C10', addr_lines[0] if len(addr_lines) > 0 else "")
    safe_write(ws, 'C11', addr_lines[1] if len(addr_lines) > 1 else "")
    safe_write(ws, 'C12', addr_lines[2] if len(addr_lines) > 2 else "")
    safe_write(ws, 'F12', f"State Code  {data['state_code']}")
    safe_write(ws, 'C15', f"GSTIN: {data['gstin']}")
    safe_write(ws, 'D15', "")
    safe_write(ws, 'H10', data['inv_no'])
    safe_write(ws, 'I10', "")
    safe_write(ws, 'J10', data['inv_date'])
    safe_write(ws, 'L10', data['mode'])
    safe_write(ws, 'G17', data['station_to'])
    safe_write(ws, 'B19', data['truck_no'])
    safe_write(ws, 'L19', data['inv_date'])
    clean_part = str(data['particulars']).replace("(Non-Branded Rice)", "").strip()
    safe_write(ws, 'C22', clean_part)
    safe_write(ws, 'C23', "Non- Branded Rice")
    safe_write(ws, 'G22', data['bags'])
    safe_write(ws, 'I22', data['weight'])
    safe_write(ws, 'J22', data['rate'])
    safe_write(ws, 'K22', data['sub_total'])
    safe_write(ws, 'K38', data['sub_total'])
    safe_write(ws, 'K39', data['sgst'] if data['sgst'] > 0 else "-")
    safe_write(ws, 'K40', data['cgst'] if data['cgst'] > 0 else "-")
    safe_write(ws, 'K41', data['igst'] if data['igst'] > 0 else "-")
    safe_write(ws, 'K42', "-")
    safe_write(ws, 'K43', data['grand_total'])
    safe_write(ws, 'C44', data['words'])
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

active_firm = st.session_state.active_firm
f_code = FIRMS[active_firm]["code"]
role = st.session_state.role
bills_tab = f"{f_code}_bills"
pay_tab = f"{f_code}_payments"
_u = str(st.session_state.get("user", "")).strip().lower()
_r = str(role).strip().lower()
is_owner = (_r == "owner") or ("birbal" in _u) or ("vivek" in _u)

# ================= LEFT SIDEBAR (☰ FIRM SELECT ONLY) =================
with st.sidebar:
    st.markdown("### 🌾 Shiva Group")
    st.markdown("---")
    cur_idx_sb = list(FIRMS.keys()).index(st.session_state.active_firm)
    sb_firm = st.selectbox("🏢 Select Firm / फर्म चुनें", list(FIRMS.keys()), index=cur_idx_sb, key="sb_firm_sel")
    if sb_firm != st.session_state.active_firm:
        st.session_state.active_firm = sb_firm
        st.rerun()

# Dynamic Header
if st.session_state.nav_tab == "Home":
    _hdr_icon, _hdr_title, _hdr_sub = "🌾", "Shiva Group ERP", f"{active_firm} ({f_code})"
elif st.session_state.nav_tab == "Work":
    _hdr_icon, _hdr_title, _hdr_sub = "📋", "Services", f"{active_firm} ({f_code})"
else:
    _hdr_icon, _hdr_title, _hdr_sub = "⚙️", "Settings", "Manage your preferences and account"

st.markdown(
    f"""
    <div class="miller-header">
        <div class="miller-header-left">
            <div class="miller-icon-box">{_hdr_icon}</div>
            <div>
                <div class="miller-title">{_hdr_title}</div>
                <div class="miller-sub">{html.escape(_hdr_sub)}</div>
            </div>
        </div>
        <div style="font-size:11px; background:rgba(255,255,255,0.18); padding:5px 10px; border-radius:20px; font-weight:700;">
            👤 {html.escape(st.session_state.user.split('(')[0].strip())}
        </div>
    </div>
    """,
    unsafe_allow_html=True
)

# ================= MODULE FUNCTIONS =================
def render_ij_form_portal(firm_name, f_code):
    st.subheader(f"📋 {firm_name} — I-Form / J-Form Register")
    sheet_name = f"{f_code}_ij_form"

    with st.form("ij_form_entry", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        with c1:
            ij_date = st.date_input("Date / तारीख", value=date.today())
            form_type = st.selectbox("Form Type", ["I-Form", "J-Form"])
            form_no = st.text_input("Form No. / नंबर")
        with c2:
            party_name = st.text_input("Party / Farmer / Arhtiya Name")
            mandi = st.text_input("Mandi / मंडी")
            crop = st.text_input("Crop / फसल", value="Paddy")
        with c3:
            bags = st.number_input("Bags / कट्टे", min_value=0, value=0)
            weight_qtl = st.number_input("Weight (Qtl)", min_value=0.0, step=0.1, format="%.2f")
            amount = st.number_input("Amount (₹)", min_value=0.0, step=100.0, format="%.2f")

        remarks = st.text_input("Remarks / विवरण (Optional)")
        if st.form_submit_button("💾 Save I-Form / J-Form", type="primary", use_container_width=True):
            if form_no.strip() and party_name.strip():
                append_sheet(sheet_name, [
                    str(ij_date), form_type, form_no.strip(), party_name.strip().upper(),
                    mandi.strip().upper(), crop.strip(), int(bags), float(weight_qtl),
                    float(amount), remarks.strip(), st.session_state.user
                ])
                st.success(f"✅ {form_type} ({form_no}) saved in `{sheet_name}`!")
                st.rerun()
            else:
                st.warning("⚠️ Form No. aur Party Name zaroori hain!")

    df_ij = load_sheet(sheet_name)
    if not df_ij.empty:
        st.dataframe(df_ij, use_container_width=True)
    else:
        st.info(f"Abhi `{sheet_name}` mein koi entry nahi hai.")

def render_cmr_portal(firm_name, f_code):
    st.subheader(f"🌾 {firm_name} — CMR Account (Custom Milled Rice)")
    sheet_name = f"{f_code}_cmr"

    with st.form("cmr_entry_form", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        with c1:
            cmr_date = st.date_input("Date / तारीख", value=date.today())
            entry_kind = st.selectbox("Type / प्रकार", ["Paddy Allocation", "CMR Rice Delivery (FCI)", "FRK Issued", "Broken / Other"])
            lot_no = st.text_input("Lot / Stack / AC Note No.")
        with c2:
            agency = st.selectbox("Agency", ["HAFED", "FCI", "DFSC", "HSWC", "Other"])
            truck_no = st.text_input("Truck No. / गाड़ी नंबर")
            bags = st.number_input("Bags / कट्टे", min_value=0, value=0)
        with c3:
            weight_qtl = st.number_input("Weight (Qtl)", min_value=0.0, step=0.1, format="%.2f")
            moisture = st.number_input("Moisture %", min_value=0.0, max_value=30.0, value=14.0, step=0.1)
            remarks = st.text_input("Remarks / विवरण")

        if st.form_submit_button("💾 Save CMR Entry", type="primary", use_container_width=True):
            if weight_qtl > 0:
                append_sheet(sheet_name, [
                    str(cmr_date), entry_kind, lot_no.strip(), agency,
                    truck_no.strip().upper(), int(bags), float(weight_qtl),
                    float(moisture), remarks.strip(), st.session_state.user
                ])
                st.success(f"✅ CMR Entry saved in `{sheet_name}`!")
                st.rerun()
            else:
                st.warning("⚠️ Weight (Qtl) 0 se zyada hona chahiye!")

    df_cmr = load_sheet(sheet_name)
    if not df_cmr.empty:
        st.dataframe(df_cmr, use_container_width=True)
    else:
        st.info(f"Abhi `{sheet_name}` mein koi entry nahi hai.")

def render_purchase_portal(firm_name):
    st.subheader(f"🧾 {firm_name} — Purchase Bill Scanner (खरीद बिल)")
    BILL_FOLDER = "purchase_bills"
    os.makedirs(BILL_FOLDER, exist_ok=True)
    if "pur_ai_data" not in st.session_state:
        st.session_state.pur_ai_data = {}
    if "pur_pdf_bytes" not in st.session_state:
        st.session_state.pur_pdf_bytes = None
    if "pur_pdf_name" not in st.session_state:
        st.session_state.pur_pdf_name = ""

    uploaded_bill = st.file_uploader(
        "Purchase Bill / Form-I / Kachi Parchi upload karein (Photo ya PDF)",
        type=["jpg", "jpeg", "png", "pdf"],
        key="purchase_bill_upload"
    )
    if uploaded_bill is not None:
        if st.button("🤖 Auto-Scan, PDF Banayein & AI se Read Karein", type="primary", key="pur_scan_btn"):
            with st.spinner("Bill scan aur AI read ho raha hai..."):
                try:
                    raw_bytes = uploaded_bill.getvalue()
                    mime = uploaded_bill.type or "image/jpeg"
                    if mime == "application/pdf" or uploaded_bill.name.lower().endswith(".pdf"):
                        pdf_bytes = raw_bytes
                    else:
                        img = Image.open(BytesIO(raw_bytes)).convert("RGB")
                        pdf_buf = BytesIO()
                        img.save(pdf_buf, format="PDF", resolution=150.0)
                        pdf_bytes = pdf_buf.getvalue()
                    st.session_state.pur_pdf_bytes = pdf_bytes
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    prompt = """
                    Aap ek Indian Rice Mill ke expert Accountant / Munim hain.
                    Is purchase bill ko dhyan se padho. Sirf valid JSON return karo:
                    {"bill_date":"","bill_no":"","supplier_name":"","supplier_gstin":"","item":"","bags":"","weight_qtl":"","rate":"","taxable_amount":"","gst_amount":"","total_amount":"","remarks":""}
                    Date YYYY-MM-DD format mein do.
                    """
                    response = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=[prompt, types.Part.from_bytes(data=raw_bytes, mime_type=mime)]
                    )
                    raw_txt = response.text.strip()
                    if raw_txt.startswith("```"):
                        raw_txt = raw_txt.split("```")[1]
                        if raw_txt.startswith("json"):
                            raw_txt = raw_txt[4:]
                    data = json.loads(raw_txt.strip())
                    st.session_state.pur_ai_data = data
                    safe_bill = re.sub(r"[^A-Za-z0-9_-]", "", str(data.get("bill_no", "") or "NOBILL"))
                    safe_party = re.sub(r"[^A-Za-z0-9_-]", "", str(data.get("supplier_name", "") or "PARTY"))[:20]
                    b_date = data.get("bill_date", "") or str(date.today())
                    pdf_name = f"{firm_name[:4]}_{b_date}_{safe_bill}_{safe_party}.pdf"
                    with open(os.path.join(BILL_FOLDER, pdf_name), "wb") as f:
                        f.write(pdf_bytes)
                    st.session_state.pur_pdf_name = pdf_name
                    st.success("✅ Bill scan ho gaya!")
                except Exception as e:
                    st.error(f"Scan karne mein dikkat aayi: {e}")

    if st.session_state.pur_pdf_bytes and st.session_state.pur_pdf_name:
        st.download_button(
            label=f"📄 Scanned PDF Download Karein ({st.session_state.pur_pdf_name})",
            data=st.session_state.pur_pdf_bytes,
            file_name=st.session_state.pur_pdf_name,
            mime="application/pdf"
        )

    d = st.session_state.pur_ai_data
    def to_float(v):
        try: return float(str(v).replace(",", "").strip()) if str(v).strip() else 0.0
        except Exception: return 0.0
    def to_int(v):
        try: return int(float(str(v).replace(",", "").strip())) if str(v).strip() else 0
        except Exception: return 0

    ai_date = date.today()
    if d.get("bill_date"):
        try: ai_date = datetime.strptime(d["bill_date"], "%Y-%m-%d").date()
        except Exception: ai_date = date.today()

    with st.form("purchase_form"):
        c1, c2 = st.columns(2)
        with c1:
            p_date = st.date_input("Bill Date / दिनांक", value=ai_date)
            p_no = st.text_input("Bill No. / बिल नंबर", value=d.get("bill_no", ""))
            p_party = st.text_input("Supplier / Party Name", value=d.get("supplier_name", ""))
            p_gstin = st.text_input("Supplier GSTIN", value=d.get("supplier_gstin", ""))
            p_item = st.text_input("Item / माल", value=d.get("item", "") or "Paddy / Rice")
        with c2:
            p_bags = st.number_input("Bags / कट्टे", min_value=0, value=to_int(d.get("bags")))
            p_wt = st.number_input("Weight (Qtl) / वज़न", min_value=0.0, value=to_float(d.get("weight_qtl")))
            p_rate = st.number_input("Rate (₹)", min_value=0.0, value=to_float(d.get("rate")))
            p_taxable = st.number_input("Taxable Amount (₹)", min_value=0.0, value=to_float(d.get("taxable_amount")))
            p_gst = st.number_input("GST Amount (₹)", min_value=0.0, value=to_float(d.get("gst_amount")))
            p_total = st.number_input("Total Bill Amount (₹)", min_value=0.0, value=to_float(d.get("total_amount")))
        p_rem = st.text_input("Remarks / विवरण", value=d.get("remarks", ""))
        if st.form_submit_button("💾 Save Purchase Entry", type="primary"):
            if not p_party or p_total <= 0:
                st.error("⚠️ Supplier Name aur Total Bill Amount zaroori hain.")
            else:
                saved_fname = st.session_state.pur_pdf_name
                if not saved_fname and uploaded_bill is not None:
                    ext = os.path.splitext(uploaded_bill.name)[1] or ".jpg"
                    saved_fname = f"{firm_name[:4]}_{p_date}_{re.sub(r'[^A-Za-z0-9_-]', '', p_no or 'NOBILL')}{ext}"
                    with open(os.path.join(BILL_FOLDER, saved_fname), "wb") as f:
                        f.write(uploaded_bill.getvalue())
                append_sheet("purchase", [firm_name, str(p_date), p_no, p_party.upper(), p_gstin.upper(), p_item, p_bags, p_wt, p_rate, p_taxable, p_gst, p_total, saved_fname, p_rem, st.session_state.user])
                st.success("✅ Purchase entry Google Sheet mein save ho gayi!")
                st.session_state.pur_ai_data = {}
                st.session_state.pur_pdf_bytes = None
                st.session_state.pur_pdf_name = ""
                st.rerun()

    df_p = load_sheet("purchase", firm_name)
    if not df_p.empty:
        st.dataframe(df_p, use_container_width=True)
        st.markdown("**👁️ Purchase Bill PDF / Photo Dekhein:**")
        for idx, row in df_p.tail(15).iterrows():
            pdf_col = str(row.iloc[12]).strip() if len(row) > 12 else ""
            fpath = os.path.join(BILL_FOLDER, pdf_col)
            if pdf_col and pdf_col != "None" and os.path.exists(fpath):
                c_txt, c_eye = st.columns([6, 1])
                c_txt.write(f"**{row.iloc[1]}** | Bill: {row.iloc[2]} | {row.iloc[3]} | ₹{row.iloc[11]}")
                with c_eye:
                    with st.popover("👁️", help="Bill dekhein"):
                        if pdf_col.lower().endswith((".jpg", ".jpeg", ".png")):
                            st.image(fpath, caption=pdf_col, use_container_width=True)
                        with open(fpath, "rb") as pf:
                            st.download_button("📥 Open / Download Bill", pf.read(), file_name=pdf_col, key=f"pur_eye_{idx}")

def render_munim_portal(firm_name, fixed_mode=None):
    if fixed_mode == "Loading (लदाई)":
        st.subheader(f"⬆️ {firm_name} — Loading Log (लदाई)")
    elif fixed_mode == "Unloading (उतराई)":
        st.subheader(f"⬇️ {firm_name} — Unloading Log (उतराई)")
    else:
        st.subheader(f"🚚 {firm_name} — Loading / Unloading (लोडिंग / उतराई)")

    SLIP_FOLDER = "loading_slips"
    os.makedirs(SLIP_FOLDER, exist_ok=True)
    if "lu_ai_data" not in st.session_state:
        st.session_state.lu_ai_data = {}
    k_sfx = "ld" if fixed_mode == "Loading (लदाई)" else ("ul" if fixed_mode == "Unloading (उतराई)" else "all")

    with st.expander("📸 AI se Parchi Read Karein (Auto-Fill)", expanded=True):
        uploaded_slip = st.file_uploader("Kanta parchi, builty, ya haath se likhi munim parchi upload karein", type=["jpg", "jpeg", "png"], key=f"lu_slip_{k_sfx}")
        if uploaded_slip is not None and st.button("🤖 AI se Photo Read Karein", type="primary", key=f"lu_scan_{k_sfx}"):
            with st.spinner("AI parchi padh raha hai..."):
                try:
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    prompt = """Return ONLY valid JSON: {"date":"","type":"","party_name":"","truck_no":"","item":"","bags":"","weight":"","remarks":""} Date YYYY-MM-DD."""
                    response = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=[prompt, types.Part.from_bytes(data=uploaded_slip.getvalue(), mime_type=uploaded_slip.type or "image/jpeg")]
                    )
                    raw = response.text.strip()
                    if raw.startswith("```"):
                        raw = raw.split("```")[1]
                        if raw.startswith("json"): raw = raw[4:]
                    st.session_state.lu_ai_data = json.loads(raw.strip())
                    st.success("Parchi read ho gayi!")
                except Exception as e:
                    st.error(f"Photo read karne mein dikkat aayi: {e}")

    d = st.session_state.lu_ai_data
    ai_date = date.today()
    if d.get("date"):
        try: ai_date = datetime.strptime(d["date"], "%Y-%m-%d").date()
        except Exception: ai_date = date.today()
    ai_type_idx = 1 if ("unload" in str(d.get("type", "")).lower() or "उतराई" in str(d.get("type", ""))) else 0
    try: ai_bags = int(float(d.get("bags", 0))) if str(d.get("bags", "")).strip() else 0
    except Exception: ai_bags = 0
    try: ai_wt = float(d.get("weight", 0.0)) if str(d.get("weight", "")).strip() else 0.0
    except Exception: ai_wt = 0.0

    with st.form(f"munim_form_{k_sfx}"):
        c1, c2 = st.columns(2)
        with c1:
            m_date = st.date_input("Date / दिनांक", value=ai_date)
            if fixed_mode:
                m_type = fixed_mode
                st.text_input("Type / प्रकार", value=fixed_mode, disabled=True)
            else:
                m_type = st.selectbox("Type / प्रकार", ["Loading (लदाई)", "Unloading (उतराई)"], index=ai_type_idx)
            m_party = st.text_input("Party Name / पार्टी का नाम", value=d.get("party_name", ""))
        with c2:
            m_truck = st.text_input("Truck No. / गाड़ी नंबर", value=d.get("truck_no", ""))
            m_item = st.text_input("Item / माल", value=d.get("item", "") or "Paddy / Rice")
            m_bags = st.number_input("Bags / बोरी-कट्टा", min_value=0, value=ai_bags)
            m_wt = st.number_input("Weight (Qtl) / वज़न", min_value=0.0, value=ai_wt)
        m_rem = st.text_input("Remarks / विवरण", value=d.get("remarks", ""))
        if st.form_submit_button("Save Entry / प्रविष्टि सुरक्षित करें", type="primary"):
            if m_party and m_truck and m_bags > 0 and m_wt > 0:
                slip_filename = ""
                if uploaded_slip is not None:
                    ext = os.path.splitext(uploaded_slip.name)[1] or ".jpg"
                    slip_filename = f"{firm_name[:4]}_{m_date}_{re.sub(r'[^A-Za-z0-9]', '', m_truck)}{ext}"
                    with open(os.path.join(SLIP_FOLDER, slip_filename), "wb") as f:
                        f.write(uploaded_slip.getvalue())
                append_sheet("loading", [firm_name, str(m_date), st.session_state.user, m_type, m_party.upper(), m_truck.upper(), m_item, m_bags, m_wt, m_rem, slip_filename])
                st.success("✅ Entry save ho gayi!")
                st.session_state.lu_ai_data = {}
                st.rerun()
            else:
                st.warning("Party, Truck No., Bags aur Weight bharna zaroori hai.")

    df_l = load_sheet("loading", firm_name)
    if not df_l.empty:
        if fixed_mode and "type" in df_l.columns:
            df_l = df_l[df_l["type"].astype(str) == fixed_mode].copy()
        if df_l.empty:
            st.info(f"Abhi {fixed_mode} ki koi entry nahi hai.")
            return

        if "entry_date" in df_l.columns:
            df_l["entry_date"] = pd.to_datetime(df_l["entry_date"], errors="coerce").dt.strftime("%d-%m-%Y").fillna(df_l["entry_date"].astype(str).str.slice(0, 10))

        recent_l = df_l.tail(25).iloc[::-1]
        rows_html = ""
        img_data_js = []
        for idx, row in recent_l.iterrows():
            fname = str(row.iloc[-1]).strip() if len(row) >= 11 else ""
            fpath = os.path.join(SLIP_FOLDER, fname)
            if fname and fname != "None" and os.path.exists(fpath):
                with open(fpath, "rb") as imf:
                    b64_img = base64.b64encode(imf.read()).decode()
                ext = "png" if fname.lower().endswith(".png") else "jpeg"
                img_id = f"slip_{k_sfx}_{idx}"
                safe_fname = html.escape(fname)
                img_data_js.append(f'"{img_id}": {{ src: "data:image/{ext};base64,{b64_img}", name: "{safe_fname}" }}')
                eye_html = f'<button type="button" onclick="openParentModal(\'{img_id}\')" style="background:none;border:none;font-size:19px;cursor:pointer;padding:0;" title="Parchi dekhein">👁️</button>'
            else:
                eye_html = "<span style='color:#9ca3af;'>—</span>"

            rows_html += f"""
            <tr>
                <td>{html.escape(str(row.get('entry_date', '')))}</td>
                <td>{html.escape(str(row.get('munim_name', '')))}</td>
                <td>{html.escape(str(row.get('type', '')))}</td>
                <td>{html.escape(str(row.get('party_name', '')))}</td>
                <td>{html.escape(str(row.get('truck_no', '')))}</td>
                <td>{html.escape(str(row.get('item', '')))}</td>
                <td style="text-align:right;">{html.escape(str(row.get('bags', '')))}</td>
                <td style="text-align:right;">{html.escape(str(row.get('weight', '')))}</td>
                <td>{html.escape(str(row.get('remarks', '')))}</td>
                <td style="text-align:center;">{eye_html}</td>
            </tr>"""

        img_map_str = "{\n" + ",\n".join(img_data_js) + "\n}"
        table_height = min(520, max(160, 75 + len(recent_l) * 42))
        html_page = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <style>
            body {{ margin:0; padding:0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: transparent; }}
            .wrap {{ overflow-x:auto; border:1px solid #e5e7eb; border-radius:10px; background:#ffffff; }}
            table {{ width:100%; border-collapse:collapse; font-size:13px; color:#111827; }}
            th {{ background:#f3f4f6; padding:9px 10px; border-bottom:2px solid #d1d5db; text-align:left; white-space:nowrap; }}
            td {{ padding:8px 10px; border-bottom:1px solid #e5e7eb; white-space:nowrap; }}
        </style>
        </head>
        <body>
            <div class="wrap">
                <table>
                    <thead>
                        <tr>
                            <th>Date</th><th>Munim</th><th>Type</th><th>Party</th>
                            <th>Truck</th><th>Item</th><th style="text-align:right;">Bags</th>
                            <th style="text-align:right;">Weight</th><th>Remarks</th>
                            <th style="text-align:center;">Photo</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
            </div>
            <script>
                const SLIPS = {img_map_str};
                function openParentModal(id) {{
                    const info = SLIPS[id];
                    if (!info) return;
                    const pDoc = window.parent.document;
                    const old = pDoc.getElementById("erp-slip-modal");
                    if (old) old.remove();
                    const isMobile = window.parent.innerWidth < 768;
                    const boxWidth = isMobile ? "92vw" : "min(620px, 85vw)";
                    const imgMaxH = isMobile ? "62vh" : "75vh";
                    const overlay = pDoc.createElement("div");
                    overlay.id = "erp-slip-modal";
                    overlay.style.cssText = `
                        position:fixed; top:0; left:0; width:100vw; height:100vh;
                        background:rgba(0,0,0,0.65); backdrop-filter:blur(4px);
                        z-index:999999999; display:flex; justify-content:center;
                        align-items:center; padding:14px; box-sizing:border-box;
                    `;
                    overlay.onclick = function(e) {{ if (e.target === overlay) overlay.remove(); }};
                    overlay.innerHTML = `
                        <div style="background:#ffffff; border-radius:16px; padding:14px; width:${{boxWidth}}; max-width:95vw; box-shadow:0 20px 50px rgba(0,0,0,0.4); display:flex; flex-direction:column; align-items:center; position:relative; font-family:sans-serif;">
                            <div style="width:100%; display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
                                <span style="font-size:14px; font-weight:700; color:#064e3b;">📸 Parchi Preview</span>
                                <button id="erp-modal-x" style="background:#ef4444; color:#fff; border:none; border-radius:50%; width:30px; height:30px; font-size:15px; font-weight:700; cursor:pointer;">✖</button>
                            </div>
                            <img src="${{info.src}}" style="max-width:100%; max-height:${{imgMaxH}}; border-radius:10px; border:1px solid #e5e7eb; object-fit:contain;" />
                            <div style="margin-top:12px; display:flex; gap:10px;">
                                <a href="${{info.src}}" download="${{info.name}}" style="background:#10b981; color:#fff; padding:8px 18px; border-radius:8px; text-decoration:none; font-weight:600; font-size:13px;">📥 Download</a>
                                <button id="erp-modal-close" style="background:#6b7280; color:#fff; border:none; padding:8px 18px; border-radius:8px; font-weight:600; font-size:13px; cursor:pointer;">Close</button>
                            </div>
                        </div>
                    `;
                    pDoc.body.appendChild(overlay);
                    pDoc.getElementById("erp-modal-x").onclick = () => overlay.remove();
                    pDoc.getElementById("erp-modal-close").onclick = () => overlay.remove();
                }}
            </script>
        </body>
        </html>
        """
        components.html(html_page, height=table_height, scrolling=True)
    def render_labour_portal(firm_name):
        st.subheader(f"👷 {firm_name} — Labour & Thekedar Hisab (लेबर हिसाब)")
    df_lab = load_sheet("labour", firm_name)
    existing_t = df_lab['thekedar'].unique().tolist() if (not df_lab.empty and 'thekedar' in df_lab.columns) else ["Madho", "Devram Yadav", "Om Prakash Kumar"]
    c1, c2 = st.columns(2)
    with c1:
        l_date = st.date_input("Date / दिनांक", value=date.today())
        t_choice = st.selectbox("Select Thekedar / ठेकेदार चुनें", ["+ Add New Thekedar (नया नाम जोड़ें)"] + existing_t)
        thekedar = st.text_input("New Thekedar Name / नए ठेकेदार का नाम") if t_choice == "+ Add New Thekedar (नया नाम जोड़ें)" else t_choice
    with c2:
        work_type = st.selectbox("Work Type / काम का प्रकार", list(LABOUR_RATES.keys()))
        bag_type = st.selectbox("Bag Category / बैग प्रकार", list(LABOUR_RATES[work_type].keys()))
        rate = LABOUR_RATES[work_type][bag_type]
        bags = st.number_input("Number of Bags / कुल बैग", min_value=1, value=200)
        total_amt = round(bags * rate, 2)
    st.info(f"**Rate:** ₹{rate:.2f} / bag  |  **Total Amount:** ₹{total_amt:,.2f}")
    l_rem = st.text_input("Truck No. / Remarks / विवरण")
    if st.button("Save Labour Entry / लेबर एंट्री सेव करें", type="primary"):
        if thekedar:
            append_sheet("labour", [firm_name, str(l_date), st.session_state.user, thekedar.strip().title(), work_type, bag_type, int(bags), float(rate), float(total_amt), l_rem])
            st.success(f"Saved ₹{total_amt:,.2f} for {thekedar}!")
    if not df_lab.empty and 'thekedar' in df_lab.columns:
        df_lab['total_amount'] = pd.to_numeric(df_lab['total_amount'], errors='coerce').fillna(0)
        sel_t = st.selectbox("Filter Thekedar / ठेकेदार चुनें", ["All"] + df_lab['thekedar'].unique().tolist())
        v_df = df_lab if sel_t == "All" else df_lab[df_lab['thekedar'] == sel_t]
        st.metric("Total Payable (कुल मजदूरी)", f"₹{v_df['total_amount'].sum():,.2f}")
        st.dataframe(v_df, use_container_width=True)

def render_attendance_portal(firm_name):
    st.subheader(f"📋 {firm_name} — Attendance, Dihadi, Milk & Advance")
    att_tab = "Attendance"
    is_att_owner = str(st.session_state.get("role", "")).strip().lower() == "owner"

    df = load_sheet(att_tab)
    firm_df = pd.DataFrame()
    if df is not None and not df.empty:
        if 'Firm Name' in df.columns:
            firm_df = df[df['Firm Name'] == firm_name].copy()
        else:
            firm_df = df.copy()

    entry_type = st.radio(
        "Entry Type / प्रकार चुनें",
        ["Monthly Staff / मासिक स्टाफ", "Dihadi / दिहाड़ी", "Milk / दूध", "Advance / पेशगी"],
        horizontal=True
    )

    if "Monthly" in entry_type:
        cur_type = "Monthly"
    elif "Dihadi" in entry_type:
        cur_type = "Dihadi"
    elif "Advance" in entry_type:
        cur_type = "Advance"
    else:
        cur_type = "Milk"

    saved_names = []
    if not firm_df.empty and 'Staff Name' in firm_df.columns:
        if 'Type' in firm_df.columns and cur_type != "Advance":
            sub_df = firm_df[firm_df['Type'] == cur_type]
            if not sub_df.empty:
                saved_names = sorted(sub_df['Staff Name'].dropna().astype(str).str.strip().unique().tolist())
        if not saved_names:
            saved_names = sorted(firm_df['Staff Name'].dropna().astype(str).str.strip().unique().tolist())
    saved_names = [n for n in saved_names if n]

    add_new_mode = st.toggle("➕ Add New Name / नया नाम जोड़ें", value=False, key=f"att_add_toggle_{cur_type}")

    with st.form("attendance_form"):
        c1, c2, c3 = st.columns(3)
        with c1:
            if is_att_owner:
                att_date = st.date_input("Date / तारीख", value=date.today())
            else:
                att_date = st.date_input(
                    "Date / तारीख (Locked to Today)",
                    value=date.today(),
                    min_value=date.today(),
                    max_value=date.today(),
                    disabled=True
                )
        with c2:
            if add_new_mode or not saved_names:
                new_label = "New Vendor Name / नया नाम लिखें" if cur_type == "Milk" else "New Name / नया नाम लिखें"
                staff_name = st.text_input(new_label, key=f"att_new_{cur_type}")
                selected_name = None
            else:
                sel_label = "Vendor / दूध वाले का नाम" if cur_type == "Milk" else "Select Name / नाम चुनें"
                selected_name = st.selectbox(sel_label, saved_names, key=f"att_sel_{cur_type}")
                staff_name = selected_name

        default_rate = 0.0 if cur_type == "Monthly" else (500.0 if cur_type in ["Dihadi", "Advance"] else 60.0)
        if selected_name and not firm_df.empty and 'Staff Name' in firm_df.columns and 'Monthly Salary' in firm_df.columns:
            match_rows = firm_df[firm_df['Staff Name'].astype(str).str.strip() == selected_name]
            if 'Type' in firm_df.columns:
                match_rows_t = match_rows[match_rows['Type'] == cur_type]
                if not match_rows_t.empty:
                    match_rows = match_rows_t
            if not match_rows.empty:
                last_sal = pd.to_numeric(match_rows['Monthly Salary'], errors='coerce').dropna()
                if not last_sal.empty and last_sal.iloc[-1] > 0:
                    default_rate = float(last_sal.iloc[-1])

        with c3:
            if cur_type == "Monthly":
                rate_val = st.number_input("Monthly Salary (₹)", min_value=0.0, step=500.0, value=default_rate)
                qty_val = 1.0
            elif cur_type == "Dihadi":
                rate_val = st.number_input("Daily Rate / दिहाड़ी (₹)", min_value=0.0, step=50.0, value=default_rate)
                qty_val = st.number_input("No. of Days / Labour (संख्या)", min_value=0.5, step=0.5, value=1.0)
            elif cur_type == "Advance":
                rate_val = st.number_input("Advance Amount / पेशगी (₹)", min_value=0.0, step=100.0, value=default_rate)
                qty_val = 1.0
            else:
                rate_val = st.number_input("Rate per Litre / भाव (₹)", min_value=0.0, step=2.0, value=default_rate)
                qty_val = st.number_input("Quantity (Litre / लीटर)", min_value=0.25, step=0.25, value=1.0)

        if cur_type == "Monthly":
            status_choice = st.radio("Status / हाज़िरी (P / HD / A)", ["P (Present)", "HD (Half Day)", "A (Absent)"], horizontal=True)
            status_map = {"P (Present)": "Present", "HD (Half Day)": "Half Day", "A (Absent)": "Absent"}
            clean_status = status_map[status_choice]
            amount = round(rate_val / 30, 2) if clean_status == "Present" else (round((rate_val / 30) * 0.5, 2) if clean_status == "Half Day" else 0.0)
        elif cur_type == "Dihadi":
            clean_status = "Present"
            amount = round(rate_val * qty_val, 2)
            st.info(f"💰 Total Dihadi Amount: ₹{amount}")
        elif cur_type == "Advance":
            clean_status = "Advance"
            amount = round(rate_val, 2)
            st.info(f"💸 Advance Amount / पेशगी: ₹{amount}")
        else:
            clean_status = "Delivered"
            amount = round(rate_val * qty_val, 2)
            st.info(f"🥛 Total Milk Amount: ₹{amount}")

        note = st.text_input("Note / टिप्पणी (Optional)")
        if st.form_submit_button("✅ Save Entry / सेव करें", use_container_width=True, type="primary"):
            if staff_name.strip():
                row_list = [str(att_date), firm_name, staff_name.strip(), rate_val, clean_status, note, st.session_state.user, cur_type, qty_val, amount]
                append_sheet(att_tab, row_list)
                st.success(f"✅ {cur_type} entry saved for {staff_name} ({clean_status})!")
                st.rerun()
            else:
                st.error("⚠️ Please enter Name / कृपया नाम लिखें!")

    st.markdown("---")
    if not firm_df.empty:
        st.dataframe(firm_df, use_container_width=True)
        if 'Staff Name' in firm_df.columns and 'Type' in firm_df.columns:
            firm_df['Amount'] = pd.to_numeric(firm_df['Amount'], errors='coerce').fillna(0.0)
            firm_df['Date_dt'] = pd.to_datetime(firm_df['Date'], errors='coerce')
            st.markdown("---")
            st.markdown("### 💰 Pending Hisab, Advance & Settlement (Dihadi / Milk)")
            dm_df = firm_df[firm_df['Type'].isin(['Dihadi', 'Milk', 'Advance', 'Settled'])].copy()
            if not dm_df.empty:
                person_list = sorted(dm_df['Staff Name'].dropna().unique().tolist())
                sel_person = st.selectbox("Select Name / नाम चुनें:", person_list, key="settle_person")
                p_df = dm_df[dm_df['Staff Name'] == sel_person].copy()
                settled_rows = p_df[p_df['Type'] == 'Settled']
                if not settled_rows.empty:
                    last_paid_dt = settled_rows['Date_dt'].max()
                    st.info(f"📅 Last Paid / आखिरी भुगतान: **{last_paid_dt.strftime('%d/%m/%Y')}** tak hisab clear hai.")
                    pending_df = p_df[(p_df['Date_dt'] > last_paid_dt) & (p_df['Type'].isin(['Dihadi', 'Milk', 'Advance']))]
                else:
                    st.warning("Abhi tak koi settlement record nahi hai — poora hisab pending hai.")
                    pending_df = p_df[p_df['Type'].isin(['Dihadi', 'Milk', 'Advance'])]

                total_earned = pending_df[pending_df['Type'].isin(['Dihadi', 'Milk'])]['Amount'].sum()
                total_advance = pending_df[pending_df['Type'] == 'Advance']['Amount'].sum()
                net_payable = total_earned - total_advance
                m1, m2, m3 = st.columns(3)
                m1.metric("Total Earned / काम", f"₹{total_earned:,.2f}")
                m2.metric("Advance Given / पेशगी", f"₹{total_advance:,.2f}")
                m3.metric("Net Pending / देना है", f"₹{net_payable:,.2f}")
                if not pending_df.empty:
                    show_cols = [c for c in ['Date', 'Type', 'Qty', 'QTY', 'Monthly Salary', 'Amount', 'Note'] if c in pending_df.columns]
                    st.dataframe(pending_df[show_cols], use_container_width=True)
                    if is_att_owner:
                        pay_date = st.date_input("Payment Clear Date / भुगतान तारीख", value=date.today(), key="pay_clear_dt")
                        if st.button(f"✅ Mark Paid ₹{net_payable:,.2f} (till {pay_date.strftime('%d/%m/%Y')})", key="btn_mark_paid"):
                            settle_row = [pay_date.strftime("%Y-%m-%d"), firm_name, sel_person, 0.0, "Paid", f"Settled: Earned ₹{total_earned:,.2f} - Adv ₹{total_advance:,.2f} = ₹{net_payable:,.2f}", st.session_state.user, "Settled", 1.0, net_payable]
                            append_sheet(att_tab, settle_row)
                            st.success(f"✅ {sel_person} ka ₹{net_payable:,.2f} ka hisab clear mark ho gaya!")
                            st.rerun()
        if is_att_owner:
            st.warning("🔒 Owner Controls: Back-date aur Mark Paid access active hai.")
        else:
            st.info("🔒 Attendance edit / delete / back-date karne ka adhikar sirf Owner ke paas hai.")
    else:
        st.info("Abhi koi entry nahi hai / No entries yet.")

def render_letterhead_ai(firm_name):
    st.subheader(f"📝 {firm_name} — AI Letter Pad Generator")
    f = FIRMS[firm_name]
    st.markdown("**1. Bolkar ya Likhkar batayein ki kisko aur kya letter likhna hai:**")
    audio_msg = st.audio_input("🎤 Mic dabakar bolein (Hindi / English)", key="letter_mic")
    typed_msg = st.text_area("Ya yahan rough points likhein:", height=80, placeholder="Example: HAFED DM Kurukshetra ko letter likho...")
    letter_lang = st.radio("Letter ki Language:", ["English (Formal)", "Hindi (औपचारिक)"], horizontal=True)
    if st.button("🤖 AI se Formal Letter Banayein", type="primary"):
        if not audio_msg and not typed_msg.strip():
            st.warning("⚠️ Pehle mic se bolein ya neeche rough points likhein.")
        else:
            with st.spinner("AI official letter draft kar raha hai..."):
                try:
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    prompt = f"""
                    You are an expert business correspondence writer for {firm_name} ({f['addr']}).
                    Write a clean, formal official letter in {letter_lang}.
                    Include Ref. No. (blank line), Date: {date.today().strftime('%d/%m/%Y')}, To, Subject, Formal Body, and Closing ("Thanking you, Yours faithfully, For {firm_name}").
                    Do NOT add any extra commentary.
                    """
                    contents = [prompt]
                    if typed_msg.strip():
                        contents.append(f"User instructions: {typed_msg}")
                    if audio_msg is not None:
                        contents.append(types.Part.from_bytes(data=audio_msg.getvalue(), mime_type="audio/wav"))
                    resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=contents)
                    st.session_state["draft_letter"] = resp.text.strip()
                    st.success("✅ Letter draft tayar hai!")
                except Exception as e:
                    st.error(f"AI Error: {e}")

    if st.session_state.get("draft_letter"):
        st.markdown("---")
        edited_letter = st.text_area("2. Final Letter (PDF se pehle edit kar sakte hain):", value=st.session_state["draft_letter"], height=320)
        include_sig = st.toggle("✍️ Include Signature (Signature lagayein)", value=False)
        sig_file = None
        if include_sig:
            st.caption("Agar GitHub par `signature.png` upload nahi hai, toh yahan upload karein:")
            sig_file = st.file_uploader("Upload Signature (PNG/JPG)", type=["png", "jpg", "jpeg"], key="sig_up")

        def make_letter_pdf(text, with_sig, uploaded_sig):
            buf = io.BytesIO()
            c = canvas.Canvas(buf, pagesize=A4)
            w, h = A4
            c.setFont("Helvetica", 9)
            c.drawString(40, h - 38, f"PAN: {f['pan']}")
            if "GSTIN" in f["tax_id"]:
                c.drawRightString(w - 40, h - 38, f["tax_id"])
            c.setFont("Helvetica-Bold", 18)
            c.drawCentredString(w / 2, h - 62, firm_name)
            c.setFont("Helvetica", 10)
            c.drawCentredString(w / 2, h - 78, f["addr"])
            c.setFont("Helvetica", 9)
            c.drawCentredString(w / 2, h - 92, f"Email: {f['email']}  |  Mob: {f['mob']}")
            c.line(35, h - 102, w - 35, h - 102)
            c.setFont("Helvetica", 10.5)
            y = h - 130
            for para in text.split("\n"):
                if not para.strip():
                    y -= 10
                    continue
                for line in simpleSplit(para, "Helvetica", 10.5, w - 80):
                    if y < 95:
                        c.showPage()
                        c.setFont("Helvetica", 10.5)
                        y = h - 60
                    c.drawString(40, y, line)
                    y -= 15
            if with_sig:
                sig_path = io.BytesIO(uploaded_sig.getvalue()) if uploaded_sig is not None else ("signature.png" if os.path.exists("signature.png") else None)
                if sig_path:
                    c.drawImage(sig_path, w - 180, max(55, y - 55), width=110, height=45, mask="auto")
            c.save()
            buf.seek(0)
            return buf.getvalue()

        pdf_bytes = make_letter_pdf(edited_letter, include_sig, sig_file)
        st.download_button("📥 Download Letterhead PDF (A4)", data=pdf_bytes, file_name=f"{f['code']}_Letter_{date.today().strftime('%d-%m-%Y')}.pdf", mime="application/pdf", type="primary")

# ================= HOME DASHBOARD (TOTAL RICE & TOTAL PADDY) =================
def render_home_dashboard():
    st.markdown(
        """
        <div class="season-banner">
            <div style="background:rgba(255,255,255,0.16); width:44px; height:44px; border-radius:12px; display:flex; align-items:center; justify-content:center; font-size:22px;">🌱</div>
            <div>
                <div style="font-size:16px; font-weight:800;">Procurement Season (KMS-26-27)</div>
                <div style="font-size:12px; opacity:0.9;">Track paddy arrivals, billing & mill progress.</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    df_l = load_sheet("loading", active_firm)
    rice_rec = rice_disp = paddy_rec = paddy_disp = 0
    if not df_l.empty and "bags" in df_l.columns:
        df_l["bags_n"] = pd.to_numeric(df_l["bags"], errors="coerce").fillna(0)
        item_col = df_l["item"].astype(str).str.lower() if "item" in df_l.columns else pd.Series([""] * len(df_l))
        type_col = df_l["type"].astype(str).str.lower() if "type" in df_l.columns else pd.Series([""] * len(df_l))

        is_rice = item_col.str.contains("rice|chawal|चावल", na=False)
        is_paddy = item_col.str.contains("paddy|jeeri|जीरी|धान", na=False)
        is_unload = type_col.str.contains("unload|उतराई", na=False)
        is_load = type_col.str.contains("load|लदाई", na=False) & (~is_unload)

        rice_rec = int(df_l[is_rice & is_unload]["bags_n"].sum())
        rice_disp = int(df_l[is_rice & is_load]["bags_n"].sum())
        paddy_rec = int(df_l[is_paddy & is_unload]["bags_n"].sum())
        paddy_disp = int(df_l[is_paddy & is_load]["bags_n"].sum())

    total_all_bags = rice_rec + rice_disp + paddy_rec + paddy_disp
    if role == "munim":
        st.markdown(
            f"""
            <div class="overview-card">
                <div class="ov-head">
                    <div class="ov-head-left">
                        <div class="ov-icon">🌾</div>
                        <div>
                            <div class="ov-title">Stock & Bag Summary</div>
                            <div class="ov-sub">Total rice & paddy bags</div>
                        </div>
                    </div>
                    <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:4px 10px; border-radius:20px;">{total_all_bags:,} Bags</span>
                </div>
                <div class="grid-2x2">
                    <div class="stat-box"><div class="stat-lbl">TOTAL RICE</div><div class="stat-val">{rice_bags:,}</div></div>
                    <div class="stat-box"><div class="stat-lbl">TOTAL PADDY</div><div class="stat-val-dark">{paddy_bags:,}</div></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )
        return

    if role == "labour":
        df_lab = load_sheet("labour", active_firm)
        tot_lab = pd.to_numeric(df_lab["total_amount"], errors="coerce").fillna(0).sum() if (not df_lab.empty and "total_amount" in df_lab.columns) else 0.0
        st.markdown(f'<div class="overview-card"><div class="ov-title">👷 Labour Overview</div><div class="stat-box" style="margin-top:10px;"><div class="stat-lbl">Total Labour Payable</div><div class="stat-val">₹{tot_lab:,.2f}</div></div></div>', unsafe_allow_html=True)
        return

    if role == "attendance":
        st.markdown('<div class="overview-card"><div class="ov-title">🕒 Attendance Portal</div><div class="ov-sub" style="margin-top:6px;">Tap <b>Services</b> below to mark today\'s attendance.</div></div>', unsafe_allow_html=True)
        return

    bills_df = load_sheet(bills_tab)
    pay_df = load_sheet(pay_tab)
    df_p = load_sheet("purchase", active_firm)

    tot_sale = pd.to_numeric(bills_df["total_amount"], errors="coerce").fillna(0).sum() if (not bills_df.empty and "total_amount" in bills_df.columns) else 0.0
    tot_rec = pd.to_numeric(pay_df["amount"], errors="coerce").fillna(0).sum() if (not pay_df.empty and "amount" in pay_df.columns) else 0.0
    tot_pur = pd.to_numeric(df_p.iloc[:, 11], errors="coerce").fillna(0).sum() if (not df_p.empty and df_p.shape[1] > 11) else 0.0
    tot_pending = max(0.0, tot_sale - tot_rec)
    pct_rec = int(round((tot_rec / tot_sale) * 100)) if tot_sale > 0 else 0

    st.markdown(
        f"""
        <div class="overview-card">
            <div class="ov-head">
                <div class="ov-head-left">
                    <div class="ov-icon">📊</div>
                    <div>
                        <div class="ov-title">Mill Financial Overview</div>
                        <div class="ov-sub">Sales, purchase & payment status</div>
                    </div>
                </div>
            </div>
            <div class="grid-2x2">
                <div class="stat-box"><div class="stat-lbl">Total Sales</div><div class="stat-val">₹{tot_sale:,.0f}</div></div>
                <div class="stat-box"><div class="stat-lbl">Total Purchase</div><div class="stat-val-dark">₹{tot_pur:,.0f}</div></div>
                <div class="stat-box"><div class="stat-lbl">Pending Payment</div><div class="stat-val-amber">₹{tot_pending:,.0f}</div></div>
                <div class="stat-box"><div class="stat-lbl">Received ({pct_rec}%)</div><div class="stat-val">₹{tot_rec:,.0f}</div></div>
            </div>
            <div style="margin-top:14px; background:#f8faf9; border:1px solid #e8efec; border-radius:12px; padding:12px;">
                <div style="display:flex; justify-content:space-between; font-size:12px; font-weight:700; color:#374151; margin-bottom:6px;">
                    <span>Collection Progress</span><span style="color:#007958;">{pct_rec}% Received</span>
                </div>
                <div style="width:100%; height:8px; background:#e2e8f0; border-radius:99px; overflow:hidden;">
                    <div style="width:{min(100, pct_rec)}%; height:100%; background:#007958; border-radius:99px;"></div>
                </div>
            </div>
        </div>

<div class="overview-card">
<div class="ov-head">
<div class="ov-head-left">
<div class="ov-icon">🌾</div>
<div>
<div class="ov-title">Stock & Bag Summary</div>
<div class="ov-sub">Total rice & paddy bags</div>
</div>
</div>
<span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:4px 10px; border-radius:20px;">{total_all_bags:,} Bags</span>
</div>
<div class="grid-2x2">
<div class="stat-box"><div class="stat-lbl">RICE RECEIVED (IN)</div><div class="stat-val">{rice_rec:,}</div></div>
<div class="stat-box"><div class="stat-lbl">RICE DISPATCHED (OUT)</div><div class="stat-val-dark">{rice_disp:,}</div></div>
<div class="stat-box"><div class="stat-lbl">PADDY RECEIVED (IN)</div><div class="stat-val">{paddy_rec:,}</div></div>
<div class="stat-box"><div class="stat-lbl">PADDY DISPATCHED (OUT)</div><div class="stat-val-amber">{paddy_disp:,}</div></div>
</div>
</div>
        """,
        unsafe_allow_html=True
    )

def render_settings_page():
    role_badge = str(role).upper()
    st.markdown(
        f"""
        <div class="overview-card" style="padding:18px;">
            <div style="display:flex; align-items:center; gap:14px; margin-bottom:14px;">
                <div style="background:#007958; color:#ffffff; width:48px; height:48px; border-radius:50%; display:flex; align-items:center; justify-content:center; font-size:22px;">👤</div>
                <div>
                    <div style="font-size:17px; font-weight:800; color:#111827;">{html.escape(str(st.session_state.user))}</div>
                    <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:2px 10px; border-radius:12px;">{html.escape(role_badge)}</span>
                </div>
            </div>
            <div class="grid-2x2">
                <div class="stat-box"><div class="stat-lbl">Active Firm</div><div style="font-size:13px; font-weight:800; color:#111827;">{html.escape(active_firm)}</div></div>
                <div class="stat-box"><div class="stat-lbl">Firm Code</div><div style="font-size:13px; font-weight:800; color:#007958;">{html.escape(f_code)}</div></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )
    st.markdown("**Account & Sync**")
    if st.button("🔄 Sync Master Data", use_container_width=True, key="set_sync_btn"):
        st.cache_data.clear()
        st.toast("✅ Data synced from Google Sheets!", icon="☁️")
        st.rerun()

    if "vivek" in _u:
        with st.expander("🔐 User Session & Lock Control (Vivek Sharma Only)", expanded=False):
            target_u = st.selectbox("Select Staff to Lock / Unlock", list(USERS.keys()), key="owner_lock_sel")
            c_l1, c_l2, c_l3 = st.columns(3)
            with c_l1:
                if st.button("🔒 Lock User", use_container_width=True):
                    get_blocked_users().add(target_u)
                    get_active_sessions().pop(target_u, None)
                    st.warning(f"🔒 {target_u} lock & logout kar diya gaya!")
            with c_l2:
                if st.button("🔓 Unlock User", use_container_width=True):
                    get_blocked_users().discard(target_u)
                    get_active_sessions().pop(target_u, None)
                    get_logout_cooldowns().pop(target_u, None)
                    st.success(f"🔓 {target_u} unlock ho gaya — ab login kar sakte hain.")
            with c_l3:
                active_now = list(get_active_sessions().keys())
                st.caption(f"**Online Now:** {', '.join(active_now) if active_now else 'None'}")

    with st.expander("📱 Install Mobile App (Android / iPhone)"):
        st.markdown("""
* **Android (Chrome):** Upar **3 dots (⋮)** dabayein → **Add to Home screen / Install app** par click karein.
* **iPhone (Safari):** Neeche **Share icon (⬆️)** dabayein → **Add to Home Screen** par click karein.
""")
    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    if st.button("🚪 Logout", use_container_width=True, type="primary", key="set_logout_btn"):
        _s = get_active_sessions()
        if _s.get(st.session_state.user) == st.session_state.session_token:
            _s.pop(st.session_state.user, None)
        get_logout_cooldowns()[st.session_state.user] = time.time() + RELOGIN_COOLDOWN_SECONDS
        st.session_state.user = None
        st.query_params.clear()
        st.rerun()

# ================= ROLE-BASED WORK MENUS =================
def get_allowed_menus():
    if role == "munim":
        return ["⬆️ Loading (लदाई)", "⬇️ Unloading (उतराई)", "🕒 Attendance"]
    elif role == "labour":
        return ["👷 Labour Hisab"]
    elif role == "attendance":
        return ["🕒 Attendance"]
    all_menus = [
        "📄 Create Tax Invoice", "🧾 Purchase Bill Scanner", "🏦 Banking & PDF Statement",
        "📒 Party Ledger", "⬆️ Loading (लदाई)", "⬇️ Unloading (उतराई)",
        "👷 Labour Hisab", "📑 Tally.ERP 9 Data & XML", "🕒 Attendance",
        "📒 Cash Book / Day Book (रोकड़ बही)", "📝 AI Letter Pad",
    ]
    if f_code in ["RAI", "SA"]:
        all_menus.append("📋 I-Form / J-Form")
    if f_code in ["SE", "RAI"]:
        all_menus.append("🌾 CMR Account")
    if is_owner:
        return all_menus
    elif "anil" in _u:
        return [m for m in all_menus if not any(k in m.lower() for k in ["loading", "unloading", "attendance", "letter pad"])]
    elif "rajesh" in _u:
        return [m for m in all_menus if any(k in m.lower() for k in ["invoice", "ledger", "sale", "i-form", "cmr"])]
    return []

# ================= MAIN TAB ROUTING =================
if st.session_state.nav_tab == "Home":
    render_home_dashboard()
elif st.session_state.nav_tab == "Settings":
    render_settings_page()
else:
    allowed_menus = get_allowed_menus()
    if not allowed_menus:
        st.error("⛔ Aapke account ko is section ka access nahi hai. Owner se sampark karein.")
    else:
        if "active_work_menu" not in st.session_state:
            st.session_state.active_work_menu = None

        if st.session_state.active_work_menu is None or st.session_state.active_work_menu not in allowed_menus:
            # --- CATEGORIZED SERVICES (2x2 GRIDS) ---
            _acc_items = [m for m in allowed_menus if any(k in m for k in ["Invoice", "Purchase", "Banking", "Ledger", "CMR", "Day Book", "Tally", "I-Form", "AI Letter"])]
            _lu_items = [m for m in allowed_menus if any(k in m for k in ["Loading", "Unloading"])]
            _oth_items = [m for m in allowed_menus if m not in _acc_items and m not in _lu_items]

            if "active_srv_cat" not in st.session_state:
                st.session_state.active_srv_cat = None

        if st.session_state.active_work_menu is None or st.session_state.active_work_menu not in allowed_menus:
            _acc_items = [m for m in allowed_menus if any(k in m for k in ["Invoice", "Purchase", "Banking", "Ledger", "CMR", "Day Book", "Tally", "I-Form", "AI Letter"])]
            _lu_items = [m for m in allowed_menus if any(k in m for k in ["Loading", "Unloading"])]
            _oth_items = [m for m in allowed_menus if m not in _acc_items and m not in _lu_items]

            if st.session_state.active_srv_cat is None:
                # Level 1: Sirf Main Category Boxes
                st.markdown("#### Services")
                cats = []
                if _acc_items: cats.append(("Accounts", "💼\nAccounts"))
                if _lu_items:
                    st.markdown("#### 🚛 Loading / Unloading")
                ...
                            st.rerun()

            if _oth_items:
                st.markdown("#### 👷 Staff & Other")
                ...
                            st.rerun()
                for i in range(0, len(cats), 2):
                    cols = st.columns(2)
                    for j in range(2):
                        if i + j < len(cats):
                            c_key, c_lbl = cats[i + j]
                            with cols[j]:
                                st.markdown('<span id="srv-grid-anchor"></span>', unsafe_allow_html=True)
                                if st.button(c_lbl, use_container_width=True, key=f"cat_{c_key}"):
                                    st.session_state.active_srv_cat = c_key
                                    st.rerun()
            else:
                # Level 2: Selected Category ke andar 2x2 Sub-Boxes
                if st.button("⬅ Back to Services", key="back_to_cats"):
                    st.session_state.active_srv_cat = None
                    st.rerun()

                if st.session_state.active_srv_cat == "Accounts":
                    st.markdown("#### 💼 Accounts")
                    show_items = _acc_items
                elif st.session_state.active_srv_cat == "Loading":
                    st.markdown("#### 🚛 Loading / Unloading")
                    show_items = _lu_items
                else:
                    st.markdown("#### 👷 Staff & Other")
                    show_items = _oth_items

                for i in range(0, len(show_items), 2):
                    cols = st.columns(2)
                    for j in range(2):
                        if i + j < len(show_items):
                            m_label = show_items[i + j]
                            with cols[j]:
                                st.markdown('<span id="srv-grid-anchor"></span>', unsafe_allow_html=True)
                                if st.button(m_label, use_container_width=True, key=f"srv_box_{i+j}"):
                                    st.session_state.active_work_menu = m_label
                                    st.rerun()
            if _lu_items:
                st.markdown("#### 🚛 Loading / Unloading")
                c_lu = st.columns(2)
                for i, m_label in enumerate(_lu_items):
                    with c_lu[i % 2]:
                        if st.button(m_label, use_container_width=True, key=f"srv_lu_{i}"):
                            st.session_state.active_work_menu = m_label
                            st.rerun()

            if _oth_items:
                st.markdown("#### 👷 Staff & Other")
                c_oth = st.columns(2)
                for i, m_label in enumerate(_oth_items):
                    with c_oth[i % 2]:
                        if st.button(m_label, use_container_width=True, key=f"srv_oth_{i}"):
                            st.session_state.active_work_menu = m_label
                            st.rerun()
        else:
            if st.button("⬅ Back to Services", key="back_to_services"):
                st.session_state.active_work_menu = None
                st.rerun()
            menu = st.session_state.active_work_menu

            if menu == "📋 I-Form / J-Form":
                render_ij_form_portal(active_firm, f_code)
            elif menu == "🌾 CMR Account":
                render_cmr_portal(active_firm, f_code)
            elif menu == "🧾 Purchase Bill Scanner":
                render_purchase_portal(active_firm)
            elif menu == "📝 AI Letter Pad":
                render_letterhead_ai(active_firm)
            elif menu == "⬆️ Loading (लदाई)":
                render_munim_portal(active_firm, fixed_mode="Loading (लदाई)")
            elif menu == "⬇️ Unloading (उतराई)":
                render_munim_portal(active_firm, fixed_mode="Unloading (उतराई)")
            elif menu == "👷 Labour Hisab":
                render_labour_portal(active_firm)
            elif menu == "🕒 Attendance":
                render_attendance_portal(active_firm)
            elif menu == "📄 Create Tax Invoice":
                SALE_FOLDER = "sale_bills"
                os.makedirs(SALE_FOLDER, exist_ok=True)
                st.subheader(f"New Invoice — {active_firm} (Sheet: {bills_tab})")
                c1, c2, c3 = st.columns(3)
                with c1:
                    inv_no = st.text_input("Invoice No.", value=FIRMS[active_firm]["prefix"] + "001")
                    inv_date = st.date_input("Invoice Date", value=date.today())
                    mode = st.selectbox("Mode", ["CREDIT", "CASH"])
                with c2:
                    party_name = st.text_input("Party Name")
                    address = st.text_area("Party Address", height=100)
                with c3:
                    state_code = st.text_input("State Code", value="06")
                    gstin = st.text_input("Party GSTIN")
                    station_to = st.text_input("Station To")
                c4, c5, c6 = st.columns(3)
                with c4:
                    truck_no = st.text_input("Truck No.")
                    particulars = st.text_input("Particulars", value="RICE S/F HSN CODE 100630")
                with c5:
                    bags = st.number_input("Bags", min_value=1, value=95)
                    weight = st.number_input("Weight (Qtl)", min_value=0.01, value=38.80, format="%.2f")
                with c6:
                    rate = st.number_input("Rate (₹)", min_value=1.0, value=2060.0, format="%.2f")
                    tax_type = st.selectbox("GST", ["Exempt (0%)", "CGST + SGST (5%)", "IGST (5%)"])

                sale_slip = st.file_uploader("📎 Optional: Sale Bill / Kata Parchi Photo ya PDF upload karein", type=["jpg", "jpeg", "png", "pdf"], key="sale_bill_upload")
                sub_total = round(weight * rate, 2)
                sgst = cgst = round(sub_total * 0.025, 2) if tax_type == "CGST + SGST (5%)" else 0.0
                igst = round(sub_total * 0.05, 2) if tax_type == "IGST (5%)" else 0.0
                tax_amount = sgst + cgst + igst
                grand_total = round(sub_total + tax_amount)
                words = amount_in_words(grand_total)
                st.info(f"**Sub Total:** ₹{sub_total:,.2f} | **Tax:** ₹{tax_amount:,.2f} | **Grand Total:** ₹{grand_total:,.2f} ({words})")
                if st.button("Save Invoice & Generate Excel", type="primary"):
                    if party_name:
                        sale_fname = ""
                        if sale_slip is not None:
                            ext = os.path.splitext(sale_slip.name)[1] or ".jpg"
                            sale_fname = f"{f_code}_{re.sub(r'[^A-Za-z0-9_-]', '', inv_no)}{ext}"
                            with open(os.path.join(SALE_FOLDER, sale_fname), "wb") as sf:
                                sf.write(sale_slip.getvalue())
                        append_sheet(bills_tab, [inv_no, str(inv_date), mode, party_name.upper(), address, state_code, gstin.upper(), station_to.upper(), truck_no.upper(), particulars, int(bags), float(weight), float(rate), tax_type, float(tax_amount), float(grand_total), sale_fname])
                        st.success(f"Saved {inv_no} directly to {bills_tab}!")
                        b_data = {'inv_no': inv_no, 'inv_date': inv_date.strftime("%d/%b/%Y"), 'mode': mode, 'party_name': party_name.upper(), 'address': address, 'state_code': state_code, 'gstin': gstin.upper(), 'station_to': station_to.upper(), 'truck_no': truck_no.upper(), 'particulars': particulars, 'bags': bags, 'weight': weight, 'rate': rate, 'sub_total': sub_total, 'sgst': sgst, 'cgst': cgst, 'igst': igst, 'grand_total': grand_total, 'words': words}
                        st.download_button("📥 Download Excel Bill", data=generate_shiva_excel(b_data, active_firm), file_name=f"Bill_{inv_no.replace('/', '_')}.xlsx", type="primary")

            elif menu == "🏦 Banking & PDF Statement":
                st.subheader(f"Banking — {active_firm} (Sheet: {pay_tab})")
                tab1, tab2 = st.tabs(["Record Receipt", "AI Bank Statement Reader"])
                with tab1:
                    bills_df = load_sheet(bills_tab)
                    parties = bills_df['party_name'].unique().tolist() if not bills_df.empty else ["No Parties"]
                    with st.form("pay_f"):
                        p_date = st.date_input("Date", value=date.today())
                        p_party = st.selectbox("Party", parties)
                        p_amt = st.number_input("Amount (₹)", min_value=1.0)
                        p_bank = st.text_input("Bank Account", value=FIRMS[active_firm]["bank"])
                        p_rem = st.text_input("UTR / Remarks")
                        if st.form_submit_button("Save Receipt", type="primary"):
                            append_sheet(pay_tab, [str(p_date), p_party, float(p_amt), p_bank, p_rem])
                            st.success(f"Receipt saved directly to {pay_tab}!")
                with tab2:
                    up_f = st.file_uploader("Upload Bank Statement (PDF/Excel/CSV/Image)", type=["pdf", "xlsx", "xls", "csv", "jpg", "jpeg", "png"])
                    if up_f:
                        if up_f.name.lower().endswith(('.pdf', '.jpg', '.jpeg', '.png')):
                            if st.button("🤖 AI se Statement Read Karein", type="primary"):
                                with st.spinner("AI transactions nikaal raha hai..."):
                                    try:
                                        client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                                        mime = up_f.type or ("application/pdf" if up_f.name.lower().endswith('.pdf') else "image/jpeg")
                                        prompt = """Extract all bank transactions from this statement. Return ONLY a valid JSON array of objects with keys: Date, Narration, Debit, Credit, Balance. Use 0 for empty numeric values."""
                                        resp = client.models.generate_content(
                                            model="gemini-3.5-flash-lite",
                                            contents=[prompt, types.Part.from_bytes(data=up_f.getvalue(), mime_type=mime)]
                                        )
                                        raw = resp.text.strip()
                                        if raw.startswith("```"):
                                            raw = raw.split("```")[1]
                                            if raw.startswith("json"): raw = raw[4:]
                                        stmt_df = pd.DataFrame(json.loads(raw.strip()))
                                        st.dataframe(stmt_df, use_container_width=True)
                                        st.download_button("📥 Download Extracted CSV", data=stmt_df.to_csv(index=False).encode("utf-8-sig"), file_name="bank_statement_ai.csv", mime="text/csv")
                                    except Exception as e:
                                        st.error(f"AI Statement Read Error: {e}")
                        else:
                            st.dataframe(pd.read_csv(up_f) if up_f.name.endswith('.csv') else pd.read_excel(up_f), use_container_width=True)

            elif menu == "📒 Party Ledger":
                SALE_FOLDER = "sale_bills"
                os.makedirs(SALE_FOLDER, exist_ok=True)
                st.subheader(f"Party Ledger — {active_firm} ({bills_tab} & {pay_tab})")
                bills_df = load_sheet(bills_tab)
                pay_df = load_sheet(pay_tab)
                if not bills_df.empty:
                    bills_df['total_amount'] = pd.to_numeric(bills_df['total_amount'], errors='coerce').fillna(0)
                    sel_p = st.selectbox("Select Party", bills_df['party_name'].unique())
                    pb = bills_df[bills_df['party_name'] == sel_p]
                    pp = pay_df[pay_df['party_name'] == sel_p] if not pay_df.empty else pd.DataFrame()
                    tot_b = pb['total_amount'].sum()
                    tot_p = pd.to_numeric(pp['amount'], errors='coerce').fillna(0).sum() if not pp.empty else 0.0
                    c1, c2, c3 = st.columns(3)
                    c1.metric("Total Billed", f"₹{tot_b:,.2f}")
                    c2.metric("Total Received", f"₹{tot_p:,.2f}")
                    c3.metric("Balance Pending", f"₹{tot_b - tot_p:,.2f}")
                    for idx, row in pb.iterrows():
                        st.write(f"**{row['inv_no']}** | {row['inv_date']} | Truck: {row['truck_no']} | ₹{row['total_amount']:,.2f}")
                        sub_t = round(float(row['weight']) * float(row['rate']), 2)
                        b_data = {'inv_no': row['inv_no'], 'inv_date': row['inv_date'], 'mode': row['mode'], 'party_name': row['party_name'], 'address': row['address'], 'state_code': row['state_code'], 'gstin': row['gstin'], 'station_to': row['station_to'], 'truck_no': row['truck_no'], 'particulars': row['particulars'], 'bags': int(float(row['bags'])), 'weight': float(row['weight']), 'rate': float(row['rate']), 'sub_total': sub_t, 'sgst': 0, 'cgst': 0, 'igst': 0, 'grand_total': row['total_amount'], 'words': amount_in_words(row['total_amount'])}
                        sale_fname = str(row.iloc[16]).strip() if len(row) > 16 else ""
                        sale_fpath = os.path.join(SALE_FOLDER, sale_fname)
                        col1, col2, col3 = st.columns([2, 1, 5])
                        with col1:
                            st.download_button(f"📥 Excel {row['inv_no']}", data=generate_shiva_excel(b_data, active_firm), file_name=f"Bill_{str(row['inv_no']).replace('/', '_')}.xlsx", key=f"d_{idx}", type="primary")
                        with col2:
                            if sale_fname and sale_fname != "None" and os.path.exists(sale_fpath):
                                with st.popover("👁️", help="Sale bill photo/PDF dekhein"):
                                    if sale_fname.lower().endswith((".jpg", ".jpeg", ".png")):
                                        st.image(sale_fpath, caption=sale_fname, use_container_width=True)
                                    with open(sale_fpath, "rb") as sf:
                                        st.download_button("📥 Open / Download", sf.read(), file_name=sale_fname, key=f"sale_eye_{idx}")
                        with col3:
                            if is_owner and st.button(f"🗑️ Delete {row['inv_no']}", key=f"x_{idx}"):
                                delete_bill_sheet(bills_tab, row['inv_no'])
                                st.rerun()
                        st.divider()
                else:
                    st.info(f"No bills recorded yet in {bills_tab}.")

            elif menu == "📒 Cash Book / Day Book (रोकड़ बही)":
                st.title("📒 Cash Book / Day Book (रोकड़ बही)")
                HEADERS = ["Date (तारीख)", "Party / Person Name (किस से आए / किसको गए)", "Type (प्रकार)", "Mode (माध्यम / कैसे आए)", "Amount ₹ (कितने आए / गए)", "Running Balance ₹ (शेष राशि)", "Remarks (विवरण / नोट)"]
                sheet_name = "Day_Book"
                df = load_sheet(sheet_name)
                if df.empty or len(df.columns) < 7:
                    df = pd.DataFrame(columns=HEADERS)
                col_date, col_party, col_type, col_mode, col_amt, col_bal, col_rem = HEADERS
                last_balance = float(pd.to_numeric(df[col_bal], errors="coerce").dropna().iloc[-1]) if (not df.empty and not pd.to_numeric(df[col_bal], errors="coerce").dropna().empty) else 0.0

                with st.expander("➕ Nayi Entry Jodein / नई एंट्री जोड़ें", expanded=True):
                    with st.form("day_book_form", clear_on_submit=True):
                        c1, c2 = st.columns(2)
                        with c1:
                            entry_date = st.date_input("Date (तारीख)", value=pd.Timestamp.today())
                            entry_type = st.selectbox("Type (प्रकार)", ["Deposit (जमा)", "Paid (नामे / भुगतान)"])
                        with c2:
                            pay_mode = st.selectbox("Mode (माध्यम / कैसे आए)", ["Cash (नकद)", "Bank (बैंक)"])
                            amount = st.number_input("Amount ₹ (कितने आए / गए)", min_value=0.0, step=100.0, format="%.2f")
                        party_name = st.text_input("Party / Person Name (किस से आए / किसको गए)")
                        remarks = st.text_input("Remarks (विवरण / नोट)")
                        if st.form_submit_button("💾 Save Entry / सेव करें", use_container_width=True):
                            if amount > 0 and party_name.strip():
                                new_balance = last_balance + float(amount) if entry_type == "Deposit (जमा)" else last_balance - float(amount)
                                append_sheet(sheet_name, [str(entry_date), party_name.strip(), entry_type, pay_mode, float(amount), round(new_balance, 2), remarks.strip()])
                                st.success(f"✅ Entry save ho gayi! Naya Balance: ₹{new_balance:,.2f}")
                                st.rerun()
                            else:
                                st.error("Amount aur Party Name zaroori hain!")

                if not df.empty:
                    df[col_amt] = pd.to_numeric(df[col_amt], errors="coerce").fillna(0.0)
                    df[col_date] = pd.to_datetime(df[col_date], errors="coerce").dt.date
                    df["Signed_Amt"] = df.apply(lambda r: r[col_amt] if r[col_type] == "Deposit (जमा)" else -r[col_amt], axis=1)
                    df[col_bal] = df["Signed_Amt"].cumsum().round(2)
                    st.dataframe(df.drop(columns=["Signed_Amt"]), use_container_width=True, hide_index=True)

            elif menu == "📑 Tally.ERP 9 Data & XML":
                st.subheader(f"Tally.ERP 9 - {active_firm}")
                tab_t1, tab_t2 = st.tabs(["Upload Tally.ERP 9 Data (Search Ledger)", "Export Firm Tally.ERP 9 XML"])
                with tab_t1:
                    t_file = st.file_uploader("Upload Tally.ERP 9 Export (.xlsx / .csv)", type=["xlsx", "xls", "csv"])
                    if t_file:
                        t_df = pd.read_csv(t_file) if t_file.name.endswith('.csv') else pd.read_excel(t_file)
                        sq = st.text_input("Search Party / Voucher / Amount:")
                        st.dataframe(t_df[t_df.astype(str).apply(lambda x: x.str.contains(sq, case=False, na=False)).any(axis=1)] if sq else t_df, use_container_width=True)
                with tab_t2:
                    bills_df = load_sheet(bills_tab)
                    if not bills_df.empty:
                        xml = "<ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>Vouchers</REPORTNAME></REQUESTDESC><REQUESTDATA>"
                        for _, r in bills_df.iterrows():
                            dt = str(r['inv_date']).replace("-", "")
                            xml += f"<TALLYMESSAGE><VOUCHER VCHTYPE='Sales' ACTION='Create'><DATE>{dt}</DATE><VOUCHERNUMBER>{r['inv_no']}</VOUCHERNUMBER><PARTYLEDGERNAME>{r['party_name']}</PARTYLEDGERNAME><ALLLEDGERENTRIES.LIST><LEDGERNAME>{r['party_name']}</LEDGERNAME><ISDEEMEDPOSITIVE>Yes</ISDEEMEDPOSITIVE><AMOUNT>-{r['total_amount']}</AMOUNT></ALLLEDGERENTRIES.LIST><ALLLEDGERENTRIES.LIST><LEDGERNAME>Sales Account</LEDGERNAME><ISDEEMEDPOSITIVE>No</ISDEEMEDPOSITIVE><AMOUNT>{r['total_amount']}</AMOUNT></ALLLEDGERENTRIES.LIST></VOUCHER></TALLYMESSAGE>"
                        xml += "</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"
                        st.download_button(f"📥 Download {f_code} Tally XML", data=xml.encode('utf-8'), file_name=f"{f_code}_Tally_ERP9.xml", mime="application/xml", type="primary")

# ================= SINGLE FIXED BOTTOM NAVIGATION BAR =================
nav_c1, nav_c2, nav_c3 = st.columns(3)
with nav_c1:
    st.markdown('<span id="bottom-nav-anchor"></span>', unsafe_allow_html=True)
    if st.button("🏠 Home", use_container_width=True, type="primary" if st.session_state.nav_tab == "Home" else "secondary", key="nav_home"):
        st.session_state.nav_tab = "Home"
        st.rerun()
with nav_c2:
    if st.button("📋 Services", use_container_width=True, type="primary" if st.session_state.nav_tab == "Work" else "secondary", key="nav_work"):
        st.session_state.nav_tab = "Work"
        st.rerun()
with nav_c3:
    if st.button("⚙️ Settings", use_container_width=True, type="primary" if st.session_state.nav_tab == "Settings" else "secondary", key="nav_settings"):
        st.session_state.nav_tab = "Settings"
        st.rerun()
