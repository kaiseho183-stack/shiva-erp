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
# --- MAINTENANCE MODE SWITCH ---
MAINTENANCE_MODE = True  # Kaam poora hone par ise False kar dena

if MAINTENANCE_MODE:
    st.markdown(
        """
        <div style="text-align:center; padding:80px 20px; font-family:sans-serif;">
            <h1 style="color:#007958; font-size:32px; margin-bottom:10px;">🛠️ App Under Maintenance</h1>
            <h3 style="color:#111827; margin-bottom:8px;">Shiva Group ERP</h3>
            <p style="color:#4b5563; font-size:16px;">
                System update aur design improvement chal raha hai.<br>
                Kripya kuch der baad dobara koshish karein.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()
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

    /* Clean light app background */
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
                            st.success(f"📧 Master Bypass OTP `{receiver}` par bhej diya gaya hai!")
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
                        st.error(f"⛔ '{sel_user}' abhi kisi aur device par login hai!")
                    elif sel_user == "Vivek Sharma (Owner)":
                        otp = str(random.randint(100000, 999999))
                        receiver = st.secrets.get("OTP_RECEIVER_EMAIL", "viveksharma61270@gmail.com")
                        try:
                            send_login_otp(receiver, otp)
                            st.session_state.pending_otp = otp
                            st.session_state.pending_otp_time = time.time()
                            st.session_state.pending_user = sel_user
                            st.session_state.pending_role = role
                            st.success(f"📧 OTP `{receiver}` par bhej diya gaya hai!")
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

# --- Gemini-Style Clean Floating AI Assistant ---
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
        width: 50px !important;
        height: 50px !important;
        min-width: 50px !important;
        max-width: 50px !important;
        border-radius: 50% !important;
        padding: 0 !important;
        background: linear-gradient(135deg, #065f46 0%, #10b981 100%) !important;
        color: #ffffff !important;
        font-size: 20px !important;
        box-shadow: 0 8px 24px rgba(6, 95, 70, 0.45) !important;
        border: 2.5px solid #ffffff !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
    }
    div[data-testid="stPopover"] button svg { display: none !important; }
    div[data-testid="stPopover"] button[aria-expanded="true"] {
        background: linear-gradient(135deg, #dc2626 0%, #ef4444 100%) !important;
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
        system_info = "Aap Shiva Group RiceMill ERP ke AI Help Assistant hain. Simple Hindi ya Hinglish mein chhote, clear jawab dein."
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
            st.session_state.ai_chat.append({"role": "assistant", "content": "⏱️ Chat end ho gayi hai. Naya sawaal poochhne ke liye message bhejein."})
            st.session_state.ai_chat_ended = True
        elif idle >= 120 and not st.session_state.ai_reminder_sent:
            st.session_state.ai_chat.append({"role": "assistant", "content": "👋 Kya aapko aur koi madad chahiye?"})
            st.session_state.ai_reminder_sent = True

    chat_box = st.container(height=240, border=False)
    with chat_box:
        if not st.session_state.ai_chat:
            st.markdown('<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:14px;padding:10px 13px;font-size:13px;color:#1e293b;"><b>Namaste! 🙏</b><br>RiceMill ERP mein koi bhi madad yahan poochein.</div>', unsafe_allow_html=True)
        for msg in st.session_state.ai_chat:
            safe_text = html.escape(msg["content"]).replace("\n", "<br>")
            if msg["role"] == "user":
                st.markdown(f'<div style="display:flex;justify-content:flex-end;margin:6px 0;"><div style="background:#007958;color:#fff;border-radius:14px 14px 4px 14px;padding:8px 12px;max-width:85%;font-size:13px;">{safe_text}</div></div>', unsafe_allow_html=True)
            else:
                st.markdown(f'<div style="display:flex;justify-content:flex-start;margin:6px 0;"><div style="background:#f1f5f9;color:#1e293b;border:1px solid #e2e8f0;border-radius:14px 14px 14px 4px;padding:8px 12px;max-width:88%;font-size:13px;">{safe_text}</div></div>', unsafe_allow_html=True)

with st.popover("💬", help="AI Help Assistant"):
    st.markdown('<div style="font-size:15px;font-weight:700;color:#064e3b;">🌾 RiceMill AI Help</div>', unsafe_allow_html=True)
    ai_chat_timer_view()
    user_input = st.chat_input("Ask RiceMill AI...", key="ai_chat_input", accept_audio=True)
    if user_input:
        if getattr(user_input, "audio", None) is not None:
            audio_bytes = user_input.audio.read()
            if audio_bytes:
                st.session_state.ai_last_active = time.time()
                st.session_state.ai_chat.append({"role": "user", "content": "🎤 [Voice Message]"})
                try:
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    response = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=["Is voice message ka jawab simple Hindi/Hinglish mein dein.", types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav")]
                    )
                    reply = response.text
                except Exception as e:
                    reply = f"Voice samajhne mein dikkat aayi: {e}"
                st.session_state.ai_chat.append({"role": "assistant", "content": reply})
                st.rerun()
        elif getattr(user_input, "text", None):
            ask_erp_ai(user_input.text)
            @st.cache_data(ttl=60, show_spinner=False)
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

if "offline_queue" not in st.session_state:
    st.session_state.offline_queue = []

def sync_offline_queue():
    if not st.session_state.offline_queue:
        return
    remaining, synced_count = [], 0
    for item in st.session_state.offline_queue:
        try:
            res = requests.get(SHEET_API_URL, params={"action": "append", "sheet": item["sheet"], "row": json.dumps(item["row"])}, timeout=8)
            if res.status_code == 200:
                synced_count += 1
            else:
                remaining.append(item)
        except Exception:
            remaining.append(item)
    st.session_state.offline_queue = remaining
    if synced_count > 0:
        st.cache_data.clear()
        st.toast(f"✅ {synced_count} offline entries auto-upload ho gayi!", icon="☁️")

def append_sheet(sheet_name, row_list):
    sync_offline_queue()
    try:
        res = requests.get(SHEET_API_URL, params={"action": "append", "sheet": sheet_name, "row": json.dumps(row_list)}, timeout=10)
        if res.status_code == 200:
            st.cache_data.clear()
            return True
        raise Exception("Server busy")
    except Exception:
        st.session_state.offline_queue.append({"sheet": sheet_name, "row": row_list})
        st.warning("📡 Internet weak/offline hai! Entry safe rakh li gayi hai.")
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
    safe_write(ws, 'C22', str(data['particulars']).replace("(Non-Branded Rice)", "").strip())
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
    rice_bags = paddy_bags = 0
    if not df_l.empty and "bags" in df_l.columns:
        df_l["bags_n"] = pd.to_numeric(df_l["bags"], errors="coerce").fillna(0)
        item_col = df_l["item"].astype(str).str.lower() if "item" in df_l.columns else pd.Series([""] * len(df_l))
        rice_bags = int(df_l[item_col.str.contains("rice|chawal|चावल", na=False)]["bags_n"].sum())
        paddy_bags = int(df_l[item_col.str.contains("paddy|jeeri|जीरी|धान", na=False)]["bags_n"].sum())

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
                    <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:4px 10px; border-radius:20px;">{rice_bags + paddy_bags:,} Bags</span>
                </div>
                <div class="grid-2x2">
                    <div class="stat-box">
                        <div class="stat-lbl">TOTAL RICE</div>
                        <div class="stat-val">{rice_bags:,}</div>
                    </div>
                    <div class="stat-box">
                        <div class="stat-lbl">TOTAL PADDY</div>
                        <div class="stat-val-dark">{paddy_bags:,}</div>
                    </div>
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
                <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:4px 10px; border-radius:20px;">{rice_bags + paddy_bags:,} Bags</span>
            </div>
            <div class="grid-2x2">
                <div class="stat-box"><div class="stat-lbl">TOTAL RICE</div><div class="stat-val">{rice_bags:,}</div></div>
                <div class="stat-box"><div class="stat-lbl">TOTAL PADDY</div><div class="stat-val-dark">{paddy_bags:,}</div></div>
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
    if st.button("🔄 Sync Master Data", use_container_width=True, key="set_sync_btn"):
        st.cache_data.clear()
        st.toast("✅ Data synced from Google Sheets!", icon="☁️")
        st.rerun()
    if "vivek" in _u:
        with st.expander("🔐 User Session & Lock Control (Vivek Sharma Only)", expanded=False):
            target_u = st.selectbox("Select Staff to Lock / Unlock", list(USERS.keys()), key="owner_lock_sel")
            c_l1, c_l2 = st.columns(2)
            with c_l1:
                if st.button("🔒 Lock User", use_container_width=True):
                    get_blocked_users().add(target_u)
                    get_active_sessions().pop(target_u, None)
                    st.warning(f"🔒 {target_u} lock & logout ho gaya!")
            with c_l2:
                if st.button("🔓 Unlock User", use_container_width=True):
                    get_blocked_users().discard(target_u)
                    get_active_sessions().pop(target_u, None)
                    get_logout_cooldowns().pop(target_u, None)
                    st.success(f"🔓 {target_u} unlock ho gaya.")
    with st.expander("📱 Install Mobile App (Android / iPhone)"):
        st.markdown("* **Android (Chrome):** Upar **3 dots (⋮)** → **Add to Home screen**\n* **iPhone (Safari):** Neeche **Share icon (⬆️)** → **Add to Home Screen**")
    if st.button("🚪 Logout", use_container_width=True, type="primary", key="set_logout_btn"):
        _s = get_active_sessions()
        if _s.get(st.session_state.user) == st.session_state.session_token:
            _s.pop(st.session_state.user, None)
        get_logout_cooldowns()[st.session_state.user] = time.time() + RELOGIN_COOLDOWN_SECONDS
        st.session_state.user = None
        st.query_params.clear()
        st.rerun()

# ================= MODULE FUNCTIONS (I-FORM, CMR, PURCHASE, LOADING, LABOUR, ATTENDANCE, LETTERHEAD) =================
def render_ij_form_portal(firm_name, f_code):
    st.subheader(f"📋 {firm_name} — I-Form / J-Form")
    sheet_name = f"{f_code}_ij_form"
    with st.form("ij_form_entry", clear_on_submit=True):
        ij_date = st.date_input("Date / तारीख", value=date.today())
        form_type = st.selectbox("Form Type", ["I-Form", "J-Form"])
        form_no = st.text_input("Form No. / नंबर")
        party_name = st.text_input("Party / Farmer / Arhtiya Name")
        mandi = st.text_input("Mandi / मंडी")
        crop = st.text_input("Crop / फसल", value="Paddy")
        bags = st.number_input("Bags / कट्टे", min_value=0, value=0)
        weight_qtl = st.number_input("Weight (Qtl)", min_value=0.0, step=0.1, format="%.2f")
        amount = st.number_input("Amount (₹)", min_value=0.0, step=100.0, format="%.2f")
        remarks = st.text_input("Remarks / विवरण (Optional)")
        if st.form_submit_button("💾 Save I-Form / J-Form", type="primary", use_container_width=True):
            if form_no.strip() and party_name.strip():
                append_sheet(sheet_name, [str(ij_date), form_type, form_no.strip(), party_name.strip().upper(), mandi.strip().upper(), crop.strip(), int(bags), float(weight_qtl), float(amount), remarks.strip(), st.session_state.user])
                st.success(f"✅ {form_type} ({form_no}) saved!")
                st.rerun()
            else:
                st.warning("⚠️ Form No. aur Party Name zaroori hain!")
    df_ij = load_sheet(sheet_name)
    if not df_ij.empty:
        st.dataframe(df_ij, use_container_width=True)

def render_cmr_portal(firm_name, f_code):
    st.subheader(f"🌾 {firm_name} — CMR Account")
    sheet_name = f"{f_code}_cmr"
    with st.form("cmr_entry_form", clear_on_submit=True):
        cmr_date = st.date_input("Date / तारीख", value=date.today())
        entry_kind = st.selectbox("Type / प्रकार", ["Paddy Allocation", "CMR Rice Delivery (FCI)", "FRK Issued", "Broken / Other"])
        lot_no = st.text_input("Lot / Stack / AC Note No.")
        agency = st.selectbox("Agency", ["HAFED", "FCI", "DFSC", "HSWC", "Other"])
        truck_no = st.text_input("Truck No. / गाड़ी नंबर")
        bags = st.number_input("Bags / कट्टे", min_value=0, value=0)
        weight_qtl = st.number_input("Weight (Qtl)", min_value=0.0, step=0.1, format="%.2f")
        moisture = st.number_input("Moisture %", min_value=0.0, max_value=30.0, value=14.0, step=0.1)
        remarks = st.text_input("Remarks / विवरण")
        if st.form_submit_button("💾 Save CMR Entry", type="primary", use_container_width=True):
            if weight_qtl > 0:
                append_sheet(sheet_name, [str(cmr_date), entry_kind, lot_no.strip(), agency, truck_no.strip().upper(), int(bags), float(weight_qtl), float(moisture), remarks.strip(), st.session_state.user])
                st.success("✅ CMR Entry saved!")
                st.rerun()
            else:
                st.warning("⚠️ Weight (Qtl) 0 se zyada hona chahiye!")
    df_cmr = load_sheet(sheet_name)
    if not df_cmr.empty:
        st.dataframe(df_cmr, use_container_width=True)

def render_purchase_portal(firm_name):
    st.subheader(f"🧾 {firm_name} — Purchase Bill Scanner")
    BILL_FOLDER = "purchase_bills"
    os.makedirs(BILL_FOLDER, exist_ok=True)
    uploaded_bill = st.file_uploader("Upload Bill (Photo/PDF)", type=["jpg", "jpeg", "png", "pdf"], key="pur_up")
    with st.form("purchase_form"):
        p_date = st.date_input("Bill Date", value=date.today())
        p_no = st.text_input("Bill No.")
        p_party = st.text_input("Supplier Name")
        p_gstin = st.text_input("Supplier GSTIN")
        p_item = st.text_input("Item", value="Paddy / Rice")
        p_bags = st.number_input("Bags", min_value=0, value=0)
        p_wt = st.number_input("Weight (Qtl)", min_value=0.0, value=0.0)
        p_rate = st.number_input("Rate (₹)", min_value=0.0, value=0.0)
        p_taxable = st.number_input("Taxable Amount (₹)", min_value=0.0, value=0.0)
        p_gst = st.number_input("GST Amount (₹)", min_value=0.0, value=0.0)
        p_total = st.number_input("Total Bill Amount (₹)", min_value=0.0, value=0.0)
        p_rem = st.text_input("Remarks")
        if st.form_submit_button("💾 Save Purchase Entry", type="primary", use_container_width=True):
            if p_party and p_total > 0:
                saved_fname = ""
                if uploaded_bill is not None:
                    ext = os.path.splitext(uploaded_bill.name)[1] or ".jpg"
                    saved_fname = f"{firm_name[:4]}_{p_date}_{re.sub(r'[^A-Za-z0-9_-]', '', p_no or 'NOBILL')}{ext}"
                    with open(os.path.join(BILL_FOLDER, saved_fname), "wb") as f:
                        f.write(uploaded_bill.getvalue())
                append_sheet("purchase", [firm_name, str(p_date), p_no, p_party.upper(), p_gstin.upper(), p_item, p_bags, p_wt, p_rate, p_taxable, p_gst, p_total, saved_fname, p_rem, st.session_state.user])
                st.success("✅ Purchase entry saved!")
                st.rerun()
            else:
                st.error("⚠️ Supplier Name aur Total Bill Amount zaroori hain.")
    df_p = load_sheet("purchase", firm_name)
    if not df_p.empty:
        st.dataframe(df_p, use_container_width=True)

def render_munim_portal(firm_name, fixed_mode=None):
    st.subheader(f"{'⬆️' if fixed_mode == 'Loading (लदाई)' else '⬇️'} {firm_name} — {fixed_mode or 'Loading / Unloading'}")
    SLIP_FOLDER = "loading_slips"
    os.makedirs(SLIP_FOLDER, exist_ok=True)
    k_sfx = "ld" if fixed_mode == "Loading (लदाई)" else "ul"
    uploaded_slip = st.file_uploader("Parchi Upload (Optional)", type=["jpg", "jpeg", "png"], key=f"lu_slip_{k_sfx}")
    with st.form(f"munim_form_{k_sfx}"):
        m_date = st.date_input("Date / दिनांक", value=date.today())
        m_type = fixed_mode or st.selectbox("Type / प्रकार", ["Loading (लदाई)", "Unloading (उतराई)"])
        m_party = st.text_input("Party Name / पार्टी का नाम")
        m_truck = st.text_input("Truck No. / गाड़ी नंबर")
        m_item = st.selectbox("Item / माल", ["Paddy (धान / जीरी)", "Rice (चावल)", "Other"])
        m_bags = st.number_input("Bags / बोरी-कट्टा", min_value=0, value=0)
        m_wt = st.number_input("Weight (Qtl) / वज़न", min_value=0.0, value=0.0)
        m_rem = st.text_input("Remarks / विवरण")
        if st.form_submit_button("💾 Save Entry", type="primary", use_container_width=True):
            if m_party and m_truck and m_bags > 0 and m_wt > 0:
                slip_filename = ""
                if uploaded_slip is not None:
                    ext = os.path.splitext(uploaded_slip.name)[1] or ".jpg"
                    slip_filename = f"{firm_name[:4]}_{m_date}_{re.sub(r'[^A-Za-z0-9]', '', m_truck)}{ext}"
                    with open(os.path.join(SLIP_FOLDER, slip_filename), "wb") as f:
                        f.write(uploaded_slip.getvalue())
                append_sheet("loading", [firm_name, str(m_date), st.session_state.user, m_type, m_party.upper(), m_truck.upper(), m_item, m_bags, m_wt, m_rem, slip_filename])
                st.success("✅ Entry save ho gayi!")
                st.rerun()
            else:
                st.warning("Party, Truck No., Bags aur Weight bharna zaroori hai.")
    df_l = load_sheet("loading", firm_name)
    if not df_l.empty:
        if fixed_mode and "type" in df_l.columns:
            df_l = df_l[df_l["type"].astype(str) == fixed_mode].copy()
        st.dataframe(df_l.tail(25).iloc[::-1], use_container_width=True)

def render_labour_portal(firm_name):
    st.subheader(f"👷 {firm_name} — Labour Hisab")
    df_lab = load_sheet("labour", firm_name)
    existing_t = df_lab['thekedar'].unique().tolist() if (not df_lab.empty and 'thekedar' in df_lab.columns) else ["Madho", "Devram Yadav", "Om Prakash Kumar"]
    l_date = st.date_input("Date / दिनांक", value=date.today())
    t_choice = st.selectbox("Select Thekedar", ["+ Add New"] + existing_t)
    thekedar = st.text_input("New Thekedar Name") if t_choice == "+ Add New" else t_choice
    work_type = st.selectbox("Work Type", list(LABOUR_RATES.keys()))
    bag_type = st.selectbox("Bag Category", list(LABOUR_RATES[work_type].keys()))
    rate = LABOUR_RATES[work_type][bag_type]
    bags = st.number_input("Total Bags", min_value=1, value=200)
    total_amt = round(bags * rate, 2)
    st.info(f"**Rate:** ₹{rate:.2f} | **Total:** ₹{total_amt:,.2f}")
    l_rem = st.text_input("Truck No. / Remarks")
    if st.button("💾 Save Labour Entry", type="primary", use_container_width=True):
        if thekedar:
            append_sheet("labour", [firm_name, str(l_date), st.session_state.user, thekedar.strip().title(), work_type, bag_type, int(bags), float(rate), float(total_amt), l_rem])
            st.success(f"Saved ₹{total_amt:,.2f} for {thekedar}!")
            st.rerun()
    if not df_lab.empty:
        st.dataframe(df_lab, use_container_width=True)

def render_attendance_portal(firm_name):
    st.subheader(f"🕒 {firm_name} — Attendance & Dihadi")
    att_tab = "Attendance"
    entry_type = st.radio("Type", ["Monthly Staff", "Dihadi", "Milk", "Advance"], horizontal=True)
    with st.form("attendance_form"):
        att_date = st.date_input("Date", value=date.today())
        staff_name = st.text_input("Name / नाम")
        rate_val = st.number_input("Rate / Amount (₹)", min_value=0.0, step=50.0, value=500.0)
        qty_val = st.number_input("Qty / Days / Litre", min_value=0.25, step=0.25, value=1.0)
        status = st.selectbox("Status", ["Present", "Half Day", "Absent", "Delivered", "Advance"])
        note = st.text_input("Note")
        if st.form_submit_button("✅ Save Entry", use_container_width=True, type="primary"):
            if staff_name.strip():
                amt = round(rate_val / 30, 2) if (entry_type == "Monthly Staff" and status == "Present") else round(rate_val * qty_val, 2)
                append_sheet(att_tab, [str(att_date), firm_name, staff_name.strip(), rate_val, status, note, st.session_state.user, entry_type, qty_val, amt])
                st.success("✅ Saved!")
                st.rerun()
    df_a = load_sheet(att_tab)
    if not df_a.empty:
        st.dataframe(df_a, use_container_width=True)

def render_letterhead_ai(firm_name):
    st.subheader(f"📝 {firm_name} — AI Letter Pad")
    typed_msg = st.text_area("Rough points likhein:", height=100)
    letter_lang = st.radio("Language:", ["English (Formal)", "Hindi (औपचारिक)"], horizontal=True)
    if st.button("🤖 Generate Letter", type="primary", use_container_width=True):
        if typed_msg.strip():
            client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
            resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=f"Write a formal letter in {letter_lang} for {firm_name}. Points: {typed_msg}")
            st.session_state["draft_letter"] = resp.text.strip()
    if st.session_state.get("draft_letter"):
        st.text_area("Draft Letter:", value=st.session_state["draft_letter"], height=260)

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
        st.error("⛔ Aapke account ko is section ka access nahi hai.")
    else:
        if "active_work_menu" not in st.session_state:
            st.session_state.active_work_menu = None

        if st.session_state.active_work_menu is None or st.session_state.active_work_menu not in allowed_menus:
            # --- CATEGORIZED SERVICES (2x2 GRIDS) ---
            _acc_items = [m for m in allowed_menus if any(k in m for k in ["Invoice", "Purchase", "Banking", "Ledger", "CMR", "Day Book", "Tally", "I-Form", "AI Letter"])]
            _lu_items = [m for m in allowed_menus if any(k in m for k in ["Loading", "Unloading"])]
            _oth_items = [m for m in allowed_menus if m not in _acc_items and m not in _lu_items]

            if _acc_items:
                st.markdown("#### 💼 Accounts")
                c_acc = st.columns(2)
                for i, m_label in enumerate(_acc_items):
                    with c_acc[i % 2]:
                        if st.button(m_label, use_container_width=True, key=f"srv_acc_{i}"):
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
            if menu == "📋 I-Form / J-Form": render_ij_form_portal(active_firm, f_code)
            elif menu == "🌾 CMR Account": render_cmr_portal(active_firm, f_code)
            elif menu == "🧾 Purchase Bill Scanner": render_purchase_portal(active_firm)
            elif menu == "📝 AI Letter Pad": render_letterhead_ai(active_firm)
            elif menu == "⬆️ Loading (लदाई)": render_munim_portal(active_firm, fixed_mode="Loading (लदाई)")
            elif menu == "⬇️ Unloading (उतराई)": render_munim_portal(active_firm, fixed_mode="Unloading (उतराई)")
            elif menu == "👷 Labour Hisab": render_labour_portal(active_firm)
            elif menu == "🕒 Attendance": render_attendance_portal(active_firm)
            elif menu == "📄 Create Tax Invoice":
                st.subheader(f"New Invoice — {active_firm}")
                inv_no = st.text_input("Invoice No.", value=FIRMS[active_firm]["prefix"] + "001")
                inv_date = st.date_input("Invoice Date", value=date.today())
                mode = st.selectbox("Mode", ["CREDIT", "CASH"])
                party_name = st.text_input("Party Name")
                address = st.text_area("Party Address", height=80)
                state_code = st.text_input("State Code", value="06")
                gstin = st.text_input("Party GSTIN")
                station_to = st.text_input("Station To")
                truck_no = st.text_input("Truck No.")
                particulars = st.text_input("Particulars", value="RICE S/F HSN CODE 100630")
                bags = st.number_input("Bags", min_value=1, value=95)
                weight = st.number_input("Weight (Qtl)", min_value=0.01, value=38.80, format="%.2f")
                rate = st.number_input("Rate (₹)", min_value=1.0, value=2060.0, format="%.2f")
                tax_type = st.selectbox("GST", ["Exempt (0%)", "CGST + SGST (5%)", "IGST (5%)"])
                sub_total = round(weight * rate, 2)
                sgst = cgst = round(sub_total * 0.025, 2) if tax_type == "CGST + SGST (5%)" else 0.0
                igst = round(sub_total * 0.05, 2) if tax_type == "IGST (5%)" else 0.0
                grand_total = round(sub_total + sgst + cgst + igst)
                words = amount_in_words(grand_total)
                st.info(f"**Grand Total:** ₹{grand_total:,.2f} ({words})")
                if st.button("Save Invoice & Generate Excel", type="primary", use_container_width=True):
                    if party_name:
                        append_sheet(bills_tab, [inv_no, str(inv_date), mode, party_name.upper(), address, state_code, gstin.upper(), station_to.upper(), truck_no.upper(), particulars, int(bags), float(weight), float(rate), tax_type, float(sgst+cgst+igst), float(grand_total), ""])
                        st.success(f"Saved {inv_no}!")
                        b_data = {'inv_no': inv_no, 'inv_date': inv_date.strftime("%d/%b/%Y"), 'mode': mode, 'party_name': party_name.upper(), 'address': address, 'state_code': state_code, 'gstin': gstin.upper(), 'station_to': station_to.upper(), 'truck_no': truck_no.upper(), 'particulars': particulars, 'bags': bags, 'weight': weight, 'rate': rate, 'sub_total': sub_total, 'sgst': sgst, 'cgst': cgst, 'igst': igst, 'grand_total': grand_total, 'words': words}
                        st.download_button("📥 Download Excel Bill", data=generate_shiva_excel(b_data, active_firm), file_name=f"Bill_{inv_no.replace('/', '_')}.xlsx", type="primary")
            elif menu == "🏦 Banking & PDF Statement":
                st.subheader(f"Banking — {active_firm}")
                bills_df = load_sheet(bills_tab)
                parties = bills_df['party_name'].unique().tolist() if not bills_df.empty else ["No Parties"]
                with st.form("pay_f"):
                    p_date = st.date_input("Date", value=date.today())
                    p_party = st.selectbox("Party", parties)
                    p_amt = st.number_input("Amount (₹)", min_value=1.0)
                    p_bank = st.text_input("Bank Account", value=FIRMS[active_firm]["bank"])
                    p_rem = st.text_input("UTR / Remarks")
                    if st.form_submit_button("Save Receipt", type="primary", use_container_width=True):
                        append_sheet(pay_tab, [str(p_date), p_party, float(p_amt), p_bank, p_rem])
                        st.success("Receipt saved!")
            elif menu == "📒 Party Ledger":
                st.subheader(f"Party Ledger — {active_firm}")
                bills_df = load_sheet(bills_tab)
                if not bills_df.empty:
                    bills_df['total_amount'] = pd.to_numeric(bills_df['total_amount'], errors='coerce').fillna(0)
                    sel_p = st.selectbox("Select Party", bills_df['party_name'].unique())
                    st.dataframe(bills_df[bills_df['party_name'] == sel_p], use_container_width=True)
            elif menu == "📒 Cash Book / Day Book (रोकड़ बही)":
                st.subheader("📒 Cash Book / Day Book")
                df_db = load_sheet("Day_Book")
                with st.form("db_form", clear_on_submit=True):
                    d_dt = st.date_input("Date", value=date.today())
                    d_type = st.selectbox("Type", ["Deposit (जमा)", "Paid (नामे / भुगतान)"])
                    d_mode = st.selectbox("Mode", ["Cash (नकद)", "Bank (बैंक)"])
                    d_amt = st.number_input("Amount (₹)", min_value=0.0, step=100.0)
                    d_party = st.text_input("Party Name")
                    d_rem = st.text_input("Remarks")
                    if st.form_submit_button("Save Entry", type="primary", use_container_width=True):
                        if d_amt > 0 and d_party.strip():
                            append_sheet("Day_Book", [str(d_dt), d_party.strip(), d_type, d_mode, float(d_amt), float(d_amt), d_rem.strip()])
                            st.success("✅ Saved!")
                            st.rerun()
                if not df_db.empty:
                    st.dataframe(df_db, use_container_width=True)
            elif menu == "📑 Tally.ERP 9 Data & XML":
                st.subheader(f"Tally.ERP 9 — {active_firm}")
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
            st.rerun()
