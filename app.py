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
from PIL import Image
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit

st.set_page_config(
    page_title="Shiva Group ERP | Smart Mill Management",
    page_icon="🌾",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- LANGUAGE DICTIONARY (PURE ENGLISH / PURE HINDI) ---
if "lang" not in st.session_state:
    st.session_state.lang = "en"

T = {
    "en": {
        "login_sub": "Smart Billing, Stock & Labour Management System",
        "select_user": "Select User",
        "password": "Password (Press Enter to Login)",
        "sign_in": "Sign In",
        "invalid_pwd": "Invalid Password!",
        "enter_otp": "Enter 6-digit Email OTP",
        "verify_otp": "Verify OTP & Login",
        "install_app": "📱 Install Mobile App (Android / iPhone)",
        "hdr_home_title": "Shiva Group ERP",
        "confirm_title": "⚠️ Confirm Entry",
        "confirm_msg": "To proceed, please select both **Item** and **Entry Type**:",
        "item_label": "What is the item? *",
        "entry_type_label": "What type of entry is this? *",
        "btn_confirm": "✅ Confirm & Save Entry",
        "select_item": "-- Select Item --",
        "hdr_srv_title": "Services",
        "hdr_set_title": "Settings",
        "hdr_set_sub": "Manage your preferences and account",
        "season_title": "Procurement Season (2026-27)",
        "season_sub": "Track paddy arrivals, billing & mill progress.",
        "fin_title": "Mill Financial Overview",
        "fin_sub": "Sales, purchase & payment status",
        "tot_sales": "Total Sales",
        "tot_pur": "Total Purchase",
        "pending_pay": "Pending Payment",
        "received": "Received",
        "coll_prog": "Collection Progress",
        "stock_title": "Stock & Bag Summary",
        "stock_sub": "Total rice & paddy bags",
        "bags": "Bags",
        "rice_in": "RICE RECEIVED (IN)",
        "rice_out": "RICE DISPATCHED (OUT)",
        "paddy_in": "PADDY RECEIVED (IN)",
        "paddy_out": "PADDY DISPATCHED (OUT)",
        "nav_home": "🏠 Home",
        "nav_srv": "📋 Services",
        "nav_set": "⚙️ Settings",
        "cat_acc": "💼\nAccounts",
        "cat_lu": "🚛\nLoading / Unloading",
        "cat_oth": "👷\nStaff & Other",
        "back_srv": "⬅ Back to Services",
        "acc_sync": "Account & Sync",
        "sync_btn": "🔄 Sync Master Data",
        "logout_btn": "🚪 Logout",
        "active_firm": "Active Firm",
        "firm_code": "Firm Code",
        "firm_label": "Switch Firm",
        "cat_acc_h": "#### 💼 Accounts",
        "cat_lu_h": "#### 🚛 Loading / Unloading",
        "cat_oth_h": "#### 👷 Staff & Other",
        "no_access": "⛔ You do not have access to this section. Contact the Owner.",
        "labour_ov": "👷 Labour Overview",
        "tot_lab": "Total Labour Payable",
        "att_ov": "🕒 Attendance Portal",
        "att_sub": "Tap Services below to mark today's attendance.",
    },
    "hi": {
        "login_sub": "स्मार्ट बिलिंग, स्टॉक और लेबर प्रबंधन प्रणाली",
        "select_user": "उपयोगकर्ता चुनें",
        "password": "पासवर्ड (लॉगिन के लिए Enter दबाएँ)",
        "sign_in": "लॉगिन करें",
        "invalid_pwd": "गलत पासवर्ड!",
        "confirm_title": "⚠️ प्रविष्टि की पुष्टि करें",
        "confirm_msg": "आगे बढ़ने के लिए **वस्तु (Item)** और **प्रविष्टि का प्रकार (Entry Type)** दोनों चुनना ज़रूरी है:",
        "item_label": "वस्तु क्या है? *",
        "entry_type_label": "यह प्रविष्टि क्या है? *",
        "btn_confirm": "✅ पुष्टि करें और सेव करें",
        "select_item": "-- वस्तु चुनें --",
        "enter_otp": "6-अंकों का ईमेल OTP दर्ज करें",
        "verify_otp": "OTP सत्यापित करें और लॉगिन करें",
        "install_app": "📱 मोबाइल ऐप इंस्टॉल करें (Android / iPhone)",
        "hdr_home_title": "शिवा ग्रुप ERP",
        "hdr_srv_title": "सेवाएँ",
        "hdr_set_title": "सेटिंग्स",
        "hdr_set_sub": "अपनी प्राथमिकताएँ और खाता प्रबंधित करें",
        "season_title": "खरीद सीजन (2026-27)",
        "season_sub": "धान आवक, बिलिंग और मिल प्रगति देखें।",
        "fin_title": "मिल वित्तीय सारांश",
        "fin_sub": "बिक्री, खरीद और भुगतान स्थिति",
        "tot_sales": "कुल बिक्री",
        "tot_pur": "कुल खरीद",
        "pending_pay": "बकाया भुगतान",
        "received": "प्राप्त राशि",
        "coll_prog": "वसूली प्रगति",
        "stock_title": "स्टॉक और कट्टा सारांश",
        "stock_sub": "कुल चावल और धान के कट्टे",
        "bags": "कट्टे",
        "rice_in": "चावल आवक (IN)",
        "rice_out": "चावल निकासी (OUT)",
        "paddy_in": "धान आवक (IN)",
        "paddy_out": "धान निकासी (OUT)",
        "nav_home": "🏠 होम",
        "nav_srv": "📋 सेवाएँ",
        "nav_set": "⚙️ सेटिंग्स",
        "cat_acc": "💼\nखाता / अकाउंट्स",
        "cat_lu": "🚛\nलदाई / उतराई",
        "cat_oth": "👷\nस्टाफ व अन्य",
        "back_srv": "⬅ सेवाओं पर वापस जाएँ",
        "acc_sync": "खाता और सिंक",
        "sync_btn": "🔄 मास्टर डेटा सिंक करें",
        "logout_btn": "🚪 लॉगआउट करें",
        "active_firm": "सक्रिय फर्म",
        "firm_code": "फर्म कोड",
        "firm_label": "फर्म बदलें",
        "cat_acc_h": "#### 💼 खाता / अकाउंट्स",
        "cat_lu_h": "#### 🚛 लदाई / उतराई",
        "cat_oth_h": "#### 👷 स्टाफ व अन्य",
        "no_access": "⛔ आपके खाते को इस सेक्शन की अनुमति नहीं है। मालिक से संपर्क करें।",
        "labour_ov": "👷 लेबर सारांश",
        "tot_lab": "कुल देय मजदूरी",
        "att_ov": "🕒 हाज़िरी पोर्टल",
        "att_sub": "आज की हाज़िरी लगाने के लिए नीचे सेवाएँ दबाएँ।",
    }
}

def tr(key):
    return T[st.session_state.lang].get(key, key)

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

# --- CLEAN UNIFIED CSS (MOBILE-APP FRAME, TIGHT TOP, NO SIDEBAR) ---
st.markdown("""
    <style>
    #MainMenu {visibility: hidden !important;}
    footer, [data-testid="stBottom"] {display: none !important; visibility: hidden !important;}
    .stDeployButton, div[class*="viewerBadge"] {display: none !important; visibility: hidden !important;}
    [data-testid="stToolbar"] {display: none !important;}
    header, header[data-testid="stHeader"] {display: none !important; visibility: hidden !important; height: 0 !important;}
    [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {display: none !important;}
    div[data-baseweb="select"] input {
        pointer-events: none !important;
        caret-color: transparent !important;
        user-select: none !important;
    }

    .stApp, [data-testid="stAppViewContainer"], .main {
        background-color: #f4f7f6 !important;
        color: #111827 !important;
    }

    .block-container {
        padding-top: 0.5rem !important;
        padding-bottom: 130px !important;
        max-width: 430px !important;
        margin: 0 auto !important;
    }

    /* Emerald Top Header Card */
    .miller-header {
        background: #007958;
        color: #ffffff;
        padding: 13px 16px;
        border-radius: 16px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 8px;
        box-shadow: 0 4px 14px rgba(0, 121, 88, 0.25);
    }
    .miller-header-left { display: flex; align-items: center; gap: 12px; }
    .miller-icon-box {
        background: rgba(255,255,255,0.18);
        width: 40px; height: 40px; border-radius: 12px;
        display: flex; align-items: center; justify-content: center; font-size: 20px;
    }
    .miller-title { font-size: 19px; font-weight: 800; line-height: 1.15; margin: 0; color: #ffffff; }
    .miller-sub { font-size: 12px; opacity: 0.9; margin-top: 2px; color: #e6f4ef; }

    /* Compact Firm Dropdown inside Home/Services */
    div[data-testid="stSelectbox"]:has(#firm-switcher-anchor) label { display: none !important; }
    div[data-testid="stSelectbox"] > div > div,
    div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
    div[data-testid="stSelectbox"] div[data-baseweb="select"] span,
    div[data-testid="stSelectbox"] div[data-baseweb="select"] div {
        background-color: #ffffff !important;
        border: 1.5px solid #d1e3dc !important;
        border-radius: 12px !important;
        font-weight: 700 !important;
        color: #111827 !important;
        -webkit-text-fill-color: #111827 !important;
        opacity: 1 !important;
    }

    /* Season Banner */
    .season-banner {
        background: linear-gradient(135deg, #02543e 0%, #007958 100%);
        color: #ffffff; padding: 14px 16px; border-radius: 16px;
        display: flex; align-items: center; gap: 14px; margin-bottom: 14px;
        box-shadow: 0 6px 18px rgba(2, 84, 62, 0.22);
    }

    /* Overview Card & 2x2 Grid */
    .overview-card {
        background: #ffffff; border: 1px solid #e5ece9; border-radius: 18px;
        padding: 16px; margin-bottom: 14px; box-shadow: 0 2px 10px rgba(0,0,0,0.03);
    }
    .ov-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; }
    .ov-head-left { display: flex; align-items: center; gap: 10px; }
    .ov-icon {
        background: #e6f4ef; color: #007958; width: 38px; height: 38px;
        border-radius: 10px; display: flex; align-items: center; justify-content: center; font-size: 18px;
    }
    .ov-title { font-size: 16px; font-weight: 800; color: #111827; margin: 0; }
    .ov-sub { font-size: 12px; color: #6b7280; margin: 0; }
    .grid-2x2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .stat-box { background: #f8faf9; border: 1px solid #e8efec; border-radius: 12px; padding: 12px; }
    .stat-lbl { font-size: 10px; font-weight: 700; color: #6b7280; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 4px; }
    .stat-val { font-size: 18px; font-weight: 800; color: #007958; }
    .stat-val-dark { font-size: 18px; font-weight: 800; color: #111827; }
    .stat-val-amber { font-size: 18px; font-weight: 800; color: #d97706; }

    /* Force Light Mode Buttons */
    .stApp button, div[data-testid="stButton"] button {
        background-color: #ffffff !important; color: #111827 !important;
        border: 1.5px solid #e2e8f0 !important; border-radius: 14px !important; font-weight: 700 !important;
    }
    .stApp button[kind="primary"],
    div[data-testid="stButton"] button[kind="primary"],
    [data-testid="stForm"] button,
    [data-testid="stForm"] button[type="submit"] {
        background-color: #007958 !important; color: #ffffff !important;
        border: none !important; border-radius: 12px !important; font-weight: 700 !important;
    }

    /* Compact EN | हिं Toggle */
    div[data-testid="stHorizontalBlock"]:has(#lang-pill-anchor) {
        display: flex !important; flex-direction: row !important; flex-wrap: nowrap !important;
        justify-content: flex-end !important; align-items: center !important; gap: 6px !important; margin-bottom: 6px !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#lang-pill-anchor) > div[data-testid="stColumn"] {
        width: auto !important; min-width: 48px !important; flex: 0 0 auto !important; padding: 0 !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#lang-pill-anchor) button {
        height: 32px !important; min-height: 32px !important; width: 50px !important;
        padding: 0 10px !important; font-size: 12px !important; border-radius: 20px !important; line-height: 1 !important;
    }

    /* 2x2 Square Cards inside Services Grid (Crisp Mint Green + Dark Border) */
    div[data-testid="stHorizontalBlock"]:has(#srv-grid-anchor) {
        display: flex !important; flex-direction: row !important; flex-wrap: nowrap !important; gap: 10px !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#srv-grid-anchor) > div[data-testid="stColumn"] {
        flex: 1 1 50% !important; width: 50% !important; min-width: 0 !important;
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
        box-shadow: 0 3px 8px rgba(11, 122, 83, 0.14) !important;
        background: #e6f4ee !important;
        border: 1.5px solid #0b7a53 !important;
        color: #064e35 !important;
        font-weight: 700 !important;
    }

    /* Fixed Bottom Navigation Bar */
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) {
        position: fixed !important; bottom: 0 !important; left: 0 !important; right: 0 !important;
        width: 100% !important; max-width: 430px !important; margin: 0 auto !important;
        background: #ffffff !important; border-top: 1px solid #e5e7eb !important;
        padding: 10px 10px 68px 10px !important; z-index: 9999999 !important;
        pointer-events: auto !important; display: flex !important; flex-direction: row !important;
        flex-wrap: nowrap !important; align-items: center !important; justify-content: space-between !important;
        gap: 6px !important; border-radius: 16px 16px 0 0 !important;
        box-shadow: 0 -4px 14px rgba(0, 0, 0, 0.08) !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) > div[data-testid="stColumn"] {
        flex: 1 1 33.33% !important; width: 33.33% !important; min-width: 0 !important; padding: 0 !important;
        display: flex !important; flex-direction: column !important; justify-content: center !important; align-items: stretch !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) button {
        height: 44px !important; padding: 0 4px !important; font-size: 13px !important;
        border-radius: 12px !important; white-space: nowrap !important; border: none !important;
        box-shadow: none !important; pointer-events: auto !important; touch-action: manipulation !important;
    }
    div[data-testid="stHorizontalBlock"]:has(#bottom-nav-anchor) div[data-testid="stMarkdownContainer"]:has(#bottom-nav-anchor) {
        display: none !important; height: 0 !important; margin: 0 !important; padding: 0 !important;
    }

    [data-testid="stAppViewContainer"] > .main, [data-testid="stMainBlockContainer"], .block-container {
        padding-top: 0rem !important; margin-top: -18px !important;
    }

    /* Form Labels & Input Boxes */
    div[data-testid="stWidgetLabel"] label, div[data-testid="stWidgetLabel"] p,
    div[data-testid="stRadio"] label, div[data-testid="stRadio"] label p,
    div[data-testid="stRadio"] div[role="radiogroup"] p, div[data-testid="stRadio"] div[role="radiogroup"] span,
    label, label p, [data-testid="stForm"] label, [data-testid="stForm"] p {
        color: #111827 !important; -webkit-text-fill-color: #111827 !important; opacity: 1 !important; font-weight: 600 !important;
    }
    div[data-testid="stTextInput"] input, div[data-testid="stNumberInput"] input,
    div[data-testid="stDateInput"] input, div[data-testid="stTextArea"] textarea,
    div[data-testid="stTextInput"] > div > div, div[data-testid="stNumberInput"] > div > div,
    div[data-testid="stDateInput"] > div > div {
        background-color: #ffffff !important; color: #111827 !important;
        -webkit-text-fill-color: #111827 !important; border-color: #d1d5db !important;
    }
    div[data-testid="stElementToolbar"], [data-testid="stDataFrame"] [data-testid="stElementToolbar"] {
        display: none !important; visibility: hidden !important;
    }
    </style>
""", unsafe_allow_html=True)

# --- MOBILE KEYBOARD BLOCKER (SELECTBOX ONLY) ---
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
        inp.addEventListener("focus", function() {
            this.setAttribute("readonly", "readonly");
            this.setAttribute("inputmode", "none");
            this.blur();
        }, true);
    }
    function lockAllDropdowns() {
        doc.querySelectorAll('div[data-baseweb="select"] input, div[data-testid="stSelectbox"] input').forEach(lockOne);
    }
    lockAllDropdowns();
    setInterval(lockAllDropdowns, 700);
    new MutationObserver(lockAllDropdowns).observe(doc.body, { childList: true, subtree: true });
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
# ================= LOGIN PAGE (WITH COMPACT EN | हिं TOGGLE) =================
if not st.session_state.user:
    st.markdown("""
        <style>
        div[data-testid="stForm"],
        section[data-testid="stMain"] div[data-testid="stForm"] {
            background: #ffffff !important; background-color: #ffffff !important;
            border-radius: 18px !important; padding: 22px 18px !important;
            border: 1px solid #e5e7eb !important; box-shadow: 0 14px 35px rgba(0, 0, 0, 0.25) !important; opacity: 1 !important;
        }
        div[data-testid="stForm"] label, div[data-testid="stForm"] label p,
        div[data-testid="stForm"] p, div[data-testid="stForm"] span {
            color: #111827 !important; font-weight: 700 !important;
        }
        div[data-testid="stExpander"] {
            background: #ffffff !important; background-color: #ffffff !important;
            border-radius: 14px !important; border: 1px solid #e5e7eb !important;
            box-shadow: 0 6px 18px rgba(0, 0, 0, 0.15) !important; opacity: 1 !important;
        }
        div[data-testid="stExpander"] summary, div[data-testid="stExpander"] summary p,
        div[data-testid="stExpander"] summary span {
            color: #111827 !important; font-weight: 700 !important;
        }
        div[data-baseweb="select"] > div, div[data-baseweb="select"] span, div[data-baseweb="select"] div,
        div[data-testid="stTextInput"] input, div[data-testid="stNumberInput"] input,
        div[data-testid="stDateInput"] input, div[data-testid="stTextArea"] textarea {
            background-color: #f8fafc !important; color: #111827 !important; -webkit-text-fill-color: #111827 !important;
        }
        div[data-baseweb="select"] *, div[data-baseweb="select"] > div, div[data-baseweb="select"] input,
        div[data-baseweb="select"] span, div[data-testid="stSelectbox"] * {
            color: #111827 !important; -webkit-text-fill-color: #111827 !important; opacity: 1 !important;
        }
        ul[role="listbox"], ul[role="listbox"] li, ul[role="listbox"] li * {
            background-color: #ffffff !important; color: #111827 !important; -webkit-text-fill-color: #111827 !important;
        }
        [data-testid="stMainBlockContainer"], .block-container {
            padding-top: 0.1rem !important; margin-top: -12px !important;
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
                background: linear-gradient(rgba(0, 0, 0, 0.42), rgba(0, 0, 0, 0.42)),
                            url("data:image/jpeg;base64,{_encoded}") !important;
                background-size: cover !important; background-position: center !important; background-attachment: fixed !important;
            }}
            </style>
            """,
            unsafe_allow_html=True
        )
    except FileNotFoundError:
        pass

    _lang_en_active = "background:#007958; color:#ffffff;" if st.session_state.lang == "en" else "background:transparent; color:#111827;"
    _lang_hi_active = "background:#007958; color:#ffffff;" if st.session_state.lang == "hi" else "background:transparent; color:#111827;"
    st.markdown(
        f"""
        <div style="display:flex; justify-content:flex-end; margin: 2px 0 8px 0;">
            <div style="display:inline-flex; align-items:center; background:#ffffff; border:1.5px solid #e5e7eb; border-radius:999px; padding:3px; box-shadow:0 2px 8px rgba(0,0,0,0.12); gap:2px;">
                <a href="?lang=en" target="_self" style="text-decoration:none; font-size:12px; font-weight:700; padding:4px 12px; border-radius:999px; line-height:1; {_lang_en_active}">EN</a>
                <a href="?lang=hi" target="_self" style="text-decoration:none; font-size:12px; font-weight:700; padding:4px 12px; border-radius:999px; line-height:1; {_lang_hi_active}">हिं</a>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )
    st.markdown("<div style='margin-top: 10px;'></div>", unsafe_allow_html=True)
    st.markdown(
        f"""
        <div style="text-align:center; padding: 6px 4px 14px 4px;">
            <div style="display:inline-flex; align-items:center; justify-content:center; background:#007958; color:#fff; width:52px; height:52px; border-radius:16px; font-size:26px; box-shadow:0 6px 18px rgba(0,0,0,0.3); margin-bottom:8px;">🌾</div>
            <div style="font-size:28px; font-weight:800; color:#ffffff; text-shadow:0 2px 8px rgba(0,0,0,0.65); line-height:1.15;">{tr('hdr_home_title')}</div>
            <div style="font-size:13px; font-weight:600; color:#f3f4f6; text-shadow:0 1px 4px rgba(0,0,0,0.65); margin-top:4px;">{tr('login_sub')}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

    with st.form("login_form"):
        sel_user = st.selectbox(tr("select_user"), list(USERS.keys()))
        pwd = st.text_input(tr("password"), type="password")
        if st.form_submit_button(tr("sign_in"), use_container_width=True, type="primary"):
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
                        st.success(f"📧 OTP sent to `{receiver}`.")
                    except Exception as e:
                        st.error(f"OTP Error: {e}")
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
                    st.error(f"🔒 '{sel_user}' is locked by Owner.")
                elif (sel_user in cooldowns) and (time.time() < cooldowns[sel_user]):
                    wait_s = int(cooldowns[sel_user] - time.time()) + 1
                    st.warning(f"⏳ Please wait {wait_s}s before logging in again.")
                elif (sel_user in sessions) and (sessions[sel_user] != st.session_state.session_token):
                    st.error(f"⛔ '{sel_user}' is already logged in on another device!")
                elif sel_user == "Vivek Sharma (Owner)":
                    otp = str(random.randint(100000, 999999))
                    receiver = st.secrets.get("OTP_RECEIVER_EMAIL", "viveksharma61270@gmail.com")
                    try:
                        send_login_otp(receiver, otp)
                        st.session_state.pending_otp = otp
                        st.session_state.pending_otp_time = time.time()
                        st.session_state.pending_user = sel_user
                        st.session_state.pending_role = role
                        st.success(f"📧 OTP sent to `{receiver}`.")
                    except Exception as e:
                        st.error(f"OTP Error: {e}")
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
                st.error(tr("invalid_pwd"))

    if st.session_state.get("pending_otp"):
        with st.form("otp_verify_form"):
            entered_otp = st.text_input(tr("enter_otp"), max_chars=6)
            if st.form_submit_button(tr("verify_otp"), use_container_width=True, type="primary"):
                if time.time() - st.session_state.get("pending_otp_time", 0) > 300:
                    st.error("⏱️ OTP expired!")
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
                    st.error("❌ Wrong OTP!")

    with st.expander(tr("install_app")):
        if st.session_state.lang == "hi":
            st.markdown("* **Android (Chrome):** ऊपर **3 डॉट्स (⋮)** दबाएँ → **Add to Home screen**।\n* **iPhone (Safari):** नीचे **Share (⬆️)** दबाएँ → **Add to Home Screen**।")
        else:
            st.markdown("* **Android (Chrome):** Tap **3 dots (⋮)** → **Add to Home screen / Install app**.\n* **iPhone (Safari):** Tap **Share (⬆️)** → **Add to Home Screen**.")
    st.stop()

# --- KICK-OUT PROTECTION + 5-MINUTE AUTO-LOGOUT ---
_sessions = get_active_sessions()
_blocked = get_blocked_users()
_cooldowns = get_logout_cooldowns()

if (st.session_state.user in _blocked) or (_sessions.get(st.session_state.user) != st.session_state.session_token):
    st.session_state.user = None
    st.query_params.clear()
    st.warning("⚠️ Session closed/overridden by Owner. Please login again.")
    st.stop()

if "last_activity" in st.session_state:
    if (time.time() - st.session_state.last_activity) > SESSION_TIMEOUT_SECONDS:
        _cooldowns[st.session_state.user] = time.time() + RELOGIN_COOLDOWN_SECONDS
        _sessions.pop(st.session_state.user, None)
        st.session_state.user = None
        st.query_params.clear()
        st.warning("⏱️ Auto-logged out due to 5 min inactivity. Please login after 1 minute.")
        st.stop()
st.session_state.last_activity = time.time()

# --- FLOATING AI ASSISTANT ---
st.markdown(
    """
    <style>
    div[data-testid="stPopover"] {
        position: fixed !important; bottom: 122px !important; right: 16px !important; left: auto !important;
        width: auto !important; z-index: 999995 !important;
    }
    div[data-testid="stPopover"] > button {
        width: 48px !important; height: 48px !important; min-width: 48px !important; max-width: 48px !important;
        border-radius: 50% !important; padding: 0 !important;
        background: linear-gradient(135deg, #065f46 0%, #10b981 100%) !important; color: #ffffff !important;
        font-size: 20px !important; box-shadow: 0 8px 24px rgba(6, 95, 70, 0.45) !important;
        border: 2.5px solid #ffffff !important; display: flex !important; align-items: center !important; justify-content: center !important;
    }
    div[data-testid="stPopover"] button svg { display: none !important; }
    div[data-testid="stPopoverBody"] {
        width: min(360px, 92vw) !important; max-height: 70vh !important; overflow-y: auto !important;
        border-radius: 20px !important; padding: 10px 12px !important; background: #ffffff !important; color: #1e293b !important;
    }
    </style>
    """,
    unsafe_allow_html=True
)

if "ai_chat" not in st.session_state:
    st.session_state.ai_chat = []

def ask_erp_ai(question_text):
    if not question_text or not question_text.strip():
        return
    st.session_state.ai_chat.append({"role": "user", "content": question_text})
    try:
        client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
        reply = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=f"You are Shiva Group RiceMill ERP AI Assistant. Reply briefly in {'Hindi' if st.session_state.lang=='hi' else 'English'}.\n\nUser: {question_text}"
        ).text
    except Exception as e:
        reply = f"AI Error: {e}"
    st.session_state.ai_chat.append({"role": "assistant", "content": reply})

with st.popover("💬", help="AI Help Assistant"):
    st.markdown("**🌾 RiceMill AI Help**")
    for msg in st.session_state.ai_chat[-10:]:
        st.markdown(f"**{'You' if msg['role']=='user' else 'AI'}:** {msg['content']}")
    user_input = st.chat_input("Ask AI...", key="ai_chat_input")
    if user_input:
        ask_erp_ai(user_input)
        st.rerun()
# --- LANGUAGE HELPER ---

# --- SHEET HELPERS ---
@st.cache_data(ttl=300, show_spinner=False)
def _fetch_raw_sheet(sheet_name):
    try:
        res = requests.get(SHEET_API_URL, params={"action": "read", "sheet": sheet_name}, timeout=15)
        data = res.json()
        if len(data) > 1:
            return pd.DataFrame(data[1:], columns=data[0])
    except Exception:
        pass
    return pd.DataFrame()

def load_sheet(sheet_name, firm_filter=None):
    df = _fetch_raw_sheet(sheet_name)
    if df.empty:
        return df
    df = df.copy()
    if firm_filter and 'firm' in df.columns:
        df = df[df['firm'].astype(str).str.strip().str.upper() == firm_filter.strip().upper()].reset_index(drop=True)
    date_cols = [c for c in df.columns if "date" in str(c).lower() or "तारीख" in str(c)]
    if not df.empty and date_cols:
        dcol = date_cols[0]
        df["_sort_dt"] = pd.to_datetime(df[dcol], errors="coerce")
        df = df.sort_values(by="_sort_dt", ascending=True, na_position="last").drop(columns=["_sort_dt"]).reset_index(drop=True)
    return df

if "offline_queue" not in st.session_state:
    st.session_state.offline_queue = []

def sync_offline_queue():
    if not st.session_state.offline_queue:
        return
    remaining = []
    synced_count = 0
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
        st.toast(f"✅ Synced {synced_count} offline entries!", icon="☁️")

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
        st.warning("📡 Saved offline! Will auto-upload when online.")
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

# ================= CLEAN TOP HEADER =================
if st.session_state.nav_tab == "Home":
    _hdr_icon, _hdr_title, _hdr_sub = "🌾", tr("hdr_home_title"), f"{active_firm} ({f_code})"
elif st.session_state.nav_tab == "Work":
    _hdr_icon, _hdr_title, _hdr_sub = "📋", tr("hdr_srv_title"), f"{active_firm} ({f_code})"
else:
    _hdr_icon, _hdr_title, _hdr_sub = "⚙️", tr("hdr_set_title"), tr("hdr_set_sub")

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
    </div>
    """,
    unsafe_allow_html=True
)

# ================= INLINE FIRM SWITCHER =================
if st.session_state.nav_tab in ["Home", "Work"]:
    st.markdown('<span id="firm-switcher-anchor"></span>', unsafe_allow_html=True)
    cur_idx_f = list(FIRMS.keys()).index(st.session_state.active_firm)
    new_firm = st.selectbox(tr("firm_label"), list(FIRMS.keys()), index=cur_idx_f, key="inline_firm_sel", label_visibility="collapsed")
    if new_firm != st.session_state.active_firm:
        st.session_state.active_firm = new_firm
        st.rerun()
# ================= SMART NOTE PARSER FOR LOADING / UNLOADING =================
def parse_lu_note(note_text):
    txt = str(note_text or "").strip()
    low = txt.lower()
    res = {"type": None, "item": "", "bags": 0, "party": ""}
    if any(k in low for k in ["unload", "utrai", "उतर", "उत्त", "in", "आवक", "received", "rec"]):
        res["type"] = "Unloading (उतराई)"
    elif any(k in low for k in ["load", "ladai", "लदा", "out", "निकासी", "dispatch"]):
        res["type"] = "Loading (लदाई)"
    if any(k in low for k in ["rice", "chawal", "चावल", "sella", "steam", "basmati", "parmal"]):
        res["item"] = "Rice"
    elif any(k in low for k in ["paddy", "jeeri", "जीरी", "धान"]):
        res["item"] = "Paddy"
    m_bags = re.search(r"(\d+)\s*(?:bags?|katte?|katta|bori|कट्टे|कट्टा|बोरी)?", low)
    if m_bags:
        res["bags"] = int(m_bags.group(1))
    clean_p = re.sub(r"\d+|bags?|katte?|katta|bori|कट्टे|कट्टा|बोरी|rice|chawal|चावल|paddy|jeeri|जीरी|धान|unloading|loading|utrai|ladai|उतराई|लदाई|se|की|का|के|से", " ", txt, flags=re.I)
    clean_p = re.sub(r"\s+", " ", clean_p).strip(" -:,")
    if clean_p:
        res["party"] = clean_p.upper()
    return res

# ================= MODULE FUNCTIONS =================
def render_ij_form_portal(firm_name, f_code):
    st.subheader(f"📋 {firm_name} — I-Form / J-Form")
    sheet_name = f"{f_code}_ij_form"
    with st.form("ij_form_entry", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        with c1:
            ij_date = st.date_input("Date", value=date.today())
            form_type = st.selectbox("Form Type", ["I-Form", "J-Form"])
            form_no = st.text_input("Form No.")
        with c2:
            party_name = st.text_input("Party / Farmer / Arhtiya")
            mandi = st.text_input("Mandi")
            crop = st.text_input("Crop", value="Paddy")
        with c3:
            bags = st.number_input("Bags", min_value=0, value=0)
            weight_qtl = st.number_input("Weight (Qtl)", min_value=0.0, step=0.1, format="%.2f")
            amount = st.number_input("Amount (₹)", min_value=0.0, step=100.0, format="%.2f")
        remarks = st.text_input("Remarks")
        if st.form_submit_button("💾 Save I-Form / J-Form", type="primary", use_container_width=True):
            if form_no.strip() and party_name.strip():
                append_sheet(sheet_name, [str(ij_date), form_type, form_no.strip(), party_name.strip().upper(), mandi.strip().upper(), crop.strip(), int(bags), float(weight_qtl), float(amount), remarks.strip(), st.session_state.user])
                st.success(f"✅ {form_type} ({form_no}) saved!")
                st.rerun()
            else:
                st.warning("⚠️ Form No. & Party Name required!")
    df_ij = load_sheet(sheet_name)
    if not df_ij.empty:
        st.dataframe(df_ij, use_container_width=True)

def render_cmr_portal(firm_name, f_code):
    st.subheader(f"🌾 {firm_name} — CMR Account")
    sheet_name = f"{f_code}_cmr"
    with st.form("cmr_entry_form", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        with c1:
            cmr_date = st.date_input("Date", value=date.today())
            entry_kind = st.selectbox("Type", ["Paddy Allocation", "CMR Rice Delivery (FCI)", "FRK Issued", "Broken / Other"])
            lot_no = st.text_input("Lot / Stack / AC Note No.")
        with c2:
            agency = st.selectbox("Agency", ["HAFED", "FCI", "DFSC", "HSWC", "Other"])
            truck_no = st.text_input("Truck No.")
            bags = st.number_input("Bags", min_value=0, value=0)
        with c3:
            weight_qtl = st.number_input("Weight (Qtl)", min_value=0.0, step=0.1, format="%.2f")
            moisture = st.number_input("Moisture %", min_value=0.0, max_value=30.0, value=14.0, step=0.1)
            remarks = st.text_input("Remarks")
        if st.form_submit_button("💾 Save CMR Entry", type="primary", use_container_width=True):
            if weight_qtl > 0:
                append_sheet(sheet_name, [str(cmr_date), entry_kind, lot_no.strip(), agency, truck_no.strip().upper(), int(bags), float(weight_qtl), float(moisture), remarks.strip(), st.session_state.user])
                st.success("✅ CMR Entry saved!")
                st.rerun()
            else:
                st.warning("⚠️ Weight must be > 0!")
    df_cmr = load_sheet(sheet_name)
    if not df_cmr.empty:
        st.dataframe(df_cmr, use_container_width=True)

def render_purchase_portal(firm_name):
    st.subheader(f"🧾 {firm_name} — Purchase Bill Scanner")
    BILL_FOLDER = "purchase_bills"
    os.makedirs(BILL_FOLDER, exist_ok=True)
    if "pur_ai_data" not in st.session_state:
        st.session_state.pur_ai_data = {}
    if "pur_pdf_bytes" not in st.session_state:
        st.session_state.pur_pdf_bytes = None
    if "pur_pdf_name" not in st.session_state:
        st.session_state.pur_pdf_name = ""

    uploaded_bill = st.file_uploader("Upload Purchase Bill (Photo / PDF)", type=["jpg", "jpeg", "png", "pdf"], key="purchase_bill_upload")
    if uploaded_bill is not None and st.button("🤖 Auto-Scan & AI Read", type="primary", key="pur_scan_btn"):
        with st.spinner("Scanning..."):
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
                prompt = """Return ONLY valid JSON: {"bill_date":"","bill_no":"","supplier_name":"","supplier_gstin":"","item":"","bags":"","weight_qtl":"","rate":"","taxable_amount":"","gst_amount":"","total_amount":"","remarks":""} Date YYYY-MM-DD."""
                response = client.models.generate_content(model="gemini-3.5-flash-lite", contents=[prompt, types.Part.from_bytes(data=raw_bytes, mime_type=mime)])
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
                st.success("✅ Scanned!")
            except Exception as e:
                st.error(f"Scan error: {e}")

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
            p_date = st.date_input("Bill Date", value=ai_date)
            p_no = st.text_input("Bill No.", value=d.get("bill_no", ""))
            p_party = st.text_input("Supplier Name", value=d.get("supplier_name", ""))
            p_gstin = st.text_input("Supplier GSTIN", value=d.get("supplier_gstin", ""))
            p_item = st.text_input("Item", value=d.get("item", "") or "Paddy / Rice")
        with c2:
            p_bags = st.number_input("Bags", min_value=0, value=to_int(d.get("bags")))
            p_wt = st.number_input("Weight (Qtl)", min_value=0.0, value=to_float(d.get("weight_qtl")))
            p_rate = st.number_input("Rate (₹)", min_value=0.0, value=to_float(d.get("rate")))
            p_taxable = st.number_input("Taxable Amount (₹)", min_value=0.0, value=to_float(d.get("taxable_amount")))
            p_gst = st.number_input("GST Amount (₹)", min_value=0.0, value=to_float(d.get("gst_amount")))
            p_total = st.number_input("Total Amount (₹)", min_value=0.0, value=to_float(d.get("total_amount")))
        p_rem = st.text_input("Remarks", value=d.get("remarks", ""))
        if st.form_submit_button("💾 Save Purchase Entry", type="primary"):
            if not p_party or p_total <= 0:
                st.error("⚠️ Supplier Name and Total Amount required.")
            else:
                append_sheet("purchase", [firm_name, str(p_date), p_no, p_party.upper(), p_gstin.upper(), p_item, p_bags, p_wt, p_rate, p_taxable, p_gst, p_total, st.session_state.pur_pdf_name, p_rem, st.session_state.user])
                st.success("✅ Saved!")
                st.session_state.pur_ai_data = {}
                st.rerun()

    df_p = load_sheet("purchase", firm_name)
    if not df_p.empty:
        st.dataframe(df_p, use_container_width=True)

def upload_photo_to_drive(file_bytes, filename, mime_type="image/jpeg"):
    try:
        payload = {
            "action": "upload_photo",
            "filename": filename,
            "mime_type": mime_type,
            "image_base64": base64.b64encode(file_bytes).decode("utf-8")
        }
        res = requests.post(SHEET_API_URL, json=payload, timeout=25)
        data = res.json()
        if data.get("status") == "ok":
            return data.get("url", "")
        else:
            st.warning(f"Drive error: {data.get('msg', data)}")
    except Exception as e:
        st.warning(f"Drive upload failed: {e}")
    return ""

@st.dialog("📸 Photo")
def show_lu_photo_dialog(photo_val, title_txt):
    p_str = str(photo_val or "").strip()
    if p_str.startswith("http"):
        if "drive.google.com" in p_str and "/d/" in p_str:
            file_id = p_str.split("/d/")[1].split("/")[0]
            img_url = f"https://drive.google.com/thumbnail?id={file_id}&sz=w1000"
        elif "drive.google.com" in p_str and "id=" in p_str:
            file_id = p_str.split("id=")[1].split("&")[0]
            img_url = f"https://drive.google.com/thumbnail?id={file_id}&sz=w1000"
        else:
            img_url = p_str
        st.image(img_url, use_container_width=True)
        st.markdown(f"[🔗 Open Photo in New Tab]({p_str})")
    elif p_str and os.path.exists(os.path.join("loading_slips", p_str)):
        st.image(os.path.join("loading_slips", p_str), use_container_width=True)
    else:
        st.error("No photo found")
        
@st.dialog("⚠️ Entry Confirm Karein")
def confirm_loading_popup(entry_data):
    st.markdown("""
        <style>
        div[data-testid="stDialog"] > div,
        div[data-baseweb="modal"] > div,
        div[role="dialog"],
        div[role="dialog"] > div {
            background-color: #ffffff !important;
            color: #111111 !important;
        }
        div[role="dialog"] *,
        div[data-testid="stDialog"] * {
            color: #111111 !important;
        }
        div[role="dialog"] button[kind="primary"],
        div[role="dialog"] button[kind="primary"] * {
            color: #ffffff !important;
        }
        </style>
    """, unsafe_allow_html=True)
    st.markdown("Aage badhne ke liye **Item** aur **Entry Type** dono select karna zaroori hai:")
    item_options = ["Rice", "Paddy", "Polish", "PDS Rice", "CMR Rice"]
    raw_item = str(entry_data.get("item", "")).strip()
    ai_idx = None
    for idx, opt in enumerate(item_options):
        if raw_item and raw_item.lower() in opt.lower():
            ai_idx = idx
            break

    sel_item = st.selectbox("Item kya hai? *", item_options, index=ai_idx, placeholder="-- Select Item --", key="popup_sel_item")
    sel_txn = st.radio("Yeh entry kya hai? *", ["PURCHASE", "SALE", "JOB WORK"], index=None, horizontal=True, key="popup_sel_txn")

    if st.button("✅ Confirm & Save Entry", type="primary", use_container_width=True, key="popup_confirm_btn"):
        if not sel_item:
            st.error("Pehle Item (Rice / Paddy / Polish) select karein!")
        elif not sel_txn:
            st.error("Pehle Entry Type (PURCHASE / SALE / JOB WORK) select karein!")
        else:
            full_rem = f"[{sel_txn}] {entry_data['remarks']}".strip()
            append_sheet("loading", [
                entry_data["firm"], entry_data["entry_date"], entry_data["user"],
                entry_data["type"], entry_data["party"], entry_data["truck"],
                sel_item, entry_data["bags"], entry_data["weight"],
                full_rem, entry_data.get("photo", "")
            ])
            st.session_state.lu_ai_data = {}
            st.session_state.lu_photo_name = ""
            st.session_state.pop("pending_loading_entry", None)
            st.success(f"✅ Saved: {sel_item} ({sel_txn})!")
            st.rerun()

def render_munim_portal(firm_name, fixed_mode=None):
    st.subheader(f"{'⬆️' if fixed_mode=='Loading (लदाई)' else '⬇️'} {firm_name} — {fixed_mode or 'Loading / Unloading'}")
    SLIP_FOLDER = "loading_slips"
    os.makedirs(SLIP_FOLDER, exist_ok=True)
    if "lu_ai_data" not in st.session_state:
        st.session_state.lu_ai_data = {}
    if "lu_photo_name" not in st.session_state:
        st.session_state.lu_photo_name = ""
    k_sfx = "ld" if fixed_mode == "Loading (लदाई)" else ("ul" if fixed_mode == "Unloading (उतराई)" else "all")

    with st.expander("📸 AI Photo Read (Auto-Fill)", expanded=False):
        uploaded_slip = st.file_uploader("Upload parchi / builty", type=["jpg", "jpeg", "png"], key=f"lu_slip_{k_sfx}")
        if uploaded_slip is not None:
            safe_fname = f"{k_sfx}_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{re.sub(r'[^A-Za-z0-9._-]', '', uploaded_slip.name)}"
            if st.session_state.get("last_uploaded_key") != safe_fname:
                with st.spinner("Photo Google Drive par safe ho rahi hai..."):
                    drive_url = upload_photo_to_drive(
                        uploaded_slip.getvalue(),
                        safe_fname,
                        uploaded_slip.type or "image/jpeg"
                    )
                    if drive_url:
                        st.session_state.lu_photo_name = drive_url
                        st.session_state.last_uploaded_key = safe_fname
                        st.success("☁️ Photo Google Drive par permanently save ho gayi!")

            if st.button("🤖 AI Read Photo", type="primary", key=f"lu_scan_{k_sfx}"):
                with st.spinner("Reading..."):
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
                            if raw.startswith("json"):
                                raw = raw[4:]
                        st.session_state.lu_ai_data = json.loads(raw.strip())
                        st.success("✅ Read complete!")
                    except Exception as e:
                        st.error(f"Photo read error: {e}")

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
            m_date = st.date_input("Date", value=ai_date)
            if fixed_mode:
                m_type = fixed_mode
                st.text_input("Type", value=fixed_mode, disabled=True)
            else:
                m_type = st.selectbox("Type", ["Loading (लदाई)", "Unloading (उतराई)"], index=ai_type_idx)
            m_party = st.text_input("Party Name", value=d.get("party_name", ""))
        with c2:
            m_truck = st.text_input("Truck No.", value=d.get("truck_no", ""))
            m_item = st.text_input("Item", value=d.get("item", "") or "")
            m_bags = st.number_input("Bags", min_value=0, value=ai_bags)
            m_wt = st.number_input("Weight (Qtl)", min_value=0.0, value=ai_wt)

        m_rem = st.text_input("Remarks", value=d.get("remarks", ""))
        if st.form_submit_button("💾 Save Entry", type="primary", use_container_width=True):
            if m_party and m_bags > 0:
                st.session_state["pending_loading_entry"] = {
                    "firm": firm_name, "entry_date": str(m_date), "user": st.session_state.user,
                    "type": m_type, "party": m_party.upper(), "truck": m_truck.upper(),
                    "item": m_item, "bags": m_bags, "weight": m_wt, "remarks": m_rem,
                    "photo": st.session_state.get("lu_photo_name", "")
                }
                st.session_state["show_lu_popup"] = True
            else:
                st.warning("Party Name & Bags > 0 required.")

    if st.session_state.get("show_lu_popup") and st.session_state.get("pending_loading_entry"):
        st.session_state["show_lu_popup"] = False
        confirm_loading_popup(st.session_state["pending_loading_entry"])

    st.markdown("---")
    st.markdown(f"#### 📋 Recent {fixed_mode or 'Loading / Unloading'} Entries")
    df_l = load_sheet("loading", firm_name)
    if not df_l.empty:
        if fixed_mode and "type" in df_l.columns:
            t_col = df_l["type"].astype(str).str.lower()
            if "unload" in fixed_mode.lower():
                df_l = df_l[t_col.str.contains("unload|utrai|उतर|उत्त", na=False)].copy()
            else:
                df_l = df_l[t_col.str.contains("load|ladai|लदा", na=False) & (~t_col.str.contains("unload|utrai|उतर|उत्त", na=False))].copy()

        recent_df = df_l.tail(25).iloc[::-1].reset_index(drop=True)
        for idx, row in recent_df.iterrows():
            r_date = row.get("date", row.iloc[1] if len(row) > 1 else "")
            r_party = row.get("party_name", row.iloc[4] if len(row) > 4 else "")
            r_truck = row.get("truck_no", row.iloc[5] if len(row) > 5 else "")
            r_item = row.get("item", row.iloc[6] if len(row) > 6 else "")
            r_bags = row.get("bags", row.iloc[7] if len(row) > 7 else 0)
            r_wt = row.get("weight", row.iloc[8] if len(row) > 8 else 0)
            r_rem = row.get("remarks", row.iloc[9] if len(row) > 9 else "")
            r_photo = row.get("photo", row.iloc[10] if len(row) > 10 else "")

            c_info, c_eye = st.columns([5, 1])
            with c_info:
                st.markdown(
                    f"""
                    <div style="background:#ffffff; border:1px solid #e2e8f0; border-radius:12px; padding:10px 12px; margin-bottom:6px;">
                        <div style="font-size:13px; font-weight:800; color:#0f172a;">{html.escape(str(r_party))} — {html.escape(str(r_bags))} Bags</div>
                        <div style="font-size:11px; color:#475569;">📅 {html.escape(str(r_date))} | 🚛 {html.escape(str(r_truck))} | 🌾 {html.escape(str(r_item))} ({html.escape(str(r_wt))} Qtl)</div>
                        <div style="font-size:11px; color:#007958;">{html.escape(str(r_rem))}</div>
                    </div>
                    """,
                    unsafe_allow_html=True
                )
            with c_eye:
                if st.button("👁️", key=f"eye_{k_sfx}_{idx}", help="View Photo", use_container_width=True):
                    show_lu_photo_dialog(r_photo, f"{r_party} — {r_date} ({r_bags} Bags)")
    else:
        st.info("Abhi koi entry nahi mili.")

def render_labour_portal(firm_name):
    st.subheader(f"👷 {firm_name} — Labour & Thekedar Hisab")
    df_lab = load_sheet("labour", firm_name)
    existing_t = df_lab['thekedar'].unique().tolist() if (not df_lab.empty and 'thekedar' in df_lab.columns) else ["Madho", "Devram Yadav", "Om Prakash Kumar"]
    c1, c2 = st.columns(2)
    with c1:
        l_date = st.date_input("Date", value=date.today())
        t_choice = st.selectbox("Select Thekedar", ["+ Add New Thekedar"] + existing_t)
        thekedar = st.text_input("New Thekedar Name") if t_choice == "+ Add New Thekedar" else t_choice
    with c2:
        work_type = st.selectbox("Work Type", list(LABOUR_RATES.keys()))
        bag_type = st.selectbox("Bag Category", list(LABOUR_RATES[work_type].keys()))
        rate = LABOUR_RATES[work_type][bag_type]
        bags = st.number_input("Number of Bags", min_value=1, value=200)
        total_amt = round(bags * rate, 2)
    st.info(f"**Rate:** ₹{rate:.2f} / bag  |  **Total:** ₹{total_amt:,.2f}")
    l_rem = st.text_input("Truck No. / Remarks")
    if st.button("Save Labour Entry", type="primary"):
        if thekedar:
            append_sheet("labour", [firm_name, str(l_date), st.session_state.user, thekedar.strip().title(), work_type, bag_type, int(bags), float(rate), float(total_amt), l_rem])
            st.success(f"Saved ₹{total_amt:,.2f} for {thekedar}!")
    if not df_lab.empty and 'thekedar' in df_lab.columns:
        df_lab['total_amount'] = pd.to_numeric(df_lab['total_amount'], errors='coerce').fillna(0)
        sel_t = st.selectbox("Filter Thekedar", ["All"] + df_lab['thekedar'].unique().tolist())
        v_df = df_lab if sel_t == "All" else df_lab[df_lab['thekedar'] == sel_t]
        st.metric("Total Payable", f"₹{v_df['total_amount'].sum():,.2f}")
        st.dataframe(v_df, use_container_width=True)

def render_attendance_portal(firm_name):
    st.subheader(f"📋 {firm_name} — Attendance, Dihadi, Milk & Advance")
    att_tab = "Attendance"
    is_att_owner = str(st.session_state.get("role", "")).strip().lower() == "owner"
    df = load_sheet(att_tab)
    firm_df = df[df['Firm Name'] == firm_name].copy() if (df is not None and not df.empty and 'Firm Name' in df.columns) else (df.copy() if df is not None else pd.DataFrame())
    entry_type = st.radio("Entry Type", ["Monthly Staff", "Dihadi", "Milk", "Advance"], horizontal=True)
    cur_type = "Monthly" if "Monthly" in entry_type else entry_type
    # Toggle ko save ke baad auto-OFF karne ke liye flag
    tgl_key = f"att_add_{cur_type}"
    if st.session_state.get(f"reset_{tgl_key}", False):
        st.session_state[tgl_key] = False
        st.session_state[f"reset_{tgl_key}"] = False

    # Sirf usi tab (Monthly / Dihadi / Milk / Advance) ke saved naam dikhao
    if not firm_df.empty and 'Staff Name' in firm_df.columns:
        t_low = firm_df['Type'].astype(str).str.strip().str.lower() if 'Type' in firm_df.columns else pd.Series('', index=firm_df.index)
        s_low = firm_df['Status'].astype(str).str.strip().str.lower() if 'Status' in firm_df.columns else pd.Series('', index=firm_df.index)
        if cur_type == "Monthly":
            cat_df = firm_df[(~t_low.isin(['milk', 'dihadi', 'advance'])) & (~s_low.isin(['milk', 'dihadi', 'advance']))]
        else:
            cat_key = cur_type.lower()
            cat_df = firm_df[(t_low == cat_key) | (s_low == cat_key)]
        saved_names = sorted([n for n in cat_df['Staff Name'].dropna().astype(str).str.strip().unique().tolist() if n])
    else:
        saved_names = []

    add_new_mode = st.toggle("➕ Add New Name", value=False, key=tgl_key)
    is_vivek_owner = "vivek sharma" in str(st.session_state.get("user", "")).strip().lower()
# --- Bulk Daily Attendance (Monthly Staff Only) ---
    if cur_type == "Monthly" and saved_names and not add_new_mode:
        st.markdown("#### 📋 Bulk Daily Attendance")

        # Date sirf Vivek Sharma ko enable rahegi, baaki sabke liye aaj ki date locked
        is_vivek_check = "vivek sharma" in str(st.session_state.get("user", "")).lower()
        b_date = st.date_input(
            "Attendance Date",
            value=date.today(),
            disabled=not is_vivek_check,
            key=f"bulk_att_date_{firm_name}"
        )
        b_date_str = str(b_date)

        # Sirf asli Monthly Staff (Milk, Dihadi, Advance aur Reena ladies ko hata kar)
        staff_salary_map = {}
        if not firm_df.empty and 'Staff Name' in firm_df.columns:
            t_col = firm_df['Type'].astype(str).str.strip().str.lower() if 'Type' in firm_df.columns else pd.Series('', index=firm_df.index)
            s_col = firm_df['Status'].astype(str).str.strip().str.lower() if 'Status' in firm_df.columns else pd.Series('', index=firm_df.index)
            bad_words = ['milk', 'dihadi', 'advance']
            monthly_only = firm_df[
                (~t_col.isin(bad_words)) &
                (~s_col.isin(bad_words))
            ].copy()
        else:
            monthly_only = firm_df.iloc[0:0].copy()

        if not monthly_only.empty and 'Staff Name' in monthly_only.columns:
            for nm, grp in monthly_only.groupby(monthly_only['Staff Name'].astype(str).str.strip()):
                if not nm:
                    continue
                if 'Monthly Salary' in monthly_only.columns:
                    sal_vals = pd.to_numeric(grp['Monthly Salary'], errors='coerce').dropna()
                    staff_salary_map[nm] = float(sal_vals.iloc[0]) if not sal_vals.empty else 0.0
                else:
                    staff_salary_map[nm] = 0.0

        # UTC timestamp ko sahi IST Date (YYYY-MM-DD) mein convert karke check karo
        already_marked = {}
        if not monthly_only.empty and 'Date' in monthly_only.columns:
            raw_dates = monthly_only['Date'].astype(str).str.strip()
            ist_dates = pd.to_datetime(raw_dates, errors='coerce', utc=True)
            parsed_str = ist_dates.dt.tz_convert('Asia/Kolkata').dt.strftime('%Y-%m-%d')
            final_dates = parsed_str.fillna(raw_dates.str.slice(0, 10))
            today_df = monthly_only[final_dates == b_date_str]
            for _, r in today_df.iterrows():
                nm = str(r.get('Staff Name', '')).strip()
                if nm:
                    already_marked[nm] = str(r.get('Status', 'Present')).strip()

        all_monthly_staff = sorted(list(staff_salary_map.keys()))
        total_cnt = len(all_monthly_staff)
        marked_staff = [s for s in all_monthly_staff if s in already_marked]
        pending_staff = [s for s in all_monthly_staff if s not in already_marked]

        # Clear dark-text Live Counter
        st.markdown(
            f"""
            <div style="display:flex; gap:10px; margin:10px 0 16px 0;">
                <div style="flex:1; background:#f1f5f9; border:1px solid #cbd5e1; border-radius:10px; padding:10px; text-align:center;">
                    <div style="font-size:12px; color:#334155; font-weight:600;">Total Staff</div>
                    <div style="font-size:22px; color:#0f172a; font-weight:800;">{total_cnt}</div>
                </div>
                <div style="flex:1; background:#dcfce7; border:1px solid #86efac; border-radius:10px; padding:10px; text-align:center;">
                    <div style="font-size:12px; color:#166534; font-weight:600;">✅ Marked</div>
                    <div style="font-size:22px; color:#14532d; font-weight:800;">{len(marked_staff)}</div>
                </div>
                <div style="flex:1; background:#fef3c7; border:1px solid #fcd34d; border-radius:10px; padding:10px; text-align:center;">
                    <div style="font-size:12px; color:#92400e; font-weight:600;">⏳ Pending</div>
                    <div style="font-size:22px; color:#78350f; font-weight:800;">{len(pending_staff)}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )

        # Jinki mark ho gayi unka sirf summary message dikhega (list se gayab)
        if marked_staff:
            st.info(f"✅ **{b_date_str}** ko **{len(marked_staff)} / {total_cnt}** staff ki attendance mark ho chuki hai. *(Koi galti ho toh Owner Edit Panel se theek kar sakte hain.)*")

        # Sirf Pending staff dikhenge — mark hote hi next day hi dikhenge
        if not pending_staff:
            if total_cnt > 0:
                st.success(f"🎉 **{b_date_str}** ki sabhi **{total_cnt}** staff ki attendance complete ho chuki hai!")
        else:
            selections = {}
            for s_name in pending_staff:
                sal = staff_salary_map.get(s_name, 0.0)
                col_n, col_s = st.columns([2, 3])
                with col_n:
                    st.markdown(f"**{s_name}**  \n`⏳ Pending` (₹{sal:,.0f})")
                with col_s:
                    selections[s_name] = st.radio(
                        f"Status {s_name}",
                        ["Pending", "Present", "Absent", "Half Day"],
                        index=0,
                        horizontal=True,
                        label_visibility="collapsed",
                        key=f"blk_{firm_name}_{b_date_str}_{s_name}"
                    )

            if st.button("💾 Save All Marked Attendance", type="primary", use_container_width=True, key=f"blk_save_{firm_name}"):
                saved_now = 0
                for s_name, st_val in selections.items():
                    if st_val != "Pending":
                        sal = staff_salary_map.get(s_name, 0.0)
                        per_day = round(sal / 30.0, 2) if sal > 0 else 0.0
                        amt = per_day if st_val == "Present" else (round(per_day / 2.0, 2) if st_val == "Half Day" else 0.0)
                        append_sheet(att_tab, [b_date_str, firm_name, s_name, sal, st_val, "", st.session_state.user, "Monthly", 1, amt])
                        saved_now += 1
                if saved_now > 0:
                    st.success(f"✅ {saved_now} staff ki attendance save ho gayi!")
                    st.rerun()
                else:
                    st.warning("Pehle kam se kam 1 staff ka Present / Absent / Half Day select karo.")
        st.divider()
        
    # Owner check (Vivek Sharma)
    is_vivek_owner = "vivek sharma" in str(st.session_state.get("user", "")).lower()

    if cur_type != "Monthly" or add_new_mode:
        
    # Form ki jagah direct columns taaki Name change hote hi Rate/Salary auto-fill ho sake
        att_date = st.date_input("Date", value=date.today(), disabled=not is_vivek_owner, key=f"att_dt_{cur_type}")
        staff_name = st.text_input("Name", key=f"att_new_name_{cur_type}") if (add_new_mode or not saved_names) else st.selectbox("Select Name", saved_names, key=f"att_sel_{cur_type}")
    
        # Selected bande ka pichhla saved Rate/Salary sheet se auto-fetch karo
        default_rate = 500.0 if cur_type != "Milk" else 60.0
        if not add_new_mode and not firm_df.empty and staff_name:
            prev_rows = firm_df[firm_df['Staff Name'].astype(str).str.strip() == str(staff_name).strip()]
            if 'Type' in prev_rows.columns:
                prev_rows = prev_rows[prev_rows['Type'].astype(str).str.strip().str.lower() == cur_type.lower()]
            if not prev_rows.empty:
                rate_col = 'Rate' if 'Rate' in prev_rows.columns else ('Amount' if 'Amount' in prev_rows.columns else None)
                if rate_col:
                    try:
                        default_rate = float(prev_rows.iloc[-1][rate_col])
                    except Exception:
                        pass
    
        rate_val = st.number_input(
            "Rate / Amount (₹)",
            min_value=0.0,
            step=50.0,
            value=default_rate,
            key=f"att_rate_{cur_type}_{staff_name}"
        )
        qty_val = st.number_input("Qty", min_value=0.25, step=0.25, value=1.0, key=f"att_qty_{cur_type}") if cur_type in ["Dihadi", "Milk"] else 1.0
    
        clean_status = st.radio("Status", ["Present", "Half Day", "Absent"], horizontal=True, key=f"att_st_{cur_type}") if cur_type == "Monthly" else ("Advance" if cur_type == "Advance" else cur_type)
        amount = round(rate_val / 30, 2) if (cur_type == "Monthly" and clean_status == "Present") else (round((rate_val / 30) * 0.5, 2) if (cur_type == "Monthly" and clean_status == "Half Day") else (0.0 if cur_type == "Monthly" else round(rate_val * qty_val, 2)))
        note = st.text_input("Note", key=f"att_note_{cur_type}")
    
        if st.button("✅ Save Entry", use_container_width=True, type="primary", key=f"att_save_{cur_type}"):
            if staff_name.strip():
                append_sheet(att_tab, [str(att_date), firm_name, staff_name.strip(), rate_val, clean_status, note, st.session_state.user, cur_type, qty_val, amount])
                st.session_state[f"reset_{tgl_key}"] = True
                st.success("✅ Saved!")
                st.rerun()

    if not firm_df.empty:
        disp_df = firm_df.copy()
        if 'Date' in disp_df.columns:
            raw_d = disp_df['Date'].astype(str).str.strip()
            ist_d = pd.to_datetime(raw_d, errors='coerce', utc=True)
            disp_df['Date'] = ist_d.dt.tz_convert('Asia/Kolkata').dt.strftime('%Y-%m-%d').fillna(raw_d.str.slice(0, 10))
            st.dataframe(disp_df, use_container_width=True)
        # --- Owner-Only Edit Access (Vivek Sharma) — Old Attendance / Monthly Salary / All Entries ---
        if is_vivek_owner:
            with st.expander("🔐 Owner Edit Panel (Old Attendance / Monthly Salary / All Entries)"):
                df_all = get_sheet_df(att_tab) if "get_sheet_df" in globals() else firm_df.copy()
                if not df_all.empty:
                    options = [
                        f"{idx} | {r.get('Date', '')} | {r.get('Staff Name', '')} | {r.get('Type', '')} | {r.get('Status', '')} | ₹{r.get('Amount', '')}"
                        for idx, r in df_all.iterrows()
                    ]
                    sel_opt = st.selectbox("Select Entry to Edit", options, key="owner_edit_sel")
                    r_idx = int(sel_opt.split(" | ")[0])
                    old_r = df_all.loc[r_idx]

                    ec1, ec2, ec3 = st.columns(3)
                    with ec1:
                        try:
                            cur_r = float(old_r.get("Rate", old_r.get("Amount", 0)) or 0)
                        except Exception:
                            cur_r = 0.0
                        new_rate = st.number_input("New Rate / Salary (₹)", min_value=0.0, value=cur_r, step=50.0, key=f"ow_rate_{r_idx}")
                    with ec2:
                        st_opts = ["Present", "Half Day", "Absent", "Dihadi", "Milk", "Advance"]
                        cur_st = str(old_r.get("Status", "Present"))
                        new_status = st.selectbox("New Status", st_opts, index=st_opts.index(cur_st) if cur_st in st_opts else 0, key=f"ow_st_{r_idx}")
                    with ec3:
                        try:
                            cur_q = float(old_r.get("Qty", 1) or 1)
                        except Exception:
                            cur_q = 1.0
                        new_qty = st.number_input("New Qty", min_value=0.25, value=cur_q, step=0.25, key=f"ow_qty_{r_idx}")

                    new_note = st.text_input("New Note", value=str(old_r.get("Note", "")), key=f"ow_note_{r_idx}")
                    new_t = str(old_r.get("Type", cur_type))
                    new_amt = round(new_rate / 30, 2) if (new_t == "Monthly" and new_status == "Present") else (round((new_rate / 30) * 0.5, 2) if (new_t == "Monthly" and new_status == "Half Day") else (0.0 if new_t == "Monthly" else round(new_rate * new_qty, 2)))

                    if st.button("💾 Update Entry in Sheet", key=f"ow_upd_{r_idx}"):
                        try:
                            ws = sh.worksheet(att_tab)
                            row_num = r_idx + 2  # row 1 header hai
                            updated_vals = [
                                str(old_r.get("Date", "")),
                                str(old_r.get("Firm", firm_name)),
                                str(old_r.get("Staff Name", "")),
                                new_rate,
                                new_status,
                                new_note,
                                str(old_r.get("Marked By", st.session_state.user)),
                                new_t,
                                new_qty,
                                new_amt,
                            ]
                            ws.update(f"A{row_num}", [updated_vals])
                            st.success(f"✅ Updated: {old_r.get('Staff Name', '')} ({old_r.get('Date', '')})")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Update error: {e}")

def render_letterhead_ai(firm_name):
    st.subheader(f"📝 {firm_name} — AI Letter Pad")

    # SA (Shiva Agro) Mandi selector — Owner se poochhegi
    sa_mandi = "Lukhi Mandi"
    if firm_name == "SHIVA AGRO":
        sa_mandi = st.radio(
            "📍 Kis Mandi ka letter pad banana hai?",
            ["Lukhi Mandi", "Pipli Mandi"],
            horizontal=True,
            key="sa_mandi_choice"
        )

    # Exact Original Letterhead Details
    if firm_name == "SHIVA ENTERPRISES":
        lh_pan = "PAN:- ARCPS1616F"
        lh_gst = "GSTIN:- 06ARCPS1616F2Z1"
        lh_title = "Shiva Enterprises"
        lh_addr = "Ladwa Road, Village. Sirsma, Distt. Kurukshetra"
        lh_contact = "Email: birbalsharmabs456@gmail.com   |   Mob. 94160-35837"
        lh_sign = "For Shiva Enterprises"
        lh_code = "SE"
    elif firm_name == "SHIVA AGRO":
        lh_pan = "PAN:- MYAPS4685M"
        lh_gst = ""
        lh_title = "Shiva Agro"
        if sa_mandi == "Pipli Mandi":
            lh_addr = "Anaj Mandi, Pipli (Kurukshetra)"
            lh_contact = "Email: birbalsharmabs456@gmail.com   |   Mobile No. 70157-39095"
            lh_code = "SA_Pipli"
        else:
            lh_addr = "Anaj Mandi, Lukhi (Kurukshetra)"
            lh_contact = "Email: birbalsharmabs456@gmail.com   |   Mob. 70157-39095, 94160-35837"
            lh_code = "SA_Lukhi"
        lh_sign = "For Shiva Agro"
    else:
        lh_pan = "PAN:- AQPPS9253C"
        lh_gst = ""
        lh_title = "Radhey Agro Industries"
        lh_addr = "Ladwa Road Vill. Mathana, Distt Kurukshetra"
        lh_contact = "Email: birbalsharmabs456@gmail.com   |   Mob. 70157-39095, 94160-35837"
        lh_sign = "For Radhey Agro Industries"
        lh_code = "RAI"

    # In-App Voice Mic Input
    st.markdown("**🎤 Voice se bol kar letter banayein:**")
    audio_val = st.audio_input("Mic button daba kar bolein", key=f"lh_mic_{lh_code}")
    typed_msg = st.text_area("Ya rough points type karein:", height=95, key="lh_rough_txt")

    c_l1, c_l2 = st.columns(2)
    with c_l1:
        ref_no = st.text_input("Ref. No.", value="", placeholder="e.g. 2026/01")
    with c_l2:
        letter_date = st.date_input("Date", value=date.today())

    letter_lang = st.radio("Language:", ["English (Formal)", "Hindi (औपचारिक)"], horizontal=True)

    if st.button("🤖 Generate Letter", type="primary", use_container_width=True):
        if audio_val is not None or typed_msg.strip():
            with st.spinner("AI letter draft kar raha hai..."):
                try:
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    contents = []
                    prompt = (
                        f"Write a clean, formal official business letter body ONLY (no top letterhead address, no extra commentary) "
                        f"for {lh_title} ({lh_addr}) in {letter_lang}. "
                        "Do NOT include Ref No or Date at the top of the letter body. Start directly with 'To,'. "
                        f"Write a clean, formal official business letter body ONLY (no top letterhead address, no extra commentary) "
                        f"Ref No: {ref_no or 'N/A'}, Date: {letter_date.strftime('%d/%m/%Y')}. "
                        f"Use the following instructions/points: {typed_msg}"
                    )
                    contents.append(prompt)
                    if audio_val is not None:
                        contents.append(types.Part.from_bytes(data=audio_val.getvalue(), mime_type="audio/wav"))
                    resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=contents)
                    st.session_state["draft_letter"] = resp.text.strip()
                    st.success("✅ Letter ready!")
                except Exception as e:
                    st.error(f"AI Error: {e}")
        else:
            st.warning("⚠️ Pehle mic se bolein ya rough points likhein!")

    if st.session_state.get("draft_letter"):
        edited = st.text_area("Edit Letter Body:", value=st.session_state["draft_letter"], height=260, key="lh_edit_area")

        # --- CLEAN MARKDOWN STARS (**...**) ---
        from pypdf import PdfReader, PdfWriter
        lh_files = {
            "SE": "lh_se.pdf",
            "SA_Lukhi": "lh_sa_lukhi.pdf",
            "SA_Pipli": "lh_sa_pipli.pdf",
            "RAI": "lh_rai.pdf"
        }
        tpl_path = lh_files.get(lh_code, "")
        use_tpl = bool(tpl_path and os.path.exists(tpl_path))

        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=A4)
        w, h = A4

        if not use_tpl:
            # Fallback if PDF template not uploaded yet
            c.setStrokeColorRGB(0.15, 0.15, 0.15)
            c.setLineWidth(1)
            c.rect(24, 24, w - 48, h - 48)
            c.setFont("Helvetica-Bold", 9)
            c.drawString(40, h - 46, lh_pan)
            if lh_gst:
                c.drawRightString(w - 40, h - 46, lh_gst)
            c.setFillColorRGB(0.0, 0.35, 0.25)
            c.setFont("Helvetica-Bold", 20)
            c.drawCentredString(w / 2, h - 72, lh_title.upper())
            c.setFillColorRGB(0.1, 0.1, 0.1)
            c.setFont("Helvetica-Bold", 10.5)
            c.drawCentredString(w / 2, h - 89, lh_addr)
            c.setFont("Helvetica", 9.5)
            c.drawCentredString(w / 2, h - 104, lh_contact)
            c.setLineWidth(1.5)
            c.line(32, h - 114, w - 32, h - 114)

        # Ref No & Date row (aligned for original letterhead)
        c.setFillColorRGB(0.05, 0.05, 0.05)
        c.setFont("Helvetica-Bold", 10)
        y_ref = h - 195 if use_tpl else h - 136
        if not use_tpl:
            if ref_no:
                c.drawString(40, y_ref, f"{ref_no}")
            c.drawRightString(w - 45, y_ref, f"{letter_date.strftime('%d/%m/%Y')}")
        y = y_ref - 8
        # Sirf Date — black line ke neeche right side mein clean gap ke saath
        c.setFillColorRGB(0.05, 0.05, 0.05)
        c.setFont("Helvetica-Bold", 10)
        y_date = h - 242 if use_tpl else h - 136
        c.drawRightString(w - 45, y_date, f"Date: {letter_date.strftime('%d/%m/%Y')}")
        y = y_date - 20
        for para in edited.split("\n"):
            p_txt = para.strip()
            if not p_txt:
                y -= 8
                continue
            is_bold = p_txt.startswith("**") and p_txt.endswith("**") or p_txt.lower().startswith("subject:")
            clean_p = p_txt.replace("**", "").strip()
            f_name = "Helvetica-Bold" if is_bold else "Helvetica"
            c.setFont(f_name, 10.5)
            for line in simpleSplit(clean_p, f_name, 10.5, w - 90):
                if y < 95:
                    c.showPage()
                    c.setFont(f_name, 10.5)
                    y = h - 60
                c.drawString(45, y, line)
                y -= 15

        # Signature Block
        y_sig = min(y - 32, 115)
        c.setFont("Helvetica-Bold", 10.5)
        c.drawRightString(w - 48, y_sig, lh_sign)
        c.setFont("Helvetica", 9.5)
        c.drawRightString(w - 48, y_sig - 30, "(Prop. / Authorised Signatory)")
        c.save()

        # Merge text layer ON TOP of your exact original letterhead PDF
        if use_tpl:
            base_pdf = PdfReader(tpl_path)
            overlay_pdf = PdfReader(io.BytesIO(buf.getvalue()))
            writer = PdfWriter()
            writer.add_page(base_pdf.pages[0])
            writer.pages[0].merge_page(overlay_pdf.pages[0])
            for i in range(1, len(overlay_pdf.pages)):
                writer.add_page(overlay_pdf.pages[i])
            final_buf = io.BytesIO()
            writer.write(final_buf)
            pdf_out = final_buf.getvalue()
            final_buf = io.BytesIO()
            writer.write(final_buf)
            pdf_out = final_buf.getvalue()
        else:
            pdf_out = buf.getvalue()
        st.download_button(
            f"📥 Download {lh_code} Letterhead PDF",
            data=pdf_out,
            file_name=f"{lh_code}_Letter_{letter_date.strftime('%Y%m%d')}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True
        )

# ================= HOME DASHBOARD =================
def render_home_dashboard():
    st.markdown(
        f"""
        <div class="season-banner">
            <div style="background:rgba(255,255,255,0.16); width:42px; height:42px; border-radius:12px; display:flex; align-items:center; justify-content:center; font-size:21px;">🌱</div>
            <div>
                <div style="font-size:15px; font-weight:800;">{tr('season_title')}</div>
                <div style="font-size:12px; opacity:0.9;">{tr('season_sub')}</div>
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
        rem_col = df_l["remarks"].astype(str).str.lower() if "remarks" in df_l.columns else pd.Series([""] * len(df_l))
        combined = item_col + " " + rem_col

        is_rice = combined.str.contains("rice|chawal|चावल|sella|basmati|parmal|steam|pds|cmr|frk", na=False)
        is_paddy = combined.str.contains("paddy|jeeri|जीरी|धान", na=False)
        is_unload = type_col.str.contains(r"unload|utrai|उतर|उत्त|\bin\b|आवक|received", na=False)
        is_load = type_col.str.contains(r"load|ladai|लदा|\bout\b|निकासी|dispatch", na=False) & (~is_unload)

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
                            <div class="ov-title">{tr('stock_title')}</div>
                            <div class="ov-sub">{tr('stock_sub')}</div>
                        </div>
                    </div>
                    <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:4px 10px; border-radius:20px;">{total_all_bags:,} {tr('bags')}</span>
                </div>
                <div class="grid-2x2">
                    <div class="stat-box"><div class="stat-lbl">{tr('rice_in')}</div><div class="stat-val">{rice_rec:,}</div></div>
                    <div class="stat-box"><div class="stat-lbl">{tr('rice_out')}</div><div class="stat-val-dark">{rice_disp:,}</div></div>
                    <div class="stat-box"><div class="stat-lbl">{tr('paddy_in')}</div><div class="stat-val">{paddy_rec:,}</div></div>
                    <div class="stat-box"><div class="stat-lbl">{tr('paddy_out')}</div><div class="stat-val-amber">{paddy_disp:,}</div></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )
        return

    if role == "labour":
        df_lab = load_sheet("labour", active_firm)
        tot_lab = pd.to_numeric(df_lab["total_amount"], errors="coerce").fillna(0).sum() if (not df_lab.empty and "total_amount" in df_lab.columns) else 0.0
        st.markdown(f'<div class="overview-card"><div class="ov-title">{tr("labour_ov")}</div><div class="stat-box" style="margin-top:10px;"><div class="stat-lbl">{tr("tot_lab")}</div><div class="stat-val">₹{tot_lab:,.2f}</div></div></div>', unsafe_allow_html=True)
        return

    if role == "attendance":
        st.markdown(f'<div class="overview-card"><div class="ov-title">{tr("att_ov")}</div><div class="ov-sub" style="margin-top:6px;">{tr("att_sub")}</div></div>', unsafe_allow_html=True)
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
                        <div class="ov-title">{tr('fin_title')}</div>
                        <div class="ov-sub">{tr('fin_sub')}</div>
                    </div>
                </div>
            </div>
            <div class="grid-2x2">
                <div class="stat-box"><div class="stat-lbl">{tr('tot_sales')}</div><div class="stat-val">₹{tot_sale:,.0f}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('tot_pur')}</div><div class="stat-val-dark">₹{tot_pur:,.0f}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('pending_pay')}</div><div class="stat-val-amber">₹{tot_pending:,.0f}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('received')} ({pct_rec}%)</div><div class="stat-val">₹{tot_rec:,.0f}</div></div>
            </div>
            <div style="margin-top:14px; background:#f8faf9; border:1px solid #e8efec; border-radius:12px; padding:12px;">
                <div style="display:flex; justify-content:space-between; font-size:12px; font-weight:700; color:#374151; margin-bottom:6px;">
                    <span>{tr('coll_prog')}</span><span style="color:#007958;">{pct_rec}% {tr('received')}</span>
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
                        <div class="ov-title">{tr('stock_title')}</div>
                        <div class="ov-sub">{tr('stock_sub')}</div>
                    </div>
                </div>
                <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:4px 10px; border-radius:20px;">{total_all_bags:,} {tr('bags')}</span>
            </div>
            <div class="grid-2x2">
                <div class="stat-box"><div class="stat-lbl">{tr('rice_in')}</div><div class="stat-val">{rice_rec:,}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('rice_out')}</div><div class="stat-val-dark">{rice_disp:,}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('paddy_in')}</div><div class="stat-val">{paddy_rec:,}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('paddy_out')}</div><div class="stat-val-amber">{paddy_disp:,}</div></div>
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
                <div style="background:#007958; color:#ffffff; width:46px; height:46px; border-radius:50%; display:flex; align-items:center; justify-content:center; font-size:20px;">👤</div>
                <div>
                    <div style="font-size:16px; font-weight:800; color:#111827;">{html.escape(str(st.session_state.user))}</div>
                    <span style="background:#e6f4ef; color:#007958; font-size:11px; font-weight:700; padding:2px 10px; border-radius:12px;">{html.escape(role_badge)}</span>
                </div>
            </div>
            <div class="grid-2x2">
                <div class="stat-box"><div class="stat-lbl">{tr('active_firm')}</div><div style="font-size:13px; font-weight:800; color:#111827;">{html.escape(active_firm)}</div></div>
                <div class="stat-box"><div class="stat-lbl">{tr('firm_code')}</div><div style="font-size:13px; font-weight:800; color:#007958;">{html.escape(f_code)}</div></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    lc1, lc2 = st.columns(2)
    with lc1:
        if st.button("English", use_container_width=True, type="primary" if st.session_state.lang == "en" else "secondary", key="set_lang_en"):
            st.session_state.lang = "en"
            st.rerun()
    with lc2:
        if st.button("हिन्दी", use_container_width=True, type="primary" if st.session_state.lang == "hi" else "secondary", key="set_lang_hi"):
            st.session_state.lang = "hi"
            st.rerun()

    st.markdown(f"**{tr('acc_sync')}**")
    if st.button(tr("sync_btn"), use_container_width=True, key="set_sync_btn"):
        st.cache_data.clear()
        st.toast("✅ Synced!", icon="☁️")
        st.rerun()

    if "vivek" in _u:
        with st.expander("🔐 User Session & Lock Control", expanded=False):
            target_u = st.selectbox("Select Staff", list(USERS.keys()), key="owner_lock_sel")
            c_l1, c_l2, c_l3 = st.columns(3)
            with c_l1:
                if st.button("🔒 Lock", use_container_width=True):
                    get_blocked_users().add(target_u)
                    get_active_sessions().pop(target_u, None)
                    st.warning(f"🔒 {target_u} locked!")
            with c_l2:
                if st.button("🔓 Unlock", use_container_width=True):
                    get_blocked_users().discard(target_u)
                    get_active_sessions().pop(target_u, None)
                    get_logout_cooldowns().pop(target_u, None)
                    st.success(f"🔓 {target_u} unlocked!")
            with c_l3:
                active_now = list(get_active_sessions().keys())
                st.caption(f"**Online:** {', '.join(active_now) if active_now else 'None'}")

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    if st.button(tr("logout_btn"), use_container_width=True, type="primary", key="set_logout_btn"):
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
        st.error(tr("no_access"))
    else:
        if "active_work_menu" not in st.session_state:
            st.session_state.active_work_menu = None
        if "active_srv_cat" not in st.session_state:
            st.session_state.active_srv_cat = None

        def _set_cat(c):
            st.session_state.active_srv_cat = c

        def _set_menu(m):
            st.session_state.active_work_menu = m
            st.query_params["work"] = m
            

        if st.session_state.active_work_menu is None or st.session_state.active_work_menu not in allowed_menus:
            _acc_items = [m for m in allowed_menus if any(k in m for k in ["Invoice", "Purchase", "Banking", "Ledger", "CMR", "Day Book", "Tally", "I-Form", "AI Letter"])]
            _lu_items = [m for m in allowed_menus if any(k in m for k in ["Loading", "Unloading"])]
            _oth_items = [m for m in allowed_menus if m not in _acc_items and m not in _lu_items]

            if st.session_state.active_srv_cat is None:
                cats = []
                if _acc_items: cats.append(("Accounts", tr("cat_acc")))
                if _lu_items: cats.append(("Loading", tr("cat_lu")))
                if _oth_items: cats.append(("Staff", tr("cat_oth")))

                for i in range(0, len(cats), 2):
                    cols = st.columns(2)
                    for j in range(2):
                        if i + j < len(cats):
                            c_key, c_lbl = cats[i + j]
                            with cols[j]:
                                st.markdown('<span id="srv-grid-anchor"></span>', unsafe_allow_html=True)
                                st.button(c_lbl, use_container_width=True, key=f"cat_{c_key}", on_click=_set_cat, args=(c_key,))
            else:
                st.button(tr("back_srv"), key="back_to_cats_2", on_click=_set_cat, args=(None,))
                if st.session_state.active_srv_cat == "Accounts":
                    st.markdown(tr("cat_acc_h"))
                    show_items = _acc_items
                elif st.session_state.active_srv_cat == "Loading":
                    st.markdown(tr("cat_lu_h"))
                    show_items = _lu_items
                else:
                    st.markdown(tr("cat_oth_h"))
                    show_items = _oth_items

                for i in range(0, len(show_items), 2):
                    cols = st.columns(2)
                    for j in range(2):
                        if i + j < len(show_items):
                            m_label = show_items[i + j]
                            with cols[j]:
                                st.markdown('<span id="srv-grid-anchor"></span>', unsafe_allow_html=True)
                                st.button(m_label, use_container_width=True, key=f"srv_box_{i+j}", on_click=_set_menu, args=(m_label,))
        else:
            if st.button(tr("back_srv"), key="back_to_services"):
                st.session_state.active_work_menu = None
                st.query_params.pop("work", None)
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
                st.subheader(f"New Invoice — {active_firm}")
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
                sub_total = round(weight * rate, 2)
                sgst = cgst = round(sub_total * 0.025, 2) if tax_type == "CGST + SGST (5%)" else 0.0
                igst = round(sub_total * 0.05, 2) if tax_type == "IGST (5%)" else 0.0
                tax_amount = sgst + cgst + igst
                grand_total = round(sub_total + tax_amount)
                words = amount_in_words(grand_total)
                st.info(f"**Sub Total:** ₹{sub_total:,.2f} | **Tax:** ₹{tax_amount:,.2f} | **Grand Total:** ₹{grand_total:,.2f}")
                if st.button("Save Invoice & Generate Excel", type="primary"):
                    if party_name:
                        append_sheet(bills_tab, [inv_no, str(inv_date), mode, party_name.upper(), address, state_code, gstin.upper(), station_to.upper(), truck_no.upper(), particulars, int(bags), float(weight), float(rate), tax_type, float(tax_amount), float(grand_total), ""])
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
                    if st.form_submit_button("Save Receipt", type="primary"):
                        append_sheet(pay_tab, [str(p_date), p_party, float(p_amt), p_bank, p_rem])
                        st.success("Receipt saved!")
            elif menu == "📒 Party Ledger":
                st.subheader(f"Party Ledger — {active_firm}")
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
                    c1.metric("Billed", f"₹{tot_b:,.0f}")
                    c2.metric("Received", f"₹{tot_p:,.0f}")
                    c3.metric("Balance", f"₹{tot_b - tot_p:,.0f}")
                    st.dataframe(pb, use_container_width=True)
    if "menu" in locals():
        st.write("DEBUG MENU:", menu)
    if "menu" in locals() and ("Cash Book" in str(menu) or "Day Book" in str(menu)):
        st.subheader("📒 Cash Book / Day Book")
        df = load_sheet("Day_Book")
        if df.empty or len(df.columns) < 7:
            df = pd.DataFrame(columns=HEADERS)
        else:
            bal = 0.0
            new_bals = []
            for _, row in df.iterrows():
                amt_val = float(pd.to_numeric(row.iloc[4], errors="coerce") or 0)
                typ_val = str(row.iloc[2]).lower()
                if "deposit" in typ_val or "जमा" in typ_val:
                    bal += amt_val
                else:
                    bal -= amt_val
                new_bals.append(round(bal, 2))
            if len(new_bals) == len(df):
                df["Running_Bal"] = new_bals
            else:
                df["Running_Bal"] = 0.0
            last_bal = float(df["Running_Bal"].iloc[-1]) if not df.empty else 0.0
        with st.form("day_book_form", clear_on_submit=True):
            c1, c2 = st.columns(2)
            with c1:
                ed = st.date_input("Date", value=date.today())
                et = st.selectbox("Type", ["Deposit (जमा)", "Paid (नामे / भुगतान)"])
            with c2:
                pm = st.selectbox("Mode", ["Cash (नकद)", "Bank (बैंक)"])
                amt = st.number_input("Amount ₹", min_value=0.0, step=100.0)
            pn = st.text_input("Party Name")
            rm = st.text_input("Remarks")
            if st.form_submit_button("💾 Save Entry"):
                nb = last_bal + amt if "Deposit" in et else last_bal - amt
                append_sheet("Day_Book", [str(ed), pn.strip(), et, pm, float(amt), round(nb, 2), rm.strip(), active_firm])
                st.success(f"Saved! Balance: ₹{nb:,.2f}")
                st.rerun()
        if "df" in locals() and not df.empty:
            if "firm_name" in df.columns:
                view_df = df[df["firm_name"].astype(str).str.strip().str.upper() == str(active_firm).strip().upper()]
            else:
                view_df = df
            view_df = view_df.copy()
            view_df["_sort_dt"] = pd.to_datetime(view_df.iloc[:, 0], errors="coerce")
            view_df = view_df.sort_values(by="_sort_dt", ascending=True).drop(columns=["_sort_dt"])
            st.dataframe(view_df, use_container_width=True)                        
    if "menu" in locals() and menu == "📄 Tally.ERP 9 Data & XML":
        st.subheader(f"Tally.ERP 9 – {active_firm}")
        bills_df = load_sheet(bills_tab)
        if not bills_df.empty:
            xml = "<ENVELOPE>..."
            for _, r in bills_df.iterrows():
                dt = str(r['inv_date']).replace("-", "")
                xml += f"..."
            xml += "</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"
            st.download_button(...)
# ================= SINGLE FIXED BOTTOM NAVIGATION BAR =================
def _go_tab(tab_name):
    st.session_state.nav_tab = tab_name
    st.query_params["page"] = tab_name
    if tab_name == "Work":
        st.session_state.active_work_menu = None
        st.session_state.active_srv_cat = None
        st.query_params.pop("work", None)
nav_c1, nav_c2, nav_c3 = st.columns(3)
with nav_c1:
    st.button(tr("nav_home"), use_container_width=True, type="primary" if st.session_state.nav_tab == "Home" else "secondary", key="nav_home", on_click=_go_tab, args=("Home",))
    st.markdown('<span id="bottom-nav-anchor"></span>', unsafe_allow_html=True)
with nav_c2:
    st.button(tr("nav_srv"), use_container_width=True, type="primary" if st.session_state.nav_tab == "Work" else "secondary", key="nav_work", on_click=_go_tab, args=("Work",))
    st.markdown('<span class="nav-eq-spacer"></span>', unsafe_allow_html=True)
with nav_c3:
    st.button(tr("nav_set"), use_container_width=True, type="primary" if st.session_state.nav_tab == "Settings" else "secondary", key="nav_settings", on_click=_go_tab, args=("Settings",))
    st.markdown('<span class="nav-eq-spacer"></span>', unsafe_allow_html=True)
