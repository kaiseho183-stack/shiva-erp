from google import genai
import streamlit as st
import pandas as pd
import requests
import json
import base64
from datetime import date
from num2words import num2words
import openpyxl
import pdfplumber
import io

st.set_page_config(page_title="RiceMill ERP | Smart Mill Management", page_icon="🌾", layout="wide")
st.warning("🛠️ Shiva Group ERP abhi update (Under Maintenance) ho raha hai. Kripya 5–10 minute baad try karein.")
st.stop()

st.markdown("""
    <style>
        #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    .stDeployButton {display:none;}
    [data-testid="stToolbar"] {display: none !important;}
    header {background: transparent !important; top: 44px !important;}

    .top-ticker-bar {
        position: fixed;
        top: 0px;
        left: 0px;
        width: 100%;
        height: 44px;
        background: linear-gradient(90deg, #111827, #064e3b, #111827);
        color: #ffffff;
        display: flex;
        align-items: center;
        overflow: hidden;
        z-index: 99999999;
        border-bottom: 2px solid #16a34a;
        box-shadow: 0 2px 10px rgba(0,0,0,0.2);
    }
    .ticker-text {
        display: inline-block;
        white-space: nowrap;
        font-size: 15px;
        font-weight: 700;
        letter-spacing: 0.5px;
        padding-left: 100%;
        animation: scroll-left 18s linear infinite;
    }
    @keyframes scroll-left {
        0% { transform: translateX(0%); }
        100% { transform: translateX(-100%); }
    }
    .block-container {
        padding-top: 75px !important;
    }
    </style>
    <div class="top-ticker-bar">
        <div class="ticker-text">
            <span style="color: #fbbf24;">🕉️ श्री गणेशाय नमः 🕉️</span> &nbsp;&nbsp;&nbsp;✨&nbsp;&nbsp;&nbsp; <span style="color: #fbbf24;">🙏 जय श्री राम 🙏</span> &nbsp;&nbsp;&nbsp;•&nbsp;&nbsp;&nbsp; 🌾 <b>Shiva Group</b>
        </div>
    </div>
""", unsafe_allow_html=True)

SHEET_API_URL = "https://script.google.com/macros/s/AKfycbzacdy75-J8n2hvu-U5Lx3PgxO1WhbsAbouhqRLc_q-rQeQpwUNP_8zHtIbYxbyVwGy/exec"

USERS = {
    "Birbal Sharma (Owner)": ("birbal2026", "owner"),
    "Vivek Sharma (Owner)": ("vivek2026", "owner"),
    "Rajesh (Accountant)": ("rajesh2026", "accountant"),
    "Anil (Accountant)": ("anil2026", "accountant"),
    "Pardeep (Munim)": ("pardeep2026", "munim"),
    "Ravi (Munim)": ("ravi2026", "munim"),
    "Labour / Contractor": ("labour2026", "labour"),
    "Attendance": ("attendancedone", "attendance")
}

FIRMS = {
    "SHIVA ENTERPRISES": {
        "code": "SE", "prefix": "SE/2026-27/", "addr": "Rice Mill - Ladwa Road Village Sirsma",
        "tax_id": "GSTIN:- 06ARCPS1616F2Z1", "bank": "Bank: PUNJAB NATIONAL BANK, THANESAR",
        "ac": "A/C No. 0873008710003326", "ifsc": "IFSC Code:- PUNB0087300",
        "from": "Ladwa Road Village, Sirsma", "sign": "For SHIVA ENTERPRISES"
    },
    "SHIVA AGRO": {
        "code": "SA", "prefix": "SA/2026-27/", "addr": "Anaj Mandi Lukhi, Distt. Kurukshetra",
        "tax_id": "PAN: MYAPS4685M", "bank": "Bank: UNION BANK OF INDIA",
        "ac": "A/C No. 386201010075803", "ifsc": "IFSC Code:- UBIN0538621",
        "from": "Anaj Mandi Lukhi", "sign": "For SHIVA AGRO"
    },
    "RADHEY AGRO INDUSTRIES": {
        "code": "RAI", "prefix": "RAI/2026-27/", "addr": "Salarpur Road, Kurukshetra",
        "tax_id": "PAN:- AQPPS9253C", "bank": "Bank: PUNJAB NATIONAL BANK, THANESAR",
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

if "user" not in st.session_state:
    st.session_state.user = None
    st.session_state.role = None

if not st.session_state.user:
    st.markdown("""
        <style>
        .stApp, [data-testid="stAppViewContainer"], .main {
            background: linear-gradient(135deg, #d1fae5 0%, #fef3c7 100%) !important;
        }
        [data-testid="stForm"] {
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
        [data-testid="stForm"] input, div[data-baseweb="select"] > div {
            background-color: #f3f4f6 !important;
            color: #111827 !important;
            border: 1px solid #d1d5db !important;
            border-radius: 10px !important;
        }
        div[data-baseweb="select"] svg {
            fill: #111827 !important;
        }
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
        footer, [data-testid="stBottom"] {
            display: none !important;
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
            [data-testid="stHeader"] {{
                background: transparent !important;
            }}
            </style>
            """,
            unsafe_allow_html=True
        )
    except FileNotFoundError:
        pass

    st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)
    st.markdown("<h1 style='text-align: center; color: #ffffff; font-weight: 800; text-shadow: 0 2px 6px rgba(0,0,0,0.6);'>🌾 RiceMill ERP</h1>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #f3f4f6; font-weight: 600; text-shadow: 0 1px 4px rgba(0,0,0,0.6);'>Smart Billing, Stock & Labour Management System</p>", unsafe_allow_html=True)

    col_l1, col_l2, col_l3 = st.columns([1, 2, 1])
    with col_l2:
        with st.form("login_form"):
            sel_user = st.selectbox("Select User / उपयोगकर्ता चुनें", list(USERS.keys()))
            pwd = st.text_input("Password (Press Enter to Login)", type="password")
            if st.form_submit_button("Sign In / प्रवेश करें", use_container_width=True, type="primary"):
                correct_pwd, role = USERS[sel_user]
                if pwd == correct_pwd:
                    st.session_state.user = sel_user
                    st.session_state.role = role
                    st.rerun()
                else:
                    st.error("Invalid Password!")
        with st.expander("📱 Install Mobile App (Android / iPhone)"):
            st.markdown("""
            * **Android (Chrome):** Upar **3 dots (⋮)** dabayein → **Add to Home screen / Install app** par click karein.
            * **iPhone (Safari):** Neeche **Share icon (⬆️)** dabayein → **Add to Home Screen** par click karein.
            """)
    st.stop()
import time
import html

import time
import html

import time
import html

# --- Gemini-Style Clean Floating AI Assistant ---
st.markdown(
    """
    <style>
    /* 1. Bottom-Right Circular Green Floating Button */
    div[data-testid="stPopover"] {
        position: fixed !important;
        bottom: 85px !important;
        right: 20px !important;
        left: auto !important;
        width: auto !important;
        z-index: 999999 !important;
    }
    div[data-testid="stPopover"] > button {
        width: 56px !important;
        height: 56px !important;
        min-width: 56px !important;
        max-width: 56px !important;
        border-radius: 50% !important;
        padding: 0 !important;
        background: linear-gradient(135deg, #065f46 0%, #10b981 100%) !important;
        color: #ffffff !important;
        font-size: 25px !important;
        box-shadow: 0 8px 24px rgba(6, 95, 70, 0.45) !important;
        border: 2.5px solid #ffffff !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
    }
    div[data-testid="stPopover"] button svg {
        display: none !important;
    }
    /* Jab Chat OPEN ho to neeche wala icon Red X ban jaye */
    div[data-testid="stPopover"] button[aria-expanded="true"] {
        background: linear-gradient(135deg, #dc2626 0%, #ef4444 100%) !important;
        box-shadow: 0 8px 24px rgba(220, 38, 38, 0.45) !important;
        font-size: 0 !important;
    }
    div[data-testid="stPopover"] button[aria-expanded="true"]::after {
        content: "✖" !important;
        font-size: 22px !important;
        color: #ffffff !important;
        font-weight: 700 !important;
    }
    div[data-testid="stPopover"] button[aria-expanded="true"] * {
        display: none !important;
    }
    /* 2. Chat Popup Box */
    div[data-testid="stPopoverBody"] {
        width: min(360px, 92vw) !important;
        max-height: 78vh !important;
        overflow-y: auto !important;
        border-radius: 20px !important;
        padding: 10px 12px !important;
        box-shadow: 0 16px 40px rgba(0, 0, 0, 0.28) !important;
        border: 1px solid #d1d5db !important;
        background: #ffffff !important;
        color: #1e293b !important;
    }
    div[data-testid="stPopoverBody"] label,
    div[data-testid="stPopoverBody"] p {
        color: #1e293b !important;
    }

    /* 3. Small Red X Button (Top-Right) */
    div[data-testid="stPopoverBody"] .red-cut-btn button {
        background: #ef4444 !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 50% !important;
        width: 28px !important;
        height: 28px !important;
        min-height: 28px !important;
        min-width: 28px !important;
        padding: 0 !important;
        font-size: 13px !important;
        font-weight: 700 !important;
        line-height: 1 !important;
        margin-top: 6px !important;
    }
    div[data-testid="stPopoverBody"] .red-cut-btn button:hover {
        background: #dc2626 !important;
    }

    /* 4. Compact Gemini-Style Chat Input Bar */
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
        Is app mein:
        - Attendance tab mein Monthly Staff (30-day salary cap), Dihadi (QTY x rate), aur Milk deliveries (QTY x rate) ki entry hoti hai.
        - Voice typing Hindi aur English dono support karti hai.
        - Delete buttons sirf Owner role ke paas hain.
        - Standard staff sirf attendance portal use kar sakte hain.
        """
        response = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=f"{system_info}\n\nUser Question: {question_text}"
        )
        reply = response.text
    except Exception as e:
        reply = f"AI se connect karne mein dikkat aayi: {e}"
    st.session_state.ai_chat.append({"role": "assistant", "content": reply})

@st.fragment(run_every=10)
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

    chat_box = st.container(height=250, border=False)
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
    # Top Header + Chhota Red Cut Button (Right side mein)
    col_h1, col_h2 = st.columns([6, 1], vertical_alignment="center")
    with col_h1:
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

    # Gemini-Style Single Input Bar (Text + Mic + Send ek saath)
    user_input = st.chat_input(
        "Ask RiceMill AI...",
        key="ai_chat_input",
        accept_audio=True
    )

    if user_input:
        # Agar user ne voice record karke bheja hai
        if getattr(user_input, "audio", None) is not None:
            audio_bytes = user_input.audio.read()
            if audio_bytes:
                st.session_state.ai_last_active = time.time()
                st.session_state.ai_reminder_sent = False
                st.session_state.ai_chat_ended = False
                st.session_state.ai_chat.append({"role": "user", "content": "🎤 [Voice Message]"})
                try:
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    from google.genai import types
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
        # Agar user ne type karke Enter / Send dabaya hai
        elif getattr(user_input, "text", None):
            ask_erp_ai(user_input.text)
            st.rerun()
            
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

def append_sheet(sheet_name, row_list):
    requests.get(SHEET_API_URL, params={"action": "append", "sheet": sheet_name, "row": json.dumps(row_list)}, timeout=15)
    st.cache_data.clear()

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

# --- TOP MOBILE & DESKTOP CONTROL BAR ---
col_u1, col_u2, col_u3, col_u4 = st.columns([2.5, 3, 1.5, 1.5])
with col_u1:
    st.markdown(f"**👤 {st.session_state.user}**")
with col_u2:
    active_firm = st.selectbox("🏢 Firm / फर्म", list(FIRMS.keys()), label_visibility="collapsed")
with col_u3:
    if st.button("🔄 Sync", use_container_width=True):
        st.cache_data.clear()
        st.rerun()
with col_u4:
    if st.button("🚪 Logout", use_container_width=True):
        st.session_state.user = None
        st.rerun()

f_code = FIRMS[active_firm]["code"]
role = st.session_state.role
def render_purchase_portal(firm_name):
    import os
    import re
    import json
    from io import BytesIO
    from datetime import datetime
    from PIL import Image
    from google.genai import types

    st.subheader(f"🧾 {firm_name} — Purchase Bill Scanner (खरीद बिल)")

    # Purchase bills folder banayein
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

                    # 1. Photo ko PDF mein convert karein (agar already PDF hai to wahi rakhein)
                    if mime == "application/pdf" or uploaded_bill.name.lower().endswith(".pdf"):
                        pdf_bytes = raw_bytes
                    else:
                        img = Image.open(BytesIO(raw_bytes)).convert("RGB")
                        pdf_buf = BytesIO()
                        img.save(pdf_buf, format="PDF", resolution=150.0)
                        pdf_bytes = pdf_buf.getvalue()

                    st.session_state.pur_pdf_bytes = pdf_bytes

                    # 2. AI se Bill Read karein
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    prompt = """
                    Aap ek Indian Rice Mill ke expert Accountant / Munim hain.
                    Is purchase bill (GST invoice, Form-I, kachi parchi, ya handwritten bill) ko dhyan se padho.
                    Hindi, English, Hinglish ya short forms ho sakte hain.

                    Sirf valid JSON return karo, koi extra text nahi. Unclear/missing value ke liye "" do:
                    {
                      "bill_date": "",
                      "bill_no": "",
                      "supplier_name": "",
                      "supplier_gstin": "",
                      "item": "",
                      "bags": "",
                      "weight_qtl": "",
                      "rate": "",
                      "taxable_amount": "",
                      "gst_amount": "",
                      "total_amount": "",
                      "remarks": ""
                    }
                    Date YYYY-MM-DD format mein do. Numbers bina ₹ ya comma ke do.
                    """
                    response = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=[
                            prompt,
                            types.Part.from_bytes(data=raw_bytes, mime_type=mime)
                        ]
                    )
                    raw_txt = response.text.strip()
                    if raw_txt.startswith("```"):
                        raw_txt = raw_txt.split("```")[1]
                        if raw_txt.startswith("json"):
                            raw_txt = raw_txt[4:]
                    data = json.loads(raw_txt.strip())
                    st.session_state.pur_ai_data = data

                    # 3. Clean PDF naam bana kar folder mein save karein
                    safe_bill = re.sub(r"[^A-Za-z0-9_-]", "", str(data.get("bill_no", "") or "NOBILL"))
                    safe_party = re.sub(r"[^A-Za-z0-9_-]", "", str(data.get("supplier_name", "") or "PARTY"))[:20]
                    b_date = data.get("bill_date", "") or str(date.today())
                    pdf_name = f"{firm_name[:4]}_{b_date}_{safe_bill}_{safe_party}.pdf"
                    pdf_path = os.path.join(BILL_FOLDER, pdf_name)
                    with open(pdf_path, "wb") as f:
                        f.write(pdf_bytes)

                    st.session_state.pur_pdf_name = pdf_name
                    st.success(f"✅ Bill scan ho gaya aur `{pdf_path}` save ho gaya!")
                except Exception as e:
                    st.error(f"Scan karne mein dikkat aayi: {e}")

    # Download button for generated PDF
    if st.session_state.pur_pdf_bytes and st.session_state.pur_pdf_name:
        st.download_button(
            label=f"📄 Scanned PDF Download Karein ({st.session_state.pur_pdf_name})",
            data=st.session_state.pur_pdf_bytes,
            file_name=st.session_state.pur_pdf_name,
            mime="application/pdf"
        )

    d = st.session_state.pur_ai_data

    def to_float(v):
        try:
            return float(str(v).replace(",", "").strip()) if str(v).strip() else 0.0
        except Exception:
            return 0.0

    def to_int(v):
        try:
            return int(float(str(v).replace(",", "").strip())) if str(v).strip() else 0
        except Exception:
            return 0

    ai_date = date.today()
    if d.get("bill_date"):
        try:
            ai_date = datetime.strptime(d["bill_date"], "%Y-%m-%d").date()
        except Exception:
            ai_date = date.today()

    # Auto-filled Purchase Form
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
                append_sheet(
                    "purchase",
                    [
                        firm_name, str(p_date), p_no, p_party.upper(), p_gstin.upper(),
                        p_item, p_bags, p_wt, p_rate, p_taxable, p_gst, p_total,
                        st.session_state.pur_pdf_name, p_rem, st.session_state.user
                    ]
                )
                st.success("✅ Purchase entry Google Sheet mein save ho gayi!")
                st.session_state.pur_ai_data = {}
                st.session_state.pur_pdf_bytes = None
                st.session_state.pur_pdf_name = ""
                st.rerun()

    # Saved Purchase History
    df_p = load_sheet("purchase", firm_name)
    if not df_p.empty:
        st.dataframe(df_p, use_container_width=True)

def render_munim_portal(firm_name):
    import json
    from google.genai import types
    from datetime import datetime

    st.subheader(f"🚚 {firm_name} — Loading / Unloading (लोडिंग / उतराई)")

    # --- AI Parchi / Slip Scanner (Kanta Parchi + Munim Handwritten Parchi) ---
    if "lu_ai_data" not in st.session_state:
        st.session_state.lu_ai_data = {}

    with st.expander("📸 AI se Parchi Read Karein (Auto-Fill)", expanded=True):
        uploaded_slip = st.file_uploader(
            "Kanta parchi, builty, ya haath se likhi munim parchi ki photo upload karein",
            type=["jpg", "jpeg", "png"],
            key="lu_slip_upload"
        )
        if uploaded_slip is not None:
            if st.button("🤖 AI se Photo Read Karein", type="primary", key="lu_scan_btn"):
                with st.spinner("AI parchi padh raha hai (Hindi/English)..."):
                    try:
                        client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                        prompt = """
                        Aap ek Indian Rice Mill ke expert Munim / AI Assistant hain.
                        Is photo (chahe computer kanta parchi ho, builty ho, ya haath se likhi munim ki simple/kachi parchi) ko dhyan se padho.
                        Photo mein Hindi, English, Hinglish, ya tuti-futi bhasha aur short forms ho sakte hain.

                        Common mill terms:
                        - date: tareekh, dt (YYYY-MM-DD format mein do; na mile to "" chhodo).
                        - type: "Loading (लदाई)" ya "Unloading (उतराई)" (agar pata na chale to "").
                        - truck_no: gadi no, vehicle, trk (jaise HR58E6864 ya 6864).
                        - bags: katte, bori, bag, nag (sirf number do, jaise 520; na mile to "").
                        - weight: wajan, wt, net wt, qtl, quintal (sirf number do, jaise 260.5; na mile to "").
                        - party_name: party, firm, trader, mandi, naam.
                        - item: dhan, paddy, chawal, rice, 1121, 1718, 1509, PR, etc.
                        - remarks: koi aur zaroori detail.

                        Sirf valid JSON return karo, koi extra text nahi. Unclear/missing value ke liye "" do:
                        {
                          "date": "",
                          "type": "",
                          "party_name": "",
                          "truck_no": "",
                          "item": "",
                          "bags": "",
                          "weight": "",
                          "remarks": ""
                        }
                        """
                        response = client.models.generate_content(
                            model="gemini-3.5-flash-lite",
                            contents=[
                                prompt,
                                types.Part.from_bytes(
                                    data=uploaded_slip.getvalue(),
                                    mime_type=uploaded_slip.type or "image/jpeg"
                                )
                            ]
                        )
                        raw = response.text.strip()
                        if raw.startswith("```"):
                            raw = raw.split("```")[1]
                            if raw.startswith("json"):
                                raw = raw[4:]
                        st.session_state.lu_ai_data = json.loads(raw.strip())
                        st.success("Parchi read ho gayi! Neeche details check karein.")
                    except Exception as e:
                        st.error(f"Photo read karne mein dikkat aayi: {e}")

    d = st.session_state.lu_ai_data

    # Safe defaults from AI data
    ai_date = date.today()
    if d.get("date"):
        try:
            ai_date = datetime.strptime(d["date"], "%Y-%m-%d").date()
        except Exception:
            ai_date = date.today()

    ai_type_idx = 0
    if "unload" in str(d.get("type", "")).lower() or "उतराई" in str(d.get("type", "")):
        ai_type_idx = 1

    def req_label(label, val):
        if d and not str(val).strip():
            return f"{label} :red[* (Pending)]"
        return label

    try:
        ai_bags = int(float(d.get("bags", 0))) if str(d.get("bags", "")).strip() else 0
    except Exception:
        ai_bags = 0

    try:
        ai_wt = float(d.get("weight", 0.0)) if str(d.get("weight", "")).strip() else 0.0
    except Exception:
        ai_wt = 0.0

    # --- Existing Loading / Unloading Form (Auto-filled) ---
    with st.form("munim_form"):
        c1, c2 = st.columns(2)
        with c1:
            m_date = st.date_input(req_label("Date / दिनांक", d.get("date", "")), value=ai_date)
            m_type = st.selectbox("Type / प्रकार", ["Loading (लदाई)", "Unloading (उतराई)"], index=ai_type_idx)
            m_party = st.text_input("Party Name / पार्टी का नाम", value=d.get("party_name", ""))
        with c2:
            m_truck = st.text_input(req_label("Truck No. / गाड़ी नंबर", d.get("truck_no", "")), value=d.get("truck_no", ""))
            m_item = st.text_input("Item / माल", value=d.get("item", "") or "Paddy / Rice")
            m_bags = st.number_input(req_label("Bags / बोरी-कट्टा", d.get("bags", "")), min_value=0, value=ai_bags)
            m_wt = st.number_input(req_label("Weight (Qtl) / वज़न", d.get("weight", "")), min_value=0.0, value=ai_wt)

        m_rem = st.text_input("Remarks / विवरण", value=d.get("remarks", ""))

        if st.form_submit_button("Save Entry / प्रविष्टि सुरक्षित करें", type="primary"):
            missing = []
            if not str(m_date).strip(): missing.append("Date")
            if not str(m_truck).strip(): missing.append("Truck No.")
            if m_bags <= 0: missing.append("Bags")
            if m_wt <= 0: missing.append("Weight")

            if missing:
                st.error(f"⚠️ Yeh zaroori details pending hain: **{', '.join(missing)}** — save karne se pehle inhein bharein.")
            elif m_party:
                append_sheet("loading", [firm_name, str(m_date), st.session_state.user, m_type, m_party.upper(), m_truck.upper(), m_item, m_bags, m_wt, m_rem])
                st.success("✅ Loading/Unloading entry Google Sheet mein save ho gayi!")
                st.session_state.lu_ai_data = {}
                st.rerun()
            else:
                st.warning("Party Name / पार्टी का नाम bharna zaroori hai.")

    df_l = load_sheet("loading", firm_name)
    if not df_l.empty:
        st.dataframe(df_l, use_container_width=True)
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
            st.success(f"Saved ₹{total_amt:,.2f} for {thekedar} in {firm_name}!")
    if not df_lab.empty and 'thekedar' in df_lab.columns:
        df_lab['total_amount'] = pd.to_numeric(df_lab['total_amount'], errors='coerce').fillna(0)
        sel_t = st.selectbox("Filter Thekedar / ठेकेदार चुनें", ["All"] + df_lab['thekedar'].unique().tolist())
        v_df = df_lab if sel_t == "All" else df_lab[df_lab['thekedar'] == sel_t]
        st.metric("Total Payable (कुल मजदूरी)", f"₹{v_df['total_amount'].sum():,.2f}")
        st.dataframe(v_df, use_container_width=True)
import streamlit.components.v1 as components

def render_attendance_portal(firm_name):
    st.subheader(f"📋 {firm_name} — Attendance, Dihadi & Milk / हाज़िरी, दिहाड़ी और दूध")
    att_tab = "Attendance"

    # --- 1. ENTRY TYPE SELECT ---
    entry_type = st.radio(
        "Entry Type / प्रकार चुनें",
        ["Monthly Staff / मासिक स्टाफ", "Dihadi / दिहाड़ी", "Milk / दूध"],
        horizontal=True
    )

    # --- 2. MIC (VOICE-TO-TEXT) HELPER ---
    with st.expander("🎤 Voice Input / बोलकर लिखें (Hindi / English)"):
        lang_choice = st.radio("Language", ["hi-IN (Hindi)", "en-IN (English)"], horizontal=True)
        lang_code = "hi-IN" if "hi-IN" in lang_choice else "en-IN"
        mic_html = f"""
        <div style="margin-bottom: 5px;">
            <button id="mic-btn" style="background-color: #0f766e; color: white; border: none; padding: 8px 14px; border-radius: 6px; font-size: 14px; cursor: pointer;">
                🎤 Mic Dabayein & Bolein
            </button>
            <span id="mic-status" style="color: #9ca3af; font-size: 12px; margin-left: 8px;">Tap & Speak</span>
            <input id="mic-output" type="text" readonly placeholder="Bolne ke baad text yahan dikhega..."
                style="width: 100%; padding: 6px; margin-top: 6px; border-radius: 5px; border: 1px solid #4b5563; background: #1f2937; color: white;" />
        </div>
        <script>
        const btn = document.getElementById('mic-btn');
        const status = document.getElementById('mic-status');
        const output = document.getElementById('mic-output');
        const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
        if (SpeechRecognition) {{
            const recognition = new SpeechRecognition();
            recognition.lang = '{lang_code}';
            btn.onclick = () => {{ recognition.start(); status.innerText = '🔴 Sun raha hai...'; }};
            recognition.onresult = (e) => {{ output.value = e.results[0][0].transcript; status.innerText = '✅ Copy karke neeche paste karein'; }};
        }} else {{
            status.innerText = 'Browser mein Mic support nahi hai.';
        }}
        </script>
        """
        components.html(mic_html, height=110)

    # --- 3. ADD FORM ---
    with st.form("attendance_form"):
        c1, c2, c3 = st.columns(3)
        with c1:
            is_att_owner = str(st.session_state.get("role", "")).strip().lower() == "owner"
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
            if "Milk" in entry_type:
                staff_name = st.text_input("Vendor / दूध वाले का नाम")
            else:
                staff_name = st.text_input("Name / नाम")
        with c3:
            if "Monthly" in entry_type:
                rate_val = st.number_input("Monthly Salary (₹)", min_value=0.0, step=500.0, value=32000.0)
                qty_val = 1.0
            elif "Dihadi" in entry_type:
                rate_val = st.number_input("Daily Rate / दिहाड़ी (₹)", min_value=0.0, step=50.0, value=500.0)
                qty_val = st.number_input("No. of Days / Labour (संख्या)", min_value=0.5, step=0.5, value=1.0)
            else:
                rate_val = st.number_input("Rate per Litre / भाव (₹)", min_value=0.0, step=2.0, value=60.0)
                qty_val = st.number_input("Quantity (Litre / लीटर)", min_value=0.25, step=0.25, value=1.0)

        if "Monthly" in entry_type:
            status = st.selectbox("Status / हाज़िरी", ["Present / उपस्थित", "Half Day / आधा दिन", "Absent / अनुपस्थित"])
            clean_status = status.split(" / ")[0]
            clean_type = "Monthly"
            amount = 0.0
        elif "Dihadi" in entry_type:
            clean_status = "Present"
            clean_type = "Dihadi"
            amount = round(rate_val * qty_val, 2)
            st.info(f"💰 Total Dihadi Amount: ₹{amount}")
        else:
            clean_status = "Delivered"
            clean_type = "Milk"
            amount = round(rate_val * qty_val, 2)
            st.info(f"🥛 Total Milk Amount: ₹{amount}")

        note = st.text_input("Note / टिप्पणी (Optional)")

        if st.form_submit_button("✅ Save Entry / सेव करें", use_container_width=True):
            if staff_name.strip():
                row = {
                    "Date": str(att_date),
                    "Firm Name": firm_name,
                    "Staff Name": staff_name.strip(),
                    "Monthly Salary": rate_val,
                    "Status": clean_status,
                    "Note": note,
                    "Marked By": st.session_state.user,
                    "Type": clean_type,
                    "Qty": qty_val,
                    "Amount": amount
                }
                row_list = [
                    str(att_date),          # A: Date
                    firm_name,              # B: Firm Name
                    staff_name.strip(),     # C: Staff Name
                    rate_val,               # D: Monthly Salary / Rate
                    clean_status,           # E: Status
                    note,                   # F: Note
                    st.session_state.user,  # G: Marked By
                    clean_type,             # H: Type (Monthly / Dihadi / Milk)
                    qty_val,                # I: QTY
                    amount                  # J: Amount
                ]
                append_sheet("Attendance", row_list)
                st.success(f"✅ {clean_type} entry saved for {staff_name}!")
                st.cache_data.clear()
            else:
                st.error("⚠️ Please enter Name / कृपया नाम लिखें!")

    st.markdown("---")
    st.markdown("### 📊 Monthly Summary / मासिक हिसाब")

    df = load_sheet(att_tab)
    if df is not None and not df.empty:
        if 'Firm Name' in df.columns:
            df = df[df['Firm Name'] == firm_name]
        st.dataframe(df, use_container_width=True)

        if 'Type' in df.columns:
            # 1) Monthly Staff Calculation (30-Day Cap)
            df_m = df[df['Type'] == 'Monthly'].copy()
            if not df_m.empty:
                st.markdown("#### 👷 Monthly Staff (30-Day Cap)")
                df_m['days'] = df_m['Status'].map({"Present": 1.0, "Half Day": 0.5, "Absent": 0.0}).fillna(0.0)
                df_m['Monthly Salary'] = pd.to_numeric(df_m['Monthly Salary'], errors='coerce').fillna(0.0)
                sum_m = df_m.groupby(['Staff Name', 'Monthly Salary'], as_index=False)['days'].sum()
                sum_m['Payable (₹)'] = sum_m.apply(
                    lambda r: min(r['Monthly Salary'], round((r['Monthly Salary'] / 30.0) * r['days'], 2)),
                    axis=1
                )
                st.dataframe(sum_m, use_container_width=True)

            # 2) Dihadi Summary
            df_d = df[df['Type'] == 'Dihadi'].copy()
            if not df_d.empty:
                st.markdown("#### 🔨 Dihadi Total / दिहाड़ी का हिसाब")
                df_d['Qty'] = pd.to_numeric(df_d['Qty'], errors='coerce').fillna(0.0)
                df_d['Amount'] = pd.to_numeric(df_d['Amount'], errors='coerce').fillna(0.0)
                sum_d = df_d.groupby('Staff Name', as_index=False)[['Qty', 'Amount']].sum()
                st.dataframe(sum_d, use_container_width=True)

            # 3) Milk Summary
            df_milk = df[df['Type'] == 'Milk'].copy()
            if not df_milk.empty:
                st.markdown("#### 🥛 Milk Total / दूध का हिसाब")
                df_milk['Qty'] = pd.to_numeric(df_milk['Qty'], errors='coerce').fillna(0.0)
                df_milk['Amount'] = pd.to_numeric(df_milk['Amount'], errors='coerce').fillna(0.0)
                sum_milk = df_milk.groupby('Staff Name', as_index=False)[['Qty', 'Amount']].sum()
                sum_milk.columns = ['Vendor Name', 'Total Litres', 'Total Amount (₹)']
                st.dataframe(sum_milk, use_container_width=True)

        # --- OWNER ONLY DELETE ---
        if st.session_state.role == "owner":
            st.warning("🔒 Owner Controls / मालिक के लिए")
            if str(st.session_state.get("role", "")).strip().lower() == "owner":
                if st.button("🗑️ Delete Last Entry / आखिरी एंट्री डिलीट करें"):
                    st.info("Delete action triggered (Owner only).")
        else:
            st.info("🔒 Attendance edit / delete karne ka adhikar sirf Owner ke paas hai.")
    else:
        st.info("Abhi koi entry nahi hai / No entries yet.")
if role == "munim":
    munim_page = st.selectbox(
        "📌 Select Section / विभाग चुनें",
        ["🚛 Munim Loading Log", "🕒 Attendance"]
    )
    if munim_page == "🚛 Munim Loading Log":
        render_munim_portal(active_firm)
    else:
        render_attendance_portal(active_firm)
    st.stop()
    render_munim_portal(active_firm)
    st.stop()
elif role == "labour":
    render_labour_portal(active_firm)
    st.stop()
elif role == "attendance":
    render_attendance_portal(active_firm)
    st.stop()
bills_tab = f"{f_code}_bills"
pay_tab = f"{f_code}_payments"

st.markdown(f"<h2 style='font-size: clamp(18px, 4.2vw, 30px); white-space: nowrap; margin-bottom: 5px;'>🌾 {active_firm} ({f_code}) — ERP</h2>", unsafe_allow_html=True)
# --- ROLE-BASED ACCESS CONTROL (RBAC) ---
_u = str(st.session_state.get("username", st.session_state.get("user", ""))).strip().lower()
_r = str(role).strip().lower()

is_owner = (_r == "owner") or (_u in ["owner1", "owner2"])  # <-- Yahan dono Owners ke exact username/id daalein

# Yahan apne existing Line 1066 wale SAARE options same rakhein
all_menus = [
    "📄 Create Tax Invoice",
    "🧾 Purchase Bill Scanner",
    "🏦 Banking & PDF Statement",
    "📒 Party Ledger",
    "🚛 Munim Loading Log",
    "👷 Labour Hisab",
    "📂 Tally.ERP 9 Data & XML",
    "🕒 Attendance",
    "📒 Cash Book / Day Book (रोकड़ बही)",
]
    # ... (aapke baaki existing menu items yahan same rakhein)

if is_owner:
    allowed_menus = all_menus
elif "anil" in _u:
    # Loading aur Attendance chhodkar baaki sab
    allowed_menus = [
        m for m in all_menus
        if ("loading" not in m.lower()) and ("attendance" not in m.lower())
    ]
elif "rajesh" in _u:
    # Sirf Invoice / Ledger / Sale wala
    allowed_menus = [
        m for m in all_menus
        if any(k in m.lower() for k in ["invoice", "ledger", "sale"])
    ]
elif ("pardeep" in _u) or ("ravi" in _u):
    # Sirf Loading / Unloading aur Attendance
    allowed_menus = [
        m for m in all_menus
        if any(k in m.lower() for k in ["loading", "unloading", "attendance"])
    ]
else:
    allowed_menus = []

if not allowed_menus:
    st.error("⛔ Aapke account ko is section ka access nahi hai. Owner se sampark karein.")
    st.stop()

menu = st.selectbox("📌 Select Section / विभाग चुनें", allowed_menus)
if menu == "🧾 Purchase Bill Scanner":
    render_purchase_portal(active_firm)
elif menu == "📄 Create Tax Invoice":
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
    sub_total = round(weight * rate, 2)
    sgst = cgst = round(sub_total * 0.025, 2) if tax_type == "CGST + SGST (5%)" else 0.0
    igst = round(sub_total * 0.05, 2) if tax_type == "IGST (5%)" else 0.0
    tax_amount = sgst + cgst + igst
    grand_total = round(sub_total + tax_amount)
    words = amount_in_words(grand_total)
    st.info(f"**Sub Total:** ₹{sub_total:,.2f} | **Tax:** ₹{tax_amount:,.2f} | **Grand Total:** ₹{grand_total:,.2f} ({words})")
    if st.button("Save Invoice & Generate Excel", type="primary"):
        if party_name:
            append_sheet(bills_tab, [inv_no, str(inv_date), mode, party_name.upper(), address, state_code, gstin.upper(), station_to.upper(), truck_no.upper(), particulars, int(bags), float(weight), float(rate), tax_type, float(tax_amount), float(grand_total)])
            st.success(f"Saved {inv_no} directly to {bills_tab}!")
            b_data = {'inv_no': inv_no, 'inv_date': inv_date.strftime("%d/%b/%Y"), 'mode': mode, 'party_name': party_name.upper(), 'address': address, 'state_code': state_code, 'gstin': gstin.upper(), 'station_to': station_to.upper(), 'truck_no': truck_no.upper(), 'particulars': particulars, 'bags': bags, 'weight': weight, 'rate': rate, 'sub_total': sub_total, 'sgst': sgst, 'cgst': cgst, 'igst': igst, 'grand_total': grand_total, 'words': words}
            st.download_button("📥 Download Excel Bill", data=generate_shiva_excel(b_data, active_firm), file_name=f"Bill_{inv_no.replace('/', '_')}.xlsx", type="primary")

elif menu == "🏦 Banking & PDF Statement":
    st.subheader(f"Banking — {active_firm} (Sheet: {pay_tab})")
    tab1, tab2 = st.tabs(["Record Receipt", "Upload Bank PDF / Excel"])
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
        up_f = st.file_uploader("Upload Statement (PDF/Excel/CSV)", type=["pdf", "xlsx", "xls", "csv"])
        if up_f:
            if up_f.name.lower().endswith('.pdf'):
                rows = []
                with pdfplumber.open(up_f) as pdf:
                    for page in pdf.pages:
                        t = page.extract_table()
                        if t:
                            rows.extend([[c.replace('\n', ' ').strip() if c else "" for c in r] for r in t if any(r)])
                st.dataframe(pd.DataFrame(rows), use_container_width=True)
            else:
                st.dataframe(pd.read_csv(up_f) if up_f.name.endswith('.csv') else pd.read_excel(up_f), use_container_width=True)

elif menu == "📒 Party Ledger":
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
            col1, col2 = st.columns([2, 6])
            with col1:
                st.download_button(f"📥 Excel {row['inv_no']}", data=generate_shiva_excel(b_data, active_firm), file_name=f"Bill_{str(row['inv_no']).replace('/', '_')}.xlsx", key=f"d_{idx}", type="primary")
            with col2:
                if st.button(f"🗑️ Delete {row['inv_no']}", key=f"x_{idx}"):
                    delete_bill_sheet(bills_tab, row['inv_no'])
                    st.rerun()
            st.divider()
    else:
        st.info(f"No bills recorded yet in {bills_tab}.")

elif menu == "🚛 Munim Loading Log":
    render_munim_portal(active_firm)

elif menu == "👷 Labour Hisab":
    render_labour_portal(active_firm)

elif menu == "🕒 Attendance":
    render_attendance_portal(active_firm)

elif menu == "📒 Cash Book / Day Book (रोकड़ बही)":
    st.title("📒 Cash Book / Day Book (रोकड़ बही)")
    st.caption("Mandi Daily Cash / Bank Ledger — सिर्फ Cash और Bank")

    HEADERS = [
        "Date (तारीख)",
        "Party / Person Name (किस से आए / किसको गए)",
        "Type (प्रकार)",
        "Mode (माध्यम / कैसे आए)",
        "Amount ₹ (कितने आए / गए)",
        "Running Balance ₹ (शेष राशि)",
        "Remarks (विवरण / नोट)"
    ]

    sheet_name = "Day_Book"

    # Aapke app.py ke existing Web URL function se data load karein
    df = load_sheet(sheet_name)
    if df.empty or len(df.columns) < 7:
        df = pd.DataFrame(columns=HEADERS)

    col_date = HEADERS[0]
    col_party = HEADERS[1]
    col_type = HEADERS[2]
    col_mode = HEADERS[3]
    col_amt = HEADERS[4]
    col_bal = HEADERS[5]
    col_rem = HEADERS[6]

    # Current Running Balance nikalna
    last_balance = 0.0
    if not df.empty and col_bal in df.columns:
        bal_series = pd.to_numeric(df[col_bal], errors="coerce").dropna()
        if not bal_series.empty:
            last_balance = float(bal_series.iloc[-1])

    # --- SECTION 1: NEW ENTRY FORM ---
    with st.expander("➕ Nayi Entry Jodein / नई एंट्री जोड़ें", expanded=True):
        with st.form("day_book_form", clear_on_submit=True):
            c1, c2 = st.columns(2)
            with c1:
                entry_date = st.date_input("Date (तारीख)", value=pd.Timestamp.today())
                entry_type = st.selectbox("Type (प्रकार)", [
                    "Deposit (जमा)",
                    "Paid (नामे / भुगतान)"
                ])
            with c2:
                pay_mode = st.selectbox("Mode (माध्यम / कैसे आए)", [
                    "Cash (नकद)",
                    "Bank (बैंक)"
                ])
                amount = st.number_input("Amount ₹ (कितने आए / गए)", min_value=0.0, step=100.0, format="%.2f")

            party_name = st.text_input("Party / Person Name (किस से आए / किसको गए)")
            remarks = st.text_input("Remarks (विवरण / नोट)")

            submitted = st.form_submit_button("💾 Save Entry / सेव करें", use_container_width=True)
            if submitted:
                if amount <= 0:
                    st.error("Kripya Amount ₹0 se zyada dalein!")
                elif not party_name.strip():
                    st.error("Kripya Party / Person Name zaroor likhein!")
                else:
                    if entry_type == "Deposit (जमा)":
                        new_balance = last_balance + float(amount)
                    else:
                        new_balance = last_balance - float(amount)

                    # Aapke app.py ke existing append_sheet function se save karein
                    append_sheet(sheet_name, [
                        str(entry_date),
                        party_name.strip(),
                        entry_type,
                        pay_mode,
                        float(amount),
                        round(new_balance, 2),
                        remarks.strip()
                    ])
                    st.success(f"✅ Entry save ho gayi! Naya Balance: ₹{new_balance:,.2f}")
                    st.rerun()

    st.divider()

    # --- SECTION 2: SUMMARY & TABLE (Auto-Recalculated Balance) ---
    if not df.empty:
        df[col_amt] = pd.to_numeric(df[col_amt], errors="coerce").fillna(0.0)
        df[col_date] = pd.to_datetime(df[col_date], errors="coerce").dt.date

        # --- AUTO RECALCULATE RUNNING BALANCE (Row-by-Row) ---
        df["Signed_Amt"] = df.apply(
            lambda r: r[col_amt] if r[col_type] == "Deposit (जमा)" else -r[col_amt],
            axis=1
        )
        df[col_bal] = df["Signed_Amt"].cumsum().round(2)

        # Overall (All-Time) Cash & Bank Balance — Delete ke baad bhi sahi
        all_cash_dep = df[(df[col_type] == "Deposit (जमा)") & (df[col_mode] == "Cash (नकद)")][col_amt].sum()
        all_cash_paid = df[(df[col_type] == "Paid (नामे / भुगतान)") & (df[col_mode] == "Cash (नकद)")][col_amt].sum()
        live_cash_bal = all_cash_dep - all_cash_paid

        all_bank_dep = df[(df[col_type] == "Deposit (जमा)") & (df[col_mode] == "Bank (बैंक)")][col_amt].sum()
        all_bank_paid = df[(df[col_type] == "Paid (नामे / भुगतान)") & (df[col_mode] == "Bank (बैंक)")][col_amt].sum()
        live_bank_bal = all_bank_dep - all_bank_paid

        # Filters
        f1, f2, f3 = st.columns(3)
        with f1:
            filter_date_from = st.date_input("From Date (कब से)", value=df[col_date].min())
        with f2:
            filter_date_to = st.date_input("To Date (कब तक)", value=df[col_date].max())
        with f3:
            filter_mode = st.selectbox("Filter Mode (माध्यम)", ["All (सभी)", "Cash (नकद)", "Bank (बैंक)"])

        mask = (df[col_date] >= filter_date_from) & (df[col_date] <= filter_date_to)
        if filter_mode != "All (सभी)":
            mask &= (df[col_mode] == filter_mode)
        fdf = df[mask].drop(columns=["Signed_Amt"]).copy()

        # Filtered Period Totals
        total_dep = fdf[fdf[col_type] == "Deposit (जमा)"][col_amt].sum()
        total_paid = fdf[fdf[col_type] == "Paid (नामे / भुगतान)"][col_amt].sum()

        st.markdown("### 💰 Current Live Balance (अब तक का कुल शेष)")
        b1, b2, b3 = st.columns(3)
        b1.metric("💵 Cash in Hand (नकद बचा है)", f"₹{live_cash_bal:,.2f}")
        b2.metric("🏦 Bank Account (अकाउंट में बचा है)", f"₹{live_bank_bal:,.2f}")
        b3.metric("🧮 Total Balance (कुल शेष)", f"₹{(live_cash_bal + live_bank_bal):,.2f}")

        st.divider()

        m1, m2 = st.columns(2)
        m1.metric("🟢 Filtered Deposit (जमा)", f"₹{total_dep:,.2f}")
        m2.metric("🔴 Filtered Paid (भुगतान)", f"₹{total_paid:,.2f}")

        st.dataframe(fdf, use_container_width=True, hide_index=True)

        csv_data = fdf.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "📥 Download Day Book (Excel/CSV)",
            data=csv_data,
            file_name=f"Day_Book_{filter_date_from}_to_{filter_date_to}.csv",
            mime="text/csv"
        )
        st.divider()
        with st.expander("🗑️ Delete Entry (Sirf Owner — PIN Protected)", expanded=False):
            df_reset = df.reset_index(drop=True)
            row_options = {
                f"Row {i+2} | {r[col_date]} | {r[col_party]} | {r[col_type]} | ₹{r[col_amt]:,.2f}": i + 2
                for i, r in df_reset.iterrows()
            }

            selected_label = st.selectbox(
                "Kaunsi entry delete karni hai? (एंट्री चुनें)",
                list(row_options.keys())
            )
            delete_pin = st.text_input(
                "Owner PIN dalein (डिलीट करने का पिन)",
                type="password",
                placeholder="4-digit PIN"
            )

            if st.button("🗑️ Delete Selected Entry / एंट्री डिलीट करें", type="primary"):
                if delete_pin != "6864":
                    st.error("❌ Galat PIN! Sirf Owner hi entry delete kar sakte hain.")
                else:
                    target_row = row_options[selected_label]
                    res = requests.get(
                        SHEET_API_URL,
                        params={
                            "action": "delete_row",
                            "sheet": sheet_name,
                            "row_index": target_row
                        },
                        timeout=15
                    )
                    st.cache_data.clear()
                    st.success(f"✅ Entry ({selected_label}) delete ho gayi!")
                    st.rerun()
        if df.empty:
            st.info("Abhi koi entry nahi hai. Upar form se pehli entry jodein!")

elif menu == "📑 Tally.ERP 9 Data & XML":
    st.subheader(f"Tally.ERP 9 - {active_firm}")

    tab_t1, tab_t2 = st.tabs(["Upload Tally.ERP 9 Data (Search Ledger)", "Export Firm Tally.ERP 9 XML"])
    with tab_t1:
        t_file = st.file_uploader("Upload Tally.ERP 9 Export (.xlsx / .csv)", type=["xlsx", "xls", "csv"])
        if t_file:
            t_df = pd.read_csv(t_file) if t_file.name.endswith('.csv') else pd.read_excel(t_file)
            sq = st.text_input("Search Party / Voucher / Amount:")
            if sq:
                mask = t_df.astype(str).apply(lambda x: x.str.contains(sq, case=False, na=False)).any(axis=1)
                st.dataframe(t_df[mask], use_container_width=True)
            else:
                st.dataframe(t_df, use_container_width=True)
    with tab_t2:
        bills_df = load_sheet(bills_tab)
        if not bills_df.empty:
            xml = "<ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>Vouchers</REPORTNAME></REQUESTDESC><REQUESTDATA>"
            for _, r in bills_df.iterrows():
                dt = str(r['inv_date']).replace("-", "")
                xml += f"<TALLYMESSAGE><VOUCHER VCHTYPE='Sales' ACTION='Create'><DATE>{dt}</DATE><VOUCHERNUMBER>{r['inv_no']}</VOUCHERNUMBER><PARTYLEDGERNAME>{r['party_name']}</PARTYLEDGERNAME><ALLLEDGERENTRIES.LIST><LEDGERNAME>{r['party_name']}</LEDGERNAME><ISDEEMEDPOSITIVE>Yes</ISDEEMEDPOSITIVE><AMOUNT>-{r['total_amount']}</AMOUNT></ALLLEDGERENTRIES.LIST><ALLLEDGERENTRIES.LIST><LEDGERNAME>Sales Account</LEDGERNAME><ISDEEMEDPOSITIVE>No</ISDEEMEDPOSITIVE><AMOUNT>{r['total_amount']}</AMOUNT></ALLLEDGERENTRIES.LIST></VOUCHER></TALLYMESSAGE>"
            xml += "</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"
            st.download_button(f"📥 Download {f_code} Tally XML", data=xml.encode('utf-8'), file_name=f"{f_code}_Tally_ERP9.xml", mime="application/xml", type="primary")
