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
from io import BytesIO
from datetime import date, datetime
from num2words import num2words
import openpyxl
import pdfplumber
from PIL import Image
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit

st.set_page_config(page_title="RiceMill ERP | Smart Mill Management", page_icon="🌾", layout="wide")

# --- CSS & TOP TICKER BAR ---
st.markdown("""
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    .stDeployButton {display:none;}
    [data-testid="stToolbar"] {display: none !important;}
    header {background: transparent !important; top: 44px !important;}
    div[data-baseweb="select"] input {
        pointer-events: none !important;
        caret-color: transparent !important;
        user-select: none !important;
    }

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

# --- MOBILE KEYBOARD BLOCKER (ONLY FOR SELECTBOX / DROPDOWNS) ---
components.html("""
<script>
(function() {
    const doc = window.parent.document;
    function lockDropdownInputs() {
        const inputs = doc.querySelectorAll('div[data-baseweb="select"] input');
        inputs.forEach(inp => {
            if (inp.getAttribute('readonly') !== 'readonly') {
                inp.setAttribute('readonly', 'readonly');
                inp.setAttribute('inputmode', 'none');
                inp.style.caretColor = 'transparent';
                inp.style.pointerEvents = 'none';
            }
        });
    }
    lockDropdownInputs();
    const observer = new MutationObserver(lockDropdownInputs);
    observer.observe(doc.body, { childList: true, subtree: true });
})();
</script>
""", height=0, width=0)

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
    "Jeeri Utrai / जीरी उतराई": {"Katta (कट्टा)": 3.00, "Bori (बोरी)": 3.7
