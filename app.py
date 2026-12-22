import streamlit as st
import pandas as pd
import requests
from datetime import date
from num2words import num2words
import openpyxl
import pdfplumber
import io

st.set_page_config(page_title="SHIVA ENTERPRISES | Enterprise ERP", page_icon="🌾", layout="wide")

APP_PASSWORD = "shiva2026"
SHEET_API_URL = "https://script.google.com/macros/s/AKfycbzacdy75-J8n2hvu-U5Lx3PgxO1WhbsAbouhqRLc_q-rQeQpwUNP_8zHtIbYxbyVwGy/exec"


if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.markdown("<h2 style='text-align: center;'>🌾 SHIVA ENTERPRISES</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: gray;'>Enterprise Accounting & Billing Portal</p>", unsafe_allow_html=True)
    col_l1, col_l2, col_l3 = st.columns([1, 1.5, 1])
    with col_l2:
        with st.form("login_form"):
            pwd = st.text_input("Access Password (Press Enter to Login)", type="password")
            if st.form_submit_button("Sign In", use_container_width=True, type="primary"):
                if pwd == APP_PASSWORD:
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("Invalid Access Password.")
    st.stop()

def load_sheet(sheet_name):
    try:
        res = requests.get(SHEET_API_URL, params={"action": "read", "sheet": sheet_name}, timeout=15)
        data = res.json()
        if len(data) > 1:
            return pd.DataFrame(data[1:], columns=data[0])
        elif len(data) == 1:
            return pd.DataFrame(columns=data[0])
    except Exception as e:
        st.error(f"Sheet connection error: {e}")
    return pd.DataFrame()

def append_sheet(sheet_name, row_list):
    res = requests.post(SHEET_API_URL, data=pd.io.json.dumps({"action": "append", "sheet": sheet_name, "row": row_list}), headers={"Content-Type": "text/plain"}, timeout=15)
    if res.status_code != 200:
        st.error(f"Sheet Error: {res.text}")

def delete_bill_sheet(inv_no):
    requests.post(SHEET_API_URL, data=pd.io.json.dumps({"action": "delete_bill", "sheet": "bills", "inv_no": inv_no}), headers={"Content-Type": "text/plain"}, timeout=15)


def amount_in_words(num):
    return num2words(int(round(num)), lang='en_IN').capitalize() + " only"

def safe_write(ws, coord, val):
    for m_range in ws.merged_cells.ranges:
        if coord in m_range:
            ws.cell(row=m_range.min_row, column=m_range.min_col, value=val)
            return
    ws[coord] = val

def generate_shiva_excel(data):
    wb = openpyxl.load_workbook("template.xlsx")
    ws = wb["BILL"] if "BILL" in wb.sheetnames else wb.active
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

def parse_pdf_statement(file):
    rows = []
    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if table:
                for row in table:
                    clean_row = [cell.replace('\n', ' ').strip() if cell else "" for cell in row]
                    if any(clean_row):
                        rows.append(clean_row)
    return pd.DataFrame(rows) if rows else pd.DataFrame()

def generate_tally_xml(bills_df):
    xml = "<ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>Vouchers</REPORTNAME></REQUESTDESC><REQUESTDATA>"
    for _, r in bills_df.iterrows():
        dt = str(r['inv_date']).replace("-", "")
        xml += f"<TALLYMESSAGE><VOUCHER VCHTYPE='Sales' ACTION='Create'><DATE>{dt}</DATE><VOUCHERNUMBER>{r['inv_no']}</VOUCHERNUMBER><PARTYLEDGERNAME>{r['party_name']}</PARTYLEDGERNAME><ALLLEDGERENTRIES.LIST><LEDGERNAME>{r['party_name']}</LEDGERNAME><ISDEEMEDPOSITIVE>Yes</ISDEEMEDPOSITIVE><AMOUNT>-{r['total_amount']}</AMOUNT></ALLLEDGERENTRIES.LIST><ALLLEDGERENTRIES.LIST><LEDGERNAME>Sales Account</LEDGERNAME><ISDEEMEDPOSITIVE>No</ISDEEMEDPOSITIVE><AMOUNT>{r['total_amount']}</AMOUNT></ALLLEDGERENTRIES.LIST></VOUCHER></TALLYMESSAGE>"
    xml += "</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"
    return xml.encode('utf-8')

TEXT = {
    "English": {
        "title": "SHIVA ENTERPRISES — Enterprise ERP",
        "nav": ["Create Tax Invoice", "Banking & PDF Statement", "Party Ledger & Invoices", "AI Financial Assistant", "Tally & Data Backup"],
        "inv_hdr": "Generate New Cash / Credit Tax Invoice",
        "inv_no": "Invoice Number", "inv_date": "Invoice Date", "mode": "Payment Terms",
        "p_name": "Customer / Party Name", "p_addr": "Billing Address (Line by line)",
        "s_code": "State Code", "gstin": "Party GSTIN", "dest": "Destination / Station To",
        "truck": "Vehicle / Truck No.", "item": "Item Description & HSN",
        "bags": "Total Bags", "wt": "Net Weight (Qtl)", "rate": "Rate per Qtl (₹)",
        "tax": "GST Applicability", "save_btn": "Save Invoice & Generate Excel",
        "bank_hdr": "Bank Receipts & PDF Statement Reconciliation",
        "ledger_hdr": "Customer Ledger & Invoice Archive",
        "ai_hdr": "AI Financial Analyst & Smart Assistant",
        "tally_hdr": "Tally Prime XML & Master Backup"
    },
    "हिंदी": {
        "title": "शिवा एंटरप्राइजेज — एकाउंटिंग एवं बिलिंग प्रणाली",
        "nav": ["नया इनवॉइस बनाएं", "बैंक एवं PDF स्टेटमेंट", "पार्टी खाता बही (लेजर)", "AI वित्तीय सहायक", "टैली एवं डेटा बैकअप"],
        "inv_hdr": "नया कैश / क्रेडिट टैक्स इनवॉइस तैयार करें",
        "inv_no": "इनवॉइस संख्या", "inv_date": "इनवॉइस दिनांक", "mode": "भुगतान का प्रकार",
        "p_name": "पार्टी का नाम", "p_addr": "पार्टी का पता (प्रत्येक पंक्ति अलग लिखें)",
        "s_code": "राज्य कोड", "gstin": "पार्टी GSTIN", "dest": "गंतव्य स्थान (Station To)",
        "truck": "वाहन / ट्रक संख्या", "item": "वस्तु का विवरण एवं HSN",
        "bags": "कुल बैग (Bags)", "wt": "शुद्ध वजन (क्विंटल)", "rate": "दर प्रति क्विंटल (₹)",
        "tax": "GST कर श्रेणी", "save_btn": "इनवॉइस सुरक्षित करें और Excel बनाएं",
        "bank_hdr": "बैंक प्राप्तियां एवं PDF स्टेटमेंट मिलान",
        "ledger_hdr": "पार्टी खाता बही एवं इनवॉइस रिकॉर्ड",
        "ai_hdr": "AI वित्तीय विश्लेषक एवं स्मार्ट सहायक",
        "tally_hdr": "टैली प्राइम XML एवं डेटा बैकअप"
    }
}
lang = st.sidebar.selectbox("🌐 Language / भाषा", ["English", "हिंदी"])
T = TEXT[lang]

st.title(f"🌾 {T['title']}")
menu = st.sidebar.radio("Navigation", T["nav"])

if menu == T["nav"][0]:
    st.subheader(T["inv_hdr"])
    c1, c2, c3 = st.columns(3)
    with c1:
        inv_no = st.text_input(T["inv_no"], value="SE/2026-27/180")
        inv_date = st.date_input(T["inv_date"], value=date.today())
        mode = st.selectbox(T["mode"], ["CREDIT", "CASH"])
    with c2:
        party_name = st.text_input(T["p_name"])
        address = st.text_area(T["p_addr"], height=100)
    with c3:
        state_code = st.text_input(T["s_code"], value="06")
        gstin = st.text_input(T["gstin"])
        station_to = st.text_input(T["dest"])
    st.divider()
    c4, c5, c6 = st.columns(3)
    with c4:
        truck_no = st.text_input(T["truck"])
        particulars = st.text_input(T["item"], value="RICE S/F HSN CODE 100630")
    with c5:
        bags = st.number_input(T["bags"], min_value=1, value=95)
        weight = st.number_input(T["wt"], min_value=0.01, value=38.80, format="%.2f")
    with c6:
        rate = st.number_input(T["rate"], min_value=1.0, value=2060.0, format="%.2f")
        tax_type = st.selectbox(T["tax"], ["Exempt (0%)", "CGST + SGST (5%)", "IGST (5%)"])

    sub_total = round(weight * rate, 2)
    sgst = cgst = round(sub_total * 0.025, 2) if tax_type == "CGST + SGST (5%)" else 0.0
    igst = round(sub_total * 0.05, 2) if tax_type == "IGST (5%)" else 0.0
    tax_amount = sgst + cgst + igst
    grand_total = round(sub_total + tax_amount)
    words = amount_in_words(grand_total)

    st.info(f"**Taxable Value:** ₹{sub_total:,.2f}  |  **Total Tax:** ₹{tax_amount:,.2f}  |  **Net Invoice Value:** ₹{grand_total:,.2f} ({words})")
    if st.button(T["save_btn"], type="primary"):
        if party_name:
            row_data = [inv_no, str(inv_date), mode, party_name.upper(), address, state_code, gstin.upper(), station_to.upper(), truck_no.upper(), particulars, int(bags), float(weight), float(rate), tax_type, float(tax_amount), float(grand_total)]
            append_sheet("bills", row_data)
            st.success(f"Invoice {inv_no} permanently saved to Google Sheets!")
            b_data = {'inv_no': inv_no, 'inv_date': inv_date.strftime("%d/%b/%Y"), 'mode': mode, 'party_name': party_name.upper(), 'address': address, 'state_code': state_code, 'gstin': gstin.upper(), 'station_to': station_to.upper(), 'truck_no': truck_no.upper(), 'particulars': particulars, 'bags': bags, 'weight': weight, 'rate': rate, 'sub_total': sub_total, 'sgst': sgst, 'cgst': cgst, 'igst': igst, 'grand_total': grand_total, 'words': words}
            safe_n = inv_no.replace("/", "_")
            st.download_button("📥 Download Official Excel Invoice (.xlsx)", data=generate_shiva_excel(b_data), file_name=f"Bill_{safe_n}.xlsx", type="primary")
        else:
            st.error("Party Name is required.")

elif menu == T["nav"][1]:
    st.subheader(T["bank_hdr"])
    tab1, tab2 = st.tabs(["Direct Receipt Entry", "Upload Bank Statement (PDF / Excel / CSV)"])
    with tab1:
        bills_df = load_sheet("bills")
        parties = bills_df['party_name'].unique().tolist() if not bills_df.empty else ["No Parties Recorded"]
        with st.form("payment_form"):
            p_date = st.date_input("Transaction Date", value=date.today())
            p_party = st.selectbox("Select Party", parties)
            p_amount = st.number_input("Amount Received (₹)", min_value=1.0, format="%.2f")
            p_bank = st.selectbox("Account / Mode", ["PNB Thanesar (0873008710003326)", "Cash", "Other Bank"])
            p_remarks = st.text_input("UTR / Reference / Remarks")
            if st.form_submit_button("Record Receipt", type="primary"):
                append_sheet("payments", [str(p_date), p_party, float(p_amount), p_bank, p_remarks])
                st.success(f"Receipt of ₹{p_amount:,.2f} credited to {p_party} in Google Sheets.")
    with tab2:
        up_file = st.file_uploader("Choose Bank Statement File", type=["pdf", "xlsx", "xls", "csv"])
        if up_file:
            df_bank = parse_pdf_statement(up_file) if up_file.name.lower().endswith('.pdf') else (pd.read_csv(up_file) if up_file.name.lower().endswith('.csv') else pd.read_excel(up_file))
            if not df_bank.empty:
                st.dataframe(df_bank, use_container_width=True)

elif menu == T["nav"][2]:
    st.subheader(T["ledger_hdr"])
    bills_df = load_sheet("bills")
    pay_df = load_sheet("payments")
    if not bills_df.empty:
        bills_df['total_amount'] = pd.to_numeric(bills_df['total_amount'], errors='coerce').fillna(0)
        selected_party = st.selectbox("Select Party Account", bills_df['party_name'].unique())
        p_bills = bills_df[bills_df['party_name'] == selected_party]
        p_pays = pay_df[pay_df['party_name'] == selected_party] if not pay_df.empty else pd.DataFrame()
        total_billed = p_bills['total_amount'].sum()
        total_paid = pd.to_numeric(p_pays['amount'], errors='coerce').fillna(0).sum() if not p_pays.empty else 0.0
        c1, c2, c3 = st.columns(3)
        c1.metric("Total Billed Value", f"₹{total_billed:,.2f}")
        c2.metric("Total Amount Received", f"₹{total_paid:,.2f}")
        c3.metric("Net Outstanding Balance", f"₹{total_billed - total_paid:,.2f}")
        for idx, row in p_bills.iterrows():
            st.markdown(f"**Invoice:** `{row['inv_no']}` | **Date:** {row['inv_date']} | **Vehicle:** {row['truck_no']} | **Bags:** {row['bags']} | **Amount:** ₹{row['total_amount']:,.2f}")
            sub_t = round(float(row['weight']) * float(row['rate']), 2)
            b_data = {'inv_no': row['inv_no'], 'inv_date': row['inv_date'], 'mode': row['mode'], 'party_name': row['party_name'], 'address': row['address'], 'state_code': row['state_code'], 'gstin': row['gstin'], 'station_to': row['station_to'], 'truck_no': row['truck_no'], 'particulars': row['particulars'], 'bags': int(float(row['bags'])), 'weight': float(row['weight']), 'rate': float(row['rate']), 'sub_total': sub_t, 'sgst': 0, 'cgst': 0, 'igst': 0, 'grand_total': row['total_amount'], 'words': amount_in_words(row['total_amount'])}
            safe_name = str(row['inv_no']).replace("/", "_")
            col_a, col_b = st.columns([2, 6])
            with col_a:
                st.download_button(f"📥 Download {row['inv_no']}", data=generate_shiva_excel(b_data), file_name=f"Bill_{safe_name}.xlsx", key=f"dl_{idx}", type="primary")
            with col_b:
                if st.button(f"🗑️ Remove {row['inv_no']}", key=f"del_{idx}"):
                    delete_bill_sheet(row['inv_no'])
                    st.rerun()
            st.divider()
        st.dataframe(p_pays, use_container_width=True)
    else:
        st.info("No invoices available in Google Sheets yet.")

elif menu == T["nav"][3]:
    st.subheader(T["ai_hdr"])
    bills_df = load_sheet("bills")
    pay_df = load_sheet("payments")
    if not bills_df.empty:
        bills_df['total_amount'] = pd.to_numeric(bills_df['total_amount'], errors='coerce').fillna(0)
        tot_sales = bills_df['total_amount'].sum()
        tot_rec = pd.to_numeric(pay_df['amount'], errors='coerce').fillna(0).sum() if not pay_df.empty else 0.0
        m1, m2 = st.columns(2)
        m1.metric("Gross Sales", f"₹{tot_sales:,.2f}")
        m2.metric("Total Receivables", f"₹{tot_sales - tot_rec:,.2f}")
        q = st.text_input("Ask AI (e.g., 'pending balance', 'top customer'):")
        if q:
            if "balance" in q.lower() or "pending" in q.lower():
                grp_b = bills_df.groupby('party_name')['total_amount'].sum()
                grp_p = pay_df.assign(amount=pd.to_numeric(pay_df['amount'], errors='coerce').fillna(0)).groupby('party_name')['amount'].sum() if not pay_df.empty else pd.Series(dtype=float)
                summary = pd.DataFrame({'Total Billed': grp_b, 'Received': grp_p}).fillna(0)
                summary['Pending Balance'] = summary['Total Billed'] - summary['Received']
                st.dataframe(summary, use_container_width=True)
            else:
                st.dataframe(bills_df, use_container_width=True)

elif menu == T["nav"][4]:
    st.subheader(T["tally_hdr"])
    bills_df = load_sheet("bills")
    if not bills_df.empty:
        st.download_button("📥 Export Tally Prime XML (.xml)", data=generate_tally_xml(bills_df), file_name="Shiva_Tally_Import.xml", mime="application/xml", type="primary")
