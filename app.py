import streamlit as st
import pandas as pd
import sqlite3
from datetime import date
from num2words import num2words
import openpyxl
import pdfplumber
import io

st.set_page_config(page_title="Shiva Enterprises | Enterprise ERP", page_icon="🌾", layout="wide")

APP_PASSWORD = "shiva2026"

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

conn = sqlite3.connect('shiva_accounts.db', check_same_thread=False)
c = conn.cursor()
c.execute('CREATE TABLE IF NOT EXISTS bills (inv_no TEXT, inv_date TEXT, mode TEXT, party_name TEXT, address TEXT, state_code TEXT, gstin TEXT, station_to TEXT, truck_no TEXT, particulars TEXT, bags INTEGER, weight REAL, rate REAL, tax_type TEXT, tax_rate REAL, total_amount REAL)')
c.execute('CREATE TABLE IF NOT EXISTS payments (pay_date TEXT, party_name TEXT, amount REAL, bank_details TEXT, remarks TEXT)')
conn.commit()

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
    addr_lines = [line.strip() for line in data['address'].split('\n') if line.strip()]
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
    clean_part = data['particulars'].replace("(Non-Branded Rice)", "").strip()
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
        dt = r['inv_date'].replace("-", "")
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
            c.execute("INSERT INTO bills VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", (inv_no, str(inv_date), mode, party_name.upper(), address, state_code, gstin.upper(), station_to.upper(), truck_no.upper(), particulars, bags, weight, rate, tax_type, tax_amount, grand_total))
            conn.commit()
            st.success(f"Invoice {inv_no} successfully recorded.")
            b_data = {'inv_no': inv_no, 'inv_date': inv_date.strftime("%d/%b/%Y"), 'mode': mode, 'party_name': party_name.upper(), 'address': address, 'state_code': state_code, 'gstin': gstin.upper(), 'station_to': station_to.upper(), 'truck_no': truck_no.upper(), 'particulars': particulars, 'bags': bags, 'weight': weight, 'rate': rate, 'sub_total': sub_total, 'sgst': sgst, 'cgst': cgst, 'igst': igst, 'grand_total': grand_total, 'words': words}
            safe_n = inv_no.replace("/", "_")
            st.download_button("📥 Download Official Excel Invoice (.xlsx)", data=generate_shiva_excel(b_data), file_name=f"Bill_{safe_n}.xlsx", type="primary")
        else:
            st.error("Party Name is required.")

elif menu == T["nav"][1]:
    st.subheader(T["bank_hdr"])
    tab1, tab2 = st.tabs(["Direct Receipt Entry", "Upload Bank Statement (PDF / Excel / CSV)"])
    with tab1:
        with st.form("payment_form"):
            p_date = st.date_input("Transaction Date", value=date.today())
            parties = pd.read_sql_query("SELECT DISTINCT party_name FROM bills", conn)['party_name'].tolist()
            p_party = st.selectbox("Select Party", parties if parties else ["No Parties Recorded"])
            p_amount = st.number_input("Amount Received (₹)", min_value=1.0, format="%.2f")
            p_bank = st.selectbox("Account / Mode", ["PNB Thanesar (0873008710003326)", "Cash", "Other Bank"])
            p_remarks = st.text_input("UTR / Reference / Remarks")
            if st.form_submit_button("Record Receipt", type="primary"):
                c.execute("INSERT INTO payments VALUES (?,?,?,?,?)", (str(p_date), p_party, p_amount, p_bank, p_remarks))
                conn.commit()
                st.success(f"Receipt of ₹{p_amount:,.2f} credited to {p_party}.")
    with tab2:
        st.write("Upload your Bank Statement (**PDF, Excel, or CSV**) to extract transactions:")
        up_file = st.file_uploader("Choose Bank Statement File", type=["pdf", "xlsx", "xls", "csv"])
        if up_file:
            if up_file.name.lower().endswith('.pdf'):
                df_bank = parse_pdf_statement(up_file)
            elif up_file.name.lower().endswith('.csv'):
                df_bank = pd.read_csv(up_file)
            else:
                df_bank = pd.read_excel(up_file)
            if not df_bank.empty:
                st.success("Statement extracted successfully! Review transactions below:")
                st.dataframe(df_bank, use_container_width=True)
            else:
                st.warning("Could not detect table rows automatically. Ensure the PDF is not password-protected.")

elif menu == T["nav"][2]:
    st.subheader(T["ledger_hdr"])
    bills_df = pd.read_sql_query("SELECT * FROM bills", conn)
    pay_df = pd.read_sql_query("SELECT * FROM payments", conn)
    if not bills_df.empty:
        selected_party = st.selectbox("Select Party Account", bills_df['party_name'].unique())
        p_bills = bills_df[bills_df['party_name'] == selected_party]
        p_pays = pay_df[pay_df['party_name'] == selected_party]
        total_billed = p_bills['total_amount'].sum()
        total_paid = p_pays['amount'].sum() if not p_pays.empty else 0.0
        c1, c2, c3 = st.columns(3)
        c1.metric("Total Billed Value", f"₹{total_billed:,.2f}")
        c2.metric("Total Amount Received", f"₹{total_paid:,.2f}")
        c3.metric("Net Outstanding Balance", f"₹{total_billed - total_paid:,.2f}")
        st.markdown("### Tax Invoices")
        for idx, row in p_bills.iterrows():
            st.markdown(f"**Invoice:** `{row['inv_no']}` | **Date:** {row['inv_date']} | **Vehicle:** {row['truck_no']} | **Bags:** {row['bags']} | **Amount:** ₹{row['total_amount']:,.2f}")
            sub_t = round(row['weight'] * row['rate'], 2)
            b_data = {'inv_no': row['inv_no'], 'inv_date': row['inv_date'], 'mode': row['mode'], 'party_name': row['party_name'], 'address': row['address'], 'state_code': row['state_code'], 'gstin': row['gstin'], 'station_to': row['station_to'], 'truck_no': row['truck_no'], 'particulars': row['particulars'], 'bags': int(row['bags']), 'weight': float(row['weight']), 'rate': float(row['rate']), 'sub_total': sub_t, 'sgst': 0, 'cgst': 0, 'igst': 0, 'grand_total': row['total_amount'], 'words': amount_in_words(row['total_amount'])}
            safe_name = row['inv_no'].replace("/", "_")
            col_a, col_b = st.columns([2, 6])
            with col_a:
                st.download_button(f"📥 Download {row['inv_no']}", data=generate_shiva_excel(b_data), file_name=f"Bill_{safe_name}.xlsx", key=f"dl_{idx}", type="primary")
            with col_b:
                if st.button(f"🗑️ Remove {row['inv_no']}", key=f"del_{idx}"):
                    c.execute("DELETE FROM bills WHERE inv_no=?", (row['inv_no'],))
                    conn.commit()
                    st.rerun()
            st.divider()
        st.markdown("### Payment Receipts")
        st.dataframe(p_pays, use_container_width=True)
    else:
        st.info("No invoices available in the ledger.")

elif menu == T["nav"][3]:
    st.subheader(T["ai_hdr"])
    bills_df = pd.read_sql_query("SELECT * FROM bills", conn)
    pay_df = pd.read_sql_query("SELECT * FROM payments", conn)
    if not bills_df.empty:
        tot_sales = bills_df['total_amount'].sum()
        tot_rec = pay_df['amount'].sum() if not pay_df.empty else 0.0
        tot_bags = bills_df['bags'].sum()
        tot_wt = bills_df['weight'].sum()
        st.markdown("#### 📊 Live AI Business Summary")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Gross Sales", f"₹{tot_sales:,.2f}")
        m2.metric("Total Receivables", f"₹{tot_sales - tot_rec:,.2f}")
        m3.metric("Total Dispatched Bags", f"{int(tot_bags):,}")
        m4.metric("Total Weight (Qtl)", f"{tot_wt:,.2f}")
        st.divider()
        q = st.text_input("Ask AI about your accounts (e.g., 'pending balance', 'party summary', 'top customer', 'today bills'):")
        if q:
            ql = q.lower()
            if "balance" in ql or "pending" in ql or "baaki" in ql:
                grp_b = bills_df.groupby('party_name')['total_amount'].sum()
                grp_p = pay_df.groupby('party_name')['amount'].sum() if not pay_df.empty else pd.Series(dtype=float)
                summary = pd.DataFrame({'Total Billed': grp_b, 'Received': grp_p}).fillna(0)
                summary['Pending Balance'] = summary['Total Billed'] - summary['Received']
                st.write("**AI Analysis — Party-wise Outstanding Balances:**")
                st.dataframe(summary, use_container_width=True)
            elif "top" in ql or "customer" in ql or "party" in ql:
                top_p = bills_df.groupby('party_name')['total_amount'].sum().sort_values(ascending=False)
                st.success(f"**Top Customer:** {top_p.index[0]} with total business of **₹{top_p.iloc[0]:,.2f}**.")
            elif "today" in ql or "aaj" in ql:
                tod = bills_df[bills_df['inv_date'] == str(date.today())]
                st.write(f"**Invoices Generated Today ({date.today()}):** {len(tod)}")
                st.dataframe(tod, use_container_width=True)
            else:
                st.write("**Complete Sales Register Overview:**")
                st.dataframe(bills_df[['inv_date', 'inv_no', 'party_name', 'bags', 'weight', 'total_amount']], use_container_width=True)
    else:
        st.info("Create your first invoice to activate AI financial analytics.")

elif menu == T["nav"][4]:
    st.subheader(T["tally_hdr"])
    bills_df = pd.read_sql_query("SELECT * FROM bills", conn)
    if not bills_df.empty:
        st.download_button("📥 Export Tally Prime XML (.xml)", data=generate_tally_xml(bills_df), file_name="Shiva_Tally_Import.xml", mime="application/xml", type="primary")
