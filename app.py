import streamlit as st
import re
import io
import pandas as pd
import pdfplumber

# ---------- PAGE SETUP ----------
st.set_page_config(page_title="Salamum - Credit Agricole to Excel", layout="centered")
st.title("Credit Agricole 🇫🇷 → Excel")
st.write("France wala bank statement upload karo, saaf Excel download karo.")

# ---------- FRENCH AMOUNT CLEANER ----------
def clean_french_amount(text):
    # Example: "1 234,56" -> 1234.56
    if not text:
        return None
    t = text.strip()
    t = t.replace("\u00a0", "").replace(" ", "").replace("€", "")
    t = t.replace(",", ".")
    try:
        return float(t)
    except:
        return None

# ---------- PARSER ENGINE : CREDIT AGRICOLE FRANCE ----------
def parse_credit_agricole(pdf_file):
    transactions = []

    # Date pattern: 12/11/2026
    date_pattern = re.compile(r"^(\d{2}/\d{2}/\d{4})\s+(.*)")

    # Amount pattern: 1 234,56  ya  45,20
    amount_pattern = re.compile(r"(\d{1,3}(?:[\s\u00a0]\d{3})*,\d{2})")

    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            lines = text.split("\n")

            for line in lines:
                line = line.strip()
                if not line:
                    continue

                # Sirf wahi line jisme date shuru me ho
                m = date_pattern.match(line)
                if not m:
                    # Agar date nahi hai to ye pichli transaction ki 2nd line ho sakti hai
                    if transactions and len(line) > 3:
                        # Header / footer wali lines skip karo
                        if any(x in line.lower() for x in ["page", "crédit agricole", "solde précédent", "total"]):
                            continue
                        transactions[-1]["Description"] += " " + line
                    continue

                date = m.group(1)
                rest = m.group(2)

                # Rest me se saare amounts nikal lo
                amounts = amount_pattern.findall(rest)

                # Description = amounts se pehle wala hissa
                description = rest
                if amounts:
                    # Aakhri amount jahan se shuru hota hai, wahan description khatam
                    last_amount_pos = rest.rfind(amounts[-1])
                    description = rest[:last_amount_pos].strip()

                # Fazool lines skip
                if len(description) < 2:
                    continue
                if "solde" in description.lower() and len(amounts) == 0:
                    continue

                debit = None
                credit = None

                # Credit Agricole me aksar: 1 amount = Debit, 2 amounts = Debit + Credit ya Credit + Solde
                # Hum simple rule rakhte hain: agar line me "VIR" / "VIREMENT" / "REMBOURSEMENT" hai to Credit, warna Debit
                # Lekin agar 2 amounts hain to pehla Debit/Credit, doosra Solde hota hai - is liye hum Solde ko alag nahi lete

                if len(amounts) >= 1:
                    val = clean_french_amount(amounts[0])
                    # Credit wale keywords
                    credit_keywords = ["vir", "virement", "remboursement", "salaire", "alloc", "caf", "remise"]
                    desc_low = description.lower()
                    if any(k in desc_low for k in credit_keywords):
                        credit = val
                    else:
                        # Agar 2 amounts hain aur pehla Debit hai, to bhi Debit hi rahega
                        debit = val

                # Agar line me sirf Solde hai to skip
                if debit is None and credit is None:
                    continue

                transactions.append({
                    "Date": date,
                    "Description": description,
                    "Debit": debit,
                    "Credit": credit
                })

    return transactions

# ---------- UPLOAD ----------
uploaded = st.file_uploader("PDF Statement Upload Karo", type=["pdf"])

if uploaded is not None:
    with st.spinner("Parsing ho raha hai..."):
        data = parse_credit_agricole(uploaded)

    if not data:
        st.error("Koi transaction nahi mili. Ye France wala Credit Agricole statement hai na? Doosra format ho to batao.")
    else:
        df = pd.DataFrame(data)
        st.success(f"{len(data)} transactions mil gayi!")

        st.dataframe(df, use_container_width=True)

        # ---------- EXCEL BANANA ----------
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Credit Agricole")
            # Column width thodi achi kar do
            ws = writer.sheets["Credit Agricole"]
            ws.column_dimensions["A"].width = 14
            ws.column_dimensions["B"].width = 55
            ws.column_dimensions["C"].width = 16
            ws.column_dimensions["D"].width = 16

        st.download_button(
            label="📥 Excel Download Karo",
            data=output.getvalue(),
            file_name="Credit-Agricole-Statement.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.caption("File server par save nahi hoti, sirf tumhare phone me download hoti hai.")
