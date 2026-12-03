# parser.py — Salamum | Crédit Agricole (France)
# App.py ko haath mat lagana, sirf ye file use hogi
# Contract: process_fab_pdf(pdf_path, output_excel, is_pro=False)

import os
import re
import io

try:
    from pypdf import PdfReader
except ImportError:
    from PyPDF2 import PdfReader

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ================= CONFIG =================
DEFAULT_CREDIT_X_THRESHOLD = 490.0
ESPRESSO_HEX = "3E2723"

# ================= HELPERS =================
def clean_fragment(s):
    if not s:
        return ""
    return s.replace("¨", "").replace("þ", "").replace("Π", "").replace("□", "").strip()

def parse_french_amount(amt_str):
    # "1 234,56" -> 1234.56
    cleaned = amt_str.replace(" ", "").replace("\xa0", "").replace("\u202f", "").replace("€", "").replace(",", ".")
    return float(cleaned)

def categorize_fr(desc):
    d = re.sub(r"\s+", " ", desc.lower()).strip()
    if "carte" in d:
        return "Paiement Carte (POS)"
    if "virement" in d or re.search(r"\bvir\b", d):
        return "Virements (Transfers)"
    if "prlv" in d or "prelevement" in d or "prélèvement" in d:
        return "Prélèvements (Direct Debit)"
    if "frais" in d or "cotis" in d or "interet" in d or "intérêt" in d or "intérêts" in d:
        return "Frais Bancaires & Cotisations"
    if "ret dab" in d or "retrait" in d or "dab " in d:
        return "Retrait Espèces (ATM)"
    return "Autres Opérations"

def extract_ca_metadata(first_page_text):
    iban_match = re.search(r"IBAN\s*:\s*([A-Z0-9\s]{15,34})", first_page_text)
    acc_match = re.search(r"Compte\s+(?:Ch[èe]que|D[ée]p[ôo]t)\s+n°\s*(\d+)", first_page_text, re.IGNORECASE)
    year_match = re.search(r"Date\s+d'arrêté\s*:\s*\d{1,2}\s+[A-Za-zéûôàè]+\s+(\d{4})", first_page_text, re.IGNORECASE)
    stmt_year = year_match.group(1) if year_match else "2026"
    iban_clean = re.sub(r"\s+", " ", iban_match.group(1)).strip() if iban_match else "N/A"
    return {
        "Bank": "Crédit Agricole (France)",
        "Account Number": acc_match.group(1) if acc_match else "N/A",
        "IBAN": iban_clean,
        "Currency": "EUR (€)",
        "Year": stmt_year,
    }

def is_header_footer_line(line):
    l = line.strip()
    if not l:
        return True
    low = l.lower()
    if re.match(r"^page\s+\d+", low):
        return True
    if "libellé des opérations" in low:
        return True
    if l in {"Date", "opé.", "valeur"} or l.startswith("Date opé"):
        return True
    if "releve de comptes" in low or "relevé de comptes" in low:
        return True
    if "date d'arrêté" in low:
        return True
    if l.startswith("IBAN"):
        return True
    if "compte chèque n°" in low or "compte cheque" in low:
        return True
    if "crédit agricole du" in low or "credit agricole du" in low:
        return True
    if re.match(r"^\d{6}\s+\d{6}", l):
        return True
    if l in {"SYNTHESE", "CREDIT AGRICOLE", "DU LANGUEDOC"}:
        return True
    return False

# ================= CORE: pdfplumber se lines =================
def get_lines_with_pdfplumber(pdf_path, pages_to_process):
    """
    pdfplumber se har word ki x,y le kar line banata hai.
    Pydroid aur Streamlit dono par same result deta hai.
    Return: list of [(text, x), ...] per line
    """
    all_lines = []
    with pdfplumber.open(pdf_path) as pdf:
        total = len(pdf.pages)
        limit = min(pages_to_process, total)
        for pi in range(limit):
            page = pdf.pages[pi]
            words = page.extract_words() or []
            rows = {}
            for w in words:
                y = round(w["top"])
                found = None
                for k in rows:
                    if abs(k - y) <= 3:
                        found = k
                        break
                if found is None:
                    rows[y] = []
                    found = y
                rows[found].append(w)
            for y in sorted(rows.keys()):
                row = sorted(rows[y], key=lambda x: x["x0"])
                all_lines.append([(w["text"], float(w["x0"])) for w in row])
    return all_lines

def detect_credit_x_threshold(all_lines):
    debit_xs = []
    credit_xs = []
    for row in all_lines:
        for txt, x in row:
            t = txt.strip().lower()
            if t in {"débit", "debit"}:
                debit_xs.append(x)
            elif t in {"crédit", "credit"}:
                credit_xs.append(x)
    if debit_xs and credit_xs:
        avg_d = sum(debit_xs) / len(debit_xs)
        avg_c = sum(credit_xs) / len(credit_xs)
        if avg_c > avg_d + 20:
            return (avg_d + avg_c) / 2.0
    return DEFAULT_CREDIT_X_THRESHOLD

# ================= PARSER =================
def parse_ca_transactions(all_lines, stmt_year, credit_x_threshold):
    # Shuru me 2 dates: 12/11 12/11  ya  12.11 12.11
    tx_re = re.compile(r"^(\d{2}[./]\d{2})(?:[./]\d{2,4})?\s+(\d{2}[./]\d{2})(?:[./]\d{2,4})?\s*(.*)$")
    # Sirf 1 date wali line bhi ho sakti hai
    tx_re_single = re.compile(r"^(\d{2}[./]\d{2})(?:[./]\d{2,4})?\s+(.*)$")
    amt_re = re.compile(r"(\d{1,3}(?:[\s\xa0\u202f]\d{3})*,\d{2})\s*$")

    transactions = []
    current = None

    def resolve_year(dd_mm, stmt_year):
        try:
            month = int(re.split(r"[./]", dd_mm)[1])
            y = int(stmt_year)
            if month == 12:
                return str(y - 1)
        except Exception:
            pass
        return str(stmt_year)

    def push_current():
        nonlocal current
        if current and current["Amount"] > 0:
            transactions.append(current)
        current = None

    for row in all_lines:
        if not row:
            continue
        full = " ".join(t for t, _ in row).strip()
        if not full:
            continue
        if is_header_footer_line(full):
            continue
        low = full.lower()
        if "total des opérations" in low or "ancien solde" in low or "nouveau solde" in low:
            push_current()
            continue

        m = tx_re.match(full)
        op_ddmm = None
        val_ddmm = None
        rest = ""

        if m:
            op_ddmm = m.group(1)
            val_ddmm = m.group(2)
            rest = m.group(3).strip()
        else:
            m2 = tx_re_single.match(full)
            # Single date tabhi transaction jab usme amount bhi ho ya description lambi ho
            if m2 and (amt_re.search(full) or len(m2.group(2)) > 5):
                # Check karo ke ye continuation to nahi - agar current hai aur amount 0 hai to ye continuation ho sakta hai
                # Lekin date se shuru ho raha hai to nayi transaction hi hai
                op_ddmm = m2.group(1)
                val_ddmm = m2.group(1)
                rest = m2.group(2).strip()
            else:
                # Continuation line
                if current is not None:
                    # Agar current ka amount 0 hai aur is line me amount hai
                    if current["Amount"] == 0:
                        amt_m = amt_re.search(full)
                        if amt_m:
                            try:
                                current["Amount"] = parse_french_amount(amt_m.group(1))
                                before = full[:amt_m.start()].strip()
                                if before:
                                    current["Description"] += " " + before
                                if row and row[-1][1] > credit_x_threshold:
                                    current["Type"] = "Credit"
                                continue
                            except Exception:
                                pass
                    current["Description"] += " " + full
                continue

        # Nayi transaction mili
        push_current()

        op_year = resolve_year(op_ddmm, stmt_year)
        val_year = resolve_year(val_ddmm, stmt_year)
        op_date = f"{op_ddmm.replace('/', '.')}.{op_year}"
        val_date = f"{val_ddmm.replace('/', '.')}.{val_year}"

        amt_val = 0.0
        tx_type = "Debit"
        desc_text = rest

        amt_m = amt_re.search(rest)
        if amt_m:
            try:
                amt_val = parse_french_amount(amt_m.group(1))
            except Exception:
                amt_val = 0.0
            desc_text = rest[:amt_m.start()].strip()
            # Credit check: aakhri word ki x position
            if row and row[-1][1] > credit_x_threshold:
                tx_type = "Credit"
            else:
                # Keyword fallback
                dl = desc_text.lower()
                if any(k in dl for k in ["virement de", "virement recu", "virement reçu", "virement caf", "virement salaire", "remboursement", "remise cheque", "remise chèque", "avoir"]):
                    tx_type = "Credit"

        current = {
            "Date": op_date,
            "Value Date": val_date,
            "Description": desc_text,
            "Amount": amt_val,
            "Type": tx_type,
        }

    push_current()
    return transactions

# ================= EXCEL =================
def write_ca_excel(output_excel, transactions, metadata):
    out_dir = os.path.dirname(output_excel)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    wb = Workbook()
    ws_tx = wb.active
    ws_tx.title = "Opérations"
    ws_tx.append(["Date", "Value Date", "Description", "Debit", "Credit", "Category"])

    total_debit = 0.0
    total_credit = 0.0
    cat_totals = {}

    for t in transactions:
        desc = re.sub(r"\s+", " ", t["Description"]).strip()
        # Description ke shuru se extra date hatao
        desc = re.sub(r"^\d{2}[./]\d{2}\s+", "", desc)
        cat = categorize_fr(desc)
        debit = t["Amount"] if t["Type"] == "Debit" else 0.0
        credit = t["Amount"] if t["Type"] == "Credit" else 0.0
        total_debit += debit
        total_credit += credit
        if cat not in cat_totals:
            cat_totals[cat] = [0.0, 0.0]
        cat_totals[cat][0] += debit
        cat_totals[cat][1] += credit
        ws_tx.append([t["Date"], t["Value Date"], desc, debit, credit, cat])

    header_fill = PatternFill(start_color=ESPRESSO_HEX, end_color=ESPRESSO_HEX, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws_tx[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    ws_sum = wb.create_sheet("Synthèse & Audit")
    ws_sum["A1"] = "CRÉDIT AGRICOLE - RAPPORT D'AUDIT"
    ws_sum["A1"].font = Font(size=14, bold=True, color=ESPRESSO_HEX)
    ws_sum["A2"] = f"Compte N°: {metadata['Account Number']}"
    ws_sum["B2"] = f"IBAN: {metadata['IBAN']}"
    ws_sum["A3"] = f"Année: {metadata['Year']}"
    ws_sum["B3"] = f"Devise: {metadata['Currency']}"
    ws_sum["A5"] = "Total Crédits (Entrées):"
    ws_sum["B5"] = round(total_credit, 2)
    ws_sum["A6"] = "Total Débits (Sorties):"
    ws_sum["B6"] = round(total_debit, 2)
    ws_sum.append([])
    ws_sum.append(["Category", "Debit", "Credit"])
    for cell in ws_sum[8]:
        cell.fill = header_fill
        cell.font = header_font
    for cat, (d, c) in cat_totals.items():
        ws_sum.append([cat, round(d, 2), round(c, 2)])

    for sheet in [ws_tx, ws_sum]:
        for col in sheet.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            sheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 48)

    wb.save(output_excel)
    return total_debit, total_credit

# ================= MAIN - APP.PY ISKO BULATA HAI =================
def process_fab_pdf(pdf_path, output_excel, is_pro=False):
    """
    App.py contract:
    Input: pdf_path, output_excel path, is_pro
    Output: dict with status, message, metadata, total_pages, processed_pages,
            locked_pages, tx_count, total_debit, total_credit, transactions
    Excel file ko output_excel path par likhta hai.
    """
    try:
        if not os.path.exists(pdf_path):
            return {"status": "error", "message": "PDF file not found: " + str(pdf_path)}

        try:
            reader = PdfReader(pdf_path)
        except Exception:
            return {"status": "error", "message": "Corrupted or invalid PDF file."}

        if getattr(reader, "is_encrypted", False):
            return {"status": "error", "message": "This PDF is password-protected. Please remove the password and upload again."}

        total_pages = len(reader.pages)
        if total_pages == 0:
            return {"status": "error", "message": "The uploaded PDF has 0 pages."}

        first_page_text = reader.pages[0].extract_text() or ""
        if len(first_page_text.strip()) < 30:
            return {"status": "error", "message": "Scanned/Image PDF detected. Only digital bank PDFs are supported."}

        upper = first_page_text.upper()
        # É wala accent handle karo
        upper_norm = upper.replace("É", "E").replace("È", "E")
        if "CREDIT AGRICOLE" not in upper_norm and "RELEVE DE COMPTES" not in upper_norm:
            return {"status": "error", "message": "Unsupported Bank! Currently only Crédit Agricole (France) statements are supported."}

        metadata = extract_ca_metadata(first_page_text)
        pages_to_process = total_pages if is_pro else min(3, total_pages)

        # pdfplumber se lines - yehi Streamlit wala fix hai
        all_lines = get_lines_with_pdfplumber(pdf_path, pages_to_process)
        credit_x_threshold = detect_credit_x_threshold(all_lines)
        transactions = parse_ca_transactions(all_lines, metadata["Year"], credit_x_threshold)

        if not transactions:
            # Debug ke liye pehli lines bhej do taake pata chale text kaisa aaya
            sample = [" ".join(t for t, _ in r) for r in all_lines[:5]]
            return {"status": "error", "message": f"No valid transaction rows could be parsed. DEBUG lines={len(all_lines)} sample={sample}"}

        total_debit, total_credit = write_ca_excel(output_excel, transactions, metadata)

        return {
            "status": "success",
            "message": "Crédit Agricole statement parsed successfully!",
            "metadata": metadata,
            "total_pages": total_pages,
            "processed_pages": pages_to_process,
            "locked_pages": total_pages - pages_to_process,
            "tx_count": len(transactions),
            "total_credit": round(total_credit, 2),
            "total_debit": round(total_debit, 2),
            "transactions": transactions,
        }
    except Exception as e:
        return {"status": "error", "message": f"Unexpected processing error: {str(e)}"}
