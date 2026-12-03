# parser.py — Salamum | Crédit Agricole (France) — V7 Recovery
# Fix: Agar main loop se koi tx chhoot jaye to recovery usko wapas layegi
# Contract: process_fab_pdf(pdf_path, output_excel, is_pro=False)

import os
import re

try:
    from pypdf import PdfReader
except ImportError:
    from PyPDF2 import PdfReader

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

ESPRESSO_HEX = "3E2723"
DEFAULT_CREDIT_X = 490.0

def clean_fragment(s):
    if not s:
        return ""
    return s.replace("¨", "").replace("þ", "").replace("Π", "").replace("□", "").strip()

def parse_french_amount(s):
    return float(s.replace(" ", "").replace("\xa0", "").replace("\u202f", "").replace("€", "").replace(",", "."))

def categorize_fr(desc):
    d = re.sub(r"\s+", " ", desc.lower()).strip()
    if "carte" in d:
        return "Paiement Carte (POS)"
    if "virement" in d or re.search(r"\bvir\b", d):
        return "Virements (Transfers)"
    if "prlv" in d or "prelevement" in d or "prélèvement" in d:
        return "Prélèvements (Direct Debit)"
    if "frais" in d or "cotis" in d or "interet" in d or "intérêt" in d:
        return "Frais Bancaires & Cotisations"
    if "ret dab" in d or "retrait" in d or "dab " in d:
        return "Retrait Espèces (ATM)"
    return "Autres Opérations"

def extract_ca_metadata(first_page_text):
    iban_m = re.search(r"IBAN\s*:\s*([A-Z0-9\s]{15,34})", first_page_text)
    acc_m = re.search(r"Compte\s+(?:Ch[èe]que|D[ée]p[ôo]t)\s+n°\s*(\d+)", first_page_text, re.IGNORECASE)
    year_m = re.search(r"Date\s+d'arrêté\s*:\s*\d{1,2}\s+[A-Za-zéûôàè]+\s+(\d{4})", first_page_text, re.IGNORECASE)
    return {
        "Bank": "Crédit Agricole (France)",
        "Account Number": acc_m.group(1) if acc_m else "N/A",
        "IBAN": re.sub(r"\s+", " ", iban_m.group(1)).strip() if iban_m else "N/A",
        "Currency": "EUR (€)",
        "Year": year_m.group(1) if year_m else "2026",
    }

def is_noise_line(line):
    l = line.strip()
    if not l:
        return True
    low = l.lower()
    if "solde" in low:
        return True
    if "ancien" in low:
        return True
    if "nouveau" in low:
        return True
    if "total des" in low:
        return True
    if re.match(r"^\d{1,3}\s*$", l):
        return True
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
    if "compte chèque n°" in low:
        return True
    if "crédit agricole du" in low:
        return True
    if re.match(r"^\d{6}\s+\d{6}", l):
        return True
    if l in {"SYNTHESE", "CREDIT AGRICOLE", "DU LANGUEDOC"}:
        return True
    return False

def get_text_lines_v3(pdf_path, pages_to_process):
    lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for pi in range(min(pages_to_process, len(pdf.pages))):
            txt = pdf.pages[pi].extract_text(x_tolerance=2, y_tolerance=3) or ""
            for raw in txt.splitlines():
                c = clean_fragment(raw)
                if c:
                    lines.append(c)
    return lines

def split_merged_lines(lines):
    out = []
    date_start = re.compile(r"(?=\d{2}[./]\d{2}\s+\d{2}[./]\d{2}\s+)")
    for line in lines:
        parts = date_start.split(line)
        for p in parts:
            p = p.strip()
            if p:
                out.append(p)
    return out

def get_amount_x_map(pdf_path, pages_to_process):
    amt_map = {}
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for pi in range(min(pages_to_process, len(pdf.pages))):
                words = pdf.pages[pi].extract_words() or []
                for w in words:
                    t = w["text"].strip().replace("¨", "")
                    if re.match(r"^\d{1,3}(?:[,\s]\d{3})*,\d{2}$", t):
                        amt_map[t] = float(w["x0"])
    except Exception:
        pass
    return amt_map

def get_credit_threshold(pdf_path):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages[:1]:
                words = page.extract_words() or []
                dx = cx = None
                for w in words:
                    t = w["text"].strip().lower()
                    if t in {"débit", "debit"}:
                        dx = float(w["x0"])
                    if t in {"crédit", "credit"}:
                        cx = float(w["x0"])
                if dx is not None and cx is not None and cx > dx + 20:
                    return (dx + cx) / 2.0
    except Exception:
        pass
    return DEFAULT_CREDIT_X

def parse_transactions(lines, stmt_year, amt_x_map, credit_x):
    tx_re = re.compile(r"^(\d{2}[./]\d{2})(?:[./]\d{2,4})?\s+(\d{2}[./]\d{2})(?:[./]\d{2,4})?\s*(.*)$")
    tx_single = re.compile(r"^(\d{2}[./]\d{2})(?:[./]\d{2,4})?\s+(.*)$")
    amt_re = re.compile(r"(?:^|\s)(\d{1,3}(?:[\s\xa0\u202f]\d{3})*,\d{2})\s*$")
    txs = []
    cur = None

    def resolve(ddmm):
        try:
            m = int(re.split(r"[./]", ddmm)[1])
            y = int(stmt_year)
            if m == 12:
                return str(y - 1)
        except Exception:
            pass
        return str(stmt_year)

    def push():
        nonlocal cur
        if cur and cur["Amount"] > 0:
            dl = cur["Description"].lower()
            if "solde" not in dl and "ancien" not in dl and "nouveau" not in dl and "total" not in dl:
                txs.append(cur)
        cur = None

    def decide_type(desc, amt_str):
        if amt_str:
            x = amt_x_map.get(amt_str.strip()) or amt_x_map.get(amt_str.strip().replace(" ", ""))
            if x is not None:
                return "Credit" if x > credit_x else "Debit"
        dl = desc.lower()
        if any(k in dl for k in ["virement caf", "virement de", "virement dgfip", "virement recu", "virement reçu", "remboursement", "remise cheque", "remise chèque", "salaire"]):
            return "Credit"
        return "Debit"

    for line in lines:
        if is_noise_line(line):
            if "solde" in line.lower() or "ancien" in line.lower() or "nouveau" in line.lower() or "total" in line.lower():
                cur = None
            continue
        # Header chipka ho to kaat do
        m_header = re.search(r"(\d{2}[./]\d{2}\s+\d{2}[./]\d{2}\s+)", line)
        if m_header and not re.match(r"^\d{2}[./]\d{2}\s+", line):
            line = line[m_header.start():].strip()
        low = line.lower()
        if "total des opérations" in low or "ancien solde" in low or "nouveau solde" in low:
            push()
            continue
        m = tx_re.match(line)
        op = val = rest = None
        if m:
            op, val, rest = m.group(1), m.group(2), m.group(3).strip()
        else:
            m2 = tx_single.match(line)
            if m2 and (amt_re.search(line) or len(m2.group(2)) > 5):
                op = val = m2.group(1)
                rest = m2.group(2).strip()
            else:
                if cur is not None:
                    if cur["Amount"] == 0:
                        am = amt_re.search(line)
                        if am:
                            try:
                                cur["Amount"] = parse_french_amount(am.group(1))
                                before = line[:am.start(1)].strip()
                                if before:
                                    cur["Description"] += " " + before
                                cur["Type"] = decide_type(cur["Description"], am.group(1))
                                continue
                            except Exception:
                                pass
                    if not re.match(r"^\d+$", line.strip()):
                        cur["Description"] += " " + line
                continue
        push()
        amt_val = 0.0
        desc = rest
        typ = "Debit"
        am = amt_re.search(rest)
        amt_str = None
        if am:
            amt_str = am.group(1)
            try:
                amt_val = parse_french_amount(amt_str)
            except Exception:
                amt_val = 0.0
            desc = rest[:am.start(1)].strip()
            typ = decide_type(desc, amt_str)
        cur = {
            "Date": f"{op.replace('/', '.')}.{resolve(op)}",
            "Value Date": f"{val.replace('/', '.')}.{resolve(val)}",
            "Description": desc,
            "Amount": amt_val,
            "Type": typ,
        }
    push()

    # ★★★ RECOVERY PASS ★★★
    # Agar koi line main loop se chhoot gayi, jaise '40079 29.01 29.01 Virement Web Mme Boye 300,00'
    # To usko yahan se dobara pakro. Date kahin bhi ho, dhoond lo.
    seen = set()
    for t in txs:
        seen.add((t["Date"], round(t["Amount"], 2), t["Description"][:25].lower().strip()))
    for line in lines:
        if is_noise_line(line):
            continue
        # Date kahin bhi ho, search se pakro, match se nahi
        m = re.search(r"(\d{2}[./]\d{2})\s+(\d{2}[./]\d{2})\s+(.*)", line)
        if not m:
            continue
        op, val, rest = m.group(1), m.group(2), m.group(3).strip()
        am = amt_re.search(rest)
        if not am:
            continue
        try:
            amt_val = parse_french_amount(am.group(1))
        except Exception:
            continue
        if amt_val <= 0:
            continue
        desc = rest[:am.start(1)].strip()
        dl = desc.lower()
        if "solde" in dl or "ancien" in dl or "nouveau" in dl or "total" in dl:
            continue
        # Agar ye Date + Amount + Description pehle se hai to skip, warna add karo
        key = (f"{op.replace('/', '.')}.{resolve(op)}", round(amt_val, 2), desc[:25].lower().strip())
        if key in seen:
            continue
        # Sirf wahi add karo jo bilkul pakka transaction lag raha hai
        # Taake header wali nakli line add na ho jaye
        if len(desc) < 5:
            continue
        seen.add(key)
        txs.append({
            "Date": f"{op.replace('/', '.')}.{resolve(op)}",
            "Value Date": f"{val.replace('/', '.')}.{resolve(val)}",
            "Description": desc,
            "Amount": amt_val,
            "Type": decide_type(desc, am.group(1)),
        })

    # Date ke hisaab se sort kar do taake Excel me order sahi rahe
    def sort_key(t):
        try:
            d, mth, y = t["Date"].split(".")
            return (int(y), int(mth), int(d))
        except Exception:
            return (0, 0, 0)
    txs = sorted(txs, key=sort_key)
    return txs

def write_excel_with_openpyxl(output_excel, transactions, metadata):
    out_dir = os.path.dirname(output_excel)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Opérations"
    ws.append(["Date", "Value Date", "Description", "Debit", "Credit", "Category"])
    header_fill = PatternFill(start_color=ESPRESSO_HEX, end_color=ESPRESSO_HEX, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin_border = Border(
        left=Side(style="thin", color="F0E2C0"),
        right=Side(style="thin", color="F0E2C0"),
        top=Side(style="thin", color="F0E2C0"),
        bottom=Side(style="thin", color="F0E2C0"),
    )
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    total_debit = 0.0
    total_credit = 0.0
    cat_totals = {}
    for t in transactions:
        desc = re.sub(r"\s+", " ", t["Description"]).strip()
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
        ws.append([t["Date"], t["Value Date"], desc, debit, credit, cat])
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=5):
        for cell in row:
            cell.number_format = '#,##0.00'
            cell.border = thin_border
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 55
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 28
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{ws.max_row}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws2 = wb.create_sheet("Synthèse & Audit")
    ws2["A1"] = "CRÉDIT AGRICOLE - RAPPORT D'AUDIT"
    ws2["A1"].font = Font(size=14, bold=True, color=ESPRESSO_HEX)
    ws2["A2"] = f"Compte N°: {metadata['Account Number']}"
    ws2["B2"] = f"IBAN: {metadata['IBAN']}"
    ws2["A3"] = f"Année: {metadata['Year']}"
    ws2["B3"] = f"Devise: {metadata['Currency']}"
    ws2["A5"] = "Total Crédits (Entrées):"
    ws2["B5"] = round(total_credit, 2)
    ws2["A6"] = "Total Débits (Sorties):"
    ws2["B6"] = round(total_debit, 2)
    ws2["B5"].number_format = '#,##0.00'
    ws2["B6"].number_format = '#,##0.00'
    ws2["A5"].font = Font(bold=True)
    ws2["A6"].font = Font(bold=True)
    ws2.append([])
    ws2.append(["Category", "Debit", "Credit"])
    for cell in ws2[8]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for cat, (d, c) in cat_totals.items():
        ws2.append([cat, round(d, 2), round(c, 2)])
    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 18
    wb.save(output_excel)
    return total_debit, total_credit

def process_fab_pdf(pdf_path, output_excel, is_pro=False):
    try:
        if not os.path.exists(pdf_path):
            return {"status": "error", "message": "PDF file not found"}
        reader = PdfReader(pdf_path)
        if getattr(reader, "is_encrypted", False):
            return {"status": "error", "message": "This PDF is password-protected."}
        total_pages = len(reader.pages)
        if total_pages == 0:
            return {"status": "error", "message": "PDF has 0 pages."}
        first_text = reader.pages[0].extract_text() or ""
        if len(first_text.strip()) < 30:
            return {"status": "error", "message": "Scanned/Image PDF detected."}
        norm = first_text.upper().replace("É", "E").replace("È", "E")
        if "CREDIT AGRICOLE" not in norm and "RELEVE DE COMPTES" not in norm:
            return {"status": "error", "message": "Unsupported Bank! Only Crédit Agricole (France)."}
        meta = extract_ca_metadata(first_text)
        pages_to_process = total_pages if is_pro else min(3, total_pages)
        raw_lines = get_text_lines_v3(pdf_path, pages_to_process)
        lines = split_merged_lines(raw_lines)
        amt_x_map = get_amount_x_map(pdf_path, pages_to_process)
        credit_x = get_credit_threshold(pdf_path)
        txs = parse_transactions(lines, meta["Year"], amt_x_map, credit_x)
        if not txs:
            carte_lines = [l for l in lines if "Carte" in l or "Virement" in l or "Prlv" in l][:3]
            return {"status": "error", "message": f"No transactions. DEBUG lines={len(lines)} carte_sample={carte_lines} first3={lines[:3]}"}
        td, tc = write_excel_with_openpyxl(output_excel, txs, meta)
        return {
            "status": "success",
            "message": "OK",
            "metadata": meta,
            "total_pages": total_pages,
            "processed_pages": pages_to_process,
            "locked_pages": total_pages - pages_to_process,
            "tx_count": len(txs),
            "total_credit": round(tc, 2),
            "total_debit": round(td, 2),
            "transactions": txs,
        }
    except Exception as e:
        return {"status": "error", "message": f"Unexpected: {str(e)}"}
