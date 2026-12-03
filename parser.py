import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
from pypdf import PdfReader
from pypdf.errors import PdfReadError

CREDIT_X_THRESHOLD = 490.0
ESPRESSO_HEX = "3E2723"


def parse_french_amount(amt_str):
    """Converts '1 656,33' or '126,20' to float 1656.33 / 126.20"""
    cleaned = amt_str.replace(" ", "").replace("\xa0", "").replace(",", ".")
    return float(cleaned)


def categorize_fr(desc):
    """Auto-categorizes Crédit Agricole transaction descriptions in French/English."""
    d = desc.lower()
    if "carte " in d:
        return "Paiement Carte (POS)"
    if "virement" in d or "vir " in d:
        return "Virements (Transfers)"
    if "prlv" in d or "prelevement" in d or "prélèvement" in d:
        return "Prélèvements (Direct Debit)"
    if "frais" in d or "cotis" in d or "intérets" in d or "interets" in d or "intérêts" in d:
        return "Frais Bancaires & Cotisations"
    if "ret dab" in d or "retrait" in d:
        return "Retrait Espèces (ATM)"
    return "Autres Opérations"


def extract_ca_metadata(first_page_text):
    """Extracts account metadata from the first page of a Crédit Agricole statement."""
    iban_match = re.search(r"IBAN\s*:\s*([A-Z0-9\s]{15,34})", first_page_text)
    acc_match = re.search(r"Compte\s+Ch[èe]que\s+n°\s*(\d+)", first_page_text, re.IGNORECASE)
    year_match = re.search(r"Date\s+d'arrêté\s*:\s*\d+\s+[A-Za-zéû]+\s+(\d{4})", first_page_text)

    stmt_year = year_match.group(1) if year_match else "2026"
    iban_clean = re.sub(r"\s+", " ", iban_match.group(1)).strip() if iban_match else "N/A"

    return {
        "Bank": "Crédit Agricole (France)",
        "Account Number": acc_match.group(1) if acc_match else "N/A",
        "IBAN": iban_clean,
        "Currency": "EUR (€)",
        "Year": stmt_year,
    }


def extract_sorted_lines(reader, pages_to_process):
    """Extracts PDF text fragments and groups them into top-to-bottom, left-to-right rows."""
    all_lines = []

    for page_idx in range(pages_to_process):
        page = reader.pages[page_idx]
        page_items = []

        def visitor_body(text, cm, tm, font_dict, font_size):
            if text and text.strip():
                x = tm[4]
                y = round(tm[5], 1)
                page_items.append({"text": text.strip(), "x": x, "y": y})

        page.extract_text(visitor_text=visitor_body)

        lines_by_y = {}
        for item in page_items:
            matched_y = None
            for existing_y in lines_by_y:
                if abs(existing_y - item["y"]) <= 2.5:
                    matched_y = existing_y
                    break
            if matched_y is None:
                lines_by_y[item["y"]] = []
                matched_y = item["y"]
            lines_by_y[matched_y].append(item)

        for y in sorted(lines_by_y.keys(), reverse=True):
            row_items = sorted(lines_by_y[y], key=lambda i: i["x"])
            all_lines.append(row_items)

    return all_lines


def is_ca_footer_or_header_noise(txt):
    """Filters out recurring Crédit Agricole page headers/footers without hardcoding client names."""
    if not txt:
        return True
    if re.match(r"^Page\s+\d+(\s*/\s*\d+)?$", txt, re.IGNORECASE):
        return True
    if txt.lower().startswith("crédit agricole") or txt.lower().startswith("credit agricole"):
        return True
    return False


def parse_ca_transactions(all_lines, stmt_year):
    """Parses Crédit Agricole transactions using DD.MM dates and X-coordinates for Debit/Credit."""
    tx_start_regex = re.compile(r"^(\d{2}\.\d{2})\s+(\d{2}\.\d{2})$")
    amt_regex = re.compile(r"^(\d{1,3}(?:[\s\xa0]\d{3})*,\d{2})$")

    transactions = []
    current_tx = None

    for row_items in all_lines:
        line_str = " ".join(i["text"] for i in row_items)

        if "Total des opérations" in line_str or "Ancien solde" in line_str or "Date opé." in line_str:
            if current_tx and current_tx["Amount"] > 0:
                transactions.append(current_tx)
                current_tx = None
            continue

        first_two = " ".join(i["text"] for i in row_items[:2]) if len(row_items) >= 2 else ""
        date_match = tx_start_regex.match(first_two)

        if date_match:
            if current_tx and current_tx["Amount"] > 0:
                transactions.append(current_tx)

            op_date = f"{date_match.group(1)}.{stmt_year}"
            val_date = f"{date_match.group(2)}.{stmt_year}"
            desc_parts = []
            amount_val = 0.0
            tx_type = "Debit"

            for item in row_items[2:]:
                txt = item["text"].replace("¨", "").strip()
                if not txt:
                    continue
                if amt_regex.match(txt):
                    amount_val = parse_french_amount(txt)
                    tx_type = "Credit" if item["x"] > CREDIT_X_THRESHOLD else "Debit"
                else:
                    desc_parts.append(txt)

            current_tx = {
                "Date": op_date,
                "Value Date": val_date,
                "Description": " ".join(desc_parts),
                "Amount": amount_val,
                "Type": tx_type,
            }

        elif current_tx is not None:
            for item in row_items:
                txt = item["text"].replace("¨", "").strip()
                if is_ca_footer_or_header_noise(txt):
                    continue
                if amt_regex.match(txt) and current_tx["Amount"] == 0.0:
                    current_tx["Amount"] = parse_french_amount(txt)
                    current_tx["Type"] = "Credit" if item["x"] > CREDIT_X_THRESHOLD else "Debit"
                else:
                    current_tx["Description"] += " " + txt

    if current_tx and current_tx["Amount"] > 0:
        transactions.append(current_tx)

    return transactions


def write_ca_excel(output_excel, df, metadata):
    """Exports parsed transactions and audit summary to a styled Excel workbook."""
    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Opérations", index=False)
        cat_summary = df.groupby("Category")[["Debit", "Credit"]].sum().reset_index()
        cat_summary.to_excel(writer, sheet_name="Synthèse & Audit", index=False, startrow=7)

    wb = load_workbook(output_excel)
    ws_tx = wb["Opérations"]
    header_fill = PatternFill(start_color=ESPRESSO_HEX, end_color=ESPRESSO_HEX, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws_tx[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    ws_sum = wb["Synthèse & Audit"]
    ws_sum["A1"] = "CRÉDIT AGRICOLE - RAPPORT D'AUDIT"
    ws_sum["A1"].font = Font(size=14, bold=True, color=ESPRESSO_HEX)

    ws_sum["A2"] = f"Compte N°: {metadata['Account Number']}"
    ws_sum["B2"] = f"IBAN: {metadata['IBAN']}"
    ws_sum["A3"] = f"Année: {metadata['Year']}"
    ws_sum["B3"] = f"Devise: {metadata['Currency']}"

    ws_sum["A5"] = "Total Crédits (Entrées):"
    ws_sum["B5"] = round(df["Credit"].sum(), 2)
    ws_sum["A6"] = "Total Débits (Sorties):"
    ws_sum["B6"] = round(df["Debit"].sum(), 2)

    for cell in ws_sum[8]:
        cell.fill = header_fill
        cell.font = header_font

    for sheet in [ws_tx, ws_sum]:
        for col in sheet.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            sheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 48)

    wb.save(output_excel)


def process_fab_pdf(pdf_path, output_excel, is_pro=False):
    """
    Crédit Agricole (France) Digital PDF Statement Parser.
    Kept function name compatible with app.py.
    """
    try:
        if not os.path.exists(pdf_path):
            return {"status": "error", "message": "PDF file not found on server."}

        try:
            reader = PdfReader(pdf_path)
        except PdfReadError:
            return {"status": "error", "message": "Corrupted or invalid PDF file."}

        if reader.is_encrypted:
            return {
                "status": "error",
                "message": "This PDF is password-protected. Please remove the password and upload again.",
            }

        total_pages = len(reader.pages)
        if total_pages == 0:
            return {"status": "error", "message": "The uploaded PDF has 0 pages."}

        first_page_text = reader.pages[0].extract_text() or ""
        if len(first_page_text.strip()) < 30:
            return {
                "status": "error",
                "message": "Scanned/Image PDF detected. Only digital bank PDFs are supported.",
            }

        if "CREDIT AGRICOLE" not in first_page_text.upper() and "RELEVE DE COMPTES" not in first_page_text.upper():
            return {
                "status": "error",
                "message": "Unsupported Bank! Currently only Crédit Agricole (France) statements are supported.",
            }

        metadata = extract_ca_metadata(first_page_text)
        pages_to_process = total_pages if is_pro else min(3, total_pages)
        all_lines = extract_sorted_lines(reader, pages_to_process)
        transactions = parse_ca_transactions(all_lines, metadata["Year"])

        if not transactions:
            return {
                "status": "error",
                "message": "No valid transaction rows could be parsed from this Crédit Agricole PDF.",
            }

        df = pd.DataFrame(transactions)
        df["Debit"] = df.apply(lambda r: r["Amount"] if r["Type"] == "Debit" else 0.0, axis=1)
        df["Credit"] = df.apply(lambda r: r["Amount"] if r["Type"] == "Credit" else 0.0, axis=1)
        df["Description"] = df["Description"].str.replace(r"\s+", " ", regex=True).str.strip()
        df["Category"] = df["Description"].apply(categorize_fr)
        df = df[["Date", "Value Date", "Description", "Debit", "Credit", "Category"]]

        write_ca_excel(output_excel, df, metadata)

        return {
            "status": "success",
            "message": "Crédit Agricole statement parsed successfully!",
            "metadata": metadata,
            "total_pages": total_pages,
            "processed_pages": pages_to_process,
            "locked_pages": total_pages - pages_to_process,
            "tx_count": len(df),
            "total_credit": round(df["Credit"].sum(), 2),
            "total_debit": round(df["Debit"].sum(), 2),
        }

    except Exception as e:
        return {"status": "error", "message": f"Unexpected processing error: {str(e)}"}
        
