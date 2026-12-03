import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
from pypdf import PdfReader
from pypdf.errors import PdfReadError

DEFAULT_CREDIT_X_THRESHOLD = 490.0
ESPRESSO_HEX = "3E2723"


def parse_french_amount(amt_str):
    """Converts French formatted amounts like '1 656,33' or '126,20' to float."""
    cleaned = amt_str.replace(" ", "").replace("\xa0", "").replace(",", ".")
    return float(cleaned)


def categorize_fr(desc):
    """Auto-categorizes Crédit Agricole transaction descriptions for any user."""
    d = re.sub(r"\s+", " ", desc.lower()).strip()
    if "carte" in d:
        return "Paiement Carte (POS)"
    if "virement" in d or re.search(r"\bvir\b", d):
        return "Virements (Transfers)"
    if "prlv" in d or "prelevement" in d or "prélèvement" in d:
        return "Prélèvements (Direct Debit)"
    if (
        "frais" in d
        or "cotis" in d
        or "interet" in d
        or "intéret" in d
        or "intérêt" in d
        or "intérêts" in d
    ):
        return "Frais Bancaires & Cotisations"
    if "ret dab" in d or "retrait" in d or "dab " in d:
        return "Retrait Espèces (ATM)"
    return "Autres Opérations"


def extract_ca_metadata(first_page_text):
    """Extracts account metadata dynamically for any Crédit Agricole statement."""
    iban_match = re.search(r"IBAN\s*:\s*([A-Z0-9\s]{15,34})", first_page_text)
    acc_match = re.search(
        r"Compte\s+(?:Ch[èe]que|D[ée]p[ôo]t)\s+n°\s*(\d+)",
        first_page_text,
        re.IGNORECASE,
    )
    year_match = re.search(
        r"Date\s+d'arrêté\s*:\s*\d{1,2}\s+[A-Za-zéûôàè]+\s+(\d{4})",
        first_page_text,
        re.IGNORECASE,
    )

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
    """Extracts PDF text fragments with coordinates and groups them into clean rows."""
    all_lines = []

    for page_idx in range(pages_to_process):
        page = reader.pages[page_idx]
        page_items = []

        def visitor_body(text, cm, tm, font_dict, font_size):
            if text and text.strip():
                # Combine tm and cm translation if needed across pypdf versions
                x = float(tm[4]) + float(cm[4])
                y = round(float(tm[5]) + float(cm[5]), 1)
                page_items.append({"text": text.strip(), "x": x, "y": y})

        try:
            page.extract_text(visitor_text=visitor_body)
        except Exception:
            page_items = []

        if page_items:
            lines_by_y = {}
            for item in page_items:
                matched_y = None
                for existing_y in lines_by_y:
                    if abs(existing_y - item["y"]) <= 3.0:
                        matched_y = existing_y
                        break
                if matched_y is None:
                    lines_by_y[item["y"]] = []
                    matched_y = item["y"]
                lines_by_y[matched_y].append(item)

            for y in sorted(lines_by_y.keys(), reverse=True):
                row_items = sorted(lines_by_y[y], key=lambda i: i["x"])
                all_lines.append(row_items)
        else:
            raw_text = page.extract_text() or ""
            for line in raw_text.splitlines():
                if line.strip():
                    all_lines.append([{"text": line.strip(), "x": 20.0, "y": 0.0}])

    return all_lines


def extract_plain_lines(reader, pages_to_process):
    """Fallback plain-text line extractor when visitor coordinates behave differently."""
    all_lines = []
    for page_idx in range(pages_to_process):
        raw_text = reader.pages[page_idx].extract_text() or ""
        for line in raw_text.splitlines():
            clean = line.strip()
            if clean:
                all_lines.append([{"text": clean, "x": 20.0, "y": 0.0}])
    return all_lines


def detect_credit_x_threshold(all_lines):
    """Dynamically estimates Credit column X threshold from header positions."""
    debit_xs = []
    credit_xs = []

    for row_items in all_lines:
        for item in row_items:
            txt = item["text"].strip().lower()
            if txt in {"débit", "debit"}:
                debit_xs.append(item["x"])
            elif txt in {"crédit", "credit"}:
                credit_xs.append(item["x"])

    if debit_xs and credit_xs:
        avg_debit = sum(debit_xs) / len(debit_xs)
        avg_credit = sum(credit_xs) / len(credit_xs)
        if avg_credit > avg_debit + 20:
            return (avg_debit + avg_credit) / 2.0

    return DEFAULT_CREDIT_X_THRESHOLD


def is_ca_footer_or_header_noise(txt):
    """Filters out recurring statement headers/footers generically for any user/branch."""
    if not txt or txt in {"¨", "þ", "Π"}:
        return True
    if re.match(r"^Page\s+\d+(\s*/\s*\d+)?$", txt, re.IGNORECASE):
        return True
    if re.match(r"^Compte\s+(?:Ch[èe]que|D[ée]p[ôo]t)\s+n°\s*\d+\s*(\(suite\))?$", txt, re.IGNORECASE):
        return True
    if txt.lower().startswith("crédit agricole") or txt.lower().startswith("credit agricole"):
        return True
    return False


def extract_amount_from_text(txt):
    """Safely extracts trailing French amount without merging preceding DD/MM or HHhMM digits."""
    safe_txt = re.sub(r"(\b\d{2}/\d{2}|\b\d{2}[Hh]\d{2})\s+", r"\1 | ", txt)
    match = re.search(r"(?:^|\s|\|)(\d{1,3}(?:[\s\xa0]\d{3})*,\d{2})\s*$", safe_txt)
    if not match:
        return None, txt
    amt_str = match.group(1)
    amt_val = parse_french_amount(amt_str)
    before_amt = safe_txt[: match.start()].replace(" | ", " ").strip()
    return amt_val, before_amt


def infer_inline_tx_type(desc_text):
    """Determines Debit vs Credit when a row is extracted as a single left-aligned string."""
    d = re.sub(r"\s+", " ", desc_text.lower()).strip()

    if any(k in d for k in ["virement web", "virement emis", "virement émis", "vir web", "vir emis", "vir émis"]):
        return "Debit"

    if any(
        k in d
        for k in [
            "virement de ",
            "virement recu",
            "virement reçu",
            "virement caf",
            "virement dgfip",
            "virement salaire",
            "virement cpam",
            "vir de ",
            "vir recu",
            "vir reçu",
            "remise cheque",
            "remise de chèque",
            "remise chèque",
            "avoir ",
            "remboursement",
        ]
    ):
        return "Credit"

    return "Debit"


def resolve_tx_year(dd_mm, stmt_year):
    """Handles cross-year statements (e.g., Dec transactions on a Jan statement)."""
    try:
        month = int(dd_mm.split(".")[1])
        year_int = int(stmt_year)
        if month == 12 and year_int > 1900:
            return str(year_int - 1)
    except Exception:
        pass
    return str(stmt_year)


def parse_ca_transactions(all_lines, stmt_year, credit_x_threshold):
    """Parses Crédit Agricole transactions across any user's statement."""
    tx_start_regex = re.compile(r"^(\d{2}\.\d{2})\s+(\d{2}\.\d{2})\s*(.*)$")
    transactions = []
    current_tx = None

    for row_items in all_lines:
        clean_parts = []
        for item in row_items:
            t = item["text"].replace("¨", "").replace("þ", "").replace("Π", "").strip()
            if t:
                clean_parts.append((t, item["x"]))

        if not clean_parts:
            continue

        full_line = " ".join(t for t, _ in clean_parts)

        if (
            "Total des opérations" in full_line
            or "Ancien solde" in full_line
            or "Nouveau solde" in full_line
            or ("Date" in full_line and "opé." in full_line)
        ):
            if current_tx and current_tx["Amount"] > 0:
                transactions.append(current_tx)
                current_tx = None
            continue

        date_match = tx_start_regex.match(full_line)

        if date_match:
            if current_tx and current_tx["Amount"] > 0:
                transactions.append(current_tx)

            op_ddmm = date_match.group(1)
            val_ddmm = date_match.group(2)
            op_year = resolve_tx_year(op_ddmm, stmt_year)
            val_year = resolve_tx_year(val_ddmm, stmt_year)

            op_date = f"{op_ddmm}.{op_year}"
            val_date = f"{val_ddmm}.{val_year}"
            rest_text = date_match.group(3).strip()

            amount_val = 0.0
            tx_type = "Debit"
            desc_text = rest_text

            amt_from_end, text_before_amt = extract_amount_from_text(rest_text)
            if amt_from_end is not None:
                amount_val = amt_from_end
                desc_text = text_before_amt
                has_right_col_amt = any(
                    x > credit_x_threshold and re.search(r"\d+,\d{2}$", t) for t, x in clean_parts
                )
                if has_right_col_amt:
                    tx_type = "Credit"
                else:
                    tx_type = infer_inline_tx_type(desc_text)

            current_tx = {
                "Date": op_date,
                "Value Date": val_date,
                "Description": desc_text,
                "Amount": amount_val,
                "Type": tx_type,
            }

        elif current_tx is not None:
            for t, x in clean_parts:
                if is_ca_footer_or_header_noise(t):
                    continue
                if current_tx["Amount"] == 0.0:
                    amt_val, before_amt = extract_amount_from_text(t)
                    if amt_val is not None:
                        current_tx["Amount"] = amt_val
                        if x > credit_x_threshold:
                            current_tx["Type"] = "Credit"
                        else:
                            current_tx["Type"] = infer_inline_tx_type(current_tx["Description"] + " " + before_amt)
                        if before_amt:
                            current_tx["Description"] += " " + before_amt
                        continue
                current_tx["Description"] += " " + t

    if current_tx and current_tx["Amount"] > 0:
        transactions.append(current_tx)

    return transactions


def write_ca_excel(output_excel, df, metadata):
    """Exports parsed transactions and audit summary to a styled Excel workbook."""
    out_dir = os.path.dirname(output_excel)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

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
    General Crédit Agricole (France) Digital PDF Statement Parser for multi-user apps.
    Kept function name compatible with app.py.
    """
    try:
        if not os.path.exists(pdf_path):
            return {"status": "error", "message": "PDF file not found on device/server."}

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

        # Primary pass: coordinate-aware line extraction
        all_lines = extract_sorted_lines(reader, pages_to_process)
        credit_x_threshold = detect_credit_x_threshold(all_lines)
        transactions = parse_ca_transactions(all_lines, metadata["Year"], credit_x_threshold)

        # Fallback pass: plain-text extraction if pypdf coordinate matrix differed on cloud
        if not transactions:
            plain_lines = extract_plain_lines(reader, pages_to_process)
            transactions = parse_ca_transactions(plain_lines, metadata["Year"], credit_x_threshold)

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
            "transactions": df.to_dict(orient="records"),
        }

    except Exception as e:
        return {"status": "error", "message": f"Unexpected processing error: {str(e)}"}
