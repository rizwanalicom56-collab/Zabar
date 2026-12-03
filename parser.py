
import os
import re
import pandas as pd

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader
from pypdf.errors import PdfReadError


ESPRESSO_HEX = "3E2723"


def parse_french_amount(amt_str):
    cleaned = (
        amt_str
        .replace(" ", "")
        .replace("\xa0", "")
        .replace("\u202f", "")
        .replace(",", ".")
    )
    return float(cleaned)


def categorize_fr(desc):
    d = re.sub(r"\s+", " ", desc.lower()).strip()

    if "carte" in d:
        return "Paiement Carte (POS)"

    if "virement" in d or re.search(r"\bvir\b", d):
        return "Virements (Transfers)"

    if any(k in d for k in ["prlv", "prelevement", "prélèvement"]):
        return "Prélèvements (Direct Debit)"

    if any(k in d for k in [
        "frais", "cotis", "interet",
        "intéret", "intérêt", "intérêts"
    ]):
        return "Frais Bancaires & Cotisations"

    if any(k in d for k in ["ret dab", "retrait", "dab "]):
        return "Retrait Espèces (ATM)"

    return "Autres Opérations"


def infer_tx_type(desc_text, x_pos=None):
    if x_pos is not None and x_pos > 485:
        return "Credit"

    d = re.sub(r"\s+", " ", desc_text.lower()).strip()

    if any(k in d for k in [
        "virement web",
        "virement emis",
        "virement émis",
        "vir web"
    ]):
        return "Debit"

    if any(k in d for k in [
        "virement de ",
        "virement recu",
        "virement reçu",
        "virement caf",
        "virement dgfip",
        "virement salaire",
        "virement cpam",
        "vir de ",
        "remise",
        "avoir ",
        "remboursement"
    ]):
        return "Credit"

    return "Debit"


def process_fab_pdf(pdf_path, output_excel, is_pro=False):

    try:
        # File validation
        if not os.path.isfile(pdf_path):
            return {
                "status": "error",
                "message": "PDF file not found."
            }

        try:
            reader = PdfReader(pdf_path)

        except PdfReadError:
            return {
                "status": "error",
                "message": "Corrupted or invalid PDF file."
            }

        except Exception:
            return {
                "status": "error",
                "message": "Unable to read PDF file."
            }

        if reader.is_encrypted:
            return {
                "status": "error",
                "message": "PDF is password-protected."
            }

        total_pages = len(reader.pages)

        if total_pages == 0:
            return {
                "status": "error",
                "message": "PDF has 0 pages."
            }

        # First page validation
        first_page_text = reader.pages[0].extract_text() or ""

        if len(first_page_text.strip()) < 30:
            return {
                "status": "error",
                "message": "Scanned PDF detected. Only digital PDFs are supported."
            }

        if (
            "CREDIT AGRICOLE" not in first_page_text.upper()
            and "RELEVE DE COMPTES" not in first_page_text.upper()
        ):
            return {
                "status": "error",
                "message": "Unsupported Bank! Please upload a Crédit Agricole PDF."
            }

        # Metadata
        iban_match = re.search(
            r"IBAN\s*:\s*([A-Z0-9\s]{15,34})",
            first_page_text,
            re.IGNORECASE
        )

        acc_match = re.search(
            r"Compte\s+(?:Ch[èe]que|D[ée]p[ôo]t)\s+n°\s*(\d+)",
            first_page_text,
            re.IGNORECASE
        )

        year_match = re.search(
            r"Date\s+d'arrêté\s*:\s*\d{1,2}\s+[A-Za-zéûôàè]+\s+(\d{4})",
            first_page_text,
            re.IGNORECASE
        )

        stmt_year = year_match.group(1) if year_match else "2026"

        iban_clean = (
            re.sub(r"\s+", " ", iban_match.group(1)).strip()
            if iban_match else "N/A"
        )

        metadata = {
            "Bank": "Crédit Agricole (France)",
            "Account Number": acc_match.group(1) if acc_match else "N/A",
            "IBAN": iban_clean,
            "Currency": "EUR (€)",
            "Year": stmt_year
        }

        pages_to_process = (
            total_pages if is_pro else min(3, total_pages)
        )

        # Amount pattern
        amount_pattern = re.compile(
            r"^\d{1,3}(?:[\s\xa0\u202f]\d{3})*,\d{2}$"
        )

        # Extract page text and credit positions
        page_data = []

        for page_idx in range(pages_to_process):

            page = reader.pages[page_idx]
            credit_amounts = set()

            def visitor_body(text, cm, tm, font_dict, font_size):

                if not text:
                    return

                clean_text = text.replace("¨", "").strip()

                if amount_pattern.match(clean_text):
                    if float(tm[4]) > 485:
                        credit_amounts.add(clean_text)

            try:
                page.extract_text(visitor_text=visitor_body)
            except Exception:
                pass

            raw_page = page.extract_text() or ""

            raw_page = raw_page.split(
                "Total des opérations"
            )[0]

            if "Ancien solde" in raw_page:
                raw_page = re.sub(
                    r"^.*?Ancien solde[^\n]*\n",
                    "",
                    raw_page,
                    flags=re.DOTALL
                )

            page_data.append({
                "page_idx": page_idx,
                "text": raw_page,
                "credits": credit_amounts
            })

        # Transaction splitting
        row_regex = re.compile(
            r"^(?P<op_date>\d{2}\.\d{2})\s+"
            r"(?P<val_date>\d{2}\.\d{2})\s+"
            r"(?P<desc>.*?)\s+"
            r"(?P<amount>\d{1,3}(?:[\s\xa0\u202f]\d{3})*,\d{2})"
            r"\s*[¨þΠ]?\s*$",
            re.DOTALL
        )

        tx_splitter = re.compile(
            r"(?=\b\d{2}\.\d{2}\s+\d{2}\.\d{2}\b)"
        )

        transactions = []

        skip_headers = [
            "RELEVE DE COMPTES",
            "Date d'arrêté",
            "CREDIT AGRICOLE",
            "Crédit Agricole Du Languedoc",
            "Compte Chèque n°",
            "Date opé.",
            "Date valeur",
            "Libellé des opérations",
            "Page ",
            "Maurin Avenue"
        ]

        for page in page_data:

            page_idx = page["page_idx"]

            blocks = tx_splitter.split(page["text"])

            for block in blocks:

                block = block.strip()

                if not block:
                    continue

                cleaned_lines = []

                for line in block.splitlines():

                    line = line.strip()

                    if not line:
                        continue

                    if any(skip in line for skip in skip_headers):
                        continue

                    cleaned_lines.append(line)

                merged = " ".join(cleaned_lines)

                merged = re.sub(
                    r"[¨þΠ]+$",
                    "",
                    merged
                ).strip()

                match = row_regex.match(merged)

                if not match:
                    continue

                data = match.groupdict()

                raw_amt = data["amount"].strip()

                amt_val = parse_french_amount(raw_amt)

                desc_clean = re.sub(
                    r"\s+",
                    " ",
                    data["desc"]
                ).strip()

                # Credit detection
                page_credits = page["credits"]

                if raw_amt in page_credits:
                    tx_type = "Credit"
                else:
                    tx_type = infer_tx_type(desc_clean)

                # Year detection
                op_ddmm = data["op_date"]
                val_ddmm = data["val_date"]

                op_year = (
                    str(int(stmt_year) - 1)
                    if op_ddmm.endswith(".12")
                    else stmt_year
                )

                val_year = (
                    str(int(stmt_year) - 1)
                    if val_ddmm.endswith(".12")
                    else stmt_year
                )

                transactions.append({
                    "Date": f"{op_ddmm}.{op_year}",
                    "Value Date": f"{val_ddmm}.{val_year}",
                    "Description": desc_clean,
                    "Debit": amt_val if tx_type == "Debit" else 0.0,
                    "Credit": amt_val if tx_type == "Credit" else 0.0,
                    "Category": categorize_fr(desc_clean)
                })

        if not transactions:
            return {
                "status": "error",
                "message": "No valid transaction rows could be parsed from this Crédit Agricole PDF."
            }

        # DataFrame
        df = pd.DataFrame(transactions)

        # Excel directory
        out_dir = os.path.dirname(
            os.path.abspath(output_excel)
        )

        os.makedirs(out_dir, exist_ok=True)

        # Excel writing
        with pd.ExcelWriter(
            output_excel,
            engine="openpyxl"
        ) as writer:

            df.to_excel(
                writer,
                sheet_name="Opérations",
                index=False
            )

            cat_summary = (
                df.groupby("Category")[["Debit", "Credit"]]
                .sum()
                .reset_index()
            )

            cat_summary.to_excel(
                writer,
                sheet_name="Synthèse & Audit",
                index=False,
                startrow=7
            )

        # Excel styling
        wb = load_workbook(output_excel)

        ws_tx = wb["Opérations"]
        ws_sum = wb["Synthèse & Audit"]

        header_fill = PatternFill(
            start_color=ESPRESSO_HEX,
            end_color=ESPRESSO_HEX,
            fill_type="solid"
        )

        header_font = Font(
            color="FFFFFF",
            bold=True
        )

        for cell in ws_tx[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center"
            )

        # Audit sheet
        ws_sum["A1"] = "CRÉDIT AGRICOLE - RAPPORT D'AUDIT"
        ws_sum["A1"].font = Font(
            size=14,
            bold=True,
            color=ESPRESSO_HEX
        )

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

        # Auto column width
        for sheet in [ws_tx, ws_sum]:

            for col in sheet.columns:

                max_len = max(
                    (
                        len(str(cell.value or ""))
                        for cell in col
                    ),
                    default=10
                )

                sheet.column_dimensions[
                    col[0].column_letter
                ].width = min(max_len + 4, 48)

        wb.save(output_excel)
        wb.close()

        # Success response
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
            "transactions": df.to_dict(orient="records")
        }

    except Exception as e:

        return {
            "status": "error",
            "message": f"Unexpected processing error: {str(e)}"
        }
