import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
from pypdf import PdfReader
from pypdf.errors import PdfReadError

ESPRESSO_HEX = "3E2723"


def parse_french_amount(amt_str):
    cleaned = re.sub(r"[\s\xa0]", "", amt_str).replace(",", ".")
    return float(cleaned)


def categorize_fr(desc):
    d = re.sub(r"\s+", " ", desc.lower()).strip()

    if "carte" in d:
        return "Paiement Carte (POS)"

    if "virement" in d or re.search(r"\bvir\b", d):
        return "Virements (Transfers)"

    if "prlv" in d or "prelevement" in d or "prélèvement" in d:
        return "Prélèvements (Direct Debit)"

    if any(k in d for k in [
        "frais", "cotis", "interet", "intéret",
        "intérêt", "intérêts"
    ]):
        return "Frais Bancaires & Cotisations"

    if "ret dab" in d or "retrait" in d or "dab " in d:
        return "Retrait Espèces (ATM)"

    return "Autres Opérations"


def infer_tx_type(desc_text):
    d = re.sub(r"\s+", " ", desc_text.lower()).strip()

    if any(k in d for k in [
        "virement web", "virement emis",
        "virement émis", "vir web"
    ]):
        return "Debit"

    if any(k in d for k in [
        "virement de ", "virement recu", "virement reçu",
        "virement caf", "virement dgfip", "virement salaire",
        "virement cpam", "vir de ", "remise", "avoir ",
        "remboursement"
    ]):
        return "Credit"

    return "Debit"


def process_fab_pdf(pdf_path, output_excel, is_pro=False):

    try:
        if not os.path.exists(pdf_path):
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

        first_page_text = reader.pages[0].extract_text() or ""

        if len(first_page_text.strip()) < 30:
            return {
                "status": "error",
                "message": "Scanned PDF detected."
            }

        if (
            "CREDIT AGRICOLE" not in first_page_text.upper()
            and "RELEVE DE COMPTES" not in first_page_text.upper()
        ):
            return {
                "status": "error",
                "message": "Unsupported Bank! Upload Crédit Agricole PDF."
            }

        iban_match = re.search(
            r"IBAN\s*:\s*([A-Z0-9\s]{15,34})",
            first_page_text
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
            "Year": stmt_year,
        }

        pages_to_process = (
            total_pages if is_pro else min(3, total_pages)
        )

        credit_amounts_by_page = []
        full_text = ""

        for page_idx in range(pages_to_process):

            page = reader.pages[page_idx]
            credit_amts = set()

            def visitor_body(text, cm, tm, font_dict, font_size):

                if text:
                    m = re.search(
                        r"(\d{1,3}(?:[\s\xa0]\d{3})*,\d{2})",
                        text
                    )

                    if m and float(tm[4]) > 485.0:
                        credit_amts.add(
                            re.sub(r"[\s\xa0]", "", m.group(1))
                        )

            try:
                page.extract_text(visitor_text=visitor_body)

            except Exception:
                pass

            credit_amounts_by_page.append(credit_amts)

            raw_page = page.extract_text() or ""

            raw_page = raw_page.split("Total des opérations")[0]

            if "Ancien solde" in raw_page:
                raw_page = re.sub(
                    r"^.*?Ancien solde[^\n]*\n",
                    "",
                    raw_page,
                    flags=re.DOTALL
                )

            full_text += f"\n__PAGE_{page_idx}__\n" + raw_page

        tx_splitter = re.compile(
            r"(?=\d{2}\.\d{2}\s+\d{2}\.\d{2})"
        )

        blocks = [
            b.strip()
            for b in tx_splitter.split(full_text)
            if b.strip()
        ]

        row_regex = re.compile(
            r"^(?P<op_date>\d{2}\.\d{2})\s+"
            r"(?P<val_date>\d{2}\.\d{2})\s+"
            r"(?P<desc>.*?)\s+"
            r"(?P<amount>\d{1,3}(?:[\s\xa0]\d{3})*,\d{2})"
            r"(?:\s*\D{0,5})$",
            re.DOTALL
        )

        transactions = []
        current_page_idx = 0

        for block in blocks:

            page_marker = re.search(
                r"__PAGE_(\d+)__",
                block
            )

            if page_marker:
                current_page_idx = int(page_marker.group(1))

                block = re.sub(
                    r"__PAGE_\d+__",
                    "",
                    block
                ).strip()

            cleaned_lines = [
                l.strip()
                for l in block.splitlines()
                if l.strip()
                and not any(s in l for s in [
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
                ])
            ]

            merged = re.sub(
                r"[^\w\s,./-]+$",
                "",
                " ".join(cleaned_lines)
            ).strip()

            # Remove the next page's repeated table header
            merged = re.split(
                r"Date\s+op[ée]\.",
                merged,
                maxsplit=1,
                flags=re.IGNORECASE
            )[0].strip()

            match = row_regex.match(merged)

            if match:

                data = match.groupdict()

                raw_amt = data["amount"].strip()
                amt_val = parse_french_amount(raw_amt)

                desc_clean = re.sub(
                    r"\s+",
                    " ",
                    data["desc"]
                ).strip()

                compact_amt = re.sub(
                    r"[\s\xa0]",
                    "",
                    raw_amt
                )

                page_credits = (
                    credit_amounts_by_page[current_page_idx]
                    if current_page_idx < len(credit_amounts_by_page)
                    else set()
                )

                tx_type = (
                    "Credit"
                    if compact_amt in page_credits
                    else infer_tx_type(desc_clean)
                )

                op_yr = (
                    str(int(stmt_year) - 1)
                    if data["op_date"].endswith(".12")
                    else stmt_year
                )

                val_yr = (
                    str(int(stmt_year) - 1)
                    if data["val_date"].endswith(".12")
                    else stmt_year
                )

                transactions.append({
                    "Date": f"{data['op_date']}.{op_yr}",
                    "Value Date": f"{data['val_date']}.{val_yr}",
                    "Description": desc_clean,
                    "Debit": amt_val if tx_type == "Debit" else 0.0,
                    "Credit": amt_val if tx_type == "Credit" else 0.0,
                    "Category": categorize_fr(desc_clean),
                })

        print("\n========== PARSER DEBUG ==========")
        print("Parser file:", __file__)
        print("PDF pages:", total_pages)
        print("Pages processing:", pages_to_process)
        print("Extracted text length:", len(full_text))
        print("Transaction blocks:", len(blocks))
        print("Matched transactions:", len(transactions))
        print("First 1000 extracted characters:")
        print(repr(full_text[:1000]))
        print("==================================\n")

        if not transactions:
            return {
                "status": "error",
                "message": "No valid transaction rows could be parsed."
            }

        df = pd.DataFrame(transactions)

        out_dir = os.path.dirname(output_excel)

        if out_dir:
            os.makedirs(out_dir, exist_ok=True)

        with pd.ExcelWriter(
            output_excel,
            engine="openpyxl"
        ) as writer:

            df.to_excel(
                writer,
                sheet_name="Opérations",
                index=False
            )

            df.groupby("Category")[["Debit", "Credit"]].sum().reset_index().to_excel(
                writer,
                sheet_name="Synthèse & Audit",
                index=False,
                startrow=7
            )

        wb = load_workbook(output_excel)

        header_fill = PatternFill(
            start_color=ESPRESSO_HEX,
            end_color=ESPRESSO_HEX,
            fill_type="solid"
        )

        header_font = Font(
            color="FFFFFF",
            bold=True
        )

        for cell in wb["Opérations"][1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        ws_sum = wb["Synthèse & Audit"]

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

        for sheet in [wb["Opérations"], ws_sum]:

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

        return {
            "status": "error",
            "message": f"Unexpected processing error: {str(e)}"
        }
