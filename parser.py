# parser.py — Salamum | Crédit Agricole (France) — V9 NEW
# Tera New Parser - Bank To Excel Wala - Ab SaaS Ready
# Logic: Layout + Gap Method - Debit/Credit gap se pehchanta ha
# No sys.exit - Streamlit ko band nahi karega

import os
import re
from decimal import Decimal
from datetime import date

from pypdf import PdfReader
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

MONTHS = {"janvier": 1, "février": 2, "fevrier": 2, "mars": 3, "avril": 4, "mai": 5, "juin": 6,
          "juillet": 7, "août": 8, "aout": 8, "septembre": 9, "octobre": 10, "novembre": 11, "décembre": 12, "decembre": 12}

AMT = r"\d{1,3}(?:[ \u00a0\u202f]\d{3})*,\d{2}"
AMT_END = re.compile(rf"(?:^|\s{{2,}})({AMT})(?=\s*[¨þ□☐]?\s*$)")
AMT_MARK = re.compile(rf"(?:^|\s{{2,}})({AMT})(\s*)[¨þ□☐]\s*$")
AMT_ALL = re.compile(rf"(?:^|\s{{2,}})({AMT})(?=\s{{2,}}|\s*[¨þ□☐]?\s*$)")
TX_START = re.compile(r"^\s*(\d{2})\.(\d{2})\s+(\d{2})\.(\d{2})\s+(.*\S)\s*$")
STOP = re.compile(r"^\s*Page\s+\d+\s*/|Total des op[ée]rations|Nouveau solde|Ancien solde|Vos r[ée]serves financi", re.I)

def D(s):
    return Decimal(re.sub(r"[ \u00a0\u202f]", "", s).replace(",", "."))

def get_pages(path, pages_to_process=None):
    pages = []
    reader = PdfReader(path)
    total = len(reader.pages)
    limit = total if pages_to_process is None else min(pages_to_process, total)
    for i in range(limit):
        try:
            t = reader.pages[i].extract_text(extraction_mode="layout")
        except TypeError:
            t = reader.pages[i].extract_text()
        pages.append((t or "").replace("\u00a0", " ").splitlines())
    return pages, total

def column_edges(line):
    i_d = line.find("Débit"); i_c = line.find("Crédit")
    if i_d < 0 or i_c < 0:
        return None
    i_box = max(line.rfind("þ"), line.rfind("¨"))
    box = i_box if i_box > i_c else i_c + len("Crédit")
    return box - (i_d + len("Débit"))

def side_by_gap(gap, edges):
    return "debit" if gap > edges / 2 else "credit"

def parse_internal(path, pages_to_process):
    pages, total_pages = get_pages(path, pages_to_process)
    alltxt = "\n".join("\n".join(p) for p in pages)
    meta = {"Fichier": os.path.basename(path)}

    m = re.search(r"RELEVE DE COMPTES EN EUROS\s+N°\s*(\d+)", alltxt, re.I)
    meta["Relevé n°"] = m.group(1) if m else ""
    m = re.search(r"Date d.arr[êe]t[ée]\s*:\s*(\d{1,2})\s+([A-Za-zéûÉ]+)\s+(\d{4})", alltxt)
    arrete = None
    if m and m.group(2).lower() in MONTHS:
        arrete = date(int(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1)))
    meta["Date d'arrêté"] = arrete
    m = re.search(r"^\s*(.+?)\s+-\s+(Compte [^\n]*?)\s+n°\s*(\d+)", alltxt, re.M)
    if m:
        meta["Titulaire"], meta["Type de compte"], meta["N° de compte"] = m.group(1).strip(), m.group(2).strip(), m.group(3)
    else:
        meta["Titulaire"] = meta["Type de compte"] = meta["N° de compte"] = ""
    m = re.search(r"IBAN\s*:\s*([A-Z]{2}\d{2}[\dA-Z ]+?)\s+BIC\s*:\s*([A-Z0-9]+)", alltxt)
    meta["IBAN"], meta["BIC"] = (re.sub(r"\s+", " ", m.group(1)).strip(), m.group(2)) if m else ("", "")

    txs, cur = [], None
    old_bal = new_bal = tot_deb = tot_cre = single_total = None
    old_label = new_label = ""
    for pno, lines in enumerate(pages, start=1):
        edges, in_table = None, False
        for ln in lines:
            if "Libellé des opérations" in ln and "Débit" in ln:
                edges = column_edges(ln); in_table = True; cur = None; continue
            if edges is None:
                continue
            m2 = re.search(r"Ancien solde\s+(cr[ée]diteur|d[ée]biteur)\s+au\s+(\d{2}\.\d{2}\.\d{4})", ln, re.I)
            if m2:
                a = AMT_END.search(ln)
                if a:
                    v = D(a.group(1))
                    old_bal = v if m2.group(1).lower().startswith("cr") else -v
                    old_label = f"Ancien solde {m2.group(1)} au {m2.group(2)}"
                cur = None; continue
            m2 = re.search(r"Nouveau solde\s+(cr[ée]diteur|d[ée]biteur)\s+au\s+(\d{2}\.\d{2}\.\d{4})", ln, re.I)
            if m2:
                a = AMT_END.search(ln)
                if a:
                    v = D(a.group(1))
                    new_bal = v if m2.group(1).lower().startswith("cr") else -v
                    new_label = f"Nouveau solde {m2.group(1)} au {m2.group(2)}"
                cur = None; in_table = False; continue
            if re.search(r"Total des op[ée]rations", ln, re.I):
                found = [D(a.group(1)) for a in AMT_ALL.finditer(ln)]
                if len(found) == 2:
                    tot_deb, tot_cre = found
                elif len(found) == 1:
                    single_total = found[0]
                cur = None; in_table = False; continue
            if STOP.search(ln):
                cur = None; in_table = False; continue
            if not in_table:
                continue
            m3 = TX_START.match(ln)
            if m3:
                rest = ln[m3.start(5):]
                a = AMT_MARK.search(rest)
                if not a:
                    # Pehle wala sys.exit hata diya - ab skip karega, Streamlit band nahi hoga
                    cur = None; continue
                label_part = rest[:a.start(1)].rstrip()
                cur = {"page": pno, "op": (m3.group(1), m3.group(2)), "val": (m3.group(3), m3.group(4)),
                       "first": label_part, "extra": [], "amount": D(a.group(1)),
                       "side": side_by_gap(len(a.group(2)), edges)}
                txs.append(cur); continue
            if cur is not None and ln.strip():
                cur["extra"].append(re.sub(r"\s+", " ", ln.strip()))
    if single_total is not None and tot_deb is None and tot_cre is None:
        sd = sum((t["amount"] for t in txs if t["side"] == "debit"), Decimal("0"))
        sc = sum((t["amount"] for t in txs if t["side"] == "credit"), Decimal("0"))
        if sd == single_total:
            tot_deb, tot_cre = sd, Decimal("0")
        elif sc == single_total:
            tot_deb, tot_cre = Decimal("0"), sc
    if old_bal is None:
        old_bal = Decimal("0")
    if new_bal is None:
        new_bal = old_bal - sum((t["amount"] for t in txs if t["side"] == "debit"), Decimal("0")) + sum((t["amount"] for t in txs if t["side"] == "credit"), Decimal("0"))
    return meta, txs, (old_bal, old_label), (new_bal, new_label), tot_deb, tot_cre, total_pages

def build_rows(txs, arrete):
    def to_date(ddmm, ref):
        if ref is None:
            return None
        d, m = int(ddmm[0]), int(ddmm[1])
        y = ref.year - 1 if (m > ref.month and ref.month < 6) else ref.year
        # Dec wali transaction pichle saal ki hoti ha
        if m == 12 and ref.month == 1:
            y = ref.year - 1
        try:
            return date(y, m, d)
        except:
            return ref
    rows = []
    for t in txs:
        first = re.sub(r"\s+", " ", t["first"]).strip()
        parts = re.split(r"\s{2,}", first, maxsplit=1)
        if len(parts) == 2:
            typ, lib = parts
        else:
            typ, _, lib = first.partition(" ")
        lib = re.sub(r"\s+", " ", lib).strip()
        deb = t["amount"] if t["side"] == "debit" else Decimal("0")
        cre = t["amount"] if t["side"] == "credit" else Decimal("0")
        rows.append({"d_op": to_date(t["op"], arrete), "d_val": to_date(t["val"], arrete),
                     "type": typ.strip(), "lib": lib, "det": " ".join(t["extra"]),
                     "deb": deb, "cre": cre, "page": t["page"]})
    return rows

def build_excel(meta, rows, old, new, tot_deb, tot_cre, out):
    old_bal, old_label = old; new_bal, new_label = new
    sum_deb = sum((r["deb"] for r in rows), Decimal("0"))
    sum_cre = sum((r["cre"] for r in rows), Decimal("0"))
    bal = old_bal; run = []
    for r in rows:
        bal = bal - r["deb"] + r["cre"]; run.append(bal)
    calc_new = old_bal - sum_deb + sum_cre
    checks = [
        ("Total débits: relevé = somme des lignes", tot_deb, sum_deb, tot_deb is not None and tot_deb == sum_deb),
        ("Total crédits: relevé = somme des lignes", tot_cre, sum_cre, tot_cre is not None and tot_cre == sum_cre),
        ("Nouveau solde: relevé = ancien solde - débits + crédits", new_bal, calc_new, new_bal is not None and new_bal == calc_new),
        ("Chaque opération a un seul montant (débit OU crédit)", len(rows),
         sum(1 for r in rows if (r["deb"] > 0) != (r["cre"] > 0)), all((r["deb"] > 0) != (r["cre"] > 0) for r in rows)),
        ("Solde après la dernière ligne = nouveau solde", new_bal, run[-1] if run else old_bal, bool(run) and run[-1] == new_bal),
    ]
    ok = sum(1 for c in checks if c[3]); rate = ok / len(checks) * 100 if checks else 0
    thin = Side(style="thin", color="BBBBBB"); border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfill = PatternFill("solid", fgColor="1F4E78"); hfont = Font(bold=True, color="FFFFFF")
    eur = '#,##0.00 "€";[Red]-#,##0.00 "€"'
    wb = Workbook(); ws = wb.active; ws.title = "Opérations"
    cols = ["N°", "Date opé.", "Date valeur", "Type", "Libellé", "Détails", "Débit (€)", "Crédit (€)", "Solde après (€)", "Page"]
    ws.append(cols)
    ws.append([None, None, None, None, old_label, None, None, None, float(old_bal), None])
    for i, (r, b) in enumerate(zip(rows, run), start=1):
        ws.append([i, r["d_op"], r["d_val"], r["type"], r["lib"], r["det"],
                   float(r["deb"]) if r["deb"] else None, float(r["cre"]) if r["cre"] else None, float(b), r["page"]])
    ws.append([None, None, None, None, "TOTAL des opérations", None, float(sum_deb), float(sum_cre), None, None])
    ws.append([None, None, None, None, new_label, None, None, None, float(new_bal), None])
    for c in ws[1]:
        c.fill, c.font, c.border = hfill, hfont, border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.border = border
        row[1].number_format = row[2].number_format = "DD/MM/YYYY"
        for k in (6, 7, 8): row[k].number_format = eur
        row[5].alignment = Alignment(wrap_text=True, vertical="top")
    for rr in (2, ws.max_row - 1, ws.max_row):
        for c in ws[rr]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
    for col, w in zip("ABCDEFGHIJ", (6, 12, 12, 11, 38, 60, 14, 14, 16, 7)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:J{ws.max_row - 2}"
    s = wb.create_sheet("Résumé")
    s.append(["Information", "Valeur"])
    info = [("Fichier", meta["Fichier"]), ("Titulaire", meta["Titulaire"]), ("Compte", meta["Type de compte"]),
            ("N° de compte", meta["N° de compte"]), ("IBAN", meta["IBAN"]), ("BIC", meta["BIC"]),
            ("Relevé n°", meta["Relevé n°"]), ("Date d'arrêté", meta["Date d'arrêté"]),
            (old_label, float(old_bal)), (new_label, float(new_bal)),
            ("Total débits (relevé)", float(tot_deb) if tot_deb is not None else None),
            ("Total crédits (relevé)", float(tot_cre) if tot_cre is not None else None),
            ("Nombre d'opérations", len(rows))]
    for k, v in info: s.append([k, v])
    s.append([]); s.append(["Contrôle", "Relevé", "Calculé", "Résultat"])
    cstart = s.max_row
    for name, a, b, passed in checks:
        s.append([name, float(a) if isinstance(a, Decimal) else a, float(b) if isinstance(b, Decimal) else b,
                  "OK ✔" if passed else "ERREUR ✘"])
    s.append([]); s.append(["Taux de correspondance", f"{rate:.0f} %", f"{ok}/{len(checks)} contrôles OK"])
    for c in s[1]: c.fill, c.font = hfill, hfont
    for c in s[cstart]: c.fill, c.font = hfill, hfont
    for r in range(2, s.max_row + 1):
        for c in s[r]:
            if c.value is not None: c.border = border
    s.column_dimensions["A"].width = 58
    for col in "BCD": s.column_dimensions[col].width = 30
    wb.save(out)
    return checks, rate, len(rows), sum_deb, sum_cre

# --- Yehi function app.py bulayega ---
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

        pages_to_process = total_pages if is_pro else min(3, total_pages)
        meta, txs, old, new, td, tc = parse_internal(pdf_path, pages_to_process)

        if meta["Date d'arrêté"] is None or not txs:
            return {"status": "error", "message": "Koi operation/date nahi mili - shayad ye is bank ka format nahi."}

        rows = build_rows(txs, meta["Date d'arrêté"])
        checks, rate, n, sum_deb, sum_cre = build_excel(meta, rows, old, new, td, tc, output_excel)

        # app.py ko purana format chahiye - wahi de rahe hain taake app.py na toote
        transactions = []
        for r in rows:
            transactions.append({
                "Date": r["d_op"].strftime("%d.%m.%Y") if r["d_op"] else "",
                "Value Date": r["d_val"].strftime("%d.%m.%Y") if r["d_val"] else "",
                "Description": f"{r['type']} {r['lib']} {r['det']}".strip(),
                "Amount": float(r["deb"] if r["deb"] > 0 else r["cre"]),
                "Type": "Debit" if r["deb"] > 0 else "Credit",
            })

        return {
            "status": "success",
            "message": "OK",
            "metadata": {
                "Bank": "Crédit Agricole (France)",
                "Account Number": meta.get("N° de compte", "N/A") or "N/A",
                "IBAN": meta.get("IBAN", "N/A"),
                "Currency": "EUR (€)",
                "Year": str(meta["Date d'arrêté"].year) if meta["Date d'arrêté"] else "2026",
                "Titulaire": meta.get("Titulaire", ""),
                "Releve No": meta.get("Relevé n°", ""),
            },
            "total_pages": total_pages,
            "processed_pages": pages_to_process,
            "locked_pages": total_pages - pages_to_process,
            "tx_count": n,
            "total_credit": round(float(sum_cre), 2),
            "total_debit": round(float(sum_deb), 2),
            "audit_rate": rate,
            "audit_checks": [{"name": c[0], "ok": c[3]} for c in checks],
            "transactions": transactions,
        }
    except Exception as e:
        return {"status": "error", "message": f"Unexpected: {str(e)}"}
