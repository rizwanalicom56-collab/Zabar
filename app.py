# app.py - Salamum SaaS - V5 FINAL - NO AI - ONLY PYTHON PARSER
# Frontend = HTML -> Firebase -> Streamlit Backend
# AI nikal diya - Sirf Parser hi chalega

import base64
import json
import os
import time
import uuid
import requests
import streamlit as st
from parser import process_fab_pdf

st.set_page_config(page_title="Salamum Backend - ON", layout="centered")
st.title("🤖 Salamum SaaS - Backend ON Ha")
st.write("Frontend = HTML, Bridge = Firebase, Engine = Sirf Python Parser - No AI")

# --- 1. SECRETS ---
FIREBASE_URL = st.secrets["FIREBASE_URL"]

TEMP_DIR = "temp_files"
os.makedirs(TEMP_DIR, exist_ok=True)

# --- 2. FIREBASE ---
def read_firebase(path):
    try:
        base = FIREBASE_URL.rstrip("/")
        r = requests.get(f"{base}/{path}.json", timeout=15)
        if r.status_code != 200:
            st.warning(f"Firebase Status: {r.status_code} - URL check karo: {base}")
            return None
        txt = r.text.strip()
        if txt == "" or txt == "null":
            return None
        return json.loads(txt)
    except Exception as e:
        st.error(f"Firebase Read Error: {e}")
        return None

def write_firebase(path, data):
    try:
        base = FIREBASE_URL.rstrip("/")
        r = requests.put(f"{base}/{path}.json", json=data, timeout=20)
        if r.status_code != 200:
            st.error(f"Firebase Write Fail: {r.status_code} - {r.text[:200]}")
            return False
        return True
    except Exception as e:
        st.error(f"Firebase Write Error: {e}")
        return False

# --- 3. MAIN LOOP - SIRF PARSER ---
st.write("🔔 Firebase ko sun raha hun... Har 2 sec baad check karunga")

command = read_firebase("commands")
st.write(f"Current commands: {command}")

if isinstance(command, dict) and command.get("status") == "new":
    cmd_type = command.get("type")
    st.success(f"Kaam aa gaya! Type: {cmd_type}")

    if cmd_type == "pdf_convert":
        filename = command.get("filename", "statement.pdf")
        pdf_b64 = command.get("pdf_base64", "")
        is_pro = command.get("is_pro", False)
        st.write(f"📄 PDF aayi: {filename} | Pro: {is_pro}")

        file_id = str(uuid.uuid4())[:8]
        safe_name = os.path.basename(filename)
        temp_pdf = os.path.join(TEMP_DIR, f"{file_id}_{safe_name}")
        out_xlsx = os.path.join(TEMP_DIR, f"CA_Clean_{file_id}.xlsx")

        try:
            with open(temp_pdf, "wb") as f:
                f.write(base64.b64decode(pdf_b64))

            st.write("🐍 Parser chal raha ha... AI nahi ha, sirf Python!")
            result = process_fab_pdf(temp_pdf, out_xlsx, is_pro=is_pro)
            st.write(f"Parser Result: {result.get('status')} - {result.get('message','')} - Tx: {result.get('tx_count', 0)} - Audit: {result.get('audit_rate', 0)}%")

            if result.get("status") == "error":
                # AI ko nahi bulana, seedha error bhej do - user ko sach batao
                st.error(f"Parser fail: {result.get('message')}")
                write_firebase("results", {
                    "status": "error",
                    "message": f"Parser ne ye PDF nahi parha: {result.get('message')} | Ye design alag ha ya scanned PDF ha. Naya Crédit Agricole wala PDF try karo.",
                    "used_groq": False,
                    "used_ai": False
                })
            else:
                st.success(f"✅ Parser kamyab! Tx: {result.get('tx_count')} - Audit: {result.get('audit_rate')}%")
                excel_b64 = ""
                if os.path.exists(out_xlsx):
                    with open(out_xlsx, "rb") as fe:
                        excel_b64 = base64.b64encode(fe.read()).decode("utf-8")
                meta = result.get("metadata", {})
                write_firebase("results", {
                    "status": "ok",
                    "filename": f"Credit_Agricole_Audit_{meta.get('Account Number','N/A')}.xlsx",
                    "excel_base64": excel_b64,
                    "account_no": str(meta.get("Account Number", "N/A")),
                    "currency": str(meta.get("Currency", "EUR (€)")),
                    "processed_pages": int(result.get("processed_pages", 0)),
                    "total_pages": int(result.get("total_pages", 0)),
                    "tx_count": int(result.get("tx_count", 0)),
                    "total_credit": float(result.get("total_credit", 0.0)),
                    "total_debit": float(result.get("total_debit", 0.0)),
                    "locked_pages": int(result.get("locked_pages", 0)),
                    "show_pro_button": (not is_pro) and int(result.get("locked_pages", 0)) > 0,
                    "used_groq": False,
                    "used_ai": False,
                    "audit_rate": result.get("audit_rate", 100),
                    "audit_checks": result.get("audit_checks", []),
                    "parser_note": "Sirf Python Parser se hua - No AI"
                })

            write_firebase("commands", {"status": "done"})

        except Exception as e:
            write_firebase("results", {"status": "error", "message": f"Unexpected: {str(e)}", "used_ai": False})
            write_firebase("commands", {"status": "done"})
        finally:
            for p in (temp_pdf, out_xlsx):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except:
                        pass

    elif cmd_type == "chat":
        # Chat bhi ab AI ke baghair - simple jawab
        user_msg = command.get("message", "")
        st.write(f"💬 Chat aaya: {user_msg}")
        low = user_msg.lower()
        if "price" in low or "prix" in low or "kitne" in low or "paise" in low:
            reply = "Salamum ka price: Free = 3 pages tak, Pro = 9€ per statement, Unlimited = 59€. Pehle 3 pages free try karo bhai!"
        elif "bank" in low or "banque" in low:
            reply = "Abhi sirf Crédit Agricole (France) ka RELEVE DE COMPTES EN EUROS wala design support hota ha. Doosra bank bhejoge to parser mana kar dega."
        elif "salam" in low or "hello" in low or "bonjour" in low:
            reply = "Walaikum Salam bhai! PDF bhejo, main Excel bana dunga. Sirf Crédit Agricole wala!"
        else:
            reply = "Bhai main Salamum Bot hun - PDF to Excel wala. Apna Crédit Agricole ka PDF upload karo, main 10 sec me Excel bana dunga. AI nahi hun, Python Parser hun!"
        write_firebase("results", {"status": "done", "reply": reply, "type": "chat"})
        write_firebase("commands", {"status": "done"})

    else:
        st.warning(f"Pata nahi ye kis type ka kaam ha: {cmd_type}")
        write_firebase("commands", {"status": "done"})

else:
    st.info("Koi naya kaam nahi, wait kar raha hun...")

time.sleep(2)
st.rerun()
