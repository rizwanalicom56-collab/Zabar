# app.py - Salamum SaaS - UPDATED V2
# No Iframe - Firebase Bridge - Main Python Parser + Groq Fallback
# Frontend = HTML (Cloudflare) -> Firebase (JSON) -> Streamlit Backend

import base64
import json
import os
import time
import uuid
import requests
import streamlit as st
from parser import process_fab_pdf

st.set_page_config(page_title="Salamum Bot Backend - ON", layout="centered")
st.title("🤖 Salamum SaaS - Backend ON Ha")
st.write("Frontend = HTML, Bridge = Firebase, Main = Python Parser, Fallback = Groq")

# --- 1. SECRETS - Keys yahan mat likhna, Streamlit Secrets me dalna ---
FIREBASE_URL = st.secrets["FIREBASE_URL"]
# Jese: https://salamum-bot-default-rtdb.firebaseio.com
GROQ_KEYS = [
    st.secrets["GROQ_KEY_1"],
    st.secrets["GROQ_KEY_2"],
    st.secrets["GROQ_KEY_3"],
]

TEMP_DIR = "temp_files"
os.makedirs(TEMP_DIR, exist_ok=True)

if "groq_index" not in st.session_state:
    st.session_state.groq_index = 0

def get_groq_key():
    # Rotation - ek thake to dusri
    k = GROQ_KEYS[st.session_state.groq_index % len(GROQ_KEYS)]
    st.session_state.groq_index += 1
    return k

def read_firebase(path):
    try:
        r = requests.get(f"{FIREBASE_URL}/{path}.json", timeout=15)
        return r.json()
    except Exception as e:
        st.error(f"Firebase Read Error: {e}")
        return None

def write_firebase(path, data):
    try:
        requests.put(f"{FIREBASE_URL}/{path}.json", json=data, timeout=20)
        return True
    except Exception as e:
        st.error(f"Firebase Write Error: {e}")
        return False

def groq_fallback(pdf_text_sample, filename):
    # Jab Python Parser fail ho jaye to Groq bachaega
    # Groq ko statement ka sample de ke JSON mangenge
    url = "https://api.groq.com/openai/v1/chat/completions"
    headers = {"Authorization": f"Bearer {get_groq_key()}", "Content-Type": "application/json"}
    prompt = f"""
    You are a bank statement parser. Extract transactions from this French Crédit Agricole statement sample.
    Return ONLY valid JSON like: {{"transactions": [{{"Date": "12.01.2026", "Description": "...", "Amount": 123.45, "Type": "Debit"}}], "account_no": "...", "currency": "EUR"}}
    Sample text (first 6000 chars):
    {pdf_text_sample[:6000]}
    Filename: {filename}
    """
    payload = {
        "model": "llama-3.1-8b-instant",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.1,
    }
    try:
        r = requests.post(url, headers=headers, json=payload, timeout=30)
        txt = r.json()["choices"][0]["message"]["content"]
        # Groq kabhi kabhi ```json likh deta ha, usko saaf karo
        txt = txt.replace("```json", "").replace("```", "").strip()
        return json.loads(txt)
    except Exception as e:
        return {"error": str(e)}

def make_excel_from_groq(groq_data, out_xlsx):
    # Groq ke JSON se Excel banao - Python wala hi Excel banayega
    # Taake design same rahe
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "Opérations"
    ws.append(["Date", "Value Date", "Description", "Debit", "Credit", "Category"])
    total_debit = 0.0
    total_credit = 0.0
    for t in groq_data.get("transactions", []):
        amt = float(t.get("Amount", 0))
        typ = t.get("Type", "Debit")
        debit = amt if typ == "Debit" else 0.0
        credit = amt if typ == "Credit" else 0.0
        total_debit += debit
        total_credit += credit
        ws.append([t.get("Date", ""), t.get("Date", ""), t.get("Description", ""), debit, credit, "Autres Opérations"])
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 55
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 28
    wb.save(out_xlsx)
    return total_debit, total_credit

# --- 2. MAIN LOOP - Firebase Sunne Wala ---
st.write("🔔 Firebase ko sun raha hun... Har 2 sec baad check karunga")

command = read_firebase("commands")

# FIX: Agar commands string ha to ignore karo, dict hi chahiye
if isinstance(command, dict) and command.get("status") == "new":
    cmd_type = command.get("type")
    st.success(f"Kaam aa gaya! Type: {cmd_type}")

    # --- TYPE 1: PDF CONVERT - SaaS Wala Main Kaam ---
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
            # 1. PDF ko Firebase se nikal ke temp me likho
            with open(temp_pdf, "wb") as f:
                f.write(base64.b64decode(pdf_b64))

            # 2. MAIN: Tera Python Parser try karega
            st.write("🐍 Step 1: Python Parser try kar raha hun...")
            result = process_fab_pdf(temp_pdf, out_xlsx, is_pro=is_pro)

            used_groq = False
            if result.get("status") == "error":
                # 3. FALLBACK: Groq ko bulao
                st.warning(f"Python Parser fail: {result.get('message')} - Ab Groq ko bula raha hun...")
                used_groq = True
                # PDF ka text nikal ke Groq ko do
                try:
                    from pypdf import PdfReader
                    reader = PdfReader(temp_pdf)
                    sample = ""
                    for p in reader.pages[:3]:
                        sample += (p.extract_text() or "") + "\n"
                except:
                    sample = ""
                groq_data = groq_fallback(sample, filename)
                if "error" in groq_data:
                    write_firebase("results", {"status": "error", "message": f"Python + Groq dono fail: {groq_data['error']}", "used_groq": True})
                else:
                    td, tc = make_excel_from_groq(groq_data, out_xlsx)
                    # Excel ko base64 me kar ke Firebase me bhejo
                    with open(out_xlsx, "rb") as fe:
                        excel_b64 = base64.b64encode(fe.read()).decode("utf-8")
                    write_firebase("results", {
                        "status": "ok",
                        "filename": f"Credit_Agricole_Audit_{groq_data.get('account_no','N/A')}.xlsx",
                        "excel_base64": excel_b64,
                        "account_no": str(groq_data.get("account_no", "N/A")),
                        "currency": "EUR (€)",
                        "processed_pages": 3,
                        "total_pages": 3,
                        "tx_count": len(groq_data.get("transactions", [])),
                        "total_credit": round(tc, 2),
                        "total_debit": round(td, 2),
                        "locked_pages": 0,
                        "show_pro_button": False,
                        "used_groq": True,
                        "parser_note": "Python fail hua tha, Groq ne bachaya"
                    })
            else:
                # Python Parser kamyab ho gaya
                st.success(f"✅ Python Parser kamyab! Tx: {result.get('tx_count')}")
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
                    "parser_note": "Python Parser se hua"
                })

            # Command ko done karo taake dobara na chale
            write_firebase("commands", {"status": "done"})

        except Exception as e:
            write_firebase("results", {"status": "error", "message": f"Unexpected: {str(e)}"})
            write_firebase("commands", {"status": "done"})
        finally:
            # File auto-delete - Privacy guarantee
            for p in (temp_pdf, out_xlsx):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except:
                        pass

    # --- TYPE 2: CHAT - Bot wala ---
    elif cmd_type == "chat":
        user_msg = command.get("message", "")
        st.write(f"💬 Chat aaya: {user_msg}")
        # Groq se chat ka jawab
        url = "https://api.groq.com/openai/v1/chat/completions"
        headers = {"Authorization": f"Bearer {get_groq_key()}", "Content-Type": "application/json"}
        payload = {
            "model": "llama-3.1-8b-instant",
            "messages": [
                {"role": "system", "content": "You are Salamum Bot, helpful assistant for bank statement to Excel conversion. Reply in simple English + Roman Urdu mix, short."},
                {"role": "user", "content": user_msg}
            ]
        }
        try:
            r = requests.post(url, headers=headers, json=payload, timeout=20)
            reply = r.json()["choices"][0]["message"]["content"]
        except Exception as e:
            reply = f"Sorry bhai, thoda issue ha: {e}"
        write_firebase("results", {"status": "done", "reply": reply, "type": "chat"})
        write_firebase("commands", {"status": "done"})

    else:
        st.warning(f"Pata nahi ye kis type ka kaam ha: {cmd_type}")
        write_firebase("commands", {"status": "done"})

else:
    st.info(f"Current commands: {command} - Koi naya kaam nahi, wait kar raha hun...")

# No Wait System - Har 2 sec baad check
time.sleep(2)
st.rerun()
