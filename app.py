# app.py - Salamum SaaS - UPDATED V3 FINAL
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

# --- 1. SECRETS ---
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
    return k.strip()

# --- 2. FIREBASE - FIXED VERSION ---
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

# --- 3. GROQ FALLBACK - FIXED VERSION ---
def groq_fallback(pdf_text_sample, filename):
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
        "model": "llama-3.3-70b-versatile",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.1,
    }
    try:
        r = requests.post(url, headers=headers, json=payload, timeout=30)
        data = r.json()
        if "error" in data:
            return {"error": f"Groq Error {r.status_code}: {data['error'].get('message','')}"}
        if "choices" not in data:
            return {"error": f"Groq ne choices nahi diya. Full jawab: {str(data)[:500]}"}
        txt = data["choices"][0]["message"]["content"]
        txt = txt.replace("```json", "").replace("```", "").strip()
        return json.loads(txt)
    except Exception as e:
        return {"error": str(e)}

def make_excel_from_groq(groq_data, out_xlsx):
    from openpyxl import Workbook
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

# --- 4. MAIN LOOP ---
st.write("🔔 Firebase ko sun raha hun... Har 2 sec baad check karunga")

command = read_firebase("commands")
st.write(f"Current commands: {command}")

if isinstance(command, dict) and command.get("status") == "new":
    cmd_type = command.get("type")
    st.success(f"Kaam aa gaya! Type: {cmd_type}")

    # --- TYPE 1: PDF CONVERT ---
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

            # MAIN: Python Parser
            st.write("🐍 Step 1: Python Parser try kar raha hun...")
            result = process_fab_pdf(temp_pdf, out_xlsx, is_pro=is_pro)
            st.write(f"Python Result: {result.get('status')} - {result.get('message','')}")

            if result.get("status") == "error":
                # FALLBACK: Groq
                st.warning(f"Python Parser fail: {result.get('message')} - Ab Groq ko bula raha hun...")
                try:
                    from pypdf import PdfReader
                    reader = PdfReader(temp_pdf)
                    sample = ""
                    for p in reader.pages[:3]:
                        sample += (p.extract_text() or "") + "\n"
                except Exception as e:
                    sample = f"PDF text nahi mila: {e}"
                groq_data = groq_fallback(sample, filename)
                if "error" in groq_data:
                    write_firebase("results", {"status": "error", "message": f"Python fail: {result.get('message')} | Groq fail: {groq_data['error']}", "used_groq": True})
                else:
                    td, tc = make_excel_from_groq(groq_data, out_xlsx)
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
                        "audit_rate": 0,
                        "parser_note": "Python fail hua tha, Groq ne bachaya"
                    })
            else:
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
                    "audit_rate": result.get("audit_rate", 100),
                    "parser_note": "Python Parser se hua"
                })

            write_firebase("commands", {"status": "done"})

        except Exception as e:
            write_firebase("results", {"status": "error", "message": f"Unexpected: {str(e)}"})
            write_firebase("commands", {"status": "done"})
        finally:
            for p in (temp_pdf, out_xlsx):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except:
                        pass

    # --- TYPE 2: CHAT ---
    elif cmd_type == "chat":
        user_msg = command.get("message", "")
        st.write(f"💬 Chat aaya: {user_msg}")
        url = "https://api.groq.com/openai/v1/chat/completions"
        headers = {"Authorization": f"Bearer {get_groq_key()}", "Content-Type": "application/json"}
        payload = {
            "model": "llama-3.3-70b-versatile",
            "messages": [
                {"role": "system", "content": "You are Salamum Bot, helpful assistant for bank statement to Excel conversion. Reply in simple English + Roman Urdu mix, short."},
                {"role": "user", "content": user_msg}
            ]
        }
        try:
            r = requests.post(url, headers=headers, json=payload, timeout=20)
            data = r.json()
            if "choices" in data:
                reply = data["choices"][0]["message"]["content"]
            else:
                reply = f"Groq Error: {data.get('error',{}).get('message','Unknown')} - Key check karo"
        except Exception as e:
            reply = f"Sorry bhai, thoda issue ha: {e}"
        write_firebase("results", {"status": "done", "reply": reply, "type": "chat"})
        write_firebase("commands", {"status": "done"})

    else:
        st.warning(f"Pata nahi ye kis type ka kaam ha: {cmd_type}")
        write_firebase("commands", {"status": "done"})

else:
    st.info("Koi naya kaam nahi, wait kar raha hun...")

time.sleep(2)
st.rerun()
