# app.py — Salamum | Crédit Agricole (France) -> Excel
# Streamlit + Multi-User | Parser: parser.py -> process_fab_upload()
import streamlit as st
import streamlit.components.v1 as components
import os

from parser import process_fab_upload

# ================= PAGE CONFIG =================
st.set_page_config(
    page_title="Salamum — Crédit Agricole PDF to Excel",
    page_icon="🏦",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ================= SESSION STATE (Multi-User safe) =================
# Har user ka apna session_state hota hai — ek ka result dusre ko nahi dikhega
if "result" not in st.session_state:
    st.session_state.result = None
if "file_name" not in st.session_state:
    st.session_state.file_name = None
if "is_pro" not in st.session_state:
    st.session_state.is_pro = False

# ================= PREMIUM BROWN + GOLD DESIGN =================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap');

* { font-family: 'Poppins', sans-serif !important; }

/* Streamlit default branding chhupao */
#MainMenu { visibility: hidden; }
footer { visibility: hidden; }
header { visibility: hidden; }
.stDeployButton { display: none; }
div[data-testid="stToolbar"] { visibility: hidden; }
div[data-testid="stDecoration"] { display: none; }
section[data-testid="stSidebar"] { display: none; }

.stApp { background: #FFF8F0; }

.announcement {
    background: #3E2723;
    color: #FFD98A;
    text-align: center;
    padding: 10px 14px;
    border-radius: 0 0 14px 14px;
    font-size: 13px;
    font-weight: 600;
    letter-spacing: 0.3px;
    margin: -60px -16px 0 -16px;
}
.announcement b { color: #FFFFFF; }

.topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 16px 4px 6px 4px;
}
.logo { font-size: 26px; font-weight: 800; color: #3E2723; }
.logo span { color: #C9A227; }
.topbar .badge {
    background: #FFF3D6;
    color: #8A6D00;
    border: 1px solid #F0D97A;
    padding: 5px 12px;
    border-radius: 20px;
    font-size: 12px;
    font-weight: 700;
}

.hero { text-align: center; padding: 14px 8px 6px 8px; }
.hero h1 { font-size: 28px; color: #3E2723; margin: 0; line-height: 1.25; }
.hero h1 span { color: #C9A227; }
.hero p { color: #6D5A52; font-size: 14px; margin: 10px 0 0 0; line-height: 1.6; }

.trustbar {
    display: flex;
    justify-content: center;
    gap: 8px;
    flex-wrap: wrap;
    margin: 14px 0 4px 0;
}
.trustbar span {
    background: white;
    border: 1px solid #F0E2C0;
    color: #3E2723;
    font-size: 12px;
    font-weight: 600;
    padding: 6px 12px;
    border-radius: 20px;
}

/* 440px fixed card — wahi purana Salamum flow */
.convert-card {
    width: 440px;
    max-width: 100%;
    margin: 18px auto 0 auto;
    background: white;
    border-radius: 20px;
    padding: 22px;
    box-shadow: 0 12px 40px rgba(62,39,35,0.12);
    border: 1px solid #F0E2C0;
}

.upload-box {
    border: 2px dashed #C9A227;
    border-radius: 14px;
    padding: 22px 14px;
    text-align: center;
    background: #FFFDF5;
}
.upload-box .icon { font-size: 34px; }
.upload-box h3 { margin: 8px 0 4px 0; color: #3E2723; font-size: 17px; }
.upload-box p { margin: 0; color: #8A7A72; font-size: 12.5px; }

.grid2 {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 12px;
    margin-top: 16px;
}
.mini-box {
    background: #FFF8F0;
    border: 1px solid #F0E2C0;
    border-radius: 12px;
    padding: 12px;
}
.mini-box small { color: #8A7A72; font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; }
.mini-box b { display: block; color: #3E2723; font-size: 15px; margin-top: 4px; word-break: break-word; }
.mini-box.debit b { color: #C62828; }
.mini-box.credit b { color: #2E7D32; }

.found-text {
    text-align: center;
    color: #2E7D32;
    font-weight: 700;
    font-size: 15px;
    margin: 10px 0 0 0;
}

.gopro-card {
    width: 440px;
    max-width: 100%;
    margin: 14px auto 0 auto;
    background: #3E2723;
    color: white;
    border-radius: 18px;
    padding: 20px;
    text-align: center;
}
.gopro-card h3 { margin: 0 0 6px 0; color: #FFD98A; font-size: 18px; }
.gopro-card p { margin: 0 0 14px 0; font-size: 13px; color: #F5E6C8; line-height: 1.6; }
.gopro-card .price { font-size: 26px; font-weight: 800; color: white; }
.gopro-card .price small { font-size: 13px; color: #FFD98A; }

.privacy {
    text-align: center;
    color: #8A7A72;
    font-size: 12px;
    margin-top: 16px;
    line-height: 1.6;
}

div.stButton > button {
    background: #3E2723 !important;
    color: white !important;
    border: none !important;
    border-radius: 12px !important;
    padding: 12px 20px !important;
    font-weight: 700 !important;
    width: 100% !important;
}
div.stButton > button:hover { background: #5D4037 !important; }

div.stDownloadButton > button {
    background: #C9A227 !important;
    color: #3E2723 !important;
    border: none !important;
    border-radius: 12px !important;
    padding: 12px 20px !important;
    font-weight: 800 !important;
    width: 100% !important;
}
</style>
""", unsafe_allow_html=True)

# ================= ANNOUNCEMENT + HEADER =================
st.markdown('<div class="announcement">🔒 100% PRIVATE — File convert ke baad server se <b>auto-delete</b> ho jati hai</div>', unsafe_allow_html=True)
st.markdown("""
<div class="topbar">
    <div class="logo">Salamum<span>.</span></div>
    <div class="badge">🇫🇷 Crédit Agricole</div>
</div>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero">
    <h1>Crédit Agricole Statement<br><span>Clean Excel me badlo</span></h1>
    <p>Messy bank PDF upload karo — Salamum usko saaf-suthri Excel me badal dega.<br>Dates, descriptions, debit / credit aur categories ke saath.</p>
</div>
<div class="trustbar">
    <span>✅ No Sign-up</span>
    <span>⚡ 10 sec me result</span>
    <span>🔒 Auto-Delete</span>
</div>
""", unsafe_allow_html=True)

# ================= CONVERTING.HTML (agar hai to use karo) =================
# Agar converting.html repo me hai to uska design dikhao, warna neeche wala Streamlit card chalega
CONVERTING_PATH = os.path.join(os.path.dirname(__file__), "converting.html")
has_converting_html = os.path.exists(CONVERTING_PATH)

# ================= UPLOAD AREA =================
st.markdown('<div class="convert-card">', unsafe_allow_html=True)
st.markdown("""
<div class="upload-box">
    <div class="icon">📄</div>
    <h3>Apna Crédit Agricole PDF yahan daalo</h3>
    <p>Digital PDF hi chalega — photo / scanned PDF nahi</p>
</div>
""", unsafe_allow_html=True)

uploaded = st.file_uploader(
    "PDF choose karo",
    type=["pdf"],
    label_visibility="collapsed",
    key="ca_uploader",
)

# Nayi file aayi to purana result clear karo (multi-user + multi-file safe)
if uploaded is not None and uploaded.name != st.session_state.file_name:
    st.session_state.result = None
    st.session_state.file_name = uploaded.name

if uploaded is not None:
    if st.button("🚀 Convert Karo", key="convert_btn", use_container_width=True):
        with st.spinner("⏳ Tumhara statement padha ja raha hai..."):
            # Multi-user: har user ki file alag UUID temp me jati hai, parser khud delete karta hai
            result = process_fab_upload(uploaded, is_pro=st.session_state.is_pro)
            st.session_state.result = result

        if result["status"] != "success":
            st.error(f"❌ {result['message']}")
        else:
            st.rerun()

# ================= RESULT — 2x2 GRID + DOWNLOAD =================
result = st.session_state.result

if result and result.get("status") == "success":
    meta = result.get("metadata", {})
    st.markdown(f'<p class="found-text">✅ {result["tx_count"]} transactions mil gayi!</p>', unsafe_allow_html=True)
    st.markdown(f"""
    <div class="grid2">
        <div class="mini-box"><small>Account</small><b>{meta.get('Account Number', 'N/A')}</b></div>
        <div class="mini-box"><small>Currency</small><b>{meta.get('Currency', 'EUR (€)')}</b></div>
        <div class="mini-box debit"><small>Total Débit</small><b>{result['total_debit']:,.2f} €</b></div>
        <div class="mini-box credit"><small>Total Crédit</small><b>{result['total_credit']:,.2f} €</b></div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    st.download_button(
        "📥 Excel Download Karo",
        data=result["excel_bytes"],
        file_name="credit-agricole-salamum.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_excel",
        use_container_width=True,
    )

    # Transactions preview — Streamlit table
    with st.expander(f"👀 Transactions dekho ({result['tx_count']})", expanded=False):
        txs = result.get("transactions", [])
        # Table ke liye saaf format
        preview = []
        for t in txs:
            preview.append({
                "Date": t["Date"],
                "Description": t["Description"][:70],
                "Débit": t["Amount"] if t["Type"] == "Debit" else 0,
                "Crédit": t["Amount"] if t["Type"] == "Credit" else 0,
            })
        st.dataframe(preview, use_container_width=True, hide_index=True)

    # FREE PLAN: sirf pehle 3 pages — baaki lock hai
    if not st.session_state.is_pro and result.get("locked_pages", 0) > 0:
        st.markdown(f"""
        <div class="gopro-card">
            <h3>⭐ Go Pro — Poora Statement Chahiye?</h3>
            <p>Tumhare PDF me <b>{result['total_pages']} pages</b> hain.<br>
            Free plan me sirf pehle <b>{result['processed_pages']} pages</b> convert hue.<br>
            Baaki <b>{result['locked_pages']} pages</b> Pro me unlock honge.</p>
            <div class="price">€4.99 <small>/ month</small></div>
            <br>
        </div>
        """, unsafe_allow_html=True)
        if st.button("⭐ Go Pro Unlock Karo", key="gopro_btn", use_container_width=True):
            # Yahan apna Stripe / LemonSqueezy / Gumroad link daal dena
            st.info("Pro checkout jald aa raha hai — abhi ke liye free plan use karo. (Yahan apna payment link lagana hai)")

st.markdown('</div>', unsafe_allow_html=True)

# ================= FOOTER =================
st.markdown("""
<div class="privacy">
    🔒 <b>Privacy Guarantee:</b> Tumhari file convert ke baad server se <b>100% auto-delete</b> ho jati hai.<br>
    Hum tumhara bank data store nahi karte.<br><br>
    <b>Salamum</b> — Bank Statements, Clean Excel me.<br>
    Sirf Crédit Agricole (France) supported hai.
</div>
""", unsafe_allow_html=True)

# ================= CONVERTING.HTML PREVIEW (optional) =================
# Agar tu converting.html ka alag design dekhna chahta hai to usko alag page pe rakhna,
# is app.py me main flow upar wala hi chalega taake upload + parser kabhi na toote.
