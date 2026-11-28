
import os
import json
import uuid
import base64
import streamlit as st
import streamlit.components.v1 as components
from parser import process_fab_pdf

# --- PAGE CONFIG ---
st.set_page_config(
    page_title="Salamum | FAB Statement to Excel",
    page_icon="📊",
    layout="centered",
)

os.makedirs("temp_files", exist_ok=True)

IS_PRO = False  # Pro logic baad mein yahan se control hoga


# --- HTML (converting.html) KO MESSAGE BHEJNA ---
def send_to_html(msg_type: str, payload: dict):
    """Har ancestor window ko message bhejta hai (Streamlit Cloud extra iframe layer ki wajah se)."""
    data = json.dumps({"type": msg_type, "payload": payload}, ensure_ascii=False)
    data = data.replace("</", "<\\/")
    components.html(
        f"""
        <script>
        (function() {{
          const data = {data};
          let w = window;
          for (let i = 0; i < 6; i++) {{
            try {{
              if (w.parent && w.parent !== w) {{
                w = w.parent;
                w.postMessage(data, "*");
              }} else {{
                break;
              }}
            }} catch (e) {{
              break;
            }}
          }}
        }})();
        </script>
        """,
        height=0,
    )


# --- INSTANT UPLOAD ANIMATION HOOK ---
# File select/drop hote hi (Streamlit ke upload khatam hone ka intezar kiye baghair)
# HTML ko animation start karne ka message bhej deta hai.
def install_upload_hook():
    components.html(
        """
        <script>
        (function() {
          let pd, pw;
          try { pw = window.parent; pd = pw.document; } catch (e) { return; }

          function broadcast(msg) {
            let w = window;
            for (let i = 0; i < 6; i++) {
              try {
                if (w.parent && w.parent !== w) {
                  w = w.parent;
                  w.postMessage(msg, "*");
                } else { break; }
              } catch (e) { break; }
            }
          }

          function announce(name) {
            if (!name || !/\\.pdf$/i.test(name)) return;
            broadcast({
              type: "SALAMUM_SHOW_ANIMATION",
              payload: { filename: name, phase: "upload" }
            });
          }

          // Purane handlers hata do (rerun / remount par duplicate na hon)
          if (pw.__salamumHandlers) {
            try {
              pd.removeEventListener("change", pw.__salamumHandlers.change, true);
              pd.removeEventListener("drop", pw.__salamumHandlers.drop, true);
            } catch (e) {}
          }

          const onChange = function(e) {
            const t = e.target;
            if (t && t.type === "file" && t.files && t.files[0]) announce(t.files[0].name);
          };
          const onDrop = function(e) {
            const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
            if (f) announce(f.name);
          };

          pd.addEventListener("change", onChange, true);
          pd.addEventListener("drop", onDrop, true);
          pw.__salamumHandlers = { change: onChange, drop: onDrop };
        })();
        </script>
        """,
        height=0,
    )


# --- CSS: PREMIUM DROPBOX + BRANDING HIDE ---
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap');

:root{
  --ink:#231812;
  --gold:#C9A86A;
  --gold-soft:#D4B483;
  --muted:#8a7a6e;
}

html, body, .stApp, button, input{
  font-family:'Poppins', sans-serif !important;
}
.stApp{ background:transparent !important; color:var(--ink); }

/* Streamlit branding hide */
#MainMenu, footer, header,
[data-testid="stToolbar"],
[data-testid="stDecoration"],
[data-testid="stStatusWidget"],
[data-testid="stViewerBadge"],
[class*="viewerBadge"],
.stDeployButton{
  display:none !important;
}

.block-container{
  max-width:100% !important;
  min-height:100vh !important;
  padding:0 !important;
  margin:0 !important;
  display:flex !important;
  align-items:center !important;
  justify-content:center !important;
}

[data-testid="stVerticalBlock"],
[data-testid="stElementContainer"],
[data-testid="stFileUploader"]{
  margin:0 !important;
  padding:0 !important;
  width:100% !important;
}
[data-testid="stFileUploader"] > label{ display:none !important; }

/* ===== PREMIUM DROPZONE ===== */
[data-testid="stFileUploaderDropzone"]{
  background:transparent !important;
  border:none !important;
  padding:14px 12px !important;
  min-height:220px !important;
  width:100% !important;
  display:flex !important;
  flex-direction:column !important;
  align-items:center !important;
  justify-content:center !important;
  gap:14px !important;
  text-align:center !important;
  box-sizing:border-box !important;
}

[data-testid="stFileUploaderDropzoneInstructions"] > *{ display:none !important; }
[data-testid="stFileUploaderDropzoneInstructions"]{
  width:100% !important;
  display:flex !important;
  flex-direction:column !important;
  align-items:center !important;
  justify-content:center !important;
  text-align:center !important;
  gap:12px !important;
  margin:0 auto !important;
}

/* Icon: dark rounded tile + gold ring + upload arrow */
[data-testid="stFileUploaderDropzoneInstructions"]::before{
  content:"";
  display:block;
  width:64px;
  height:64px;
  margin:0 auto;
  background-color:var(--ink);
  background-image:url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='30' height='30' viewBox='0 0 24 24' fill='none' stroke='%23D4B483' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'><path d='M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z'/><polyline points='14 2 14 8 20 8'/><line x1='12' y1='18' x2='12' y2='12'/><polyline points='9 14.5 12 11.5 15 14.5'/></svg>");
  background-repeat:no-repeat;
  background-position:center;
  border-radius:20px;
  box-shadow:0 0 0 5px rgba(201,168,106,.18), 0 12px 26px rgba(35,24,18,.22);
}

/* Title + subtitle */
[data-testid="stFileUploaderDropzoneInstructions"]::after{
  content:"Drop your FAB statement here\\A PDF only  •  or click below to browse";
  display:block;
  width:100%;
  text-align:center;
  white-space:pre-line;
  font-size:12.5px;
  color:var(--muted);
  line-height:1.7;
  font-weight:400;
  letter-spacing:.2px;
}

/* Gold gradient button */
[data-testid="stFileUploaderDropzone"] button{
  background:linear-gradient(135deg, #2c1e16, #231812) !important;
  color:#fff !important;
  border:1px solid rgba(201,168,106,.55) !important;
  border-radius:100px !important;
  padding:0 !important;
  width:100%;
  max-width:240px;
  height:44px;
  margin:0 auto !important;
  display:flex !important;
  align-items:center !important;
  justify-content:center !important;
  font-size:0 !important;
  position:relative;
  box-shadow:0 10px 22px rgba(35,24,18,.22);
  transition:transform .2s ease, box-shadow .2s ease, background .2s ease;
}
[data-testid="stFileUploaderDropzone"] button *{ display:none !important; }
[data-testid="stFileUploaderDropzone"] button::after{
  content:"Select PDF";
  font-size:13.5px;
  font-weight:600;
  color:var(--gold-soft);
  letter-spacing:.4px;
  text-align:center;
}
[data-testid="stFileUploaderDropzone"] button:hover{
  background:linear-gradient(135deg, #D4B483, #C9A86A) !important;
  border-color:transparent !important;
  transform:translateY(-1px);
  box-shadow:0 14px 28px rgba(201,168,106,.38);
}
[data-testid="stFileUploaderDropzone"] button:hover::after{
  color:#231812;
}

/* Default file list + spinner hide: animation/result HTML card mein chalta hai */
[data-testid="stFileUploaderFile"],
[data-testid="stSpinner"]{
  display:none !important;
}
</style>
""",
    unsafe_allow_html=True,
)

# Hook har run par install (handlers duplicate nahi hote)
install_upload_hook()

# --- UPLOAD ---
uploaded_pdf = st.file_uploader(
    "Choose a FAB PDF file",
    type=["pdf"],
    label_visibility="collapsed",
)

# --- FILE AAYI -> CONVERT ANIMATION -> PROCESS -> JSON ---
if uploaded_pdf is not None:
    send_to_html("SALAMUM_SHOW_ANIMATION", {"filename": uploaded_pdf.name, "phase": "convert"})

    file_id = str(uuid.uuid4())[:8]
    temp_pdf = os.path.join("temp_files", f"{file_id}_{uploaded_pdf.name}")
    out_xlsx = os.path.join("temp_files", f"FAB_Clean_{file_id}.xlsx")

    with open(temp_pdf, "wb") as f:
        f.write(uploaded_pdf.getbuffer())

    result = process_fab_pdf(temp_pdf, out_xlsx, is_pro=IS_PRO)

    # Privacy: uploaded PDF foran delete
    if os.path.exists(temp_pdf):
        os.remove(temp_pdf)

    if result["status"] == "error":
        if os.path.exists(out_xlsx):
            os.remove(out_xlsx)
        send_to_html(
            "SALAMUM_RESULT",
            {"status": "error", "message": str(result.get("message", "Could not process PDF."))},
        )
    else:
        excel_b64 = ""
        if os.path.exists(out_xlsx):
            with open(out_xlsx, "rb") as f_excel:
                excel_b64 = base64.b64encode(f_excel.read()).decode("utf-8")
            os.remove(out_xlsx)

        meta = result.get("metadata", {})
        account_no = str(meta.get("Account Number", "N/A"))
        locked_pages = int(result.get("locked_pages", 0))

        send_to_html(
            "SALAMUM_RESULT",
            {
                "status": "ok",
                "filename": f"FAB_Audit_{account_no}.xlsx",
                "excel_base64": excel_b64,
                "account_no": account_no,
                "currency": str(meta.get("Currency", "AED")),
                "processed_pages": int(result.get("processed_pages", 0)),
                "total_pages": int(result.get("total_pages", 0)),
                "tx_count": int(result.get("tx_count", 0)),
                "total_credit": float(result.get("total_credit", 0.0)),
                "total_debit": float(result.get("total_debit", 0.0)),
                "locked_pages": locked_pages,
                "show_pro_button": (not IS_PRO) and locked_pages > 0,
            },
        )
