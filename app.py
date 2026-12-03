import base64
import json
import os
import uuid
import streamlit as st
import streamlit.components.v1 as components
from parser import process_fab_pdf

st.set_page_config(
    page_title="Salamum | Crédit Agricole Statement to Excel",
    page_icon="📊",
    layout="centered",
)

TEMP_DIR = "temp_files"
os.makedirs(TEMP_DIR, exist_ok=True)

IS_PRO = False


def send_to_html(msg_type: str, payload: dict):
    """Sends a JSON payload up to ancestor frames hosting the Streamlit embed."""
    data = json.dumps({"type": msg_type, "payload": payload}, ensure_ascii=False).replace("</", "<\\/")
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


def install_upload_hook():
    """Notifies the parent page immediately when a PDF file is chosen or dropped."""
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
                } else {
                  break;
                }
              } catch (e) {
                break;
              }
            }
          }

          function announce(name) {
            if (!name || !/\\.pdf$/i.test(name)) return;
            broadcast({
              type: "SALAMUM_SHOW_ANIMATION",
              payload: { filename: name, phase: "upload" }
            });
          }

          if (pw.__salamumHandlers) {
            try {
              pd.removeEventListener("change", pw.__salamumHandlers.change, true);
              pd.removeEventListener("drop", pw.__salamumHandlers.drop, true);
            } catch (e) {}
          }

          const onChange = function(e) {
            const t = e.target;
            if (t && t.type === "file" && t.files && t.files[0]) {
              announce(t.files[0].name);
            }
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
  gap:10px !important;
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
  gap:6px !important;
  margin:0 auto !important;
}

[data-testid="stFileUploaderDropzoneInstructions"]::before{
  content:"";
  display:block;
  width:50px;
  height:50px;
  margin:0 auto;
  background-color:var(--ink);
  background-image:url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='24' height='24' viewBox='0 0 24 24' fill='none' stroke='%23FFFFFF' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'><path d='M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z'/><polyline points='14 2 14 8 20 8'/><line x1='16' y1='13' x2='8' y2='13'/><line x1='16' y1='17' x2='8' y2='17'/></svg>");
  background-repeat:no-repeat;
  background-position:center;
  border-radius:14px;
}

[data-testid="stFileUploaderDropzoneInstructions"]::after{
  content:"Drop your Crédit Agricole PDF here\\A or click to select from your device";
  display:block;
  width:100%;
  text-align:center;
  white-space:pre-line;
  font-size:13px;
  color:#8a7a6e;
  line-height:1.5;
  font-weight:400;
}

[data-testid="stFileUploaderDropzone"] button{
  background:var(--ink) !important;
  color:#fff !important;
  border:none !important;
  border-radius:100px !important;
  padding:0 !important;
  width:100%;
  max-width:240px;
  height:42px;
  margin:0 auto !important;
  display:flex !important;
  align-items:center !important;
  justify-content:center !important;
  font-size:0 !important;
  position:relative;
  transition:.25s;
}
[data-testid="stFileUploaderDropzone"] button *{ display:none !important; }
[data-testid="stFileUploaderDropzone"] button::after{
  content:"Select PDF";
  font-size:13.5px;
  font-weight:600;
  color:#fff;
  letter-spacing:.2px;
  text-align:center;
}
[data-testid="stFileUploaderDropzone"] button:hover{
  background:#3a2a20 !important;
}

[data-testid="stFileUploaderFile"],
[data-testid="stSpinner"]{
  display:none !important;
}
</style>
""",
    unsafe_allow_html=True,
)

install_upload_hook()

uploaded_pdf = st.file_uploader(
    "Choose a Crédit Agricole PDF file",
    type=["pdf"],
    label_visibility="collapsed",
)

if uploaded_pdf is not None:
    send_to_html("SALAMUM_SHOW_ANIMATION", {"filename": uploaded_pdf.name, "phase": "convert"})

    file_id = str(uuid.uuid4())[:8]
    safe_name = os.path.basename(uploaded_pdf.name)
    temp_pdf = os.path.join(TEMP_DIR, f"{file_id}_{safe_name}")
    out_xlsx = os.path.join(TEMP_DIR, f"CA_Clean_{file_id}.xlsx")

    try:
        with open(temp_pdf, "wb") as f:
            f.write(uploaded_pdf.getbuffer())

        result = process_fab_pdf(temp_pdf, out_xlsx, is_pro=IS_PRO)

        if result.get("status") == "error":
            send_to_html(
                "SALAMUM_RESULT",
                {"status": "error", "message": str(result.get("message", "Could not process PDF."))},
            )
        else:
            excel_b64 = ""
            if os.path.exists(out_xlsx):
                with open(out_xlsx, "rb") as f_excel:
                    excel_b64 = base64.b64encode(f_excel.read()).decode("utf-8")

            meta = result.get("metadata", {})
            account_no = str(meta.get("Account Number", "N/A"))
            locked_pages = int(result.get("locked_pages", 0))

            send_to_html(
                "SALAMUM_RESULT",
                {
                    "status": "ok",
                    "filename": f"Credit_Agricole_Audit_{account_no}.xlsx",
                    "excel_base64": excel_b64,
                    "account_no": account_no,
                    "currency": str(meta.get("Currency", "EUR (€)")),
                    "processed_pages": int(result.get("processed_pages", 0)),
                    "total_pages": int(result.get("total_pages", 0)),
                    "tx_count": int(result.get("tx_count", 0)),
                    "total_credit": float(result.get("total_credit", 0.0)),
                    "total_debit": float(result.get("total_debit", 0.0)),
                    "locked_pages": locked_pages,
                    "show_pro_button": (not IS_PRO) and locked_pages > 0,
                },
            )
    finally:
        for path in (temp_pdf, out_xlsx):
            if os.path.exists(path):
                try:
                    os.remove(path)
                except OSError:
                    pass
