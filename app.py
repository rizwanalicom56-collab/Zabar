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
    """
    Streamlit Cloud app ko ek aur iframe ke andar chalata hai, is liye
    sirf parent.parent par bhejna kaafi nahi. Yahan har ancestor window
    (parent, parent.parent, ... top) ko message bheja jata hai.
    """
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


# --- CSS: sirf uploader dikhao, baaki sab chhupao ---
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap');

:root{ --ink:#231812; }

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

[data-testid="stFileUploader"]{ width:100% !important; }
[data-testid="stFileUploader"] > label{ display:none !important; }

[data-testid="stFileUploaderDropzone"]{
  background:transparent !important;
  border:none !important;
  min-height:220px !important;
  display:flex !important;
  flex-direction:column !important;
  align-items:center !important;
  justify-content:center !important;
  gap:10px !important;
  text-align:center !important;
}

/* default file list aur spinner hide: animation/result HTML card mein chalta hai */
[data-testid="stFileUploaderFile"],
[data-testid="stSpinner"]{
  display:none !important;
}
</style>
""",
    unsafe_allow_html=True,
)

# --- UPLOAD ---
uploaded_pdf = st.file_uploader(
    "Choose a FAB PDF file",
    type=["pdf"],
    label_visibility="collapsed",
)

# --- FILE AAYI -> ANIMATION -> PROCESS -> JSON ---
if uploaded_pdf is not None:
    send_to_html("SALAMUM_SHOW_ANIMATION", {"filename": uploaded_pdf.name})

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
