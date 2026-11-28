
import os
import json
import uuid
import base64
import hashlib
import streamlit as st
import streamlit.components.v1 as components

from parser import process_fab_pdf


# ==========================================
# PAGE CONFIG
# ==========================================

st.set_page_config(
    page_title="Salamum | FAB Statement to Excel",
    page_icon="📊",
    layout="centered",
    initial_sidebar_state="collapsed"
)

os.makedirs("temp_files", exist_ok=True)

IS_PRO = False


# ==========================================
# SESSION STATE
# ==========================================

if "last_pdf_hash" not in st.session_state:
    st.session_state.last_pdf_hash = None

if "last_result" not in st.session_state:
    st.session_state.last_result = None


# ==========================================
# SEND MESSAGE TO PARENT HTML
# ==========================================

def send_to_html(msg_type: str, payload: dict):

    message = json.dumps(
        {
            "type": msg_type,
            "payload": payload
        },
        ensure_ascii=False
    )

    safe_message = message.replace("</", "<\\/")

    components.html(
        f"""
        <script>
        (function() {{

            const data = {safe_message};

            try {{
                if (
                    window.parent &&
                    window.parent.parent &&
                    window.parent.parent !== window
                ) {{
                    window.parent.parent.postMessage(data, "*");
                }}
            }} catch(e) {{}}

            try {{
                if (
                    window.parent &&
                    window.parent !== window
                ) {{
                    window.parent.postMessage(data, "*");
                }}
            }} catch(e) {{}}

        }})();
        </script>
        """,
        height=0,
        scrolling=False
    )


# ==========================================
# CSS
# ==========================================

CSS = """
<style>

@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap');

:root {
    --ink: #302219;
    --muted: #8B7B6D;
}

html, body {
    margin: 0 !important;
    padding: 0 !important;
    width: 100% !important;
    height: 100% !important;
    overflow: hidden !important;
    overscroll-behavior: none !important;
}

body, .stApp, button, input {
    font-family: 'Poppins', sans-serif !important;
}

.stApp {
    background: transparent !important;
    overflow: hidden !important;
    color: var(--ink) !important;
}

#MainMenu,
footer,
header,
[data-testid="stToolbar"],
[data-testid="stDecoration"],
[data-testid="stStatusWidget"],
[data-testid="stViewerBadge"],
[data-testid="stBottom"],
[data-testid="stBottomBlockContainer"],
.stDeployButton,
[class*="viewerBadge"],
[class*="viewer-badge"],
[class*="stActionButton"] {
    display: none !important;
    visibility: hidden !important;
    opacity: 0 !important;
    pointer-events: none !important;
    height: 0 !important;
    overflow: hidden !important;
}

.block-container {
    width: 100% !important;
    max-width: 100% !important;
    min-height: 100vh !important;
    padding: 0 !important;
    margin: 0 !important;
    overflow: hidden !important;
    display: flex !important;
    align-items: center !important;
    justify-content: center !important;
}

[data-testid="stVerticalBlock"],
[data-testid="stElementContainer"] {
    width: 100% !important;
    padding: 0 !important;
    margin: 0 !important;
}

[data-testid="stFileUploader"] {
    width: 100% !important;
    margin: 0 !important;
    padding: 0 !important;
}

[data-testid="stFileUploader"] > label {
    display: none !important;
}

[data-testid="stFileUploaderDropzone"] {
    background: transparent !important;
    border: none !important;
    padding: 14px 12px !important;
    min-height: 220px !important;
    width: 100% !important;
    display: flex !important;
    flex-direction: column !important;
    align-items: center !important;
    justify-content: center !important;
    gap: 10px !important;
    text-align: center !important;
    box-sizing: border-box !important;
}

[data-testid="stFileUploaderDropzoneInstructions"] > * {
    display: none !important;
}

[data-testid="stFileUploaderDropzoneInstructions"] {
    width: 100% !important;
    display: flex !important;
    flex-direction: column !important;
    align-items: center !important;
    justify-content: center !important;
    text-align: center !important;
    gap: 6px !important;
}

[data-testid="stFileUploaderDropzoneInstructions"]::before {
    content: "";
    display: block;
    width: 50px;
    height: 50px;
    background-color: var(--ink);
    background-image: url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='24' height='24' viewBox='0 0 24 24' fill='none' stroke='%23FFFFFF' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'><path d='M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z'/><polyline points='14 2 14 8 20 8'/><line x1='16' y1='13' x2='8' y2='13'/><line x1='16' y1='17' x2='8' y2='17'/></svg>");
    background-repeat: no-repeat;
    background-position: center;
    border-radius: 14px;
}

[data-testid="stFileUploaderDropzoneInstructions"]::after {
    content: "Drop your FAB PDF here\\A or click to select from your device";
    white-space: pre-line;
    font-size: 13px;
    color: #8a7a6e;
    line-height: 1.5;
}

[data-testid="stFileUploaderDropzone"] button {
    background: var(--ink) !important;
    color: #fff !important;
    border: none !important;
    border-radius: 100px !important;
    padding: 0 !important;
    width: 100% !important;
    max-width: 240px !important;
    height: 42px !important;
    margin: 0 auto !important;
    display: flex !important;
    align-items: center !important;
    justify-content: center !important;
    font-size: 0 !important;
}

[data-testid="stFileUploaderDropzone"] button * {
    display: none !important;
}

[data-testid="stFileUploaderDropzone"] button::after {
    content: "Select PDF";
    font-size: 13.5px;
    font-weight: 600;
    color: white;
}

[data-testid="stFileUploaderFile"],
[data-testid="stSpinner"] {
    display: none !important;
}

</style>
"""

st.markdown(CSS, unsafe_allow_html=True)


# ==========================================
# PDF UPLOAD
# ==========================================

uploaded_pdf = st.file_uploader(
    "Choose FAB PDF",
    type=["pdf"],
    label_visibility="collapsed",
    key="fab_pdf_uploader"
)


# ==========================================
# PROCESSING
# ==========================================

if uploaded_pdf is not None:

    pdf_bytes = uploaded_pdf.getvalue()

    # Unique content fingerprint
    pdf_hash = hashlib.sha256(pdf_bytes).hexdigest()

    # Already processed? Send previous result again.
    if pdf_hash == st.session_state.last_pdf_hash:

        if st.session_state.last_result is not None:
            send_to_html(
                "SALAMUM_RESULT",
                st.session_state.last_result
            )

    else:

        # Trigger frontend animation immediately
        send_to_html(
            "SALAMUM_SHOW_ANIMATION",
            {
                "filename": uploaded_pdf.name,
                "lock_scroll": True
            }
        )

        file_id = str(uuid.uuid4())[:8]

        temp_pdf = os.path.join(
            "temp_files",
            f"{file_id}.pdf"
        )

        out_xlsx = os.path.join(
            "temp_files",
            f"FAB_Clean_{file_id}.xlsx"
        )

        try:

            # Save uploaded PDF
            with open(temp_pdf, "wb") as f:
                f.write(pdf_bytes)

            # Existing parser engine — untouched
            result = process_fab_pdf(
                temp_pdf,
                out_xlsx,
                is_pro=IS_PRO
            )

            if result.get("status") == "error":

                response = {
                    "status": "error",
                    "message": str(
                        result.get(
                            "message",
                            "Could not process PDF."
                        )
                    ),
                    "is_pro": IS_PRO,
                    "locked_pages": 0,
                    "lock_scroll": False
                }

            else:

                excel_b64 = ""

                if os.path.exists(out_xlsx):

                    with open(out_xlsx, "rb") as f:
                        excel_b64 = base64.b64encode(
                            f.read()
                        ).decode("utf-8")

                meta = result.get("metadata") or {}

                account_no = str(
                    meta.get("Account Number", "N/A")
                )

                currency = str(
                    meta.get("Currency", "AED")
                )

                processed_pages = int(
                    result.get("processed_pages", 0)
                )

                total_pages = int(
                    result.get("total_pages", 0)
                )

                tx_count = int(
                    result.get("tx_count", 0)
                )

                total_credit = float(
                    result.get("total_credit", 0.0)
                )

                total_debit = float(
                    result.get("total_debit", 0.0)
                )

                locked_pages = int(
                    result.get("locked_pages", 0)
                )

                response = {
                    "status": "ok",
                    "filename": f"FAB_Audit_{account_no}.xlsx",
                    "excel_base64": excel_b64,
                    "account_no": account_no,
                    "currency": currency,
                    "processed_pages": processed_pages,
                    "total_pages": total_pages,
                    "tx_count": tx_count,
                    "total_credit": total_credit,
                    "total_debit": total_debit,
                    "locked_pages": locked_pages,
                    "is_pro": IS_PRO,
                    "show_pro_button": (
                        (not IS_PRO) or (locked_pages > 0)
                    ),
                    "lock_scroll": False
                }

            # Save fingerprint and result to prevent reprocessing
            st.session_state.last_pdf_hash = pdf_hash
            st.session_state.last_result = response

            # Send result to HTML
            send_to_html(
                "SALAMUM_RESULT",
                response
            )

        except Exception as e:

            response = {
                "status": "error",
                "message": "Processing failed: " + str(e),
                "is_pro": IS_PRO,
                "locked_pages": 0,
                "lock_scroll": False
            }

            st.session_state.last_pdf_hash = pdf_hash
            st.session_state.last_result = response

            send_to_html(
                "SALAMUM_RESULT",
                response
            )

        finally:

            # Remove temporary files
            for file_path in [temp_pdf, out_xlsx]:

                if os.path.exists(file_path):
                    os.remove(file_path)
