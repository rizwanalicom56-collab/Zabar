# --- TEMP DEBUG - BAAD ME DELETE KARNA HAI ---
from pypdf import PdfReader
import io
debug_reader = PdfReader(io.BytesIO(uploaded_pdf.getvalue()))
st.write("DEBUG - Total Pages:", len(debug_reader.pages))
debug_text = debug_reader.pages[0].extract_text() or ""
st.write("DEBUG - First Page Length:", len(debug_text))
st.write("DEBUG - First 1500 chars:")
st.code(debug_text[:1500])
# --- TEMP DEBUG END ---
