import sys
import os
import subprocess

# Safe user-space install if python-docx isn't installed yet
os.makedirs("/tmp/pkgs", exist_ok=True)
sys.path.insert(0, "/tmp/pkgs")
try:
    from docx import Document
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--target=/tmp/pkgs", "python-docx"])
    from docx import Document

import streamlit as st
import urllib.request
import base64
import json
import re
import io

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર (Step 1: ગ્રામ પંચાયત, તાલુકો, જિલ્લો)")

# 1. Free Gemini API Key Input
api_key = st.text_input("🔑 તમારી Free Gemini API Key અહીં નાખો (://google.com પરથી):", type="password")

# 2. Upload Source PDF or Photo (વાર્ષિક સરવૈયુ / રેકર્ડ)
st.subheader("૧. માહિતી વાળી PDF અથવા ફોટો અપલોડ કરો")
source_file = st.file_uploader("વાર્ષિક સરવૈયુ PDF અથવા ફોટો પસંદ કરો", type=["pdf", "jpg", "jpeg", "png"])

def call_gemini_rest(api_key, file_bytes, mime_type, prompt_text):
    url = f"https://googleapis.com{api_key}"
    b64_data = base64.b64encode(file_bytes).decode("utf-8")
    payload = {
        "contents": [{
            "parts": [
                {"inline_data": {"mime_type": mime_type, "data": b64_data}},
                {"text": prompt_text}
            ]
        }],
        "generationConfig": {
            "response_mime_type": "application/json"
        }
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST"
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        result = json.loads(resp.read().decode("utf-8"))
        return result["candidates"][0]["content"]["parts"][0]["text"]

if source_file and api_key:
    if st.button("🤖 AI વડે ગ્રામ પંચાયત, તાલુકો અને જિલ્લો શોધો"):
        with st.spinner("ફાઈલ વાંચીને ઈન્ટરનેટ/AI પરથી તાલુકો અને જિલ્લો શોધી રહ્યા છીએ..."):
            try:
                prompt = """
                You are an expert Gujarat Gram Panchayat Audit assistant.
                Look at this document/image carefully.
                1. Find the Gram Panchayat name (ગ્રામ પંચાયત / ગૃપ ગ્રામ પંચાયત).
                2. Find the Taluka (તાલુકો) and District (જિલ્લો) if written.
                3. CRITICAL: If Taluka or District is NOT written in the document, use your knowledge of Gujarat geography and Gram Panchayats to accurately identify the exact Taluka and District for that Gram Panchayat.
                
                Return ONLY a valid JSON object in Gujarati script (no English, no extra words):
                {
                    "gram_panchayat": "ફક્ત ગામ/પંચાયતનું નામ (દા.ત. ગોદડીયા)",
                    "taluka": "ફક્ત તાલુકાનું નામ (દા.ત. વઘઈ)",
                    "district": "ફક્ત જિલ્લાનું નામ (દા.ત. ડાંગ)"
                }
                """
                raw_json = call_gemini_rest(api_key.strip(), source_file.getvalue(), source_file.type, prompt)
                data = json.loads(raw_json)
                st.session_state["gp"] = data.get("gram_panchayat", "")
                st.session_state["taluka"] = data.get("taluka", "")
                st.session_state["district"] = data.get("district", "")
                st.success("✅ વિગતો સફળતાપૂર્વક મળી ગઈ છે!")
            except Exception as e:
                st.error(f"ભૂલ આવી: {e}")

st.divider()

# 3. Verify / Edit Extracted Values
st.subheader("૨. શોધાયેલી વિગતો ચકાસો")
col1, col2, col3 = st.columns(3)
with col1:
    gp_val = st.text_input("ગ્રામ પંચાયત:", value=st.session_state.get("gp", ""))
with col2:
    taluka_val = st.text_input("તાલુકો:", value=st.session_state.get("taluka", ""))
with col3:
    dist_val = st.text_input("જિલ્લો:", value=st.session_state.get("district", ""))

st.divider()

# 4. Upload Your Audit Report Word File (.docx) & Replace Everywhere
st.subheader("૩. તમારી ઓડિટ રિપોર્ટ Word ફાઈલ (.docx) અપલોડ કરો")
word_file = st.file_uploader("તમારી Word ફાઈલ પસંદ કરો", type=["docx"])

def replace_panchayat_details_in_docx(doc_bytes, new_gp, new_taluka, new_dist):
    doc = Document(io.BytesIO(doc_bytes))

    def update_paragraph(p):
        text = p.text
        if not any(k in text for k in ["ગ્રામ પંચાયત", "તાલુકો", "જિલ્લો", "જીલ્લો"]):
            return

        if new_gp:
            text = re.sub(r"(ગ્રામ\s*પંચાયત\s+)([^\s,।\n]+)", rf"\g<1>{new_gp}", text)
        if new_taluka:
            text = re.sub(r"(તાલુકો\s+)([^\s,।\n]+)", rf"\g<1>{new_taluka}", text)
        if new_dist:
            text = re.sub(r"([જજી]લ્લો\s+)([^\s,।\n]+)", rf"\g<1>{new_dist}", text)

        p.text = text

    for p in doc.paragraphs:
        update_paragraph(p)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    update_paragraph(p)

    for section in doc.sections:
        for p in section.header.paragraphs:
            update_paragraph(p)
        for p in section.footer.paragraphs:
            update_paragraph(p)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

if word_file and st.button("⚡ Word ફાઈલમાં બધી જગ્યાએ નામ બદલો અને ડાઉનલોડ કરો"):
    if not (gp_val and taluka_val and dist_val):
        st.warning("કૃપા કરીને ઉપર ગ્રામ પંચાયત, તાલુકો અને જિલ્લો ત્રણેય વિગત ભરો.")
    else:
        updated_docx = replace_panchayat_details_in_docx(
            word_file.getvalue(), gp_val, taluka_val, dist_val
        )
        st.success(f"✅ ફાઈલમાં બધી જગ્યાએ 'ગ્રામ પંચાયત {gp_val}, તાલુકો {taluka_val}, જિલ્લો {dist_val}' અપડેટ થઈ ગયું છે!")
        st.download_button(
            label=f"📥 {gp_val}_Audit_Report.docx ડાઉનલોડ કરો",
            data=updated_docx,
            file_name=f"{gp_val}_Audit_Report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
