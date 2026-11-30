import sys
import os
import subprocess

os.makedirs("/tmp/pkgs", exist_ok=True)
sys.path.insert(0, "/tmp/pkgs")

for pkg, mod in [("python-docx", "docx"), ("pypdf", "pypdf")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--target=/tmp/pkgs", pkg])

import streamlit as st
from docx import Document
from pypdf import PdfReader
import re
import io

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર (ગ્રામ પંચાયત, તાલુકો, જિલ્લો)")

# ૧. PDF અપલોડ કરો
st.subheader("૧. ગ્રામ પંચાયત, તાલુકો અને જિલ્લો લખેલી PDF અપલોડ કરો")
source_pdf = st.file_uploader("તમારી PDF ફાઈલ પસંદ કરો", type=["pdf"])

def extract_details_from_pdf(pdf_bytes):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    full_text = ""
    for page in reader.pages:
        extracted = page.extract_text()
        if extracted:
            full_text += extracted + "\n"

    # ત્રણેય શબ્દોમાં PDF/OCR ના કોઈ પણ જોડાક્ષર કે નાની ભૂલ હોય તો પણ પકડવા માટે
    gp_match = re.search(r"(?:ગૃપ\s*)?ગ્રામ\s*પં[^\s]{1,5}ત\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    taluka_match = re.search(r"તા[^\s]{1,4}ક[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    dist_match = re.search(r"[જજી][^\s]{1,5}લ[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", full_text)

    gp = gp_match.group(1).strip() if gp_match else ""
    taluka = taluka_match.group(1).strip() if taluka_match else ""
    dist = dist_match.group(1).strip() if dist_match else ""

    return gp, taluka, dist, full_text

gp_auto, taluka_auto, dist_auto = "", "", ""

if source_pdf:
    gp_auto, taluka_auto, dist_auto, raw_text = extract_details_from_pdf(source_pdf.getvalue())
    if gp_auto or taluka_auto or dist_auto:
        st.success("✅ PDF માંથી વિગતો મળી ગઈ છે!")
    else:
        st.info("ℹ️ જો PDF સ્કેન કરેલો ફોટો હશે તો નીચેના ખાનામાં જાતે લખી શકો છો.")
    
    with st.expander("PDF માંથી વંચાયેલું લખાણ જુઓ"):
        st.text(raw_text[:1000] if raw_text.strip() else "આ PDF માં ટેક્સ્ટ નથી.")

st.divider()

# ૨. વિગતો ચકાસો
st.subheader("૨. ગ્રામ પંચાયત, તાલુકો અને જિલ્લો ચકાસો")
col1, col2, col3 = st.columns(3)
with col1:
    gp_val = st.text_input("ગ્રામ પંચાયત:", value=gp_auto)
with col2:
    taluka_val = st.text_input("તાલુકો:", value=taluka_auto)
with col3:
    dist_val = st.text_input("જિલ્લો:", value=dist_auto)

st.divider()

# ૩. Word ફાઈલમાં બધી જગ્યાએ નામ બદલો
st.subheader("૩. તમારી ઓડિટ રિપોર્ટ Word ફાઈલ (.docx) અપલોડ કરો")
word_file = st.file_uploader("તમારી Word ફાઈલ પસંદ કરો", type=["docx"])

def replace_panchayat_details_in_docx(doc_bytes, new_gp, new_taluka, new_dist):
    doc = Document(io.BytesIO(doc_bytes))

    def update_paragraph(p):
        text = p.text
        if not any(k in text for k in ["ગ્રામ", "તાલુકો", "તાલુકા", "જિલ્લો", "જીલ્લો", "જિલ્લા"]):
            return

        if new_gp:
            text = re.sub(r"(ગ્રામ\s*પં[^\s]{1,5}ત\s+)([^\s,।\n]+)", rf"\g<1>{new_gp}", text)
        if new_taluka:
            text = re.sub(r"(તા[^\s]{1,4}ક[ોા]\s+)([^\s,।\n]+)", rf"\g<1>{new_taluka}", text)
        if new_dist:
            text = re.sub(r"([જજી][^\s]{1,5}લ[ોા]\s+)([^\s,।\n]+)", rf"\g<1>{new_dist}", text)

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
        st.success(f"✅ ફાઈલમાં બધી જગ્યાએ 'ગ્રામ પંચાયત {gp_val}, તાલુકો {taluka_val}, જિલ્લો {dist_val}' બદલાઈ ગયું છે!")
        st.download_button(
            label=f"📥 {gp_val}_Audit_Report.docx ડાઉનલોડ કરો",
            data=updated_docx,
            file_name=f"{gp_val}_Audit_Report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
