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

    gp_match = re.search(r"(?:ગૃપ\s*)?ગ્રામ\s*પંચાયત\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    taluka_match = re.search(r"તાલુકો\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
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
        st.info("ℹ️ નીચેના ખાનામાં વિગત ચકાસો.")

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

# ૩. Word ફાઈલમાં ફોર્મેટિંગ અને કલર જાળવીને નામ બદલો
st.subheader("૩. તમારી ઓડિટ રિપોર્ટ Word ફાઈલ (.docx) અપલોડ કરો")
word_file = st.file_uploader("તમારી Word ફાઈલ પસંદ કરો", type=["docx"])

def replace_preserving_formatting(p, pattern, replacement_word):
    """કલર, ફોન્ટ સાઈઝ અને Page Break જાળવી રાખીને ફક્ત ચોક્કસ શબ્દ બદલવા માટે"""
    full_text = "".join(run.text for run in p.runs)
    matches = list(re.finditer(pattern, full_text))
    if not matches:
        return

    # પાછળથી આગળ તરફ બદલીશું જેથી અક્ષરોની જગ્યા (index) ન ખસે
    for m in reversed(matches):
        start, end = m.span(2)  # ફક્ત નામ વાળો ભાગ (group 2)
        curr_pos = 0
        for run in p.runs:
            run_len = len(run.text)
            run_start = curr_pos
            run_end = curr_pos + run_len
            curr_pos = run_end

            if run_end <= start or run_start >= end:
                continue

            local_start = max(0, start - run_start)
            local_end = min(run_len, end - run_start)

            if run_start <= start:
                # પહેલા run માં નવું નામ મૂકો
                run.text = run.text[:local_start] + replacement_word + run.text[local_end:]
            else:
                # જો જૂનું નામ બીજા run સુધી લંબાયેલું હોય તો તે ભાગ કાઢી નાખો
                run.text = run.text[:local_start] + run.text[local_end:]

def replace_panchayat_details_in_docx(doc_bytes, new_gp, new_taluka, new_dist):
    doc = Document(io.BytesIO(doc_bytes))

    def update_paragraph(p):
        text = p.text
        if not any(k in text for k in ["ગ્રામ", "તાલુકો", "તાલુકા", "જિલ્લો", "જીલ્લો", "જિલ્લા"]):
            return

        if new_gp:
            replace_preserving_formatting(p, r"(ગ્રામ\s*પંચાયત\s+)([^\s,।\n]+)", new_gp)
        if new_taluka:
            replace_preserving_formatting(p, r"(તાલુકો\s+)([^\s,।\n]+)", new_taluka)
        if new_dist:
            replace_preserving_formatting(p, r"([જજી]લ્લો\s+)([^\s,।\n]+)", new_dist)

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
        st.success(f"✅ ફાઈલમાં ફોર્મેટિંગ જાળવીને બધી જગ્યાએ 'ગ્રામ પંચાયત {gp_val}, તાલુકો {taluka_val}, જિલ્લો {dist_val}' બદલાઈ ગયું છે!")
        st.download_button(
            label=f"📥 {gp_val}_Audit_Report.docx ડાઉનલોડ કરો",
            data=updated_docx,
            file_name=f"{gp_val}_Audit_Report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
