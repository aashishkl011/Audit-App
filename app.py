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
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર (Complete Auto-Updater)")

# --- Gujarati Digit & Currency Helpers ---
GUJ_DIGITS = str.maketrans("0123456789", "૦૧૨૩૪૫૬૭૮૯")
ENG_DIGITS = str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789")

def to_float(num_str):
    if not num_str:
        return 0.0
    cleaned = num_str.translate(ENG_DIGITS).replace(",", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0

def format_gujarati_currency(amount, decimals=2):
    """Formats float into Indian comma style with Gujarati digits (e.g. ૨૩,૪૧,૧૦૨.૦૦)"""
    neg = amount < 0
    amount = abs(amount)
    int_part, dec_part = f"{amount:.{decimals}f}".split(".")
    if len(int_part) > 3:
        last3 = int_part[-3:]
        rest = int_part[:-3]
        groups = []
        while len(rest) > 2:
            groups.insert(0, rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.insert(0, rest)
        formatted_int = ",".join(groups) + "," + last3
    else:
        formatted_int = int_part
    res = f"{formatted_int}.{dec_part}".translate(GUJ_DIGITS)
    return f"-{res}" if neg else res

def extract_details_from_pdf(pdf_bytes):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    full_text = ""
    for page in reader.pages:
        extracted = page.extract_text()
        if extracted:
            full_text += extracted + "\n"

    # Step 1: Gram Panchayat, Taluka, District
    gp_match = re.search(r"(?:ગૃપ\s*)?ગ્રામ\s*પં[^\s]{1,5}ત\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    taluka_match = re.search(r"તા[^\s]{1,4}ક[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    dist_match = re.search(r"[જજી][^\s]{1,5}લ[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", full_text)

    gp = gp_match.group(1).strip() if gp_match else ""
    taluka = taluka_match.group(1).strip() if taluka_match else ""
    dist = dist_match.group(1).strip() if dist_match else ""

    # Step 2: Financial Amounts from PDF
    def find_amount(label_regex):
        m = re.search(label_regex + r"[^\d૦-૯\-]{0,20}([\d૦-૯,]+\.\d{2}|[\d૦-૯,]+)", full_text)
        return to_float(m.group(1)) if m else 0.0

    opening_bal = find_amount(r"ઉઘડતી\s*સી?લક")
    interest = find_amount(r"વ્યાજ")
    grant = find_amount(r"ગ્રાન્ટ|કુલ\s*આવક")
    total_exp = find_amount(r"કુલ\s*ખર્ચ")

    return {
        "gp": gp,
        "taluka": taluka,
        "dist": dist,
        "opening": opening_bal,
        "interest": interest,
        "grant": grant,
        "expense": total_exp,
        "raw_text": full_text
    }

# ================= UI FLOW =================
st.subheader("૧. તમારી PDF ફાઈલ અપલોડ કરો")
source_pdf = st.file_uploader("વાર્ષિક સરવૈયુ PDF પસંદ કરો", type=["pdf"])

extracted = {"gp": "", "taluka": "", "dist": "", "opening": 0.0, "interest": 0.0, "grant": 0.0, "expense": 0.0, "raw_text": ""}

if source_pdf:
    extracted = extract_details_from_pdf(source_pdf.getvalue())
    st.success("✅ PDF વંચાઈ ગઈ છે! નીચે બધી વિગતો ચકાસો.")
    with st.expander("PDF માંથી વંચાયેલું લખાણ જુઓ"):
        st.text(extracted["raw_text"][:1500])

st.divider()

# Step 1 Fields
st.subheader("૨. ગ્રામ પંચાયત, તાલુકો અને જિલ્લો ચકાસો")
c1, c2, c3 = st.columns(3)
with c1:
    gp_val = st.text_input("ગ્રામ પંચાયત:", value=extracted["gp"])
with c2:
    taluka_val = st.text_input("તાલુકો:", value=extracted["taluka"])
with c3:
    dist_val = st.text_input("જિલ્લો:", value=extracted["dist"])

st.divider()

# Step 2 Fields (પત્રક-૨ અને પત્રક-૪ ની રકમ)
st.subheader("૩. સરવૈયાની રકમ (પત્રક-૨ અને પત્રક-૪ માટે)")
col_a, col_b, col_c = st.columns(3)
with col_a:
    opening_val = st.number_input("ઉઘડતી સિલક ( ):", value=extracted["opening"], step=100.0, format="%.2f")
with col_b:
    interest_val = st.number_input("વ્યાજ { }:", value=extracted["interest"], step=10.0, format="%.2f")
with col_c:
    grant_val = st.number_input("ગ્રાન્ટ [ ]:", value=extracted["grant"], step=100.0, format="%.2f")

# Auto-calculations for પત્રક-૨ & પત્રક-૪
total_income_calc = interest_val + grant_val
grand_total_calc = opening_val + total_income_calc

col_d, col_e, col_f = st.columns(3)
with col_d:
    grand_total_val = st.number_input("કુલ એકંદરે (( )):", value=grand_total_calc, step=100.0, format="%.2f")
with col_e:
    expense_val = st.number_input("કુલ ખર્ચ {{ }}:", value=extracted["expense"], step=100.0, format="%.2f")
closing_calc = grand_total_val - expense_val
with col_f:
    closing_val = st.number_input("બંધ સિલક [[ ]]:", value=closing_calc, step=100.0, format="%.2f")

st.caption(f"કુલ આવક (વ્યાજ + ગ્રાન્ટ) આપોઆપ ગણાયેલ: **{format_gujarati_currency(total_income_calc)}**")

st.divider()

# Step 3 Fields (પત્રક-૫ વસૂલાત વિગત)
st.subheader("૪. વસૂલાત વિગત (પત્રક-૫: જી.એસ.ટી. અને ટેસ્ટીંગ ચાર્જ)")
r1, r2, r3 = st.columns(3)
with r1:
    gst_val = st.number_input("જી.એસ.ટી. વસૂલાત:", value=0.0, step=10.0, format="%.2f")
with r2:
    # Default 1% of Total Expense rounded to nearest rupee
    default_testing = round(expense_val * 0.01) if expense_val > 0 else 0.0
    testing_val = st.number_input("ટેસ્ટીંગ ચાર્જ (૧%):", value=float(default_testing), step=10.0, format="%.2f")
with r3:
    total_recovery_val = gst_val + testing_val
    st.metric("કુલ વસૂલાત (પત્રક-૫ કુલ)", format_gujarati_currency(total_recovery_val))

st.divider()

# Upload & Process Word Document
st.subheader("૫. તમારી ઓડિટ રિપોર્ટ Word ફાઈલ (.docx) અપલોડ કરો")
word_file = st.file_uploader("તમારી Word ફાઈલ પસંદ કરો", type=["docx"])

def replace_span_in_runs(p, start, end, replacement_text):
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
            run.text = run.text[:local_start] + replacement_text + run.text[local_end:]
        else:
            run.text = run.text[:local_start] + run.text[local_end:]

def apply_regex_group_replacement(p, pattern, group_idx, replacement_text):
    full_text = "".join(run.text for run in p.runs)
    matches = list(re.finditer(pattern, full_text))
    for m in reversed(matches):
        start, end = m.span(group_idx)
        replace_span_in_runs(p, start, end, replacement_text)

def update_word_document(doc_bytes, gp, taluka, dist, vals):
    doc = Document(io.BytesIO(doc_bytes))

    # 1. Bracketed values in paragraphs/tables
    num_pat = r"[\d૦-૯,]+\.\d{1,2}"
    bracket_rules = [
        (rf"\(\(({num_pat})\)\)", vals["grand_total"]),
        (rf"\{{\{{({num_pat})\}}\}}", vals["expense"]),
        (rf"\[\[({num_pat})\]\]", vals["closing"]),
        (rf"(?<!\()\((?!\()({num_pat})\)(?!\))", vals["opening"]),
        (rf"(?<!\{{)\{{(?!\{{)({num_pat})\}}(?!\}})", vals["interest"]),
        (rf"(?<!\[)\[(?!\[)({num_pat})\](?!\])", vals["grant"]),
    ]

    # 2. Exact template values in પત્રક-૨, પત્રક-૪, and પત્રક-૫ tables
    # Maps the old template figures from your Dokpatal template to the new calculated figures
    template_table_replacements = [
        ("૧૫,૧૭,૦૭૨.૦૦", vals["opening"]),
        ("૩૬,૧૮૬.૦૦", vals["interest"]),
        ("૧૪,૧૬,૭૪૧.૦૦", vals["grant"]),
        ("૧૪,૫૨,૯૨૭.૦૦", vals["total_income"]),
        ("૨૯,૬૯,૯૯૯.૦૦", vals["grand_total"]),
        ("૧૩,૯૧,૩૬૧.૦૦", vals["expense"]),
        ("૧૩,૯૧,૩૬૧.૦", vals["expense_1dec"]),
        ("૧૫,૭૮,૬૩૮.૦૦", vals["closing"]),
        ("૨૨,૦૪૫.૦૦", vals["gst"]),
        ("૧૩,૯૧૪.૦૦", vals["testing"]),
        ("૩૫,૯૫૯.૦૦", vals["total_recovery"]),
    ]

    def process_paragraph(p, is_table_cell=False):
        if not p.runs:
            return
        # Step 1: Panchayat, Taluka, District
        if gp:
            apply_regex_group_replacement(p, r"(ગ્રામ\s*પંચાયત\s+)([^\s,।\n]+)", 2, gp)
        if taluka:
            apply_regex_group_replacement(p, r"(તાલુકો\s+)([^\s,।\n]+)", 2, taluka)
        if dist:
            apply_regex_group_replacement(p, r"([જજી]લ્લો\s+)([^\s,।\n]+)", 2, dist)

        # Step 2: Bracketed figures
        for pat, new_val in bracket_rules:
            apply_regex_group_replacement(p, pat, 1, new_val)

        # Step 3: Table cells (પત્રક-૨, પત્રક-૪, પત્રક-૫)
        if is_table_cell:
            for old_str, new_val in template_table_replacements:
                apply_regex_group_replacement(p, rf"({re.escape(old_str)})", 1, new_val)

    for p in doc.paragraphs:
        process_paragraph(p, is_table_cell=False)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    process_paragraph(p, is_table_cell=True)

    for section in doc.sections:
        for p in section.header.paragraphs:
            process_paragraph(p, is_table_cell=False)
        for p in section.footer.paragraphs:
            process_paragraph(p, is_table_cell=False)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

if word_file and st.button("⚡ આખી Word ફાઈલ (પત્રક-૨, ૪, ૫ સહિત) અપડેટ કરો અને ડાઉનલોડ કરો"):
    vals = {
        "opening": format_gujarati_currency(opening_val),
        "interest": format_gujarati_currency(interest_val),
        "grant": format_gujarati_currency(grant_val),
        "total_income": format_gujarati_currency(total_income_calc),
        "grand_total": format_gujarati_currency(grand_total_val),
        "expense": format_gujarati_currency(expense_val),
        }
