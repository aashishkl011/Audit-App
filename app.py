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
    if abs(amount) < 0.005:
        amount = 0.0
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

    gp_match = re.search(r"(?:ગૃપ\s*)?ગ્રામ\s*પં[^\s]{1,5}ત\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    taluka_match = re.search(r"તા[^\s]{1,4}ક[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", full_text)
    dist_match = re.search(r"[જજી][^\s]{1,5}લ[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", full_text)

    gp = gp_match.group(1).strip() if gp_match else ""
    taluka = taluka_match.group(1).strip() if taluka_match else ""
    dist = dist_match.group(1).strip() if dist_match else ""

    def find_amount(label_regex):
        m = re.search(label_regex + r"[^\d૦-૯\n]{0,45}([\d૦-૯,]+(?:\.\d{1,2})?)", full_text, re.IGNORECASE)
        return to_float(m.group(1)) if m else 0.0

    opening_pat = (
        r"(?:"
        r"ઉ[ઘધ][ડદ]તી\s*[સસી]ી?લક|"
        r"ઉ\s*\.\s*[સસી]ી?\s*\.?|"
        r"ugha?d[ai]ti\s*sil[ae]k|"
        r"opening\s*bal(?:ance)?|"
        r"o\s*\.\s*b\s*\.?"
        r")"
    )
    opening_bal = find_amount(opening_pat)

    interest_pat = r"(?:(?:બે[ંન્]ક\s*)?વ્?\s*યાજ(?:\s*ની\s*આવક|\s*આવક|\s*જમા)?|bank\s*interest|interest)"
    interest = find_amount(interest_pat)

    total_income_pat = r"(?:કુલ\s*આવક|total\s*income|total\s*receipt)"
    total_income_pdf = find_amount(total_income_pat)

    grant_pat = r"(?:ગ્રાન્ટ|અનુદાન|grant)"
    grant = find_amount(grant_pat)

    if total_income_pdf > 0.0 and interest == 0.0:
        all_nums = [to_float(x) for x in re.findall(r"[\d૦-૯,]+\.\d{2}", full_text)]
        for n in all_nums:
            if 0 < n < total_income_pdf:
                partner = round(total_income_pdf - n, 2)
                if any(abs(x - partner) < 0.05 for x in all_nums):
                    interest = min(n, partner)
                    grant = max(n, partner)
                    break

    if grant == 0.0 and total_income_pdf > 0.0:
        grant = max(0.0, total_income_pdf - interest)

    expense_pat = r"(?:કુલ\s*ખર્ચ|total\s*exp(?:ense|enditure)?)"
    total_exp = find_amount(expense_pat)

    closing_pat = (
        r"(?:"
        r"બં[ધઘ]\s*[સસી]ી?લક|"
        r"બં?\s*\.\s*[સસી]ી?\s*\.?|"
        r"bandh\s*sil[ae]k|"
        r"closing\s*bal(?:ance)?|"
        r"c\s*\.\s*b\s*\.?"
        r")"
    )
    closing_pdf = find_amount(closing_pat)

    return {
        "gp": gp,
        "taluka": taluka,
        "dist": dist,
        "opening": opening_bal,
        "interest": interest,
        "grant": grant,
        "total_income_pdf": total_income_pdf,
        "expense": total_exp,
        "closing_pdf": closing_pdf,
        "raw_text": full_text
    }

# ================= UI FLOW =================
st.subheader("૧. તમારી PDF ફાઈલ અપલોડ કરો")
source_pdf = st.file_uploader("વાર્ષિક સરવૈયુ PDF પસંદ કરો", type=["pdf"])

extracted = {
    "gp": "", "taluka": "", "dist": "",
    "opening": 0.0, "interest": 0.0, "grant": 0.0,
    "total_income_pdf": 0.0, "expense": 0.0, "closing_pdf": 0.0, "raw_text": ""
}

if source_pdf:
    extracted = extract_details_from_pdf(source_pdf.getvalue())
    st.success("✅ PDF વંચાઈ ગઈ છે! નીચે બધી વિગતો ચકાસો.")
    with st.expander("PDF માંથી વંચાયેલું લખાણ જુઓ"):
        st.text(extracted["raw_text"][:2500])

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

# Step 2 Fields: રોજમેળ / પાસબુક મુજબ
st.subheader("૩. રોજમેળ / સરવૈયાની રકમ (કૌંસ, પત્રક-૨ અને પત્રક-૪ માટે)")
col_a, col_b, col_c, col_other = st.columns(4)
with col_a:
    opening_val = st.number_input("ઉઘડતી સિલક ( ):", value=extracted["opening"], step=100.0, format="%.2f")
with col_b:
    interest_val = st.number_input("વ્યાજ { }:", value=extracted["interest"], step=10.0, format="%.2f")
with col_c:
    other_income_val = st.number_input("અન્ય આવક:", value=0.0, step=10.0, format="%.2f")

if extracted["total_income_pdf"] > 0 and (interest_val + other_income_val) <= extracted["total_income_pdf"]:
    default_grant = round(extracted["total_income_pdf"] - interest_val - other_income_val, 2)
else:
    default_grant = extracted["grant"]

with col_other:
    grant_val = st.number_input("ગ્રાન્ટ []:", value=default_grant, step=100.0, format="%.2f")

col_inc, col_d, col_e, col_f = st.columns(4)
total_income_default = interest_val + grant_val + other_income_val
with col_inc:
    total_income_val = st.number_input("કુલ આવક (ગ્રાન્ટ+વ્યાજ+અન્ય):", value=total_income_default, step=100.0, format="%.2f")

grand_total_calc = opening_val + total_income_val
with col_d:
    grand_total_val = st.number_input("કુલ એકંદરે (( )):", value=grand_total_calc, step=100.0, format="%.2f")
with col_e:
    expense_val = st.number_input("કુલ ખર્ચ {{ }}:", value=extracted["expense"], step=100.0, format="%.2f")

closing_default = (grand_total_val - expense_val) if (grand_total_val > 0 or expense_val > 0) else extracted["closing_pdf"]
with col_f:
    closing_val = st.number_input("બંધ સિલક [[]]:", value=closing_default, step=100.0, format="%.2f")

st.divider()

# Step 3 Fields: ફકરા નં. ૪ (ઈ-ગ્રામ સ્વરાજ કેશબુક મુજબ)
st.subheader("૪. ફકરા નં. ૪ ટેબલ માટે (ઈ-ગ્રામ સ્વરાજ કેશબુક મુજબ)")
update_para4 = st.checkbox("ફકરા નં. ૪ નું તફાવત દર્શાવતું પત્રક પણ અપડેટ કરો", value=True)
if update_para4:
    e1, e2, e3, e4 = st.columns(4)
    with e1:
        eg_opening = st.number_input("ઈ-ગ્રામ ઉઘડતી સિલક:", value=0.0, step=100.0, format="%.2f")
    with e2:
        eg_interest = st.number_input("ઈ-ગ્રામ વ્યાજ:", value=0.0, step=10.0, format="%.2f")
    with e3:
        eg_grant = st.number_input("ઈ-ગ્રામ ગ્રાન્ટ:", value=0.0, step=100.0, format="%.2f")
    with e4:
        eg_expense = st.number_input("ઈ-ગ્રામ ખર્ચ:", value=0.0, step=100.0, format="%.2f")
    eg_total = eg_opening + eg_interest + eg_grant
    eg_closing = eg_total - eg_expense
    st.caption(
        f"ઈ-ગ્રામ કુલ: **{format_gujarati_currency(eg_total)}** | "
        f"ઈ-ગ્રામ બંધ સિલક: **{format_gujarati_currency(eg_closing)}**"
    )
else:
    eg_opening = eg_interest = eg_grant = eg_expense = eg_total = eg_closing = 0.0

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

def set_cell_text_preserving_style(cell, new_text):
    """Updates a table cell while preserving font family, size, color, and alignment."""
    if not cell.paragraphs:
        cell.text = new_text
        return
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = new_text
    for extra_p in cell.paragraphs[1:]:
        for r in extra_p.runs:
            r.text = ""

def update_word_document(doc_bytes, gp, taluka, dist, vals, para4_data=None):
    doc = Document(io.BytesIO(doc_bytes))

    num_pat = r"[\d૦-૯,]+\.\d{1,2}"
    bracket_rules = [
        (rf"\(\(({num_pat})\)\)", vals["grand_total"]),
        (rf"\{{\{{({num_pat})\}}\}}", vals["expense"]),
    (rf"[\((num_{p}at)\)]", vals["closing"]),
(rf"(?<!()((?!\()({num_pat})\)(?!))", vals["opening"]),
(rf"(?<!{{){{(?!{{)({num_pat})}}(?!}})", vals["interest"]),
(rf"(?<![)[(?!\()(num_{p}at)\)(?!])", vals["grant"]),
]
template_table_replacements = [
("૧૫,૧૭,૦૭૨.૦૦", vals["opening"]),
("૩૬,૧૮૬.૦૦", vals["interest"]),
("૧૪,૧૬,૭૪૧.૦૦", vals["grant"]),
("૧૪,૫૨,૯૨૭.૦૦", vals["total_income"]),
("૨૯,૬૯,૯૯૯.૦૦", vals["grand_total"]),
("૧૩,૯૧,૩૬૧.૦૦", vals["expense"]),
("૧૩,૯૧,૩૬૧.૦", vals["expense_1dec"]),
("૧૫,૭૮,૬૩૮.૦૦", vals["closing"]),
]
def process_paragraph(p, is_table_cell=False):
if not p.runs:
return
if gp:
apply_regex_group_replacement(p, r"(ગ્રામ\s*પંચાયત\s+)([^\s,।\n]+)", 2, gp)
if taluka:
apply_regex_group_replacement(p, r"(તાલુકો\s+)([^\s,।\n]+)", 2, taluka)
if dist:
apply_regex_group_replacement(p, r"([જજી]લ્લો\s+)([^\s,।\n]+)", 2, dist)
for pat, new_val in bracket_rules:
apply_regex_group_replacement(p, pat, 1, new_val)
if is_table_cell:
for old_str, new_val in template_table_replacements:
apply_regex_group_replacement(p, rf"({re.escape(old_str)})", 1, new_val)
for p in doc.paragraphs:
process_paragraph(p, is_table_cell=False)
for table in doc.tables:
header_text = " ".join(c.text.strip() for c in table.rows[0].cells) if table.rows else ""
is_para4_table = ("રોજમેળ" in header_text and "સ્વરાજ" in header_text)
if is_para4_table and para4_data is not None:
for row in table.rows[1:]:
if len(row.cells) >= 4:
label = row.cells[0].text.strip()
key = None
if "ઉઘડતી" in label or "ઉધડતી" in label:
key = "opening"
elif "વ્યાજ" in label:
key = "interest"
elif "ગ્રાન્ટ" in label:
key = "grant"
elif "કુલ" in label:
key = "total"
elif "ખર્ચ" in label:
key = "expense"
elif "બંધ" in label:
key = "closing"
if key:
roj_val, eg_val = para4_data[key]
diff_val = roj_val - eg_val
set_cell_text_preserving_style(row.cells[1], format_gujarati_currency(roj_val))
set_cell_text_preserving_style(row.cells[2], format_gujarati_currency(eg_val))
set_cell_text_preserving_style(row.cells[3], format_gujarati_currency(diff_val))
else:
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
if word_file is not None:
if st.button("⚡ Word ફાઈલ અપડેટ કરો અને ડાઉનલોડ કરો"):
vals = {
"opening": format_gujarati_currency(opening_val),
"interest": format_gujarati_currency(interest_val),
"grant": format_gujarati_currency(grant_val),
"total_income": format_gujarati_currency(total_income_val),
"grand_total": format_gujarati_currency(grand_total_val),
"expense": format_gujarati_currency(expense_val),
"expense_1dec": format_gujarati_currency(expense_val, decimals=1),
"closing": format_gujarati_currency(closing_val),
}
para4_data = None
if update_para4:
para4_data = {
"opening": (opening_val, eg_opening),
"interest": (interest_val, eg_interest),
"grant": (grant_val + other_income_val, eg_grant),
"total": (grand_total_val, eg_total),
"expense": (expense_val, eg_expense),
"closing": (closing_val, eg_closing),
}
updated_docx = update_word_document(
word_file.getvalue(), gp_val, taluka_val, dist_val, vals, para4_data
)
st.success("✅ ગ્રામ પંચાયત, તાલુકો, જિલ્લો, કુલ આવક અને બધા પત્રકો અપડેટ થઈ ગયા છે!")
st.download_button(
label=f"📥 {gp_val or 'Updated'}_Audit_Report.docx ડાઉનલોડ કરો",
data=updated_docx,
file_name=f"{gp_val or 'Updated'}_Audit_Report.docx",
mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)
