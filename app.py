import sys, os, subprocess, re, io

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

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર")

GUJ_DIGITS = str.maketrans("0123456789", "૦૧૨૩૪૫૬૭૮૯")
ENG_DIGITS = str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789")

def to_float(s):
    if not s:
        return 0.0
    try:
        return float(s.translate(ENG_DIGITS).replace(",", "").strip())
    except ValueError:
        return 0.0

def fmt_guj(amount, decimals=2):
    if abs(amount) < 0.005:
        amount = 0.0
    neg = amount < 0
    int_p, dec_p = f"{abs(amount):.{decimals}f}".split(".")
    if len(int_p) > 3:
        last3, rest, groups = int_p[-3:], int_p[:-3], []
        while len(rest) > 2:
            groups.insert(0, rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.insert(0, rest)
        int_p = ",".join(groups) + "," + last3
    res = f"{int_p}.{dec_p}".translate(GUJ_DIGITS)
    return f"-{res}" if neg else res

def parse_pdf(pdf_bytes):
    text = "\n".join(p.extract_text() or "" for p in PdfReader(io.BytesIO(pdf_bytes)).pages)
    gp_m = re.search(r"(?:ગૃપ\s*)?ગ્રામ\s*પં[^\s]{1,5}ત\s*[:\-–]?\s*([^\s,।\n]+)", text)
    tk_m = re.search(r"તા[^\s]{1,4}ક[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", text)
    ds_m = re.search(r"[જજી][^\s]{1,5}લ[ોા]\s*[:\-–]?\s*([^\s,।\n]+)", text)

    def grab(pat):
        m = re.search(pat + r"[^\d૦-૯\n]{0,45}([\d૦-૯,]+(?:\.\d{1,2})?)", text, re.I)
        return to_float(m.group(1)) if m else 0.0

    op = grab(r"(?:ઉ[ઘધ][ડદ]તી\s*[સસી]ી?લક|ઉ\s*\.\s*[સસી]ી?\s*\.?|ugha?d[ai]ti\s*sil[ae]k|opening\s*bal(?:ance)?|o\s*\.\s*b\s*\.?)")
    intr = grab(r"(?:(?:બે[ંન્]ક\s*)?વ્?\s*યાજ(?:\s*ની\s*આવક|\s*આવક|\s*જમા)?|bank\s*interest|interest)")
    tot_inc = grab(r"(?:કુલ\s*આવક|total\s*income|total\s*receipt)")
    gr = grab(r"(?:ગ્રાન્ટ|અનુદાન|grant)")
    if tot_inc > 0 and intr == 0:
        nums = [to_float(x) for x in re.findall(r"[\d૦-૯,]+\.\d{2}", text)]
        for n in nums:
            if 0 < n < tot_inc and any(abs(x - round(tot_inc - n, 2)) < 0.05 for x in nums):
                intr, gr = min(n, round(tot_inc - n, 2)), max(n, round(tot_inc - n, 2))
                break
    if gr == 0 and tot_inc > 0:
        gr = max(0.0, tot_inc - intr)
    exp = grab(r"(?:કુલ\s*ખર્ચ|total\s*exp(?:ense|enditure)?)")
    cl = grab(r"(?:બં[ધઘ]\s*[સસી]ી?લક|બં?\s*\.\s*[સસી]ી?\s*\.?|bandh\s*sil[ae]k|closing\s*bal(?:ance)?|c\s*\.\s*b\s*\.?)")
    return {"gp": gp_m.group(1).strip() if gp_m else "", "tk": tk_m.group(1).strip() if tk_m else "",
            "ds": ds_m.group(1).strip() if ds_m else "", "op": op, "intr": intr, "gr": gr,
            "tot_inc": tot_inc, "exp": exp, "cl": cl, "raw": text}

st.subheader("૧. PDF ફાઈલ અપલોડ કરો")
src_pdf = st.file_uploader("વાર્ષિક સરવૈયુ PDF પસંદ કરો", type=["pdf"])
data = parse_pdf(src_pdf.getvalue()) if src_pdf else {"gp": "", "tk": "", "ds": "", "op": 0.0, "intr": 0.0, "gr": 0.0, "tot_inc": 0.0, "exp": 0.0, "cl": 0.0, "raw": ""}
if src_pdf:
    st.success("✅ PDF વંચાઈ ગઈ છે!")

st.subheader("૨. ગ્રામ પંચાયત, તાલુકો અને જિલ્લો")
c1, c2, c3 = st.columns(3)
gp_val = c1.text_input("ગ્રામ પંચાયત:", value=data["gp"])
tk_val = c2.text_input("તાલુકો:", value=data["tk"])
ds_val = c3.text_input("જિલ્લો:", value=data["ds"])

st.subheader("૩. રોજમેળ / સરવૈયાની રકમ")
a1, a2, a3, a4 = st.columns(4)
op_val = a1.number_input("ઉઘડતી સિલક ( ):", value=data["op"], step=100.0, format="%.2f")
intr_val = a2.number_input("વ્યાજ { }:", value=data["intr"], step=10.0, format="%.2f")
oth_val = a3.number_input("અન્ય આવક:", value=0.0, step=10.0, format="%.2f")
def_gr = round(data["tot_inc"] - intr_val - oth_val, 2) if (data["tot_inc"] > 0 and (intr_val + oth_val) <= data["tot_inc"]) else data["gr"]
gr_val = a4.number_input("ગ્રાન્ટ:", value=def_gr, step=100.0, format="%.2f")

b1, b2, b3, b4 = st.columns(4)
tot_inc_val = b1.number_input("કુલ આવક (ગ્રાન્ટ+વ્યાજ+અન્ય):", value=intr_val + gr_val + oth_val, step=100.0, format="%.2f")
gt_val = b2.number_input("કુલ એકંદરે (( )):", value=op_val + tot_inc_val, step=100.0, format="%.2f")
exp_val = b3.number_input("કુલ ખર્ચ {{ }}:", value=data["exp"], step=100.0, format="%.2f")
cl_val = b4.number_input("બંધ સિલક []:", value=(gt_val - exp_val) if (gt_val > 0 or exp_val > 0) else data["cl"], step=100.0, format="%.2f")

st.subheader("૪. ફકરા નં. ૪ ટેબલ (ઈ-ગ્રામ સ્વરાજ કેશબુક મુજબ)")
use_p4 = st.checkbox("ફકરા નં. ૪ નું તફાવત પત્રક અપડેટ કરો", value=True)
if use_p4:
    e1, e2, e3, e4 = st.columns(4)
    eg_op = e1.number_input("ઈ-ગ્રામ ઉઘડતી સિલક:", value=0.0, step=100.0, format="%.2f")
    eg_intr = e2.number_input("ઈ-ગ્રામ વ્યાજ:", value=0.0, step=10.0, format="%.2f")
    eg_gr = e3.number_input("ઈ-ગ્રામ ગ્રાન્ટ:", value=0.0, step=100.0, format="%.2f")
    eg_exp = e4.number_input("ઈ-ગ્રામ ખર્ચ:", value=0.0, step=100.0, format="%.2f")
    eg_tot = eg_op + eg_intr + eg_gr
    eg_cl = eg_tot - eg_exp
else:
    eg_op = eg_intr = eg_gr = eg_exp = eg_tot = eg_cl = 0.0

st.subheader("૫. Word ફાઈલ (.docx) અપલોડ કરો")
word_file = st.file_uploader("તમારી Word ફાઈલ પસંદ કરો", type=["docx"])

def replace_span(p, start, end, new_txt):
    pos = 0
    for r in p.runs:
        r_len = len(r.text)
        r_s, r_e = pos, pos + r_len
        pos = r_e
        if r_e <= start or r_s >= end:
            continue
        ls, le = max(0, start - r_s), min(r_len, end - r_s)
        r.text = (r.text[:ls] + new_txt + r.text[le:]) if r_s <= start else (r.text[:ls] + r.text[le:])

def sub_runs(p, pat, grp, new_txt):
    txt = "".join(r.text for r in p.runs)
    for m in reversed(list(re.finditer(pat, txt))):
        replace_span(p, m.span(grp)[0], m.span(grp)[1], new_txt)

def set_cell(cell, txt):
    if not cell.paragraphs:
        cell.text = txt
        return
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = txt
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = txt
    for ep in cell.paragraphs[1:]:
        for r in ep.runs:
            r.text = ""

def build_docx(doc_bytes, gp, tk, ds, v, p4):
    doc = Document(io.BytesIO(doc_bytes))
    np = r"[\d૦-૯,]+\.\d{1,2}"
    brackets = [
        (rf"\(\(({np})\)\)", v["gt"]),
        (rf"\{{\{{({np})\}}\}}", v["exp"]),
        (rf"\[\[({np})\]\]", v["cl"]),
        (rf"(?<!\()\((?!\()({np})\)(?!\))", v["op"]),
        (rf"(?<!\{{)\{{(?!\{{)({np})\}}(?!\}})", v["intr"]),
        (rf"(?<!\[)\[(?!\[)({np})\](?!\])", v["gr"]),
    ]
    tbl_vals = [
        ("૧૫,૧૭,૦૭૨.૦૦", v["op"]), ("૩૬,૧૮૬.૦૦", v["intr"]), ("૧૪,૧૬,૭૪૧.૦૦", v["gr"]),
        ("૧૪,૫૨,૯૨૭.૦૦", v["tot_inc"]), ("૨૯,૬૯,૯૯૯.૦૦", v["gt"]), ("૧૩,૯૧,૩૬૧.૦૦", v["exp"]),
        ("૧૩,૯૧,૩૬૧.૦", v["exp1"]), ("૧૫,૭૮,૬૩૮.૦૦", v["cl"]),
    ]

    def proc_p(p, in_tbl=False):
        if not p.runs:
            return
        # Matches Gram Panchayat regardless of spelling/OCR variations
        if gp:
            sub_runs(p, r"((?:ગૃપ\s*)?ગ્રામ\s*પં[^\s]{1,5}ત\s*[:\-–]?\s*)([^\s,।\n]+)", 2, gp)
        # Matches Taluka regardless of spelling/grammar (તાલુકો, તાલુકા, તાલુકે)
        if tk:
            sub_runs(p, r"(તા[^\s]{1,4}ક[ોાે]\s*[:\-–]?\s*)([^\s,।\n]+)", 2, tk)
        # Matches District regardless of spelling/grammar (જિલ્લો, જીલ્લો, જિલ્લા, જીલ્લા, જિ૪લો)
        # Replaces ONLY the word immediately after it, keeping 'ને' / 'નો' / etc. untouched
        if ds:
            sub_runs(p, r"([જજી][^\s]{1,5}લ[ોાે]\s*[:\-–]?\s*)([^\s,।\n]+)", 2, ds)
            sub_runs(p, r"(કલેકટરશ્રી\s*,\s*)([^\s,।\n]+)", 2, ds)
        for pat, val in brackets:
            sub_runs(p, pat, 1, val)
        if in_tbl:
            for old_s, val in tbl_vals:
                sub_runs(p, rf"({re.escape(old_s)})", 1, val)

    for p in doc.paragraphs:
        proc_p(p, False)
    for t in doc.tables:
        hdr = " ".join(c.text.strip() for c in t.rows[0].cells) if t.rows else ""
        if "રોજમેળ" in hdr and "સ્વરાજ" in hdr and p4:
            for row in t.rows[1:]:
                if len(row.cells) >= 4:
                    lbl = row.cells[0].text.strip()
                    k = "op" if ("ઉઘડતી" in lbl or "ઉધડતી" in lbl) else "intr" if "વ્યાજ" in lbl else "gr" if "ગ્રાન્ટ" in lbl else "tot" if "કુલ" in lbl else "exp" if "ખર્ચ" in lbl else "cl" if "બંધ" in lbl else None
                    if k:
                        rv, ev = p4[k]
                        set_cell(row.cells[1], fmt_guj(rv))
                        set_cell(row.cells[2], fmt_guj(ev))
                        set_cell(row.cells[3], fmt_guj(rv - ev))
        else:
            for r in t.rows:
                for c in r.cells:
                    for p in c.paragraphs:
                        proc_p(p, True)
    for s in doc.sections:
        for p in s.header.paragraphs:
            proc_p(p, False)
        for p in s.footer.paragraphs:
            proc_p(p, False)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

if word_file is not None:
    if st.button("⚡ Word ફાઈલ અપડેટ કરો અને ડાઉનલોડ કરો"):
        v = {"op": fmt_guj(op_val), "intr": fmt_guj(intr_val), "gr": fmt_guj(gr_val),
             "tot_inc": fmt_guj(tot_inc_val), "gt": fmt_guj(gt_val), "exp": fmt_guj(exp_val),
             "exp1": fmt_guj(exp_val, 1), "cl": fmt_guj(cl_val)}
        p4 = {"op": (op_val, eg_op), "intr": (intr_val, eg_intr), "gr": (gr_val + oth_val, eg_gr),
              "tot": (gt_val, eg_tot), "exp": (exp_val, eg_exp), "cl": (cl_val, eg_cl)} if use_p4 else None
        res_bytes = build_docx(word_file.getvalue(), gp_val, tk_val, ds_val, v, p4)
        st.success("✅ ફાઈલ તૈયાર છે!")
