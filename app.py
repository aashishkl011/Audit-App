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
from docx.text.paragraph import Paragraph
from pypdf import PdfReader

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર")

GUJ = str.maketrans("0123456789", "૦૧૨૩૪૫૬૭૮૯")
ENG = str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789")

def to_float(s):
    if not s: return 0.0
    try: return float(s.translate(ENG).replace(",", "").strip())
    except ValueError: return 0.0

def fmt(amt, dec=2):
    if abs(amt) < 0.005: amt = 0.0
    neg = amt < 0
    ip, dp = f"{abs(amt):.{dec}f}".split(".")
    if len(ip) > 3:
        last3, rest, g = ip[-3:], ip[:-3], []
        while len(rest) > 2:
            g.insert(0, rest[-2:])
            rest = rest[:-2]
        if rest: g.insert(0, rest)
        ip = ",".join(g) + "," + last3
    res = f"{ip}.{dp}".translate(GUJ)
    return f"-{res}" if neg else res

def parse_pdf(pdf_bytes):
    txt = "\n".join(p.extract_text() or "" for p in PdfReader(io.BytesIO(pdf_bytes)).pages)
    gp = re.search(r"(?:ગૃપ\s*)?ગ્રામ\s*પં[^\s]{1,5}ત\s*[:\-–]?\s*([^\s,।\n]+)", txt)
    tk = re.search(r"તા[^\s]{1,4}ક[ોાે]\s*[:\-–]?\s*([^\s,।\n]+)", txt)
    ds = re.search(r"[જજી][^\s]{1,5}લ[ોાે]\s*[:\-–]?\s*([^\s,।\n]+)", txt)

    def grab(pat):
        m = re.search(pat + r"[^\d૦-૯\n]{0,45}([\d૦-૯,]+(?:\.\d{1,2})?)", txt, re.I)
        return to_float(m.group(1)) if m else 0.0

    op = grab(r"(?:ઉ[ઘધ][ડદ]તી\s*[સસી]ી?લક|ઉ\s*\.\s*[સસી]ી?\s*\.?|ugha?d[ai]ti\s*sil[ae]k|opening\s*bal(?:ance)?|o\s*\.\s*b\s*\.?)")
    intr = grab(r"(?:(?:બે[ંન્]ક\s*)?વ્?\s*યાજ(?:\s*ની\s*આવક|\s*આવક|\s*જમા)?|bank\s*interest|interest)")
    ti = grab(r"(?:કુલ\s*આવક|total\s*income|total\s*receipt)")
    gr = grab(r"(?:ગ્રાન્ટ|અનુદાન|grant)")
    if ti > 0 and intr == 0:
        nums = [to_float(x) for x in re.findall(r"[\d૦-૯,]+\.\d{2}", txt)]
        for n in nums:
            if 0 < n < ti and any(abs(x - round(ti - n, 2)) < 0.05 for x in nums):
                intr, gr = min(n, round(ti - n, 2)), max(n, round(ti - n, 2))
                break
    if gr == 0 and ti > 0: gr = max(0.0, ti - intr)
    exp = grab(r"(?:કુલ\s*ખર્ચ|total\s*exp(?:ense|enditure)?)")
    cl = grab(r"(?:બં[ધઘ]\s*[સસી]ી?લક|બં?\s*\.\s*[સસી]ી?\s*\.?|bandh\s*sil[ae]k|closing\s*bal(?:ance)?|c\s*\.\s*b\s*\.?)")
    return {"gp": gp.group(1).strip() if gp else "", "tk": tk.group(1).strip() if tk else "",
            "ds": ds.group(1).strip() if ds else "", "op": op, "intr": intr, "gr": gr, "ti": ti, "exp": exp, "cl": cl}

st.subheader("૧. PDF ફાઈલ અપલોડ કરો")
src_pdf = st.file_uploader("વાર્ષિક સરવૈયુ PDF પસંદ કરો", type=["pdf"])
d = parse_pdf(src_pdf.getvalue()) if src_pdf else {"gp":"","tk":"","ds":"","op":0.0,"intr":0.0,"gr":0.0,"ti":0.0,"exp":0.0,"cl":0.0}
if src_pdf: st.success("✅ PDF વંચાઈ ગઈ છે!")

st.subheader("૨. ગ્રામ પંચાયત, તાલુકો અને જિલ્લો")
c1, c2, c3 = st.columns(3)
gp_val = c1.text_input("ગ્રામ પંચાયત:", value=d["gp"])
tk_val = c2.text_input("તાલુકો:", value=d["tk"])
ds_val = c3.text_input("જિલ્લો:", value=d["ds"])

st.subheader("૩. રોજમેળ / સરવૈયાની રકમ")
a1, a2, a3, a4 = st.columns(4)
op_val = a1.number_input("ઉઘડતી સિલક ( ):", value=d["op"], step=100.0, format="%.2f")
intr_val = a2.number_input("વ્યાજ { }:", value=d["intr"], step=10.0, format="%.2f")
oth_val = a3.number_input("અન્ય આવક:", value=0.0, step=10.0, format="%.2f")
def_gr = round(d["ti"] - intr_val - oth_val, 2) if (d["ti"] > 0 and (intr_val + oth_val) <= d["ti"]) else d["gr"]
gr_val = a4.number_input("ગ્રાન્ટ:", value=def_gr, step=100.0, format="%.2f")

b1, b2, b3, b4 = st.columns(4)
ti_val = b1.number_input("કુલ આવક (ગ્રાન્ટ+વ્યાજ+અન્ય):", value=intr_val + gr_val + oth_val, step=100.0, format="%.2f")
gt_val = b2.number_input("કુલ એકંદરે (( )):", value=op_val + ti_val, step=100.0, format="%.2f")
exp_val = b3.number_input("કુલ ખર્ચ {{ }}:", value=d["exp"], step=100.0, format="%.2f")
cl_val = b4.number_input("બંધ સિલક []:", value=(gt_val - exp_val) if (gt_val > 0 or exp_val > 0) else d["cl"], step=100.0, format="%.2f")

st.subheader("૪. ફકરા નં. ૪ ટેબલ (ઈ-ગ્રામ સ્વરાજ કેશબુક મુજબ)")
use_p4 = st.checkbox("ફકરા નં. ૪ નું તફાવત પત્રક અપડેટ કરો", value=True)
if use_p4:
    e1, e2, e3, e4 = st.columns(4)
    eg_op = e1.number_input("ઈ-ગ્રામ ઉઘડતી સિલક:", value=0.0, step=100.0, format="%.2f")
    eg_intr = e2.number_input("ઈ-ગ્રામ વ્યાજ:", value=0.0, step=10.0, format="%.2f")
    eg_gr = e3.number_input("ઈ-ગ્રામ ગ્રાન્ટ:", value=0.0, step=100.0, format="%.2f")
    eg_exp = e4.number_input("ઈ-ગ્રામ ખર્ચ:", value=0.0, step=100.0, format="%.2f")
    eg_tot, eg_cl = eg_op + eg_intr + eg_gr, (eg_op + eg_intr + eg_gr) - eg_exp
else:
    eg_op = eg_intr = eg_gr = eg_exp = eg_tot = eg_cl = 0.0

st.subheader("૫. Word ફાઈલ (.docx) અપલોડ કરો")
word_file = st.file_uploader("તમારી Word ફાઈલ પસંદ કરો", type=["docx"])

def rep_span(p, s, e, txt):
    pos = 0
    for r in p.runs:
        rl = len(r.text)
        rs, re_ = pos, pos + rl
        pos = re_
        if re_ <= s or rs >= e: continue
        ls, le = max(0, s - rs), min(rl, e - rs)
        r.text = (r.text[:ls] + txt + r.text[le:]) if rs <= s else (r.text[:ls] + r.text[le:])

def sub_r(p, pat, grp, txt):
    full = "".join(r.text for r in p.runs)
    for m in reversed(list(re.finditer(pat, full))):
        s, e = m.span(grp)
        rep_span(p, s, e, txt)

def set_cell(cell, txt):
    if not cell.paragraphs:
        cell.text = txt
        return
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = txt
        for r in p.runs[1:]: r.text = ""
    else:
        p.text = txt
    for ep in cell.paragraphs[1:]:
        for r in ep.runs: r.text = ""

def build_docx(doc_bytes, gp, tk, ds, v, p4):
    doc = Document(io.BytesIO(doc_bytes))
    np = r"[\d૦-૯,]+\.\d{1,2}"
    br = [
        (rf"\(\(({np})\)\)", v["gt"]), (rf"\{{\{{({np})\}}\}}", v["exp"]), (rf"\[\[({np})\]\]", v["cl"]),
        (rf"(?<!\()\((?!\()({np})\)(?!\))", v["op"]), (rf"(?<!\{{)\{{(?!\{{)({np})\}}(?!\}})", v["intr"]),
        (rf"(?<!\[)\[(?!\[)({np})\](?!\])", v["gr"]),
    ]
    tv = [
        ("૧૫,૧૭,૦૭૨.૦૦", v["op"]), ("૩૬,૧૮૬.૦૦", v["intr"]), ("૧૪,૧૬,૭૪૧.૦૦", v["gr"]),
        ("૧૪,૫૨,૯૨૭.૦૦", v["ti"]), ("૨૯,૬૯,૯૯૯.૦૦", v["gt"]), ("૧૩,૯૧,૩૬૧.૦૦", v["exp"]),
        ("૧૩,૯૧,૩૬૧.૦", v["exp1"]), ("૧૫,૭૮,૬૩૮.૦૦", v["cl"]),
    ]

    sp = r"[\s\u00a0\u200b-\u200d]"
    # ફક્ત "જિલ્લો" અથવા "જીલ્લો" પછીનો શબ્દ જ બદલશે (જિલ્લા કે કલેકટરશ્રીને નહીં અડે)
    jillo_pat = rf"([જજી]િલ[\u0acd\u200c\u200d]*લો{sp}*[:\-–]?{sp}*)([^\s\u00a0,।\n]+)"

    def proc(p, in_t=False):
        if not p.runs: return
        if gp:
            sub_r(p, rf"((?:ગૃપ{sp}*)?ગ્રામ{sp}*પં[^\s\u00a0]{{1,5}}ત{sp}*[:\-–]?{sp}*)([^\s\u00a0,।\n]+)", 2, gp)
        if tk:
            # ફક્ત "તાલુકો" પછીનો શબ્દ જ બદલશે ("તાલુકા વિકાસ અધિકારીશ્રી" ને નહીં અડે)
            sub_r(p, rf"(તાલુકો{sp}*[:\-–]?{sp}*)([^\s\u00a0,।\n]+)", 2, tk)
        if ds:
            sub_r(p, jillo_pat, 2, ds)
        for pat, val in br:
            sub_r(p, pat, 1, val)
        if in_t:
            for o, val in tv:
                sub_r(p, rf"({re.escape(o)})", 1, val)

    for p in doc.paragraphs: proc(p, False)
    for t in doc.tables:
        hdr = " ".join(c.text.strip() for c in t.rows[0].cells) if t.rows else ""
        if "રોજમેળ" in hdr and "સ્વરાજ" in hdr and p4:
            for row in t.rows[1:]:
                if len(row.cells) >= 4:
                    lbl = row.cells[0].text.strip()
                    k = "op" if ("ઉઘડતી" in lbl or "ઉધડતી" in lbl) else "intr" if "વ્યાજ" in lbl else "gr" if "ગ્રાન્ટ" in lbl else "tot" if "કુલ" in lbl else "exp" if "ખર્ચ" in lbl else "cl" if "બંધ" in lbl else None
                    if k:
                        rv, ev = p4[k]
                        set_cell(row.cells[1], fmt(rv))
                        set_cell(row.cells[2], fmt(ev))
                        set_cell(row.cells[3], fmt(rv - ev))
        else:
            for r in t.rows:
                for c in r.cells:
                    for p in c.paragraphs: proc(p, True)
    for s in doc.sections:
        for p in s.header.paragraphs: proc(p, False)
        for p in s.footer.paragraphs: proc(p, False)
    for txbx_p in doc.element.xpath(".//w:txbxContent//w:p"):
        proc(Paragraph(txbx_p, doc), False)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

if word_file is not None and st.button("⚡ Word ફાઈલ અપડેટ કરો અને ડાઉનલોડ કરો"):
    v = {"op": fmt(op_val), "intr": fmt(intr_val), "gr": fmt(gr_val), "ti": fmt(ti_val),
         "gt": fmt(gt_val), "exp": fmt(exp_val), "exp1": fmt(exp_val, 1), "cl": fmt(cl_val)}
    p4 = {"op": (op_val, eg_op), "intr": (intr_val, eg_intr), "gr": (gr_val + oth_val, eg_gr),
          "tot": (gt_val, eg_tot), "exp": (exp_val, eg_exp), "cl": (cl_val, eg_cl)} if use_p4 else None
    res = build_docx(word_file.getvalue(), gp_val, tk_val, ds_val, v, p4)
    st.success("✅ ફાઈલ તૈયાર છે!")
    st.download_button("📥 Word ફાઈલ ડાઉનલોડ કરો", res, f"{gp_val or 'Updated'}_Audit_Report.docx",
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
