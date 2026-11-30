import sys, os, subprocess, re, io, ssl, urllib.request, urllib.parse

os.makedirs("/tmp/pkgs", exist_ok=True)
sys.path.insert(0, "/tmp/pkgs")
for pkg, mod in [
    ("python-docx", "docx"),
    ("pypdf", "pypdf"),
    ("beautifulsoup4", "bs4"),
    ("google-transliteration-api", "google.transliteration"),
]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--target=/tmp/pkgs", pkg])

import streamlit as st
from docx import Document
from docx.text.paragraph import Paragraph
from pypdf import PdfReader
from bs4 import BeautifulSoup
from google.transliteration import transliterate_text

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર (Step 1 + 2 + 3)")

GUJ = str.maketrans("0123456789", "૦૧૨૩૪૫૬૭૮૯")
ENG = str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789")

def to_float(s):
    if not s:
        return 0.0
    try:
        return float(re.sub(r"[^\d.\-]", "", s.translate(ENG)))
    except ValueError:
        return 0.0

def fmt(amt, dec=2):
    if abs(amt) < 0.005:
        amt = 0.0
    neg = amt < 0
    ip, dp = f"{abs(amt):.{dec}f}".split(".")
    if len(ip) > 3:
        last3, rest, g = ip[-3:], ip[:-3], []
        while len(rest) > 2:
            g.insert(0, rest[-2:])
            rest = rest[:-2]
        if rest:
            g.insert(0, rest)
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
    if gr == 0 and ti > 0:
        gr = max(0.0, ti - intr)
    exp = grab(r"(?:કુલ\s*ખર્ચ|total\s*exp(?:ense|enditure)?)")
    cl = grab(r"(?:બં[ધઘ]\s*[સસી]ી?લક|બં?\s*\.\s*[સસી]ી?\s*\.?|bandh\s*sil[ae]k|closing\s*bal(?:ance)?|c\s*\.\s*b\s*\.?)")
    return {
        "gp": gp.group(1).strip() if gp else "",
        "tk": tk.group(1).strip() if tk else "",
        "ds": ds.group(1).strip() if ds else "",
        "op": op,
        "intr": intr,
        "gr": gr,
        "ti": ti,
        "exp": exp,
        "cl": cl,
    }

def fetch_html(url):
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, context=ctx, timeout=20) as resp:
        return resp.read().decode("utf-8", errors="ignore")

def guj_vars(word):
    if not word:
        return []
    try:
        eng = transliterate_text(word, lang_code="en").lower().strip()
    except Exception:
        eng = word.lower().strip()
    v = {eng, word.lower().strip(), eng.replace("iya", "ia"), eng.replace("v", "w"), eng.replace("w", "v")}
    return [x for x in v if x]

def parse_egram(html):
    soup = BeautifulSoup(html, "html.parser")
    text = soup.get_text(" ", strip=True)
    ob_m = re.search(r"Opening\s*Balance\s*[:\-]?\s*([\d,]+\.\d{2})", text, re.I)
    ob = to_float(ob_m.group(1)) if ob_m else 0.0
    rec = rec_c = ob_c = pay = pay_c = 0.0
    for tr in soup.find_all("tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
        if cells and cells[0].lower() == "total" and len(cells) >= 6:
            rec = to_float(cells[1])
            rec_c = to_float(cells[2])
            ob_c = to_float(cells[3])
            pay = to_float(cells[4])
            pay_c = to_float(cells[5])
            break
    return {
        "op": ob,
        "intr": 0.0,
        "gr": round(rec - rec_c - ob_c, 2),
        "exp": round(pay - pay_c, 2),
    }

def crawl_egram(url, gp_g, tk_g):
    html = fetch_html(url)
    if "Month Wise Payment and Receipt Statement" in html or "Opening Balance" in html:
        return parse_egram(html), url
    gp_v, tk_v = guj_vars(gp_g), guj_vars(tk_g)
    soup = BeautifulSoup(html, "html.parser")

    def find_lnk(s, targets, base):
        for a in s.find_all("a", href=True):
            if any(t in a.get_text(" ", strip=True).lower() for t in targets):
                return urllib.parse.urljoin(base, a["href"])
        return None

    gp_u = find_lnk(soup, gp_v, url)
    if gp_u:
        return parse_egram(fetch_html(gp_u)), gp_u
    tk_u = find_lnk(soup, tk_v, url)
    if tk_u:
        gp_u = find_lnk(BeautifulSoup(fetch_html(tk_u), "html.parser"), gp_v, tk_u)
        if gp_u:
            return parse_egram(fetch_html(gp_u)), gp_u
    raise Exception(f"'{tk_g}' / '{gp_g}' લિંક મળી નહીં.")

st.subheader("૧. PDF ફાઈલ અપલોડ કરો")
src_pdf = st.file_uploader("વાર્ષિક સરવૈયુ PDF પસંદ કરો", type=["pdf"])
empty_d = {"gp": "", "tk": "", "ds": "", "op": 0.0, "intr": 0.0, "gr": 0.0, "ti": 0.0, "exp": 0.0, "cl": 0.0}
d = parse_pdf(src_pdf.getvalue()) if src_pdf else empty_d
if src_pdf:
    st.success("✅ PDF વંચાઈ ગઈ છે!")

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
cl_val = b4.number_input("બંધ સિલક [[]]:", value=(gt_val - exp_val) if (gt_val > 0 or exp_val > 0) else d["cl"], step=100.0, format="%.2f")

st.subheader("૪. ઈ-ગ્રામ સ્વરાજ વેબસાઈટ પરથી વિગત લાવો (Step 3)")
egram_url = st.text_input(
    "eGramSwaraj લિંક:",
    value="https://egramswaraj.gov.in",
)
col_btn, col_html = st.columns(2)
with col_btn:
    if st.button("🌐 eGramSwaraj પરથી રકમ લાવો"):
        with st.spinner("શોધી રહ્યા છીએ..."):
            try:
                eg_res, f_url = crawl_egram(egram_url.strip(), gp_val, tk_val)
                st.session_state["eg_op"] = eg_res["op"]
                st.session_state["eg_gr"] = eg_res["gr"]
                st.session_state["eg_exp"] = eg_res["exp"]
                st.success(f"✅ મળી ગયું! ({f_url})")
            except Exception as e:
                st.error(f"સીધું ન ખૂલ્યું ({e}). બાજુમાં HTML ફાઈલ અપલોડ કરો.")
with col_html:
    saved_html = st.file_uploader("અથવા સેવ કરેલ HTML પેજ અપલોડ કરો", type=["html", "htm"])
    if saved_html is not None:
        eg_res = parse_egram(saved_html.getvalue().decode("utf-8", errors="ignore"))
        st.session_state["eg_op"] = eg_res["op"]
        st.session_state["eg_gr"] = eg_res["gr"]
        st.session_state["eg_exp"] = eg_res["exp"]
        st.success("✅ HTML માંથી રકમ ગણાઈ ગઈ!")

use_p4 = st.checkbox("ફકરા નં. ૪ નું તફાવત પત્રક અપડેટ કરો", value=True)
if use_p4:
    e1, e2, e3, e4 = st.columns(4)
    eg_op = e1.number_input("ઈ-ગ્રામ ઉઘડતી સિલક:", value=st.session_state.get("eg_op", 0.0), step=100.0, format="%.2f")
    eg_intr = e2.number_input("ઈ-ગ્રામ વ્યાજ:", value=0.0, step=10.0, format="%.2f")
    eg_gr = e3.number_input("ઈ-ગ્રામ ગ્રાન્ટ:", value=st.session_state.get("eg_gr", 0.0), step=100.0, format="%.2f")
    eg_exp = e4.number_input("ઈ-ગ્રામ ખર્ચ:", value=st.session_state.get("eg_exp", 0.0), step=100.0, format="%.2f")
    eg_tot = round(eg_op + eg_intr + eg_gr, 2)
    eg_cl = round(eg_tot - eg_exp, 2)
    st.info(f"**ઈ-ગ્રામ કુલ:** {fmt(eg_tot)}  |  **ઈ-ગ્રામ બંધ સિલક:** {fmt(eg_cl)}")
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
        if re_ <= s or rs >= e:
            continue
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
for r in p.runs[1:]:
r.text = ""
else:
p.text = txt
for ep in cell.paragraphs[1:]:
for r in ep.runs:
r.text = ""
def build_docx(doc_bytes, gp, tk, ds, v, p4):
doc = Document(io.BytesIO(doc_bytes))
np = r"[\d૦-૯,]+.\d{1,2}"
br = [
(r"\x28\x28(" + np + r")\x29\x29", v["gt"]),
(r"\x7b\x7b(" + np + r")\x7d\x7d", v["exp"]),
(r"\x5b\x5b(" + np + r")\x5d\x5d", v["cl"]),
(r"(?<!\x28)\x28(?!\x28)(" + np + r")\x29(?!\x29)", v["op"]),
(r"(?<!\x7b)\x7b(?!\x7b)(" + np + r")\x7d(?!\x7d)", v["intr"]),
(r"(?<!\x5b)\x5b(?!\x5b)(" + np + r")\x5d(?!\x5d)", v["gr"]),
]
tv = [
("૧૫,૧૭,૦૭૨.૦૦", v["op"]),
("૩૬,૧૮૬.૦૦", v["intr"]),
("૧૪,૧૬,૭૪૧.૦૦", v["gr"]),
("૧૪,૫૨,૯૨૭.૦૦", v["ti"]),
("૨૯,૬૯,૯૯૯.૦૦", v["gt"]),
("૧૩,૯૧,૩૬૧.૦૦", v["exp"]),
("૧૩,૯૧,૩૬૧.૦", v["exp1"]),
("૧૫,૭૮,૬૩૮.૦૦", v["cl"]),
]
sp = r"[\s\u00a0\u200b-\u200d]"
jillo_pat = rf"([જજી]િલ[\u0acd\u200c\u200d]લો{sp}[:-–]?{sp}*)([^\s\u00a0,।\n]+)"
def proc(p, in_t=False):
if not p.runs:
return
if gp:
sub_r(p, rf"((?:ગૃપ{sp})?ગ્રામ{sp}પં[^\s\u00a0]{{1,5}}ત{sp}[:-–]?{sp})([^\s\u00a0,।\n]+)", 2, gp)
if tk:
sub_r(p, rf"(તાલુકો{sp}[:-–]?{sp})([^\s\u00a0,।\n]+)", 2, tk)
if ds:
sub_r(p, jillo_pat, 2, ds)
for pat, val in br:
sub_r(p, pat, 1, val)
if in_t:
for o, val in tv:
sub_r(p, rf"({re.escape(o)})", 1, val)
for p in doc.paragraphs:
proc(p, False)
for t in doc.tables:
hdr = " ".join(c.text.strip() for c in t.rows[0].cells) if t.rows else ""
if "રોજમેળ" in hdr and "સ્વરાજ" in hdr and p4:
for row in t.rows[1:]:
if len(row.cells) >= 4:
lbl = row.cells[0].text.strip()
k = (
"op" if ("ઉઘડતી" in lbl or "ઉધડતી" in lbl)
else "intr" if "વ્યાજ" in lbl
else "gr" if "ગ્રાન્ટ" in lbl
else "tot" if "કુલ" in lbl
else "exp" if "ખર્ચ" in lbl
else "cl" if "બંધ" in lbl
else None
)
if k:
rv, ev = p4[k]
set_cell(row.cells[1], fmt(rv))
set_cell(row.cells[2], fmt(ev))
set_cell(row.cells[3], fmt(rv - ev))
else:
for r in t.rows:
for c in r.cells:
for p in c.paragraphs:
proc(p, True)
for s in doc.sections:
for p in s.header.paragraphs:
proc(p, False)
for p in s.footer.paragraphs:
proc(p, False)
for txbx_p in doc.element.xpath(".//w:txbxContent//w:p"):
proc(Paragraph(txbx_p, doc), False)
out = io.BytesIO()
doc.save(out)
return out.getvalue()
if word_file is not None and st.button("⚡ Word ફાઈલ અપડેટ કરો અને ડાઉનલોડ કરો"):
v = {
"op": fmt(op_val),
"intr": fmt(intr_val),
"gr": fmt(gr_val),
"ti": fmt(ti_val),
"gt": fmt(gt_val),
"exp": fmt(exp_val),
"exp1": fmt(exp_val, 1),
"cl": fmt(cl_val),
}
p4 = {
"op": (op_val, eg_op),
"intr": (intr_val, eg_intr),
"gr": (gr_val + oth_val, eg_gr),
"tot": (gt_val, eg_tot),
"exp": (exp_val, eg_exp),
"cl": (cl_val, eg_cl),
} if use_p4 else None
res = build_docx(word_file.getvalue(), gp_val, tk_val, ds_val, v, p4)
st.success("✅ ફાઈલ તૈયાર છે!")
st.download_button(
"📥 Word ફાઈલ ડાઉનલોડ કરો",
res,
f"{gp_val or 'Updated'}_Audit_Report.docx",
"application/vnd.openxmlformats-officedocument.wordprocessingml.document",
)
