import sys, os, subprocess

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
from egram_helper import fmt, parse_pdf, parse_egram, crawl_egram, build_docx

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર (Step 1 + 2 + 3)")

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
cl_val = b4.number_input("બંધ સિલક:", value=(gt_val - exp_val) if (gt_val > 0 or exp_val > 0) else d["cl"], step=100.0, format="%.2f")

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

if word_file is not None and st.button("⚡ Word ફાઈલ અપડેટ કરો અને ડાઉનલોડ કરો"):
    v = {
        "op": fmt(op_val), "intr": fmt(intr_val), "gr": fmt(gr_val), "ti": fmt(ti_val),
        "gt": fmt(gt_val), "exp": fmt(exp_val), "exp1": fmt(exp_val, 1), "cl": fmt(cl_val),
    }
    p4 = {
        "op": (op_val, eg_op), "intr": (intr_val, eg_intr), "gr": (gr_val + oth_val, eg_gr),
        "tot": (gt_val, eg_tot), "exp": (exp_val, eg_exp), "cl": (cl_val, eg_cl),
    } if use_p4 else None
    res = build_docx(word_file.getvalue(), gp_val, tk_val, ds_val, v, p4)
    st.success("✅ ફાઈલ તૈયાર છે!")
    st.download_button(
        "📥 Word ફાઈલ ડાઉનલોડ કરો",
        res,
        f"{gp_val or 'Updated'}_Audit_Report.docx",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
