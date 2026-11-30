import sys
import os
import subprocess

os.makedirs("/tmp/pkgs", exist_ok=True)
sys.path.insert(0, "/tmp/pkgs")
try:
    from docx import Document
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--target=/tmp/pkgs", "python-docx"])
    from docx import Document

import streamlit as st
import urllib.request
import urllib.parse
import urllib.error
import base64
import json
import re
import io
import time

st.set_page_config(page_title="Audit Report Auto-Filler", page_icon="📄", layout="centered")
st.title("📄 ઓડિટ રિપોર્ટ ઓટો-ફિલર (Step 1: ગ્રામ પંચાયત, તાલુકો, જિલ્લો)")

# 1. Free Gemini API Key Input
api_key = st.text_input("🔑 તમારી Free Gemini API Key અહીં નાખો (પેસ્ટ કરીને Enter દબાવો):", type="password")

# 2. Upload Source PDF or Photo
st.subheader("૧. માહિતી વાળી PDF અથવા ફોટો અપલોડ કરો")
source_file = st.file_uploader("વાર્ષિક સરવૈયુ PDF અથવા ફોટો પસંદ કરો", type=["pdf", "jpg", "jpeg", "png"])

def call_gemini_rest(api_key, file_bytes, mime_type, prompt_text):
    sub = "generativelanguage"
    dom = "googleapis.com"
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
    
    # જો એક મોડેલ વ્યસ્ત (503) હોય તો તરત જ બીજું મોડેલ ટ્રાય કરશે
    models_to_try = [
        "gemini-2.0-flash",
        "gemini-2.5-flash",
        "gemini-2.0-flash-lite",
        "gemini-flash-latest"
    ]
    last_error = None
    
    for model_name in models_to_try:
        url = f"https://{sub}.{dom}/v1beta/models/{model_name}:generateContent?key={api_key}"
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                result = json.loads(resp.read().decode("utf-8"))
                return result["candidates"][0]["content"]["parts"][0]["text"]
        except urllib.error.HTTPError as e:
            err_body = e.read().decode("utf-8", errors="ignore")
            last_error = f"HTTP {e.code}: {err_body}"
            # 404 (ન મળ્યું), 503 (સર્વર વ્યસ્ત), 429 (લિમિટ) હોય તો આગળનું મોડેલ વાપરશે
            if e.code in (404, 503, 429, 500):
                time.sleep(1)
                continue
            else:
                raise Exception(last_error)
        except Exception as e:
            last_error = str(e)
            continue
                
    raise Exception(last_error or "બધા સર્વર વ્યસ્ત છે, ૧૦ સેકન્ડ પછી ફરી પ્રયત્ન કરો.")

def search_internet_for_location(gp_name):
    """ઈન્ટરનેટ (OpenStreetMap) પરથી ગામ/ગ્રામ પંચાયતનો તાલુકો અને જિલ્લો શોધવા માટે"""
    try:
        query = urllib.parse.quote(f"{gp_name}, Gujarat, India")
        sub = "nominatim"
        dom = "openstreetmap.org"
        url = f"https://{sub}.{dom}/search?q={query}&format=json&addressdetails=1&limit=1&accept-language=gu"
        req = urllib.request.Request(url, headers={"User-Agent": "GujaratAuditHelper/1.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            if data:
                addr = data[0].get("address", {})
                taluka = addr.get("county") or addr.get("suburb") or addr.get("town") or ""
                district = addr.get("state_district") or addr.get("city") or ""
                taluka = taluka.replace("તાલુકો", "").replace("Taluka", "").strip()
                district = district.replace("જિલ્લો", "").replace("જીલ્લો", "").replace("District", "").strip()
                return taluka, district
    except Exception:
        pass
    return "", ""

if source_file and api_key:
    if st.button("🤖 AI અને ઈન્ટરનેટ વડે ગ્રામ પંચાયત, તાલુકો અને જિલ્લો શોધો"):
        with st.spinner("ફાઈલ વાંચીને ઈન્ટરનેટ પરથી તાલુકો અને જિલ્લો શોધી રહ્યા છીએ..."):
            try:
                prompt = """
                You are an expert Gujarat Gram Panchayat Audit assistant.
                Look at this document/image carefully.
                1. Find the Gram Panchayat name (ગ્રામ પંચાયત / ગૃપ ગ્રામ પંચાયત). Remove words like 'ગૃપ ગ્રામ પંચાયત' or 'ગ્રામ પંચાયત' and give only the village/panchayat name (e.g. ગોદડીયા).
                2. Find the Taluka (તાલુકો) and District (જિલ્લો) if written in the document.
                3. If Taluka or District is NOT written in the document, use your knowledge of Gujarat villages and Gram Panchayats to find the exact Taluka and District.
                
                Return ONLY a valid JSON object in Gujarati script:
                {
                    "gram_panchayat": "ગોદડીયા",
                    "taluka": "વઘઈ",
                    "district": "ડાંગ"
                }
                """
                raw_json = call_gemini_rest(api_key.strip(), source_file.getvalue(), source_file.type, prompt)
                data = json.loads(raw_json)
                
                gp = data.get("gram_panchayat", "").strip()
                taluka = data.get("taluka", "").strip()
                district = data.get("district", "").strip()
                
                if gp and (not taluka or not district):
                    net_taluka, net_district = search_internet_for_location(gp)
                    if not taluka:
                        taluka = net_taluka
                    if not district:
                        district = net_district

                st.session_state["gp"] = gp
                st.session_state["taluka"] = taluka
                st.session_state["district"] = district
                st.success("✅ વિગતો સફળતાપૂર્વક મળી ગઈ છે!")
            except Exception as e:
                st.error(f"ભૂલ આવી: {e}")
elif source_file and not api_key:
    st.warning("👆 ઉપરના ખાનામાં API Key પેસ્ટ કરીને **Enter** દબાવો.")

st.divider()

# 3. Verify / Edit Extracted Values
st.subheader("૨. શોધાયેલી વિગતો ચકાસો (આપોઆપ ભરાશે)")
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
