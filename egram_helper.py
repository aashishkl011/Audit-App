import re, io, ssl, urllib.request, urllib.parse
from docx import Document
from docx.text.paragraph import Paragraph
from pypdf import PdfReader
from bs4 import BeautifulSoup

GUJ = str.maketrans("0123456789", "૦૧૨૩૪૫૬૭૮૯")
ENG = str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789")

# Built-in Gujarati -> English phonetic map (zero external library needed)
GUJ_MAP = {
    "અ":"a","આ":"a","ઇ":"i","ઈ":"i","ઉ":"u","ઊ":"u","એ":"e","ઐ":"ai","ઓ":"o","ઔ":"au",
    "ક":"k","ખ":"kh","ગ":"g","ઘ":"gh","ચ":"ch","છ":"chh","જ":"j","ઝ":"jh",
    "ટ":"t","ઠ":"th","ડ":"d","ઢ":"dh","ણ":"n","ત":"t","થ":"th","દ":"d","ધ":"dh","ન":"n",
    "પ":"p","ફ":"f","બ":"b","ભ":"bh","મ":"m","ય":"y","ર":"r","લ":"l","વ":"v","ળ":"l",
    "શ":"sh","ષ":"sh","સ":"s","હ":"h","ક્ષ":"ksh","જ્ઞ":"gn",
    "ા":"a","િ":"i","ી":"i","ુ":"u","ૂ":"u","ે":"e","ૈ":"ai","ો":"o","ૌ":"au","ં":"n","ઃ":"h","્":""
}
VOWEL_SIGNS = {"ા","િ","ી","ુ","ૂ","ે","ૈ","ો","ૌ","્"}
CONSONANTS = set("કખગઘચછજઝટઠડઢણતથદધનપફબભમયરલવળશષસહ")

def guj_to_eng_phonetic(text):
    out = list()
    chars = list(text)
    for i, ch in enumerate(chars):
        nxt = chars[i + 1] if i + 1 < len(chars) else ""
        if ch in CONSONANTS:
            out.append(GUJ_MAP.get(ch, ""))
            if nxt not in VOWEL_SIGNS and i + 1 < len(chars):
                out.append("a")
        else:
            out.append(GUJ_MAP.get(ch, ch))
    return "".join(out).lower().strip()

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
        last3, rest, g = ip[-3:], ip[:-3], list()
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
        "op": op, "intr": intr, "gr": gr, "ti": ti, "exp": exp, "cl": cl,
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
        return list()
    eng = guj_to_eng_phonetic(word)
    v = {eng, word.lower().strip(), eng.replace("iya", "ia"), eng.replace("v", "w"), eng.replace("w", "v"), eng.replace("gh", "g")}
    return [x for x in v if x]

def parse_egram(html):
    soup = BeautifulSoup(html, "html.parser")
    text = soup.get_text(" ", strip=True)
    ob_m = re.search(r"Opening\s*Balance\s*[:\-]?\s*([\d,]+\.\d{2})", text, re.I)
    ob = to_float(ob_m.group(1)) if ob_m else 0.0
    rec = rec_c = ob_c = pay = pay_c = 0.0
    for tr in soup.find_all("tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
        if next(iter(cells), "").lower() == "total" and len(cells) >= 6:
            _, c_rec, c_recc, c_obc, c_pay, c_payc = cells[:6]
            rec, rec_c, ob_c, pay, pay_c = to_float(c_rec), to_float(c_recc), to_float(c_obc), to_float(c_pay), to_float(c_payc)
            break
    return {"op": ob, "intr": 0.0, "gr": round(rec - rec_c - ob_c, 2), "exp": round(pay - pay_c, 2)}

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
    pars = list(cell.paragraphs)
    if not pars:
        cell.text = txt
        return
    first_p = next(iter(pars))
    runs = list(first_p.runs)
    if runs:
        for idx, r in enumerate(runs):
            r.text = txt if idx == 0 else ""
    else:
        first_p.text = txt
    for idx, ep in enumerate(pars):
        if idx > 0:
            for r in ep.runs:
                r.text = ""

def build_docx(doc_bytes, gp, tk, ds, v, p4):
    doc = Document(io.BytesIO(doc_bytes))
    np = r"[\d૦-૯,]+\.\d{1,2}"
    br = [
        (r"\x28\x28(" + np + r")\x29\x29", v["gt"]),
        (r"\x7b\x7b(" + np + r")\x7d\x7d", v["exp"]),
        (r"\x5b\x5b(" + np + r")\x5d\x5d", v["cl"]),
        (r"(?<!\x28)\x28(?!\x28)(" + np + r")\x29(?!\x29)", v["op"]),
        (r"(?<!\x7b)\x7b(?!\x7b)(" + np + r")\x7d(?!\x7d)", v["intr"]),
        (r"(?<!\x5b)\x5b(?!\x5b)(" + np + r")\x5d(?!\x5d)", v["gr"]),
    ]
    tv = [
        ("૧૫,૧૭,૦૭૨.૦૦", v["op"]), ("૩૬,૧૮૬.૦૦", v["intr"]), ("૧૪,૧૬,૭૪૧.૦૦", v["gr"]),
        ("૧૪,૫૨,૯૨૭.૦૦", v["ti"]), ("૨૯,૬૯,૯૯૯.૦૦", v["gt"]), ("૧૩,૯૧,૩૬૧.૦૦", v["exp"]),
        ("૧૩,૯૧,૩૬૧.૦", v["exp1"]), ("૧૫,૭૮,૬૩૮.૦૦", v["cl"]),
    ]
    sp = r"[\s\u00a0\u200b-\u200d]"
    jillo_pat = rf"([જજી]િલ[\u0acd\u200c\u200d]*લો{sp}*[:\-–]?{sp}*)([^\s\u00a0,।\n]+)"

    def proc(p, in_t=False):
        if not p.runs:
            return
        if gp:
            sub_r(p, rf"((?:ગૃપ{sp}*)?ગ્રામ{sp}*પં[^\s\u00a0]{{1,5}}ત{sp}*[:\-–]?{sp}*)([^\s\u00a0,।\n]+)", 2, gp)
        if tk:
            sub_r(p, rf"(તાલુકો{sp}*[:\-–]?{sp}*)([^\s\u00a0,।\n]+)", 2, tk)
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
        rows = list(t.rows)
        hdr = " ".join(c.text.strip() for c in next(iter(rows)).cells) if rows else ""
        if "રોજમેળ" in hdr and "સ્વરાજ" in hdr and p4:
            for r_idx, row in enumerate(rows):
                if r_idx == 0:
                    continue
                cells = list(row.cells)
                if len(cells) >= 4:
                    c_lbl, c_roj, c_eg, c_diff = cells[:4]
                    lbl = c_lbl.text.strip()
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
                        set_cell(c_roj, fmt(rv))
                        set_cell(c_eg, fmt(ev))
                        set_cell(c_diff, fmt(rv - ev))
        else:
            for r in rows:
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
