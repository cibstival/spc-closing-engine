
""
import os, re, sys, glob, json, hashlib, subprocess, tempfile

HERE = os.path.join(sys._MEIPASS, "변환기") if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
CACHE = os.path.join(STD, "변환결과", "ocr")
if getattr(sys, "frozen", False):
    CACHE = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SPC표준화", "ocr")
PS = os.path.join(HERE, "ocr.ps1")
FEE_DOCS = re.compile(r"업무위탁|자산관리위탁|신용공여|매입약정|매입확약|매입보장|인수계약|금융자문|주관계약")

def _tesseract(png):
    ""
    import shutil
    exe = shutil.which("tesseract")
    if not exe:
        raise RuntimeError("OCR 엔진이 없습니다: Windows가 아니면 tesseract(kor)를 설치하세요.")
    langs = subprocess.run([exe, "--list-langs"], capture_output=True, text=True, errors="replace").stdout.split()
    lang = "kor+eng" if "kor" in langs else "eng"
    out = subprocess.run([exe, png, "stdout", "-l", lang, "--psm", "3"], capture_output=True, timeout=300)
    return out.stdout.decode("utf-8", "ignore")

def ocr_pdf(path, dpi=200):
    ""
    import fitz
    st = os.stat(path)
    key = hashlib.md5(f"{os.path.abspath(path)}|{st.st_mtime}|{st.st_size}".encode()).hexdigest()
    os.makedirs(CACHE, exist_ok=True)
    cf = os.path.join(CACHE, key + ".txt")
    if os.path.exists(cf):
        return open(cf, encoding="utf-8").read()
    doc = fitz.open(path)
    pages = [p.get_text() for p in doc]
    if sum(len(t.strip()) for t in pages) < 50 * len(doc):
        tmp = tempfile.mkdtemp(prefix="ocr_")
        pngs = []
        for i, p in enumerate(doc):
            f = os.path.join(tmp, f"p{i:03d}.png")
            p.get_pixmap(dpi=dpi).save(f)
            pngs.append(f)
        if os.name == "nt" and not os.environ.get("SPC_OCR") == "tesseract":
            out = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
                                  f"& '{PS}' -Paths ('{','.join(pngs)}'.Split(','))"],
                                 capture_output=True, timeout=60 * len(pngs) + 60)
            txt = out.stdout.decode("utf-8", "ignore")
            pages = [blk.split("\n", 1)[1] if "\n" in blk else "" for blk in txt.split("=====PAGE ")[1:]]
        else:
            pages = [_tesseract(f) for f in pngs]
        for f in pngs:
            os.remove(f)
        os.rmdir(tmp)
    text = "\f".join(pages)
    open(cf, "w", encoding="utf-8").write(text)
    return text

KNUM = re.compile(r"[₩\\￦]\s*([\d][\d,\.]{2,})|([\d][\d,\.]{2,})\s*\)?\s*원")

def _cycle(s):

    if re.search(r"매\s*3\s*개월|매\s*분기|3\s*개월\s*마다|매\s*[^,.%]{0,12}분기|분기\s*(동안|마다|별)", s):
        return 3
    if re.search(r"매\s*년|1\s*년\s*마다|매\s*1\s*년|연\s*1\s*회|매\s*사업\s*연도", s):
        return 12
    if re.search(r"매\s*월|매\s*1\s*개월|1\s*개월\s*마다", s):
        return 1
    if re.search(r"(만기일|지급일|상환일|발행일)\s*(\([^)]*\))?\s*마다", s):
        return 0
    if re.search(r"최초|설립|(?<!\d)1\s*회(?!\s*차)|일시", s) and not re.search(r"기준일로\s*하여|마다|매\s*[년월분]", s):
        return "일시"
    return None

def _timing(s):
    if re.search(r"선급|선취|미리|개시일에|발행일에|체결일에|발행일마다|발행일\s*및\s*(그\s*)?이후", s):
        return "선취"
    if re.search(r"후급|후취|(만기일|상환일|지급일)\s*(\([^)]*\))?\s*마다|종료일에|만기일에", s):
        return "후취"
    return None

def _name(s):
    m = re.search(r"([가-힣]{2,14}(?:수수료|보수))\s*(?:로|으로|를|을|은|는|\()", s)
    if not m:
        m2 = re.search(r"([가-힣]{2,14}(?:업무|사무|인수|매출))(?:에\s*관한|에\s*대한|의)\s*(수수료|보수)\s*(?:로|으로|를|을|은|는)", s)
        if m2 and os.environ.get("SPC_FEE_NAME_LOOSE", "1") != "0":
            return m2.group(1) + m2.group(2)
        return None
    n = m.group(1)
    return n[1:] if len(n) > 5 and n[0] in "을를은는의및가이" else n

def _amount(s):
    vals = []
    for m in KNUM.finditer(s):
        v = (m.group(1) or m.group(2)).replace(",", "").replace(".", "")
        if v.isdigit() and int(v) >= 10000:
            vals.append(int(v))
    return vals[0] if vals else None

def _rate(s):
    m = re.search(r"연\s*([\d\.]+)\s*%|([\d\.]+)\s*%", s)
    return float(m.group(1) or m.group(2)) / 100 if m else None

def fee_clauses(text, doc=""):
    ""
    text = re.sub(r"[일이삼사오육칠팔구십]+\s*\((\d+)\)", r"\1", text)
    pages = text.split("\f")
    flats = [re.sub(r"\s*\n\s*", "", pg) for pg in pages]
    starts, pos0 = [], 0
    for fl in flats:
        starts.append(pos0)
        pos0 += len(fl)
    flat = re.sub(r"(?<=[가-힣])\d{1,3}(?=[가-힣])", "", "".join(flats)) if False else "".join(flats)
    out = []
    import bisect
    for pno in [None]:
        for sent in re.split(r"(?<=다\.)|(?<=며,)|(?<=고,)|(?=\(\d+\))", flat):
            nm_ = _name(sent)
            nil = bool(nm_) and re.search(r"(?:수수료|보수)\s*(?:는|은)?\s*없는\s*것으로", sent) and os.environ.get("SPC_FEE_NIL", "1") != "0"
            if nil:
                pos = flat.find(sent)
                pno = bisect.bisect_right(starts, pos)
                out.append({"계약서": doc, "조항": f"{pno}쪽", "항목": nm_, "금액": 0, "요율": None, "주기": None, "선후취": None,
                            "부가세": None, "원문": sent.strip()[:220], "비고": "없음(약정상 수수료 없음)"})
                continue
            if not nm_ or "지급" not in sent:
                continue
            amt, rate, cyc = _amount(sent), _rate(sent), _cycle(sent)
            if amt is None and rate is None and cyc is None and "추가" not in nm_:
                continue
            pos = flat.find(sent)
            pno = bisect.bisect_right(starts, pos)
            hd = re.findall(r"\(([^()]{0,14}(?:수수료|보수|비용)[^()]{0,8})\)|제\s*(\d+)\s*조", flat[max(0, pos - 800):pos])
            art = next((f"({a})" if a else f"제{b}조" for a, b in reversed(hd)), "")
            out.append({"계약서": doc, "조항": f"{pno}쪽 {art}".strip(), "항목": nm_,
                        "금액": amt, "요율": rate if amt is None else None,
                        "주기": cyc, "선후취": _timing(sent),
                        "부가세": "포함" if re.search(r"부가가치세\s*(포함|를\s*포함)", sent) else
                        ("별도" if re.search(r"부가가치세\s*별도|부가세\s*별도", sent) else
                                  "없음" if re.search(r"부가가치세\s*없음|부가세\s*없음", sent) else None),
                        "원문": sent.strip()[:220]})
    return out

def contract_files(folder):
    fs = [f for f in glob.glob(os.path.join(folder, "**", "*.pdf"), recursive=True)
          if FEE_DOCS.search(os.path.basename(f)) and "사본" not in os.path.basename(f)]
    seen, uniq = set(), []
    for f in sorted(fs, key=lambda x: (len(x), x)):
        k = (os.path.basename(f), __import__("inputs").fsize(f, 0))
        if k not in seen:
            seen.add(k)
            uniq.append(f)
    return uniq

def contract_terms(folder):
    ""
    res, seen = [], set()
    for f in contract_files(folder):
        try:
            txt = ocr_pdf(f)
        except Exception as e:
            res.append({"계약서": os.path.basename(f), "오류": str(e)[:80]})
            continue
        for c in fee_clauses(txt, os.path.basename(f)):
            k = (c["항목"], c["금액"], c["요율"], c["주기"])
            if k not in seen:
                seen.add(k)
                res.append(c)
    return res

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    for a in sys.argv[1:]:
        items = contract_terms(a) if os.path.isdir(a) else fee_clauses(ocr_pdf(a), os.path.basename(a))
        for c in items:
            print(json.dumps(c, ensure_ascii=False))
