
""
import os, re, sys, json, glob, datetime as dt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

KNUM = {"영": 0, "일": 1, "이": 2, "삼": 3, "사": 4, "오": 5, "육": 6, "칠": 7, "팔": 8, "구": 9}

def text_of(path, max_pages=60, dpi=200):
    ""
    import contract_ocr
    return contract_ocr.ocr_pdf(path, dpi=dpi).split("\f")[:max_pages]

def _norm(t):
    t = t.replace("\\", "₩").replace("￦", "₩")
    t = re.sub(r"[ \t]+", " ", t)
    return t

def _date(s):
    m = re.search(r"(20\d\d)\s*[년.\-/]\s*(\d{1,2})\s*[월.\-/]\s*(\d{1,2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return None
    return None

def _amount(s):
    ""
    vals = [int(x.replace(",", "")) for x in re.findall(r"(?<![\d.])(\d{1,3}(?:,\d{3}){2,})(?![\d,])", s)]
    return max(vals) if vals else None

def _rate(s):
    ""
    m = re.search(r"연\s*(\d{1,4}(?:\.\d{1,4})?)\s*%", s) or re.search(r"(\d{1,2}\.\d{1,4})\s*%", s)
    if not m:
        return None
    g = m.group(1)
    if "." not in g and len(g) >= 3:
        g = g[0] + "." + g[1:]
    v = round(float(g) / 100, 6)
    return v if v < 0.3 else None

def _period_months(s):
    m = re.search(r"매\s*(\d{1,2}|일|삼|육|이|사)\s*개월", s)
    if m:
        g = m.group(1)
        return int(g) if g.isdigit() else KNUM.get(g)
    if re.search(r"매월|매\s*월", s):
        return 1
    if re.search(r"매\s*분기|3\s*개월마다", s):
        return 3
    return None

def kind_of(path, pages):
    b = os.path.basename(path)
    head = _norm(" ".join(pages[:2]))[:1500]
    if re.search(r"사채\s*인수|사채인수|사채\s*발행|발행조건", b + head):
        return "사채"
    if re.search(r"대출\s*약정|대출약정|여신", b + head):
        return "대출"
    if re.search(r"위탁|수수료|주관|보수", b + head):
        return "수수료"
    return "기타"

def near(text, kw, span=220):
    ""
    return [text[m.end():m.end() + span] for m in re.finditer(kw, text)]

def parse_bond(text):
    out = {"회차": None, "발행일": None, "발행금액": None, "표면이율": None, "이자주기_개월": None, "첫이자지급일": None, "만기일": None, "금리": None}
    m = re.search(r"제\s*(\d+)\s*회", text)
    out["회차"] = int(m.group(1)) if m else None
    for kw in (r"발행일", r"(\d{4})\s*년\s*\d+\s*월\s*\d+\s*일에\s*발행"):
        for sp in ([text[mm.start():mm.start() + 40] for mm in re.finditer(kw, text)] if "(" in kw else near(text, kw, 60)):
            d = _date(sp)
            if d:
                out["발행일"] = d
                break
        if out["발행일"]:
            break
    for kw in (r"인수대금|발행금액|권면총액|사채의\s*총액|총\s*액",):
        for sp in near(text, kw, 120):
            a = _amount(sp)
            if a:
                out["발행금액"] = a
                break
        if out["발행금액"]:
            break
    m = re.search(r"이율은[^%\n]{0,40}?(\d{1,2}\.\d{1,4}|\d{3,4})\s*%", text)
    if m:
        out["표면이율"] = _rate("연 " + m.group(1) + "%")
    if re.search(r"민평|변동금리|기준금리에\s*[\d.]+\s*%\s*를?\s*가산|CD\s*금리", text[:20000]) and not m:
        out["금리"] = "변동(민평·기준금리 연동) - 확인"
    for kw in (() if out["표면이율"] or out.get("금리") else (r"표면\s*이자율|이자율|이\s*율",)):
        for sp in near(text, kw, 120):
            r = _rate(sp)
            if r:
                out["표면이율"] = r
                break
        if out["표면이율"]:
            break
    ds = []
    for m in re.finditer(r"이자지급(기)?일", text):
        ds += re.findall(r"(20\d\d)[.\-/년]\s*(\d{1,2})[.\-/월]\s*(\d{1,2})", text[m.end():m.end() + 3000])
        if len(ds) >= 3:
            break
    if len(ds) >= 3:
        from collections import Counter
        ms = sorted({int(y) * 12 + int(mo) for y, mo, d in ds})
        _ds = []
        for y, mo, d in ds:
            try:
                _ds.append(dt.date(int(y), int(mo), int(d)))
            except ValueError:
                pass
        out["_이자일"] = sorted(set(_ds))
        gaps = Counter(b - a for a, b in zip(ms, ms[1:]) if 0 < b - a <= 12)
        if gaps:
            out["이자주기_개월"] = gaps.most_common(1)[0][0]
    for kw in (r"이자\s*지급|이자는|이자지급기일",):
        for sp in near(text, kw, 200):
            p = _period_months(sp)
            if p and not out["이자주기_개월"]:
                out["이자주기_개월"] = p
                break
        if out["이자주기_개월"]:
            break
    for kw in (r"만기일|상환기일|만기\s*상환",):
        for sp in near(text, kw, 80):
            d = _date(sp)
            if d:
                out["만기일"] = d
                break
        if out["만기일"]:
            break
    if not out["만기일"]:
        m = re.search(r"원금[은을]?\s*(20\d\d)\D{0,3}?\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일[^\n]{0,40}상환", text)
        if m:
            try:
                out["만기일"] = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
            except ValueError:
                pass
    ids = out.pop("_이자일", [])
    if ids and not out["만기일"]:
        out["만기일"] = ids[-1].isoformat()
        out["만기일_근거"] = "이자지급기일 표의 마지막 날"
    if ids:
        iss = dt.date.fromisoformat(out["발행일"]) if out["발행일"] else None
        later = [d for d in ids if not iss or d > iss]
        out["첫이자지급일"] = later[0].isoformat() if later else None
    return out

def parse_loan(text):
    out = {"대출금액": None, "이율": None, "만기일": None}
    m = re.search(r"금\s*[가-힣]{0,12}\s*\(\s*₩?\s*(\d{1,3}(?:,\d{3}){2,})\s*\)\s*원\s*을?\s*(?:한도로|대출)", text)
    if m:
        out["대출금액"] = int(m.group(1).replace(",", ""))
    for sp in ([] if out["대출금액"] else near(text, r"대출\s*금액|대출원금|대출한도|총\s*대출|대출약정금액", 150)):
        a = _amount(sp)
        if a:
            out["대출금액"] = a
            break
    for sp in near(text, r"이자율|대출\s*이율|적용\s*금리|이\s*율", 150):
        r = _rate(sp)
        if r:
            out["이율"] = r
            break
    m = re.search(r"유동화사채[^\n]{0,10}라\s*함은[\s\S]{0,160}?\(\s*₩\s*(\d{1,3}(?:,\d{3}){2,})\s*\)", text)
    if m and out["대출금액"]:
        sa = int(m.group(1).replace(",", ""))
        if sa < out["대출금액"] and re.search(r"합계\s*%s" % re.escape(m.group(1)), text):
            out["약정한도"], out["대출금액"], out["대출금액_근거"] = out["대출금액"], sa, "유동화사채 금액과 같은 트랜치"
    if re.search(r"가산금리|기준금리\s*에|CD\s*금리|민평", text):
        out["금리"] = "변동(기준금리+가산금리) - 거래내역 이자로 확인"
        if out["이율"] and not re.search(r"이자율은[^%\n]{0,30}%\s*로", text):
            out["이율_추정"], out["이율"] = out["이율"], None
    for sp in near(text, r"만기일|최종\s*상환일|만기", 80):
        d = _date(sp)
        if d:
            out["만기일"] = d
            break
    return out

def parse_fee(text):
    out = {"수수료": []}
    for m in re.finditer(r"([가-힣]{0,12}(?:수수료|보수))", text):
        sp = text[m.end():m.end() + 160]
        a, r = _amount(sp), _rate(sp)
        if a or r:
            out["수수료"].append({"이름": m.group(1), "금액": a, "요율": r, "주기_개월": _period_months(sp)})
        if len(out["수수료"]) >= 15:
            break
    return out

def parse(path):
    pages = text_of(path)
    text = _norm("\n".join(pages))
    k = kind_of(path, pages)
    res = {"파일": os.path.basename(path), "종류": k, "쪽수": len(pages)}
    if k == "사채":
        res.update(parse_bond(text))
    elif k == "대출":
        res.update(parse_loan(text))
    elif k == "수수료":
        res.update(parse_fee(text))
    return res

if __name__ == "__main__":
    fs = []
    for a in sys.argv[1:]:
        fs += sorted(glob.glob(os.path.join(a, "**", "*.pdf"), recursive=True)) if os.path.isdir(a) else [a]
    print(json.dumps([parse(f) for f in fs], ensure_ascii=False, indent=1))

BOND_DOC = re.compile(r"사채\s*인수|유동화증권\s*인수|인수계약서|발행조건")

def bond_terms(folder):
    ""
    seen, out = set(), []
    for f in sorted(glob.glob(os.path.join(folder, "**", "*.pdf"), recursive=True), key=lambda x: (len(x), x)):
        b = os.path.basename(f)
        if not BOND_DOC.search(b) or "사본" in b:
            continue
        k = (b, __import__("inputs").fsize(f, 0))
        if k in seen:
            continue
        seen.add(k)
        try:
            r = parse(f)
        except Exception:
            continue
        if r.get("종류") == "사채" and r.get("발행금액"):
            out.append(r)
    return out

def loan_terms(folder, bonds=None):
    ""
    seen, out = set(), []
    for f in sorted(glob.glob(os.path.join(folder, "**", "*.pdf"), recursive=True), key=lambda x: (len(x), x)):
        b = os.path.basename(f)
        if not re.search(r"대출\s*약정|대출약정", b) or "사본" in b:
            continue
        k = (b, __import__("inputs").fsize(f, 0))
        if k in seen:
            continue
        seen.add(k)
        try:
            r = parse(f)
        except Exception:
            continue
        if r.get("종류") == "대출" and r.get("대출금액"):
            out.append(r)
    if out and any(not r.get("만기일") for r in out):
        bonds = bond_terms(folder) if bonds is None else bonds
        mats = sorted(x["만기일"] for x in bonds if x.get("만기일"))
        for r in out:
            if not r.get("만기일") and mats:
                r["만기일"], r["만기일_근거"] = mats[-1], "사채 만기로 보완 - 확인"
    return out
