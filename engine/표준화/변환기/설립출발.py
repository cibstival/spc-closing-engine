
""
import os, re, glob, datetime as dt, calendar, contextlib, io, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

DOC = re.compile(r"정관|설립자료|등기부|설립")

def find_docs(spc_dir):
    fs = [f for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*.pdf"), recursive=True)
          if DOC.search(os.path.basename(f))]
    return sorted(fs, key=lambda f: (0 if "정관" in os.path.basename(f) or "설립자료" in os.path.basename(f) else 1, len(f)))

def _mend(y, m):
    return dt.date(y, m, calendar.monthrange(y, m)[1])

def parse_charter(text):
    ""
    out = {"설립일": None, "1기말": None, "종료월": None, "자본금": None, "확인": []}
    t = re.sub(r"[ \t]+", " ", text)
    m = re.search(r"최초\s*(?:회계|사업)\s*연도는[\s\S]{0,60}?(20\d\d)\s*년\s*(\d{1,2})\s*월\s*(말일|(\d{1,2})\s*일)", t)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        out["1기말"] = _mend(y, mo) if m.group(3) == "말일" else dt.date(y, mo, int(m.group(4)))
    m = re.search(r"(?:회계|사업)\s*연도는\s*매년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일[^\n]{0,20}?(\d{1,2})\s*월\s*(\d{1,2}|말)\s*일?", t)
    if m:
        out["종료월"] = [int(m.group(3))]
    elif out["1기말"]:
        out["종료월"] = [12]
        out["확인"].append("사업연도 종료월을 못 읽어 12월로 가정")
    ds = []
    for mm in re.finditer(r"([23]0\d\d)\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*(?:각각|에|기명|작성)", t):
        try:
            ds.append(dt.date(int("2" + mm.group(1)[1:]), int(mm.group(2)), int(mm.group(3))))
        except ValueError:
            pass
    if ds:
        out["설립일"] = ds[-1]
    per = re.findall(r"1\s*좌의?\s*금액은?\s*금\s*([\d,]+)\s*원", t) or re.findall(r"제\s*5\s*조[\s\S]{0,80}?금\s*([\d,]+)\s*원", t)
    sh = {}
    for mm in re.finditer(r"출자\s*좌수\s*[:：][\s\S]{0,40}?(\d{1,6})\s*좌", t):
        ids = re.findall(r"\d{6}\s*-\s*\d{7}", t[max(0, mm.start() - 400):mm.start()])
        sh[re.sub(r"\s", "", ids[-1]) if ids else mm.start()] = int(mm.group(1))
    shares = list(sh.values())
    tot = re.findall(r"자본(?:의)?\s*총액은?\s*금\s*([\d,]+)\s*원", t)
    if tot:
        out["자본금"] = int(tot[0].replace(",", ""))
    elif per and shares:
        out["자본금"] = int(per[0].replace(",", "")) * sum(shares)
        out["확인"].append(f"자본금 = 1좌 {per[0]}원 × {sum(shares)}좌(정관 OCR) - 확인")
    else:
        out["확인"].append("정관에서 자본금을 못 읽음 - 입력 필요")
    if not out["1기말"] and out["설립일"] and out["종료월"]:
        d = out["설립일"]
        while d.month not in out["종료월"]:
            d = (d.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
        out["1기말"] = _mend(d.year, d.month)
    return out

def charter(spc_dir):
    import contract_parse
    for f in find_docs(spc_dir):
        try:
            r = parse_charter("\n".join(contract_parse.text_of(f)))
        except Exception:
            continue
        if r["1기말"]:
            r["파일"] = os.path.basename(f)
            return r
    return None

def build(spc_dir, out_dir, spc, company=None):
    ""
    import gen_A, convert_A as ca
    c = charter(spc_dir)
    if not c:
        return None
    s, e = c["설립일"] or c["1기말"].replace(day=1), c["1기말"]
    S, E = dt.datetime(s.year, s.month, s.day), dt.datetime(e.year, e.month, e.day)
    std = ca.load_chart()[0]
    cap = c["자본금"] or 0
    groups = {(1, "거래"): [{"기수": 1, "구분": "거래", "date": S, "dc": 603, "da": cap, "cc": 411, "ca": cap,
                             "memo": f"출자금(정관 {c['파일']})"}]} if cap else {}
    meta = {"spc": spc, "기수": 1, "전기초": None, "전기말": None, "당기초": S, "당기말": E,
            "company": company or os.path.basename(os.path.normpath(spc_dir)), "re_code": 421, "ni_prev": 0, "interim": False}
    P = {"tb": {}, "jn": [], "gen": {}, "company": meta["company"], "기수": 0}
    os.makedirs(out_dir, exist_ok=True)
    a_ = os.path.join(out_dir, f"{spc}_A_표준({e:%y.%m}).xlsx")
    gen_A.write(a_, groups, {}, meta, P, std)
    with contextlib.redirect_stdout(io.StringIO()):
        ca.recalc_and_read(os.path.abspath(a_), list(std))
    return E, a_, c

if __name__ == "__main__":
    import json
    print(json.dumps(charter(sys.argv[1]), ensure_ascii=False, default=str, indent=1))
