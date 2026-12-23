
""
import os, re, sys, glob, json, zipfile, datetime as dt

STD = sys._MEIPASS if getattr(sys, "frozen", False) else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.dirname(STD)
SEARCH_ROOTS = []
_nm = lambda s: re.sub(r"\(유\)|\(주\)|㈜|유동화전문|주식회사|유한회사|\s", "", str(s or ""))
PER = re.compile(r"(20\d\d)[.\-_]?(0[1-9]|1[0-2])|\((\d\d)\.(0[1-9]|1[0-2])\)")

def _yymm(y, m):
    return f"{y % 100:02d}.{m:02d}"

def _period(name):
    m = PER.search(name)
    if not m:
        return None
    return f"{m.group(1)[2:]}.{m.group(2)}" if m.group(1) else f"{m.group(3)}.{m.group(4)}"

def find_prior_A(src, spc, prev_end):
    ""
    if not prev_end:
        return None
    want = _yymm(prev_end[0], prev_end[1])
    for root in SEARCH_ROOTS:
        hits = [f for f in glob.glob(os.path.join(root, "**", "*.xls*"), recursive=True)
                if re.search(r"^A[\s.\-_]|정산표", os.path.basename(f))
                and (_period(os.path.basename(f)) or _period(os.path.dirname(f))) == want
                and "표준" not in os.path.basename(f) and not os.path.basename(f).startswith("~$")]
        if hits:
            return sorted(hits)[-1]
    p = os.path.abspath(src).replace("\\", "/")
    m = re.search(r"(.*/정답지)/\d\d\.\d\d/", p)
    if m:
        hits = [f for f in glob.glob(os.path.join(m.group(1), want, "일반조서", "A*정산표*"))
                if not os.path.basename(f).startswith("~$")]
        if hits:
            return hits[0]
    try:
        abd = json.load(open(os.path.join(STD, "조사", "survey_abd.json"), encoding="utf-8"))
    except OSError:
        return None
    key = _nm(spc)
    cands = [r for r in abd if r["kind"] == "A" and r["period"] == want and "연결" not in r["rel"]
             and key and (key in _nm(r["comp"].split("/")[-1]) or _nm(r["comp"].split("/")[-1]) in key)
             and "계정코드" in r.get("sheets", [])]
    if not cands:
        return None
    return os.path.join(ROOT, "SPC", sorted(cands, key=lambda r: r["rel"])[-1]["rel"])

def find_same_dsd(src, spc, cur_end):
    ""
    if not cur_end:
        return None
    want = _yymm(cur_end[0], cur_end[1])
    for root in SEARCH_ROOTS:
        hits = [f for f in glob.glob(os.path.join(root, "**", "*.dsd"), recursive=True)
                if _period(os.path.basename(f)) == want and ("감사보고서" in f or "검토보고서" in f) and "연결" not in f]
        if hits:
            return sorted(hits)[-1]
    p = os.path.abspath(src).replace("\\", "/")
    m = re.search(r"(.*/정답지/\d\d\.\d\d)/", p)

    audit = lambda f: ("감사보고서" in f or "검토보고서" in f) and "연결" not in f and "후처리" not in f
    if m:
        hits = [h for h in glob.glob(os.path.join(m.group(1), "**", "*.dsd"), recursive=True) if audit(h)]
        if hits:
            return sorted(hits)[-1]
    key = _nm(spc)
    best = None
    for dp, dn, fn in os.walk(os.path.join(ROOT, "SPC")):
        if "연결" in dp:
            continue
        for f in fn:
            if f.lower().endswith(".dsd") and _period(f) == want and audit(f):
                full = os.path.join(dp, f)
                if key and (key in _nm(full)):
                    best = full if best is None or full > best else best
    return best

TAG = re.compile(r"<[^>]+>")
txt = lambda x: re.sub(r"\s+", " ", TAG.sub("", x).replace("&amp;", "&").replace("&cr;", " ")).strip()

def _num(s):
    s = s.replace(",", "").strip()
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    try:
        v = float(s)
    except ValueError:
        return None
    v = -v if neg else v
    return int(v) if v.is_integer() else v

def _date(s):
    m = re.search(r"(20\d\d|19\d\d)\s*[.\-년/]\s*(\d{1,2})\s*[.\-월/]\s*(\d{1,2})", s)
    if m:
        try:
            return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None

def _rate(s):
    m = re.search(r"(\d+(?:\.\d+)?)\s*%?", s.replace(",", ""))
    return float(m.group(1)) if m else None

def dsd_tables(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("contents.xml").decode("utf-8", "ignore")
    out, pos = [], 0
    for m in re.finditer(r"<TABLE\b(.*?)>(.*?)</TABLE>", xml, re.S):

        u = re.findall(r"단위\s*[:：]?\s*(억원|백만원|천원|원)", txt(xml[pos:m.end()])[-400:])
        pos = m.end()

        unit = {"원": 1, "천원": 1000, "백만원": 1_000_000, "억원": 100_000_000}[u[-1]] if u else None
        if "FINANCE" in m.group(1):
            continue
        rows = [[txt(c) for c in re.findall(r"<T[DHE]\b.*?</T[DHE]>", r, re.S)]
                for r in re.findall(r"<TR\b.*?</TR>", m.group(2), re.S)]
        rows = [r for r in rows if any(r)]
        if len(rows) >= 2:
            out.append((rows, unit))
    return out

SPECS = {

    "부채명세": (("발행일", "만기일", "이자율"),
             {"구분": ("구분", "종류", "회차"), "발행일": ("발행일",), "만기일": ("만기일", "만기"),
              "종류": ("종류",), "이자율": ("이자율",),
              "액면금액": ("액면금액", "액면가액", "발행금액", "액면", "당기말", "당반기말", "당분기말"), "비고": ("비고",)}),
    "자산명세": (("만기일",),
             {"구분": ("구분",), "차주명": ("차주명", "채무자", "발행회사명", "차주"),
              "양수일": ("양수일", "대출일", "매입일", "최초발생일", "발행일"), "만기일": ("만기일",),
              "이자율": ("이자율",), "액면금액": ("액면금액", "대출실행금액", "원금", "액면"),
              "장부금액": ("장부금액", "당기말", "취득가액", "양수금액")}),
    "차입명세": (("차입처",), {"차입처": ("차입처",), "이자율": ("이자율",), "만기일": ("만기일", "만기"),
                           "당기말": ("당기말", "당기", "금액"), "전기말": ("전기말", "전기")}),
    "파생명세": (("계약일", "명목금액"),
             {"계약처": ("계약처", "거래처"), "계약일": ("계약일",), "효력발생일": ("효력발생일",),
              "만기일": ("만기일",), "명목금액": ("명목금액",), "계약내역": ("계약내역", "내역")}),
    "자본명세": (("지분율",), {"주주명": ("주주명", "주주", "출자자", "사원명"),
                          "주식수": ("주식수", "출자좌수", "좌수", "출자 좌수"),
                          "자본금": ("자본금", "출자금액", "출자 금액"), "지분율": ("지분율",)}),
}
EXCLUDE = {"자산명세": ("발행일", "이자지급"),}

def note_rows(path):
    ""
    out = {}
    for rows, unit in dsd_tables(path):
        hdr = [re.sub(r"\s", "", " ".join(rows[0]))] + [re.sub(r"\s", "", c) for c in rows[0]]
        H = [re.sub(r"\s", "", c) for c in rows[0]]
        flat = "".join(H) + "".join(re.sub(r"\s", "", c) for c in (rows[1] if len(rows) > 1 else []))
        for kind, (need, cols) in SPECS.items():
            if kind in out or not all(w in flat for w in need):
                continue
            if kind == "자산명세" and ("양수일" not in flat and "대출일" not in flat and "매입일" not in flat
                                   and "최초발생일" not in flat):
                continue
            if kind == "자산명세" and "발행일" in flat and "이자지급" in flat:
                continue
            idx = {}
            for k, alts in cols.items():
                for i, h in enumerate(H):
                    if any(a in h for a in alts) and i not in idx.values():
                        idx[k] = i
                        break
            data, prev = [], None
            for r in rows[1:]:
                if (r and len(H) - 2 <= len(r) < len(H) and prev is not None
                        and not re.sub(r"\s", "", r[0]).endswith("계")):
                    r = prev[:len(H) - len(r)] + r
                prev = r
                first = re.sub(r"\s", "", r[0]) if r else ""
                if not r or first.endswith("계") or len(r) < len(H) - 1:
                    continue
                if all(re.fullmatch(r"[\s\-]*", c) for c in r):
                    continue
                rec = {}
                for k, i in idx.items():
                    if i >= len(r):
                        continue
                    v = r[i]
                    if k in ("발행일", "만기일", "양수일", "계약일", "효력발생일"):
                        rec[k] = _date(v) or (v or None)
                    elif k in ("이자율",):
                        rec[k] = _rate(v) if v and v != "-" else None
                    elif k in ("액면금액", "장부금액", "당기말", "전기말", "명목금액", "자본금"):
                        x = _num(re.sub(r"[주좌원]", "", v)) if v else None
                        target = 1 if kind == "자본명세" else 1000
                        rec[k] = None if x is None else (x if unit in (None, target) else round(x * unit / target))
                    elif k == "주식수":
                        rec[k] = _num(re.sub(r"[주좌]", "", v)) if v else None
                    elif k == "지분율":
                        x = _rate(v)
                        rec[k] = x / 100 if x is not None and x > 1 else x
                    else:
                        rec[k] = v or None
                if kind in ("부채명세", "자산명세") and not any(isinstance(rec.get(k), dt.datetime)
                                                         for k in ("발행일", "만기일", "양수일")):
                    continue
                if kind == "부채명세" and rec.get("종류"):
                    rec["구분"] = f"{rec.get('구분') or ''} {rec.pop('종류')}".strip()
                if any(v not in (None, "", "-") for v in rec.values()):
                    data.append(rec)
            if data:
                out[kind] = data
    return out
