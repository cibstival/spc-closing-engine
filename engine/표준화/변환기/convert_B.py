
""
import os, re, sys, glob, json, math, shutil, statistics, datetime as dt
from collections import Counter, OrderedDict
import openpyxl

HERE = os.path.join(sys._MEIPASS, "변환기") if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
TEMPLATE = os.environ.get("B_TEMPLATE") or os.path.join(STD, "표준양식", "표준양식_B_결산보정.xlsx")
RULES = json.load(open(os.path.join(HERE, "fee_rules.json"), encoding="utf-8"))
nm = lambda s: re.sub(r"\s", "", str(s or ""))

CT0, CT_ROWS, IC0, IC_ROWS = 12, 30, 45, 20
CF0 = 6
MH, M0, MFC, M_COLS = 20, 23, 5, 45
SUM0 = 8
T0, TR = 9, 24
TR_ALL = "트랜치_전체"
AD_B9 = "B9"

ITEM_RULES = [
    (("ABCP", "기업어음"), (220, 606)),
    (("전자단기사채", "전단채", "ABSTB"), (236, 619)),
    (("금리스왑", "IRS", "스왑"), (None, 606)),
    (("운전자금", "운자대", "차입", "RCF", "한도대", "유동성"), (216, 702)),
    (("신용공여", "매입약정", "매입보장", "수수료", "보험료", "보증료"), (None, 603)),
    (("자문", "배분", "청산", "설립", "보수", "감사", "기장", "신용평가", "실사"), (None, 603)),
    (("예금",), (None, 701)),
    (("자본금",), (411, None)),
    (("후순위사채",), (226, 607)),
    (("사채",), (221, 601)),
]

TXN_CODES = [("자본금", 411), ("원천세", 215), ("법인세환급", 112), ("지방세환급", 134), ("수수료", 603),
             ("기타이익", 703), ("이자", 701)]
SEC_KIND = [(("ABCP", "기업어음"), "기업어음"), (("전자단기사채", "전단채", "ABSTB"), "전자단기사채"), (("사채",), "사채")]

def pre_of(x):
    ""
    s_, e_, d_ = x.get("시작"), x.get("종료"), x.get("거래일")
    if not (s_ and e_ and d_ and e_ > s_):
        return None
    return "선취" if (d_ - s_).days <= min(5, (e_ - d_).days) else "후취"

def item_codes(name, asset=False):
    if asset:
        return (120, 501)
    n = nm(name)
    for keys, codes in ITEM_RULES:
        if any(k in n for k in keys):
            return codes
    return (120, 501)

def read_bank(path):
    ""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        hi = next((i for i, r in enumerate(rows) if r and "거래일" in [nm(x) for x in r]
                   and "계산시작일" in [nm(x) for x in r]), None)
        if hi is None:
            continue
        H = [nm(x) for x in rows[hi]]
        col = lambda *ks: next((H.index(k) for k in ks if k in H), None)
        ix = {k: col(*v) for k, v in {
            "유출입": ("유출입",), "항목": ("상품명", "항목"), "거래구분": ("거래구분",), "회차": ("회차",),
            "금액구분": ("금액구분",), "선후취": ("선/후취", "선후취"), "상대처": ("상대처",), "거래일": ("거래일",),
            "대상금액": ("대상금액",), "금리": ("적용금리율", "적용금리"), "시작": ("계산시작일",),
            "종료": ("계산종료일",), "금액": ("거래금액",), "ID": ("유동화거래ID", "거래ID")}.items()}
        for r in rows[hi + 1:]:
            if not r or all(v in (None, "") for v in r):
                continue
            g = lambda k: r[ix[k]] if ix.get(k) is not None and ix[k] < len(r) else None
            if g("거래일") is None or g("금액") in (None, ""):
                continue
            out.append({k: g(k) for k in ix})
    return out

def to_dt(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    return None

def collect(folder):
    ""
    seen, rows, used = set(), [], []
    for f in sorted(glob.glob(os.path.join(folder, "**", "*.xls*"), recursive=True)):
        b = os.path.basename(f)
        if b.startswith("~$") or "거래내역" in b:
            continue
        try:
            rs = read_bank(f)
        except Exception:
            continue
        if not rs:
            continue
        used.append(f)
        for x in rs:
            key = x.get("ID") or (x.get("거래일"), x.get("항목"), x.get("금액구분"), x.get("금액"), x.get("회차"))
            if key in seen:
                continue
            seen.add(key)
            for k in ("거래일", "시작", "종료"):
                x[k] = to_dt(x.get(k))
            rows.append(x)
    infer_items(rows)
    for x in rows:
        if not x.get("항목") and x.get("거래구분"):
            g = str(x["거래구분"])
            x["항목"] = f"{g}_{x['상대처']}" if x.get("상대처") and "수수료" in g else g
            if "자본금" not in g:
                x["금액구분"] = "기타"
    rows.sort(key=lambda x: (x["거래일"], str(x.get("항목"))))
    return rows, used

def infer_items(rows):
    ""
    named = [x for x in rows if x.get("항목")]
    for x in rows:
        if x.get("항목"):
            continue
        cand = [y for y in named if y.get("상대처") == x.get("상대처") and y.get("유출입") == x.get("유출입")
                and y.get("금액구분") == x.get("금액구분")]
        if not cand:
            continue
        lv = lambda v: math.log10(abs(v) + 1) if isinstance(v, (int, float)) else 0
        best = min(cand, key=lambda y: (abs(lv(y.get("대상금액")) - lv(x.get("대상금액")))
                                        + (0.5 if bool(y.get("금리")) != bool(x.get("금리")) else 0)))
        x["항목"], x["항목추정"] = best["항목"], True

def item_profile(rows):
    ""
    prof = OrderedDict()
    for x in rows:
        it = x.get("항목")
        if not it:
            continue
        p = prof.setdefault(it, {"원금첫": None, "상대처": Counter(), "기간": [], "금액": None, "금리": None})
        if x.get("금액구분") == "원금" and p["원금첫"] is None and x.get("유출입") in ("유입", "유출"):
            p["원금첫"] = x["유출입"]
        if x.get("상대처"):
            p["상대처"][x["상대처"]] += 1
        if x.get("시작") and x.get("종료") and x["종료"] > x["시작"]:
            p["기간"].append(round((x["종료"] - x["시작"]).days / 30.4))
        if x.get("금액구분") in ("이자", "수수료"):
            p["금액"] = x.get("금액")
            p["금리"] = x.get("금리") or p["금리"]
    for it, p in prof.items():
        p["자산"] = p["원금첫"] == "유출"
        p["주기"] = int(statistics.median(p["기간"])) if p["기간"] else None
    return prof

def _core(s):
    s = nm(s).replace("업무수탁", "업무위탁").replace("자산관리위탁", "자산관리")
    s = "업무위탁" + s[2:] if s.startswith("수탁") else s
    return re.sub(r"(수수료|보수|_.*)$", "", re.sub(r"_.*$", "", s))

def match_term(item, terms):
    ci = _core(item)
    hits = [t for t in terms if t.get("항목") and _core(t["항목"]) and not str(t.get("비고") or "").startswith("없음") and
            (_core(t["항목"]) in ci or ci in _core(t["항목"])) and "추가" not in t["항목"]]
    hits.sort(key=lambda t: (t.get("주기") is None, t.get("금액") is None))
    return hits[0] if hits else None

def pay_gap(rows, it):
    ds = sorted({x["거래일"] for x in rows if x.get("항목") == it and x.get("유출입") in ("유입", "유출")})
    gaps = [round((b - a).days / 30.4) for a, b in zip(ds, ds[1:]) if (b - a).days > 20]
    return int(statistics.median(gaps)) if gaps else None

def act_gap(rows, it):
    ""
    ds = sorted({x["거래일"] for x in rows if x.get("항목") == it and x.get("유출입") == "유출" and x.get("거래일") and x.get("금액구분") != "원금"})
    g = [round((b - a).days / 30.4) for a, b in zip(ds, ds[1:]) if (b - a).days > 20]
    if len(g) < 3:
        return None
    k = max(set(g), key=g.count)
    return k if g.count(k) >= max(3, 0.7 * len(g)) and k in (1, 3, 6, 12) else None

def rule_pre(item):
    n = nm(item)
    for r in RULES["계속수수료"]:
        if any(k in n for k in r["키워드"]):
            return r.get("선후취")
    return None

def same_fee(a, b):
    ""
    x, y = _core(a), _core(b)
    if not x or not y:
        return False
    if x == y:
        return True
    short, long_ = (x, y) if len(x) < len(y) else (y, x)
    return short in long_ and "추가" not in long_.replace(short, "")

def rule_basis(item):
    n = nm(item)
    for r in RULES["계속수수료"]:
        if any(k in n for k in r["키워드"]):
            return r["안분기준"]
    return None

def vat_amount(t):
    a = t.get("금액")
    return round(a * 1.1) if a and t.get("부가세") == "별도" else a

def tranche_coupons(rows, trs, cutoff):
    ""
    import read_model
    have = {nm(x.get("항목")) for x in rows if x.get("금액구분") == "이자"}
    out = []
    for t in (trs or []):
        name, face, iss, mat, rate, cyc, first = (list(t) + [None] * 7)[:7]
        iss, mat, first = to_dt(iss), to_dt(mat), to_dt(first)
        if not (face and rate and iss and mat and iss <= cutoff < mat) or nm(name) in have:
            continue
        cyc = int(cyc or 1)
        s_, e_ = iss, first or add_months(iss, cyc)
        while e_ <= cutoff:
            s_, e_ = e_, add_months(e_, cyc)
        full = e_ <= mat
        e_ = min(e_, mat)
        amt = int(face * rate * cyc / 12) if full else int(face * rate * (e_ - s_).days / 365)
        out.append(read_model._row("유출", name, "이자", e_, amt, 대상금액=face, 금리=rate * 100, 시작=s_, 종료=e_,
                                   구분="상각표 트랜치 이자(후급)"))
    return out

def a_code_bal(a_path, code):
    ""
    try:
        ws = openpyxl.load_workbook(a_path, data_only=True)["정산표"]
        return sum((r[5] or 0) for r in ws.iter_rows(min_row=5, values_only=True) if r[1] == code)
    except Exception:
        return 0

def prior_B(out, spc, cutoff):
    ""
    best = None
    here = os.path.dirname(os.path.abspath(out))
    cands = glob.glob(os.path.join(glob.escape(here), f"{spc}_B_표준(*).xlsx")) + \
        glob.glob(os.path.join(glob.escape(os.path.dirname(here)), "*", f"B.결산보정-{spc}(*)_표준.xlsx")) + \
        glob.glob(os.path.join(glob.escape(os.path.dirname(here)), "*", f"{spc}_B_표준(*).xlsx")) + \
        glob.glob(os.path.join(glob.escape(os.path.dirname(here)), "_기준", "*", f"{spc}_B_표준(*).xlsx"))
    for f in cands:
        m = re.search(r"\((\d\d)\.(\d\d)\)\.xlsx$", f) or re.search(r"\((?:20)?(\d\d)\.(\d\d)\)_표준\.xlsx$", f)
        if not m or os.path.abspath(f) == os.path.abspath(out):
            continue
        d = dt.datetime(2000 + int(m.group(1)), int(m.group(2)), 1)
        if d < dt.datetime(cutoff.year, cutoff.month, 1) and (best is None or d > best[0]):
            best = (d, f)
    if not best:
        return None
    wb = openpyxl.load_workbook(best[1], data_only=True)
    ws = wb["계약조건"]
    ct = {ws.cell(r, 1).value: [ws.cell(r, c).value for c in range(1, 11)]
          for r in range(CT0, CT0 + CT_ROWS) if ws.cell(r, 1).value}
    ic = [[ws.cell(r, c).value for c in range(1, 8)] for r in range(IC0, IC0 + IC_ROWS) if ws.cell(r, 1).value]
    base = [ws.cell(6 + i, 2).value for i in range(4)]
    ad = wb.defined_names.get("추가_미지급")
    end_ad = None
    if ad:
        sh, ref = list(ad.destinations)[0]
        end_ad = wb[sh][ref.replace("$", "")].value
    trs = []
    if "사할차상각" in wb.sheetnames:
        s = wb["사할차상각"]
        for r in range(T0, T0 + TR):
            row = [s.cell(r, c).value for c in range(1, 8)]
            if row[0] and isinstance(row[1], (int, float)) and to_dt(row[2]) and to_dt(row[3]):
                if s.cell(r, 15).value:
                    row.append(s.cell(r, 15).value)
                trs.append(row)
        if TR_ALL in wb.sheetnames and os.environ.get("SPC_TR_ALL", "1") != "0":
            full = []
            for r_ in wb[TR_ALL].iter_rows(min_row=2, max_col=8, values_only=True):
                if r_[0] and isinstance(r_[1], (int, float)) and to_dt(r_[2]) and to_dt(r_[3]):
                    full.append(list(r_[:7]) + ([r_[7]] if r_[7] else []))
            if len(full) > len(trs):
                trs = full
    flips, dep_acc, term_dep = set(), False, []
    if "자금판_명세" in wb.sheetnames:
        for r in wb["자금판_명세"].iter_rows(min_row=M0, values_only=True):
            if len(r) > 3 and r[2] and "작성자 방향" in str(r[3] or ""):
                flips.add(nm(r[2]))
            if len(r) > 3 and nm(r[2]) == "예금이자" and "미수" in str(r[3] or ""):
                dep_acc = True
            if len(r) > 13 and nm(r[2]) == "정기예금이자" and to_dt(r[11]) and to_dt(r[12]) and isinstance(r[13], (int, float)):
                term_dep.append({"유출입": "유입", "항목": "정기예금이자", "금액구분": "이자", "거래일": to_dt(r[8]) or to_dt(r[12]),
                                 "금액": r[13], "거래구분": str(r[3] or ""), "회차": None, "상대처": r[7], "대상금액": r[9],
                                 "금리": r[10], "시작": to_dt(r[11]), "종료": to_dt(r[12]), "ID": None})
    nx = dt.datetime(best[0].year + best[0].month // 12, best[0].month % 12 + 1, 1)
    return {"file": best[1], "기준": nx - dt.timedelta(days=1), "계약": ct, "초기": ic, "기본": base, "추가기말": end_ad, "트랜치": trs, "방향": flips,
            "예금미수": dep_acc, "정기예금": term_dep}

def prior_rows(path):
    ""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb["자금판_명세"]
    except Exception:
        return []
    hdr, out = None, []
    for r in ws.iter_rows(values_only=True):
        cells = [nm(x) for x in r]
        if hdr is None:
            if "계산시작일" in cells and "항목" in cells:
                hdr = {k: cells.index(k) for k in ("유출입", "항목", "금액구분", "거래일", "대상금액", "적용금리", "계산시작일",
                                                  "계산종료일", "거래금액") if k in cells}
            continue
        g = lambda k: r[hdr[k]] if k in hdr and hdr[k] < len(r) else None
        if not g("항목"):
            continue
        out.append({"유출입": g("유출입"), "항목": g("항목"), "금액구분": g("금액구분"), "거래일": to_dt(g("거래일")),
                    "시작": to_dt(g("계산시작일")), "종료": to_dt(g("계산종료일")), "금액": g("거래금액") if isinstance(g("거래금액"), (int, float)) else None,
                    "대상금액": g("대상금액"), "금리": g("적용금리")})
    wb.close()
    return out

def roll_pseudo(pr, cutoff):
    ""
    iv = sorted({(p["시작"], p["종료"]) for p in pr if p.get("시작") and p.get("종료") and p.get("금액구분") in ("이자", "수수료")
                 and 60 <= (p["종료"] - p["시작"]).days <= 200})
    if not iv:
        return []
    months = max(1, round(statistics.median([(b - a).days for a, b in iv]) / 30.4))
    rolls = sorted({d for a, b in iv for d in (a, b)})
    while rolls[-1] <= cutoff + dt.timedelta(days=31 * months):
        rolls.append(add_months(rolls[-1], months))
    from read_model import _row
    return [_row("유출", "ABCP(직전 B 차환 일정)", "이자", None, 0, 시작=a, 종료=b) for a, b in zip(rolls, rolls[1:])]

def bank_deposit_accrual(folder, cutoff):
    ""
    try:
        import bank_ledger
        L = bank_ledger.ledger(folder, cutoff - dt.timedelta(days=200), cutoff)
    except Exception:
        return None
    if not L or not L.get("계좌"):
        return None
    total = 0.0
    for v in L["계좌"].values():
        ts = [t for t in v["거래"] if t["일자"] <= cutoff]
        posts = [t for t in ts if re.search(r"결산이자|예금이자", str(t["적요"])) and t["입금"] > 0]
        if not posts:
            continue
        p2 = posts[-1]
        p1 = posts[-2]["일자"] if len(posts) > 1 else p2["일자"] - dt.timedelta(days=91)

        def bal_sum(a, b):
            tot, cur_b, d = 0.0, None, a + dt.timedelta(days=1)
            before = [t for t in v["거래"] if t["일자"] <= a]
            cur_b = before[-1]["잔액"] if before else v["기초"]
            k = 0
            day_tx = sorted([t for t in v["거래"] if a < t["일자"] <= b], key=lambda t: t["일자"])
            while d <= b:
                while k < len(day_tx) and day_tx[k]["일자"] <= d:
                    cur_b = day_tx[k]["잔액"]
                    k += 1
                tot += cur_b or 0
                d += dt.timedelta(days=1)
            return tot
        s1 = bal_sum(p1, p2["일자"] - dt.timedelta(days=1))
        if s1 <= 0:
            continue
        rate = p2["입금"] / s1
        total += rate * bal_sum(p2["일자"] - dt.timedelta(days=1), cutoff)
    if total < 1:
        return None
    from read_model import _row
    return _row("유입", "예금이자", "이자", cutoff + dt.timedelta(days=1), round(total), 시작=cutoff,
                종료=cutoff + dt.timedelta(days=1), 구분="통장 추정 (기준일까지 미수)")

STALE = []

def build_contract(rows, prof, terms, prior, pol=None, model_ic=None):
    ""
    sec = [(it, p) for it, p in prof.items() if p["원금첫"] == "유입" and any(
        k in nm(it) for keys, _ in SEC_KIND for k in keys)]
    if not sec:
        sec = [(it, p) for it, p in prof.items() if any(k in nm(it) for keys, _ in SEC_KIND for k in keys)
               and any(x.get("항목") == it and x.get("금액구분") == "이자" and x.get("유출입") == "유출" for x in rows)]
    kind = next((v for it, _ in sec for keys, v in SEC_KIND if any(k in nm(it) for k in keys)), "차입")
    sec_rows = [x for x in rows if x.get("항목") in dict(sec) and x.get("금액구분") == "원금"]
    start = min((x["거래일"] for x in sec_rows if x["유출입"] == "유입"), default=None)

    sec_all = [x for x in rows if x.get("항목") in dict(sec)]
    end = max([x["거래일"] for x in sec_rows if x["유출입"] == "유출"] + [x["종료"] for x in sec_all if x.get("종료")],
              default=None)
    cyc = statistics.median([p["주기"] for _, p in sec if p["주기"]]) if any(p["주기"] for _, p in sec) else None
    base = [kind, start, end, int(cyc) if cyc else None]
    if prior:
        base = [p if p not in (None, "") else b for p, b in zip(prior["기본"], base)]
    ct = []
    for it, p in prof.items():
        if not any(x.get("항목") == it and x.get("금액구분") in ("이자", "수수료") for x in rows):
            continue
        codes = item_codes(it, p["자산"])
        if all(x.get("초기") for x in rows if x.get("항목") == it and x.get("금액구분") in ("이자", "수수료")):
            ct.append([it, None, "주관사 모델 초기수수료", None, None, None, None, "초기수수료", codes[1],
                       "계약조건 ③ 초기수수료표에서 안분"])
            continue
        cur_pol = any(same_fee(k, it) for k in (pol or {}))
        if prior and it in prior["계약"] and not cur_pol:
            v = prior["계약"][it]
            v[9] = (v[9] or "") if "전기 B 이월" in str(v[9] or "") else f"전기 B 이월 {v[9] or ''}".strip()

            ds = sorted({x["거래일"] for x in rows if x.get("항목") == it and x.get("유출입") in ("유입", "유출")
                         and x.get("금액구분") in ("이자", "수수료") and x.get("거래일")})
            gaps = [round((b - a).days / 30.4) for a, b in zip(ds, ds[1:]) if (b - a).days > 20][-4:]
            if v[7] == "계약주기" and isinstance(v[5], (int, float)) and v[5] >= 1 and len(gaps) >= 2:
                g = int(statistics.median(gaps))
                if g and g != int(v[5]):
                    v[9] = f"확인 - 지급 간격 {int(v[5])}→{g}개월(약정 변경?) 선/후취 확인 / {v[9]}"
                    v[5] = g
                    STALE.append(f"{it} 주기 {g}개월로(이월 {v[9].split('→')[0][-2:].strip()}) - 선/후취 확인")
            ag_ = act_gap(rows, it) if os.environ.get("SPC_ACT_GAP", "1") != "0" else None
            if v[7] == "계약주기" and ag_ and isinstance(v[5], (int, float)) and ag_ != int(v[5]):
                v[9] = f"주기 {int(v[5])}→{ag_}개월(자금판 지급 간격) / {v[9]}"
                v[5] = ag_
            ct.append(v)
            continue
        t = match_term(it, terms)
        basis = rule_basis(it)
        cyc_, pre, src, txt, amt = None, None, "", "", p["금액"]
        ap = next((v for k, v in (pol or {}).items() if same_fee(k, it)), None)
        ap_used = False
        own_period = any(x.get("항목") == it and x.get("시작") and x.get("종료") for x in rows)
        if ap and not own_period and basis != "추가수수료" and not (t and t.get("주기") not in (None, "일시")):
            basis, cyc_, pre, src = "계약주기", ap[0], ap[1], ap[2]
            ap_used = True
        if t and t.get("주기") != "일시":
            cyc_, pre = t.get("주기"), t.get("선후취")
            src, txt = f"{t['계약서'][:24]} {t['조항']}", t["원문"][:120]
            amt = vat_amount(t) or t.get("요율") or amt
            if pre is None and ap and ap[1]:
                pre, src = ap[1], src + f" / 선후취: 작성자 {ap[2] or ''}".rstrip()
                if basis is None or basis == RULES["기본"]:
                    basis = "계약주기"
        own_p = any(x.get("항목") == it and x.get("시작") and x.get("종료") for x in rows)
        fixed = any(x.get("항목") == it and x.get("기간확정") for x in rows)
        no_term = not (t and t.get("주기") not in (None, "일시")) and not ap_used
        if no_term and ((basis == "계약주기" and own_p) or (basis == "당기비용" and fixed)):
            basis = "자금판기간"
        if basis is None:
            basis = "계약주기" if t and cyc_ is not None else RULES["기본"]
        if basis == "계약주기" and cyc_ is None:
            cyc_ = p["주기"] or pay_gap(rows, it)
            src = src or "주기: 자금판 지급 간격"
        ag_ = act_gap(rows, it) if basis == "계약주기" and os.environ.get("SPC_ACT_GAP", "1") != "0" else None
        if ag_ and isinstance(cyc_, (int, float)) and int(cyc_) != ag_:
            src = f"{src} / 주기 {int(cyc_)}→{ag_}개월(자금판 지급 간격)"
            cyc_ = ag_
        if basis == "계약주기" and pre is None and start:
            ds_ = sorted(to_dt(x["거래일"]) for x in rows if x.get("항목") == it and x.get("유출입") == "유출"
                         and x.get("금액구분") not in ("원금",) and x.get("거래일"))
            if ds_ and abs((ds_[0] - to_dt(start)).days) <= 3:
                pre, src = "선취", (src + " / " if src else "") + f"선취: 첫 지급 {ds_[0]:%Y-%m-%d} = 딜 개시일"
        if basis == "계약주기" and pre is None:
            pre = rule_pre(it)
        if basis == "계약주기" and cyc_ is None:
            basis = RULES["기본"]
        ct.append([it, p["상대처"].most_common(1)[0][0] if p["상대처"] else None, src or "fee_rules 기본값", txt, amt,
                   cyc_, pre, basis, codes[1], "항목명 추정 포함" if any(x.get("항목추정") and x.get("항목") == it
                                                                   for x in rows) else None])

    for t in terms:
        if t.get("항목") and "추가" in t["항목"] and not any(_core(t["항목"]) == _core(r[0]) for r in ct):
            ct.append([t["항목"], None, f"{t['계약서'][:24]} {t['조항']}", t["원문"][:120], None, None, None,
                       "추가수수료", 603, "계약서에서 등록 - 자금판 항목명과 다르면 맞춰 주세요"])

    ic = list(prior["초기"]) if prior else []
    direct = RULES["초기비용"]["발행직접비용"]
    for t in terms:
        if t.get("주기") != "일시" or not t.get("금액") or any(nm(r[0]) == nm(t["항목"]) for r in ic):
            continue
        if any(_core(r[0]) == _core(t["항목"]) and r[7] == "계약주기" for r in ct):
            continue
        if model_ic:
            continue
        how = "사할차" if base[0] == "사채" and any(k in t["항목"] for k in direct) else "선급(딜기간)"
        ic.append([t["항목"], base[1], vat_amount(t), how, None, None, f"{t['계약서'][:24]} {t['조항']}"])
    if not any(r[3] == "사할차" for r in ic) and not model_ic and base[0] == "사채" and start:
        D1 = re.compile(r"발행분담금|신용평가|신평|표준코드|인수수수료|발행연부과금")
        for x in rows:
            it = str(x.get("항목") or "")
            if (x.get("유출입") == "유출" and x.get("금액구분") not in ("원금", "이자") and D1.search(it)
                    and abs((to_dt(x["거래일"]) - to_dt(start)).days) <= 60 and x.get("금액")
                    and not any(nm(r[0]) == nm(it) and r[2] == x["금액"] for r in ic)):
                ic.append([it, x["거래일"], x["금액"], "사할차", None, None, "1기: 자금판 발행일 전후 지급 발행 직접비용"])
    return base, ct[:CT_ROWS], ic[:IC_ROWS]

def eir_schedule(face, issue, mat, rate, months, first, cost, eir, how=None):
    ""
    dates, k = [issue], 1
    first = first or add_months(issue, months)
    while dates[-1] < mat:
        nx = add_months(first, (k - 1) * months)
        if how != "월할" and (first + dt.timedelta(days=1)).day == 1:
            nx = add_months(first.replace(day=1), (k - 1) * months + 1) - dt.timedelta(days=1)
        dates.append(mat if nx > mat - dt.timedelta(days=7) else nx)
        k += 1
    book, unam = face - cost, cost
    for a, b in zip(dates, dates[1:]):
        eff = book * months / 12 * eir if how == "월할" else book * (b - a).days / 365 * eir
        cpn = int(face * rate * months / 12) if how == "월할" else int(face * rate * (b - a).days / 365)
        amort = eff - cpn
        book += amort
        unam -= amort
    return unam

def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    import calendar
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))

def solve_eir(face, issue, mat, rate, months, first, cost, how=None):
    lo, hi = rate, rate + 0.05
    for _ in range(200):
        mid = (lo + hi) / 2
        if eir_schedule(face, issue, mat, rate, months, first, cost, mid, how) > 0:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2

def tranches(rows, prof):
    ""
    out = []
    for it, p in prof.items():
        if p["원금첫"] != "유입" or "사채" not in nm(it):
            continue
        prin = [x for x in rows if x.get("항목") == it and x.get("금액구분") == "원금"]
        intr = sorted([x for x in rows if x.get("항목") == it and x.get("금액구분") == "이자"], key=lambda x: x["거래일"])
        face = sum(x["금액"] for x in prin if x["유출입"] == "유입")
        issue = min(x["거래일"] for x in prin if x["유출입"] == "유입")
        mat = max((x["거래일"] for x in prin if x["유출입"] == "유출"), default=None)
        rate = (p["금리"] or 0) / 100
        if not (face and mat and rate):
            continue
        out.append([it, face, issue, mat, rate, p["주기"] or 1, intr[0]["거래일"] if intr else None])
    return out[:TR]

def accrual(rows, ct, base, d):
    ""
    cmap = {r[0]: r for r in ct}
    span, tot = [], Counter()
    for i, x in enumerate(rows):
        if x.get("금액구분") not in ("이자", "수수료") or x.get("유출입") not in ("유입", "유출"):
            continue
        c_ = cmap.get(x.get("항목"))
        basis = (c_[7] if c_ else None) or RULES["기본"]
        if basis not in ("자금판기간", "계약주기"):
            continue
        own = pre_of(x)
        pre = (c_[6] if c_ and c_[6] else None) or own
        if basis == "계약주기" and c_ and c_[5] is not None:
            n = (base[3] or 3) if c_[5] == 0 else c_[5]
            a, b = (x["거래일"], add_months(x["거래일"], n)) if pre == "선취" else (add_months(x["거래일"], -n), x["거래일"])
        else:
            a, b = x.get("시작"), x.get("종료")
        if not (a and b and a <= d < b):
            continue
        span.append(i + 1)
        cur = int(x["금액"] * ((d - a).days + 1) / (b - a).days)
        acct = ("선수수익" if pre == "선취" else "미수수익") if x["유출입"] == "유입" else             ("선급비용" if pre == "선취" else "미지급비용")
        tot[acct] += (x["금액"] - cur) if pre == "선취" else cur
    return span, tot

def _period(x, c_, base):
    ""
    basis = (c_[7] if c_ else None) or RULES["기본"]
    own = None
    if x.get("시작") and x.get("종료") and x["종료"] > x["시작"]:
        own = pre_of(x)
    pre = (c_[6] if c_ and c_[6] else None) or own
    if basis == "계약주기" and c_ and c_[5] is not None:
        n = (base[3] or 3) if c_[5] == 0 else c_[5]
        a, b = (x["거래일"], add_months(x["거래일"], n)) if pre == "선취" else (add_months(x["거래일"], -n), x["거래일"])
        return a, b, pre, n
    a, b = x.get("시작"), x.get("종료")
    n = round((b - a).days / 30.4) if a and b and b > a else None
    return a, b, pre, n

def pay_periods(rows, pats, start=None):
    ""
    n = 0
    for pat in pats or []:
        grp = OrderedDict()
        for x in rows:
            if x.get("항목") and re.search(pat, x["항목"]) and x.get("금액구분") in ("이자", "수수료") \
                    and x.get("유출입") in ("유입", "유출") and x.get("거래일") and not x.get("초기"):
                grp.setdefault((x["항목"], x["유출입"]), []).append(x)
        for xs in grp.values():
            xs.sort(key=lambda x: x["거래일"])
            for i, x in enumerate(xs):
                if i:
                    a = xs[i - 1]["거래일"]
                else:
                    span = (x["종료"] - x["시작"]).days if x.get("시작") and x.get("종료") and x["종료"] > x["시작"] else 91
                    a = start if start and start < x["거래일"] else x["거래일"] - dt.timedelta(days=span)
                x["시작"], x["종료"], x["지급일안분"] = a, x["거래일"], True
                n += 1
    return n

def project_next(rows, ct, base, cutoff, single=False):
    ""
    cmap = {r[0]: r for r in ct}
    new = []
    items = OrderedDict()
    for x in rows:
        if x.get("금액구분") in ("이자", "수수료") and x.get("유출입") in ("유입", "유출") and x.get("항목"):
            items.setdefault((x["항목"], x["유출입"]), []).append(x)
    for (it, io), xs in items.items():
        c_ = cmap.get(it)

        if ((c_[7] if c_ else None) or RULES["기본"]) not in ("자금판기간", "계약주기") or len(xs) < (1 if single else 2):
            continue
        per = [(x,) + _period(x, c_, base) for x in xs]
        per = [p for p in per if p[1] and p[2]]
        if not per or any(a <= cutoff < b for _, a, b, _, _ in per):
            continue
        last = max(per, key=lambda p: p[2])
        x, a, b, pre, n = last
        alive = any((y.get("종료") and y["종료"] > cutoff) or y["거래일"] > cutoff for y in rows)
        if pre != "후취" or not n or b > cutoff or not alive:
            continue
        a2, b2 = (b, b + (b - a)) if x.get("지급일안분") else (b, add_months(b, n))
        if not (a2 <= cutoff < b2):
            continue

        twin = False
        for (it2, io2), ys in items.items():
            if it2 == it or io2 != io:
                continue
            c2 = cmap.get(it2)
            for y in ys:
                if y.get("금액구분") != x.get("금액구분"):
                    continue
                a3, b3, _, _ = _period(y, c2, base)
                if a3 and b3 and a3 <= cutoff < b3 and x["금액"] and abs(y["금액"] - x["금액"]) <= 0.05 * abs(x["금액"]):
                    twin = True
        if twin:
            continue
        tgt, rate = x.get("대상금액"), x.get("금리")

        prin = [y for y in rows if y.get("항목") == it and y.get("금액구분") == "원금" and a < y["거래일"] <= a2]
        if tgt and prin:
            tgt = tgt + sum(y["금액"] if y["유출입"] == "유입" else -y["금액"] for y in prin)
        if rate and tgt:
            amt = int(tgt * rate / 100 * (b2 - a2).days / 365)
        else:
            amt = c_[4] if c_ and isinstance(c_[4], (int, float)) and c_[4] > 1 else x["금액"]
        y = dict(x)
        y.update({"거래일": b2 if (x["거래일"] - b).days == 0 else b2 + (x["거래일"] - b), "시작": a2 if x.get("시작") else None,
                  "종료": b2 if x.get("종료") else None, "금액": amt, "대상금액": tgt, "거래구분": "예정(변환기 추정)",
                  "회차": (x.get("회차") or 0) + 1 if isinstance(x.get("회차"), (int, float)) else None, "ID": None,
                  "추정": True})
        new.append(y)
    return new

def a_info(a_path):
    ""
    wb = openpyxl.load_workbook(a_path, data_only=True)
    ws = wb["정산표"]
    hr = next(r for r in range(1, 10) if nm(ws.cell(r, 2).value) == "코드")
    H = [nm(ws.cell(hr, c).value) for c in range(1, 20)]
    cc, cf = H.index("코드") + 1, H.index("기말잔액") + 1
    cp = H.index("전기금액") + 1 if "전기금액" in H else None
    want = {115: "미수수익", 212: "선수수익", 113: "선급비용", 211: "미지급비용", 222: "사채할인발행차금"}
    big = {int(r[0]): r[2] for r in openpyxl.load_workbook(os.path.join(STD, "표준계정", "표준계정과목표.xlsx"),
           data_only=True)["표준계정과목표"].iter_rows(min_row=2, values_only=True) if r[0] is not None}
    bal, prev, pl = {}, {}, Counter()
    for r in range(hr + 1, ws.max_row + 1):
        c = ws.cell(r, cc).value
        if not isinstance(c, (int, float)):
            continue
        c = int(c)
        if c in want:
            bal[want[c]] = (bal.get(want[c]) or 0) + (ws.cell(r, cf).value or 0)
            prev[want[c]] = (prev.get(want[c]) or 0) + ((ws.cell(r, cp).value or 0) if cp else 0)
        if big.get(c) in ("수익", "비용"):
            v = ws.cell(r, cf).value
            pl[big[c]] += v if isinstance(v, (int, float)) else 0
    g = wb["일반사항"]
    start, gen = None, {}
    for r in range(1, 20):
        lab = nm(g.cell(r, 1).value)
        if lab in ("전기초", "전기말", "당기초", "당기말"):
            try:
                gen[lab] = dt.datetime(int(g.cell(r, 2).value), int(g.cell(r, 3).value), int(g.cell(r, 4).value))
            except (TypeError, ValueError):
                pass
        if lab in ("전기기수", "당기기수") and isinstance(g.cell(r, 2).value, (int, float)):
            gen[lab] = int(g.cell(r, 2).value)
    start = gen.get("당기초")
    a_info.gen = gen
    return bal, start, prev, pl

def matrix_columns(rows):
    seen = OrderedDict()
    grp = {("유입", "원금"): 0, ("유입", "이자"): 1, ("유입", "수수료"): 1, ("유출", "원금"): 2, ("유출", "이자"): 3,
           ("유출", "수수료"): 3}
    for x in rows:
        if not x.get("항목") or x.get("유출입") not in ("유입", "유출", "명목"):
            continue
        k = (x["유출입"], x["항목"], x.get("금액구분"))
        seen.setdefault(k, (grp.get((k[0], k[2]), 4), len(seen)))
    return sorted(seen, key=lambda k: seen[k])

def convert(folder, cutoff, a_path, out, spc, contracts=None, prefer=None):

    import cash_readers
    model_ic, memo, abs_tr, used, extra_ic = [], [], None, [], []
    fam, used, res = cash_readers.read_best(folder, cutoff, prefer)
    base = os.path.basename(os.path.normpath(folder))
    if not res and (("자금" in base) or re.fullmatch(r"(20)?\d\d[.\-_]\d\d", base)):
        fam, used, res = cash_readers.read_best(os.path.dirname(os.path.abspath(folder)), cutoff, prefer)
    rows = []
    if res:
        rows, model_ic, abs_tr = res["rows"], res.get("ic", []), res.get("tranches") or None
        memo += [f"자금판 형식: {fam} ({', '.join(os.path.basename(u) for u in used[:3])}{' 외' if len(used) > 3 else ''})"]
        memo += res.get("memo", [])
        for x in rows:
            for k in ("거래일", "시작", "종료"):
                x[k] = to_dt(x.get(k))
            if fam != "은행출력형" and x.get("시작") and x.get("종료"):
                x["기간확정"] = True
        est_ = [x for x in rows if "일정표 추정" in str(x.get("거래구분") or "")]
        if est_:
            pr_ = prior_rows((prior_B(out, spc, cutoff) or {}).get("file")) if prior_B(out, spc, cutoff) else []
            ok_ = [x for x in est_ if any(p.get("유출입") == x["유출입"] and nm(p.get("항목")) == nm(x.get("항목")) and p.get("금액")
                                          and abs(p["금액"] - x["금액"]) <= 0.01 * x["금액"] for p in pr_)]
            drop_ = [x for x in est_ if x not in ok_]
            rows = [x for x in rows if not any(x is y for y in drop_)]
            if ok_:
                memo.append(f"확인 - 자금판 공백 기간 일정표 수취 {len(ok_)}건: 직전 표준 B에 같은 수취가 있어 추정으로 포함")

        chk_a = a_path if (a_path and os.path.exists(str(a_path))) else os.environ.get("SPC_B_LOANCHK_A")
        if os.environ.get("SPC_B_NOLOAN_SCHED", "1") != "0" and chk_a and os.path.exists(str(chk_a)):
            sch_ = [x for x in rows if x.get("유출입") == "유입" and "대출채권" in str(x.get("항목") or "")
                    and str(x.get("거래구분") or "").startswith("일정표")]
            if sch_:
                try:
                    import convert_A as _cA
                    codes_ = [c for c, v in _cA.load_chart()[0].items()
                              if re.search(r"대출채권|유동화자산|대여금", str(v.get("name") or "")) and not re.search(r"대손|충당|현재가치", str(v.get("name") or ""))]
                except Exception:
                    codes_ = []
                bal_ = sum(abs(a_code_bal(chk_a, c_) or 0) for c_ in codes_) if codes_ else None
                real_ = any("대출" in str(x.get("항목") or "") and x.get("금액구분") == "원금"
                            and not str(x.get("거래구분") or "").startswith("일정표") for x in rows)
                if bal_ == 0 and not real_:
                    rows = [x for x in rows if not any(x is y for y in sch_)]
                    memo.append(f"확인 - {'장부(A)' if chk_a == a_path else '출발 A(직전 결산)'}에 대출채권 잔액이 없고 실제 대출 원금 입출금도 없어 일정표 대출채권 줄 {len(sch_)}건을 결산보정에서 뺌"
                                f"(일정표 이자가 실제 입금인지 확인)")

        odd_ = []
        for x in rows:
            face = x.get("대상금액")
            if x.get("금액구분") == "이자" and isinstance(face, (int, float)) and face > 0 and \
                    isinstance(x.get("금액"), (int, float)) and x["금액"] > 0.5 * face and \
                    "수수료" not in str(x.get("항목") or "") and abs(x["금액"] - face) > 1:
                if 0.9 * face <= x["금액"] < face:
                    odd_.append(f"{x.get('항목')} {x['금액']:,.0f} → 할인이자 {face - x['금액']:,.0f}")
                    x["금액"] = face - x["금액"]
                    x["거래구분"] = f"{x.get('거래구분') or ''} - 발행대금으로 읽힌 금액을 할인이자(액면 − 금액)로".strip()
                else:
                    odd_.append(f"{x.get('항목')} {x['금액']:,.0f} → 이자에서 제외")
                    x["금액구분"] = "기타"
        if odd_:
            memo.append("확인 - 액면 대비 비정상 이자 금액 보정: " + "; ".join(odd_[:5]))
        if fam != "우리수탁출력":
            try:
                import rd_woori_export
                add_, m_ = rd_woori_export.fill_gaps(rows, folder, cutoff)
            except Exception as e:
                add_, m_ = [], f"자금판 공백 보충 실패: {e}"
            if add_:
                for x in add_:
                    for k in ("거래일", "시작", "종료"):
                        x[k] = to_dt(x.get(k))
                    if x.get("시작") and x.get("종료"):
                        x["기간확정"] = True
                rows += add_
            if m_:
                memo.append(m_)
        rows.sort(key=lambda x: (x["거래일"], str(x.get("항목"))))
    author = find_author_b(folder, cutoff)
    author_mode = False
    if not rows and author:
        import author_b
        rows = author_b.tables(author, cutoff, long=a_code_bal(a_path, 234) == 0)
        if rows:
            author_mode = True
            abs_tr = author_b.tranches(author) or None
            used = [author]
            rows += tranche_coupons(rows, abs_tr, cutoff)
            memo.append("자금판 형식 미지원 → 기존 작성자 B 결산보정 표로 명세 구성(생애 전체가 아닌 작성자가 표로 둔 기간만)")
            for x in rows:
                for k in ("거래일", "시작", "종료"):
                    x[k] = to_dt(x.get(k))

            deal_ = [x for x in rows if x.get("시작") and x.get("종료") and (x["종료"] - x["시작"]).days > 400
                     and x.get("금액구분") in ("이자", "수수료") and not x.get("장기") and isinstance(x.get("금액"), (int, float))
                     and x["금액"] > 0]
            for x in deal_:
                how = "선수(딜기간)" if x["유출입"] == "유입" else ("선급(딜기간)" if x["거래일"] and x["거래일"] <= x["시작"] + dt.timedelta(days=5)
                                                                else "미지급(딜기간)")
                extra_ic.append([x["항목"], x["거래일"], x["금액"], how, x["시작"], x["종료"], "기존 조서 표(딜 기간 안분 - 다음 기수로 이월)"])
            if deal_:
                ids = {id(x) for x in deal_}
                rows = [x for x in rows if id(x) not in ids]
                memo.append("작성자 표의 딜 기간 안분 " + ", ".join(f"{x['항목']} {x['금액']:,.0f}" for x in deal_) + " → 초기수수료표(이월)")
            rows.sort(key=lambda x: (x["거래일"], str(x.get("항목"))))
    if not rows and not author:
        pri_ = prior_B(out, spc, cutoff)
        pr = prior_rows(pri_["file"]) if pri_ else []
        pseudo = roll_pseudo(pr, cutoff)
        if pseudo:
            try:
                import rd_woori_export
                add_, m_ = rd_woori_export.fill_gaps(pseudo, folder, cutoff, prior_rows=pr,
                                                     since=cutoff - dt.timedelta(days=200))
            except Exception as e:
                add_, m_ = [], f"직전 B 일정 보충 실패: {e}"
            for x in add_:
                for k in ("거래일", "시작", "종료"):
                    x[k] = to_dt(x.get(k))
                if x.get("시작") and x.get("종료"):
                    x["기간확정"] = True
            rows += add_
            if m_:
                memo.append("직전 표준 B 차환 일정으로 " + m_)
            rows.sort(key=lambda x: (x["거래일"], str(x.get("항목"))))
    if author:
        import author_b
        try:
            dep = author_b.deposit_accrual(author, cutoff)
        except Exception:
            dep = []
        if dep and not any("예금" in str(x.get("항목")) and x.get("금액구분") == "이자" for x in rows):
            for x in dep:
                for k in ("거래일", "시작", "종료"):
                    x[k] = to_dt(x.get(k))
            rows += dep
            memo.append(f"예금 미수이자 {dep[0]['금액']:,.0f}: 기존 조서 표에서(자금판에 없는 은행 이자)")
    elif (prior_B(out, spc, cutoff) or {}).get("정기예금") and not any(x.get("항목") == "정기예금이자" for x in rows):
        for x in prior_B(out, spc, cutoff)["정기예금"]:
            y = dict(x)
            while y["종료"] <= cutoff:
                y["시작"], y["종료"] = y["종료"], y["종료"].replace(year=y["종료"].year + 1)
                y["거래일"] = y["종료"]
                y["거래구분"] = "해지예상이자 - 만기 지나 재예치 가정(확인)"
                memo.append(f"확인 - 정기예금 만기 {y['시작']:%Y-%m-%d} 경과: 같은 금액으로 1년 재예치 가정 - 재예치 금리·원금 확인")
            rows.append(y)
            memo.append(f"정기예금 해지예상이자 {y['금액']:,.0f}({y['시작']:%Y-%m-%d}~{y['종료']:%Y-%m-%d}): 직전 표준 B에서 이월")
    elif (prior_B(out, spc, cutoff) or {}).get("예금미수") and not any("예금" in str(x.get("항목")) and x.get("금액구분") == "이자"
                                                                   and x.get("시작") for x in rows):
        dep = bank_deposit_accrual(folder, cutoff)
        if dep:
            rows.append(dep)
            memo.append(f"예금 미수이자 {dep['금액']:,.0f}: 통장 추정(직전 결산 이율 × 결산일 이후 일별 잔액) - 은행 미수이자 확인")

    flip_names = set((prior_B(out, spc, cutoff) or {}).get("방향") or [])
    if author and not author_mode and rows:
        import author_b
        try:
            ext = author_b.tables(author, cutoff)
        except Exception:
            ext = []
        for x in rows:
            if x.get("금액구분") in ("이자", "수수료") and x.get("시작") and x.get("유출입") in ("유입", "유출"):
                if any(abs((a.get("금액") or 0) - (x.get("금액") or 0)) <= 1 and to_dt(a.get("시작")) == x["시작"]
                       and a.get("유출입") in ("유입", "유출") and a.get("유출입") != x["유출입"] for a in ext):
                    flip_names.add(nm(x.get("항목")))
    if flip_names:
        n_ = 0
        for x in rows:
            if nm(x.get("항목")) in flip_names and x.get("금액구분") in ("이자", "수수료") and x.get("유출입") in ("유입", "유출"):
                x["유출입"] = "유입" if x["유출입"] == "유출" else "유출"
                x["거래구분"] = f"{x.get('거래구분') or ''} - 작성자 방향"
                n_ += 1
        if n_:
            memo.append(f"작성자 B와 방향이 반대인 항목은 작성자 방향을 따름(다음 기수로 이월): {', '.join(sorted(flip_names))} {n_}줄 - 통장·약정으로 확인")
    if author and not author_mode and rows:
        import author_b
        try:
            extra = author_b.tables(author, cutoff, long=a_code_bal(a_path, 234) == 0)
        except Exception:
            extra = []
        core = lambda v: re.sub(r"\(.*?\)|유동화|수취|지급|이자|수익|비용", "", _core(v))
        have = {core(x.get("항목")) for x in rows} | {core(v[0]) for v in model_ic}
        add = []
        for x in extra:
            c = core(x["항목"])
            if x.get("장기") and x.get("결과값") and x["시작"] <= cutoff:
                x["거래일"] = max(to_dt(x["거래일"]), cutoff + dt.timedelta(days=1))
                x["종료"] = max(to_dt(x["종료"]), cutoff + dt.timedelta(days=1))
                x["금액"] = x["결과값"]
            elif x.get("결과값") in (None, 0) or not (x["시작"] <= cutoff < x["종료"]) or len(c) < 2                     or ("초기" in str(x.get("거래구분")) and (model_ic or fam != "우리수탁출력"))                     or x.get("금액구분") != "수수료":
                continue
            if any(abs((r.get("금액") or 0) - x["금액"]) <= 1 for r in rows):
                continue
            deal_len = (x["종료"] - x["시작"]).days > 400 and not x.get("장기")
            same = [r for r in rows if core(r.get("항목")) and (c in core(r.get("항목")) or core(r.get("항목")) in c)]
            if same and not x.get("장기") and not (deal_len and not any(r.get("시작") and r.get("종료") for r in same)):
                continue
            if not x.get("장기") and any(h and (c in h or h in c) for h in {core(v[0]) for v in model_ic}):
                continue
            x["거래구분"] = str(x.get("거래구분") or "") + " - 자금판에 없음"
            add.append(x)
        for x in add:
            for k in ("거래일", "시작", "종료"):
                x[k] = to_dt(x.get(k))
        deal = [x for x in add if (x["종료"] - x["시작"]).days > 400 and not x.get("장기")]
        for x in deal:
            how = "선수(딜기간)" if x["유출입"] == "유입" else ("선급(딜기간)" if x["거래일"] == x["시작"] else "미지급(딜기간)")
            extra_ic.append([x["항목"], x["시작"], x["금액"], how, x["시작"], x["종료"], "기존 조서 표(자금판 이전 딜 개시 수수료)"])
        add = [x for x in add if x not in deal]
        if add or deal:
            rows += add
            memo.append("자금판에 없는 작성자 B 표 항목 보충: " + ", ".join(f"{x['항목']} {x['결과값']:,.0f}" for x in add + deal) +
                        (f" (딜 기간 {len(deal)}건은 초기수수료표로)" if deal else ""))
    prior = prior_B(out, spc, cutoff)
    if not abs_tr and prior and prior.get("트랜치") and not tranches(rows, item_profile(rows)):
        abs_tr = [list(t) for t in prior["트랜치"]]

        paid = sorted((x["거래일"], x["금액"]) for x in rows if x.get("금액구분") == "원금" and x.get("유출입") == "유출"
                      and any(k in nm(x.get("항목")) for keys, _ in SEC_KIND for k in keys) and x.get("거래일"))
        p_cut = prior.get("기준") or dt.datetime(1900, 1, 1)
        paid = [(d_, a_) for d_, a_ in paid if d_ > p_cut]
        left = sum(t[1] or 0 for t in abs_tr if to_dt(t[3]) and to_dt(t[3]) > p_cut)
        cum = 0
        for d_, a_ in paid:
            cum += a_ or 0
            if left and cum >= left - 1 and d_ <= cutoff:
                for t in abs_tr:
                    if to_dt(t[3]) and to_dt(t[3]) > d_:
                        t[3] = d_
                memo.append(f"자금판 원금 상환 완료({d_:%Y-%m-%d}) → 이월 트랜치 만기를 상환일로")
                break
        else:

            sec_int = [x for x in rows if x.get("금액구분") == "이자" and x.get("유출입") == "유출" and x.get("종료")
                       and any(k in nm(x.get("항목")) for keys, _ in SEC_KIND for k in keys)]
            if sec_int and not any(x["시작"] and x["시작"] <= cutoff < x["종료"] for x in sec_int):
                last = max(x["종료"] for x in sec_int)
                if last <= cutoff:
                    for t in abs_tr:
                        if to_dt(t[3]) and to_dt(t[3]) > last:
                            t[3] = last
                    memo.append(f"증권 이자가 {last:%Y-%m-%d}에 끝남(기준일에 걸친 이자기간 없음) → 이월 트랜치 만기를 그날로")
        memo.append(f"사채 트랜치 {len(abs_tr)}개: 직전 표준 B({os.path.basename(prior['file'])}) 사할차상각에서")
        cp = tranche_coupons(rows, abs_tr, cutoff)
        for x in cp:
            for k in ("거래일", "시작", "종료"):
                x[k] = to_dt(x.get(k))
        rows += cp
    if author and not abs_tr and not author_mode:
        import author_b
        try:
            atr = author_b.tranches(author)
        except Exception:
            atr = []
        if atr and not tranches(rows, item_profile(rows)):
            abs_tr = atr
            memo.append(f"사채 트랜치 {len(atr)}개: 기존 조서 상각표에서")
    if os.environ.get("SPC_VAT_MERGE", "1") != "0":
        keep = {nm(k) for k in ((prior or {}).get("계약") or {}) if k and str(k).endswith(" 부가세")}
        merged = []
        for v in [x for x in rows if str(x.get("항목") or "").endswith(" 부가세") and nm(x.get("항목")) not in keep]:
            b_ = str(v["항목"])[:-4]
            hit = next((x for x in rows if x is not v and x.get("항목") == b_ and x.get("거래일") == v.get("거래일")
                        and x.get("유출입") == v.get("유출입") and x.get("금액구분") == v.get("금액구분")), None)
            if hit and v.get("금액"):
                hit["금액"] = (hit.get("금액") or 0) + v["금액"]
                hit["거래구분"] = str(hit.get("거래구분") or "") + f" + 부가세 {v['금액']:,.0f}"
                rows.remove(v)
                merged.append(f"{b_} {v['금액']:,.0f}")
        if merged:
            memo.append("[확인] VAT 포함 - 수수료 부가세를 본 수수료에 더해 안분(유동화전문회사 매입세액 불공제, 작성자 B 관행): " + ", ".join(merged[:8]))
    if os.environ.get("SPC_INT_DAYS", "1") != "0":
        for x in rows:
            f_, r_, a_, s1, e1 = x.get("대상금액"), x.get("금리"), x.get("금액"), to_dt(x.get("시작")), to_dt(x.get("종료"))
            if x.get("금액구분") != "이자" or x.get("유출입") != "유출" or not all(isinstance(v, (int, float)) and v for v in (f_, r_, a_)) or not (s1 and e1):
                continue
            k_, n_ = a_ * 365 / (f_ * r_ / 100), (e1 - s1).days
            if abs(k_ - round(k_)) < 0.002 and 0 < n_ - round(k_) <= 4 and round(k_) >= 20 and to_dt(x.get("거래일")) == e1:
                x["종료"] = s1 + dt.timedelta(days=round(k_))
    prof = item_profile(rows)
    pol = {}
    if author:
        try:
            import author_b
            pol = author_b.policies(author)
        except Exception as e:
            memo.append(f"기존 조서 정책 읽기 실패: {e}")
    terms = []
    if contracts and os.path.isdir(contracts):
        import contract_ocr
        terms = [t for t in contract_ocr.contract_terms(contracts) if "오류" not in t]
    STALE.clear()
    base, ct, ic = build_contract(rows, prof, terms, prior, pol, model_ic)
    if any(str(r[6] or "").startswith("1기:") for r in ic) and base[1]:
        try:
            import bank_ledger
            s0 = to_dt(base[1])
            L = bank_ledger.ledger(folder, s0 - dt.timedelta(days=60), s0 + dt.timedelta(days=60))
            D1 = re.compile(r"발행분담금|신용평가|신평|표준코드|인수수수료|발행연부과금")
            for v in (L or {}).get("계좌", {}).values():
                for t in v["거래"]:
                    a = t.get("출금") or 0
                    kind = lambda x: "신평" if re.search(r"신평|신용평가", x) else (D1.search(x).group(0) if D1.search(x) else None)
                    if a > 0 and D1.search(str(t["적요"])) and abs((t["일자"] - s0).days) <= 60 \
                            and not any(r[3] == "사할차" and kind(str(r[0])) == kind(str(t["적요"])) for r in ic):
                        ic.append([str(t["적요"])[:30], t["일자"], a, "사할차", None, None, "1기: 통장 발행일 전후 출금 발행 직접비용"])
        except Exception as e:
            memo.append(f"1기 발행비 통장 확인 실패: {e}"[:120])
    if STALE:
        memo.append("확인 - 이월 계약조건과 자금판 지급 간격이 다름(약정 변경?): " + "; ".join(STALE))
    if prior:
        for it, v in prior["계약"].items():
            if v[7] == "추가수수료" and not any(r[7] == "추가수수료" for r in ct):
                v = list(v)
                v[9] = (v[9] or "") if "전기 B 이월" in str(v[9] or "") else f"전기 B 이월 {v[9] or ''}".strip()
                ct.append(v)
                memo.append(f"추가수수료 원장: 직전 표준 B 계약조건 '{it}' 이월")
    if author and not any(r[7] == "추가수수료" for r in ct):
        try:
            import author_b
            word = author_b.mentions(author, r"추가\s*자산\s*관리\s*수수료|추가\s*수수료")
        except Exception:
            word = None
        if word:
            _pl = a_info(a_path)[3]
            if abs(_pl["수익"] - _pl["비용"]) > max(1000, abs(_pl["수익"]) * 0.001):
                memo.append(f"작성자 B에 '{word}'가 있으나 A 순이익 {_pl['수익'] - _pl['비용']:,.0f} ≠ 0 - 잔여이익 정산형 아님, 원장 켜지 않음")
                word = None
        if word:
            ct.append([word, None, "기존 조서 언급", None, None, None, None, "추가수수료", 603,
                       "작성자 B에 있는 항목 - 계약서 조항 확인 후 이름·근거를 맞춰 주세요"])
            memo.append(f"추가수수료 원장: 계약서 OCR에 조항이 없어 작성자 B의 '{word}'로 등록")
    for v in extra_ic:
        if not any(nm(r[0]) == nm(v[0]) and r[2] == v[2] for r in ic):
            ic.append(v)
    if author_mode:
        for r in ct:
            if r[7] in ("계약주기", "당기비용") and any(x.get("항목") == r[0] and x.get("시작") for x in rows):
                r[5], r[6], r[7] = None, None, "자금판기간"
                r[2] = "기존 조서 결산보정 표(기간·선후취)"

    if abs_tr and (author_mode or any("기존 조서 상각표" in m or "직전 표준 B" in m for m in memo)):
        base[0] = "사채"
    if author and not prior and not model_ic:
        import author_b
        try:
            issue, init = author_b.initial(author)
        except Exception as e:
            issue, init = [], []
            memo.append(f"기존 조서 초기비용 읽기 실패: {e}")
        names = {_core(r[0]) for r in ct if r[7] not in ("초기수수료",)}
        if issue:
            ic[:] = [r for r in ic if not str(r[6] or "").startswith("1기:")]
        for t, d_, a in issue:
            d_ = to_dt(d_) or (dt.datetime.strptime(d_, "%Y-%m-%d") if isinstance(d_, str) and
                               re.match(r"\d{4}-\d\d-\d\d$", d_) else None)
            ic.append([t.split(",")[0][:30] or "발행비", d_ or base[1], a,
                       "사할차" if base[0] == "사채" else "선급(딜기간)", None, None, "기존 조서 사채발행비 내역"])
        for t, a, s_, e_ in ([] if author_mode else init):
            if _core(t) in names or any(nm(r[0]) == nm(t) and r[2] == a for r in ic):
                continue
            ic.append([t, s_ or base[1], a, "선급(딜기간)", s_, e_, "기존 조서 초기비용 표"])
        ic = ic[:IC_ROWS]
    pre_ic = list(ic)
    for v in model_ic:
        if not any(nm(r[0]) == nm(v[0]) and r[2] == v[2] for r in pre_ic) and len(ic) < IC_ROWS:
            ic.append(v)
    if os.environ.get("SPC_IC_START_PAY", "1") != "0":
        b1, b2 = to_dt(base[1]), to_dt(base[2])
        e_src = "딜 만기일"
        if not b2:
            ds_ = [to_dt(x.get("거래일")) for x in rows if x.get("금액구분") == "원금"] + [to_dt(x.get("종료")) for x in rows if x.get("금액구분") == "원금"]
            ds_ = [d_ for d_ in ds_ if d_]
            b2, e_src = (max(ds_), "자금판 원금 줄 가장 늦은 날") if ds_ else (None, None)
        if b2 and (not b1 or b2 <= b1 or not to_dt(base[2])):
            for v in ic:
                p_ = to_dt(v[1])
                if v[3] in ("선급(딜기간)", "선수(딜기간)", "미지급(딜기간)") and not v[4] and p_ and b2 > p_:
                    v[4] = p_
                    if not v[5] and not to_dt(base[2]):
                        v[5] = b2
                    memo.append(f"확인 - 초기수수료 '{v[0]}' 안분 {p_:%Y-%m-%d}(지급일, 딜 개시일 {base[1]} 사용 불가) ~ {b2:%Y-%m-%d}({e_src}) - 약정 기간 확인")
    if not author_mode:
        import settings
        pay_periods(rows, settings.load(spc).get("지급일안분"), base[1])
    proj = [] if author_mode else project_next(rows, ct, base, cutoff, single=not author)
    rows = sorted(rows + proj, key=lambda x: (x["거래일"], str(x.get("항목"))))
    if a_path:
        bal, start, prev_bal, pl = a_info(a_path)
    else:
        import settings
        per = settings.period(settings.load(spc), cutoff)
        bal, start, prev_bal, pl = {}, per["당기초"], {}, Counter()
        a_info.gen = {"당기기수": per["기수"], "전기기수": per["기수"] - 1 if per["기수"] > 1 else None,
                      **{k: per[k] for k in ("전기초", "전기말", "당기초", "당기말")}}
        memo.append(f"생성 모드 - A 없이 셋팅 기간으로: 제{per['기수']}기 {per['당기초']:%Y-%m-%d}~{cutoff:%Y-%m-%d}")

    if start and os.environ.get("SPC_IC_OLD_TERM_SKIP", "1") != "0":
        tsig = {f"{t['계약서'][:24]} {t['조항']}" for t in terms if t.get("주기") == "일시"}
        pr_ic = {nm(r[0]) for r in ((prior or {}).get("초기") or [])} if prior else {nm(v[0]) for v in ic}
        old_ = [v for v in ic if str(v[6] or "") in tsig and nm(v[0]) not in pr_ic and (not to_dt(v[1]) or to_dt(v[1]) < to_dt(start))]

        old_ += [v for v in ic if v not in old_ and v[3] in ("선급(딜기간)", "선수(딜기간)", "미지급(딜기간)") and not to_dt(v[1])
                 and not str(v[6] or "").startswith(("기존 조서", "1기:")) and isinstance(v[2], (int, float))
                 and any(w is not v and str(w[6] or "").startswith("기존 조서") and isinstance(w[2], (int, float)) and abs(w[2] - v[2]) <= 1 for w in ic)]
        if old_:
            ic = [v for v in ic if not any(v is o for o in old_)]
            memo.append("확인 - 계약서 1회성 수수료 " + ", ".join(f"'{v[0]}' {v[2]:,.0f}" for v in old_ if isinstance(v[2], (int, float)))
                        + f": 지급일이 빈칸이거나 이번 사업연도({to_dt(start):%Y-%m-%d}) 전이고 직전 B에 없음, 또는 같은 금액이 기존 조서 표에 이미 있어 선급 안분에서 뺌 - 계약 확인")
    shutil.copy2(TEMPLATE, out)
    wb = openpyxl.load_workbook(out)
    g = wb["일반사항점검표"]
    g["A4"], g["F4"], g["F5"] = spc, cutoff, start
    gi = general_info(folder, contracts, cutoff, getattr(a_info, "gen", {}), spc)
    for i, (v, src) in enumerate(gi.values()):
        g.cell(9 + i, 2, v)
        g.cell(9 + i, 7, src)

    w = wb["계약조건"]
    for i, v in enumerate(base):
        w.cell(6 + i, 2, v)
    for k, v in enumerate(ct):
        for c, x in enumerate(v, 1):
            w.cell(CT0 + k, c, x)
    for k, v in enumerate(ic):
        for c, x in enumerate(v, 1):
            w.cell(IC0 + k, c, x)

    d = wb["자금판_명세"]
    for i, x in enumerate(rows):
        r = CF0 + i
        kind = x.get("금액구분")
        p_code, i_code = item_codes(x.get("항목"), prof.get(x.get("항목"), {}).get("자산", False))
        code = p_code if kind == "원금" else i_code if kind in ("이자", "수수료") else             next((c for k, c in TXN_CODES if k in str(x.get("항목"))), None)
        pre = None
        if kind in ("이자", "수수료") and x.get("시작") and x.get("종료") and x["종료"] > x["시작"]:
            pre = pre_of(x)
        vals = [i + 1, x.get("유출입"), x.get("항목"), x.get("거래구분"), x.get("회차"), kind, pre, x.get("상대처"),
                x["거래일"], x.get("대상금액"), x.get("금리"), x.get("시작"), x.get("종료"), x.get("금액"), code,
                "실적" if x["거래일"] <= cutoff else "예정"]
        for c, v in enumerate(vals, 1):
            d.cell(r, c, v)

    m = wb["자금판"]
    mc = matrix_columns(rows)
    for j, (io, it, kind) in enumerate(mc[:M_COLS]):
        m.cell(MH, MFC + j, io); m.cell(MH + 1, MFC + j, it); m.cell(MH + 2, MFC + j, kind)
    days = sorted({x["거래일"] for x in rows})
    for k, day in enumerate(days):
        m.cell(M0 + k, 1, k + 1); m.cell(M0 + k, 3, day)

    for k, (it, p) in enumerate([(i, p) for i, p in prof.items() if p["원금첫"]][:10]):
        prin = [x for x in rows if x.get("항목") == it and x.get("금액구분") == "원금"]

        sign = lambda x: 1 if x["유출입"] == p["원금첫"] else -1
        amt = sum(sign(x) * x["금액"] for x in prin if x["거래일"] <= cutoff) or max(x["금액"] for x in prin)
        ends = [x["종료"] for x in rows if x.get("항목") == it and x.get("종료")]
        lab = "자본금 " if item_codes(it, p["자산"])[0] == 411 else "유동화자산 " if p["자산"] else             "차입 " if item_codes(it)[0] in (216, 223, 224, 225, 240) else "유동화부채 "
        vals = [lab + str(it)[:30], p["상대처"].most_common(1)[0][0]
                if p["상대처"] else None, amt, (p["금리"] or 0) / 100 or None, min(x["거래일"] for x in prin),
                max([x["거래일"] for x in prin] + ends), f"{p['주기']}개월" if p["주기"] else None, None,
                "금액 = 기준일 잔액"]
        if p["자산"] and lab.startswith("유동화자산") and not author and not (prior and prior.get("트랜치")) \
                and os.environ.get("SPC_CONTRACT_TERMS", "1") != "0":
            if "_loans" not in locals():
                try:
                    import contract_parse
                    _loans = contract_parse.loan_terms(folder)
                except Exception as e:
                    _loans = []
                    memo.append(f"대출약정서 읽기 실패: {e}"[:120])
            big = max(x["금액"] for x in prin)
            hit = next((L for L in _loans if L.get("대출금액") in (amt, big)), None)
            if hit:
                ch = []
                if hit.get("이율") and abs(hit["이율"] - (vals[3] or 0)) > 1e-6:
                    vals[3] = hit["이율"]; ch.append(f"이율 {hit['이율']:.4%}")
                elif hit.get("금리"):
                    ch.append(hit["금리"])
                if hit.get("만기일"):
                    vals[5] = dt.datetime.fromisoformat(hit["만기일"]); ch.append(f"만기 {hit['만기일']}" + (f"({hit['만기일_근거']})" if hit.get("만기일_근거") else ""))
                vals[8] = f"조건: 대출약정서({hit['파일']})"
                memo.append(f"{it} 조건: 대출약정서({hit['파일']}) - " + ", ".join(ch))
        for c, v in enumerate(vals, 1):
            m.cell(8 + k, c + 4, v)

    s = wb["사할차상각"]
    trs = (abs_tr or tranches(rows, prof)) if base[0] == "사채" else []
    if trs and (author or (prior and prior.get("트랜치"))):
        import author_b
        try:
            atr = author_b.tranches(author) if author else [list(t) for t in prior["트랜치"]]
        except Exception:
            atr = []
        for t in trs:
            same = [a_ for a_ in atr if a_[2] and t[2] and abs((a_[2] - t[2]).days) <= 3 and a_[6]]
            hit = next((a_ for a_ in same if abs((a_[1] or 0) - t[1]) < 1), same[0] if same else None)
            if hit and hit[6] != t[6]:
                memo.append(f"{t[0]} 상각 일정: 첫 이자일 {t[6]:%Y-%m-%d} → 작성자 상각표 {hit[6]:%Y-%m-%d}" if t[6] else
                            f"{t[0]} 상각 일정: 작성자 상각표 첫 이자일 {hit[6]:%Y-%m-%d}")
                t[6], t[5] = hit[6], hit[5] or t[5]
            if hit and len(hit) > 7 and hit[7]:
                t[:] = list(t[:7]) + [hit[7]]
    elif trs and os.environ.get("SPC_CONTRACT_TERMS", "1") != "0":
        try:
            import contract_parse
            cts = contract_parse.bond_terms(folder)
        except Exception as e:
            cts = []
            memo.append(f"약정서 읽기 실패: {e}"[:120])
        for t in trs:
            hit = next((c for c in cts if c.get("발행금액") and abs(c["발행금액"] - t[1]) < 1 and c.get("발행일")
                        and abs((dt.date.fromisoformat(c["발행일"]) - to_dt(t[2]).date()).days) <= 3), None)
            if not hit:
                continue
            ch = []
            if hit.get("표면이율") and abs(hit["표면이율"] - (t[4] or 0)) > 1e-6:
                ch.append(f"이율 {t[4]:.4%}→{hit['표면이율']:.4%}" if t[4] else f"이율 {hit['표면이율']:.4%}")
                t[4] = hit["표면이율"]
            if hit.get("이자주기_개월") and hit["이자주기_개월"] != t[5]:
                ch.append(f"이자주기 {t[5]}→{hit['이자주기_개월']}개월")
                t[5] = hit["이자주기_개월"]
            if hit.get("첫이자지급일"):
                fd = dt.datetime.fromisoformat(hit["첫이자지급일"])
                if not t[6] or to_dt(t[6]) != fd:
                    ch.append(f"첫 이자일 {fd:%Y-%m-%d}")
                    t[6] = fd
            if hit.get("만기일"):
                md = dt.datetime.fromisoformat(hit["만기일"])
                if to_dt(t[3]) != md:
                    ch.append(f"만기 {md:%Y-%m-%d}")
                    t[3] = md
            if ch:
                memo.append(f"{t[0]} 조건: 약정서({hit['파일']}) - " + ", ".join(ch))
    cost = sum(v[2] or 0 for v in ic if v[3] == "사할차")
    tot = sum(t[1] for t in trs) or 1
    alloc = [int(x[1] * cost / tot) for x in trs]
    if alloc:
        alloc[0] = cost - sum(alloc[1:])
    if len(trs) > TR and os.environ.get("SPC_TR_ALL", "1") != "0":
        w_ = wb[TR_ALL] if TR_ALL in wb.sheetnames else wb.create_sheet(TR_ALL)
        for c_, h_ in enumerate(("구분", "액면금액", "발행일", "만기일", "액면이자율", "이자주기(월)", "첫 이자지급일", "이자 계산"), 1):
            w_.cell(1, c_, h_)
        for r_, t in enumerate(trs, 2):
            for c_, v_ in enumerate(t[:8], 1):
                w_.cell(r_, c_, v_)
    if len(trs) > TR:
        p0 = start or cutoff
        old = [k for k, t in enumerate(trs) if to_dt(t[3]) < p0]
        keep = [k for k in range(len(trs)) if k not in old]
        if len(keep) > TR - 1:
            old = [k for k, t in enumerate(trs) if to_dt(t[3]) <= cutoff]
            keep = [k for k in range(len(trs)) if k not in old]
        if old and len(keep) <= TR - 1:
            fa = sum(trs[k][1] for k in old)
            agg = [f"만기 도래분 합산({len(old)}개)", fa, min(trs[k][2] for k in old), max(trs[k][3] for k in old),
                   sum(trs[k][1] * trs[k][4] for k in old) / fa, trs[old[0]][5], trs[old[0]][6]]
            trs, alloc = [agg] + [trs[k] for k in keep], [sum(alloc[k] for k in old)] + [alloc[k] for k in keep]
            memo.append(f"사할차 트랜치 {len(old) + len(keep)}개 중 당기 전 만기 {len(old)}개는 한 줄로 합산(배부액 합계 유지)")
        elif os.environ.get("SPC_TR_ALL", "1") != "0":
            by = sorted(range(len(trs)), key=lambda k: to_dt(trs[k][3]))
            tail = sorted(by[TR - 1:])
            keep = sorted(by[:TR - 1])
            fa = sum(trs[k][1] for k in tail)
            mid = sorted(tail, key=lambda k: to_dt(trs[k][3]))[len(tail) // 2]
            agg = [f"만기 늦은 {len(tail)}개 합산", fa, trs[mid][2], trs[mid][3], sum(trs[k][1] * trs[k][4] for k in tail) / fa, trs[mid][5], trs[mid][6]]
            memo.append(f"[확인] 사채 회차 {len(trs)}개 > 양식 {TR}칸 → 만기 늦은 {len(tail)}개를 한 줄로 합산(액면·이자·배부액 합계 유지, 상각 기간은 {to_dt(trs[mid][3]):%Y-%m-%d} 만기로 어림) - 상각액 확인")
            trs, alloc = [trs[k] for k in keep] + [agg], [alloc[k] for k in keep] + [sum(alloc[k] for k in tail)]
        else:
            memo.append(f"사할차 트랜치 {len(trs)}개 > 양식 {TR}칸 → 앞 {TR}개만 기재, 확인 필요")
            trs, alloc = trs[:TR], alloc[:TR]
    _bt = None
    for k, t in enumerate(trs):
        if not t[6] and t[2] and os.environ.get("SPC_CONTRACT_TERMS", "1") != "0":
            try:
                import contract_parse
                _bt = contract_parse.bond_terms(folder) if _bt is None else _bt
            except Exception:
                _bt = []
            tag = re.search(r"\d+-\d+", str(t[0]))
            same = [c for c in _bt if c.get("발행금액") and abs(c["발행금액"] - t[1]) < 1 and c.get("첫이자지급일")]
            hit = next((c for c in same if tag and tag.group(0) in c["파일"]), None) or (same[0] if len(same) == 1 else None)
            if hit and dt.datetime.fromisoformat(hit["첫이자지급일"]) > to_dt(t[2]):
                t = list(t[:6]) + [dt.datetime.fromisoformat(hit["첫이자지급일"])] + list(t[7:])
                memo.append(f"{t[0]} 첫 이자일 {hit['첫이자지급일']}: 약정서({hit['파일'][:30]})")
        if not t[6] and t[2] and t[5]:
            t = list(t[:6]) + [add_months(t[2], t[5])] + list(t[7:])
        how = t[7] if len(t) > 7 else None
        for c, v in enumerate(t[:7], 1):
            s.cell(T0 + k, c, v)
        if how:
            s.cell(T0 + k, 15, how)
        s.cell(T0 + k, 10, solve_eir(t[1], t[2], t[3], t[4], t[5], t[6], alloc[k], how) if alloc[k] else t[4])

    span, py_now = accrual(rows, ct, base, cutoff)
    bw = wb["결산보정"]
    D0 = next(r for r in range(1, 60) if bw.cell(r, 1).value == "자금판No")
    for k, no in enumerate(span[:60]):
        bw.cell(D0 + 1 + k, 1, no)
    for i, k in enumerate(("미수수익", "선수수익", "선급비용", "미지급비용", "사채할인발행차금")):
        bw.cell(SUM0 + i, 8, bal.get(k, 0))

    gen_mode = not author
    ad = wb["추가자산관리수수료"]
    has_ad = any(r[7] == "추가수수료" for r in ct)
    end_prev = (start - dt.timedelta(days=1)) if start else None
    paid = sum(x["금액"] for x in rows if x.get("유출입") == "유출" and cmap_basis(ct, x) == "추가수수료"
               and start and start <= x["거래일"] <= cutoff)
    if prior and prior.get("추가기말") is not None:
        open_ad, src = prior["추가기말"], "전기 B 기말 이월"
    elif gen_mode:
        open_ad, src = 0, "확인 - 직전 표준 B 없음(생성 모드는 A 전기말로 역산하지 않음)"
    elif end_prev:
        open_ad = (prev_bal.get("미지급비용") or 0) - accrual(rows, ct, base, end_prev)[1]["미지급비용"]             - initial_accrual(ic, base, end_prev)["미지급비용"]
        src = "첫 변환: A 전기말 미지급비용 − 전기말 자금판·초기수수료 미지급"
    else:
        open_ad, src = 0, ""
    accr = (bal.get("미지급비용") or 0) - py_now["미지급비용"] - initial_accrual(ic, base, cutoff)["미지급비용"]         - open_ad + paid
    if gen_mode:
        accr = 0
        if os.environ.get("SPC_AD_PAID_EXPENSE", "1") != "0" and paid > open_ad:
            accr = round(paid - open_ad)
    ad_info = None
    if not has_ad and not gen_mode and (abs(open_ad) > 1 or abs(accr) > 1):
        memo.append(f"추가수수료 조항 없음 - A 미지급비용과 자금판 계산 차이(전기말 {open_ad:,.0f} / 당기 {accr:,.0f})는 "
                    f"원장에 넣지 않음(결산보정 요약의 차이로 표시)")
    if has_ad:
        ad[AD_B9] = open_ad
        ad["C9"] = src
        ad.cell(12, 1, cutoff); ad.cell(12, 2, accr)
        if gen_mode:
            ad.cell(12, 5, "미확정 - 잔여이익 정산형은 A 생성 단계에서 순손익 0으로 확정(B는 A를 읽지 않음)" + (" · 기초 미지급을 넘는 당기 지급분만 계상(지급 = 비용)" if accr else ""))
            memo.append("추가수수료 당기 계상 미확정(생성 모드) - 결산보정 미지급비용 차이에 그 금액이 그대로 보임")
        else:
            ad.cell(12, 5, "A 장부 계상액(표준화 역산: A 기말 미지급 − 자금판 미지급 − 기초 + 당기 지급)")
            N0 = 38
            ad.cell(N0, 2, pl["수익"]); ad.cell(N0 + 1, 2, pl["비용"] - accr); ad.cell(N0 + 2, 2, 0)
        ad_info = (open_ad, accr, paid, src)

    vs = wb["검증"]
    r0 = 22
    vs.cell(r0, 1, "사용 자료").font = openpyxl.styles.Font(bold=True)
    fa = os.path.abspath(folder)
    spc_dir_ = os.path.dirname(fa) if "자금판" in os.path.basename(fa) else fa
    asrc = _AUTHOR_SRC.get((spc_dir_, cutoff))
    show = lambda p_: os.path.relpath(p_, spc_dir_) if p_ and os.path.isabs(p_) and p_.startswith(spc_dir_) else (p_ or "없음")
    info = [("표준 A", os.path.basename(a_path) if a_path else "없음(생성 모드 - 비교는 생성 후)"), ("작성자 B(판단·정책 참고)", show(asrc)),
            ("영구조서(계약서·설립서류)", show(os.path.abspath(contracts)) if contracts else "없음")]
    info += [("자금판 파일", show(u)) for u in used[:15]]
    info += [("메모", m) for m in memo]
    for k, (a_, b_) in enumerate(info, 1):
        vs.cell(r0 + k, 1, a_)
        vs.cell(r0 + k, 2, str(b_)[:250])
    wb.save(out)
    for k, v in initial_accrual(ic, base, cutoff).items():
        py_now[k] += v
    return {"memo": memo, "proj": proj, "ad": ad_info, "py": dict(py_now), "rows": rows, "used": used, "span": span, "bal": bal, "ct": ct, "ic": ic, "base": base, "mcols": len(mc),
            "days": len(days), "terms": terms, "prior": prior["file"] if prior else None, "tranches": trs}

def initial_accrual(ic, base, d):
    ""
    tot = Counter()
    for v in ic:
        how = v[3]
        if how not in ("선급(딜기간)", "선수(딜기간)", "미지급(딜기간)") or not v[2]:
            continue
        a, b = v[4] or base[1], v[5] or base[2]
        if not (a and b and b > a):
            continue
        cum = v[2] if d >= b else 0 if d < a else int(v[2] * ((d - a).days + 1) / (b - a).days)
        acct = {"선급(딜기간)": "선급비용", "선수(딜기간)": "선수수익", "미지급(딜기간)": "미지급비용"}[how]
        tot[acct] += cum if how == "미지급(딜기간)" else v[2] - cum
    return tot

def general_info(folder, contracts, cutoff, gen, spc=""):
    ""
    import corp_info
    spc_dir = os.path.dirname(os.path.abspath(folder))
    author = find_author_b(folder, cutoff)
    info = corp_info.corp_info(contracts or os.path.join(spc_dir, "영구조서"), author, spc)
    per = lambda k, a, b: (f"제{gen[k]}기 ({gen[a]:%Y.%m.%d} ~ {gen[b]:%Y.%m.%d})", "표준양식 A 일반사항")         if gen.get(k) and gen.get(a) and gen.get(b) else ("해당 없음(제1기)" if gen.get("당기기수") == 1 else None,
                                                         "표준양식 A 일반사항")
    info["당기"] = per("당기기수", "당기초", "당기말")
    info["전기"] = per("전기기수", "전기초", "전기말")
    return info

_AUTHOR = {}
find_author_b_override = None

_AUTHOR_SRC = {}

def find_author_b(folder, cutoff):
    ""
    folder = os.path.abspath(folder)
    spc_dir = os.path.dirname(folder) if "자금판" in os.path.basename(folder) else folder
    key = (spc_dir, cutoff)
    if os.environ.get("SPC_NO_AUTHOR"):
        return None
    if key in _AUTHOR:
        return _AUTHOR[key]
    import inputs
    from convert_A import as_xlsx
    src = find_author_b_override or inputs.pick("B", spc_dir, cutoff)[0]
    _AUTHOR_SRC[key] = src
    try:
        _AUTHOR[key] = as_xlsx(src) if src else None
    except Exception:
        _AUTHOR[key] = None
    return _AUTHOR[key]

def cmap_basis(ct, x):
    c_ = next((r for r in ct if r[0] == x.get("항목")), None)
    return (c_[7] if c_ else None) or RULES["기본"]

def recalc(out):
    import xlcalc
    if xlcalc.backend() != "excel":
        import recalc_read
        return recalc_read.B(out, SUM0)
    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = __import__("xlcalc").excel_app()
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(os.path.abspath(out), UpdateLinks=0)
        xl.CalculateFullRebuild()
        xlcalc.safe_save(wb, out)
        d = wb.Worksheets("결산보정")
        res = OrderedDict()
        for r in range(SUM0, SUM0 + 5):
            res[d.Cells(r, 2).Value] = [d.Cells(r, c).Value for c in range(3, 10)]
        v = wb.Worksheets("검증")
        checks = []
        for r in range(6, 40):
            k = v.Cells(r, 1).Value
            if not k:
                break
            checks.append((k, v.Cells(r, 2).Value, v.Cells(r, 3).Value))
        wb.Close(False)
    finally:
        __import__("xlcalc").excel_done(xl)
        pythoncom.CoUninitialize()
    return res, checks

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    spc = opt("--spc") or ""
    cutoff = dt.datetime.strptime(a[1], "%Y-%m-%d")
    R = convert(a[0], cutoff, a[2], a[3], spc, opt("--contracts"), [opt("--format")] if opt("--format") else None)
    print(f"자금판 파일 {len(R['used'])}개 → 명세 {len(R['rows'])}행 · 지급일 {R['days']}행 × 돈 종류 {R['mcols']}열"
          f"{' (열 초과!)' if R['mcols'] > M_COLS else ''}, 결산보정 대상 후보 {len(R['span'])}행")
    print(f"계약조건: 기본 {R['base']}, 계약서 조건 {len(R['terms'])}건, 전기 B {R['prior'] or '없음'}")
    for v in R["ct"]:
        print(f"  ② {str(v[0])[:22]:22s} 기준 {v[7]:6s} 주기 {v[5]!s:4s} {v[6] or '':2s} | {v[2]}")
    for v in R["ic"]:
        print(f"  ③ {v[0]} {v[2]:,} {v[3]}")
    for t in R["tranches"]:
        print(f"  사할차 트랜치 {t[0]} 액면 {t[1]:,} {t[2]:%Y-%m-%d}~{t[3]:%Y-%m-%d} {t[4]:.4%} {t[5]}개월")
    for mm in R["memo"]:
        print("  모델:", mm)
    for y in R["proj"]:
        print(f"  예정 보완: {y['항목']} {y['거래일']:%Y-%m-%d} {y['금액']:,} (대상 {y['대상금액'] or 0:,})")
    if R["ad"]:
        o, c, pd_, src = R["ad"]
        print(f"  추가수수료: 기초 {o:,.0f}({src}) + 당기 계상 {c:,.0f} − 지급 {pd_:,.0f} = 기말 {o + c - pd_:,.0f}")
    res, checks = recalc(a[3])
    for k, v in res.items():
        if k in R["py"] and round(R["py"][k]) != round(v[0] or 0) + round(v[1] or 0):
            print(f"  ※ 거울 불일치 {k}: 파이썬 {R['py'][k]:,} / 시트 {(v[0] or 0) + (v[1] or 0):,}")
    print(f"  {'계정':8s} {'자금판':>14s} {'초기수수료':>12s} {'사할차':>12s} {'추가수수료':>12s} {'합계':>14s} {'A 기말':>14s} {'차이':>12s}")
    for k, v in res.items():
        f = lambda x: f"{x or 0:,.0f}" if not isinstance(x, str) else x
        print(f"  {k:8s} " + " ".join(f"{f(x):>14s}" for x in v))
    for k, b, c in checks:
        print(f"  [{c}] {k}: {b if isinstance(b, str) else f'{b or 0:,.0f}'}")
