
""
import re, datetime as dt
import openpyxl

nm = lambda s: re.sub(r"\s", "", str(s or ""))
EXCEL0 = dt.datetime(1899, 12, 30)

def _d(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and 30000 < v < 80000:
        return EXCEL0 + dt.timedelta(days=int(v))
    return None

def _n(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

def _hdr(rows, *words, start=0):
    ""
    for i in range(start, len(rows)):
        cells = [nm(x) for x in rows[i]]
        if all(any(w in c for c in cells) for w in words):
            return i
    return None

def _col(row, *words, exclude=()):
    for j, x in enumerate(row):
        c = nm(x)
        if c and any(w in c for w in words) and not any(e in c for e in exclude):
            return j
    return None

def _row(io, item, kind, day, amt, **kw):
    r = {"유출입": io, "항목": item, "금액구분": kind, "거래일": day, "금액": amt, "거래구분": kw.pop("구분", "모델"),
         "회차": None, "상대처": None, "대상금액": None, "금리": None, "시작": None, "종료": None, "ID": None}
    r.update(kw)
    return r

def find_model_sheet(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    model, actual = None, None
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        if _hdr(rows, "이자지급일", "이자기산초일") is not None and _hdr(rows, "DATE") is not None:
            model = rows
        elif _hdr(rows, "Cash-In", "Cash-Out") is not None:
            actual = rows
    return model, actual

def actual_payments(rows):
    ""
    h = _hdr(rows, "Cash-In", "Cash-Out")
    sub = rows[h + 1]
    ci, co = _col(rows[h], "Cash-In"), _col(rows[h], "Cash-Out")
    out, dates, day = [], set(), None
    for r in rows[h + 2:]:
        if any(nm(x).startswith(("2.", "3.")) and len(nm(x)) < 30 for x in r[:3] if isinstance(x, str)):
            break
        d = _d(r[ci - 1]) if ci else None
        if d:
            day = d
            dates.add(d)
        if not day:
            continue
        for io, c in (("유입", ci), ("유출", co)):
            it, amt = r[c] if c < len(r) else None, _n(r[c + 1]) if c + 1 < len(r) else None
            if it and amt is not None:
                out.append((day, io, str(it).strip(), amt))
    return out, dates

def read_model(path, cutoff=None):
    ""
    rows, act = find_model_sheet(path)
    if rows is None:
        return [], [], []
    out, ic, memo = [], [], []
    src = "주관사 모델"

    h = _hdr(rows, "약정금액", "이자율", "대출실행일")
    H = rows[h]
    c_amt, c_rate, c_open, c_mat = (_col(H, "약정금액"), _col(H, "이자율"), _col(H, "대출실행일"), _col(H, "대출만기일"))
    tr = []
    for r in rows[h + 1:]:
        if _n(r[c_amt]) is None:
            break
        tr.append({"액면": r[c_amt], "금리": r[c_rate], "실행": _d(r[c_open]) or (tr[-1]["실행"] if tr else None),
                   "만기": _d(r[c_mat]) or (tr[-1]["만기"] if tr else None)})

    h = _hdr(rows, "이자지급일", "이자기산초일")
    H = rows[h]
    c_pay, c_s, c_e = _col(H, "이자지급일"), _col(H, "이자기산초일"), _col(H, "이자기산말일")
    c_get, c_back, c_tot = _col(H, "취득"), _col(H, "회수"), _col(H, "이자수익")
    tcols = [j for j, x in enumerate(H) if "에대한이자" in nm(x) and "셀다운" not in nm(x)]
    for k, j in enumerate(tcols):
        m = re.search(r"(선순위|후순위|중순위)", nm(H[j]))
        tr[k]["이름"] = f"대출채권({m.group(1) if m else k + 1})"
    if c_tot is not None and len(tcols) == len(tr) - 1:
        tcols.append(None)
        names = [t.get("이름", "") for t in tr[:-1]]
        tr[-1]["이름"] = "대출채권(후순위)" if any("선순위" in n for n in names) and len(tr) == 2 else f"대출채권({len(tr)})"
    for k, t in enumerate(tr):
        t.setdefault("이름", f"대출채권({k + 1})")
    first_day = None
    for r in rows[h + 1:]:
        if nm(r[c_pay]) in ("합계",) or (r[c_pay] is None and r[c_s] is None):
            if any(nm(x) == "합계" for x in r[:c_pay + 1]):
                break
            continue
        pay, s, e = _d(r[c_pay]), _d(r[c_s]), _d(r[c_e])
        if not pay:
            continue
        first_day = first_day or pay
        if c_get is not None and _n(r[c_get]):
            for t in tr:
                out.append(_row("유출", t["이름"], "원금", pay, t["액면"], 구분="대출 실행", 대상금액=t["액면"]))
        if c_back is not None and _n(r[c_back]):
            amt = r[c_back]
            t = next((t for t in tr if t["액면"] == amt), tr[0])
            out.append(_row("유입", t["이름"], "원금", pay, amt, 구분="회수"))
        if s and e and e > s:
            vals = [(_n(r[j]) or 0) if j is not None else 0 for j in tcols]
            tot = _n(r[c_tot]) if c_tot is not None else None
            if tot is not None and abs(sum(vals) - tot) > 1 and len(vals) > 1:
                vals[-1] = max(tot - sum(vals[:-1]), 0)
                if tcols[-1] is not None:
                    memo.append(f"{pay:%Y-%m-%d} 트랜치 이자 합계 ≠ 이자수익 → {tr[-1]['이름']} = 차액")
            for t, v in zip(tr, vals):
                if v:
                    out.append(_row("유입", t["이름"], "이자", pay, v, 대상금액=t["액면"], 금리=t["금리"] * 100,
                                    시작=s, 종료=e, 구분="이자(선취)"))
    loan_int = [x for x in out if x["금액구분"] == "이자"]

    h = _hdr(rows, "회차", "발행일", "만기일", "발행금액", "할인율")
    H = rows[h]
    c = {k: _col(H, *w, exclude=ex) for k, (w, ex) in {
        "회차": (("회차",), ()), "발행": (("발행일",), ()), "만기": (("만기일",), ()), "금액": (("발행금액",), ()),
        "율": (("할인율",), ()), "이자": (("ABSTB이자", "이자"), ("등록",)), "등록": (("등록수수료",), ()),
        "인수": (("인수수수료",), ()), "확약": (("매입확약",), ())}.items()}
    abstb = []
    for r in rows[h + 1:]:
        if nm(r[c["회차"]]) == "합계" or r[c["회차"]] is None:
            break
        iss, mat = _d(r[c["발행"]]), _d(r[c["만기"]])
        if not (iss and mat):
            continue
        g = lambda k: (_n(r[c[k]]) or 0) if c[k] is not None else 0
        a = {"회차": str(r[c["회차"]]), "발행": iss, "만기": mat, "금액": g("금액"), "율": g("율"), "이자": g("이자"),
             "등록": g("등록"), "인수": g("인수"), "확약모델": g("확약")}
        abstb.append(a)
        out.append(_row("유입", "ABSTB", "원금", iss, a["금액"], 회차=a["회차"], 구분="발행"))
        out.append(_row("유출", "ABSTB", "이자", iss, a["이자"], 회차=a["회차"], 대상금액=a["금액"], 금리=a["율"] * 100,
                        시작=iss, 종료=mat, 구분="할인이자(선취)"))
        out.append(_row("유출", "ABSTB", "원금", mat, a["금액"], 회차=a["회차"], 구분="상환"))

    for a in abstb:
        same = [x for x in loan_int if x["시작"] == a["발행"]]
        sib = [b for b in abstb if b["발행"] == a["발행"]]

        paired = len(sib) > 1 and sum(b["금액"] for b in sib) == sum(x["대상금액"] for x in same)
        match = ([x for x in same if x["대상금액"] == a["금액"]] if paired else []) or same
        a["확약"] = sum(x["금액"] for x in match) - a["이자"] - a["등록"] - a["인수"] if match else a["확약모델"]
        if a["확약모델"] and abs(a["확약"] - a["확약모델"]) > 1:
            memo.append(f"매입확약 {a['회차'].replace('회차', '')}회차: 모델 {a['확약모델']:,.0f} → 산식 {a['확약']:,.0f}"
                        f"(대출이자 − 할인이자 − 등록·인수수수료)")

    pays = []
    acts, adates = actual_payments(act) if act else ([], set())
    for d_, io, it, amt in acts:
        if io == "유출" and "매입확약" in nm(it) and amt:
            pays.append(d_)
    h7 = _hdr(rows, "DATE")
    H7 = rows[h7]
    c_date = _col(H7, "DATE")
    c_fee = next((j for j, x in enumerate(H7) if "매입확약" in nm(x) and "취급" not in nm(x)), None)
    for r in rows[h7 + 1:]:
        d_ = _d(r[c_date])
        if d_ and c_fee is not None and _n(r[c_fee]) and d_ not in adates:
            pays.append(d_)
    pays = sorted(set(pays))
    for a in abstb:
        if not a["확약"]:
            continue
        pd_ = next((p for p in pays if p >= a["발행"]), a["만기"])
        out.append(_row("유출", "매입확약수수료", "수수료", pd_, a["확약"], 회차=a["회차"], 대상금액=a["금액"],
                        시작=a["발행"], 종료=a["만기"], 구분="산정(잔여이익)" + (" 실적 지급일" if pd_ in adates else "")))

    h6 = None
    for i, r in enumerate(rows):
        if any("주1)" in nm(x) and "대출" in nm(x) for x in r):
            h6 = i
            break
    if h6 is not None:
        hh = _hdr(rows, "구분", "금액", "비고", start=h6)
        ca, cb_ = _col(rows[hh], "구분"), _col(rows[hh], "금액")
        for r in rows[hh + 1:hh + 15]:
            it, amt = nm(r[ca]), _n(r[cb_])
            if not it or amt is None or "출금" in it:
                continue
            if "대출실행" in it or "선취이자" in it:
                continue
            if "후순위" in it:
                out.append(_row("유입", "후순위대여", "원금", first_day, amt, 구분="대출 실행 시 차감 수취"))
                continue
            name = re.sub(r"\(.*\)", "", str(r[ca]).strip())
            name = name if "수취" in name or "유보" in name else name + " 수취"
            out.append(_row("유입", name, "수수료", first_day, amt, 구분="대출 실행 시 차감 수취", 초기=True))
            ic.append([name, first_day, amt, "선수(딜기간)", None, None, f"{src} 주1) 대출금 실행 차감"])
            if "유보" in it:
                ic.append([name + "(지급 예정)", first_day, amt, "미지급(딜기간)", None, None,
                           f"{src} 주1) '유보' - 셀다운 시 지급"])

    i = 0
    while True:
        hh = _hdr(rows, "금액(VAT포함)", "지급", start=i)
        if hh is None:
            break
        H = rows[hh]
        ci_, cv, ct_ = _col(H, "내용"), _col(H, "금액(VAT포함)"), _col(H, "지급조건", "지급시기")
        for r in rows[hh + 1:]:
            it, amt = r[ci_], _n(r[cv])
            if it is None or nm(it) == "합계":
                break
            if not amt:
                continue
            when = nm(r[ct_]) if ct_ is not None else ""
            if "만기" in when:
                memo.append(f"초기수수료 제외: {it} {amt:,.0f}(지급시기 '{r[ct_]}' - 만기 지급)")
                continue
            how = "당기비용" if "인지세" in nm(it) else "선급(딜기간)"
            ic.append([str(it).strip(), first_day, amt, how, None, None, f"{src} 유동화비용표({r[ct_] or ''})"])
        i = hh + 1

    grp = rows[h7 - 1]
    sides, side = {}, None
    for j, x in enumerate(H7):
        g = nm(grp[j]) if j < len(grp) else ""
        side = "유입" if "Cashin" in g else "유출" if "Cashout" in g else side
        sides[j] = side
    SKIP = ("DATE", "전단채할인대금", "대출이자", "대출상환", "합계", "Balance", "대출금실행", "전단채상환", "취급수수료")
    for j, x in enumerate(H7):
        h_ = nm(x)
        if not h_ or any(s in h_ for s in SKIP) and not ("매입확약" in h_ and "취급" in h_):
            continue
        if "매입확약" in h_ and "취급" not in h_:
            continue
        name = str(x).replace("\n", " ").strip()
        if "매입확약" in h_ and "취급" in h_:
            name = "취급수수료 지급"
        kind = "원금" if "후순위" in h_ else "세금" if "원천세" in h_ else "수수료" if "수수료" in h_ or "비용" in h_ \
            else "기타"
        if "원천세" in h_:
            kind = "기타"
        for r in rows[h7 + 1:]:
            d_ = _d(r[c_date])
            v = _n(r[j]) if j < len(r) else None
            if d_ and v:
                item = "후순위대여" if "후순위" in h_ else name
                if name == "취급수수료 지급":
                    if d_ == first_day:
                        ic.append(["취급수수료", d_, v, "선급(딜기간)", None, None, f"{src} 현금흐름표 딜 개시일 지급"])
                    else:
                        memo.append(f"취급수수료 지급 {v:,.0f}({d_:%Y-%m-%d}) - 유보분 지급으로 보고 초기수수료표에 넣지 않음"
                                    f"(미지급(딜기간) 계상과 상계 여부 확인 필요)")
                out.append(_row(sides[j] if "상환" not in h_ else "유출", item, kind, d_, v, 구분="모델 현금흐름",
                                초기=kind == "수수료" and ("금융자문" in h_ or "유동화비용" in h_ or "취급" in name)))
    return out, ic, memo

def detect(path):
    ""
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets[:15]:
                W = {nm(v) for r in ws.iter_rows(max_row=150, max_col=40, values_only=True) for v in r if isinstance(v, str)}
                if "이자기산초일" in W and "DATE" in W:
                    return True
        finally:
            wb.close()
    except Exception:
        return False
    return False

def read(path, cutoff=None):
    rows, ic, memo = read_model(path, cutoff)
    return {"rows": rows, "ic": ic, "tranches": [], "memo": memo}
