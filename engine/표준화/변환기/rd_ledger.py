
""
import os, re, glob, unicodedata, datetime as dt
import openpyxl
from read_model import _row, _d, _n

nm = lambda s: re.sub(r"\s", "", str(s or ""))
HDR_SHEETS = ("ABCP+FEE", "ABL+ABCP", "ABS&FEE", "FEE&ABL", "ABL,ABCP,FEE", "ABCP+FEE(2)")
ACCT_SHEETS = ("자산관리계좌", "자산관리내역", "자산계좌관리")

def _spc_of_file(path):
    b = unicodedata.normalize("NFKC", os.path.basename(path))
    m = re.search(r"\d{3}\s*_\s*([가-힣A-Za-z0-9]+?)(?:\(유\)|\(주\)|유동화전문)?[\s_(]", b)
    return m.group(1) if m else None

def _norm(s):
    return re.sub(r"\s|\(유\)|\(주\)|㈜|유한회사|주식회사|유동화전문", "", unicodedata.normalize("NFKC", str(s)))

def detect(path):
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        sh = [nm(s).upper() for s in wb.sheetnames]
        wb.close()
    except Exception:
        return False
    has_acct = any(any(k in s for k in ACCT_SHEETS) for s in sh)
    if any(any(k in s for k in HDR_SHEETS) for s in sh) and has_acct:
        return True

    return has_acct and "전자원장" in os.path.basename(path) and any("기초자산" in s for s in sh)

def _date_of(path):
    ""
    p = unicodedata.normalize("NFKC", path).replace("\\", "/")
    cands = []
    for m in re.finditer(r"(20\d\d)[./_\-](\d{1,2})(?!\d)", p):
        cands.append((int(m.group(1)), int(m.group(2))))
    for m in re.finditer(r"[(\[_ ](\d\d)\.(\d\d)[)\]_ ]", p):
        cands.append((2000 + int(m.group(1)), int(m.group(2))))
    cands = [(y, mo) for y, mo in cands if 1 <= mo <= 12 and 2015 <= y <= 2040]
    return dt.date(*cands[-1], 1) if cands else None

def read_folder(paths, cutoff):
    mine = []
    for f in paths:
        name = _spc_of_file(f)
        if name and _norm(name) in _norm(os.path.dirname(f)):
            mine.append(f)
    if not mine:
        return {"rows": [], "ic": [], "tranches": [], "memo": ["전자원장: 이 SPC 이름의 전자원장 없음"]}
    import inputs
    pick = inputs.pick_cash(mine, cutoff, os.path.commonpath([os.path.dirname(p) for p in mine]))[0] or mine[0]
    res = read(pick, cutoff)
    res["memo"].insert(0, f"전자원장 {len(mine)}개 중 기준일 이전 최신: {os.path.relpath(pick, os.path.commonpath(mine))}")
    return res

def _rows(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]

def _find(rows, *words, start=0, stop=None):
    for i in range(start, min(len(rows), stop or len(rows))):
        cells = [nm(x) for x in rows[i]]
        if all(any(w in c for c in cells) for w in words):
            return i
    return None

def _col(H, *words, exclude=()):
    for j, x in enumerate(H):
        c = nm(x)
        if c and any(w in c for w in words) and not any(e in c for e in exclude):
            return j
    return None

def paydate_table(R):
    ""
    h = _find(R, "지급기일") or _find(R, "지급일")
    if h is None:
        return None, []
    H = R[h]
    cd = _col([nm(x) for x in H], "지급기일", "지급일")
    grp, cur = [], ""
    for j in range(len(H)):
        g = R[h - 1][j] if h >= 1 and j < len(R[h - 1]) else None
        if g not in (None, ""):
            cur = nm(g)
        grp.append(cur if H[j] not in (None, "") or g not in (None, "") or cur else "")
    sub = R[h + 1] if h + 1 < len(R) and not _d(R[h + 1][cd]) and any(isinstance(x, str) for x in R[h + 1]) else None
    labels = [grp[j] + "|" + nm(H[j]) + ("|" + nm(sub[j]) if sub and j < len(sub) and sub[j] else "") for j in range(len(H))]
    rows = []
    for r in R[h + (2 if sub else 1):]:
        d_ = _d(r[cd]) if cd < len(r) else None
        if not d_:
            if rows and any(_n(v) for v in r):
                break
            continue
        rows.append((d_, r))
    return labels, rows

SKIPCOL = ("합계", "소계", "잔액", "일수", "요일", "CD", "SPREAD", "금리", "할인률", "비율", "원천", "법인세", "지방",
           "세금", "응당일", "누적")

def read(path, cutoff=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    out, ic, memo = [], [], []
    sheets = {nm(ws.title).upper(): ws for ws in wb.worksheets}
    fee_ws = next((ws for k, ws in sheets.items() if any(h in k for h in HDR_SHEETS)), None)
    if fee_ws is None:
        fee_ws = next((ws for k, ws in sheets.items() if "기초자산" in k), None)

    pay_dates, abcp = [], []
    if fee_ws is not None:
        labels, pay_dates = paydate_table(_rows(fee_ws))
        L = [x.upper() for x in labels] if labels else []
        pick = lambda f: next((j for j, x in enumerate(L) if f(x)), None)
        c_iss = pick(lambda x: "ABCP" in x and "발행" in x and "금액" in x)
        c_red = pick(lambda x: "ABCP" in x and "상환" in x)
        c_int = pick(lambda x: "할인이자" in x)
        liab = [(j, x) for j, x in enumerate(L) if re.search(r"ABL|ABS", x) and "이자" in x and "조기" not in x
                and "할인" not in x and not any(k in x.split("|")[-1] for k in SKIPCOL)]
        rcf_on = os.environ.get("SPC_LEDGER_RCF", "1") != "0"
        c_rint = pick(lambda x: "RCF" in x and "이자" in x) if rcf_on else None
        c_rdraw = pick(lambda x: "RCF" in x and ("기표" in x or "인출" in x)) if rcf_on else None
        rcf_rate = None
        if c_rint is not None:
            for r in _rows(fee_ws)[:40]:
                if any("RCF" in nm(x).upper() for x in r if isinstance(x, str)):
                    rcf_rate = next((x for x in r if isinstance(x, float) and 0 < x < 0.3), None)
                    if rcf_rate:
                        break
        rcf_last, rcf_bal = None, 0
        liab = [(j, x) for j, x in liab if j != c_rint]
        fee_cols = []
        for j, x in enumerate(L):
            last = x.split("|")
            core = "".join(last[1:])
            if j in (c_iss, c_red, c_int, c_rint, c_rdraw) or any(j == a for a, _ in liab):
                continue
            if any(k in core for k in SKIPCOL) or not re.search(r"수수료|보수|보증료|관리|업무수탁|회계감사|기장|신평|신용평가", x):
                continue
            KW = r"수수료|보수|보증료|관리|업무|회계|기장|신평|신용평가|자문"
            parts = [p_ for p_ in (last[1], last[0], last[2] if len(last) > 2 else "") if p_]
            best = next((p_ for p_ in parts if re.search(KW, p_) and p_ not in ("수수료", "VAT", "부가세")), parts[0])
            name = re.sub(r"\(.*$", "", best).strip() or best
            if last[-1] in ("VAT", "부가세"):
                name += " 부가세"
            fee_cols.append((j, name))
        for k, (d_, r) in enumerate(pay_dates):
            nxt = pay_dates[k + 1][0] if k + 1 < len(pay_dates) else None
            prv = pay_dates[k - 1][0] if k else None
            g = lambda j: (_n(r[j]) or 0) if j is not None and j < len(r) else 0
            if g(c_iss):
                out.append(_row("유입", "ABCP", "원금", d_, g(c_iss), 회차=k + 1, 구분="발행"))
                if nxt:
                    out.append(_row("유출", "ABCP", "원금", nxt, g(c_iss), 회차=k + 1, 구분="상환(차환)"))
                abcp.append((d_, nxt, g(c_iss), g(c_int)))
            elif g(c_red) and not any(x["항목"] == "ABCP" and x["유출입"] == "유출" and x["거래일"] == d_ for x in out):
                out.append(_row("유출", "ABCP", "원금", d_, g(c_red), 구분="상환"))
            for j, lab in liab:
                v = g(j)
                if not v:
                    continue
                item = "ABL" if "ABL" in lab else "ABS"
                if "선취" in lab and nxt:
                    out.append(_row("유출", item, "이자", d_, v, 시작=d_, 종료=nxt, 구분="이자(선취)"))
                elif prv:
                    out.append(_row("유출", item, "이자", d_, v, 시작=prv, 종료=d_, 구분="이자(후취)"))
            if c_rdraw is not None and g(c_rdraw) > 0:
                out.append(_row("유입", "RCF", "원금", d_, g(c_rdraw), 구분="RCF 기표(전자원장)"))
                rcf_bal += g(c_rdraw)
                rcf_last = rcf_last or d_
            if c_rint is not None and g(c_rint) and rcf_last and d_ > rcf_last:
                v_ = abs(g(c_rint))
                amt_ = v_
                why_ = "RCF 이자(후취) - 전자원장 금액"
                if rcf_rate and rcf_bal:
                    amt_ = round(rcf_bal * rcf_rate * (d_ - rcf_last).days / 365)
                    why_ = f"RCF 이자(후취) - 원금 {rcf_bal:,.0f} × {rcf_rate:.4%} (전자원장 금액 {v_:,.0f})"
                out.append(_row("유출", "RCF", "이자", d_, amt_, 시작=rcf_last, 종료=d_, 대상금액=rcf_bal, 구분=why_))
                rcf_last = d_
            for j, name in fee_cols:
                v = g(j)
                if not v:
                    continue
                if "매입약정" in name or "신용공여" in name:
                    if nxt:
                        out.append(_row("유출", "매입약정수수료", "수수료", d_, v, 시작=d_, 종료=nxt, 회차=k + 1,
                                        구분="지급기일~다음 지급기일(선취)"))
                    continue
                if "금융자문" in name and k == 0:
                    ic.append([name, d_, v, "선급(딜기간)", None, None, "전자원장 첫 지급기일 금융자문수수료"])
                    out.append(_row("유출", name, "수수료", d_, v, 구분="초기", 초기=True))
                    continue
                out.append(_row("유출", name, "수수료", d_, v, 회차=k + 1, 구분="지급"))

    notes, faces = {}, {}
    ad_ws = next((ws for k, ws in sheets.items() if "ABCP내역" in k or "ABCP발행내역" in k or "ABCP세부" in k), None)
    if ad_ws is not None:
        R = _rows(ad_ws)
        i = 0
        while True:
            h = _find(R, "발행일", "만기일", "이자", start=i)
            if h is None and i == 0:
                h = _find(R, "발행", "만기", "이자", start=i)
            if h is None:
                break
            H = [nm(x) for x in R[h]]
            ci, cm, ca = _col(H, "발행일"), _col(H, "만기일"), _col(H, "이자")
            cf = _col(H, "금액", exclude=("매매", "이자"))
            for r in R[h + 1:]:
                if ci is None or cm is None or ca is None:
                    break
                s, e, v = (_d(r[ci]) if ci < len(r) else None), (_d(r[cm]) if cm < len(r) else None), \
                    (_n(r[ca]) if ca < len(r) else None)
                if s and e and v and cf is not None and cf < len(r) and _n(r[cf]):
                    faces[(s, e)] = faces.get((s, e), 0) + _n(r[cf])
                if nm(r[0]) in ("계", "합계") or (r[0] is None and s is None):
                    if nm(r[0]) in ("계", "합계"):
                        break
                    continue
                if s and e and v:
                    notes[(s, e)] = notes.get((s, e), 0) + v
            i = h + 1
    used = set()
    if not abcp and notes and os.environ.get("SPC_LEDGER_NOTES_ONLY", "1") != "0":
        abcp = [(ns, ne, faces.get((ns, ne)), None) for (ns, ne) in sorted(notes)]
        if os.environ.get("SPC_LEDGER_ABCP_ISSUE", "1") != "0":
            for ns, ne, face, _ in abcp[:1]:
                p0 = min((d0 for d0, _ in pay_dates), default=None)
                if face and (p0 is None or abs((_d(ns) - _d(p0)).days) <= 3) and \
                        not any(x["항목"] == "ABCP" and x["금액구분"] == "원금" and x["유출입"] == "유입" for x in out):
                    out.append(_row("유입", "ABCP", "원금", ns, face, 회차=1, 구분="발행 - ABCP내역 어음 합계(첫 묶음)"))
    for s, e, face, disc in abcp:
        v = next((tot for (ns, ne), tot in notes.items() if ns == s), None)
        end = next((ne for (ns, ne) in notes if ns == s), e)
        if v is None:
            v = disc
        if v and end:
            used.add(s)
            out.append(_row("유출", "ABCP", "이자", s, v, 시작=s, 종료=end, 대상금액=face,
                            구분="할인이자(선취)" + (" - ABCP내역 어음 합계" if s in {k[0] for k in notes} else "")))

    ba_ws = next((ws for k, ws in sheets.items() if "기초자산" in k), None)
    if ba_ws is not None and _find(_rows(ba_ws), "개시일", stop=80) is not None:
        R = _rows(ba_ws)
        i = 0
        while True:
            h = _find(R, "이자기간개시일", start=i) or _find(R, "개시일", "이자기간", start=i)
            if h is None:
                break
            H = R[h]
            Hs = [nm(x) for x in H]
            cs, cn, cp = _col(Hs, "개시일"), _col(Hs, "이자기간", exclude=("개시",)), _col(Hs, "지급일")
            sub = R[h - 1]
            top = R[h - 2]
            blocks = [j for j, x in enumerate(sub) if nm(x) == "발행잔액"]
            for j in blocks:
                name = next((str(top[t]) for t in range(j, max(-1, j - 3), -1) if t < len(top) and top[t]), f"기초자산{j}")
                name = re.split(r"\s*[\(（\-]", name.replace("→", ">").split(">")[-1])[0].strip() or name
                c_bal, c_rate, c_int, c_red = j, j + 1, j + 2, j - 1
                first = True
                for r in R[h + 1:]:
                    s = _d(r[cs]) if cs < len(r) else None
                    lab = nm(r[0]) + nm(r[1] if len(r) > 1 else "")
                    if "사채만기" in lab or "만기" in lab:
                        m_d = next((_d(x) for x in r if _d(x)), None)
                        red = _n(r[c_red]) if c_red < len(r) else None
                        if m_d and red:
                            out.append(_row("유입", name, "원금", m_d, red, 구분="만기 상환"))
                        break
                    if not s:
                        if any(v not in (None, "") for v in r[:3]):
                            break
                        continue
                    days = _n(r[cn]) if cn is not None and cn < len(r) else None
                    pay = (_d(r[cp]) if cp is not None and cp < len(r) else None) or s
                    bal, rate, v = (_n(r[c_bal]) if c_bal < len(r) else None), \
                        (_n(r[c_rate]) if c_rate < len(r) else None), (_n(r[c_int]) if c_int < len(r) else None)
                    if first and bal:
                        out.append(_row("유출", name, "원금", s, bal, 구분="인수"))
                        first = False
                    if v and days:
                        out.append(_row("유입", name, "이자", pay, v, 시작=s, 종료=s + dt.timedelta(days=int(days)),
                                        대상금액=bal, 금리=(rate or 0) * 100, 구분="이자(선취)"))
            i = h + 1

    if ba_ws is not None and not any(x["유출입"] == "유입" and x["금액구분"] == "이자" for x in out):
        labels, prow = paydate_table(_rows(ba_ws))
        if labels:
            groups = {}
            for j, x in enumerate(labels):
                g_, h_ = x.split("|")[0], "|".join(x.split("|")[1:])
                if g_ and not any(k in g_.upper() for k in ("합계", "원천", "세금", "ABCP", "유동화자산", "수수료", "FEE",
                                                             "법인세", "지방세", "후순위")):
                    groups.setdefault(g_, {})[h_] = j
            for g_, cols in groups.items():
                cb_ = next((j for h_, j in cols.items() if "원금잔액" in h_ or h_.startswith("잔액")), None)
                cr_ = next((j for h_, j in cols.items() if "원금상환" in h_), None)
                ci_ = next((j for h_, j in cols.items() if "이자" in h_ and "원천" not in h_), None)
                if ci_ is None:
                    continue
                name = re.sub(r"\(.*$", "", g_).strip() or "기초자산"
                pre = "선취" in "|".join(cols) and "후취" not in [h_ for h_, j in cols.items() if j == ci_][0]
                first = True
                for k, (d_, r) in enumerate(prow):
                    nxt = prow[k + 1][0] if k + 1 < len(prow) else None
                    prv = prow[k - 1][0] if k else None
                    bal = _n(r[cb_]) if cb_ is not None and cb_ < len(r) else None
                    if first and bal:
                        out.append(_row("유출", name, "원금", d_, bal, 구분="실행"))
                        first = False
                    red = _n(r[cr_]) if cr_ is not None and cr_ < len(r) else None
                    if red:
                        out.append(_row("유입", name, "원금", d_, red, 구분="상환"))
                    v = _n(r[ci_]) if ci_ < len(r) else None
                    if not v:
                        continue
                    if pre and nxt:
                        out.append(_row("유입", name, "이자", d_, v, 시작=d_, 종료=nxt, 대상금액=bal, 구분="이자(선취)"))
                    elif not pre and prv:
                        out.append(_row("유입", name, "이자", d_, v, 시작=prv, 종료=d_, 대상금액=bal, 구분="이자(후취)"))

    ac_ws = next((ws for k, ws in sheets.items() if any(a in k for a in ACCT_SHEETS)), None)
    vats_ = []
    if ac_ws is not None:
        R = _rows(ac_ws)
        h = _find(R, "거래일자", "출금")
        if h is None:
            h = next((x for x in (_find(R, "일자", "지급"), _find(R, "거래일", "출금"), _find(R, "일자", "출금")) if x is not None), None)
        if h is not None:
            H = [nm(x) for x in R[h]]
            cdt = _col(H, "거래일자") if _col(H, "거래일자") is not None else _col(H, "일자", "거래일")
            cac = _col(H, "계정과목", "적요", "내용", "내역", "거래내용")
            cout = _col(H, "출금") if _col(H, "출금") is not None else _col(H, "지급")
            _dd = _d
            if os.environ.get("SPC_LEDGER_STRDATE", "1") != "0":
                def _dd(v):
                    x = _d(v)
                    if x is None and isinstance(v, str):
                        m_ = re.fullmatch(r"\s*(20\d\d)[-./](\d{1,2})[-./](\d{1,2})\.?\s*", v)
                        if m_:
                            try:
                                x = dt.datetime(int(m_.group(1)), int(m_.group(2)), int(m_.group(3)))
                            except ValueError:
                                x = None
                    return x
            for r in R[h + 1:]:
                if (cac is not None and cac < len(r) and re.search(r"부가가치세|부가세|VAT", str(r[cac] or ""))
                        and cdt is not None and cout is not None and os.environ.get("SPC_LEDGER_VAT", "1") != "0"):
                    d_, v = _dd(r[cdt]), _n(r[cout])
                    if d_ and v:
                        vats_.append((re.sub(r"부가가치세|부가세|VAT|[()\s]", "", str(r[cac])), d_, v))
                    continue
                if cac is not None and cac < len(r) and "추가자산관리" in nm(r[cac]):
                    d_, v = _dd(r[cdt]), _n(r[cout])
                    if d_ and v:
                        out.append(_row("유출", "추가자산관리수수료", "수수료", d_, v, 구분="자산관리계좌 실제 지급"))
                elif any(re.search(r"IRS.*차액|스왑.*차액", nm(x)) for x in r) and cdt is not None and cout is not None and os.environ.get("SPC_LEDGER_IRS", "1") != "0":

                    d_, v = _dd(r[cdt]), _n(r[cout])
                    if d_ and v:
                        end_ = next((ne for (ns, ne) in notes if ns == d_), None) or next((e for s_, e, f_, i_ in abcp if s_ == d_ and e), None)
                        out.append(_row("유출", "IRS이자 차액", "이자", d_, v, 시작=d_ if end_ else None, 종료=end_,
                                        구분="자산관리계좌 실제 지급 - 같은 날 시작 ABCP 이자기간으로 안분" if end_ else "자산관리계좌 실제 지급(이자기간 못 찾음)"))

        for base_, d_, v in vats_:
            core_ = re.sub(r"수수료|용역|보수", "", base_)
            hit = next((x for x in out if x.get("유출입") == "유출" and x.get("금액구분") == "수수료" and x.get("거래일") == d_
                        and core_ and core_ in re.sub(r"수수료|용역|보수", "", nm(x.get("항목")))
                        and isinstance(x.get("금액"), (int, float)) and abs(x["금액"] * 0.1 - v) <= 1), None)
            if hit:
                net_ = hit["금액"]
                for x in out:
                    if x.get("항목") == hit["항목"] and x.get("금액구분") == "수수료" and x.get("금액") == net_:
                        x["금액"] = net_ + v
                        x["거래구분"] = f"{x.get('거래구분') or ''} + 부가세 {v:,.0f}(자산관리계좌 실제 지급, 면세 SPC 불공제 → 원가)".strip()
    if os.environ.get("SPC_LEDGER_DIAG", "1") != "0":
        memo.append(f"[진단] 전자원장 {os.path.basename(path)[:30]}: 시트 {list(sheets)[:12]} · 수수료 시트 {'있음' if fee_ws is not None else '없음'} "
                    f"· 지급기일 {len(pay_dates)}개 · ABCP 발행 {len(abcp)}건 · 어음 시트 {'있음' if ad_ws is not None else '없음'}(이자기간 {len(notes)}묶음) "
                    f"· 할인이자 줄 {sum(1 for x in out if x.get('항목') == 'ABCP' and x.get('금액구분') == '이자')} · IRS 차액 줄 {sum(1 for x in out if x.get('항목') == 'IRS이자 차액')} "
                    f"· 자산관리계좌 {'있음' if ac_ws is not None else '없음'}")
    if not out:
        memo.append(f"전자원장 형식 일부만 인식: {os.path.basename(path)}")
    return {"rows": out, "ic": ic, "tranches": [], "memo": memo}
