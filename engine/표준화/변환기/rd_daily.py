
""
import os, re, glob, datetime as dt
import openpyxl
from read_model import _row, _d, _n, nm

DATE_SHEET = re.compile(r"(\d{2})[.\-]?(\d{2})[.\-]?(\d{2})")

def _sheet_date(title):
    t = re.sub(r"[★◈\s]", "", title)
    m = DATE_SHEET.match(t)
    if not m:
        return None
    y, mo, d = (int(x) for x in m.groups())
    try:
        return dt.datetime(2000 + y, mo, d)
    except ValueError:
        return None

def _ym(path):
    for m in reversed(list(re.finditer(r"(?:20)?(\d\d)[.\-_](\d\d)", path.replace("\\", "/")))):
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12 and 15 <= y <= 40:
            return dt.date(2000 + y, mo, 1)
    return None

def _open(path):
    try:
        with open(path, "rb") as f:
            if f.read(2) != b"PK":
                return None
        return openpyxl.load_workbook(path, data_only=True)
    except Exception:
        return None

def _kind_of(path):
    ""
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        with open(path, "rb") as f:
            if f.read(2) != b"PK":
                return None
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None
    try:
        names = [ws.title for ws in wb.worksheets]
        dated = [n for n in names if _sheet_date(n)]
        if {"ABS이자상환내역", "대출이자income"} & set(nm(n) for n in names):
            return "nh_sched"
        if len(dated) >= 1:
            ws = wb[dated[-1]]
            words = {nm(v) for r in ws.iter_rows(max_row=30, max_col=12, values_only=True) for v in r if isinstance(v, str)}
            if "입금내역" in words or "일일거래내역요약" in words:
                return "shinhan"
            if "현금유입내역" in words or "현금유출내역" in words:
                return "nh_daily"
    finally:
        wb.close()
    return None

def detect(path):
    return _kind_of(path) is not None

INFLOW = re.compile(r"대출이자|대출채권이자|기초자산이자|채권이자|이자수익|취급수수료수익|수수료수익")
SKIP_BLOCK = re.compile(r"IRS|ABS상환원리금|상환원리금계산")
RESIDUAL = re.compile(r"추가자금관리|추가자산관리|추가신용공여|자산관리수수료\(ABS원리금|잔여")

def _canon(title):
    t = re.sub(r"\[[^\]]*\]|\([^)]*\)?|（.*", "", str(title))
    t = re.sub(r"\s+", "", t)
    t = re.sub(r"[_\-]?(SHB|신한은행|하나|다올|유진투자증권).*$", "", t)
    if re.search(r"ABCP|전단채|기업어음", t):
        return "ABCP"
    if re.search(r"^대출이자|대출채권이자|채권이자", t):
        return "대출채권"
    for k in ("ABL", "RCF", "매입약정수수료", "신용공여수수료", "업무위탁수수료", "업무수탁수수료", "금융자문수수료",
              "자산관리수수료", "자금관리수수료", "신탁보수"):
        if k in t:
            return k
    return t[:20] or "기타"

def _principal_name(label):
    t = nm(label)
    if re.search(r"ABCP|전단채|기업어음", t):
        return "ABCP"
    if re.search(r"ABL", t):
        return "ABL"
    if re.search(r"RCF|한도대출|약정원화대출", t):
        return "RCF"
    if re.search(r"대출실행|대출채권상환|기초자산회수|대출원금|대출상환", t):
        return "대출채권"
    if re.search(r"ABS원리금|ABS원금|사채원금|원금상환", t):
        return "사채"
    if "자본금" in t:
        return "자본금"
    return None

def _shinhan_sheet(ws, day, out, residual):
    rows = [list(r) for r in ws.iter_rows(max_col=14, values_only=True)]

    h = next((i for i, r in enumerate(rows) if "입금내역" in [nm(x) for x in r]), None)
    if h is not None:
        H = [nm(x) for x in rows[h]]
        ci, cia, coa, co = H.index("입금내역"), H.index("입금액"), H.index("지급액"), H.index("지급내역")
        for r in rows[h + 1:h + 40]:
            if any("TOTAL" in str(x).upper() or "합계" in nm(x) for x in r[:4] if x):
                break
            for lab, amt, io in ((r[ci], r[cia], "유입"), (r[co], r[coa], "유출")):
                v = _n(amt)
                if not lab or not v or v < 1:
                    continue
                lb = nm(lab)
                if re.search(r"이자|수수료|보수", lb) and not re.search(r"원천|법인세|지방", lb):
                    continue
                pn = _principal_name(lb)
                if pn:
                    out.append(_row(io, pn, "원금", day, v, 구분=f"자금판 {str(lab)[:20]}"))
                else:
                    kind = "기타"
                    out.append(_row(io, re.sub(r"[_\s].*$", "", str(lab).strip())[:20] or "기타", kind, day, v,
                                    구분="자금판 입출금"))

    title = None
    for i, r in enumerate(rows):
        a = r[0]
        is_head = any(nm(x) in ("시작일", "종료일", "발행일", "만기일") for x in r[1:4] if isinstance(x, str))
        if (isinstance(a, str) and a.strip() and not _d(a) and not re.match(r"^[\d.,\s]+$", a.strip())
                and not is_head and not re.match(r"^\d{4}-\d\d-\d\d", a.strip())):
            if not (len(r) > 1 and _d(r[1])) and nm(a) not in ("금액", "명목금액"):
                if RESIDUAL.search(nm(a)):
                    residual.add(nm(a))
                title = a.strip()

        dts = [(j, _d(x)) for j, x in enumerate(r[1:6], 1) if _d(x)]
        s, e = (dts[0][1], dts[1][1]) if len(dts) >= 2 else (None, None)
        ej = dts[1][0] if len(dts) >= 2 else 2
        if not (title and s and e and e > s) or SKIP_BLOCK.search(nm(title)):
            continue
        if not (abs((day - s).days) <= 5 or abs((day - e).days) <= 5):
            continue
        amt = None
        for r2 in rows[i + 1:i + 5]:
            hit = next((j for j, x in enumerate(r2[:8]) if isinstance(x, str) and
                        re.search(r"합계|Total|이자금액|할인이자|대출이자금액|^할인$", nm(x), re.I)
                        and not re.search(r"발행대금|원리금|손익", nm(x))), None)
            if hit is not None and hit + 1 < len(r2) and _n(r2[hit + 1]):
                amt = _n(r2[hit + 1])
                break
            if any(_d(x) for x in r2[1:6]):
                break
        if amt is None:
            head_ = rows[i - 1] if i > 0 else []
            for j in range(ej + 1, min(ej + 4, len(r))):
                if _n(r[j]) is not None:
                    hl = nm(head_[j]) if len(head_) > j else ""
                    if "발행" not in hl:
                        amt = _n(r[j])
                    break
        if not amt or amt <= 0:
            continue
        it = _canon(title)
        io = "유입" if INFLOW.search(nm(title)) else "유출"
        kind = "이자" if "이자" in title or it in ("ABCP", "대출채권", "ABL", "RCF") else "수수료"
        rate = _n(r[3]) if False else None
        out.append(_row(io, it, kind, day, amt, 시작=s, 종료=e, 대상금액=_n(r[0]), 구분=f"자금판 '{title[:16]}'"))

def _cash_flow_sheet(ws, out, tranches):
    ""
    rows = [list(r) for r in ws.iter_rows(max_col=200, values_only=True)]
    h = next((i for i, r in enumerate(rows[:10]) if any(nm(x) == "(Princ)" for x in r)), None)
    if h is None:
        return
    H = [nm(x) for x in rows[h]]
    cpay = next((j for j, x in enumerate(H) if x == "지급일"), 3)
    cper = next((j for j, x in enumerate(H) if x == "계산기간"), 1)
    pairs = [(j, j + 1) for j, x in enumerate(H) if x == "(Princ)" and j + 1 < len(H) and H[j + 1] == "(Int)"]
    data = [r for r in rows[h + 1:] if len(r) > cpay and _d(r[cpay]) and _d(r[cper])]
    for k, (cp, ci) in enumerate(pairs):
        face, rate = _n(rows[h + 1][cp]), _n(rows[h + 1][ci])
        name = "사채"
        prev = None
        for r in data:
            pay, per = _d(r[cpay]), _d(r[cper])
            p, it = _n(r[cp]) or 0, _n(r[ci]) or 0
            if prev and it > 0:
                out.append(_row("유출", name, "이자", pay, it, 시작=prev, 종료=per, 대상금액=face,
                                회차=f"T{k + 1}", 구분="자금판 cash flow(월할)"))
            if p > 0 and prev:
                out.append(_row("유출", name, "원금", pay, p, 구분="자금판 cash flow 상환"))
            prev = per
        if face:
            tranches.append([name, face, data[0][cper] if data else None, None, rate, 1, None])

def _nh_daily_sheet(ws, day, out):
    rows = [list(r) for r in ws.iter_rows(max_col=8, values_only=True)]
    h = next((i for i, r in enumerate(rows) if "현금유입내역" in [nm(x) for x in r]), None)
    if h is None:
        return
    for r in rows[h + 1:h + 30]:
        for lab, amt, io in ((r[0], r[1], "유입"), (r[2], r[3], "유출")):
            v = _n(amt)
            lb = nm(lab)
            if not lab or not v or re.search(r"잔액|합계|총출금|총입금", lb):
                continue
            if re.search(r"이자|수수료|보수", lb) and not re.search(r"원천|법인세|지방", lb):
                continue
            pn = _principal_name(lb)
            out.append(_row(io, pn or (re.sub(r"\(.*", "", str(lab)).strip()[:20] or "기타"),
                            "원금" if pn else "기타", day, v, 구분="자금판 입출금"))

def _nh_sched(wb, out):
    bounds = set()
    for sn, io, item in (("ABS이자상환내역", "유출", "사채"), ("대출이자income", "유입", "대출채권")):
        ws = next((w for w in wb.worksheets if nm(w.title) == sn), None)
        if ws is None:
            continue
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        h = next((i for i, r in enumerate(rows[:12]) if "이자계산기간초일" in [nm(x) for x in r]), None)
        if h is None:
            continue
        H = [nm(x) for x in rows[h]]
        cs, ce, cp = H.index("이자계산기간초일"), H.index("이자계산기간말일"), H.index("상환일자")
        crate = next((j for j, x in enumerate(H) if "금리" in x), None)
        cprin = cp + 2 if crate is not None else cp + 1
        cint = cprin + 1
        for r in rows[h + 2:]:
            s, e, p = _d(r[cs]), _d(r[ce]), _d(r[cp])
            if not (s and e and p):
                continue
            pr, it = _n(r[cprin]) or 0, _n(r[cint]) or 0
            if e > s and it > 0:
                bounds.update({s, e})
                out.append(_row(io, item, "이자", p, it, 시작=s, 종료=e,
                                금리=(_n(r[crate]) or 0) * 100 if crate is not None else None, 구분=f"일정표 {sn}"))
            if pr > 0:
                out.append(_row("유입" if io == "유입" else "유출", item, "원금", p, pr, 구분=f"일정표 {sn} 원금"))
    ws = next((w for w in wb.worksheets if "업무위탁" in w.title), None)
    if ws is not None:
        pays = []
        for r in ws.iter_rows(values_only=True):
            d_ = next((_d(x) for x in r if _d(x)), None)
            v = next((_n(x) for x in r if _n(x) and _n(x) > 1000), None)
            if d_ and v and any("업무위탁" in nm(x) for x in r if isinstance(x, str)):
                pays.append((d_, v))
        snap = lambda d_: min(bounds, key=lambda b: abs((b - d_).days)) if bounds and \
            min(abs((b - d_).days) for b in bounds) <= 3 else d_
        for (d0, _), (d1, v) in zip(pays, pays[1:]):
            out.append(_row("유출", "업무위탁수수료", "수수료", d1, v, 시작=snap(d0), 종료=snap(d1),
                            구분="일정표 업무위탁수수료(직전 지급일~지급일 후취)"))

def _extend(out, horizon):
    from collections import defaultdict
    g = defaultdict(list)
    for x in out:
        if x["금액구분"] == "수수료" and x.get("시작") and x.get("종료"):
            g[(x["항목"], x["유출입"])].append(x)
    add = []
    for (it, io), xs in g.items():
        xs.sort(key=lambda x: x["종료"])
        if len(xs) < 2:
            continue
        a, b = xs[-2], xs[-1]
        la, lb = (a["종료"] - a["시작"]).days, (b["종료"] - b["시작"]).days
        if abs(la - lb) > 4 or lb < 25:
            continue
        months = max(1, round(lb / 30.4))
        lag = (b["거래일"] - b["종료"]).days if b["거래일"] >= b["종료"] - dt.timedelta(days=5) else None
        if lag is None:
            continue
        s, e = b["종료"], _add_months(b["종료"], months)
        while s < horizon:
            pay = (e + dt.timedelta(days=lag)) if lag is not None else s
            add.append(_row(io, it, b["금액구분"], pay, b["금액"], 시작=s, 종료=e, 대상금액=b.get("대상금액"),
                            금리=b.get("금리"), 구분="예정(반복 추정)"))
            s, e = e, _add_months(e, months)
    out += add

def _add_months(d, n):
    import calendar
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))

def read_folder(paths, cutoff):
    want = dt.date(cutoff.year, cutoff.month, 1)
    kinds = {}
    for p in paths:
        k = _kind_of(p)
        if k:
            kinds.setdefault(k, []).append(p)
    out, tranches, memo, residual = [], [], [], set()
    last_actual = None
    stale = None

    def latest(ps):

        if not ps:
            return []
        import inputs
        try:
            best = inputs.pick_cash(ps, cutoff, os.path.commonpath([os.path.dirname(p) for p in ps]))[0]
        except ValueError:
            best = None
        rest = sorted([p for p in ps if p != best], key=lambda p: (inputs.written_of(p) or dt.date(1900, 1, 1),
                                                                     __import__("inputs").fmtime(p)), reverse=True)
        return ([best] if best else []) + rest

    for k in ("shinhan", "nh_daily"):
        for p in latest(kinds.get(k, [])):
            wb = _open(p)
            if wb is None:
                memo.append(f"읽을 수 없는 자금판(DRM 암호화 등): {os.path.basename(p)}")
                continue
            for ws in wb.worksheets:
                day = _sheet_date(ws.title)
                if day:
                    last_actual = max(last_actual or day, day)
                    (_shinhan_sheet(ws, day, out, residual) if k == "shinhan" else _nh_daily_sheet(ws, day, out))
                elif nm(ws.title).lower() == "cashflow":
                    _cash_flow_sheet(ws, out, tranches)
            memo.append(f"일자별 자금판: {os.path.basename(p)} (시트 {len(wb.worksheets)}개)")
            break
    for p in latest(kinds.get("nh_sched", [])):
        wb = _open(p)
        if wb is None:
            continue
        sched = []
        _nh_sched(wb, sched)
        if last_actual:
            drop = [x for x in sched if x["유출입"] == "유입" and x["금액구분"] == "이자" and x.get("시작")
                    and x["거래일"] > last_actual + dt.timedelta(days=5) and x["거래일"] <= x["시작"] + dt.timedelta(days=5)]
            if drop and last_actual < cutoff - dt.timedelta(days=60):

                keep = [x for x in drop if x["거래일"] <= cutoff + dt.timedelta(days=31)]
                drop = [x for x in drop if x not in keep]
                if keep:
                    for x in keep:
                        x["거래구분"] = f"{x.get('거래구분') or ''} - 일정표 추정(자금판 {last_actual:%Y-%m-%d} 이후 없음)".strip()
                    memo.append(f"확인 - 실적 자금판이 {last_actual:%Y-%m-%d}까지뿐 → 기준일 무렵까지 일정표 선취 수취 {len(keep)}건은 추정으로 포함")
            if drop:
                memo.append(f"실적 자금판 마지막 {last_actual:%Y-%m-%d} 이후 일정표 선취 수취 {len(drop)}건 제외(수취 근거 없음)")
            sched = [x for x in sched if x not in drop]
        ym = _ym(p)
        if ym and dt.date(cutoff.year, cutoff.month, 1) > ym.replace(year=ym.year + 1):
            stale = dt.datetime(ym.year + 1, ym.month, 1)
            cut = [x for x in sched if (x.get("시작") or x["거래일"]) >= stale]
            sched = [x for x in sched if x not in cut]
            memo.append(f"동반 일정표 자료시점 {ym:%Y-%m}이 기준일보다 1년 넘게 앞섬 → {stale:%Y-%m-%d} 이후 일정 {len(cut)}건 "
                        f"제외(조기상환·해산 여부 확인 필요)")
        out += sched
        memo.append(f"동반 일정표: {os.path.basename(p)}")
        break

    seen, uniq = set(), []
    for x in out:
        key = (x["유출입"], x["항목"], x["금액구분"], x.get("시작"), x.get("종료"), round(x["금액"]),
               None if x.get("시작") else x["거래일"])
        if key not in seen:
            seen.add(key)
            uniq.append(x)
    out = uniq
    dates = [x["거래일"] for x in out] + [x["종료"] for x in out if x.get("종료")]
    if dates:
        last_prin = max((x["거래일"] for x in out if x["금액구분"] == "원금" and x["유출입"] == "유출"
                         and x["항목"].startswith("사채")), default=None)
        horizon = max(max(dates), dt.datetime(cutoff.year, cutoff.month, cutoff.day) + dt.timedelta(days=200))
        if last_prin:
            horizon = min(horizon, last_prin)
        if stale:
            horizon = min(horizon, stale)
        _extend(out, horizon)
    for r in sorted(residual):
        nm_ = "추가자금관리수수료(추가수수료)" if "추가" in r else "자산관리수수료(잔여·추가수수료)"
        if out:
            out.append(_row("유출", nm_, "수수료", min(x["거래일"] for x in out), 0, 구분="자금판 조항(잔여이익형) 표지"))
            memo.append(f"자금판에 잔여이익형 수수료 조항 '{r[:24]}' → 추가자산관리수수료 원장으로 관리")
    return {"rows": out, "ic": [], "tranches": [], "memo": memo}

def read(path, cutoff):
    return read_folder([path], cutoff)
