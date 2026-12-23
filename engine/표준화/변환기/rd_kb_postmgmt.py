
""
import os, re, datetime as dt
from collections import Counter, OrderedDict
from read_model import _row, _n

nm = lambda s: re.sub(r"\s", "", str(s or ""))
CORE = lambda s: re.sub(r"\(유\)|\(주\)|㈜|유한회사|주식회사|유동화전문|[\s()]", "", str(s or ""))
EXCEL0 = dt.datetime(1899, 12, 30)

def _sheets(path):
    out = OrderedDict()
    if path.lower().endswith(".xls"):
        import xlrd
        bk = xlrd.open_workbook(path)
        for sh in bk.sheets():
            out[sh.name] = [sh.row_values(r) for r in range(sh.nrows)]
    else:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            out[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    return out

def _date(v):
    if isinstance(v, dt.datetime):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and 30000 < v < 80000:
        return EXCEL0 + dt.timedelta(days=int(v))
    if isinstance(v, str):
        m = re.match(r"^\s*(20\d\d)[.\-/](\d{1,2})[.\-/](\d{1,2})", v)
        if m:
            try:
                return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
    return None

def _num(v):
    if isinstance(v, str):
        v = v.replace(",", "").strip()
        try:
            return float(v)
        except ValueError:
            return None
    return _n(v)

def _hdr(rows, need_any_groups, start=0, limit=None):
    ""
    for i in range(start, min(len(rows), limit or len(rows))):
        H = [nm(x) for x in rows[i]]
        if all(any(any(w == h or (len(w) > 2 and w in h) for h in H) for w in grp) for grp in need_any_groups):
            return i
    return None

def _col(H, *words, exclude=()):
    for w in words:
        for j, h in enumerate(H):
            if (h == w or (len(w) > 2 and w in h)) and not any(e in h for e in exclude):
                return j
    return None

def _is_kb(S, fname):
    names = list(S)
    acct = any(re.search(r"자산관리계좌|보통계좌|보통예금", s) for s in names)
    cp = any(re.search(r"CP|ABPC|어음|발행", s, re.I) for s in names)
    dang = any("당좌" in s for s in names)
    other = any(re.search(r"발행일\s*현금흐름|전자원장|월별현금흐름|법인세관리대장", s) for s in names) or "전자원장" in fname
    return acct and (cp or dang) and not other

def detect(path):
    b = os.path.basename(path)
    if b.startswith("~$") or not b.lower().endswith((".xls", ".xlsx", ".xlsm")):
        return False
    if "사후관리" not in b:
        return False
    try:
        if b.lower().endswith(".xls"):
            import xlrd
            bk = xlrd.open_workbook(path, on_demand=True)
            names = bk.sheet_names()
            bk.release_resources()
        else:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True)
            names = wb.sheetnames
            wb.close()
    except Exception:
        return False
    return _is_kb(OrderedDict((n, None) for n in names), b)

def company(S, path):
    for rows in S.values():
        for r in rows[:6]:
            for j, v in enumerate(r):
                if nm(v).startswith("고객명") and j + 1 < len(r):
                    nxt = next((x for x in r[j + 1:] if isinstance(x, str) and x.strip()), None)
                    if nxt:
                        return CORE(nxt)
    b = os.path.basename(path)
    b = re.sub(r"^사후관리보고서_", "", b)
    return CORE(re.split(r"_사후관리|_\d{6,8}|\.xls", b)[0])

def report_date(path):
    m = re.findall(r"(?<!\d)(20\d{6}|\d{6})(?!\d)", os.path.basename(path))
    for s in reversed(m):
        try:
            return dt.datetime.strptime(s, "%Y%m%d") if len(s) == 8 else dt.datetime.strptime(s, "%y%m%d")
        except ValueError:
            continue
    return None

def spc_key(paths):
    ""
    common = os.path.commonpath([os.path.dirname(p) for p in paths]) if paths else ""
    parts = common.replace("\\", "/").split("/")
    for p in reversed(parts):
        if not p or re.search(r"자금판|거래내역|사후관리|연결|회사제시|회신|B파일|^\[|^\d\d[.\-]\d\d$|^T$|^20\d\d", p):
            continue
        return CORE(p)
    return ""

def ledger(S):
    ""
    out = []
    for sn, rows in S.items():
        if not re.search(r"계좌|보통예금|당좌|제\S*차", sn) or re.search(r"이자유보|원천세유보|대출금입금", sn):
            continue
        h = _hdr(rows, [("일자", "거래일"), ("지급액", "출금금액", "출금"), ("입금액", "입금금액", "입금"), ("잔액",)], limit=15)
        if h is None:
            continue
        H = [nm(x) for x in rows[h]]
        cd, co, ci, cb = (_col(H, "일자", "거래일"), _col(H, "지급액", "출금금액", "출금", exclude=("사유", "계좌")),
                          _col(H, "입금액", "입금금액", "입금", exclude=("사유",)), _col(H, "잔액"))
        cm = _col(H, "내역", "적요", "입금사유", exclude=("입/지급처",))
        dang = "당좌" in sn
        for r in rows[h + 1:]:
            d = _date(r[cd]) if cd < len(r) else None
            if not d:
                continue
            g = lambda c: (_num(r[c]) or 0) if c is not None and c < len(r) else 0
            memo = str(r[cm]).strip() if cm is not None and cm < len(r) and r[cm] is not None else ""
            if g(ci) or g(co):
                out.append((d, g(ci), g(co), g(cb), memo, "당좌" if dang else "자산관리"))
    return out

def cp_blocks(S):
    ""
    blocks = OrderedDict()
    for sn, rows in S.items():
        i = 0
        while True:
            h = _hdr(rows, [("발행일",), ("만기일",), ("발행액면", "액면"), ("선이자",)], start=i)
            if h is None:
                break
            H = [nm(x) for x in rows[h]]
            c1, c2, ca, ci = _col(H, "발행일"), _col(H, "만기일"), _col(H, "발행액면", "액면"), _col(H, "선이자")
            cr = _col(H, "발행금리")
            cf = _col(H, "매입약정수수료")
            k = h + 1
            while k < len(rows):
                r = rows[k]
                if _hdr(rows[k:k + 1], [("발행일",), ("만기일",)]) == 0:
                    break
                s, e = (_date(r[c1]) if c1 < len(r) else None), (_date(r[c2]) if c2 < len(r) else None)
                a, it = (_num(r[ca]) if ca < len(r) else None), (_num(r[ci]) if ci < len(r) else None)
                if s and e and e > s and a:
                    b = blocks.setdefault((s, e), {"액면": 0, "선이자": 0, "금리": None, "매입약정": 0, "시트": sn})
                    b["액면"] += a
                    b["선이자"] += it or 0
                    b["금리"] = b["금리"] or (_num(r[cr]) if cr is not None and cr < len(r) else None)
                    b["매입약정"] += (_num(r[cf]) or 0) if cf is not None and cf < len(r) else 0
                k += 1
            i = k
    return blocks

def loan_table(S):
    ""
    for sn, rows in S.items():
        h = _hdr(rows, [("대출금액", "대출금", "대출잔액"), ("이자금액", "대출이자")], limit=20)
        if h is None:
            continue
        H = [nm(x) for x in rows[h]]
        cs = _col(H, "초일")
        ce = _col(H, "말일")
        cp = _col(H, "이자지급일")
        if cs is None and cp is None:
            cs = _col(H, "발행일", "일자")
            ce = ce if ce is not None else _col(H, "만기일")
        cday = _col(H, "경과일수", "계산일수", "대출이자기간", "일수")
        cprin = _col(H, "대출금액", "대출잔액", "대출금", exclude=("상환",))
        camt = _col(H, "이자금액", "대출이자", exclude=("이자율", "이자기간", "기간"))
        crate = _col(H, "이자율", "대출이자율", "대출금리")
        if camt is None:
            continue
        raw = []
        for r in rows[h + 1:]:
            g = lambda c: r[c] if c is not None and c < len(r) else None
            amt = _num(g(camt))
            s = _date(g(cs)) if cs is not None else _date(g(cp))
            if not s or not amt or amt <= 0:
                continue
            e = _date(g(ce)) if ce is not None else None
            if e is None and _num(g(cday)) and 0 < _num(g(cday)) < 400:
                e = s + dt.timedelta(days=int(_num(g(cday))))
            pay = _date(g(cp)) if cp is not None else s
            rate = _num(g(crate))
            raw.append([s, e, pay or s, amt, _num(g(cprin)), rate])
        for k, x in enumerate(raw):
            if x[1] is None and k + 1 < len(raw):
                x[1] = raw[k + 1][0]

        last = None
        for r in rows[h + 1:]:
            for c in (ce, cs, cp):
                d = _date(r[c]) if c is not None and c < len(r) else None
                if d:
                    last = max(last or d, d)
        out = [tuple(x) for x in raw if x[1] and x[1] > x[0]]
        if out:
            return out, last, sn
    return [], None, None

FEE = re.compile(r"수수료|비용|보수|자문|평가|설립")
NOT_INIT = re.compile(r"매입약정|인지|법인세|지방|원천|이자|환급|송금")

def read(path, cutoff=None):
    S = _sheets(path)
    rows, ic, memo = [], [], []
    L = ledger(S)
    B = cp_blocks(S)
    loans, last_day, lsheet = loan_table(S)

    for (s, e), b in B.items():
        rate = b["금리"] * 100 if b["금리"] and b["금리"] < 1 else b["금리"]
        rows.append(_row("유입", "ABCP", "원금", s, b["액면"], 구분="발행"))
        rows.append(_row("유출", "ABCP", "원금", e, b["액면"], 구분="상환"))
        if b["선이자"]:
            rows.append(_row("유출", "ABCP", "이자", s, b["선이자"], 대상금액=b["액면"], 금리=rate, 시작=s, 종료=e,
                             구분="할인이자(선취)"))
        if b["매입약정"]:
            rows.append(_row("유출", "매입약정수수료", "수수료", s, b["매입약정"], 대상금액=b["액면"], 시작=s, 종료=e,
                             구분="발행내역 매입약정수수료"))

    if loans:
        first = loans[0]
        if first[4]:
            rows.append(_row("유출", "대출채권", "원금", first[0], first[4], 구분="대출 실행(이자표 첫 기간)"))
        for s, e, pay, amt, prin, rate in loans:
            r_ = rate * 100 if rate and rate < 1 else rate
            rows.append(_row("유입", "대출채권", "이자", pay, amt, 대상금액=prin, 금리=r_, 시작=s, 종료=e,
                             구분=f"대출이자({lsheet})"))
    deal_end = max([e for _, e, *_ in loans] + ([last_day] if last_day else []), default=None)

    first_cp = min((s for s, _ in B), default=None)
    loan_dates = {pay for _, _, pay, *_ in loans} | {s for s, *_ in loans}
    od = [x for x in L if x[5] == "자산관리" and "대출이자" in nm(x[4]) and x[2] > 0]
    neg = any(x[3] < 0 for x in L if x[5] == "자산관리")
    for d, inn, out, bal, m, acct in L:
        if acct == "당좌":
            continue
        mm = nm(m)
        if "매입약정" in mm and out:
            blk = next(((s, e) for (s, e) in B if abs((s - d).days) <= 5), None)
            if blk and not B[blk]["매입약정"]:
                rows.append(_row("유출", "매입약정수수료", "수수료", d, out, 대상금액=B[blk]["액면"], 시작=blk[0], 종료=blk[1],
                                 구분="계좌 매입약정수수료"))
            continue
        if od and neg and "대출이자" in mm and out:
            continue
        core_m = nm(re.sub(r"\(.*?\)|\(.*$", "", m))
        if first_cp and d == first_cp and out and FEE.search(core_m) and not NOT_INIT.search(core_m):
            name = re.sub(r"\(.*$", "", m).strip()[:20] or "초기수수료"
            rows.append(_row("유출", name, "수수료", d, out, 구분="초기수수료(계좌)", 초기=True))
            ic.append([name, d, out, "선급(딜기간)", d, deal_end, f"사후관리보고서 계좌 {d:%Y-%m-%d} 지급"])
            continue

        if (B and inn and any(abs((s - d).days) <= 1 for s, _ in B) and inn > 1e9) or \
           (B and out and any(abs((e - d).days) <= 1 for _, e in B) and out > 1e9) or "대출금입금" in mm or \
           (inn and d in loan_dates and re.search(r"이자|LS|지주|대출|^$", mm)):
            continue
        kind = "세금" if re.search(r"법인세|지방|원천|국고|환급", mm) else "수수료" if FEE.search(mm) else "기타"
        name = re.sub(r"[:：].*$|\d{6,}", "", m).strip()[:20] or ("입금" if inn else "출금")
        if kind == "세금":
            kind = "기타"
        rows.append(_row("유입" if inn else "유출", name, kind, d, inn or out, 구분="계좌 거래내역"))

    if od and neg:
        acct_rows = [x for x in L if x[5] == "자산관리"]
        prev = None
        rate = None
        for d, inn, out, bal, m, _ in od:
            start = prev or min(x[0] for x in acct_rows if x[3] < 0)
            rows.append(_row("유출", "유동성공여 이자", "이자", d, out, 시작=start, 종료=d, 구분="계좌 대출이자(후취)"))

            seg = [x for x in acct_rows if start <= x[0] < d]
            acc, cur, day = 0, None, start
            bal_at = next((x[3] for x in reversed(acct_rows) if x[0] <= start), 0)
            for x in seg:
                acc += max(-bal_at, 0) * (x[0] - day).days
                day, bal_at = x[0], x[3]
            acc += max(-bal_at, 0) * (d - day).days
            if acc:
                rate = round(out * 365 / acc, 4)
            prev = d
        if prev and rate and cutoff and prev <= cutoff:
            bal_c = next((x[3] for x in reversed(acct_rows) if x[0] <= cutoff), 0)
            if bal_c < 0:
                nxt = prev + dt.timedelta(days=31)
                amt = int(-bal_c * rate * (nxt - prev).days / 365)
                rows.append(_row("유출", "유동성공여 이자", "이자", nxt, amt, 대상금액=-bal_c, 금리=rate * 100,
                                 시작=prev, 종료=nxt, 구분="예정(기준일 잔액 × 직전 금리)"))
                memo.append(f"유동성공여 이자: 기준일 잔액 {-bal_c:,.0f} × 직전 금리 {rate:.2%} → 다음 지급 예정 줄")
    memo.append(f"사후관리보고서 {os.path.basename(path)}: 계좌 {len(L)}건 · ABCP 회차 {len(B)} · 대출이자 {len(loans)}기간")
    return {"rows": rows, "ic": ic, "tranches": [], "memo": memo}

def read_folder(paths, cutoff):
    ""
    key = spc_key(paths)
    k5 = key[:5]
    fname_co = lambda p: CORE(re.split(r"_사후관리|_\d{6,8}|\.xls", re.sub(r"^사후관리보고서_", "", os.path.basename(p)))[0])

    info = []
    for p in paths:
        c = fname_co(p)
        if c and k5 and not (k5 in c or c[:5] in key):
            info.append((p, c, report_date(p)))
            continue
        if not c:
            try:
                c = company(_sheets(p), p)
            except Exception:
                continue
        info.append((p, c, report_date(p)))
    mine = [x for x in info if k5 and (k5 in x[1] or x[1][:5] in key)]
    memo = []
    if not mine:
        top = Counter(c for _, c, _ in info).most_common(1)
        mine = [x for x in info if top and x[1] == top[0][0]]
        memo.append(f"폴더 이름({key})과 맞는 보고서 없음 → 가장 많은 회사 '{top[0][0] if top else ''}' 보고서 사용")
    if not mine:
        return {"rows": [], "ic": [], "tranches": [], "memo": memo}
    cd = dt.datetime(cutoff.year, cutoff.month, cutoff.day) if cutoff else None
    before = sorted([x for x in mine if x[2] and (not cd or x[2] <= cd)], key=lambda x: (x[2], len(x[0])))
    after = sorted([x for x in mine if x[2] and cd and x[2] > cd], key=lambda x: x[2])
    pick = (before or after or mine)[-1 if before else 0]
    if not before:
        memo.append(f"기준일 이전 보고서 없음 → {os.path.basename(pick[0])}")
    res = read(pick[0], cutoff)
    res["memo"] = memo + [f"대상 SPC '{key}' 보고서 {len(mine)}개 중 {os.path.basename(pick[0])}"] + res["memo"]
    return res
