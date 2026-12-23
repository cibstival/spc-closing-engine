
""
import os, re, glob, datetime as dt
import openpyxl
from read_model import _row, _d, _n

nm = lambda s: re.sub(r"\s", "", str(s or ""))
PENALTY = 0.08
ISSUE_KW = re.compile(r"발행분담금|등록수수료|코드|인수수수료|실사|법률|법무|신용평가|신평|ESG")
YM = re.compile(r"(?:20)?(\d\d)[.\-_](\d\d)")

def _ym(path):
    for m in reversed(list(YM.finditer(path.replace("\\", "/")))):
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12 and 15 <= y <= 40:
            return dt.date(2000 + y, mo, 1)
    return None

def _code(path):
    ""
    m = re.search(r"신보(20\d\d)제(\d+)차", path)
    return f"{m.group(1)}-{int(m.group(2))}" if m else None

def _sheets(path):
    if path.lower().endswith(".xls"):
        import xlrd
        bk = xlrd.open_workbook(path, on_demand=True)
        out = {}
        for k, n in enumerate(bk.sheet_names()):
            sh = bk.sheet_by_index(k)
            out[n] = [sh.row_values(r) for r in range(sh.nrows)]
        return out
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets}
    wb.close()
    return out

_KIND = {}

def _names_head(path, n=20):
    ""
    if path.lower().endswith(".xls"):
        import xlrd
        bk = xlrd.open_workbook(path, on_demand=True)
        names = bk.sheet_names()
        head = []
        if "거래내역" in names:
            sh = bk.sheet_by_name("거래내역")
            head = [sh.row_values(r) for r in range(min(n, sh.nrows))]
        return names, head
    import zipfile, html
    with zipfile.ZipFile(path) as z:
        names = [html.unescape(x) for x in re.findall(r'<(?:\w+:)?sheet [^>]*name="([^"]+)"', z.read("xl/workbook.xml").decode("utf-8"))]

        if "거래내역" not in names:
            return names, []
        return names, _xml_head(z, "거래내역", n)

def _xml_head(z, sheet, n):
    ""
    import xml.etree.ElementTree as ET
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rid = re.search(r'<(?:\w+:)?sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(sheet), wbx) or \
        re.search(r'<(?:\w+:)?sheet [^>]*r:id="([^"]+)"[^>]*name="%s"' % re.escape(sheet), wbx)
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    tgt = re.search(r'<Relationship [^>]*Id="%s"[^>]*Target="([^"]+)"' % rid.group(1), rels) or \
        re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % rid.group(1), rels)
    t = tgt.group(1).lstrip("/")
    t = t if t.startswith("xl/") else "xl/" + t
    rows, need = [], set()
    with z.open(t) as f:
        cur = None
        for ev, el in ET.iterparse(f, ("start", "end")):
            tag = el.tag.rsplit("}", 1)[-1]
            if ev == "start" and tag == "row":
                cur = []
            elif ev == "end" and tag == "c" and cur is not None:
                v = next((x.text for x in el.iter() if x.tag.rsplit("}", 1)[-1] in ("v", "t") and x.text), None)
                if el.get("t") == "s" and v is not None:
                    need.add(int(v))
                    v = ("s", int(v))
                cur.append(v)
                el.clear()
            elif ev == "end" and tag == "row":
                rows.append(cur)
                cur = None
                if len(rows) >= n:
                    break
    if need and "xl/sharedStrings.xml" in z.namelist():
        ss, k, top = {}, 0, max(need)
        with z.open("xl/sharedStrings.xml") as f:
            for ev, el in ET.iterparse(f):
                if el.tag.rsplit("}", 1)[-1] == "si":
                    if k in need:
                        ss[k] = "".join(x.text or "" for x in el.iter() if x.tag.rsplit("}", 1)[-1] == "t")
                    k += 1
                    el.clear()
                    if k > top:
                        break
        rows = [[ss.get(v[1]) if isinstance(v, tuple) else v for v in r] for r in rows]
    return rows

def _kind(path):
    ""
    if path in _KIND:
        return _KIND[path]
    res = (None, [])
    try:
        names, head = _names_head(path)
        if "거래내역" in names and "월별현금흐름" in names and any(re.search(r"\d{4}-\d+차요약", n) for n in names):
            res = ("보고서", names)
        elif any({"거래일자", "증가", "감소", "내용"} <= {nm(x) for x in r} for r in head):
            res = ("거래내역", names)
    except Exception:
        pass
    _KIND[path] = res
    return res

def detect(path):
    return _code(path) is not None and _kind(path)[0] is not None

def _bday(d_):
    ""
    while d_.weekday() >= 5:
        d_ += dt.timedelta(days=1)
    return d_

def _ds(v):
    ""
    d_ = _d(v)
    if d_ is None and isinstance(v, str):
        m = re.match(r"\s*(\d{4})[-./](\d{1,2})[-./](\d{1,2})", v)
        if m:
            d_ = dt.datetime(int(m[1]), int(m[2]), int(m[3]))
    return d_

def _ns(v):
    ""
    n_ = _n(v)
    if n_ is None and isinstance(v, str):
        t = re.sub(r"[,\s원]", "", v)
        if re.fullmatch(r"-?\d+(\.\d+)?", t):
            n_ = float(t)
    return n_

def _cash_report(rows):
    ""
    h = next(i for i, r in enumerate(rows) if {"일자", "지급액", "입금액"} <= {nm(x) for x in r})
    H = [nm(x) for x in rows[h]]
    cd, co, ci, cn = H.index("일자"), H.index("지급액"), H.index("입금액"), next(j for j, x in enumerate(H) if x == "내역")
    out = []
    for r in rows[h + 1:]:
        d_ = _ds(r[cd]) if cd < len(r) else None
        if not d_:
            continue
        for io, c in (("유출", co), ("유입", ci)):
            v = _ns(r[c]) if c < len(r) else None
            if v:
                out.append((d_, io, str(r[cn] or "").strip(), v))
    return out

def _cash_ledger(rows):
    ""
    h = next(i for i, r in enumerate(rows) if {"거래일자", "증가", "감소"} <= {nm(x) for x in r})
    H = [nm(x) for x in rows[h]]
    cd, ci, co, cn = H.index("거래일자"), H.index("증가"), H.index("감소"), H.index("내용")
    out = []
    for r in rows[h + 1:]:
        d_ = _d(r[cd]) if cd < len(r) else None
        if not d_:
            continue
        for io, c in (("유입", ci), ("유출", co)):
            v = _n(r[c]) if c < len(r) else None
            if v:
                out.append((d_, io, str(r[cn] or "").strip(), v))
    return out

def _kind_of(name):
    n = nm(name)
    if re.search(r"원천|법인세|지방세|지방소득|국고환급", n):
        return "세금"
    if re.search(r"원금|양수대금|예치금|인수대금|ABS교환|차환대금|보증채무이행|구상채무|변제금", n):
        return "원금" if "이자" not in n else "이자"
    if re.search(r"이자", n):
        return "이자"
    if re.search(r"수수료|보증료|보수|분담금", n):
        return "수수료"
    return "기타"

LABELS = [
    (r"보증채무이행|구상채무", "구상채무(신보 대위변제)", "원금"),
    (r"ABS교환", "ABS교환결제", "기타"),
    (r"^사채|^ABS|유동화증권|유동화사채", "유동화사채 원리금", None),
    (r"정기예금", "정기예금", None),
    (r"사모사채|채권원리금|기초자산|원리금회수|조기상환|차환기업|차환업체|전액상환|일반보증전환|경과이자|분기이자|대출채권|회전대출|"
     r"연체이자", "기초자산(사모사채)", None),
    (r"신용보증료|신보보증료|^보증료", "신용보증료", "수수료"),
    (r"여신거래약정|신용공여", "신용공여수수료", "수수료"),
    (r"업무수탁|업무위탁", "업무수탁수수료", "수수료"),
    (r"자산관리", "자산관리수수료", "수수료"),
    (r"자금관리", "자금관리수수료", "수수료"),
    (r"예탁|업무수수료", "예탁·업무수수료", "수수료"),
    (r"국고|환급|원천|법인세|지방세|지방소득", "세금·환급", "세금"),
    (r"기장|감사|세무", "기장·감사수수료", "수수료"),
    (r"대출이자|차입이자", "대출이자", "이자"),
    (r"결산이자|예금이자|이자수익", "예금이자", "이자"),
    (r"발행분담금|발행제비용|등록|코드|인수|실사|법률|법무|신용평가|신평|정기평가", "발행·평가비용", "수수료"),
    (r"법적절차|채권보전|가격자문|송달|파산|대지급|경매|소송", "부실채권 회수비용", "기타"),
    (r"자본금", "자본금", "원금"),
    (r"오입금", "오입금·반환", "기타"),
]

def _label(name):
    n = nm(name)
    for pat, lab, kind in LABELS:
        if re.search(pat, n):
            return lab, kind or ("이자" if re.search(r"이자|수수료", n) else "원금")
    return "기타 입출금", "기타"

def _tname(g):
    g = re.sub(r"\(주\d*\)", "", str(g))
    g = re.sub(r"\s+", " ", g).strip()
    return g if "사채" in g else re.sub(r"^(선순위|후순위|중순위)", r"\1 사채", g)

def _cash_rows(cash, trs):
    ""
    out = []
    for d_, io, name, v in cash:
        t = next((t for t in trs if io == "유입" and abs(v - t[1]) < 1 and abs((d_ - t[2]).days) <= 10), None)
        if t:
            out.append(_row(io, t[0], "원금", d_, v, 구분=f"발행({name})"))
            continue
        lab, kind = _label(name)
        out.append(_row(io, lab, "기타" if kind in ("이자", "수수료") else kind, d_, v, 구분=f"거래내역 실적: {name}"))
    return out

def _passthrough(cash):
    ""
    by = {}
    for d_, io, n, v in cash:
        by.setdefault(d_, {"유입": [], "유출": []})[io].append(v)
    return {d_ for d_, x in by.items() if x["유출"] and any(abs(i - sum(x["유출"])) < 1 for i in x["유입"])}

def _dsd_tranches(spc_dir, code, cutoff):
    ""
    import prior_dsd
    y, n = code.split("-")
    key = f"{y}제{n}차"
    fs = []
    import inputs as _inp
    for f in glob.glob(os.path.join(spc_dir, "**", "*.dsd"), recursive=True):
        if _inp.EXCLUDE.search(_inp.rel(f, spc_dir)):
            continue
        b = os.path.basename(f)
        if key in b and ("감사보고서" in b or "검토보고서" in b):
            d_ = _ym(f)
            if d_ and d_ <= dt.date(cutoff.year, cutoff.month, 1):
                fs.append((d_, f))
    for _, f in sorted(fs, reverse=True):
        try:
            rows = prior_dsd.note_rows(f).get("부채명세")
        except Exception:
            rows = None
        if rows:
            return [{"구분": r.get("구분") or "", "발행일": r.get("발행일"), "만기일": r.get("만기일"),
                     "이율": (r.get("이자율") or 0) / 100, "액면": round((r.get("액면금액") or 0) * 1000),
                     "비고": r.get("비고") or ""} for r in rows if isinstance(r.get("발행일"), dt.datetime)], f
    return [], None

def _spc_dir(path):
    m = re.match(r"(.*?[\\/](?:SPC|샘플)[\\/][^\\/]+[\\/][^\\/]+)", path)
    return m.group(1) if m else os.path.dirname(path)

def _summary(sh):
    ""
    tr, fees, grid = [], {}, []
    for r in sh:
        cells = [x for x in r]
        t = next((str(x) for x in cells if isinstance(x, str) and re.search(r"선순위|후순위", x) and "합계" not in x), None)
        nums = [x for x in cells if _n(x) is not None]
        ds = [_d(x) for x in cells if _d(x)]
        if t and len(ds) >= 2 and nums:
            amt = next((x for x in nums if x > 1e8), None)
            rate = next((x for x in nums if 0 < x < 0.2), None)
            coupon = next((x for x in nums if 1e6 < x < (amt or 0) * 0.2), None) if amt else None
            if amt and rate:
                tr.append((t.strip(), amt, ds[0], ds[1], rate, coupon))
        lab = next((nm(x) for x in cells if isinstance(x, str) and nm(x) in ("자금관리", "자산관리", "업무수탁", "신용공여",
                                                                          "신용보증료")), None)
        if lab:
            rate = next((x for x in nums if 0 < x < 0.1), None)
            fees[lab] = rate
    h = next((i for i, r in enumerate(sh) if "대상기간" in [nm(x) for x in r] and "보증료" in [nm(x) for x in r]), None)
    if h is not None:
        H = [nm(x) for x in sh[h]]
        cs, cf, ca = H.index("대상기간"), H.index("보증료"), H.index("대상금액") if "대상금액" in H else None
        for r in sh[h + 1:]:
            s_, e_ = _d(r[cs]) if cs < len(r) else None, _d(r[cs + 1]) if cs + 1 < len(r) else None
            v = _n(r[cf]) if cf < len(r) else None
            if s_ and e_ and v:
                grid.append((s_, e_, v, _n(r[ca]) if ca is not None else None))
    return tr, fees, grid

def _read_report(path, cutoff, spc_dir, code):
    S = _sheets(path)
    out, memo, ic, tranches = [], [], [], []
    cash = _cash_report(S["거래내역"])
    last_cash = max((d_ for d_, *_ in cash), default=None)
    summ = next(v for k, v in S.items() if re.search(r"\d{4}-\d+차요약", k))
    tr_rep, fees, grid = _summary(summ)
    tr_dsd, dsd = _dsd_tranches(spc_dir, code, cutoff)

    trs = [(t["구분"], t["액면"], t["발행일"], t["만기일"], t["이율"]) for t in tr_dsd] or \
          [(t[0], t[1], t[2], t[3], t[4]) for t in tr_rep]
    if dsd:
        memo.append(f"트랜치: DSD 부채명세({os.path.basename(dsd)})")

    out += _cash_rows(cash, trs)
    for t in trs:
        if t[3] > (last_cash or cutoff):
            out.append(_row("유출", t[0], "원금", t[3], t[1], 구분="만기 상환(예정)"))

    def last_paid(pat):
        xs = [(d_, v) for d_, io, n, v in cash if io == "유출" and re.search(pat, nm(n))]
        return max(xs)[1] if xs else None
    plan = [("업무수탁수수료", r"업무수탁", "후취"), ("자산관리수수료", r"자산관리", "후취"), ("자금관리수수료", r"자금관리", "후취"),
            ("신용공여수수료", r"여신거래약정|신용공여수수료", "선취")]
    for s_, e_, guar, base in grid:
        if not (s_ <= cutoff < e_ or (last_cash and e_ > last_cash) or (cutoff - dt.timedelta(days=40) < e_ <= cutoff)):
            continue
        for t in trs:
            if "선순위" in t[0] and t[2] <= s_ < t[3]:
                cp = int(t[1] * t[4] / 4)
                out.append(_row("유출", t[0], "이자", e_, cp, 대상금액=t[1], 금리=t[4] * 100, 시작=s_, 종료=e_,
                                구분="산정(분기 후급)"))
        out.append(_row("유출", "신용보증료", "수수료", s_, guar, 대상금액=base, 시작=s_, 종료=e_, 구분="산정(보증료 대상기간표)"))
        for name, pat, pre in plan:
            v = last_paid(pat)
            if not v:
                continue
            if pre == "선취":
                out.append(_row("유출", name, "수수료", s_, v, 시작=s_, 종료=e_, 구분="산정(직전 실제 지급액, 분기 선취)"))
            else:
                out.append(_row("유출", name, "수수료", e_, v, 구분=f"산정(직전 실제 지급액) - 대상기간 {s_:%Y-%m-%d}~{e_:%Y-%m-%d} 후취"))
    for t in trs:
        if "후순위" in t[0]:
            memo.append(f"{t[0]} 만기 일시 이자 → 장기미지급비용(234): 결산보정 요약(미지급비용 211) 밖 - "
                        f"기준일 {int(t[1] * t[4] * ((cutoff - t[2]).days + 1) / 365):,}원 참고")

    mh = S.get("월별현금흐름") or []
    h = next((i for i, r in enumerate(mh) if {"연월", "원금", "이자"} <= {nm(x) for x in r}), None)
    if h is not None:
        H = [nm(x) for x in mh[h]]
        for r in mh[h + 1:]:
            d_ = _d(r[H.index("연월")])
            if d_ and last_cash and d_ > last_cash:
                for k in ("원금", "이자"):
                    v = _n(r[H.index(k)])
                    if v:
                        out.append(_row("유입", f"기초자산(사모사채) {k}", "기타", d_, v, 구분="월별현금흐름(예정)"))

    issue = min((t[2] for t in trs), default=None)
    if issue:
        skip = _passthrough(cash)
        cost = sum(v for d_, io, n, v in cash if io == "유출" and abs((d_ - issue).days) <= 15 and ISSUE_KW.search(nm(n))
                   and "환급" not in n and d_ not in skip)
        tot = sum(t[1] for t in trs)
        sen = [t for t in trs if "선순위" in t[0]]
        if cost and sen:
            share = round(cost * sum(t[1] for t in sen) / tot)
            ic.append(["사채발행비(선순위 배부)", issue, share, "사할차", None, None,
                       f"거래내역 발행 직접비용 {cost:,} × 선순위 액면 비중"])
            memo.append(f"후순위 배부분 {cost - share:,} → 후순위사채할인발행차금(230): 사할차 요약(222) 밖")
            for t in sen:
                first = next((e_ for s_, e_, *_ in grid if e_ > t[2]), None)
                tranches.append([t[0], t[1], t[2], t[3], t[4], 3, first])

    moved = 0
    for x in out:
        if str(x.get("거래구분") or "").startswith("산정") and x.get("유출입") == "유출" and x.get("거래일") and x.get("금액"):
            pre_ok = os.environ.get("SPC_SINBO_PREPAY_EARLY", "1") != "0" and x.get("항목") == "신용보증료"
            hit = next((d_ for d_, io, n, v in sorted(cash) if io == "유출" and abs(v - x["금액"]) <= 1
                        and (0 < (d_ - x["거래일"]).days <= 7 or (pre_ok and -7 <= (d_ - x["거래일"]).days < 0))), None)

            if hit:
                x["거래구분"] = f"{x['거래구분']} - 실제 지급 {hit:%Y-%m-%d}(거래내역)"
                x["거래일"] = hit
                moved += 1
                dup = next((y for y in out if y is not x and y.get("유출입") == "유출" and y.get("거래일") == hit
                            and not str(y.get("거래구분") or "").startswith("산정") and abs((y.get("금액") or 0) - x["금액"]) <= 1), None)
                if dup is not None:
                    out.remove(dup)

                if x.get("종료") and x["종료"] <= cutoff < hit:
                    x["종료"] = cutoff + dt.timedelta(days=1)
                    x["거래구분"] += " · 기준일 현재 미지급(종기 = 기준일 다음 날)"

    est = 0

    lags = []
    for s_, e_, *_ in grid:
        for t in trs:
            if "선순위" in t[0] and t[2] <= s_ < t[3] and e_ < cutoff - dt.timedelta(days=10):
                cp = int(t[1] * t[4] / 4)
                hit = next((d_ for d_, io, n, v in sorted(cash) if io == "유출" and abs(v - cp) <= 1 and 0 <= (d_ - e_).days <= 7), None)
                if hit:
                    lags.append((hit - e_).days)
    lag = sorted(lags)[len(lags) // 2] if lags else 0
    if lag or (last_cash and last_cash >= cutoff - dt.timedelta(days=1)):
        for x in out:
            if str(x.get("거래구분") or "").startswith("산정(분기 후급)") and x.get("종료") and                     cutoff - dt.timedelta(days=10) < x["종료"] <= cutoff and x.get("거래일") and x["거래일"] <= cutoff and                     (_bday(x["거래일"] + dt.timedelta(days=lag)) > cutoff or lag == 0) and                     not any(io == "유출" and abs(v - x["금액"]) <= 1 and x["종료"] <= d_ <= cutoff for d_, io, n, v in cash):
                x["거래일"] = x["종료"] = cutoff + dt.timedelta(days=1)
                x["거래구분"] += f" · 기준일까지 지급 없음(과거 지급 지연 {lag}일) → 기준일 현재 미지급(추정)"
                est += 1
    if est:
        memo.append(f"확인 - 결산일 직전에 끝난 후급 쿠폰 {est}건이 거래내역(기준일까지)에 지급되지 않아 미지급으로 추정")
    if moved:
        memo.append(f"산정 줄 {moved}건: 지급일을 거래내역의 실제 지급일로(예정일 뒤 지급 - 결산일 사이면 미지급)")
    return {"rows": out, "ic": ic, "tranches": tranches, "memo": memo}

def _read_ledger(path, cutoff, spc_dir, code):
    S = _sheets(path)
    cash = _cash_ledger(S["거래내역"])
    out, memo = [], []
    trs, dsd = _dsd_tranches(spc_dir, code, cutoff)
    for t in trs:
        t["구분"] = _tname(t["구분"])
    out += _cash_rows(cash, [(t["구분"], t["액면"], t["발행일"]) for t in trs])
    if dsd:
        memo.append(f"트랜치: DSD 부채명세({os.path.basename(dsd)})")
    end1 = cutoff + dt.timedelta(days=1)
    for t in trs:
        repaid = any(io == "유출" and "원금" in n and t["구분"].replace(" ", "")[-3:] in nm(n) for _, io, n, _ in cash)
        if t["만기일"] < cutoff and "미상환" in t["비고"] and not repaid:
            cp = int(t["액면"] * t["이율"] * (t["만기일"] - t["발행일"]).days / 365)
            if (cutoff - t["만기일"]).days > 100 and os.environ.get("SPC_OVERDUE_COUPON_ONCE", "1") != "0":

                memo.append(f"{t['구분']} 미지급 약정이자 {cp:,}: 만기({t['만기일']:%Y-%m-%d})가 직전 결산 전이라 이미 계상된 것으로 봄(결산보정 안 함) - 확인")
            else:
                out.append(_row("유출", f"{t['구분']} 미지급 약정이자", "이자", end1, cp, 대상금액=t["액면"], 금리=t["이율"] * 100,
                                시작=t["발행일"], 종료=end1, 구분="연체 - 만기 미지급 약정이자"))
            base = t["액면"] + cp
            pen = int(base * PENALTY * ((cutoff - t["만기일"]).days + 1) / 365)
            out.append(_row("유출", f"{t['구분']} 연체이자", "이자", end1, pen, 대상금액=base, 금리=PENALTY * 100,
                            시작=t["만기일"], 종료=end1, 구분=f"연체이자(연 {PENALTY:.0%}, 원리금 기준)"))
            memo.append(f"{t['구분']} 만기({t['만기일']:%Y-%m-%d}) 미상환 → 약정이자 {cp:,} + 연체이자 {pen:,}(연 {PENALTY:.0%})")

    ev = sorted((d_, v if io == "유입" else -v) for d_, io, n, v in cash
                if re.search(r"보증채무이행|구상채무", nm(n)) and d_ <= cutoff)
    bal, segs = 0, []
    for k, (d_, v) in enumerate(ev):
        bal += v
        nxt = ev[k + 1][0] if k + 1 < len(ev) else cutoff + dt.timedelta(days=1)
        if bal > 0 and nxt > d_:
            segs.append((d_, nxt, bal))
    for s_, e_, b in segs:
        amt = int(b * PENALTY * (e_ - s_).days / 365)
        out.append(_row("유출", "구상채무 지연손해금", "이자", end1, amt, 대상금액=b, 금리=PENALTY * 100, 시작=s_, 종료=end1,
                        구분=f"구상채무 잔액 {b:,} × 연 {PENALTY:.0%} ({s_:%Y-%m-%d}~{e_ - dt.timedelta(days=1):%Y-%m-%d})"))
    if segs:
        memo.append(f"구상채무(신보 대위변제) 지연손해금 연 {PENALTY:.0%}: 구간 {len(segs)}개 - 대물변제 등 현금 외 감소는 반영 안 됨")

    tranches = [[t["구분"], t["액면"], t["발행일"], t["만기일"], t["이율"], 3, None] for t in trs if "선순위" in t["구분"]]
    return {"rows": out, "ic": [], "tranches": tranches, "memo": memo}

def read_folder(paths, cutoff):
    want = dt.date(cutoff.year, cutoff.month, 1)
    code = next((c for c in (_code(p) for p in paths) if c), None)
    spc_dir = _spc_dir(paths[0])

    mine = []
    y, n = code.split("-")
    for p in paths:
        k, names = _kind(p)
        tag = os.path.basename(p) + " " + " ".join(names)
        if k and (f"{y}-{n}" in tag or f"{y}제{n}차" in tag or f"{y}-{int(n):02d}" in tag):
            mine.append((k, p))
    rep = sorted([(_ym(p) or want, p) for k, p in mine if k == "보고서" and (_ym(p) or want) <= want])
    led = sorted([(_ym(p) or want, p) for k, p in mine if k == "거래내역" and (_ym(p) or want) <= want])

    best_rep = rep[-1] if rep else None
    best_led = led[-1] if led else None
    if best_rep and (not best_led or best_rep[0] >= best_led[0]):
        res = _read_report(best_rep[1], cutoff, spc_dir, code)
        res["memo"].insert(0, f"신보 사후관리보고서: {os.path.basename(best_rep[1])}")
        return res
    if best_led:
        res = _read_ledger(best_led[1], cutoff, spc_dir, code)
        res["memo"].insert(0, f"신보 거래내역: {os.path.basename(best_led[1])}")
        return res
    return {"rows": [], "ic": [], "tranches": [], "memo": []}

def read(path, cutoff):
    return read_folder([path], cutoff)
