
""
import re, statistics, datetime as dt_
import openpyxl
from read_model import _d, _hdr, _col, nm
from read_abs import author_initial as initial

def mentions(path, pattern):
    ""
    wb = openpyxl.load_workbook(path, data_only=True)
    rx = re.compile(pattern)
    for ws in wb.worksheets:
        for r in ws.iter_rows(values_only=True):
            for x in r:
                if isinstance(x, str):
                    m = rx.search(x)
                    if m:
                        return re.sub(r"\s", "", m.group(0))
    return None

def policies(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        for i, r in enumerate(rows):
            t = next((x for x in r[:2] if isinstance(x, str) and re.match(r"^\s*\d+\.\s*\S", x)), None)
            if not t:
                Hn = [nm(x) for x in r]
                if not ("수수료" in ws.title and "구분" in Hn and "기산일" in Hn):
                    continue
                t, hh = ws.title, 0
                rows_i = rows[i:]
            else:
                rows_i = None
            if not re.search(r"수수료|보수", t) or re.search(r"이자|초기|수익", t):
                continue
            if rows_i is None:
                hh = _hdr(rows[i:i + 4], "구분")
            if hh is None:
                continue
            H = rows[i + hh]
            cs, ce = _col(H, "기산일", "초일"), _col(H, "종기일", "말일")
            if ce is None:
                ce = _col(H, "지급일")
            res = next((nm(x) for x in H if nm(x) in ("선급비용", "선수수익", "미지급비용", "미수수익")), None)
            if cs is None or ce is None or res is None:
                continue
            months, names = [], set()
            for r2 in rows[i + hh + 1:i + hh + 40]:
                s, e = (_d(r2[cs]) if cs < len(r2) else None), (_d(r2[ce]) if ce < len(r2) else None)
                nm_ = r2[_col(H, "구분")] if _col(H, "구분") < len(r2) else None
                if not s or not e or e <= s:
                    if nm(nm_) == "합계":
                        break
                    continue
                months.append(round((e - s).days / 30.4))
                if nm_:
                    names.add(nm(nm_))
            if months:
                pre = "선취" if res in ("선급비용", "선수수익") else "후취"
                cyc = int(statistics.median(months))
                title = re.sub(r"^\s*\d+\.\s*|\(.*\)", "", t).strip()
                for n in names | ({nm(title)} if rows_i is None else set()):
                    out.setdefault(n, (cyc, pre, f"기존 조서 '{t.strip()[:20]}' 표"))
    return out

RESULT = ("선급비용", "선수수익", "미지급비용", "미수수익", "미지급이자", "미수이자", "선급이자", "선수이자")
AMT = ("총이자수익", "총이자비용", "총이자", "이자수익", "이자비용", "이자수취액", "이자지급액", "이자금액", "구간지급액",
       "수수료지급액", "총수수료비용", "입금액", "지급예정액", "지급액", "이자액")
AMT_FALLBACK = ("기준금액", "발행금액", "금액")
SKIP_DATE = ("기준일", "결산월", "결산일")

def tables(path, cutoff=None, long=False):
    ""
    from read_model import _row, _n
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    totals = {}
    cut = dt_.datetime(cutoff.year, cutoff.month, cutoff.day) if cutoff else None
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        title = ws.title
        i = 0
        while i < len(rows):
            r = rows[i]
            t = next((x for x in r[:2] if isinstance(x, str) and re.match(r"^\s*\d+[\.)]\s*\S", x)), None)
            if t:
                title = re.sub(r"^\s*\d+[\.)]\s*", "", t).strip()
            H = [nm(x) for x in r]

            res = next(((j, h) for j, h in enumerate(H) if any(k in h for k in RESULT) and (long or "장기" not in h)), None)
            Hs = [re.sub(r"\(.*?\)", "", h) for h in H]
            if res and res[1] in ("미지급이자", "미수이자") and not any(h in AMT for h in Hs):
                ja_r = res[0]
            else:
                ja_r = None
            if not res or (ja_r is None and not any(h for h in Hs if h in AMT + AMT_FALLBACK)):
                i += 1
                continue
            jr, rh = res
            ja = next((Hs.index(h) for h in AMT if h in Hs), None) if ja_r is None else ja_r
            if ja is None:
                ja = next((Hs.index(h) for h in AMT_FALLBACK if h in Hs), None)
            skip = {j for j, h in enumerate(H) if h in SKIP_DATE}
            jn = next((j for j, h in enumerate(H) if h in ("구분", "회차")), None)
            kind = "이자" if "이자" in title or any("이자" in h for h in H if h) else "수수료"
            both = "선급" in rh and "선수" in rh
            k = i + 1
            while k < len(rows):
                rr = rows[k]
                if not any(v not in (None, "") for v in rr):
                    break
                if any(isinstance(x, str) and re.match(r"^\s*\d+[\.)]\s*\S", x) for x in rr[:2]):
                    break
                if any(nm(x) == "합계" for x in rr[:3]) and jr is not None and jr < len(rr) and _n(rr[jr]) is not None:
                    totals[(ws.title, i)] = _n(rr[jr])
                ds = [(j, _d(v)) for j, v in enumerate(rr) if j not in skip and isinstance(v, (dt_.datetime, dt_.date))]
                ds = ds[:1] + [x for x in ds[1:] if x[1] > ds[0][1]][:1]
                amt = _n(rr[ja]) if ja is not None and ja < len(rr) else None
                snapd = [_d(rr[j]) for j in skip if j < len(rr) and isinstance(rr[j], (dt_.datetime, dt_.date))]
                if cut and snapd and cut not in snapd:
                    k += 1
                    continue
                if len(ds) >= 2 and amt and ds[1][1] > ds[0][1]:
                    s, e = ds[0][1], ds[1][1]
                    name = rr[jn] if jn is not None and jn < len(rr) and isinstance(rr[jn], str) else None
                    if not name:
                        name = next((x for x in rr[:3] if isinstance(x, str) and not re.match(r"^\d{4}-", x)), None)
                    name = str(name or title).strip()
                    kind_r = "수수료" if re.search(r"수수료|보수", name) else kind
                    io = "유입" if ("선수" in rh or "미수" in rh) else "유출"
                    rv = _n(rr[jr]) if jr < len(rr) else None
                    if rv == 0 and isinstance(rr[jr], (int, float)):
                        k += 1
                        continue
                    if both:
                        io = "유입" if ((rv is not None and rv < 0) or amt < 0) else "유출"
                        amt = abs(amt)
                    if re.search(r"수취|수령", name):
                        io = "유입"
                    elif re.search(r"지급", name) and not re.search(r"수취", name):
                        io = "유출"
                    pre = "선취" if any(x in rh for x in ("선급", "선수")) else "후취"

                    hist = False
                    if pre == "후취" and rv and (ja == jr or rv >= amt):

                        hist = bool(cut and not snapd and e != cut)
                        amt, e = rv, e + dt_.timedelta(days=1)
                    snap = tuple(str(rr[j]) for j in sorted(skip) if j < len(rr))
                    out.append(_row(io, name, kind_r, s if pre == "선취" else e, amt, 시작=s, 종료=e,
                                    구분=f"기존 조서 '{title[:16]}'", 스냅=(ws.title, i, snap), 결과값=rv))
                    out[-1]["_hist"] = hist
                    out[-1]["장기"] = "장기" in rh
                k += 1
            i = k
    from collections import defaultdict as _dd
    by_t = _dd(list)
    for x in out:
        by_t[x["스냅"][:2]].append(x)
    drop = set()
    for t, xs in by_t.items():
        if not any(x.get("_hist") for x in xs):
            continue
        tot, s_all = totals.get(t), sum(x.get("결과값") or 0 for x in xs)
        if not (tot and abs(tot - s_all) <= max(1, abs(tot) * 0.001)):
            drop |= {id(x) for x in xs if x.get("_hist")}
    out = [x for x in out if id(x) not in drop]

    from collections import Counter, defaultdict

    per = defaultdict(Counter)
    snaps = defaultdict(set)
    for x in out:
        k = (nm(x["항목"]), x["유출입"], x["시작"], x["종료"], round(x["금액"]))
        per[x["스냅"][:2]][k] += 1
        snaps[(x["스냅"][:2], k)].add(x["스냅"][2])
    for t, c in per.items():
        for k in c:
            c[k] = max(1, c[k] // max(1, len(snaps[(t, k)])))
    need = Counter()
    for c in per.values():
        for k, n in c.items():
            need[k] = max(need[k], n)
    uniq = []
    for x in sorted(out, key=lambda x: x.get("결과값") is None):
        k = (nm(x["항목"]), x["유출입"], x["시작"], x["종료"], round(x["금액"]))
        if need[k] > 0:
            need[k] -= 1
            uniq.append(x)
    return uniq

def tranches(path):
    ""
    from read_model import _n
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        heads = [i for i, r in enumerate(rows)
                 if {"액면금액", "발행일", "만기일"} <= {nm(x) for x in r}
                 and ({"유효이자율", "할인발행차금", "할인차금"} & {nm(x) for x in r})]
        for k, h in enumerate(heads):
            end = heads[k + 1] if k + 1 < len(heads) else len(rows)
            H = [nm(x) for x in rows[h]]
            ca, ci, cm = H.index("액면금액"), H.index("발행일"), H.index("만기일")
            cr = next(j for j, x in enumerate(H) if "이자율" in x and "유효" not in x)
            cn = H.index("구분") if "구분" in H else 0
            hs = next((i for i in range(h + 1, end) if "일자" in {nm(x) for x in rows[i]}
                       and ({"기간초금액", "기초가액", "기초장부가액"} & {nm(x) for x in rows[i]})), None)
            if hs is None and k == 0:
                hs = _hdr(rows, "일자", "기간초금액", "유효이자")
            cd = [nm(x) for x in rows[hs]].index("일자") if hs is not None else 0
            dates = [_d(r[cd]) for r in rows[hs + 1:end if k + 1 < len(heads) else None] if len(r) > cd and _d(r[cd])]                 if hs is not None else []
            for r in rows[h + 1:min(h + 6, end)]:
                if len(r) > max(ca, ci, cm) and _n(r[ca]) and _d(r[ci]) and _d(r[cm]):
                    gaps = [round((b - a).days / 30.4) for a, b in zip(dates, dates[1:]) if (b - a).days > 20]
                    cyc = int(statistics.median(gaps)) if gaps else 1
                    first = next((d_ for d_ in dates if d_ > _d(r[ci])), None)
                    how = None
                    hh = [nm(x) for x in rows[hs]] if hs is not None else []
                    if any(x in hh for x in ("액면이자", "이자상환")):
                        cc = next(hh.index(x) for x in ("액면이자", "이자상환") if x in hh)
                        cps = [_n(rr[cc]) for rr in rows[hs + 1:min(end, hs + 40)] if len(rr) > cc and _n(rr[cc])]
                        if len(cps) >= 4 and max(cps) - min(cps) <= 1 and cyc:
                            how = "월할"
                    out.append([str(r[cn] or "사채").strip(), r[ca], _d(r[ci]), _d(r[cm]), r[cr], cyc, first] + ([how] if how else []))
                    if len(heads) > 1:
                        break
    seen, uniq = set(), []
    for t in out:
        k = (t[1], t[2], t[3])
        if k not in seen:
            seen.add(k)
            uniq.append(t)
    return uniq

def deposit_accrual(path, cutoff):
    ""
    from read_model import _row, _n
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    cut = dt_.datetime(cutoff.year, cutoff.month, cutoff.day)
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        head = " ".join(str(x) for r in rows[:4] for x in r if isinstance(x, str))
        if not ("미수" in ws.title and ("예금" in ws.title or re.search(r"예금|해지예상이자", head))):
            continue

        h = next((i for i, r in enumerate(rows) if {"기간", "해지지급금", "이자율", "미수수익"} <= {nm(x) for x in r}), None)
        if h is not None:
            H = [nm(x) for x in rows[h]]
            prin = None
            for i, r in enumerate(rows[:h]):
                if r and nm(r[0]) == "원금":
                    prin = next((_n(x) for rr in rows[i:i + 2] for x in rr[1:] + [None] if _n(x)), None) or \
                        next((_n(rr[0]) for rr in rows[i + 1:h] if rr and _n(rr[0])), None)
            for r in rows[h + 1:h + 6]:
                a0 = r[H.index("구분")] if "구분" in H else r[0]
                a0 = a0 if isinstance(a0, dt_.datetime) else None
                fee, rate = _n(r[H.index("해지지급금")]), _n(r[H.index("이자율")])
                if a0 and fee:
                    end = a0.replace(year=a0.year + 1)
                    out.append(_row("유입", "정기예금이자", "이자", end, fee, 시작=a0, 종료=end, 대상금액=prin,
                                    금리=(rate * 100 if rate and rate < 1 else rate),
                                    구분=f"기존 조서 '{ws.title}' 해지예상이자(만기 이자 × 경과일/365)"))
            if out:
                continue
        val = None
        for r in rows:
            if r and nm(r[0]) == "합계":
                vals = [_n(v) for v in r[1:] if _n(v) is not None]
                val = vals[-1] if vals else None
                break
        if val is None:
            h = next((i for i, r in enumerate(rows) if "미수수익" in [nm(x) for x in r]), None)
            if h is not None:
                j = [nm(x) for x in rows[h]].index("미수수익")
                val = next((_n(r[j]) for r in rows[h + 1:] if j < len(r) and _n(r[j])), None)
        if val and val > 0:
            out.append(_row("유입", "예금이자", "이자", cut + dt_.timedelta(days=1), val, 시작=cut,
                            종료=cut + dt_.timedelta(days=1), 구분=f"기존 조서 '{ws.title}' (기준일까지 미수)"))
    return out
