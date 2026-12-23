
""
import os, re, glob, json, datetime as dt

NAME_HINT = re.compile(r"사후관리보고서|거래내역|계좌개설현황|계좌조회|입출금|통장|자금관리|\d{6}\s*[-~_]\s*\d{6}")
CACHE = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SPC표준화", "bank_cache.json")
INFO_ROWS = ("결산이자 과표금액", "결산이자과표금액", "이자세")

def _nm(v):
    return re.sub(r"\s|\(원\)", "", str(v or ""))

def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[\\,\s원₩]", "", str(v or ""))
    try:
        return float(s) if s not in ("", "-") else None
    except ValueError:
        return None

def _date(v, xl_mode=None):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))
    m = re.match(r"^\s*(\d{4})[-./](\d{1,2})[-./](\d{1,2})", str(v or ""))
    return dt.datetime(int(m[1]), int(m[2]), int(m[3])) if m else None

def _sheets(path):
    if path.lower().endswith(".xls"):
        import xlrd
        bk = xlrd.open_workbook(path)
        for sh in bk.sheets():
            yield [sh.row_values(i) for i in range(sh.nrows)]
    else:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            yield [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()

def read(path):
    ""
    out = []
    stamp = [_date(f"{m[0:4]}-{m[4:6]}-{m[6:8]}") for m in re.findall(r"(?<!\d)(20\d{6})", os.path.basename(path))]
    stamp += [_date(f"20{a[0:2]}-{a[2:4]}-{a[4:6]}") for a in re.findall(r"(?<!\d)(\d{6})(?!\d)", os.path.basename(path))]
    stamp += [_date(x) for x in re.findall(r"(?<!\d)20\d{2}-\d{1,2}-\d{1,2}(?!\d)", os.path.basename(path))]
    import calendar
    for y1, m1, y2, m2 in re.findall(r"(?<!\d)(\d{2})[.\-](\d{1,2})\.?\s*[-~]\s*(\d{2})[.\-](\d{1,2})(?!\d)", os.path.basename(path)):
        if 1 <= int(m2) <= 12:
            yy = 2000 + int(y2)
            stamp.append(dt.datetime(yy, int(m2), calendar.monthrange(yy, int(m2))[1]))
    for rows in _sheets(path):
        acct, hdr, txs, q_end, q_start = None, None, [], None, None
        for r in rows:
            cells = [_nm(c) for c in r]
            if hdr is None and any(c.startswith("조회기간") for c in cells):
                ds = [_date(x) for x in r] + [_date(x) for c in r for x in re.findall(r"\d{4}-\d{2}-\d{2}", str(c))]
                ds = [d for d in ds if d]
                q_end = max(ds) if ds else None
                q_start = min(ds) if ds else None
            if acct is None:
                for j, c in enumerate(cells):
                    if c in ("계좌번호", "계좌번호:") or c == "계좌번호":
                        acct = next((_nm(x) for x in r[j + 1:] if _nm(x)), None)
                        break
            DATE_H, OUT_H = ("거래일자", "날짜", "거래일", "일자"), ("찾으신금액", "출금액", "출금", "원화출금금액", "출금금액", "지급액", "지급금액")
            IN_H, BAL_H = ("맡기신금액", "입금액", "입금", "원화입금금액", "입금금액"), ("잔액", "거래후계좌원화잔액", "거래후잔액", "거래후계좌잔액", "합계")
            MEMO_H = ("적요", "기재내용", "내용", "내역", "비고", "구분", "보낸분/받는분", "받는분", "보낸분", "거래내용",
                      "종목세분류", "입출금거래비고")
            if hdr is None or (cells and any(c in DATE_H for c in cells) and any(c in BAL_H for c in cells)):
                if any(c in DATE_H for c in cells) and any(c in BAL_H for c in cells) and \
                        any(c in OUT_H for c in cells) and any(c in IN_H for c in cells):
                    if hdr is not None:
                        SKIPPED.append(f"{os.path.basename(path)}: 같은 시트 두 번째 표(별도 계좌로 보고 제외) 머리글 {[c for c in cells if c][:6]}")
                        hdr = "skip"
                        continue
                    hdr = {"일자": next(j for j, c in enumerate(cells) if c in DATE_H),
                           "출금": next(j for j, c in enumerate(cells) if c in OUT_H),
                           "입금": next(j for j, c in enumerate(cells) if c in IN_H),
                           "잔액": next(j for j, c in enumerate(cells) if c in BAL_H),
                           "적요": [j for j, c in enumerate(cells) if c in MEMO_H]}
                    continue
            if hdr is None or hdr == "skip":
                continue
            d = _date(r[hdr["일자"]]) if hdr["일자"] < len(r) else None
            if d is None:
                continue
            memo = " ".join(str(r[j]).strip() for j in hdr["적요"] if j < len(r) and r[j] is not None and str(r[j]).strip() and _num(r[j]) is None)
            if any(k in _nm(memo) for k in INFO_ROWS):
                continue
            o, i, b = (_num(r[hdr[k]]) if hdr[k] < len(r) else None for k in ("출금", "입금", "잔액"))
            if b is None or (not o and not i):
                continue
            txs.append({"일자": d, "적요": memo, "출금": o or 0.0, "입금": i or 0.0, "잔액": b})
        if txs:
            dg = re.sub(r"\D", "", acct or "")
            seq = _chain(txs)

            cov = (max([q_end] + [t["일자"] for t in seq]) if q_end else
                   max([d for d in stamp if d] + [t["일자"] for t in seq])) if seq else None
            beg = min([q_start] + [t["일자"] for t in seq]) if q_start else (min(t["일자"] for t in seq) if seq else None)
            out.append((dg[-5:] if len(dg) >= 5 else "?", seq, cov, beg))
    return [x for x in out if x[1]]

SKIPPED = []

def _chain(txs):
    ""
    def ok(seq):
        return sum(abs(p["잔액"] + c["입금"] - c["출금"] - c["잔액"]) < 1 for p, c in zip(seq, seq[1:]))
    fwd, rev = list(txs), list(reversed(txs))
    seq = fwd if ok(fwd) >= ok(rev) else rev

    for p, c in zip(seq, seq[1:]):
        if abs(p["잔액"] + c["입금"] - c["출금"] - c["잔액"]) >= 1 and abs(p["잔액"] - c["입금"] + c["출금"] - c["잔액"]) < 1:
            c["입금"], c["출금"] = -c["입금"], -c["출금"]
            c["적요"] = ("[취소] " + c["적요"]).strip()
    if len(seq) > 1 and ok(seq) < 0.7 * (len(seq) - 1):
        return []
    return seq

def _other_co(b, spc_dir):
    ""
    m = re.match(r"^\s*\[([^\]]{4,})\]", b)
    if not m or os.environ.get("SPC_LEDGER_CO", "1") == "0" or re.search(r"거래|통장|입출금|계좌|조회|은행", m.group(1)):
        return False
    c = lambda x: re.sub(r"유동화전문|유한회사|주식회사|\(유\)|\(주\)|㈜|^\d+_|[\s()\[\]_\-]", "", x)
    a = c(m.group(1))
    parts = [c(q) for q in os.path.normpath(spc_dir).replace("\\", "/").split("/")[-2:]]
    return len(a) >= 3 and not any(q and (a in q or q in a or a[:4] == q[:4]) for q in parts)

def find_files(spc_dir):
    fs = []
    import inputs as _inp
    for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*.xls*"), recursive=True):
        if _inp.EXCLUDE.search(_inp.rel(f, spc_dir)):
            continue
        b = os.path.basename(f)
        if not b.startswith("~$") and NAME_HINT.search(b) and not re.match(r"^[ABCD][\s.\-_]", b) and not _other_co(b, spc_dir):
            fs.append(f)
    return sorted(fs)

def _cached(f):
    try:
        cache = json.load(open(CACHE, encoding="utf-8"))
    except Exception:
        cache = {}
    key = f"v12|{f}|{__import__('inputs').fmtime(f)}"
    if key in cache:
        return [(a, [{**t, "일자": dt.datetime.fromisoformat(t["일자"])} for t in ts], dt.datetime.fromisoformat(c),
                 dt.datetime.fromisoformat(b))
                for a, ts, c, b in cache[key]]
    try:
        res = read(f)
    except Exception:
        res = []
    cache[key] = [(a, [{**t, "일자": t["일자"].isoformat()} for t in ts], c.isoformat(), b.isoformat()) for a, ts, c, b in res]
    try:
        os.makedirs(os.path.dirname(CACHE), exist_ok=True)
        json.dump(cache, open(CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass
    return res

def ledger(spc_dir, start, end, partial=False):
    ""
    acc, cov, span = {}, {}, {}
    files = []
    for f in find_files(spc_dir):
        for a, ts, c, b in _cached(f):
            files.append(f)
            cov[a] = max(cov.get(a, c), c)
            span.setdefault(a, []).append((b, c))
            seen = acc.setdefault(a, {})
            nth = {}
            for k, t in enumerate(ts):
                prev = ts[k - 1]["잔액"] if k else t["잔액"] - t["입금"] + t["출금"]
                base = (t["일자"].date(), round(t["출금"]), round(t["입금"]), round(t["잔액"]))
                nth[base] = nth.get(base, 0) + 1
                seen.setdefault(base + (nth[base],), {**t, "직전": prev, "파일": os.path.basename(f)})
    res, memo = {}, []
    for a, d in acc.items():
        ts = list(d.values())

        ts.sort(key=lambda t: t["일자"])
        cur = [t for t in ts if start <= t["일자"] <= end]
        before = [t for t in ts if t["일자"] < start]
        if not cur and not before:
            continue
        opening = _end_bal(before) if before else (_start_bal(cur) if cur else None)
        closing = _end_bal(cur) if cur else (_end_bal(before) if before else None)
        last = max(t["일자"] for t in ts)
        if cov[a] < end and partial and cur and os.environ.get("SPC_LEDGER_PART", "1") != "0":
            if abs(sum(t["입금"] - t["출금"] for t in cur)) < 1 and abs(closing or 0) < 1:
                memo.append(f"계좌 {a}: 기준일을 덮지 못하고 들어온 돈이 그대로 나간 경유 계좌 - 대사에서 제외")
                continue
            memo.append(f"계좌 {a}: 통장이 {cov[a]:%Y-%m-%d}까지 - 그날까지만 대사(기준일 {end:%Y-%m-%d})")
        elif cov[a] < end:
            memo.append(f"계좌 {a}: 통장 파일이 {cov[a]:%Y-%m-%d}까지만 있어 기준일 {end:%Y-%m-%d}을 덮지 못함 - 대사에서 제외")
            continue
        res[a] = {"기초": opening, "기말": closing, "거래": _order(cur), "첫거래": min(t["일자"] for t in ts), "끝거래": last,
                  "조회끝": cov[a], "구간": sorted(span.get(a, []))}
    if not res:
        return {"계좌": {}, "파일": sorted(set(os.path.basename(f) for f in files)), "메모": memo} if memo else None
    return {"계좌": res, "파일": sorted(set(os.path.basename(f) for f in files)), "메모": memo}

def bond_interest(spc_dir, day, total):
    ""
    from itertools import combinations
    for f in sorted(find_files(spc_dir), key=lambda p: os.path.getmtime(p), reverse=True):
        try:
            for rows in _sheets(f):
                hd, got = None, {}
                for r in rows:
                    r = list(r)
                    H = [re.sub(r"\s", "", str(x or "")) for x in r]
                    if "일반이자" in H and "실수령액" in H and "일자" in H:
                        ix = lambda w: next((i for i, h in enumerate(H) if h.startswith(w)), None)
                        hd = (ix("일자"), ix("일반이자"), ix("특별이자"), ix("법인세"), ix("지방소득세"))
                        continue
                    if not hd or None in (hd[0], hd[1], hd[3], hd[4]) or len(r) <= max(x for x in hd if x is not None):
                        continue
                    d = r[hd[0]]
                    g = r[hd[1]]
                    if isinstance(d, dt.datetime) and isinstance(g, (int, float)) and abs((d - day).days) <= 5:
                        g += r[hd[2]] if hd[2] is not None and isinstance(r[hd[2]], (int, float)) else 0
                        t1, t2 = r[hd[3]] or 0, r[hd[4]] or 0
                        got.setdefault(d, []).append((round(g), round(t1), round(t2)))
                for v in got.values():
                    if not 0 < len(v) <= 16:
                        continue
                    hit = []
                    for k in range(0, min(len(v), 5)):
                        for ex in combinations(range(len(v)), k):
                            u = [x for i, x in enumerate(v) if i not in ex]
                            if abs(sum(x[0] - x[1] - x[2] for x in u) - total) <= 5:
                                hit.append(tuple(sum(x[j] for x in u) for j in range(3)) + (k,))
                        if hit:
                            break
                    if len(hit) == 1:
                        return hit[0]
        except Exception:
            continue
    return None

def _order(ts):
    ""
    out = []
    for d in sorted({t["일자"] for t in ts}):
        day = [t for t in ts if t["일자"] == d]
        chain = []
        start = next((t for t in day if not any(abs(u["잔액"] - t["직전"]) < 1 for u in day if u is not t)), day[0])
        while start is not None and start not in chain:
            chain.append(start)
            start = next((u for u in day if u not in chain and abs(u["직전"] - start["잔액"]) < 1), None)
        out += chain + [t for t in day if t not in chain]
    return out

def _start_bal(ts):
    o = _order(ts)
    return o[0]["직전"]

def _end_bal(ts):
    o = _order(ts)
    return o[-1]["잔액"]

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    s, e = dt.datetime.fromisoformat(sys.argv[2]), dt.datetime.fromisoformat(sys.argv[3])
    L = ledger(sys.argv[1], s, e)
    if not L:
        print("통장 없음")
    else:
        for a, v in L["계좌"].items():
            print(a, "기초", f"{v['기초']:,.0f}", "기말", f"{v['기말']:,.0f}", "당기 거래", len(v["거래"]),
                  "범위", v["첫거래"].date(), "~", v["끝거래"].date())
        print(len(L["파일"]), "파일", L["메모"])
