import os

"""빠짐없이 보게 하는 목록(코드) - SPC 종류와 상관없는 기계적 대조만. 회계 판단은 넣지 않는다.

  1. 통장: SPC 폴더의 거래내역 엑셀(머리글로 날짜·입금·출금 열을 찾는 너그러운 읽기)에서 이번 기간 입출금 전부
     → 이번 기 A 현금 분개와 금액(±5일)으로 짝 → 짝 없는 줄만.
     + 직전 결산일 앞 1년의 출금(이번 기간 전 선지급 후보) - 이번 기 A 결산보정 메모와 무관하게 전부 목록(금액 큰 순).
  2. 직전 결산보정: 직전 A의 결산보정 분개마다 이번 기 A에 같은 메모 또는 같은 차·대 계정의 결산보정이 있는지 → 없는 것만.
  1-2. 통장 기말 잔액: 계좌(시트)별 결산일 마지막 잔액 합 vs A 현금성(111·118)·단기차입금·당좌차월 - 다르면 항목(마이너스 통장은 차입 표시 등).
  3. DSD: 직전 보고서 표마다 이번 DSD에 짝 표가 있는지, 짝 표에서 빠진 줄 이름 → 빠진 것만.
  6. 주석 후보: 같은 종류·꼴 다른 SPC 최근 보고서 절반 이상에 있는데 직전 보고서에 없는 주석 제목(rules/주석목록.json).
에이전트는 항목마다 판단(반영·해당없음 + 근거)을 남겨야 끝낼 수 있다.
"""
import datetime as dt, glob, os, re

NAME = re.compile(r"거래내역|입출금|통장|계좌|원장|유동성|자금관리|예금|사후관리보고서|자금판")
SKIP = re.compile(r"원천징수|영수증|세금계산서|잔액증명|계좌개설신고|정산표|결산보정|기말조정|리드|보고서", re.I)
H_DATE = re.compile(r"^(거래)?일자$|^거래일$|^일자$|^날짜$|거래일시|^일시$")
H_IN = re.compile(r"입금|맡기신|들어온|받으신")
H_OUT = re.compile(r"출금|찾으신|나간|지급액")
H_MEMO = re.compile(r"적요|내용|기재|메모|거래처|받는분|보낸분|비고|거래구분")

def _num(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = re.sub(r"[,\s원₩]", "", str(v or ""))
    try:
        return float(s) if s not in ("", "-") else None
    except ValueError:
        return None

def _date(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    m = re.match(r"^\s*(\d{4})[-./ ]?(\d{1,2})[-./ ]?(\d{1,2})", str(v or ""))
    if m:
        try:
            return dt.datetime(int(m[1]), int(m[2]), int(m[3]))
        except ValueError:
            return None
    return None

def _rows(path):
    if path.lower().endswith(".xls"):
        try:
            import xlrd
            wb = xlrd.open_workbook(path)
            for sh in wb.sheets():
                yield sh.name, [[(xlrd.xldate_as_datetime(c.value, wb.datemode) if c.ctype == 3 else c.value) for c in sh.row(r)]
                                for r in range(sh.nrows)]
        except Exception:
            return
    else:
        import openpyxl
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception:
            return
        for ws in wb.worksheets:
            yield ws.title, [list(r) for r in ws.iter_rows(max_row=3000, values_only=True)]

def read_bank(path):
    ""
    out = []
    for sh, rows in _rows(path):
        for i, row in enumerate(rows[:40]):
            hs = [re.sub(r"\s|\(원\)", "", str(c or "")) for c in row]
            cd = next((j for j, h in enumerate(hs) if H_DATE.search(h)), None)
            ci = next((j for j, h in enumerate(hs) if H_IN.search(h) and "잔액" not in h), None)
            co = next((j for j, h in enumerate(hs) if H_OUT.search(h) and "잔액" not in h), None)
            if cd is None or ci is None or co is None:
                continue
            cm = [j for j, h in enumerate(hs) if H_MEMO.search(h)]
            for r in rows[i + 1:]:
                if cd >= len(r):
                    continue
                d = _date(r[cd])
                a_in, a_out = _num(r[ci]) if ci < len(r) else None, _num(r[co]) if co < len(r) else None
                if not d or not ((a_in or 0) or (a_out or 0)):
                    continue
                memo = " ".join(str(r[j]) for j in cm if j < len(r) and r[j] not in (None, ""))[:60]
                out.append((d, a_in or 0.0, a_out or 0.0, memo, os.path.basename(path)))
            break
    return out

REPORT = re.compile(r"사후관리보고서|자금판")

def bank_file(b, spc=None):
    ""
    if REPORT.search(b):
        key = re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|유한회사|\s", "", spc or "")[:4]
        if not key or key in re.sub(r"\s", "", b):
            return True
    return bool(NAME.search(b)) and not SKIP.search(b)

def read_balances(path, cut):
    ""
    out = {}
    ce = dt.datetime(cut.year, cut.month, cut.day)
    for sh, rows in _rows(path):
        for i, row in enumerate(rows[:40]):
            hs = [re.sub(r"\s|\(원\)", "", str(c or "")) for c in row]
            cd = next((j for j, h in enumerate(hs) if H_DATE.search(h)), None)
            cb = next((j for j, h in enumerate(hs) if re.fullmatch(r"(거래후)?잔액|잔고|거래후잔액", h)), None)
            if cd is None or cb is None:
                continue
            last = None
            for r in rows[i + 1:]:
                if max(cd, cb) >= len(r):
                    continue
                d, b = _date(r[cd]), _num(r[cb])
                if d and b is not None and d <= ce:
                    last = (d, b)
            if last:
                out[(os.path.basename(path), sh)] = last
            break
    return out

def balance_items(S, cut):
    ""
    import inputs
    acc = {}
    for f in glob.glob(os.path.join(glob.escape(S.spc_dir), "**", "*.xls*"), recursive=True):
        b = os.path.basename(f)
        if not bank_file(b, getattr(S, "spc", None)) or S._hidden(f) or inputs.NON_CLOSING.search(os.path.relpath(f, S.spc_dir)):
            continue
        for (fn, sh), (d, bal) in read_balances(f, cut).items():
            if (cut - (d.date() if hasattr(d, "date") else d)).days > 40:
                continue
            k = sh
            if k not in acc or d > acc[k][0]:
                acc[k] = (d, bal, fn)
    if not acc:
        return []
    tot = sum(v[1] for v in acc.values())
    close = getattr(S, "close", {}) or {}
    cash = sum(close.get(c, 0) or 0 for c in (111, 118))
    debt = {c: -(close.get(c, 0) or 0) for c in (216, 238) if abs(close.get(c, 0) or 0) >= 1}
    want_cash = max(tot, 0)
    detail = ", ".join(f"{k} {v[0]:%m-%d} {v[1]:,.0f}" for k, v in acc.items())
    if abs(cash - want_cash) < 1 and (tot >= 0 or abs(sum(debt.values()) + tot) < 1):
        return []
    return [{"id": "K1", "종류": "통장 기말 잔액과 A 현금·차입금 대사",
             "내용": f"통장(계좌별 결산일 마지막 잔액) 합 {tot:,.0f} [{detail}] / A 현금성(111·118) {cash:,.0f}"
                     + (f", 단기차입금·당좌차월 {', '.join(f'{c}:{v:,.0f}' for c, v in debt.items())}" if debt else "")
                     + (" - 통장이 마이너스면 직전 관행(직전 A)처럼 현금 0·차입금으로 표시하는지 확인" if tot < 0 else "")}]

VAL_FILE = re.compile(r"파생상품.*(평가|거래내역|통지)|(평가|통지).*파생상품|스왑.*평가|swap.*valu", re.I)

def valuation_items(S, cut):
    ""
    import inputs
    ym = (f"{cut.year}.{cut.month:02d}", f"{cut.year}{cut.month:02d}", f"{cut.year % 100:02d}.{cut.month:02d}", f"{cut.year % 100:02d}{cut.month:02d}")
    hits = []
    for f in glob.glob(os.path.join(glob.escape(S.spc_dir), "**", "*"), recursive=True):
        rel = os.path.relpath(f, S.spc_dir)
        if not os.path.isfile(f) or S._hidden(f) or inputs.NON_CLOSING.search(rel):
            continue
        if VAL_FILE.search(os.path.basename(f)) and any(y in rel for y in ym):
            hits.append(rel)
    close = getattr(S, "close", {}) or {}
    der = {c: v for c, v in close.items() if abs(v or 0) >= 1 and "파생" in str(S._name(c))}
    if not hits and not der:
        return []
    if not hits:
        return [{"id": "V0", "종류": "파생상품 평가(이번 결산 평가통지 없음)",
                 "내용": f"A 파생상품 잔액 {', '.join(f'{c} {S._name(c)} {v:,.0f}' for c, v in der.items())} - 이번 결산월 평가통지 파일을 SPC 폴더에서 못 찾음. 직전 값 그대로면 '확인필요'로"}]
    return [{"id": "V1", "종류": "파생상품 평가액 갱신(이번 결산 평가통지)",
             "내용": f"평가 자료 {', '.join(hits[:4])} / A 파생상품 잔액 "
                     + (", ".join(f"{c} {S._name(c)} {v:,.0f}" for c, v in der.items()) or "0(이번 A에 없음 - 직전 A 잔액은 prior_a tb로)")
                     + " - read_file로 그림·PDF를 직접 읽어 결산일 공정가치(평가액)를 확인하고, 직전 결산 값과 다르면 a_edit로 평가손익 분개(직전 A 평가 분개와 같은 계정). "
                     "근거(파일·읽은 값)를 basis에, 숫자를 못 읽으면 고치지 말고 '확인필요'"}]

def bank_lines(spc_dir, hide=(), spc=None):
    seen, out = set(), []
    for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*.xls*"), recursive=True):
        b = os.path.basename(f)
        import inputs
        if not bank_file(b, spc) or any(os.path.normpath(f).startswith(h) for h in hide) \
                or inputs.NON_CLOSING.search(os.path.relpath(f, spc_dir)):
            continue
        for x in read_bank(f):
            k = (x[0].date(), round(x[1]), round(x[2]), x[3][:20])
            if k in seen:
                continue
            seen.add(k)
            out.append(x)
    out.sort(key=lambda x: x[0])
    return out

def _id(prefix, text):
    import hashlib
    return prefix + hashlib.md5(text.encode("utf-8")).hexdigest()[:5]

def build(S, period_start, cut, prior_cut):
    ""
    items = _build(S, period_start, cut, prior_cut)
    for it in items:
        it["id"] = _id(it["id"][0], it["내용"])
    return items

def _build(S, period_start, cut, prior_cut):
    items = []
    if getattr(S, "wp", False):
        for f, z, nm in ((new_file_items, (S, cut), "E"), (dsd_items, (S,), "D"), (note_items, (S,), "N")):
            try:
                items += f(*z)
            except Exception as ex:
                items.append({"id": f"{nm}0", "종류": "목록", "내용": f"{f.__name__} 실패 {ex!r}"[:120]})
        return items
    cash = {111, 112, 118, 119}
    cash = {c for c in cash if c in (111, 118)}
    jn = [e for (gi, g), es in S.groups.items() for e in es if gi == S.kisu]
    a_cash = []
    for e in jn:
        amt = abs(e.get("da") or e.get("ca") or 0)
        if e.get("dc") in cash:
            a_cash.append(["in", amt, e["date"], False])
        if e.get("cc") in cash:
            a_cash.append(["out", amt, e["date"], False])
    lines = bank_lines(S.spc_dir, S.hide, getattr(S, "spc", None))
    n = 0
    ps, ce = dt.datetime(period_start.year, period_start.month, period_start.day), dt.datetime(cut.year, cut.month, cut.day)
    for d, a_in, a_out, memo, f in lines:
        if not (ps <= d <= ce):
            continue
        kind, amt = ("in", a_in) if a_in else ("out", a_out)
        hit = next((x for x in a_cash if not x[3] and x[0] == kind and abs(x[1] - amt) < 1
                    and isinstance(x[2], (dt.date, dt.datetime)) and abs((x[2] - d).days) <= 5), None)
        if hit:
            hit[3] = True
            continue
        n += 1
        items.append({"id": f"T{n}", "종류": "통장(A에 짝 없음)",
                      "내용": f"{d:%Y-%m-%d} {'입금' if kind == 'in' else '출금'} {amt:,.0f} '{memo}' ({f[:40]})"})
    if prior_cut:
        pc = dt.datetime(prior_cut.year, prior_cut.month, prior_cut.day)
        prev = [(d, a_out, memo, f) for d, a_in, a_out, memo, f in lines if a_out and pc - dt.timedelta(days=366) <= d < ps]
        prev.sort(key=lambda x: -x[1])
        for k, (d, amt, memo, f) in enumerate(prev[:25], 1):
            items.append({"id": f"P{k}", "종류": "이번 기간 전 출금(기준일을 넘는 기간의 선지급인지)",
                          "내용": f"{d:%Y-%m-%d} 출금 {amt:,.0f} '{memo}' ({f[:40]})"})
    pj = [e for e in S.P.get("jn", []) if e.get("기수") == S.P.get("기수") and str(e.get("구분") or "").strip() == "결산보정"]
    cur = [e for e in jn if str(e.get("구분") or "").strip() == "결산보정"]
    k = 0
    for e in pj:
        memo = str(e.get("memo") or "")
        same = any((memo and memo[:8] in str(c.get("memo") or "")) or (c.get("dc"), c.get("cc")) == (e.get("dc"), e.get("cc")) for c in cur)
        if not same:
            k += 1
            items.append({"id": f"R{k}", "종류": "직전 결산보정이 이번 기에 없음",
                          "내용": f"직전 {e.get('dc')}/{e.get('cc')} {abs(e.get('da') or 0):,.0f} '{memo}'"})

    used = set()
    for e in pj:
        memo = str(e.get("memo") or "")
        c = next((c for c in cur if id(c) not in used and ((memo and memo[:8] in str(c.get("memo") or ""))
                                                           or (c.get("dc"), c.get("cc")) == (e.get("dc"), e.get("cc")))), None)
        if c is None:
            continue
        used.add(id(c))
        a0, a1 = abs(e.get("da") or 0), abs(c.get("da") or 0)
        if abs(a0 - a1) >= 1:
            items.append({"id": "M", "종류": "직전과 금액이 달라진 결산보정(산식이 직전과 같은지: 일할/고정액·기간·기준일)",
                          "내용": f"{e.get('dc')}/{e.get('cc')} '{memo[:30]}' 직전 {a0:,.0f} → 이번 {a1:,.0f}"})
    for c in cur:
        if id(c) not in used and not any((str(e.get("memo") or "")[:8] and str(e.get("memo") or "")[:8] in str(c.get("memo") or ""))
                                         or (c.get("dc"), c.get("cc")) == (e.get("dc"), e.get("cc")) for e in pj):
            items.append({"id": "N", "종류": "직전에 없던 새 결산보정(사람도 잡았을지 근거 확인)",
                          "내용": f"{c.get('dc')}/{c.get('cc')} {abs(c.get('da') or 0):,.0f} '{str(c.get('memo') or '')[:40]}'"})

    try:
        items += balance_items(S, cut)
    except Exception as ex:
        items.append({"id": "K0", "종류": "통장 기말 잔액", "내용": f"대사 실패 {ex!r}"[:120]})
    try:
        items += valuation_items(S, cut)
    except Exception as ex:
        items.append({"id": "V9", "종류": "파생상품 평가", "내용": f"목록 실패 {ex!r}"[:120]})
    try:
        items += tie_items(S, pj)
    except Exception:
        pass
    try:
        items += new_file_items(S, cut)
    except Exception as ex:
        items.append({"id": "E0", "종류": "새 자료", "내용": f"목록 실패 {ex!r}"[:120]})
    try:
        items += frontier_items(S, prior_cut, cut)
    except Exception as ex:
        items.append({"id": "F0", "종류": "B 산식 이어쓰기", "내용": f"목록 실패 {ex!r}"[:120]})
    try:
        items += dsd_items(S)
    except Exception as ex:
        items.append({"id": "D0", "종류": "DSD 표 대응", "내용": f"대응 목록 실패 {ex!r}"[:120]})
    try:
        items += note_items(S)
    except Exception as ex:
        items.append({"id": "N0", "종류": "주석 후보", "내용": f"목록 실패 {ex!r}"[:120]})
    return items

def tie_items(S, pj):
    pb = getattr(S, "cb_prior", None)
    if not pb or not pj:
        return []
    import openpyxl, xlcalc
    src = xlcalc.to_xlsx(pb) if pb.lower().endswith(".xls") else pb
    wv = openpyxl.load_workbook(src, data_only=True, read_only=True)
    wf = openpyxl.load_workbook(src, read_only=True)
    calc, hand = [], {}
    for ws in wv.worksheets:
        fr = list(wf[ws.title].iter_rows(values_only=True))
        for r, row in enumerate(ws.iter_rows(values_only=True)):
            for c, v in enumerate(row):
                if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) >= 1000:
                    f = fr[r][c] if r < len(fr) and c < len(fr[r]) else None
                    if isinstance(f, str) and f.startswith("="):
                        calc.append((v, f"{ws.title}!r{r + 1}c{c + 1}"))
                    else:
                        hand.setdefault(round(v), f"{ws.title}!r{r + 1}c{c + 1}")
    out = []
    for e in pj:
        a = abs(e.get("da") or 0)
        if not a or any(abs(v - a) < 1 for v, _ in calc):
            continue
        near = min(calc, key=lambda x: abs(x[0] - a), default=None)
        if near and abs(near[0] - a) <= 0.001 * a:
            out.append({"id": "B", "종류": "직전 A 결산보정 ≠ 직전 B 계산값(사람이 장부에 맞춰 둔 조정 - 이번에도 이어지는지)",
                        "내용": f"{e.get('dc')}/{e.get('cc')} '{str(e.get('memo') or '')[:30]}' 직전 A {a:,.0f} / 직전 B {near[1]} 계산 {near[0]:,.0f}"
                                f" (차 {a - near[0]:+,.0f})" + (f", B에 손으로 넣은 같은 값 {hand[round(a)]}" if round(a) in hand else "")})
    return out

def dsd_items(S):
    import gen_dsd as G, cmp_dsd
    C = S.cap.get("DSD") or {}
    if not C.get("prior") or C.get("sibling") or not os.path.exists(S.dsd):
        return []
    _, pr = G.load_dsd(C["prior"])
    _, cu = G.load_dsd(S.dsd)
    tp, tc = list(pr.iter("TABLE")), list(cu.iter("TABLE"))
    pairs = dict((j, i) for i, j in cmp_dsd.match(tc, tp))
    hu = cmp_dsd.human(tp)
    out, k = [], 0
    for j, t in enumerate(tp):
        if j in hu:
            continue
        rows = cmp_dsd.rows(t)
        nnum = sum(1 for r in rows for v in r[1:] if G.parse_num(v) is not None)
        if not nnum:
            continue
        if j not in pairs:
            k += 1
            out.append({"id": f"D{k}", "종류": "DSD 직전 표가 이번 DSD에 없음", "내용": f"직전 표{j}: {rows[:2]}"[:220]})
            continue
        have = {cmp_dsd.key(r) for r in cmp_dsd.rows(tc[pairs[j]])}
        miss = [r[0] for r in rows if r and cmp_dsd.key(r) and cmp_dsd.key(r) not in have and any(G.parse_num(v) not in (None, 0) for v in r[1:])]
        if miss:
            k += 1
            out.append({"id": f"D{k}", "종류": "DSD 줄이 빠짐(직전엔 있음)", "내용": f"이번 표{pairs[j]}(직전 표{j}) 빠진 줄: {miss[:8]}"[:260]})
    return out

def frontier_items(S, prior_cut, cut):
    ""
    import openpyxl, datetime as dt
    cb = getattr(S, "cb", None)
    if not cb or not os.path.exists(cb):
        return []
    to_dt = lambda d: dt.datetime(d.year, d.month, d.day)
    lo, hi = to_dt(prior_cut), to_dt(cut)
    wf = openpyxl.load_workbook(cb)
    wv = openpyxl.load_workbook(cb, data_only=True)
    out = []
    for ws in wf.worksheets:
        vs = wv[ws.title]
        F = {}
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    F.setdefault(c.column, set()).add(c.row)
        rowsF = {}
        for col, rs in F.items():
            for r in rs:
                rowsF.setdefault(r, set()).add(col)
        for col, rs in F.items():
            for L in sorted(rs):
                if L + 1 in rs or L - 1 not in rs:
                    continue
                nxt = rowsF.get(L + 1, set())
                if col in nxt or len(nxt) < 2 or ws.cell(L + 1, col).value not in (None, ""):
                    continue
                ds = [c.value for c in vs[L + 1] if isinstance(c.value, dt.datetime)]
                if not any(lo < d <= hi for d in ds):
                    continue
                cl = openpyxl.utils.get_column_letter(col)
                out.append({"id": "F", "종류": "이어쓰기 B 산식이 이번 기간 행 앞에서 멈춤",
                            "내용": f"[{ws.title}] {cl}{L} 산식 '{str(ws.cell(L, col).value)[:80]}'이 {cl}{L + 1}(같은 행에 이번 기간 날짜 {max(d for d in ds if lo < d <= hi):%Y-%m-%d}, 다른 열 산식 있음)에 없음 - 사람이 매 기 한 줄씩 이어 쓰는 경과분·상각 산식인지 직전 B들과 비교해 판단(이어 쓰면 cb_edit)"})
                if len(out) >= 15:
                    return out
    return out

def _dir_tags(rel):
    ""
    tags = set()
    for part in rel.split(os.sep)[:-1]:
        for y, m in re.findall(r"(20\d\d)[.\-_](0[1-9]|1[0-2])(?!\d)", part):
            tags.add((int(y), int(m)))
        for y, m in re.findall(r"(?<![\d.])(\d\d)\.(0[1-9]|1[0-2])(?!\d)", part):
            tags.add((2000 + int(y), int(m)))
    return tags

def new_file_items(S, cut):
    ""
    ref = getattr(S, "cb_prior", None)
    if not ref or not os.path.exists(ref):
        return []
    t0 = os.path.getmtime(ref)
    out = []
    for f in sorted(glob.glob(os.path.join(glob.escape(S.spc_dir), "**", "*"), recursive=True)):
        if not os.path.isfile(f) or S._hidden(f) or os.path.getmtime(f) <= t0:
            continue
        if os.path.splitext(f)[1].lower() in (".zip", ".bak", ".dsd", ".tmp") or os.path.basename(f).startswith("~$"):
            continue
        rel = os.path.relpath(f, S.spc_dir)
        tags = _dir_tags(rel)
        if tags and (cut.year, cut.month) not in tags:
            continue
        out.append({"id": "E", "종류": "직전 결산 뒤 들어온 자료(열어 보고 판단)",
                    "내용": f"{rel} - 분개·결산보정·대손(거래처 신용 사건)·주석에 영향이 있는지 read_file로 확인"})
        if len(out) >= 25:
            break
    return out

def note_items(S, top=8):
    ""
    import difflib, json, sys
    C = S.cap.get("DSD") or {}
    prior = C.get("prior")
    cp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "rules", "주석목록.json")
    if not prior or not os.path.exists(prior) or not os.path.exists(cp):
        return []
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools"))
    import note_catalog as NC
    ptab = NC.heads(prior, with_table=True)
    ph = set(ptab)
    ch = set(NC.heads(S.dsd)) if getattr(S, "dsd", None) and os.path.exists(S.dsd) else set()
    have = ph | ch
    cat = json.load(open(cp, encoding="utf-8")).get(f"{NC.kind(S.dsd if ch else prior)}|{NC.family(ph)}") or {}
    n = cat.get("n", 0)
    if n < 3:
        return []
    norm = lambda t: re.sub(r"[의및한]|에관한사항|내역|사항", "", t)
    alias = [{"회사의개요", "자산유동화의개요", "자산유동화계획의개요"}, {"회사의개황", "유동화전문회사의개황"},
             {"업무위탁수수료", "수수료비용", "업무위탁수수료및자금관리위탁수수료", "수수료비용및주요약정사항"},
             {"유동화자산양수내역", "유동화자산의취득내역", "유동화자산내역"}, {"수익의인식", "수익의인식기준"},
             {"유동화사채의내역", "사채의내역", "유동화사채"}, {"중요회계처리방침", "중요한회계처리방침"}]
    have = have | {a for g in alias if g & have for a in g}
    hn = [norm(h) for h in have]
    out = []
    for t, k in cat.get("titles", {}).items():
        if k < 3 or k * 2 < n or t in have:
            continue
        nt = norm(t)
        if any(difflib.SequenceMatcher(None, nt, h).ratio() >= 0.85 for h in hn if h):
            continue
        out.append({"id": f"N{len(out) + 1}", "종류": "주석 후보(다른 SPC에 흔함)",
                    "내용": f"같은 종류 보고서 {n}곳 중 {k}곳에 있는 주석 '{t}'가 직전 보고서·이번 DSD에 없음 - 이 SPC에 해당하면 표·문단 추가(직전 같은 꼴 SPC 문구 참고), 아니면 해당없음 근거"})
        if len(out) >= top:
            break
    ctab = NC.heads(S.dsd, with_table=True) if ch else {}
    tabs = cat.get("표있음", {})
    for t, has in ptab.items():
        k, m = cat.get("titles", {}).get(t, 0), tabs.get(t, 0)
        if has or ctab.get(t) or m < 3 or m * 2 < k or len(out) >= top + 4:
            continue
        out.append({"id": f"N{len(out) + 1}", "종류": "주석 표 후보(직전엔 표 없음)",
                    "내용": f"주석 '{t}'에 직전 보고서는 표가 없는데, 같은 종류 보고서에서 이 주석이 있는 {k}곳 중 {m}곳은 표를 둠 - 이번에 표(변동이 없으면 '-' 표)를 넣을지 판단"})
    return out
