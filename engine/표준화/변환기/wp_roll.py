
""
import re, os, copy, datetime as dt
from collections import OrderedDict

_nz = lambda s: re.sub(r"[\s\xa0]|^[ⅠⅡⅢⅣⅤⅥⅦⅧIVX\d()가-하]+[.)]\s*|\(손실\)|및현금등가물|및현금성자산", "", str(s or ""))
_n = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

def _num(v):
    if _n(v) is not None:
        return v
    try:
        return float(str(v).replace(",", "").replace("(", "-").replace(")", "")) if str(v or "").strip() not in ("", "-") else None
    except ValueError:
        return None

def client(fs):
    ""
    import openpyxl
    wb = openpyxl.load_workbook(fs, data_only=True)
    if not {"재무상태표", "손익계산서", "분개장"} <= set(wb.sheetnames):
        return None
    out = {"파일": fs}
    for k, t in (("BS", "재무상태표"), ("IS", "손익계산서")):
        d = OrderedDict()
        for r in wb[t].iter_rows(max_col=8, values_only=True):
            lb = next((x for x in r if isinstance(x, str) and x.strip()), None)
            v = [_num(x) for x in r[1:]]
            v = [x for x in v if x is not None]
            if lb and v:
                d[_nz(lb)] = (v[0], v[1] if len(v) > 1 else 0)
        out[k] = d
    ws = wb["분개장"]
    hr = next((r for r in range(1, 15) if [str(c.value or "").strip() for c in ws[r]][:1] == ["거래일자"]), None)
    if not hr:
        return None
    H = [str(c.value or "").strip() for c in ws[hr]]
    out["머리"], out["머리줄"] = H, hr
    out["분개"] = [[c for c in r] for r in ws.iter_rows(min_row=hr + 1, values_only=True) if r and r[0]]
    return out

def _slim(wb, pv):
    ""
    for s in wb:
        for r in s.iter_rows():
            for c in r:
                if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"\[\d+\]", c.value):
                    c.value = pv[s.title][c.coordinate].value
    for h in [wb.defined_names] + [s.defined_names for s in wb]:
        for k in [k for k, d in h.items() if re.search(r"#REF!|\[\d+\]", str(d.attr_text or "")) or not d.attr_text]:
            del h[k]

def _calc(t, td, k):
    import xlcalc
    try:
        xlcalc.recalc_inplace(t)
        return t
    except RuntimeError:
        import subprocess
        o = os.path.join(td, f"o{k}")
        subprocess.run([xlcalc._soffice(), f"-env:UserInstallation=file://{td}/prof", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", o, t],
                       capture_output=True, timeout=170, check=True)
        return os.path.join(o, os.path.basename(t))

def make(pre, dirs, out, p_end, cutoff):
    ""
    import calendar, shutil, tempfile
    me = lambda x: dt.datetime(x.year, x.month, calendar.monthrange(x.year, x.month)[1])
    p_end, cutoff = me(p_end), me(cutoff)
    fs = find_client(dirs, cutoff)
    if not fs:
        return {"성공": False, "이유": "이번 결산 회사제시 재무제표(재무상태표·손익계산서·분개장 시트가 있는 파일) 없음"}
    td = tempfile.mkdtemp(prefix="spc_wproll_")
    try:
        t = os.path.join(td, "a.xlsx")
        R = roll(pre, fs, t, p_end, cutoff)
        R["회사제시"] = os.path.basename(fs)
        if R.get("오류"):
            return dict(R, 성공=False, 이유=R["오류"])
        D, src = R.pop("_집계"), R.pop("_원본")
        t = _calc(t, td, 1)
        if D and _stale(t, src, D, p_end):
            t = _calc(t, td, 2)
        bad = verify(t, fs)
        if bad or R["정산표에 없는 계정"]:
            return dict(R, 성공=False, 이유="회사제시와 다름: " + ", ".join([f"{k} {n} {a:,}" for k, n, a in bad][:6] + R["정산표에 없는 계정"][:4]))
        shutil.copyfile(t, out)
        return dict(R, 성공=True, 이유="")
    finally:
        shutil.rmtree(td, ignore_errors=True)

def _i(v):
    return int(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else int(v.strip()) if isinstance(v, str) and re.fullmatch(r"\s*\d{1,4}\s*", v) else None

def _nm(x):
    x = re.sub(r"주식회사|\(주\)|㈜|\(유\)|\s", "", str(x or ""))
    return "주택도시기금" if re.search(r"국민주택기금|주택도시기금", x) else x

_FS = re.compile(r"^(재무상태표|손익계산서|정산표|BS|IS|CE|RE|CF.*|합잔|분석적검토|세무|주석|일반사항|기업개황)$|분개장")

def _agg(C, ix, p_end, cutoff):
    ""
    A, last = {}, {}
    for r in C["분개"]:
        d = r[ix["거래일자"]]
        d = d if isinstance(d, dt.datetime) else dt.datetime.fromisoformat(str(d)[:10])
        a, p = _nz(r[ix["계정과목명"]]), _nm(r[ix["매매처명"]])
        x, y = _num(r[ix["차변"]]) or 0, _num(r[ix["대변"]]) or 0
        for k in ((a, ""), (a, p)):
            q = A.setdefault(k, [0, 0, 0, 0])
            q[2] += x; q[3] += y
            if d <= p_end:
                q[0] += x; q[1] += y
            if d in (p_end, cutoff) and a.endswith("미지급비용"):
                last.setdefault(k, [0, 0])[0 if d == p_end else 1] += y
    for (a, p), q in list(A.items()):
        if p and a.endswith("이자비용"):
            t = A[(a, "")]
            A[(a, "~" + p)] = [t[k] - q[k] for k in range(4)]
    D = {}
    put = lambda k, t, o, n: D.setdefault(round(abs(o)), set()).add((k[0], k[1], t, round(abs(n)))) if abs(o) >= 1000000 else None
    for k, (x, y, X, Y) in A.items():
        if k[0].endswith("미지급비용"):
            o, n = last.get(k, (0, 0))
            put(k, "결산일 대변", o, n)
            if n:
                put(k, "대변", y, n)
            continue
        put(k, "차변", x, X); put(k, "대변", y, Y); put(k, "순액", x - y, X - Y)
    D["_A"], D["_결산일"] = A, last
    return D

def _hit(D, v, row):
    ""
    h = D.get(round(abs(v))) or ()
    n = {x[3] for x in h}
    if len(n) > 1:
        t = _nz(" ".join(str(c.value) for c in row if isinstance(c.value, str)))
        n = {x[3] for x in h if x[1] and x[1] in t and x[0] in t} or {x[3] for x in h if (x[1] and x[1] in t) or x[0] in t}
    return n.pop() * (1 if v > 0 else -1) if len(n) == 1 else None

def _old_sheet(t, p_end):
    ""
    g = re.search(r"(?<!\d)(2\d)\.?(0[1-9]|1[0-2])(?!\d)", t)
    return bool(g) and (int(g[1]), int(g[2])) != (p_end.year % 100, p_end.month)

def _ledger_refs(wb, pv, D, p_end):
    ""
    n, left = 0, []
    for s in wb:
        if _FS.search(s.title) or s.max_row > 5000:
            continue
        V, old = pv[s.title], _old_sheet(s.title, p_end)
        for r in s.iter_rows(max_row=1000, max_col=30):
            for c in r:
                f = c.value
                if old:
                    if isinstance(f, str) and "GETPIVOTDATA" in f:
                        c.value = V[c.coordinate].value
                    continue
                if not (isinstance(f, str) and f.startswith("=") and ("GETPIVOTDATA" in f or re.search(r"분개장[^!]*!\$?[A-Z]+\$?\d", f) and "SUMIF" not in f)):
                    continue
                v = _n(V[c.coordinate].value)
                g = re.search(r'"합계 : (차변|대변)".*"매매처명","([^"]+)","계정과목명","([^"]+)"', f)
                if g:
                    k = (_nz(g[3]), _nm(g[2]))
                    if k[0].endswith("미지급비용") and g[1] == "대변" and D["_결산일"].get(k, (0, 0))[1]:
                        c.value = D["_결산일"][k][1]
                    else:
                        c.value = D["_A"].get(k, [0, 0, 0, 0])[2 if g[1] == "차변" else 3]
                    n += 1
                    continue
                if v is None or abs(v) < 1000000:
                    c.value = V[c.coordinate].value if "GETPIVOTDATA" in f else c.value
                    continue
                x = _hit(D, v, V[c.row])
                if x is None:
                    left.append((s.title, c.coordinate, v))
                    c.value = v
                else:
                    c.value = x
                    n += 1
    return n, left

def _jr(C, ix):
    ""
    out = []
    for r in C["분개"]:
        d = r[ix["거래일자"]]
        d = d if isinstance(d, dt.datetime) else dt.datetime.fromisoformat(str(d)[:10])
        try:
            k = int(float(r[ix["순번"]])) if "순번" in ix else None
        except (TypeError, ValueError):
            k = None
        out.append((d, _nz(r[ix["계정과목명"]]), r[ix["매매처명"]], r[ix["적요"]], _num(r[ix["차변"]]) or 0, _num(r[ix["대변"]]) or 0, k))
    return out

_pat = lambda x: re.sub(r"[\d.,~_\s()/\-]+", "", str(x or ""))

def _cip(wb, pv, J, p_end, cutoff):
    ""
    import copy
    L = [j for j in J if j[1] == "건설중인자산"]
    if not L or cutoff.year != p_end.year:
        return []
    for s in wb:
        if _FS.search(s.title):
            continue
        hr = next((r for r in range(1, 12) if [_nz(s.cell(r, c).value) for c in (1, 2, 3)] == ["일자", "거래처명", "적요"]), None)
        if not hr:
            continue
        V = pv[s.title]
        end = next((r for r in range(hr + 1, s.max_row + 1) if re.fullmatch(r"=SUM\(D\d+:D\d+\)", str(s.cell(r, 4).value or ""))), None)
        if not end:
            continue
        rows = [r for r in range(hr + 1, end) if _n(V.cell(r, 4).value) is not None and s.cell(r, 5).value]
        old, new = sum(V.cell(r, 4).value for r in rows), [j for j in L if j[0] > p_end]
        chk = sum(j[4] - j[5] for j in L if j[0] <= p_end)
        if abs(old - chk) > 1:
            return [f"{s.title}: 직전 줄 합계 {round(old):,}이 분개장 {round(chk):,}과 달라 이어 붙이지 않음"]
        if not new:
            return []
        learn, qf = {}, None
        for r in rows:
            learn.setdefault(_pat(V.cell(r, 3).value), {}).setdefault(V.cell(r, 5).value, 0)
            learn[_pat(V.cell(r, 3).value)][V.cell(r, 5).value] += 1
        labs = {V.cell(r, 5).value for r in rows}
        def lab(t):
            k = learn.get(_pat(t))
            if k:
                return max(k, key=k.get)
            g = "이자" if "이자" in str(t) else next((x for x in labs if "수수료" in str(x)), None) if re.search("보증료|수수료", str(t)) else "공사"
            return g if g in labs else "공사"
        n, t = len(new), s.title
        q = f"{(cutoff.month + 2) // 3}분기"

        for r in range(s.max_row, end - 1, -1):
            for c in range(1, 7):
                a, b = s.cell(r, c), s.cell(r + n, c)
                b.value, b._style = a.value, copy.copy(a._style)
                a.value = None
        def mv(f, own):
            up = lambda r, last: str(int(r) + n if int(r) >= (end - 1 if last else end) else int(r))
            pre = r"(?<![!A-Za-z'\d$])" if own else rf"(?:'{re.escape(t)}'|(?<![\w']){re.escape(t)})!"

            return re.sub(rf"({pre})(\$?[A-F]\$?)(\d+)(?!\d|\()(?:(:\$?[A-F]\$?)(\d+))?",
                          lambda z: z[1] + z[2] + (z[3] + z[4] + up(z[5], True) if z[4] else up(z[3], False)), f)
        for w in wb:
            for r in w.iter_rows():
                for c in r:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        if w is s:
                            c.value = mv(c.value, True)
                        elif t in c.value:
                            c.value = mv(c.value, False)

        picks = [(c, {_pat(V.cell(int(x), 3).value) for x in re.findall(r"D(\d+)", c.value)}) for r in s.iter_rows(max_row=end + n) for c in r
                 if isinstance(c.value, str) and re.fullmatch(r"=D\d+(\+D\d+)+", c.value)]
        for k, j in enumerate(new):
            r = end + k
            for c, v in enumerate((j[0], j[2], j[3], j[4] - j[5], lab(j[3]), q if j[0].month > cutoff.month - 3 else f"{(j[0].month + 2) // 3}분기"), 1):
                s.cell(r, c)._style = copy.copy(s.cell(end - 1, c)._style)
                s.cell(r, c).value = v
            for c, ps in picks:
                if _pat(j[3]) in ps:
                    c.value += f"+D{r}"
        return []
    return []

def _cf_noncash(wb, J):
    ""
    s = next((wb[t] for t in wb.sheetnames if re.fullmatch(r"CF(\(간접법\))?", t)), None)
    if s is None:
        return []
    V, cur = [], []
    for j in J:
        if cur and (j[0] != cur[-1][0] or j[6] is None or cur[-1][6] is None or j[6] <= cur[-1][6]):
            V.append(cur); cur = []
        cur.append(j)
    V.append(cur)
    party, prep = set(), 0
    for v in V:
        if not any(j[1] == "건설중인자산" for j in v):
            continue
        party |= {_nm(j[2]) for j in v if j[1] == "미지급금" and j[5] > 0 and j[2]}
        prep += sum(j[5] - j[4] for j in v if re.fullmatch(r"(장기)?선급비용", j[1]))
    pay = sum(j[5] - j[4] for j in J if j[1] == "미지급금" and _nm(j[2]) in party)
    row = lambda p: next((c for r in s.iter_rows(max_row=70, max_col=9) for c in r if isinstance(c.value, str) and not c.value.startswith("=") and re.search(p, _nz(c.value))), None)
    def fml(p):
        a = row(p)
        return next((c for c in s[a.row] if c.column > a.column and isinstance(c.value, str) and c.value.startswith("=") and "BS!" in c.value), None) if a else None
    cip, ap, pp = fml(r"건설중인자산의(취득|증가)"), fml(r"미지급금의(증가|감소)"), fml(r"장기선급비용의(증가|감소)")
    out = []
    def link(c, amt, name):
        if c is None or cip is None or not round(amt):
            return
        a, b = set(re.findall(r"-(K\d+)", c.value)), set(re.findall(r"-(K\d+)", cip.value))
        if a & b:
            k = s[(a & b).pop()]
            k.value = amt
        elif not a:
            c.value += f"-{round(amt)}"
            cip.value += f"-{round(amt)}"
        out.append(f"{name} {round(amt):,}")
    link(ap, pay, "건설대금 미지급")
    link(pp, prep, "자본화한 선급보증료")
    return out

def _stale(t, pre, D, p_end):
    ""
    import openpyxl
    wb, nv, pv = openpyxl.load_workbook(t), openpyxl.load_workbook(t, data_only=True), openpyxl.load_workbook(pre, data_only=True)
    n = 0
    for s in wb:
        if _FS.search(s.title) or _old_sheet(s.title, p_end) or s.title not in pv.sheetnames or s.max_row > 5000:
            continue
        V, N = pv[s.title], nv[s.title]
        for r in s.iter_rows(max_row=1000, max_col=30):
            for c in r:
                if not (isinstance(c.value, str) and c.value.startswith("=")) or re.fullmatch(r"=[^+\-*/(,:]+", c.value):
                    continue
                v, w = _n(V[c.coordinate].value), _n(N[c.coordinate].value)
                if v is None or abs(v) < 1000000:
                    continue
                x = _hit(D, v, V[c.row])
                if x is not None and round(abs(x)) != round(abs(v)) and (w is None or abs(w - x) > 1000):
                    c.value = x
                    n += 1
    if n:
        wb.save(t)
    return n

def _loan(wb, pv, C, ix, p_end, D):
    ""
    from itertools import combinations
    mv = {}
    for row in C["분개"]:
        d_ = row[ix["거래일자"]]
        d_ = d_ if isinstance(d_, dt.datetime) else dt.datetime.fromisoformat(str(d_)[:10])
        if d_ > p_end and str(row[ix["계정과목명"]]).strip().endswith("차입금"):
            k = _nm(row[ix["매매처명"]])
            mv[k] = mv.get(k, 0) + (_num(row[ix["대변"]]) or 0) - (_num(row[ix["차변"]]) or 0)
    mv = {k: v for k, v in mv.items() if round(v)}
    if not mv or "주석" not in wb.sheetnames:
        return []
    N, V, warn, hd, bal = wb["주석"], pv["주석"], [], {}, []
    for r in V.iter_rows(max_row=250, max_col=16):
        tx = [c for c in r if isinstance(c.value, str) and c.value.strip()]
        if not tx:
            continue
        if any(re.fullmatch(r"차입처|구분|금융기관|대주|차입기관", re.sub(r"\s", "", c.value)) for c in tx):
            hd = {c.column: re.sub(r"\s", "", c.value) for c in tx}
            continue
        lb = _nm(tx[0].value)
        hit = [k for k in mv if len(lb) >= 3 and (lb in k or k in lb or re.sub(r"\(.*?\)", "", k) == lb)]
        for c in r:
            h = hd.get(c.column, "")
            if _n(c.value) and abs(c.value) >= 1000 and re.search(r"당|잔액|금액", h) and not re.search(r"한도|약정|전", h) and re.search(r"처|기관|대주", "".join(hd.values())):
                bal.append((c.coordinate, c.value, hit[0] if len(hit) == 1 else None, lb))
    unit = 1000 if bal and max(abs(x[1]) for x in bal) < 5e9 else 1
    delta = {}
    for k in mv:
        g = [x for x in bal if x[2] == k]
        if len(g) == 1:
            delta[g[0][0]] = round(mv[k] / unit)
        elif g:
            warn.append(f"주석 차입금 {len(g)}줄로 나뉜 대주의 증감 {round(mv[k]):,}원")
    for x in bal:
        if x[0] in delta:
            N[x[0]].value = x[1] + delta[x[0]]
            D.setdefault(round(x[1] * unit), set()).add(("차입금잔액", x[3], "잔액", round((x[1] + delta[x[0]]) * unit)))

    B = [(x[1], delta.get(x[0], 0)) for x in bal if not x[3].startswith(("합계", "계"))][:12]
    for r in V.iter_rows(max_row=250, max_col=16):
        lb = next((_nm(c.value) for c in r if isinstance(c.value, str) and c.value.strip()), "")
        if not lb.endswith("차입금"):
            continue
        for c in r:
            if not (_n(c.value) and abs(c.value) >= 1000) or str(N[c.coordinate].value or "").startswith("=SUM("):
                continue
            ds = {sum(b[1] for b in cb) for n in range(1, len(B) + 1) for cb in combinations(B, n) if abs(sum(b[0] for b in cb) - c.value) <= 1}
            if not ds and len(mv) == 1 and not bal:
                ds = set()
            if len(ds) == 1 and (d := ds.pop()):
                N[c.coordinate].value = c.value + d
            elif len(ds) > 1:
                warn.append(f"주석 차입금 만기 칸 {c.coordinate}")
    return warn

def find_client(dirs, cutoff):
    ""
    import glob
    c = []
    for d in dirs:
        if d and os.path.isdir(d):
            for f in glob.glob(os.path.join(glob.escape(d), "**", "*재무제표*.xls*"), recursive=True):
                if re.search(rf"{cutoff:%Y%m%d}|(?<!\d)(20)?{cutoff:%y}[.년 _-]*0?{cutoff.month}(?!\d)", os.path.basename(f)) and not os.path.basename(f).startswith("~$") and not re.match(r"^(A|B|WP)[.\-_ ]", os.path.basename(f)):
                    c.append(f)
    for f in sorted(c, key=os.path.getmtime, reverse=True):
        try:
            if client(f):
                return f
        except Exception:
            continue
    return None

def verify(out, fs):
    ""
    import openpyxl
    C = client(fs)
    wb = openpyxl.load_workbook(out, data_only=True, read_only=True)
    miss = []
    for k in ("BS", "IS"):
        if k not in wb.sheetnames:
            return [(k, "시트 없음", 0)]
        have = {round(abs(x)) for r in wb[k].iter_rows(max_row=120, max_col=12, values_only=True) for x in r if _n(x) is not None}
        vals = {round(abs(v[0])): n for n, v in C[k].items() if abs(v[0]) >= 1}

        lv = sorted(vals)
        for a in lv:
            if a in have or any(a + b in have for b in lv) or any(b + c == a for b in lv for c in lv if b < a and c < a):
                continue
            miss.append((k, vals[a], a))

        m_ = [x for x in miss if x[0] == k][:14]
        from itertools import combinations
        for n in range(len(m_), 1, -1):
            for cb in combinations(m_, n):
                if cb and all(x in miss for x in cb) and sum(x[2] for x in cb) in have:
                    miss = [x for x in miss if x not in cb]
    return miss

def roll(pre, fs, out, p_end, cutoff):
    import openpyxl
    C = client(fs)
    if not C:
        return {"오류": "회사제시 재무제표 꼴이 아님"}
    import convert_A
    pre = convert_A.strip_pivots(pre)
    wb = openpyxl.load_workbook(pre, keep_links=False)
    pv = openpyxl.load_workbook(pre, data_only=True)
    if "정산표" not in wb.sheetnames:
        return {"오류": "정산표 없음"}
    _slim(wb, pv)
    refs = {}
    for r in wb["정산표"].iter_rows():
        for c in r:
            if isinstance(c.value, str) and c.value.startswith("="):
                for x in re.findall(r"'([^'!]*분개장[^'!]*)'!", c.value) or re.findall(r"(분개장\d*)!", c.value):
                    refs[x] = refs.get(x, 0) + 1
    if not refs:
        return {"오류": "정산표가 분개장을 보지 않음"}
    old = max(refs, key=refs.get)
    new = re.sub(r"(\d\d)(\.?)(\d\d)", lambda m_: f"{cutoff:%y}{m_[2]}{cutoff:%m}", old, count=1)
    if new == old:
        new = f"분개장{cutoff:%y%m}"
    ws = wb[old]
    hr = next((r for r in range(1, 15) if str(ws.cell(r, 1).value or "").strip() == "거래일자"), 6)
    H = [str(ws.cell(hr, c).value or "").strip() for c in range(1, 12)]
    ix = {h: i for i, h in enumerate(C["머리"])}
    if not all(h in ix for h in H if h):
        return {"오류": "분개장 열 구성이 다름"}
    for rg in list(ws.merged_cells.ranges):
        if rg.min_row > hr:
            ws.unmerge_cells(str(rg))
    wide = any(isinstance(c.value, str) and re.search(rf"{re.escape(old)}'?!\$?[A-Z]+:", c.value) for r in wb["정산표"].iter_rows() for c in r)
    for r in range(hr + 1, max(ws.max_row, hr + len(C["분개"])) + 1):
        for c in range(1, 18):
            ws.cell(r, c).value = None
    agg = OrderedDict()
    for k, row in enumerate(C["분개"]):
        for c, h in enumerate(H, 1):
            if h:
                ws.cell(hr + 1 + k, c).value = row[ix[h]]
        code, name = str(row[ix["계정"]]).strip(), row[ix["계정과목명"]]
        a = agg.setdefault(code, [name, 0, 0])
        a[1] += _num(row[ix["차변"]]) or 0
        a[2] += _num(row[ix["대변"]]) or 0

    m = None
    for r in () if wide else wb["정산표"].iter_rows():
        for c in r:
            if isinstance(c.value, str) and "SUMIF(" in c.value and old in c.value:
                m = re.search(r"\$([A-Z]+)\$(\d+):\$[A-Z]+\$(\d+)", c.value)
                break
        if m:
            break
    if not m and not wide:
        return {"오류": "정산표 SUMIF 꼴이 다름"}
    from openpyxl.utils import column_index_from_string as ci
    kc, r1, r2 = (ci(m[1]), int(m[2]), int(m[3])) if m else (0, 0, 0)
    pre_codes = {str(c.value).strip() for c in wb["정산표"]["C"] if c.value is not None}
    isn = any(isinstance(c.value, (int, float)) for c in wb["정산표"]["C"])
    if wide:
        kc = next((c for c, h in enumerate(H, 1) if h == "계정"), 0)
        for r in range(hr + 1, hr + 1 + len(C["분개"])):
            v = str(ws.cell(r, kc).value or "").strip()
            ws.cell(r, kc).value = int(v) if isn and v.isdigit() else v
    for i, (code, (name, d, k)) in enumerate(() if wide else agg.items()):
        r = r1 + i
        ws.cell(r, kc).value = int(code) if isn and code.isdigit() else code
        ws.cell(r, kc + 1).value = name
        ws.cell(r, kc + 2).value = d
        ws.cell(r, kc + 3).value = k
    last = 0 if wide else r1 + len(agg)
    ws.title = new
    for s in wb:
        for r in s.iter_rows():
            for c in r:
                if isinstance(c.value, str) and c.value.startswith("=") and old in c.value:
                    v = c.value.replace(old, new)
                    if last > r2:
                        v = re.sub(rf"(\${r1}:\$?[A-Z]+\$){r2}\b", rf"\g<1>{last}", v)
                        v = re.sub(rf"([A-Z]\${r1}:[A-Z]+\$){r2}\b", rf"\g<1>{last}", v)
                    c.value = v
    if cutoff.year != p_end.year:
        S, V = wb["정산표"], pv["정산표"]
        hd = {re.sub(r"\s", "", str(c.value)): c.column for r in S.iter_rows(max_row=7) for c in r if isinstance(c.value, str)}
        bs = {str(x) for x in C["BS"]}
        for r in range(4, S.max_row + 1):
            code, d, k = S.cell(r, 3).value, S.cell(r, 4), _n(V.cell(r, 11).value)
            if code is not None and k is not None and not (isinstance(d.value, str) and d.value.startswith("=")):
                d.value = k if str(code)[:1] in "123" else 0
    D = _agg(C, ix, p_end, cutoff) if cutoff.year == p_end.year else {}
    warn = _loan(wb, pv, C, ix, p_end, D)
    J = _jr(C, ix)
    warn += _cip(wb, pv, J, p_end, cutoff)
    ncash = _cf_noncash(wb, J)
    if D:
        n_ref, left = _ledger_refs(wb, pv, D, p_end)

    if "IS" in wb.sheetnames:
        S, V = wb["IS"], pv["IS"]
        for r in S.iter_rows(max_row=80, max_col=30):
            for c in r:
                g = re.fullmatch(r"=\$?([A-Z]{1,2})\$?(\d+)-\$?([A-Z]{1,2})\$?(\d+)", str(c.value))
                if g and int(g[2]) == int(g[4]) == c.row and g[1] != g[3]:
                    y, x = S[f"{g[3]}{c.row}"], _n(V[f"{g[1]}{c.row}"].value)
                    if _n(y.value) is not None and (cutoff.year != p_end.year or x is not None):
                        y.value = 0 if cutoff.year != p_end.year else x
                    elif isinstance(y.value, str) and y.value.startswith("=") and isinstance(S[f"{g[1]}{c.row}"].value, str) and S[f"{g[1]}{c.row}"].value.startswith("="):

                        v = S[f"{g[1]}{c.row}"].value
                        cs = set(re.findall(r"\b([A-Z]{1,2})\d+", v))
                        if "!" not in v and len(cs) == 1 and abs(ord(max(cs)) - ord(g[1][-1])) <= 1:
                            y.value = re.sub(r"\b[A-Z]{1,2}(\d+)", rf"{g[3]}\1", v)
    miss = []
    for t, k in (("재무상태표", "BS"), ("손익계산서", "IS")):
        if t not in wb.sheetnames:
            continue
        for r in wb[t].iter_rows(max_row=80, max_col=9):
            lb = next((c for c in r if isinstance(c.value, str) and not c.value.startswith("=") and c.value.strip()), None)
            vs = [c for c in r if _n(c.value) is not None]
            if lb is None or not vs:
                continue
            q = C[k].get(_nz(lb.value))
            if q is None and all(abs(c.value) < 1 for c in vs):
                continue
            old_ = vs[1].value if cutoff.year == p_end.year and len(vs) >= 2 else vs[0].value
            if q is None and abs(old_) >= 1:
                h_ = [v for v in C[k].values() if v[1] and abs(abs(v[1]) - abs(old_)) < 1]
                if len(set(h_)) == 1:
                    q = h_[0] if (h_[0][1] > 0) == (old_ > 0) else (-h_[0][0], -h_[0][1])
            if q is None:
                q = next((v for n, v in C[k].items() if n and (n in _nz(lb.value) or _nz(lb.value) in n)), None)
            if q is None:
                miss.append(f"{t} {str(lb.value).strip()}")
                continue
            for c, v in zip(vs, q):
                c.value = v
    for s in ("일반사항", "기업개황"):
        if s in wb.sheetnames:
            for r in wb[s].iter_rows(max_row=60, max_col=15):
                for c in r:
                    if isinstance(c.value, dt.datetime) and c.value == p_end:
                        c.value = cutoff

                for i in range(len(r) - 2):
                    y, mo, dd = r[i:i + 3]
                    if (_i(y.value), _i(mo.value), _i(dd.value)) == (p_end.year, p_end.month, p_end.day):
                        for x, v in ((y, cutoff.year), (mo, cutoff.month), (dd, cutoff.day)):
                            x.value = f"{v:0{len(x.value.strip())}d}" if isinstance(x.value, str) else v
    for s in wb:
        s.auto_filter.ref = None
        s.auto_filter.filterColumn = []
    wb.save(out)
    return {"비현금": ncash, "_집계": D, "_원본": pre, "새 분개장": new, "분개": len(C["분개"]), "계정": len(agg), "정산표에 없는 계정": [f"{a} {v[0]}" for a, v in agg.items() if a not in pre_codes], "못 옮긴 칸": miss + warn}
