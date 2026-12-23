
""
import os, re, sys, shutil, datetime as dt
import openpyxl
from openpyxl.styles import Font
from collections import OrderedDict
from openpyxl.utils import get_column_letter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from prior_dsd import find_prior_A, find_same_dsd, note_rows

HERE = os.path.join(sys._MEIPASS, "변환기") if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
TEMPLATE = os.path.join(STD, "표준양식", "표준양식_A_정산표.xlsx")
CHART = os.path.join(STD, "표준계정", "표준계정과목표.xlsx")
nm = lambda s: re.sub(r"\s", "", str(s)) if s is not None else ""
EPOCH = dt.datetime(1899, 12, 30)

def load_chart():
    wb = openpyxl.load_workbook(CHART, data_only=True)
    std, name2 = {}, {}
    for r in wb["표준계정과목표"].iter_rows(min_row=2, values_only=True):
        if r[0] is None:
            continue
        code = int(r[0])
        std[code] = {"name": r[1], "big": r[2]}
        name2[nm(r[1])] = code
        for a in (r[4] or "").split(","):
            if a.strip():
                name2[nm(a)] = code
    comp = {}
    if "회사코드 예외" in wb.sheetnames:
        for r in wb["회사코드 예외"].iter_rows(min_row=2, values_only=True):
            if r[0] is not None:
                comp[(nm(r[0]), int(r[1]))] = int(r[2])
    return std, name2, comp

def std_normal(code, big):
    contra_cr = {122, 123, 135, 136, 137, 138, 139}
    contra_dr = {222, 230, 416, 418, 419, 423, 441, 442}
    if code in contra_cr:
        return "대"
    if code in contra_dr:
        return "차"
    return "차" if big in ("자산", "비용") else "대"

HEAD_SYN = {"코드": ("코드", "코드번호", "계정코드"), "계정과목": ("계정과목", "계정명", "과목"),
            "기초잔액": ("기초잔액", "기초"), "기말잔액": ("기말잔액", "기말", "당기말잔액", "기말잔고"), "차변": ("차변", "차변합계", "차변증가", "당기차변", "차변발생"),
            "날짜": ("날짜", "일자"), "금액": ("금액",)}

def find_row(ws, *labels, max_row=15):
    ""
    def canon(v):
        return next((k for k, syn in HEAD_SYN.items() if v in syn), v)
    def loose(vals):
        out = list(vals)
        for k in HEAD_SYN:
            if k in out:
                continue
            hit = [i for i, v in enumerate(out) if v and any(sv in v for sv in HEAD_SYN[k]) and v not in HEAD_SYN]
            if len(hit) == 1:
                out[hit[0]] = k
        return out
    for r in range(1, max_row + 1):
        raw = [nm(ws.cell(r, c).value) for c in range(1, 20)]
        vals = [canon(v) for v in raw]
        if all(l in vals for l in labels):
            if "차변" not in vals:
                nxt = [canon(nm(ws.cell(r + 1, c).value)) for c in range(1, 20)]
                if "차변" in nxt or "차변" in loose(nxt):
                    nl = loose(nxt)
                    vals = [v or n for v, n in zip(vals, nl)]
                    vals = [n if n == "차변" else v for v, n in zip(vals, nl)]
                    return r + 1, loose(vals)
            return r, loose(vals)
        lv = loose(vals)
        if all(l in lv for l in labels):
            return r, lv
    seen = [" ".join(v for v in (nm(ws.cell(r, c).value) for c in range(1, 15)) if v and not re.fullmatch(r"[\d,.\-]+", v))[:80]
            for r in range(1, max_row + 1)]
    seen = [x for x in seen if x][:4]
    raise ValueError(f"{ws.title}: 머리글 {labels} 없음 - 보인 머리 줄: {' / '.join(seen)}")

def strip_pivots(path):
    ""
    import zipfile, tempfile
    try:
        with zipfile.ZipFile(path) as z:
            if not any("pivot" in n.lower() for n in z.namelist()):
                return path
            dst = os.path.join(tempfile.mkdtemp(), os.path.basename(path))
            with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as o:
                for n in z.namelist():
                    if "pivot" in n.lower():
                        continue
                    d = z.read(n)
                    if n.endswith(".rels") or n in ("[Content_Types].xml", "xl/workbook.xml"):
                        t = d.decode("utf8")
                        t = re.sub(r"<Relationship [^>]*pivot[^>]*/>", "", t, flags=re.I)
                        t = re.sub(r"<Override [^>]*pivot[^>]*/>", "", t, flags=re.I)
                        t = re.sub(r"<pivotCaches>.*?</pivotCaches>", "", t, flags=re.S)
                        d = t.encode("utf8")
                    o.writestr(n, d)
            return dst
    except zipfile.BadZipFile:
        return path

def as_xlsx(path):
    ""
    if not path.lower().endswith(".xls"):
        return strip_pivots(path)
    import xlcalc
    if xlcalc.backend() != "excel":
        return xlcalc.to_xlsx(path)
    import tempfile, pythoncom
    import win32com.client as win32
    dst = os.path.join(tempfile.mkdtemp(), os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    pythoncom.CoInitialize()
    xl = __import__("xlcalc").excel_app()
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True)
        wb.SaveAs(dst, FileFormat=51)
        wb.Close(False)
    finally:
        __import__("xlcalc").excel_done(xl)
        pythoncom.CoUninitialize()
    return dst

def row_sign(fml, code, dr_digits, open_, dr, cr, close, dr_col=None, cell=None):
    ""
    if dr or cr:
        a = abs(open_ + dr - cr - close) < 0.5
        b = abs(open_ - dr + cr - close) < 0.5
        if a != b:
            return (1 if a else -1), "금액"
    f = re.sub(r"\$", "", str(fml or ""))
    m = re.search(r"MOD\(([A-Z]+\d+),2\)=1", f)
    if m and cell is not None:
        v = cell(m.group(1))
        if isinstance(v, (int, float)):
            return (1 if int(v) % 2 == 1 else -1), "조건셀"
    if dr_col and "LEFT(" not in f and "SUM(" not in f and "IF(" not in f:
        for sign, col in re.findall(r"([+-]?)([A-Z]+)\d+", f):
            if col == dr_col:
                return (-1 if sign == "-" else 1), "수식"
    digits = set(re.findall(r'LEFT\(\w+,1\)="(\d)"', f)) or dr_digits
    return (1 if str(int(code))[0] in digits else -1), "코드규칙"

def live_sheet(wb, names):
    ""
    cands = [s for s in names if s in wb.sheetnames]
    for s in cands:
        ws = wb[s]
        for row in ws.iter_rows(min_row=1, max_row=10, max_col=12, values_only=True):
            if any(isinstance(v, str) and "(당)" in v for v in row):
                return s
    return cands[0] if cands else None

def code_names(wv):
    ""
    out = {}
    if "계정코드" not in wv.sheetnames:
        return out
    for row in wv["계정코드"].iter_rows(min_row=1, max_row=200, max_col=8, values_only=True):
        for i, c in enumerate(row):
            if isinstance(c, str) and re.fullmatch(r"\d{3}", c.strip()):
                c = int(c)
            if isinstance(c, (int, float)) and 100 <= c < 1000 and float(c).is_integer():
                before = [x for x in row[:i] if isinstance(x, str) and x.strip()]
                after = [x for x in row[i + 1:] if isinstance(x, str) and x.strip()]
                n = before[-1] if before else (after[0] if after else None)
                if n and int(c) not in out:
                    out[int(c)] = n.strip()
                break
    return out

def ledger_sheet_name(wb):
    ""
    if "정산표" in wb.sheetnames:
        return "정산표"
    cands = [n for n in wb.sheetnames if "정산표" in re.sub(r"\s", "", n)]
    for n in cands:
        try:
            for row in wb[n].iter_rows(min_row=1, max_row=30, max_col=20, values_only=True):
                vs = [re.sub(r"\s", "", v) for v in row if isinstance(v, str)]
                if any(re.fullmatch(r"(계정)?코드(번호)?", v) for v in vs) and any("기말" in v for v in vs):
                    return n
        except Exception:
            continue
    if cands:
        return cands[0]
    if os.environ.get("SPC_LEDGER_ANY", "1") != "0":
        for n in wb.sheetnames:
            try:
                for row in wb[n].iter_rows(min_row=1, max_row=30, max_col=20, values_only=True):
                    vs = [re.sub(r"\s", "", v) for v in row if isinstance(v, str)]
                    if any(re.fullmatch(r"(계정)?코드(번호)?", v) for v in vs) and any("기말" in v for v in vs) and any("기초" in v for v in vs):
                        return n
            except Exception:
                continue
    return "정산표"

def read_source(path):
    wf = openpyxl.load_workbook(path)
    wv = openpyxl.load_workbook(path, data_only=True)
    cnames = code_names(wv)
    _ln = ledger_sheet_name(wv)
    t, tv = wf[_ln], wv[_ln]
    hr, h = find_row(tv, "코드", "기초잔액", "기말잔액")
    def _hix(name, after=None):
        if name in h:
            return h.index(name)
        k0 = (after + 1) if after is not None else 0
        return next(i for i, x in enumerate(h) if i >= k0 and isinstance(x, str) and re.sub(r"\s", "", x).startswith(name))
    cb0 = _hix("기초잔액")
    cn, cc, cb, cd, ce = (_hix("계정과목") + 1, _hix("코드") + 1, cb0 + 1,
                          _hix("차변", cb0) + 1, _hix("기말잔액") + 1)

    fml = str(t.cell(hr + 1, ce).value)
    dr_digits = set(re.findall(r'LEFT\(\w+\d*,1\)="(\d)"', fml)) or {"1", "6", "8", "9"}
    rng = re.search(r"분개!\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)", str(t.cell(hr + 1, cd).value))
    if rng is None:
        jw = wv["분개"] if "분개" in wv.sheetnames else None
        j0, j1 = (2, jw.max_row) if jw is not None else (2, 1)
    else:
        j0, j1 = int(rng.group(1)), int(rng.group(2))
    accts = []
    for r in range(hr + 1, tv.max_row + 1):
        code, name = tv.cell(r, cc).value, tv.cell(r, cn).value
        if not isinstance(code, (int, float)):
            continue
        if int(code) not in cnames and (name is None or str(name).startswith("#"))                 and not any(tv.cell(r, c).value for c in (cb, cd, cd + 1, ce)):
            continue
        sgn, why = row_sign(t.cell(r, ce).value, code, dr_digits,
                       *(tv.cell(r, c).value or 0 for c in (cb, cd, cd + 1, ce)),
                       dr_col=get_column_letter(cd), cell=lambda ref: tv[ref].value)

        f = str(t.cell(r, ce).value or "")
        closing = bool(re.search(r"SUM\(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+\)", f))
        accts.append({"code": int(code), "name": cnames.get(int(code), name), "closing": closing, "why": why,
                      "dr": tv.cell(r, cd).value if isinstance(tv.cell(r, cd).value, (int, float)) else 0,
                      "cr": tv.cell(r, cd + 1).value if isinstance(tv.cell(r, cd + 1).value, (int, float)) else 0,
                      "open": sgn * (tv.cell(r, cb).value or 0), "close": sgn * (tv.cell(r, ce).value or 0)})
    fixes = []
    imb = sum(a["open"] for a in accts)
    if abs(imb) >= 0.5:
        cand = [a for a in accts if a["why"] != "금액" and abs(2 * a["open"] - imb) < 0.5]
        if len(cand) == 1:
            a = cand[0]
            a["open"], a["close"] = -a["open"], -a["close"]
            fixes.append(f"{a['code']} {a['name']}: 당기 움직임이 없어 금액으로 방향 판단 불가, 원본 행 수식 방향으로는 "
                         f"정산표 불균형({imb:,.0f}) → 정산표 균형 조건으로 방향 정정")
    j = wv["분개"]
    jr, jh = find_row(j, "날짜", "계정과목")
    codes = [i + 1 for i, v in enumerate(jh) if v == "코드"]
    names = [i + 1 for i, v in enumerate(jh) if v == "계정과목"]
    amts = [i + 1 for i, v in enumerate(jh) if v == "금액"]
    memo = next((i + 1 for i, v in enumerate(jh) if v in ("내역", "적요")), None)
    dcol = jh.index("날짜") + 1
    (dc, cc2), (dn, cn2), (da, ca) = codes[:2], names[:2], amts[:2]
    entries, last_date = [], None

    for r in range(jr + 1, j1 + 1):
        dv, cv = j.cell(r, da).value, j.cell(r, ca).value
        dname, cname = j.cell(r, dn).value, j.cell(r, cn2).value
        dcode, ccode = j.cell(r, dc).value, j.cell(r, cc2).value
        d = j.cell(r, dcol).value
        if isinstance(d, (int, float)):
            d = EPOCH + dt.timedelta(days=d)
        if isinstance(d, dt.datetime):
            last_date = d
        has_d = isinstance(dcode, (int, float)) and isinstance(dv, (int, float)) and dv != 0
        has_c = isinstance(ccode, (int, float)) and isinstance(cv, (int, float)) and cv != 0
        if not (has_d or has_c):
            continue
        entries.append({"row": r, "cur": r >= j0, "dated": isinstance(d, dt.datetime),
                        "date": d if isinstance(d, dt.datetime) else last_date,
                        "dcode": int(dcode) if has_d else None, "dname": dname, "damt": dv if has_d else None,
                        "ccode": int(ccode) if has_c else None, "cname": cname, "camt": cv if has_c else None,
                        "memo": j.cell(r, memo).value if memo else None})
    period, dates, company = None, {}, None
    DATE_LABELS = ("전기초", "전기말", "당기초", "당기말", "전기처분일", "당기처분일")
    for sh in ("일반사항", "기본사항"):
        if sh in wv.sheetnames:
            gen = wv[sh]
            for r in range(1, 30):
                for c in range(1, 8):
                    lab = nm(gen.cell(r, c).value)
                    if lab in DATE_LABELS:
                        y, m, d = (gen.cell(r, c + k).value for k in (1, 2, 3))
                        try:
                            dates[lab] = (int(y), int(m), int(d))
                        except (TypeError, ValueError):
                            pass
                    if lab == "회사명" and company is None:
                        for v in (gen.cell(r, c + 1).value, gen.cell(r + 1, c).value):
                            if isinstance(v, str) and v.strip() and nm(v) not in ("기수", "당기", "전기", "구분"):
                                company = v.strip()
                                break
    for sh in ("일반사항", "기본사항"):
        if sh in wv.sheetnames:
            gen = wv[sh]
            for r in range(1, 12):
                for c in range(1, 6):
                    if nm(gen.cell(r, c).value) in ("당기기수", "기수"):
                        v = gen.cell(r, c + 1).value
                        period = v if isinstance(v, (int, float)) and 0 < v < 500 else period

    hdr_re = re.compile(r"제\s*(\d+)\s*\((당|전)\)\s*기\s*(\d{4})\s*년\s*(\d+)\s*월\s*(\d+)\s*일\s*부터\s*"
                        r"(\d{4})\s*년\s*(\d+)\s*월\s*(\d+)\s*일")
    ish = live_sheet(wv, ("IS", "손익계산서"))
    if ish:
        for row in wv[ish].iter_rows(min_row=1, max_row=8, values_only=True):
            for v in row:
                m = hdr_re.search(str(v)) if isinstance(v, str) else None
                if m:
                    k, y0, m0, d0, y1, m1, d1 = m.group(2), *map(int, m.group(3, 4, 5, 6, 7, 8))
                    if k == "당":
                        period = int(m.group(1))
                        dates["당기초"], dates["당기말"] = (y0, m0, d0), (y1, m1, d1)
                    else:
                        dates["전기초"], dates["전기말"] = (y0, m0, d0), (y1, m1, d1)

    p0 = dt.datetime(*dates["전기초"]) if dates.get("전기초") else None
    first_period = isinstance(period, (int, float)) and int(period) - 1 == 1
    prior = [e for e in entries if not e["cur"] and p0 and
             ((e["date"] is not None and e["date"] >= p0) or (e["date"] is None and first_period))]
    entries = prior + [e for e in entries if e["cur"]]
    return {"accts": accts, "entries": entries, "journal_range": (j0, j1), "period": period, "fixes": fixes,
            "dates": dates, "company": company}

def source_prior_is(path):
    ""
    wb = openpyxl.load_workbook(path, data_only=True)
    sh = live_sheet(wb, ("IS", "손익계산서"))
    if sh is None:
        return {}, None
    ws = wb[sh]
    pcol = None
    for r in range(1, 15):
        row = [ws.cell(r, c).value for c in range(1, 15)]
        if any(isinstance(v, str) and re.sub(r"\s", "", v) == "과목" for v in row):
            pcol = next((c for c, v in enumerate(row, 1) if isinstance(v, str) and "(전)" in v), None)
            break
    if pcol is None:
        return {}, None
    pick = lambda r: next((ws.cell(r, x).value for x in (pcol, pcol + 1)
                           if isinstance(ws.cell(r, x).value, (int, float))), None)
    amts, ni = {}, None
    for r in range(10, ws.max_row + 1):
        code = ws.cell(r, 1).value
        if isinstance(code, (int, float)) and 500 <= code < 1000:
            v = pick(r)
            if v:
                amts[int(code)] = amts.get(int(code), 0) + v
        for c in range(1, 6):
            if isinstance(ws.cell(r, c).value, str) and re.sub(r"[\s.Ⅰ-Ⅹ0-9]", "", ws.cell(r, c).value) in (
                    "당기순이익", "당기순손익", "당기순이익(손실)", "당기순손실"):
                ni = pick(r)
    return amts, ni

def source_is_3m(path):
    ""
    wv = openpyxl.load_workbook(path, data_only=True)
    sh = live_sheet(wv, ("IS", "손익계산서"))
    if sh is None:
        return []
    ws, wf = wv[sh], openpyxl.load_workbook(path)[sh]
    num = lambda r, c: ws.cell(r, c).value if isinstance(ws.cell(r, c).value, (int, float)) else 0
    rows = [r for r in range(8, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, (int, float)) and 500 <= ws.cell(r, 1).value < 1000]
    if not rows:
        return []
    maxc = min(ws.max_column, 30)

    cur = min((c for r in rows for c in range(3, maxc + 1) if num(r, c)), default=None)
    if cur is None:
        return []
    cands = []
    for x in range(cur + 3, maxc + 1):
        f = [wf.cell(r, x).value for r in rows]
        if not any(isinstance(v, str) and v.startswith("=") and "-" in v for v in f):
            continue
        for y in range(cur + 3, maxc + 1):
            if y == x:
                continue
            neq = sum(1 for r in rows if abs(num(r, cur) - num(r, y) - num(r, x)) >= 0.5)
            if neq <= max(1, len(rows) // 10) and any(num(r, x) and num(r, y) for r in rows):

                bad = sum(1 for r in rows if abs(num(r, cur) - num(r, y) - num(r, x)) >= 0.5 or
                          (num(r, cur) == 0 and num(r, x) != 0) or
                          (num(r, cur) != 0 and (num(r, x) * num(r, cur) < 0 or abs(num(r, x)) > abs(num(r, cur)) + 0.5)))
                cands.append((bad, x, y))
    cands.sort()
    if cands and cands[0][0] <= max(1, len(rows) // 10):
        bad, x, y = cands[0]
        if True:
            if True:
                out = []
                for r in range(8, ws.max_row + 1):
                    lab = " ".join(str(ws.cell(r, c).value).strip() for c in range(2, cur)
                                   if isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.strip())
                    code = ws.cell(r, 1).value if isinstance(ws.cell(r, 1).value, (int, float)) else None
                    order = (0, 1) if code else (1, 0)
                    q = next((num(r, y + d) for d in order if isinstance(ws.cell(r, y + d).value, (int, float))), None)
                    m = next((num(r, x + d) for d in order if isinstance(ws.cell(r, x + d).value, (int, float))), None)
                    if m is not None and (lab or code):
                        out.append((lab, int(code) if code else None, q or 0, m))
                return out
    return []

TAX_KEY = lambda v: re.sub(r"[\s&및.·]", "", str(v)) if v is not None else ""

def source_equity_tax(path, period_end=None):
    ""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {"equity_open": None, "add": [], "sub": [], "deduct": None, "nol": [], "yubo": [], "src": {}, "warn": []}
    zs = next((s for s in ("자변", "자본변동표", "자본변동") if s in wb.sheetnames), None)
    if zs:
        z = wb[zs]
        cols = {}
        for r in range(1, 15):
            for c in range(1, 10):
                k = TAX_KEY(z.cell(r, c).value)
                if k in ("자본금", "자본잉여금", "자본조정", "기타포괄손익누계액", "이익잉여금"):
                    cols[k] = c
            if cols:
                break
        for r in range(1, 30):
            if "전기초" in TAX_KEY(z.cell(r, 1).value) and cols:
                out["equity_open"] = {k: (z.cell(r, c).value if isinstance(z.cell(r, c).value, (int, float)) else 0)
                                      for k, c in cols.items()}
                break
    ts = next((s for s in wb.sheetnames if "세무" in s), None)
    if not ts:
        return out
    t = wb[ts]
    lab = {r: TAX_KEY(t.cell(r, 1).value) for r in range(1, t.max_row + 1)}
    find = lambda key: next((r for r, v in lab.items() if v == key), None)
    num_right = lambda r: next((t.cell(r, c).value for c in range(2, 8) if isinstance(t.cell(r, c).value, (int, float))), None)
    blocks = [("add", find("익금산입손금불산입")), ("sub", find("손금산입익금불산입")), ("end", find("각사업연도소득금액"))]
    for (key, r0), (_, r1) in zip(blocks, blocks[1:]):
        if not r0 or not r1:
            continue
        for r in range(r0 + 1, r1):
            name = t.cell(r, 1).value
            if not isinstance(name, str) or TAX_KEY(name) in ("과목", "구분"):
                continue
            vals = [t.cell(r, c).value for c in range(2, 6)]
            amt = next((v for v in vals if isinstance(v, (int, float))), None)
            if any(isinstance(v, str) and v.startswith("#") for v in vals):
                out["warn"].append(f"세무조정 '{name.strip()}' 금액이 원본에서 수식 오류(#REF! 등) - 옮기지 않음")
                continue
            if amt:
                texts = [v for v in vals if isinstance(v, str) and v.strip()]
                out[key].append((name.strip(), amt, texts[-1].strip() if texts else None))
    for key, label in (("소득", "각사업연도소득금액"), ("과표", "과세표준")):
        r = find(label)
        if r:
            out["src"][key] = num_right(r)
    r = find("소득공제")
    if r:
        out["deduct"] = num_right(r)

    def table(head_keys, stop):
        for r in range(1, t.max_row + 1):
            row = [TAX_KEY(t.cell(r, c).value) for c in range(1, 9)]
            if all(any(k in v for v in row) for k in head_keys):
                return r, row
        return None, None
    hr, h = table(("발생연도", "기초"), None)
    if hr:
        col = lambda *ks: next((i + 1 for i, v in enumerate(h) if v in ks), None)
        cB, cI, cG, cD = col("기초"), col("발생액", "증가"), col("기공제액"), col("당기공제액", "감소")
        for r in range(hr + 1, hr + 20):
            a = t.cell(r, 1).value
            if a in (None, "") or TAX_KEY(a) in ("합계", "계"):
                break
            if isinstance(a, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", a.strip()):
                a = dt.datetime.strptime(a.strip(), "%Y-%m-%d")
            if isinstance(a, dt.datetime) and period_end and a.date() >= period_end:
                continue
            v = lambda c: t.cell(r, c).value if c and isinstance(t.cell(r, c).value, (int, float)) else 0
            out["nol"].append((a, v(cB), v(cI), v(cG), v(cD)))
    hr, h = table(("구분", "기초"), None)
    if hr:
        col = lambda *ks: next((i + 1 for i, v in enumerate(h) if v in ks), None)
        cB, cU, cDn = col("기초", "기초잔액"), col("증가", "당기증가"), col("감소", "당기감소")
        for r in range(hr + 1, hr + 15):
            a = t.cell(r, 1).value
            if a in (None, "") or TAX_KEY(a) in ("합계", "계"):
                break
            v = lambda c: t.cell(r, c).value if c and isinstance(t.cell(r, c).value, (int, float)) else 0
            out["yubo"].append((str(a).strip(), v(cB), v(cU), v(cDn)))
    return out

def CF_KEY(v):
    ""
    if v is None:
        return ""
    k = re.sub(r"[\s의]", "", str(v))
    return k.replace("이자수취", "이자수익").replace("이자지급", "이자비용")

def source_cf(path):
    ""
    wb = openpyxl.load_workbook(path, data_only=True)
    sh = live_sheet(wb, ("CF", "현금흐름표"))
    out = {"prev": [], "prev_open": None, "cur_sec": {}}
    if not sh:
        return out
    ws = wb[sh]
    dcol = pcol = None
    for r in range(1, 15):
        row = [ws.cell(r, c).value for c in range(1, 15)]
        if any(isinstance(v, str) and re.sub(r"\s", "", v) == "과목" for v in row):
            dcol = next((c for c, v in enumerate(row, 1) if isinstance(v, str) and "(당)" in v), None)
            pcol = next((c for c, v in enumerate(row, 1) if isinstance(v, str) and "(전)" in v), None)
            break
    if not pcol:
        return out
    num = lambda r, c0: next((ws.cell(r, x).value for x in (c0, c0 + 1) if isinstance(ws.cell(r, x).value, (int, float))), None)
    sec = d = None
    for r in range(1, ws.max_row + 1):
        texts = [ws.cell(r, c).value for c in range(1, min(dcol or 6, 6)) if isinstance(ws.cell(r, c).value, str)]
        t = CF_KEY(" ".join(texts))
        if not t:
            continue
        if "영업활동" in t and ("Ⅰ" in t or t.startswith("1")) and "유입" not in t and "유출" not in t:
            sec, d = "영업", None
        elif "투자활동" in t and "유입" not in t and "유출" not in t:
            sec, d = "투자", None
        elif "재무활동" in t and "유입" not in t and "유출" not in t:
            sec, d = "재무", None
        elif "현금증감" in t or "현금증가" in t:
            sec = None
        if "기초" in t and "현금" in t:
            out["prev_open"] = num(r, pcol)
            continue
        if sec and d is None and dcol and "유입" not in t and "유출" not in t:
            v = num(r, dcol)
            if v is not None and ("활동" in t):
                out["cur_sec"][sec] = v
        if "유입액" in t:
            d = "유입"; continue
        if "유출액" in t:
            d = "유출"; continue
        if sec and d:
            lab = [x for x in texts if len(CF_KEY(x)) > 2]
            v = num(r, pcol)
            if lab and v:
                out["prev"].append((sec, d, lab[-1].strip(), v))
    return out

def source_net_income(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    sh = live_sheet(wb, ("IS", "손익계산서"))
    if sh is None:
        return None
    ws = wb[sh]
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and re.sub(r"[\s.Ⅰ-Ⅹ0-9]", "", c.value) in ("당기순이익", "당기순손익",
                                                                                   "당기순이익(손실)", "당기순손실"):
                nums = [x.value for x in row if isinstance(x.value, (int, float)) and x.column > c.column]
                if nums:
                    return nums[0]
    return None

CASH = {111, 118}

ACCRUAL = {113, 115, 129, 130, 211, 212, 234, 122, 136, 137, 138, 139, 503, 604, 222, 230, 123, 124}

def journal_groups(S, period, to_std):
    ""
    d = S["dates"]
    end = {period: dt.datetime(*d["당기말"]) if d.get("당기말") else None,
           period - 1: dt.datetime(*d["전기말"]) if d.get("전기말") else None}
    sig = lambda e: (to_std(e["dcode"], e["dname"]) if e["dcode"] is not None else None,
                     to_std(e["ccode"], e["cname"]) if e["ccode"] is not None else None)
    prior_adj = set()
    out = OrderedDict([((period - 1, "거래"), []), ((period - 1, "결산보정"), []),
                       ((period, "전기 결산보정 취소"), []), ((period, "거래"), []), ((period, "결산보정"), [])])
    for e in S["entries"]:
        e["기수"] = period if e["cur"] else period - 1
        dc, cc = sig(e)
        amt = e["damt"] if e["damt"] is not None else e["camt"]
        codes = {c for c in (dc, cc) if c is not None}
        adj = not (codes & CASH) and bool(codes & ACCRUAL) and (not e["dated"] or e["date"] == end.get(e["기수"]))
        if e["cur"] and ((dc, cc, -amt) in prior_adj or (cc, dc, amt) in prior_adj or
                         (not prior_adj and adj is False and amt is not None and amt < 0 and not (codes & CASH))):
            e["구분"] = "전기 결산보정 취소"
        elif adj:
            e["구분"] = "결산보정"
            if not e["cur"]:
                prior_adj.add((dc, cc, amt))
        else:
            e["구분"] = "거래"
        out[(e["기수"], e["구분"])].append(e)
    return out

def convert(src, out, spc):
    std, name2, compmap = load_chart()
    S = read_source(as_xlsx(src))
    period = int(S["period"]) if isinstance(S["period"], (int, float)) else 1
    def to_std(code, name):
        s = compmap.get((nm(spc), code)) or name2.get(nm(name))
        if s is None:
            raise KeyError(f"표준코드 매핑 없음: {code} {name}")
        return s
    open_bal, close_bal, map_log = {}, {}, {}
    for a in S["accts"]:
        s = to_std(a["code"], a["name"])
        map_log[a["code"]] = s
        open_bal[s] = open_bal.get(s, 0) + a["open"]
        close_bal[s] = close_bal.get(s, 0) + a["close"]
        if a["closing"]:
            S.setdefault("closing_std", set()).add(s)
    shutil.copy2(TEMPLATE, out)
    wb = openpyxl.load_workbook(out)

    def hdr(ws, *labels, rows=12):
        for r in range(1, rows + 1):
            vals = [nm(ws.cell(r, c).value) for c in range(1, 30)]
            if all(l in vals for l in labels):
                return r, vals
        raise ValueError(f"표준양식 {ws.title}: 머리글 {labels} 없음")
    g = wb["일반사항"]
    for r in range(1, 20):
        lab = nm(g.cell(r, 1).value)
        if lab == "당기기수":
            g.cell(r, 2, period)
        if lab in S["dates"]:
            for k, v in enumerate(S["dates"][lab]):
                g.cell(r, 2 + k, v)
        if nm(g.cell(r, 5).value) == "회사명":
            g.cell(r + 1, 5, S["company"] or spc)
    tb = wb[ledger_sheet_name(wb)]
    hr, h = hdr(tb, "코드", "기초잔액")
    c_code, c_open = h.index("코드") + 1, h.index("기초잔액") + 1
    kc = wb["계정코드"]
    khr, kh = hdr(kc, "계정과목", "코드번호")
    k_code = kh.index("코드번호") + 1
    codes = [kc.cell(r, k_code).value for r in range(khr + 2, khr + 2 + len(std))]
    row_of = {int(c): hr + 1 + i for i, c in enumerate(codes)}
    for s, v in open_bal.items():
        big = std[s]["big"]
        tb.cell(row_of[s], c_open, v if std_normal(s, big) == "차" else -v)

    S["prior_file"], S["prior_mismatch"] = None, []
    pa = find_prior_A(src, spc, S["dates"].get("전기말"))
    if pa and os.path.abspath(pa) != os.path.abspath(src):
        try:
            P = read_source(as_xlsx(pa))
            po, pd_, pc, pcl = {}, {}, {}, {}
            for a in P["accts"]:
                s2 = compmap.get((nm(spc), a["code"])) or name2.get(nm(a["name"]))
                if s2 is None:
                    continue
                po[s2] = po.get(s2, 0) + a["open"]
                pd_[s2] = pd_.get(s2, 0) + a["dr"]
                pc[s2] = pc.get(s2, 0) + a["cr"]
                pcl[s2] = pcl.get(s2, 0) + a["close"]
            c_po, c_pd, c_pc = (h.index(k) + 1 for k in ("전기초잔액", "전기차변", "전기대변"))
            for s2 in set(po) | set(pd_):
                if s2 in row_of:
                    tb.cell(row_of[s2], c_po, po.get(s2, 0) if std_normal(s2, std[s2]["big"]) == "차" else -po.get(s2, 0))
                    tb.cell(row_of[s2], c_pd, pd_.get(s2, 0))
                    tb.cell(row_of[s2], c_pc, pc.get(s2, 0))

            for s2 in set(pcl) | set(open_bal):
                if std[s2]["big"] in ("자산", "부채", "자본") and s2 != 421 and abs(pcl.get(s2, 0) - open_bal.get(s2, 0)) >= 0.5:
                    S["prior_mismatch"].append(f"{s2} {std[s2]['name']}: 직전 기말 {pcl.get(s2, 0):,.0f} / 이번 기초 {open_bal.get(s2, 0):,.0f}")
            S["prior_file"] = pa
        except Exception as e:
            S["prior_mismatch"].append(f"직전 기수 A 읽기 실패: {e!r}"[:120])

    c_prev = h.index("전기금액") + 1

    prev_amt, prev_ni = source_prior_is(as_xlsx(src)) if period > 1 else ({}, None)
    prev_std = {}
    for code, v in prev_amt.items():
        a = next((x for x in S["accts"] if x["code"] == code), None)
        if a:
            s2 = to_std(code, a["name"])
            prev_std[s2] = prev_std.get(s2, 0) + v
    for s2, v in prev_std.items():
        tb.cell(row_of[s2], c_prev, v)
    S["prev_ni"] = prev_ni

    q3 = source_is_3m(as_xlsx(src))
    if q3:
        q3w = wb["IS_3개월"] if "IS_3개월" in wb.sheetnames else wb.create_sheet("IS_3개월")
        for j, h_ in enumerate(("코드", "과목", "직전 분기 누적", "3 개 월"), 1):
            q3w.cell(1, j, h_)
        for i, (lab, code, q, m) in enumerate(q3, 2):
            a = next((x for x in S["accts"] if x["code"] == code), None) if code else None
            q3w.cell(i, 1, to_std(code, a["name"]) if a else None)
            q3w.cell(i, 2, (a["name"] if a else lab))
            q3w.cell(i, 3, q)
            q3w.cell(i, 4, m)
        S["is_3m"] = len(q3)
    jw = wb["분개"]
    jr, jh = hdr(jw, "기수", "날짜")
    jc = {k: [i + 1 for i, v in enumerate(jh) if v == k] for k in ("기수", "날짜", "계정과목", "금액", "내역", "구분")}
    groups = journal_groups(S, period, to_std)
    S["journal_groups"] = {k: len(v) for k, v in groups.items()}
    rows_out, r = [], jr + 1
    for (gi, label), es in groups.items():
        if not es:
            continue
        for c in range(2, 12):
            jw.cell(r, c).value = None
        jw.merge_cells(start_row=r, start_column=2, end_row=r, end_column=11)
        jw.cell(r, 2, f"■ 제{gi}기  {label}  ({len(es)}건)").font = Font(name="맑은 고딕", size=10, bold=True, color="FF2E3192")
        r += 1
        for e in es:
            rows_out.append((r, e))
            r += 1
        r += 1
    for r, e in rows_out:
        jw.cell(r, jc["기수"][0], e["기수"])
        jw.cell(r, jc["구분"][0], e["구분"])
        jw.cell(r, jc["날짜"][0], e["date"])
        if e["dcode"] is not None:
            jw.cell(r, jc["계정과목"][0], std[to_std(e["dcode"], e["dname"])]["name"])
            jw.cell(r, jc["금액"][0], e["damt"])
        if e["ccode"] is not None:
            jw.cell(r, jc["계정과목"][1], std[to_std(e["ccode"], e["cname"])]["name"])
            jw.cell(r, jc["금액"][1], e["camt"])
        else:
            jw.cell(r, jc["금액"][1], None)
        jw.cell(r, jc["내역"][0], e["memo"])

    pe = S["dates"].get("당기말")
    ET = source_equity_tax(as_xlsx(src), dt.date(*pe) if pe else None)
    S["equity_tax"] = ET
    z = wb["자변"]
    zr, zh = hdr(z, "자본금", "이익잉여금")
    if ET["equity_open"] is not None:
        for k in ("자본금", "자본잉여금", "자본조정", "기타포괄손익누계액", "이익잉여금"):
            if k in zh:
                z.cell(zr + 1, zh.index(k) + 1, ET["equity_open"].get(k, 0) or 0)
    t = wb["세무조정"]
    tl = {TAX_KEY(t.cell(r, 1).value): r for r in range(1, t.max_row + 1) if t.cell(r, 1).value}
    for key, label in (("add", "익금산입손금불산입"), ("sub", "손금산입익금불산입")):
        r0 = tl[label] + 2
        for i, (name, amt, disp) in enumerate(ET[key][:5]):
            t.cell(r0 + i, 1, name); t.cell(r0 + i, 2, amt); t.cell(r0 + i, 4, disp)
        if len(ET[key]) > 5:
            ET["warn"].append(f"세무조정 {label} 항목 {len(ET[key])}개 중 5개만 기입 - 표준양식 행 추가 필요")
    if ET["deduct"]:
        t.cell(tl["소득공제"], 3, ET["deduct"])
    r0 = tl["2세무상이월결손금"] + 2
    for i, (a, b, inc, used, cur) in enumerate(ET["nol"][:20]):
        for c, v in enumerate((a, b, inc, used, cur), 1):
            t.cell(r0 + i, c, v)

    CFS = source_cf(as_xlsx(src))
    if period <= 1:
        CFS["prev"], CFS["prev_open"] = [], None
    S["cf"] = CFS
    cf = wb["CF"]
    lines = {}
    for r in range(10, cf.max_row + 1):
        lab = cf.cell(r, 4).value
        if isinstance(lab, str) and isinstance(cf.cell(r, 3).value, str) and cf.cell(r, 3).value.endswith("."):
            lines.setdefault(r, lab)
    blocks = {}
    sec = d = None
    for r in range(10, cf.max_row + 1):
        a = cf.cell(r, 1).value
        if isinstance(a, str) and a.startswith(("Ⅰ", "Ⅱ", "Ⅲ")):
            sec = "영업" if "영업" in a else "투자" if "투자" in a else "재무"
        if isinstance(a, str) and a.startswith(("Ⅳ", "Ⅴ", "Ⅵ")):
            sec = None
            if a.startswith("Ⅴ") and CFS["prev_open"] is not None:
                cf.cell(r, 9, CFS["prev_open"])
        c3 = cf.cell(r, 3).value
        if isinstance(c3, str) and "유입액" in c3:
            d = "유입"
        elif isinstance(c3, str) and "유출액" in c3:
            d = "유출"
        if r in lines and sec:
            blocks[r] = (sec, d)
    acc = {}
    for sec_, d_, lab, v in CFS["prev"]:
        cand = [r for r, (s2, d2) in blocks.items() if s2 == sec_ and d2 == d_]
        hit = next((r for r in cand if CF_KEY(lines[r]) == CF_KEY(lab)), None)
        if hit is None and os.environ.get("SPC_CF_PREV_SIM", "1") != "0":

            import difflib
            def _suf(x, y):
                n_ = 0
                while n_ < min(len(x), len(y)) and x[-1 - n_] == y[-1 - n_]:
                    n_ += 1
                return n_
            kl_ = CF_KEY(lab)
            sl_ = {r: _suf(kl_, CF_KEY(lines[r])) for r in cand if lines[r] != "기타"}
            top_ = max(sl_.values(), default=0)
            sc_ = sorted(((difflib.SequenceMatcher(None, kl_, CF_KEY(lines[r])).ratio(), r) for r in sl_ if top_ >= 2 and sl_[r] == top_), reverse=True)
            if sc_ and sc_[0][0] >= 0.6 and (len(sc_) == 1 or sc_[0][0] - sc_[1][0] >= 0.05):
                hit = sc_[0][1]
        if hit is None:
            hit = next((r for r in cand if CF_KEY(lab) in CF_KEY(lines[r]) or CF_KEY(lines[r]) in CF_KEY(lab)), None)
        if hit is None:
            hit = next(r for r in cand if lines[r] == "기타")
            ET["warn"].append(f"현금흐름표 전기 '{lab}'({sec_} {d_} {v:,.0f}) → 표준 과목에 없어 '기타'로 이관")
        acc[hit] = acc.get(hit, 0) + v
    for r, v in acc.items():
        cf.cell(r, 8, v)

    S["dsd_file"], S["dsd_fill"] = None, {}
    dsd = find_same_dsd(src, spc, S["dates"].get("당기말"))
    if dsd:
        S["dsd_file"] = dsd
        try:
            NR = note_rows(dsd)
        except Exception as e:
            NR = {}
            ET["warn"].append(f"DSD 주석 읽기 실패: {e!r}"[:120])
        nt = wb["주석"]
        LAYOUT = {"자산명세": ("4.유동화자산의내역", ["구분", "차주명", "양수일", "만기일", "이자율", "액면금액", "장부금액"], 8),
                  "부채명세": ("7.유동화부채의내역(당기말)", ["구분", "발행일", "만기일", "이자율", "액면금액", "비고"], 60),
                  "차입명세": ("9.차입금의내역", ["차입처", "이자율", "만기일", "당기말", "전기말"], 5),
                  "파생명세": ("10.파생상품계약내역", ["계약처", "계약일", "효력발생일", "만기일", "명목금액", "계약내역"], 3),
                  "자본명세": ("12.자본금", ["주주명", "주식수", "자본금", "지분율"], 5)}
        title_row = {re.sub(r"\s", "", str(nt.cell(r, 2).value)): r for r in range(1, nt.max_row + 1)
                     if isinstance(nt.cell(r, 2).value, str)}
        for kind, (tkey, cols, cap) in LAYOUT.items():
            recs = NR.get(kind) or []
            r0 = title_row.get(tkey)
            if not recs or not r0:
                continue
            for i, rec in enumerate(recs[:cap]):
                for j, k in enumerate(cols):
                    v = rec.get(k)
                    if v not in (None, ""):
                        nt.cell(r0 + 3 + i, 2 + j, v)
            S["dsd_fill"][kind] = len(recs)
            if len(recs) > cap:
                ET["warn"].append(f"주석 {kind} {len(recs)}행 중 {cap}행만 기입 - 표준양식 행 추가 필요")
    r0 = tl["3유보금액"] + 2
    for i, (a, b, up, dn) in enumerate(ET["yubo"][:6]):
        for c, v in enumerate((a, b, up, dn), 1):
            t.cell(r0 + i, c, v)
    wb.save(out)
    return S, open_bal, close_bal, map_log

def tidy(wb):
    ""
    zero = lambda v: not isinstance(v, (int, float)) or abs(v) < 0.5
    for sh in ("BS", "IS"):
        ws = wb.Worksheets(sh)
        n = 0
        for r in range(11, 300):
            a, b = ws.Cells(r, 1).Value, ws.Cells(r, 2).Value
            if isinstance(b, str) and b.strip():
                n = 0
            if isinstance(a, (int, float)):
                if zero(ws.Cells(r, 5).Value) and zero(ws.Cells(r, 7).Value):
                    ws.Rows(r).Hidden = True
                else:
                    n += 1
                    ws.Cells(r, 2).Value = n
    GANA = ["가.", "나.", "다.", "라.", "마.", "바.", "사.", "아.", "자.", "차.", "카.", "타.", "파.", "하."]
    cf = wb.Worksheets("CF")
    n = 0
    for r in range(10, 200):
        c2, c3 = cf.Cells(r, 2).Value, cf.Cells(r, 3).Value
        if isinstance(c2, str) and c2.strip() in ("1.", "2."):
            n = 0
        if isinstance(c3, str) and c3.strip().endswith(".") and len(c3.strip()) <= 3:
            if zero(cf.Cells(r, 6).Value) and zero(cf.Cells(r, 8).Value):
                cf.Rows(r).Hidden = True
            else:
                cf.Cells(r, 3).Value = GANA[n] if n < len(GANA) else ""
                n += 1
    nt = wb.Worksheets("주석")
    INPUT_COLOR = 0xCC + 0xEF * 256 + 0xFC * 65536
    for r in range(5, 500):
        if isinstance(nt.Cells(r, 1).Value, (int, float)) and all(zero(nt.Cells(r, c).Value) for c in (3, 4, 5, 6)):
            nt.Rows(r).Hidden = True
        elif (nt.Cells(r, 2).Interior.Color == INPUT_COLOR and nt.Cells(r, 2).MergeCells is False
              and all(nt.Cells(r, c).Value in (None, "") for c in range(2, 10))):
            nt.Rows(r).Hidden = True
    wk = wb.Worksheets("CF_작업용")
    r = 4
    while isinstance(wk.Cells(r, 1).Value, (int, float)):
        if all(zero(wk.Cells(r, c).Value) for c in (7, 8, 9)):
            wk.Rows(r).Hidden = True
        r += 1
    tb = wb.Worksheets("정산표")
    r = 5
    while tb.Cells(r, 2).Value not in (None, ""):
        if all(zero(tb.Cells(r, c).Value) for c in (3, 4, 5, 6, 11)):
            tb.Rows(r).Hidden = True
        r += 1
    tb.Columns("H:P").Group()
    tb.Outline.ShowLevels(0, 1)
    hj = wb.Worksheets("합잔")
    r = 8
    while hj.Cells(r, 1).Value not in (None, ""):
        if all(zero(hj.Cells(r, c).Value) for c in (2, 3, 5, 6)):
            hj.Rows(r).Hidden = True
        r += 1

def recalc_and_read(out, std_codes):
    import xlcalc
    if xlcalc.backend() != "excel":
        import recalc_read
        return recalc_read.A(out, std_codes)
    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = __import__("xlcalc").excel_app()
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(out, UpdateLinks=0)
        xl.CalculateFullRebuild()
        tidy(wb)
        xlcalc.safe_save(wb, out)
        def find(ws, *labels):
            for r in range(1, 15):
                vals = [nm(ws.Cells(r, c).Value) for c in range(1, 15)]
                if all(l in vals for l in labels):
                    return r, vals
            raise ValueError(f"표준양식 {ws.Name}: 머리글 {labels} 없음")
        tb = wb.Worksheets("정산표")
        r0, h = find(tb, "코드", "기말(차+)")
        cc, cj = h.index("코드") + 1, h.index("기말(차+)") + 1
        close = {int(tb.Cells(r, cc).Value): tb.Cells(r, cj).Value for r in range(r0 + 1, r0 + 1 + len(std_codes))}
        chk = wb.Worksheets("검증")
        r0, h = find(chk, "항목", "결과")
        ci, cd, cr = h.index("항목") + 1, h.index("차이") + 1, h.index("결과") + 1
        checks, overall, r = [], None, r0 + 1
        while chk.Cells(r, ci).Value:
            if nm(chk.Cells(r, ci).Value) == "종합":
                overall = chk.Cells(r, cr).Value
                break
            checks.append((chk.Cells(r, ci).Value, chk.Cells(r, cd).Value, chk.Cells(r, cr).Value))
            r += 1
        isw = wb.Worksheets("IS")
        ni = ni_prev = None
        for r in range(1, 120):
            for c in range(1, 6):
                if nm(isw.Cells(r, c).Value) == "당기순손익":
                    nums = [isw.Cells(r, x).Value for x in range(c + 1, 10)
                            if isinstance(isw.Cells(r, x).Value, (int, float))]
                    ni, ni_prev = (nums + [None, None])[:2]
        cfw = wb.Worksheets("CF")
        cf_sec = {}
        for r in range(10, 200):
            a = cfw.Cells(r, 1).Value
            if isinstance(a, str) and a.startswith(("Ⅰ", "Ⅱ", "Ⅲ")):
                cf_sec["영업" if "영업" in a else "투자" if "투자" in a else "재무"] = cfw.Cells(r, 7).Value
        tx = wb.Worksheets("세무조정")
        tax = {"cf": cf_sec, "note_gap": []}
        nt = wb.Worksheets("주석")
        for r in range(1, 400):
            for c in range(5, 12):
                v = nt.Cells(r, c).Value
                if isinstance(v, str) and ("재무상태표와 차이" in v or "비고가 상환이 아닌" in v):
                    tax["note_gap"].append(f"{nt.Cells(r - 1, 2).Value or ''} {v.replace('← ', '')}".strip())
        for r in range(1, 60):
            k = TAX_KEY(tx.Cells(r, 1).Value)
            if k in ("각사업연도소득금액", "과세표준"):
                tax["소득" if k.startswith("각") else "과표"] = tx.Cells(r, 3).Value
        wb.Close(False)
    finally:
        __import__("xlcalc").excel_done(xl)
        pythoncom.CoUninitialize()
    return close, checks, overall, ni, ni_prev, tax

def verify(src, out, spc):
    S, open_bal, close_bal, map_log = convert(src, out, spc)
    std, _, _ = load_chart()
    close, checks, overall, ni, ni_prev, tax = recalc_and_read(out, std)

    expect = dict(close_bal)
    for s in S.get("closing_std", ()):
        expect[s] = expect[s] + (ni or 0)
    diffs = {s: (v, close.get(s)) for s, v in expect.items() if abs((close.get(s) or 0) - v) > 0.5}
    if S.get("closing_std"):
        print(f"  ※ 원본 결산 반영 행(기말에 당기순이익 포함): 표준코드 {sorted(S['closing_std'])} - 순이익만큼 보정 대조")
    src_ni = source_net_income(as_xlsx(src))
    tb_ni = -sum(v for s, v in close_bal.items() if std[s]["big"] in ("수익", "비용"))
    print(f"원본: {os.path.basename(src)}")
    print(f"  계정 {len(S['accts'])}개 → 표준코드 {len(close_bal)}개 | 분개 {len(S['entries'])}행 "
          f"{ {f'{k[0]}기 {k[1]}': v for k, v in S.get('journal_groups', {}).items() if v} } "
          f"(원본 분개 {S['journal_range'][0]}~{S['journal_range'][1]}행)")
    print(f"  [1] 계정별 기말잔액 대조: 차이 {len(diffs)}건" + (f" {diffs}" if diffs else ""))
    for k, v, res in checks:
        print(f"  [2] {k}: {res} ({v:,.0f})" if isinstance(v, (int, float)) else f"  [2] {k}: {res}")
    print(f"  [2] 검증 시트 종합: {overall}")
    ok_ni = ni is not None and abs(tb_ni - ni) < 0.5
    print(f"  [3] 당기순이익 원본 정산표 {tb_ni:,.0f} / 표준 {ni or 0:,.0f} → {'일치' if ok_ni else '불일치'}")
    warn = []
    ET = S.get("equity_tax") or {}
    for key, label in (("소득", "각사업연도소득금액"), ("과표", "과세표준")):
        sv = (ET.get("src") or {}).get(key)
        if sv is not None and key == "과표":
            sv = max(sv, 0)
        if sv is not None:
            ok = abs((tax.get(key) or 0) - sv) < 0.5
            print(f"  [5] {label} 원본 {sv:,.0f} / 표준 {tax.get(key) or 0:,.0f} → {'일치' if ok else '불일치'}")
            if not ok:
                warn.append(f"세무조정 {label} 원본과 다름 - 원본 세무조정 확인")
    for sec_, v in (S.get("cf") or {}).get("cur_sec", {}).items():
        sv = (tax.get("cf") or {}).get(sec_) or 0
        ok = abs(sv - v) < 0.5
        print(f"  [6] 당기 {sec_}활동 순현금흐름 원본 {v:,.0f} / 표준 {sv:,.0f} → {'일치' if ok else '불일치(분류 차이)'}")
        if not ok:
            warn.append(f"현금흐름표 {sec_}활동 분류가 원본과 다름 - CF_작업용 분류표 확인")
    print(f"  [7] 직전 기수 A: {os.path.basename(S['prior_file']) if S.get('prior_file') else '없음(간접법·증감 전기 열 비어 있음)'}"
          + (f" - 기말/기초 불일치 {len(S['prior_mismatch'])}건" if S.get("prior_mismatch") else ""))
    print(f"  [8] 같은 기간 DSD: {os.path.basename(S['dsd_file']) if S.get('dsd_file') else '없음'}"
          + (f" - 주석 명세 {S['dsd_fill']}" if S.get("dsd_fill") else ""))
    for w in S.get("prior_mismatch", [])[:3]:
        warn.append("직전 기수 연결: " + w)
    for w in tax.get("note_gap", []):
        warn.append("주석 명세 대사: " + w)
    warn += ET.get("warn", [])
    if S.get("prev_ni") is not None:
        ok_prev = abs((ni_prev or 0) - S["prev_ni"]) < 0.5
        print(f"  [4] 전기 당기순이익 원본 IS {S['prev_ni']:,.0f} / 표준 {ni_prev or 0:,.0f} → {'일치' if ok_prev else '불일치'}")
        if not ok_prev:
            warn.append("전기 손익계산서 금액이 원본과 다름 - 원본 IS 전기 열 확인")
    if src_ni is not None and abs(src_ni - tb_ni) >= 0.5:
        warn.append(f"원본 IS 당기순이익 {src_ni:,.0f} ≠ 원본 정산표 {tb_ni:,.0f} - 원본 IS 수식 확인 필요")
    for f in S.get("fixes", []):
        warn.append("방향 정정: " + f)
    for w in warn:
        print("  [!] " + w)
    passed = not diffs and overall == "OK" and ok_ni
    print("  결론:", "무손실 변환 통과" if passed else "불일치 - 확인 필요")
    return passed

if __name__ == "__main__":
    a = sys.argv[1:]
    spc = a[a.index("--spc") + 1] if "--spc" in a else os.path.basename(os.path.dirname(os.path.dirname(os.path.dirname(a[0]))))
    sys.exit(0 if verify(os.path.abspath(a[0]), os.path.abspath(a[1]), spc) else 1)
