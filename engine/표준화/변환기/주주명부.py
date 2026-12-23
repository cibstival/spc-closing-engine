
""
import os, re, glob, datetime as dt

def _open(f):
    ""
    import convert_A as _ca
    return _ca.as_xlsx(f)

def _norm(x):
    return re.sub(r"\s", "", str(x or ""))

def _find(spc_dir, upto):
    ""
    import 판단, inputs
    best = None
    for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*.xls*"), recursive=True):
        b = os.path.basename(f)
        if b.startswith("~$") or not re.search(r"회사\s*제시|회계자료", f):
            continue
        sh = 판단.sheets(f)
        if not any(_norm(s) in ("자본", "자본금현황", "자본금") for s in sh):
            continue
        per, _ = inputs.period_of(f, spc_dir)
        if per and upto and per > dt.date(upto.year, upto.month, 1):
            continue
        k = (per or dt.date(1900, 1, 1), inputs.fmtime(f))
        if best is None or k > best[0]:
            best = (k, f, next(s for s in sh if _norm(s) in ("자본", "자본금현황", "자본금")))
    return (best[1], best[2]) if best else (None, None)

def ledger(spc_dir, upto):
    f, sheet = _find(spc_dir, upto)
    if not f:
        return None, None
    import openpyxl
    try:
        ws = openpyxl.load_workbook(_open(f), data_only=True)[sheet]
    except Exception:
        return None, None
    hr = cols = None
    for r in range(1, 15):
        vs = [_norm(ws.cell(r, c).value) for c in range(1, 15)]
        if "주주" in vs and any("원인" in v for v in vs):
            hr = r
            cols = {k: next((c + 1 for c, v in enumerate(vs) if k in v), None) for k in ("납입일", "기준일", "원인", "주주")}
            sub = [_norm(ws.cell(r + 1, c).value) for c in range(1, 15)]
            cols["종류"] = next((c + 1 for c, v in enumerate(sub) if v == "종류"), None)
            cols["수량"] = next((c + 1 for c, v in enumerate(sub) if v == "수량"), None)
            break
    if not hr or not cols.get("수량") or not cols.get("주주"):
        return None, None
    out = {}
    upto_d = dt.datetime(upto.year, upto.month, upto.day) if upto else None
    for r in range(hr + 2, ws.max_row + 1):
        who, kind, n = ws.cell(r, cols["주주"]).value, ws.cell(r, cols["종류"]).value if cols["종류"] else "", ws.cell(r, cols["수량"]).value
        when = ws.cell(r, cols["기준일"] or cols["납입일"]).value
        why = str(ws.cell(r, cols["원인"]).value or "")
        if not isinstance(n, (int, float)) or not who or not isinstance(when, dt.datetime):
            continue
        if upto_d and when > upto_d:
            continue
        sign = -1 if re.search(r"감자|소각|상환", why) else 1
        k = "보통" if "보통" in str(kind) else "우선"
        out.setdefault(str(who).strip(), {"보통": 0, "우선": 0})[k] += sign * int(n)
    return {w: v for w, v in out.items() if v["보통"] or v["우선"]}, os.path.basename(f)

def flows(spc_dir, start, end):
    ""
    f, sheet = _find(spc_dir, end)
    if not f:
        return None, None
    import openpyxl
    ws = openpyxl.load_workbook(_open(f), data_only=True)[sheet]
    hr = None
    for r in range(1, 15):
        vs = [_norm(ws.cell(r, c).value) for c in range(1, 15)]
        if "주주" in vs and any("원인" in v for v in vs):
            hr = r
            C = {k: next((c + 1 for c, v in enumerate(vs) if k in v), None) for k in ("납입일", "기준일", "원인", "주주")}
            sub = [_norm(ws.cell(r + 1, c).value) for c in range(1, 15)]
            C["수량"] = next((c + 1 for c, v in enumerate(sub) if v == "수량"), None)
            C["발행가액"] = next((c + 1 for c, v in enumerate(sub) if "발행가액" in v), None)
            C["액면"] = next((c + 1 for c, v in enumerate(sub) if "액면" in v), None)
            break
    if not hr or not C.get("수량"):
        return None, None
    s0 = dt.datetime(start.year, start.month, start.day)
    e0 = dt.datetime(end.year, end.month, end.day)
    out = {}
    for r in range(hr + 2, ws.max_row + 1):
        who, n = ws.cell(r, C["주주"]).value, ws.cell(r, C["수량"]).value
        when = ws.cell(r, C["기준일"] or C["납입일"]).value
        why = str(ws.cell(r, C["원인"]).value or "")
        if not who or not isinstance(n, (int, float)) or not isinstance(when, dt.datetime) or not (s0 < when <= e0):
            continue
        price = ws.cell(r, C["발행가액"]).value if C["발행가액"] else None
        par = ws.cell(r, C["액면"]).value if C["액면"] else None
        amt = n * (price if isinstance(price, (int, float)) else par if isinstance(par, (int, float)) else 0)
        k = "반환" if re.search(r"감자|소각|상환", why) else "납입"
        out.setdefault(str(who).strip(), {"납입": 0, "반환": 0})[k] += amt
    return out, os.path.basename(f)
