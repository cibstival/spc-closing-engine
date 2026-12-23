
""
import os, re, glob, datetime as dt

def _open(f):
    ""
    import convert_A as _ca
    return _ca.as_xlsx(f)

def _norm(x):
    return re.sub(r"\s", "", str(x or ""))

def _find(spc_dir, upto):
    import 판단, inputs
    best = None
    for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*.xls*"), recursive=True):
        if os.path.basename(f).startswith("~$") or not re.search(r"회사\s*제시|회계자료", f):
            continue
        sh = [s for s in 판단.sheets(f) if "차입금" in _norm(s)]
        if not sh:
            continue
        per, _ = inputs.period_of(f, spc_dir)
        if per and upto and per > dt.date(upto.year, upto.month, 1):
            continue
        k = (per or dt.date(1900, 1, 1), inputs.fmtime(f))
        if best is None or k > best[0]:
            best = (k, f, sh)
    return (best[1], best[2]) if best else (None, [])

def loans(spc_dir, upto):
    f, sheets = _find(spc_dir, upto)
    if not f:
        return None, None
    import openpyxl
    wb = openpyxl.load_workbook(_open(f), data_only=True)
    best = []
    for s in sheets:
        ws = wb[s]
        out, C, tranche = [], None, None
        for r in range(1, min(ws.max_row, 300) + 1):
            vs = [_norm(ws.cell(r, c).value) for c in range(1, 16)]
            if "대주" in vs and "잔액" in vs and any("실행일" in v for v in vs):
                col = lambda pat: next((c + 1 for c, v in enumerate(vs) if re.search(pat, v)), None)
                C = {"구분": col(r"^구분$"), "대주": col(r"^대주$"), "실행일": col(r"실행일"), "만기": col(r"상환예정일|만기"),
                     "금액": col(r"대출금액"), "잔액": col(r"^잔액$"), "이자율": col(r"이자율|금리")}
                continue
            if not C:
                continue
            who = ws.cell(r, C["대주"]).value
            if not who or "합계" in _norm(who) or not isinstance(ws.cell(r, C["실행일"]).value, dt.datetime):
                continue
            g = ws.cell(r, C["구분"]).value if C["구분"] else None
            tranche = g or tranche
            bal = ws.cell(r, C["잔액"]).value
            out.append({"구분": tranche, "대주": str(who).strip(), "실행일": ws.cell(r, C["실행일"]).value,
                        "만기": ws.cell(r, C["만기"]).value if C["만기"] else None,
                        "이자율": ws.cell(r, C["이자율"]).value if C["이자율"] else None,
                        "잔액": bal if isinstance(bal, (int, float)) else ws.cell(r, C["금액"]).value})
        if len(out) > len(best):
            best = out
    return (best, os.path.basename(f)) if best else (None, None)
