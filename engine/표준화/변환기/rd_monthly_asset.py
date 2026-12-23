
""
import os, re, glob, datetime as dt

def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None

def read(path):
    ""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None
    ws = wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(max_row=120, values_only=True)]
    wb.close()
    ym = None
    for r in rows[:3]:
        for v in r:
            n = _num(v)
            if n and 200001 <= n <= 209912:
                ym = (int(n) // 100, int(n) % 100)
    if not ym:
        m = re.search(r"(20\d\d)년\s*(\d{1,2})월", os.path.basename(path))
        ym = (int(m[1]), int(m[2])) if m else None
    out = {"월": ym, "파일": path}

    hi = next((i for i, r in enumerate(rows) if any(str(v or "").strip() == "전월말" for v in r)), None)
    if hi is not None:
        data = next((r for r in rows[hi + 1:hi + 6] if sum(1 for v in r if _num(v) is not None) >= 5), None)
        if data:
            nums = [_num(v) for v in data if _num(v) is not None]
            out["전월말"], out["당월말"] = nums[0], nums[-1]
            out["원금감소"] = nums[0] - nums[-1]

    hj = next((i for i, r in enumerate(rows) if any(str(v or "").strip() == "연체수수료" for v in r)), None)
    if hj is not None:
        col = next(j for j, v in enumerate(rows[hj]) if str(v or "").strip() == "연체수수료")
        tot = next((r for r in rows[hj + 1:] if any(str(v or "").strip() == "합계" for v in r[:col])), None)
        if tot and col < len(tot):
            out["연체수수료"] = _num(tot[col]) or 0.0
    return out if "당월말" in out else None

def months(spc_dir):
    ""
    best = {}
    import inputs as _inp
    for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*월보*.xls*"), recursive=True):
        if _inp.EXCLUDE.search(_inp.rel(f, spc_dir)):
            continue
        if os.path.basename(f).startswith("~$"):
            continue
        r = read(f)
        if not r or not r.get("월"):
            continue
        k = r["월"]
        if k not in best or __import__("inputs").fmtime(f) > __import__("inputs").fmtime(best[k]["파일"]):
            best[k] = r
    return best

def span(spc_dir, a, b):
    ""
    M = months(spc_dir)
    ks, y, m = [], a.year, a.month
    while (y, m) <= (b.year, b.month):
        ks.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    miss = [k for k in ks if k not in M]
    have = [M[k] for k in ks if k in M]
    if not have:
        return None
    return {"기초": M[ks[0]]["전월말"] if ks[0] in M else None, "기말": M[ks[-1]]["당월말"] if ks[-1] in M else None,
            "원금감소": sum(h["원금감소"] for h in have), "연체수수료": sum(h.get("연체수수료", 0) for h in have),
            "빠진달": miss}
