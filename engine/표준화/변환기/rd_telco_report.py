
""
import os, re, glob, datetime as dt

def _n(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

def read(spc_dir, cutoff):
    import openpyxl
    import inputs as _inp
    no = re.search(r"제\s*(\d+)\s*차", os.path.basename(os.path.normpath(spc_dir)))
    if not no:
        return None
    fs = [f for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*월보*.xls*"), recursive=True)
          if not os.path.basename(f).startswith("~$") and not _inp.EXCLUDE.search(_inp.rel(f, spc_dir))]
    for f in sorted(fs, key=os.path.getmtime, reverse=True):
        try:
            wb = openpyxl.load_workbook(f, data_only=True, read_only=True)
            t = next((n for n in wb.sheetnames if re.fullmatch(rf"\s*제?\s*{no[1]}\s*차\s*", n)), None)
            rows = [list(r) for r in wb[t].iter_rows(values_only=True)] if t else []
            wb.close()
        except Exception:
            continue
        nz = lambda v: re.sub(r"\s", "", str(v if v is not None else ""))
        out = {"월별": {}, "일별": [], "파일": f}
        for i, r in enumerate(rows):
            if nz(r[0]) == "조회월" and "최초" not in out and i + 1 < len(rows):
                H, v = [nz(x) for x in r], rows[i + 1]
                y = re.search(r"(20\d\d)\D+(\d{1,2})", str(v[0]))
                if not y or (int(y[1]), int(y[2])) != (cutoff.year, cutoff.month):
                    break
                out["최초"], out["기말"] = _n(v[H.index("최초잔액")]), _n(v[H.index("기말잔액")])
            if nz(r[0]) == "회수일" and "최초" in out:
                H = [nz(x) for x in r]
                c = lambda w: next((j for j, h in enumerate(H) if h.startswith(w)), None)
                pc = [c(w) for w in ("원금회수액", "보증보험", "환매", "기타")]
                ic = [c(w) for w in ("수수료회수액", "연체가산금")]
                for q in rows[i + 1:]:
                    s = lambda cs: sum(_n(q[j]) or 0 for j in cs if j is not None)
                    if isinstance(q[0], dt.datetime):
                        out["일별"].append((q[0], s(pc), s(ic)))
                    elif re.fullmatch(r"20\d\d-\d\d-\d\d", str(q[0] or "")):
                        out["일별"].append((dt.datetime.fromisoformat(q[0]), s(pc), s(ic)))
                    elif re.fullmatch(r"20\d\d-\d\d", str(q[0] or "")):
                        out["월별"][(int(q[0][:4]), int(q[0][5:]))] = (s(pc), s(ic))
                    else:
                        break
        if out.get("최초") and out["월별"]:
            if abs(out["최초"] - out["기말"] - sum(p for p, _ in out["월별"].values())) < 1:
                return out
    return None

def unsettled(rep, total):
    ""
    p = i = 0.0
    left = total
    for _, a, b in sorted(rep["일별"], reverse=True):
        if left <= 0:
            break
        k = min(1.0, left / (a + b)) if a + b > 0 else 0
        p, i, left = p + a * k, i + b * k, left - (a + b) * k
    return (round(p), total - round(p)) if left < 1 else None
