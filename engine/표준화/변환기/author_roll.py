
""
import os, re, glob, shutil, tempfile, datetime as dt

def _span(f):
    m = re.search(r"SUM\(\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)\)", f.upper())
    return int(m[2]) - int(m[1]) + 1 if m else 0

def prior_b(spc_dir, p_end):
    fs = []
    for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "B*결산보정*.xlsx"), recursive=True):
        m = re.search(r"\((20\d{2})\.(\d{2})\)", os.path.basename(f))
        if m and (int(m[1]), int(m[2])) == (p_end.year, p_end.month):
            fs.append(f)
    return max(fs, key=os.path.getmtime) if fs else None

def roll(spc_dir, p_end, cutoff, subst=None):
    import openpyxl, xlcalc
    src = prior_b(spc_dir, p_end)
    if not src or os.path.getsize(src) > 20e6:
        return None
    w = openpyxl.load_workbook(src)
    v = openpyxl.load_workbook(src, data_only=True)
    n = 0
    for s in w:
        for r in s.iter_rows(min_row=1, max_row=6, max_col=8):
            for c in r:
                if isinstance(c.value, dt.datetime) and c.value == p_end:
                    c.value = cutoff
                    n += 1
        if s.max_row <= 3000:
            for r in s.iter_rows(min_row=7, max_row=400, max_col=12):
                for c in r:
                    if isinstance(c.value, dt.datetime) and c.value == p_end and isinstance(s.cell(c.row - 1, c.column).value, dt.datetime) \
                            and not isinstance(s.cell(c.row + 1, c.column).value, dt.datetime):
                        c.value = cutoff
        if subst and s.max_row <= 3000:
            for r in s.iter_rows(max_row=700, max_col=40):
                for c in r:
                    if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and round(c.value) in subst and abs(c.value) >= 1e6:
                        c.value = subst[round(c.value)]
    if not n:
        return None
    td = tempfile.mkdtemp(prefix="spc_roll_")
    try:
        p = os.path.join(td, "b.xlsx")
        w.save(p)
        try:
            xlcalc.recalc_inplace(p)
        except RuntimeError:
            import subprocess
            o = os.path.join(td, "o")
            subprocess.run([xlcalc._soffice(), f"-env:UserInstallation=file://{td}/prof", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", o, p],
                           capture_output=True, timeout=170, check=True)
            p = os.path.join(o, "b.xlsx")
        nv = openpyxl.load_workbook(p, data_only=True)
        tab = {}
        for s in w:
            if s.max_row > 3000:
                continue
            for r in s.iter_rows(max_row=700, max_col=40):
                for c in r:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        a, b = v[s.title][c.coordinate].value, nv[s.title][c.coordinate].value
                        if isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a) >= 1000:
                            tab.setdefault(round(a), []).append((round(b), _span(c.value)))
    finally:
        shutil.rmtree(td, ignore_errors=True)

    def get(amount):
        h = [x for k in (round(amount) - 1, round(amount), round(amount) + 1) for x in tab.get(k, [])]
        mx = max((n_ for _, n_ in h), default=0)
        tot = {x for x, n_ in h if n_ and n_ == mx}
        al = {x for x, _ in h}
        return tot.pop() if len(tot) == 1 else al.pop() if len(al) == 1 else None
    return get
