
""
import os, sys, io, re, glob, subprocess, contextlib, traceback
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)

def one(a, b_dir, out):
    import openpyxl, inputs, convert_D
    from batch_B import raw_dir, a_period, nm
    name = os.path.basename(a)
    spc = nm(name.split("_A_표준")[0])
    cut = a_period(a)
    rd = raw_dir(name)
    b = next((x for x in glob.glob(os.path.join(b_dir, f"*_B_표준({cut:%y.%m}).xlsx"))
              if nm(os.path.basename(x).split("_B_표준")[0]).startswith(spc[:4])
              and (spc.startswith(nm(os.path.basename(x).split("_B_표준")[0])) or
                   nm(os.path.basename(x).split("_B_표준")[0]).startswith(spc))), None)
    d_src = inputs.pick("D", rd, cut)[0] if rd else None
    d_out = os.path.join(out, f"{spc}_D_표준({cut:%y.%m}).xlsx")
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        R = convert_D.convert(a, d_out, spc, b, d_src, rd)
        checks, lead = convert_D.recalc(d_out)
    fail = [l.strip() for l in buf.getvalue().splitlines() if "실패" in l]
    bad = [f"{k}({v:,.0f})" if isinstance(v, (int, float)) else k for k, v, c in checks if c == "확인" and "종" not in k]
    wb = openpyxl.load_workbook(d_out, data_only=True)
    vs = wb["검증"]
    summ = [f"{vs.cell(r, 6).value.split(' ')[0]} {vs.cell(r, 7).value or 0:,.0f}({vs.cell(r, 8).value})"
            for r in range(6, 12) if vs.cell(r, 6).value and vs.cell(r, 8).value != "일치"]
    cash = "현금 시트 없음"
    if "B-1 현금" in wb.sheetnames:
        from collections import Counter
        c = Counter(r[1] for r in wb["B-1 현금"].iter_rows(values_only=True) if len(r) > 1)
        un = [f"{r[1]} {r[3] or r[7]} {r[5] or r[8]}" for r in wb["B-1 현금"].iter_rows(values_only=True)
              if len(r) > 8 and r[1] in ("A에만", "자금판에만", "부호 반대")]
        cash = "현금 " + "·".join(f"{k} {v}" for k, v in c.items() if k in ("일치", "합산 대사", "같은 날 상계", "일자 차이", "은행·세무",
                                                                       "부호 반대", "A에만", "자금판에만", "통장에만")) + (f" {un[:4]}" if un else "")
    res, diffs, um = convert_D.compare(R, lead)
    return (f"{spc} ({cut:%y.%m}) | B {'있음' if b else '없음'} | 작성자D {'있음' if d_src else '없음'} | 검증 " +
            ("OK" if not bad else "확인 " + ", ".join(bad)) + (f" | 모듈 실패 {fail}" if fail else "") +
            f" | 재계산 차이 {summ or '없음'} | {cash} | 시트 {len(wb.sheetnames)}" +
            (f" | 리드 불일치 {len(diffs)}" if diffs else ""))

def main():
    b_dir, out = sys.argv[1], sys.argv[2]
    only = sys.argv[3:]
    os.makedirs(out, exist_ok=True)
    log = os.path.join(STD, "변환결과", "일괄D_v2.txt")
    open(log, "w", encoding="utf-8").close()
    for a in sorted(glob.glob(os.path.join(STD, "변환결과", "*_A_표준(*).xlsx"))):
        if only and not any(o in os.path.basename(a) for o in only):
            continue
        p = subprocess.run([sys.executable, "-W", "ignore", __file__, "--one", a, b_dir, out], capture_output=True,
                           text=True, encoding="utf-8", errors="replace", env={**os.environ, "PYTHONIOENCODING": "utf-8"},
                           timeout=900)
        line = (p.stdout.strip().splitlines() or [""])[-1] if p.returncode == 0 else \
            f"{os.path.basename(a)} | 오류 {p.stderr.strip()[-300:]}"
        print(line, flush=True)
        open(log, "a", encoding="utf-8").write(line + "\n")

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    if sys.argv[1] == "--one":
        print(one(*sys.argv[2:5]))
    else:
        main()
