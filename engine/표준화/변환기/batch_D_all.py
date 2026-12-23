
""
import os, sys, io, re, calendar, contextlib, traceback, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import inputs, convert_A, convert_D
from preview_inputs import spc_dirs

def main():
    root, out = sys.argv[1], sys.argv[2]
    only = sys.argv[3:]
    os.makedirs(out, exist_ok=True)
    log = open(os.path.join(STD, "변환결과", "일괄D_전기간.txt"), "a", encoding="utf-8")
    for d in spc_dirs(root):
        spc_rel = os.path.relpath(d, root)
        if only and not any(o in spc_rel for o in only):
            continue
        spc = re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s", "", os.path.basename(d))
        for p in sorted(set(inputs.periods("A", d)) & set(inputs.periods("D", d))):
            cut = dt.datetime(p.year, p.month, calendar.monthrange(p.year, p.month)[1])
            a_src, d_src = inputs.pick("A", d, cut)[0], inputs.pick("D", d, cut)[0]
            if not a_src or not d_src or inputs.a_has_codes(a_src) is False:
                continue
            a_std = os.path.join(out, f"{spc}_A_{p:%y.%m}.xlsx")
            d_std = os.path.join(out, f"{spc}_D_{p:%y.%m}.xlsx")
            try:
                if not os.path.exists(a_std):
                    buf = io.StringIO()
                    with contextlib.redirect_stdout(buf):
                        ok = convert_A.verify(os.path.abspath(a_src), a_std, spc)
                    if not ok:
                        line = f"{spc} ({p:%y.%m}) | 표준 A 무손실 실패 - D 건너뜀"
                        print(line, flush=True); log.write(line + "\n"); log.flush()
                        continue
                R = convert_D.convert(a_std, d_std, spc, None, d_src)
                checks, lead = convert_D.recalc(d_std)
                bad = [k for k, v, c in checks if c == "확인" and "종" not in k and "표준 B" not in k]
                res, diffs, um = convert_D.compare(R, lead)
                line = (f"{spc} ({p:%y.%m}) | 검증 {'OK' if not bad else '확인 ' + ', '.join(bad)} | 대조 " +
                        ", ".join(f"{k} {v}" for k, v in res.items() if v) +
                        (f" | 불일치 {[(c, round(a4), round(s4)) for c, a2, s2, a4, s4 in diffs][:5]}" if diffs else "") +
                        (f" | 매핑 안 됨 {um[:3]}" if um else "") + f" | 감사절차 {R['cells'][0]}→{R['cells'][1]}")
            except Exception as e:
                line = f"{spc} ({p:%y.%m}) | 오류 {str(e)[:120]} | {traceback.format_exc()[-300:]}"
            print(line, flush=True)
            log.write(line + "\n")
            log.flush()

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
