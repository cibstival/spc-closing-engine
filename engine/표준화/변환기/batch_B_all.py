
""
import os, sys, io, re, calendar, contextlib, traceback, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import inputs, convert_A, convert_B as cb, prior_dsd
from preview_inputs import spc_dirs

def main():
    a = sys.argv[1:]
    root, out = a[0], a[1]
    last = int(a[a.index("--last") + 1]) if "--last" in a else None
    only = [x for i, x in enumerate(a[2:], 2) if x != "--last" and (i == 0 or a[i - 1] != "--last")]
    os.makedirs(os.path.join(out, "A"), exist_ok=True)
    log = open(os.path.join(STD, "변환결과", "일괄B_전기간.txt"), "a", encoding="utf-8")
    for d in spc_dirs(root):
        rel = os.path.relpath(d, root)
        if only and not any(o in rel for o in only):
            continue
        spc = re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s", "", os.path.basename(d))
        pers = sorted(set(inputs.periods("A", d)) & set(inputs.periods("B", d)))
        if last:
            pers = pers[-last:]
        perm = inputs.permanent(d)[0]
        for p in pers:
            cut = dt.datetime(p.year, p.month, calendar.monthrange(p.year, p.month)[1])
            a_src = inputs.pick("A", d, cut)[0]
            if not a_src or inputs.a_has_codes(a_src) is False:
                continue
            if re.search(r"(^|[\\/])연결([\\/]|용)|연결용", inputs.rel(a_src, d)):
                continue
            a_std = os.path.join(out, "A", f"{spc}_A_표준({p:%y.%m}).xlsx")
            b_std = os.path.join(out, f"{spc}_B_표준({p:%y.%m}).xlsx")
            try:
                if not os.path.exists(a_std):
                    with contextlib.redirect_stdout(io.StringIO()):
                        ok = convert_A.verify(os.path.abspath(a_src), a_std, spc)
                    if not ok:
                        raise RuntimeError("표준 A 무손실 실패")
                prior_dsd.SEARCH_ROOTS = [d]
                cb._AUTHOR.clear()
                R = cb.convert(d, cut, a_std, b_std, spc, perm)
                res, checks = cb.recalc(b_std)
                diffs = {k: v[6] for k, v in res.items() if isinstance(v[6], (int, float)) and abs(v[6]) > 0.5}
                fam = next((m for m in R["memo"] if m.startswith("자금판 형식")), "작성자 B 표")[:40]
                line = f"{spc} ({p:%y.%m}) | {fam} | 차이 " + (", ".join(f"{k} {v:,.0f}" for k, v in diffs.items()) or "없음")
            except Exception as e:
                line = f"{spc} ({p:%y.%m}) | 오류 {str(e)[:150]} | {traceback.format_exc()[-250:]}"
            print(line, flush=True)
            log.write(line + "\n")
            log.flush()

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
