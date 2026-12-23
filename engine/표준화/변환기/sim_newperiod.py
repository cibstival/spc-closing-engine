
""
import os, sys, io, glob, calendar, contextlib, traceback, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import inputs, batch_B, convert_A, convert_B as cb, prior_dsd

def diffs(res):
    return {k: v[6] for k, v in res.items() if isinstance(v[6], (int, float)) and abs(v[6]) > 0.5}

def fmt(d):
    return ", ".join(f"{k} {v:,.0f}" for k, v in d.items()) or "차이 없음"

def main():
    out = sys.argv[1]
    only = sys.argv[2:]
    log = open(os.path.join(STD, "변환결과", "새기수시험.txt"), "a", encoding="utf-8")
    for a in sorted(glob.glob(os.path.join(STD, "변환결과", "*_A_표준(*).xlsx"))):
        name = os.path.basename(a)
        if only and not any(o in name for o in only):
            continue
        rd = batch_B.raw_dir(name)
        if not rd:
            continue
        cut = batch_B.a_period(a)
        spc = batch_B.nm(name.split("_A_표준")[0])
        want = dt.date(cut.year, cut.month, 1)
        prevs = [p for p in inputs.periods("A", rd) if p < want]
        prev = None
        for p in reversed(prevs):
            pc = dt.datetime(p.year, p.month, calendar.monthrange(p.year, p.month)[1])
            pa, pb = inputs.pick("A", rd, pc)[0], inputs.pick("B", rd, pc)[0]
            if pa and pb and inputs.a_has_codes(pa) is not False:
                prev = (p, pc, pa)
                break
        sim = os.path.join(out, spc)
        os.makedirs(sim, exist_ok=True)
        perm = inputs.permanent(rd)[0]
        prior_dsd.SEARCH_ROOTS = [rd]
        try:
            pinfo = "직전 기수 없음(작성자 A·B)"
            if prev:
                p, pc, pa = prev
                pa_std = os.path.join(sim, f"{spc}_A_표준({p:%y.%m}).xlsx")
                pb_std = os.path.join(sim, f"{spc}_B_표준({p:%y.%m}).xlsx")
                if not os.path.exists(pa_std):
                    with contextlib.redirect_stdout(io.StringIO()):
                        convert_A.verify(os.path.abspath(pa), pa_std, spc)
                os.environ.pop("SPC_NO_AUTHOR", None)
                cb._AUTHOR.clear()
                cb.convert(rd, pc, pa_std, pb_std, spc, perm)
                pres, _ = cb.recalc(pb_std)
                pinfo = f"직전 {p:%y.%m}(작성자 B로) {fmt(diffs(pres))}"
            os.environ["SPC_NO_AUTHOR"] = "1"
            cb._AUTHOR.clear()
            cb_out = os.path.join(sim, f"{spc}_B_표준({cut:%y.%m}).xlsx")
            R = cb.convert(rd, cut, a, cb_out, spc, perm)
            cres, _ = cb.recalc(cb_out)
            used_prior = any("이월" in str(m) or "전기 B" in str(m) for m in R["memo"])
            line = f"{spc} ({cut:%y.%m}) | 당기(작성자 B 없이{' + 직전 표준 B' if prev else ''}) {fmt(diffs(cres))} | {pinfo}"
        except Exception as e:
            line = f"{spc} ({cut:%y.%m}) | 오류 {str(e)[:150]} | {traceback.format_exc()[-300:]}"
        finally:
            os.environ.pop("SPC_NO_AUTHOR", None)
        print(line, flush=True)
        log.write(line + "\n")
        log.flush()

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
