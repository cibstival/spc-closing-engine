
""
import os, sys, io, re, json, calendar, contextlib, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)

def main():
    a = sys.argv[1:]
    d, a_dir, out = a[0], a[1], a[2]
    last = int(a[a.index("--last") + 1]) if "--last" in a else None
    import inputs, convert_B as cb, gen_A, convert_A as ca, prior_dsd
    spc = re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s", "", os.path.basename(os.path.normpath(d)))
    os.makedirs(out, exist_ok=True)
    os.makedirs(a_dir, exist_ok=True)
    src = {}
    for p in sorted(set(inputs.periods("A", d)) & set(inputs.periods("B", d))):
        y_, m_ = p.year, p.month
        c_ = dt.datetime(y_, m_, calendar.monthrange(y_, m_)[1])
        a_src = inputs.pick("A", d, c_)[0]
        if a_src and inputs.a_has_codes(a_src) is not False and not re.search(r"(^|[\\/])연결([\\/]|용)|연결용", inputs.rel(a_src, d)):
            src[f"{p:%y.%m}"] = a_src
    tags = sorted(src, key=lambda t: (int(t[:2]), int(t[3:])))
    if last:
        tags = tags[-last:]
    cache_f = os.path.join(out, "_gen_cache.json")
    try:
        cache = json.load(open(cache_f, encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        cache = {}
    perm = inputs.permanent(d)[0]
    prior_dsd.SEARCH_ROOTS = [d]
    std, _, _ = ca.load_chart()
    log = open(os.environ.get("SPC_CHAIN_LOG") or os.path.join(STD, "변환결과", "생성연쇄시험.txt"), "a", encoding="utf-8")
    prev_A = prev_B = None
    for k, t in enumerate(tags):
        y, m = 2000 + int(t[:2]), int(t[3:])
        cut = dt.datetime(y, m, calendar.monthrange(y, m)[1])
        auth_A = os.path.join(a_dir, f"{spc}_A_표준({t}).xlsx")
        if not os.path.exists(auth_A):
            with contextlib.redirect_stdout(io.StringIO()):
                ok_ = ca.verify(os.path.abspath(src[t]), auth_A, spc)
            if not ok_:
                line = f"{spc} ({t}) | 오류 작성자 A 표준 변환 무손실 실패({os.path.basename(src[t])})"
                print(line, flush=True); log.write(line + "\n"); log.flush()
                break
        b = os.path.join(out, f"{spc}_B_표준({t}).xlsx")
        g = os.path.join(out, f"{spc}_A_생성({t}).xlsx")
        if t in cache and " 오류 " not in cache[t] and os.path.exists(b) and (k == 0 or os.path.exists(g)):
            print(cache[t], flush=True)
            prev_A, prev_B = (auth_A if k == 0 else g), b
            continue
        try:
            if k == 0:
                os.environ.pop("SPC_NO_AUTHOR", None)
            else:
                os.environ["SPC_NO_AUTHOR"] = "1"
            cb._AUTHOR.clear()
            with contextlib.redirect_stdout(io.StringIO()):
                cb.convert(d, cut, auth_A if k == 0 else None, b, spc, perm)
            res, _ = cb.recalc(b)
            ab = cb.a_info(auth_A)[0]
            bdiff = {x: (v[4] or 0) - (ab.get(x) or 0) for x, v in res.items() if x in ab or isinstance(v[4], (int, float))}
            bdiff = {x: v for x, v in bdiff.items() if abs(v) > 0.5}
            if k == 0:
                line = f"{spc} ({t}) 셋팅 | 작성자 B 참고 표준 B, 작성자 A 변환 | B 차이 " + (", ".join(f"{x} {v:,.0f}" for x, v in bdiff.items()) or "없음")
                prev_A = auth_A
            else:
                groups, opening, meta, rep, P, std_ = gen_A.generate(prev_A, b, cut, prev_B, spc_dir=d, spc=spc)
                gen_A.write(g, groups, opening, meta, P, std_)
                with contextlib.redirect_stdout(io.StringIO()):
                    close, checks, overall, ni, _, _ = ca.recalc_and_read(os.path.abspath(g), list(std))
                diff = gen_A.compare(g, auth_A, std)
                big = [(c, n_, dv) for c, n_, dv, _ in diff if abs(dv["기말잔액"]) >= 1]
                need = [r_ for r_ in rep if r_.startswith(("입력 필요", "확인"))]
                line = (f"{spc} ({t}) 생성 제{meta['기수']}기 | A 검증 {overall} | 작성자 A 대비 기말 차이 {len(big)}계정"
                        + (": " + ", ".join(f"{c} {dv['기말잔액']:+,.0f}" for c, n_, dv in big[:8]) if big else "")
                        + " | B 차이 " + (", ".join(f"{x} {v:,.0f}" for x, v in bdiff.items()) or "없음")
                        + (" | " + " / ".join(x[:90] for x in need) if need else ""))
                prev_A = g
            prev_B = b
        except Exception as e:
            import traceback
            line = f"{spc} ({t}) | 오류 {e!r}"[:200] + " | " + traceback.format_exc()[-300:].replace("\n", " ")
        finally:
            os.environ.pop("SPC_NO_AUTHOR", None)
        print(line, flush=True)
        log.write(line + "\n"); log.flush()
        cache[t] = line
        json.dump(cache, open(cache_f, "w", encoding="utf-8"), ensure_ascii=False)
        if " 오류 " in line:
            break

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
