
""
import os, sys, io, re, json, calendar, contextlib, traceback, subprocess, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
ROOT = os.path.join(os.path.dirname(STD), "SPC")
sys.path.insert(0, HERE)

def _kind():
    import openpyxl
    ws = openpyxl.load_workbook(os.path.join(STD, "표준계정", "표준계정과목표.xlsx"), read_only=True, data_only=True).worksheets[0]
    return {r[0]: r[2] for r in ws.iter_rows(values_only=True) if r and isinstance(r[0], int)}

KIND = _kind()

def a_bal(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    pre, cur = {}, {}
    for r in wb["정산표"].iter_rows(values_only=True):
        if len(r) > 5 and isinstance(r[1], int):
            pre[r[1]] = r[2] or 0
            cur[r[1]] = r[5] or 0
    g = {}
    for r in wb["일반사항"].iter_rows(max_row=20, values_only=True):
        if r and r[0]:
            g[re.sub(r"\s", "", str(r[0]))] = r[1:4]
    wb.close()
    d = lambda k: dt.date(*[int(x) for x in g[k]]) if k in g and all(isinstance(x, (int, float)) for x in g[k]) else None
    return pre, cur, d("전기말"), d("당기말"), g.get("당기기수", [None])[0]

def one_spc(d, out, last):
    import inputs, convert_A, convert_B as cb, convert_D, prior_dsd
    spc = re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s", "", os.path.basename(d))
    sim = os.path.join(out, spc)
    os.makedirs(sim, exist_ok=True)
    pers = sorted(set(inputs.periods("A", d)) & set(inputs.periods("B", d)))
    good = []
    for p in pers:
        cut = dt.datetime(p.year, p.month, calendar.monthrange(p.year, p.month)[1])
        a_src = inputs.pick("A", d, cut)[0]
        if not a_src or inputs.a_has_codes(a_src) is False or re.search(r"(^|[\\/])연결([\\/]|용)|연결용", inputs.rel(a_src, d)):
            continue
        good.append((p, cut, a_src))
    if last:
        good = good[-last:]
    perm = inputs.permanent(d)[0]
    prior_dsd.SEARCH_ROOTS = [d]
    hist = []
    lines = []
    cache_f = os.path.join(sim, "_chain_cache.json")
    try:
        cache = json.load(open(cache_f, encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        cache = {}
    for k, (p, cut, a_src) in enumerate(good):
        a_std = os.path.join(sim, f"{spc}_A_표준({p:%y.%m}).xlsx")
        b_std = os.path.join(sim, f"{spc}_B_표준({p:%y.%m}).xlsx")
        d_std = os.path.join(sim, f"{spc}_D_표준({p:%y.%m}).xlsx")
        mode = "시작(작성자 B 참고)" if k == 0 else "이월(작성자 B 없이)"
        tag = f"{p:%y.%m}"
        if tag in cache and os.path.exists(b_std) and os.path.exists(d_std):
            line = cache[tag]
            if " 오류 " not in line:
                hist.append(a_bal(a_std))
            print(line, flush=True)
            lines.append(line)
            continue
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                ok = convert_A.verify(os.path.abspath(a_src), a_std, spc)
            if not ok:
                raise RuntimeError("표준 A 무손실 실패")
            pre, cur, pe, ce, kisu = a_bal(a_std)
            cont = "-"
            if hist:
                def cmp(base, label, add_ni=None):
                    ni = 0
                    if add_ni is not None:
                        ni = sum((add_ni.get(c, 0) or 0) * (1 if KIND.get(c) == "수익" else -1) for c in add_ni
                                 if KIND.get(c) in ("수익", "비용"))
                    RE_ = (421, 422, 423)
                    re_ok = abs(sum(base.get(c, 0) or 0 for c in RE_) + ni - sum(pre.get(c, 0) or 0 for c in RE_)) < 1
                    bad = {c: (base.get(c, 0), pre.get(c, 0)) for c in set(base) | set(pre) if c < 500
                           and abs((base.get(c, 0) or 0) - (pre.get(c, 0) or 0)) >= 1 and not (c in RE_ and re_ok)}
                    return f"{label} 일치" if not bad else f"{label} 불일치 {len(bad)}계정 {list(bad.items())[:3]}"
                end_match = [h for h in hist if h[3] and pe and h[3] == pe]
                same_fy = [h for h in hist if h[2] and pe and h[2] == pe]
                if end_match:
                    cont = cmp(end_match[-1][1], "직전 기말", end_match[-1][1])
                elif same_fy:
                    cont = cmp(same_fy[-1][0], "같은 기수 전기말")
                else:
                    cont = f"직전 자료 없음(당기 전기말 {pe})"
            if k == 0:
                os.environ.pop("SPC_NO_AUTHOR", None)
            else:
                os.environ["SPC_NO_AUTHOR"] = "1"
            cb._AUTHOR.clear()
            with contextlib.redirect_stdout(io.StringIO()):
                R = cb.convert(d, cut, a_std, b_std, spc, perm)
            res, checks = cb.recalc(b_std)
            bdiff = {k_: v[6] for k_, v in res.items() if isinstance(v[6], (int, float)) and abs(v[6]) > 0.5}
            prior_used = bool(cb.prior_B(b_std, spc, cut))
            d_src = inputs.pick("D", d, cut)[0]
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                RD = convert_D.convert(a_std, d_std, spc, b_std, d_src, d)
                dck, _ = convert_D.recalc(d_std)
            fail = [l.strip() for l in buf.getvalue().splitlines() if "실패" in l]
            dbad = [f"{x}({v:,.0f})" if isinstance(v, (int, float)) else x for x, v, c in dck if c == "확인" and "종" not in x]
            line = (f"{spc} ({p:%y.%m}) {kisu}기 | {mode}{' +직전B' if prior_used else ''} | 연속성 {cont} | B 차이 " +
                    (", ".join(f"{x} {v:,.0f}" for x, v in bdiff.items()) or "없음") +
                    " | D " + ("OK" if not dbad else "확인 " + ", ".join(dbad)) + (f" | 실패 {fail}" if fail else ""))
            hist.append((pre, cur, pe, ce, kisu))
        except Exception as e:
            line = f"{spc} ({p:%y.%m}) | {mode} | 오류 {str(e)[:150]} | {traceback.format_exc()[-300:]}"
        finally:
            os.environ.pop("SPC_NO_AUTHOR", None)
        print(line, flush=True)
        lines.append(line)
        cache[tag] = line
        with open(cache_f + ".tmp", "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(cache_f + ".tmp", cache_f)
    return lines

def main():
    a = sys.argv[1:]
    out = a[0]
    last = int(a[a.index("--last") + 1]) if "--last" in a else None
    only = [x for i, x in enumerate(a[1:], 1) if x not in ("--last", "--step") and a[i - 1] != "--last"]
    from preview_inputs import spc_dirs
    import inputs
    log = os.path.join(STD, "변환결과", "연쇄시험.txt")
    dirs = [d for d in spc_dirs(ROOT) if inputs.periods("B", d)]
    dirs.sort(key=lambda d: len(inputs.periods("A", d)))
    try:
        done = {l.split(" (")[0] for l in open(log, encoding="utf-8") if " | " in l and "오류" not in l.split(" | ")[0]}
    except FileNotFoundError:
        done = set()
    for d in dirs:
        if only and not any(o in d for o in only):
            continue
        if re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s", "", os.path.basename(d)) in done:
            continue
        if "--step" in a:
            res = one_spc(d, out, last)
            with open(log, "a", encoding="utf-8") as f:
                f.write("\n".join(res) + "\n")
            continue
        cmd = [sys.executable, "-W", "ignore", __file__, "--one", d, out, str(last or 0)]
        try:
            p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
                               env={**os.environ, "PYTHONIOENCODING": "utf-8"}, timeout=6 * 3600)
            res = [l for l in p.stdout.splitlines() if " | " in l] or [f"{os.path.basename(d)} | 오류 {p.stderr.strip()[-300:]}"]
        except subprocess.TimeoutExpired:
            res = [f"{os.path.basename(d)} | 시간 초과"]
        with open(log, "a", encoding="utf-8") as f:
            f.write("\n".join(res) + "\n")
        print("\n".join(res), flush=True)
    print("연쇄시험 전체 완료", flush=True)

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    if sys.argv[1] == "--one":
        one_spc(sys.argv[2], sys.argv[3], int(sys.argv[4]) or None)
    else:
        main()
