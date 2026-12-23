
""
import contextlib, datetime as dt, glob, io, json, os, re, sys, traceback

HERE = os.path.dirname(os.path.abspath(__file__))
ENG = os.path.join(HERE, "engine", "표준화", "변환기")
sys.path[:0] = [HERE, ENG, os.path.join(HERE, "engine", "수집")]

from api.budget import Budget, BudgetExceeded
from tasks import dsd_fix, confirm, contract, review

def load_cfg():
    c = json.load(open(os.path.join(HERE, "설정.json"), encoding="utf-8"))
    c["결과_폴더"] = os.path.join(HERE, c.get("결과_폴더", "결과"))
    c["캐시_폴더"] = os.path.join(HERE, c.get("캐시_폴더", "결과/_api캐시"))
    return c

def map_path(p):
    ""
    if not p:
        return p
    for a, b in json.loads(os.environ.get("SPC_PATHMAP", "[]")):
        if p.lower().startswith(a.lower()):
            return os.path.join(b, *re.split(r"[\\/]", p[len(a):].strip("\\/")))
    return p

def tag(d):
    return f"{d:%y.%m}"

def parse_review_md(folder):
    ""
    p = os.path.join(folder, "검토요약.md")
    txt = open(p, encoding="utf-8").read() if os.path.exists(p) else ""
    sec, R = None, {"확인": [], "DSD": {"확인": []}, "받은 자료": [], "기장A": None, "요약원문": txt}
    for line in txt.splitlines():
        if line.startswith("## "):
            sec = line[3:].strip()
            continue
        s = line.strip()
        if sec == "사람이 확인할 것" and s.startswith("- [ ]"):
            R["확인"].append(s[5:].strip())
        elif sec == "DSD" and s.startswith("- [확인]"):
            R["DSD"]["확인"].append(s[2:].strip())
        elif sec == "DSD" and s.startswith("- 직전 보고서:"):
            R["DSD"]["직전"] = s.split(":", 1)[1].strip()
        elif sec == "메일로 받은 자료" and s.startswith("- "):
            R["받은 자료"].append(s[2:].strip())
        elif sec and sec.startswith("기장 A 대사") and s.startswith("- 기장 A:"):
            R["기장A"] = s.split("`")[1] if "`" in s else True
    return R

def engine_files(folder):
    fs = os.listdir(folder)
    pick = lambda pat: next((os.path.join(folder, f) for f in fs if re.search(pat, f)), None)
    return {"A": pick(r"_A_생성\("), "B": pick(r"_B_표준\("), "D": pick(r"_D_표준\("),
            "DSD": pick(r"_자동(\(서식초안\))?\.dsd$")}

def run_engine(spc_dir, inbox, work, cut, log):
    import gen_dsd, 자동결산
    caught = []
    orig = gen_dsd.Gen.run

    def _run(self):
        caught.append(self)
        return orig(self)
    gen_dsd.Gen.run = _run
    try:
        res = 자동결산.Run(spc_dir, inbox, work, log).run(cut)
    finally:
        gen_dsd.Gen.run = orig
    return res, caught

def evidence_files(spc_dir, received, inbox=None):
    out = []
    for x in received:
        if x.startswith("SPC 폴더: "):
            out.append(os.path.join(spc_dir, *re.split(r"[\\/]", x[len("SPC 폴더: "):])))
        elif inbox:
            out.append(os.path.join(inbox, *re.split(r"[\\/]", x)))
    more = []
    for f in out:
        d = os.path.dirname(f)
        if os.path.isdir(d):
            more += [os.path.join(d, g) for g in sorted(os.listdir(d)) if os.path.isfile(os.path.join(d, g))]
    return list(dict.fromkeys([f for f in out + more if os.path.isfile(f)]))[:40]

def main():
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    C = load_cfg()
    eng_cfg = json.load(open(os.path.join(HERE, C["엔진_설정"]), encoding="utf-8")) if os.path.exists(os.path.join(HERE, C["엔진_설정"])) else {}
    for k in ("spc_root", "dest_root"):
        eng_cfg[k] = map_path(eng_cfg.get(k))
    import 자동결산
    spc_dir, inbox = map_path(opt("--spc-dir")), map_path(opt("--inbox"))
    eo = map_path(opt("--engine-out"))
    if eo:
        name = os.path.basename(os.path.dirname(os.path.normpath(eo)))
        m = re.search(r"(\d\d)\.(\d\d)$", os.path.normpath(eo))
        cut = 자동결산.month_end(2000 + int(m.group(1)), int(m.group(2)))
    else:
        name = opt("--spc")
        cut = dt.date.fromisoformat(opt("--cut"))
        if not spc_dir:
            spc_dir, box = 자동결산.spc_dirs(eng_cfg, opt("--trustee"), name)
            inbox = inbox or box
        name = os.path.basename(os.path.normpath(spc_dir or name))
    if not spc_dir and eo:
        spc_dir, box = 자동결산.spc_dirs(eng_cfg, None, name)
        inbox = inbox or box
    out = os.path.join(C["결과_폴더"], name, tag(cut))
    os.makedirs(out, exist_ok=True)
    logf = open(os.path.join(C["결과_폴더"], "_실행로그.md"), "a", encoding="utf-8")

    def log(s):
        print(s, flush=True)
        logf.write(s + "\n")
        logf.flush()
    log(f"\n## {dt.datetime.now():%Y-%m-%d %H:%M} {name} {tag(cut)} (API 버전)")
    B = Budget(os.path.join(out, "_API비용.json"), C["예산_원"], C["환율_원per달러"], C.get("부가세_포함", True))
    log(f"- 예산 {B.cap:,.0f}원, 이미 쓴 {B.used:,.0f}원(같은 결산월 누적)")

    G = None
    eng_err = None
    if eo:
        R = parse_review_md(eo)
        F = engine_files(eo)
        src_folder = eo
    else:
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                res, caught = run_engine(spc_dir, inbox, C["결과_폴더"], dt.datetime.combine(cut, dt.time()), log)
            R0 = res[-1]
            R = parse_review_md(R0["폴더"])
            R["확인"] = list(R0["확인"])
            R["DSD"] = R0.get("DSD") or {"확인": []}
            R["기장A"] = (R0.get("기장A") or {}).get("원본")
            F = dict(R0["파일"])
            G = caught[-1] if caught else None
            src_folder = R0["폴더"]
        except Exception as e:
            eng_err = f"{e}"[:400]
            log(f"- 엔진 오류: {eng_err}")
            R, F, src_folder = {"확인": [], "DSD": {"확인": []}, "받은 자료": [], "기장A": None, "요약원문": ""}, {}, out
    spc_short = os.path.basename(F["A"]).split("_A_")[0] if F.get("A") else 자동결산.spc_key(name)
    A_for_dsd = F.get("A")
    if R.get("기장A"):
        ka = os.path.join(os.path.dirname(os.path.normpath(src_folder)), "_기준", tag(cut), f"{spc_short}_A_표준({tag(cut)}).xlsx")
        if os.path.exists(ka):
            A_for_dsd = ka
    S = {"엔진오류": eng_err, "작업": {}}
    models = C["모델"]
    cache = C["캐시_폴더"]

    skip = set((opt("--skip") or "").split(",")) - {""}
    for job in C["작업_순서"]:
        if job in skip:
            S["작업"][job] = {"상태": ["--skip으로 생략"]}
            continue
        try:
            if job == "DSD보완" and F.get("DSD") and A_for_dsd:
                issues = list(R["DSD"].get("확인", [])) + [x for x in R["확인"] if "표" in x]
                o = os.path.join(out, os.path.basename(F["DSD"]).replace(".dsd", "_API보완.dsd"))
                S["작업"][job] = dsd_fix.run(B, models["판독"], F["DSD"], A_for_dsd, issues, o, cache, log)
            elif job == "확인판독" and spc_dir:
                files = evidence_files(spc_dir, R.get("받은 자료", []), inbox)
                ctx = R.get("요약원문", "")
                ctx = ctx[ctx.find("## 기장 A 대사"):][:4000] if "## 기장 A 대사" in ctx else ""
                S["작업"][job] = confirm.run(B, models, R["확인"], files, cache, ctx, log)
            elif job == "약정서" and spc_dir and F.get("B"):
                store, rep = contract.read_all(B, models.get("약정서", models["판단"]),
                                               spc_dir, os.path.join(C["결과_폴더"], name, "_약정서판독.json"), cache, log=log)
                rep["다름"] = contract.compare(store, F["B"]) if store else []
                S["작업"][job] = rep
        except BudgetExceeded as e:
            S["작업"][job] = {"상태": [str(e)]}
        except Exception as e:
            S["작업"][job] = {"상태": [f"오류 {e!r}"[:200]], "추적": traceback.format_exc()[-600:]}
            log(f"- {job} 오류: {e!r}"[:200])

    body = md_report(name, cut, R, F, S, B, None, eng_err)
    if "검토의견" in C["작업_순서"] and "검토의견" not in skip:
        res, st = review.run(B, models["정리"], body, cache)
        S["검토의견"] = (res, st)

    ev = None
    if opt("--answer") and F.get("DSD"):
        import cmp_dsd
        ans = map_path(opt("--answer"))
        with contextlib.redirect_stdout(io.StringIO()):
            s0, t0 = cmp_dsd.cmp(F["DSD"], ans, show=False)
            fixed = (S["작업"].get("DSD보완") or {}).get("파일")
            s1, t1 = cmp_dsd.cmp(fixed, ans, show=False) if fixed else (s0, t0)
        ev = (s0, t0, s1, t1)
    rep = md_report(name, cut, R, F, S, B, ev, eng_err)
    open(os.path.join(out, "검토요약_API.md"), "w", encoding="utf-8").write(rep)
    log(f"- 끝: 비용 {B.used:,.1f}원 / 상한 {B.cap:,.0f}원" + (f", 정답 대조 {ev[0]}/{ev[1]} → {ev[2]}/{ev[3]}" if ev else "")
        + f" → {out}")

def md_report(name, cut, R, F, S, B, ev, eng_err):
    L = [f"# {name} {cut:%Y.%m} 자동 결산 - API 판독 결과", "",
         f"- 만든 시각: {dt.datetime.now():%Y-%m-%d %H:%M}",
         f"- API 비용: **{B.used:,.1f}원** / 상한 {B.cap:,.0f}원 (환율·부가세 반영 {B.krw_per_usd:,.0f}원/달러)"]
    if B.run_mock:
        L += [f"- ⚠ API 키가 없어 **모의 실행**(Claude 호출 없음). 이번 실행 호출 {len(B.run_mock)}건의 예상 최대 비용 합계 {sum(w for _, w in B.run_mock):,.0f}원"
              " - 실제로는 호출 결과에 따라 뒤 단계(증빙 읽기 등)가 더 붙을 수 있음"]
    if eng_err:
        L += [f"- ⚠ 규칙 엔진 오류: {eng_err}"]
    L += [f"- 엔진 산출물: " + ", ".join(f"{k} `{os.path.basename(v)}`" for k, v in F.items() if v), ""]
    if ev:
        L += [f"- 정답 DSD 대조(숫자 칸): 엔진 {ev[0]}/{ev[1]} ({ev[0] / max(ev[1], 1):.1%}) → API 보완 후 {ev[2]}/{ev[3]} ({ev[2] / max(ev[3], 1):.1%})", ""]
    rv = S.get("검토의견")
    if rv and rv[0]:
        x = rv[0]
        L += ["## 검토의견 (Claude 정리 - 아래 원자료에 있는 사실만)", "", f"**{x['한줄요약']}**", ""]
        for k in ("중요", "확인", "참고", "요청자료"):
            if x.get(k):
                L += [f"**{k}**", ""] + [f"- {y}" for y in x[k]] + [""]
    W = S.get("작업", {})
    d = W.get("DSD보완")
    if d:
        L += ["## DSD 보완", "", f"- 대상 표 {d.get('대상표', 0)}개, 넣은 칸 {len(d.get('수정', []))}, 보류 {len(d.get('보류', []))}, 의심 {len(d.get('의심', []))}, 거절 {len(d.get('거절', []))}"]
        if d.get("파일"):
            L += [f"- 보완 DSD: `{os.path.basename(d['파일'])}` (엔진 DSD는 그대로)"]
        for k in ("수정", "보류", "의심", "거절", "상태"):
            if d.get(k):
                L += [f"", f"**{k}**", ""] + [f"- {y}" for y in d[k][:40]]
        L += [""]
    c = W.get("확인판독")
    if c:
        L += ["## 확인 항목 판독 (증빙 기준 제안 - A·DSD는 고치지 않음)", ""]
        for y in c.get("답", []):
            if y["결론"] == "답 있음":
                L += [f"- **{y['항목'][:80]}**", f"  - 답: {y.get('값')} — {y.get('설명', '')[:200]}",
                      f"  - 근거: {y.get('근거파일')} {y.get('근거위치') or ''} \"{(y.get('인용') or '')[:60]}\" / 확신 {y['확신']} / {y['대조']}"]
            else:
                L += [f"- {y['항목'][:80]} → 증빙으로 답 없음: {y.get('설명', '')[:200]}"]
        if c.get("사람"):
            L += ["", "**사람 판단으로 남김**", ""] + [f"- {y[:200]}" for y in c["사람"]]
        if c.get("상태"):
            L += ["", "상태: " + " / ".join(c["상태"])]
        L += [""]
    k = W.get("약정서")
    if k:
        L += ["## 약정서 판독·대조", "", f"- 이번에 새로 읽은 계약서 {k.get('새로 읽음', 0)}개(읽은 것은 결과\\<SPC>\\_약정서판독.json - 다음 결산은 비용 0)"]
        L += [f"- 다름: {g} {it}: B {bv} / 약정서 {cv} ({src})" for g, it, bv, cv, src in k.get("다름", [])] or ["- 표준 B와 다른 조건 없음(대조된 항목 기준)"]
        if k.get("상태"):
            L += [f"- 상태: " + " / ".join(map(str, k["상태"]))[:600]]
        L += [""]
    L += ["## API 비용 내역", "", "| 작업 | 호출 | 원 |", "|---|---|---|"]
    for t, (n, w) in B.summary().items():
        L.append(f"| {t} | {n} | {w:,.1f} |")
    L += ["", "## 엔진 검토요약(원문)", "", "엔진이 만든 `검토요약.md` 참고." if not R.get("요약원문") else R["요약원문"][:12000]]
    return "\n".join(L)

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
