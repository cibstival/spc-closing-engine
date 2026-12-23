
""
import os, sys, io, glob, json, contextlib, traceback, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import convert_A

STD = os.path.dirname(HERE)
ROOT = os.path.dirname(STD)
OUT = os.path.join(STD, "변환결과")

def sample_targets():
    out = []
    for spc_dir in sorted(glob.glob(os.path.join(ROOT, "샘플", "*", "*"))):
        ans = sorted(glob.glob(os.path.join(spc_dir, "정답지", "*")))
        for per in reversed(ans):
            files = [f for f in glob.glob(os.path.join(per, "일반조서", "A*정산표*"))
                     if not os.path.basename(f).startswith("~$")]
            if files:
                out.append((os.path.basename(spc_dir), os.path.basename(per), files[0]))
                break
    return out

def raw_targets():
    ""
    core = json.load(open(os.path.join(STD, "조사", "survey_core.json"), encoding="utf-8"))
    abd = json.load(open(os.path.join(STD, "조사", "survey_abd.json"), encoding="utf-8"))
    out = []
    for comp, v in sorted(core.items()):
        if not v.get("codes"):
            continue
        cands = [r for r in abd if r["comp"] == comp and r["kind"] == "A" and r["period"] and r["sheets"]
                 and "연결" not in r["rel"] and "계정코드" in r["sheets"]]
        if not cands:
            continue
        best = max(cands, key=lambda r: (r["period"], r["rel"]))
        out.append((comp.split("/")[-1], best["period"], os.path.join(ROOT, "SPC", best["rel"])))
    return out

def main(mode, part=None):
    ""
    targets = sample_targets() if mode == "samples" else raw_targets()
    if part:
        targets = targets[part[0]:part[1]]
        mode = f"{mode}_{part[0]}-{part[1]}"
    os.makedirs(OUT, exist_ok=True)
    lines, ok = [], 0
    for spc, per, src in targets:
        dst = os.path.join(OUT, f"{spc}_A_표준({per}).xlsx")
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                passed = convert_A.verify(src, dst, spc)
            res = "통과" if passed else "불일치"
        except Exception as e:
            passed, res = False, f"오류: {e!r}"[:160]
        ok += passed
        detail = [l.strip() for l in buf.getvalue().splitlines()
                  if "[1]" in l or "[3]" in l or "[4]" in l or "[5]" in l or "[6]" in l or "[7]" in l or "[8]" in l or "[!]" in l or "계정 " in l]
        lines.append(f"[{res}] {spc} ({per})  " + " | ".join(detail))
        print(lines[-1], flush=True)
    head = [f"표준양식 A 일괄 변환 ({mode}) {dt.datetime.now():%Y-%m-%d %H:%M}",
            f"대상 {len(targets)}개 중 무손실 통과 {ok}개", ""]
    with open(os.path.join(OUT, f"일괄변환_{mode}.txt"), "w", encoding="utf-8-sig") as f:
        f.write("\n".join(head + lines))
    print("\n".join(head))

if __name__ == "__main__":
    a = sys.argv[1:]
    main(a[0] if a else "samples", (int(a[1]), int(a[2])) if len(a) >= 3 else None)
