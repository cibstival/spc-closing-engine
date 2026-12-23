
""
import os, sys, glob, traceback
HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import batch_B, inputs, convert_D

def main():
    out, bdir = sys.argv[1], sys.argv[2]
    only = sys.argv[3:]
    os.makedirs(out, exist_ok=True)
    lines = []
    for a in sorted(glob.glob(os.path.join(STD, "변환결과", "*_A_표준(*).xlsx"))):
        name = os.path.basename(a)
        if only and not any(o in name for o in only):
            continue
        rd = batch_B.raw_dir(name)
        if not rd:
            continue
        cut = batch_B.a_period(a)
        spc = batch_B.nm(name.split("_A_표준")[0])
        d_src = inputs.pick("D", rd, cut)[0]
        b_std = os.path.join(bdir, f"{spc}_B_표준({cut:%y.%m}).xlsx")
        dst = os.path.join(out, f"{spc}_D_표준({cut:%y.%m}).xlsx")
        try:
            R = convert_D.convert(a, dst, spc, b_std if os.path.exists(b_std) else None, d_src)
            checks, lead = convert_D.recalc(dst)
            bad = [k for k, v, c in checks if c == "확인" and "종" not in k]
            if R["author"]:
                res, diffs, um = convert_D.compare(R, lead)
                cmp_ = (f"작성자 D {os.path.basename(d_src)[:40]} | 대조 " + ", ".join(f"{k} {v}" for k, v in res.items() if v) +
                        (f" | 불일치 {[(c, round(a4), round(s4)) for c, a2, s2, a4, s4 in diffs][:6]}" if diffs else "") +
                        (f" | 매핑 안 됨 {um[:4]}" if um else "") + f" | 감사절차 칸 {R['cells'][0]}→{R['cells'][1]} | 첨부 {R['attach']}")
            else:
                cmp_ = "작성자 D 없음(기본 절차로 생성)"
            line = f"{spc} ({cut:%y.%m}) | 검증 {'OK' if not bad else '확인 ' + ', '.join(bad)} | {cmp_}"
        except Exception as e:
            line = f"{spc} ({cut:%y.%m}) | 오류 {e} | {traceback.format_exc()[-400:]}"
        print(line, flush=True)
        lines.append(line)
    open(os.path.join(STD, "변환결과", "일괄D_raw.txt"), "a", encoding="utf-8").write("\n".join(lines) + "\n")

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
