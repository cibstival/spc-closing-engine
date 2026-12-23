
""
import os, re, sys, glob, datetime as dt, traceback
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
ROOT = os.path.dirname(STD)
sys.path.insert(0, HERE)
import convert_B as cb
import prior_dsd

nm = lambda s: re.sub(r"\s|\(.*?\)|㈜|주식회사|유동화전문|유한회사", "", str(s or ""))

def a_period(a_path):
    g = openpyxl.load_workbook(a_path, data_only=True)["일반사항"]
    for r in range(1, 20):
        if nm(g.cell(r, 1).value) == "당기말":
            return dt.datetime(int(g.cell(r, 2).value), int(g.cell(r, 3).value), int(g.cell(r, 4).value))

def raw_dir(name):
    key = nm(name.split("_A_표준")[0])
    for t in os.listdir(os.path.join(ROOT, "SPC")):
        p = os.path.join(ROOT, "SPC", t)
        if not os.path.isdir(p):
            continue
        for s in os.listdir(p):
            if nm(s) and (nm(s) == key or nm(s).startswith(key) or key.startswith(nm(s))):
                return os.path.join(p, s)

def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(STD, "변환결과", "B_raw")
    only = sys.argv[2:]
    os.makedirs(out, exist_ok=True)
    lines = []
    for a in sorted(glob.glob(os.path.join(STD, "변환결과", "*_A_표준(*).xlsx"))):
        name = os.path.basename(a)
        if only and not any(o in name for o in only):
            continue
        rd = raw_dir(name)
        if not rd:
            continue
        cut = a_period(a)
        spc = nm(name.split("_A_표준")[0])
        b = os.path.join(out, f"{spc}_B_표준({cut:%y.%m}).xlsx")
        prior_dsd.SEARCH_ROOTS = [rd]
        cb._AUTHOR.clear()
        try:
            import inputs
            perm = inputs.permanent(rd)[0]
            R = cb.convert(rd, cut, a, b, spc, perm)
            res, checks = cb.recalc(b)
            fam = next((m for m in R["memo"] if m.startswith("자금판 형식")), "자금판 형식: 작성자 B 표/없음")
            diffs = {k: v[6] for k, v in res.items() if isinstance(v[6], (int, float)) and abs(v[6]) > 0.5}
            bad = [k for k, v, c in checks if c == "확인" and "종" not in k]
            line = f"{spc} ({cut:%y.%m}) | {fam} | 명세 {len(R['rows'])}행 | 차이 " + \
                   (", ".join(f"{k} {v:,.0f}" for k, v in diffs.items()) or "없음") + f" | 확인 {len(bad)}건"
        except Exception as e:
            line = f"{spc} ({cut:%y.%m}) | 오류 {e} | {traceback.format_exc()[-300:]}"
        print(line, flush=True)
        lines.append(line)
    name_ = "일괄B_작성자B없이.txt" if os.environ.get("SPC_NO_AUTHOR") else "일괄B_raw.txt"
    open(os.path.join(STD, "변환결과", name_), "a" if os.environ.get("SPC_NO_AUTHOR") else "w",
         encoding="utf-8").write("\n".join(lines) + "\n")

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
