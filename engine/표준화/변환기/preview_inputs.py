
""
import os, sys, datetime as dt, calendar
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import inputs

NAVY, SKY = "FF2E3192", PatternFill("solid", fgColor="FFDDF3FC")
WARN = PatternFill("solid", fgColor="FFFFF2CC")

def spc_dirs(root):
    out = []
    for t in sorted(os.listdir(root)):
        p = os.path.join(root, t)
        if os.path.isdir(p):
            out += [os.path.join(p, s) for s in sorted(os.listdir(p)) if os.path.isdir(os.path.join(p, s))]
    return out

def month_end(d):
    return dt.datetime(d.year, d.month, calendar.monthrange(d.year, d.month)[1])

def cash_pick(spc_dir, cutoff):
    import cash_readers
    allf = [f for f in cash_readers.candidates(spc_dir) if cash_readers._size_ok(f)]
    near = [f for f in allf if cash_readers._in_window(f, cutoff, spc_dir)]
    for files in (near, [f for f in allf if f not in near]):
        for fam, modname, _ in cash_readers.REGISTRY:
            m = cash_readers._mod(modname)
            if not m or not hasattr(m, "detect"):
                continue
            hit = [f for f in files if cash_readers._detect(m, fam, f)]
            if not hit:
                continue
            cash_readers._save_cache()
            if hasattr(m, "read_folder"):
                return fam, f"{len(hit)}개 파일 합침", hit[0], ""
            best, ok, info = inputs.pick_cash(hit, cutoff, spc_dir)
            drop = "; ".join(f"{os.path.basename(x[0])}: {x[3]}" for x in info if x[2] == "제외")[:400]
            return fam, ("" if ok else "기준일 이전 없음 → 이후 파일"), best, drop
    cash_readers._save_cache()
    return None, "자금판 형식 판별 안 됨(작성자 B 표로 대신)", None, ""

def main():
    root = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 and not sys.argv[2].startswith("--") else \
        (os.path.join(os.getcwd(), "입력선택_미리보기.xlsx") if getattr(sys, "frozen", False) else
         os.path.join(os.path.dirname(HERE), "변환결과", "입력선택_미리보기.xlsx"))
    with_cash = "--cash" in sys.argv
    wb = openpyxl.Workbook()
    s1 = wb.active
    s1.title = "요약"
    s2 = wb.create_sheet("후보")
    H1 = ["SPC", "결산 기간", "작성자 A", "A 근거", "작성자 B", "B 근거", "영구조서", "자금판 형식", "자금판 파일", "확인 필요",
          "작성자 D"]
    H2 = ["SPC", "결산 기간", "구분", "판정", "이유", "역할", "기간 근거", "경고", "경로(SPC 폴더 기준)"]
    s1.append(H1)
    s2.append(H2)
    for ws in (s1, s2):
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFFFF")
            c.fill = PatternFill("solid", fgColor=NAVY)
    n = 0
    import time
    for d in spc_dirs(root):
        spc = os.path.relpath(d, root)
        t0 = time.time()
        pers = inputs.periods("A", d)
        perm, perms = inputs.permanent(d)
        if not pers:
            s1.append([spc, "", "", "작성자 A 없음", "", "", inputs.rel(perm, d) if perm else "", "", "", ""])
            continue
        last = pers[-1]
        for p in pers:
            cut = month_end(p)
            a, ca = inputs.pick("A", d, cut)
            b, cb_ = inputs.pick("B", d, cut)
            chk = []
            for kind, lst in (("A", ca), ("B", cb_)):
                for c in lst:
                    if c.get("기간") == p and c.get("경로"):
                        chk += [f"{kind}: {w}" for w in c.get("경고", []) if c.get("판정") == "선택"]
                    if c.get("기간") == p and c.get("판정") == "제외" and "순위" in str(c.get("이유")) and kind == "A":
                        pass
            same_a = [c for c in ca if c.get("기간") == p and c.get("판정") != "참고"]
            if len([c for c in same_a if not str(c.get("이유", "")).startswith("사본")]) > 1:
                chk.append(f"A 후보 {len(same_a)}개 - 고른 것 확인")
            if not b:
                chk.append("같은 기간 작성자 B 없음")
            fam = cinfo = cfile = cdrop = ""
            scope = inputs.a_has_codes(a) if a and p == last else True
            if scope is False:
                chk.append("범위 밖(작성자 A에 계정코드 시트 없음 - 펀드·리츠 양식)")
            if with_cash and p == last and scope is not False:
                fam, cinfo, cfile, cdrop = cash_pick(d, cut)
                fam = fam or ""
                if cinfo:
                    chk.append(cinfo)
            sel_a = next((c for c in ca if c.get("판정") == "선택"), None)
            sel_b = next((c for c in cb_ if c.get("판정") == "선택"), None)
            row = [spc, f"{p:%Y.%m}", inputs.rel(a, d) if a else "", (sel_a or {}).get("이유", ""),
                   inputs.rel(b, d) if b else "", (sel_b or {}).get("이유", ""),
                   inputs.rel(perm, d) if perm else "없음", fam, inputs.rel(cfile, d) if cfile else "",
                   " / ".join(chk + ([f"자금판 제외: {cdrop}"] if cdrop else [])),
                   inputs.rel(inputs.pick("D", d, cut)[0], d) if inputs.pick("D", d, cut)[0] else ""]
            s1.append(row)
            if chk:
                for c in s1[s1.max_row]:
                    c.fill = WARN
            for kind, lst in (("A", ca), ("B", cb_), ("D", inputs.pick("D", d, cut)[1])):
                for c in lst:
                    if c.get("기간") != p or not c.get("경로"):
                        continue
                    s2.append([spc, f"{p:%Y.%m}", kind, c.get("판정"), c.get("이유"), c.get("역할"), c.get("기간근거"),
                               "; ".join(c.get("경고", [])), inputs.rel(c["경로"], d)])
            n += 1
        print(f"  {spc}: {time.time() - t0:.0f}s", flush=True)
        if len(perms) > 1:
            s2.append([spc, "", "영구조서", "선택", f"PDF 가장 많은 곳({dict(perms)[perm]}개)", "", "", "",
                       inputs.rel(perm, d)])
            for pd_, k in perms:
                if pd_ != perm:
                    s2.append([spc, "", "영구조서", "제외", f"PDF {k}개", "", "", "", inputs.rel(pd_, d)])
    for ws, widths in ((s1, [34, 9, 60, 22, 60, 22, 30, 14, 50, 60]), (s2, [34, 9, 8, 7, 36, 14, 22, 30, 90])):
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
        for r in ws.iter_rows(min_row=2):
            for c in r:
                c.alignment = Alignment(vertical="top", wrap_text=c.column in (10,) and ws is s1)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    wb.save(out)
    print(f"저장: {out} | SPC×기간 {n}건")

if __name__ == "__main__":
    import warnings
    warnings.filterwarnings("ignore")
    sys.stdout.reconfigure(encoding="utf-8")
    main()
