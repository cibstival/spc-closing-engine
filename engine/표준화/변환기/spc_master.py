
""
import os, re, sys, glob, json, argparse, datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

T1 = ["결산월", "기수", "당기초", "당기말", "유동화증권 형태", "딜 개시일", "딜 만기일", "증권 이자주기(월)",
      "기초자산", "기장법인", "업무코드", "현금계정", "순이익처리"]
T2 = ["구분", "액면(발행액)", "이율", "발행일", "만기", "이자 지급주기(월)", "첫 이자지급일", "상환방식"]
T3 = ["구분", "종류", "상대처", "기준(계약 내용)", "요율/금액", "지급주기(월)", "선/후취", "기간배분", "표준계정"]
T4 = ["일수계산", "양편/한편", "원천징수(법인세율)", "원천징수(지방세 비율)", "발행비용 상각", "현금주의", "지급일안분"]

def _v(x):
    if isinstance(x, dt.datetime):
        return x.date()
    return x

def latest_b(roots):
    ""
    out = {}
    for r in roots:
        for pat in ("*_B_표준*.xlsx", "*B_회계사*.xlsx"):
            for p in glob.glob(os.path.join(glob.escape(r), "*", "*", pat)):
                d = os.path.basename(os.path.dirname(p))
                spc = os.path.basename(os.path.dirname(os.path.dirname(p)))
                m = re.fullmatch(r"(\d\d\.\d\d)(_API)?", d)
                if not m or os.path.basename(p).startswith("~$") or re.search(r"_B대사전_|_이전", os.path.basename(p)):
                    continue
                k = (m.group(1), bool(m.group(2)), os.path.getmtime(p))
                if spc not in out or k > out[spc][2]:
                    out[spc] = (m.group(1) + (m.group(2) or ""), p, k)
    return {s_: (v[0], v[1]) for s_, v in out.items()}

def read_b(path):
    ""
    wb = openpyxl.load_workbook(path, data_only=True)
    b = os.path.basename(path)
    res = {"basic": {}, "fees": [], "ic": [], "tr": []}
    if "계약조건" in wb.sheetnames:
        ws = wb["계약조건"]
        sec = None
        hdr = None
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
            vals = [c.value for c in row]
            a = str(vals[0] or "").strip()
            if a.startswith("①"):
                sec, hdr = 1, None; continue
            if a.startswith("②"):
                sec, hdr = 2, None; continue
            if a.startswith("③"):
                sec, hdr = 3, None; continue
            if not a:
                continue
            ref = f"{b} 계약조건!A{row[0].row}"
            if sec == 1:
                res["basic"][a] = (_v(vals[1]) if len(vals) > 1 else None, ref)
            elif sec in (2, 3):
                if hdr is None:
                    hdr = [str(x or "").strip() for x in vals]
                    continue
                d = {h: _v(v) for h, v in zip(hdr, vals) if h}
                d["_ref"] = ref
                res["fees" if sec == 2 else "ic"].append(d)
    if "사할차상각" in wb.sheetnames:
        ws = wb["사할차상각"]
        hdr = None
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 80)):
            vals = [c.value for c in row]
            if hdr is None:
                if str(vals[0] or "").strip() == "구분" and any(str(x or "").strip() == "액면금액" for x in vals):
                    hdr = [str(x or "").strip() for x in vals]
                continue
            if not vals[0] or not isinstance(vals[1], (int, float)):
                break
            d = {h: _v(v) for h, v in zip(hdr, vals) if h}
            d["_ref"] = f"{b} 사할차상각!A{row[0].row}"
            res["tr"].append(d)
    return res

def load_settings(spc):
    try:
        import settings
        for k in (spc, re.sub(r"(유동화전문)?\((유|주)\)$|유동화전문$", "", spc), re.sub(r"\(.*?\)|유동화전문", "", spc)):
            f = os.path.join(settings.DIR, f"{k}.json")
            if os.path.exists(f):
                return settings.load(k), f
        return settings.load(spc), None
    except Exception:
        return None, None

def build(spc, per, bpath, assign=None):
    S, sf = load_settings(spc)
    B = read_b(bpath) if bpath else {"basic": {}, "fees": [], "ic": [], "tr": []}
    sref = f"셋팅 {os.path.basename(sf)}" if sf else None
    A = (assign or {}).get(spc) or {}
    t1 = {}

    def put(k, v, ref):
        t1[k] = (v, ref if v not in (None, "") else None)

    put("결산월", ",".join(str(m) for m in (S or {}).get("사업연도", {}).get("종료월", []) or []) if sf else A.get("결산월"),
        f"{sref} 사업연도.종료월" if sf else ("업무배정표" if A.get("결산월") else None))
    kb = (S or {}).get("기수기준") if sf else None
    put("기수", kb.get("기수") if kb else None, f"{sref} 기수기준(셋팅한 기간)" if kb else None)
    put("당기초", kb.get("당기초") if kb else None, f"{sref} 기수기준" if kb else None)
    put("당기말", kb.get("당기말") if kb else None, f"{sref} 기수기준" if kb else None)
    for k, bk in (("유동화증권 형태", "유동화증권 형태"), ("딜 개시일", "딜 개시일(최초 발행일)"),
                  ("딜 만기일", "딜 만기일(최종 만기)"), ("증권 이자주기(월)", "증권 이자주기(개월)")):
        v, ref = B["basic"].get(bk, (None, None))
        put(k, v, ref)
    put("기초자산", A.get("기초자산"), "업무배정표" if A.get("기초자산") else None)
    put("기장법인", A.get("기장법인"), "업무배정표" if A.get("기장법인") else None)
    put("업무코드", A.get("업무"), "업무배정표" if A.get("업무") else None)
    put("현금계정", (S or {}).get("현금계정") if sf else None, f"{sref} 현금계정" if sf else None)
    put("순이익처리", ((S or {}).get("순이익처리") or {}).get("방식") if sf else None, f"{sref} 순이익처리.방식" if sf else None)

    t2 = []
    for d in B["tr"]:
        t2.append({"구분": d.get("구분"), "액면(발행액)": d.get("액면금액"), "이율": d.get("액면이자율"), "발행일": d.get("발행일"),
                   "만기": d.get("만기일"), "이자 지급주기(월)": d.get("이자주기(월)"), "첫 이자지급일": d.get("첫 이자지급일"),
                   "상환방식": None, "_ref": d["_ref"]})
    t3 = []
    for d in B["fees"]:
        if not d.get("항목(자금판 항목명)") or re.match(r"^합\s*계", str(d["항목(자금판 항목명)"]).strip()):
            continue
        t3.append({"구분": "계속", "종류": d.get("항목(자금판 항목명)"), "상대처": d.get("상대처"), "기준(계약 내용)": d.get("계약 내용"),
                   "요율/금액": d.get("금액·요율"), "지급주기(월)": d.get("지급주기(월)"), "선/후취": d.get("선/후취"),
                   "기간배분": d.get("안분기준"), "표준계정": d.get("표준계정"),
                   "_ref": f"{d['_ref']} · {d.get('근거(계약서·조항)') or ''}".strip(" ·")})
    for d in B["ic"]:
        if not d.get("항목") or re.match(r"^합\s*계", str(d["항목"]).strip()):
            continue
        t3.append({"구분": "초기", "종류": d.get("항목"), "상대처": None, "기준(계약 내용)": None, "요율/금액": d.get("금액(VAT포함)"),
                   "지급주기(월)": None, "선/후취": None,
                   "기간배분": " ~ ".join(str(x) for x in (d.get("안분시작"), d.get("안분종료")) if x) or d.get("처리"),
                   "표준계정": None, "_ref": f"{d['_ref']} · {d.get('근거') or ''}".strip(" ·")})
    W = (S or {}).get("원천세") or {}
    has_sh = any(str(d.get("처리") or "") == "사할차" for d in B["ic"]) or bool(B["tr"])
    t4 = {"일수계산": ("실제일수/365", "엔진 산식(convert_B eir_schedule·build_B 사할차상각) - 약정서 확인 전 기본값") if B["tr"] else (None, None),
          "양편/한편": (None, None),
          "원천징수(법인세율)": (W.get("법인세율"), f"{sref} 원천세.법인세율" if sf else "settings.DEFAULT(셋팅 파일 없음)"),
          "원천징수(지방세 비율)": (W.get("지방세비율"), f"{sref} 원천세.지방세비율" if sf else "settings.DEFAULT(셋팅 파일 없음)"),
          "발행비용 상각": ("유효이자율법(사할차)", "B 계약조건 ③ 처리=사할차 / 사할차상각 시트") if has_sh else (None, None),
          "현금주의": ((S or {}).get("현금주의"), f"{sref} 현금주의" if sf else None) if sf else (None, None),
          "지급일안분": (", ".join((S or {}).get("지급일안분") or []) or None, f"{sref} 지급일안분" if sf else None) if sf else (None, None)}
    if not W:
        t4["원천징수(법인세율)"] = (None, None)
        t4["원천징수(지방세 비율)"] = (None, None)
    return {"spc": spc, "per": per, "b": bpath, "settings": sf, "t1": t1, "t2": t2, "t3": t3, "t4": t4}

def spc_folder(root, spc):
    ""
    for p in glob.glob(os.path.join(glob.escape(root), "*", "*")):
        if os.path.isdir(p) and os.path.basename(p) == spc:
            return p
    return None

def enrich_contracts(m, folder):
    ""
    import contract_ocr, contract_parse, convert_B as cb
    n = 0
    diag = m.setdefault("diag", [])
    terms = []
    try:
        seen_ = set()
        for f in contract_ocr.contract_files(folder):
            try:
                txt = contract_ocr.ocr_pdf(f)
            except Exception as e:
                diag.append({"계약서": os.path.basename(f), "단계": "OCR", "결과": f"OCR 실패: {str(e)[:60]}"})
                continue
            cl = contract_ocr.fee_clauses(txt, os.path.basename(f))
            kw = len(re.findall(r"수\s*수\s*료|보\s*수|이\s*자\s*율|요\s*율", txt or ""))
            diag.append({"계약서": os.path.basename(f), "단계": "조항 뽑기", "글자": len(txt or ""), "수수료 낱말": kw, "뽑힌 조항": len(cl),
                         "결과": "조항 0 - 문형 안 맞음(낱말은 있음)" if not cl and kw else ("조항 0 - 수수료 낱말 없음" if not cl else "")})
            for c in cl:
                k_ = (c["항목"], c["금액"], c["요율"], c["주기"])
                if k_ not in seen_:
                    seen_.add(k_)
                    terms.append(c)
    except Exception as e:
        m.setdefault("memo", []).append(f"수수료 조항 읽기 실패: {str(e)[:80]}")
    used = set()
    filled_by = {}
    for d in m["t3"]:
        if d["구분"] != "계속":
            continue
        t = cb.match_term(str(d["종류"]), terms)
        if not t:
            continue
        used.add(id(t))
        src = f"{t['계약서'][:30]} {t['조항']}"
        k0 = n
        for k, v in (("기준(계약 내용)", (t.get("원문") or "")[:120] or None), ("지급주기(월)", t.get("주기")),
                     ("선/후취", t.get("선후취")), ("요율/금액", t.get("금액") or t.get("요율"))):
            if d.get(k) in (None, "") and v not in (None, ""):
                d[k] = v
                n += 1
        filled_by[id(t)] = (d["종류"], n - k0)
        d["_ref"] = f"{d['_ref']} · 약정서 {src}"
    if os.environ.get("SPC_MASTER_IC_PAIR", "1") != "0":
        for d in m["t3"]:
            if d["구분"] != "초기":
                continue
            t = cb.match_term(str(d["종류"]), [x for x in terms if id(x) not in used])
            if not t:
                continue
            used.add(id(t))
            k0 = n
            for k, v in (("기준(계약 내용)", (t.get("원문") or "")[:120] or None), ("선/후취", t.get("선후취"))):
                if d.get(k) in (None, "") and v not in (None, ""):
                    d[k] = v
                    n += 1
            a_, b_ = t.get("금액"), d.get("요율/금액")
            chk = ""
            if isinstance(a_, (int, float)) and isinstance(b_, (int, float)):
                chk = " · 금액 같음" if abs(a_ - b_) < 1 or abs(round(a_ * 1.1) - b_) < 1 else f" · 금액 다름(약정서 {a_:,.0f} / B {b_:,.0f})"
            filled_by[id(t)] = (f"{d['종류']}(초기표)", n - k0)
            d["_ref"] = f"{d['_ref']} · 약정서 {t['계약서'][:30]} {t['조항']}{chk}"
    for t in terms:
        got = [k for k, v in (("금액", t.get("금액")), ("요율", t.get("요율")), ("주기", t.get("주기")), ("선후취", t.get("선후취"))) if v not in (None, "")]
        if id(t) in filled_by:
            res_ = f"B '{filled_by[id(t)][0]}'와 짝 · 채운 칸 {filled_by[id(t)][1]}" + ("(B에 이미 값)" if not filled_by[id(t)][1] else "")
        elif str(t.get("비고") or "").startswith("없음"):
            res_ = "약정상 수수료 없음 - B에 없어도 맞음"
        elif not t.get("항목"):
            res_ = "항목 이름 못 읽음"
        elif not got:
            res_ = "B 짝 없음 + 숫자 못 읽음(금액·요율·주기 모두 빈)"
        else:
            res_ = "B 계약조건 짝 없음 → '약정서만' 줄"
        diag.append({"계약서": t.get("계약서"), "단계": "칸 채우기", "조항": t.get("조항"), "항목": t.get("항목"), "읽은 값": "·".join(got) or "없음",
                     "결과": res_, "원문": (t.get("원문") or "")[:80]})
    for t in terms:
        if id(t) in used or not t.get("항목") or str(t.get("비고") or "").startswith("없음"):
            continue
        m["t3"].append({"구분": "약정서만", "종류": t["항목"], "상대처": None, "기준(계약 내용)": (t.get("원문") or "")[:120] or None,
                        "요율/금액": t.get("금액") or t.get("요율"), "지급주기(월)": t.get("주기"), "선/후취": t.get("선후취"),
                        "기간배분": None, "표준계정": None, "_ref": f"약정서 {t['계약서'][:30]} {t['조항']} (B 계약조건에 짝 없음)"})
    if not m["t2"]:
        try:
            bonds = contract_parse.bond_terms(folder)
            loans = contract_parse.loan_terms(folder, bonds)
        except Exception as e:
            bonds, loans = [], []
            m.setdefault("memo", []).append(f"사채·대출 약정 읽기 실패: {str(e)[:80]}")
        for r in bonds:
            m["t2"].append({"구분": f"사채 제{r.get('회차')}회" if r.get("회차") else "사채", "액면(발행액)": r.get("발행금액"),
                            "이율": r.get("표면이율") or r.get("금리"), "발행일": r.get("발행일"), "만기": r.get("만기일"),
                            "이자 지급주기(월)": r.get("이자주기_개월"), "첫 이자지급일": r.get("첫이자지급일"), "상환방식": None,
                            "_ref": f"약정서 {r['파일'][:40]}"})
        for r in loans:
            m["t2"].append({"구분": "대출", "액면(발행액)": r.get("대출금액"), "이율": r.get("이율") or r.get("금리"), "발행일": None,
                            "만기": r.get("만기일"), "이자 지급주기(월)": None, "첫 이자지급일": None, "상환방식": None,
                            "_ref": f"약정서 {r['파일'][:40]}" + (f" · 만기 {r['만기일_근거']}" if r.get("만기일_근거") else "")})
    m["contract_terms"] = len(terms)
    m["contract_filled"] = n
    return m

def blanks(m):
    n1 = sum(1 for k in T1 if m["t1"].get(k, (None,))[0] in (None, ""))
    n2 = sum(1 for d in m["t2"] for k in T2 if d.get(k) in (None, "")) + (len(T2) if not m["t2"] else 0)
    n3 = sum(1 for d in m["t3"] for k in T3 if d.get(k) in (None, "")) + (len(T3) if not m["t3"] else 0)
    n4 = sum(1 for k in T4 if m["t4"].get(k, (None,))[0] in (None, ""))
    return n1, n2, n3, n4

def write(ms, out, alias=None):
    alias = alias or {}
    wb = openpyxl.Workbook()
    B = Font(bold=True)
    F = PatternFill("solid", fgColor="FFF2CC")
    ws = wb.active
    ws.title = "요약"
    ws.append(["SPC", "결산", "① 기본 빈칸", "② 트랜치 빈칸", "③ 수수료 빈칸", "④ 처리 빈칸", "합계", "② 줄", "③ 줄", "B 파일", "셋팅 파일"])
    for c in ws[1]:
        c.font = B
    for m in ms:
        b = blanks(m)
        ws.append([alias.get(m["spc"], m["spc"]), m["per"], *b, sum(b), len(m["t2"]), len(m["t3"]),
                   os.path.basename(m["b"]) if m["b"] else "B 없음", os.path.basename(m["settings"]) if m["settings"] else "없음"])
    for name, cols, key in (("①기본정보", T1, "t1"), ("④처리기준", T4, "t4")):
        w = wb.create_sheet(name)
        w.append(["SPC", "항목", "값", "근거"])
        for c in w[1]:
            c.font = B
        for m in ms:
            for k in cols:
                v, ref = m[key].get(k, (None, None))
                w.append([alias.get(m["spc"], m["spc"]), k, v, ref or ""])
                if v in (None, ""):
                    for c in w[w.max_row]:
                        c.fill = F
    for name, cols, key in (("②트랜치", T2, "t2"), ("③수수료", T3, "t3")):
        w = wb.create_sheet(name)
        w.append(["SPC", *cols, "근거"])
        for c in w[1]:
            c.font = B
        for m in ms:
            rows = m[key] or [{"_ref": "없음(B 계약조건·사할차상각에 줄 없음)"}]
            for d in rows:
                w.append([alias.get(m["spc"], m["spc"]), *[d.get(k) for k in cols], d.get("_ref", "")])
                for j, k in enumerate(cols, start=2):
                    if d.get(k) in (None, ""):
                        w.cell(w.max_row, j).fill = F
    w = wb.create_sheet("진단_조항")
    cols_ = ["SPC", "계약서", "단계", "글자", "수수료 낱말", "뽑힌 조항", "조항", "항목", "읽은 값", "결과", "원문"]
    w.append(cols_)
    for c in w[1]:
        c.font = B
    for m in ms:
        for d in m.get("diag", []):
            w.append([alias.get(m["spc"], m["spc"])] + [d.get(k) for k in cols_[1:]])
    for w in wb.worksheets:
        for col in w.columns:
            w.column_dimensions[col[0].column_letter].width = min(48, max(8, max(len(str(c.value or "")) for c in col) + 2))
        w.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", action="append", required=True, help="자동결산 결과 루트(<SPC>/<YY.MM>/…)")
    ap.add_argument("--assign", help="업무배정표에서 뽑은 {SPC: {결산월, 업무, 기초자산, 기장법인}} json(없으면 그 칸은 빈칸)")
    ap.add_argument("--spc-root", action="append", help="SPC 원본(사본) 루트(<수탁사>/<SPC>) - 주면 약정서(영구조서 PDF)를 읽어 빈칸 채움(OCR, 캐시 씀)")
    ap.add_argument("--alias", help="{SPC 이름: 'SPC-n'} json - 보고용 이름 가림")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    assign = json.load(open(a.assign, encoding="utf-8")) if a.assign else None
    alias = json.load(open(a.alias, encoding="utf-8")) if a.alias else None
    found = latest_b(a.work)
    if a.spc_root and os.environ.get("SPC_MASTER_NOB", "1") != "0":
        import settings
        want = set(alias) if alias else None
        for r_ in a.spc_root:
            for p_ in glob.glob(os.path.join(glob.escape(r_), "*", "*")):
                spc_ = os.path.basename(p_)
                if not os.path.isdir(p_) or spc_ in found:
                    continue
                if (want is not None and spc_ in want) or (want is None and load_settings(spc_)[1]):
                    found[spc_] = ("B 없음", None)
    ms = []
    for spc, (per, p) in sorted(found.items()):
        try:
            m = build(spc, per, p, assign)
            if a.spc_root:
                f = next((x for x in (spc_folder(r_, spc) for r_ in a.spc_root) if x), None)
                if f:
                    enrich_contracts(m, f)
            ms.append(m)
        except Exception as e:
            print(f"[실패] {(alias or {}).get(spc, spc)} {per}: {str(e)[:100]}")
    write(ms, a.out, alias)
    tot = [0, 0, 0, 0]
    for m in ms:
        b = blanks(m)
        tot = [x + y for x, y in zip(tot, b)]
        print(f"{(alias or {}).get(m['spc'], m['spc'])}\t{m['per']}\t빈칸 ①{b[0]} ②{b[1]} ③{b[2]} ④{b[3]} = {sum(b)}\t(② {len(m['t2'])}줄 · ③ {len(m['t3'])}줄" + (f" · 약정서 조항 {m['contract_terms']}개·채운 칸 {m['contract_filled']}" if "contract_terms" in m else "") + ")")
    from collections import Counter
    dc = Counter(d.get("결과") or "조항 있음" for m in ms for d in m.get("diag", []))
    if dc:
        print("진단(조항 → 칸): " + " · ".join(f"{k} {v}" for k, v in dc.most_common()))
    print(f"합계 {len(ms)}곳 · 빈칸 ①{tot[0]} ②{tot[1]} ③{tot[2]} ④{tot[3]} = {sum(tot)} → {a.out}")

if __name__ == "__main__":
    main()
