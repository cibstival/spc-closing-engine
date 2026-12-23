
""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

def b_fees(b_path):
    import openpyxl
    ws = openpyxl.load_workbook(b_path, data_only=True)["계약조건"]
    hr = next((r for r in range(1, 40) if str(ws.cell(r, 1).value or "").startswith("항목")), None)
    out = []
    if not hr:
        return out
    for r in range(hr + 1, hr + 60):
        it = ws.cell(r, 1).value
        if not it or str(it).startswith("③"):
            break
        out.append({"항목": str(it), "근거": ws.cell(r, 3).value, "금액": ws.cell(r, 5).value, "주기": ws.cell(r, 6).value,
                    "선후취": ws.cell(r, 7).value, "기준": ws.cell(r, 8).value, "비고": ws.cell(r, 10).value})
    return out

def check(spc_dir, b_path, terms=None):
    import contract_ocr, convert_B as cb
    if terms is None:
        terms = [t for t in contract_ocr.contract_terms(spc_dir) if "오류" not in t]
    out = []
    for f in b_fees(b_path):
        if f["기준"] not in ("계약주기",):
            continue
        t = cb.match_term(f["항목"], terms)
        if not t:
            continue
        src = f"{t['계약서'][:30]} {t['조항']}"
        cyc = t.get("주기")
        if isinstance(cyc, int) and cyc > 0 and f["주기"] and int(f["주기"]) != cyc:
            out.append(("수수료", f"{f['항목']} 지급주기", f"{int(f['주기'])}개월", f"{cyc}개월", src))
        ca, ba = t.get("금액"), f.get("금액")
        if ca and isinstance(ba, (int, float)) and ba and not any(abs(ba - ca * k) <= 1 for k in (1, 1.1)):
            out.append(("수수료", f"{f['항목']} 금액", f"{ba:,.0f}", f"{ca:,.0f}" + (f"(부가세 {t['부가세']})" if t.get("부가세") else ""), src))
        if t.get("선후취") and f["선후취"] and t["선후취"] != f["선후취"]:
            out.append(("수수료", f"{f['항목']} 선/후취", f["선후취"], t["선후취"], src))
    return out

if __name__ == "__main__":
    for x in check(sys.argv[1], sys.argv[2]):
        print(" | ".join(map(str, x)))
