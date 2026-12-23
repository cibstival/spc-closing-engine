
""
import os, sys, datetime as dt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

def _d(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v)[:10])
    except Exception:
        return None

def b_terms(b_path):
    import openpyxl
    wb = openpyxl.load_workbook(b_path, data_only=True)
    trs, assets = [], []
    if "사할차상각" in wb.sheetnames:
        s = wb["사할차상각"]
        hr = next((r for r in range(1, 20) if s.cell(r, 1).value == "구분"), None)
        if hr:
            for r in range(hr + 1, hr + 30):
                v = [s.cell(r, c).value for c in range(1, 8)]
                if not v[0] or not isinstance(v[1], (int, float)):
                    if v[0] and str(v[0]).startswith("합"):
                        break
                    continue
                trs.append({"이름": str(v[0]), "발행금액": v[1], "발행일": _d(v[2]), "만기일": _d(v[3]),
                            "표면이율": v[4], "이자주기_개월": v[5], "첫이자지급일": _d(v[6])})
    if "자금판" in wb.sheetnames:
        m = wb["자금판"]
        for r in range(8, 20):
            lab = m.cell(r, 5).value
            if lab and str(lab).startswith("유동화자산"):
                assets.append({"이름": str(lab), "대출금액": m.cell(r, 7).value, "이율": m.cell(r, 8).value,
                               "만기일": _d(m.cell(r, 10).value)})
    return trs, assets

def check(spc_dir, b_path):
    import contract_parse as cp
    trs, assets = b_terms(b_path)
    out = []
    bonds = cp.bond_terms(spc_dir)
    import re
    for t in trs:
        same = [c for c in bonds if c.get("발행금액") and abs(c["발행금액"] - t["발행금액"]) < 1]
        tag = re.search(r"\d+-\d+", t["이름"])
        hit = next((c for c in same if tag and tag.group(0) in c["파일"]), None) or (same[0] if len(same) == 1 else None)
        if not hit:
            continue
        floating = bool(hit.get("금리")) or (hit.get("표면이율") or 1) < 0.005
        for k in ("발행일", "만기일", "첫이자지급일"):
            a, b = t.get(k), _d(hit.get(k))
            if k in ("만기일", "첫이자지급일") and b and t.get("발행일") and b <= t["발행일"]:
                continue
            if a and b and a != b:
                out.append(("사채", f"{t['이름']} {k}", a.isoformat(), b.isoformat(), hit["파일"]))
        if not floating and hit.get("표면이율") and t.get("표면이율") is not None and abs(hit["표면이율"] - t["표면이율"]) > 1e-6:
            out.append(("사채", f"{t['이름']} 표면이율", f"{t['표면이율']:.4%}", f"{hit['표면이율']:.4%}", hit["파일"]))
        if hit.get("이자주기_개월") and t.get("이자주기_개월") and int(hit["이자주기_개월"]) != int(t["이자주기_개월"]):
            out.append(("사채", f"{t['이름']} 이자주기", f"{t['이자주기_개월']}개월", f"{hit['이자주기_개월']}개월", hit["파일"]))
    if assets:
        loans = cp.loan_terms(spc_dir, bonds)
        for a in assets:
            hit = next((L for L in loans if L.get("대출금액") and a.get("대출금액") and abs(L["대출금액"] - a["대출금액"]) < 1), None)
            if not hit:
                continue
            if hit.get("이율") and a.get("이율") and abs(hit["이율"] - a["이율"]) > 1e-6:
                out.append(("대출", f"{a['이름']} 이율", f"{a['이율']:.4%}", f"{hit['이율']:.4%}", hit["파일"]))
            if hit.get("만기일") and a.get("만기일") and _d(hit["만기일"]) != a["만기일"] and not hit.get("만기일_근거"):
                out.append(("대출", f"{a['이름']} 만기일", a["만기일"].isoformat(), hit["만기일"], hit["파일"]))
    return out

if __name__ == "__main__":
    for x in check(sys.argv[1], sys.argv[2]):
        print(" | ".join(map(str, x)))
