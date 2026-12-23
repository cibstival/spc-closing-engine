
""
import openpyxl, re

nm = lambda s: re.sub(r"\s", "", str(s or ""))

def detect(path):
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets[:3]:
            for r in ws.iter_rows(max_row=15, values_only=True):
                H = {nm(x) for x in r}
                if "거래일" in H and "계산시작일" in H and ("금액구분" in H or "유동화거래ID" in H):
                    return True
    finally:
        wb.close()
    return False

def read_folder(paths, cutoff):
    import convert_B as cb
    seen, rows = set(), []
    for f in sorted(paths):
        for x in cb.read_bank(f):
            key = x.get("ID") or (x.get("거래일"), x.get("항목"), x.get("금액구분"), x.get("금액"), x.get("회차"))
            if key in seen:
                continue
            seen.add(key)
            for k in ("거래일", "시작", "종료"):
                x[k] = cb.to_dt(x.get(k))
            rows.append(x)
    cb.infer_items(rows)
    for x in rows:
        if not x.get("항목") and x.get("거래구분"):
            g = str(x["거래구분"])
            x["항목"] = f"{g}_{x['상대처']}" if x.get("상대처") and "수수료" in g else g
            if "자본금" not in g:
                x["금액구분"] = "기타"
    return {"rows": rows, "ic": [], "tranches": [], "memo": []}
