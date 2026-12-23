
""
import os, re
import openpyxl
from openpyxl.utils import column_index_from_string
import xlcalc

nm = lambda s: re.sub(r"\s", "", str(s)) if s is not None else ""
NUM = (int, float)
TAX_KEY = lambda v: re.sub(r"[\s&및.·]", "", str(v)) if v is not None else ""
GANA = ["가.", "나.", "다.", "라.", "마.", "바.", "사.", "아.", "자.", "차.", "카.", "타.", "파.", "하."]
INPUT_RGB = "CCEFFC"

def _zero(v):
    return not isinstance(v, NUM) or isinstance(v, bool) or abs(v) < 0.5

def _merged(ws):
    s = set()
    for rg in ws.merged_cells.ranges:
        for r in range(rg.min_row, rg.max_row + 1):
            for c in range(rg.min_col, rg.max_col + 1):
                s.add((r, c))
    return s

def _is_input_fill(cell):
    try:
        rgb = cell.fill.fgColor.rgb if cell.fill and cell.fill.fill_type == "solid" else None
        return isinstance(rgb, str) and rgb.upper().endswith(INPUT_RGB)
    except Exception:
        return False

def tidy_A(path):
    ""
    wf = openpyxl.load_workbook(path)
    wv = openpyxl.load_workbook(path, data_only=True)
    V = lambda sh, r, c: wv[sh].cell(r, c).value
    for sh in ("BS", "IS"):
        ws, n = wf[sh], 0
        for r in range(11, 300):
            a, b = V(sh, r, 1), V(sh, r, 2)
            if isinstance(b, str) and b.strip():
                n = 0
            if isinstance(a, NUM):
                if _zero(V(sh, r, 5)) and _zero(V(sh, r, 7)):
                    ws.row_dimensions[r].hidden = True
                else:
                    n += 1
                    ws.cell(r, 2).value = n
    cf, n = wf["CF"], 0
    for r in range(10, 200):
        c2, c3 = V("CF", r, 2), V("CF", r, 3)
        if isinstance(c2, str) and c2.strip() in ("1.", "2."):
            n = 0
        if isinstance(c3, str) and c3.strip().endswith(".") and len(c3.strip()) <= 3:
            if _zero(V("CF", r, 6)) and _zero(V("CF", r, 8)):
                cf.row_dimensions[r].hidden = True
            else:
                cf.cell(r, 3).value = GANA[n] if n < len(GANA) else ""
                n += 1
    nt = wf["주석"]
    mg = _merged(nt)
    for r in range(5, 500):
        if isinstance(V("주석", r, 1), NUM) and all(_zero(V("주석", r, c)) for c in (3, 4, 5, 6)):
            nt.row_dimensions[r].hidden = True
        elif (_is_input_fill(nt.cell(r, 2)) and (r, 2) not in mg
              and all(V("주석", r, c) in (None, "") for c in range(2, 10))):
            nt.row_dimensions[r].hidden = True
    wk, r = wf["CF_작업용"], 4
    while isinstance(V("CF_작업용", r, 1), NUM):
        if all(_zero(V("CF_작업용", r, c)) for c in (7, 8, 9)):
            wk.row_dimensions[r].hidden = True
        r += 1
    tb, r = wf["정산표"], 5
    while V("정산표", r, 2) not in (None, ""):
        if all(_zero(V("정산표", r, c)) for c in (3, 4, 5, 6, 11)):
            tb.row_dimensions[r].hidden = True
        r += 1
    tb.column_dimensions.group("H", "P", outline_level=1, hidden=True)
    hj, r = wf["합잔"], 8
    while V("합잔", r, 1) not in (None, ""):
        if all(_zero(V("합잔", r, c)) for c in (2, 3, 5, 6)):
            hj.row_dimensions[r].hidden = True
        r += 1
    wf.save(path)

def _find(ws, *labels, rows=15, cols=15):
    for r in range(1, rows):
        vals = [nm(ws.cell(r, c).value) for c in range(1, cols)]
        if all(l in vals for l in labels):
            return r, vals
    raise ValueError(f"표준양식 {ws.title}: 머리글 {labels} 없음")

def A(out, std_codes):
    ""
    xlcalc.recalc_inplace(out)
    tidy_A(out)
    xlcalc.recalc_inplace(out)
    wb = openpyxl.load_workbook(out, data_only=True)
    tb = wb["정산표"]
    r0, h = _find(tb, "코드", "기말(차+)")
    cc, cj = h.index("코드") + 1, h.index("기말(차+)") + 1
    close = {int(tb.cell(r, cc).value): tb.cell(r, cj).value for r in range(r0 + 1, r0 + 1 + len(std_codes))}
    chk = wb["검증"]
    r0, h = _find(chk, "항목", "결과")
    ci, cd, cr = h.index("항목") + 1, h.index("차이") + 1, h.index("결과") + 1
    checks, overall, r = [], None, r0 + 1
    while chk.cell(r, ci).value:
        if nm(chk.cell(r, ci).value) == "종합":
            overall = chk.cell(r, cr).value
            break
        checks.append((chk.cell(r, ci).value, chk.cell(r, cd).value, chk.cell(r, cr).value))
        r += 1
    isw = wb["IS"]
    ni = ni_prev = None
    for r in range(1, 120):
        for c in range(1, 6):
            if nm(isw.cell(r, c).value) == "당기순손익":
                nums = [isw.cell(r, x).value for x in range(c + 1, 10)
                        if isinstance(isw.cell(r, x).value, NUM)]
                ni, ni_prev = (nums + [None, None])[:2]
    cfw, cf_sec = wb["CF"], {}
    for r in range(10, 200):
        a = cfw.cell(r, 1).value
        if isinstance(a, str) and a.startswith(("Ⅰ", "Ⅱ", "Ⅲ")):
            cf_sec["영업" if "영업" in a else "투자" if "투자" in a else "재무"] = cfw.cell(r, 7).value
    tx, nt = wb["세무조정"], wb["주석"]
    tax = {"cf": cf_sec, "note_gap": []}
    for r in range(1, 400):
        for c in range(5, 12):
            v = nt.cell(r, c).value
            if isinstance(v, str) and ("재무상태표와 차이" in v or "비고가 상환이 아닌" in v):
                tax["note_gap"].append(f"{nt.cell(r - 1, 2).value or ''} {v.replace('← ', '')}".strip())
    for r in range(1, 60):
        k = TAX_KEY(tx.cell(r, 1).value)
        if k in ("각사업연도소득금액", "과세표준"):
            tax["소득" if k.startswith("각") else "과표"] = tx.cell(r, 3).value
    return close, checks, overall, ni, ni_prev, tax

def B(out, sum0):
    ""
    from collections import OrderedDict
    xlcalc.recalc_inplace(out)
    wb = openpyxl.load_workbook(out, data_only=True)
    d = wb["결산보정"]
    res = OrderedDict()
    for r in range(sum0, sum0 + 5):
        res[d.cell(r, 2).value] = [d.cell(r, c).value for c in range(3, 10)]
    v, checks = wb["검증"], []
    for r in range(6, 40):
        k = v.cell(r, 1).value
        if not k:
            break
        checks.append((k, v.cell(r, 2).value, v.cell(r, 3).value))
    return res, checks

def D(out, leads, lead_row0):
    ""
    xlcalc.recalc_inplace(out)
    wb = openpyxl.load_workbook(out, data_only=True)
    v, checks = wb["검증"], []
    for r in range(6, 19):
        k = v.cell(r, 1).value
        if not k:
            break
        checks.append((k, v.cell(r, 2).value, v.cell(r, 3).value))
    lead = {}
    for sheet in leads.values():
        ws, r = wb[sheet], lead_row0
        while isinstance(ws.cell(r, 1).value, NUM) and not isinstance(ws.cell(r, 1).value, bool):
            lead[int(ws.cell(r, 1).value)] = (ws.cell(r, 4).value or 0, ws.cell(r, 8).value or 0)
            r += 1
    return checks, lead
