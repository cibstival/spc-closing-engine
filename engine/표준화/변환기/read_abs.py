
""
import re, datetime as dt
import openpyxl
from read_model import _d, _n, _hdr, _col, _row, nm

def _find_sheet(wb, *words):
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        if _hdr(rows, *words) is not None:
            return rows
    return None

def _label_value(rows, label, start_col=0, end_col=None, kind="num"):
    for r in rows[:15]:
        for j in range(start_col, min(len(r), end_col or len(r))):
            if nm(r[j]).startswith(nm(label)):
                for v in r[j + 1:(end_col or len(r))]:
                    if kind == "num" and _n(v) is not None:
                        return v
                    if kind == "date" and _d(v):
                        return _d(v)
    return None

def read_abs(path, cutoff=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    out, memo, tranches = [], [], []

    L = _find_sheet(wb, "이자개시일", "이자종료일", "이자지급일", "이자금액")
    loan = None
    if L is not None and _label_value(L, "대출이자율") is not None:
        face, rate = _label_value(L, "대출(발행)금액"), _label_value(L, "대출이자율")
        xfer = _label_value(L, "유동화자산 양도일", kind="date")
        lmat = _label_value(L, "대출만기일", kind="date")
        h = _hdr(L, "이자개시일", "이자종료일", "이자지급일")
        H = L[h]
        cs, ce, cp, ca = _col(H, "이자개시일"), _col(H, "이자종료일"), _col(H, "이자지급일"), _col(H, "이자금액")
        xfer_int = None
        for r in L[:h + 12]:
            for j, x in enumerate(r):
                if "양도시기간이자" in nm(x):
                    xfer_int = next((_n(v) for v in r[j + 1:] if _n(v) and _n(v) > 1000), None)
        loan = {"이름": "대출채권", "액면": face, "금리": rate}
        if xfer:
            out.append(_row("유출", "대출채권", "원금", xfer, face, 구분="유동화자산 양수"))
        if lmat:
            out.append(_row("유입", "대출채권", "원금", lmat, face, 구분="만기 회수"))
        for r in L[h + 1:]:
            s, e, p, a = _d(r[cs]), _d(r[ce]), _d(r[cp]), _n(r[ca])
            if not (s and e and a):
                continue
            if xfer and e <= xfer:
                continue
            if xfer and s < xfer:
                a = xfer_int or int(a * (e - xfer).days / (e - s).days)
                s, p = xfer, xfer
                memo.append(f"대출이자 {e:%Y-%m-%d} 회차: 양도일 {xfer:%Y-%m-%d}부터 {a:,.0f}(양도시 기간이자)")
            out.append(_row("유입", "대출채권", "이자", p, a, 대상금액=face, 금리=rate * 100, 시작=s, 종료=e,
                            구분="이자(선취)"))

    A = None
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        hh = _hdr(rows, "회차", "이자개시일", "이자지급일(후급)")
        if hh is not None:
            A, ha = rows, hh
            break
    if A is not None:
        H = A[ha]
        starts = [j for j, x in enumerate(H) if nm(x) == "회차"]
        for k, j0 in enumerate(starts):
            j1 = starts[k + 1] if k + 1 < len(starts) else len(H)
            seg = lambda c: _col(H[j0:j1], c)
            cs, ce, cp, ca = (j0 + seg("이자개시일"), j0 + seg("이자종료일"), j0 + seg("이자지급일"), j0 + seg("이자금액"))
            face = _label_value(A, "ABS 발행금액", j0, j1)
            rate = _label_value(A, "ABS 발행이자율", j0, j1)
            iss = _label_value(A, "ABS 발행일", j0, j1, "date")
            mat = _label_value(A, "ABS 만기일", j0, j1, "date")
            lab = next((str(r[j]).split(":")[0].strip() for r in A[:ha] for j in range(j0, min(j1, len(r)))
                        if isinstance(r[j], str) and "회차" in r[j] and ":" in r[j]), f"{k + 1}")
            name = f"사채({lab})" if len(starts) > 1 else "사채"
            if not (face and rate and iss and mat):
                continue
            tranches.append([name, face, iss, mat, rate, 1, None])
            out.append(_row("유입", name, "원금", iss, face, 구분="발행"))
            out.append(_row("유출", name, "원금", mat, face, 구분="상환"))
            first = None
            for r in A[ha + 1:]:
                s, e, p, a = _d(r[cs]), _d(r[ce]), _d(r[cp]), _n(r[ca])
                if not (s and e and a):
                    continue
                first = first or e
                out.append(_row("유출", name, "이자", p or e, a, 대상금액=face, 금리=rate * 100, 시작=s, 종료=e,
                                구분="이자(후급)"))
            tranches[-1][6] = first
            tranches[-1][5] = 1

    C = None
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        for i, r in enumerate(rows):
            if nm(r[1] if len(r) > 1 else "") == "Date" and any("사채발행대금" in nm(x) or "ABS원리금" in nm(x) for x in r):
                C, hc = rows, i
                break
        if C:
            break
    if C:
        top, sub = C[hc - 1], C[hc]
        cdate = _col(sub, "Date")
        SKIP = ("ABS원리금", "양수도대금", "대출원금", "사채발행대금", "대출이자", "Cash", "Balance", "합계", "상환",
                "수익안분", "기초누적", "순현금", "이자유보", "가능액", "잔액")
        for j in range(cdate + 1, len(sub)):
            name = (nm(top[j]) if j < len(top) else "") + (nm(sub[j]) or "")
            if not name or any(s in name for s in SKIP) or not re.search(r"수수료|비용|자문|배분|보수", name):
                continue
            name = name.replace("SPC설립및청산비용", "SPC설립·청산비용")
            for r in C[hc + 2:]:
                d_, v = _d(r[cdate]) if cdate < len(r) else None, _n(r[j]) if j < len(r) else None
                if d_ and v and v > 0:
                    kind = "기타" if "반환" in name else "수수료"
                    out.append(_row("유출", name, kind, d_, v, 구분="모델 현금흐름"))
    return out, tranches, loan, memo

def author_initial(path):
    ""
    wb = openpyxl.load_workbook(path, data_only=True)
    issue, init = [], []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]

        h = _hdr(rows, "지급일자", "금액", "내역")
        if h is not None:
            H = rows[h]
            for j in [j for j, x in enumerate(H) if nm(x) == "지급일자"]:
                for r in rows[h + 1:h + 20]:
                    d_, a, t = (_d(r[j]) if j < len(r) else None), (_n(r[j + 1]) if j + 1 < len(r) else None), \
                        (r[j + 2] if j + 2 < len(r) else None)
                    if isinstance(r[j], str) and "합계" in r[j]:
                        break
                    if a and (d_ or isinstance(r[j], str)):
                        issue.append((str(t or "").strip(), d_ or _d(str(r[j])) or r[j], a))

        for i, r in enumerate(rows):
            if not any(isinstance(x, str) and "초기" in x and re.match(r"^\s*\d+\.", x) for x in r[:2]):
                continue
            hh = _hdr(rows[i:i + 4], "구분")
            if hh is None:
                continue
            H = rows[i + hh]
            ci = _col(H, "구분")
            ca = _col(H, "발행금액", "지급액", "총수수료비용", "수수료지급액")
            cs = _col(H, "기산일", "발행일", "수수료계산기간")
            ce = _col(H, "종기일", "만기일")
            if ce is None and cs is not None:
                ce = cs + 1

            wide = ci + 1 < len(H) and H[ci + 1] in (None, "")
            for r2 in rows[i + hh + 1:i + hh + 25]:
                name = r2[ci] if ci < len(r2) else None
                if wide and ci + 1 < len(r2) and isinstance(r2[ci + 1], str) and r2[ci + 1].strip():
                    name = r2[ci + 1]
                if not name or nm(name) == "합계":
                    break
                a = _n(r2[ca]) if ca is not None and ca < len(r2) else None
                if a:
                    init.append((str(name).strip(), a, _d(r2[cs]) if cs is not None else None,
                                 _d(r2[ce]) if ce is not None and ce < len(r2) else None))
    return issue, init

def detect(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ok = any(any("이자지급일(후급)" in nm(v) for r in ws.iter_rows(max_row=20, values_only=True) for v in r)
                 for ws in wb.worksheets[:12])
        wb.close()
        return ok
    except Exception:
        return False

def read(path, cutoff=None):
    rows, tranches, loan, memo = read_abs(path, cutoff)
    return {"rows": rows, "ic": [], "tranches": tranches, "memo": memo}
