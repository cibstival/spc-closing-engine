
""
import re, datetime as dt
import openpyxl
from read_model import _d, _n, _row, nm

SHEET = re.compile(r"\d{6}.*자금판")

def detect(path):
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = [ws.title for ws in wb.worksheets]
        wb.close()
        return sum(1 for n in names if SHEET.search(nm(n))) >= 2
    except Exception:
        return False

def _family(item):
    n = nm(item).upper()
    if "전단채" in n or "전자단기" in n:
        return "전자단기사채"
    if "CP" in n or "ABCP" in n or "기업어음" in n:
        return "유동화기업어음"
    return None

def _blocks(rows):
    ""
    hi = next((i for i, r in enumerate(rows[:12]) if any(nm(v) == "Cash-In" for v in r)
               and any(nm(v) == "Cash-Out" for v in r)), None)
    if hi is None:
        return []
    H = [nm(v) for v in rows[hi]]
    cin, cout = H.index("Cash-In"), H.index("Cash-Out")
    cdate = next((j for j, h in enumerate(H) if h == "날짜"), cin - 1)
    out, day = [], None
    for r in rows[hi + 2:]:
        if any(isinstance(v, str) and re.match(r"^\s*\d+\.\s", v) for v in r[:3]) and day:
            break
        d = _d(r[cdate]) if cdate < len(r) else None
        day = d or day
        if not day:
            continue
        for io, c in (("유입", cin), ("유출", cout)):
            it = r[c] if c < len(r) else None
            amt = _n(r[c + 1]) if c + 1 < len(r) else None
            who = r[c + 2] if c + 2 < len(r) else None
            if isinstance(it, str) and it.strip() and amt:
                out.append((day, io, it.strip(), amt, who))
    return out

def read(path, cutoff=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    ev, seen = [], set()
    for ws in wb.worksheets:
        if not SHEET.search(nm(ws.title)):
            continue
        for e in _blocks([list(r) for r in ws.iter_rows(values_only=True)]):
            k = (e[0], e[1], nm(e[2]), round(e[3]))
            if k not in seen:
                seen.add(k)
                ev.append(e)
    ev.sort(key=lambda e: e[0])
    out, memo = [], []

    issues = []
    used = set()
    for i, (d, io, it, amt, who) in enumerate(ev):
        fam = _family(it)
        if io == "유입" and fam and "인수대금" in nm(it):
            red = next(((j, e) for j, e in enumerate(ev) if j > i and j not in used and e[1] == "유출"
                        and _family(e[2]) == fam and "상환" in nm(e[2]) and e[3] >= amt), None)
            out.append(_row("유입", fam, "원금", d, amt, 구분=f"{it} (할인 발행 순액)"))
            if red:
                j, (d2, _, it2, amt2, _) = red
                used.add(j)
                out.append(_row("유입", fam, "원금", d, amt2 - amt, 구분="할인액(액면 − 인수대금) 총액 환원"))
                out.append(_row("유출", fam, "이자", d, amt2 - amt, 대상금액=amt2, 시작=d, 종료=d2,
                                구분=f"할인이자(선취) {d:%Y-%m-%d}~{d2:%Y-%m-%d}"))
                out.append(_row("유출", fam, "원금", d2, amt2, 구분=it2))
                issues.append((d, d2))
            else:
                memo.append(f"{d:%Y-%m-%d} {it} {amt:,.0f}: 짝이 되는 상환 줄 없음 - 할인이자 미산정")
    for j, (d, io, it, amt, who) in enumerate(ev):
        fam = _family(it)
        if fam and ("인수대금" in nm(it) or ("상환" in nm(it) and j in used)):
            continue
        n = nm(it)
        if fam and "상환" in n:
            out.append(_row(io, fam, "원금", d, amt, 구분=it + "(짝 없는 상환)"))
        elif "구상채권" in n or "공사비" in n:
            out.append(_row(io, "구상채권", "원금", d, amt, 구분=it))
        elif "수수료" in n or "보수" in n or "부대비용" in n:
            per = next(((s, e) for s, e in issues if s == d), None)
            if re.search(r"부대비용|등록|송금|예탁", n):
                per = None
            name = re.sub(r"\(\d+\)$", "", it).strip()
            if per:
                out.append(_row(io, name, "수수료", d, amt, 시작=per[0], 종료=per[1], 구분=f"{it} - 발행 회차 기간 안분"))
            else:
                out.append(_row(io, name, "수수료", d, amt, 구분=it))
        else:
            kind = "세금" if re.search(r"원천세|법인세|지방세|국세", n) else "기타"
            out.append(_row(io, it, "기타" if kind == "세금" else kind, d, amt, 구분=it))
    return {"rows": out, "ic": [], "tranches": [], "memo": memo}
