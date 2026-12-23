
""
import re, datetime as dt
import openpyxl
from read_model import _d, _n, _row, nm

FEE_ANNUAL = ("업무수탁", "자산관리", "세무기장감사", "세무기장")
ISSUE = ("ABS발행비용", "발행비용", "신용평가", "자산실사", "인수수수료", "표준코드")

def _rows(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]

def _label(rows, *labels):
    for r in rows[:12]:
        if r and nm(r[0]) in [nm(l) for l in labels] and len(r) > 1:
            return r[1]
    return None

def _hdr_idx(rows, *words):
    for i, r in enumerate(rows[:40]):
        H = [nm(x) for x in r]
        if all(any(w == h or w in h for h in H) for w in words):
            return i, H
    return None, None

def _col(H, *ws_, exact=False):
    for w in ws_:
        for j, h in enumerate(H):
            if (h == w) if exact else (w in h):
                return j
    return None

def _add_months(d, n):
    import calendar
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    return d.replace(year=y, month=m + 1, day=min(d.day, calendar.monthrange(y, m + 1)[1]))

def detect(path):
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        hit = 0
        for ws in wb.worksheets[:8]:
            for r in ws.iter_rows(max_row=12, max_col=10, values_only=True):
                if any("실제이자기산일" in nm(v) for v in r):
                    hit += 1
                    break
        wb.close()
        return hit >= 2
    except Exception:
        return False

def read(path, cutoff=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    out, ic, memo, tranches = [], [], [], []
    loan = abs_ = None
    for ws in wb.worksheets:
        R = _rows(ws)
        i, H = _hdr_idx(R, "실제이자기산일", "이자금액")
        if i is None:
            continue
        cs, ce, ca = _col(H, "실제이자기산일"), _col(H, "실제이자기말일"), _col(H, "이자금액")
        if _label(R, "대출금액") is not None:
            loan = {"rows": R[i + 1:], "cs": cs, "ce": ce, "ca": ca, "face": _label(R, "대출금액"),
                    "rate": _label(R, "대출금리"), "open": _d(_label(R, "기표일")), "mat": _d(_label(R, "만기일"))}
        elif _label(R, "발행금액") is not None:
            abs_ = {"rows": R[i + 1:], "cs": cs, "ce": ce, "ca": ca, "face": _label(R, "발행금액"),
                    "rate": _label(R, "발행금리"), "iss": _d(_label(R, "발행일")), "mat": _d(_label(R, "만기일"))}
    if not (loan and abs_):
        return {"rows": [], "ic": [], "tranches": [], "memo": ["스케줄 시트 없음"]}
    iss = abs_["iss"]

    for r in loan["rows"]:
        s, e, a = _d(r[loan["cs"]]), _d(r[loan["ce"]]), _n(r[loan["ca"]])
        if not (s and e and a and e > s):
            continue
        if iss and e <= iss:
            memo.append(f"대출이자 {s:%Y-%m-%d}~{e:%Y-%m-%d} {a:,.0f}: ABS 발행(양수) 전 기존 대주 몫 - 제외")
            continue
        out.append(_row("유입", "대출채권", "이자", s, a, 대상금액=loan["face"], 금리=(loan["rate"] or 0) * 100,
                        시작=s, 종료=e, 구분="이자(선취)"))

    name = "유동화사채(ABS)"
    first = None
    for r in abs_["rows"]:
        s, e, a = _d(r[abs_["cs"]]), _d(r[abs_["ce"]]), _n(r[abs_["ca"]])
        if not (s and e and a and e > s):
            continue
        first = first or e
        out.append(_row("유출", name, "이자", e, a, 대상금액=abs_["face"], 금리=(abs_["rate"] or 0) * 100,
                        시작=s, 종료=e, 구분="이자(후급)"))
    tranches.append([name, abs_["face"], iss, abs_["mat"], abs_["rate"], 1,
                     _d(abs_["rows"][0][abs_["ce"]]) if abs_["rows"] else None])

    for ws in wb.worksheets:
        R = _rows(ws)
        top = next((k for k, r in enumerate(R) if r and nm(r[0]) == "날짜" and any("CASH" in nm(x).upper() for x in r)), None)
        if top is None:
            continue
        T, S = R[top], R[top + 1]
        side, grp = {}, None
        for j in range(len(S)):
            g = nm(T[j]).upper() if j < len(T) else ""
            if "CASH-IN" in g or "CASHIN" in g:
                grp = "유입"
            elif "CASH-OUT" in g or "CASHOUT" in g:
                grp = "유출"
            elif "유동화비용" in g:
                grp = "비용세부"
            elif g:
                grp = None
            side[j] = grp
        for r in R[top + 2:]:
            d = _d(r[0])
            if not d:
                continue
            for j, h in enumerate(S):
                hn, v = nm(h), (_n(r[j]) if j < len(r) else None)
                if not hn or not v or side.get(j) is None or "합계" in hn or "소계" in hn:
                    continue
                if hn in ("대출이자", "ABS이자", "기타유동화비용"):
                    continue
                g = side[j]
                if g == "유입":
                    if "ABS인수대금" in hn:
                        out.append(_row("유입", name, "원금", d, v, 구분="ABS 발행"))
                    elif "대출상환" in hn:
                        out.append(_row("유입", "대출채권", "원금", d, v, 구분="대출 상환"))
                    elif "취급수수료" in hn:
                        out.append(_row("유입", "취급수수료", "수수료", d, v, 구분="모델 CF", 초기=True))
                    else:
                        out.append(_row("유입", str(h).strip(), "기타", d, v, 구분="모델 CF"))
                elif g == "유출":
                    if "양수도" in hn:
                        out.append(_row("유출", "대출채권", "원금", d, v, 구분="양수도 대금"))
                    elif "ABS원금" in hn:
                        out.append(_row("유출", name, "원금", d, v, 구분="ABS 상환"))
                    elif "추가자산관리" in hn:
                        out.append(_row("유출", "추가자산관리수수료", "수수료", d, v, 구분="모델 CF"))
                    elif "발행제비용" in hn or "인수수수료" in hn:
                        out.append(_row("유출", str(h).strip(), "수수료", d, v, 구분="모델 CF", 초기=True))
                    else:
                        out.append(_row("유출", str(h).strip(), "기타", d, v, 구분="모델 CF"))
                elif g == "비용세부":
                    item = str(h).strip()
                    if any(k in hn for k in FEE_ANNUAL):

                        e_ = min(_add_months(d, 12), abs_["mat"]) if abs_["mat"] else _add_months(d, 12)
                        out.append(_row("유출", item + "수수료" if "수수료" not in item else item, "수수료", d, v,
                                        시작=d, 종료=e_, 구분="모델 CF(연 선급)"))
                    else:
                        out.append(_row("유출", item, "수수료", d, v, 구분="모델 CF(유동화비용)", 초기=True))
        break

    for x in [x for x in out if x["항목"] == "취급수수료"]:
        pass
    tot = sum(x["금액"] for x in out if x["항목"] == "취급수수료")
    if tot:
        d0 = min(x["거래일"] for x in out if x["항목"] == "취급수수료")
        ic.append(["취급수수료 수취", d0, tot, "선수(딜기간)", loan["open"], loan["mat"], "수협 ABS CF 취급수수료(유동화비용·SPC)"])

    for ws in wb.worksheets:
        R = _rows(ws)
        i, H = _hdr_idx(R, "구분", "항목", "총비용")
        if i is None:
            continue
        ci, ct = _col(H, "항목"), _col(H, "총비용")
        sec = None
        for r in R[i + 1:]:
            if r[0]:
                sec = nm(r[0])
            if sec and "초기" not in sec:
                break
            it, a = r[ci], _n(r[ct])
            if not it or not a or "계" in nm(it):
                continue
            n = nm(it)
            if any(k in n for k in FEE_ANNUAL):
                continue
            if any(k in n for k in ISSUE):
                ic.append([str(it).strip(), iss, a, "사할차", None, None, "수협 유동화비용표(초기비용)"])
            elif "인지세" in n:
                ic.append([str(it).strip(), iss, a, "당기비용", None, None, "수협 유동화비용표(초기비용)"])
            else:
                ic.append([str(it).strip(), iss, a, "선급(딜기간)", iss, abs_["mat"], "수협 유동화비용표(초기비용)"])
        break
    return {"rows": out, "ic": ic, "tranches": tranches, "memo": memo}
