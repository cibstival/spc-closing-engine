
""
import os, re, datetime as dt
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName

FONT = "맑은 고딕"
NAVY = "FF2E3192"
SKY = PatternFill("solid", fgColor="FF99DEF9")
SKY_L = PatternFill("solid", fgColor="FFCCEFFC")
GREY = PatternFill("solid", fgColor="FFF2F2F2")
th = Side(style="thin")
BOX = Border(left=th, right=th, top=th, bottom=th)
TOT = Border(top=th, bottom=Side(style="double"))
ACC = '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-'
DATE, PCT = "yyyy-mm-dd", "0.00%"
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
nm = lambda s: re.sub(r"\s", "", str(s)) if s is not None else ""

INC_CODES = (501, 505, 509, 512)
EXP_CODES = (601, 602, 605, 606, 607, 619, 702)
FEE_CODES = (603,)
FEE_RE = re.compile(r"수수료|보수|자문|배분|청산|설립|감사|기장|신용평가|비용")
IRS_RE = re.compile(r"스왑|IRS", re.I)

def judge(ref):
    ""
    return (f'=IF(ABS(N({ref}))<=1,"일치",IF(N(수행중요성)=0,"중요성 입력 필요",'
            f'IF(ABS(N({ref}))<=N(수행중요성),"수행중요성 이내","분석 필요 - 사유 기재")))')

def b_amort(b_path):
    ""
    try:
        ws = openpyxl.load_workbook(b_path, data_only=True)["사할차상각"]
    except Exception:
        return 0
    col = None
    for r in ws.iter_rows(min_row=1, max_row=12):
        for c in r:
            if nm(c.value) == "당기상각액":
                col = c.column
    if not col:
        return 0
    for r in ws.iter_rows(min_row=1, max_row=70):
        if nm(r[0].value) == "합계":
            v = r[col - 1].value
            return v if isinstance(v, (int, float)) else 0
    return 0

def b_extra_ap(b_path):
    ""
    try:
        wb = openpyxl.load_workbook(b_path, data_only=True)
        dn = wb.defined_names.get("추가_미지급")
        if not dn:
            return 0
        sh, ref_ = list(dn.destinations)[0]
        v = wb[sh][ref_.replace("$", "")].value
        return v if isinstance(v, (int, float)) else 0
    except Exception:
        return 0

def prior_fee(b_path, start=None):
    ""
    try:
        import os, convert_B
        m = re.search(r"([^\\/]+)_B_표준\((\d\d)\.(\d\d)\)\.xlsx$", b_path) or \
            re.search(r"B\.결산보정-(.+)\((\d{4})\.(\d\d)\)_표준\.xlsx$", b_path)
        if not m:
            return {}
        y = int(m.group(2)); y = y if y > 100 else 2000 + y

        ref_d = (start - dt.timedelta(days=1)) if start else dt.datetime(y, int(m.group(3)), 1)
        p = convert_B.prior_B(b_path, m.group(1), dt.datetime(ref_d.year, ref_d.month, 1) + dt.timedelta(days=32))
        if p and start:
            mm = re.search(r"\((\d\d)\.(\d\d)\)\.xlsx$", p["file"]) or re.search(r"\((?:20)?(\d\d)\.(\d\d)\)_표준\.xlsx$", p["file"])
            if not mm or (2000 + int(mm.group(1)), int(mm.group(2))) != (ref_d.year, ref_d.month):
                return {}
        if not p:
            return {}
        out = {}
        for x in read_b(p["file"]):
            if kind(x) == "fee" and x.get("결산계정") in ("선급비용", "미지급비용") and isinstance(x.get("결산금액"), (int, float)):
                out[x["결산계정"]] = out.get(x["결산계정"], 0) + x["결산금액"]
        out["_추가"] = b_extra_ap(p["file"])
        return out
    except Exception:
        return {}

def a_journal(a_path, code):
    ""
    wb = openpyxl.load_workbook(a_path, data_only=True)
    g = wb["일반사항"]
    cur_k = None
    for r in g.iter_rows(min_row=1, max_row=10, values_only=True):
        if nm(r[0]) == "당기기수":
            cur_k = r[1]
    ws = wb["분개"]
    out = []
    for r in ws.iter_rows(min_row=7, values_only=True):
        if r[0] is None or str(r[0]) != str(cur_k) or len(r) < 12:
            continue
        if r[2] == code or r[6] == code:
            dr = r[2] == code
            amt = (r[4] or 0) if dr else -(r[8] or 0)
            out.append({"구분": r[11] or "거래", "일자": r[1], "내역": r[10], "상대": r[7] if dr else r[3],
                        "상대코드": r[6] if dr else r[2], "금액": amt})
    return out

def a_cash(a_path):
    ""
    wb = openpyxl.load_workbook(a_path, data_only=True)
    cur_k = None
    for r in wb["일반사항"].iter_rows(min_row=1, max_row=10, values_only=True):
        if nm(r[0]) == "당기기수":
            cur_k = r[1]
    out = []
    for r in wb["분개"].iter_rows(min_row=7, values_only=True):
        if r[0] is None or str(r[0]) != str(cur_k) or len(r) < 12:
            continue
        dr, cr = r[2] in (111, 114, 118), r[6] in (111, 114, 118)
        if dr == cr:
            continue
        amt = (r[4] or 0) if dr else -(r[8] or 0)
        memo_ = r[10] if isinstance(r[10], str) and r[10].strip() else (r[7] if dr else r[3])
        out.append({"일자": r[1], "내역": memo_, "상대": r[7] if dr else r[3], "구분": r[11], "금액": amt})
    return out

MATCHED = ("일치", "합산 대사", "일자 차이", "같은 날 상계")

def match_cash(ce, cash_rows, src="자금판"):
    ""
    import itertools
    D0 = dt.datetime(1900, 1, 1)
    txt = lambda e: f"{e.get('내역') or ''} {e.get('상대') or ''}"
    fx = lambda x: (1 if x["유출입"] == "유입" else -1) * x["금액"]
    day = lambda d: d if isinstance(d, dt.datetime) else D0
    gap = lambda d1, d2: abs((day(d1) - day(d2)).days) if day(d1) != D0 and day(d2) != D0 else 0
    ent = sorted(ce, key=lambda e: day(e["일자"]))

    units, used = [], set()
    rec = re.compile(r"이자|배당|미수수익")
    wh = re.compile(r"선급법인세|선급지방소득세|원천")
    for i, e in enumerate(ent):
        if e["금액"] <= 0 or not rec.search(txt(e)) or wh.search(txt(e)):
            continue
        u = [e]
        for j, w in enumerate(ent):
            if j in used or j == i or w["금액"] >= 0 or day(w["일자"]) != day(e["일자"]) or not wh.search(txt(w)):
                continue
            rt = -w["금액"] / e["금액"]
            if 0.12 <= rt <= 0.16 or 0.012 <= rt <= 0.016 or 0.24 <= rt <= 0.28:
                u.append(w)
                used.add(j)
        used.add(i)
        units.append(u)
    units += [[e] for i, e in enumerate(ent) if i not in used]
    amt = lambda u: sum(e["금액"] for e in u)
    dte = lambda u: u[0]["일자"]
    out, xs = [], list(cash_rows)

    def take_x(x):
        for k, y in enumerate(xs):
            if y is x:
                del xs[k]
                return

    def one_to_one(win, tag, sign=1):
        for u in list(units):
            best = None
            for x in xs:
                g = gap(dte(u), x["거래일"])
                if g <= win and abs(fx(x) * sign - amt(u)) <= 1 and (best is None or g < best[1]):
                    best = (x, g)
            if best:
                units.remove(u)
                take_x(best[0])
                rs = "" if tag == "일치" else f"{best[1]}일 차이" if tag == "일자 차이" else "금액 같고 방향 반대 - 자금판 표기 확인"
                if day(dte(u)) == D0:
                    rs = (rs + " · " if rs else "") + "A 일자 없음 - 금액·방향으로 대사"
                if len(u) > 1:
                    rs = (rs + " · " if rs else "") + "원천징수 차감 순액"
                out.append((tag, u, [best[0]], rs))

    def sums(win, tag):
        for x in list(xs):
            near = [u for u in units if gap(dte(u), x["거래일"]) <= win][:14]
            hit = next((c for n in range(2, len(near) + 1) for c in itertools.combinations(near, n)
                        if abs(sum(amt(u) for u in c) - fx(x)) <= 1), None)
            if hit:
                for u in hit:
                    units.remove(u)
                take_x(x)
                out.append((tag, [e for u in hit for e in u], [x], f"A {len(hit)}건 합 = {src} 1건" +
                            (f"({max(gap(dte(u), x['거래일']) for u in hit)}일 차이)" if tag == "일자 차이" else "")))
        for u in list(units):
            near = [x for x in xs if gap(dte(u), x["거래일"]) <= win][:14]
            hit = next((c for n in range(2, len(near) + 1) for c in itertools.combinations(near, n)
                        if abs(sum(fx(x) for x in c) - amt(u)) <= 1), None)
            if hit:
                units.remove(u)
                for x in hit:
                    take_x(x)
                out.append((tag, u, list(hit), f"{src} {len(hit)}건 합 = A 1건(총액 ↔ 순액)"))

    bank_mode = src == "통장"
    one_to_one(5, "일치")

    for x in list(xs):
        if not any(y is x for y in xs):
            continue
        y = next((y for y in xs if y is not x and day(y["거래일"]) == day(x["거래일"]) and abs(fx(x) + fx(y)) <= 1), None)
        if y:
            take_x(x)
            take_x(y)
            out.append(("같은 날 상계", [], [x, y], f"{src} 안에서 같은 날 입·출금 합 0(계좌 간 이체 등)"))

    for u in list(units):
        if u not in units:
            continue
        near = [v for v in units if v is not u and gap(dte(u), dte(v)) <= 15][:12]
        hit = next((c for n in range(1, 5) for c in itertools.combinations(near, n) if abs(amt(u) + sum(amt(v) for v in c)) <= 1), None)
        if hit:
            for v in (u,) + hit:
                units.remove(v)
            out.append(("같은 날 상계", [e for v in (u,) + hit for e in v], [],
                        "A 안에서 입·출금 합 0(차환·대납 입금 후 지급 등) - 순증감 0" + ("" if len({day(dte(v)) for v in (u,) + hit}) == 1 else "(여러 날)")))
    sums(5, "합산 대사")
    one_to_one(7 if bank_mode else 92, "일자 차이")
    sums(7 if bank_mode else 31, "일자 차이")
    one_to_one(5, "부호 반대", -1)

    for d0 in sorted({day(dte(u)) for u in units if day(dte(u)) != D0}):
        for sg in (1, -1):
            grp = [u for u in units if day(dte(u)) == d0 and amt(u) * sg > 0]
            if not grp:
                continue
            tot = sum(amt(u) for u in grp)
            cand = sorted([x for x in xs if fx(x) * sg > 0 and -120 <= (day(x["거래일"]) - d0).days <= 10],
                          key=lambda x: day(x["거래일"]))
            best = None
            for i in range(len(cand)):
                acc = 0
                for j in range(i, len(cand)):
                    acc += fx(cand[j])
                    if abs(acc - tot) <= 1 and j > i:
                        g = abs((day(cand[j]["거래일"]) - d0).days)
                        if best is None or g < best[0]:
                            best = (g, cand[i:j + 1])
            if best:
                for u in grp:
                    units.remove(u)
                for x in best[1]:
                    take_x(x)
                out.append(("합산 대사", [e for u in grp for e in u], best[1],
                            f"기간 합산: A {d0:%m-%d} {len(grp)}줄 = {src} {best[1][0]['거래일']:%m-%d}~{best[1][-1]['거래일']:%m-%d} {len(best[1])}건"))

    def bank_tax(t, e=None, a=0):
        if re.search(r"예금.*이자|결산이자|^이자수익 |^이자수익$", t.strip()) or (e and str(e.get("상대")) == "이자수익"):
            return "예금이자(원천징수 차감) - 자금판 미기재"
        if re.search(r"법인세|지방세|지방소득세|원천세|부가세|환급|예수금", t):
            return "세금 납부·환급·원천징수 - 자금판 미기재"
        if e and str(e.get("상대")) == "미수금" and a > 0:
            return "전기 미수금 회수(세금 환급 등)"
        if re.search(r"송금|이체|인감|제증명|발급|등본|인지", t) and abs(a) < 500000:
            return "은행·관공서 제수수료"
        return None

    for u in units:
        k = None if bank_mode else bank_tax(" ".join(txt(e) for e in u), u[0], amt(u))
        if k:
            out.append(("은행·세무", u, [], k))
        else:
            out.append(("A에만", u, [], f"{src}에 없는 " + ("지급 - 지급 근거 확인" if amt(u) < 0 else "입금 - 입금 근거 확인")))
    for x in xs:
        out.append((f"{src}에만", [], [x], f"{src}에만 있음(A 현금 분개 없음) - " +
                    ("A 분개 누락 여부 확인" if bank_mode else "SPC 통장 입출금 여부 확인")))
    order = {"일치": 0, "합산 대사": 1, "같은 날 상계": 2, "일자 차이": 3, "은행·세무": 4, "부호 반대": 5, "A에만": 6, f"{src}에만": 7}
    out.sort(key=lambda g: (order[g[0]], day(g[1][0]["일자"] if g[1] else g[2][0]["거래일"])))
    return out

def conclusion(ws, r):
    ""
    ws.cell(r, 2, "Tick mark").font = font(10, True, NAVY)
    for i, (k, v) in enumerate((("a", "장부(A 정산표)와 대사"), ("b", "표준 B와 대사"), ("r", "재계산"), ("c", "조회서와 대사"),
                                ("v", "증빙 확인"))):
        ws.cell(r + 1 + i, 2, k).font = font(10, True)
        ws.cell(r + 1 + i, 3, v).font = font()
    r += 7
    ws.cell(r, 2, "결론").font = font(10, True, NAVY)
    c = ws.cell(r, 3, "")
    c.fill = SKY_L
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    return r + 2

def widths_(ws, ws_w):
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(ws_w, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def font(sz=10, b=False, color=None):
    return Font(name=FONT, size=sz, bold=b, color=color)

_SELF_SUM = re.compile(r"^=SUM\(([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)\)$")

def put(ws, r, c, v=None, b=False, fill=None, nf=None, border=BOX, al=None, color=None):
    if isinstance(v, str) and v.startswith("=SUM(") and os.environ.get("SPC_D_SELFSUM", "1") != "0":
        m_ = _SELF_SUM.match(v)
        if m_ and m_.group(1) == m_.group(3) and int(m_.group(2)) <= r <= int(m_.group(4)):
            from openpyxl.utils import column_index_from_string as _ci
            if _ci(m_.group(1)) == c:
                v = 0
    if isinstance(v, str) and "ABS(N(+" in v and os.environ.get("SPC_D_COUNTIF", "1") != "0":
        m_ = re.search(r"SUMPRODUCT\(\(([A-Z]+\d+:[A-Z]+\d+)<>\"\"\)\*\(ABS\(N\(\+\1\)\)>10\)\)", v)
        if m_:
            v = v.replace(m_.group(0), f'COUNTIF({m_.group(1)},">10")+COUNTIF({m_.group(1)},"<-10")')
    cl = ws.cell(r, c, v)
    cl.font = font(10, b, color)
    if fill:
        cl.fill = fill
    if nf:
        cl.number_format = nf
    if border:
        cl.border = border
    if al:
        cl.alignment = al
    return cl

def head(ws, r, labels, c0=1):
    for i, t in enumerate(labels):
        put(ws, r, c0 + i, t, fill=SKY, al=C)
    ws.row_dimensions[r].height = 30

def title(ws, text, index):
    import os
    ws.cell(1, 2, text).font = font(14, True, NAVY)
    ws.cell(2, 2, "회사명").font = font(10, True)
    ws.cell(2, 3, "=회사명").font = font(10, True)
    ws.cell(3, 2, "결산일").font = font(10, True)
    c = ws.cell(3, 3, "=기준일")
    c.number_format = "yyyy년 mm월 dd일"
    c.alignment = Alignment(horizontal="left")
    ws.merge_cells(start_row=3, start_column=3, end_row=3, end_column=5)
    ws.merge_cells(start_row=2, start_column=3, end_row=2, end_column=5)
    for i, (k, v) in enumerate((("Index", index), ("Prepared", '=IF(작성자="","",작성자)'), ("Reviewed", '=IF(검토자="","",검토자)'))):
        ws.cell(1 + i, 9, k).font = font(10, True)
        ws.cell(1 + i, 10, v).font = font(10, True, NAVY if k == "Index" else None)
    logo = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "표준양식", "firm_logo.jpg")
    if os.path.exists(logo):
        from openpyxl.drawing.image import Image as XLImage
        img = XLImage(logo)
        img.height, img.width = 30, 98
        ws.add_image(img, "L1")
    ws.sheet_view.showGridLines = False

def section(ws, r, text):
    ws.cell(r, 2, text).font = font(11, True, NAVY)
    return r + 1

def read_b(b_path):
    wb = openpyxl.load_workbook(b_path, data_only=True)
    ws = wb["자금판_명세"]
    rows = []
    for r in ws.iter_rows(min_row=6, values_only=True):
        if not r[2]:
            continue
        rows.append({"유출입": r[1], "항목": str(r[2]), "구분": r[5], "거래일": r[8], "대상": r[9], "금리": r[10],
                     "시작": r[11], "종료": r[12], "금액": r[13], "계정": r[14], "상태": r[15],
                     "결산계정": r[26] if len(r) > 26 else None, "결산금액": r[27] if len(r) > 27 else None})
    return rows

FEE_IN_INT = re.compile(r"수수료|취급|약정료")
AR_ROW = {}
PRIN_A = (120, 121, 128)
PRIN_L = (216, 219, 220, 221, 223, 224, 225, 226, 236, 240)

def resolve_prin(rows, cur, pre, start, cutoff):
    ""
    items = OrderedDict()
    for x in rows:
        if x["구분"] != "원금" or not isinstance(x.get("거래일"), dt.datetime) or not isinstance(x.get("금액"), (int, float)):
            continue
        if x["계정"] not in PRIN_A + PRIN_L:
            continue
        it = items.setdefault(x["항목"], {"o": 0.0, "c": 0.0, "code": x["계정"]})
        v = x["금액"] if x["유출입"] == "유출" else -x["금액"]
        if x["거래일"] < start:
            it["o"] += v
        if x["거래일"] <= cutoff:
            it["c"] += v
    if not items:
        return {}

    def bal(code, k):
        a_ = (pre if k == "o" else cur).get(code, 0) or 0
        return a_ if code in PRIN_A else -a_

    def res(code, asg):
        return sum(abs(bal(code, k) - sum(items[i][k] for i in asg if asg[i] == code)) for k in ("o", "c"))

    asg = {i: v["code"] for i, v in items.items()}
    cands = [c for c in PRIN_A + PRIN_L if pre.get(c) or cur.get(c)] or list(PRIN_A + PRIN_L)
    out = {}
    for _ in range(len(items)):
        moved = False
        for i in items:
            c0 = asg[i]
            if res(c0, asg) < 1:
                continue
            for c1 in cands:
                if c1 == c0:
                    continue
                trial = dict(asg)
                trial[i] = c1
                if res(c1, trial) < 1 and res(c0, trial) < res(c0, asg):
                    asg = trial
                    moved = True
                    break
        if not moved:
            break

    def mres(code, asg_):
        return abs((bal(code, "c") - bal(code, "o")) - sum(items[i]["c"] - items[i]["o"] for i in asg_ if asg_[i] == code))
    how = {}
    for i in items:
        c0 = asg[i]
        if res(c0, asg) < 1 or mres(c0, asg) < 1 or abs(items[i]["c"] - items[i]["o"]) < 1:
            continue
        for c1 in cands:
            if c1 == c0:
                continue
            trial = dict(asg)
            trial[i] = c1
            if mres(c1, trial) < 1 and mres(c0, trial) < mres(c0, asg):
                asg = trial
                how[i] = "A 당기 증감 일치"
                break
    for i, v in items.items():
        if asg[i] != v["code"]:
            out[i] = f"{v['code']} → {asg[i]} ({how.get(i, 'A 잔액 일치')})"
            for x in rows:
                if x["항목"] == i and x["구분"] == "원금":
                    x["계정"] = asg[i]
    return out

def kind(x):
    ""
    code, name, g = x["계정"], x["항목"], x["구분"]
    if g == "원금":
        if isinstance(code, (int, float)) and 100 <= code < 200 and code not in (111, 118):
            return "asset_prin"
        if isinstance(code, (int, float)) and 200 <= code < 300:
            return "liab_prin"
        return None
    if g not in ("이자", "수수료"):
        return None
    if code in FEE_CODES or (FEE_RE.search(name) and not IRS_RE.search(name)) or g == "수수료":
        return "fee"
    if IRS_RE.search(name) or x["유출입"] == "유출":
        return "liab_int"
    if x["유출입"] == "유입":
        return "asset_int"
    return None

def build(wb, b_path, cur, pre, start, cutoff, used_codes, a_path=None, bank=None):
    ""
    rows = read_b(b_path)
    recls = resolve_prin(rows, cur, pre, start, cutoff)
    ref = {}

    ms = wb.create_sheet("명세(B)")
    ms.cell(1, 2, "자금판 명세 (표준 B에서 - 재계산 모듈의 원천)").font = font(14, True, NAVY)
    ms.cell(2, 2, f"원본: {b_path.split(chr(92))[-1]}").font = font(9, color="FF808080")
    H = ["No", "유출입", "항목", "금액구분", "거래일", "대상금액", "금리(%)", "계산시작일", "계산종료일", "거래금액", "표준계정",
         "상태", "성격", "결산계정", "결산금액", "D 재분류"]
    head(ms, 4, H)
    M0 = 5
    for i, x in enumerate(rows):
        r = M0 + i
        vals = [i + 1, x["유출입"], x["항목"], x["구분"], x["거래일"], x["대상"], x["금리"], x["시작"], x["종료"], x["금액"],
                x["계정"], x["상태"], kind(x), x.get("결산계정"), x.get("결산금액"), recls.get(x["항목"]) if x["구분"] == "원금" else None]
        for c, v in enumerate(vals, 1):
            put(ms, r, c, v, nf=DATE if c in (5, 8, 9) else ACC if c in (6, 10, 15) else None)
    M1 = M0 + max(len(rows), 1) - 1

    ms.cell(2, 15, "A 기준 원금 재분류 항목 수").font = font(9, color="FF808080")
    ms.cell(2, 16, len(recls))
    wb.defined_names["재_원금재분류"] = DefinedName("재_원금재분류", attr_text="'명세(B)'!$P$2")
    for n_, col in (("M_유출입", "B"), ("M_항목", "C"), ("M_구분", "D"), ("M_거래일", "E"), ("M_금액", "J"),
                    ("M_성격", "M"), ("M_대상", "F"), ("M_금리", "G"), ("M_결산계정", "N"), ("M_결산금액", "O")):
        wb.defined_names[n_] = DefinedName(n_, attr_text=f"'명세(B)'!${col}${M0}:${col}${M1}")
    for k, w in zip("ABCDEFGHIJKLMNOP", (6, 6, 30, 8, 11, 17, 8, 11, 11, 16, 7, 6, 10, 11, 15, 30)):
        ms.column_dimensions[k].width = w
    ms.freeze_panes = "A5"
    ms.sheet_view.showGridLines = False
    mrow = {id(x): M0 + i for i, x in enumerate(rows)}

    def items_of(k):
        return list(OrderedDict((x["항목"], 1) for x in rows if kind(x) == k))

    def overlap(x):
        s, e = x.get("시작"), x.get("종료")
        return isinstance(s, dt.datetime) and isinstance(e, dt.datetime) and e > s and s <= cutoff and e > start

    def irs_section(ws, r):
        ""
        from openpyxl.utils import get_column_letter
        att = next((n for n in wb.sheetnames if n.startswith("첨부_") and re.search(r"스왑|IRS|파생", n)), None)
        if not att:
            return r
        a_ws = wb[att]
        hdr = None
        for row in a_ws.iter_rows(min_row=1, max_row=min(a_ws.max_row, 120)):
            txt = {nm(c.value): c.column for c in row if isinstance(c.value, str)}
            fx_ = next((v for k, v in txt.items() if "고정" in k and ("지급" in k or "SWAP" in k.upper())), None)
            fl_ = next((v for k, v in txt.items() if "변동" in k and "수취" in k), None)
            dk = next((v for k, v in txt.items() if k in ("일자", "지급일", "정산일")), None)
            if fx_ and fl_ and dk:
                hdr = (row[0].row, next((v for k, v in txt.items() if k in ("일자", "지급일", "정산일")), 1), fx_, fl_,
                       next((v for k, v in txt.items() if "공정가" in k), None))
                break
        if not hdr:
            return r
        h, dc, fxc, flc, fvc = hdr
        sched, tot = [], None
        for rr in range(h + 1, min(a_ws.max_row, h + 200) + 1):
            v = a_ws.cell(rr, dc).value
            if isinstance(v, str) and re.search(r"합\s*계", v):
                tot = rr
                break
            if isinstance(v, dt.datetime) and isinstance(a_ws.cell(rr, fxc).value, (int, float)):
                sched.append((rr, v))
        L = lambda c: get_column_letter(c)
        q = f"'{att}'!"
        r = section(ws, r, f"나-2. 이자율스왑 (첨부 '{att}' 연동 - 회차별 정산·평가)")
        head(ws, r, ["정산일", "고정 지급(첨부)", "변동 수취(첨부)", "순지급(첨부)", "자금판·통장 순지급", "차이", "비고"], 2)
        r += 1
        s0 = r
        for rr, d_ in sched:
            if not (start <= d_ <= cutoff):
                continue
            put(ws, r, 2, f"={q}{L(dc)}{rr}", nf=DATE)
            put(ws, r, 3, f"={q}{L(fxc)}{rr}", nf=ACC)
            put(ws, r, 4, f"={q}{L(flc)}{rr}", nf=ACC)
            put(ws, r, 5, f"=C{r}-D{r}", nf=ACC)
            win = f'M_거래일,">="&(B{r}-3),M_거래일,"<="&(B{r}+3)'
            put(ws, r, 6, f'=SUMIFS(M_금액,M_항목,"*스왑*",M_유출입,"유출",{win})-SUMIFS(M_금액,M_항목,"*스왑*",M_유출입,"유입",{win})',
                nf=ACC)
            put(ws, r, 7, f"=ROUND(E{r}-F{r},0)", nf=ACC)
            put(ws, r, 8, None, fill=SKY_L)
            r += 1
        if r == s0:
            put(ws, r, 2, "당기 정산 회차 없음")
            r += 1
        put(ws, r, 2, "합계", b=True, border=TOT)
        for c, col in ((3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G")):
            put(ws, r, c, f"=SUM({col}{s0}:{col}{max(s0, r - 1)})" if r > s0 else 0, b=True, nf=ACC, border=TOT)
        put(ws, r, 8, f'=IF(ABS(G{r})<1,"일치","확인 - 정산액 차이")', b=True)
        wb.defined_names["재_C1_IRS정산차이"] = DefinedName("재_C1_IRS정산차이", attr_text=f"'{ws.title}'!$G${r}")
        r += 2
        head(ws, r, ["평가", "금액", "차이(공정가액 − 해당)", "판정"], 2)
        r += 1
        put(ws, r, 2, "공정가액 합계(첨부)")
        put(ws, r, 3, f"={q}{L(fvc)}{tot}" if fvc and tot else 0, nf=ACC)
        fv = r
        r += 1
        der = sum(cur.get(c, 0) or 0 for c in (132, 133, 141)) - sum(cur.get(c, 0) or 0 for c in (233, 237))
        put(ws, r, 2, "A 파생상품 순액(자산 132·133·141 − 부채 233·237)")
        put(ws, r, 3, der, nf=ACC, fill=GREY)
        put(ws, r, 4, f"=ROUND(C{fv}-C{r},0)", nf=ACC)
        put(ws, r, 5, f'=IF(ABS(D{r})<1,"일치","확인 - 평가액 차이")')
        wb.defined_names["재_C1_IRS평가차이"] = DefinedName("재_C1_IRS평가차이", attr_text=f"'{ws.title}'!$D${r}")
        r += 1
        oci = sum(cur.get(c, 0) or 0 for c in range(412, 420))
        put(ws, r, 2, "참고: A 기타포괄손익(파생·스왑 평가 412~418)")
        put(ws, r, 3, oci, nf=ACC, fill=GREY)
        put(ws, r, 4, f"=ROUND(C{fv}-C{r},0)", nf=ACC)
        put(ws, r, 5, "현금흐름위험회피 - 평가손익의 효과적 부분은 기타포괄손익(법인세 효과 고려)")
        r += 2
        return r

    def debt_sheet(sname, index, prin_kind, int_kind, inc_side, codes_bal, codes_int, label_int, amort=0):
        if not items_of(prin_kind) and not items_of(int_kind):
            return None
        ws = wb.create_sheet(sname)
        title(ws, sname.split(" ", 1)[1] + " - 증감표·이자 재계산", index)
        r = section(ws, 5, "가. 증감표 (기초 = A 전기말, 증가·감소 = 자금판 당기 원금 흐름 → 기말 vs A)")
        head(ws, r, ["항목", "자금판 기초(참고)", "증가", "감소", "자금판 기말(참고)", "최근 금리(%)", "비고"], 2)
        r += 1
        r0 = r
        up, down = ("유출", "유입") if prin_kind == "asset_prin" else ("유입", "유출")
        for it in items_of(prin_kind):
            q = '"' + it.replace('"', '""') + '"'
            put(ws, r, 2, it)
            put(ws, r, 3, f'=SUMIFS(M_금액,M_항목,{q},M_구분,"원금",M_유출입,"{up}",M_거래일,"<"&당기초)'
                          f'-SUMIFS(M_금액,M_항목,{q},M_구분,"원금",M_유출입,"{down}",M_거래일,"<"&당기초)', nf=ACC)
            put(ws, r, 4, f'=SUMIFS(M_금액,M_항목,{q},M_구분,"원금",M_유출입,"{up}",M_거래일,">="&당기초,M_거래일,"<="&기준일)', nf=ACC)
            put(ws, r, 5, f'=SUMIFS(M_금액,M_항목,{q},M_구분,"원금",M_유출입,"{down}",M_거래일,">="&당기초,M_거래일,"<="&기준일)', nf=ACC)
            put(ws, r, 6, f"=C{r}+D{r}-E{r}", nf=ACC)
            last = [x for x in rows if x["항목"] == it and x.get("금리")]
            put(ws, r, 7, last[-1]["금리"] if last else None, nf="0.000")
            put(ws, r, 8, None, fill=SKY_L)
            r += 1
        r1 = r - 1
        put(ws, r, 2, "합계", b=True, border=TOT)
        for c in (3, 4, 5, 6):
            col = "CDEF"[c - 3]
            put(ws, r, c, f"=SUM({col}{r0}:{col}{max(r0, r1)})" if r1 >= r0 else 0, b=True, nf=ACC, border=TOT)
        tot = r
        r += 2
        codes_s = ", ".join(str(c) for c in codes_bal)
        put(ws, r, 2, f"기초(A 전기말 {codes_s})")
        put(ws, r, 6, sum(pre.get(c, 0) for c in codes_bal), nf=ACC, fill=GREY)
        b0 = r
        r += 1
        put(ws, r, 2, "증가(자금판 당기)")
        put(ws, r, 6, f"=D{tot}", nf=ACC)
        r += 1
        put(ws, r, 2, "감소(자금판 당기)")
        put(ws, r, 6, f"=-E{tot}", nf=ACC)
        r += 1
        put(ws, r, 2, "기말(계산)", b=True, border=TOT)
        put(ws, r, 6, f"=SUM(F{b0}:F{r - 1})", b=True, nf=ACC, border=TOT)
        calc_ = r
        r += 1
        put(ws, r, 2, f"A 정산표 기말({codes_s})")
        put(ws, r, 6, sum(cur.get(c, 0) for c in codes_bal), nf=ACC, fill=GREY)
        r += 1
        put(ws, r, 2, "차이(계산 기말 − A)", b=True)
        put(ws, r, 7, f"=F{calc_}-F{r - 1}", b=True, nf=ACC)
        put(ws, r, 8, f'=IF(ABS(G{r})<1,"일치","확인 - 자금판에 없는 당기 원금 흐름(차환·대물·대손·재분류 등)")')
        put(ws, r + 1, 2, "참고: 자금판 기초 − A 전기말")
        put(ws, r + 1, 7, f"=C{tot}-F{b0}", nf=ACC)
        put(ws, r + 1, 8, f'=IF(ABS(G{r + 1})<1,"일치","자금판이 설정일부터 있지 않거나 전기 흐름 누락 - 기초는 A 전기말 사용")')
        nk = index.replace("-", "")
        d_fund = r
        no_prin = not items_of(prin_kind)
        put(ws, r + 2, 2, "자금판 원금 흐름")
        put(ws, r + 2, 5, 1 if no_prin else 0, nf="0")
        put(ws, r + 2, 6, "없음 - 자금판(명세)에 원금 행이 없어 증감 대사 불가, 원금 증감은 A 분개·조회서로 확인" if no_prin else "있음")
        f_rng = r + 2
        r += 4
        bank_ok = bool(((bank or {}).get("계좌")) and a_path and codes_bal)
        if bank_ok:

            r = section(ws, r, "가-2. 통장 기준 증감 (A 원금 분개 - 현금 거래는 통장과 대사(B-1 다.), 비현금은 따로)")
            head(ws, r, ["계정", "A 전기말", "현금 증가", "현금 감소", "비현금 증감", "계산 기말", "A 기말", "차이"], 2)
            r += 1
            k0 = r
            sgn = 1 if prin_kind == "asset_prin" else -1
            for c in codes_bal:
                js = a_journal(a_path, c)
                cash_ = [sgn * j["금액"] for j in js if j["상대코드"] in (111, 114, 118)]
                non_ = sum(sgn * j["금액"] for j in js if j["상대코드"] not in (111, 114, 118))
                put(ws, r, 2, f"{c}")
                put(ws, r, 3, pre.get(c, 0), nf=ACC, fill=GREY)
                put(ws, r, 4, sum(v for v in cash_ if v > 0), nf=ACC, fill=GREY)
                put(ws, r, 5, -sum(v for v in cash_ if v < 0), nf=ACC, fill=GREY)
                put(ws, r, 6, non_, nf=ACC, fill=GREY)
                put(ws, r, 7, f"=C{r}+D{r}-E{r}+F{r}", nf=ACC)
                put(ws, r, 8, cur.get(c, 0), nf=ACC, fill=GREY)
                put(ws, r, 9, f"=ROUND(G{r}-H{r},0)", nf=ACC)
                r += 1
            put(ws, r, 2, "합계", b=True, border=TOT)
            for c in range(3, 10):
                col = "CDEFGHI"[c - 3]
                put(ws, r, c, f"=SUM({col}{k0}:{col}{r - 1})", b=True, nf=ACC, border=TOT)
            ktot = r
            r += 1
            put(ws, r, 2, "통장 근거 확인(B-1: 잔액 차이·거래 미대사 0)", b=True)
            put(ws, r, 9, f"=IF(AND(N(재_현금통장차이)=0,N(재_현금미대사)=0),ROUND(I{ktot},0),G{d_fund})", b=True, nf=ACC)
            put(ws, r, 10, f'=IF(AND(N(재_현금통장차이)=0,N(재_현금미대사)=0),IF(ABS(I{ktot})<1,"일치 - 원금 현금 흐름이 통장과 대사됨","확인 - A 분개와 정산표 불일치"),"통장 대사 미완료 - 자금판 기준 차이 사용")')
            put(ws, r + 1, 2, "비현금 증감(대손·재분류·차환 상계 등)")
            put(ws, r + 1, 9, f"=F{ktot}", nf=ACC)
            put(ws, r + 1, 10, f'=IF(ABS(F{ktot})<1,"없음","증빙(약정·결의) 확인")')
            wb.defined_names[f"재_{nk}_원금차이"] = DefinedName(f"재_{nk}_원금차이", attr_text=f"'{sname}'!$I${r}")
            put(ws, f_rng, 5, f"=IF(AND(N(재_현금통장차이)=0,N(재_현금미대사)=0),0,{1 if no_prin else 0})", nf="0")
            r += 3
        else:
            wb.defined_names[f"재_{nk}_원금차이"] = DefinedName(f"재_{nk}_원금차이", attr_text=f"'{sname}'!$G${d_fund}")
        wb.defined_names[f"재_{nk}_원금범위"] = DefinedName(f"재_{nk}_원금범위", attr_text=f"'{sname}'!$E${f_rng}")

        r = section(ws, r, f"나. {label_int} 재계산 (대상금액 × 금리 × 일수/365 vs 자금판, 당기 귀속분 합 vs A)")
        head(ws, r, ["항목", "계산시작일", "계산종료일", "일수", "대상금액", "금리(%)", "재계산 이자", "자금판 금액", "차이",
                     "당기 귀속일수", "당기 귀속 이자"], 2)
        r += 1
        i0 = r
        sel = [x for x in rows if kind(x) == int_kind and overlap(x)]
        row_of = {id(x): i0 + k for k, x in enumerate(sel)}

        sup = {}
        for x in sel:
            later = [y for y in sel if y is not x and y["항목"] == x["항목"] and y.get("종료") == x.get("종료")
                     and y["시작"] > x["시작"]]
            if later:
                sup[id(x)] = row_of[id(min(later, key=lambda y: y["시작"]))]
        for x in sel:
            m = mrow[id(x)]
            sign = 1 if x["유출입"] == inc_side else -1
            put(ws, r, 2, f"='명세(B)'!C{m}")
            put(ws, r, 3, f"='명세(B)'!H{m}", nf=DATE)
            put(ws, r, 4, f"='명세(B)'!I{m}", nf=DATE)
            put(ws, r, 5, f"=D{r}-C{r}", nf="#,##0")
            put(ws, r, 6, f"='명세(B)'!F{m}", nf=ACC)
            put(ws, r, 7, f"='명세(B)'!G{m}", nf="0.000")
            put(ws, r, 8, f'=IF(OR(F{r}="",G{r}=""),"",{sign}*ROUND(F{r}*G{r}/100*E{r}/365,0))', nf=ACC)
            put(ws, r, 9, f"={sign}*'명세(B)'!J{m}", nf=ACC)
            put(ws, r, 10, f'=IF(H{r}="","",H{r}-I{r})', nf=ACC)
            end_ = f"MIN(D{r},C{sup[id(x)]})" if id(x) in sup else f"D{r}"
            put(ws, r, 11, f"=MAX(0,MIN({end_},기준일+1)-MAX(C{r},당기초))", nf="#,##0")
            if id(x) in sup:
                put(ws, r, 13, f"→ {sup[id(x)] - i0 + 1}행이 대신(누적 갱신)")
            put(ws, r, 12, f"=IF(E{r}=0,0,ROUND(I{r}*K{r}/E{r},0))", nf=ACC)
            r += 1
        i1 = r - 1
        put(ws, r, 2, "합계", b=True, border=TOT)
        for c, col in ((8, "H"), (9, "I"), (10, "J"), (12, "L")):
            put(ws, r, c, f"=SUM({col}{i0}:{col}{max(i0, i1)})" if i1 >= i0 else 0, b=True, nf=ACC, border=TOT)
        itot = r
        r += 1
        if amort:
            put(ws, r, 2, "가산: 사채할인발행차금 상각(표준 B 사할차상각 당기 상각액)")
            put(ws, r, 12, amort, nf=ACC, fill=GREY)
            r += 1
        am_row = r - 1 if amort else None
        a_int = sum(cur.get(c, 0) for c in codes_int)
        put(ws, r, 2, f"A {label_int}({', '.join(str(c) for c in codes_int)})")
        put(ws, r, 12, a_int, nf=ACC, fill=GREY)
        a_row = r
        r += 1

        fee_ = []
        if a_path:
            for c in codes_int:
                for j in a_journal(a_path, c):
                    if FEE_IN_INT.search(str(j.get("내역") or "")):
                        fee_.append((j, (-j["금액"]) if inc_side == "유입" else j["금액"]))
        fee_sum = sum(v for _, v in fee_)
        put(ws, r, 2, "A 중 수수료 성격(분개 내역 '수수료·취급' - 이자 재계산 대상 아님)")
        put(ws, r, 12, fee_sum, nf=ACC, fill=GREY)
        if fee_:
            put(ws, r, 13, "; ".join(sorted({str(j.get("내역"))[:20] for j, _ in fee_}))[:120])
        f_row = r
        r += 1

        T0, T1 = start - dt.timedelta(days=1), cutoff
        ok_rng = bool(sel) and min(x["시작"] for x in sel) <= start + dt.timedelta(days=15) and             max(x["종료"] for x in sel) >= cutoff - dt.timedelta(days=15)
        odd = []
        if a_path and ok_rng:
            def implied(T):
                v = []
                for x in sel:
                    s_, e_, I_ = x["시작"], x["종료"], x["금액"]
                    E_ = (e_ - s_).days
                    if E_ > 0 and isinstance(I_, (int, float)) and s_ <= T < e_:
                        aft = (e_ - (T + dt.timedelta(days=1))).days
                        v += [abs(I_) * aft / E_, abs(I_) * (E_ - aft) / E_]
                return v
            imp = implied(T0) + implied(T1)

            lines_ = [j for c in codes_int for j in a_journal(a_path, c)
                      if "결산보정" in str(j.get("구분")) and not FEE_IN_INT.search(str(j.get("내역") or ""))]                 if inc_side == "유입" else []
            hit = lambda j: any(abs(abs(j["금액"]) - w) <= max(10, abs(j["금액"]) * 1e-4) for w in imp)
            ok_days = {str(j["일자"])[:10] for j in lines_ if hit(j)}
            for j in lines_:
                if abs(j["금액"]) >= 1 and not hit(j) and not str(j.get("내역") or "").strip() and str(j["일자"])[:10] in ok_days:
                    odd.append((j, -j["금액"]))
        put(ws, r, 2, "A 중 일정 밖 결산보정(자금판 이자 일정에 없는 이연·발생 상각 - 근거 확인)")
        put(ws, r, 12, sum(v for _, v in odd), nf=ACC, fill=GREY)
        if odd:
            put(ws, r, 13, "; ".join(f"{str(j['일자'])[:10]} {j['금액']:,.0f}" for j, _ in odd)[:150])
        o_row = r
        r += 1
        put(ws, r, 2, "차이(당기 귀속 재계산" + (" + 상각" if amort else "") + " − A 이자 몫)", b=True)
        put(ws, r, 12, f"=L{itot}" + (f"+L{am_row}" if amort else "") + f"-(L{a_row}-L{f_row}-L{o_row})", b=True, nf=ACC)
        put(ws, r, 13, f'=IF(L{a_row}=0,"",L{r}/L{a_row})', nf=PCT)
        put(ws, r, 14, judge(f"L{r}"))
        wb.defined_names[f"재_{index.replace('-', '')}_이자차이"] = DefinedName(f"재_{index.replace('-', '')}_이자차이",
                                                                         attr_text=f"'{sname}'!$L${r}")
        r += 1

        put(ws, r, 2, "자금판 이자 범위(계산시작 최소 ~ 종료 최대)")
        put(ws, r, 3, f'=IF(COUNT(C{i0}:C{max(i0, i1)})=0,"",MIN(C{i0}:C{max(i0, i1)}))', nf=DATE)
        put(ws, r, 4, f'=IF(COUNT(D{i0}:D{max(i0, i1)})=0,"",MAX(D{i0}:D{max(i0, i1)}))', nf=DATE)
        pdates = sorted(x["거래일"] for x in rows if kind(x) == prin_kind and isinstance(x.get("거래일"), dt.datetime)
                        and start <= x["거래일"] <= cutoff)
        eff_s = start if sum(pre.get(c, 0) for c in codes_bal) or not pdates else pdates[0]
        eff_e = cutoff if sum(cur.get(c, 0) for c in codes_bal) or not pdates else pdates[-1]
        put(ws, r, 7, eff_s, nf=DATE)
        put(ws, r, 8, eff_e, nf=DATE)
        put(ws, r, 9, "← 기준 기간(당기 중 설정·상환이면 그 날)")
        put(ws, r, 5, f'=IF(AND(COUNT(C{i0}:C{max(i0, i1)})=0,L{r - 1}=0),0,IF(OR(C{r}="",N(C{r})>G{r}+15,N(D{r})<H{r}-15),1,'
                      f'IF(AND(N(H{r})<기준일,ABS(L{r - 1})>1),2,0)))', nf="0")
        put(ws, r, 6, f'=IF(E{r}=1,"범위 부족 - 자금판이 당기 전체를 덮지 못해 재계산 불완전(이자 조회서·통장 지급으로 확인)",'
                      f'IF(E{r}=2,"당기 중 전액 상환 - 미경과 선수·선급이자의 인식(반환 여부)을 약정으로 확인","범위 충분"))')
        wb.defined_names[f"재_{index.replace('-', '')}_이자범위"] = DefinedName(f"재_{index.replace('-', '')}_이자범위",
                                                                         attr_text=f"'{sname}'!$E${r}")
        r += 1
        put(ws, r, 2, "재계산 vs 자금판 차이 건수(10원 초과)")
        put(ws, r, 10, f'=SUMPRODUCT((J{i0}:J{max(i0, i1)}<>"")*(ABS(N(+J{i0}:J{max(i0, i1)}))>10))', nf="#,##0")
        r += 2
        if index == "C-1":
            r = irs_section(ws, r)
        r = section(ws, r, "다. 수행감사절차")
        for t in ([f"- A 전기말 + 자금판 당기 원금 증가·감소로 기말을 계산해 A 정산표 기말과 대사함(가.)",
                   f"- 기간별 이자를 대상금액 × 금리 × 일수/365로 재계산해 자금판 금액과 비교하고, 당기 귀속분 합계를 A {label_int}과 대사함(나.)",
                   "- 차이가 수행중요성 이내인지 확인 - 초과 시 원인(월할·단수·조기상환·변동금리 등) 기재",
                   "- 조회서(은행·예탁원·채무자)로 기말 잔액·조건 확인(조회 결과 입력)"]):
            ws.cell(r, 2, t).font = font()
            r += 1
        r += 1
        ws.cell(r, 2, "결론").font = font(10, True)
        ws.cell(r, 3, None).fill = SKY_L
        for k, w in zip("ABCDEFGHIJKLMN", (2, 30, 17, 17, 17, 17, 16, 16, 16, 10, 11, 16, 9, 18)):
            ws.column_dimensions[k].width = w
        ws.freeze_panes = "C5"
        return sname

    def pc(k):
        ""
        got = sorted({int(x["계정"]) for x in rows if kind(x) == k and isinstance(x["계정"], (int, float))})
        if got:
            return got
        rng = PRIN_A if k == "asset_prin" else PRIN_L
        return sorted(c for c in set(cur) | set(pre) if c in rng and (cur.get(c) or pre.get(c)))
    amort = b_amort(b_path)
    s_b1 = debt_sheet("B-2 유동화자산", "B-2", "asset_prin", "asset_int", "유입", pc("asset_prin"), INC_CODES, "이자수익")
    s_c1 = debt_sheet("C-1 유동화부채", "C-1", "liab_prin", "liab_int", "유출", pc("liab_prin"), EXP_CODES, "이자비용",
                      amort)
    for c in cur:
        if s_b1 and c in PRIN_A + (122, 123, 124, 127, 138, 139):
            ref[c] = s_b1
        if s_c1 and c in PRIN_L + (222, 230):
            ref[c] = s_c1
    for c in INC_CODES:
        if s_b1:
            ref[c] = s_b1
    for c in EXP_CODES:
        if s_c1:
            ref[c] = s_c1

    fees = [x for x in rows if kind(x) == "fee"]
    aj = a_journal(a_path, 603) if a_path else []
    if fees or aj:
        import difflib
        ws = wb.create_sheet("D-1 수수료비용")
        title(ws, "수수료비용 - 구성·현금 대사·결산보정 대사", "D-1")

        r = section(ws, 5, "가. 수수료비용 구성 (표준 A 분개 - 당기)")
        head(ws, r, ["구분", "일자", "내역", "상대 계정", "금액(비용 +)"], 2)
        r += 1
        grp_rows = {}
        for g in ("전기 결산보정 취소", "거래", "결산보정"):
            g0 = r
            for e in [e for e in aj if e["구분"] == g]:
                put(ws, r, 2, g)
                put(ws, r, 3, e["일자"], nf=DATE)
                put(ws, r, 4, e["내역"])
                put(ws, r, 5, e["상대"])
                put(ws, r, 6, e["금액"], nf=ACC)
                r += 1
            put(ws, r, 2, f"{g} 소계", b=True, fill=GREY)
            for c in (3, 4, 5):
                put(ws, r, c, None, fill=GREY)
            put(ws, r, 6, f"=SUM(F{g0}:F{r - 1})" if r > g0 else 0, b=True, nf=ACC, fill=GREY)
            grp_rows[g] = r
            r += 1
        put(ws, r, 2, "수수료비용 합계", b=True, border=TOT)
        put(ws, r, 6, "=" + "+".join(f"F{v}" for v in grp_rows.values()), b=True, nf=ACC, border=TOT)
        tot_a = r
        r += 1
        put(ws, r, 2, "A 정산표 수수료비용(603)")
        put(ws, r, 6, cur.get(603, 0), nf=ACC, fill=GREY)
        put(ws, r, 7, f"=F{tot_a}-F{r}", nf=ACC)
        put(ws, r, 8, judge(f"G{r}"))
        r += 2

        r = section(ws, r, "나. 현금 지급 대사 (자금판 당기 지급 vs A 거래 분개 - 항목별)")
        head(ws, r, ["자금판 항목", "자금판 지급액", "A 분개 내역(대응)", "A 거래 금액", "차이", "사유"], 2)
        r += 1
        core = lambda t: re.sub(r"수수료|\(.*?\)|_.*$|\s", "", str(t))
        cash_items = OrderedDict()
        for x in fees:
            if isinstance(x.get("거래일"), dt.datetime) and start <= x["거래일"] <= cutoff:
                cash_items.setdefault(x["항목"], []).append(x)
        a_tx = [e for e in aj if e["구분"] == "거래"]
        used_a = set()
        c0 = r
        for it, xs in cash_items.items():
            ms_ = [i for i, e in enumerate(a_tx) if i not in used_a and
                   difflib.SequenceMatcher(None, core(it), core(e["내역"])).ratio() >= 0.6 or
                   (core(e["내역"]) and (core(e["내역"]) in core(it) or core(it) in core(e["내역"])))]
            ms_ = [i for i in ms_ if i not in used_a]
            used_a |= set(ms_)
            q = '"' + it.replace('"', '""') + '"'
            put(ws, r, 2, it)
            put(ws, r, 3, f'=ROUND(SUMIFS(M_금액,M_항목,{q},M_성격,"fee",M_거래일,">="&당기초,M_거래일,"<="&기준일),0)', nf=ACC)
            put(ws, r, 4, ", ".join(sorted({a_tx[i]["내역"] for i in ms_})) or "(A에 없음)")
            put(ws, r, 5, sum(a_tx[i]["금액"] for i in ms_), nf=ACC)
            put(ws, r, 6, f"=C{r}-E{r}", nf=ACC)
            put(ws, r, 7, None if ms_ else "자금판에만 있음 - SPC 계좌 밖 지급·다른 계정 처리 여부 확인", fill=SKY_L)
            r += 1
        rest = [e for i, e in enumerate(a_tx) if i not in used_a]
        for e in rest:
            put(ws, r, 2, "(자금판에 없음)")
            put(ws, r, 3, 0, nf=ACC)
            put(ws, r, 4, e["내역"])
            put(ws, r, 5, e["금액"], nf=ACC)
            put(ws, r, 6, f"=C{r}-E{r}", nf=ACC)
            put(ws, r, 7, "A에만 있음 - 자금판 누락(송금수수료 등) 확인", fill=SKY_L)
            r += 1
        put(ws, r, 2, "합계", b=True, border=TOT)
        for c, col in ((3, "C"), (5, "E"), (6, "F")):
            put(ws, r, c, f"=SUM({col}{c0}:{col}{max(c0, r - 1)})", b=True, nf=ACC, border=TOT)
        put(ws, r, 7, f'=IF(ABS(E{r}-F{grp_rows["거래"]})<1,"A 거래 소계와 일치","A 거래 소계와 다름")')
        r += 2

        r = section(ws, r, "다. 결산보정 대사 (표준 B 결산보정 vs A 결산보정 분개)")
        head(ws, r, ["구분", "결산계정", "표준 B", "A 분개", "차이"], 2)
        r += 1
        for lbl, acct in (("기말", "미지급비용"), ("기말", "선급비용")):
            put(ws, r, 2, lbl)
            put(ws, r, 3, acct)

            ex_e = b_extra_ap(b_path) if acct == "미지급비용" else 0
            ex_p = (prior_fee(b_path, start) or {}).get("_추가", 0) if ex_e else 0
            ex = ex_e - ex_p
            put(ws, r, 4, f'=SUMIFS(M_결산금액,M_성격,"fee",M_결산계정,"{acct}")' + (f"+{ex}" if ex else ""), nf=ACC)
            if ex_e:
                put(ws, r, 7, f"추가수수료 원장 당기 발생 {ex:,.0f}(기말 {ex_e:,.0f} − 전기말 {ex_p:,.0f}) 포함")
            av = sum(abs(e["금액"]) for e in aj if e["구분"] == "결산보정" and e["상대코드"] == (211 if acct == "미지급비용" else 113))
            put(ws, r, 5, av, nf=ACC, fill=GREY)
            put(ws, r, 6, f"=D{r}-E{r}", nf=ACC)
            r += 1
        prior = prior_fee(b_path, start)
        for acct, code in (("미지급비용", 211), ("선급비용", 113)):
            put(ws, r, 2, "기초")
            put(ws, r, 3, acct)
            put(ws, r, 4, prior.get(acct) if prior else "전기말 표준 B 없음", nf=ACC)
            av = sum(abs(e["금액"]) for e in aj if e["구분"] == "전기 결산보정 취소" and e["상대코드"] == code)
            put(ws, r, 5, av, nf=ACC, fill=GREY)
            put(ws, r, 6, f'=IF(ISNUMBER(D{r}),D{r}-E{r},"")', nf=ACC)
            r += 1
        wb.defined_names["재_D1_수수료차이"] = DefinedName("재_D1_수수료차이", attr_text=f"'D-1 수수료비용'!$G${tot_a + 1}")
        r += 1
        r = section(ws, r, "라. 수행감사절차")
        for t in ("- 수수료비용을 전기 결산보정 취소·당기 지급·당기 결산보정으로 나눠 A 정산표와 대사함(가.)",
                  "- 당기 지급은 자금판과 항목별로 대사하고 차이 사유를 기재함(나.) - SPC 계좌 밖 지급·누락·분류 차이",
                  "- 기말 결산보정은 표준 B와, 기초는 전기말 표준 B와 대사함(다.)",
                  "- 계약조건(요율·주기·선후취)과 지급 증빙을 표본 대사함"):
            ws.cell(r, 2, t).font = font()
            r += 1
        r = conclusion(ws, r + 1)
        widths_(ws, (2, 30, 14, 34, 16, 16, 40, 18))
        ref[603] = "D-1 수수료비용"

    ws = wb.create_sheet("분석적검토")
    title(ws, "분석적 검토 - 전 계정 전기 대비 증감·이자 추정", "AR")
    put(ws, 4, 2, "※ 분석 대상 = |증감| ≥ 수행중요성(일반사항 입력). 대상 계정은 사유를 적고 참조 시트에서 확인. 금액은 표준 A(정산표 이름 A_코드·A_당기·A_전기).")
    ws.cell(4, 2).font = font(9, color="FF808080")
    r = 6
    groups = (("가. 재무상태표 - 자산", lambda c: 100 <= c < 200), ("나. 재무상태표 - 부채", lambda c: 200 <= c < 300),
              ("다. 재무상태표 - 자본", lambda c: 300 <= c < 500), ("라. 손익계산서 - 수익", lambda c: 500 <= c < 600 or 700 <= c < 800 and c in (701, 703, 704, 705)),
              ("마. 손익계산서 - 비용", lambda c: c >= 600))
    ar_row = {}
    seen_ = set()
    for lbl, pick in groups:
        codes_ = [c for c in sorted(used_codes) if pick(c) and c not in seen_]
        if not codes_:
            continue
        seen_.update(codes_)
        r = section(ws, r, lbl)
        head(ws, r, ["코드", "계정", "당기", "전기", "증감", "증감률", "분석 대상", "참조", "사유(입력)"], 2)
        r += 1
        g0 = r
        for c in codes_:
            put(ws, r, 2, c, al=C)
            put(ws, r, 3, f"=IFERROR(INDEX(정산표!$B$5:$B$120,MATCH(B{r},A_코드,0)),\"\")")
            put(ws, r, 4, f"=SUMIF(A_코드,B{r},A_당기)", nf=ACC)
            put(ws, r, 5, f"=SUMIF(A_코드,B{r},A_전기)", nf=ACC)
            put(ws, r, 6, f"=D{r}-E{r}", nf=ACC)
            put(ws, r, 7, f'=IF(E{r}=0,IF(D{r}=0,"","신규"),F{r}/ABS(E{r}))', nf=PCT)
            put(ws, r, 8, f'=IF(N(수행중요성)=0,"중요성 입력 필요",IF(ABS(F{r})>=N(수행중요성),"분석",""))', al=C)
            put(ws, r, 9, None)
            put(ws, r, 10, None, fill=SKY_L)
            ar_row[c] = r
            r += 1
        put(ws, r, 2, "소계", b=True, border=TOT)
        for cc, col in ((4, "D"), (5, "E"), (6, "F")):
            put(ws, r, cc, f"=SUM({col}{g0}:{col}{r - 1})", b=True, nf=ACC, border=TOT)
        r += 2
    r = section(ws, r, "바. 이자수익·이자비용 추정 (평잔 × 가중평균 금리 vs 장부)")
    head(ws, r, ["구분", "평잔(기초·기말 평균)", "가중평균 금리(%)", "당기 일수", "추정액", "A 장부", "차이", "차이율",
                 "판단(수행중요성)"], 2)
    r += 1
    for sname, lbl, k in (("B-2 유동화자산", "이자수익", "asset_int"), ("C-1 유동화부채", "이자비용", "liab_int")):
        if sname not in wb.sheetnames:
            continue
        s_ = wb[sname]
        tr = next(rr for rr in range(6, s_.max_row + 1) if s_.cell(rr, 2).value == "합계")
        put(ws, r, 2, lbl)
        put(ws, r, 3, f"=('{sname}'!C{tr}+'{sname}'!F{tr})/2", nf=ACC)
        q = f'"{k}"'
        put(ws, r, 4, f"=IFERROR(SUMPRODUCT((M_성격={q})*N(+M_대상)*N(+M_금리))/SUMPRODUCT((M_성격={q})*N(+M_대상)),0)",
            nf="0.000")
        put(ws, r, 5, "=기준일-당기초+1", nf="#,##0")
        put(ws, r, 6, f"=ROUND(C{r}*D{r}/100*E{r}/365,0)", nf=ACC)
        codes = INC_CODES if k == "asset_int" else EXP_CODES
        put(ws, r, 7, sum(cur.get(c, 0) for c in codes), nf=ACC, fill=GREY)
        put(ws, r, 8, f"=F{r}-G{r}", nf=ACC)
        put(ws, r, 9, f'=IF(G{r}=0,"",H{r}/G{r})', nf=PCT)
        put(ws, r, 10, judge(f"H{r}"))
        r += 1
    r += 1
    conclusion(ws, r)
    for k, w in zip("ABCDEFGHIJ", (2, 16, 26, 17, 17, 17, 17, 17, 16, 40)):
        ws.column_dimensions[k].width = w
    ws.freeze_panes = "C6"
    AR_ROW.clear()
    AR_ROW.update(ar_row)
    for c in ar_row:
        if c >= 500 and c not in ref:
            ref[c] = "분석적검토"

    CASH = (111, 114, 118)
    accts = (bank or {}).get("계좌") or {}
    if not a_path or not (any(cur.get(c) or pre.get(c) for c in CASH) or a_cash(a_path) or accts):
        wb["검증"]["Z1"] = wb["검증"]["Z2"] = 0
    else:
        ws = wb.create_sheet("B-1 현금")
        title(ws, "현금및현금성자산 - 증감·통장 대사·은행조회", "B-1")
        ce = a_cash(a_path) if a_path else []

        r = section(ws, 5, "가. 현금 증감 (A 분개 - 기초 + 입금 − 출금 = 기말)")
        head(ws, r, ["구분", "금액", "비고"], 2)
        r += 1
        put(ws, r, 2, "기초(A 전기말 111·114·118)")
        put(ws, r, 3, sum(pre.get(c, 0) for c in CASH), nf=ACC, fill=GREY)
        a_open = r
        r += 1
        put(ws, r, 2, "입금(A 현금 차변 분개)")
        put(ws, r, 3, sum(e["금액"] for e in ce if e["금액"] > 0), nf=ACC, fill=GREY)
        r += 1
        put(ws, r, 2, "출금(A 현금 대변 분개)")
        put(ws, r, 3, sum(e["금액"] for e in ce if e["금액"] < 0), nf=ACC, fill=GREY)
        r += 1
        put(ws, r, 2, "기말(계산)", b=True, border=TOT)
        put(ws, r, 3, f"=SUM(C{a_open}:C{r - 1})", b=True, nf=ACC, border=TOT)
        calc = r
        r += 1
        put(ws, r, 2, "A 정산표 기말")
        put(ws, r, 3, sum(cur.get(c, 0) for c in CASH), nf=ACC, fill=GREY)
        a_close = r
        r += 1
        put(ws, r, 2, "차이(0이어야 함)", b=True)
        put(ws, r, 3, f"=C{calc}-C{a_close}", b=True, nf=ACC)
        put(ws, r, 4, f'=IF(ABS(C{r})<1,"일치","확인 - 현금 불일치")', b=True)
        wb.defined_names["재_현금증감차이"] = DefinedName("재_현금증감차이", attr_text=f"'B-1 현금'!$C${r}")
        r += 2

        r = section(ws, r, "나. 통장 잔액 대사 (은행 거래내역 - 계좌별 기초·입금·출금·기말 vs A, 0원)")
        brow = {}
        if accts:
            bs = wb.create_sheet("통장(원천)")
            for c, h in enumerate(["계좌", "일자", "적요", "출금", "입금", "잔액", "직전 잔액", "파일"], 1):
                bs.cell(1, c, h).font = font(10, True)
            k = 2
            for an, v in accts.items():
                for t in v["거래"]:
                    for c, val in enumerate([an, t["일자"], t["적요"], t["출금"], t["입금"], t["잔액"], t["직전"], t["파일"]], 1):
                        cc = bs.cell(k, c, val)
                        cc.number_format = DATE if c == 2 else (ACC if c in (4, 5, 6, 7) else "General")
                    brow[id(t)] = k
                    k += 1
            for col, w in zip("ABCDEFGH", (10, 12, 30, 17, 17, 17, 17, 40)):
                bs.column_dimensions[col].width = w
            bs.freeze_panes = "A2"
            head(ws, r, ["계좌(끝 5자리)", "통장 기초", "입금", "출금", "계산 기말", "통장 기말", "사슬 차이", "조회 끝일"], 2)
            r += 1
            q0 = r
            for an, v in accts.items():
                put(ws, r, 2, an if an != "?" else "(번호 없음)")
                put(ws, r, 3, v["기초"], nf=ACC, fill=GREY)
                put(ws, r, 4, f"=SUMIFS('통장(원천)'!$E:$E,'통장(원천)'!$A:$A,\"{an.replace('?', '~?')}\")", nf=ACC)
                put(ws, r, 5, f"=SUMIFS('통장(원천)'!$D:$D,'통장(원천)'!$A:$A,\"{an.replace('?', '~?')}\")", nf=ACC)
                put(ws, r, 6, f"=C{r}+D{r}-E{r}", nf=ACC)
                put(ws, r, 7, v["기말"], nf=ACC, fill=GREY)
                put(ws, r, 8, f"=ROUND(F{r}-G{r},0)", nf=ACC)
                put(ws, r, 9, v["조회끝"], nf=DATE)
                r += 1
            q1 = r - 1
            put(ws, r, 2, "합계", b=True, border=TOT)
            for c in range(3, 9):
                col = "CDEFGH"[c - 3]
                put(ws, r, c, f"=SUM({col}{q0}:{col}{q1})", b=True, nf=ACC, border=TOT)
            qt = r
            r += 1
            put(ws, r, 2, "A 정산표")
            put(ws, r, 3, f"=C{a_open}", nf=ACC)
            put(ws, r, 7, f"=C{a_close}", nf=ACC)
            r += 1
            put(ws, r, 2, "차이(통장 − A, 0이어야 함)", b=True)
            put(ws, r, 3, f"=ROUND(C{qt}-C{r - 1},0)", b=True, nf=ACC)
            put(ws, r, 7, f"=ROUND(G{qt}-G{r - 1},0)", b=True, nf=ACC)
            put(ws, r, 9, f"=ABS(C{r})+ABS(G{r})+ABS(H{qt})", b=True, nf=ACC)
            put(ws, r, 10, f'=IF(I{r}<1,"일치","확인 - 통장과 A 현금 불일치")', b=True)
            wb.defined_names["재_현금통장차이"] = DefinedName("재_현금통장차이", attr_text=f"'B-1 현금'!$I${r}")
            r += 1
            put(ws, r, 2, "근거: " + ", ".join(bank.get("파일", []))[:300])
            r += 1
        else:
            put(ws, r, 2, "통장 거래내역 없음 - 은행조회서(라.)로 기말 잔액 확인, 거래 대사는 자금판으로 대신함")
            wb["검증"]["Z2"] = 0
            r += 1
        for m_ in (bank or {}).get("메모", []):
            put(ws, r, 2, m_)
            r += 1
        r += 1

        src = "통장" if accts else "자금판"
        if accts:
            cps = [{"유출입": "유입" if t["입금"] else "유출", "금액": t["입금"] or t["출금"], "거래일": t["일자"],
                    "항목": t["적요"], "_b": t} for v in accts.values() for t in v["거래"]]
        else:
            cps = [x for x in rows if x.get("유출입") in ("유입", "유출") and isinstance(x.get("거래일"), dt.datetime)
                   and start <= x["거래일"] <= cutoff and isinstance(x.get("금액"), (int, float)) and x["금액"]]
        r = section(ws, r, f"다. 현금 거래 대사 (A 현금 분개 ↔ {src} - 1:1 → 상계 → 합산 → 일자 차이" +
                    (" → 은행·세무 분류)" if not accts else ")"))
        groups = match_cash(ce, cps, src=src)
        head(ws, r, ["구분", "A 일자", "A 내역", "A 상대계정", "A 금액(입금 +)", f"{src} 일자", f"{src} 적요", f"{src} 금액(입금 +)",
                     "차이", "사유"], 2)
        r += 1
        t0 = r
        for tag, es, xs_, reason in groups:
            g0, gn = r, max(len(es), len(xs_), 1)
            for k in range(gn):
                e = es[k] if k < len(es) else None
                x = xs_[k] if k < len(xs_) else None
                fl = None if tag in MATCHED else PatternFill("solid", fgColor="FFDDEBF7" if tag == "은행·세무" else "FFFFE699")
                put(ws, r, 2, tag, fill=fl)
                if e:
                    put(ws, r, 3, e["일자"], nf=DATE)
                    put(ws, r, 4, e["내역"])
                    put(ws, r, 5, e["상대"])
                    put(ws, r, 6, e["금액"], nf=ACC)
                else:
                    for c in (3, 4, 5):
                        put(ws, r, c, None)
                    put(ws, r, 6, 0, nf=ACC)
                if x is not None and "_b" in x:
                    m = brow[id(x["_b"])]
                    put(ws, r, 7, f"='통장(원천)'!B{m}", nf=DATE)
                    put(ws, r, 8, f"='통장(원천)'!C{m}")
                    put(ws, r, 9, f"='통장(원천)'!E{m}-'통장(원천)'!D{m}", nf=ACC)
                elif x is not None:
                    m = mrow[id(x)]
                    put(ws, r, 7, f"='명세(B)'!E{m}", nf=DATE)
                    put(ws, r, 8, f"='명세(B)'!C{m}")
                    put(ws, r, 9, f"=IF('명세(B)'!B{m}=\"유입\",1,-1)*'명세(B)'!J{m}", nf=ACC)
                else:
                    put(ws, r, 7, None)
                    put(ws, r, 8, None)
                    put(ws, r, 9, 0, nf=ACC)
                if gn == 1:
                    put(ws, r, 10, f"=ROUND(F{r}-I{r},0)", nf=ACC)
                elif k == 0:
                    put(ws, r, 10, f"=ROUND(SUM(F{g0}:F{g0 + gn - 1})-SUM(I{g0}:I{g0 + gn - 1}),0)", nf=ACC)
                else:
                    put(ws, r, 10, 0, nf=ACC)
                put(ws, r, 11, reason if k == 0 else "↑ 같은 묶음", fill=fl)
                r += 1
        t1 = max(t0, r - 1)
        put(ws, r, 2, "합계", b=True, border=TOT)
        for c, col in ((6, "F"), (9, "I"), (10, "J")):
            put(ws, r, c, f"=SUM({col}{t0}:{col}{t1})", b=True, nf=ACC, border=TOT)
        r += 1
        put(ws, r, 2, "미대사 건수(0이어야 함)", b=True)
        put(ws, r, 3, f'=COUNTIF(B{t0}:B{t1},"A에만")+COUNTIF(B{t0}:B{t1},"{src}에만")+COUNTIF(B{t0}:B{t1},"부호 반대")',
            b=True, nf="#,##0")
        put(ws, r, 4, f'=IF(C{r}=0,"전부 대사","확인 - 노란 줄 거래의 증빙 확인")', b=True)
        wb.defined_names["재_현금미대사"] = DefinedName("재_현금미대사", attr_text=f"'B-1 현금'!$C${r}")
        if not accts:
            put(ws, r + 1, 2, "은행·세무 거래(참고 - 통장 대사)")
            put(ws, r + 1, 3, f'=COUNTIF(B{t0}:B{t1},"은행·세무")', nf="#,##0")
            put(ws, r + 1, 4, "예금이자·원천징수·세금 납부/환급·은행 제수수료 - 자금판에 원래 없는 거래, 통장으로 확인")
        r += 3

        r = section(ws, r, "라. 은행조회 대사 (계좌·조회 금액 입력)")
        head(ws, r, ["은행", "계좌번호", "계좌 용도", "장부 금액", "조회서 금액", "차이", "비고"], 2)
        r += 1
        c0 = r
        for _ in range(6):
            for c in range(2, 9):
                put(ws, r, c, None, fill=SKY_L if c in (2, 3, 4, 5, 6, 8) else None, nf=ACC if c in (5, 6, 7) else None)
            ws.cell(r, 7).value = f'=IF(F{r}="","",E{r}-F{r})'
            r += 1
        put(ws, r, 2, "합계", b=True, border=TOT)
        put(ws, r, 5, f"=SUM(E{c0}:E{r - 1})", b=True, nf=ACC, border=TOT)
        put(ws, r, 6, f"=SUM(F{c0}:F{r - 1})", b=True, nf=ACC, border=TOT)
        put(ws, r, 8, f'=IF(E{r}=0,"계좌 입력 필요",IF(ABS(E{r}-C{a_close})<1,"A 기말과 일치","A 기말과 다름"))')
        r += 2
        r = section(ws, r, "마. 수행감사절차")
        for t_ in ("- 기초 + 입금 − 출금 = 기말을 A 정산표와 대사함(가.) - 차이 0이어야 함",
                   "- 은행 거래내역의 계좌별 기초·기말 잔액을 A 정산표와 대사함(나.) - 차이 0이어야 함",
                   f"- A 현금 분개를 {src} 거래와 대사하고, 미대사 거래는 전부 사유를 확인함(다.)",
                   "- 은행조회서 회신 금액과 계좌별 장부 금액을 대사함(라.)"):
            ws.cell(r, 2, t_).font = font()
            r += 1
        conclusion(ws, r + 1)
        widths_(ws, (2, 26, 17, 30, 16, 17, 12, 30, 17, 14, 38))
        ws.freeze_panes = "C5"
        for c in CASH:
            ref[c] = "B-1 현금"
    return ref
