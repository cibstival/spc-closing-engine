
""
import re, datetime as dt
import openpyxl
from read_model import _d, _n, _row, nm

def _addm(d, n):
    import calendar
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))

def _rows(ws, maxc=60):
    return [list(r) for r in ws.iter_rows(max_col=maxc, values_only=True)]

def _variant(wb):
    names = wb.sheetnames
    if "CF" in names:
        rs = _rows(wb["CF"], 40)[:20]
        W = {nm(v) for r in rs for v in r if isinstance(v, str)}
        if "대출채권이자" in W and any("계산시작" in w for w in W):
            return "V1"
    for n in names:
        if n.startswith("CF(") or n == "Normal":
            rs = _rows(wb[n], 50)[:60]
            W = {nm(v) for r in rs for v in r if isinstance(v, str)}
            if "날짜" in W and ({"Pay", "Receive"} <= W or {"SPCPay", "SPCReceive"} <= W):
                return "V3" if n == "Normal" else "V2"
    return None

def detect(path):
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = wb.sheetnames
        if not ("CF" in names or "Normal" in names or any(n.startswith("CF(") for n in names)):
            wb.close()
            return False
        v = _variant(wb)
        wb.close()
        return v is not None
    except Exception:
        return False

TAX = re.compile(r"법인세|지방세|환급|원징")
FEE = re.compile(r"수수료|보수|보증료|신용평가|법률|법무|설립|결산|청산|등기|신탁|발행비용|세무조정|업무위탁|자산관리|당좌|대여금")

def _fee_rows(name, day, amt, recurring, deal_end, out, ic, src):
    ""
    if amt <= 0:
        return
    if re.search(r"대여금", name):
        out.append(_row("유출", name, "기타", day, amt, 구분=src))
        return
    if recurring:
        out.append(_row("유출", name, "수수료", day, amt, 시작=day, 종료=_addm(day, 12), 구분=src + " 매년 선급"))
    else:
        out.append(_row("유출", name, "수수료", day, amt, 구분=src + " 초기", 초기=True))
        if re.search(r"당좌", name):
            ic.append([name, day, amt, "당기비용", None, None, src])
        else:
            ic.append([name, day, amt, "선급(딜기간)", day, deal_end, src])

def _read_v1(wb, cutoff):
    rs = _rows(wb["CF"], 40)
    out, ic, memo = [], [], []
    h = next(i for i, r in enumerate(rs) if "대출채권이자" in [nm(v) for v in r])
    H = [nm(v) for v in rs[h]]
    col = lambda *ks: next((j for j, x in enumerate(H) if any(k == x or k in x for k in ks)), None)
    c_s, c_e = col("계산시작"), col("계산종료")

    rec_names = set()
    for r in rs[:h]:
        if any(nm(v) == "방식" for v in r):
            hdr = rs[rs.index(r) - 2] if rs.index(r) >= 2 else r
            for j, v in enumerate(r):
                if isinstance(v, str) and "선취" in v:
                    rec_names.add(nm(rs[rs.index(r) - 2][j]) if rs.index(r) >= 2 else "")
    roles = {}
    for j, x in enumerate(H):
        if not x:
            continue
        if x == "대출채권이자":
            roles[j] = ("유입", "대출채권", "이자", "기간")
        elif x == "취급수수료":
            roles[j] = ("유입", "취급수수료", "수수료", "선수")
        elif x == "할인이자":
            roles[j] = ("유출", "ABCP", "이자", "기간")
        elif x == "매입약정":
            roles[j] = ("유출", "매입약정수수료", "수수료", "기간")
        elif x == "ABL이자":
            roles[j] = ("유출", "ABL", "이자", "기간")
        elif x == "스왑지급":
            roles[j] = ("유출", "IRS 지급", "이자", "기간")
        elif x == "스왑수취":
            roles[j] = ("유입", "IRS 수취", "이자", "기간")
        elif x == "차입실행":
            roles[j] = ("유입", "한도대차입", "원금", None)
        elif x == "차입상환":
            roles[j] = ("유출", "한도대차입", "원금", None)
        elif x == "차입이자":
            roles[j] = ("유출", "한도대차입", "이자", "후취RCF")
        elif x in ("업무위탁", "자산관리", "세무조정") or x.startswith("신용평가"):
            roles[j] = ("유출", x.replace("법무법인", "·법무법인") + ("수수료" if "수수료" not in x else ""), "수수료", "연간")
        elif x == "추가매입수수료":
            roles[j] = ("유출", "추가매입약정수수료", "수수료", "초기")
        elif TAX.search(x):
            roles[j] = ("명목", x, "세금", None)
    deal_end = max((_d(r[c_e]) for r in rs[h + 1:] if c_e is not None and _d(r[c_e])), default=None)
    rcf_last = None
    for r in rs[h + 1:]:
        s, e = _d(r[c_s]) if c_s is not None else None, _d(r[c_e]) if c_e is not None else None
        if not s:
            continue
        for j, (io, it, kind, how) in roles.items():
            v = _n(r[j]) if j < len(r) else None
            if not v:
                continue
            amt = abs(v)
            if how == "기간" and e:
                out.append(_row(io, it, kind, s, amt, 시작=s, 종료=e, 구분="CF 회차표"))
            elif how == "선수":
                end = None
                out.append(_row(io, it, kind, s, amt, 구분="CF 회차표 취급수수료", 초기=True))
                ic.append([f"{it}({s:%y.%m})", s, amt, "선수(딜기간)", s, None, "하나CF 취급(연장)수수료"])
            elif how == "후취RCF":
                if rcf_last and s > rcf_last:
                    out.append(_row(io, it, kind, s, amt, 시작=rcf_last, 종료=s, 구분="CF 차입이자(후취)"))
                else:
                    out.append(_row(io, it, kind, s, amt, 구분="CF 차입이자"))
            elif how == "연간":
                _fee_rows(it, s, amt, True, deal_end, out, ic, "CF 회차표")
            elif how == "초기":
                _fee_rows(it, s, amt, False, deal_end, out, ic, "CF 회차표")
            else:
                out.append(_row(io, it, kind, s, amt, 구분="CF 회차표"))
            if it == "한도대차입" and kind in ("원금", "이자"):
                rcf_last = s

    ics = [x for x in ic if x[3] == "선수(딜기간)"]
    for k, x in enumerate(ics):
        x[5] = ics[k + 1][1] if k + 1 < len(ics) else deal_end
    for x in ic:
        if x[3] == "선급(딜기간)" and x[5] is None:
            x[5] = deal_end
    return out, ic, [], memo

def _abcp_tables(rs):
    ""
    out = []
    for i, r in enumerate(rs):
        H = [nm(v) for v in r]
        starts = [j for j, x in enumerate(H) if x == "회차" and j + 2 < len(H) and H[j + 1] == "발행일" and H[j + 2] == "만기일"]
        for j0 in starts:
            seg = H[j0:j0 + 12]
            def c(*ks):
                k = next((k for k, x in enumerate(seg) if any(x == y for y in ks)), None)
                return None if k is None else j0 + k
            cf = c("발행한도금액", "신용공여금액")
            cd = c("발행금액", "할인금액")
            cm = c("매입약정수수료")
            title = ""
            for rr in rs[max(0, i - 2):i + 1]:
                for v in rr[j0 - 1:j0 + 6]:
                    if isinstance(v, str) and "ABCP" in v:
                        title = v.strip(" []")
            for rr in rs[i + 1:i + 40]:
                s, e = _d(rr[j0 + 1]) if j0 + 1 < len(rr) else None, _d(rr[j0 + 2]) if j0 + 2 < len(rr) else None
                if not (s and e):
                    if any(isinstance(v, str) and "만기" in v for v in rr[j0:j0 + 2]):
                        break
                    continue
                face = _n(rr[cf]) if cf is not None else None
                disc = _n(rr[cd]) if cd is not None else None
                fee = _n(rr[cm]) if cm is not None else None
                add = _n(rr[cm + 2]) if cm is not None and cm + 2 < len(rr) and H[cm + 1] == "" else None
                out.append((s, e, face, disc, fee, title or "ABCP"))
    return out

def _cost_table(rs):
    ""
    out = {}
    for i, r in enumerate(rs):
        H = [nm(v) for v in r]
        if "Initial" in H and any(x.startswith("On-going(1Y)") or x == "On-going(1Y)" for x in H):
            ci = H.index("Initial")
            co = next(j for j, x in enumerate(H) if x.startswith("On-going(1Y)"))
            jn = ci - 1
            for rr in rs[i + 1:i + 30]:
                n_ = rr[jn] if jn < len(rr) else None
                if not isinstance(n_, str) or nm(n_) in ("합계",) or n_.startswith("<"):
                    if isinstance(n_, str) and nm(n_) == "합계":
                        break
                    continue
                out[nm(n_)] = bool(_n(rr[co]))
    return out

def _irs_periods(wb):
    ""
    out = {"Pay": [], "Receive": []}
    for n in wb.sheetnames:
        if not n.upper().startswith("IRS") or "파생팀" in n or "예시" in n:
            continue
        rs = _rows(wb[n], 12)
        side = None
        for r in rs:
            t = " ".join(str(v) for v in r if isinstance(v, str))
            if "Pay" in t and "*" in t:
                side = "Pay"
            elif "Receive" in t and "*" in t:
                side = "Receive"
            ds = [_d(v) for v in r[2:6]]
            if side and ds[0] and ds[1] and ds[2]:
                out[side].append((ds[0], ds[1], ds[2]))
        break
    return out

def _read_matrix(wb, cutoff, sheet):
    rs = _rows(wb[sheet], 50)
    out, ic, memo = [], [], []
    h = next(i for i, r in enumerate(rs) if "날짜" in [nm(v) for v in r] and len([v for v in r if v]) > 8)
    H = [nm(v) for v in rs[h]]
    G = [nm(v) for v in rs[h - 2]] if h >= 2 else [""] * len(H)
    grp, cur = [], ""
    for j in range(len(H)):
        if j < len(G) and G[j]:
            cur = G[j]
        grp.append(cur)
    c_date = H.index("날짜")
    abcp = _abcp_tables(rs)
    cost = _cost_table(rs)
    irs = _irs_periods(wb)

    deal_end = max((e for _, e, face, *_x in abcp if face), default=None)
    for r in rs[:h]:
        for j, v in enumerate(r[:6]):
            if isinstance(v, str) and nm(v).rstrip(":") in ("만기일",) and j + 1 < len(r) and _d(r[j + 1]):
                deal_end = max(deal_end or _d(r[j + 1]), _d(r[j + 1]))
    data = []
    for r in rs[h + 1:]:
        d_ = _d(r[c_date]) if c_date < len(r) else None
        if d_:
            data.append((d_, r))
    dates = [d_ for d_, _ in data]

    def nxt(j, d_):
        ""
        for d2, r in data:
            if d2 > d_ and j < len(r) and _n(r[j]):
                return d2
        later = [d2 for d2 in dates if d2 > d_]
        return later[0] if later else None

    irs_cols = [j for j, x in enumerate(H) if x in ("Pay", "Receive", "SPCPay", "SPCReceive")]
    abcp_disc_cols = [j for j, x in enumerate(H) if x == "할인금액"]
    for j, x in enumerate(H):
        if not x or j == c_date or x in ("In-Out", "in-out", "Sum", "sum", "합계") or x.startswith("RCF누적") \
                or x.startswith("(전영업일)") or x.startswith("CD"):
            continue
        g = grp[j]
        for d_, r in data:
            v = _n(r[j]) if j < len(r) else None
            if not v:
                continue
            amt = abs(v)
            io = "유입" if v > 0 else "유출"
            src = f"{sheet} 매트릭스"
            if x in ("원금", "인수대금"):
                out.append(_row(io, "기초자산" if x == "원금" else "신종자본증권", "원금", d_, amt, 구분=src))
            elif x in ("이자", "사채이자"):
                e = nxt(j, d_)
                out.append(_row("유입", "대출채권" if x == "이자" else "신종자본증권", "이자", d_, amt, 시작=d_, 종료=e,
                                구분=src + " 이자(선취)"))
            elif x in ("인수수수료", "수수료") and v > 0:
                out.append(_row("유입", x, "수수료", d_, amt, 구분=src, 초기=True))
                ic.append([f"{x} 수취", d_, amt, "선수(딜기간)", d_, deal_end, src])
            elif j in irs_cols:
                side = "Pay" if "Pay" in x else "Receive"
                name = f"IRS {'지급' if side == 'Pay' else '수취'}" + (f"({g})" if g.startswith("IRS(") else "")
                per = next(((s, e) for s, e, p in irs[side] if p == d_), None)
                if per is None:
                    per = (d_, nxt(j, d_))
                out.append(_row(io, name, "이자", d_, amt, 시작=per[0], 종료=per[1], 구분=src))
            elif x.startswith("RCF") and "이자" in x:
                base = j - 2
                prev = max((d2 for d2, rr in data if d2 < d_ and ((j < len(rr) and _n(rr[j])) or
                                                                 (base < len(rr) and _n(rr[base])))), default=None)
                name = x.replace("이자", "").strip() or "RCF"
                out.append(_row("유출", name, "이자", d_, amt, 시작=prev, 종료=d_ if prev else None,
                                구분=src + " RCF 이자(후취)"))
            elif x.startswith("RCF"):
                out.append(_row(io, x, "원금", d_, amt, 구분=src))
            elif x == "할인금액" or x == "상환금액":
                continue
            elif x == "매입약정수수료":
                continue
            elif (x == "추가매입약정수수료" or (x == "수수료" and g.startswith("ABCP"))) and v < 0:
                tag = re.search(r"신한|하나", g)
                nm_t = "추가매입약정수수료" + (f"({tag.group(0)})" if tag else "")
                out.append(_row("유출", nm_t, "수수료", d_, amt, 구분=src, 초기=True))
                ic.append([nm_t, d_, amt, "선급(딜기간)", d_, deal_end, src])
            elif TAX.search(x) or x.startswith("예금이자"):
                out.append(_row(io, x, "세금" if TAX.search(x) else "기타", d_, amt, 구분=src))
            elif FEE.search(x) or x.startswith("기타수수료") or x in ("보증료",):
                rec = cost.get(x, cost.get(x.replace("수수료", ""), False))
                if not rec:
                    rec = any(k.startswith(x[:4]) and v_ for k, v_ in cost.items())
                if io == "유입":
                    out.append(_row(io, x, "기타", d_, amt, 구분=src))
                else:
                    _fee_rows(x, d_, amt, rec, deal_end, out, ic, src)
            else:
                out.append(_row(io, x, "기타", d_, amt, 구분=src))

    legs = {}
    for x_ in out:
        if x_["항목"].startswith("IRS ") and x_.get("시작"):
            m_ = re.search(r"\(IRS\((.+?)\)\)", x_["항목"])
            grp_ = f"({m_.group(1)})" if m_ else ""
            legs.setdefault((grp_, x_["시작"], x_["종료"]), []).append(x_)
    for (grp_, s_, e_), ls in legs.items():
        if len(ls) == 2 and {l["유출입"] for l in ls} == {"유입", "유출"}:
            net = sum(l["금액"] if l["유출입"] == "유입" else -l["금액"] for l in ls)
            for l in ls:
                out.remove(l)
            if net:
                out.append(_row("유입" if net > 0 else "유출", f"IRS 정산{grp_}", "이자", ls[0]["거래일"], abs(net),
                                시작=s_, 종료=e_, 구분="IRS 지급·수취 순액(같은 기간)"))

    for s, e, face, disc, fee, title in abcp:
        if not face or not disc:
            continue
        nm_t = "ABCP" if not re.search(r"신한|하나", title) else f"ABCP({re.search(r'신한|하나', title).group(0)})"
        out.append(_row("유입", nm_t, "원금", s, face, 구분="ABCP 회차표 발행"))
        out.append(_row("유출", nm_t, "이자", s, face - disc, 시작=s, 종료=e, 대상금액=face, 구분="ABCP 회차표 할인이자(선취)"))
        out.append(_row("유출", nm_t, "원금", e, face, 구분="ABCP 회차표 상환"))
        if fee:
            out.append(_row("유출", f"매입약정수수료{nm_t[4:]}", "수수료", s, fee, 시작=s, 종료=e, 구분="ABCP 회차표"))
    return out, ic, [], memo

def read(path, cutoff=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    v = _variant(wb)
    if v == "V1":
        rows, ic, tr, memo = _read_v1(wb, cutoff)
    else:
        sheet = "Normal" if v == "V3" else next(n for n in wb.sheetnames if n.startswith("CF("))
        rows, ic, tr, memo = _read_matrix(wb, cutoff, sheet)
    memo.insert(0, f"하나CF {v}")
    return {"rows": rows, "ic": ic, "tranches": tr, "memo": memo}
