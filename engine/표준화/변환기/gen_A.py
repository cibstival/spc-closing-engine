
""
import os, re, sys, math, shutil, datetime as dt
from collections import OrderedDict, defaultdict
import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import convert_A as ca

CASH_CODES = (111, 114, 118)
ACC = {"미수수익": 115, "선수수익": 212, "선급비용": 113, "미지급비용": 211}
VALUATION = {132, 133, 141, 233, 237} | set(range(412, 419))
PREPAID_TAX = (112, 134)
REFUND = 116
RE_CODES = (421, 422, 423)
PRIN = (120, 121, 128, 216, 219, 220, 221, 223, 224, 225, 226, 236, 240)
TAXRE = re.compile(r"세무서|지방소득세|지방소득|국세|법인세|환급")
FEEWORD = re.compile(r"수수료|매입약정|법적\s*절차|송달료|소송|공증|등기|수수|금융감독원|금감원|분담금|송금|발급|배송|증명|인감|등본|어음책|결제연장|감사|기장|세무|회계|법무|신평|신용평가|보수|공고")
TAXPAY = re.compile(r"법인세|지방소득세|세금납부")
WH_PAY = 215
CPRE = re.compile(r"ABSTB|ABCP|기업어음|CP|전자단기사채|전단채")
GENERIC = re.compile(r"^(수수료납부|기타이익|기타|이체|대체|입금|출금|타행이체)$")

def nm(v):
    return re.sub(r"\s", "", str(v or ""))

def d_(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    return None

def read_A(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    read_A.last_path = path
    g = wb["일반사항"]
    gen, kisu, company = {}, None, None
    for r in range(1, 20):
        lab = nm(g.cell(r, 1).value)
        if lab in ("전기초", "전기말", "당기초", "당기말"):
            try:
                gen[lab] = dt.datetime(int(g.cell(r, 2).value), int(g.cell(r, 3).value), int(g.cell(r, 4).value))
            except (TypeError, ValueError):
                pass
        if lab == "당기기수":
            kisu = g.cell(r, 2).value
        if nm(g.cell(r, 5).value) == "회사명":
            company = g.cell(r + 1, 5).value
    if "정산표" not in wb.sheetnames:
        raise ValueError(f"A에 '정산표' 시트가 없음 - 표준 A가 아님({os.path.basename(path)})")
    t = wb[ca.ledger_sheet_name(wb)]
    pos = next(((r, c) for r in range(1, 31) for c in range(1, 7) if nm(t.cell(r, c).value) == "코드"), None)
    if pos is None:
        raise ValueError(f"A 정산표 1~30행에 '코드' 머리글이 없음 - 표준 A가 아님({os.path.basename(path)})")
    hr = pos[0]
    H = [nm(t.cell(hr, c).value) for c in range(1, 20)]
    ci = {k: H.index(k) + 1 for k in ("코드", "기초잔액", "차변", "대변", "기말잔액")}
    tb = {}
    for r in range(hr + 1, t.max_row + 1):
        c = t.cell(r, ci["코드"]).value
        if isinstance(c, (int, float)):
            tb[int(c)] = {k: (t.cell(r, ci[k]).value or 0) for k in ("기초잔액", "차변", "대변", "기말잔액")}
            if "정상" in H:
                tb[int(c)]["정상"] = t.cell(r, H.index("정상") + 1).value
            for k in ("전기초잔액", "전기차변", "전기대변", "전기금액"):
                if k in H:
                    v_ = t.cell(r, H.index(k) + 1).value
                    tb[int(c)][k] = v_ if isinstance(v_, (int, float)) else 0
    j = wb["분개"]
    jr = next(r for r in range(1, 12) if nm(j.cell(r, 1).value) == "기수")
    JH = [nm(j.cell(jr, c).value) for c in range(1, 14)]
    col = lambda k, n=0: [i + 1 for i, v in enumerate(JH) if v == k][n]
    cK, cD, cDC, cDA, cCC, cCA, cM, cG = (col("기수"), col("날짜"), col("코드", 0), col("금액", 0), col("코드", 1),
                                          col("금액", 1), col("내역"), col("구분"))
    jn = []
    for r in range(jr + 1, j.max_row + 1):
        k = j.cell(r, cK).value
        if not isinstance(k, (int, float)):
            continue
        dc, cc = j.cell(r, cDC).value, j.cell(r, cCC).value
        jn.append({"기수": int(k), "구분": j.cell(r, cG).value, "date": d_(j.cell(r, cD).value),
                   "dc": int(dc) if isinstance(dc, (int, float)) else None, "da": j.cell(r, cDA).value,
                   "cc": int(cc) if isinstance(cc, (int, float)) else None, "ca": j.cell(r, cCA).value,
                   "memo": j.cell(r, cM).value})
    return {"path": path, "gen": gen, "기수": int(kisu) if isinstance(kisu, (int, float)) else None, "company": company, "tb": tb, "jn": jn}

def read_B(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["자금판_명세"]
    hr = next(r for r in range(1, 12) if nm(ws.cell(r, 1).value) == "No")
    H = [nm(ws.cell(hr, c).value) for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        v = {H[c - 1]: ws.cell(r, c).value for c in range(1, len(H) + 1) if H[c - 1]}
        if v.get("No") is None and not v.get("항목"):
            continue
        v["거래일"] = d_(v.get("거래일"))
        rows.append(v)
    ic = []
    bw = wb["결산보정"]
    r3 = next((r for r in range(1, bw.max_row + 1) if str(bw.cell(r, 1).value or "").startswith("3.")), None)
    if r3:
        h3 = [nm(bw.cell(r3 + 1, c).value) for c in range(1, 12)]
        for r in range(r3 + 2, r3 + 40):
            v = {h3[c - 1]: bw.cell(r, c).value for c in range(1, 12) if h3[c - 1]}
            if v.get("항목") and isinstance(v.get("결산금액"), (int, float)) and v["결산금액"]:
                ic.append(v)
    amort, trs, unamort = 0, [], None
    trs_all = []
    if "트랜치_전체" in wb.sheetnames:
        tw = wb["트랜치_전체"]
        h_ = [nm(tw.cell(1, c).value) for c in range(1, 12)]
        if "액면금액" in h_ and "만기일" in h_:
            for r in range(2, tw.max_row + 1):
                f_, m_ = tw.cell(r, h_.index("액면금액") + 1).value, d_(tw.cell(r, h_.index("만기일") + 1).value)
                if isinstance(f_, (int, float)) and m_:
                    trs_all.append((f_, m_))
    if "사할차상각" in wb.sheetnames:
        s = wb["사할차상각"]
        hr2 = next((r for r in range(1, 15) if nm(s.cell(r, 1).value) == "구분"), None)
        if hr2:
            h2 = [nm(s.cell(hr2, c).value) for c in range(1, 15)]
            if "당기상각액" in h2:
                c_ = h2.index("당기상각액") + 1
                for r in range(hr2 + 1, hr2 + 40):
                    if nm(s.cell(r, 1).value).startswith("합"):
                        break
                    v = s.cell(r, c_).value
                    amort += v if isinstance(v, (int, float)) else 0
                    if "기준일미상각" in h2:
                        u_ = s.cell(r, h2.index("기준일미상각") + 1).value
                        unamort = (unamort or 0) + (u_ if isinstance(u_, (int, float)) else 0)
                    f_, m_ = s.cell(r, 2).value, d_(s.cell(r, 4).value)
                    if isinstance(f_, (int, float)) and m_:
                        trs.append((f_, m_))
    ad_on = "추가자산관리수수료" in wb.sheetnames and bool(wb["추가자산관리수수료"]["C9"].value)
    sh_cost, sh_day = None, None
    if "계약조건" in wb.sheetnames:
        for r in wb["계약조건"].iter_rows(values_only=True):
            labs = [i for i, v in enumerate(r or ()) if isinstance(v, str)]
            if not labs:
                continue
            i0, rest = labs[0], r[labs[0] + 1:]
            if nm(r[i0]) == "사할차대상":
                sh_cost = next((v for v in rest if isinstance(v, (int, float)) and not isinstance(v, bool)), None)
            if nm(r[i0]).startswith("딜개시일"):
                sh_day = next((v for v in rest if isinstance(v, dt.datetime)), sh_day)
    return {"sh_cost": sh_cost, "sh_day": sh_day, "rows": rows, "ic": ic, "amort": amort, "ad_on": ad_on, "trs": trs_all or trs,
            "unamort": (math.floor(unamort + 1e-6) if isinstance(unamort, (int, float)) else unamort)}

def learn(prior_A, prior_B, p_start, p_end, cash):
    ""
    jn = [e for e in prior_A["jn"] if e["구분"] == "거래" and e["date"] and p_start <= e["date"] <= p_end]
    used, out = set(), {}

    def side(e):
        if e["dc"] in cash and e["cc"] not in cash:
            return "유입", e["cc"], e["da"] or e["ca"]
        if e["cc"] in cash and e["dc"] not in cash:
            return "유출", e["dc"], e["ca"] or e["da"]
        return None
    J = [(i, side(e), e) for i, e in enumerate(jn) if side(e)]
    amt_map = {}
    for _, s_, e in J:
        if s_[1] in PRIN and s_[2]:
            amt_map.setdefault(round(s_[2]), set()).add(s_[1])
    out["_amt"] = amt_map
    for x in prior_B["rows"]:
        io, amt, d = x.get("유출입"), x.get("거래금액"), x.get("거래일")
        if io not in ("유입", "유출") or not isinstance(amt, (int, float)) or not amt or not d or not (p_start <= d <= p_end):
            continue
        key = (nm(x.get("항목")), x.get("금액구분"), io)
        near = [(i, s, e) for i, s, e in J if i not in used and s[0] == io and abs((e["date"] - d).days) <= 3]
        hit = next(((i, s) for i, s, e in near if abs((s[2] or 0) - amt) < 1), None)
        if hit:
            used.add(hit[0])
            out.setdefault(key, [(hit[1][1], 1.0)])
            continue
        for a in range(len(near)):
            for b in range(a + 1, len(near)):
                ia, sa, ea = near[a]
                ib, sb, eb = near[b]
                if ea["date"] == eb["date"] and abs((sa[2] or 0) + (sb[2] or 0) - amt) < 1:
                    used.update((ia, ib))
                    out.setdefault(key, [(sa[1], sa[2] / amt), (sb[1], sb[2] / amt)])
                    break
            else:
                continue
            break
    return out

def author_unamort(spc_dir, cutoff):
    ""
    import glob as _g
    fs = []
    for f in _g.glob(os.path.join(spc_dir, "**", "B*결산보정*.xlsx"), recursive=True):
        m = re.search(r"\((20\d{2})\.(\d{2})\)", os.path.basename(f))
        if m and dt.datetime(int(m.group(1)), int(m.group(2)), 1) < cutoff.replace(day=1):
            fs.append((m.group(1) + m.group(2), f))
    for _, f in sorted(fs, reverse=True)[:2]:
        try:
            wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
            for n in wb.sheetnames:
                if not re.search(r"사발차|사채할인", n) or re.search(r"발행비", n):
                    continue
                for r in wb[n].iter_rows(values_only=True):
                    for i, v in enumerate(r):
                        if isinstance(v, dt.datetime) and v.date() == cutoff.date():
                            nxt = next((x for x in r[i + 1:] if isinstance(x, (int, float))), None)
                            if nxt is not None and i > 0:
                                return float(nxt)
        except Exception:
            continue
    return None

def author_schedules(spc_dir, prev, cutoff):
    ""
    import glob as _g
    fs = []
    for f in _g.glob(os.path.join(_g.escape(spc_dir), "**", "B*결산보정*.xlsx"), recursive=True):
        m = re.search(r"\((20\d{2})\.(\d{2})\)", os.path.basename(f))
        if m and dt.datetime(int(m.group(1)), int(m.group(2)), 1) < cutoff.replace(day=1):
            fs.append((m.group(1) + m.group(2), f))
    nz = lambda v: re.sub(r"\s", "", str(v or ""))
    for _, f in sorted(fs, reverse=True)[:2]:
        out = []
        try:
            wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
            for n in wb.sheetnames:
                if not re.search(r"사발차|사채할인", n) or re.search(r"발행비", n):
                    continue
                rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
                hs = [i for i, r in enumerate(rows) if {"일자", "할인발행상각", "사할차"} <= {nz(x) for x in r}]
                for k, h in enumerate(hs):
                    H = [nz(x) for x in rows[h]]
                    cd, cf, ch = H.index("일자"), H.index("할인발행상각"), H.index("사할차")
                    sc = []
                    for r in rows[h + 1:hs[k + 1] if k + 1 < len(hs) else None]:
                        if len(r) > ch and isinstance(r[cd], dt.datetime) and isinstance(r[ch], (int, float)):
                            sc.append((r[cd], r[cf] if isinstance(r[cf], (int, float)) else 0, r[ch]))
                        elif sc:
                            break

                    def at(d, off=0):
                        i = max((i for i, x in enumerate(sc) if x[0] <= d), default=None)
                        if i is None:
                            return None
                        if i + 1 >= len(sc) or sc[i][0] == d:
                            return sc[i][2]
                        return sc[i][2] - int(sc[i + 1][1] * ((d - sc[i][0]).days + off) / (sc[i + 1][0] - sc[i][0]).days)
                    if len(sc) >= 3:
                        out.append((at(prev), at(cutoff), at(prev, 1), at(cutoff, 1)))
        except Exception:
            continue
        if out:
            return out
    return []

def cum_interest(P, p_end, cutoff, code, bal):
    ""
    e2 = [e for e in P["jn"] if e["기수"] == P["기수"] and e["구분"] == "결산보정" and e["cc"] == code and (e["da"] or 0) > 0]
    e1 = [e for e in P["jn"] if e["기수"] == P["기수"] and e["구분"] == "전기 결산보정 취소" and e["cc"] == code and (e["da"] or 0) < 0]
    if len(e2) != 1 or len(e1) != 1 or not bal:
        return None
    a2, a1 = round(e2[0]["da"]), round(-e1[0]["da"])
    p0 = e1[0]["date"]
    if not p0 or a2 <= a1:
        return None
    prev = p0 if (p0 + dt.timedelta(days=1)).day == 1 else p0 - dt.timedelta(days=1)
    r0 = (a2 - a1) / (p_end - prev).days * 365 / bal
    for r in {round(r0, 4), round(r0, 5), round(r0, 6)}:
        if r <= 0:
            continue
        n = round(a2 * 365 / (bal * r))
        for m in (n, n + 1, n - 1):
            if int(bal * r * m / 365 + 1e-6) == a2 and int(bal * r * (m - (p_end - prev).days) / 365 + 1e-6) == a1:
                m3 = m + (cutoff - p_end).days
                return int(bal * r * m3 / 365 + 1e-6), e2[0]["dc"], f"{bal:,.0f} × {r:.4%} × {m3}/365"
    return None

def periodic_accrual(P, cr2, pl, cashset, acc, p_end, cutoff):
    ""
    from convert_B import add_months
    ap = [z for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["dc"] == pl and z["cc"] == acc and (z["da"] or 0) > 0]
    if not ap:
        return None
    pay = {(z["date"], round(z["da"])) for z in P["jn"] if z["dc"] == pl and z["cc"] in cashset and (z["da"] or 0) > 0 and z["date"] and z["date"] <= p_end}
    cur = {(z[0], round(z[3])) for z in cr2 if z[1] == "유출" and z[2] == pl and p_end < z[0] <= cutoff}
    eom = lambda d: (d + dt.timedelta(days=1)).day == 1
    step = lambda d, m: (add_months(d + dt.timedelta(days=1), m) - dt.timedelta(days=1)) if eom(d) else add_months(d, m)
    out = []
    for z in ap:
        a, hit = round(z["da"]), None
        for Q in sorted({q for _, q in pay | cur if q >= a - 1}):
            ds = sorted({d for d, q in pay | cur if q == Q})
            gap = {round((y - x).days / 30.44) for x, y in zip(ds, ds[1:]) if (y - x).days > 20}
            if len(gap) != 1 or min(gap) not in (1, 3, 6, 12):
                continue
            m = min(gap)
            if abs(a - Q) <= 1:
                hit = (Q, m, step(p_end, -m), p_end, 0)
            else:
                for n in range(0, m * 31 + 1):
                    h0 = p_end - dt.timedelta(days=n)
                    for i0 in {step(h0, m), add_months(h0, m)}:
                        for o in (0, 1):
                            if int(Q * (n + o) / (i0 - h0).days) == a:
                                hit = hit or (Q, m, h0, i0, o)
            if hit:
                break
        if not hit:
            return None
        Q, m, h, i, o_ = hit
        for _ in range(sum(1 for d, q in cur if q == Q)):
            h, i = i, step(i, m)
        if cutoff > i + dt.timedelta(days=12) or h > cutoff + dt.timedelta(days=5):
            return None
        if abs(round(z["da"]) - Q) <= 1 and h < cutoff < i:
            return None
        v = Q if cutoff >= i else max(0, int(Q * ((cutoff - h).days + o_) / (i - h).days))
        out.append((z.get("memo") or "", v, f"{Q:,} × {min((cutoff - h).days + o_, (i - h).days)}/{(i - h).days}일"))
    return out

def monthly_fee(a, cr2, pl, p_end, cutoff, repaid, bal_end):
    ""
    from convert_B import add_months
    cur = sorted((z for z in cr2 if z[1] == "유출" and z[2] == pl and p_end < z[0] <= cutoff), key=lambda z: z[0])
    for z in cur:
        q = round(z[3])
        if q <= a or (z[0] - p_end).days > 100:
            continue
        for m in (1, 3, 6):
            for sh in range(0, 6):
                i0 = z[0] - dt.timedelta(days=sh)
                h0 = add_months(i0, -m)
                if not h0 <= p_end < i0:
                    continue
                N, n = (i0 - h0).days, (p_end - h0).days
                o = next((o for o in (0, 1) if abs(int(q * (n + o) / N) - round(a)) <= (1 if q % 10 else 0)), None)
                if o is None:
                    continue
                tag = re.sub(r"\s", "", str(z[4]))
                same = [x for x in cur if re.sub(r"\s", "", str(x[4])) == tag]
                last = same[-1]
                H, k = i0, 1
                while add_months(i0, m * k) <= cutoff:
                    H = add_months(i0, m * k)
                    k += 1
                if abs((last[0] - H).days) > 6:
                    return None
                I = add_months(H, m)
                nx = round(last[3])
                rp = sum(v for d_, v in repaid if abs((d_ - last[0]).days) <= 3)
                if rp and bal_end:
                    nx = int(nx * bal_end / (bal_end + rp) + 1e-6)
                v = int(nx * ((cutoff - H).days + o) / (I - H).days + 1e-6)
                return v, f"{nx:,} × {(cutoff - H).days + o}/{(I - H).days}일"
    return None

def day_count(a, pays, on):
    ""
    from convert_B import add_months
    hit = {}
    for d0, q in pays:
        for m in (1, 3, 6, 12):
            nx = add_months(d0, m)
            N = (nx - d0).days
            if not d0 <= on < nx or q <= a:
                continue
            r = round(a * N / q)
            if abs(q * r / N - a) <= 1 and abs((nx - on).days - r) <= 1:
                hit[(nx - on).days - r] = (d0, q, N, r, (nx - on).days - r)
    return next(iter(hit.values())) if len(hit) == 1 else None

def prepaid_carry(P, e, cashset, p_end, cutoff):
    ""
    from convert_B import add_months
    v0 = round(e["da"])
    for d0, a0 in sorted({(z["date"], round(z["da"])) for z in P["jn"] if z["dc"] == e["cc"] and z["cc"] in cashset and (z["da"] or 0) > v0
                          and z["date"] and z["date"] <= p_end}, reverse=True):
        for m in (12, 6, 3):
            nx = add_months(d0, m)
            for k in (1, 2, 3):
                for o in (1, 0):
                    r0, N = (nx - p_end).days - o, (nx - d0).days
                    if r0 > 0 and abs(a0 / k * r0 / N - v0) < 1:
                        r1 = (nx - cutoff).days - o
                        return (int(a0 / k * r1 / N + 1e-6), f"{a0 / k:,.0f} × {r1}/{N}일") if r1 > 0 else (0, "기간 만료")
    memo = re.sub(r"\s", "", str(e.get("memo") or ""))
    old = [z for z in P["jn"] if z["구분"] == "전기 결산보정 취소" and z["기수"] == P["기수"] and z["dc"] == e["dc"] and z["cc"] == e["cc"]
           and re.sub(r"\s", "", str(z.get("memo") or "")) == memo and (z["da"] or 0) < 0 and z["date"]]
    paid = any(z["dc"] == e["cc"] and z["cc"] in cashset and z["구분"] == "거래" and z["기수"] == P["기수"] and len(memo) >= 4
               and re.sub(r"\s", "", str(z.get("memo") or ""))[:4] == memo[:4] for z in P["jn"])
    if len(old) == 1 and not paid and memo:
        v1, n = round(-old[0]["da"]), (p_end - old[0]["date"]).days
        if v1 > v0 and n > 0:
            v = max(0, round(v0 - (v1 - v0) / round(n / 30.4) * round((cutoff - p_end).days / 30.4)))
            return v, f"직전 두 결산 {v1:,} → {v0:,}과 같은 속도"
    return None

def gross_deposit(net, tx=None):
    ""
    g0 = int(net / (1 - (tx or {}).get("법인세율", 0.14) * (1 + (tx or {}).get("지방세비율", 0.1))))
    for G in [round(net)] + list(range(max(1, g0 - 40), g0 + 41)):
        tx = tx or {}
        t1 = int(G * tx.get("법인세율", 0.14) / 10) * 10
        t2 = int(t1 * tx.get("지방세비율", 0.1) / 10) * 10
        if t1 < tx.get("소액부징수", 1000):
            t1 = t2 = 0
        if G - t1 - t2 == round(net):
            return G, t1, t2
    return None

def cash_code(prior_A):
    cnt = defaultdict(int)
    for e in prior_A["jn"]:
        for c in (e["dc"], e["cc"]):
            if c in CASH_CODES:
                cnt[c] += 1
    return max(cnt, key=cnt.get) if cnt else 111

def generate(prior_A_path, b_path, cutoff, prior_B_path=None, inputs=None, spc_dir=None, spc=None):
    ""
    std, name2, _ = ca.load_chart()
    P = read_A(prior_A_path)
    B = read_B(b_path)
    PB = read_B(prior_B_path) if prior_B_path else None
    inputs = inputs or {}
    rep = []
    p_start, p_end = P["gen"].get("당기초"), P["gen"].get("당기말")
    import settings
    ST = settings.load(spc) if spc else settings.load("")
    if ST.get("기수기준"):
        try:
            per = settings.period(ST, cutoff)
            start, kisu = per["당기초"], per["기수"]
        except ValueError as e:
            if "제1기" not in str(e) or P["기수"] != 1:
                raise
            start, kisu = p_start, 1
            rep.append(f"확인 - {e}: 직전 A 제1기 당기초 {p_start:%Y-%m-%d}로")
        if start != p_end + dt.timedelta(days=1) and kisu != P["기수"]:
            raise ValueError(f"기간이 이어지지 않음(당기초 {start:%Y-%m-%d}, 직전 기말 {p_end:%Y-%m-%d}, 기수 {P['기수']}→{kisu})")
    else:
        start = p_end + dt.timedelta(days=1)
        kisu = (P["기수"] or 0) + 1
        rep.append("확인 - 셋팅 없음: 직전 기말 다음 날부터 새 기수로 가정")
    interim = kisu == P["기수"]
    new_from = p_end + dt.timedelta(days=1)
    cash = ST["현금계정"] if ST.get("_file") else cash_code(P)
    TX = ST["원천세"]
    cashset = {cash}
    big = lambda c: std.get(c, {}).get("big")

    if interim:
        opening = {c: v["기초잔액"] for c, v in P["tb"].items() if big(c) in ("자산", "부채", "자본") and v["기초잔액"]}
        ni_prev = 0
        re_c = next((c for c in RE_CODES if P["tb"].get(c, {}).get("기초잔액")), 421)
    else:
        opening = {c: v["기말잔액"] for c, v in P["tb"].items() if big(c) in ("자산", "부채", "자본") and v["기말잔액"]}
        ni_prev = sum((v["기말잔액"] if big(c) == "수익" else -v["기말잔액"]) for c, v in P["tb"].items() if big(c) in ("수익", "비용"))
        re_c = next((c for c in RE_CODES if P["tb"].get(c, {}).get("기말잔액")), 421)
        opening[re_c] = opening.get(re_c, 0) + ni_prev
    groups = OrderedDict([((kisu - 1, "거래"), []), ((kisu - 1, "결산보정"), []),
                          ((kisu, "전기 결산보정 취소"), []), ((kisu, "거래"), []), ((kisu, "결산보정"), [])])
    for e in P["jn"]:
        if interim:
            if e["기수"] == kisu - 1 and e["구분"] in ("거래", "결산보정"):
                groups[(kisu - 1, e["구분"])].append(dict(e))
            elif e["기수"] == kisu and e["구분"] in ("전기 결산보정 취소", "거래"):
                groups[(kisu, e["구분"])].append(dict(e))
            elif e["기수"] == kisu and e["구분"] == "결산보정" and ((e["dc"] == 222 and big(e["cc"]) == "비용") or (
                    e["cc"] == 124 and big(e["dc"]) == "수익" and os.environ.get("SPC_PREM_ONCE", "1") != "0")) \
                    and (e["date"] is None or e["date"] < p_end):
                groups[(kisu, "거래")].append(dict(e, 구분="거래"))
        elif e["기수"] == P["기수"] and e["구분"] in ("거래", "결산보정"):
            groups[(kisu - 1, e["구분"])].append(dict(e))
        elif e["기수"] == P["기수"] and e["구분"] == "전기 결산보정 취소":
            groups[(kisu - 1, "거래")].insert(0, dict(e))

    def E(g, date, dc, cc, amt, memo):
        groups[(kisu, g)].append({"기수": kisu, "구분": g, "date": date, "dc": dc, "da": amt, "cc": cc, "ca": amt, "memo": memo})

    for e in P["jn"]:
        if not interim and e["기수"] == P["기수"] and e["구분"] == "결산보정":
            if e["dc"] == 222 and big(e["cc"]) == "비용" and os.environ.get("SPC_NO_REV_COST", "1") != "0":
                continue
            if {e["dc"], e["cc"]} & {122, 139} and {e["dc"], e["cc"]} & {604, 503} and os.environ.get("SPC_NO_REV_ALLOW", "1") != "0":
                continue
            E("전기 결산보정 취소", start, e["dc"], e["cc"], -(e["da"] or e["ca"] or 0), e["memo"])

    for x_ in (ST.get("전기오류수정") or []) if os.environ.get("SPC_PRIOR_ERR", "1") != "0" else []:
        try:
            d_ = dt.datetime.fromisoformat(str(x_["기준일"])[:10])
            dc_, cc_, v_ = int(x_["차변"]), int(x_["대변"]), round(float(x_["금액"]))
        except (KeyError, TypeError, ValueError):
            rep.append(f"확인 - 셋팅 전기오류수정 형식 오류: {str(x_)[:80]}")
            continue
        if not (new_from <= d_ <= cutoff):
            continue
        lia = next((c for c in (dc_, cc_) if big(c) in ("부채", "자산")), None)
        have = abs((P["tb"].get(lia) or {}).get("기말잔액") or 0) if lia else 0
        if lia and have + 1 < v_:
            rep.append(f"확인 - 전기오류수정 {v_:,.0f} > {lia} 직전 기말 {have:,.0f} → 반영 안 함")
            continue
        E("거래", d_, dc_, cc_, v_, str(x_.get("적요") or "전기오류수정"))
        rep.append(f"전기오류수정 {dc_}/{cc_} {v_:,.0f} 반영 - {str(x_.get('근거') or '')[:160]}")

    if not interim and os.environ.get("SPC_DIV_ACCR", "1") != "0" and big(228) == "부채" and ((P["tb"].get(228) or {}).get("기말잔액") or 0) > 0 \
            and (opening.get(re_c) or 0) > 0 and not any(z["dc"] == 228 and z["cc"] in cashset for z in P["jn"]):
        E("거래", new_from, re_c, 228, round(opening[re_c]), "미처분이익잉여금 → 장기미지급배당금(직전 A 관행)")
        rep.append(f"기초 미처분이익잉여금 {opening[re_c]:,.0f} 전액 → 장기미지급배당금 228(직전 기까지 같은 처리, 직전 잔액 {P['tb'][228]['기말잔액']:,.0f})")

    for e in P["jn"]:
        if e["기수"] == P["기수"] and e["구분"] == "거래" and e["date"] == p_end and \
                {e["dc"], e["cc"]} & VALUATION and not ({e["dc"], e["cc"]} & cashset):
            E("거래", new_from, e["dc"], e["cc"], -(e["da"] or e["ca"] or 0), "직전 기말 평가 되돌리기")
    for c in ([] if interim or not TX.get("기수초_미수금대체", True) else PREPAID_TAX):
        v = P["tb"].get(c, {}).get("기말잔액") or 0
        if v:
            E("거래", start, REFUND, c, v, "직전 사업연도 선급 세금 → 미수금(환급)")

    prac = learn(P, PB, p_start, p_end, cashset) if PB else {}
    n_prac = len([k for k in prac if k != "_amt"])
    unmapped, ignored, cr, renamed, fixed = [], [], [], [], []
    MB = ST.get("기초자산") if (ST.get("기초자산") or {}).get("월보") else None
    if MB:
        MB = {"원금계정": 120, "미수금계정": REFUND, "수익계정": 501, "입금적요": "KT", **MB}
    kt_cash = [0.0]
    offset_done = [False]
    CT0 = ST.get("법인세") or {}

    def tax_code(memo, d):
        ""
        tp = CT0.get("계정", [801, 214])[1]
        G_ = [e for g_ in ("전기 결산보정 취소", "거래") for e in groups[(kisu, g_)]]
        bal_tp = (opening.get(tp) or 0) + sum((e["da"] or 0) * ((e["cc"] == tp) - (e["dc"] == tp)) for e in G_)
        bal_tp -= sum(z[3] for z in cr if z[2] == tp and z[1] == "유출")
        if bal_tp > 1000:
            if any("선급법인세 상계" in str(e["memo"] or "") for e in G_):
                offset_done[0] = True
            if "지방" not in memo and not offset_done[0] and (opening.get(tp) or 0) > 0.5:
                v_ = opening.get(PREPAID_TAX[0]) or 0
                if v_ > 0.5:
                    E("거래", d, tp, PREPAID_TAX[0], v_, "선급법인세 상계(직전 연도 법인세)")
                offset_done[0] = True
            return tp
        return PREPAID_TAX[1] if "지방" in memo else PREPAID_TAX[0]
    refund = [(opening.get(REFUND) or 0) + sum((P["tb"].get(c, {}).get("기말잔액") or 0) for c in PREPAID_TAX)]
    for x in B["rows"]:
        io, amt, d = x.get("유출입"), x.get("거래금액"), x.get("거래일")
        if io not in ("유입", "유출") or not isinstance(amt, (int, float)) or not amt or not d or not (new_from <= d <= cutoff):
            continue
        if x.get("상태") not in (None, "실적"):
            continue
        if MB and io == "유입" and x.get("표준계정") in (MB["원금계정"], MB["수익계정"]):
            continue
        key = (nm(x.get("항목")), x.get("금액구분"), io)
        code = x.get("표준계정")
        b_split = [(int(code), 1.0)] if isinstance(code, (int, float)) else None
        split = prac.get(key)
        if not split:
            same = {tuple(v) for k, v in prac.items() if k != "_amt" and k[0] == key[0] and k[2] == io
                    and (k[1] == "원금") == (key[1] == "원금")}
            if len(same) == 1:
                split = list(next(iter(same)))
        if not split and x.get("금액구분") == "원금":
            cps = {v[0][0] for k, v in prac.items() if k != "_amt" and k[1] == "원금" and CPRE.search(k[0])}
            am = prac.get("_amt", {}).get(round(amt), set())
            c2 = (next(iter(cps)) if CPRE.search(key[0]) and len(cps) == 1 else
                  next(iter(am)) if len(am) == 1 else None)
            if c2 and b_split and b_split[0][0] and str(b_split[0][0])[0] != str(c2)[0] and not CPRE.search(key[0]):
                c2 = None
            if c2:
                split = [(c2, 1.0)]
                if b_split and b_split[0][0] != c2:
                    renamed.append(f"{x.get('항목')} {amt:,.0f}: B {b_split[0][0]} → {c2}")
        if io == "유입" and refund[0] > 0.5 and ((b_split and b_split[0][0] in PREPAID_TAX) or TAXRE.search(str(x.get("항목") or ""))):
            split = [(REFUND, 1.0)]
            refund[0] -= amt
        if split and b_split and len(split) == 1 and split[0][0] != b_split[0][0] and GENERIC.match(key[0]):
            ignored.append(f"{x.get('항목')} 직전 {split[0][0]} → B {b_split[0][0]}")
            split = None
        if not split:
            m_ = settings.match_account(ST, x.get("항목"), x.get("금액구분"), io)
            if m_:
                split = [(m_, 1.0)]
        if not split and b_split and io == "유출" and x.get("금액구분") == "이자" and big(b_split[0][0]) == "수익":
            fixed.append(f"{x.get('항목')} {amt:,.0f}: B {b_split[0][0]}(수익) → 702")
            b_split = [(702, 1.0)]
        split = split or b_split
        memo = x.get("항목")
        if split and len(split) == 1 and io == "유출" and big(split[0][0]) == "수익":
            c3 = 603 if FEEWORD.search(str(memo)) else 702 if re.search(r"이자", str(memo)) else None
            if c3:
                fixed.append(f"{memo} {amt:,.0f}: 유출인데 수익계정 {split[0][0]} → {c3}")
                split = [(c3, 1.0)]
        if not split:
            kw = (215 if io == "유출" and re.search(r"원천세\s*\)?\s*납부", str(memo)) else
                  tax_code(str(memo), d) if io == "유출" and CT0.get("계상") and TAXPAY.search(str(memo)) else
                  502 if io == "유출" and re.search(r"(비용|수수료)\s*반환", str(memo)) and "오송금" not in str(memo) and B.get("sh_day") and d
                  and d <= B["sh_day"] + dt.timedelta(days=30) else
                  603 if FEEWORD.search(str(memo)) else 701 if io == "유입" and re.search(r"예금|결산이자", str(memo)) else None)
            split = [(kw, 1.0)] if kw else None
        if not split:
            unmapped.append(f"{d:%m-%d} {io} {memo} {amt:,.0f}")
            split = [(None, 1.0)]
        parts = [round(amt * r) for _, r in split]
        parts[0] += round(amt) - sum(parts)
        wt = (ST.get("원천세") or {}) if ST else {}
        if len(split) == 2 and [c_ for c_, _ in split] == list(wt.get("선급계정") or [])[:2]:

            t1 = int(round(round(amt) / (1 + wt.get("지방세비율", 0.1)), 4) // 10) * 10
            t1 = next((q_ for q_ in (t1, t1 + 10, t1 - 10, t1 + 20) if q_ + int(q_ * wt.get("지방세비율", 0.1) / 10) * 10 == round(amt)), t1)
            if abs(int(t1 * wt.get("지방세비율", 0.1) / 10) * 10 - (round(amt) - t1)) <= 10:
                parts = [t1, round(amt) - t1]
        cr += [(d, io, c_, a, memo, x.get("금액구분")) for (c_, _), a in zip(split, parts)]
    gup = []
    for d, io, c_, a, memo, kind_ in cr:
        if io == "유입" and kind_ == "원금" and CPRE.search(str(memo)):
            disc = next((z for z in cr if z[0] == d and z[1] == "유출" and z[5] == "이자" and nm(z[4]) == nm(memo)), None)
            if disc and round(a + disc[3]) % 1_000_000 == 0 and round(a) % 1_000_000 != 0:
                gup.append((d, nm(memo), round(a), round(disc[3])))
            elif disc and round(a) % 1_000_000 == 0 and 0 < disc[3] < a * 0.05:
                gup.append((d, nm(memo), round(a - disc[3]), round(disc[3])))

    net = OrderedDict()
    for d, io, c_, a, memo, kind_ in cr:
        k = (d, nm(memo), c_, kind_ == "원금", len(net) if kind_ == "원금" else 0)
        net.setdefault(k, []).append((io, a, memo))
    cr2 = []
    for (d, _, c_, _p, _n), xs in net.items():
        if len({io for io, _, _ in xs}) == 2:
            v = sum(a if io == "유입" else -a for io, a, _ in xs)
            if abs(v) >= 0.5:
                cr2.append((d, "유입" if v > 0 else "유출", c_, abs(v), f"{xs[0][2]}(수취·지급 순액)"))
        else:
            cr2 += [(d, io, c_, a, memo) for io, a, memo in xs]

    dropped, recls = [], set()
    if spc_dir:
        try:
            import bank_ledger
            L = bank_ledger.ledger(spc_dir, new_from, cutoff, partial=True)
        except Exception as e:
            L, _ = None, rep.append(f"통장 읽기 실패: {e}")
        if L and L.get("계좌"):
            txs = [dict(t, _acct=a_) for a_, v in L["계좌"].items() for t in v["거래"]]
            moved = []
            for t in txs:
                if t["출금"] and not any(t is z for z in moved):
                    m_ = next((z for z in txs if z["입금"] and abs(z["입금"] - t["출금"]) < 1 and z["일자"] == t["일자"]
                               and z["_acct"] != t["_acct"] and not any(z is y for y in moved)), None)
                    if m_:
                        moved += [t, m_]
            if moved:
                txs = [t for t in txs if not any(t is z for z in moved)]
                rep.append(f"계좌 간 이체 {len(moved) // 2}건은 현금 내부 이동이라 분개하지 않음")
            if MB:
                kt = [t for t in txs if t["입금"] and re.search(MB["입금적요"], str(t["적요"]))]
                kt_cash[0] = sum(t["입금"] for t in kt)
                txs = [t for t in txs if not any(t is k_ for k_ in kt)]
            left = list(range(len(cr2)))
            extra = []
            for t in txs:
                io = "유입" if t["입금"] else "유출"
                amt = t["입금"] or t["출금"]
                k = next((i for i in left if cr2[i][1] == io and abs(cr2[i][3] - amt) < 1 and abs((cr2[i][0] - t["일자"]).days) <= 3), None)
                if k is not None:
                    left.remove(k)
                    bm = str(t["적요"] or "")
                    if cr2[k][2] is None and FEEWORD.search(bm) and not re.search(r"이자|원금|상환|CP|사채", bm) and os.environ.get("SPC_BM_CODE", "1") != "0":
                        unmapped[:] = [u for u in unmapped if not (f"{amt:,.0f}" in u and cr2[k][0].strftime("%m-%d") in u)]
                        cr2[k] = cr2[k][:2] + (603,) + cr2[k][3:4] + (f"통장: {bm}",)
                        fixed.append(f"{t['일자']:%m-%d} {io} {amt:,.0f}: 통장 '{bm}' → 603")
                    elif cr2[k][2] in PREPAID_TAX and re.search(r"지방", bm):
                        cr2[k] = cr2[k][:2] + (PREPAID_TAX[1],) + cr2[k][3:]
                    elif cr2[k][2] in PREPAID_TAX and re.search(r"법인세|국세", bm):
                        cr2[k] = cr2[k][:2] + (PREPAID_TAX[0],) + cr2[k][3:]
                    elif io == "유출" and cr2[k][2] not in (603, None) and big(cr2[k][2]) == "비용" and FEEWORD.search(bm) \
                            and not FEEWORD.search(str(cr2[k][4])) and not CPRE.search(str(cr2[k][4])) and not re.search(r"IRS|스왑|이자", bm):
                        fixed.append(f"{cr2[k][4]} {amt:,.0f}: 통장 '{bm}'(수수료)와 금액만 같음 → {cr2[k][2]} 대신 603")
                        recls.add((cr2[k][0].date(), nm(cr2[k][4]), round(amt)))
                        cr2[k] = cr2[k][:2] + (603,) + cr2[k][3:4] + (f"통장: {bm}",)
                    continue
                extra.append((t, io, amt))

            for x_ in list(extra):
                t, io, amt = x_
                k = next((i for i in left if cr2[i][1] == io and abs(cr2[i][3] - amt) < 1), None)
                if k is not None:
                    left.remove(k)
                    extra.remove(x_)
                    if cr2[k][0] != t["일자"]:
                        fixed.append(f"{cr2[k][4]} {amt:,.0f}: 날짜 {cr2[k][0]:%m-%d} → 통장 {t['일자']:%m-%d}")
                        cr2[k] = (t["일자"],) + cr2[k][1:]

            sg = lambda io, a: a if io == "유입" else -a
            for day in sorted({t["일자"].date() for t, _, _ in extra}):
                bx = [x for x in extra if x[0]["일자"].date() == day]
                bi = [i for i in left if cr2[i][0].date() == day]
                if bx and bi and abs(sum(sg(io, a) for _, io, a in bx) - sum(sg(cr2[i][1], cr2[i][3]) for i in bi)) < 1:
                    extra = [x for x in extra if x not in bx]
                    left = [i for i in left if i not in bi]
            left = [i for i in left if not any(cr2[i][0] == g_[0] and cr2[i][1] == "유출" and nm(cr2[i][4]) == g_[1]
                                               and abs(cr2[i][3] - g_[3]) < 1 for g_ in gup)]

            for x_ in list(extra):
                t, io, amt = x_
                same = [i for i in left if cr2[i][1] == io and abs((cr2[i][0] - t["일자"]).days) <= 3]
                for keyf in (lambda i: nm(re.sub(r"[\d\-_()]+$", "", str(cr2[i][4]))), lambda i: cr2[i][2]):
                    grp_ = {}
                    for i in same:
                        grp_.setdefault(keyf(i), []).append(i)
                    hit = next((g for g in grp_.values() if len(g) > 1 and abs(sum(cr2[i][3] for i in g) - amt) < 1), None)
                    if hit:
                        left = [i for i in left if i not in hit]
                        extra.remove(x_)
                        break

            interest = lambda c_: big(c_) in ("수익", "비용")
            for x_ in list(extra):
                t, io, amt = x_
                bm = nm(t["적요"])
                cand = [i for i in left if cr2[i][1] == io and cr2[i][0].date() == t["일자"].date()
                        and bool(TAXRE.search(str(cr2[i][4]))) == bool(TAXRE.search(bm))]
                named = [i for i in cand if any(len(w) >= 3 and w in bm for w in re.findall(r"[A-Za-z]{3,}|[가-힣]{2,}", str(cr2[i][4])))]
                pool = named or cand
                if len(pool) > 1:
                    want_int = "이자" in bm
                    pool = [i for i in pool if interest(cr2[i][2]) == want_int] or pool
                if len(pool) == 1 and not named and abs(cr2[i_ := pool[0]][3] - amt) > 0.2 * max(abs(cr2[i_][3]), abs(amt), 1):
                    pool = []
                if len(pool) == 1:
                    i = pool[0]
                    fixed.append(f"{cr2[i][4]} {cr2[i][3]:,.0f} → 통장 실제 {amt:,.0f}")
                    cr2[i] = (t["일자"], io, cr2[i][2], amt, cr2[i][4])
                    left.remove(i)
                    extra.remove(x_)

            spans = [sp for v in L["계좌"].values() for sp in v.get("구간", [])]
            bank_refund = any(t["입금"] and TAXRE.search(str(t["적요"])) for t in txs)
            drop = [i for i in left if any(b_ <= cr2[i][0] <= c2_ for b_, c2_ in spans)
                    and (not TAXRE.search(str(cr2[i][4])) or bank_refund)]
            drop += [i for i in left if i not in drop and any(cr2[j][0] == cr2[i][0] and cr2[j][1] != cr2[i][1]
                                                               and abs(cr2[j][3] - cr2[i][3]) < 1 for j in drop)]
            if drop:
                rep.append("확인 - 통장에 없는 B 입출금 제외(계획치): " + "; ".join(
                    f"{cr2[i][0]:%m-%d} {cr2[i][1]} {cr2[i][4]} {cr2[i][3]:,.0f}" for i in drop[:5]))
                left = [i for i in left if i not in drop]
                dropped.extend(drop)
            bond_p = settings.match_account(ST, "사채", "원금", "유출") or 221
            bond_i = settings.match_account(ST, "사채", "이자", "유출") or 601
            abs_used = set()
            for x_ in list(extra):
                t, io, amt = x_
                memo = str(t["적요"] or "")
                if io != "유출" or not B["trs"] or not re.search(r"ABS|사채|원리금", memo):
                    continue
                if "원리금" in memo:
                    face = sum(f_ for f_, m_ in B["trs"] if abs((m_ - t["일자"]).days) <= 3)
                    if 0 < face <= amt:
                        cr2.append((t["일자"], io, bond_p, face, f"통장: {memo}(원금)"))
                        if amt - face:
                            cr2.append((t["일자"], io, bond_i, amt - face, f"통장: {memo}(이자)"))
                        extra.remove(x_)
                elif "이자" in memo:
                    cr2.append((t["일자"], io, bond_i, amt, f"통장: {memo}"))
                    extra.remove(x_)
                elif re.search(r"ABS\s*교환\s*결제", memo) and os.environ.get("SPC_ABS_SETTLE", "1") != "0":
                    f_ = next((f_ for k_, (f_, m_) in enumerate(B["trs"]) if k_ not in abs_used and abs((m_ - t["일자"]).days) <= 5 and 0 <= amt - f_ < f_ * 0.05), None)
                    if f_:
                        abs_used.add(next(k_ for k_, (g_, m_) in enumerate(B["trs"]) if k_ not in abs_used and g_ == f_ and abs((m_ - t["일자"]).days) <= 5))
                        cr2.append((t["일자"], io, bond_p, f_, f"통장: {memo}(원금)"))
                    elif amt > 0.005 * sum(f2 for f2, _ in B["trs"]):
                        continue
                    if amt - (f_ or 0):
                        cr2.append((t["일자"], io, bond_i, amt - (f_ or 0), f"통장: {memo}(이자)"))
                    extra.remove(x_)
            CT = ST.get("법인세") or {}
            tax_pay = CT.get("계정", [801, 214])[1]
            for x_ in list(extra):
                t, io, amt = x_
                memo = str(t["적요"] or "")
                if io == "유출" and TAXPAY.search(memo) and CT.get("계상"):
                    cr2.append((t["일자"], io, tax_code(memo, t["일자"]), amt, f"통장: {memo}"))
                    extra.remove(x_)
            div_px, div_odd = {}, False
            for e in P["jn"]:
                if e["dc"] == cash and e["da"] and big(e["cc"]) == "수익" and e["cc"] != 701 and re.fullmatch(r"\d{5,}", str(e.get("memo") or "")):
                    if any(z["date"] == e["date"] and z["dc"] == PREPAID_TAX[0] and z["da"] and abs(z["da"] - e["da"] * 0.14) <= 20 for z in P["jn"]):
                        div_px[e["cc"]] = int(e["memo"])
                        div_odd = div_odd or any(z["date"] == e["date"] and z["cc"] == 703 and z["dc"] == cash and 0 < (z["da"] or 0) <= 1
                                                 for z in P["jn"])
            cp_code = next((v[0][0] for k, v in prac.items() if k != "_amt" and k[1] == "원금" and CPRE.search(k[0])), 220)
            for t, io, amt in extra:
                memo = str(t["적요"] or "")
                dv = next((c for c, n0 in div_px.items() if io == "유입" and 0.7 * n0 <= amt <= 1.3 * n0), None) if len(div_px) == 1 else None
                if dv:
                    want = 1 if div_odd else 0
                    for G in range(int(amt / 0.846) + 60, int(amt / 0.846) - 60, -1):
                        t1 = int(G * 0.14 / 10) * 10
                        t2 = int(t1 * 0.1 / 10) * 10
                        if round(amt) - (G - t1 - t2) == want:
                            cr2.append((t["일자"], io, dv, G, f"통장: {memo}(원천징수 전 총액)"))
                            cr2.append((t["일자"], "유출", PREPAID_TAX[0], t1, "원천 법인세(14%)"))
                            cr2.append((t["일자"], "유출", PREPAID_TAX[1], t2, "원천 지방소득세"))
                            if round(amt) - (G - t1 - t2):
                                cr2.append((t["일자"], io, 703, round(amt) - (G - t1 - t2), "원천세 끝전"))
                            fixed.append(f"통장 '{memo}' {amt:,.0f} → {dv} 총액 {G:,} − 원천세 {t1 + t2:,}(직전 A 관행)")
                            break
                    else:
                        dv = None
                    if dv:
                        continue
                c_ = (PREPAID_TAX[0] if io == "유출" and re.search(r"결산\s*법인세|이자\s*법인세|원천\s*법인세", memo) else
                      PREPAID_TAX[1] if io == "유출" and re.search(r"결산\s*지방|이자\s*지방|원천\s*지방", memo) else
                      REFUND if io == "유입" and TAXRE.search(memo) and refund[0] > 0.5 else
                      701 if io == "유입" and re.search(r"이자|결산", memo) else
                      cp_code if io == "유출" and CPRE.search(memo) and re.search(r"상환", memo) else
                      215 if io == "유출" and re.search(r"원천세\s*\)?\s*납부", memo) else
                      501 if io == "유출" and re.search(r"대출\s*이자.*(초과|반환|환불|과입금|과오납)", memo) else
                      501 if io == "유출" and re.search(r"셀다운\s*이자|경과이자", memo) else
                      702 if io == "유출" and re.search(r"이자", memo) else
                      120 if io == "유출" and re.search(r"양수도\s*대금|대출\s*실행|대출금\s*(지급|송금)", memo) else
                      502 if io == "유출" and re.search(r"(비용|수수료)\s*반환", memo) and "오송금" not in memo and B.get("sh_day") and t["일자"] <= B["sh_day"] + dt.timedelta(days=30) else
                      (502 if io == "유입" and B.get("sh_day") and t["일자"] <= B["sh_day"] + dt.timedelta(days=30) and not any(x[1] == "유출" and abs(x[3] - amt) < 1 and x[0] <= t["일자"] for x in cr2)
                       else 603) if FEEWORD.search(memo) else None)
                if c_ is None and io == "유출" and amt >= 100000 and os.environ.get("SPC_SAME_AMT", "1") != "0":
                    sm_ = {z["dc"] for z in P["jn"] if z["cc"] in cashset and round(z["da"] or 0) == round(amt) and big(z["dc"]) == "비용"}
                    if len(sm_) == 1:
                        c_ = sm_.pop()
                        fixed.append(f"통장 '{memo}' {amt:,.0f} → {c_}(직전 A 같은 금액 지급)")
                if c_ is None:
                    k_ = next((k for k, x in enumerate(cr2) if x[2] is None and x[0] == t["일자"] and x[1] != io
                               and abs(x[3] - amt) < 1 and str(x[4]).startswith("통장: ")), None)
                    if k_ is not None:
                        x = cr2.pop(k_)
                        unmapped[:] = [u for u in unmapped if u != f"{x[0]:%m-%d} {x[1]} 통장 '{x[4][4:]}' {x[3]:,.0f}"]
                        fixed.append(f"통장 '{x[4][4:]}'↔'{memo}' {amt:,.0f} 같은 날 들어오고 나감(경유 자금) - 상계")
                        continue
                cr2.append((t["일자"], io, c_, amt, f"통장: {memo}"))
                if c_ is None:
                    unmapped.append(f"{t['일자']:%m-%d} {io} 통장 '{memo}' {amt:,.0f}")
            for k, y in enumerate(cr2):
                if y[2] is None and y[1] == "유입" and B.get("sh_day") and y[0] <= B["sh_day"] + dt.timedelta(days=30) \
                        and any(z[2] == 502 and z[1] == "유입" and abs(z[3] - y[3]) < 1 for z in cr2):
                    cr2[k] = y[:2] + (502,) + y[3:]
                    unmapped[:] = [u for u in unmapped if not (f"{y[3]:,.0f}" in u and y[0].strftime("%m-%d") in u)]
            buy = [x for x in cr2 if x[2] == 120 and x[1] == "유출" and str(x[4]).startswith("통장: ") and re.search(r"양수도", str(x[4]))]
            for x in (buy if os.environ.get("SPC_NO_GAP") != "1" else []):
                full = max((y[3] for y in buy if y[0] == x[0] and y[3] > x[3] and y[3] % 1e8 == 0), default=None)
                if full and full - x[3] < full * 0.01:
                    g_ = full - x[3]
                    E("거래", x[0], 120, 501, g_, "수취 이자반환(양수도대금과 상계)")
                    for k, y in enumerate(cr2):
                        if y[2] is None and y[1] == "유입" and y[0] == x[0] and abs(y[3] - g_) <= 1:
                            cr2[k] = y[:2] + (501,) + y[3:4] + (f"{y[4]}(선취이자 반환분)",)
                            unmapped[:] = [u for u in unmapped if f"{y[3]:,.0f}" not in u or y[0].strftime("%m-%d") not in u]
                            fixed.append(f"통장 입금 {y[3]:,.0f} = 양수도 차액 → 대출이자(이자수익)")
                            break
                    fixed.append(f"양수도대금 {x[3]:,.0f} < 트랜치 {full:,.0f}: 차액 {g_:,.0f} = 선취 이자 상계(대출채권/이자수익) - 확인")
            if extra:
                rep.append(f"통장에만 있는 거래 {len(extra)}건 보충(예금이자·수수료 규칙, 나머지 미분류)")
            if left:
                rep.append("확인 - 통장 조회 구간 밖 B 입출금(그대로 반영) " + "; ".join(f"{cr2[i][0]:%m-%d} {cr2[i][1]} {cr2[i][4]} {cr2[i][3]:,.0f}" for i in left[:5]))
        elif L is None:
            rep.append("통장 없음 - 거래 묶음은 B 명세만으로(통장 대사 생략)")
    paid_early = {i for i in dropped if os.environ.get("SPC_PAID_EARLY", "1") != "0" and any(
        j not in dropped and z[1] == cr2[i][1] and z[2] == cr2[i][2] and abs(z[3] - cr2[i][3]) < 1 and 0 < (cr2[i][0] - z[0]).days <= 45
        and re.sub(r"통장:\s*", "", nm(z[4]))[:4] == nm(cr2[i][4])[:4] for j, z in enumerate(cr2))}
    gone = {(cr2[i][0].date(), nm(cr2[i][4]), round(cr2[i][3])) for i in dropped if i not in paid_early} | recls
    cr2 = [z for k_, z in enumerate(cr2) if k_ not in set(dropped)]
    for g_ in gup:
        i = next((i for i, z in enumerate(cr2) if z[0] == g_[0] and z[1] == "유입" and nm(z[4]) == g_[1] and abs(z[3] - g_[2]) < 1), None)
        if i is not None:
            cr2[i] = cr2[i][:3] + (g_[2] + g_[3],) + cr2[i][4:]
            fixed.append(f"{g_[0]:%m-%d} {cr2[i][4]} 발행대금 {g_[2]:,.0f} + 할인 {g_[3]:,.0f} → 액면 {g_[2] + g_[3]:,.0f}")
    sep_tax = any(io == "유출" and c_ in PREPAID_TAX and re.search(r"결산\s*(법인세|지방)|이자\s*(법인세|지방)", str(memo))
                  for d, io, c_, a, memo in cr2)

    wh_rev = set()
    for e in P["jn"]:
        if e["dc"] == cash and e["da"] and big(e["cc"]) == "수익" and e["cc"] != 701:
            t_ = next((z for z in P["jn"] if z["date"] == e["date"] and z["dc"] == PREPAID_TAX[0] and z["cc"] == WH_PAY
                       and z["da"] and abs(z["da"] - e["da"] * 0.14) <= 20), None)
            if t_:
                wh_rev.add(e["cc"])

    if os.environ.get("SPC_GROSS_INT_PRIOR", "1") != "0":
        gpat = {}
        for e in P["jn"]:
            if e["구분"] == "거래" and e["dc"] == cash and e["da"] and big(e["cc"]) == "수익" and e["cc"] != 701:
                t1_ = sum(z["da"] or 0 for z in P["jn"] if z["구분"] == "거래" and z["date"] == e["date"] and z["dc"] == PREPAID_TAX[0] and z["cc"] == cash)
                t2_ = sum(z["da"] or 0 for z in P["jn"] if z["구분"] == "거래" and z["date"] == e["date"] and z["dc"] == PREPAID_TAX[1] and z["cc"] == cash)
                if t1_ and abs(t1_ - e["da"] * 0.14) <= e["da"] * 0.001:
                    gpat[round(e["da"] - t1_ - t2_)] = (e["cc"], e["da"], t1_, t2_)
        if gpat:
            by = {}
            for k_, z in enumerate(cr2):
                if z[1] == "유입" and z[2] in (120, 121, 128):
                    by.setdefault(z[0], []).append(k_)
            drop_, add_ = set(), []
            for d_, ks in by.items():
                tot = round(sum(cr2[k_][3] for k_ in ks))
                hit = gpat.get(tot)
                if hit:
                    drop_.update(ks)
                    add_.append((d_, hit, len(ks)))
            if add_:
                cr2 = [z for k_, z in enumerate(cr2) if k_ not in drop_]
                for d_, (rc, G, t1_, t2_), n_ in add_:
                    E("거래", d_, cash, rc, G, "기초자산 이자(원천징수 전 총액, 직전 A 관행)")
                    E("거래", d_, PREPAID_TAX[0], cash, t1_, "기초자산 이자 원천 법인세")
                    if t2_:
                        E("거래", d_, PREPAID_TAX[1], cash, t2_, "기초자산 이자 원천 지방소득세")
                    fixed.append(f"{d_:%m-%d} 기초자산 입금 {n_}줄 합 {G - t1_ - t2_:,.0f} = 직전 A 이자 순액 → {rc} 총액 {G:,.0f} − 원천세 {t1_ + t2_:,.0f}")

    if spc_dir and os.environ.get("SPC_BOND_INT", "1") != "0":
        by = {}
        for k_, z in enumerate(cr2):
            if z[1] == "유입" and z[2] in (120, 121, 128) and re.search(r"원리금|이자|사모사채|기초자산", str(z[4])):
                by.setdefault(z[0], []).append(k_)
        for d_, ks in by.items():
            import bank_ledger as _BL
            tot = round(sum(cr2[k_][3] for k_ in ks))
            bi_ = _BL.bond_interest(spc_dir, d_, tot) if hasattr(_BL, "bond_interest") else None
            if not bi_:
                continue
            rc = next((e["cc"] for e in P["jn"] if e["구분"] == "거래" and e["dc"] == cash and e["da"] and e["cc"] in (501, 502, 511)), 501)
            G, t1_, t2_ = bi_[0], bi_[1], bi_[2]
            G += tot - (G - t1_ - t2_)
            E("거래", d_, cash, rc, G, "기초자산 이자(원천징수 전 총액, 사후관리보고서)")
            E("거래", d_, PREPAID_TAX[0], cash, t1_, "기초자산 이자 원천 법인세")
            E("거래", d_, PREPAID_TAX[1], cash, t2_, "기초자산 이자 원천 지방소득세")
            for k_ in ks:
                cr2[k_] = cr2[k_][:3] + (0,) + cr2[k_][4:]
            fixed.append(f"{d_:%m-%d} 기초자산 입금 {len(ks)}줄 합 {tot:,.0f} = 사후관리보고서 이자 {G:,.0f} − 원천세 {t1_ + t2_:,.0f}(이자 못 받은 종목 {bi_[3]}개) → 원금 회수 아님")
        cr2 = [z for z in cr2 if z[3]]

    if spc_dir and not MB and os.environ.get("SPC_TELCO", "1") != "0" and any(z[2] is None and z[1] == "유입" for z in cr2):
        try:
            import rd_telco_report as SK
            sk = SK.read(spc_dir, cutoff)
        except Exception as ex_:
            sk = None
            rep.append(f"확인 - 월보 읽기 실패: {type(ex_).__name__}")
        if sk:
            un_ = [k_ for k_, z in enumerate(cr2) if z[2] is None and z[1] == "유입" and str(z[4]).startswith("통장: ")]
            who_ = {}
            for k_ in un_:
                who_.setdefault(nm(cr2[k_][4]), []).append(k_)
            ks_ = max(who_.values(), key=lambda q: sum(cr2[k_][3] for k_ in q)) if who_ else []
            C_ = round(sum(cr2[k_][3] for k_ in ks_))
            mm = [v for (y_, m_), v in sk["월별"].items() if (p_end.year, p_end.month) < (y_, m_) <= (cutoff.year, cutoff.month)]
            dP, dI = round(sum(v[0] for v in mm)), round(sum(v[1] for v in mm))
            cap_ = sum(z["da"] or 0 for z in P["jn"] if z["dc"] == 116 and z["cc"] in (411, 412))
            o116 = round(((P["tb"].get(116) or {}).get("기말잔액") or 0) - cap_)
            o115 = round((P["tb"].get(115) or {}).get("기말잔액") or 0)
            U_ = o116 + o115 + dP + dI - C_
            sp_ = SK.unsettled(sk, U_) if 0 <= U_ else None
            if ks_ and mm and sp_:
                acc115 = sum(z["da"] or 0 for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["dc"] == 115 and z["cc"] == 501)
                keep115 = max(0, o115 - round(acc115)) if interim else o115
                cr2 = [z for k_, z in enumerate(cr2) if k_ not in set(ks_)]
                if o116:
                    E("거래", cutoff, cash, 116, o116, "직전 결산 미수금 회수")
                if keep115 and interim:
                    E("거래", cutoff, cash, 115, keep115, "직전 결산 미수수익 회수")
                E("거래", cutoff, cash, 120, dP - sp_[0], "유동화자산 원금 회수(월보·통장)")
                E("거래", cutoff, cash, 501, C_ - o116 - (keep115 if interim else 0) - (dP - sp_[0]), "유동화자산 이자 회수(월보·통장)")
                E("거래", cutoff, 116, 120, sp_[0], "유동화자산 원금 미수금(결산일까지 처리, 이체 전)")
                E("결산보정", cutoff, 115, 501, sp_[1], "유동화자산 이자 미수수익(결산일까지 처리, 이체 전)")
                unmapped[:] = [u for u in unmapped if not ("유입 통장" in u and any(f"{z_:,.0f}" in u for z_ in [t_["입금"] for t_ in txs if t_["입금"]]))]
                rep.append(f"월보 회수 {dP + dI:,.0f}(원금 {dP:,.0f}·이자 {dI:,.0f}) - 통장 {C_:,.0f} + 직전 미수 {o116 + o115:,.0f} = 결산일 미수 {U_:,.0f}(원금 {sp_[0]:,.0f}·이자 {sp_[1]:,.0f}: 최근 처리일부터 채움)")

    if os.environ.get("SPC_TIME_DEP", "1") != "0":
        dc_ = [c for c, v in P["tb"].items() if big(c) == "자산" and re.search(r"금융상품|정기예금", str((std.get(c) or {}).get("name") or "")) and (v.get("기말잔액") or 0) > 0]
        dc_ = dc_[0] if len(dc_) == 1 else next((c for c in std if re.fullmatch(r"단기금융상품", re.sub(r"\s", "", str((std.get(c) or {}).get("name") or "")))), None)
        dd_ = {}
        for k_, z in enumerate(cr2):
            m_ = nm(z[4])
            if dc_ and re.search(r"정기예금|예금(신규|해지)", m_) and re.search(r"신규|가입|해지|만기", m_) and "이자" not in m_ and z[2] != dc_ and z[3] >= 1e6:
                fixed.append(f"{z[0]:%m-%d} {z[4]} {z[3]:,.0f}: {z[2] or '미분류'} → {dc_}(정기예금 원금)")
                unmapped[:] = [u for u in unmapped if not (f"{z[3]:,.0f}" in u and z[0].strftime("%m-%d") in u)]
                cr2[k_] = z[:2] + (dc_,) + z[3:]
                if z[1] == "유입":
                    dd_[z[0].date()] = max(dd_.get(z[0].date(), 0), z[3])
        for k_, z in enumerate(cr2):
            if z[2] is None and z[1] == "유입" and z[0].date() in dd_ and z[3] < 0.1 * dd_[z[0].date()]:
                fixed.append(f"{z[0]:%m-%d} {z[4]} {z[3]:,.0f} → 701(정기예금 해지일에 같이 들어온 이자)")
                unmapped[:] = [u for u in unmapped if not (f"{z[3]:,.0f}" in u and z[0].strftime("%m-%d") in u)]
                cr2[k_] = z[:2] + (701,) + z[3:]

    if os.environ.get("SPC_AMT_ACCT", "1") != "0":
        amt_ = defaultdict(list)
        for z in P["jn"]:
            if z["cc"] in cashset and (z["da"] or 0) >= 100000 and big(z["dc"]) == "비용":
                amt_[round(z["da"])].append(z["dc"])
        for k_, z in enumerate(cr2):
            q_ = amt_.get(round(z[3]), [])
            if z[1] == "유출" and z[2] is not None and big(z[2]) == "비용" and len(q_) >= 2 and len(set(q_)) == 1 and q_[0] != z[2]:
                fixed.append(f"{z[0]:%m-%d} {z[4]} {z[3]:,.0f}: {z[2]} → {q_[0]}(직전 A 같은 금액 {len(q_)}번)")
                cr2[k_] = z[:2] + (q_[0],) + z[3:]

    dep_ = [z for z in P["jn"] if z["cc"] == 701 and z["구분"] == "거래" and (z["da"] or 0) >= 8000 and z["date"] and z["dc"] in cashset]
    net_dep = os.environ.get("SPC_NET_DEP", "1") != "0" and bool(dep_) and not any(
        y["dc"] == PREPAID_TAX[0] and y["date"] == z["date"] and (y["da"] or 0) > 0 for z in dep_ for y in P["jn"])
    if net_dep:
        rep.append(f"예금이자는 순액으로(직전 A {len(dep_)}건 모두 순액)")
    n_sus = 0
    for d, io, c_, a, memo in sorted(cr2, key=lambda z: z[0]):
        if c_ is None:
            c_, memo = (215 if io == "유입" else 116), f"가계정(미분류) {memo}"
            n_sus += 1
        if io == "유입" and c_ in wh_rev:
            E("거래", d, cash, c_, a, memo)
            t1 = int(a * 0.14 / 10) * 10
            E("거래", d, PREPAID_TAX[0], WH_PAY, t1, "받는 이자 원천 법인세(14%, 예수)")
            E("거래", d, PREPAID_TAX[1], WH_PAY, int(t1 * 0.1 / 10) * 10, "받는 이자 원천 지방소득세(예수)")
            continue
        if io == "유입":
            gw = gross_deposit(a, TX) if c_ == 701 and not net_dep and TX.get("예금이자_총액화", True) and not sep_tax and re.search(r"예금|결산|이자", str(memo)) else None
            if gw and gw[1]:
                E("거래", d, cash, c_, gw[0], memo)
                E("거래", d, PREPAID_TAX[0], cash, gw[1], "예금이자 원천 법인세(14%)")
                E("거래", d, PREPAID_TAX[1], cash, gw[2], "예금이자 원천 지방소득세")
                continue
            E("거래", d, cash, c_, a, memo)
        else:
            E("거래", d, c_, cash, a, memo)
    if fixed:
        rep.append("B 줄 보정: " + "; ".join(fixed[:4]))
    if renamed:
        rep.append("원금 이름이 바뀐 줄은 직전 기간 같은 금액의 계정으로: " + "; ".join(renamed[:4]))
    if ignored:
        rep.append("일반 이름 항목은 직전 관행 대신 B 계정: " + "; ".join(ignored[:4]))
    if unmapped or n_sus:
        rep.append(f"확인 - 상대계정을 정하지 못한 입출금 {max(len(unmapped), n_sus)}건 → 가계정(유출 미수금·유입 예수금, 적요 '가계정(미분류)')으로 넣음: " + "; ".join(unmapped[:6]))
    if prac:
        rep.append(f"직전 기간 관행표 {n_prac}항목 사용(직전 B 명세 ↔ 직전 A 분개)")
    if MB and spc_dir:
        import rd_monthly_asset as rma
        sp = rma.span(spc_dir, new_from, cutoff)
        if not sp or sp["빠진달"] or sp.get("기말") is None:
            rep.append(f"입력 필요 - 자산관리월보 {'없음' if not sp else '빠진 달 ' + str(sp['빠진달'])}: 기초자산 회수 분개 생략")
        else:
            pm = next((e["da"] for e in reversed(P["jn"]) if e["dc"] == MB["미수금계정"] and e["cc"] == MB["원금계정"]
                       and e["date"] == p_end and e["da"]), 0) or 0
            Q = round(sp["연체수수료"])
            M = round(kt_cash[0] - Q - pm)
            misu = round(sp["원금감소"] - M)
            if pm:
                E("거래", new_from, cash, MB["미수금계정"], pm, "직전 기초자산 미수금 회수")
            E("거래", cutoff, cash, MB["원금계정"], M, "기초자산 원금 회수(월보·통장)")
            if misu:
                E("거래", cutoff, MB["미수금계정"], MB["원금계정"], misu, "기초자산 미수금(월보 원금감소 − 통장 회수)")
            if Q:
                E("거래", cutoff, cash, MB["수익계정"], Q, "연체수수료(월보)")
            rep.append(f"월보: 원금감소 {sp['원금감소']:,.0f} = 통장 회수 {M:,.0f} + 미수금 {misu:,.0f}, 통장 입금 {kt_cash[0]:,.0f}, 연체수수료 {Q:,.0f}, 직전 미수 {pm:,.0f}")

    LOAN = [c for c in (216, 217, 231) if c in std]
    for c in LOAN:
        bal = opening.get(c, 0) or 0
        for g_ in ("거래",):
            es = sorted(groups[(kisu, g_)], key=lambda e: e["date"] or dt.datetime(1900, 1, 1))
            for e in es:
                if e["cc"] == c:
                    bal += e["da"] or 0
                elif e["dc"] == c:
                    amt = e["da"] or 0
                    if bal > 0 and amt > bal + 0.5:
                        over = amt - bal
                        e["da"] = e["ca"] = bal
                        groups[(kisu, g_)].append({"기수": kisu, "구분": g_, "date": e["date"], "dc": 702, "da": over,
                                                  "cc": e["cc"], "ca": over, "memo": f"{e['memo']}(원금 초과분 이자)"})
                        fixed.append(f"차입금 상환 {amt:,.0f} = 원금 {bal:,.0f} + 이자 {over:,.0f}")
                        bal = 0
                    else:
                        bal -= amt

    agg = OrderedDict()
    b_skip = []
    for x in B["rows"]:
        acc, v, pl = x.get("결산계정"), x.get("결산금액"), x.get("표준계정")
        if acc in ("선수수익", "선급비용") and gone and isinstance(x.get("거래일"), dt.datetime) and \
                (x["거래일"].date(), nm(x.get("항목")), round(x.get("거래금액") or 0)) in gone:
            fixed.append(f"결산보정 {x.get('항목')} {acc} {v:,.0f}: 통장에 없는 계획 입출금(제외)의 이연이라 뺌")
            b_skip.append((acc, v, f"{x.get('항목')} - 통장에 없는 계획 입출금의 이연"))
            continue
        if acc in ("선수수익", "선급비용") and os.environ.get("SPC_PREPAY_AFTER_CUT", "1") != "0" and isinstance(x.get("거래일"), dt.datetime) \
                and x["거래일"].date() > (cutoff.date() if isinstance(cutoff, dt.datetime) else cutoff) and isinstance(v, (int, float)) and abs(v) >= 0.5:
            fixed.append(f"결산보정 {x.get('항목')} {acc} {v:,.0f}: 결산일 뒤({x['거래일']:%Y-%m-%d}) 입출금이라 이연 안 함(결산일에 아직 받지·내지 않은 돈)")
            b_skip.append((acc, v, f"{x.get('항목')} - 결산일 뒤 입출금"))
            continue
        if acc in ACC and isinstance(v, (int, float)) and abs(v) >= 0.5:
            k = (acc, int(pl) if isinstance(pl, (int, float)) else None, nm(x.get("항목")))
            agg[k] = agg.get(k, 0) + v
    for v in B["ic"]:
        acc = v.get("결산계정")
        if acc in ACC:
            pl = 603 if acc in ("선급비용", "미지급비용") else None
            k = (acc, pl, nm(v.get("항목")))
            agg[k] = agg.get(k, 0) + v["결산금액"]

    have = {re.sub(r"\s", "", m_) for (_, _, m_) in agg}
    per_m = 12 // max(1, len(((ST or {}).get("사업연도") or {}).get("종료월") or [12]))
    for e in P["jn"]:
        if e["기수"] != P["기수"] or e["구분"] != "결산보정" or not e["da"]:
            continue
        kw = re.sub(r"결산보정|수수료|이자|미지급|선급|\s", "", str(e.get("memo") or ""))
        if len(kw) < 3 or any(kw in h for h in have):
            continue
        if e["dc"] == ACC["선급비용"] and big(e["cc"]) == "비용":
            pays = [z for z in cr2 if z[1] == "유출" and z[2] == e["cc"] and kw in re.sub(r"\s", "", str(z[4]))]
            if pays:
                d0, a0 = pays[-1][0], pays[-1][3]
                nxt = __import__("convert_B").add_months(d0, per_m)
                if d0 <= cutoff < nxt:
                    v_ = round(a0 * (nxt - cutoff - dt.timedelta(days=1)).days / (nxt - d0).days)
                    E("결산보정", cutoff, e["dc"], e["cc"], v_, f"{e['memo']}(직전 관행: {a0:,.0f} × 남은 일수)")
                    rep.append(f"결산보정 {e['memo']}: B에 없어 직전 A 관행으로 {v_:,} = {a0:,.0f} × {(nxt - cutoff).days - 1}/{(nxt - d0).days}")
            elif e["cc"] in (603, 604) and os.environ.get("SPC_PREPAID_CARRY", "1") != "0":
                pc_ = prepaid_carry(P, e, cashset, p_end, cutoff)
                if pc_ and pc_[0]:
                    E("결산보정", cutoff, e["dc"], e["cc"], pc_[0], f"{e['memo']}(직전 선급 이어감)")
                if pc_:
                    rep.append(f"결산보정 {e['memo']}: 당기 지급 없음 - 직전 선급 {e['da']:,.0f} → {pc_[0]:,}({pc_[1]})")
        elif e["cc"] == ACC["미지급비용"] and big(e["dc"]) == "비용" and re.search(r"미지급", str(e.get("memo"))):
            v_, why_ = e["da"], "직전과 같은 금액"
            if os.environ.get("SPC_FIXED_DAYS", "1") != "0" and e["dc"] in (702, 601, 607) and re.search(r"이자|RCF", str(e.get("memo"))):

                d1_ = [z["date"] for z in P["jn"] if z["dc"] == e["dc"] and z["cc"] in cashset and z["da"] and z["date"] and z["date"] <= p_end]
                d2_ = [z[0] for z in cr2 if z[1] == "유출" and z[2] == e["dc"] and z[0] <= cutoff]
                if d1_ and d2_:
                    n1_, n2_ = (p_end - max(d1_)).days, (cutoff - max(d2_)).days
                    if 0 < n1_ <= 100 and 0 < n2_ <= 100:
                        v_, why_ = int(e["da"] * n2_ / n1_), f"직전 {e['da']:,.0f} × {n2_}/{n1_}일"
            E("결산보정", cutoff, e["dc"], e["cc"], v_, f"{e['memo']}({why_})")
            rep.append(f"확인 - 결산보정 {e['memo']} {e['da']:,.0f}: B에 없어 직전 A와 같은 금액으로 계상(금액 확인)")

    paid_cut = set()
    if os.environ.get("SPC_PAID_CUT", "1") != "0":
        for c_ in {z["dc"] for z in P["jn"] if z["cc"] in cashset and z["date"] == p_end and big(z["dc"]) == "비용"}:
            if not any(z["구분"] == "결산보정" and z["기수"] == P["기수"] and z["cc"] == ACC["미지급비용"] and z["dc"] == c_ and z["da"] for z in P["jn"]) \
                    and any(z[1] == "유출" and z[2] == c_ and z[0] == cutoff for z in cr2):
                paid_cut.add(c_)
    if os.environ.get("SPC_PERIODIC", "1") != "0":
        for pl_ in {k_[1] for k_ in agg if k_[0] == "미지급비용" and k_[1] and big(k_[1]) == "비용"} - paid_cut:
            pa_ = periodic_accrual(P, cr2, pl_, cashset, ACC["미지급비용"], p_end, cutoff)
            if pa_ is None:
                continue
            old_ = sum(v for k_, v in agg.items() if k_[0] == "미지급비용" and k_[1] == pl_)
            for k_ in [k_ for k_ in agg if k_[0] == "미지급비용" and k_[1] == pl_]:
                del agg[k_]
            for n_, (m_, v, why_) in enumerate(pa_):
                if v:
                    agg[("미지급비용", pl_, m_ or f"고정 지급분{n_ + 1}")] = agg.get(("미지급비용", pl_, m_ or f"고정 지급분{n_ + 1}"), 0) + v
            rep.append(f"결산보정 미지급 {pl_}: {old_:,.0f} → {sum(x[1] for x in pa_):,.0f}(직전 A와 같은 고정 지급 산식: " + "; ".join(x[2] for x in pa_[:4]) + ")")
    roll_get, roll_done = None, False
    if os.environ.get("SPC_DAYCNT", "1") != "0":
        for k_ in [k_ for k_ in agg if k_[0] == "선급비용" and k_[1] == 603]:
            now_ = day_count(agg[k_], [(z[0], round(z[3])) for z in cr2 if z[1] == "유출" and z[2] == k_[1] and z[0] <= cutoff], cutoff)
            if not now_:
                continue
            pv_ = [day_count(z["da"], [(y["date"], round(y["da"])) for y in P["jn"] if y["dc"] == k_[1] and y["cc"] in cashset and y["date"] and abs((y["da"] or 0) - now_[1]) < 1], p_end)
                   for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["dc"] == ACC["선급비용"] and z["cc"] == k_[1] and (z["da"] or 0) > 0]
            dl_ = {x[4] for x in pv_ if x}
            if len(dl_) == 1 and next(iter(dl_)) != now_[4]:
                r_ = now_[3] + now_[4] - next(iter(dl_))
                nv_ = now_[1] - int(now_[1] * (now_[2] - r_) / now_[2])
                rep.append(f"결산보정 선급 {k_[2]} {agg[k_]:,.0f} → {nv_:,}(남은 일수 {r_}/{now_[2]}일, 직전 A와 같은 일수 세기)")
                agg[k_] = nv_
    for (acc, pl, memo), v in agg.items():
        a = ACC[acc]
        if acc in ("미지급비용", "선급비용") and big(pl) == "수익":
            pl2 = (settings.match_account(ST, "사채", "이자", "유출") or 601) if re.search(r"사채|선순위|후순위|\d+회|ABS", memo) else None
            fixed.append(f"결산보정 {memo} {acc}: 상대 {pl} → {pl2 or 702}")
            pl = pl2 or 702
        kw_ = re.sub(r"\(.*?\)|수취|지급|예정|\s", "", str(memo))
        if len(kw_) >= 3:
            prv = {(e["cc"] if e["dc"] == a else e["dc"]) for e in P["jn"] if e["구분"] == "결산보정" and a in (e["dc"], e["cc"])
                   and re.sub(r"\s", "", str(e.get("memo") or "")).startswith(kw_)}
            prv = {c for c in prv if big(c) in ("수익", "비용")}
            if len(prv) == 1 and pl not in prv:
                fixed.append(f"결산보정 {memo} {acc}: 상대 {pl} → {next(iter(prv))}(직전 A 같은 이름 이연)")
                pl = prv.pop()
        if pl == 601 and acc in ("선수수익", "미수수익") and os.environ.get("SPC_INT_SIDE", "1") != "0":
            pl = 501
            fixed.append(f"결산보정 {memo} {acc}: 상대 601 → 501(받은 이자의 이연은 수익 쪽)")
        if pl is None:
            for e in reversed(P["jn"]):
                if nm(e.get("memo")) == memo and a in (e["dc"], e["cc"]):
                    o = e["cc"] if e["dc"] == a else e["dc"]
                    if big(o) in ("수익", "비용"):
                        pl = o
                        fixed.append(f"결산보정 {memo} {acc}: 상대 계정 {o}(직전 A 같은 적요 결산보정)")
                        break
        if pl is None:
            for es in groups.values():
                for e in es:
                    if nm(e.get("memo")) == memo:
                        o = next((c for c in (e["dc"], e["cc"]) if big(c) in ("수익", "비용")), None)
                        if o:
                            pl = o
                if pl:
                    fixed.append(f"결산보정 {memo} {acc}: 상대 계정 {pl}(당기 같은 항목 거래)")
                    break
        if pl is None:
            used_pl = {k_[1] for k_ in agg if k_[0] == acc and k_[1] is not None}
            cand = {(e["cc"] if e["dc"] == a else e["dc"]) for e in P["jn"]
                    if e["구분"] == "결산보정" and a in (e["dc"], e["cc"])}
            cand = {c for c in cand if big(c) in ("수익", "비용") and c not in used_pl}
            if len(cand) == 1:
                pl = cand.pop()
                fixed.append(f"결산보정 {memo} {acc}: 상대 계정 {pl}(직전 A {acc} 보정 상대 중 남은 하나)")
        if pl is None:
            rep.append(f"확인 - 결산보정 {acc} {memo} {v:,.0f}: 상대 손익계정 없음(미분류)")
        if a == 211 and os.environ.get("SPC_LONG_ACC", "1") != "0":
            la_ = {z["cc"] for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["dc"] == pl and (z["da"] or 0) > 0 and big(z["cc"]) == "부채"}
            if la_ == {234}:
                a = 234

        if a == 211 and pl in (702, 607) and v >= 1e6 and spc_dir and os.environ.get("SPC_AUTH_ROLL", "1") != "0":
            pz_ = [z for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["dc"] == pl and z["cc"] == 211 and (z["da"] or 0) > 0 and z["date"] == p_end]
            if len(pz_) == 1:
                if not roll_done:
                    roll_done = True
                    try:
                        import author_roll
                        roll_get = author_roll.roll(spc_dir, p_end, cutoff)
                    except Exception as ex_:
                        rep.append(f"직전 작성자 B 넘겨 계산 안 됨(이자): {type(ex_).__name__}")
                nv_ = roll_get(pz_[0]["da"]) if roll_get else None
                if nv_ and 1 < abs(nv_ - v) <= 0.02 * v:
                    rep.append(f"결산보정 미지급 {pl} {memo}: {v:,.0f} → {nv_:,.0f}(직전 작성자 B의 산식으로 기준일만 넘김)")
                    v = nv_
        if a == 211 and pl in paid_cut:
            rep.append(f"결산보정 미지급 {memo} {v:,.0f}: 결산일 당일 지급(직전 결산도 같은 관행) → 0")
            continue
        if a in (115, 113):
            E("결산보정", cutoff, a, pl, round(v), memo)
        else:
            E("결산보정", cutoff, pl, a, round(v), memo)
    if B.get("sh_cost") and B.get("sh_day") and start <= B["sh_day"] <= cutoff and not (P["tb"].get(222) or {}).get("기말잔액") \
            and not any(e["dc"] == 222 and big(e["cc"]) == "비용" for es in groups.values() for e in es):
        E("결산보정", B["sh_day"], 222, 603, round(B["sh_cost"]), "사채발행비 → 사채할인발행차금")
        rep.append(f"사채발행비 {B['sh_cost']:,.0f} → 사채할인발행차금(B 초기비용표)")
    if B["amort"] and B.get("unamort") is None:
        E("결산보정", cutoff, 601, 222, round(B["amort"]), "사채할인발행차금 상각")

    def normal(c):
        n_ = (P["tb"].get(c) or {}).get("정상")
        return n_ if n_ in ("차", "대") else ("차" if big(c) in ("자산", "비용") else "대")

    def bal_now(c):
        v = opening.get(c, 0) or 0
        sgn = 1 if normal(c) == "차" else -1
        for g_ in ("전기 결산보정 취소", "거래", "결산보정"):
            for e in groups[(kisu, g_)]:
                v += sgn * (e["da"] or 0) * ((c == e["dc"]) - (c == e["cc"]))
        return v

    def to_target(c, tgt, pl_up, pl_down, memo):
        ""
        dif = round(tgt - bal_now(c))
        if abs(dif) < 1:
            return 0
        up = (c, pl_up) if normal(c) == "차" else (pl_up, c)
        dn = (pl_down, c) if normal(c) == "차" else (c, pl_down)
        dc_, cc_ = up if dif > 0 else dn
        E("결산보정", cutoff, dc_, cc_, abs(dif), memo)
        return dif

    PV = ST.get("현할차")
    if PV and MB and spc_dir:
        import rd_monthly_asset as rma
        sp2 = rma.span(spc_dir, cutoff, cutoff)
        if sp2 and sp2.get("기말") is not None:
            bal_ = sp2["기말"]
            cf = [(dt.datetime.fromisoformat(a), b) for a, b in PV["현금흐름"]]
            rest = sum(b for a, b in cf if a > cutoff)
            pv = sum(int((bal_ * b / rest) / (1 + PV["할인율"]) ** ((a - cutoff).days / 365)) for a, b in cf if a > cutoff) if rest else 0
            tgt = bal_ - pv
            d_pv = to_target(PV.get("계정", 123), tgt, PV.get("수익", 501), PV.get("수익", 501), "현재가치할인차금(월보 잔액 − 남은 현금흐름 현재가치)")
            rep.append(f"현재가치할인차금 {tgt:,.0f} = 월보 잔액 {bal_:,.0f} − 현재가치 {pv:,.0f} ({d_pv:+,.0f})")

    if os.environ.get("SPC_UNPAID_KEEP", "1") != "0" and not interim:
        rv_ = groups[(kisu, "전기 결산보정 취소")]
        for z in [z for z in rv_ if z["cc"] == ACC["미지급비용"] and big(z["dc"]) == "비용" and (z["da"] or 0) < -1e6]:
            a_ = -z["da"]
            paid_ = max([y[3] for y in cr2 if y[1] == "유출" and y[2] == z["dc"]] or [0])
            new_ = sum(y["da"] or 0 for y in groups[(kisu, "결산보정")] if y["dc"] == z["dc"] and y["cc"] in (ACC["미지급비용"], 234))
            if paid_ < a_ * 0.9 and new_ < a_ * 0.9:
                rv_.remove(z)
                rep.append(f"직전 미지급 {z['dc']} {a_:,.0f}: 이번 기간에 지급·새 계상 없음 → 부채 그대로 둠")
    if spc_dir and os.environ.get("SPC_AUTH_SCHED", "1") != "0":
        try:
            sch_ = author_schedules(spc_dir, p_end, cutoff)
        except Exception:
            sch_ = []
        for c_ in (222, 230):
            pb_ = (P["tb"].get(c_) or {}).get("기말잔액") or 0
            hit_ = [x for x in sch_ if x[0] is not None and x[1] is not None and pb_ and min(abs(x[0] - pb_), abs(x[2] - pb_)) <= 1]
            if len(hit_) != 1:
                continue
            if cutoff.month not in ((ST.get("사업연도") or {}).get("종료월") or [cutoff.month]):
                hit_ = [(hit_[0][0], hit_[0][3])]
            if c_ == 222:
                B["unamort"] = hit_[0][1]
                rep.append(f"사채할인발행차금 222: 작성자 상각표 이어쓰기 {hit_[0][1]:,.0f}(직전 {pb_:,.0f} 일치)")
                B["_sched"] = True
            else:
                pl_ = next((z["dc"] for z in P["jn"] if z["구분"] == "결산보정" and z["cc"] == c_ and big(z["dc"]) == "비용"), 607)
                to_target(c_, round(hit_[0][1]), pl_, pl_, "후순위사채할인발행차금 상각(작성자 상각표)")
                rep.append(f"후순위사채할인발행차금 {c_}: 작성자 상각표 이어쓰기 {hit_[0][1]:,.0f}(직전 {pb_:,.0f} 일치)")
    if os.environ.get("SPC_CUM_INT", "1") != "0" and not any(k_[0] == "장기미지급비용" for k_ in agg):
        for c_ in {z["cc"] for z in P["jn"] if z["구분"] == "결산보정" and z["기수"] == P["기수"] and z["cc"] in (234, 124) and big(z["dc"]) == "비용"}:
            for lc in (226, 227, 225, 221):
                ci_ = cum_interest(P, p_end, cutoff, c_, (P["tb"].get(lc) or {}).get("기말잔액") or 0)
                if ci_:
                    d_ = to_target(c_, ci_[0], ci_[1], ci_[1], "장기미지급이자(누적)")
                    rep.append(f"장기미지급이자 {c_} {ci_[0]:,.0f} = {ci_[2]} ({d_:+,.0f})")
                    break

    if os.environ.get("SPC_FEE_FROM_BANK", "1") != "0":
        dn_ = {(z["dc"], z["cc"]) for z in groups[(kisu, "결산보정")]}
        for z in [z for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["date"] == p_end and (z["da"] or 0) >= 10000]:
            if (z["dc"], z["cc"]) == (603, 211) and (603, 211) not in dn_:
                rp_ = [(x[0], x[3]) for x in cr2 if x[1] == "유출" and x[2] in (221, 226)]
                mf_ = monthly_fee(z["da"], cr2, 603, p_end, cutoff, rp_, bal_now(221))
                if mf_ and mf_[0]:
                    E("결산보정", cutoff, 603, 211, mf_[0], f"{z['memo'] or '수수료'}(통장 지급액 기준 미지급)")
                    rep.append(f"결산보정 미지급 603: B에 없어 통장 지급으로 {mf_[0]:,} = {mf_[1]}(직전 {z['da']:,.0f}와 같은 산식)")
            elif (z["dc"], z["cc"]) == (113, 603) and (113, 603) not in dn_:
                x_ = day_count(z["da"], [(y["date"], round(y["da"])) for y in P["jn"] if y["dc"] == 603 and y["cc"] in cashset and y["date"] and (y["da"] or 0) > z["da"]], p_end)
                pay_ = [y for y in cr2 if x_ and y[1] == "유출" and y[2] == 603 and abs(y[3] - x_[1]) < 1 and p_end < y[0] <= cutoff]
                if x_ and pay_:
                    from convert_B import add_months
                    d1_, m_ = max(y[0] for y in pay_), round(x_[2] / 30.44)
                    nx_ = add_months(d1_, m_)
                    r_ = (nx_ - cutoff).days - x_[4]
                    if r_ > 0:
                        v_ = x_[1] - int(x_[1] * ((nx_ - d1_).days - r_) / (nx_ - d1_).days)
                        E("결산보정", cutoff, 113, 603, v_, f"{z['memo'] or '수수료'}(통장 지급액 기준 선급)")
                        rep.append(f"결산보정 선급 603: B에 없어 통장 지급으로 {v_:,} = {x_[1]:,} × {r_}/{(nx_ - d1_).days}일")

    td_ = [z for z in cr2 if z[1] == "유출" and big(z[2]) == "자산" and re.search(r"정기예금|예금(신규|가입)", nm(z[4])) and re.search(r"신규|가입", nm(z[4])) and z[0] <= cutoff]
    if td_ and spc_dir and os.environ.get("SPC_TD_INT", "1") != "0" and not any({z["dc"], z["cc"]} == {115, 701} for z in groups[(kisu, "결산보정")]):
        z = td_[-1]
        if not any(y[1] == "유입" and y[2] == z[2] and y[0] > z[0] for y in cr2):
            try:
                import rd_time_deposit
                r_, f_ = rd_time_deposit.find(spc_dir, z[3])
            except Exception as ex_:
                r_, f_ = None, type(ex_).__name__
            if r_:
                n_ = (cutoff - z[0]).days + 1
                E("결산보정", cutoff, 115, 701, int(z[3] * r_ * n_ / 365 + 1e-6), "정기예금 미수이자")
                rep.append(f"정기예금 미수이자 {int(z[3] * r_ * n_ / 365 + 1e-6):,} = {z[3]:,.0f} × {r_:.3%} × {n_}/365({os.path.basename(str(f_))})")
            else:
                rep.append(f"확인 - 정기예금 {z[3]:,.0f}({z[0]:%m-%d} 가입) 미수이자: 이율 문서를 못 찾음")

    if spc_dir and os.environ.get("SPC_AUTH_ROLL", "1") != "0":
        LONG_ = {123, 124, 212, 230, 234}
        done_ = {(z["dc"], z["cc"]) for z in groups[(kisu, "결산보정")]}
        miss_ = [z for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and (z["da"] or 0) > 0 and z["date"] == p_end
                 and ({z["dc"], z["cc"]} & LONG_ or ((z["dc"], z["cc"]) == (115, 701) and not td_)) and (z["dc"], z["cc"]) not in done_]
        if miss_:
            try:
                import author_roll
                sub_ = {}
                if "sk" in locals() and sk:
                    pb120 = round((P["tb"].get(120) or {}).get("기말잔액") or 0)
                    if pb120:
                        sub_ = {pb120: sk["기말"]}
                gr_ = author_roll.roll(spc_dir, p_end, cutoff, sub_)
            except Exception as ex_:
                gr_ = None
                rep.append(f"확인 - 직전 작성자 B 넘겨 계산 실패: {type(ex_).__name__}")
            for z in miss_ if gr_ else []:
                nv_ = gr_(z["da"])
                if nv_ is None or nv_ <= 0 or (z["dc"] == 115 and nv_ <= z["da"]):
                    rep.append(f"확인 - 결산보정 {z['dc']}/{z['cc']} 직전 {z['da']:,.0f}: 이번 금액을 정하지 못함")
                    continue
                E("결산보정", cutoff, z["dc"], z["cc"], nv_, f"{z['memo'] or ''}(직전 작성자 B 산식)")
                rep.append(f"결산보정 {z['dc']}/{z['cc']}: 직전 작성자 B를 기준일만 넘겨 계산 {z['da']:,.0f} → {nv_:,.0f}")
    if B.get("unamort") is not None and spc_dir and not B.get("_sched") and os.environ.get("SPC_AUTH_ROLL", "1") != "0":
        z_ = [z for z in P["jn"] if z["기수"] == P["기수"] and z["구분"] == "결산보정" and z["cc"] == 222 and z["date"] == p_end and big(z["dc"]) == "비용" and (z["da"] or 0) > 0]
        if len(z_) == 1:
            try:
                if "gr_" not in locals():
                    import author_roll
                    gr_ = author_roll.roll(spc_dir, p_end, cutoff)
                nv_ = gr_(z_[0]["da"]) if gr_ else None
            except Exception as ex_:
                nv_ = None
                rep.append(f"직전 작성자 B 넘겨 계산 안 됨(사할차): {type(ex_).__name__}")
            if nv_:
                u_ = bal_now(222) - nv_
                live_ = abs(B["unamort"]) < 1 and u_ > 0 and nv_ >= z_[0]["da"] and any(((P["tb"].get(c_) or {}).get("기말잔액") or 0) > 0 for c_ in (221, 226))
                if u_ >= 0 and (live_ or abs(u_ - B["unamort"]) <= max(10, 0.05 * abs(B["unamort"]))):
                    if round(u_) != round(B["unamort"]):
                        rep.append(f"사채할인발행차금: 직전 작성자 B를 기준일만 넘긴 상각 {nv_:,.0f} → 미상각 {u_:,.0f}(계산 {B['unamort']:,.0f})")
                    B["unamort"], B["_sched"] = u_, True
    if B.get("unamort") is not None and spc_dir and not B.get("_sched"):
        au = author_unamort(spc_dir, cutoff)
        if au is not None and abs(au - B["unamort"]) <= max(10, abs(B["unamort"]) * 0.001):
            if round(au) != round(B["unamort"]):
                rep.append(f"사채할인발행차금: 작성자 직전 상각표 기준일 미상각 {au:,.0f} 사용(계산 {B['unamort']:,.0f})")
            B["unamort"] = au
    if B.get("unamort") is not None:
        d_u = to_target(222, round(B["unamort"]), 601, 601, "사채할인발행차금(기준일 미상각)")
        rep.append(f"사채할인발행차금 {B['unamort']:,.0f} (상각표 기준일 미상각, {d_u:+,.0f})")
    for AC in ST.get("누적미지급") or []:
        s0_, e0_ = dt.datetime.fromisoformat(AC["시작"]), dt.datetime.fromisoformat(AC["종료"])
        days = min((cutoff - s0_).days + (1 if AC.get("초일산입", True) else 0), (e0_ - s0_).days)
        tgt = int(AC["총액"] * days / (e0_ - s0_).days)
        cur_ac = AC["계정"]
        if AC.get("유동성계정") and (e0_ - cutoff).days <= 365:
            b_ = bal_now(AC["계정"])
            if abs(b_) >= 1:
                E("결산보정", cutoff, AC["계정"], AC["유동성계정"], round(b_), f"{AC.get('적요', '누적 미지급')} 유동성 대체")
            moved = sum((e["da"] or 0) for g_ in ("전기 결산보정 취소", "거래", "결산보정") for e in groups[(kisu, g_)]
                        if e["cc"] == AC["유동성계정"] and AC.get("적요", "누적") in str(e["memo"] or ""))
            dif_ = round(tgt - moved)
            if abs(dif_) >= 1:
                E("결산보정", cutoff, AC.get("비용", 603), AC["유동성계정"], dif_, AC.get("적요", "누적 미지급(정액 일할)"))
            d_a = dif_
        else:
            d_a = to_target(AC["계정"], tgt, AC.get("비용", 603), AC.get("비용", 603), AC.get("적요", "누적 미지급(정액 일할)"))
        rep.append(f"{AC.get('적요', '누적 미지급')} {tgt:,.0f} = {AC['총액']:,.0f} × {days}/{(e0_ - s0_).days} ({d_a:+,.0f})")
    DS = ST.get("대손")
    if DS:
        base_ = sum((1 if c > 0 else -1) * bal_now(abs(c)) for c in DS.get("기준", [120]))
        tgt = round(base_ * DS.get("율", 0.01))
        d_d = to_target(DS.get("충당", 122), tgt, DS.get("비용", 604), DS.get("환입", 503), f"대손충당금({DS.get('율', 0.01):.2%})")
        rep.append(f"대손충당금 {tgt:,.0f} = {DS.get('율', 0.01):.2%} × {base_:,.0f} ({d_d:+,.0f})")

    had_val = any(e["기수"] == P["기수"] and e["구분"] == "거래" and e["date"] == p_end and {e["dc"], e["cc"]} & VALUATION
                  and not ({e["dc"], e["cc"]} & cashset) for e in P["jn"])
    fx = ST.get("파생상품") or {}
    if had_val or fx.get("평가계정"):
        fv = inputs.get("파생상품평가")
        src_ = "입력"
        if not isinstance(fv, (int, float)) and spc_dir:
            import rd_derivative as rdv
            fv, src_, how_ = rdv.find(spc_dir, cutoff)
            if isinstance(fv, (int, float)):
                src_ = f"은행 평가 내역서 {os.path.basename(src_)}({how_})"
        val_e = next((e for e in P["jn"] if e["기수"] == P["기수"] and e["date"] == p_end and {e["dc"], e["cc"]} & VALUATION),
                     {"dc": fx.get("평가계정", [None, None])[0], "cc": fx.get("평가계정", [None, None])[1], "da": 0})
        if isinstance(fv, (int, float)) and src_ != "입력":
            pl = fx.get("평가계정", [413, 233])
            if fv < 0:
                E("거래", cutoff, pl[0], pl[1], -fv, f"당기말 파생상품 평가({src_})")
            elif fv > 0:
                E("거래", cutoff, fx.get("자산계정", 133), pl[0], fv, f"당기말 파생상품 평가({src_})")
            rep.append(f"파생상품 평가금액 {fv:+,.0f} - {src_}")
        elif isinstance(fv, (int, float)):
            E("거래", cutoff, val_e["dc"], val_e["cc"], fv, "당기말 파생상품 평가(입력)")
        elif os.environ.get("SPC_DERIV_PRIOR", "0") == "1" and (val_e["da"] or 0):
            E("거래", cutoff, val_e["dc"], val_e["cc"], val_e["da"], "당기말 파생상품 평가 - 직전 결산 평가액 그대로(이번 평가통지 확인 필요)")
            rep.append(f"입력 필요 - 당기말 파생상품 공정가액: 직전 평가액 {(val_e['da'] or 0):,.0f}을 그대로 둠({val_e['dc']}/{val_e['cc']}) - 이번 평가통지로 확인")
        else:
            E("거래", cutoff, val_e["dc"], val_e["cc"], 0, "당기말 파생상품 평가 - 공정가액 입력 필요")
            rep.append(f"입력 필요 - 당기말 파생상품 공정가액(직전 {(val_e['da'] or 0):,.0f}): 평가 분개 {val_e['dc']}/{val_e['cc']} 생략")

    plug_prev = abs(ni_prev) < 1 and any(e["기수"] == P["기수"] and e["구분"] == "결산보정" and e["dc"] == 603 and e["cc"] == 211
                                         and "추가" in str(e["memo"] or "") for e in P["jn"])

    PL = ST["순이익처리"]
    if ST.get("_file"):
        how = PL.get("방식")
    else:
        loan = any(c in (120, 139) for es in groups.values() for e in es for c in (e["dc"], e["cc"])) or opening.get(120)
        how = "추가수수료" if (plug_prev or B["ad_on"] or not loan) else "대손충당금"
        PL = settings._merge(settings.PLUG_DEFAULT[how], {})
        rep.append(f"확인 - 셋팅 없음: 순이익처리 {how}로 가정(결손금 먼저 메우고 남는 이익만 0)")
    if how == "추가수수료" and PL.get("대변") in cashset and os.environ.get("SPC_PLUG_CASH", "1") != "0":
        dj_ = [e for e in P["jn"] if e["구분"] == "결산보정" and 122 in (e["dc"], e["cc"])]
        how = "대손충당금" if dj_ else "추가수수료"
        PL = settings._merge(settings.PLUG_DEFAULT[how], {"결손먼저": False} if dj_ else {})
        rep.append(f"순이익처리 셋팅의 대변이 현금 계정이라 {how}({PL['차변']}/{PL['대변']})으로 바꿈" + (" - 직전 A 결산보정이 대손충당금 관행" if dj_ else ""))
    if how in ("추가수수료", "대손상각비", "대손충당금"):
        ni = 0
        for e in groups[(kisu, "전기 결산보정 취소")] + groups[(kisu, "거래")] + groups[(kisu, "결산보정")]:
            for c, s_ in ((e["dc"], -1), (e["cc"], 1)):
                if big(c) in ("수익", "비용"):
                    ni += s_ * (e["da"] or 0)
        if how == "추가수수료":
            fee = round((opening.get(re_c, 0) if PL.get("결손먼저", True) else 0) + ni)
            if fee > 0:
                E("결산보정", cutoff, PL["차변"], PL["대변"], fee, PL.get("적요", "추가자산관리수수료"))
            rep.append(f"{PL.get('적요', '추가수수료')} {max(fee, 0):,.0f} = max(0, 기초 이익잉여금 {opening.get(re_c, 0):,.0f} + 수수료 전 순이익 {ni:,.0f})")
        elif how == "대손상각비":
            if ni > 0.5:
                E("결산보정", cutoff, PL["차변"], PL["대변"], round(ni), PL.get("적요"))
            rep.append(f"대손상각비 {max(round(ni), 0):,.0f} (순손익 0)")
        else:
            allow = opening.get(PL["대변"], 0) or 0
            if PL.get("결손먼저"):
                ni = ni + (opening.get(re_c, 0) or 0)
            def _bal(c, sign):
                v = opening.get(c, 0) or 0
                for g_ in ("전기 결산보정 취소", "거래", "결산보정"):
                    for e in groups[(kisu, g_)]:
                        v += sign * ((e["da"] or 0) if e["dc"] == c else 0) - sign * ((e["ca"] or 0) if e["cc"] == c else 0)
                return v
            rate = PL.get("한도율", 0.01)
            loan_b = sum(_bal(c, 1) for c in PL.get("대상계정", [120]))
            room = max(0, round(loan_b * rate) - _bal(PL["대변"], -1)) if rate else None
            if ni > 0.5 and room is not None and ni > room:
                over = round(ni) - room
                FB = settings.PLUG_DEFAULT["추가수수료"]
                E("결산보정", cutoff, FB["차변"], FB["대변"], over, FB["적요"])
                rep.append(f"확인 - 대손충당금 한도(대출채권 {loan_b:,.0f}의 {rate:.0%}) 초과 {over:,.0f} → 추가자산관리수수료")
                ni = room
            if ni > 0.5:
                E("결산보정", cutoff, PL["차변"], PL["대변"], round(ni), PL.get("적요"))
            elif ni < -0.5 and allow > 0:
                E("결산보정", cutoff, PL["대변"], PL.get("환입대변", 704), round(min(-ni, allow)), "대손충당금 환입(순손익 0)")
            rep.append(f"대손충당금 {round(ni):+,.0f} ({'기말 이익잉여금 0, 기초 ' + format(opening.get(re_c, 0) or 0, ',.0f') if PL.get('결손먼저') else '순손익 0'}, 환입 한도 {allow:,.0f})")
    CT = ST.get("법인세") or {}
    if CT.get("계상"):
        te, tp = CT.get("계정", [801, 214])
        pre = 0.0
        booked = {"국세": 0.0, "지방": 0.0}
        for g_ in ("전기 결산보정 취소", "거래", "결산보정"):
            for e in groups[(kisu, g_)]:
                if e["dc"] == te:
                    booked["지방" if "지방" in str(e["memo"] or "") else "국세"] += e["da"] or 0
                    continue
                for c, s_ in ((e["dc"], -1), (e["cc"], 1)):
                    if big(c) in ("수익", "비용"):
                        pre += s_ * (e["da"] or 0)
        nol = float((CT.get("이월결손금") or {}).get(str(cutoff.year), 0))
        base_t = max(0.0, pre - nol)
        tax, low = 0.0, 0.0
        for hi, rt in CT.get("구간", [[200000000, 0.09], [20000000000, 0.19], [300000000000, 0.21], [None, 0.24]]):
            top = base_t if hi is None else min(base_t, hi)
            if top > low:
                tax += (top - low) * rt
            if hi is None or base_t <= hi:
                break
            low = hi
        nat = int(tax / 10) * 10
        loc = int(nat * CT.get("지방", 0.1) / 10) * 10
        for k_, tgt in (("국세", nat), ("지방", loc)):
            dif = tgt - booked[k_]
            if abs(dif) >= 1:
                E("거래", cutoff, te, tp, dif, f"법인세비용({k_}, 누적 과세표준 {base_t:,.0f})")
        bal214 = (opening.get(tp) or 0) + sum((e["da"] or 0) * ((e["cc"] == tp) - (e["dc"] == tp))
                                             for g_ in ("전기 결산보정 취소", "거래", "결산보정") for e in groups[(kisu, g_)])
        if bal214 < -0.5:
            E("거래", cutoff, PREPAID_TAX[0], tp, round(-bal214), "기납부세액 초과분 → 선급법인세")
        rep.append(f"법인세: 누적 세전이익 {pre:,.0f} − 이월결손 {nol:,.0f} → 국세 {nat:,.0f}·지방 {loc:,.0f} (기계상 {booked['국세']:,.0f}·{booked['지방']:,.0f})")
    if ST.get("_file"):
        rep.append(f"셋팅: {os.path.basename(ST['_file'])} (순이익 처리 {how})")
    if interim:
        rep.append(f"중간 결산(제{kisu}기 누적): 직전 {p_end:%Y-%m-%d}까지 분개 이어받고 {new_from:%Y-%m-%d}~ 거래 추가, 결산보정은 새 기준일로")
    meta = {"spc": spc, "기수": kisu, "전기초": P["gen"].get("전기초") if interim else p_start,
            "전기말": P["gen"].get("전기말") if interim else p_end, "당기초": start, "당기말": cutoff,
            "company": P["company"], "re_code": re_c, "ni_prev": ni_prev, "interim": interim}
    meta["B제외"] = b_skip
    return groups, opening, meta, rep, P, std

def write(out, groups, opening, meta, P, std):
    shutil.copy2(ca.TEMPLATE, out)
    wb = openpyxl.load_workbook(out)
    g = wb["일반사항"]
    for r in range(1, 20):
        lab = nm(g.cell(r, 1).value)
        if lab == "당기기수":
            g.cell(r, 2, meta["기수"])
        if lab in ("전기초", "전기말", "당기초", "당기말") and meta.get(lab):
            v = meta[lab]
            g.cell(r, 2, v.year); g.cell(r, 3, v.month); g.cell(r, 4, v.day)
        if nm(g.cell(r, 5).value) == "회사명":
            g.cell(r + 1, 5, meta["company"])
    tb = wb[ca.ledger_sheet_name(wb)]
    hr = next(r for r in range(1, 12) if nm(tb.cell(r, 2).value) == "코드")
    H = [nm(tb.cell(hr, c).value) for c in range(1, 20)]
    kc = wb["계정코드"]
    khr = next(r for r in range(1, 12) if "코드번호" in [nm(kc.cell(r, c).value) for c in range(1, 10)])
    k_code = [nm(kc.cell(khr, c).value) for c in range(1, 10)].index("코드번호") + 1
    codes = [kc.cell(r, k_code).value for r in range(khr + 2, khr + 2 + len(std))]
    row_of = {int(c): hr + 1 + i for i, c in enumerate(codes) if isinstance(c, (int, float))}
    for c, v in opening.items():
        if c in row_of:
            tb.cell(row_of[c], H.index("기초잔액") + 1, v)
    same_fy = meta.get("interim")
    for c, v in P["tb"].items():
        if c not in row_of:
            continue
        if same_fy:
            vals = (v.get("전기초잔액", 0), v.get("전기차변", 0), v.get("전기대변", 0), v.get("전기금액", 0))
        else:
            vals = (v["기초잔액"], v["차변"], v["대변"], v["기말잔액"])
        tb.cell(row_of[c], H.index("전기초잔액") + 1, vals[0])
        tb.cell(row_of[c], H.index("전기차변") + 1, vals[1])
        tb.cell(row_of[c], H.index("전기대변") + 1, vals[2])
        if std.get(c, {}).get("big") in ("수익", "비용"):
            tb.cell(row_of[c], H.index("전기금액") + 1, vals[3])
    jw = wb["분개"]
    jr = next(r for r in range(1, 12) if nm(jw.cell(r, 1).value) == "기수")
    JH = [nm(jw.cell(jr, c).value) for c in range(1, 14)]
    cols = lambda k: [i + 1 for i, v in enumerate(JH) if v == k]
    cK, cD, (cN1, cN2), (cA1, cA2), cM, cG = (cols("기수")[0], cols("날짜")[0], cols("계정과목"), cols("금액"),
                                               cols("내역")[0], cols("구분")[0])
    r = jr + 1
    for (gi, label), es in groups.items():
        if not es:
            continue
        for c in range(2, 12):
            jw.cell(r, c).value = None
        jw.merge_cells(start_row=r, start_column=2, end_row=r, end_column=11)
        jw.cell(r, 2, f"■ 제{gi}기  {label}  ({len(es)}건)").font = Font(name="맑은 고딕", size=10, bold=True, color="FF2E3192")
        r += 1
        for e in es:
            jw.cell(r, cK, gi); jw.cell(r, cG, label); jw.cell(r, cD, e["date"])
            jw.cell(r, cN1, std[e["dc"]]["name"] if e["dc"] in std else "미분류")
            jw.cell(r, cA1, e["da"])
            jw.cell(r, cN2, std[e["cc"]]["name"] if e["cc"] in std else "미분류")
            jw.cell(r, cA2, e["ca"])
            jw.cell(r, cM, e["memo"])
            r += 1
        r += 1
    try:
        if meta.get("interim"):
            is_3m(wb, P, std)
    except Exception as e:
        meta.setdefault("확인", []).append(f"확인 IS 3개월 시트 실패 {e!r}"[:120])
    try:
        roll_forward(wb, P, meta, opening, groups, std)
    except Exception as e:
        meta.setdefault("확인", []).append(f"확인 전기 열 이월 실패 {e!r}"[:120])
    wb.save(out)

def is_3m(wb, P, std):
    ""
    if not P.get("path") or "IS" not in wb.sheetnames:
        return
    pv = openpyxl.load_workbook(P["path"], data_only=True)
    if "IS" not in pv.sheetnames:
        return
    n, o = wb["IS"], pv["IS"]
    q = wb["IS_3개월"] if "IS_3개월" in wb.sheetnames else wb.create_sheet("IS_3개월")
    for j, h_ in enumerate(("코드", "과목", "직전 분기 누적", "3 개 월"), 1):
        q.cell(1, j, h_)
    k = 2
    for r in range(1, n.max_row + 1):
        code = n.cell(r, 1).value
        lab = n.cell(r, 3).value
        if isinstance(code, (int, float)):
            col, lab = 5, std.get(int(code), {}).get("name")
        elif isinstance(lab, str) and lab.strip() and not lab.startswith("="):
            col = 6
        else:
            continue
        if not lab:
            continue
        pvv = o.cell(r, col).value
        pvv = pvv if isinstance(pvv, (int, float)) and not isinstance(pvv, bool) else 0
        from openpyxl.utils import get_column_letter
        L = get_column_letter(col)
        q.cell(k, 1, int(code) if isinstance(code, (int, float)) else None)
        q.cell(k, 2, lab.strip())
        q.cell(k, 3, pvv)
        q.cell(k, 4, f"=IS!{L}{r}-C{k}")
        k += 1

def _formula(v):
    return isinstance(v, str) and v.startswith("=")

def roll_forward(wb, P, meta, opening, groups, std):
    ""
    note = meta.setdefault("확인", [])
    if meta.get("interim"):
        src = meta.get("전년동기A")
        if not src:
            note.append("확인 중간 결산 전기(전년 같은 기간) A가 없어 현금흐름표·자본변동표 전기 칸을 비워 둠")
            return
        pv = openpyxl.load_workbook(src, data_only=True)
    elif P.get("path"):
        pv = openpyxl.load_workbook(P["path"], data_only=True)
    else:
        return

    if "CF" in wb.sheetnames and "CF" in pv.sheetnames:
        n, o = wb["CF"], pv["CF"]
        for r in range(1, n.max_row + 1):
            for cn, co in ((8, 6), (9, 7)):
                if not _formula(n.cell(r, cn).value) and isinstance(o.cell(r, co).value, (int, float)) \
                        and not isinstance(o.cell(r, co).value, bool) and (n.cell(r, 4).value or n.cell(r, 3).value or n.cell(r, 1).value):
                    n.cell(r, cn, o.cell(r, co).value)

    if "자변" in wb.sheetnames:
        n, o = wb["자변"], pv["자변"]
        lab = lambda ws, r: str(ws.cell(r, 1).value or "")
        heads = [r for r in range(1, 40) if re.match(r"\s*[ⅠⅣ]\.", lab(o, r)) or re.match(r"=일반사항!G(7|9)$", str(n.cell(r, 1).value or ""))]
        r1 = next((r for r in range(1, 40) if str(n.cell(r, 1).value or "").strip() == "=일반사항!G7"), None)
        r4 = next((r for r in range(1, 40) if str(n.cell(r, 1).value or "").strip() == "=일반사항!G9"), None)
        if r1 and r4:
            for k in range(r4 - r1 - 1):
                for c in range(3, 9):
                    if not _formula(n.cell(r1 + k, c).value):
                        v = o.cell(r4 + k, c).value
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            n.cell(r1 + k, c, v)
    if meta.get("interim"):
        return

    g, go = wb["일반사항"], pv["일반사항"]
    rows = {nm(g.cell(r, 1).value): r for r in range(1, 25)}
    orow = {nm(go.cell(r, 1).value): r for r in range(1, 25)}
    if "전기처분일" in rows and "당기처분일" in orow:
        for c in (2, 3, 4):
            g.cell(rows["전기처분일"], c, go.cell(orow["당기처분일"], c).value)
        note.append("입력 필요 일반사항 당기처분일(주총·이사회 승인일) - DSD 이익잉여금처분계산서 날짜")

    if "세무조정" not in wb.sheetnames or "세무조정" not in pv.sheetnames:
        return
    n, o = wb["세무조정"], pv["세무조정"]
    find = lambda ws, pat, c=1: next((r for r in range(1, ws.max_row + 1) if re.search(pat, nm(ws.cell(r, c).value))), None)

    h = find(o, r"^발생연도$")
    tot = find(o, r"^합계$") if h else None
    if h and tot:
        cur_r = tot - 1
        used = []
        for r in range(h + 1, cur_r):
            if o.cell(r, 1).value not in (None, ""):
                used.append([o.cell(r, c).value for c in range(1, 6)])
        last = [o.cell(cur_r, c).value for c in range(1, 6)]
        if any(isinstance(v, (int, float)) and v for v in last[1:]):
            d_ = P["gen"].get("당기말")
            used.append([d_] + last[1:])
        nh = find(n, r"^발생연도$")
        for i, vals in enumerate(used[:(cur_r - h - 1)]):
            for c, v in enumerate(vals, 1):
                n.cell(nh + 1 + i, c, v)

    def bal(code):
        if code not in P["tb"] and code not in opening:
            return 0
        side = (P["tb"].get(code) or {}).get("정상") or ("대" if 200 <= code < 500 and not 300 <= code < 400 else "차")
        v = opening.get(code, 0) or 0
        for (gi, _), es in groups.items():
            if gi != meta["기수"]:
                continue
            for e in es:
                if e["dc"] == code:
                    v += (e["da"] or 0) * (1 if side == "차" else -1)
                if e["cc"] == code:
                    v -= (e["ca"] or 0) * (1 if side == "차" else -1)
        return v
    import settings
    dv = (settings.load(meta.get("spc") or "").get("파생상품") or {})
    pl = dv.get("평가계정") or [413, 233]
    asset = dv.get("자산계정", 133)
    dname = {std.get(asset, {}).get("name") or "파생상품자산": (asset, -1), std.get(pl[1], {}).get("name") or "파생상품부채": (pl[1], 1)}
    uh = find(o, r"^구분$")
    if not uh:
        return
    nu = find(n, r"^구분$")
    up, dn = [], []
    k = 0
    slots = [r for r in range(nu + 1, nu + 30) if re.match(r"=IF\(A\d+=", str(n.cell(r, 5).value or ""))]
    for r in range(uh + 1, uh + 1 + len(slots)):
        nm_ = o.cell(r, 1).value
        if nm_ in (None, ""):
            continue
        base = o.cell(r, 5).value if isinstance(o.cell(r, 5).value, (int, float)) else 0
        inc = dec = 0
        hit = next((v for k_, v in dname.items() if nm(k_) == nm(nm_)), None)
        if hit:
            end = hit[1] * bal(hit[0])
            if abs(end) >= abs(base):
                inc = end - base
            else:
                dec = base - end
            d = end - base
            if d > 0:
                up.append((nm_, d))
            elif d < 0:
                dn.append((nm_, -d))
        elif base:
            note.append(f"확인 세무조정 유보 '{nm_}' 기초 {base:,.0f} - 당기 증감을 넣어 주세요")
        for c, v in enumerate((nm_, base, inc, dec), 1):
            n.cell(nu + 1 + k, c, v)
        k += 1
    seen = {nm(n.cell(nu + 1 + i, 1).value) for i in range(k)}
    for nm_, (code, sg) in dname.items():
        end = sg * bal(code)
        if nm(nm_) in seen or not end or k >= len(slots):
            continue
        for c, v in enumerate((nm_, 0, end, 0), 1):
            n.cell(nu + 1 + k, c, v)
        k += 1
        (up if end > 0 else dn).append((nm_, abs(end)))
    pln = std.get(pl[0], {}).get("name") or "파생상품평가손익"
    ik, sk = find(n, r"^익금산입및손금불산입$"), find(n, r"^손금산입및익금불산입$")
    if ik and sk and (up or dn):
        tot_up, tot_dn = sum(v for _, v in up), sum(v for _, v in dn)
        ins = [(x, v, "유보") for x, v in up] + ([(pln, tot_dn, "기타")] if tot_dn else [])
        outs = [(x, v, "유보") for x, v in dn] + ([(pln, tot_up, "기타")] if tot_up else [])
        for base_r, items in ((ik, ins), (sk, outs)):
            for i, (x, v, how) in enumerate(items[:5]):
                n.cell(base_r + 2 + i, 1, x); n.cell(base_r + 2 + i, 2, v); n.cell(base_r + 2 + i, 4, how)
        note.append(f"확인 세무조정 파생상품(위험회피 평가) 자동: 익금 {ins}, 손금 {outs}")

def compare(gen_out, author_A, std):
    ""
    G, T = read_A(gen_out)["tb"], read_A(author_A)["tb"]
    diff = []
    for c in sorted(set(G) | set(T)):
        g_, t_ = G.get(c, {}), T.get(c, {})
        dv = {k: (g_.get(k) or 0) - (t_.get(k) or 0) for k in ("기초잔액", "차변", "대변", "기말잔액")}
        if any(abs(v) >= 1 for v in dv.values()):
            diff.append((c, std.get(c, {}).get("name"), dv, t_.get("기말잔액") or 0))
    return diff

def main():
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    pos = [x for i, x in enumerate(a) if not x.startswith("--") and (i == 0 or not a[i - 1].startswith("--"))]
    prior_A, b, out, cut = pos[:4]
    prior_B = pos[4] if len(pos) > 4 else None
    cutoff = dt.datetime.fromisoformat(cut)
    groups, opening, meta, rep, P, std = generate(prior_A, b, cutoff, prior_B, spc_dir=opt("--spc-dir"))
    write(out, groups, opening, meta, P, std)
    close, checks, overall, ni, ni_prev, tax = ca.recalc_and_read(os.path.abspath(out), list(std))
    print(f"생성: {out} | 제{meta['기수']}기 {meta['당기초']:%Y-%m-%d}~{meta['당기말']:%Y-%m-%d} | 종합 {overall} | 당기순손익 {ni}")
    for k, v, c in checks:
        if c not in ("OK", None):
            print(f"  검증 {k}: {v} {c}")
    for m in rep:
        print("  " + m)
    cmp_ = opt("--cmp")
    if cmp_:
        d = compare(out, cmp_, std)
        print(f"  작성자 A 대비 차이 계정 {len(d)}개" + ("" if d else " - 전 계정 일치"))
        for c, n_, dv, tv in d:
            print(f"    {c} {n_}: " + ", ".join(f"{k} {v:+,.0f}" for k, v in dv.items() if abs(v) >= 1) + f" (작성자 기말 {tv:,.0f})")

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
