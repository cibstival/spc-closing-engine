
""
import os, re, glob, datetime as dt
import openpyxl

nm = lambda s: re.sub(r"\s", "", str(s or ""))
BANK_H = {"날짜", "적요", "기재내용", "찾으신금액", "맡기신금액", "잔액"}
LATE = re.compile(r"이자납입|이자상환|원리금|위탁|보수|운자대이자|차입금이자")
TAX = re.compile(r"세무서|지방소득세|원천세|법인세|지방세|국고|구청|시청")
PRIN = re.compile(r"원금|대출금입금|대여|차입금상환|운자대원금|운전자금대출|후순위|ABCP상환|어음상환|CP상환|사채상환")
DIST = re.compile(r"배당|분배|추가정산|잔여이익|원리금지급|수익분배")
NOPER = re.compile(r"감사|기장|세무|회계|법무|등록|발급|송금|결제연장|배송|인지|등본")

def detect(path):
    ""
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    if not glob.glob(os.path.join(glob.escape(_spc_root([path])), "**", "어음발행내역*.xlsx"), recursive=True):
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return False
    try:
        for ws in wb.worksheets[:2]:
            for r in ws.iter_rows(max_row=5, values_only=True):
                if BANK_H <= {nm(x) for x in r}:
                    return True
    finally:
        wb.close()
    return False

def _spc_root(paths):
    p = os.path.abspath(paths[0]).split(os.sep)
    if "SPC" in p:
        i = p.index("SPC")
        return os.sep.join(p[:i + 3])
    return os.path.commonpath([os.path.abspath(x) for x in paths])

def _d(v):
    if isinstance(v, dt.datetime):
        return v
    m = re.match(r"(\d{4})-(\d\d)-(\d\d)", str(v or ""))
    return dt.datetime(int(m[1]), int(m[2]), int(m[3])) if m else None

def cp_notes(root):
    ""
    out = {}
    for f in glob.glob(os.path.join(glob.escape(root), "**", "어음발행내역*.xlsx"), recursive=True):
        try:
            wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        except Exception:
            continue
        for ws in wb.worksheets[:1]:
            hdr = None
            for r in ws.iter_rows(values_only=True):
                cells = [nm(x) for x in r]
                if hdr is None:
                    if {"어음번호", "발행일", "만기일", "금액", "할인료"} <= set(cells):
                        hdr = {k: cells.index(k) for k in ("어음번호", "발행일", "만기일", "금액", "할인율", "할인료") if k in cells}
                    continue
                s, e = _d(r[hdr["발행일"]]), _d(r[hdr["만기일"]])
                if not (s and e) or not isinstance(r[hdr["금액"]], (int, float)):
                    continue
                out.setdefault((str(r[hdr["어음번호"]]), s), {"발행일": s, "만기일": e, "금액": float(r[hdr["금액"]]),
                                                         "할인율": r[hdr["할인율"]] if "할인율" in hdr else None,
                                                         "할인료": float(r[hdr["할인료"]] or 0)})
        wb.close()
    return out

def read_folder(paths, cutoff):
    import read_model, bank_ledger
    row = read_model._row
    root = _spc_root(paths)

    txs, seen = [], set()
    for f in sorted(paths):
        for a, ts, *_c in bank_ledger.read(f):
            nth = {}
            for t in ts:
                k = (a, t["일자"].date(), round(t["출금"]), round(t["입금"]), round(t["잔액"]))
                nth[k] = nth.get(k, 0) + 1
                if k + (nth[k],) not in seen:
                    seen.add(k + (nth[k],))
                    txs.append(t)
    notes = cp_notes(root)
    rows, memo = [], [f"우리은행 출력 묶음: 통장 거래 {len(txs)}건, 어음 {len(notes)}매"]

    grp = {}
    for n in notes.values():
        g = grp.setdefault((n["발행일"], n["만기일"]), {"금액": 0.0, "할인료": 0.0, "할인율": n["할인율"]})
        g["금액"] += n["금액"]
        g["할인료"] += n["할인료"]
    roll = sorted({d for k in grp for d in k})
    cp_in = {}
    for (s, e), g in sorted(grp.items()):
        rows.append(row("유입", "기업어음", "원금", s, g["금액"], 구분="어음발행내역"))
        rows.append(row("유출", "기업어음", "원금", e, g["금액"], 구분="어음발행내역"))
        rows.append(row("유출", "기업어음", "이자", s, g["할인료"], 시작=s, 종료=e, 대상금액=g["금액"],
                        금리=g["할인율"], 구분="어음발행내역(할인료)"))
        cp_in[s] = g["금액"] - g["할인료"]
    rows += classify(txs, roll, grp, cp_in, row)
    for x in rows:
        x["상태"] = "실적" if x["거래일"] <= cutoff else "예정"
    return {"rows": rows, "ic": [], "tranches": [], "memo": memo}

def classify(txs, roll, grp, cp_in, row):
    ""
    out = []
    for t in txs:
        d, m = t["일자"], str(t["적요"])
        io, amt = ("유입", t["입금"]) if t["입금"] else ("유출", t["출금"])
        if not amt or amt < 0:
            continue

        if io == "유입" and any(abs(amt - v) <= 1000 and abs((d - s).days) <= 3 for s, v in cp_in.items()):
            continue
        if io == "유출" and any(abs(amt - g["금액"]) <= 1 and abs((d - e).days) <= 3 for (s, e), g in grp.items()):
            continue
        item = re.sub(r"^(대체|인터|FIRM|국고|결산|타행대량|대출|F/B|이체)\s*", "", m).strip() or m
        if TAX.search(m):
            out.append(row(io, item, "세금", d, amt, 구분="통장"))
            continue
        if "결산이자" in m or "예금이자" in m:
            out.append(row(io, "예금이자", "기타", d, amt, 구분="통장"))
            continue
        if PRIN.search(re.sub(r"\s", "", m)):
            out.append(row(io, "기업어음" if re.search(r"ABCP|어음|CP", m) else item, "원금", d, amt, 구분="통장"))
            continue
        if DIST.search(m):
            out.append(row(io, item, "기타", d, amt, 구분="통장(분배)"))
            continue
        if NOPER.search(m):
            out.append(row(io, item, "수수료", d, amt, 구분="통장(당기비용)"))
            continue
        if io == "유입" and amt >= 1e9 and any(abs(amt - g["금액"]) <= 1 for g in grp.values()):
            out.append(row(io, f"대출원금({item})", "원금", d, amt, 구분="통장"))
            continue
        near = [i for i, r_ in enumerate(roll) if abs((d - r_).days) <= 3]
        if not near:
            out.append(row(io, item if io == "유출" else f"회수금({item})", "기타", d, amt, 구분="통장"))
            continue
        i = near[0]
        prev_r = roll[i - 1] if i > 0 else (roll[0] - (roll[1] - roll[0]) if len(roll) > 1 else None)
        kind = "이자" if ("이자" in m or (io == "유입" and re.match(r"(FIRM|F/B)", m))) else "수수료"
        if io == "유입" and re.match(r"(FIRM|F/B)", m):
            item = f"대출이자({item})"
        if LATE.search(m) and prev_r:
            out.append(row(io, item, kind, d, amt, 시작=prev_r, 종료=roll[i], 구분="통장(후취)"))
        elif i + 1 < len(roll):
            out.append(row(io, item, kind, d, amt, 시작=roll[i], 종료=roll[i + 1], 구분="통장(선취)"))
        else:
            out.append(row(io, item, kind, d, amt, 구분="통장"))
    return out

SEC = re.compile(r"ABCP|기업어음|CP|전자단기사채|전단채|사채")

def fill_gaps(rows, folder, cutoff, prior_rows=None, since=None):
    ""
    import datetime as dt_, bank_ledger, read_model
    row = read_model._row
    sec_iv = sorted({(x["시작"], x["종료"]) for x in rows if x.get("금액구분") in ("원금", "이자") and
                     isinstance(x.get("시작"), dt_.datetime) and isinstance(x.get("종료"), dt_.datetime) and SEC.search(str(x.get("항목")))})
    roll = sorted({d for iv in sec_iv for d in iv})
    if len(roll) < 2:
        return [], None
    have = {x["거래일"].date() for x in rows if isinstance(x.get("거래일"), dt_.datetime) and x.get("금액구분") in ("이자", "수수료")}
    gaps = [r for r in roll if r <= cutoff and not any(abs((r.date() - h).days) <= 3 for h in have)
            and (since is None or r >= since)]
    if not gaps:
        return [], None
    try:
        L = bank_ledger.ledger(folder, min(gaps) - dt_.timedelta(days=10), max(gaps) + dt_.timedelta(days=10))
    except Exception:
        return [], None
    if not L or not L.get("계좌"):
        return [], None

    spans = [s for v in L["계좌"].values() for s in v.get("구간", [])]
    unc = [g for g in gaps if spans and not any(b <= g + dt_.timedelta(days=3) <= c for b, c in spans)]
    gaps = [g for g in gaps if g not in unc]
    own = re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s|^\d+_", "", os.path.basename(os.path.normpath(folder)))
    txs = [t for v in L["계좌"].values() for t in v["거래"] if any(abs((t["일자"] - g).days) <= 3 for g in gaps)
           and not (len(own) >= 3 and own in re.sub(r"\s", "", str(t["적요"])))]
    if not txs and not unc:
        return [], None
    grp, cp_in, out = {}, {}, []
    for x in rows:
        if x.get("금액구분") == "원금" and SEC.search(str(x.get("항목"))) and x.get("시작") in gaps and x.get("종료"):
            face = x.get("대상금액") or x["금액"]
            k = (x["시작"], x["종료"])
            if k in grp:
                continue
            got = next((t for t in txs if t["입금"] and abs((t["일자"] - x["시작"]).days) <= 3 and 0.9 * face <= t["입금"] <= face), None)
            disc = face - got["입금"] if got else 0
            grp[k] = {"금액": face}
            cp_in[x["시작"]] = face - disc
            out.append(row("유입", x["항목"], "원금", x["시작"], face, 구분="통장 보충(자금판 공백)"))
            if disc > 0:
                out.append(row("유출", x["항목"], "이자", x["시작"], disc, 시작=x["시작"], 종료=x["종료"], 대상금액=face,
                               금리=x.get("금리"), 구분="통장 보충(발행대금 = 액면 − 할인이자)"))

    irs = [x for x in rows if re.search(r"스왑|IRS", str(x.get("항목"))) and x.get("금액구분") == "이자" and x.get("시작")
           and x.get("대상금액") and x.get("금리")]
    pay_legs = [x for x in irs if x["유출입"] == "유출"]
    rec_legs = [x for x in irs if x["유출입"] == "유입"]

    for g in gaps:
        if any(k[0] == g for k in grp):
            continue
        red = next((t for t in txs if t["출금"] and abs((t["일자"] - g).days) <= 3 and PRIN.search(re.sub(r"\s", "", str(t["적요"])))
                    and re.search(r"ABCP|어음|CP|사채|전단", str(t["적요"]))), None)
        if not red:
            continue
        face = red["출금"]
        got = next((t for t in txs if t["입금"] and abs((t["일자"] - g).days) <= 3 and 0.9 * face <= t["입금"] < face), None)
        nxt = next((r_ for r_ in roll if r_ > g), None)
        if not got or not nxt:
            continue
        nm_ = "기업어음"
        if prior_rows:
            cand = [p for p in prior_rows if p.get("유출입") == "유출" and p.get("금액구분") == "이자" and SEC.search(str(p.get("항목")))]
            if cand:
                nm_ = cand[-1]["항목"]
        grp[(g, nxt)] = {"금액": face}
        cp_in[g] = got["입금"]
        out.append(row("유입", nm_, "원금", g, face, 구분="통장 보충(같은 날 상환 = 액면)"))
        out.append(row("유출", nm_, "이자", g, face - got["입금"], 시작=g, 종료=nxt, 대상금액=face,
                       구분="통장 보충(발행대금 = 액면 − 할인이자)"))
    for y in classify(txs, roll, grp, cp_in, row):
        y["거래구분"] = "통장 보충(자금판 공백) " + str(y.get("거래구분") or "")
        if re.search(r"스왑|IRS", str(y.get("항목"))) and pay_legs and rec_legs and y.get("시작") and y.get("종료"):
            pl = max(pay_legs, key=lambda x: x["시작"])
            days = (y["종료"] - y["시작"]).days
            pay = round(pl["대상금액"] * pl["금리"] / 100 * days / 365)
            rec = pay - y["금액"] if y["유출입"] == "유출" else pay + y["금액"]
            if rec > 0:
                for io_, nm_, amt_ in (("유출", pl["항목"], pay), ("유입", rec_legs[-1]["항목"], rec)):
                    out.append(row(io_, nm_, "이자", y["거래일"], amt_, 시작=y["시작"], 종료=y["종료"], 대상금액=pl["대상금액"],
                                   금리=pl["금리"] if io_ == "유출" else None,
                                   구분=f"통장 보충 - IRS 순액 {y['금액']:,.0f}을 총액으로(고정 {pl['금리']}% × {days}일)"))
                continue

        if prior_rows and y.get("금액구분") in ("이자", "수수료") and y.get("시작"):
            p = min((p for p in prior_rows if p.get("유출입") == y["유출입"] and p.get("금액") and p.get("시작") and p.get("종료")
                     and p.get("금액구분") in ("이자", "수수료") and abs(p["금액"] - y["금액"]) <= 0.3 * p["금액"]),
                    key=lambda p: abs(p["금액"] - y["금액"]), default=None)
            if p:
                late = p.get("거래일") and p["거래일"] >= p["종료"] - dt_.timedelta(days=5)
                i_ = next((i for i, r_ in enumerate(roll) if abs((y["거래일"] - r_).days) <= 3), None)
                if i_ is not None:
                    if late and i_ > 0:
                        y["시작"], y["종료"] = roll[i_ - 1], roll[i_]
                    elif not late and i_ + 1 < len(roll):
                        y["시작"], y["종료"] = roll[i_], roll[i_ + 1]
                y["항목"] = p["항목"]
                y["금액구분"] = p["금액구분"]
            elif since is not None:

                y["시작"] = y["종료"] = None
                y["금액구분"] = "기타"
                y["거래구분"] = str(y.get("거래구분") or "") + " - 직전 B에 대응 항목 없음(기간 없음)"
        out.append(y)
    n_bank = len(out)

    est = []
    for g in unc:
        nxt = next((r_ for r_ in roll if r_ > g), None)
        tpl = [p for p in out + list(prior_rows or []) if p.get("금액구분") in ("이자", "수수료") and p.get("금액")
               and isinstance(p.get("시작"), dt_.datetime) and isinstance(p.get("종료"), dt_.datetime)
               and p["시작"] < g and 60 <= (p["종료"] - p["시작"]).days <= 200]
        if not tpl:
            continue
        last_s = max(p["시작"] for p in tpl)
        seen_ = set()
        for p in tpl:
            if p["시작"] != last_s or (p["유출입"], p["항목"]) in seen_:
                continue
            seen_.add((p["유출입"], p["항목"]))
            days0 = (p["종료"] - p["시작"]).days
            end_ = nxt or g + dt_.timedelta(days=days0)
            amt = round(p["금액"] * (end_ - g).days / days0)
            y = row(p["유출입"], p["항목"], p["금액구분"], g, amt, 시작=g, 종료=end_, 대상금액=p.get("대상금액"),
                    금리=p.get("금리"), 구분=f"추정 - 통장 조회 범위 밖 차환({g:%Y-%m-%d}): 직전 차환 {p['금액']:,.0f} × {(end_ - g).days}/{days0}일 (통장 확인 필요)")
            est.append(y)
    out += est
    for y in out:
        y["상태"] = "실적" if y["거래일"] <= cutoff else "예정"
    msg = []
    if gaps:
        msg.append(f"자금판에 없는 차환일 {', '.join(f'{g:%Y-%m-%d}' for g in gaps)}: 통장 {len(txs)}건으로 {n_bank}줄 보충 - 계산기간은 차환일 규칙(확인)")
    if unc:
        msg.append(f"확인 - 통장 조회 범위 밖 차환일 {', '.join(f'{g:%Y-%m-%d}' for g in unc)}: 직전 차환 금액을 일수로 환산해 {len(est)}줄 추정 (통장 확인 필요)")
    return out, "; ".join(msg) or None

def read(path, cutoff):
    return read_folder([path], cutoff)
