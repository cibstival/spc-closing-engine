
""
import os, sys, re, json, calendar, datetime as dt
from collections import Counter
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings

def _general(wb):
    ws = wb["일반사항"]
    g = {}
    for r in range(1, 40):
        k = ws.cell(r, 1).value
        if not isinstance(k, str):
            continue
        k = k.strip()
        if k in ("전기 기수", "당기 기수"):
            g[k] = int(ws.cell(r, 2).value)
        if k in ("전기초", "전기말", "당기초", "당기말"):
            y, m, d = (ws.cell(r, c).value for c in (2, 3, 4))
            if all(isinstance(x, (int, float)) for x in (y, m, d)):
                g[k] = dt.date(int(y), int(m), int(d))
    g["회사명"] = ws.cell(3, 5).value or ws.cell(2, 5).value
    return g

def _journal(wb):
    ws = wb["분개"]
    out = []
    for r in ws.iter_rows(min_row=7, values_only=True):
        if isinstance(r[0], int) and isinstance(r[2], int) and isinstance(r[6], int):
            out.append(dict(기수=r[0], 날짜=r[1], 차=r[2], 차명=str(r[3]), 금액=r[4], 대=r[6], 대명=str(r[7]),
                            적요=str(r[10] or ""), 구분=str(r[11] or "")))
    return out

def fiscal_months(spc_dir, setup_cut):
    ""
    try:
        import inputs, convert_A as ca
    except Exception:
        return None, "inputs 모듈을 못 읽음"
    seen = []
    for p in sorted(inputs.periods("A", spc_dir))[:12]:
        y, m = p.year, p.month
        cut = dt.datetime(y, m, calendar.monthrange(y, m)[1])
        f = inputs.pick("A", spc_dir, cut)[0]
        if not f:
            continue
        try:
            wv = openpyxl.load_workbook(ca.as_xlsx(f), data_only=True)
            sh = next((s for s in wv.sheetnames if "일반" in s), None)
            if not sh:
                continue
            ws = wv[sh]
            k = None
            for r in range(1, 30):
                for c in (1, 2, 3):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and "당기" in v and "기수" in v:
                        k = next((ws.cell(r, c2).value for c2 in range(c + 1, c + 4)
                                  if isinstance(ws.cell(r, c2).value, (int, float))), None)
                        break
                if k is not None:
                    break
            if isinstance(k, (int, float)):
                seen.append((cut.date(), int(k)))
        except Exception:
            continue
    if len(seen) < 2:
        return None, f"작성자 A 기수를 {len(seen)}개만 읽음"
    seen.sort()
    mono = [seen[0]]
    for x in seen[1:]:
        if x[1] >= mono[-1][1]:
            mono.append(x)
    seen = mono
    gaps1 = [(b[0].year - a[0].year) * 12 + b[0].month - a[0].month for a, b in zip(seen, seen[1:]) if b[1] - a[1] == 1]
    if gaps1 and all(g == 1 for g in gaps1):
        return list(range(1, 13)), f"작성자 A {len(seen)}개에서 매월 기수 증가: {seen}"
    steps = [(b[0], b[1] - a[1]) for a, b in zip(seen, seen[1:]) if a[1] > 1]
    if len(steps) >= 2 and all(d >= 1 for _, d in steps):
        months = sorted({c.month for c, _ in seen})
        if len(months) >= 2 and all((b - a) % 3 == 0 for a, b in zip(months, months[1:])):
            q = sorted({(months[0] - 1 + 3 * i) % 12 + 1 for i in range(4)})
            return q, f"작성자 A {len(seen)}개에서 분기마다 기수 증가: {seen}"
        return months, f"작성자 A {len(seen)}개에서 결산마다 기수 증가: {seen}"
    ends = [(k, c.month) for (c, k), (c2, k2) in zip(seen, seen[1:]) if k2 > k]
    later = sorted({m for k, m in ends if k > 1})
    if later:
        return later, f"작성자 A 기수(제1기 말 제외): {seen}"
    return (sorted({m for _, m in ends}) or [12]), f"작성자 A 기수: {seen}"

def later_plug(spc_dir, setup_end):
    ""
    try:
        import inputs, convert_A as ca
    except Exception:
        return None
    for p in sorted(inputs.periods("A", spc_dir)):
        y, m = p.year, p.month
        cut = dt.datetime(y, m, calendar.monthrange(y, m)[1])
        if setup_end and cut.date() <= setup_end:
            continue
        f = inputs.pick("A", spc_dir, cut)[0]
        if not f:
            continue
        try:
            wv = openpyxl.load_workbook(ca.as_xlsx(f), data_only=True)
        except Exception:
            continue
        for ws in wv.worksheets:
            if "분개" not in ws.title:
                continue
            for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 3000), values_only=True):
                cellt = " ".join(str(v) for v in r if isinstance(v, str))
                if re.search(r"추가\s*(자산관리)?\s*수수료|잔여\s*(이익|수익)?\s*수수료", cellt):
                    codes = [v for v in r if isinstance(v, int) and 100 <= v < 1000]
                    if len(codes) >= 2:
                        return (f"{cut:%y.%m}", codes[0], codes[1], re.search(r"\S*추가\S*|\S*잔여\S*", cellt).group(0))
        if p.year > (setup_end.year if setup_end else 0) + 1:
            break
    return None

def pay_period_items(b_path, J, cut):
    ""
    if not (b_path and os.path.exists(b_path)):
        return [], "셋팅 B 없음"
    wb = openpyxl.load_workbook(b_path, data_only=True)
    ws = wb["자금판_명세"]
    hr = next(r for r in range(1, 12) if ws.cell(r, 1).value == "No")
    H = [ws.cell(hr, c).value for c in range(1, 20)]
    ci = {k: H.index(k) for k in ("유출입", "항목", "금액구분", "거래일", "계산시작일", "계산종료일", "거래금액") if k in H}
    rows = [r for r in ws.iter_rows(min_row=hr + 1, values_only=True) if r[ci["항목"]]]
    cut = dt.datetime(cut.year, cut.month, cut.day)
    start = min((r[ci["거래일"]] for r in rows if r[ci["금액구분"]] == "원금" and r[ci["유출입"]] == "유입"
                 and isinstance(r[ci["거래일"]], dt.datetime) and (r[ci["거래금액"]] or 0) > 1e6), default=None)
    out, why = [], []
    for it in sorted({r[ci["항목"]] for r in rows if r[ci["금액구분"]] in ("이자", "수수료") and r[ci["유출입"]] == "유출"}):
        acc = [j["금액"] for j in J if j["대"] == 211 and "결산" in j["구분"] and "취소" not in j["구분"]
               and j["적요"].strip() and (j["적요"].strip() in it or it in j["적요"])]
        if len(acc) != 1:
            continue
        xs = sorted((r for r in rows if r[ci["항목"]] == it and r[ci["유출입"]] == "유출"
                     and isinstance(r[ci["거래일"]], dt.datetime)), key=lambda r: r[ci["거래일"]])
        nxt = next((r for r in xs if r[ci["거래일"]] > cut), None)
        if not nxt:
            continue
        prev = [r[ci["거래일"]] for r in xs if r[ci["거래일"]] <= cut]
        P = prev[-1] if prev else start
        if not P:
            continue
        F = nxt[ci["거래금액"]] or 0
        mine = int(F * ((cut - P).days + 1) / (nxt[ci["거래일"]] - P).days)
        a, b = nxt[ci["계산시작일"]], nxt[ci["계산종료일"]]
        cont = int(F * ((cut - a).days + 1) / (b - a).days) if a and b and a <= cut < b else None
        if abs(mine - acc[0]) <= 1 and cont != acc[0]:
            out.append(it)
            why.append(f"{it}: 작성자 미지급 {acc[0]:,} = {F:,} × {(cut - P).days + 1}/{(nxt[ci['거래일']] - P).days}"
                       f"(지급일 {P:%m/%d}~{nxt[ci['거래일']]:%m/%d}), 계약 기간 안분이면 {cont if cont is None else f'{cont:,}'}")
    return out, "; ".join(why)

def draft(a_path, spc_dir, spc=None, b_path=None, months_hint=None):
    wb = openpyxl.load_workbook(a_path, data_only=True)
    g = _general(wb)
    J = _journal(wb)
    spc = spc or re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|\s", "", str(g.get("회사명") or os.path.basename(os.path.normpath(spc_dir))))
    S, why, check = {"spc": spc}, [], []
    S["기수기준"] = {"기수": g.get("당기 기수"), "당기초": str(g.get("당기초")), "당기말": str(g.get("당기말"))}
    why.append(f"기수기준: 셋팅 A 일반사항(제{g.get('당기 기수')}기 {g.get('당기초')}~{g.get('당기말')})")
    months, w = (sorted(months_hint), "업무배정표 결산월") if months_hint else fiscal_months(spc_dir, g.get("당기말"))
    if months:
        S["사업연도"] = {"종료월": months}
        why.append(f"사업연도 종료월 {months}: {w}")
    else:
        S["사업연도"] = {"종료월": [12]}
        check.append(f"사업연도 종료월을 정하지 못해 [12]로 둠({w}) - 정관 확인")
    cash = Counter()
    for j in J:
        for code, name in ((j["차"], j["차명"]), (j["대"], j["대명"])):
            if re.search(r"예금|현금", name):
                cash[code] += 1
    if cash:
        S["현금계정"] = cash.most_common(1)[0][0]
        why.append(f"현금계정 {S['현금계정']}: 분개에서 가장 많이 쓴 예금 계정 {dict(cash.most_common(3))}")
    close = [j for j in J if "결산" in j["구분"] and "취소" not in j["구분"]]
    txt = " ".join(j["적요"] for j in close)
    ni = None
    try:
        ws = wb["IS"]
        for r in range(1, ws.max_row + 1):
            lab = " ".join(str(ws.cell(r, c).value) for c in range(1, 5) if isinstance(ws.cell(r, c).value, str))
            if re.search(r"당기순(이익|손익|손실)", lab):
                ni = next((ws.cell(r, c).value for c in range(5, 9) if isinstance(ws.cell(r, c).value, (int, float))), None)
    except KeyError:
        pass
    later = later_plug(spc_dir, g.get("당기말")) if not re.search(r"추가.*수수료|잔여.*수수료", txt) else None
    if re.search(r"추가.*수수료|잔여.*수수료", txt):
        S["순이익처리"] = {"방식": "추가수수료"}
        why.append("순이익처리 추가수수료: 결산보정 적요에 추가(잔여) 수수료")
    elif later:
        S["순이익처리"] = {"방식": "추가수수료", "차변": later[1], "대변": later[2]}
        why.append(f"순이익처리 추가수수료: 셋팅 기간은 결손이라 없었지만 이후 작성자 A({later[0]}) 결산보정에 '{later[3]}' {later[1]}/{later[2]}")
    elif any(j["차"] == 604 or j["대"] in (503, 704) for j in close if j["기수"] == g.get("당기 기수")):
        dj = next((j for j in close if j["차"] == 604 and j["기수"] == g.get("당기 기수")), None)
        rj = next((j for j in close if j["대"] in (503, 704)), None)
        re_open = None
        try:
            t = wb["정산표"]
            hr = next(r for r in range(1, 12) if str(t.cell(r, 2).value).strip() == "코드")
            H = [str(t.cell(hr, c).value or "").replace(" ", "") for c in range(1, 20)]
            for r in range(hr + 1, t.max_row + 1):
                if t.cell(r, 2).value == 421:
                    re_open = t.cell(r, H.index("기초잔액") + 1).value
        except Exception:
            pass
        first = isinstance(ni, (int, float)) and isinstance(re_open, (int, float)) and abs(ni) >= 1 and abs(re_open + ni) < 1
        S["순이익처리"] = {"방식": "대손충당금", "차변": 604, "대변": (dj or {}).get("대") or (rj or {}).get("차") or 139,
                        "환입대변": (rj or {}).get("대") or 503, "결손먼저": bool(first)}
        why.append(f"순이익처리 대손충당금: 결산보정에 대손(환입) 분개 {S['순이익처리']['차변']}/{S['순이익처리']['대변']}, "
                   + (f"기초 결손 {re_open:,.0f} + 당기순이익 {ni:,.0f} = 기말 이익잉여금 0 → 결손 먼저 메움" if first else
                      f"당기순이익 {ni:,.0f}" if isinstance(ni, (int, float)) else ""))
    else:
        S["순이익처리"] = {"방식": "없음"}
        why.append(f"순이익처리 없음: 순이익 맞춤 분개 없음(당기순이익 {ni:,.0f})" if isinstance(ni, (int, float)) else "순이익처리 없음")
        if isinstance(ni, (int, float)) and abs(ni) < 1:
            check.append("당기순이익이 0인데 맞춤 분개를 못 찾음 - 계약서(잔여수익 귀속) 확인")
    accr = [j for j in close if re.search(r"미수수익|선수수익|미지급비용|선급비용", j["차명"] + j["대명"])]
    S["현금주의"] = not accr
    why.append(f"현금주의 {S['현금주의']}: 결산보정 경과 계정 분개 {len(accr)}건")
    deriv = [j for j in J if re.search(r"스왑|파생", j["차명"] + j["대명"]) and re.search(r"평가", j["차명"] + j["대명"])]
    if deriv:
        j = deriv[0]
        S["파생상품"] = {"평가계정": [j["차"], j["대"]], "되돌리기": True}
        why.append(f"파생상품 평가계정 {j['차']}/{j['대']}: '{j['차명']}/{j['대명']}' 분개")
        check.append("파생상품 평가 분개 방향·되돌리기 여부 확인")
    dep = [j for j in J if j["대"] == 701 and "결산" not in j["구분"]]
    wh = [j for j in J if j["차"] in (112, 134) and "결산" not in j["구분"] and "취소" not in j["구분"]]
    if dep and not wh:
        S["원천세"] = {"예금이자_총액화": False}
        why.append(f"원천세 예금이자 순액 계상: 예금이자 입금 {len(dep)}건, 원천세 선급 분개 없음(작성자가 통장 순액을 이자수익으로)")
    pp, w = pay_period_items(b_path, J, g.get("당기말"))
    if pp:
        S["지급일안분"] = [re.escape(x) for x in pp]
        why.append(f"지급일안분: {w}")
    S["근거"] = why
    S["_확인"] = check
    S["_초안"] = f"settings_draft.py가 {os.path.basename(a_path)}로 작성 {dt.date.today()}"
    return spc, S

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    spc_opt = a[a.index("--spc") + 1] if "--spc" in a else None
    spc, S = draft(a[0], a[1], spc_opt, a[a.index("--b") + 1] if "--b" in a else None)
    os.makedirs(settings.DIR, exist_ok=True)
    f = os.path.join(settings.DIR, f"{spc}.json")
    if os.path.exists(f) and "--force" not in a:
        print(f"이미 있음: {f} (덮어쓰려면 --force)")
    else:
        json.dump(S, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
        print(f"셋팅 초안: {f}")
    print(json.dumps(S, ensure_ascii=False, indent=2))
