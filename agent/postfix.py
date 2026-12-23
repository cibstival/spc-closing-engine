""
import re, datetime as dt
import gen_dsd as G

DATE = re.compile(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일")

def _txt(e):
    return "".join(e.itertext())

def _sub_nodes(el, fn):
    n = 0
    for x in el.iter():
        for a in ("text", "tail"):
            if x is el and a == "tail":
                continue
            s = getattr(x, a)
            if s:
                t = fn(s)
                if t != s:
                    setattr(x, a, t); n += 1
    return n

def _end_of(path):
    ""
    if not path:
        return None
    try:
        _, r = G.load_dsd(path)
    except Exception:
        return None
    best = None
    for t in list(r.iter("TABLE"))[:12]:
        s = _txt(t)
        for m in DATE.finditer(s):
            try:
                d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                continue
            if re.search(re.escape(m.group(0)) + r"\s*(까지|현재)", s) and (best is None or d > best):
                best = d
    return best

def _report_date(path):
    if not path:
        return None
    try:
        _, r = G.load_dsd(path)
    except Exception:
        return None
    for t in r.iter("TABLE"):
        s = _txt(t)
        if "회 계 법 인" in s or "회계법인" in s.replace(" ", ""):
            m = DATE.search(s)
            if m:
                return m.group(0)
    return None

def _opinion_clean(path):
    try:
        _, r = G.load_dsd(path)
    except Exception:
        return False
    s = " ".join(_txt(p) for p in r.iter("P"))
    return "적정의견" in s or ("공정하게 표시하고 있습니다" in s and "한정" not in s and "의견거절" not in s)

def fix(dsd, cut, prior_dsd=None, annual_dsd=None):
    if isinstance(cut, dt.datetime):
        cut = cut.date()
    e, root = G.load_dsd(dsd)
    out = []
    body = root.find("BODY") if root.find("BODY") is not None else root

    ry = cut.year + (1 if cut.month >= 11 else 0)
    for t in body.iter("TABLE"):
        s = _txt(t)
        if ("회 계 법 인" in s or "회계법인" in s.replace(" ", "")) and DATE.search(s) and len(s) < 300:
            for tr in t.iter("TR"):
                for c in G.cells(tr):
                    if DATE.search(_txt(c)):
                        old = DATE.search(_txt(c)).group(0)
                        _sub_nodes(c, lambda x: DATE.sub(f"{ry}년    월    일", x))
                        out.append(f"보고서일 '{old}' → 비움(사람 입력)")
            break

    pe = _end_of(prior_dsd)
    paras = list(body.iter("P"))
    tgt = [p for p in paras if re.match(r"\s*(검토대상|감사의견|감사대상)", _txt(p).replace("&cr;", ""))][:2]
    if pe and pe != cut and (pe.month, pe.day) == (cut.month, cut.day):
        dy = cut.year - pe.year
        PAT = re.compile(r"(\d{4})년과 (\d{4})년 (\d{1,2})월 (\d{1,2})일|(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일")
        for p in tgt:
            s0 = _txt(p)
            ds = [(int(m.group(1)), int(m.group(2)), int(m.group(3))) for m in DATE.finditer(s0)]
            if (cut.year, cut.month, cut.day) in ds or (pe.year, cut.month, cut.day) not in ds:
                continue
            def one(m):
                if m.group(1):
                    return f"{int(m.group(1)) + dy}년과 {int(m.group(2)) + dy}년 {m.group(3)}월 {m.group(4)}일"
                y, mo, d = int(m.group(5)), int(m.group(6)), int(m.group(7))
                if (mo, d) == (cut.month, cut.day) and y in (pe.year, pe.year - 1):
                    return f"{y + dy}년 {m.group(6)}월 {m.group(7)}일"
                return m.group(0)
            if _sub_nodes(p, lambda x: PAT.sub(one, x)):
                out.append(f"대상 문단 결산일 {pe} → {cut}")

    is_review = any("검토" in _txt(p)[:20] for p in tgt) or "검토보고서" in _txt(root)[:3000]
    if is_review and annual_dsd:
        ae = _end_of(annual_dsd); ad = _report_date(annual_dsd)
        res = [p for p in paras if re.match(r"\s*검토(결과|의견)", _txt(p).replace("&cr;", ""))]
        if ae and ad and res:
            p = res[0]
            if "기타사항" in _txt(p):
                def upd(s):
                    s = re.sub(r"\d{4}년 12월 31일", f"{ae.year}년 12월 31일", s)
                    return re.sub(r"\d{4}년\s*\d{1,2}월\s*\d{1,2}일(의|자)(\s*)감사보고서", lambda m: f"{ad}{m.group(1)}{m.group(2)}감사보고서", s)
                if _sub_nodes(p, upd):
                    out.append(f"기타사항: 직전 연차 {ae} 감사보고서({ad})로 갱신")
            elif _opinion_clean(annual_dsd):
                std = re.search(r"(유동화전문회사회계처리기준 및 일반기업회계기준|일반기업회계기준|한국채택국제회계기준)", _txt(p))
                std = std.group(1) if std else "일반기업회계기준"
                add = (f"&cr;&cr; 기타사항&cr;본인은 {ae.year}년 12월 31일 현재의 재무상태표, 동일로 종료하는 회계연도의 손익계산서, "
                       f"자본변동표 및 현금흐름표(이 검토보고서에는 첨부되지 않음)를 {std}에 따라 감사하였으며, {ad}의 감사보고서에서 적정의견을 "
                       f"표명하였습니다. 비교표시목적으로 첨부한 {ae.year}년 12월 31일 현재의 재무상태표는 위의 감사받은 재무상태표와 중요성의 관점에서 차이가 없습니다.")
                last = list(p.iter())[-1]
                if last is p:
                    p.text = (p.text or "").rstrip("&cr;") + add
                else:
                    last.tail = (last.tail or "") + add
                out.append(f"기타사항 추가: 직전 연차 {ae} 감사보고서({ad}, 적정)")

    seq = [c for c in body.iter() if c.tag in ("P", "TABLE")]
    for i, p in enumerate(seq):
        if p.tag != "P":
            continue
        s = _txt(p)
        m = re.search(r"(당반기말|당분기말|당기말)(\s+)(현재|회사가)", s)
        if not m or "전기말" in s or "다음과 같습니다" not in s:
            continue
        nxt = [t for t in seq[i + 1:i + 4] if t.tag == "TABLE" and "단위" not in "".join(_txt(t).split())[:12]]
        if nxt and re.search(r"전기말|전\s*기", " ".join(_txt(nxt[0]).split())[:300]):
            k, sp, w = m.groups()
            _sub_nodes(p, lambda x: re.sub(k + r"\s+" + w, f"{k} 및 전기말 {w}", x, count=1))
            out.append(f"'{k} {w}' → '{k} 및 전기말 {w}': {' '.join(s.split())[:30]}")

    for el in body.iter():
        if el.tag not in ("P", "TD", "TE", "TU"):
            continue
        s = _txt(el)
        if not re.search(r"총회|처리예정일|처분예정일", s):
            continue
        for m in DATE.finditer(s):
            try:
                d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                continue
            if d <= cut and (d.year, d.month) >= (cut.year - 1, 1) and re.search(r"예정|총회에서", s):
                old = m.group(0)
                _sub_nodes(el, lambda x: x.replace(old, f"{ry}년    월    일"))
                out.append(f"총회·처리예정일 '{old}'(결산일 앞, 직전 기 날짜) → 비움(확인)")

    for t in body.iter("TABLE"):
        for tr in t.iter("TR"):
            cs = G.cells(tr); labs = [_txt(c) for c in cs]
            for j, lab in enumerate(labs):
                if re.search(r"(처리|처분)예정일", lab) and j + 1 < len(cs):
                    m = DATE.search(labs[j + 1])
                    if m:
                        d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                        if d <= cut:
                            _sub_nodes(cs[j + 1], lambda x: DATE.sub(f"{ry}년    월    일", x))
                            out.append(f"표 {lab.strip()} '{m.group(0)}' → 비움(확인)")
    out += _net_q3(body)
    out += _num_dots(body)
    out += _redeem_flag(body, cut)
    out += _zero_dash(body)
    if out:
        G.save_dsd(e, root, dsd)
    return out

def _net_q3(body):
    ""
    out = []
    for t in body.iter("TABLE"):
        trs = list(t.iter("TR"))
        if not any(re.sub(r"\s", "", _txt(tr)).startswith("3개월누적") for tr in trs[:3]):
            continue
        rows = [(tr, G.cells(tr)) for tr in trs]
        lab = lambda cs: re.sub(r"\s|\(.*?\)|^\d+\.|^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVX]+\.", "", _txt(cs[0])) if cs else ""
        idx = {}
        for i, (tr, cs) in enumerate(rows):
            k = lab(cs)
            if k in ("대손상각비", "대손충당금환입") and len(cs) >= 5:
                idx[k] = i
        if len(idx) < 2:
            continue
        def sect(i):
            for j in range(i - 1, -1, -1):
                if re.match(r"\s*([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]|[IVX]+\s*\.)", _txt(rows[j][1][0]) if rows[j][1] else ""):
                    return j
            return None
        for q, c in ((1, 3), (5, 7)):
            a, b = rows[idx["대손상각비"]][1], rows[idx["대손충당금환입"]][1]
            if len(a) <= c or len(b) <= c:
                continue
            n = lambda cs, j: G.parse_num(_txt(cs[j])) or 0
            for src, dst, sk, dk in ((a, b, "대손상각비", "대손충당금환입"), (b, a, "대손충당금환입", "대손상각비")):
                if n(src, c) == 0 and n(dst, c) != 0 and n(src, q) != 0:
                    m = n(src, q)
                    G.set_cell(dst[q], G.fmt_num(n(dst, q) - m))
                    G.set_cell(src[q], "-")
                    for k_ in (sk, dk):
                        j = sect(idx[k_])
                        if j is not None:
                            cs = rows[j][1]
                            tj = q + 1 if len(cs) > q + 1 else None
                            if tj is not None and G.parse_num(_txt(cs[tj])) is not None:
                                G.set_cell(cs[tj], G.fmt_num(G.parse_num(_txt(cs[tj])) - m))
                    out.append(f"손익계산서 3개월: {sk} {m:,.0f}을 누적이 있는 {dk} 줄로(합계 같이)")
                    break
    return out

DOTNUM = re.compile(r"^(\(?-?)(\d{1,3}(?:\.\d{3})+)(\)?)$")

def _num_dots(body):
    ""
    out = []
    for t in body.iter("TABLE"):
        for tr in t.iter("TR"):
            for c in G.cells(tr):
                v = _txt(c).strip()
                m = DOTNUM.match(v)
                if m:
                    nv = m.group(1) + m.group(2).replace(".", ",") + m.group(3)
                    if _sub_nodes(c, lambda x, v=v, nv=nv: x.replace(v, nv)):
                        out.append(f"숫자 구분 마침표 '{v}' → '{nv}'")
    return out[:20]

def _zero_dash(body):
    ""
    from collections import Counter
    dash = Counter()
    for t in body.iter("TABLE"):
        for tr in t.iter("TR"):
            for c in G.cells(tr)[1:]:
                v = _txt(c).strip()
                if v in ("-", "－"):
                    dash[v] += 1
    d = dash.most_common(1)[0][0] if dash else "-"
    n = 0
    RATE = re.compile(r"%|이자율|비율|좌수|주식수|율\s*$")
    for t in body.iter("TABLE"):
        trs = list(t.iter("TR"))
        heads = [[_txt(c) for c in G.cells(tr)] for tr in trs[:2]]
        if not any(len(h) > 1 for h in heads):
            continue
        skip = {j for h in heads for j, x in enumerate(h) if RATE.search(x)}
        if heads and len(heads[0]) <= 2 and skip:
            continue
        for tr in trs:
            for j, c in enumerate(G.cells(tr)):
                if j == 0 or j in skip:
                    continue
                if _txt(c).strip() in ("0", "(0)"):
                    if _sub_nodes(c, lambda x: re.sub(r"\(?0\)?", d, x, count=1)):
                        n += 1
    return [f"금액 칸 0 → '{d}' {n}칸"] if n else []

def _redeem_flag(body, cut):
    ""
    out = []
    for t in body.iter("TABLE"):
        trs = list(t.iter("TR"))
        if not trs:
            continue
        hc = [_txt(c) for c in G.cells(trs[0])]
        jm = next((j for j, h in enumerate(hc) if re.search(r"만기", h)), None)
        jb = next((j for j, h in enumerate(hc) if re.search(r"비고|상환여부|상태", h)), None)
        if jm is None or jb is None:
            continue
        for tr in trs[1:]:
            cs = G.cells(tr)
            if len(cs) != len(hc):
                continue
            m = re.search(r"(\d{4})[-.](\d{1,2})[-.](\d{1,2})", _txt(cs[jm]))
            if not m:
                continue
            try:
                mat = dt.date(*map(int, m.groups()))
            except ValueError:
                continue
            if mat > cut and re.fullmatch(r"\s*상환\s*", _txt(cs[jb])):
                if _sub_nodes(cs[jb], lambda x: x.replace("상환", "미상환")):
                    out.append(f"발행 명세 만기 {mat} 비고 '상환' → '미상환'")
    return out
