
""
import re, zipfile, os, datetime as dt

_TB = re.compile(r"<TABLE\b.*?</TABLE>", re.S)
_TR = re.compile(r"<TR\b.*?</TR>", re.S)
_TD = re.compile(r"(<(TD|TH|TE|TU)\b([^>]*)>)(.*?)(</\2>)", re.S)
_txt = lambda c: re.sub(r"\s+", " ", re.sub(r"<[^>]+>|&amp;cr;|&cr;", " ", c)).replace("&nbsp;", " ").strip()

def _num(t):
    t = t.replace(" ", "")
    if t in ("-", "－"):
        return 0.0
    m = re.fullmatch(r"(\(?)-?([\d,]+(?:\.\d+)?)(\)?)", t)
    return None if not m else (-1 if m[1] or t.startswith("-") else 1) * float(m[2].replace(",", ""))

def _col(s):
    s = re.sub(r"\s|\(단위[^)]*\)|\(주\d*\)|<[^>]*>", "", str(s))
    s = re.sub(r"제\d+\(?당\)?기|당(?:반기|\d분기|기)", "당기", s)
    s = re.sub(r"제\d+\(?전\)?기|전(?:반기|\d분기|기)", "전기", s)
    return s

def _lab(s):
    s = re.sub(r"\s|\(주\s*\d+\)|\(주\)|㈜|주식회사|\(\*\d*\)|\xa0", "", str(s))
    return "합계" if s in ("합계", "계", "총계") else s

def blocks(ws):
    rows = [list(r) for r in ws.iter_rows(max_row=min(ws.max_row or 0, 1200), max_col=30, values_only=True)]
    isn = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    st = lambda v: isinstance(v, str) and v.strip() not in ("", "-")
    out, i = [], 0
    used = set()
    for i, r in enumerate(rows):
        j = 0
        while j < len(r):
            if not st(r[j]) or (i, j) in used:
                j += 1
                continue
            k = j
            while k + 1 < len(r) and st(r[k + 1]):
                k += 1
            if k - j < 1:
                j = k + 1
                continue
            hd = {c: _col(r[c]) for c in range(j, k + 1)}
            q, e = i + 1, k
            if q < len(rows) and not st(rows[q][j]) and any(st(v) for v in rows[q][j:k + 4]) and not any(isn(v) for v in rows[q][j:k + 4]):
                e = max(c for c in range(j, min(k + 6, len(r))) if st(rows[q][c]))
                base = ""
                for c in range(j, e + 1):
                    if c in hd:
                        base = hd[c]
                    if st(rows[q][c]):
                        hd[c] = (base + _col(rows[q][c]))
                q += 1
            body = []
            while q < len(rows) and any(v not in (None, "") for v in rows[q][j:e + 1]):
                seg = rows[q][j:e + 1]
                lb = [_lab(v) for v in seg if st(v) and not re.fullmatch(r"[\d.]+%.*", v.strip())]
                nv = {j + c: (0.0 if isinstance(v, str) else float(v)) for c, v in enumerate(seg) if isn(v) or (isinstance(v, str) and v.strip() == "-")}
                if lb and nv:
                    body.append((lb, nv))
                    used.add((q, j))
                elif not nv and body:
                    break
                q += 1
            if body:
                vc = sorted({c for _, nv in body for c in nv})
                out.append(({c: hd.get(c, "") for c in vc}, body, i + 1))
            j = e + 1
    return out

def _grid(t):
    ""
    occ, g = {}, []
    for y, tr in enumerate(_TR.finditer(t)):
        x, row = 0, []
        for c in _TD.finditer(tr[0]):
            while occ.get((y, x)):
                x += 1
            cs = int((re.search(r'COLSPAN="(\d+)"', c[3]) or [0, 1])[1])
            rs = int((re.search(r'ROWSPAN="(\d+)"', c[3]) or [0, 1])[1])
            for a in range(rs):
                for b in range(cs):
                    occ[(y + a, x + b)] = 1
            row.append((_txt(c[4]), x, x + cs - 1, tr.start() + c.start(4), tr.start() + c.end(4), c[4]))
            x += cs
        g.append(row)
    return g

def _fmt(v):
    v = round(v)
    return "-" if v == 0 else f"({-v:,})" if v < 0 else f"{v:,}"

def _put(cell, v):
    ""
    raw, t = cell[5], v if isinstance(v, str) else _fmt(v)
    if cell[0]:
        return raw.replace(cell[0], t, 1) if raw.count(cell[0]) == 1 else None
    if "<" not in raw:
        return t
    new = re.sub(r"(<P\b[^>]*>|<SPAN\b[^>]*>)(\s*)(?=</)", lambda m: m[1] + t, raw, count=1)
    return new if new != raw else None

_ACC = lambda s: re.sub(r"^(장기|단기|유동성장기)?차입금$", "차입금", _lab(s))

def _related_blocks(wb):
    ""
    out = []
    for n in wb.sheetnames:
        if not re.search(r"특수관계자.*공시", n):
            continue
        rows = [list(r) for r in wb[n].iter_rows(max_row=300, max_col=14, values_only=True)]
        for i, r in enumerate(rows):
            H = [_col(x) if isinstance(x, str) else "" for x in r]
            if "특수관계자" not in H:
                continue
            c0 = H.index("특수관계자")
            hk = next((c for c, h in enumerate(H) if re.fullmatch(r"당기말?\(천원\)", h)), None)
            lo = [c for c, h in enumerate(H) if re.fullmatch(r"(차입|상환)\(천원\)", h)]
            hw = next((c for c, h in enumerate(H) if re.fullmatch(r"당기말?\(원\)", h)), None)
            if hk is None and hw is None and len(lo) != 2:
                continue
            body, tot = [], None
            for q in rows[i + 1:i + 40]:
                a = q[c0]
                if a is None and not any(isinstance(x, (int, float)) for x in q):
                    if body:
                        break
                    continue
                g = lambda c: q[c] if c is not None and isinstance(q[c], (int, float)) else None
                v = [g(c) or 0 for c in lo] if len(lo) == 2 else [g(hk) if g(hk) is not None else (g(hw) or 0) / 1000]
                if isinstance(a, str) and _lab(a) == "합계":
                    tot = v
                    break
                if isinstance(a, str):
                    body.append((_lab(a), _ACC(q[c0 + 1]) if isinstance(q[c0 + 1], str) else "", v, re.sub(r"\s+", " ", a).strip()))
            if body and tot is not None and all(abs(sum(b[2][k] for b in body) - tot[k]) <= len(body) for k in range(len(tot))):
                out.append(("자금" if len(lo) == 2 else "잔액" if any(b[1] in ("차입금", "미지급금", "미지급비용") for b in body) else "거래", body, tot))
    return out

def _loans(s, tm, g, h, body, rb, cc, pc, at, abs_):
    ""
    _, src, tot = rb[:3]
    lab = lambda r: _lab(r[0][0])
    ed, used = [], set()
    for r in body:
        if lab(r) == "합계":
            v = tot
        else:
            q = next((k for k, b in enumerate(src) if k not in used and lab(r) and (b[0] in lab(r) or lab(r) in b[0])), None)
            v = src[q][2] if q is not None else [0, 0]
            if q is not None:
                used.add(q)
        for x, y in zip(cc, v):
            c = at(r, x)
            if c and (_num(c[0]) is None or abs(_num(c[0]) - round(y)) >= 1):
                nw = _put(c, y)
                if nw is not None:
                    ed.append((*abs_(c), nw, c[0], _fmt(y), "특수관계자 차입·상환"))
    new = [b for k, b in enumerate(src) if k not in used and any(round(z) for z in b[2])]
    if not new:
        return ed
    trs = list(_TR.finditer(tm[0]))
    base = next((k for k in range(len(g) - 1, h - 1, -1) if g[k] and lab(g[k]) != "합계"), None)
    if base is None:
        return []
    def row(nm, cur, pre):
        t, k = trs[base][0], 0
        vs = [nm] + [_fmt(z) for z in cur] + [_fmt(z) for z in pre]
        cs = list(_TD.finditer(t))
        if len(cs) != len(vs):
            return None
        for c, v in sorted(zip(cs, vs), key=lambda q: -q[0].start()):
            nw = _put((_txt(c[4]), 0, 0, 0, 0, c[4]), v)
            if nw is None:
                return None
            t = t[:c.start(4)] + nw + t[c.end(4):]
        return t
    add = [row(b[3] if len(b) > 3 else b[0], b[2], [0] * len(pc)) for b in new]
    if all(lab(r) != "합계" for r in body):
        ps = [sum((_num((at(r, x) or [""])[0]) or 0) for r in body) for x in pc]
        add.append(row("합     계", tot, ps))
    if any(a is None for a in add):
        return []
    p = tm.start() + trs[base].end()
    ed.append((p, p, "\n\n" + "\n\n".join(add), "", f"{len(add)}줄 추가", "특수관계자 차입·상환"))
    return ed

def _extra(s, wb):
    ""
    ed = []
    RB = _related_blocks(wb)
    BSn = {}
    for n in ("재무상태표", "BS"):
        if n in wb.sheetnames:
            for r in wb[n].iter_rows(max_row=200, max_col=10, values_only=True):
                lb = next((x for x in r if isinstance(x, str) and x.strip()), None)
                nv = [x for x in r if isinstance(x, (int, float)) and abs(x) > 999]
                if lb and nv:
                    BSn.setdefault(re.sub(r"[\sⅠⅡⅢⅣI.\d]|\(주석[^)]*\)", "", lb), nv)
    cap = BSn.get("자본금")
    sheets = None
    for tm in _TB.finditer(s):
        g = _grid(tm[0])
        h = next((y for y, r in enumerate(g) if any(_num(c[0]) is not None for c in r)), None)
        if not h or len(g) - h < 1:
            continue
        name = {}
        for r in g[:h]:
            for tx, a, b, *_ in r:
                for x in range(a, b + 1):
                    name[x] = name.get(x, "") + _col(tx)
        body = [r for r in g[h:] if r]
        at = lambda r, x: next((z for z in r if z[1] <= x <= z[2]), None)
        cc = [x for x, n in name.items() if re.search(r"당기", n) and "전기" not in n]
        pc = [x for x, n in name.items() if re.search(r"전기", n) and "당기" not in n]
        abs_ = lambda c: (tm.start() + c[3], tm.start() + c[4])

        if any("주식수" in n for n in name.values()) and len(cc) == len(pc) and cc and cap and len(cap) >= 2 and abs(cap[0] - cap[1]) < 1:
            for r in body:
                for x, y in zip(cc, pc):
                    a, b = at(r, x), at(r, y)
                    if a and b and b[0] and a[0] != b[0] and (_num(b[0]) is not None or "%" in b[0]):
                        nw = _put(a, b[0])
                        if nw is not None:
                            ed.append((*abs_(a), nw, a[0], b[0], "주주 표(자본금 변동 없음)"))
            continue

        if name.get(0, "").startswith("특수관계자") and RB and cc:
            kind = "자금" if any("차입" in n for n in name.values()) else None
            party, items = "", []
            for r in body:
                if r[0][1] == 0 and _num(r[0][0]) is None:
                    party = _lab(r[0][0]) or party
                acc = next((_ACC(z[0]) for z in r if z[1] == 1 and _num(z[0]) is None), "")
                items.append((r, party if party != "합계" else "합계", acc if r[0][1] == 0 or acc else _ACC(r[0][0])))
            if kind is None:
                kind = "잔액" if any(a in ("차입금", "미지급금", "미지급비용") for _, _, a in items) else "거래"
            bk = [b for b in RB if b[0] == kind]
            if len(bk) == 1 and kind == "자금" and len(cc) == 2 and [re.search(r"차입|상환", name[x]) and re.search(r"차입|상환", name[x])[0] for x in cc] == ["차입", "상환"]:
                ed += _loans(s, tm, g, h, body, bk[0], cc, pc, at, abs_)
                continue
            if len(bk) == 1 and kind != "자금":
                src, ch, used = bk[0][1], [], set()
                for r, p, a in items:
                    c = at(r, cc[0])
                    if c is None:
                        continue
                    if p == "합계":
                        ch.append((c, bk[0][2][0]))
                        continue
                    q = next((k for k, b in enumerate(src) if k not in used and b[1] == a and (b[0] in p or p in b[0])), None)
                    if q is None:
                        q = next((k for k, b in enumerate(src) if k not in used and b[1] == a and round(b[2][0]) and sum(1 for z in src if z[1] == a and round(z[2][0])) == 1), None)
                    if q is None:
                        ch.append((c, 0.0))
                    else:
                        used.add(q)
                        ch.append((c, src[q][2][0]))
                if all(k in used or not round(b[2][0]) for k, b in enumerate(src)):
                    for c, v in ch:
                        if _num(c[0]) is None or abs(_num(c[0]) - round(v)) >= 1:
                            nw = _put(c, v)
                            if nw is not None:
                                ed.append((*abs_(c), nw, c[0], _fmt(v), f"특수관계자 {kind}"))
            continue

        if len(cc) != 1 or len(body) < 3 or any(z[1] == 0 and z[2] != 0 for r in body for z in r[:1]):
            continue
        cur = [(r, at(r, cc[0])) for r in body]
        blank = [c for r, c in cur if c is not None and c[0] == ""]
        if not blank or any(c is None for _, c in cur) or len(blank) < 0.4 * len(cur):
            continue
        L = [_lab(r[0][0]) for r in body]
        if len([x for x in L if x]) != len(L):
            continue
        if sheets is None:
            sheets = {n: [list(r) for r in wb[n].iter_rows(max_row=400, max_col=20, values_only=True)] for n in wb.sheetnames
                      if not re.search(r"\d{4}$|분개장|정산표|합잔|특관자|거래처|Sheet", n)}
        cand = []
        for n, rows in sheets.items():
            for i in range(len(rows) - len(L) + 1):
                for j in range(8):
                    if j < len(rows[i]) and isinstance(rows[i][j], str) and _lab(rows[i][j]) == L[0] and all(
                            j < len(rows[i + k]) and isinstance(rows[i + k][j], str) and _lab(rows[i + k][j]) == L[k] for k in range(1, len(L))):
                        for d in range(1, 6):
                            v = [rows[i + k][j + d] if j + d < len(rows[i + k]) else None for k in range(len(L))]
                            if all(isinstance(x, (int, float)) for x in v) and any(v):
                                cand.append((n, i + 1, v))
                                break
        ok = []
        for n, i, v in cand:
            for div in (1, 1000):
                u = [x / div for x in v]
                if all(_num(c[0]) is None or abs(_num(c[0]) - round(x)) <= 1 for (_, c), x in zip(cur, u) if c[0]):
                    if "합계" in L and abs(sum(u[:L.index("합계")]) - u[L.index("합계")]) <= len(L) and max(abs(x) for x in u) < 1e10:
                        ok.append((n, i, u))
                        break
        if len({tuple(round(x) for x in o[2]) for o in ok}) == 1:
            for (_, c), x in zip(cur, ok[0][2]):
                if c[0] == "":
                    nw = _put(c, x)
                    if nw is not None:
                        ed.append((*abs_(c), nw, "", _fmt(x), f"{ok[0][0]} {ok[0][1]}행"))
    return ed

def _tax_adj(s, wb):
    ""
    if "세무" not in wb.sheetnames:
        return []
    R, cur = {}, None
    for r in wb["세무"].iter_rows(min_row=4, max_row=26, max_col=3, values_only=True):
        a, b, c = (list(r) + [None] * 3)[:3]
        n = lambda x: x if isinstance(x, (int, float)) and not isinstance(x, bool) else None
        if isinstance(a, str) and a.strip():
            k = _lab(a)
            if n(c) is not None:
                cur = k
                R[k] = [c, []]
            elif n(b) is not None and cur:
                R[cur][1].append((re.sub(r"^(전기|당기)", "", k), b))
    pick = lambda *ks: next((R[k] for k in R if any(x in k for x in ks)), None)
    ni, add, ded, inc, tb, ls = pick("당기순손익", "당기순이익", "당기순손실", "차감전"), pick("익금산입"), pick("손금산입"), pick("각사업연도소득"), pick("과세표준"), pick("이월결손금")
    if not (ni and add and ded and inc and tb):
        return []
    if any(abs(sum(b for _, b in q[1]) - q[0]) > 1 for q in (add, ded)) or abs(ni[0] + add[0] - ded[0] - inc[0]) > 1:
        return []
    k = lambda v: round(v / 1000)
    ed = []
    for tm in _TB.finditer(s):
        g = [r for r in _grid(tm[0]) if r]
        L = [_lab(r[0][0]) for r in g]
        if not (any("각사업연도소득" in x for x in L) and any(x.startswith("익금산입") for x in L) and any(x.startswith("손금산입") for x in L)) or len(g[0]) != 4:
            continue
        sec, sub, out = None, [], []
        for r, lb in zip(g[1:], L[1:]):
            if len(r) != 4:
                return []
            if lb.startswith("익금산입") or lb.startswith("손금산입"):
                sec = add if lb.startswith("익금산입") else ded
                sub = list(sec[1])
                v = sum(k(b) for _, b in sub)
                out.append((r, [v, 0, v]))
            elif re.search("차감전|순손익", lb):
                out.append((r, [None, None, k(ni[0])]))
            elif "각사업연도소득" in lb or "과세표준" in lb:
                sec = None
                v = k(ni[0]) + sum(k(b) for _, b in add[1]) - sum(k(b) for _, b in ded[1])
                out.append((r, [None, None, v - (k(ls[0]) if ls and "과세표준" in lb else 0)]))
            elif "이월결손금" in lb:
                sec = None
                out.append((r, [None, None, k(ls[0]) if ls else 0]))
            elif sec is not None:
                q = next((x for x in sub if x[0] == lb), None)
                if q is None:
                    return []
                sub.remove(q)
                out.append((r, [k(q[1]), 0, None]))
            if sec is not None and lb == L[-1] and sub:
                return []
        for r, vs in out:
            for c, v in zip(r[1:], vs):
                if v is None or (_num(c[0]) is not None and _num(c[0]) == v):
                    continue
                nw = _put(c, v)
                if nw is not None:
                    ed.append((tm.start() + c[3], tm.start() + c[4], nw, c[0], _fmt(v), "세무 시트"))
        return ed
    return ed

def _cap_stop(s):
    ""
    T = list(_TB.finditer(s))
    G = [None] * len(T)
    for i, tm in enumerate(T):
        if "자본화한" not in tm[0] or "손익계산서" not in tm[0]:
            continue
        g = _grid(tm[0])
        r = {_lab(q[0][0]): q for q in g if q}
        c, t, f = (r.get(k) for k in ("자본화한금융비용", "합계", "손익계산서금융비용"))
        if not (c and t and f and len(c) == len(t) == len(f) == 3):
            continue
        n = lambda q, k: _num(q[k][0])
        if n(c, 1) != 0 or not n(c, 2) or n(t, 1) is None or n(t, 1) != n(f, 1):
            continue
        mk = lambda k: (re.findall(r"(?:&(?:amp;)?lt;|<|〈)\s*(당기|전기)\s*(?:&(?:amp;)?gt;|>|〉)", _txt(T[k][0])) or [None])[0]
        j = next((k for k in range(i + 1, min(i + 4, len(T) - 3)) if mk(k) == "당기" and "자본화한경우" in re.sub(r"\s", "", _txt(T[k + 1][0]))
                  and mk(k + 2) == "전기" and "자본화한경우" in re.sub(r"\s", "", _txt(T[k + 3][0]))), None)
        if j is None:
            return s, 0
        a, b = T[j].start(), T[j + 2].start()
        s = s[:a] + s[b:]
        p = max(0, T[i].start() - 2500)
        x = s[p:a]
        x = re.sub(r"당기\s*및\s*전기\s*중\s*(\S+가)\s*자본화한\s*금융비용의\s*내용은", r"당기 중 \1 자본화한 금융비용은 없으며, 전기 중 \1 자본화한 금융비용의 내용은", x)
        x = re.sub(r"당기\s*및\s*전기에\s*금융비용\s*자본화", "전기에 금융비용 자본화", x)
        return s[:p] + x + s[a:], 1
    return s, 0

def overlay(dsd, a_path, log=None):
    import openpyxl
    wb = openpyxl.load_workbook(a_path, data_only=True, read_only=True)
    if "_WP" not in wb.sheetnames or "주석" not in wb.sheetnames:
        return 0
    B = blocks(wb["주석"])
    with zipfile.ZipFile(dsd) as z:
        s = z.read("contents.xml").decode("utf8")
    done, edits, n_tab = set(), [], 0
    for tm in _TB.finditer(s):
        pre = _txt(s[max(0, tm.start() - 700):tm.start()].split("</TABLE>")[-1])[-60:]
        if re.search(r"[<〈＜]?\s*전\s*(반|\d\s*분)?\s*기\s*(말)?\s*[>〉＞]?\s*(\(단위[^)]*\))?\s*$", pre) or re.search(r"&lt;\s*전[^&]*&gt;[^&]*$", pre):
            continue
        g = _grid(tm[0])
        if len(g) < 2:
            continue
        h = next((y for y, r in enumerate(g) if any(_num(c[0]) is not None for c in r)), None)
        if not h:
            continue
        name = {}
        for r in g[:h]:
            for tx, a, b, *_ in r:
                for x in range(a, b + 1):
                    name[x] = name.get(x, "") + _col(tx)
        names = {}
        for x, v in name.items():
            names.setdefault(v, []).append(x)
        body = [r for r in g[h:] if r]
        for bi, (hd, rows, r0) in enumerate(B):
            if bi in done:
                continue
            cm = {}
            for c, v in hd.items():
                cand = names.get(v) or (names.get(v.replace("당기말", "")) if v.startswith("당기말") else None) or (names.get(v + "말") if v == "당기" else None)
                if not v or not cand:
                    break
                cm[c] = cand[-1]
            if len(cm) != len(hd) or len(set(cm.values())) != len(cm):
                continue
            vx = set(cm.values())
            valued = {x for r in body for tx, a, b, *_ in r for x in (b,) if _num(tx) is not None}
            if any(x not in vx and "전기" not in name.get(x, "") for x in valued):
                continue
            pairs, k = [], 0
            for r in body:
                lbs = [_lab(tx) for tx, a, b, *_ in r if a < min(vx) and tx and _num(tx) is None]
                hit = next((q for q in range(len(rows)) if q not in {p[1] for p in pairs} and lbs and (lbs[-1] in rows[q][0] or lbs[0] in rows[q][0])), None)
                if hit is not None:
                    pairs.append((r, hit))
            if len(pairs) < len(rows) or len(pairs) < len(body):
                continue
            same = tot = 0
            ch = []
            for r, q in pairs:
                for c, v in rows[q][1].items():
                    cell = next((z for z in r if z[1] <= cm[c] <= z[2]), None)
                    if cell is None or (_num(cell[0]) is None and cell[0] not in ("",)):
                        continue
                    old = _num(cell[0])
                    tot += 1
                    if old is not None and abs(old - round(v)) < 1 and v:
                        same += 1
                    elif old is None or abs(old - round(v)) >= 1:
                        ch.append((tm.start() + cell[3], tm.start() + cell[4], cell, v))

            ok_ = lambda r, q, c: (lambda z: z is not None and _num(z[0]) is not None and abs(_num(z[0]) - round(rows[q][1][c])) <= 1)(
                next((z for z in r if z[1] <= cm[c] <= z[2]), None))
            lc = max(hd)
            endc = [ok_(r, q, lc) for r, q in pairs if lc in rows[q][1]]
            lr = pairs[-1]
            endr = [ok_(lr[0], lr[1], c) for c in rows[lr[1]][1]] if "합계" in rows[lr[1]][0] else []
            if not same or not ((endc and all(endc) and re.search(r"합계|기말", hd[lc])) or (endr and all(endr))):
                continue
            done.add(bi)
            if ch and not any(abs(v) < 1 and v for *_, v in ch):
                n_tab += 1
                for a, b, cell, v in ch:
                    raw = cell[5]
                    new = raw.replace(cell[0], _fmt(v), 1) if cell[0] and raw.count(cell[0]) == 1 else (raw + _fmt(v) if not cell[0] and "<" not in raw else None)
                    if new is None and not cell[0]:
                        new = re.sub(r"(<P\b[^>]*>|<SPAN\b[^>]*>)(\s*)(?=</)", lambda m: m[1] + _fmt(v), raw, count=1)
                        new = new if new != raw else None
                    if new is not None:
                        edits.append((a, b, new, cell[0], _fmt(v), r0))
            break
    if edits:
        for a, b, new, *_ in sorted(edits, reverse=True):
            s = s[:a] + new + s[b:]
    if os.environ.get("SPC_WP_EXTRA", "1") != "0":
        ex = _extra(s, wb)
        ex += [e for e in _tax_adj(s, wb) if not any(a < e[1] and e[0] < b for a, b, *_ in ex)]
        for a, b, new, *_ in sorted(ex, reverse=True):
            s = s[:a] + new + s[b:]
        edits += ex
        s, k = _cap_stop(s)
        if k:
            edits.append((0, 0, "", "<당기> 자본화 효과표", "뺌(당기 자본화 금융비용 없음)", "금융비용 자본화"))
    if edits:
        with zipfile.ZipFile(dsd) as z:
            items = [(i, z.read(i.filename)) for i in z.infolist()]
        with zipfile.ZipFile(dsd + ".tmp", "w", zipfile.ZIP_DEFLATED) as z:
            for i, x in items:
                z.writestr(i, s.encode("utf8") if i.filename == "contents.xml" else x)
        os.replace(dsd + ".tmp", dsd)
    if log is not None:
        log.extend(f"조서 {('주석 %d행' % r0) if isinstance(r0, int) else r0}: {o or '빈칸'} → {n}" for _, _, _, o, n, r0 in edits)
    return len(edits)

def bond_discount(dsd, a_path, log=None):
    ""
    import gen_A
    tb = gen_A.read_A(a_path)["tb"]
    v = tb.get(222) or {}
    face = tb.get(221) or {}
    cur, pre = v.get("기말잔액") or 0, v.get("기초잔액") or 0
    if not (cur or pre):
        return 0
    with zipfile.ZipFile(dsd) as z:
        s = z.read("contents.xml").decode("utf8")
    ed = []
    for tm in _TB.finditer(s):
        if "사채할인발행차금" not in _txt(tm[0]):
            continue
        g = _grid(tm[0])
        if len(g) < 3 or not any("발행일" in c[0].replace(" ", "") for c in g[0]):
            continue
        H = {x: _col(tx) for tx, a, b, *_ in g[0] for x in range(a, b + 1)}
        cc = next((x for x, h in H.items() if re.fullmatch(r"당기말?", h)), None)
        pc = next((x for x, h in H.items() if re.fullmatch(r"전기말?", h)), None)
        dr = [r for r in g[1:] if r and _lab(r[0][0]) == "사채할인발행차금"]
        tr = [r for r in g[1:] if r and _lab(r[0][0]) == "합계"]
        fr = [r for r in g[1:] if r and r not in dr and r not in tr]
        if len(dr) != 1 or len(tr) != 1 or cc is None:
            continue
        at = lambda r, x: next((z for z in r if z[1] <= x <= z[2]), None)
        for x, bal, fb in ((cc, cur, face.get("기말잔액") or 0), (pc, pre, face.get("기초잔액") or 0)):
            if x is None or not fb:
                continue
            is_sub = lambda r: any(re.search(r"(소|순위|사채)\s*계$", c[0]) for c in r[:2])
            det = [r for r in fr if not is_sub(r) and at(r, x)]
            fs = sum(_num(at(r, x)[0]) or 0 for r in det)
            sb = sum(_num(at(r, x)[0]) or 0 for r in fr if is_sub(r) and at(r, x))
            u = next((d for d in (1, 1000) if any(q and abs(q - fb / d) <= 1 for q in (fs, sb))), None)
            if u and x == cc and pc is not None and abs(fs - fb / u) > 1 and abs((face.get("기초잔액") or 0) - fb) < 1 and \
                    abs(sum(_num(at(r, pc)[0]) or 0 for r in det if at(r, pc)) - fb / u) <= 1 and all(_num(at(r, x)[0]) is None or _num(at(r, x)[0]) == _num(at(r, pc)[0]) for r in det):
                for r in det:
                    c = at(r, x)
                    if c[0] == "":
                        nw = _put(c, _num(at(r, pc)[0]))
                        if nw is not None:
                            ed.append((tm.start() + c[3], tm.start() + c[4], nw, c[0], at(r, pc)[0]))
            if not u:
                continue
            want = -round(bal / u)
            for c, w in ((at(dr[0], x), want), (at(tr[0], x), round(fb / u) + want)):
                if c is not None and (_num(c[0]) is None or abs(_num(c[0]) - w) > 1):
                    nw = _put(c, w)
                    if nw is not None:
                        ed.append((tm.start() + c[3], tm.start() + c[4], nw, c[0], _fmt(w)))
    if ed:
        for a, b, nw, *_ in sorted(ed, reverse=True):
            s = s[:a] + nw + s[b:]
        with zipfile.ZipFile(dsd) as z:
            items = [(i, z.read(i.filename)) for i in z.infolist()]
        with zipfile.ZipFile(dsd + ".tmp", "w", zipfile.ZIP_DEFLATED) as z:
            for i, x in items:
                z.writestr(i, s.encode("utf8") if i.filename == "contents.xml" else x)
        os.replace(dsd + ".tmp", dsd)
        if log is not None:
            log.extend(f"사채 명세 '사채할인발행차금'·합계 = A 222: {o or '빈칸'} → {n}" for *_, o, n in ed)
    return len(ed)
