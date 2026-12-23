
""
import re, zipfile, os

WORDS = [(r"당\s*반\s*기\s*말", "당기말"), (r"전\s*반\s*기\s*말", "전기말"), (r"당\s*반\s*기\s*초", "당기초"), (r"당\s*반\s*기", "당기"), (r"전\s*반\s*기", "전기"),
         (r"(제\s*\d+\s*\(?[당전]?\)?\s*기)\s*반기말?", r"\1"), (r"보고기간종료일\s*현재\s*반기", "보고기간종료일 현재 "), (r"반기\s*말", "기말"), (r"반기\s*초", "기초"),
         (r"반기\s*재무제표", "재무제표"), (r"반기순(손익|이익|손실)", r"당기순\1"), (r"반기(?=(재무상태표|손익계산서|자본변동표|현금흐름표))", ""), (r"중간\s*(재무제표)", r"\1")]

def section(s):
    ""
    for m in re.finditer(r"<SECTION-2\b[^>]*>", s):
        e = s.find("</SECTION-2>", m.end())
        t = re.match(r"\s*<TITLE\b[^>]*>(.*?)</TITLE>", s[m.end():e], re.S)
        if t and re.sub(r"<[^>]+>|\s", "", t[1]).startswith("주석"):
            return m.end() + t.end(), e
    return None

def annualize(x):
    def f(m):
        t = m[0]
        for a, b in WORDS:
            t = re.sub(a, b, t)
        return t
    return re.sub(r">[^<]+<", f, x)

def make(audit_tpl, own_review, out):
    a = zipfile.ZipFile(audit_tpl)
    s = a.read("contents.xml").decode("utf8")
    o = zipfile.ZipFile(own_review).read("contents.xml").decode("utf8")
    p, q = section(s), section(o)
    if not p or not q or q[1] - q[0] < 5000:
        return None
    s = s[:p[0]] + annualize(o[q[0]:q[1]]) + s[p[1]:]
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for i in a.infolist():
            z.writestr(i, s.encode("utf8") if i.filename == "contents.xml" else a.read(i.filename))
    return out

_TB = re.compile(r"<TABLE\b.*?</TABLE>", re.S)
_TR = re.compile(r"<TR\b.*?</TR>", re.S)
_TD = re.compile(r"(<(TD|TH|TE|TU)\b[^>]*>)(.*?)(</\2>)", re.S)
_txt = lambda c: re.sub(r"\s+", " ", re.sub(r"<[^>]+>|&amp;cr;|&cr;", " ", c)).strip()
_money = lambda t: bool(re.fullmatch(r"\(?-?\d{1,3}(,\d{3})+\)?|-", t))

def _load(p):
    with zipfile.ZipFile(p) as z:
        return z.read("contents.xml").decode("utf8")

def _save(p, s):
    with zipfile.ZipFile(p) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(p + ".tmp", "w", zipfile.ZIP_DEFLATED) as z:
        for i, b in items:
            z.writestr(i, s.encode("utf8") if i.filename == "contents.xml" else b)
    os.replace(p + ".tmp", p)

def restore(out, tpl):
    ""
    s, t = _load(out), _load(tpl)
    p, q = section(s), section(t)
    if not p or not q:
        return 0
    A, B = s[p[0]:p[1]], t[q[0]:q[1]]
    ta, tb = list(_TB.finditer(A)), _TB.findall(B)
    sig = lambda x: tuple(_txt(c[2]) for r in _TR.findall(x)[:1] for c in _TD.findall(r))
    n, parts, last, j0 = 0, [], 0, 0
    for a in ta:
        g = [re.sub(r"○+", "", x) for x in sig(a[0])]
        j = next((j for j in range(j0, len(tb)) if len(sig(tb[j])) == len(g) and sum(1 for x, y in zip(g, sig(tb[j])) if x == y or (not x and y)) >= max(1, len(g) - 1)), None)
        parts.append(A[last:a.start()])
        last = a.end()
        if j is None:
            parts.append(a[0])
            continue
        j0 = j + 1
        rb = _TR.findall(tb[j])
        ra = _TR.findall(a[0])
        if len(ra) != len(rb):
            parts.append(a[0])
            continue
        x = a[0]
        sh = any("주식수" in y or "출자좌수" in y for y in sig(tb[j]))
        for k, (u, v) in enumerate(zip(ra, rb)):
            cu, cv = list(_TD.finditer(u)), list(_TD.finditer(v))
            if len(cu) != len(cv):
                continue
            nu, l2 = [], 0
            for c, d in zip(cu, cv):
                a_, b_ = _txt(c[3]), _txt(d[3])
                if b_ and (sh or not _money(b_)) and (not a_ or "○" in a_):
                    nu.append(u[l2:c.start()] + c[1] + d[3] + c[4])
                    n += 1
                else:
                    nu.append(u[l2:c.end()])
                l2 = c.end()
            nu.append(u[l2:])
            x = x.replace(u, "".join(nu), 1)
        parts.append(x)
    parts.append(A[last:])
    if n:
        _save(out, s[:p[0]] + "".join(parts) + s[p[1]:])
    return n

def relabel(out, own_files):
    ""
    num = r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|[IVX]+|\d+|[가-하])\s*[.)]\s*"
    body = lambda x: re.sub(r"\s*\(\s*주석[^)]*\)\s*$", "", re.sub(num, "", x)).strip()
    key = lambda x: re.sub(r"[\s의,·.]", "", body(x))
    own = {}
    for f in own_files:
        try:
            s = annualize(_load(f))
        except Exception:
            continue
        sec = section(s)
        for t in _TB.findall(s[:sec[0]] if sec else s):
            for r in _TR.findall(t):
                c = _TD.search(r)
                x = _txt(c[3]) if c else ""
                if x and len(key(x)) >= 3 and not re.search(r"\d{4}", x):
                    d = own.setdefault(key(x), {})
                    d[body(x)] = d.get(body(x), 0) + 1
    s = _load(out)
    sec = section(s)
    if not sec:
        return 0
    n = [0]

    def f(m):
        c = _TD.search(m[0])
        if not c:
            return m[0]
        x = _txt(c[3])
        d = own.get(key(x))
        if not d or body(x) in d or not body(x):
            return m[0]
        new = max(d, key=d.get)
        if new.count(" ") < body(x).count(" "):
            return m[0]
        if c[3].count(body(x)) != 1:
            return m[0]
        n[0] += 1
        return m[0][:c.start(3)] + c[3].replace(body(x), new) + m[0][c.end(3):]
    head = _TB.sub(lambda t: _TR.sub(f, t[0]), s[:sec[0]])
    if n[0]:
        _save(out, head + s[sec[0]:])
    return n[0]

def dedupe(out):
    ""
    s = _load(out)
    sec = section(s)
    if not sec:
        return 0
    n = [0]

    def f(m):
        c = list(_TD.finditer(m[0]))
        if len(c) not in (3, 5) or not re.match(r"\s*\d+\s*\.", _txt(c[0][3])):
            return m[0]
        r = m[0]
        for i in reversed(range(1, len(c), 2)):
            a, b = _txt(c[i][3]), _txt(c[i + 1][3])
            if a and a == b and _money(a) and a != "-" and c[i + 1][3].count(b) == 1:
                r = r[:c[i + 1].start(3)] + c[i + 1][3].replace(b, "") + r[c[i + 1].end(3):]
                n[0] += 1
        return r
    head = _TB.sub(lambda t: _TR.sub(f, t[0]), s[:sec[0]])
    if n[0]:
        _save(out, head + s[sec[0]:])
    return n[0]
