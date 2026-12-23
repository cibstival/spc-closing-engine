""
import sys, re, difflib
sys.path.insert(0, __import__("os").path.dirname(__import__("os").path.abspath(__file__)))
import gen_dsd as G
from collections import defaultdict
def rows(t): return [[G.text(c) for c in G.cells(tr)] for tr in t.iter('TR')]
ROM = str.maketrans({"Ⅰ": "I", "Ⅱ": "II", "Ⅲ": "III", "Ⅳ": "IV", "Ⅴ": "V", "Ⅵ": "VI", "Ⅶ": "VII", "Ⅷ": "VIII", "Ⅸ": "IX", "Ⅹ": "X"})
def key(r): return re.sub(r"\s|\(주석?[\d,\s]*\)|\(\*\d*\)|&cr;", "", r[0]).translate(ROM) if r else ""
def sig(t):
    rs = rows(t); return tuple(sorted({key(r) for r in rs if r and key(r)}))[:30]
def match_greedy(ta, tb):
    ""
    sa, sb = [sig(t) for t in ta], [sig(t) for t in tb]
    pairs, used = [], set()
    for i, s_ in enumerate(sa):
        best = (0, None)
        for j, u in enumerate(sb):
            if j in used: continue
            sc = 0.5 if not s_ and not u else len(set(s_) & set(u)) / max(1, len(set(s_) | set(u)))
            sc -= 0.01 * abs(j - i) / 10
            if sc > best[0]: best = (sc, j)
        if best[1] is not None and best[0] >= 0.3:
            used.add(best[1]); pairs.append((i, best[1]))
    return pairs
def match(ta, tb):
    import os as _os
    if _os.environ.get("CMP_GREEDY") == "1":
        return match_greedy(ta, tb)
    return match_global(ta, tb)
def match_global(ta, tb):
    ""
    sa, sb = [sig(t) for t in ta], [sig(t) for t in tb]
    import os as _o
    def _rank(ss):
        seen, out = {}, []
        for x in ss:
            out.append(seen.get(x, 0)); seen[x] = seen.get(x, 0) + 1
        return out
    ra, rb = _rank(sa), _rank(sb)
    tie = _o.environ.get("CMP_TIE_RANK", "1") != "0"
    cand = []
    for i, s_ in enumerate(sa):
        for j, u in enumerate(sb):
            if not s_ and not u: sc = 0.5
            else: sc = len(set(s_) & set(u)) / max(1, len(set(s_) | set(u)))
            sc -= 0.002 * abs(j - i)
            if sc >= 0.3:
                cand.append((round(sc, 9), -abs(j - i), -abs(ra[i] - rb[j]) if tie else 0, -j if tie else 0, i, j))
    cand.sort(reverse=True)
    ua, ub, pairs = set(), set(), []
    for sc, _, _r, _j, i, j in cand:
        if i in ua or j in ub: continue
        ua.add(i); ub.add(j); pairs.append((i, j))
    pairs = sorted(pairs)

    if _os_env("CMP_UNCROSS", "1") != "0":
        score = lambda i, j: len(set(sa[i]) & set(sb[j])) / max(1, len(set(sa[i]) | set(sb[j])))
        changed = True
        while changed:
            changed = False
            for x in range(len(pairs)):
                for y in range(x + 1, len(pairs)):
                    (i1, j1), (i2, j2) = pairs[x], pairs[y]
                    if j1 > j2 and abs(score(i1, j2) - score(i1, j1)) < 1e-9 and abs(score(i2, j1) - score(i2, j2)) < 1e-9:
                        pairs[x], pairs[y] = (i1, j2), (i2, j1)
                        changed = True
    return sorted(pairs)
def _os_env(k, d):
    import os as _os
    return _os.environ.get(k, d)
HUMAN = r"감사참여|투입시간|전반감사계획|현장감사"
def human(tb):
    ""
    for j, t in enumerate(tb):
        if re.search(HUMAN, G.text(t)):
            return set(range(j, len(tb)))
    return set()
def prior_keys(p):
    ""
    _, z = G.load_dsd(p)
    return {key(r) for t in z.iter('TABLE') for r in rows(t) if r and key(r)}
def cmp(a, b, show=True, prior=None):
    _, x = G.load_dsd(a); _, y = G.load_dsd(b)
    pk = prior_keys(prior) if prior else None
    FMT = 0
    ta, tb = list(x.iter('TABLE')), list(y.iter('TABLE'))
    T = S = 0; miss_tab = 0
    pairs = match(ta, tb); mb = {j for i, j in pairs}
    hu = human(tb); pairs = [(i, j) for i, j in pairs if j not in hu]
    for j, t in enumerate(tb):
        if j in hu: continue
        if j not in mb:
            n = sum(1 for r in rows(t) for v in r[1:] if G.parse_num(v) is not None)
            if n: miss_tab += 1; T += n
            if n and show: print(f'  정답 표{j}: 짝 없음 (숫자 {n}칸) {rows(t)[:2]}')
    for i, j in pairs:
        ra, rb = rows(ta[i]), rows(tb[j])
        la = defaultdict(list)
        for r in ra: la[key(r)].append(r)
        seen = defaultdict(int); bad = []
        kb = {key(r) for r in rb}
        for ri, r in enumerate(rb):
            k = key(r); n = seen[k]; seen[k] += 1
            o = la[k][n] if n < len(la[k]) else None
            if o is None and LOOSE and len(ra) == len(rb):
                o = ra[ri]
            for c, v in enumerate(r):
                if c == 0 or G.parse_num(v) is None: continue
                T += 1
                w = o[c] if o and c < len(o) else None
                if w is not None and G.parse_num(w) == G.parse_num(v): S += 1
                else:
                    bad.append((r[0][:14], c, w, v))
                    if pk is not None and o is None and any(key(q) in pk and key(q) not in kb and c < len(q) and G.parse_num(q[c]) == G.parse_num(v) for q in ra):
                        FMT += 1
        if bad and show: print(f'  표{i}↔정답{j} 틀림 {len(bad)}', bad[:5])
    if pk is not None:
        print(f'서식 변경(직전 날인본 이름 그대로, 정답만 다른 이름): {FMT}칸')
    print(f'정렬 대조: 정답 숫자 {S}/{T} ({S/max(T,1):.1%}), 짝 없는 정답 표 {miss_tab}개')
    return S, T
LOOSE = False
if __name__ == '__main__':
    LOOSE = "--loose" in sys.argv
    pr_ = sys.argv[sys.argv.index("--prior") + 1] if "--prior" in sys.argv else None
    cmp(sys.argv[1], sys.argv[2], show="-q" not in sys.argv, prior=pr_)
