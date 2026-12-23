
""
import os, sys
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "표준화", "변환기"))
import cmp_dsd as C

G = C.G

def cells(gen, ans):
    ""
    _, x = G.load_dsd(gen); _, y = G.load_dsd(ans)
    ta, tb = list(x.iter('TABLE')), list(y.iter('TABLE'))
    pairs = dict((j, i) for i, j in C.match(ta, tb))
    hu = C.human(tb)
    out = {}
    for j, t in enumerate(tb):
        if j in hu:
            continue
        rb = C.rows(t)
        ra = C.rows(ta[pairs[j]]) if j in pairs else []
        la = defaultdict(list)
        for r in ra:
            la[C.key(r)].append(r)
        seen = defaultdict(int)
        for r in rb:
            k = C.key(r); n = seen[k]; seen[k] += 1
            o = la[k][n] if n < len(la[k]) else None
            for c, v in enumerate(r):
                if c == 0 or G.parse_num(v) is None:
                    continue
                w = o[c] if o and c < len(o) else None
                ok = w is not None and G.parse_num(w) == G.parse_num(v)
                out[(j, k, n, c)] = (ok, w, v, j, r[0], c)
    return out

def main(a, b, ans, limit=40):
    pa, pb = cells(a, ans), cells(b, ans)
    lost = [pb[k] for k in pb if k in pa and pa[k][0] and not pb[k][0]]
    won = [pb[k] for k in pb if k in pa and not pa[k][0] and pb[k][0]]
    print(f"맞음→틀림 {len(lost)}칸, 틀림→맞음 {len(won)}칸")
    for title, L, src in (("맞음→틀림", lost, pa), ("틀림→맞음", won, pa)):
        for ok, w, v, j, name, c in L[:limit]:
            prev = next((p[1] for k, p in src.items() if k[0] == j and p[4] == name and p[5] == c), None)
            print(f"  [{title}] 정답 표{j} 줄 '{str(name)[:20]}' {c}열: 정답 {v} / 직전 생성 {prev} / 이번 생성 {w}")

if __name__ == "__main__":
    main(*sys.argv[1:4])
