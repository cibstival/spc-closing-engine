
""
import sys, os, itertools
from collections import defaultdict
from decimal import Decimal
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gen_dsd as G
import cmp_dsd as C
import a_diff

def deltas(author_a, gen_a):
    P, Cc, (real, expl) = a_diff.from_files(author_a, gen_a)
    ds = sorted({abs(b - a) for c, a, b, w in expl if abs(b - a) >= 1})
    sums = set()
    for n in range(1, min(4, len(ds)) + 1):
        for comb in itertools.combinations(ds, n):
            sums.add(sum(comb))
        for comb in itertools.combinations(ds, n):
            if n == 2:
                sums.add(abs(comb[0] - comb[1]))
    return sums

def run(gen, ans, author_a, gen_a):
    allowed = deltas(author_a, gen_a)
    _, x = G.load_dsd(gen)
    _, y = G.load_dsd(ans)
    ta, tb = list(x.iter("TABLE")), list(y.iter("TABLE"))
    mb = {j: i for i, j in C.match(ta, tb)}
    tot = ok = expl = 0
    hu = C.human(tb)
    for j, t in enumerate(tb):
        if j in hu:
            continue
        unit = G.table_unit(tb, j)
        rb = C.rows(t)
        if j not in mb:
            tot += sum(1 for r in rb for v in r[1:] if G.parse_num(v) is not None)
            continue
        ra = C.rows(ta[mb[j]])
        la = defaultdict(list)
        for r in ra:
            la[C.key(r)].append(r)
        seen = defaultdict(int)
        for r in rb:
            k = C.key(r)
            o = la[k][seen[k]] if seen[k] < len(la[k]) else None
            seen[k] += 1
            for c, v in enumerate(r):
                if c == 0 or G.parse_num(v) is None:
                    continue
                tot += 1
                w = o[c] if o and c < len(o) else None
                pw = G.parse_num(w) if w else None
                if pw is not None and pw == G.parse_num(v):
                    ok += 1
                elif pw is not None:
                    d = abs(pw - G.parse_num(v))
                    if any(abs(d - Decimal(a) / unit) <= 1 for a in allowed):
                        expl += 1
    print(f"정답 숫자 {tot}칸: 일치 {ok + expl} ({(ok + expl) / max(tot, 1):.1%}) - 그중 설명된 차이로 일치 {expl}칸(사할차 반올림·예금이자 원천징수)")
    return tot, ok, expl

if __name__ == "__main__":
    run(*sys.argv[1:5])
