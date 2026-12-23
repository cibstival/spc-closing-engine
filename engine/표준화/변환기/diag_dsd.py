
""
import sys, os
from collections import defaultdict, Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gen_dsd as G
import cmp_dsd as C

def diag(a, b, per_table=False):
    _, x = G.load_dsd(a)
    _, y = G.load_dsd(b)
    ta, tb = list(x.iter("TABLE")), list(y.iter("TABLE"))
    pairs = C.match(ta, tb)
    mb = {j: i for i, j in pairs}
    tot, per = Counter(), {}
    hu = C.human(tb)
    for j, t in enumerate(tb):
        if j in hu:
            continue
        rb = C.rows(t)
        cnt = Counter()
        if j not in mb:
            cnt["표없음"] = sum(1 for r in rb for v in r[1:] if G.parse_num(v) is not None)
        else:
            ra = C.rows(ta[mb[j]])
            la = defaultdict(list)
            for r in ra:
                la[C.key(r)].append(r)
            seen = defaultdict(int)
            for ri, r in enumerate(rb):
                k = C.key(r)
                n = seen[k]
                seen[k] += 1
                o = la[k][n] if n < len(la[k]) else None
                for c, v in enumerate(r):
                    if c == 0 or G.parse_num(v) is None:
                        continue
                    if o is None:
                        p = ra[ri] if ri < len(ra) else None
                        w = p[c] if p and c < len(p) else None
                        cnt["이름만" if w is not None and G.parse_num(w) == G.parse_num(v) else "줄없음"] += 1
                        continue
                    w = o[c] if c < len(o) else None
                    if w is None or not str(w).strip() or G.parse_num(w) is None:
                        cnt["빈칸"] += 1
                    elif G.parse_num(w) == G.parse_num(v):
                        cnt["맞음"] += 1
                    else:
                        cnt["값다름"] += 1
        if cnt:
            per[j] = (cnt, (rb[0][:3] if rb else []))
        tot += cnt
    T = sum(tot.values())
    print(f"정답 숫자 {T}칸: " + ", ".join(f"{k} {tot[k]}({tot[k] / max(T, 1):.0%})"
                                         for k in ("맞음", "값다름", "빈칸", "줄없음", "이름만", "표없음") if tot[k]))
    if per_table:
        bad = sorted(((sum(v for k, v in c.items() if k != "맞음"), j, c, h) for j, (c, h) in per.items()), reverse=True)
        for n, j, c, h in bad[:20]:
            if n:
                print(f"  정답 표{j} 틀림 {n}: " + ", ".join(f"{k} {v}" for k, v in c.items() if k != "맞음") + f"  {h}")
    return tot

if __name__ == "__main__":
    diag(sys.argv[1], sys.argv[2], "--tables" in sys.argv)
