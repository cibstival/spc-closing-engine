
""
ROUND = "사채할인발행차금 상각 반올림"
WHT = "예금이자 원천징수 처리 방식(총액·순액)"
PLUG = (604, 122, 139, 603, 211)

def classify(P, C):
    ""
    d = {c: (C.get(c) or 0) - (P.get(c) or 0) for c in set(P) | set(C)}
    d = {c: v for c, v in d.items() if abs(v) >= 1}
    why = {}
    if 222 in d and 601 in d and abs(d[222] + d[601]) <= 1 and abs(d[222]) <= 1000:
        why[222] = why[601] = ROUND
    tax = d.get(112, 0) + d.get(134, 0)
    if 701 in d and tax and abs(d[701] - tax) <= 1:
        for c in (701, 112, 134):
            if c in d:
                why[c] = WHT
        for c in PLUG:
            if c in d and c not in why and abs(abs(d[c]) - abs(tax)) <= 1000:
                why[c] = WHT + " → 순이익 0 처리"
    real = [(c, P.get(c) or 0, C.get(c) or 0) for c in sorted(d) if c not in why]
    expl = [(c, P.get(c) or 0, C.get(c) or 0, why[c]) for c in sorted(d) if c in why]
    return real, expl

def from_files(author_a, gen_a):
    import gen_A
    P = {c: v.get("기말잔액") or 0 for c, v in gen_A.read_A(author_a)["tb"].items()}
    C = {c: v.get("기말잔액") or 0 for c, v in gen_A.read_A(gen_a)["tb"].items()}
    return P, C, classify(P, C)

if __name__ == "__main__":
    import sys
    P, C, (real, expl) = from_files(sys.argv[1], sys.argv[2])
    n = len([c for c in set(P) | set(C) if (P.get(c) or C.get(c))])
    print(f"계정 {n}개: 일치 {n - len(real)}(설명된 차이 {len(expl)} 포함), 실제 차이 {len(real)}")
    for c, a, b, w in expl:
        print(f"  [설명] {c}: 작성자 {a:,.0f} 생성 {b:,.0f} ({b - a:+,.0f}) - {w}")
    for c, a, b in real:
        print(f"  [차이] {c}: 작성자 {a:,.0f} 생성 {b:,.0f} ({b - a:+,.0f})")
