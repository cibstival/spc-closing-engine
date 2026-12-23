
""
from decimal import Decimal, ROUND_HALF_UP

def build(a_path):
    import gen_dsd
    P = gen_dsd.Pool(a_path)
    items, lines = {}, []
    n = 0
    for p in P.pairs:
        if not (p["cur"] or p["prev"]):
            continue
        n += 1
        k = f"a{n}"
        won = gen_dsd.is_won(p)
        items[k] = dict(p, id=k, won_unit=won)
        lab = " / ".join(p.get("parts") or []) or str(p["label"])
        lines.append(f"{k} | {p['sheet']} r{p['row']}{'.' + str(p['col']) if p.get('col') else ''} | {lab[:70]}"
                     f" | 전기 {p['prev']:,.0f} | 당기 {p['cur']:,.0f} | {'원' if won else '천원?'}"
                     + (" | 숨김행" if p.get("hidden") else ""))
    g = P.info
    head = [f"회사명: {g.get('회사명')}",
            f"당기 기수 {g.get('당기 기수')} ({g.get('당기초')} ~ {g.get('당기말')}), 전기 기수 {g.get('전기 기수')} ({g.get('전기초')} ~ {g.get('전기말')})",
            "열: 번호 | 시트 행 | 항목 | 전기 값 | 당기 값 | 단위(원 = 원 단위 값. '천원?' = 조서 주석의 천원 표일 수 있음)"]
    return items, "\n".join(head + lines), P

def to_unit(v, unit_is_thousand, item_is_won=True):
    ""
    v = Decimal(v)
    if unit_is_thousand and item_is_won:
        return (v / 1000).quantize(Decimal(1), rounding=ROUND_HALF_UP)
    return v.quantize(Decimal(1), rounding=ROUND_HALF_UP)

def value(items, ids, field, unit_is_thousand, sign=1):
    ""
    tot = Decimal(0)
    for i in ids:
        it = items.get(i)
        if not it:
            return None
        tot += Decimal(it[field])
    won_all = all(items[i]["won_unit"] for i in ids)
    return to_unit(tot, unit_is_thousand, won_all) * sign
