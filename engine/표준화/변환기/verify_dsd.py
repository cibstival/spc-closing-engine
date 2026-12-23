
""
import re, sys, os
from decimal import Decimal
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gen_dsd as G

ROM = r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\."

def _rows(t):
    out = []
    for tr in t.iter("TR"):
        cs = G.cells(tr)
        if not cs:
            continue
        out.append([G.text(c) for c in cs])
    return out

def check(path):
    _, x = G.load_dsd(path)
    ts = list(x.iter("TABLE"))
    bad = []
    for i, t in enumerate(ts):
        R = _rows(t)
        if len(R) < 4:
            continue
        lab = lambda r: re.sub(r"\s|&cr;", "", r[0]) if r else ""
        nums = lambda r: [G.parse_num(v) for v in r[1:]]

        ta = next((r for r in R if lab(r) == "자산총계"), None)
        tl = next((r for r in R if re.fullmatch(r"부채와자본총계|부채및자본총계", lab(r))), None)
        if ta and tl:
            for c, (a, b) in enumerate(zip(nums(ta), nums(tl))):
                if a is not None and b is not None and abs(a - b) >= 1:
                    bad.append((i, "자산총계↔부채와자본총계", c + 1, a, b, "재무상태표 균형 안 맞음"))

        DERIVED = r"영업손익|순손익|순이익|순손실|차감전|현금흐름$|현금흐름\(|현금의증감|기초|기말|분배가능액|과세대상소득"
        for k, r in enumerate(R):
            if not re.match(ROM, r[0]) or re.search(DERIVED, lab(r)):
                continue
            v = nums(r)
            tot_cols = [c for c, x_ in enumerate(v) if x_ is not None]
            if not tot_cols:
                continue
            items, mids = [], []
            for r2 in R[k + 1:]:
                if re.match(ROM, r2[0]) or re.search(r"총\s*계|합\s*계", r2[0]):
                    break
                if re.match(r"^\s*\(\d+\)", r2[0]):
                    mids.append(nums(r2))
                if re.match(r"^\s*\d+\.", r2[0]):
                    items.append(nums(r2))
                elif items and r2[0].strip() and not re.match(r"^\s*[가-하]\.", r2[0]):
                    items.append(nums(r2))
            if mids and os.environ.get("SPC_VERIFY_MIDS", "1") != "0":
                items = mids
            if not items:
                continue
            for c in tot_cols:
                ic = c - 1
                if ic < 0:
                    continue
                vals = [it[ic] for it in items if ic < len(it) and it[ic] is not None]
                if len(vals) < 1 or all(abs(x_) < 1 for x_ in vals) and abs(v[c]) < 1:
                    continue
                import itertools
                ok = len(vals) <= 8 and any(abs(sum(sg * x_ for sg, x_ in zip(sgs, vals)) - v[c]) < 1
                                            for sgs in itertools.product((1, -1), repeat=len(vals)))
                s = sum(vals)
                if not ok and abs(s - v[c]) >= 1:
                    bad.append((i, re.sub(r"\s+", " ", r[0])[:30], c + 1, s, v[c], "구역 소계 ≠ 항목 합"))
        for k, r in enumerate(R):
            if not re.match(r"^\s*\d+\.", r[0]):
                continue
            v = nums(r)
            kids = []
            for r2 in R[k + 1:]:
                if not re.match(r"^\s*[가-하]\.", r2[0]):
                    break
                kids.append(nums(r2))
            if not kids:
                continue
            for c, tv in enumerate(v):
                if tv is None:
                    continue
                vals = [kd[c] for kd in kids if c < len(kd) and kd[c] is not None]
                if vals and abs(sum(vals) - tv) >= 1 and abs(sum(abs(x_) for x_ in vals) - abs(tv)) >= 1:
                    bad.append((i, re.sub(r"\s+", " ", r[0])[:30], c + 1, sum(vals), tv, "소계 ≠ 가·나 항목 합"))
    return bad

def check_prior(path, prior, annual=True):
    ""
    import cmp_dsd as C
    _, x = G.load_dsd(path)
    _, y = G.load_dsd(prior)
    ta, tb = list(x.iter("TABLE")), list(y.iter("TABLE"))
    bad = []
    for i, j in C.match(ta, tb):
        ga, gb = G.grid(ta[i]), G.grid(tb[j])
        if not ga or not gb:
            continue
        pa, pb = G.period_columns(ga), G.period_columns(gb)
        if not pa or not pb:
            continue
        head = " ".join(G.text(c) for tr, row in ga[:2] for c, a, b in row)
        if not annual and not re.search(r"기말|반기말|분기말", head):
            continue
        (ca, cb_), (qa, qb) = pa
        (ra, rb), _ = pb
        def vals(g, lo, hi):
            out = {}
            for tr, row in g[1:]:
                k = re.sub(r"\s|&cr;|\(주석[^)]*\)", "", G.row_label(row, 1))
                vs = [G.parse_num(G.text(c)) for c, a, b in row if lo <= a <= hi and G.parse_num(G.text(c)) is not None]
                if k and vs and k not in out:
                    out[k] = vs
            return out
        now_prev, old_cur = vals(ga, qa, qb), vals(gb, ra, rb)
        for k, v in now_prev.items():
            o = old_cur.get(k)
            if o and len(o) == len(v) and any(abs(p_ - q_) >= 1 for p_, q_ in zip(v, o)):
                bad.append((i, k[:30], 0, o[0], v[0], "전기 열 ≠ 직전 보고서 당기 열"))
    return bad

def check_notes(path):
    ""
    _, x = G.load_dsd(path)
    ts = list(x.iter("TABLE"))
    key = lambda s_: re.sub(r"^\s*(\d+|[가-하]|[ⅠⅡⅢⅣⅤⅥⅦⅧ]+)\.|\s|&cr;|\(주석[^)]*\)|\*\d*", "", s_)
    stmt, last, net = {}, None, {}
    for i, t in enumerate(ts):
        g = G.grid(t)
        if not g:
            continue
        head = " ".join(G.text(c) for tr, row in g[:1] for c, a, b in row)
        if not re.search(r"과\s*목", head) or G.table_unit(ts, i) != 1:
            if stmt:
                last = last or i
            continue
        if last:
            break
        pc = G.period_columns(g)
        if not pc:
            continue
        (ca, cb), _ = pc
        prevk = None
        for tr, row in g[1:]:
            k = key(G.row_label(row, 1))
            vs = [G.parse_num(G.text(c)) for c, a, b in row if ca <= a <= cb and G.parse_num(G.text(c)) is not None]
            if prevk and vs and re.search(r"할인발행차금|대손충당금|현재가치할인차금", k):
                net[prevk] = stmt[prevk] - abs(vs[0])
                continue
            if k and vs and k not in stmt and not re.search(r"총계|합계", k):
                stmt[k] = vs[0]
                prevk = k
            else:
                prevk = None
    bad = []
    if not stmt or last is None:
        return bad
    for i, t in enumerate(ts[last:], start=last):
        g = G.grid(t)
        pc = G.period_columns(g) if g else None
        if not pc:
            continue
        unit = G.table_unit(ts, i)
        (ca, cb), _ = pc
        for tr, row in g[1:]:
            k = key(G.row_label(row, 1))
            if k not in stmt or not stmt[k]:
                continue
            vs = [G.parse_num(G.text(c)) for c, a, b in row if ca <= a <= cb and G.parse_num(G.text(c)) is not None]
            if not vs:
                continue
            want = stmt[k] / unit
            alts = [want] + ([net[k] / unit] if k in net else [])
            if not any(abs(abs(v) - abs(w)) <= 1 for v in vs for w in alts):
                bad.append((i, k[:30], 0, want.quantize(Decimal(1)), vs[-1], "주석 값 ≠ 본표 같은 계정"))
    return bad

def check_review(path):
    ""
    _, x = G.load_dsd(path)
    ts = list(x.iter("TABLE"))
    full = " ".join(x.itertext())
    bad = []
    notes = {int(n) for n in re.findall(r"(?m)^\s*(\d{1,2})\.\s*[가-힣]", "\n".join(t.strip() for t in x.itertext()))}
    seq = "가나다라마바사아자차카타파하"
    for i, t in enumerate(ts):
        R = _rows(t)
        if len(R) < 2:
            continue
        unit = G.table_unit(ts, i)
        g = G.grid(t)
        pc = G.period_columns(g) if g else None
        prev_k = None
        for r in R:
            lab = re.sub(r"\s|&cr;", "", r[0])
            nums = [G.parse_num(v) for v in r[1:]]

            if re.search(r"미처분이익잉여금|이익잉여금", lab) and "결손" not in lab and any(v is not None and v < 0 for v in nums):
                bad.append((i, lab[:30], 0, "결손금 용어(미처리결손금·결손금(이익잉여금))", "음수인데 이익잉여금 용어", "R1 잉여금 용어"))
            if re.fullmatch(r"(Ⅰ\.|I\.)?미처리결손금", lab) and any(v is not None and v < 0 for v in nums):
                bad.append((i, lab[:30], 0, "이익 용어", "음수(이익)인데 결손금 용어", "R1 잉여금 용어"))

            for c, v in enumerate(r[1:]):
                if v.strip() in ("0", "0.0") :
                    bad.append((i, lab[:30], c + 1, "-", v, "R6 0은 '-'로"))
            if nums and all((v or 0) == 0 for v in nums) and any(v is not None for v in nums) and not re.search(r"합계|총계|계$", lab) \
                    and re.match(r"^((\d+|[가-하])\.)", lab):
                bad.append((i, lab[:30], 0, "줄 삭제", "두 기간 모두 0", "R6 0인 줄"))
            m = re.match(r"^([가-하])\.", lab)
            if m:
                k = seq.index(m.group(1)) if m.group(1) in seq else None
                if prev_k is not None and k is not None and k != prev_k + 1 and k != 0:
                    bad.append((i, lab[:30], 0, seq[prev_k + 1] + ".", m.group(1) + ".", "R6 가나다 순번"))
                prev_k = k
            elif re.match(r"^(\d+|[ⅠⅡⅢⅣⅤ]+)\.", lab):
                prev_k = None

            for n in re.findall(r"주석\s*([\d,\s]+)\)", r[0]):
                for k_ in re.findall(r"\d+", n):
                    if notes and int(k_) not in notes:
                        bad.append((i, lab[:30], 0, f"주석 {k_} 있음", "그 번호 주석 없음", "R4 주석 번호"))

        for tr in t.iter("TR"):
            cs = G.cells(tr)
            if not cs:
                continue
            nm = re.sub(r"\s|&cr;", "", G.text(cs[0]))[:30]
            for c, cel in enumerate(cs[1:], 1):
                raw = "".join(cel.itertext()).replace("&cr;", "")
                core = raw.strip(" \xa0\t")
                if not re.fullmatch(r"\(?-?[\d,]+(\.\d+)?\)?%?", core or "x"):
                    continue
                if raw != core and raw.strip():
                    bad.append((i, nm, c, repr(core), repr(raw), "R8 숫자 앞뒤 공백"))
                digits = re.sub(r"[(),\-%]", "", core)
                if "," not in core and "." not in core and len(digits) >= 4 and not re.fullmatch(r"(19|20)\d\d", digits):
                    bad.append((i, nm, c, f"{int(digits):,}", core, "R9 천 단위 쉼표 없음"))

        if pc:
            (ca, cb), (pa, pb) = pc
            same = tot = 0
            for tr, row in g[1:]:
                cv = [G.parse_num(G.text(c)) for c, a, b in row if ca <= a <= cb and G.parse_num(G.text(c))]
                pv = [G.parse_num(G.text(c)) for c, a, b in row if pa <= a <= pb and G.parse_num(G.text(c))]
                if cv and pv:
                    tot += 1
                    same += cv == pv
            if tot >= 3 and same == tot:
                bad.append((i, R[0][0][:30], 0, "당기 값 갱신", "모든 줄 당기 = 전기", "R5 미갱신 의심"))

        if unit == 1000:
            for k, r in enumerate(R):
                if not re.search(r"합\s*계|총\s*계", r[0]):
                    continue
                for c in range(1, len(r)):
                    tv = G.parse_num(r[c])
                    if tv is None:
                        continue
                    vals = [G.parse_num(r2[c]) for r2 in R[1:k] if c < len(r2) and G.parse_num(r2[c]) is not None and not re.search(r"합\s*계|소\s*계", r2[0])]
                    if len(vals) >= 2 and abs(sum(vals) - tv) == 1:
                        bad.append((i, r[0][:30], c, sum(vals), tv, "R2 천원 합계 끝전 1"))

    noisy = {"R4 주석 번호", "R6 0인 줄"} if os.environ.get("SPC_REVIEW_ALL") != "1" else set()
    bad = [b for b in bad if b[5] not in noisy and not re.search(r"감사참여|인원수", str(b[1]))]
    return bad

if __name__ == "__main__":
    b = check(sys.argv[1]) + check_notes(sys.argv[1]) + check_review(sys.argv[1]) + (check_prior(sys.argv[1], sys.argv[2]) if len(sys.argv) > 2 else [])
    print(f"검산 걸림 {len(b)}곳")
    for x in b[:30]:
        print("  표%d %s 열%d: 기대 %s / 실제 %s (%s)" % x)

def check_missing(path, prior_path):
    ""
    import gen_dsd as G, cmp_dsd
    _, pr = G.load_dsd(prior_path)
    _, cu = G.load_dsd(path)
    tp, tc = list(pr.iter("TABLE")), list(cu.iter("TABLE"))
    pairs = dict((j, i) for i, j in cmp_dsd.match(tc, tp))
    hu = cmp_dsd.human(tp)
    K = lambda r: re.sub(r"^([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVX]+|\d+|[가-하])\.", "", cmp_dsd.key(r))
    out = []
    if os.environ.get("SPC_MISS_ROWKEY", "1") != "0":
        used_c = set(pairs.values())
        K2 = lambda r: re.sub(r"\d{4}\.\d{2}\.\d{2}|\"[^\"]*\"|&quot;.*|[ⅠⅡⅢⅣⅤⅥIVX]+\.", "", K(r))
        for j, t in enumerate(tp):
            if j in pairs or j in hu:
                continue
            kp = {K2(r) for r in cmp_dsd.rows(t) if r and K2(r)}
            if len(kp) < 3:
                continue
            best = max(((len(kp & {K2(r) for r in cmp_dsd.rows(tc[i]) if r and K2(r)}) / len(kp), i) for i in range(len(tc)) if i not in used_c),
                       default=(0, None))
            if best[0] >= 0.6:
                pairs[j] = best[1]
                used_c.add(best[1])
    for j, t in enumerate(tp):
        if j in hu:
            continue
        rs = cmp_dsd.rows(t)
        if not any(G.parse_num(v) not in (None, 0) for r in rs for v in r[1:]):
            continue
        if j not in pairs:
            out.append(("표 빠짐", f"직전 표{j} '{' / '.join(rs[0][:3])}'"[:120]))
            continue
        have = {K(r) for r in cmp_dsd.rows(tc[pairs[j]])}
        miss = [r[0].strip() for r in rs if r and K(r) and K(r) not in have and not re.search(r"\d{4}\.\d\d\.\d\d", r[0])
                and any(G.parse_num(v) not in (None, 0) for v in r[1:])]
        if miss:
            out.append(("줄 빠짐", f"표{pairs[j]}(직전 표{j}): {', '.join(m[:20] for m in miss[:6])}"[:160]))
    return out
