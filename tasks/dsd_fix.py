
""
import os, re
from decimal import Decimal

from api import a_dict, llm
from api.budget import BudgetExceeded

SYSTEM = """당신은 대한민국 공인회계사로, 유동화전문회사(SPC)·펀드·리츠의 감사·검토보고서(DART DSD) 숫자 칸을 검토한다.
자동 생성기가 아래 표의 일부 칸을 채우지 못했거나 확인이 필요하다고 표시했다. 각 칸에 들어갈 값을 'A 자료 사전'(이번 결산 정산표 조서에서 뽑은 값 목록)의 번호로 지정하라.

규칙:
1. 숫자를 직접 쓰지 않는다. 반드시 사전 번호(여러 개면 그 합)와 부호(+1 또는 -1)로만 지정한다. 표의 괄호 숫자 (1,234)는 음수 표시다.
2. 같은 행에 전기 칸 값이 있으면, 고른 번호들의 '전기' 값 합(표 단위로 환산)이 그 전기 칸 값과 같아야 한다. 맞는 번호 조합이 없으면 고르지 말고 '보류'에 적는다.
3. 표 단위가 천원이면 사전의 원 단위 값을 1,000으로 나눠 반올림한 값이 들어간다(코드가 환산).
4. 근거가 없으면 추측하지 말고 '보류'에 이유(예: 주주명부·약정서 등 A 밖 자료 필요)를 쓴다. 사람이 입력해야 하는 칸이 있다는 것은 정상이다.
5. 이미 채워진 칸은 고치지 않는다(코드가 거절함). 틀려 보이면 '의심'에 적는다. 당기 열의 빈 칸·'-' 칸만 '수정' 대상이다.
6. 행·열 번호는 표 보기에 적힌 r, c 그대로 쓴다. 열(c)은 숫자 칸의 시작 열이다."""

SCHEMA = {
    "type": "object",
    "properties": {
        "수정": {"type": "array", "items": {"type": "object", "properties": {
            "행": {"type": "integer"}, "열": {"type": "integer"},
            "번호": {"type": "array", "items": {"type": "string"}},
            "부호": {"type": "integer", "enum": [1, -1]},
            "전기열": {"type": ["integer", "null"], "description": "같은 행의 전기 칸 시작 열(대조용). 없으면 null"},
            "설명": {"type": "string"}}, "required": ["행", "열", "번호", "부호", "전기열", "설명"]}},
        "보류": {"type": "array", "items": {"type": "object", "properties": {
            "행": {"type": "integer"}, "열": {"type": "integer"}, "이유": {"type": "string"}},
            "required": ["행", "열", "이유"]}},
        "의심": {"type": "array", "items": {"type": "object", "properties": {
            "행": {"type": "integer"}, "열": {"type": "integer"}, "이유": {"type": "string"}},
            "required": ["행", "열", "이유"]}},
    },
    "required": ["수정", "보류", "의심"],
}

ISSUE = re.compile(r"표\s*(\d+)\s*'([^']*)'")

def _render(G, tables, i, maxrows=80):
    t = tables[i]
    g = G.grid(t)
    unit = G.table_unit(tables, i)
    L = [f"[표{i}] 단위: {'천원' if unit == 1000 else '원'}"]
    for r, (tr, row) in enumerate(g[:maxrows]):
        parts = [f"c{a}:{G.text(cell)[:40]}" for cell, a, b in row]
        L.append(f"r{r}: " + " | ".join(parts))
    if len(g) > maxrows:
        L.append(f"... (행 {len(g)}개 중 {maxrows}개만)")
    return "\n".join(L), g, unit

def _empty_cur_rows(G, g):
    ""
    pc = G.period_columns(g)
    if not pc:
        return []
    (ca, cb), (pa, pb) = pc
    out = []
    for r, (tr, row) in enumerate(g):
        cur = [c for c, a, b in row if a >= ca and b <= cb]
        pre = [c for c, a, b in row if a >= pa and b <= pb]
        if pre and any(G.parse_num(G.text(c)) not in (None, Decimal(0)) for c in pre) \
                and cur and all(G.text(c) == "" for c in cur):
            out.append(r)
    return out

def targets(G, root, issues, limit=12):
    tables = list(root.iter("TABLE"))
    want = {}
    for s in issues:
        for m in ISSUE.finditer(s):
            i, lab = int(m.group(1)), m.group(2)
            if i < len(tables):
                ok = any(G.sim(lab, G.text(c)) > 0.7 for tr in tables[i].iter("TR") for c in G.cells(tr)[:2])
                if not ok:
                    for j, t in enumerate(tables):
                        if any(G.sim(lab, G.text(c)) > 0.9 for tr in t.iter("TR") for c in G.cells(tr)[:2]):
                            i = j
                            break
            want.setdefault(i, []).append(s.strip())
    for i, t in enumerate(tables):
        if len(want) >= limit:
            break
        if i not in want and _empty_cur_rows(G, G.grid(t)):
            want[i] = ["(엔진 표시 없음) 전기 칸엔 값이 있는데 당기 칸이 빈 행이 있음"]
    return tables, dict(list(want.items())[:limit])

def run(B, model, gen_dsd_path, a_path, issues, out_path, cache_dir, log=print):
    import gen_dsd as G
    entries, root = G.load_dsd(gen_dsd_path)
    items, adict_text, _ = a_dict.build(a_path)
    tables, want = targets(G, root, issues)
    rep = {"대상표": len(want), "수정": [], "보류": [], "의심": [], "거절": [], "상태": []}
    if not want:
        rep["상태"].append("보완할 표 없음")
        return rep
    prefix = llm.text_block("## A 자료 사전 (이번 결산 정산표 조서)\n" + adict_text, cache=True)
    for i, why in want.items():
        txt, g, unit = _render(G, tables, i)
        flagged_rows = set()
        for s in why:
            for m in ISSUE.finditer(s):
                for r, (tr, row) in enumerate(g):
                    if row and G.sim(m.group(2), G.text(row[0][0])) > 0.7:
                        flagged_rows.add(r)
        flagged_rows |= set(_empty_cur_rows(G, g))
        blocks = [prefix, llm.text_block("## 생성기 표시\n" + "\n".join(why) + "\n\n## 표 보기\n" + txt)]
        try:
            res, st = llm.ask(B, f"DSD보완 표{i}", model, SYSTEM, blocks, SCHEMA, max_tokens=2500,
                              cache_dir=cache_dir, note=f"표{i}")
        except BudgetExceeded as e:
            rep["상태"].append(f"표{i}: 예산 초과로 중단 - {e}")
            break
        except Exception as e:
            rep["상태"].append(f"표{i}: 호출 오류 {str(e)[:120]}")
            continue
        rep["상태"].append(f"표{i}: {st}")
        if not res:
            continue
        for x in res.get("수정", []):
            r, c = x["행"], x["열"]
            if r >= len(g):
                rep["거절"].append(f"표{i} r{r}: 없는 행")
                continue
            row = g[r][1]
            cell = next((cl for cl, a, b in row if a == c), None)
            if cell is None:
                rep["거절"].append(f"표{i} r{r} c{c}: 없는 칸")
                continue
            cur_txt = G.text(cell)
            pc = G.period_columns(g)
            if pc and not (pc[0][0] <= c <= pc[0][1]):
                rep["거절"].append(f"표{i} r{r} c{c}: 당기 열이 아님(전기·기타 열은 고치지 않음)")
                continue
            if cur_txt not in ("", "-"):
                rep["거절"].append(f"표{i} r{r} c{c}: 이미 값 '{cur_txt}'이 있음 - 덮어쓰지 않음(엔진 값 유지)")
                continue
            ids = [str(v) for v in x["번호"]]
            v = a_dict.value(items, ids, "cur", unit == 1000, x["부호"])
            if v is None:
                rep["거절"].append(f"표{i} r{r} c{c}: 사전에 없는 번호 {ids}")
                continue
            pcol = x.get("전기열")
            if pcol is None:
                pc = G.period_columns(g)
                if pc:
                    (ca, cb), (pa, pb) = pc
                    if ca <= c <= cb:
                        pcol = pa + (c - ca)
            if pcol == c:
                pcol = None
            pv_cell = next((cl for cl, a, b in row if a == pcol), None) if pcol is not None else None
            pv = G.parse_num(G.text(pv_cell)) if pv_cell is not None else None
            chk = "전기 칸 없음(신규 행) - 전기 대조 못 함"
            if pv not in (None, Decimal(0)):
                want_p = a_dict.value(items, ids, "prev", unit == 1000, x["부호"])
                tol = 1 if unit == 1000 else 0
                if abs(want_p - pv) > tol:
                    rep["보류"].append(f"표{i} r{r} c{c} '{G.text(row[0][0])[:20]}': 고른 번호 {ids} 전기 합 {want_p:,} ≠ 표 전기 {pv:,} - 넣지 않음")
                    continue
                chk = "전기 대조 일치"
            G.set_cell(cell, G.fmt_num(v))
            labels = "+".join(f"{items[k]['sheet']} r{items[k]['row']} {str(items[k]['label'])[:20]}" for k in ids)
            rep["수정"].append(f"표{i} r{r} '{G.text(row[0][0])[:20]}': '{cur_txt}' → {G.fmt_num(v)} (A {labels}, {chk}) - {x.get('설명', '')[:60]}")
        rep["보류"] += [f"표{i} r{y['행']} c{y['열']}: {y['이유']}" for y in res.get("보류", [])]
        rep["의심"] += [f"표{i} r{y['행']} c{y['열']}: {y['이유']}" for y in res.get("의심", [])]
    if rep["수정"]:
        G.save_dsd(entries, root, out_path)
        rep["파일"] = out_path
    return rep
