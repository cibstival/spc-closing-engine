
""
import datetime as dt, glob, hashlib, json, os, re

from api import evidence, llm
from api.budget import BudgetExceeded

NAME = re.compile(r"약정|계약|인수|위탁|신탁|사채|대출|수수료|업무|자산관리|확약|스왑|IRS", re.I)
SKIP = re.compile(r"등기|정관|사업자|인감|주민|신분|명부|이사회|주총|의사록", re.I)
PRIO = [r"인수계약|사채", r"대출약정|여신|대출", r"자산관리", r"업무위탁|업무수탁", r"수수료", r"확약|스왑"]

SYSTEM = """당신은 대한민국 공인회계사다. 유동화전문회사(SPC) 등의 계약서 OCR 글자를 읽고 결산(이자·수수료 발생주의 안분, 사채할인발행차금 상각)에 필요한 조건만 뽑는다.
규칙:
1. 계약서에 적힌 것만. 없으면 그 칸은 null. OCR 오탈자가 있어도 뜻이 분명하면 바로잡아 값에 쓰되, 인용은 OCR 글자 그대로 옮긴다(20~60자).
2. 이율은 소수(연 4.5% → 0.045), 금액은 원 단위 정수, 날짜는 YYYY-MM-DD.
3. 지급주기는 개월 수(분기 3, 반기 6, 매월 1, 연 12, 일시 0). 선취/후취: 기간 시작 때 내면 선취, 끝나고 내면 후취.
4. 계약서가 결산 조건과 무관하면(담보·서약서 등) 종류를 '기타'로 두고 조건은 비운다."""

SCHEMA = {"type": "object", "properties": {
    "종류": {"type": "string", "enum": ["사채인수", "대출약정", "수수료", "파생상품", "기타"]},
    "당사자": {"type": ["string", "null"]},
    "사채": {"type": "array", "items": {"type": "object", "properties": {
        "회차": {"type": ["string", "null"]}, "발행금액": {"type": ["integer", "null"]}, "발행일": {"type": ["string", "null"]},
        "만기일": {"type": ["string", "null"]}, "표면이율": {"type": ["number", "null"]}, "이자주기_개월": {"type": ["integer", "null"]},
        "첫이자지급일": {"type": ["string", "null"]}, "조항": {"type": ["string", "null"]}, "인용": {"type": "string"}},
        "required": ["회차", "발행금액", "발행일", "만기일", "표면이율", "이자주기_개월", "첫이자지급일", "조항", "인용"]}},
    "대출": {"type": "array", "items": {"type": "object", "properties": {
        "차주": {"type": ["string", "null"]}, "대출금액": {"type": ["integer", "null"]}, "이율": {"type": ["number", "null"]},
        "실행일": {"type": ["string", "null"]}, "만기일": {"type": ["string", "null"]}, "이자주기_개월": {"type": ["integer", "null"]},
        "선후취": {"type": ["string", "null"], "enum": ["선취", "후취", None]}, "조항": {"type": ["string", "null"]}, "인용": {"type": "string"}},
        "required": ["차주", "대출금액", "이율", "실행일", "만기일", "이자주기_개월", "선후취", "조항", "인용"]}},
    "수수료": {"type": "array", "items": {"type": "object", "properties": {
        "항목": {"type": "string"}, "금액": {"type": ["integer", "null"]}, "요율": {"type": ["number", "null"]},
        "요율기준": {"type": ["string", "null"]}, "주기_개월": {"type": ["integer", "null"]},
        "선후취": {"type": ["string", "null"], "enum": ["선취", "후취", None]}, "부가세": {"type": ["string", "null"]},
        "조항": {"type": ["string", "null"]}, "인용": {"type": "string"}},
        "required": ["항목", "금액", "요율", "요율기준", "주기_개월", "선후취", "부가세", "조항", "인용"]}},
}, "required": ["종류", "당사자", "사채", "대출", "수수료"]}

def contract_pdfs(perm_dir, limit=None):
    fs = [f for f in glob.glob(os.path.join(glob.escape(perm_dir), "**", "*.pdf"), recursive=True)
          if NAME.search(os.path.basename(f)) and not SKIP.search(os.path.basename(f))]
    rank = lambda f: next((k for k, p in enumerate(PRIO) if re.search(p, os.path.basename(f))), len(PRIO))
    fs.sort(key=lambda f: (rank(f), os.path.basename(f)))
    return fs[:limit] if limit else fs

def _fhash(f):
    st = os.stat(f)
    return hashlib.sha1(f"{os.path.basename(f)}|{st.st_size}|{int(st.st_mtime)}".encode()).hexdigest()[:16]

def read_all(B, model, spc_dir, store_path, cache_dir, max_docs=8, max_chars=30000, log=print):
    import inputs, contract_parse
    perm = inputs.permanent(spc_dir)[0]
    store = json.load(open(store_path, encoding="utf-8")) if os.path.exists(store_path) else {}
    rep = {"상태": [], "새로 읽음": 0}
    if not perm:
        rep["상태"].append("영구조서 폴더 없음")
        return store, rep
    for f in contract_pdfs(perm, max_docs):
        h = _fhash(f)
        if store.get(h):
            continue
        try:
            pages = contract_parse.text_of(f)
        except Exception as e:
            rep["상태"].append(f"{os.path.basename(f)[:40]}: OCR 실패 {str(e)[:60]}")
            continue
        txt = "\f".join(pages)
        if len(re.sub(r"\s", "", txt)) < 200:
            rep["상태"].append(f"{os.path.basename(f)[:40]}: 글자 없음(OCR 결과 비어 있음)")
            continue
        body = "\n".join(f"[{k + 1}쪽]\n{p}" for k, p in enumerate(pages))[:max_chars]
        try:
            res, st = llm.ask(B, "약정서", model, SYSTEM,
                              [llm.text_block(f"## 계약서 파일: {os.path.basename(f)}\n\n{body}")], SCHEMA,
                              max_tokens=3000, cache_dir=cache_dir, note=os.path.basename(f)[:30])
        except BudgetExceeded as e:
            rep["상태"].append(f"예산 초과로 남은 계약서는 다음 결산에 - {e}")
            break
        rep["상태"].append(f"{os.path.basename(f)[:40]}: {st}")
        if not res:
            continue
        kept, dropped = {}, 0
        for k in ("사채", "대출", "수수료"):
            kept[k] = []
            for x in res.get(k, []):
                if evidence.quote_found(x.get("인용"), txt):
                    kept[k].append(x)
                else:
                    dropped += 1
        store[h] = {"파일": os.path.relpath(f, spc_dir), "종류": res.get("종류"), "당사자": res.get("당사자"),
                    **kept, "인용불일치로_버림": dropped, "읽은때": f"{dt.date.today()}"}
        rep["새로 읽음"] += 1
        os.makedirs(os.path.dirname(store_path), exist_ok=True)
        json.dump(store, open(store_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return store, rep

def _d(s):
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except Exception:
        return None

def compare(store, b_path):
    ""
    import contract_check, contract_fee
    out = []
    trs, assets = contract_check.b_terms(b_path)
    bonds = [dict(x, 파일=v["파일"]) for v in store.values() for x in v.get("사채", [])]
    loans = [dict(x, 파일=v["파일"]) for v in store.values() for x in v.get("대출", [])]
    fees = [dict(x, 파일=v["파일"]) for v in store.values() for x in v.get("수수료", [])]
    for t in trs:
        hit = [c for c in bonds if c.get("발행금액") and abs(c["발행금액"] - (t["발행금액"] or 0)) < 1]
        if len(hit) != 1:
            continue
        c = hit[0]
        src = f"{c['파일'][-40:]} {c.get('조항') or ''} '{c['인용'][:40]}'"
        for k in ("발행일", "만기일", "첫이자지급일"):
            a, b = t.get(k), _d(c.get(k))
            if a and b and a != b:
                out.append(("사채", f"{t['이름']} {k}", a.isoformat(), b.isoformat(), src))
        if c.get("표면이율") and t.get("표면이율") is not None and abs(c["표면이율"] - t["표면이율"]) > 1e-6:
            out.append(("사채", f"{t['이름']} 표면이율", f"{t['표면이율']:.4%}", f"{c['표면이율']:.4%}", src))
        if c.get("이자주기_개월") and t.get("이자주기_개월") and int(c["이자주기_개월"]) != int(t["이자주기_개월"]):
            out.append(("사채", f"{t['이름']} 이자주기", f"{t['이자주기_개월']}개월", f"{c['이자주기_개월']}개월", src))
    for a in assets:
        hit = [L for L in loans if L.get("대출금액") and a.get("대출금액") and abs(L["대출금액"] - a["대출금액"]) < 1]
        if len(hit) != 1:
            continue
        L = hit[0]
        src = f"{L['파일'][-40:]} {L.get('조항') or ''} '{L['인용'][:40]}'"
        if L.get("이율") and a.get("이율") and abs(L["이율"] - a["이율"]) > 1e-6:
            out.append(("대출", f"{a['이름']} 이율", f"{a['이율']:.4%}", f"{L['이율']:.4%}", src))
        if _d(L.get("만기일")) and a.get("만기일") and _d(L["만기일"]) != a["만기일"]:
            out.append(("대출", f"{a['이름']} 만기일", a["만기일"].isoformat(), L["만기일"], src))
    try:
        bf = contract_fee.b_fees(b_path)
    except Exception:
        bf = []
    from difflib import SequenceMatcher
    for f in bf:
        if f["기준"] not in ("계약주기",):
            continue
        name = re.sub(r"\s|수수료|보수", "", str(f["항목"]))
        best = max(fees, key=lambda x: SequenceMatcher(None, name, re.sub(r"\s|수수료|보수", "", x["항목"])).ratio(), default=None)
        if not best or SequenceMatcher(None, name, re.sub(r"\s|수수료|보수", "", best["항목"])).ratio() < 0.6:
            continue
        src = f"{best['파일'][-40:]} {best.get('조항') or ''} '{best['인용'][:40]}'"
        if best.get("주기_개월") and f["주기"] and int(f["주기"]) != int(best["주기_개월"]):
            out.append(("수수료", f"{f['항목']} 지급주기", f"{int(f['주기'])}개월", f"{best['주기_개월']}개월", src))
        if best.get("선후취") and f["선후취"] and best["선후취"] != f["선후취"]:
            out.append(("수수료", f"{f['항목']} 선/후취", f["선후취"], best["선후취"], src))
        ca, ba = best.get("금액"), f.get("금액")
        if ca and isinstance(ba, (int, float)) and ba and not any(abs(ba - ca * k) <= 1 for k in (1, 1.1)):
            out.append(("수수료", f"{f['항목']} 금액", f"{ba:,.0f}", f"{ca:,.0f}", src))
    return out
