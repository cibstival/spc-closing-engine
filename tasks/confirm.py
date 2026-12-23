
""
import os, re

from api import evidence, llm
from api.budget import BudgetExceeded

SKIP_ITEM = re.compile(r"셋팅 확인 후|_확인완료|반기 줄 이름|^\[검산\]")
SKIP_FILE = re.compile(r"\.(dsd|bak|zip|7z|eml|msg|lnk|tmp)$|^~\$", re.I)

SYS1 = """당신은 대한민국 공인회계사다. SPC·펀드·리츠 결산 자동 생성기가 남긴 '사람이 확인할 것' 목록과, 이번 결산에 받은 증빙 파일 목록이 있다.
각 항목이 증빙 파일을 읽으면 답할 수 있는 것인지 판단하고, 읽을 파일을 고른다(항목당 최대 2개, 전체 최대 8개, 파일 번호로).
파일 이름에 항목의 핵심 단어(예: 파생상품·공정가액·평가·이자·수수료·차환·잔액)가 들어 있으면 그 파일을 먼저 고른다. 그림(png·jpg)·PDF도 읽을 수 있다.
증빙으로 답할 수 없는 것(주총일·경영 판단·작성자 관행 확인 등)은 '사람'으로 둔다. 추측으로 파일을 많이 고르지 않는다."""

SCH1 = {"type": "object", "properties": {"항목": {"type": "array", "items": {"type": "object", "properties": {
    "번호": {"type": "integer"}, "판단": {"type": "string", "enum": ["증빙", "사람"]},
    "파일": {"type": "array", "items": {"type": "integer"}}, "이유": {"type": "string"}},
    "required": ["번호", "판단", "파일", "이유"]}}}, "required": ["항목"]}

SYS2 = """당신은 대한민국 공인회계사다. 결산 자동 생성기가 남긴 확인 항목을, 첨부한 증빙만 근거로 답한다.
규칙:
1. 증빙에 적힌 것만 쓴다. 증빙에 없으면 '답 없음'으로 두고 무엇이 더 필요한지 쓴다. 계산·추정이 들어가면 그 과정을 '설명'에 적고 확신을 '낮음'으로.
2. 값은 증빙에 적힌 그대로(숫자는 원 단위, 쉼표 포함 가능). 인용에는 증빙에서 그 값이 나온 줄의 글자를 그대로 옮긴다(30자 안팎).
3. 근거 위치: 엑셀은 시트명·행(r번호), PDF·그림은 쪽·위치를 적는다.
4. 설명은 항목마다 두 문장 이내로 짧게.
5. 회계처리 의견이 필요하면 일반기업회계기준·법인세법 근거를 짧게 적되, 최종 판단은 사람이 한다고 본다."""

SCH2 = {"type": "object", "properties": {"답": {"type": "array", "items": {"type": "object", "properties": {
    "번호": {"type": "integer"}, "결론": {"type": "string", "enum": ["답 있음", "답 없음"]},
    "값": {"type": ["string", "null"]}, "근거파일": {"type": ["string", "null"]}, "근거위치": {"type": ["string", "null"]},
    "인용": {"type": ["string", "null"]}, "설명": {"type": "string"}, "확신": {"type": "string", "enum": ["높음", "보통", "낮음"]}},
    "required": ["번호", "결론", "값", "근거파일", "근거위치", "인용", "설명", "확신"]}}}, "required": ["답"]}

def run(B, models, items, files, cache_dir, extra_context="", log=print):
    rep = {"답": [], "사람": [], "상태": []}
    items = [x for x in items if not SKIP_ITEM.search(x)]
    files = [f for f in dict.fromkeys(files) if os.path.isfile(f) and not SKIP_FILE.search(os.path.basename(f))]
    if not items:
        rep["상태"].append("확인 항목 없음")
        return rep
    if not files:
        rep["상태"].append("이번 결산 증빙 파일 없음 - 판독 생략")
        rep["사람"] = items
        return rep
    flist = "\n".join(f"f{k}: {os.path.basename(f)} ({os.path.getsize(f) // 1024:,}KB)" for k, f in enumerate(files))
    ilist = "\n".join(f"{k}. {x}" for k, x in enumerate(items))
    try:
        r1, st = llm.ask(B, "확인판독-고르기", models["판단"], SYS1,
                         [llm.text_block(f"## 확인 항목\n{ilist}\n\n## 증빙 파일\n{flist}\n\n{extra_context}"[:20000])],
                         SCH1, max_tokens=1500, cache_dir=cache_dir)
    except BudgetExceeded as e:
        rep["상태"].append(str(e))
        return rep
    rep["상태"].append(f"고르기: {st}")
    if not r1:
        return rep
    pick, ask_items = [], []
    for x in r1.get("항목", []):
        n = x["번호"]
        if not (0 <= n < len(items)):
            continue
        if x["판단"] == "증빙" and x["파일"]:
            ask_items.append(n)
            pick += [i for i in x["파일"] if 0 <= i < len(files)]
        else:
            rep["사람"].append(f"{items[n]} - {x['이유']}")
    pick = list(dict.fromkeys(pick))[:8]
    if not ask_items:
        return rep
    blocks, texts = [], {}
    for i in pick:
        bl, t = evidence.blocks_for(files[i], f"f{i}")
        blocks += bl
        texts[os.path.basename(files[i])] = t
    blocks.append(llm.text_block("## 답할 확인 항목\n" + "\n".join(f"{n}. {items[n]}" for n in ask_items)
                                 + (f"\n\n## 참고(엔진 결과)\n{extra_context[:6000]}" if extra_context else "")))
    try:
        r2, st = llm.ask(B, "확인판독-읽기", models["판독"], SYS2, blocks, SCH2, max_tokens=6000, cache_dir=cache_dir)
    except BudgetExceeded as e:
        rep["상태"].append(str(e))
        rep["사람"] += [items[n] for n in ask_items]
        return rep
    rep["상태"].append(f"읽기: {st}")
    if not r2:
        return rep
    for a in r2.get("답", []):
        n = a["번호"]
        if not (0 <= n < len(items)):
            continue
        src = a.get("근거파일") or ""
        m = re.search(r"\bf(\d+)\b", src)
        if m and int(m.group(1)) < len(files):
            src = os.path.basename(files[int(m.group(1))])
        key = next((k for k in texts if k == src or (src and (src in k or k in src))), None)
        t = texts[key] if key else ""
        ok = evidence.quote_found(a.get("인용") or a.get("값"), t) if t is not None else None
        tag = {True: "코드 대조 일치(인용이 파일에 있음)", False: "⚠ 코드 대조 불일치(인용을 파일에서 못 찾음 - 믿지 말 것)",
               None: "그림·스캔 판독 - 사람 대조 필요"}[ok] if a["결론"] == "답 있음" else ""
        rep["답"].append({"항목": items[n], **a, "대조": tag})
    return rep
