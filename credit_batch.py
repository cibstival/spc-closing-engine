
""
import base64, collections, datetime as dt, glob, hashlib, json, os, re, sys, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from api import budget, llm

OUT = os.path.join(HERE, "결과", "_크레딧")
STATE = os.path.join(OUT, "_배치.json")
SPC_ROOT = os.path.join(os.path.dirname(HERE), "spc 자동화", "SPC")
MODEL = "claude-opus-5-6"
KEY = re.compile(r"대출약정|여신|인수계약|자산관리위탁|업무위탁|업무수탁|사무수탁|자산보관|수수료약정|스왑|교환|신용공여|확약|보증|양수도|신탁계약|투자약정|자금보충|매입약정|규약", re.I)
BAD = re.compile(r"의사록|신청서|안내|공문|세금|조회서|인감|등기|신분증|사업자등록", re.I)

SYSTEM = """당신은 대한민국 공인회계사다. 유동화전문회사(SPC)·펀드·리츠의 계약서를 읽고, 매 결산에 다시 쓸 사실표를 만든다.
쓰임: 이자·수수료의 발생주의 계산, 사채할인발행차금 상각, 만기·이자율·약정한도 주석, 담보·보증·약정사항 주석, 특수관계자 파악.
규칙
1. 문서에 적힌 것만. 없으면 null. 짐작·보통의 관행으로 채우지 않는다. 읽기 어려운 글자는 '불확실'에 쪽 번호와 함께 적는다.
2. 금액은 원 단위 정수, 이율은 소수(연 4.5% → 0.045), 날짜는 YYYY-MM-DD. 변동금리는 기준금리 이름과 가산금리를 나눠 적는다.
3. 숫자·날짜마다 근거 쪽과 조항, 원문 인용(15~60자)을 단다.
4. 선취는 기간 시작에 냄, 후취는 기간 끝나고 냄. 일수 계산(365일·실제일수/366일, 첫날·마지막날 산입)이 적혀 있으면 그대로.
5. 변경계약이면 무엇이 언제부터 바뀌었는지 앞·뒤를 적는다.
6. 개인의 주민등록번호·주소·전화번호·계좌번호는 어떤 칸에도 적지 않는다. 개인 이름은 당사자가 개인일 때 '개인'으로만 적는다.
출력은 JSON 하나만. 다른 글은 쓰지 않는다."""

SHAPE = """{"종류": "대출약정|사채인수|자산관리위탁|업무위탁|사무수탁|자산보관|파생상품|보증·신용공여|양수도|신탁|규약|변경계약|기타",
 "계약일": "", "효력발생일": "", "변경계약": {"원계약일": "", "바뀐것": [{"항목": "", "전": "", "후": "", "적용일": "", "쪽": 0}]},
 "당사자": [{"역할": "", "이름": ""}],
 "차입": [{"구분": "트랜치·회차", "대주": "", "한도": 0, "금액": 0, "인출일": "", "만기일": "", "금리": {"꼴": "고정|변동", "이율": 0, "기준금리": "", "가산": 0, "재설정": ""},
   "이자지급": {"주기_개월": 0, "선후취": "선취|후취", "지급일": "", "일수": ""}, "상환": "", "연체이율": 0, "쪽": 0, "조항": "", "인용": ""}],
 "수수료": [{"이름": "", "받는곳": "", "금액": 0, "산식": "", "지급시기": "", "선후취": "", "부가세": "포함|별도|없음", "귀속기간": "", "쪽": 0, "조항": "", "인용": ""}],
 "보증담보": [{"종류": "", "제공자": "", "받는자": "", "한도": 0, "내용": "", "쪽": 0, "인용": ""}],
 "파생": [{"상대방": "", "명목금액": 0, "시작": "", "종료": "", "줌": "", "받음": "", "쪽": 0, "인용": ""}],
 "주석에쓸약정": [{"내용": "", "쪽": 0, "인용": ""}],
 "결산주의": ["이 계약 때문에 결산에서 틀리기 쉬운 점"],
 "불확실": [{"쪽": 0, "무엇": ""}]}"""

def load():
    try:
        return json.load(open(STATE, encoding="utf-8"))
    except Exception:
        return {"배치": [], "문서": {}}

def save(st):
    os.makedirs(OUT, exist_ok=True)
    t = STATE + ".tmp"
    json.dump(st, open(t, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    os.replace(t, STATE)

def left(st):
    ""
    cl = budget.credit_left()
    if cl is None:
        raise SystemExit("설정.json 크레딧_기준 없음 - 보내지 않음")
    if cl[2]:
        raise SystemExit("크레딧 만료일이 지남 - 보내지 않음")
    return cl[0] - sum(b["예상_usd"] for b in st["배치"] if b["상태"] == "진행")

def docs(st):
    ""
    seen, out = set(), []
    for d in sorted(glob.glob(os.path.join(glob.escape(SPC_ROOT), "*", "*"))):
        if not os.path.isdir(d):
            continue
        for dp, _, fs in os.walk(d):
            for b in fs:
                if not b.lower().endswith((".pdf", ".docx")) or not KEY.search(b) or BAD.search(b) or b.startswith("~$"):
                    continue
                p = os.path.join(dp, b)
                try:
                    z = os.path.getsize(p)
                except OSError:
                    continue
                k = hashlib.md5(f"{b}|{z}".encode("utf-8")).hexdigest()[:16]
                old = st["문서"].get(k)
                again = old and old.get("상태") in ("JSON 아님", "errored", "expired") and old.get("다시", 0) < 1
                if k in seen or (old and not again) or z > 60_000_000 or z < 3000:
                    continue
                seen.add(k)
                out.append((k, os.path.basename(d), p, z))
    pr = lambda x: (0 if re.search(r"대출약정|인수계약|여신", x[2]) else 1 if re.search(r"위탁|수탁|보관|스왑|교환", x[2]) else 2, 0 if re.search(r"서명|날인|체결|최종|사본", x[2]) else 1)
    by = collections.defaultdict(list)
    for x in sorted(out, key=pr):
        by[x[1]].append(x)
    r = []
    while any(by.values()):
        for s in list(by):
            if by[s]:
                r.append(by[s].pop(0))
    return r

def content(p):
    ""
    if p.lower().endswith(".docx"):
        x = zipfile.ZipFile(p).read("word/document.xml").decode("utf8", "ignore")
        t = re.sub(r"<[^>]+>", "", re.sub(r"</w:p>", "\n", x))
        return ([[{"type": "text", "text": t[:400000]}]], max(1, len(t) // 1200)) if len(t) > 500 else ([], 0)
    import fitz
    d = fitz.open(p)
    if d.needs_pass:
        return [], 0
    parts, n = [], len(d)
    for a in range(0, n, 100):
        e = fitz.open()
        e.insert_pdf(d, from_page=a, to_page=min(n, a + 100) - 1)
        b = e.tobytes(garbage=4, deflate=True)
        if len(b) > 20_000_000:
            f = fitz.open()
            for q in e:
                m = q.get_pixmap(dpi=130, colorspace=fitz.csGRAY)
                g = f.new_page(width=q.rect.width, height=q.rect.height)
                g.insert_image(g.rect, stream=m.tobytes("jpeg", jpg_quality=60))
            b = f.tobytes(deflate=True)
        if len(b) > 22_000_000:
            continue
        parts.append([{"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": base64.b64encode(b).decode()}}])
    return parts, n

CHECK = """당신은 대한민국 공인회계사이고, 회계법인의 심리(품질관리) 담당이다. 이미 나간 감사·검토보고서(전자공시 DSD의 글과 표)를 직전 감사보고서, 이번 결산 조서와 대조해 **틀린 곳**을 찾는다.
볼 것
1. 재무상태표·손익계산서·자본변동표·현금흐름표·결손금처리계산서의 합계와 서로 이어지는 금액.
2. 주석 표의 합계, 주석 금액 ↔ 재무제표, 주석끼리(차입금 명세 ↔ 만기표 ↔ 이자율 ↔ 특수관계자).
3. 전기(말) 열 ↔ 직전 감사보고서의 당기(말) 열. 당기 칸에 전기 숫자가 남은 곳.
4. 보고서 ↔ 조서 값. 조서 안에서 발생주의 기간(시작일·종료일·일수), 이율, 만기, 상각액이 앞뒤가 안 맞는 곳.
5. 문장의 날짜·기수·회사 이름·이율·한도가 표나 재무제표와 다른 곳, 직전 보고서 글이 그대로 남아 틀린 곳.
규칙
- 직접 다시 계산해서 다를 때만 적는다. 계산식을 적는다. 천원 단위 끝전 1~2 차이, 띄어쓰기, 이름 표기 차이는 적지 않는다.
- 반기·분기 보고서의 손익 전기 열은 전년 같은 기간이라 직전 감사보고서와 다른 것이 정상이다.
- 자료가 잘렸거나 없어서 확인 못 한 것은 '못 본 것'에 적고 틀렸다고 하지 않는다.
- 개인 이름·주민등록번호·주소는 적지 않는다.
출력은 JSON 하나만: {"발견": [{"중요도": "재무제표 본문|주석 금액|문장", "위치": "표 번호와 줄·열 또는 문장", "적힌 값": "", "맞는 값": "", "계산과 근거": "", "확신": 0.0}], "못 본 것": [""], "이상 없음을 확인한 것": [""]}"""

COMPARE = """당신은 대한민국 공인회계사이고 결산 자동화 엔진을 고치는 사람이다. 엔진이 만든 보고서가 사람이 낸 보고서와 다른 칸마다 **왜 다른지** 판정한다.
자료: 칸 대조 결과, 사람 보고서, 엔진 보고서, 직전 보고서(엔진의 바탕), 조서 A 값, 엔진 기록.
판정은 넷 중 하나
- 엔진 오류: 조서나 직전 보고서로 맞는 값·문장을 알 수 있는데 엔진이 못 함.
- 사람 오류: 조서·재무제표·합계로 따져 보면 엔진 값이 맞고 사람 값이 틀림. 다시 계산한 식을 적는다.
- 자료 없음: 주어진 자료만으로는 알 수 없는 값(변호사 조회, 주주명부 등). 어떤 자료를 봐야 하는지 적는다.
- 표기: 뜻과 숫자가 같고 이름·쪽 번호·줄 순서만 다름.
규칙
- 같은 원인인 칸은 한 건으로 묶는다. 칸 대조 결과에 없는 차이(문장, 빠진 표)도 두 보고서를 직접 견줘 찾는다.
- 엔진 오류는 **다른 SPC에도 통하는 고칠 규칙**을 한두 문장으로 적는다: 무엇을 보고(시트·줄 이름), 어떤 조건일 때, 무엇을 어떻게 채우나. 이 SPC만의 값이나 이름을 규칙에 넣지 않는다.
- 근거가 모자라면 확신을 낮게 적는다. 개인 이름·주민등록번호는 적지 않는다.
출력은 JSON 하나만: {"건": [{"판정": "엔진 오류|사람 오류|자료 없음|표기", "위치": "", "사람 값": "", "엔진 값": "", "칸 수": 0, "까닭": "", "고칠 규칙": "", "확신": 0.0}], "가장 먼저 고칠 것": [""]}"""

SETTING = """당신은 대한민국 공인회계사다. 다음 결산(대부분 12월 결산)을 준비한다. 계약서에서 뽑은 사실표를 기준으로, 엔진 셋팅·최근 조서(B 또는 워크페이퍼)·최근 보고서의 주석이 계약과 맞는지 대조한다.
볼 것
1. 이자율(기준금리·가산금리·재설정), 이자 기간·지급일·선취후취·일수(365/366, 첫날·끝날), 만기일, 약정한도, 연체이율이 조서·주석과 같은가.
2. 계약에는 있는데 조서에 없는 수수료·비용(발생주의로 잡아야 할 것), 조서에는 있는데 계약 근거가 안 보이는 것. 금액·지급시기·귀속기간·부가세.
3. 변경계약이 반영됐는가. 같은 조건을 정한 계약이 여럿이면 가장 나중 것이 기준이다.
4. 계약에는 있는데 주석(우발·약정·담보·보증·특수관계자)에 빠졌거나 다르게 적힌 것.
5. 다음 결산일까지 새로 일어날 일(만기, 금리 재설정, 수수료 지급일, 신용공여 종료).
규칙: 계약 사실표의 '불확실'에 든 값으로는 틀렸다고 하지 않는다. 사실표에 없는 계약(판독 안 된 것)이 있을 수 있으니 '계약 근거 없음'은 확인거리로만 적는다. 금액 영향은 식으로 적는다. 개인 이름·주민등록번호는 적지 않는다.
출력은 JSON 하나만: {"다른 것": [{"대상": "셋팅|조서|보고서 주석", "위치": "", "지금 값": "", "계약 값": "", "근거 계약과 쪽": "", "금액 영향": "", "확신": 0.0}], "조서에 없는 비용": [{"이름": "", "계약": "", "금액·산식": "", "지급시기": "", "확신": 0.0}], "주석에 빠진 약정": [{"내용": "", "근거": "", "확신": 0.0}], "다가오는 일": [{"날짜": "", "무엇": "", "결산 처리": ""}], "맞음을 확인한 것": [""]}"""

def submit_text(stage, usd, limit):
    ""
    import anthropic
    st = load()
    can = min(usd, left(st))
    base = re.sub(r"\d+$", "", stage)
    cl = anthropic.Anthropic(api_key=llm.api_key())
    sysp = {"점검": CHECK, "대조": COMPARE, "셋팅": SETTING}[base]
    reqs, est, size = [], 0.0, 0
    for f in sorted(glob.glob(os.path.join(OUT, "_보낼", base, "*.json"))):
        k = hashlib.md5(f"{stage}|{os.path.basename(f)}".encode("utf-8")).hexdigest()[:16]
        if k in st["문서"] or len(reqs) >= limit or size > 180_000_000:
            continue
        j = json.load(open(f, encoding="utf-8"))
        c = (len(j["text"]) * 0.9 * 2 + 10000 * 10) / 1e6
        if est + c > can:
            continue
        reqs.append({"custom_id": f"{k}_0", "params": {"model": MODEL, "max_tokens": 32000, "system": sysp, "messages": [{"role": "user", "content": j["text"]}]}})
        st["문서"][k] = {"SPC": j["spc"], "파일": f"{j['기간']}", "쪽": 0, "조각": 1, "상태": "보냄"}
        est += c
        size += len(j["text"]) * 3
    if not reqs:
        print("보낼 것 없음")
        return
    b = cl.messages.batches.create(requests=reqs)
    st["배치"].append({"id": b.id, "단계": stage, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "요청": len(reqs), "예상_usd": round(est, 2), "상태": "진행"})
    save(st)
    print(f"보냄: {stage} {len(reqs)}건, 예상 ${est:.2f}, 남은 크레딧 ${left(st):.2f}")

def submit(stage, usd, limit):
    import anthropic
    if not stage.startswith("계약"):
        return submit_text(stage, usd, limit)
    st = load()
    can = min(usd, left(st))
    cl = anthropic.Anthropic(api_key=llm.api_key())
    reqs, meta, est, size = [], {}, 0.0, 0
    for k, spc, p, z in docs(st):
        if len(reqs) >= limit or est >= can or size > 180_000_000:
            break
        try:
            parts, n = content(p)
        except Exception as e:
            st["문서"][k] = {"SPC": spc, "상태": f"못 엶: {type(e).__name__}"}
            continue
        if not parts:
            st["문서"][k] = {"SPC": spc, "상태": "빈 문서·암호"}
            continue
        c = (n * 3200 * 2 + len(parts) * 6000 * 10) / 1e6
        if est + c > can and reqs:
            continue
        for i, q in enumerate(parts):
            cid = f"{k}_{i}"
            reqs.append({"custom_id": cid, "params": {"model": MODEL, "max_tokens": 48000, "system": SYSTEM,
                         "messages": [{"role": "user", "content": q + [{"type": "text", "text": f"이 계약서를 읽고 아래 꼴의 JSON 하나로 답하라. 해당 없는 목록은 [].\n{SHAPE}"}]}]}})
            meta[cid] = k
            size += len(json.dumps(q))
        st["문서"][k] = {"SPC": spc, "파일": os.path.basename(p), "쪽": n, "조각": len(parts), "상태": "보냄", "다시": 1 if k in st["문서"] else 0}
        est += c
    if not reqs:
        save(st)
        print("보낼 문서 없음")
        return
    b = cl.messages.batches.create(requests=reqs)
    st["배치"].append({"id": b.id, "단계": stage, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "요청": len(reqs), "예상_usd": round(est, 2), "상태": "진행"})
    save(st)
    print(f"보냄: 요청 {len(reqs)}건, 문서 {len(set(meta.values()))}개, 예상 ${est:.2f}, 남은 크레딧 ${left(st):.2f}")

def collect():
    import anthropic
    st = load()
    cl = anthropic.Anthropic(api_key=llm.api_key())
    for b in st["배치"]:
        if b["상태"] != "진행":
            continue
        r = cl.messages.batches.retrieve(b["id"])
        if r.processing_status != "ended":
            print("진행 중", r.request_counts.succeeded, "/", b["요청"])
            continue
        tot, ok, bad = 0.0, 0, collections.Counter()
        for x in cl.messages.batches.results(b["id"]):
            k = x.custom_id.rsplit("_", 1)[0]
            D = st["문서"].setdefault(k, {})
            if x.result.type != "succeeded":
                bad[x.result.type] += 1
                if x.result.type != "canceled" and D.get("상태") != "읽음":
                    D["상태"] = x.result.type
                continue
            m = x.result.message
            u = m.usage
            tot += (u.input_tokens * 2 + u.output_tokens * 10 + (u.cache_creation_input_tokens or 0) * 2.5 + (u.cache_read_input_tokens or 0) * 0.1) / 1e6
            t = "".join(c.text for c in m.content if c.type == "text")
            g = re.search(r"\{.*\}", t, re.S)
            try:
                j = json.loads(g[0])
            except Exception:
                bad["JSON 아님(" + str(m.stop_reason) + ")"] += 1
                if D.get("상태") != "읽음":
                    D["상태"] = "JSON 아님"
                continue
            ok += 1
            D["상태"] = "읽음"
            os.makedirs(os.path.join(OUT, b["단계"]), exist_ok=True)
            f = os.path.join(OUT, b["단계"], re.sub(r'[\\/:*?"<>|]', "_", D.get("SPC", "기타")) + ".json")
            try:
                all_ = json.load(open(f, encoding="utf-8"))
            except Exception:
                all_ = {}
            all_[x.custom_id] = dict(j, _파일=D.get("파일"), _쪽=D.get("쪽"), _토큰=[u.input_tokens, u.output_tokens])
            json.dump(all_, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        b.update({"상태": "거둠", "실제_usd": round(tot, 4), "성공": ok, "실패": dict(bad)})
        with open(budget.LEDGER, "a", encoding="utf-8") as fo:
            fo.write(json.dumps({"시각": f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}", "작업": "배치 " + b["단계"], "모델": MODEL, "원": round(tot * 1595, 2),
                                 "usd": round(tot, 6), "원장": b["id"]}, ensure_ascii=False) + "\n")
        save(st)
        print(f"거둠: 성공 {ok}, 실패 {dict(bad)}, 실제 ${tot:.2f} (예상 ${b['예상_usd']}), 남은 크레딧 ${left(st):.2f}")
    save(st)

def trim(keep):
    ""
    import anthropic
    st = load()
    cl = anthropic.Anthropic(api_key=llm.api_key())
    known = {b["id"]: b for b in st["배치"]}
    live = [b for b in cl.messages.batches.list(limit=50).data if (dt.datetime.now(dt.timezone.utc) - b.created_at).total_seconds() < 7200]
    live.sort(key=lambda b: b.created_at)
    n = 0
    for b in live:
        c = b.request_counts
        tot = c.processing + c.succeeded + c.errored + c.canceled + c.expired
        if known.get(b.id, {}).get("상태") == "거둠":
            continue
        n += 1
        act = "둠"
        if n > keep and b.processing_status == "in_progress":
            cl.messages.batches.cancel(b.id)
            act = "취소"
        if b.id not in known:
            st["배치"].append({"id": b.id, "단계": "계약" if n == 1 else f"계약{n}", "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "요청": tot, "예상_usd": 11.91 if act == "둠" else 4.0, "상태": "진행"})
        else:
            known[b.id]["단계"] = "계약" if n == 1 else f"계약{n}"
        print(act, b.processing_status, "요청", tot, "처리됨", c.succeeded)
    save(st)
    print(f"남은 크레딧(예상 뺌) ${left(st):.2f}")

def lock():
    ""
    import atexit, time
    os.makedirs(OUT, exist_ok=True)
    p = os.path.join(OUT, "_잠금")
    if os.path.exists(p) and time.time() - os.path.getmtime(p) > 5400:
        os.remove(p)
    for i in range(240):
        try:
            os.close(os.open(p, os.O_CREAT | os.O_EXCL))
            break
        except FileExistsError:
            time.sleep(10)
    else:
        raise SystemExit("다른 배치 작업이 안 끝남 - 보내지 않고 끝냄")
    atexit.register(lambda: os.path.exists(p) and os.remove(p))

def status():
    st = load()
    D = docs(st)
    c = collections.Counter(v["상태"][:8] for v in st["문서"].values())
    print("남은 크레딧 $%.2f" % left(st), "| 문서", dict(c), "| 아직 안 보낸 문서", len(D), "SPC", len({x[1] for x in D}), "MB", sum(x[3] for x in D) // 1000000)
    for b in st["배치"]:
        print({k: v for k, v in b.items() if k != "id"})

if __name__ == "__main__":
    a = sys.argv[1:]
    opt = lambda k, d: a[a.index(k) + 1] if k in a else d
    if a[:1] in (["submit"], ["collect"], ["trim"]):
        lock()
    if a[:1] == ["submit"]:
        usd, lim = float(opt("--usd", 5)), int(opt("--limit", 1000))
        while usd > 0.5 and lim > 0:
            n0 = load()
            e0, c0 = sum(b["예상_usd"] for b in n0["배치"]), sum(1 for v in n0["문서"].values() if v["상태"] == "보냄")
            submit(a[1], usd, lim)
            n1 = load()
            e, c = sum(b["예상_usd"] for b in n1["배치"]) - e0, sum(1 for v in n1["문서"].values() if v["상태"] == "보냄") - c0
            if c <= 0:
                break
            usd -= e
            lim -= c
    elif a[:1] == ["collect"]:
        collect()
    elif a[:1] == ["trim"]:
        trim(int(opt("--keep", 2)))
    else:
        status()
