
""
import contextlib, datetime as dt, io, json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [HERE, os.path.join(HERE, "engine", "표준화", "변환기")]
import nowin
from api.budget import Budget
from agent import accountant
import score

def prior_author(kind, spc_dir, cut):
    ""
    import inputs, re as _re
    want = dt.date(cut.year, cut.month, 1)
    cs = [c for c in inputs.candidates(kind, spc_dir) if c.get("기간") and c["기간"] < want]
    if not cs:
        return None
    rv = lambda c: bool(_re.search(r"rvd|일반조서|\[AT\]|리뷰", c["경로"], _re.I))

    same = lambda c: (cut.year * 12 + cut.month - c["기간"].year * 12 - c["기간"].month) % 3 == 0 and \
        (cut.year * 12 + cut.month - c["기간"].year * 12 - c["기간"].month) <= 12
    cs.sort(key=lambda c: (same(c), c["기간"], rv(c), not c.get("경고"), c.get("수정시각") or 0))
    return cs[-1]["경로"]

def roll_b(S, log, cap_won):
    ""
    import re as _re, openpyxl
    if not getattr(S, "cb", None):
        return ""
    hints = {}
    for line in (getattr(S, "carry_hints", "") or "").splitlines():
        m = _re.match(r"\[(.+?)\] (.*)", line)
        if m:
            hints[m.group(1)] = m.group(2)
    skip = _re.compile(r"목록|감사계획|조회|어음수불|일반사항|분석적|종목|회생|명세서")
    sheets = [sh for sh in hints if not skip.search(sh)][:6]
    if not sheets:
        return ""
    cash = ""
    try:
        wb = openpyxl.load_workbook(S.b, data_only=True, read_only=True)
        ws = wb["자금판_명세"]
        rows = []
        for r in ws.iter_rows(min_row=6, values_only=True):
            if r[2] and isinstance(r[8], (dt.date, dt.datetime)):
                rows.append(f"{r[8]:%Y-%m-%d} {r[1]} {r[2]} {r[5] or ''} 금액 {r[13]} (대상 {r[9]}, {r[11]}~{r[12]})")
        cash = "\n".join(rows[-80:])
    except Exception:
        pass
    tools = [t for t in accountant.TOOLS if t["name"] in accountant.ROLL_TOOLS_NAMES] + \
            [{"name": "finish", "description": "이 시트 끝", "input_schema": {"type": "object", "properties": {"summary": {"type": "string"}}, "required": ["summary"]}}]
    per = max(80.0, cap_won / len(sheets))
    out = []
    for sh in sheets:
        start = S.B.used
        body = S.cb_view(sh, 1, 80)
        intro = (f"SPC {S.spc} / 이번 결산일 {S.cap['cut']:%Y-%m-%d}. 이어 쓸 시트: '{sh}' (코드가 결산일 칸은 이미 바꾸고 재계산함)\n"
                 f"최근 회차 입력 칸 후보: {hints[sh]}\n\n## 시트 현재 상태(값{{=수식}})\n{body}\n\n## 이번 기간 입출금(자금판·통장에서 읽은 것)\n{cash}")
        summ, tr = accountant.run(S, intro, max_turns=10, log=log, system=accountant.ROLL_SYSTEM, tools=tools,
                                  cap=min(S.B.cap * 0.6, start + per), gate=False, label=f"B이어쓰기:{sh}")
        out.append(f"### {sh} ({S.B.used - start:,.0f}원)\n{summ or '(요약 없음 - 단계 예산 도달)'}")
        log(f"  B 이어쓰기 '{sh}' {S.B.used - start:,.0f}원")
    return "\n\n".join(out)

def prior_b_dump(pb, S, cap=16000):
    ""
    import openpyxl, re as _re
    src = pb
    if pb.lower().endswith(".xls"):
        S._xl(pb, None, 1, 1)
        src = os.path.join(S.out, "_xls", os.path.splitext(os.path.basename(pb))[0] + ".xlsx")
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
    wf = openpyxl.load_workbook(src, read_only=True)
    key = _re.compile(r"일반사항|결산|수수료|이자|선급|선수|미지급|미수|RCF|사채|할인|평가|스왑|IRS|추가")
    skip = _re.compile(r"목록|감사계획|조회|어음수불|분석적")
    names = [n for n in wb.sheetnames if key.search(n) and not skip.search(n)]
    out = [f"(직전 작성자 B 시트: {', '.join(wb.sheetnames)})"]
    for n in names:
        txt = S._dump(wb[n], 1, 70, wf[n])
        out.append(txt)
        if sum(len(x) for x in out) > cap:
            out.append("... (나머지 시트는 read_file로)")
            break
    return "\n".join(out)[:cap]

WP_INTRO = """이 결산은 리츠·펀드 워크페이퍼(운용사·작성자가 만든 결산 조서) 결산입니다. 분개(A)·결산보정(B)을 새로 만들지 않습니다 - 조서는 읽기만 하고 고치지 않습니다.
당신의 일: 엔진이 조서와 직전 보고서로 만든 DSD 초안을 조서 값·직전 보고서·증빙과 대조해 감사(검토)보고서로 마무리하는 것.
1. wp_summary·a_values로 조서 재무제표 값, dsd_tables·dsd_table로 이번 DSD와 직전 보고서 표를 나란히 봅니다.
2. 본표(재무상태표·손익계산서·자본변동표·현금흐름표) 숫자가 조서와 같은지, 전기 열이 직전 보고서 당기 열과 같은지(dsd_check).
3. 주석: 직전 보고서 표·문장마다 이번 기 값으로 바뀌었는지(조서 주석 시트·증빙 - read_file). 직전 기 숫자가 남은 문장, 기간·날짜 표기.
4. 조서에 새로 생긴 계정·거래(직전 보고서에 없는 주석)가 있으면 ref_tables로 서식을 찾아 dsd_edit insert_table.
5. 표기·문구는 직전 날인본 그대로. 보고서일은 비워 둠(사람 입력). 조서 값과 증빙이 다르면 DSD를 바꾸지 말고 summary에 '확인 필요'로.
"""

WP_FULL_INTRO = """[예외 - 이 결산만 '전부 직접' 모드(책임자 지시: 가장 정확하게, 비용 상한 예외)]
이번 결산 조서(운용사·작성자가 만든 이번 기 워크페이퍼)가 없습니다. 당신이 원자료부터 이번 기 조서와 DSD를 직접 만듭니다.
1. list_files로 이번 기간 원자료(기준가격대장·일별분개장·통합명세부·보수내역·잔고·명세 등)를 모두 찾고 read_file로 읽습니다. 결산일 뒤 날짜 자료는 쓰지 않습니다.
2. 조서 사본(직전 기 조서를 이름만 바꾼 것)을 이번 기로 이어 씁니다(롤포워드): 일반사항(기수·당기초·당기말), 재무상태표·손익계산서·자본변동 값, 주석 시트 숫자.
   wp_set 한 칸마다 basis에 '파일명·시트/쪽·행(또는 날짜)·원값'을 적습니다. 근거 없는 칸은 바꾸지 말고 summary에 '확인 필요'.
3. 대차 합계·당기순이익 = 자본 변동·직전 기말 = 이번 기초를 직접 맞춰 봅니다(a_values·wp_summary). 안 맞으면 원인을 찾아 고치고, 못 찾으면 '확인 필요'.
4. regen_reports로 DSD를 다시 만든 뒤 아래 순서로 마무리합니다.
"""

def _wp_period_line(S):
    s0, e0 = S.wp_period()
    cut = S.cap["cut"].date() if hasattr(S.cap["cut"], "date") else S.cap["cut"]
    if e0 == cut:
        return f"조서 기간 {s0} ~ {e0} = 이번 결산 조서(운용사·작성자 것) - 조서는 고치지 않음(wp_set 거절됨)."
    return (f"⚠ 조서 기간 {s0} ~ {e0} ≠ 결산일 {cut}: 이번 결산 조서가 아직 없어 직전 조서를 이어 써야 합니다(롤포워드). "
            "운용사 재무제표·결산자료(list_files로 이번 기간 파일)를 읽어 wp_set으로 조서 사본의 일반사항(기수·기간)과 재무제표 값을 이번 기로 바꾸고, "
            "합계가 맞는지 확인한 뒤 regen_reports로 DSD를 다시 만드세요. 근거 없는 칸은 바꾸지 말고 '확인 필요'로.")

def budget_extend(S, B, C, summary, log, tools=None):
    ""
    ext = float(C.get("예산_연장_원", 0) or 0)
    if os.environ.get("SPC_BUDGET_EXT") == "0" or ext <= B.cap or B.cap < float(C.get("예산_원", 2000)) or B.d.get("연장"):
        return None, [], []
    try:
        open0 = len(S.open_items()) if getattr(S, "cov_args", None) else 0
    except Exception:
        open0 = 0
    short = B.left < max(250.0, 0.10 * B.cap)
    undone = (not summary) or "(예산 도달)" in str(summary) or open0 > 0
    if not (short and undone):
        return None, [], []
    used0, chg0, cap0 = B.used, len(S.changes), B.cap
    why = ("finish 없이 끝남" if not summary else ("검토자 예산 도달" if "(예산 도달)" in str(summary) else "")) + (f", 판단 안 한 목록 {open0}개" if open0 else "")
    B.extend(ext, why.strip(", "))
    log(f"  예산 연장: {cap0:,.0f} → {ext:,.0f}원 ({why.strip(', ')})")
    op = ""
    try:
        op = S.checklist(True)[:4000] if open0 else ""
    except Exception:
        pass
    S._finish_warned = True
    intro = "\n".join([f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d}. 앞 회계사·검토자가 기본 예산({cap0:,.0f}원)을 다 써서 일을 끝내지 못했습니다. 예산을 {ext:,.0f}원까지 한 번 늘렸습니다.",
                        "남은 일만 이어서 하세요: ① 판단 안 한 목록 항목 answer_items ② dsd_check ③ 직전 보고서 표와 이번 DSD 표 대조로 빠진 줄·값. 이미 고친 것은 다시 하지 마세요.",
                        "앞 단계 요약:", str(summary or "(없음)")[:3000]] + (["", "## 판단 안 한 목록", op] if op else []))
    kw = {"tools": tools} if tools else {}
    s2, tr2 = accountant.run(S, intro, log=log, cap=ext * 0.97, label="이어서", **kw)
    try:
        open1 = len(S.open_items()) if getattr(S, "cov_args", None) else 0
    except Exception:
        open1 = open0
    L = ["", "## 예산 연장", "",
         f"- 상한 {cap0:,.0f} → {ext:,.0f}원 (사유: {why.strip(', ')})",
         f"- 연장 뒤 쓴 돈 {B.used - used0:,.1f}원, {len(tr2)}턴, 고친 것 +{len(S.changes) - chg0}건, 판단 안 한 목록 {open0} → {open1}개, finish {'함' if s2 else '못 함'}"]
    log(L[-1][2:])
    return s2, tr2, L

RESUME_INTRO = """[보완 실행 - 앞 회계사·검토자가 이 결산 조서·DSD를 이미 만들었습니다. 그 결과 파일(조서 사본·DSD)에서 이어서 남은 것만 고칩니다]
- 비용이 민감합니다. 이미 읽은 원자료를 다시 통째로 읽지 말고, 필요한 시트·행만 read_file로 보세요. 앞 요약에 이미 인용된 숫자(원자료 파일·값)는 그대로 근거로 써도 됩니다(basis에 '앞 작업기록 인용: 파일·값').
- regen_reports는 쓸 수 없습니다(앞에서 고친 DSD가 되돌아감). 조서 산식 칸(=로 시작)은 덮지 말고, 산식 결과가 직전 기 값이면 '확인 필요'로.
- 할 일은 아래 '남은 일'만입니다. 이미 맞다고 확인된 것은 다시 보지 마세요. 끝나면 finish(무엇을 고쳤는지, 남은 '확인 필요', '리뷰 중요 n건 / 보통 m건')."""

def wp_main(S, B, rv, D, log, opt, t0, C=None, full=False):
    if getattr(S, "_prev_log", None):
        return wp_resume(S, B, log, opt, t0, C)
    intro = "\n".join([
        f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d} / 제{S.kisu or '?'}기 (워크페이퍼 결산). SPC 폴더 파일은 list_files·read_file로 보세요.",
        f"직전 보고서(DSD 기준): {os.path.basename(D.get('prior') or '') or '없음'}" + (f", 직전 연차: {os.path.basename(D['prior_bs'])}" if D.get("prior_bs") else ""),
        f"조서(엔진이 이름만 바꾼 사본): {os.path.basename(S.cap['R']['파일'].get('A') or '')}",
        _wp_period_line(S),
        ("⚠ DSD 초안이 없습니다(엔진: " + str(S.cap["R"].get("DSD없음") or "") + ") - 이 회사 직전 검토·감사보고서를 list_files('.dsd')로 찾아 "
         "regen_reports(prior_dsd=…, prior_bs=직전 연차 감사보고서)로 먼저 만드세요." if not os.path.isfile(S.dsd or "") else ""),
        "", (WP_FULL_INTRO + WP_INTRO.split("\n", 1)[1]) if full else WP_INTRO, "## 규칙 엔진 검토요약", rv[:6000], "", "## 조서 값 요약", S.wp_summary()])
    try:
        cut_ = S.cap["cut"].date() if hasattr(S.cap["cut"], "date") else S.cap["cut"]
        S.cov_args = (cut_ - dt.timedelta(days=92), cut_, None)
        ck = S.checklist(False)
        if not ck.startswith("전체 0개"):
            intro += "\n\n## 빠짐없이 볼 목록(코드가 뽑음 - 모든 항목에 answer_items로 판단 필요)\n" + ck[:6000]
    except Exception as e:
        log(f"  목록 만들기 실패: {e!r}"[:200])
    acap = (B.used + (B.cap - B.used) * 0.7) if full else B.cap * 0.75
    summary, tr = accountant.run(S, intro, log=log, cap=acap, tools=accountant.WP_TOOLS, label="회계사")
    if B.left > 250:
        S._finish_warned = False
        rsum, rtr = accountant.run(S, "\n".join([
            f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d} (워크페이퍼 결산). 다른 회계사가 DSD를 마무리했습니다. 당신은 검토자입니다.",
            "확인: ① dsd_check 통과 ② 본표 숫자 = 조서(wp_summary) ③ 직전 보고서 표·줄 중 빠진 것 ④ 주석 문장의 직전 기 숫자·날짜 ⑤ 표기 = 직전 날인본. 틀린 것은 dsd_edit로 직접.",
            ("⑥ (전부 직접 모드) 회계사가 wp_set으로 바꾼 조서 값을 원자료(basis 파일)로 다시 대조 - 틀리면 wp_set으로 고치고 regen_reports. "
             "summary 맨 끝에 '리뷰 중요 n건 / 보통 m건'과 중요 항목(계정·금액·근거)을 적으세요." if full else ""),
            "처음 회계사 요약:", (summary or "")[:5000]]), log=log, tools=accountant.WP_TOOLS, label="검토자")
        summary = (summary or "") + "\n\n## 검토자\n" + (rsum or "(예산 도달)")
        tr += rtr
    s2, tr2, ext_lines = budget_extend(S, B, C or {}, summary, log, tools=accountant.WP_TOOLS)
    if tr2:
        summary = (summary or "") + "\n\n## 이어서(예산 연장)\n" + (s2 or "(예산 도달)")
        tr += tr2
    try:
        from agent import form_check, postfix
        form_check.fix(S.dsd)
        dcap = S.cap.get("DSD") or {}
        for x in postfix.fix(S.dsd, S.cap["cut"], dcap.get("prior"), dcap.get("prior_bs")):
            log(f"  마무리: {x}")
            S.changes.append(("DSD", f"마무리(코드) {x}"))
    except Exception as e:
        log(f"  마무리 실패 {e!r}"[:120])
    L = [f"# {S.spc} {S.cap['cut']:%Y.%m} 회계사 에이전트 작업기록 (워크페이퍼 결산 - DSD만)", "",
         f"- 모델 {accountant.MODEL}, 비용 {B.used:,.1f}원 / 상한 {B.cap:,.0f}원, {len(tr)}턴, {(dt.datetime.now() - t0).seconds // 60}분",
         ] + ext_lines + ["", "## 에이전트 요약", "", summary or "(finish 없이 끝남)", "", "## 고친 것(근거)", ""]
    L += [f"- [{k}] " + (json.dumps(o, ensure_ascii=False, default=str) if not isinstance(o, str) else o) for k, o in S.changes]
    L += ["", "## 턴별 기록", ""]
    for t in tr:
        L.append(f"### 턴 {t['턴']} ({t['원']}원)")
        L += [f"> {x[:800]}" for x in t["말"]] + [f"- {n}: {json.dumps(i, ensure_ascii=False)[:400]}" for n, i in t["도구"]]
    open(os.path.join(S.out, "작업기록.md"), "w", encoding="utf-8").write("\n".join(L))
    log(f"끝: {B.used:,.1f}원 → {S.out}")

def wp_resume(S, B, log, opt, t0, C):
    prev = open(S._prev_log, encoding="utf-8").read()
    body = prev.split("## 고친 것(근거)")[0]
    todo = opt("--todo") or ""
    stage = float(opt("--stage") or 2500)
    u0 = B.used
    intro = "\n".join([f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d} / 제{S.kisu or '?'}기 (워크페이퍼 결산 - 보완 실행). 조서 사본: {os.path.basename(S.a)}, DSD: {os.path.basename(S.dsd)}",
                        _wp_period_line(S), "", RESUME_INTRO, "", "## 남은 일", todo or "앞 검토자 '사람이 고쳐야 할 것'·'리뷰 중요' 항목 중 도구로 고칠 수 있는 것.",
                        "", "## 앞 작업기록(요약·검토자)", body[:9000], "", "## 지금 조서 값 요약", S.wp_summary()[:4000]])
    rtools = [t for t in accountant.WP_TOOLS if t["name"] != "regen_reports"]
    summary, tr = accountant.run(S, intro, log=log, cap=u0 + stage * 0.75, tools=rtools, label="보완")
    if B.left > 250 and B.used < u0 + stage - 150:
        S._finish_warned = False
        rsum, rtr = accountant.run(S, "\n".join([
            f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d}. 보완 실행 검토자입니다. 원자료를 다시 통째로 읽지 말고, 보완 회계사가 고친 칸만 근거와 대조하세요(wp_summary·dsd_table·필요한 행만 read_file).",
            "끝에 '리뷰 중요 n건 / 보통 m건'과 중요 항목.", "보완 회계사 요약:", (summary or "")[:4000], "", "## 남은 일(원래)", todo]),
            log=log, cap=u0 + stage, tools=rtools, label="보완검토")
        summary = (summary or "") + "\n\n## 검토자\n" + (rsum or "(단계 예산 도달)")
        tr += rtr
    try:
        from agent import form_check, postfix
        form_check.fix(S.dsd)
        dcap = S.cap.get("DSD") or {}
        for x in postfix.fix(S.dsd, S.cap["cut"], dcap.get("prior"), dcap.get("prior_bs")):
            log(f"  마무리: {x}")
            S.changes.append(("DSD", f"마무리(코드) {x}"))
    except Exception as e:
        log(f"  마무리 실패 {e!r}"[:120])
    L = [f"# {S.spc} {S.cap['cut']:%Y.%m} 회계사 에이전트 작업기록 (워크페이퍼 결산 - 보완 실행)", "",
         f"- 모델 {accountant.MODEL}, 이번 보완 {B.used - u0:,.1f}원(단계 상한 {stage:,.0f}원), 누적 {B.used:,.1f}원 / 상한 {B.cap:,.0f}원, {len(tr)}턴, {(dt.datetime.now() - t0).seconds // 60}분",
         f"- 앞 작업기록: {os.path.basename(S._prev_log)}", "", "## 에이전트 요약", "", summary or "(finish 없이 끝남)", "", "## 고친 것(근거)", ""]
    L += [f"- [{k}] " + (json.dumps(o, ensure_ascii=False, default=str) if not isinstance(o, str) else o) for k, o in S.changes]
    L += ["", "## 턴별 기록", ""]
    for t in tr:
        L.append(f"### 턴 {t['턴']} ({t['원']}원)")
        L += [f"> {x[:800]}" for x in t["말"]] + [f"- {n}: {json.dumps(i, ensure_ascii=False)[:400]}" for n, i in t["도구"]]
    open(os.path.join(S.out, "작업기록.md"), "w", encoding="utf-8").write("\n".join(L))
    log(f"끝: {B.used:,.1f}원 → {S.out}")
    return 0

def main():
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    eng = opt("--eng")
    C = json.load(open(os.path.join(HERE, "설정.json"), encoding="utf-8"))
    out = os.path.join(eng, "_회계사")
    os.makedirs(out, exist_ok=True)
    B = Budget(os.path.join(out, "_API비용.json"), float(opt("--budget") or C["예산_원"]), C["환율_원per달러"], C.get("부가세_포함", True))
    logf = open(os.path.join(out, "_실행로그.txt"), "a", encoding="utf-8")

    def log(s):
        print(s, flush=True)
        logf.write(s + "\n")
        logf.flush()
    log(f"\n== {dt.datetime.now():%Y-%m-%d %H:%M} 회계사 에이전트 (상한 {B.cap:,.0f}원, 이미 {B.used:,.0f}원)")
    hide = [h for h in (opt("--hide") or "").split("|") if h]
    resume = "--resume" in a and os.path.isfile(os.path.join(out, "작업기록.md"))
    if resume:
        prev = os.path.join(out, f"작업기록_{dt.datetime.now():%m%d_%H%M}_앞.md")
        os.replace(os.path.join(out, "작업기록.md"), prev)
    S = accountant.Session(eng, out, B, log, hide=hide, resume=resume)
    if resume:
        S._prev_log = prev
    rv = open(os.path.join(eng, "검토요약.md"), encoding="utf-8").read() if os.path.exists(os.path.join(eng, "검토요약.md")) else ""
    D = S.cap.get("DSD") or {}
    if S.wp:
        return wp_main(S, B, rv, D, log, opt, t0=dt.datetime.now(), C=C, full="--full" in a)
    intro = "\n".join([
        f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d} / 제{S.kisu}기. SPC 폴더 파일은 list_files·read_file로 보세요.",
        f"직전 보고서(DSD 기준): {os.path.basename(D.get('prior') or '') or '없음'}" + (f", 직전 연차: {os.path.basename(D['prior_bs'])}" if D.get("prior_bs") else ""),
        ("⚠ DSD 기준이 이 회사 보고서가 아니라 다른 SPC 보고서를 서식으로 쓴 초안입니다 - 이 회사 직전 감사·검토보고서를 찾아 regen_reports(prior_dsd=…)로 다시 만드세요." if D.get("sibling") else ""),
        ("⚠ DSD 초안이 없습니다(엔진: " + str(S.cap["R"].get("DSD없음") or "") + ") - A·B를 마친 뒤 이 회사 직전 날인 검토·감사보고서를 list_files('.dsd')로 찾아 "
         "regen_reports(prior_dsd=…, prior_bs=직전 연차 감사보고서)로 만드세요. 직전 보고서가 다른 기간(반기·연차)이면 비교 열(전기·전년 동기)을 조서·직전 보고서로 확인해 dsd_edit로 고치세요."
         if not os.path.isfile(S.dsd or "") else ""),
        f"직전 결산 A(출발점): {os.path.basename(S.prior_std_a or '')} - prior_a 도구로 분개·시산표.",
        "", "## 규칙 엔진 검토요약(초안을 만들며 남긴 기록)", rv[:7000],
        "", "## 현재 A 시산표", S.a_trial_balance()])
    try:
        import inputs, 자동결산
        pc = S.P.get("tb") and S.prior_std_a
        import re as _re
        pa, pb = prior_author("A", S.spc_dir, S.cap["cut"]), prior_author("B", S.spc_dir, S.cap["cut"])
        if pa or pb:
            intro += "\n\n## 직전 작성자 조서(사람이 만든 것 - 계산 방식의 기준)\n" + \
                     f"- 직전 작성자 A: {os.path.relpath(pa, S.spc_dir) if pa else '없음'}\n- 직전 작성자 B: {os.path.relpath(pb, S.spc_dir) if pb else '없음'}\n" + \
                     "아래는 직전 작성자 B의 계산 시트 원문입니다(값{=수식} - 수식의 끝수 처리·보정(-1 등)·합계 범위까지 그대로 재현하세요). 항목별 산식(대상금액·요율·기산일·종기일·일수·원 미만)을 이번 기간에 그대로 적용해 결산보정을 다시 계산하고, " \
                     "엔진 값과 다르면 A(a_edit)·B(b_add_cash_rows/b_set)를 그 값으로 맞추세요. 계산 근거를 basis에 쓰세요.\n"
            if pb:
                S.init_carry(pb)
                intro += (f"\n이어쓰기 B 준비됨: 직전 사람 B({os.path.basename(pb)})를 복사한 이번 기 B - cb_view·cb_edit로 사람처럼 이어 쓰세요.\n"
                          f"코드가 먼저 한 일: {S.carry_note}\n"
                          "이제 사람이 손으로 하는 일만 남았습니다: 각 결산보정 표에 이번 회차 행 추가(copy_row 후 입력 칸만), 바뀐 입력값(금리·발행금액·지급액·기간 날짜), "
                          "장부(A)와 B 계의 대사·조정. 아래는 시트별 최근 회차 행의 입력 칸(수식 아님) - 이번 기 자료로 갱신하거나 다음 행을 추가할 후보입니다:\n"
                          + getattr(S, "carry_hints", "") + "\n")
                intro += prior_b_dump(pb, S)
    except Exception as e:
        log(f"  직전 작성자 조서 찾기 실패: {e!r}"[:150])
    sc0 = None
    ans = (opt("--ans-a"), opt("--ans-d"), opt("--ans-dsd"))
    ans_b = opt("--ans-b")
    if ans[0]:
        F = S.cap["R"]["파일"]
        with contextlib.redirect_stdout(io.StringIO()):
            sc0 = score.score_all(F["A"], F["B"], F.get("D"), F.get("DSD"), ans[0], ans[1], ans[2], S.spc, out)
        log("엔진 초안 채점: " + score.line(sc0))
    try:
        import re as _re2, 자동결산 as _ag
        pcut = None
        m = _re2.search(r"(20\d\d)[.\-_](0[1-9]|1[0-2])", os.path.basename(getattr(S, "cb_prior", "") or ""))
        if m:
            pcut = _ag.month_end(int(m.group(1)), int(m.group(2)))
        cut_ = S.cap["cut"].date() if hasattr(S.cap["cut"], "date") else S.cap["cut"]
        pstart = (pcut + dt.timedelta(days=1)) if pcut else (cut_ - dt.timedelta(days=92))
        S.cov_args = (pstart, cut_, pcut)
        intro += "\n\n## 빠짐없이 볼 목록(코드가 뽑음 - 모든 항목에 answer_items로 판단 필요)\n" + S.checklist(False)[:6000]
    except Exception as e:
        log(f"  목록 만들기 실패: {e!r}"[:200])
    try:
        from agent import coverage as _cov
        blocks, txt, used = [], [], 0
        for it in _cov.new_file_items(S, S.cov_args[1])[:10]:
            rel = it["내용"].split(" - ")[0]
            r = S.read_file(rel, row_to=40)
            if rel.lower().endswith((".xlsx", ".xls", ".xlsm")):
                import re as _re3
                shs = _re3.findall(r"([^,:\s][^,(]*?)\((\d+)행\)", str(r).split("\n")[0].replace("시트:", ""))
                parts = []
                for sh, _n in shs[:10]:
                    parts.append(str(S.read_file(rel, sheet=sh.strip(), row_to=15))[:700])
                r = "\n".join(parts) or r
            if isinstance(r, list):
                blocks += [{"type": "text", "text": f"[새 자료 그림] {rel}"}] + r[:1]
            else:
                body = str(r)[:4000]
                if used + len(body) > 15000:
                    txt.append(f"- {rel}: (길어서 생략 - 필요하면 read_file)")
                    continue
                used += len(body)
                txt.append(f"### {rel}\n{body}")
        if txt or blocks:
            intro += ("\n\n## 직전 결산 뒤 들어온 자료(코드가 미리 읽음 - 다시 열지 말고 이 내용으로 판단. 엑셀은 시트마다 앞 15행, 글은 앞부분만)\n" + "\n".join(txt))
            S.intro_blocks = blocks
            S.intro_digest = "\n".join(txt)
            log(f"  새 자료 미리 읽기: 글 {len(txt)}개, 그림 {len(blocks) // 2}개")
    except Exception as e:
        log(f"  새 자료 미리 읽기 실패: {e!r}"[:150])
    t0 = dt.datetime.now()
    rb = roll_b(S, log, B.cap * 0.55) if os.environ.get("SPC_ROLL_B") == "1" else ""
    if rb:
        intro += ("\n\n## 이어쓰기 B 결과(시트별로 먼저 이어 씀 - A 결산보정은 이 값으로)\n" + rb[:12000] +
                  "\n\n위 이어쓰기 B 값과 A 결산보정 분개가 같은지 맞추고(a_edit), 빠진 것은 cb_view·cb_edit로 마저 이어 쓰세요.")
    summary, tr = accountant.run(S, intro, log=log, cap=B.cap * 0.95)
    if B.left > 250:
        rv_intro = "\n".join([
            f"SPC: {S.spc} / 결산일 {S.cap['cut']:%Y-%m-%d}. 다른 회계사가 이번 결산 A·B·D·DSD를 만들었습니다. 당신은 검토자(리뷰어)입니다.",
            "검토 체크리스트(하나씩 확인하고, 틀리거나 빠진 것은 직접 고치세요 - a_edit·cb_edit·regen_reports·dsd_edit):",
            "1. 이번 기간 통장 출금 전부: 기간이 기준일 뒤로 걸치는 선지급(연·분기 수수료, 보증료 등)이 선급비용으로 잡혔는지, 기간·일수(양편넣기 여부)가 직전 사람 B 방식과 같은지.",
            "2. 직전 사람 A의 결산보정 분개 메모마다(prior_a journal) 이번 기에도 같은 항목이 있는지, 금액 산식이 직전과 같은 방식인지.",
            "3. 직전 사람 B의 결산보정 '계'와 직전 A 장부 잔액이 다르면(사람이 맞춰 둔 조정) 이번에도 그 조정이 이어졌는지.",
            "4. 성격이 애매한 입출금의 계정이 직전 분개 관행과 같은지. 원천징수 총액/순액 관행.",
            "5. 당기순이익 처리(결손금·추가수수료·대손충당금) 관행, A 검증 OK, DSD 검산(dsd_check), DSD가 이 회사 직전 보고서 기준인지.",
            "처음 회계사의 기록(요약):", (summary or "")[:5000],
            "", "## 현재 A 시산표", S.a_trial_balance(),
            "", "## 직전 작성자 조서 위치", f"- 직전 작성자 B: {os.path.relpath(S.cb_prior, S.spc_dir) if getattr(S, 'cb_prior', None) else '없음'}"])
        if getattr(S, "intro_digest", ""):
            rv_intro += "\n\n## 직전 결산 뒤 들어온 자료(처음 회계사가 받은 것 - 필요한 것만 read_file)\n" + \
                "\n".join(l[4:] for l in S.intro_digest.splitlines() if l.startswith("### "))
        S._finish_warned = False
        rsum, rtr = accountant.run(S, rv_intro, log=log, label="검토자")
        summary = (summary or "") + "\n\n## 검토자\n" + (rsum or "(예산 도달)")
        tr += rtr
    s2, tr2, ext_lines = budget_extend(S, B, C, summary, log)
    if tr2:
        summary = (summary or "") + "\n\n## 이어서(예산 연장)\n" + (s2 or "(예산 도달)")
        tr += tr2
    last_regen = max((i for i, (k, v) in enumerate(S.changes) if k == "DSD" and v == "다시 만듦"), default=-1)
    if any(k in ("A", "B") for k, _ in S.changes[last_regen + 1:]):
        log("  (마지막 regen 뒤 A·B가 바뀌어 D·DSD 다시 만듦 - 그동안의 DSD 수정은 다시 적용)")
        S.regen_reports()
    try:
        from agent import form_check
        nfix = form_check.fix(S.dsd)
        if nfix:
            log(f"  서식 정리: 숫자 칸 앞뒤 공백 {nfix}칸")
    except Exception as e:
        log(f"  서식 정리 실패 {e!r}"[:120])
    try:
        from agent import postfix
        dcap = S.cap.get("DSD") or {}
        for x in postfix.fix(S.dsd, S.cap["cut"], dcap.get("prior"), dcap.get("prior_bs")):
            log(f"  마무리: {x}")
            S.changes.append(("DSD", f"마무리(코드) {x}"))
    except Exception as e:
        log(f"  마무리 실패 {e!r}"[:120])
    if getattr(S, "b", None) and not getattr(S, "wp", False):
        try:
            import convert_B as cbm
            S._b_link_a()
            with contextlib.redirect_stdout(io.StringIO()):
                res_b, _ = cbm.recalc(S.b)
            bad = [f"{k} 차이 {v[6]:,.0f}" for k, v in res_b.items() if isinstance(v[6], (int, float)) and abs(v[6]) > 10]
            log("  B 대사(최종 A 기말): " + (", ".join(bad) if bad else "차이 없음"))
            S.changes.append(("B", "마무리(코드) 결산보정 H = 최종 A 정산표 기말" + (" - " + ", ".join(bad) if bad else "")))
        except Exception as e:
            log(f"  B 대사 실패 {e!r}"[:120])
    sc1 = None
    if ans[0]:
        with contextlib.redirect_stdout(io.StringIO()):
            sc1 = score.score_all(S.a, S.b, S.dpath, S.dsd, ans[0], ans[1], ans[2], S.spc, out)
        if ans_b and getattr(S, "cb", None):
            sc1["B이어쓰기"] = score.score_b_carry(S.cb, ans_b, S.cb_prior)
            sc0["B이어쓰기"] = score.score_b_carry(S.cb_prior, ans_b, S.cb_prior)
            log(f"이어쓰기 B 채점(사람이 바꾼 칸 기준): 직전 그대로 {sc0['B이어쓰기']['일치']}/{sc0['B이어쓰기']['전체']} → 회계사 {sc1['B이어쓰기']['일치']}/{sc1['B이어쓰기']['전체']} ({sc1['B이어쓰기']['율']:.1%})")
        log("회계사 결과 채점: " + score.line(sc1))
        json.dump({"엔진": sc0, "회계사": sc1}, open(os.path.join(out, "채점.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    L = [f"# {S.spc} {S.cap['cut']:%Y.%m} 회계사 에이전트 작업기록", "",
         f"- 모델 {accountant.MODEL}, 비용 {B.used:,.1f}원 / 상한 {B.cap:,.0f}원, {len(tr)}턴, {(dt.datetime.now() - t0).seconds // 60}분"]
    if sc0:
        L += [f"- 엔진 초안: {score.line(sc0)}", f"- 회계사 결과: {score.line(sc1)}"]
    L += ext_lines + ["", "## 에이전트 요약", "", summary or "(finish 없이 끝남 - 예산 또는 턴 한도)", "", "## 고친 것(근거)", ""]
    for k, o in S.changes:
        L.append(f"- [{k}] " + (json.dumps(o, ensure_ascii=False, default=str) if not isinstance(o, str) else o))
    L += ["", "## 턴별 기록", ""]
    for t in tr:
        L.append(f"### 턴 {t['턴']} ({t['원']}원)")
        L += [f"> {x[:800]}" for x in t["말"]]
        L += [f"- {n}: {json.dumps(i, ensure_ascii=False)[:400]}" for n, i in t["도구"]]
    open(os.path.join(out, "작업기록.md"), "w", encoding="utf-8").write("\n".join(L))
    log(f"끝: {B.used:,.1f}원 → {out}")

if __name__ == "__main__":
    import warnings
    warnings.filterwarnings("ignore")
    sys.stdout.reconfigure(encoding="utf-8")
    main()
