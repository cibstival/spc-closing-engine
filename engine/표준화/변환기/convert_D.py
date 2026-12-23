
""
import os, re, sys, shutil, datetime as dt
from collections import OrderedDict, defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = getattr(sys, "_MEIPASS", None)
HERE = os.path.join(HERE, "변환기") if HERE else os.path.dirname(os.path.abspath(__file__))
STD = os.path.dirname(HERE)
sys.path.insert(0, HERE)
TEMPLATE = os.environ.get("D_TEMPLATE") or os.path.join(STD, "표준양식", "표준양식_D_리드시트.xlsx")
nm = lambda s: re.sub(r"\s", "", str(s)) if s is not None else ""
NAVY = "FF2E3192"
T0, T1 = 5, 120
J0, J1 = 5, 204
LEAD_ROW0 = 9
B_CODES = {"선급비용": 113, "미수수익": 115, "미지급비용": 211, "선수수익": 212, "사채할인발행차금": 222}
LEADS = {"B": "B.자산", "C": "C.부채자본", "D": "D.손익"}
SKIP_ATTACH = re.compile(r"^(BS|IS|재무상태표|손익계산서|일반사항|분개|분개장|정산표|주석|현금흐름표|자본변동표|"
                         r"회사제시.*|당기_CF.*|Sheet\d*)$")

def _n(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return None

def read_std_a(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["정산표"]
    cur, pre, names = defaultdict(float), defaultdict(float), {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        code = r[1]
        if not isinstance(code, (int, float)):
            continue
        code = int(code)
        cur[code] += _n(r[5]) or 0
        pre[code] += _n(r[10]) or 0
        names.setdefault(code, r[0])
    g = wb["일반사항"]
    info = {"기수": {}, "날짜": {}}
    for r in g.iter_rows(min_row=1, max_row=40, values_only=True):
        k = nm(r[0])
        if k in ("전기기수", "당기기수"):
            info["기수"][k] = r[1]
            if k == "전기기수" and r[3]:
                info["회사명"] = r[3]
        if k in ("전기초", "전기말", "당기초", "당기말") and r[1]:
            try:
                info["날짜"][k] = dt.datetime(int(r[1]), int(r[2]), int(r[3]))
            except (TypeError, ValueError):
                pass
    disp = {}
    if "계정코드" in wb.sheetnames:
        for r in wb["계정코드"].iter_rows(min_row=2, values_only=True):
            if isinstance(r[1], (int, float)):
                for nmv in (r[0], r[5] if len(r) > 5 else None):
                    if nmv:
                        disp[nm(nmv)] = int(r[1])
    return cur, pre, names, info, disp

def read_std_b(path):
    if not path or not os.path.exists(path):
        return {}
    ws = openpyxl.load_workbook(path, data_only=True)["결산보정"]
    out = {}
    for r in ws.iter_rows(min_row=1, max_row=20, values_only=True):
        if r[1] in B_CODES and _n(r[6]) is not None:
            out[B_CODES[r[1]]] = _n(r[6])
    return out

HEAD = {"name": ("계정과목", "과목", "계정명"), "pre": ("balasof", "전기말", "전기", "전기말잔액"),
        "pro": ("probalasof", "수정전", "당기말(수정전)", "회사제시"), "adj": ("a(r)je", "aje", "수정분개", "a/rje"),
        "fin": ("finalbalasof", "확정", "수정후", "당기말(수정후)", "finalbal")}

def _lead_kind(title):
    t = nm(title)
    if re.match(r"^B[.\-_]?(\d+[.\-_])?(자산|운용자산)", t):
        return "B"
    if re.match(r"^C[.\-_]?(\d+[.\-_])?부채", t):
        return "C"
    if re.match(r"^D[.\-_]?(\d+[.\-_])?손익", t):
        return "D"
    return None

def _find_head(rows):
    for i, r in enumerate(rows[:30]):
        low = [nm(x).lower() for x in r]
        if any(x in HEAD["name"] for x in low) and any(x in HEAD["fin"] or x in HEAD["pro"] for x in low):
            col = {}
            for k, syn in HEAD.items():
                col[k] = next((j for j, x in enumerate(low) if x in syn), None)
            nxt = [nm(x).lower() for x in rows[i + 1]] if i + 1 < len(rows) else []
            col["dr"] = col["adj"] if col["adj"] is not None else next((j for j, x in enumerate(nxt) if x == "dr"), None)
            col["cr"] = next((j for j, x in enumerate(nxt) if x == "cr"), None)
            return i, col
    return None, None

def read_author_d(path, mapper):
    ""
    import convert_A
    src = convert_A.as_xlsx(path)
    wb = openpyxl.load_workbook(src, data_only=True)
    out, attach, memo = {}, [], []
    meta = {}
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        kind = _lead_kind(ws.title)
        if kind is None:
            if "어음" in ws.title:
                attach.append(("어음수불", ws, rows))
            elif "중요성" in ws.title:
                meta.update(_materiality(rows))
                attach.append((ws.title, ws, rows))
            elif not SKIP_ATTACH.match(nm(ws.title)) and _nonempty(rows):
                attach.append((ws.title, ws, rows))
            continue
        h, col = _find_head(rows)
        if h is None:
            memo.append(f"{ws.title}: 리드 머리글(계정과목·Final) 없음 - 첨부로 옮김")
            attach.append((ws.title, ws, rows))
            continue
        for r in rows[:8]:
            for j, x in enumerate(r):
                if nm(x).lower() in ("prepared", "작성자") and j + 1 < len(r):
                    meta.setdefault("작성자", next((v for v in r[j + 1:j + 4] if v not in (None, "")), None))
                if nm(x).lower() in ("reviewed", "검토자") and j + 1 < len(r):
                    meta.setdefault("검토자", next((v for v in r[j + 1:j + 4] if v not in (None, "")), None))
        lead = []
        end = h + 2
        for k in range(h + 2, len(rows)):
            r = rows[k]
            name = r[col["name"]] if col["name"] < len(r) else None
            if isinstance(name, str) and re.search(r"합\s*계|총\s*계", name):
                end = k + 1
                break
            if name in (None, "") and not any(_n(r[c]) for c in (col["pre"], col["pro"], col["fin"]) if c is not None and c < len(r)):
                if k > h + 3 and all(x in (None, "") for x in r):
                    end = k
                    break
                continue
            get = lambda c: (_n(r[c]) or 0) if c is not None and c < len(r) else 0
            code = mapper(name, kind)
            lead.append((str(name).strip(), code, get(col["pre"]), get(col["pro"]), get(col["dr"]), get(col["cr"]), get(col["fin"])))
            end = k + 1
        blocks = _blocks(rows, end, lambda x, k=kind: mapper(x, k))
        out[kind] = {"rows": lead, "blocks": blocks, "sheet": ws.title, "ws": ws}
    return out, attach, meta, memo

def _nonempty(rows):
    return sum(1 for r in rows for x in r if x not in (None, "")) > 3

def _materiality(rows):
    m = {}
    for r in rows:
        for j, x in enumerate(r):
            t = nm(x)
            if not t or not isinstance(x, str):
                continue
            v = next((_n(y) for y in r[j + 1:j + 6] if _n(y) and _n(y) >= 1000), None)
            if v is None:
                continue
            if "수행" in t and "수행" not in m:
                m["수행"] = v
            elif ("사소" in t or "명백" in t) and "사소" not in m:
                m["사소"] = v
            elif "중요성" in t and "전체" not in m and "수행" not in t:
                m["전체"] = v
    return {"중요성": m} if m else {}

HEAD_RE = re.compile(r"^\s*(\d{1,2})\s*[.)]\s*(\S.*)$")

def _blocks(rows, start, mapper):
    ""
    s = next((k for k in range(start, len(rows)) if any("auditprocedure" in nm(x).lower() or nm(x) in ("<감사절차>", "감사절차")
                                                        for x in rows[k])), None)
    if s is None:
        return []
    heads = []
    for k in range(s + 1, len(rows)):
        first = next((x for x in rows[k][:3] if x not in (None, "")), None)
        if isinstance(first, str):
            m = HEAD_RE.match(first)
            if m and not re.match(r"^\s*\d+\s*[.)]\s*\d", first):
                heads.append((k, m.group(2).strip()))
    out = []
    tail = re.compile(r"footnote|a\(?r\)?je|a®je|conclusion|t/?mlegend|금액출처|sourcetrace", re.I)
    stop = next((k for k in range(s + 1, len(rows)) if any(isinstance(x, str) and tail.search(nm(x)) for x in rows[k][:4])), len(rows))
    heads = [h for h in heads if h[0] < stop]
    for i, (k, text) in enumerate(heads):
        k2 = heads[i + 1][0] if i + 1 < len(heads) else stop
        blk = rows[k:k2]
        while blk and all(x in (None, "") for x in blk[-1]):
            blk = blk[:-1]
        n = sum(1 for r in blk for x in r if x not in (None, ""))
        parts = [p for p in re.split(r"\s+및\s+|\s*&\s*|\s*,\s*|\s*/\s*", text) if p.strip()]
        codes_ = [c for c in (mapper(p) for p in parts) if c]
        main = codes_[0] if codes_ else mapper(text)
        out.append((text, main, blk, n, k, set(codes_) | ({main} if main else set())))
    if not heads and s + 1 < len(rows):
        blk = rows[s + 1:]
        out.append(("감사절차", None, blk, sum(1 for r in blk for x in r if x not in (None, "")), s + 1, set()))
    return out

def make_mapper(disp, used=None):
    import convert_A
    std, name2, _ = convert_A.load_chart()
    mids = defaultdict(list)
    for code, (big, mid) in _chart_mid().items():
        if mid:
            mids[nm(mid)].append(code)
            mids[nm(mid).replace("누계액", "")].append(code)
    used = used or {}

    sec_of = {"B": ("자산",), "C": ("부채", "자본"), "D": ("수익", "비용")}
    mid_of = _chart_mid()

    def mapper(name, kind=None):
        ""
        import difflib
        key = nm(name)
        ok_sec = lambda c: kind is None or mid_of.get(c, (None,))[0] in sec_of.get(kind, ())
        if key in mids and key not in name2:
            cs = [c for c in mids[key] if ok_sec(c)] or mids[key]
            return next((c for c in cs if used.get(c)), cs[0])
        t = re.sub(r"[\d.()\[\]·\-_]|및", "", key)
        for k in (key, t, t.replace("현금성자산", "").replace("현금", "보통예금") if "현금" in t else t):
            for dct in (disp, name2):
                if k in dct and ok_sec(dct[k]):
                    return dct[k]
        if len(t) < 2:
            return None
        cand = {}
        for k, v in list(disp.items()) + list(name2.items()):
            if ok_sec(v) and len(k) >= 2:
                r = difflib.SequenceMatcher(None, t, k).ratio() + (0.15 if used.get(v) else 0) +                     (0.2 if (k in t or t in k) and len(min(k, t, key=len)) >= 3 else 0)
                if r > cand.get(v, 0):
                    cand[v] = r
        best = max(cand.items(), key=lambda x: x[1]) if cand else None
        return best[0] if best and best[1] >= 0.75 else None
    return mapper, std

DEFAULT_PROC = [
    ((111, 114, 118, 131), ["가. 계정명세: 은행·계좌번호·금액(입력)", "나. 수행감사절차",
                            "  - 은행조회서(잔액증명) 회신 금액과 장부 대사", "  - 기말 직전·직후 입출금 거래 검토(자금판 명세)"]),
    ((113, 115, 211, 212), ["가. 계정명세: 표준 B 결산보정 조서 '결산보정' 요약", "나. 수행감사절차",
                            "  - 결산보정(B) 열과 확정 금액 대사(리드 'B 대사 차이' = 0)",
                            "  - 자금판 명세의 계산기간·안분기준(계약조건)과 계약서 대조"]),
    ((120, 121, 122, 123), ["가. 계정명세: 유동화자산 양수 내역(채무자·원금·이율·만기)", "나. 수행감사절차",
                            "  - 자산양도계약·대출약정 확인, 차주 채권채무조회", "  - 대손충당금 설정 검토(B 대손충당금 시트)"]),
    ((222,), ["가. 계정명세: 표준 B 사할차상각 시트(트랜치별 배부액·유효이자율)", "나. 수행감사절차",
              "  - 발행 직접비용 증빙 대사, 유효이자율 상각표 재계산(만기 미상각 0 검증)"]),
    ((112, 134), ["가. 계정명세: 원천징수 내역(이자 지급처·지급일·원천징수액)", "나. 수행감사절차",
                  "  - 원천징수영수증·이자 입금 통장과 대사(B-1 현금 원천징수 묶음)", "  - 법인세 신고 시 기납부세액 공제·환급 내역 확인"]),
    ((215,), ["가. 계정명세: 예수 원천세(지급 이자·수수료별)", "나. 수행감사절차",
              "  - 원천세 신고서·납부서와 대사, 다음 달 10일 납부 통장 확인"]),
    ((411,), ["가. 계정명세: 출자자·출자금액", "나. 수행감사절차", "  - 법인등기부등본·정관과 대사"]),
    ((801,), ["가. 계정명세: 법인세비용·법인세 등 납부액", "나. 수행감사절차", "  - 표준 A 세무조정 시트(과세표준·산출세액)와 대사"]),
]

def default_proc(code):
    for codes, lines in DEFAULT_PROC:
        if code in codes:
            return lines
    if 200 <= code < 300:
        return ["가. 계정명세: 발행 조건(액면·이율·발행일·만기)", "나. 수행감사절차",
                "  - 증권 발행·상환 내역과 자금판·예탁원 자료 대사", "  - 미지급 이자 계산(표준 B 결산보정)"]
    if code >= 500:
        return ["가. 분석적 검토: 전기 대비 증감·평잔 × 이율 추정치와 비교(표준 B 분석적검토)", "나. 수행감사절차",
                "  - 증감 사유 확인(수행중요성 이상은 리드 '분석 대상')"]
    return ["가. 계정명세(입력)", "나. 수행감사절차", "  - 잔액 증빙 대사"]

def convert(a_path, out, spc, b_path=None, d_path=None, spc_dir=None):
    _ERRS[0] = 0
    cur, pre, names, info, disp = read_std_a(a_path)
    bvals = read_std_b(b_path)
    mapper, std = make_mapper(disp, {c: (cur.get(c) or pre.get(c)) for c in set(cur) | set(pre)})
    author, attach, meta, memo = ({}, [], {}, [])
    if d_path:
        author, attach, meta, memo = read_author_d(d_path, mapper)
    shutil.copy2(TEMPLATE, out)
    wb = openpyxl.load_workbook(out)
    g = wb["일반사항"]
    d = info["날짜"]
    g["C5"] = info.get("회사명") or spc
    g["C6"], g["C7"] = info["기수"].get("당기기수"), info["기수"].get("전기기수")
    g["C8"], g["C9"], g["C10"] = d.get("당기초"), d.get("당기말"), d.get("전기말")
    g["C11"], g["C13"] = meta.get("작성자"), meta.get("검토자")
    mat = meta.get("중요성", {})
    if mat.get("전체"):
        g["D19"] = mat["전체"]
        if mat.get("수행"):
            g["C20"] = round(mat["수행"] / mat["전체"], 4)
        if mat.get("사소"):
            g["C21"] = round(mat["사소"] / mat["전체"], 4)

    t = wb["정산표"]
    for r in range(T0, T1 + 1):
        code = t.cell(r, 1).value
        t.cell(r, 6).value = round(pre.get(code, 0), 2)
        t.cell(r, 7).value = round(cur.get(code, 0), 2)
        if names.get(code) and nm(names[code]) != nm(t.cell(r, 2).value):
            t.cell(r, 8).value = f"회사 표시명: {names[code]}"

    j = J0
    aje = defaultdict(lambda: [0, 0])
    for kind, L in author.items():
        for name, code, p0, pr, dr, cr, fin in L["rows"]:
            if code and (dr or cr):
                aje[code][0] += dr
                aje[code][1] += cr
    aj = wb["수정분개"]
    for code, (dr, cr) in sorted(aje.items()):
        for side, amt in ((4, dr), (6, cr)):
            if amt and j <= J1:
                aj.cell(j, 1, j - J0 + 1)
                aj.cell(j, 3, "AJE")
                aj.cell(j, side, code)
                aj.cell(j, 8, amt)
                aj.cell(j, 9, "작성자 D 리드 A(R)JE 계정별 합계(상대 계정은 원본에 없음)")
                aj.cell(j, 10, os.path.basename(d_path)[:60] if d_path else None)
                j += 1

    used_codes = {c for c in cur if cur[c]} | {c for c in pre if pre[c]} | set(aje) | \
                 {row[1] for L in author.values() for row in L["rows"] if row[1]}
    for kind, sheet in LEADS.items():
        ws = wb[sheet]
        r = LEAD_ROW0
        while isinstance(ws.cell(r, 1).value, int):
            code = ws.cell(r, 1).value
            if code in bvals and code in B_CODES.values():
                ws.cell(r, 11).value = bvals[code]
            if code not in used_codes and code not in bvals:
                ws.row_dimensions[r].hidden = True
            r += 1
    for sheet in ("BS", "IS"):
        ws = wb[sheet]
        for r in range(8, ws.max_row + 1):
            code = ws.cell(r, 1).value
            if isinstance(code, int) and code not in used_codes:
                ws.row_dimensions[r].hidden = True

    n_att = 0
    for title_, ws_src, rows in attach:
        if title_ == "어음수불":
            dst = wb["어음수불"]
            for rr in range(6, dst.max_row + 1):
                for cc in range(1, 12):
                    dst.cell(rr, cc).value = None
            _paste(dst, rows, 6)
        else:
            nmx = ("첨부_" + re.sub(r"[\[\]:*?/\\]", "", title_))[:31]
            if nmx in wb.sheetnames:
                continue
            dst = wb.create_sheet(nmx)
            _copy_styled(ws_src, dst)
        n_att += 1
    ref = {}
    if b_path and os.path.exists(b_path):
        import d_modules
        try:
            bank = None
            if spc_dir:
                import bank_ledger
                try:
                    bank = bank_ledger.ledger(spc_dir, d.get("당기초") or d.get("전기말"), d.get("당기말"))
                except Exception as e:
                    memo.append(f"통장 거래내역 읽기 실패: {e}")
            ref = d_modules.build(wb, b_path, cur, pre, d.get("당기초") or d.get("전기말"), d.get("당기말"), used_codes, a_path, bank)
        except Exception as e:
            memo.append(f"재계산 모듈 만들기 실패: {e}")
            print(f"  실패  재계산 모듈: {e!r}")
        for kind, sheet in LEADS.items():
            ws = wb[sheet]
            r = LEAD_ROW0
            while isinstance(ws.cell(r, 1).value, int):
                if ws.cell(r, 1).value in ref:
                    sh = ref[ws.cell(r, 1).value]
                    ws.cell(r, 14).value = sh.split(" ")[0]
                    ws.cell(r, 14).hyperlink = f"#'{sh}'!A1"
                    ws.cell(r, 14).font = Font(name="맑은 고딕", size=10, color="FF0563C1", underline="single")
                r += 1

    from copy import copy as _cp
    pw = wb["감사절차"]
    r = 6
    src_cells = dst_cells = 0
    done = set()
    bold = Font(name="맑은 고딕", size=10, bold=True, color=NAVY)
    cm_font = Font(name="맑은 고딕", size=9, color="FF1F4E79")
    cm_fill = PatternFill("solid", fgColor="FFDDEBF7")
    lead_cell = _lead_cells(wb)
    is_proc = lambda v: isinstance(v, str) and re.match(r"^\s*[-·ㆍ•▪]\s*\S", v)

    def comment_row(r_, code, text, codes=(), seen=None):
        ""
        t_ = nm(text)
        code2 = next((c for c in sorted(codes) if c in std and nm(std[c]["name"]) and nm(std[c]["name"]) in t_), code)
        f_ = _auto_comment(code2, str(text), wb, lead_cell)
        if seen is not None:
            if f_ in seen:
                f_ = None
            elif f_:
                seen.add(f_)
        pw.cell(r_, 2, "결과").font = Font(name="맑은 고딕", size=8, color="FF808080")
        c_ = pw.cell(r_, 3, f_)
        c_.font, c_.fill = cm_font, cm_fill
        for cc in range(4, 12):
            pw.cell(r_, cc).fill = cm_fill
        return r_ + 1

    def conclusion_row(r_):
        pw.cell(r_, 2, "다. 결론").font = Font(name="맑은 고딕", size=10, bold=True)
        for cc in range(3, 12):
            pw.cell(r_, cc).fill = cm_fill
        return r_ + 2

    def link(r_, code):
        if code in ref:
            pw.cell(r_, 12, ref[code].split(" ")[0]).hyperlink = f"#'{ref[code]}'!A1"
            pw.cell(r_, 12).font = Font(name="맑은 고딕", size=10, color="FF0563C1", underline="single")

    for kind in ("B", "C", "D"):
        L = author.get(kind)
        for text, code, blk, n, k0, codes_all in (L["blocks"] if L else []):
            label = f"[{kind}] {code or '-'} {std[code]['name'] if code in std else text}"
            pw.cell(r, 1, label).font = bold
            pw.cell(r, 9, f"원본: {L['sheet']} - {text}").font = Font(name="맑은 고딕", size=9, color="FF808080")
            link(r, code)
            r += 1
            src_ws = L.get("ws")
            in_proc = False
            seen_f = set()
            for i, row in enumerate(blk):
                proc = None
                first = next((x for x in row[:3] if isinstance(x, str) and x.strip()), "")
                if re.search(r"^\s*나\s*\.|수행\s*감사\s*절차|감사\s*수행\s*절차|감사\s*절차", first):
                    in_proc = True
                for c, v in enumerate(row[:40], 1):
                    if v in (None, ""):
                        continue
                    d_ = _put(pw, r, c, v)
                    dst_cells += 1
                    if src_ws is not None:
                        sc = src_ws.cell(k0 + i + 1, c)
                        if sc.has_style and not (isinstance(v, str) and v.strip() in XL_ERR):
                            d_.font, d_.border, d_.number_format = _cp(sc.font), _cp(sc.border), sc.number_format
                            d_.fill, d_.alignment = _cp(sc.fill), _cp(sc.alignment)
                    if c <= 3 and is_proc(v) and proc is None and in_proc:
                        proc = v
                r += 1
                if proc:
                    r = comment_row(r, code, proc, codes_all, seen_f)
            src_cells += sum(1 for row in blk for x in row[:40] if x not in (None, ""))
            r = conclusion_row(r)
            done |= codes_all
        for code in sorted(c for c in used_codes if c not in done and _kind_of(c, std) == kind):
            pw.cell(r, 1, f"[{kind}] {code} {std[code]['name'] if code in std else ''}").font = bold
            pw.cell(r, 9, "기본 절차(작성자 D 없음)").font = Font(name="맑은 고딕", size=9, color="FF808080")
            link(r, code)
            r += 1
            if code in ref:
                pw.cell(r, 2, f"가. 계정명세·재계산: '{ref[code]}' 시트(표준 A·B로 계산)")
                r += 1
            in_proc = False
            seen_f = set()
            for line in default_proc(code)[0 if code not in ref else 1:]:
                pw.cell(r, 2, line)
                r += 1
                in_proc = in_proc or "수행감사절차" in line.replace(" ", "")
                if is_proc(line) and in_proc:
                    r = comment_row(r, code, line, (code,), seen_f)
            r = conclusion_row(r)

    if ref:
        vs = wb["검증"]
        bold_ = Font(name="맑은 고딕", size=10, bold=True, color=NAVY)
        vs.cell(5, 6, "재계산 요약").font = bold_
        vs.column_dimensions["F"].width = 34
        vs.column_dimensions["G"].width = 15
        vs.column_dimensions["H"].width = 30
        rr2 = 6
        for nm_, lbl in (("재_B2_원금차이", "유동화자산 증감표 기말 − A"), ("재_C1_원금차이", "유동화부채 증감표 기말 − A"),
                         ("재_B2_이자차이", "이자수익 재계산(당기 귀속) − A"), ("재_C1_이자차이", "이자비용 재계산(당기 귀속) − A"),
                         ("재_D1_수수료차이", "수수료비용 구성(A 분개) − A 정산표"),
                         ("재_C1_IRS정산차이", "이자율스왑 정산(첨부 vs 자금판·통장)"), ("재_C1_IRS평가차이", "이자율스왑 공정가액 − A 파생상품")):
            if nm_ in wb.defined_names:
                vs.cell(rr2, 6, lbl)
                vs.cell(rr2, 7, f"=N({nm_})").number_format = '#,##0;-#,##0;"-"'
                rng = nm_.replace("차이", "범위")
                pre_ = (f'IF(N({rng})=1,"자금판 범위 부족",IF(N({rng})=2,"전액 상환 - 미경과 이자 확인",' if rng != nm_ and
                        rng in wb.defined_names else "((")
                vs.cell(rr2, 8, f'=IF(ABS(N({nm_}))<=1,"일치",{pre_}IF(N(수행중요성)=0,"중요성 입력 필요",IF(ABS(N({nm_}))<=N(수행중요성),"수행중요성 이내","분석 필요")))))')
                rr2 += 1
        if "재_원금재분류" in wb.defined_names:
            vs.cell(rr2, 6, "B 원금 계정을 A 잔액 기준으로 옮긴 항목 수")
            vs.cell(rr2, 7, "=N(재_원금재분류)").number_format = '#,##0;-#,##0;"-"'
            vs.cell(rr2, 8, '=IF(N(재_원금재분류)=0,"없음","확인 - 표준 B 원금 계정 규칙 보완(명세(B) P열)")')
            rr2 += 1
    if _ERRS[0]:
        memo.append(f"작성자 원본의 Excel 오류값(깨진 참조) {_ERRS[0]}칸은 '[원본 참조 오류]'로 표시 - 원본에서 참조 확인")

    vs = wb["검증"]
    rr = 19
    vs.cell(rr, 1, "사용 자료").font = bold
    for k, (a_, b_) in enumerate([("표준 A", os.path.basename(a_path)), ("표준 B", os.path.basename(b_path) if b_path else "없음"),
                                  ("작성자 D", os.path.basename(d_path) if d_path else "없음(기본 절차)")] +
                                 [("메모", m) for m in memo], 1):
        vs.cell(rr + k, 1, a_)
        vs.cell(rr + k, 2, str(b_)[:250])
    wb["검증"].column_dimensions["Z"].hidden = True
    layout(wb)
    wb.save(out)
    return {"author": author, "aje": dict(aje), "cells": (src_cells, dst_cells), "attach": n_att, "memo": memo,
            "bvals": bvals}

def layout(wb):
    ""
    from openpyxl.worksheet.properties import PageSetupProperties
    order = ["일반사항", "검증", "분석적검토", "BS", "IS", "B.자산", "B-1 현금", "B-2 유동화자산", "C.부채자본", "C-1 유동화부채",
             "D.손익", "D-1 수수료비용", "감사절차", "수정분개", "어음수불"]
    tail = ["정산표", "명세(B)", "통장(원천)"] + sorted(x for x in wb.sheetnames if x.startswith("첨부_"))
    seq = [x for x in order if x in wb.sheetnames] + [x for x in wb.sheetnames if x not in order and x not in tail] + \
          [x for x in tail if x in wb.sheetnames]
    wb._sheets = [wb[x] for x in seq]
    color = {"일반사항": "2E3192", "검증": "2E3192", "분석적검토": "2E3192", "BS": "5B6CB5", "IS": "5B6CB5", "B.자산": "2E3192", "C.부채자본": "2E3192",
             "D.손익": "2E3192", "감사절차": "00ADEF", "수정분개": "00ADEF", "어음수불": "00ADEF"}
    for ws in wb.worksheets:
        t = ws.title
        ws.sheet_properties.tabColor = color.get(t) or ("99DEF9" if re.match(r"^[BCD]-\d", t) else "BFBFBF")
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, (1 if ws.max_row <= 75 else 0)
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.5
        ws.oddFooter.center.text = "&P / &N"
        ws.oddFooter.right.text = "회계법인"
    wb.active = 0

def _kind_of(code, std):
    big = std.get(code, {}).get("big")
    return {"자산": "B", "부채": "C", "자본": "C", "수익": "D", "비용": "D"}.get(big)

XL_ERR = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
_ERRS = [0]

def _put(ws, r, c, v):
    ""
    if isinstance(v, str) and v.strip() in XL_ERR:
        _ERRS[0] += 1
        cl = ws.cell(r, c, "[원본 참조 오류]")
        cl.font = Font(name="맑은 고딕", size=9, italic=True, color="FF999999")
        return cl
    if isinstance(v, str):
        v = "".join(ch for ch in v if ord(ch) >= 32 or ch in (chr(9), chr(10), chr(13)))[:32000]
    try:
        cl = ws.cell(r, c, v)
    except (ValueError, TypeError):
        cl = ws.cell(r, c, str(v))
    if isinstance(v, str) and v.startswith("="):
        cl.data_type = "s"
    return cl

def _lead_cells(wb):
    ""
    out = {}
    for sh in LEADS.values():
        if sh not in wb.sheetnames:
            continue
        ws = wb[sh]
        col = {}
        for rr in range(1, LEAD_ROW0):
            for c in ws[rr]:
                if isinstance(c.value, str):
                    k = re.sub(r"\s", "", c.value)
                    if "B대사차이" in k:
                        col["B차이"] = c.column_letter
                    elif k.startswith("확정"):
                        col["확정"] = c.column_letter
        rr = LEAD_ROW0
        while isinstance(ws.cell(rr, 1).value, int):
            out[ws.cell(rr, 1).value] = {k: f"'{sh}'!{v}{rr}" for k, v in col.items()}
            rr += 1
    return out

def _auto_comment(code, text, wb, lead_cell):
    ""
    import d_modules as dm
    if not isinstance(code, int):
        return None
    names = wb.defined_names
    has = lambda n: n in names
    T = lambda e: f'TEXT({e},"#,##0;-#,##0;0")'
    if code in (111, 114, 118, 131) and has("재_현금증감차이"):
        if re.search(r"만기|담보|사용제한|신용정보|권리|공시|표시", text):
            return None
        if "조회" in text and has("재_현금통장차이"):
            return f'="→ 통장 잔액 − A "&{T("N(재_현금통장차이)")}&"원(B-1 나.) / 은행조회서 회신은 B-1 라.에 입력"'
        return f'="→ 현금 증감 차이 "&{T("N(재_현금증감차이)")}&"원, 거래 미대사 "&N(재_현금미대사)&"건(B-1 가·다)"'
    if code in (113, 115, 211, 212, 222) and lead_cell.get(code, {}).get("B차이"):
        return f'="→ 표준 B 결산보정과 차이 "&{T("N(" + lead_cell[code]["B차이"] + ")")}&"원(리드 B 대사 차이·표준 B 결산보정)"'
    for codes_, k in ((dm.PRIN_A + (122, 123), "B2"), (dm.PRIN_L, "C1")):
        if code in codes_ and has(f"재_{k}_원금차이"):
            sh = "B-2" if k == "B2" else "C-1"
            return (f'="→ 증감표 기말 − A "&{T(f"N(재_{k}_원금차이)")}&"원, 이자 재계산 차이 "&{T(f"N(재_{k}_이자차이)")}'
                    f'&"원({sh})"')
    if (code in (132, 133, 141, 233, 237) or 412 <= code <= 418) and has("재_C1_IRS평가차이"):
        return f'="→ 스왑 공정가액 − A 파생상품 "&{T("N(재_C1_IRS평가차이)")}&"원, 정산 차이 "&{T("N(재_C1_IRS정산차이)")}&"원(C-1 나-2)"'
    for codes_, k, sh in ((dm.INC_CODES, "B2", "B-2"), (dm.EXP_CODES, "C1", "C-1")):
        if code in codes_ and has(f"재_{k}_이자차이"):
            ar = dm.AR_ROW.get(code)
            extra = f'&", 전기 대비 "&{T(f"분석적검토!F{ar}")}&"원"' if ar else ""
            return f'="→ 이자 재계산(당기 귀속) − A "&{T(f"N(재_{k}_이자차이)")}&"원({sh} 나.)"{extra}'
    if code == 603 and has("재_D1_수수료차이"):
        return f'="→ 수수료비용 구성 − A "&{T("N(재_D1_수수료차이)")}&"원(D-1)"'
    if code in dm.AR_ROW:
        q = dm.AR_ROW[code]
        return (f'="→ 전기 대비 "&{T(f"분석적검토!F{q}")}&"원 "&IF(분석적검토!H{q}="분석","- 분석 대상: "&분석적검토!J{q},'
                f'IF(분석적검토!H{q}="","- 유의적 증감 아님(분석적검토)","- "&분석적검토!H{q}))')
    return None

def _copy_styled(src, dst, r0=1):
    ""
    from copy import copy as _cp
    mr, mc = min(src.max_row, 2000), min(src.max_column, 80)
    for row in src.iter_rows(min_row=1, max_row=mr, max_col=mc):
        for c in row:
            if c.value in (None, "") and not c.has_style:
                continue
            d = _put(dst, r0 + c.row - 1, c.column, c.value) if c.value not in (None, "") else dst.cell(r0 + c.row - 1, c.column)
            if c.has_style and not (isinstance(c.value, str) and c.value.strip() in XL_ERR):
                d.font, d.fill, d.border = _cp(c.font), _cp(c.fill), _cp(c.border)
                d.alignment, d.number_format, d.protection = _cp(c.alignment), c.number_format, _cp(c.protection)
    for rng in src.merged_cells.ranges:
        if rng.max_row <= mr and rng.max_col <= mc:
            try:
                dst.merge_cells(start_row=rng.min_row + r0 - 1, start_column=rng.min_col, end_row=rng.max_row + r0 - 1,
                                end_column=rng.max_col)
            except Exception:
                pass
    for k, dim in src.column_dimensions.items():
        if dim.width:
            dst.column_dimensions[k].width = dim.width
    for k, dim in src.row_dimensions.items():
        if dim.height and k <= mr:
            dst.row_dimensions[k + r0 - 1].height = dim.height
    dst.sheet_view.showGridLines = False

def _paste(ws, rows, r0):
    for i, row in enumerate(rows):
        for c, v in enumerate(row[:60], 1):
            if v not in (None, ""):
                _put(ws, r0 + i, c, v)

def recalc(out):
    ""
    import xlcalc
    if xlcalc.backend() != "excel":
        import recalc_read
        return recalc_read.D(out, LEADS, LEAD_ROW0)
    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = __import__("xlcalc").excel_app()
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(os.path.abspath(out), UpdateLinks=0)
        xl.CalculateFullRebuild()
        xlcalc.safe_save(wb, out)
        v = wb.Worksheets("검증")
        checks = []
        for r in range(6, 19):
            k = v.Cells(r, 1).Value
            if not k:
                break
            checks.append((k, v.Cells(r, 2).Value, v.Cells(r, 3).Value))
        lead = {}
        for sheet in LEADS.values():
            ws = wb.Worksheets(sheet)
            r = LEAD_ROW0
            while isinstance(ws.Cells(r, 1).Value, float):
                lead[int(ws.Cells(r, 1).Value)] = (ws.Cells(r, 4).Value or 0, ws.Cells(r, 8).Value or 0)
                r += 1
        wb.Close(False)
    finally:
        __import__("xlcalc").excel_done(xl)
        pythoncom.CoUninitialize()
    return checks, lead

def _chart_mid():
    wb = openpyxl.load_workbook(os.path.join(STD, "표준계정", "표준계정과목표.xlsx"), data_only=True)
    out = {}
    for r in wb["표준계정과목표"].iter_rows(min_row=2, values_only=True):
        if r[0] is not None:
            out[int(r[0])] = (r[2], r[3])
    return out

def _same_lead(a, b):
    grp = lambda x: {"자산": "B", "부채": "C", "자본": "C", "수익": "D", "비용": "D"}.get(x)
    return grp(a) == grp(b)

def compare(R, lead):
    ""
    import convert_A
    mid = _chart_mid()
    a_fin, a_pre, a_pro, a_err, unmapped = defaultdict(float), defaultdict(float), defaultdict(float), set(), []
    for kind, L in R["author"].items():
        for name, code, p0, pr, dr, cr, fin in L["rows"]:
            if code is None:
                if p0 or fin:
                    unmapped.append(f"{L['sheet']}:{name} {fin:,.0f}")
                continue
            a_fin[code] += fin
            a_pre[code] += p0
            a_pro[code] += pr
            if min(abs(fin - (pr + dr - cr)), abs(fin - (pr - dr + cr))) > 0.5:
                a_err.add(code)
    contra = lambda c: convert_A.std_normal(c, mid.get(c, (None,))[0]) != ("차" if mid.get(c, ("",))[0] in ("자산", "비용") else "대")
    res, bad = OrderedDict((k, 0) for k in ("일치", "표시 부호", "계정 구분", "작성자 리드 계산 오류", "불일치")), []
    pend = []

    pl = lambda c: mid.get(c, (None,))[0] in ("수익", "비용")
    no_prev_pl = all(abs(lead.get(c, (0, 0))[0]) < 0.5 for c in lead if pl(c)) and any(abs(a_pre[c]) > 0.5 for c in a_pre if pl(c))
    if no_prev_pl:
        for c in list(a_pre):
            if pl(c):
                a_pre[c] = 0
        R.setdefault("memo", []).append("표준 A에 전기 손익 없음 - 손익 계정은 당기만 대조")
        res["전기 손익 미대조"] = 1
    for code in sorted(set(a_fin) | set(a_pre)):
        s_pre, s_fin = lead.get(code, (0, 0))
        ok = lambda a, s: abs(a - s) <= 0.5
        if ok(a_fin[code], s_fin) and ok(a_pre[code], s_pre):
            res["일치"] += 1
        elif code in a_err and ok(abs(a_pro[code]), abs(s_fin)) and ok(abs(a_pre[code]), abs(s_pre)):
            res["작성자 리드 계산 오류"] += 1
        elif ok(abs(a_fin[code]), abs(s_fin)) and ok(abs(a_pre[code]), abs(s_pre)):
            res["표시 부호"] += 1
        else:
            pend.append(code)
    groups = defaultdict(list)
    for code in pend:
        groups[mid.get(code, (None, None))].append(code)
    for g, codes in groups.items():
        allc = [c for c in lead if mid.get(c) == g]
        sgn = lambda c: -1 if contra(c) else 1
        a_sum = sum(abs(a_fin[c]) * sgn(c) if contra(c) else a_fin[c] for c in set(allc) | set(codes))
        s_sum = sum(lead.get(c, (0, 0))[1] * sgn(c) for c in set(allc) | set(codes))
        if abs(a_sum - s_sum) <= 0.5:
            res["계정 구분"] += len(codes)
            continue
        for c in codes:
            sp, sf = lead.get(c, (0, 0))
            kind = mid.get(c, (None,))[0]
            same_lead = [o for o in lead if o != c and _same_lead(mid.get(o, (None,))[0], kind) and (lead[o][0] or lead[o][1])
                         and o not in a_fin]
            hit = any(abs(abs(a_fin[c]) - abs(sf + k * lead[o][1])) <= 0.5 and abs(abs(a_pre[c]) - abs(sp + k * lead[o][0])) <= 0.5
                      for o in same_lead for k in (1, -1))
            if hit:
                res["계정 구분"] += 1
            else:
                res["불일치"] += 1
                bad.append((c, a_pre[c], sp, a_fin[c], sf))
    return res, bad, unmapped

if __name__ == "__main__":
    import warnings
    warnings.filterwarnings("ignore")
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    R = convert(a[0], a[1], opt("--spc") or "", opt("--b"), opt("--d"))
    checks, lead = recalc(a[1])
    for k, v, c in checks:
        print(f"  {c:3} {k}: {v}")
    if R["author"]:
        res, diffs, um = compare(R, lead)
        print(f"  작성자 D 대조: {dict(res)}, 매핑 안 된 계정 {len(um)}건, 감사절차 칸 {R['cells']}, 첨부 {R['attach']}")
        for x in diffs[:20]:
            print("   ", x)
        for x in um[:10]:
            print("    매핑 안 됨:", x)
