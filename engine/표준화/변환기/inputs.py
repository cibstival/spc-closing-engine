
""
import os, re, glob, datetime as dt

ROLES = [
    (r"실수|오류본|폐기|미사용", 6, "폐기·실수본"),
    (r"회신|송부|발송|원천징수|연결|사본|백업|(^|[\\/])old([\\/]|$)|구버전|날인", 5, "주고받은 사본"),
    (r"감사인\s*수정\s*후|수정후", 1, "감사인 수정 후"),
    (r"일반조서", 0, "작업본"),
    (r"회사\s*제시", 2, "원자료"),
]

NON_CLOSING = re.compile(r"(^|[\\/])연결([\\/]|$)|연결용|(^|[\\/])연결_?샘플|자금순환표")
EXCLUDE = re.compile(r"자동화버전|표준화버전|" + NON_CLOSING.pattern)
KIND = {
    "A": re.compile(r"^A[\s.\-_]|정산표|SPC표준조서|^WP[-_]|^\d*\.?\s*감사조서-|리드시트_.*투자신탁"),
    "B": re.compile(r"^B[\s.\-_]|결산보정|기말조정"),
    "D": re.compile(r"리드시트|^D[\s.\-_]|^C[\s.\-_]*조서"),
}

_PER_FILE = [
    re.compile(r"(?<!\d)(20[1-4]\d)[.\-_](0[1-9]|1[0-2])(?!\d)"),
    re.compile(r"\((\d\d)[.\-](0[1-9]|1[0-2])\)"),
]
_PER_DIR = [
    re.compile(r"(?<!\d)(20[1-4]\d)[.\-_](0[1-9]|1[0-2])(?!\d)"),
    re.compile(r"(?<![\d.])(\d\d)\.(0[1-9]|1[0-2])(?![\d.])"),
]
_QTR = re.compile(r"(?<!\d)(\d\d)\s*년\s*([1-4])\s*분기")
_WRITTEN = [
    re.compile(r"(?<!\d)(20[1-4]\d)(0[1-9]|1[0-2])([0-3]\d)"),
    re.compile(r"(?<!\d)([1-4]\d)(0[1-9]|1[0-2])([0-3]\d)(?!\d)"),
]

def lp(path):
    ""
    if os.name == "nt" and path and len(os.path.abspath(path)) >= 240 and not str(path).startswith("\\\\?\\"):
        return "\\\\?\\" + os.path.abspath(path)
    return path

def fsize(path, default=-1):
    try:
        return os.path.getsize(lp(path))
    except OSError:
        return default

def fmtime(path, default=0):
    try:
        return os.path.getmtime(lp(path))
    except OSError:
        return default

def _ym(y, m):
    y = int(y)
    return dt.date(y if y > 100 else 2000 + y, int(m), 1)

def rel(path, spc_dir):
    try:
        return os.path.relpath(path, spc_dir)
    except ValueError:
        return path

def period_of(path, spc_dir):
    ""
    b = os.path.splitext(os.path.basename(path))[0]
    for p in _PER_FILE:
        ms = list(p.finditer(b))
        if ms:
            m = ms[-1]
            return _ym(m.group(1), m.group(2)), "파일명"
    parts = rel(os.path.dirname(path), spc_dir).replace("\\", "/").split("/")
    for seg in reversed(parts):
        for p in _PER_DIR:
            ms = list(p.finditer(seg))
            if ms:
                return _ym(ms[-1].group(1), ms[-1].group(2)), f"폴더 '{seg}'"
        m = _QTR.search(seg)
        if m:
            return _ym(m.group(1), int(m.group(2)) * 3), f"폴더 '{seg}'"
    m = re.search(r"(?<!\d)(20[1-4]\d)(0[1-9]|1[0-2])([0-3]\d)(?!\d)", b)
    if m:
        return _ym(m.group(1), m.group(2)), "파일명(연월일)"
    if os.environ.get("SPC_GISU_DATES", "1") != "0":
        g = [x for x in _GISU.findall(b)] or [x for seg in reversed(parts) for x in _GISU.findall(seg)][:1]
        if g:
            f_ = gisu_to_date(spc_dir)
            if f_:
                d_ = f_(int(g[-1]))
                return dt.date(d_.year, d_.month, 1), f"기수 {g[-1]}기 → {d_:%Y.%m}"
    return None, "날짜 모름"

_GISU = re.compile(r"(\d{1,3})\s*기(?!간)")
_LOOSE_DATE = re.compile(r"(20\d\d)\.(\d{1,2})\.(\d{1,2})|\((\d\d)\.(\d\d)\)|(20\d\d)\.(\d{1,2})(?!\d)")
_GISU_CACHE = {}

def gisu_to_date(spc_dir):
    ""
    k = os.path.normpath(spc_dir)
    if k in _GISU_CACHE:
        return _GISU_CACHE[k]
    pairs, day = [], None
    for root_, dirs, files in os.walk(spc_dir):
        segs = rel(root_, spc_dir).replace("\\", "/").split("/")
        for nm in [None] + files:
            parts = segs + ([os.path.splitext(nm)[0]] if nm else [])
            gs = [x for part in parts for x in _GISU.findall(part)]
            dm = next((_LOOSE_DATE.search(part) for part in reversed(parts) if _LOOSE_DATE.search(part)), None)
            if not gs or not dm:
                continue
            if dm.group(1):
                y, mo, dd = int(dm.group(1)), int(dm.group(2)), int(dm.group(3))
                day = dd if dd not in (28, 29, 30, 31) else day
            elif dm.group(4):
                y, mo = 2000 + int(dm.group(4)), int(dm.group(5))
            else:
                y, mo = int(dm.group(6)), int(dm.group(7))
            if 1 <= mo <= 12:
                pairs.append((int(gs[-1]), y * 12 + mo - 1))
    pairs = sorted(set(pairs))
    f_ = None
    steps = sorted((b[1] - a[1]) / (b[0] - a[0]) for a, b in zip(pairs, pairs[1:]) if b[0] != a[0])
    if len(pairs) >= 2 and steps and round(steps[len(steps) // 2]) > 0:
        step = round(steps[len(steps) // 2])
        n0, m0 = pairs[-1]
        def f_(n, step=step, n0=n0, m0=m0, day=day):
            y, mo = divmod(m0 + (n - n0) * step, 12)
            nxt = dt.date(y + (mo + 1) // 12, (mo + 1) % 12 + 1, 1)
            e = nxt - dt.timedelta(days=1)
            return e.replace(day=min(day, e.day)) if day else e
    _GISU_CACHE[k] = f_
    return f_

def folder_period(path, spc_dir):
    ""
    parts = rel(os.path.dirname(path), spc_dir).replace("\\", "/").split("/")
    for seg in reversed(parts):
        for p in _PER_DIR:
            ms = list(p.finditer(seg))
            if ms:
                return _ym(ms[-1].group(1), ms[-1].group(2))
        m = _QTR.search(seg)
        if m:
            return _ym(m.group(1), int(m.group(2)) * 3)
    return None

def written_of(path):
    ""
    b = os.path.basename(path)
    for p in _WRITTEN:
        for m in p.finditer(b):
            try:
                y = int(m.group(1))
                return dt.date(y if y > 100 else 2000 + y, int(m.group(2)), int(m.group(3)))
            except ValueError:
                continue
    return None

def role_of(path, spc_dir):
    r = rel(path, spc_dir)
    for pat, rank, name in ROLES:
        if re.search(pat, r):
            return rank, name
    return 3, "기타"

def _files(spc_dir, exts=("*.xls*",)):
    out = []
    for e in exts:
        out += glob.glob(os.path.join(glob.escape(spc_dir), "**", e), recursive=True)
    return [f for f in out if not os.path.basename(f).startswith("~$") and not EXCLUDE.search(rel(f, spc_dir))]

def candidates(kind, spc_dir):
    ""
    out = []
    import 판단
    for f in _files(spc_dir):
        b = os.path.basename(f)
        if re.search(r"_[ABD]_표준\(|표준\(\d\d\.\d\d\)", b):
            continue
        by_name = bool(KIND[kind].search(b))
        J = None
        look = by_name or (b.lower().endswith((".xlsx", ".xlsm")) and not re.search(r"거래내역|원장|통장|잔액증명|자금판|입출금|명세|증빙|세금계산서", b)
                           and 20_000 < fsize(f) < 15_000_000)
        if kind in ("A", "B") and look and os.environ.get("SPC_JUDGE", "1") != "0":
            J = 판단.judge(f, need_period=not by_name or period_of(f, spc_dir)[0] is None)
            ck = {"WP": "A"}.get(J["종류"], J["종류"])
            if ck and ck != kind:
                continue
            if not by_name and ck != kind:
                continue
        elif not by_name:
            continue
        if J is None and not by_name:
            continue
        if kind == "A" and re.search(r"SPC표준조서", b) and os.environ.get("SPC_STDFORM_SHEET", "1") != "0":
            try:
                shs = [re.sub(r"\s", "", x) for x in 판단.sheets(f)]
                if shs and not any(re.search(r"정산표|분개|시산표|합계잔액|^BS$|재무상태", x) for x in shs):
                    continue
            except Exception:
                pass
        if kind == "B" and KIND["A"].search(b) and not KIND["B"].search(b.split("정산표")[0]):
            continue
        if kind == "D" and (KIND["A"].search(b) or KIND["B"].search(b)):
            continue
        per, src = period_of(f, spc_dir)
        if J and J.get("기간"):
            cp = dt.date.fromisoformat(J["기간"])
            if per is None:
                per, src = cp, f"내용({J['기간근거']})"
            elif cp != per and src != "파일명" and per.isoformat() not in (J.get("날짜들") or []):
                per, src = cp, f"내용({J['기간근거']}) - 폴더 기간과 다름"
        rank, role = role_of(f, spc_dir)
        warn = []
        if J and not by_name:
            warn.append(f"이름엔 표시 없음 - {J['종류근거']}")
        fp = folder_period(f, spc_dir)
        if per and fp and src == "파일명" and fp != per and kind in ("A", "B") and os.environ.get("SPC_NAME_DATE_TYPO", "1") != "0":
            try:
                J2 = J if (J and J.get("기간")) else 판단.judge(f, need_period=True)
                cp2 = dt.date.fromisoformat(J2["기간"]) if J2 and J2.get("기간") else None
                ds2 = J2.get("날짜들") or [] if J2 else []
                if cp2 == fp or (cp2 is None and fp.isoformat() in ds2 and per.isoformat() not in ds2):
                    warn.append(f"파일명 기간 {per:%Y.%m}은 오기로 봄 - 폴더 {fp:%Y.%m}·파일 안 결산일과 맞음")
                    per, src = fp, f"폴더(파일명 {per:%Y.%m} 오기)"
            except Exception:
                pass
        if per and fp and src == "파일명" and fp != per:
            warn.append(f"파일명 기간 {per:%Y.%m} ≠ 폴더 기간 {fp:%Y.%m}")
        try:
            mt, sz = fmtime(f), fsize(f, 0)
        except OSError:
            mt, sz = 0, 0
        out.append({"경로": f, "기간": per, "기간근거": src, "역할": role, "순위": rank, "수정시각": mt, "크기": sz,
                    "경고": warn})
    return out

def pick(kind, spc_dir, cutoff):
    ""
    want = dt.date(cutoff.year, cutoff.month, 1)
    cs = candidates(kind, spc_dir)
    same = [c for c in cs if c["기간"] == want]
    seen = {}

    key = lambda c: (c["순위"], bool(c["경고"]), -c["수정시각"])
    for c in sorted(same, key=key):
        k = (os.path.basename(c["경로"]), c["크기"])
        if k in seen:
            c["판정"], c["이유"] = "제외", f"사본({rel(seen[k]['경로'], spc_dir)}와 같은 파일)"
        else:
            seen[k] = c
    live = [c for c in same if "판정" not in c]
    if kind == "A" and len(live) > 1 and os.environ.get("SPC_A_NEED_CODES", "1") != "0":

        _ok = {id(c): a_has_codes(c["경로"]) is not False for c in live}
        if any(_ok.values()):
            key0 = key
            key = lambda c: (not _ok.get(id(c), True),) + tuple(key0(c))
    best = min(live, key=key) if live else None
    for c in cs:
        if c is best:
            c["판정"], c["이유"] = "선택", f"{c['역할']}" + (" · 같은 순위 중 최근 수정" if sum(
                1 for x in live if x["순위"] == c["순위"]) > 1 else "")
        elif "판정" not in c:
            if c["기간"] != want:
                c["판정"], c["이유"] = "제외", (f"다른 기간({c['기간']:%Y.%m})" if c["기간"] else "기간을 알 수 없음")
            else:
                c["판정"], c["이유"] = "제외", (f"순위 낮음({c['역할']})" if c["순위"] > best["순위"] else
                                             "파일명·폴더 기간 불일치(다른 기수 폴더의 사본)" if c["경고"] and not best["경고"] else
                                             "같은 순위의 이전 수정본")
    if best is None:
        before = sorted({c["기간"] for c in cs if c["기간"] and c["기간"] < want})
        if before:
            for c in cs:
                c.setdefault("이유", "")
            return None, cs + [{"경로": "", "기간": before[-1], "판정": "참고", "이유": f"해당 기간 없음 - 최근 {before[-1]:%Y.%m}",
                                "역할": "", "기간근거": "", "경고": []}]
    return (best["경로"] if best else None), cs

def periods(kind, spc_dir):
    return sorted({c["기간"] for c in candidates(kind, spc_dir) if c["기간"]})

def permanent(spc_dir):
    ""
    ds = []
    for d, _, _ in os.walk(spc_dir):
        if os.path.basename(d) == "영구조서" and not EXCLUDE.search(rel(d, spc_dir)):
            n = len(glob.glob(os.path.join(glob.escape(d), "**", "*.pdf"), recursive=True))
            ds.append((d, n))
    if not ds:
        return None, []
    best = max(ds, key=lambda x: (x[1], -len(x[0])))
    return best[0], ds

def pick_cash(hit, cutoff, spc_dir=None):
    ""
    cut = dt.date(cutoff.year, cutoff.month, cutoff.day)
    base = spc_dir or os.path.commonpath([os.path.dirname(f) for f in hit]) if hit else ""
    info = []
    seen = {}
    for f in sorted(hit, key=lambda f: (role_of(f, base)[0] if base else 3, len(f))):
        try:
            sz = fsize(f, 0)
        except OSError:
            sz = 0
        k = (os.path.basename(f), sz)
        d = written_of(f) or (period_of(f, base)[0] if base else None)
        if k in seen:
            info.append([f, d, "제외", f"사본({os.path.basename(os.path.dirname(seen[k]))} 폴더 것과 같은 파일)"])
            continue
        seen[k] = f
        info.append([f, d, None, None])
    live = [x for x in info if x[2] is None]
    before = [x for x in live if (x[1] or cut) <= cut]
    after = [x for x in live if x[1] and x[1] > cut]
    stale = False
    if before:
        best, ok = max(before, key=lambda x: (x[1] or dt.date(1900, 1, 1), -role_of(x[0], base)[0] if base else 0)), True

        if best[1] and (cut - best[1]).days > 75:
            soon = [x for x in after if (x[1] - cut).days <= 100]
            if soon:
                best, ok, stale = min(soon, key=lambda x: x[1]), True, True
    elif live:
        best, ok = min(live, key=lambda x: x[1] or dt.date(9999, 1, 1)), False
    else:
        return None, False, info
    for x in live:
        if x is best:
            x[2], x[3] = "선택", ("기준일 이전 자금판이 75일 넘게 오래됨 → 기준일 직후 받은 본" if stale else
                                 "기준일 이전 최신" if ok else "기준일 이전 파일 없음 → 가장 이른 이후 파일(생애 모델)")
        else:
            x[2], x[3] = "제외", ("기준일 이후 작성(다음 결산 자료)" if (x[1] or cut) > cut else
                                 "같은 작성일의 다른 본(크기 다름) - 원자료 폴더 것 사용" if x[1] == best[1] else "더 이전 작성본")
    return best[0], ok, info

def a_has_codes(path):
    ""
    try:
        if path.lower().endswith(".xls"):
            import xlrd
            names = xlrd.open_workbook(path, on_demand=True).sheet_names()
        else:
            import 판단
            names = 판단.sheets(path)
            if not names:
                import openpyxl
                wb = openpyxl.load_workbook(path, read_only=True)
                names = wb.sheetnames
                wb.close()
        return any("계정코드" in n.replace(" ", "") for n in names)
    except Exception:
        return None
