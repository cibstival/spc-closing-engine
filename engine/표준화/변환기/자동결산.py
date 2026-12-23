
""
from decimal import Decimal
import os, re, sys, io, json, glob, shutil, calendar, contextlib, statistics, traceback, zipfile, datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
nm = lambda s: re.sub(r"\s", "", str(s or ""))
spc_key = lambda s: re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|유한회사|\s", "", str(s or ""))

_orig_glob = glob.glob
_ROOTS = {}

def install_roots(spc_dir, extras):
    ""
    _ROOTS[os.path.normpath(spc_dir)] = [os.path.normpath(e) for e in extras if e and os.path.isdir(e)]

    def g(pathname, *a, **k):
        res = _orig_glob(pathname, *a, **k)
        p = str(pathname)
        for root, exs in _ROOTS.items():
            for pref in {glob.escape(root), root}:
                if p.startswith(pref) and (len(p) == len(pref) or p[len(pref)] in "/\\"):
                    for ex in exs:
                        res += _orig_glob(glob.escape(ex) + p[len(pref):], *a, **k)
                    break
        seen, out = set(), []
        for f in res:
            if f not in seen:
                seen.add(f); out.append(f)
        return out
    glob.glob = g

def month_end(y, m):
    return dt.datetime(y, m, calendar.monthrange(y, m)[1])

def add_m(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    return month_end(d.year + y, m + 1)

def tag(d):
    return f"{d:%y.%m}"

def cadence(spc_dir):
    ""
    import inputs
    ps = inputs.periods("A", spc_dir)[-6:]
    gaps = [(b.year - a.year) * 12 + b.month - a.month for a, b in zip(ps, ps[1:])]
    return int(statistics.median(gaps)) if gaps else 3

def _is_zip(f):
    try:
        import zipfile
        return zipfile.is_zipfile(f)
    except Exception:
        return False

def find_dsds(roots):
    ""
    import inputs
    out = []
    for root, author in roots:
        fs = _orig_glob(os.path.join(glob.escape(root), "**", "*.dsd"), recursive=True)
        fs += [f for f in _orig_glob(os.path.join(glob.escape(root), "**", "*.bak"), recursive=True)
               if re.search(r"\.dsd(\(\d+\))?\.bak$", f, re.I) and _is_zip(f)
               and not (os.environ.get("SPC_BAK_DUP", "1") != "0" and os.path.exists(re.sub(r"(\(\d+\))?\.bak$", "", f, flags=re.I)))]
        for f in fs:
            if re.search(r"복사본|변환|사본|\(\d\)\.dsd$", os.path.basename(f)):
                continue
            if inputs.EXCLUDE.search(inputs.rel(f, root)):
                continue
            p, _ = inputs.period_of(f, root)
            bp = _body_period(f) if os.environ.get("SPC_DSD_BODY_PERIOD", "1") != "0" else None
            if bp and bp != p:
                p = bp
            if p:
                out.append((p, f, author))
    return out

_BODY_P = {}

def _body_period(f):
    ""
    try:
        k = (f, os.path.getmtime(f))
    except OSError:
        return None
    if k not in _BODY_P:
        r = None
        try:
            with zipfile.ZipFile(f) as z:
                s = z.read("contents.xml").decode("utf8", "ignore")
            t = re.sub(r"<[^>]+>", " ", s)[:20000]
            m = re.search(r"(20\d\d)\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*(까지|현재)", t)
            if m and 1 <= int(m.group(2)) <= 12:
                r = dt.date(int(m.group(1)), int(m.group(2)), 1)
        except Exception:
            r = None
        _BODY_P[k] = r
    return _BODY_P[k]

PUBLIC = re.compile(r"(분기|반기|사업)보고서")

def dsd_kind(f):
    ""
    b = os.path.basename(f)
    if re.search(r"검토\s*보고서", b):
        return "검토"
    if re.search(r"감사\s*보고서", b):
        return "감사"
    if PUBLIC.search(b):
        return "공시"
    try:
        import zipfile
        t = zipfile.ZipFile(f).read("contents.xml").decode("utf-8", "ignore")[:20000]
        if re.search(r"검토\s*보고서", t):
            return "검토"
        if re.search(r"감사\s*보고서", t):
            return "감사"
        if re.search(r"(분기|반기|사업)\s*보고서", t):
            return "공시"
    except Exception:
        pass
    return "감사" if re.search(r"\d+\s*기", b) else None

def pick_dsd(dsds, want, kind):
    ""
    hits = [(a, _has_fs(f), __import__("inputs").fmtime(f), f) for p, f, a in dsds
            if p == dt.date(want.year, want.month, 1) and dsd_kind(f) == kind]
    return max(hits)[-1] if hits else None

_FS = {}

def _has_fs(f):
    ""
    if os.environ.get("SPC_PICK_FS", "1") == "0":
        return True
    if f not in _FS:
        try:
            with zipfile.ZipFile(f) as z:
                s = z.read("contents.xml").decode("utf8", "ignore")
            _FS[f] = ("재무상태표" in s) or s.count("<TABLE") >= 20
        except Exception:
            _FS[f] = False
    return _FS[f]

RECV = {}
MONTHS_HINT = {}

class Run:
    def __init__(self, spc_dir, inbox, work, log=print):
        import inputs, settings
        self.d, self.inbox, self.log = spc_dir, inbox, log
        self.name = os.path.basename(os.path.normpath(spc_dir))
        self.spc = spc_key(self.name)
        self.work = os.path.join(work, self.name)
        os.makedirs(self.work, exist_ok=True)
        install_roots(spc_dir, [inbox])
        self.S = settings.load(self.spc)

    def base(self, cut):
        import inputs
        gen = []
        for f in _orig_glob(os.path.join(glob.escape(self.work), "*", f"{self.spc}_A_생성(*).xlsx")):
            m = re.search(r"\((\d\d)\.(\d\d)\)", f)
            c_ = month_end(2000 + int(m.group(1)), int(m.group(2)))
            b_ = os.path.join(os.path.dirname(f), f"{self.spc}_B_표준({tag(c_)}).xlsx")
            if c_ < cut and os.path.exists(b_):
                gen.append((c_, "생성", f, b_))
        auth = []
        wp = {p for p in inputs.periods("A", self.d)
              if __import__("wp_adapt").is_wp(inputs.pick("A", self.d, month_end(p.year, p.month))[0])
              or p not in set(inputs.periods("B", self.d)) and __import__("wp_adapt").is_wp(self._cut_wp())}
        for p in sorted((set(inputs.periods("A", self.d)) & set(inputs.periods("B", self.d))) | wp):
            c_ = month_end(p.year, p.month)
            if c_ < cut:
                auth.append((c_, "작성자", None, None))
        if not gen and not auth and os.environ.get("SPC_A_ONLY_START", "1") != "0":

            for p in sorted(set(inputs.periods("A", self.d))):
                c_ = month_end(p.year, p.month)
                if c_ < cut:
                    auth.append((c_, "작성자", None, None))
            if auth:
                self.log(f"  작성자 B 없음 - 작성자 A만으로 출발({tag(auth[-1][0])}), B는 A·자금판으로 만듦(확인)")
                self._a_only = True
        ms = self.fy_hint()
        if ms and os.environ.get("SPC_START_MONTHS", "1") != "0" and any(c_.month in ms for c_, *_ in gen + auth):
            gen = [x for x in gen if x[0].month in ms]
            auth = [x for x in auth if x[0].month in ms]
        cands = sorted(gen + auth, key=lambda x: (x[0], x[1] == "작성자"))
        if not cands and os.environ.get("SPC_CHARTER_START", "1") != "0":
            try:
                import 설립출발
                r = 설립출발.build(self.d, os.path.join(self.work, "_기준", "설립"), self.spc)
            except Exception as e:
                r = None
                self.log(f"  정관 출발점 실패: {str(e)[:120]}")
            if r and r[0] < cut:
                E, a_, c = r
                self.log(f"  출발점 = 정관({c['파일']}): 설립 {c['설립일']}, 제1기 말 {c['1기말']}, 자본금 {c['자본금']}"
                         + (" / " + "; ".join(c["확인"]) if c["확인"] else ""))
                if not self.S.get("_file") and c.get("종료월"):
                    import settings
                    s2 = E + dt.timedelta(days=1)
                    e2 = settings.fy_ends({"사업연도": {"종료월": c["종료월"]}}, s2, s2 + dt.timedelta(days=400))[0]
                    S0 = {"사업연도": {"종료월": c["종료월"]},
                          "기수기준": {"기수": 2, "당기초": f"{s2:%Y-%m-%d}", "당기말": f"{e2:%Y-%m-%d}"},
                          "순이익처리": {"방식": "대손충당금"},
                          "_출처": f"정관 {c['파일']}", "_확인": c["확인"] + ["정관으로 만든 셋팅 초안 - 순이익처리는 대손충당금(순이익 0)으로 가정, 현금계정 등은 기본값", "예금이자 원천징수: 총액(이자수익 총액 + 선급법인세)으로 가정 - 작성자 관행이 순액이면 원천세.예금이자_총액화 false"]}
                    os.makedirs(settings.DIR, exist_ok=True)
                    json.dump(S0, open(os.path.join(settings.DIR, f"{self.spc}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
                    self.S = settings.load(self.spc)
                self._charter = c
                return E, "정관", a_, None
        if not cands and self._cut_wp() and not __import__("wp_adapt").is_wp(self._cut_wp()):
            self.log(f"  출발점 = 이번 결산 작성자 A({os.path.basename(self._cut_wp())}) - 전기 결산 없음(제1기), 기장 A로 D·DSD")
            self._first_ao = True
            return (cut, "작성자") + tuple(self.author_std(cut))
        if not cands and __import__("wp_adapt").is_wp(self._cut_wp()):
            self.log(f"  출발점 = 이번 결산 워크페이퍼({os.path.basename(self._cut_wp())}) - 전기 결산 없음(제1기)")
            return (cut, "작성자") + tuple(self.author_std(cut))
        if not cands:
            raise RuntimeError("출발점 없음: 기준일 전 작성자 A·B 결산이 SPC 폴더에 없음 - "
                               + ("대기(기장 A·B가 한 결산 이상 수집함에 쌓이면 자동)" if os.path.normpath(self.d) == os.path.normpath(self.inbox or "")
                                  else "첫 결산은 사람이 셋팅"))
        c_, kind, a_, b_ = cands[-1]
        if kind == "작성자":
            a_, b_ = self.author_std(c_)
        return c_, kind, a_, b_

    def _cut_wp(self):
        ""
        import inputs
        c_ = getattr(self, "_cut", None)
        return inputs.pick("A", self.d, c_)[0] if c_ else None

    def author_std(self, c_):
        ""
        import inputs, convert_A as ca, convert_B as cb
        out = os.path.join(self.work, "_기준", tag(c_))
        os.makedirs(out, exist_ok=True)
        a_ = os.path.join(out, f"{self.spc}_A_표준({tag(c_)}).xlsx")
        b_ = os.path.join(out, f"{self.spc}_B_표준({tag(c_)}).xlsx")
        src0 = inputs.pick("A", self.d, c_)[0]
        stale = lambda out_, src_: os.path.exists(out_) and src_ and os.path.exists(src_) and \
            os.environ.get("SPC_STD_REFRESH", "1") != "0" and os.path.getmtime(src_) > os.path.getmtime(out_)
        mk_ = a_ + ".src"
        if os.environ.get("SPC_STD_SRC_MARK", "1") != "0" and os.path.exists(a_) and src0:
            try:
                old_src = open(mk_, encoding="utf-8").read().strip()
            except OSError:
                old_src = ""
            if old_src != os.path.basename(src0):
                os.remove(a_)
                if os.path.exists(b_):
                    os.remove(b_)
                self.log(f"  {tag(c_)} 기준 A·B 다시 만듦: 캐시를 만든 원본({old_src or '기록 없음'})이 지금 고른 조서와 다름")
        import hashlib, glob as _gl
        eng_ = hashlib.md5(b"".join(open(f_, "rb").read() for f_ in sorted(_gl.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "*.py")))
                                     if re.match(r"(convert_[AB]|cash_readers|rd_\w+|read_model)\.py$", os.path.basename(f_)))).hexdigest()[:12]
        if os.environ.get("SPC_STD_ENGINE_MARK", "1") != "0" and os.path.exists(a_):
            try:
                old_eng = open(a_ + ".eng", encoding="utf-8").read().strip()
            except OSError:
                old_eng = ""
            if old_eng != eng_:
                os.remove(a_)
                if os.path.exists(b_):
                    os.remove(b_)
                self.log(f"  {tag(c_)} 기준 A·B 다시 만듦: 변환 코드가 바뀜({old_eng or '표시 없음'} → {eng_})")
        if stale(a_, src0):
            os.remove(a_)
            if os.path.exists(b_):
                os.remove(b_)
            self.log(f"  {tag(c_)} 기준 A·B 다시 만듦: 원본 조서가 더 새로움({os.path.basename(src0)})")
        src_b = inputs.pick("B", self.d, c_)[0]
        if stale(b_, src_b):
            os.remove(b_)
        if src0 and __import__("wp_adapt").is_wp(src0):
            import wp_adapt
            self.wp = True
            if not os.path.exists(a_):
                wp_adapt.adapt(src0, a_)
                open(mk_, "w", encoding="utf-8").write(os.path.basename(src0))
                open(a_ + ".eng", "w", encoding="utf-8").write(eng_)
            if not self.S.get("_file"):
                ms = MONTHS_HINT.get(self.spc) or wp_adapt.fiscal_months(self.d, [p for p, f, _ in find_dsds([(self.d, True)]) if dsd_kind(f) == "감사"])
                if ms:
                    self.S = dict(self.S, 사업연도={"종료월": ms})
            return a_, None
        if not os.path.exists(a_):
            src = src0
            with contextlib.redirect_stdout(io.StringIO()):
                ok = ca.verify(os.path.abspath(src), a_, self.spc)
            if not ok:
                raise RuntimeError(f"작성자 A 표준 변환 실패: {os.path.basename(src)}")
            if src:
                open(mk_, "w", encoding="utf-8").write(os.path.basename(src))
                open(a_ + ".eng", "w", encoding="utf-8").write(eng_)
        if not os.path.exists(b_):
            os.environ.pop("SPC_NO_AUTHOR", None)
            cb._AUTHOR.clear()
            with contextlib.redirect_stdout(io.StringIO()):
                cb.convert(self.d, c_, a_, b_, self.spc, inputs.permanent(self.d)[0])
            cb.recalc(b_)
        if not self.S.get("_file"):
            import settings, settings_draft
            spc, S = settings_draft.draft(a_, self.d, self.spc, b_, months_hint=MONTHS_HINT.get(self.spc))
            os.makedirs(settings.DIR, exist_ok=True)
            json.dump(S, open(os.path.join(settings.DIR, f"{self.spc}.json"), "w", encoding="utf-8"),
                      ensure_ascii=False, indent=2)
            self.S = settings.load(self.spc)
            self.log(f"  셋팅 초안 작성({tag(c_)} 결산 기준) - 확인 항목 {len(S.get('_확인', []))}개")
        return a_, b_

    def a_of(self, c_):
        ""
        import inputs, convert_A as ca
        g = os.path.join(self.work, tag(c_), f"{self.spc}_A_생성({tag(c_)}).xlsx")
        if os.path.exists(g):
            return g
        a_ = os.path.join(self.work, "_기준", tag(c_), f"{self.spc}_A_표준({tag(c_)}).xlsx")
        if os.path.exists(a_):
            return a_
        src = inputs.pick("A", self.d, c_)[0]
        if not src:
            return None
        os.makedirs(os.path.dirname(a_), exist_ok=True)
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                ok = ca.verify(os.path.abspath(src), a_, self.spc)
            return a_ if ok else None
        except Exception:
            return None

    def ready(self, cut):
        ""
        t = tag(cut)
        fs = [f for f in _orig_glob(os.path.join(glob.escape(self.inbox), "**", "*.*"), recursive=True)
              if re.search(rf"(^|[\\/]){re.escape(t)}([\\/]|$)", os.path.dirname(f))] if self.inbox else []
        try:
            import inputs
            want = dt.date(cut.year, cut.month, 1)
            seen = set(fs)
            for f in _orig_glob(os.path.join(glob.escape(self.d), "**", "*.*"), recursive=True):
                if f in seen or not re.search(r"자금|CF|비용표|월보|거래|입출금|통장", os.path.basename(f)):
                    continue
                if inputs.folder_period(f, self.d) == want and not inputs.EXCLUDE.search(inputs.rel(f, self.d)):
                    fs.append(f)
        except Exception:
            pass
        if os.environ.get("SPC_READY_REAL", "1") != "0":
            real = [f for f in fs if not re.search(r"법인세|환급|세금계산서|부속서류|원천징수|평가통지|평가명세", os.path.basename(f))]
        else:
            real = fs
        kinds = {k for f in real for k, pat in (("자금판", r"자금|CF|비용표|월보"), ("거래내역", r"거래|입출금|통장"))
                 if re.search(pat, os.path.basename(f))}
        if not kinds and self.inbox:
            for f in real:
                if os.path.normpath(f).startswith(os.path.normpath(self.inbox)):
                    d_ = os.path.relpath(os.path.dirname(f), self.inbox)
                    if re.search(r"자금판", d_):
                        kinds.add("자금판")
                    if re.search(r"거래내역", d_):
                        kinds.add("거래내역")
        return kinds, fs

    def step(self, prev, cut):
        ""
        import inputs, convert_B as cb, convert_A as ca, gen_A, convert_D as cd, gen_dsd
        t = tag(cut)
        out = os.path.join(self.work, t)
        os.makedirs(out, exist_ok=True)
        R = {"기준일": cut, "폴더": out, "출발": f"{tag(prev[0])} {prev[1]}", "확인": [], "파일": {}}
        if self.S.get("_확인") and not self.S.get("_확인완료"):
            R["확인"] += [f"셋팅 초안({self.S.get('_출처') or '자동'}) 미확인 - {x}" for x in self.S["_확인"]] + \
                [f"셋팅 확인 후 {os.path.basename(self.S.get('_file') or '')}에 \"_확인완료\": true 를 넣으면 이 알림이 사라짐"]
        if not getattr(self, "_ao", False) and len(prev) > 2 and prev[2] and os.path.exists(prev[2]):
            import 판단
            bad = "_WP" in 판단.sheets(prev[2])
            if not bad:
                try:
                    gen_A.read_A(prev[2])
                except ValueError as e:
                    bad = True
                    self.log(f"  출발 A를 읽을 수 없음: {str(e)[:120]}")
            if bad:
                if inputs.pick("A", self.d, cut)[0]:
                    self._ao = True
                    R["확인"].append(f"출발 {tag(prev[0])} 조서가 워크페이퍼 꼴이라 자금판 생성 대신 이번 결산 작성자 조서로 D·DSD")
                elif "_WP" in 판단.sheets(prev[2]) and os.environ.get("SPC_WP_ROLL", "1") != "0":

                    self._ao = True
                    self._wp_roll = prev[2]
                    self.log(f"  직전 조서 넘김: {tag(prev[0])} 워크페이퍼 사본을 {tag(cut)} A로(이번 결산 조서 없음 - 롤포워드 필요)")
                    R["확인"].append(f"[확인] 직전 조서 넘김: 이번 결산 조서가 없어 {tag(prev[0])} 워크페이퍼 사본을 A로 씀 - 숫자는 직전 결산 값(롤포워드 필요: 운용사 재무제표·결산자료로 갱신)")
                else:
                    R["확인"].append(f"[확인] 출발 {tag(prev[0])} 조서가 워크페이퍼·비표준 꼴 - 자금판으로 이어 만든 값은 신뢰도 낮음({tag(cut)} 작성자 조서가 오면 그것으로 다시)")
        if getattr(self, "_ao", False):
            if getattr(self, "_wp_roll", None):
                d_ = os.path.join(self.work, "_기준", tag(cut))
                os.makedirs(d_, exist_ok=True)
                a_, b_ = os.path.join(d_, f"{self.spc}_A_표준({tag(cut)}).xlsx"), None
                wr = {"성공": False, "이유": ""}
                if os.environ.get("SPC_WP_CLIENT", "1") != "0":
                    try:
                        import wp_roll
                        wp_ = os.path.join(out, f"{self.spc}_WP_생성({t}).xlsx")
                        src_ = inputs.pick("A", self.d, prev[0])[0]
                        wr = wp_roll.make(src_ or self._wp_roll, [self.d], wp_, prev[0], cut)
                        if wr["성공"]:
                            import wp_adapt
                            wp_adapt.adapt(wp_, a_)
                            if not self.S.get("_file"):
                                ms = MONTHS_HINT.get(self.spc) or wp_adapt.fiscal_months(self.d, [p for p, f, _ in find_dsds([(self.d, True)]) if dsd_kind(f) == "감사"])
                                if ms:
                                    self.S = dict(self.S, 사업연도={"종료월": ms})
                    except Exception as e:
                        wr = {"성공": False, "이유": f"{type(e).__name__}: {str(e)[:100]}"}
                stale = [x for x in R["확인"] if x.startswith("[확인] 직전 조서 넘김")]
                if wr["성공"]:
                    R["확인"] = [x for x in R["확인"] if x not in stale]
                    R["확인"].append(f"직전 조서({tag(prev[0])})를 이번 결산 회사제시 재무제표로 넘겨 A를 만듦: 분개 {wr['분개']}건, 재무상태표·손익계산서 금액 전부 회사제시와 같음")
                    for x in wr["못 옮긴 칸"][:8]:
                        R["확인"].append(f"[확인] 조서 넘김에서 직전 값 그대로인 칸: {x}")
                    self.log(f"  조서 넘김 완료: 분개 {wr['분개']}건, 회사제시와 금액 일치")
                else:
                    shutil.copyfile(self._wp_roll, a_)
                    if wr["이유"]:
                        R["확인"].append(f"[확인] 조서 넘김 못 함: {wr['이유'][:300]}")
                    self.log(f"  조서 넘김 못 함: {wr['이유'][:200]}")
                open(a_ + ".src", "w", encoding="utf-8").write("직전 조서 넘김:" + os.path.basename(self._wp_roll))
                self.wp = True
                rev = {"A": a_, "B": None, "원본": "직전 조서 넘김: " + os.path.basename(self._wp_roll), "차이": []}
                R.update({"기장A": rev, "기수": None, "순이익": None, "보고": []})
                if wr["성공"]:
                    R["파일"]["WP"] = wp_
                else:
                    R["직전조서넘김"] = os.path.basename(self._wp_roll)
                self._ao, self._wp_roll = False, None
            else:
                a_, b_ = self.author_std(cut)
                rev = {"A": a_, "B": b_, "원본": os.path.basename(inputs.pick("A", self.d, cut)[0]), "차이": []}
                R.update({"기장A": rev, "기수": None, "순이익": None, "보고": []})
                R["확인"].insert(0, "워크페이퍼 조서(리츠·펀드)로 D·DSD를 만듦(자금판 생성 A 없음 - 순이익·기수는 조서 값)" if getattr(self, "wp", False)
                                 else "자금판·거래내역이 없어 기장 A로만 D·DSD를 만듦(자금판 생성 A와의 대사 생략)")
            try:
                if getattr(self, "wp", False):
                    raise StopIteration
                import convert_A as _ca
                with contextlib.redirect_stdout(io.StringIO()):
                    _, checks, overall, _, _, _ = _ca.recalc_and_read(os.path.abspath(a_), list(_ca.load_chart()[0]))
                R["A검증"] = overall
                R["A검증상세"] = [f"{k}: {v} {c}" for k, v, c in checks if c not in ("OK", None)]
            except StopIteration:
                R["A검증"] = "생략(워크페이퍼)"
            except Exception as e:
                R["확인"].append(f"기장 A 균형 검증 실패: {str(e)[:100]}")
            R["파일"].update({"A": a_, "B": b_})
            return self.finish(R, out, t, cut, a_, b_, rev, a_, b_)
        b = os.path.join(out, f"{self.spc}_B_표준({t}).xlsx")
        self._ensure_period(prev, R)
        self.log(f"  {t} B 시작 {dt.datetime.now():%H:%M:%S}")
        os.environ["SPC_NO_AUTHOR"] = "1"
        cb._AUTHOR.clear()
        cb.STALE.clear() if hasattr(cb, "STALE") else None
        if len(prev) > 2 and prev[2] and os.path.exists(str(prev[2])):
            os.environ["SPC_B_LOANCHK_A"] = os.path.abspath(prev[2])
        else:
            os.environ.pop("SPC_B_LOANCHK_A", None)
        import faulthandler
        _dump = open(os.path.join(self.work, "_멈춤추적.txt"), "a", encoding="utf-8")
        _dump.write(f"\n== {self.spc} {t} B {dt.datetime.now():%Y-%m-%d %H:%M:%S}\n"); _dump.flush()

        try:
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                cb.convert(self.d, cut, None, b, self.spc, inputs.permanent(self.d)[0])
            cb.recalc(b)
        finally:
            _dump.close()
            os.environ.pop("SPC_NO_AUTHOR", None)
            os.environ.pop("SPC_B_LOANCHK_A", None)
        if os.environ.get("SPC_CONTRACT_CHECK", "1") != "0":
            try:
                import contract_check
                diff = contract_check.check(self.d, b)
                try:
                    import contract_fee
                    diff += contract_fee.check(self.d, b)
                except Exception as e:
                    R["확인"].append(f"수수료 약정 대조 실패: {str(e)[:80]}")
                R["약정서대조"] = diff

                R.setdefault("참고", []).extend([f"약정서와 다름(B를 따름) - {k} {it}: B {bv} / 약정서 {cv} ({f[:40]})" for k, it, bv, cv, f in diff][:10])
            except Exception as e:
                R["확인"].append(f"약정서 대조 실패: {str(e)[:100]}")
        R["확인"] += [f"B: {x}" for x in getattr(cb, "STALE", [])]
        R["확인"] += [f"B: {l.strip()}" for l in buf.getvalue().splitlines() if re.search(r"확인|입력 필요|못 찾", l)][:15]
        R["파일"]["B"] = b
        try:
            import openpyxl as _ox
            _wb = _ox.load_workbook(b, read_only=True, data_only=True)
            if "검증" in _wb.sheetnames:
                R["확인"] += [f"B: {r[1]}" for r in _wb["검증"].iter_rows(values_only=True)
                             if r and r[0] == "메모" and len(r) > 1 and r[1] and "확인" in str(r[1])][:5]
            _wb.close()
        except Exception:
            pass
        g = os.path.join(out, f"{self.spc}_A_생성({t}).xlsx")
        self.log(f"  {t} A 시작 {dt.datetime.now():%H:%M:%S}")
        groups, opening, meta, rep, P, std = gen_A.generate(prev[2], b, cut, prev[3], spc_dir=self.d, spc=self.spc)
        if meta.get("interim"):
            meta["전년동기A"] = self.a_of(add_m(cut, -self.fy_len())) or (self.a_of(add_m(cut, -12)) if self.fy_len() != 12 else None)
        gen_A.write(g, groups, opening, meta, P, std)
        with contextlib.redirect_stdout(io.StringIO()):
            close, checks, overall, ni, _, _ = ca.recalc_and_read(os.path.abspath(g), list(std))
        R["A검증"] = overall
        R["A검증상세"] = [f"{k}: {v} {c}" for k, v, c in checks if c not in ("OK", None)]
        R["확인"] += [x for x in rep if x.startswith(("입력 필요", "확인"))] + meta.get("확인", [])
        R["보고"] = [x for x in rep if not x.startswith(("입력 필요", "확인"))]
        R["순이익"] = ni
        R["기수"] = meta["기수"]
        R["파일"]["A"] = g
        if os.environ.get("SPC_B_LINK_A", "1") != "0":
            try:
                fee_ = next((float(m_.group(1).replace(",", "")) for x in rep for m_ in [re.search(r"([\d,]+) = max\(0, 기초 이익잉여금", str(x))] if m_), None)
                if fee_ is not None and os.environ.get("SPC_AD_FEE_NET", "1") != "0":
                    try:
                        import openpyxl as _ox2
                        ws_ = _ox2.load_workbook(g, data_only=True)["분개"]
                        rows_ = list(ws_.iter_rows(values_only=True))
                        kisu_ = max((r_[0] for r_ in rows_ if r_ and isinstance(r_[0], (int, float))), default=None)
                        net_ = 0.0
                        hit_ = False
                        for r_ in rows_:
                            if r_ and len(r_) >= 11 and r_[0] == kisu_ and r_[2] == 603 and r_[6] == 211 and "추가" in str(r_[10] or ""):
                                net_ += float(r_[4] or 0)
                                hit_ = True
                        if hit_:
                            fee_ = net_
                    except Exception:
                        pass
                self._a_gen_path = g
                R["확인"] += self._b_link_a(b, close, std, fee_, meta.get("B제외") or [])
            except Exception as e:
                if "Excel" in str(e) or type(e).__name__ == "com_error":
                    raise RuntimeError(f"B 결산보정 A 연결 중 Excel 오류 - 결과 안 만듦(다시 돌릴 것): {str(e)[:80]}")
                R["확인"].append(f"B 결산보정 A 연결 실패: {str(e)[:80]}")
        R["변동"] = self.movement(prev[2], g)

        rev = self.author_review(cut, g)
        if rev:
            R["기장A"] = rev
            if rev["차이"]:
                R["확인"].insert(0, f"기장 A와 자금판 생성 A가 다른 계정 {len(rev['차이'])}개 - 검토요약 '기장 A 대사' 참고")
            ga, gb = rev["A"], rev["B"]
        else:
            ga, gb = g, b
            if getattr(self, "_author_fail", None):
                R["확인"].insert(0, f"작성자 A가 있으나 표준 변환 실패 - 생성 A로 만듦(정확도 낮을 수 있음): {self._author_fail}")
        return self.finish(R, out, t, cut, ga, gb, rev, g, b)

    def finish(self, R, out, t, cut, ga, gb, rev, g, b):
        ""
        import convert_D as cd, gen_dsd
        if R.get("A검증") is None and getattr(self, "wp", False):
            R["A검증"] = "생략(워크페이퍼)"
        d_ = os.path.join(out, f"{self.spc}_D_표준({t}).xlsx")
        self.log(f"  {t} D 시작 {dt.datetime.now():%H:%M:%S}")
        _no_tb = False
        if getattr(self, "wp", False) and os.environ.get("SPC_D_WP_SKIP", "1") != "0":
            try:
                import openpyxl as _ox
                _w = _ox.load_workbook(ga, read_only=True)
                _no_tb = "정산표" not in _w.sheetnames
                _w.close()
            except Exception:
                pass
        if _no_tb:
            R["확인"].append("D 생략 - 조서에 정산표(계정별 시산표)가 없는 펀드 워크페이퍼: 리드시트는 조서 그대로(원본 조서 참고)")
        else:
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    cd.convert(ga, d_, self.spc, gb, None)
                    cd.recalc(d_)
                R["파일"]["D"] = d_
            except Exception as e:
                if "Excel" in str(e) or type(e).__name__ == "com_error":
                    raise RuntimeError(f"D 만드는 중 Excel 오류 - 결과 안 만듦(다시 돌릴 것): {str(e)[:100]}")
                R["확인"].append(f"D 생성 실패 {e!r}"[:150])
        if os.environ.get("SPC_DERIV_CHECK", "1") != "0" and not getattr(self, "wp", False):
            try:
                import gen_A as _ga, convert_A as _cA
                tb_ = _ga.read_A(ga)["tb"]
                chart_ = _cA.load_chart()[0]
                dv_ = [c for c, v in tb_.items() if re.search(r"파생상품|이자율스왑", str((chart_.get(c) or {}).get("name") or ""))
                       and any(abs(v.get(k) or 0) >= 1 for k in ("기말잔액", "기초잔액", "전기금액"))]
                if dv_:

                    v_, f_, how_ = None, None, None
                    try:
                        import rd_derivative as rdv
                        v_, f_, how_ = rdv.find(self.d, cut.date() if isinstance(cut, dt.datetime) else cut)
                    except Exception:
                        pass
                    net_ = sum((tb_[c].get("기말잔액") or 0) * (-1 if "부채" in str((chart_.get(c) or {}).get("name") or "") else 1) for c in dv_
                               if re.search(r"자산|부채", str((chart_.get(c) or {}).get("name") or "")))
                    if v_ is not None and abs(v_ - net_) <= 1:
                        R.setdefault("참고", []).append(f"파생상품 평가액 {net_:,.0f} = 평가통지({os.path.basename(str(f_))}) - 일치")
                    elif v_ is not None:
                        R["확인"].append(f"[확인] 파생상품 평가액: A {net_:,.0f} / 평가통지 {v_:,.0f}({os.path.basename(str(f_))}) - 차이 {net_ - v_:,.0f}")
                    else:
                        R["확인"].append(f"[확인] 파생상품 평가액 {net_:,.0f}: 결산일 평가통지를 폴더에서 찾지 못함 (계정 {', '.join(str(c) for c in dv_[:4])})")
            except Exception:
                pass

        self.log(f"  {t} DSD 시작 {dt.datetime.now():%H:%M:%S}")
        fy = cut.month in self.S["사업연도"]["종료월"]
        os.environ.pop("SPC_INT_BS_FROM_A", None)
        dsds = find_dsds([(self.d, True), (self.work, False)] + ([(self.inbox, True)] if self.inbox and os.path.isdir(self.inbox)
                                                                and os.path.normpath(self.inbox) != os.path.normpath(self.d) else []))
        if fy:
            prior = pick_dsd(dsds, add_m(cut, -self.cad()) if self.fy_quarterly() else self.prev_fy_end(cut), "감사")
            prior_bs = None
        else:
            prior = pick_dsd(dsds, add_m(cut, -self.fy_len()), "검토") if os.environ.get("SPC_FORCE_SAMEFY") != "1" else None
            if self.fy_len() == 6 and prior and os.environ.get("SPC_INT_BS_FROM_A6", "0") == "1":
                os.environ["SPC_INT_BS_FROM_A"] = "1"
            else:
                os.environ.pop("SPC_INT_BS_FROM_A", None)
            if not prior and self.fy_len() != 12 and os.environ.get("SPC_FORCE_SAMEFY") != "1":
                prior = pick_dsd(dsds, add_m(cut, -12), "검토")
            prior_bs = pick_dsd(dsds, self.prev_fy_end(cut), "감사")
        if (prior or prior_bs) and os.environ.get("SPC_FOREIGN_PRIOR", "1") != "0":

            try:
                import gen_dsd
                info_ = gen_dsd.Pool(ga).info
                if int(info_.get("당기 기수") or 0) == 1 and info_.get("당기초"):
                    st_ = info_["당기초"].strftime("%Y%m%d")
                    for nm_ in ("prior", "prior_bs"):
                        f_ = locals()[nm_]
                        if not f_:
                            continue
                        import zipfile as _zf
                        m_ = re.search(r'AUNIT="PERIODTO" AUNITVALUE="(\d{8})"', _zf.ZipFile(f_).read("contents.xml").decode("utf-8", "ignore"))
                        if m_ and m_.group(1) < st_:
                            self._folder_tpl = f_
                            R.setdefault("확인", []).insert(0, f"[확인] 이 SPC 폴더의 {os.path.basename(f_)}는 기간이 이 법인 설립 전이라 다른 법인 보고서로 보고 첫 보고서 서식으로 씀")
                            if nm_ == "prior":
                                prior = None
                            else:
                                prior_bs = None
            except Exception as e_:
                self.log(f"  [확인] 다른 법인 보고서 검사 건너뜀: {str(e_)[:80]}")
        samefy = False
        if not fy and not prior and prior_bs and os.environ.get("SPC_INTERIM_SAMEFY", "0") == "1":

            fy0 = self.prev_fy_end(cut)
            c0, f0 = dt.date(cut.year, cut.month, 1), dt.date(fy0.year, fy0.month, 1)
            hits = sorted(((p_, a_, __import__("inputs").fmtime(f_), f_) for p_, f_, a_ in dsds
                           if f0 < p_ < c0 and dsd_kind(f_) == "검토"), reverse=True)
            if hits:
                prior, samefy = hits[0][3], True
                R["확인"].append(f"[확인] 전년 같은 기간 검토보고서가 없어 같은 사업연도 직전 검토보고서({hits[0][0]:%Y.%m})를 바탕으로 만듦 - "
                                f"전기(전년 같은 기간) 손익·현금흐름 등 기간형 비교 칸은 비워 둠: 전년 같은 기간 자료로 채울 것")
        if not prior and os.environ.get("SPC_BASE_DIAG", "1") != "0":
            want_ = (add_m(cut, -self.cad()) if self.fy_quarterly() else self.prev_fy_end(cut)) if fy else add_m(cut, -self.fy_len())
            near_ = sorted(((p_, dsd_kind(f_)) for p_, f_, a_ in dsds if abs((p_.year - want_.year) * 12 + p_.month - want_.month) <= 6), key=lambda x: x[0])
            msg_ = (f"기준 보고서 찾기: 찾는 기간 {want_:%Y.%m}·{'감사' if fy else '검토'}, 사업연도 종료월 {self.S['사업연도']['종료월']}, "
                    f"근처 DSD {', '.join(f'{p_:%Y.%m} {k_}' for p_, k_ in near_[:8]) or '없음'} (전체 {len(dsds)}개)")
            self.log("  " + msg_)
            R["확인"].append(msg_)
        if prior and (fy or prior_bs):
            o = os.path.join(out, f"{self.spc}({cut:%Y.%m})_{'감사보고서' if fy else '검토보고서'}_자동.dsd")
            import inputs as _inp
            src_a = _inp.pick("A", self.d, cut)[0] if rev else None
            if src_a and not __import__("wp_adapt").is_wp(src_a):
                os.environ["SPC_BLOCK_SRC"] = src_a

            if not fy and os.environ.get("SPC_INTERIM_RELABEL_FORCE") is None:
                follow, why = self._habit_relabel(dsds, cut, prior)
                os.environ["SPC_INTERIM_RELABEL"] = "1" if follow else "0"
                R["확인"].append(f"반기 줄 이름: {'직전 연차 이름을 따름' if follow else '전년 반기 이름 유지'} - {why}")
            try:
                G = gen_dsd.Gen(prior, ga, None, prior_bs=prior_bs)
                G.samefy = samefy
                try:
                    G.src_a = self._cut_wp()
                except Exception:
                    G.src_a = None
                G.is_annual = bool(fy)
                G.spc_dir = self.d
                try:
                    import inputs as _i2
                    pp = max((p for p, f, a in dsds if f == prior), default=None)
                    newer = sorted(((p, a, _i2.fmtime(f), f) for p, f, a in dsds
                                    if pp and pp < p < dt.date(cut.year, cut.month, 1) and f != prior), reverse=True)
                    G.recent_dsd = newer[0][3] if newer else None
                    if not fy:
                        pq_ = add_m(cut, -3)
                        G.q1 = pq_.month in self.S["사업연도"]["종료월"]
                        hit_ = sorted(((a, _i2.fmtime(f), f) for p, f, a in dsds if p == dt.date(pq_.year, pq_.month, 1)
                                       and dsd_kind(f) in ("검토", "감사")), reverse=True)
                        G.prevq_dsd = hit_[0][2] if hit_ else None
                except Exception:
                    G.recent_dsd = None
                _b = (_inp.pick("B", self.inbox, cut)[0] if self.inbox and os.path.isdir(self.inbox) else None) or _inp.pick("B", self.d, cut)[0]
                if _b:
                    os.environ["SPC_SRC_B"] = _b
                else:
                    os.environ.pop("SPC_SRC_B", None)
                G.run()
            except Exception as e:
                R["DSD없음"] = f"DSD 생성 오류: {e!r}"[:120]
                R["확인"].append(R["DSD없음"])
                return R, ((cut, "작성자", rev["A"], rev["B"]) if rev else (cut, "생성", g, b))
            finally:
                os.environ.pop("SPC_BLOCK_SRC", None)
            G.save(o)
            if os.environ.get("SPC_WP_OVERLAY", "1") != "0":
                try:
                    import wp_overlay
                    lg_ = []
                    if wp_overlay.overlay(o, ga, lg_):
                        G.issues += ["[정리] " + x for x in lg_]
                    lg_ = []
                    if not getattr(self, "wp", False) and wp_overlay.bond_discount(o, ga, lg_):
                        G.issues += ["[정리] " + x for x in lg_]
                except Exception as e:
                    R["확인"].append(f"조서 주석 대조 실패: {str(e)[:80]}")
            R["파일"]["DSD"] = o
            try:
                import glob as _g, 판단 as _pd
                bs_ = sorted((f for f in _g.glob(os.path.join(_g.escape(self.d), "**", "*.xls*"), recursive=True)
                              if re.search(r"(^|[\\/])B[.\s]|결산보정|기말조정", f) and not os.path.basename(f).startswith("~$")),
                             key=lambda f: os.path.getmtime(f))
                if bs_:
                    sh_ = _pd.sheets(bs_[-1])
                    k_ = next((i for i, x in enumerate(sh_) if "회생" in x), None)
                    if k_ is not None:
                        names = [x for x in sh_[k_ + 1:] if not re.search(r"조서|명세|검토|표|이자|수수료|비용", x)][:12]
                        R["확인"].append(f"[확인] 직전 B에 회생 기초자산 시트({', '.join(names) or '목록 없음'}): 회생계획 인가 전이라도 건전성 '추정손실'·대손설정률 75%(U1), 그 업체 미수이자는 미수수익 계산에서 뺌(U2) - 반영 확인")
            except Exception:
                pass
            try:
                import verify_dsd
                ref_ = prior if fy else prior_bs
                chk = verify_dsd.check(o) + verify_dsd.check_notes(o) + verify_dsd.check_review(o)
                try:
                    if ref_ and os.path.exists(ref_):
                        chk += verify_dsd.check_prior(o, ref_, annual=fy)
                except Exception:
                    pass
                fmt_ = lambda x: f"{x:,.0f}" if isinstance(x, (int, float, Decimal)) else str(x)
                rv = [v_ for v_ in chk if re.match(r"R\d", str(v_[5]))]
                for v_ in [x for x in chk if x not in rv][:10]:
                    R["확인"].append("[검산] 표%d %s 열%d: 항목 합 %s / 적힌 값 %s - %s" % (v_[0], v_[1], v_[2], fmt_(v_[3]), fmt_(v_[4]), v_[5]))
                for v_ in rv[:15]:
                    R["확인"].append("[검산] 표%d %s 열%d: 바르게 %s / 지금 %s - %s" % (v_[0], v_[1], v_[2], fmt_(v_[3]), fmt_(v_[4]), v_[5]))
                try:
                    if prior and os.path.exists(prior) and os.environ.get("SPC_CHECK_MISSING", "1") != "0":
                        for k_, m_ in verify_dsd.check_missing(o, prior)[:15]:
                            R["확인"].append(f"[빠짐] {k_}: {m_}")
                except Exception as e:
                    R["확인"].append(f"[빠짐] 대조 실패: {str(e)[:60]}")
            except Exception as e:
                R["확인"].append(f"검산 실패: {str(e)[:80]}")
            R["DSD"] = {"직전": os.path.basename(prior), "연차": os.path.basename(prior_bs) if prior_bs else None,
                        "통계": dict(G.stats), "확인": [x for x in G.issues if "[진단]" in x] + [x for x in G.issues if "[확인]" in x and "[진단]" not in x]}
            try:
                with open(os.path.join(out, "엔진_전체줄.txt"), "w", encoding="utf-8") as f_:
                    f_.write("\n".join(str(x) for x in G.issues))
            except Exception:
                pass
        elif (setattr(self, "_sib_ga", ga) or True) and os.environ.get("SPC_SIBLING_DSD", "1") != "0" and self._sibling_template("감사" if fy else "검토") \
                and (fy or (not prior and (not prior_bs or os.environ.get("SPC_SIBLING_INTERIM_ANNUAL", "1") != "0") and os.environ.get("SPC_SIBLING_INTERIM", "1") != "0")):
            tpl = self._sibling_template("감사" if fy else "검토")
            o = os.path.join(out, f"{self.spc}({cut:%Y.%m})_{'감사보고서' if fy else '검토보고서'}_자동(서식초안).dsd")
            hyb_ = own_ = None
            if fy and os.environ.get("SPC_DSD_HYBRID", "1") != "0" and not getattr(self, "_folder_tpl", None) and not getattr(self, "wp", False):

                try:
                    import dsd_hybrid, tempfile
                    cs_ = sorted(((p, _has_fs(f), a, f) for p, f, a in dsds if dsd_kind(f) == "검토" and dt.date((cut - dt.timedelta(days=330)).year, (cut - dt.timedelta(days=330)).month, 1) <= p < dt.date(cut.year, cut.month, 1)))
                    own_ = next((c_[-1] for c_ in reversed(cs_) if c_[1]), None)
                    if own_:
                        hyb_ = dsd_hybrid.make(tpl, own_, os.path.join(tempfile.mkdtemp(prefix="spc_hyb_"), os.path.basename(tpl)))
                except Exception as e:
                    R["확인"].append(f"자기 검토보고서 주석 옮기기 실패: {str(e)[:80]}")
            G = gen_dsd.Gen(hyb_ or tpl, ga, None, sibling=True)
            G.sib_family = bool(self.S.get("서식_같은구조")) or bool(getattr(self, "_folder_tpl", None) and tpl == self._folder_tpl)
            G.sib_mask_names = list(self.S.get("서식_바꿀_이름") or [])
            try:
                G.src_a = self._cut_wp()
            except Exception:
                G.src_a = None
            G.is_annual = bool(fy)
            G.tpl_after = bool(getattr(self, "_tpl_after", False))
            G.spc_dir = self.d
            G.b_path = gb
            G.donors = [f for f in (getattr(self, "_tpl_cands", None) or []) if f != tpl][:15]
            if G.sib_family or getattr(self, "_folder_tpl", None):
                G.donors = []
            G.run()
            cands_ = getattr(self, "_tpl_cands", None) or []
            G.issues.insert(0, f"[진단] 서식(첫 보고서) = {os.path.basename(tpl)[:60]} · 후보 {len(cands_)}개 · 점수 {getattr(self, '_tpl_scores', '')}"[:400])
            G.save(o)
            if os.environ.get("SPC_WP_OVERLAY", "1") != "0":
                try:
                    import wp_overlay
                    lg_ = []
                    if wp_overlay.overlay(o, ga, lg_):
                        G.issues += ["[정리] " + x for x in lg_]
                    lg_ = []
                    if not getattr(self, "wp", False) and wp_overlay.bond_discount(o, ga, lg_):
                        G.issues += ["[정리] " + x for x in lg_]
                except Exception as e:
                    R["확인"].append(f"조서 주석 대조 실패: {str(e)[:80]}")
            try:
                import dsd_hybrid
                if dsd_hybrid.dedupe(o):
                    G.issues.append("[정리] 첫 보고서 재무제표: 세부 줄 금액이 소계 칸에도 들어간 것 비움")
            except Exception as e:
                R["확인"].append(f"재무제표 소계 칸 정리 실패: {str(e)[:80]}")
            if hyb_:
                try:
                    k1_ = dsd_hybrid.restore(o, hyb_)
                    k2_ = dsd_hybrid.relabel(o, [f for p, f, a in dsds if p < dt.date(cut.year, cut.month, 1) and dsd_kind(f) == "검토"])
                    G.issues.insert(0, f"[진단] 주석 = 이 SPC 검토보고서({os.path.basename(own_)})에서 옮김 · 되살린 칸 {k1_} · 줄 이름 맞춤 {k2_}")
                except Exception as e:
                    R["확인"].append(f"자기 검토보고서 값 되살리기 실패: {str(e)[:80]}")
            R["파일"]["DSD"] = o
            try:
                import verify_dsd
                for v_ in verify_dsd.check(o)[:10]:
                    R["확인"].append("[검산] 표%d %s 열%d: 항목 합 %s / 적힌 값 %s - %s" % (v_[0], v_[1], v_[2], f"{v_[3]:,.0f}", f"{v_[4]:,.0f}", v_[5]))
            except Exception as e:
                R["확인"].append(f"검산 실패: {str(e)[:80]}")
            R["DSD"] = {"직전": f"(서식) {os.path.basename(tpl)}", "연차": None, "통계": dict(G.stats),
                        "확인": [x for x in G.issues if "[진단]" in x] + [x for x in G.issues if ("[확인]" in x or "[셋팅]" in x) and "[진단]" not in x]}
            try:
                with open(os.path.join(out, "엔진_전체줄.txt"), "w", encoding="utf-8") as f_:
                    f_.write("\n".join(str(x) for x in G.issues))
            except Exception:
                pass
            if getattr(self, "_tpl_after", False):
                R["확인"].insert(0, f"[확인] 서식이 결산일 뒤 보고서({os.path.basename(tpl)}) - 결산일 이하 다른 SPC 보고서가 없어 씀. 결산일 뒤 날짜 문단은 지움 - 후속사건·문구 확인")
            R["확인"].insert(0, f"첫 보고서: 직전 보고서가 없어 다른 SPC {'감사' if fy else '검토'}보고서({os.path.basename(tpl)})를 서식으로 만든 초안 - 주석 문구·명세(차주·사채 회차·약정)·감사시간은 반드시 확인")
        else:
            miss = ("직전 결산 감사보고서" if fy else ("직전 연차 감사보고서" if prior else "전년 같은 기간 검토보고서" + ("" if prior_bs else "·직전 연차 감사보고서")))
            R["DSD없음"] = f"기준 보고서 없음: {miss}"
            R["확인"].append(f"DSD 못 만듦 - 바탕이 될 같은 종류 보고서({miss})가 없음. 첫 보고서는 사람이 작성(DART 공시용 분기·반기·사업보고서로 대신 만들지 않음) - 다음 기간부터 자동")
        return R, ((cut, "작성자", rev["A"], rev["B"]) if rev else (cut, "생성", g, b))

    def _ensure_period(self, prev, R):
        ""
        if self.S.get("기수기준") or not prev:
            return
        import gen_A, settings
        tried, found = [], None
        srcs = []
        if len(prev) > 2 and prev[2]:
            srcs.append(lambda: prev[2])
        srcs.append(lambda: self.author_std(prev[0])[0])
        srcs.append(lambda: __import__("inputs").pick("A", self.d, prev[0])[0])
        for get in srcs:
            try:
                src = get()
                if not src:
                    continue
                g = gen_A.read_A(src)
                k = g.get("기수") or g["gen"].get("당기 기수")
                s0, e0 = g["gen"].get("당기초"), g["gen"].get("당기말")
                if k and s0 and e0:
                    found = (int(k), s0, e0, f"출발 A {os.path.basename(src)}")
                    break
                tried.append(f"{os.path.basename(src)}: 일반사항에 기수·당기초·당기말 없음")
            except Exception as e:
                tried.append(f"A 읽기 실패 {str(e)[:60]}")
        if not found:
            try:
                pat = re.compile(r"제\s*(\d+)\s*\(?\s*당\s*\)?\s*기[^0-9]{0,20}(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*부터\s*(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
                import gen_dsd
                ds = sorted((f for p_, f, a_ in find_dsds([(self.d, True)])), key=__import__("inputs").fmtime, reverse=True)
                for f in ds[:10]:
                    m = pat.search(" ".join(gen_dsd.load_dsd(f)[1].itertext())[:60000])
                    if m:
                        n_, y1, m1, d1, y2, m2, d2 = map(int, m.groups())
                        found = (n_, dt.datetime(y1, m1, d1), dt.datetime(y2, m2, d2), f"보고서 {os.path.basename(f)}")
                        break
                else:
                    tried.append(f"보고서 {len(ds)}개에서 '제 n(당) 기 … 부터 … 까지' 못 찾음")
            except Exception as e:
                tried.append(f"보고서 읽기 실패 {str(e)[:60]}")
        if not found:
            msg = "기수기준 채우기 실패: " + "; ".join(tried or ["출발 A·보고서를 못 찾음"])
            R["확인"].append(msg)
            self.log("  " + msg)
            return
        k, s0, e0, why = found
        try:
            f = os.path.join(settings.DIR, f"{self.spc}.json")
            raw = json.load(open(f, encoding="utf-8")) if os.path.exists(f) else {}
            raw["기수기준"] = {"기수": k, "당기초": f"{s0:%Y-%m-%d}", "당기말": f"{e0:%Y-%m-%d}"}
            raw.setdefault("_확인", []).append(f"기수기준을 {why}에서 채움: 제{k}기 {s0:%Y-%m-%d}~{e0:%Y-%m-%d}")
            if not raw.get("사업연도"):
                raw["사업연도"] = {"종료월": self.S["사업연도"]["종료월"]}
            os.makedirs(settings.DIR, exist_ok=True)
            json.dump(raw, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
            self.S = settings.load(self.spc)
            msg = f"셋팅에 기수기준이 없어 {why}로 채움(제{k}기 {s0:%Y-%m-%d}~{e0:%Y-%m-%d}) - 확인"
            if not self.S.get("기수기준"):
                msg = f"기수기준 채우기 실패: {f}에 썼는데 다시 읽으니 없음(셋팅 폴더·이름 확인)"
        except Exception as e:
            msg = f"기수기준 채우기 실패(저장): {str(e)[:80]}"
        R["확인"].append(msg)
        self.log("  " + msg)

    def _b_link_a(self, b, close, std, fee=None, skip=()):
        ""
        import openpyxl as _ox
        nm_ = lambda x: re.sub(r"\s", "", str(x or ""))
        wb = _ox.load_workbook(b)
        if "결산보정" not in wb.sheetnames:
            return []
        ws = wb["결산보정"]
        r0 = next((r for r in range(1, 20) if nm_(ws.cell(r, 2).value) == "결산계정"), None)
        if r0 is None or nm_(ws.cell(r0, 8).value) != "A정산표기말":
            return []
        filled = []
        for r in range(r0 + 1, r0 + 8):
            acct = nm_(ws.cell(r, 2).value)
            if not acct:
                break
            codes = [c for c, v in std.items() if nm_(v.get("name")) == acct]
            if not codes:
                continue
            val = sum(float(close.get(c) or 0) for c in codes)
            if "할인발행차금" in acct:
                val = abs(val)
            elif all(std[c].get("big") == "부채" for c in codes):
                val = -val
            ws.cell(r, 8).value = round(val)
            filled.append(acct)
        if not filled:
            return []
        if fee and "추가자산관리수수료" in wb.sheetnames and os.environ.get("SPC_AD_FEE_FROM_A", "1") != "0":
            ad = wb["추가자산관리수수료"]
            if "미확정" in str(ad.cell(12, 5).value or ""):
                ad.cell(12, 2).value = round(float(ad.cell(12, 2).value or 0) + fee)
                ad.cell(12, 5).value = str(ad.cell(12, 5).value) + f" · A 순손익 0 계상 {fee:,.0f} 더함(엔진 A)"
        wb.save(b)
        import convert_B as _cb
        res = _cb.recalc(b) or {}
        out = []
        aj = None
        try:
            ga_ = getattr(self, "_a_gen_path", None)
            if ga_ and os.path.exists(ga_):
                rows_ = [r_ for r_ in _ox.load_workbook(ga_, data_only=True)["분개"].iter_rows(values_only=True) if r_ and len(r_) >= 12]
                k_ = max((r_[0] for r_ in rows_ if isinstance(r_[0], (int, float))), default=None)
                aj = [r_ for r_ in rows_ if r_[0] == k_]
        except Exception:
            aj = None
        try:
            wb2 = _ox.load_workbook(b, data_only=True)
            ws2 = wb2["결산보정"]
            for r in range(r0 + 1, r0 + 8):
                acct, g_, h_ = ws2.cell(r, 2).value, ws2.cell(r, 7).value, ws2.cell(r, 8).value
                if acct and isinstance(g_, (int, float)) and isinstance(h_, (int, float)) and abs(g_ - h_) > 10:
                    sk = [(v, why) for a_, v, why in skip if nm_(a_) == nm_(acct)]
                    rest = (g_ - h_) - sum(v for v, why in sk)
                    tail = (f" · A가 뺀 B 줄 {sum(v for v, w in sk):,.0f}({'; '.join(w for v, w in sk)[:80]})" + (" - 이것으로 설명됨" if abs(rest) <= 10 else f" - 남는 차이 {rest:,.0f}")) if sk else ""
                    if not sk and aj is not None:
                        codes_ = [c for c, v in std.items() if nm_(v.get("name")) == nm_(acct)]
                        liab_ = all(std[c].get("big") == "부채" for c in codes_)
                        adj_ = 0.0
                        for r_ in aj:
                            if r_[11] == "결산보정":
                                if r_[6] in codes_:
                                    adj_ += float(r_[8] or 0) * (1 if liab_ else -1)
                                if r_[2] in codes_:
                                    adj_ += float(r_[4] or 0) * (-1 if liab_ else 1)
                        if abs(adj_ - g_) <= 10:
                            tail = f" · A 이번 기 결산보정분 {adj_:,.0f}은 B와 같음 - 차이는 A 기초 이월·거래 잔액(결산보정 아닌 {acct} - 취소 안 된 전기분 등) 확인"
                    out.append(f"[확인] B 결산보정 {acct}: B {g_:,.0f} / A 기말 {h_:,.0f} / 차이 {g_ - h_:,.0f}{tail} - 자금판 누락·A 결산분개 B 미반영·부호 확인")
        except Exception:
            pass
        return out

    def _sibling_template(self, kind="감사"):
        ""
        if os.environ.get("SPC_SIBLING_TPL") and os.path.exists(os.environ["SPC_SIBLING_TPL"]):
            return os.environ["SPC_SIBLING_TPL"]
        if getattr(self, "_folder_tpl", None) and os.path.exists(self._folder_tpl):
            return self._folder_tpl
        t_ = (getattr(self, "S", None) or {}).get("서식_보고서")
        if t_:
            import settings as _st
            t_ = t_ if os.path.isabs(t_) else os.path.join(_st.DIR, t_)
            if os.path.exists(t_):
                return t_
        if kind != "감사":
            if not hasattr(self, "_tpls"):
                self._tpls = {}
            if kind in self._tpls:
                return self._tpls[kind]
            self._tpls[kind] = None
            here = os.path.normpath(self.d)
            mine = self._entity_kind()
            for root in self._tpl_roots(here):
                try:
                    pd_ = {f: p for p, f, a in find_dsds([(root, True)])}
                    ds = [f for f in pd_ if not os.path.normpath(f).startswith(here) and dsd_kind(f) == kind]
                except Exception:
                    pd_, ds = {}, []
                ds = self._tpl_by_cut(ds, pd_)
                ds.sort(key=lambda f: (pd_.get(f), __import__("inputs").fmtime(f)), reverse=True)
                ds = [f for f in ds[:40] if not mine or (dsd_entity(f) != "펀드" if mine == "펀드아님" else dsd_entity(f) == mine)]
                if ds:
                    self._tpl_cands = list(ds)
                    self._tpls[kind] = self._best_tpl(ds)
                    print(f"  서식(첫 {kind}) = {os.path.basename(self._tpls[kind])} · 서식 종류 {dsd_entity(self._tpls[kind])} · 이 법인 종류 {mine} · 후보 {len(ds)}개")
                    break
            return self._tpls[kind]
        if hasattr(self, "_tpl"):
            return self._tpl
        self._tpl = None
        here = os.path.normpath(self.d)
        for root in self._tpl_roots(here):
            try:
                pa_ = {f: p for p, f, a in find_dsds([(root, True)])}
                ds = [f for f in pa_ if not os.path.normpath(f).startswith(here) and dsd_kind(f) == "감사"]
            except Exception:
                pa_, ds = {}, []
            ds = self._tpl_by_cut(ds, pa_)
            mine = self._entity_kind()
            ds.sort(key=lambda f: (bool(re.search(r"[_(\s]1기", os.path.basename(f))), __import__("inputs").fmtime(f)), reverse=True)
            ds = [f for f in ds[:40] if not mine or (dsd_entity(f) != "펀드" if mine == "펀드아님" else dsd_entity(f) == mine)]
            if ds:
                self._tpl_cands = list(ds)
                one = [f for f in ds if re.search(r"[_(\s]1기", os.path.basename(f))]
                self._tpl = self._best_tpl(one or ds)
                print(f"  서식(첫 보고서) = {os.path.basename(self._tpl)} · 서식 종류 {dsd_entity(self._tpl)} · 이 법인 종류 {mine} · 후보 {len(ds)}개")
                break
        return self._tpl

    def _tpl_roots(self, here):
        ""
        roots = [os.path.dirname(here), os.path.dirname(os.path.dirname(here))]
        ex = os.environ.get("SPC_TPL_EXTRA_ROOT", os.path.join(os.path.expanduser("~"), "Desktop", "SPC"))
        if ex and ex != "0" and os.path.isdir(ex) and os.path.normpath(ex) not in [os.path.normpath(r) for r in roots]:
            roots.append(ex)
        return roots

    def _tpl_by_cut(self, ds, per):
        ""
        cut = getattr(self, "_cut", None)
        self._tpl_after = False
        if not ds or cut is None or os.environ.get("SPC_TPL_BY_CUT", "1") == "0":
            return ds
        import datetime as _dt
        c_ = _dt.date(cut.year, cut.month, 1)
        def _p(f):
            v = per.get(f)
            return _dt.date(v.year, v.month, 1) if v else None
        ok = [f for f in ds if _p(f) is not None and _p(f) <= c_]
        if ok:
            return ok
        self._tpl_after = True
        return ds

    def _best_tpl(self, ds):
        ""
        ga = getattr(self, "_sib_ga", None)
        if not ga or os.environ.get("SPC_TPL_SCORE", "1") == "0" or len(ds) < 2:
            self._tpl_scores = [f"점수 안 매김(후보 {len(ds)}개{'' if ga else ' · A 없음'})"]
            return ds[0]
        try:
            import gen_dsd
            P = gen_dsd.Pool(ga)
            names = {re.sub(r"\s|\(.*?\)", "", str(p["label"])) for p in P.pairs
                     if p["sheet"] in ("BS", "IS") and p.get("code") and (p["cur"] or p["prev"])}
            names = {n for n in names if len(n) >= 3}
            if len(names) < 5 and os.environ.get("SPC_TPL_NOCODE", "1") != "0":
                names = {re.sub(r"\s|\(.*?\)|^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVX]+\.|^\d+\.", "", str(p["label"])) for p in P.pairs
                         if p["sheet"] in ("BS", "IS") and (p["cur"] or p["prev"])}
                names = {n for n in names if len(n) >= 3 and not re.search(r"합계|총계|^소계", n)}

            roles = {re.sub(r"(보수|수수료|비용)$", "", n) for n in names if re.search(r"(보수|수수료)$", n)}
            roles = {r_ for r_ in roles if len(r_) >= 3}
        except Exception:
            return ds[0]
        pw = int(os.environ.get("SPC_TPL_PAYEE", "1"))
        best, bs = ds[0], -1
        self._tpl_scores = [f"계정 {len(names)}개·지급처 {len(roles)}개"]
        for f in ds[:int(os.environ.get("SPC_TPL_SCAN", "40"))]:
            try:
                _, x = gen_dsd.load_dsd(f)
                t = re.sub(r"\s", "", " ".join(x.itertext()))
            except Exception:
                continue
            sc = sum(1 for n in names if n in t)
            fb = int(os.environ.get("SPC_TPL_FIN_BONUS", "2"))
            sc += fb * (("금융자산범주" in t) + ("금융부채범주" in t))
            if pw and roles:
                pay = 0
                for tb in x.iter("TABLE"):
                    tt = re.sub(r"\s", "", " ".join(tb.itertext()))
                    if "미지급" in tt:
                        pay = max(pay, sum(1 for r_ in roles if r_ in tt))
                sc += pw * pay
            self._tpl_scores.append(f"{os.path.basename(f)[:16]}={sc}")
            if sc > bs:
                best, bs = f, sc
        return best

    def _entity_kind(self):
        ""
        n = f"{self.spc} {os.path.basename(os.path.normpath(self.d))}"
        if re.search(r"유동화|SPC|에스피씨", n):
            return "SPC"
        if re.search(r"투자신탁|펀드|집합투자|사모.*투자", n):
            return "펀드"
        if re.search(r"리츠|부동산투자회사|REIT", n, re.I):
            return "리츠"
        try:
            own = [f for p, f, a in find_dsds([(self.d, True)])]
            for f in own[:3]:
                k = dsd_entity(f)
                if k:
                    return k
        except Exception:
            pass
        try:
            src_ = self._cut_wp() if os.environ.get("SPC_KIND_SRC_A", "1") != "0" else None
            if src_ and os.path.exists(src_):
                import openpyxl as _ox, convert_A as _ca
                w_ = _ox.load_workbook(_ca.as_xlsx(src_), read_only=True, data_only=True)
                txt = " ".join(w_.sheetnames)
                for ws_ in w_.worksheets[:40]:
                    for r_ in ws_.iter_rows(max_row=6, max_col=10, values_only=True):
                        txt += " " + " ".join(str(v) for v in r_ if isinstance(v, str))
                txt = re.sub(r"\s", "", txt)
                if re.search(r"유동화(자산|부채|사채|차입금|전문)", txt):
                    return "SPC"
                if re.search(r"부동산투자회사|위탁관리|자기관리|리츠|REIT", txt, re.I):
                    return "리츠"
                if re.search(r"투자신탁|집합투자|투자합자|원본및설정조정금", txt):
                    return "펀드"
        except Exception:
            pass
        if os.environ.get("SPC_KIND_FROM_A", "1") != "0" and getattr(self, "_sib_ga", None):
            try:
                import gen_dsd
                P = gen_dsd.Pool(self._sib_ga)
                labs = " ".join(re.sub(r"\s", "", str(q["label"])) for q in P.pairs if q["sheet"] in ("BS", "IS"))
                sheets = " ".join(P.wb.sheetnames)
                if re.search(r"유동화(자산|부채|사채|차입금)", labs):
                    return "SPC"
                if re.search(r"투자부동산|부동산투자회사", labs + sheets):
                    return "리츠"
                if re.search(r"원본|설정조정|운용자산", labs):
                    return "펀드"
                if "자본금" in labs:
                    return "펀드아님"
            except Exception:
                pass
        return None

    def author_review(self, cut, gen_a):
        ""
        import inputs
        try:
            src = inputs.pick("A", self.d, cut)[0]
            if not src:
                return None
            a_, b_ = self.author_std(cut)
        except Exception as e:
            if "Excel" in str(e) or type(e).__name__ == "com_error":
                raise RuntimeError(f"작성자 A 표준 변환 중 Excel 오류 - 결과 안 만듦(다시 돌릴 것): {str(e)[:120]}")
            self.log(f"  {tag(cut)} 작성자 A가 있으나 표준 변환 실패 - 생성 A로 진행 ({str(e)[:120]})")
            self._author_fail = str(e)[:120]
            return None
        diff = self.diff_a(a_, gen_a)
        return {"A": a_, "B": b_, "원본": os.path.basename(src), "차이": diff, "설명된차이": getattr(self, "_expl", [])}

    def diff_a(self, author_a, gen_a):
        ""
        import a_diff, convert_A as ca
        self._expl = []
        try:
            P, C, (real, expl) = a_diff.from_files(author_a, gen_a)
            std = ca.load_chart()[0]
        except Exception as e:
            return [f"대사 실패: {str(e)[:100]}"]
        nm_ = lambda c: std.get(c, {}).get("name", "")
        self._expl = [f"{c} {nm_(c)}: 기장 {a:,.0f} / 생성 {b:,.0f} (차이 {b - a:,.0f}) - {w}" for c, a, b, w in expl]
        if expl:
            try:
                import openpyxl
                wb = openpyxl.load_workbook(gen_a)
                ws = wb["차이설명"] if "차이설명" in wb.sheetnames else wb.create_sheet("차이설명")
                ws.delete_rows(1, ws.max_row)
                ws.append(["기장 A와의 설명된 차이(일치로 봄)", None, None, None, None])
                ws.append(["코드", "계정", "기장 A", "생성 A", "이유"])
                for c, a, b, w in expl:
                    ws.append([c, nm_(c), a, b, w])
                wb.save(gen_a)
                import xlcalc
                xlcalc.recalc_inplace(gen_a)
            except Exception:
                pass
        out = sorted(((abs(b - a), f"{c} {nm_(c)}: 기장 {a:,.0f} / 생성 {b:,.0f} (차이 {b - a:,.0f})") for c, a, b in real), reverse=True)
        return [x for _, x in out][:40]

    def fy_quarterly(self):
        return len(self.S["사업연도"]["종료월"]) >= 4

    def fy_hint(self):
        ""
        if os.environ.get("SPC_HINT_SET_FIRST", "1") != "0" and self.S.get("_file"):
            return None
        return MONTHS_HINT.get(self.spc)

    def cad(self):
        ""
        if os.environ.get("SPC_CAD_FROM_FY", "1") != "0":
            for ms in (self.fy_hint(), (self.S.get("사업연도") or {}).get("종료월")):
                try:
                    ms = sorted({int(m) for m in (ms or [])})
                except Exception:
                    ms = []
                if len(ms) >= 2:
                    gaps = {(b - a) for a, b in zip(ms, ms[1:])} | {ms[0] + 12 - ms[-1]}
                    if len(gaps) == 1:
                        return gaps.pop()
        return cadence(self.d)

    def _habit_relabel(self, dsds, cut, base):
        ""
        older_i = pick_dsd(dsds, add_m(cut, -24), "검토")
        if not older_i:
            return True, "기준 반기가 첫 반기 보고서"
        older_a = pick_dsd(dsds, self.prev_fy_end(add_m(cut, -12)), "감사")
        if not older_a:
            return False, "전년 반기 직전 연차 보고서 없음"
        import gen_dsd
        def labs(f):
            try:
                _, x = gen_dsd.load_dsd(f)
            except Exception:
                return set()
            out = set()
            for tr in x.iter("TR"):
                cs = gen_dsd.cells(tr)
                if cs:
                    t = re.sub(r"\s|&cr;|\(주석[^)]*\)", "", gen_dsd.text(cs[0]))
                    if re.match(r"^([가-하]|\d+)\.", t):
                        out.add(re.sub(r"^([가-하]|\d+)\.", "", t))
            return out
        B, A, I = labs(base), labs(older_a), labs(older_i)
        f_, k_ = len((B & A) - I), len((B & I) - A)
        return f_ > k_, f"전년 반기가 직전 연차 이름을 쓴 줄 {f_}개, 2년 전 반기 이름을 쓴 줄 {k_}개"

    def fy_len(self):
        ""
        ms = sorted({int(m) for m in (self.S.get("사업연도") or {}).get("종료월") or []})
        if os.environ.get("SPC_INTERIM_FYLEN", "1") == "0" or len(ms) != 2 or self.fy_quarterly():
            return 12
        return 6 if (ms[1] - ms[0]) == 6 else 12

    def prev_fy_end(self, cut):
        ms = sorted(self.S["사업연도"]["종료월"])
        d = add_m(cut, -1)
        while d.month not in ms:
            d = add_m(d, -1)
        return d

    def movement(self, prev_a, cur_a):
        ""
        import gen_A
        try:
            P, C = gen_A.read_A(prev_a)["tb"], gen_A.read_A(cur_a)["tb"]
        except Exception:
            return []
        import convert_A as ca
        std = ca.load_chart()[0]
        out = []
        for c in sorted(set(P) | set(C)):
            if c >= 400:
                continue
            a, b = (P.get(c) or {}).get("기말잔액") or 0, (C.get(c) or {}).get("기말잔액") or 0
            if abs(b - a) >= 1e8 and (not a or abs(b - a) / abs(a) >= 0.3):
                out.append(f"{c} {std.get(c, {}).get('name', '')}: {a:,.0f} → {b:,.0f}")
        return out[:15]

    def run(self, cut):
        ""
        self._cut = cut
        try:
            import faulthandler
            self._dumpf = open(os.path.join(self.work, "_멈춤추적.txt"), "a", encoding="utf-8")
            self._dumpf.write(f"\n== {self.spc} {cut:%y.%m} 전체 {dt.datetime.now():%Y-%m-%d %H:%M:%S}\n"); self._dumpf.flush()
            faulthandler.dump_traceback_later(int(os.environ.get("SPC_STALL_DUMP", "600")), repeat=True, file=self._dumpf)
        except Exception:
            pass
        prev = self.base(cut)
        n = self.cad()
        todo, c_ = [], prev[0]
        while c_ < cut:
            c_ = add_m(c_, n)
            todo.append(min(c_, cut))
        if __import__("wp_adapt").is_wp(self._cut_wp()) or prev[0] >= cut:
            todo = [cut]
        res = []
        for c_ in todo:
            kinds, fs = self.ready(c_)
            self._ao = False
            if c_ == cut and not kinds and self.inbox:
                import inputs
                if not inputs.pick("A", self.d, c_)[0]:
                    raise RuntimeError(f"{tag(c_)} 자금판·거래내역이 수집함에 없음 - 대기")
                self._ao = True
            if c_ == cut and not self._ao and (getattr(self, "_first_ao", False) or __import__("wp_adapt").is_wp(self._cut_wp())):
                self._ao = True
            self.log(f"  {tag(c_)} 생성 (출발 {tag(prev[0])} {prev[1]})")
            R, prev = self.step(prev, c_)
            R["받은 자료"] = [(os.path.relpath(f, self.inbox) if self.inbox and os.path.normpath(f).startswith(os.path.normpath(self.inbox))
                              else "SPC 폴더: " + os.path.relpath(f, self.d)) for f in fs]
            write_review(self, R)
            res.append(R)
        return res

INFO_ONLY = re.compile(r"^(\[확인\]\s*)?(기준 보고서 찾기|워크페이퍼 조서\(리츠|반기 줄 이름|자금판·거래내역이 없어 기장 A로만|B: 자금판에 없는 차환일|셋팅 확인 후 )")

def write_review(run, R):
    t = tag(R["기준일"])
    if os.environ.get("SPC_INFO_SPLIT", "1") != "0":
        inf_ = [x for x in R["확인"] if INFO_ONLY.match(str(x))]
        if inf_:
            R["확인"] = [x for x in R["확인"] if x not in inf_]
            R["참고"] = list(R.get("참고") or []) + inf_
    L = [f"# {run.name} {R['기준일']:%Y.%m} 자동 결산 검토요약", "",
         f"- 만든 시각: {dt.datetime.now():%Y-%m-%d %H:%M} / {('제' + str(R.get('기수')) + '기') if R.get('기수') else '기수 모름(기장 A 경로)'} / 출발점: {R['출발']} 결산",
         f"- A 검증: **{R.get('A검증')}**" + (" — " + "; ".join(R["A검증상세"]) if R.get("A검증상세") else ""),
         f"- 당기순이익: {R['순이익']:,.0f}" if isinstance(R.get("순이익"), (int, float)) else "- 당기순이익: ?", ""]
    L += ["## 만든 파일", ""] + [f"- {k}: `{os.path.basename(v)}`" for k, v in R["파일"].items() if v] + [""]
    if R.get("기장A"):
        K = R["기장A"]
        L += ["## 기장 A 대사 (D·DSD는 기장 A 기준)", "", f"- 기장 A: `{K['원본']}`",
              f"- 자금판·거래내역으로 만든 A와 다른 계정: {len(K['차이'])}개" + (":" if K["차이"] else " - 일치")]
        L += [f"  - {x}" for x in K["차이"]]
        if K.get("설명된차이"):
            L += [f"- 설명된 차이 {len(K['설명된차이'])}개(일치로 봄, 생성 A '차이설명' 시트):"] + [f"  - {x}" for x in K["설명된차이"]]
        L += [""]
    if R.get("받은 자료"):
        L += ["## 메일로 받은 자료", ""] + [f"- {x}" for x in R["받은 자료"]] + [""]
    L += ["## 사람이 확인할 것", ""] + ([f"- [ ] {x}" for x in R["확인"]] or ["- 없음"]) + [""]
    if R.get("참고"):
        L += ["## 참고(확인 항목 아님)", ""] + [f"- {x}" for x in R["참고"]] + [""]
    if R.get("DSD"):
        D = R["DSD"]
        L += ["## DSD", "", f"- 직전 보고서: {D['직전']}" + (f" / 직전 연차: {D['연차']}" if D["연차"] else ""),
              "- " + ", ".join(f"{k} {v}" for k, v in D["통계"].items()),
              f"- 확인 칸 {len(D['확인'])}개" + (":" if D["확인"] else "")] + [f"  - {x.strip()}" for x in D["확인"][:30]] + [""]
    if R.get("변동"):
        L += ["## 직전 결산 대비 큰 변동(BS, ±30%·1억 이상)", ""] + [f"- {x}" for x in R["변동"]] + [""]
    if R.get("보고"):
        L += ["## 생성 기록", ""] + [f"- {x}" for x in R["보고"][:40]] + [""]
    open(os.path.join(R["폴더"], "검토요약.md"), "w", encoding="utf-8").write("\n".join(L))
    n_chk = len(R["확인"]) + len((R.get("DSD") or {}).get("확인", []))
    mail = [f"제목: [검토요청] {run.name} {R['기준일']:%Y.%m} 결산(자동 생성)", "",
            "안녕하세요.", "",
            f"{run.name} {R['기준일']:%Y년 %m월} 결산 B·A·D·DSD를 수탁사 자료로 자동 생성했습니다.",
            f"A 검증 {R.get('A검증')}, 확인 필요 항목 {n_chk}개입니다. 검토요약.md를 먼저 보시고 표시된 항목을 확인 부탁드립니다.", "",
            f"폴더: {R['폴더']}", "", "(자동 작성 초안 - 보내기 전 확인)"]
    open(os.path.join(R["폴더"], "검토요청_메일초안.txt"), "w", encoding="utf-8").write("\n".join(mail))

def spc_roots(cfg):
    ""
    out = []
    for r in ([cfg.get("place_root")] if os.environ.get("SPC_USE_COPY_ROOT", "1") != "0" else []) + [cfg.get("spc_root")]:
        if r and os.path.isdir(r) and os.path.normcase(os.path.normpath(r)) not in [os.path.normcase(os.path.normpath(x)) for x in out]:
            out.append(r)
    return out

def spc_dirs(cfg, trustee, spc):
    inbox = cfg.get("dest_root")
    ref = None
    for root in (spc_roots(cfg) if spc else []):
        for cand in [os.path.join(root, trustee or "", spc)] + _orig_glob(os.path.join(glob.escape(root), "*", glob.escape(spc))) \
                + [os.path.join(root, x) for x in (cfg.get("exclude_folders") or []) if spc_key(x) == spc_key(spc)]:
            if os.path.isdir(cand):
                ref = cand
                break
        if not ref:
            for cand in _orig_glob(os.path.join(glob.escape(root), "*", "*")):
                if os.path.isdir(cand) and spc_key(os.path.basename(cand)) == spc_key(spc):
                    ref = cand
                    break
        if ref:
            break
    if not ref and spc and (cfg.get("spc_alias") or {}).get(spc):
        al_ = cfg["spc_alias"][spc]
        for root in spc_roots(cfg):
            hit_ = [c for c in _orig_glob(os.path.join(glob.escape(root), "*", glob.escape(al_))) if os.path.isdir(c)]
            if hit_:
                ref = hit_[0]
                break
    if not ref and spc and os.environ.get("SPC_DIR_FUZZY", "1") != "0":
        ref = _fuzzy_dir(cfg, spc)
    box = os.path.join(inbox, trustee or "", spc) if inbox and spc else None
    return ref, box

def _eng_ver():
    ""
    import hashlib
    try:
        return hashlib.md5(b"".join(open(f_, "rb").read() for f_ in sorted(glob.glob(os.path.join(HERE, "*.py"))))).hexdigest()[:12]
    except Exception:
        return ""

def _st_entry(old, state, n, cut, ref, box):
    ""
    e = {"상태": state, "받은수": n, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}",
         "기준일": f"{cut:%Y-%m-%d}", "SPC폴더": ref, "수집함": box, "엔진": _eng_ver()}
    if state == "오류":
        same = (old or {}).get("상태") == "오류" and (old or {}).get("받은수") == n and (old or {}).get("엔진") == e["엔진"]
        e["오류횟수"] = ((old or {}).get("오류횟수", 1) + 1) if same else 1
    return e

def _kor_big(t):
    kn = {k: i + 1 for i, k in enumerate("일이삼사오육칠팔구")}
    total, cur = 0, 0
    for ch in t:
        if ch in kn:
            cur = kn[ch]
        elif ch in "십백천":
            total += (cur or 1) * {"십": 10, "백": 100, "천": 1000}[ch]
            cur = 0
    return total + cur

def _fuzzy_key(s):
    s = spc_key(s)
    s = re.sub(r"(?<=제)[일이삼사오육칠팔구십백천]+(?=호|차)", lambda m: str(_kor_big(m.group(0))), s)
    s = re.sub(r"투자신탁|일반사모|위탁관리|부동산투자회사", "", s)
    s = re.sub(r"제(\d+)(호|차)", r"\1\2", s)
    return s

def _fuzzy_dir(cfg, spc):
    ""
    import difflib
    k = _fuzzy_key(spc)
    D = lambda x: re.findall(r"\d+", x)
    sc = []
    for root in spc_roots(cfg):
        for cand in _orig_glob(os.path.join(glob.escape(root), "*", "*")):
            if not os.path.isdir(cand):
                continue
            ck = _fuzzy_key(os.path.basename(cand))
            if not ck or D(ck) != D(k):
                continue
            r = difflib.SequenceMatcher(None, k, ck).ratio()
            if r >= 0.85 and os.path.basename(cand) not in {os.path.basename(c_) for r_, c_ in sc}:
                sc.append((r, cand))
    sc.sort(key=lambda x: -x[0])
    if sc and (len(sc) == 1 or sc[0][0] - sc[1][0] >= 0.05):
        return sc[0][1]
    return None

def dsd_entity(f):
    ""
    try:
        import gen_dsd
        t = " ".join(gen_dsd.load_dsd(f)[1].itertext())[:200000]
    except Exception:
        return None
    if re.search(r"유동화\s*부채|유동화\s*사채|유동화\s*차입금", t):
        return "SPC"
    if os.environ.get("SPC_KIND_REIT_FIRST", "1") != "0" and "부동산투자회사" in re.sub(r"\s", "", t[:20000]):
        return "리츠"
    if re.search(r"운용자산|투자신탁|집합투자", t):
        return "펀드"
    if re.search(r"부동산투자회사|투자부동산", t):
        return "리츠"
    return None

def main():
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    cfg = json.load(open(opt("--config"), encoding="utf-8")) if opt("--config") else {}
    work = opt("--work") or cfg.get("work_root") or os.path.join(os.path.dirname(os.path.normpath(cfg.get("dest_root") or ".")), "자동결산")
    os.makedirs(work, exist_ok=True)
    logf = open(os.path.join(work, "_자동결산로그.md"), "a", encoding="utf-8")

    def log(s):
        print(s, flush=True)
        logf.write(s + "\n"); logf.flush()
    jobs = []
    if os.environ.get("SPC_MONTHS_HINT"):
        MONTHS_HINT.update(json.loads(os.environ["SPC_MONTHS_HINT"]))
    if opt("--spc"):
        ref, box = opt("--spc-dir"), opt("--inbox")
        if not ref:
            ref, box2 = spc_dirs(cfg, opt("--trustee"), opt("--spc"))
            box = box or box2
        jobs.append((ref, box, dt.datetime.fromisoformat(opt("--cut")), None))
    else:
        qp = os.path.join(cfg["dest_root"], "_새자료.json")
        sp = os.path.join(work, "_자동결산상태.json")
        q = json.load(open(qp, encoding="utf-8")) if os.path.exists(qp) else []
        st = json.load(open(sp, encoding="utf-8")) if os.path.exists(sp) else {}
        groups = {}
        for x in q:
            if not x.get("SPC") or not re.match(r"\d\d\.\d\d$", str(x.get("결산월"))):
                continue
            k = f"{x.get('수탁사')}|{x['SPC']}|{x['결산월']}"
            n_k = sum(1 for y in q if f"{y.get('수탁사')}|{y.get('SPC')}|{y.get('결산월')}" == k)
            if st.get(k, {}).get("상태") == "완료" and st[k].get("받은수", 0) >= n_k:
                continue
            if st.get(k, {}).get("상태") == "오류" and st[k].get("오류횟수", 1) >= int(os.environ.get("SPC_ERR_MAX", "2")) \
                    and st[k].get("받은수", 0) >= n_k and st[k].get("엔진") == _eng_ver():
                continue
            groups.setdefault(k, []).append(x)
        SC = None
        try:
            sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(HERE)), "수집"))
            import scope as _scope
            SC = _scope.load(cfg)
        except Exception as e:
            log(f"- 업무배정표를 읽지 못해 대기열 전체를 봄: {str(e)[:80]}")
        skipped = {"범위 밖": 0, "세무만": 0}
        seen_jobs = set()
        for k, xs in groups.items():
            tru, spc, per = k.split("|")
            if SC:
                e = SC.match(spc)
                if not e:
                    skipped["범위 밖"] += 1
                    continue
                if not _scope.needs_report(e):
                    skipped["세무만"] += 1
                    continue
                if e.get("결산월"):
                    MONTHS_HINT[spc] = e["결산월"]
                    y, m = 2000 + int(per[:2]), int(per[3:])
                    for _ in range(12):
                        if m in e["결산월"]:
                            break
                        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
                    per = f"{y % 100:02d}.{m:02d}"
            ref, box = spc_dirs(cfg, None if tru == "None" else tru, spc)
            jk = (ref or box, per)
            if jk in seen_jobs:
                st[k] = {"상태": "합침", "받은수": len(xs), "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}"}
                continue
            seen_jobs.add(jk)
            RECV[k] = sorted({str(x.get("수신") or "?")[:10] for x in xs})
            jobs.append((ref, box, month_end(2000 + int(per[:2]), int(per[3:])), (k, len(xs), st, sp)))

        if SC and os.environ.get("SPC_EXPECT", "1") != "0":
            today_ = dt.date.today()
            lim_ = int(os.environ.get("SPC_EXPECT_DAYS", "120"))
            done_ = {(v.get("SPC폴더"), v.get("기준일")) for v in st.values() if isinstance(v, dict) and v.get("상태") == "완료"}
            n_exp = 0
            for e in SC.entries:
                rms_ = _scope.report_months(e) if hasattr(_scope, "report_months") else (e.get("결산월") or [])
                if not _scope.needs_report(e) or not rms_:
                    continue
                y_, m_ = today_.year, today_.month
                cut_ = None
                for _ in range(13):
                    if m_ in rms_ and month_end(y_, m_).date() < today_:
                        cut_ = month_end(y_, m_)
                        break
                    y_, m_ = (y_ - 1, 12) if m_ == 1 else (y_, m_ - 1)
                if not cut_ or (today_ - cut_.date()).days > lim_:
                    continue
                ref, box = spc_dirs(cfg, None, e["이름"])
                k = f"배정표|{e['이름']}|{cut_:%y.%m}"
                if not ref:
                    st[k] = {"상태": "대기", "받은수": 0, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "기준일": f"{cut_:%Y-%m-%d}",
                             "이유": "원본 SPC 폴더를 못 찾음(배정표 이름과 폴더 이름 다름 또는 새 SPC)"}
                    continue
                jk = (ref or box, f"{cut_:%y.%m}")
                if jk in seen_jobs or (ref, f"{cut_:%Y-%m-%d}") in done_ or st.get(k, {}).get("상태") in ("완료", "지난기간"):
                    continue
                if st.get(k, {}).get("상태") == "오류" and st[k].get("오류횟수", 1) >= int(os.environ.get("SPC_ERR_MAX", "2")) \
                        and st[k].get("엔진") == _eng_ver():
                    continue
                api_res = os.environ.get("SPC_API_RESULTS") or os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(HERE))), "SPC자동화_API", "결과")
                if any(os.path.exists(os.path.join(api_res, nm_, f"{cut_:%y.%m}", "_상태.txt"))
                       for nm_ in (os.path.basename(os.path.normpath(ref)), e["이름"])):
                    st[k] = {"상태": "API결과있음", "받은수": 0, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "기준일": f"{cut_:%Y-%m-%d}",
                             "이유": "API 결과 폴더에 이 결산 결과가 이미 있음(유료 재실행 막음 - 다시 돌리려면 사람·triage)"}
                    continue
                seen_jobs.add(jk)
                MONTHS_HINT[os.path.basename(os.path.normpath(ref))] = e["결산월"]
                RECV[k] = ["배정표"]
                jobs.append((ref, box, cut_, (k, 0, st, sp)))
                n_exp += 1
            if n_exp:
                log(f"- 업무배정표 기준 이번 결산 {n_exp}건 더함(메일 자료 묶음에 없던 곳)")
            try:
                json.dump(st, open(sp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            except OSError:
                pass
    if "--child" not in a:
      log(f"\n## {dt.datetime.now():%Y-%m-%d %H:%M} 자동 결산 {len(jobs)}건"
        + (f" (업무배정표 밖 {skipped['범위 밖']}·세무만 {skipped['세무만']} 묶음 건너뜀)" if not opt("--spc") and SC else ""))
    for ref, box, cut, qk in jobs:
        label = os.path.basename(os.path.normpath(ref or box or "?"))
        if not ref and box and os.path.isdir(box):
            ref = box
        if not ref:
            log(f"- {label} {cut:%y.%m}: 원본 SPC 폴더를 못 찾음(새 SPC) - 첫 결산은 사람이 셋팅 후 자동")
            continue
        if qk and os.environ.get("SPC_SKIP_OLD", "1") != "0":
            try:
                import inputs as _inp
                later = [p for p in _inp.periods("A", ref) if month_end(p.year, p.month) > cut]
            except Exception:
                later = []
            old_ = (dt.date.today() - cut.date()).days > 400
            if later or old_:
                why = f"더 뒤 작성자 결산({max(later):%y.%m})이 이미 있음" if later else "13개월 넘게 지난 결산월"
                log(f"- {label} {cut:%y.%m}: 건너뜀 - {why}(옛 자료) | 받은날 {', '.join(RECV.get(qk[0], [])) or '?'}")
                k, n, st, sp = qk
                st[k] = {"상태": "지난기간", "받은수": n, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "이유": why, "받은날": RECV.get(k, [])}
                json.dump(st, open(sp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
                continue
        if cut.date() > dt.date.today():
            log(f"- {label} {cut:%y.%m}: 대기 - 결산일 전(받은 자료는 보관, 결산일이 지나면 생성)")
            if qk:
                k, n, st, sp = qk
                st[k] = {"상태": "대기", "받은수": 0, "시각": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "이유": "결산일 전"}
                json.dump(st, open(sp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            continue
        tmo = int(os.environ.get("SPC_JOB_TIMEOUT", "1200"))
        if not opt("--spc") and tmo > 0:
            import subprocess
            why_f = os.path.join(work, f"_why_{os.getpid()}.txt")
            env = dict(os.environ, SPC_MONTHS_HINT=json.dumps(MONTHS_HINT, ensure_ascii=False), SPC_WHY_FILE=why_f)
            cmd = [sys.executable, os.path.abspath(__file__), "--child", "--spc", label, "--spc-dir", ref, "--cut", cut.isoformat(), "--work", work]
            if opt("--config"):
                cmd += ["--config", opt("--config")]
            if box:
                cmd += ["--inbox", box]
            try:
                rc = subprocess.run(cmd, env=env, timeout=tmo).returncode
                state = {0: "완료", 3: "대기"}.get(rc, "오류")
            except subprocess.TimeoutExpired:
                state = "오류"
                log(f"- {label} {cut:%y.%m}: 오류 - 시간 초과({tmo // 60}분) - 이 묶음만 끊고 다음으로(마지막 단계 시각은 위 줄)")
            if qk:
                k, n, st, sp = qk
                st[k] = _st_entry(st.get(k), state, n, cut, ref, box)
                try:
                    if state != "완료" and os.path.isfile(why_f):
                        st[k]["이유"] = open(why_f, encoding="utf-8").read()[:120]
                    if os.path.isfile(why_f):
                        os.remove(why_f)
                except Exception:
                    pass
                json.dump(st, open(sp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            continue
        try:
            res = Run(ref, box, work, log).run(cut)
            for R in res:
                log(f"- {label} {tag(R['기준일'])}: A 검증 {R.get('A검증')}, 확인 {len(R['확인'])}개, "
                    f"DSD {'있음' if R['파일'].get('DSD') else '없음(' + (R.get('DSD없음') or '이유 미기록') + ')'} → {R['폴더']}")
            state = "완료"
        except Exception as e:
            msg = str(e)
            state = "대기" if "대기" in msg else "오류"
            why_ = msg[:120]
            if os.environ.get("SPC_WHY_FILE"):
                try:
                    open(os.environ["SPC_WHY_FILE"], "w", encoding="utf-8").write(why_)
                except Exception:
                    pass
            log(f"- {label} {cut:%y.%m}: {state} {msg[:200]}" + ("" if state == "대기" else
                                                                " | " + traceback.format_exc()[-400:].replace("\n", " ")))
        if qk:
            k, n, st, sp = qk
            st[k] = _st_entry(st.get(k), state, n, cut, ref, box)
            if state != "완료" and locals().get("why_") and not st[k].get("이유"):
                st[k]["이유"] = why_
            why_ = None
            json.dump(st, open(sp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    if "--child" in a and jobs:
        sys.exit({"완료": 0, "대기": 3}.get(locals().get("state"), 1))

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    import warnings
    warnings.filterwarnings("ignore")
    main()
