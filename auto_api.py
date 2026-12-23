
""
import os, re, sys, json, glob, shutil, subprocess, time, datetime as dt, traceback
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import nowin

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(HERE, "결과")
STATE = os.path.join(RES, "_API자동상태.json")
LOG = os.path.join(RES, "_API자동로그.md")
LOCK = os.path.join(RES, "_API자동.lock")
NO_WINDOW = 0x08000000 if os.name == "nt" else 0

def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M")

def jload(p, d):
    try:
        return json.load(open(p, encoding="utf-8"))
    except Exception:
        return d

def jsave(p, d):
    tmp = p + ".tmp"
    json.dump(d, open(tmp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    os.replace(tmp, p)

def save_rec(key, rec):
    ""
    lk = STATE + ".lk"
    for _ in range(300):
        try:
            fd = os.open(lk, os.O_CREAT | os.O_EXCL | os.O_WRONLY); os.close(fd); break
        except FileExistsError:
            try:
                if dt.datetime.now().timestamp() - os.path.getmtime(lk) > 30:
                    os.remove(lk); continue
            except OSError:
                pass
            time.sleep(0.2)
    try:
        st = jload(STATE, {})
        st[key] = rec
        jsave(STATE, st)
        return st
    finally:
        try:
            os.remove(lk)
        except OSError:
            pass

def month_used(st, ym):
    return sum(float(v.get("비용_원") or 0) for v in st.values() if str(v.get("시각", ""))[:7] == ym)

def pick(cfg, C, st, only=None):
    work = cfg.get("work_root") or os.path.join(os.path.dirname(os.path.normpath(cfg["dest_root"])), "자동결산")
    eq = jload(os.path.join(work, "_자동결산상태.json"), {})
    since = C.get("자동_시작일", "2026-11-04")
    jobs, seen = [], set()
    for k, v in eq.items():
        if v.get("상태") != "완료" or not v.get("기준일") or not (v.get("SPC폴더") or v.get("수집함")):
            continue
        if str(v.get("시각", "")) < since:
            continue
        ref = v.get("SPC폴더") or v.get("수집함")
        spc = os.path.basename(os.path.normpath(ref))
        if only and only not in spc:
            continue
        cut = v["기준일"]
        key = f"{spc}|{cut}"
        if key in seen:
            continue
        seen.add(key)
        old = st.get(key, {})
        if old.get("상태") in ("완료", "예산소진") and int(old.get("받은수", 0)) >= int(v.get("받은수", 0)):
            continue
        if old.get("상태") == "오류" and int(old.get("시도", 0)) >= 2 and int(old.get("받은수", 0)) >= int(v.get("받은수", 0)):
            continue
        jobs.append(dict(key=key, spc=spc, cut=cut, ref=ref, box=v.get("수집함"), n=int(v.get("받은수", 0)), qk=k))
    try:
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.normpath(cfg["dest_root"])), "수집"))
        import scope
        SC = scope.load(cfg)
        for j in jobs:
            e = SC.match(j["spc"])
            if e and e.get("결산월"):
                j["결산월"] = e["결산월"]
    except Exception:
        pass
    jobs.sort(key=lambda j: j["cut"])
    return jobs

def sub(args, log, timeout):
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    r = subprocess.run(args, cwd=HERE, capture_output=True, text=True, encoding="utf-8", errors="replace",
                       env=env, stdin=subprocess.DEVNULL, timeout=timeout, creationflags=NO_WINDOW)
    return r.returncode, r.stdout or "", r.stderr or ""

def human_b(cap, cut):
    ""
    try:
        ym = str(cut)[:7].replace("-", ".")
        spc = (cap or {}).get("spc_dir")
        if not spc or not os.path.isdir(spc) or len(ym) != 7:
            return ""
        W = (lambda q: "\\\\?\\" + os.path.abspath(q)) if os.name == "nt" else (lambda q: q)
        hits = []
        for r_, _, fs in os.walk(W(spc)):
            for f in fs:
                if f.startswith("B.") and f.lower().endswith(".xlsx") and f"({ym})" in f and "rvd" in f.lower() and not f.startswith("~$"):
                    q = os.path.join(r_, f)
                    hits.append((os.path.getmtime(q), q))
        return max(hits)[1] if hits else ""
    except Exception:
        return ""

def start_files(cap, eng):
    ""
    name = None
    try:
        for line in open(os.path.join(eng, "검토요약.md"), encoding="utf-8"):
            if line.startswith("- 기장 A:") and "`" in line:
                name = line.split("`")[1].split(": ", 1)[-1].strip()
                break
    except Exception:
        return []
    spc = (cap or {}).get("spc_dir")
    if not name or not spc or not os.path.isdir(spc):
        return []
    W = (lambda q: "\\\\?\\" + os.path.abspath(q)) if os.name == "nt" else (lambda q: q)
    hits = []
    for r_, _, fs in os.walk(W(spc)):
        if name in fs:
            q = os.path.join(r_, name)
            try:
                hits.append((os.path.getmtime(q), q))
            except OSError:
                pass
    out = [max(hits)[1]] if hits else []
    base = os.path.join(os.path.dirname(eng), "_기준")
    yy = os.path.basename(eng)
    if os.path.isdir(base):
        for d_ in sorted(os.listdir(base)):
            if re.fullmatch(r"\d\d\.\d\d", d_) and d_ < yy:
                out += [os.path.join(base, d_, f) for f in os.listdir(os.path.join(base, d_)) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    return out

def wp_head_check(xlsx, cut):
    ""
    import openpyxl
    try:
        c = dt.date.fromisoformat(str(cut)[:10])
    except Exception:
        return []
    L = []
    for f in xlsx or []:
        if "_A_" not in os.path.basename(f):
            continue
        try:
            wb = openpyxl.load_workbook(f, read_only=True)
        except Exception:
            continue
        kis = {}
        for ws in wb.worksheets:
            if re.match(r"(분개장|전체분개장|기준가격대장|계정코드|신탁명세서|\(\d\)|질의)", ws.title):
                continue
            for r in ws.iter_rows(max_row=30, values_only=True):
                for v in r:
                    if not isinstance(v, str):
                        continue
                    m = re.search(r"제\s*(\d+)\s*\(\s*당\s*\)\s*기", v)
                    if m:
                        kis.setdefault(int(m.group(1)), set()).add(ws.title)
                    d = re.search(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*(까지|현재)", v) if m else None
                    if d is None and re.search(r"\(\s*당기말\s*\)", v):
                        d = re.search(r"(\d{4})[.\-](\d{1,2})[.\-](\d{1,2})", v)
                    if d:
                        try:
                            e = dt.date(int(d.group(1)), int(d.group(2)), int(d.group(3)))
                        except ValueError:
                            continue
                        if e != c:
                            L.append(f"{os.path.basename(f)} {ws.title}: '{v.strip()[:60]}' - 당기말 {e} ≠ 결산일 {c}")
        if len(kis) > 1:
            L.append(f"{os.path.basename(f)}: '(당) 기' 기수가 시트마다 다름 " + ", ".join(f"제{k}기({len(v)}시트)" for k, v in sorted(kis.items())))
    return L

def dsd_period_meta(p):
    ""
    import zipfile as _zf
    if os.environ.get("SPC_DSD_PERIOD_META", "1") == "0" or not p or not os.path.isfile(p):
        return 0
    def _rep(m):
        tag, body = m.group(1), m.group(2)
        d = re.findall(r"\d+", re.sub(r"<[^>]+>", "", body))
        if len(d) < 3 or len(d[0]) != 4:
            return m.group(0)
        return re.sub(r'AUNITVALUE="\d*"', f'AUNITVALUE="{d[0]}{d[1].zfill(2)}{d[2].zfill(2)}"', tag) + body
    try:
        z = _zf.ZipFile(p); ent = [(i, z.read(i.filename)) for i in z.infolist()]; z.close()
        out, k = [], 0
        for zi0, b in ent:
            if zi0.filename == "contents.xml":
                s = b.decode("utf-8")
                s2 = re.sub(r'(<TU\b[^>]*AUNIT="PERIOD(?:FROM|TO)2?"[^>]*>)(.*?)(?=</TU>)', _rep, s, flags=re.S)
                k = int(s2 != s); b = s2.encode("utf-8")
            out.append((zi0, b))
        if not k:
            return 0
        tmp = p + ".tmp"
        with _zf.ZipFile(tmp, "w", compression=_zf.ZIP_DEFLATED) as zz:
            for zi0, b in out:
                zi = _zf.ZipInfo(zi0.filename, date_time=zi0.date_time); zi.compress_type = zi0.compress_type
                zi.create_system = zi0.create_system; zi.external_attr = zi0.external_attr; zi.flag_bits = zi0.flag_bits & 0x800
                zz.writestr(zi, b)
        os.replace(tmp, p)
        return 1
    except Exception:
        return 0

def a9_period_check(eng_dsd, acc_dsd):
    ""
    if os.environ.get("SPC_A9", "1") == "0" or not eng_dsd or not acc_dsd:
        return ""
    import zipfile
    def heads(p):
        try:
            x = zipfile.ZipFile(p).read("contents.xml").decode("utf-8", "ignore")
        except Exception:
            return None
        t = re.sub(r"<[^>]+>", " ", x)
        return {k: len(re.findall(k, t)) for k in ("3개월", "누적")}
    a, b = heads(eng_dsd), heads(acc_dsd)
    if not a or not b or a == b:
        return ""
    return f"본표 기간 열 표기가 엔진 초안과 다름(엔진 3개월 {a['3개월']}·누적 {a['누적']} → 회계사 3개월 {b['3개월']}·누적 {b['누적']}) - 엔진 초안 기간 구성으로 되돌릴 것"

def review(dsd, xlsx, out, prior=None, start=(), cut=None):
    rp = os.path.join(HERE, "리뷰", "review.py")
    if not os.path.exists(rp) or not dsd:
        return None
    rc, so, se = sub([sys.executable, rp, "--dsd", dsd, "--out", out, "--json"] + (["--prior", prior] if prior and os.path.exists(prior) else [])
                     + (["--start"] + list(start) if start else [])
                     + ["--xlsx"] + xlsx, None, 900)
    try:
        js = json.loads(so[so.index("["):so.rindex("]") + 1])
        c = {}
        for x in js:
            c[x.get("등급")] = c.get(x.get("등급"), 0) + 1
        hd = wp_head_check(xlsx, cut) if cut else []
        if hd:
            c["보통"] = c.get("보통", 0) + len(hd)
            with open(out, "a", encoding="utf-8") as fo:
                fo.write("\n\n## 조서 머리 기수·기간 = 결산일 (보통)\n" + "\n".join(f"- 보통: {x}" for x in hd) + "\n")
        return c
    except Exception:
        return {"검사 실패": 1} if rc else {}

class NeedCopy(Exception):
    pass

def to_copy(j, cfg, log):
    ""
    if not cfg.get("spc_root") or not cfg.get("place_root"):
        return
    import importlib.util
    sp = importlib.util.spec_from_file_location("작업전점검", os.path.join(HERE, "작업전점검.py"))
    P = importlib.util.module_from_spec(sp); sp.loader.exec_module(P)
    t1, src = P.find_spc(cfg["spc_root"], j["spc"])
    t2, dst = P.find_spc(cfg["place_root"], j["spc"])
    if not src:
        return
    if not dst:
        raise NeedCopy(f"사본 폴더 없음({cfg['place_root']}\\{t1}\\{os.path.basename(src)})")
    miss, old = P.compare(src, dst, dt.datetime.fromisoformat(j["cut"]))
    if miss or old:
        with open(os.path.join(RES, "_확인요청.md"), "a", encoding="utf-8") as fh:
            fh.write(f"\n## {now()} {j['spc']} {j['cut']} - 사본에 없는 파일 {len(miss)}개, 원본이 더 새로운 파일 {len(old)}개 (복사 확인 필요, 작업 안 함)\n"
                     + "".join(f"- 없음: {x}\n" for x in miss[:50]) + "".join(f"- 옛 파일: {x}\n" for x in old[:50]))
        raise NeedCopy(f"사본에 없는 파일 {len(miss)}개·옛 파일 {len(old)}개 - 결과\\_확인요청.md, 확인 뒤 작업전점검.py --copy")
    j["ref"] = dst
    log(f"  자료 위치: 자동화용 사본 {dst} (원본과 같음 확인)")

API_ONLY = {"xlcalc.py", "build_B.py"}

def engine_guard(cfg):
    ""
    main = os.path.dirname(os.path.normpath(cfg.get("dest_root") or ""))
    head = "?"
    try:
        ref = open(os.path.join(main, ".git", "HEAD"), encoding="utf-8").read().strip()
        if ref.startswith("ref: "):
            r = ref[5:]
            q = os.path.join(main, ".git", *r.split("/"))
            head = open(q, encoding="utf-8").read().strip() if os.path.exists(q) else next(
                (l.split()[0] for l in open(os.path.join(main, ".git", "packed-refs"), encoding="utf-8") if l.strip().endswith(r)), "?")
        else:
            head = ref
    except Exception:
        pass
    diff, n = [], 0
    for sub_ in (("표준화", "변환기"), ("표준화", "표준양식")):
        a_dir, m_dir = os.path.join(HERE, "engine", *sub_), os.path.join(main, *sub_)
        if not os.path.isdir(a_dir) or not os.path.isdir(m_dir):
            return False, f"엔진 확인 못 함(폴더 없음: {m_dir})"
        for f in sorted(os.listdir(m_dir)):
            if not f.endswith(".py") or f in API_ONLY:
                continue
            n += 1
            ap = os.path.join(a_dir, f)
            try:
                same = os.path.exists(ap) and open(ap, "rb").read().replace(b"\r", b"") == open(os.path.join(m_dir, f), "rb").read().replace(b"\r", b"")
            except OSError:
                same = False
            if not same:
                diff.append(f)
    line = f"엔진 확인: 개발 HEAD {head[:7]} · 비교 {n}개 파일 · " + ("API 사본 같음" if not diff else f"다름 {len(diff)}개({', '.join(diff[:8])})")
    return not diff, line

def res_name(spc, cfg):
    ""
    try:
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.normpath(cfg["dest_root"])), "수집"))
        import scope
        SC = scope.load(cfg)
        e = SC.match(spc)
        if not e:
            return spc
        if os.environ.get("SPC_RES_DIGITS", "1") != "0" and re.findall(r"\d+", spc) != re.findall(r"\d+", re.sub(r"\(.*?\)", "", e.get("이름") or "")) \
                and re.findall(r"\d+", spc) and re.findall(r"\d+", re.sub(r"\(.*?\)", "", e.get("이름") or "")):
            return spc
        have = [d for d in os.listdir(RES) if not d.startswith("_") and os.path.isdir(os.path.join(RES, d))
                and (lambda x: x is not None and x.get("이름") == e.get("이름"))(SC.match(d))]
        if os.environ.get("SPC_RES_DIGITS", "1") != "0" and re.findall(r"\d+", spc):
            have = [d for d in have if not re.findall(r"\d+", re.sub(r"\(.*?\)", "", d)) or re.findall(r"\d+", re.sub(r"\(.*?\)", "", d)) == re.findall(r"\d+", spc)]
        if os.environ.get("SPC_RES_SIM", "1") != "0" and not re.findall(r"\d", spc):
            import difflib
            kk = lambda x: re.sub(r"\(.*?\)|㈜|주식회사|유동화전문|유한회사|\s", "", x)
            have = [d for d in have if difflib.SequenceMatcher(None, kk(spc), kk(d)).ratio() >= 0.85]
        if spc in have:
            return spc
        if have:
            return max(have, key=lambda d: os.path.getmtime(os.path.join(RES, d)))
        return re.sub(r'[\\/:*?"<>|]', "", e.get("이름") or spc).strip() or spc
    except Exception:
        return spc

def stage_dir(spc, yy):
    ""
    d = os.path.join(RES, "_시험보관", spc, yy, f"{yy}_API_{dt.datetime.now():%m%d%H%M%S}")
    os.makedirs(d)
    return d

def _score(folder):
    ""
    imp, x6 = 0, 0.0
    try:
        for line in open(os.path.join(folder, "리뷰검사.md"), encoding="utf-8"):
            if re.match(r"\|\s*중요\s*\|", line):
                imp += 1
                if re.match(r"\|\s*중요\s*\|\s*X6", line):
                    x6 += sum(abs(float(n.replace(",", ""))) for n in re.findall(r"차이 (-?[\d,]+)", line))
    except OSError:
        return None
    return imp, x6

def _has_dsd(folder):
    return any(f.lower().endswith(".dsd") for _, _, fs in os.walk(folder) for f in fs) if os.path.isdir(folder) else False

def _sibling(folder):
    ""
    if any("서식초안" in f for f in os.listdir(folder) if f.lower().endswith(".dsd")):
        return True
    try:
        return "다른 SPC 검토보고서" in open(os.path.join(folder, "엔진_검토요약.md"), encoding="utf-8").read() and \
            not any(f.lower().endswith(".dsd") and "회계사" in f and "서식초안" not in f for f in os.listdir(folder))
    except OSError:
        return False

def verdict(folder):
    if not _has_dsd(folder):
        return "쓰지 말 것", "DSD 없음(엔진만·기준 보고서 없음 등)"
    sc = _score(folder)
    if sc is None:
        return "확인 후 가능", "리뷰검사 없음"
    imp, x6 = sc
    txt = open(os.path.join(folder, "리뷰검사.md"), encoding="utf-8").read() if os.path.exists(os.path.join(folder, "리뷰검사.md")) else ""
    if re.search(r"\|\s*중요\s*\|\s*X5", txt):
        return "쓰지 말 것", f"리뷰 중요 {imp}(X5 다른 SPC 이름)"
    inh = re.findall(r"\|\s*보통\s*\|\s*X1\s*\|[^|]*\|[^|]*이어받음[^|]*오류값 (\d+)칸", txt)
    if imp == 0 and inh:
        return "확인 후 가능", f"리뷰 중요 0, 전기 조서 오류값 {sum(map(int, inh))}칸 사람 정리 필요"
    if imp == 0 and _sibling(folder):
        return "확인 후 가능", "리뷰 중요 0, 서식 초안: 다른 SPC 보고서 바탕(문장·명세 사람 확인)"
    if imp == 0:
        return "리뷰 올림 가능", "리뷰 중요 0"
    return "확인 후 가능", f"리뷰 중요 {imp}" + (f", B≠A 차이 합 {x6:,.0f}원" if x6 else "")

def human_line(folder):
    ""
    try:
        rows = [l for l in open(os.path.join(folder, "리뷰검사.md"), encoding="utf-8") if re.match(r"\|\s*(중요|보통|확인)\s*\|", l)]
    except OSError:
        return "사람 확인: 못 셈(리뷰검사 없음)\n"
    inh = [l for l in rows if re.match(r"\|\s*보통\s*\|\s*X1\s*\|", l) and "이어받음" in l]
    cells = sum(int(m) for l in inh for m in re.findall(r"오류값 (\d+)칸", l)[:1])
    d = [l for l in rows if l not in inh and re.match(r"\|[^|]*\|\s*D\d", l)]
    x = [l for l in rows if l not in inh and re.match(r"\|[^|]*\|\s*X\d", l)]
    etc = len(rows) - len(inh) - len(d) - len(x)
    imp = sum(1 for l in rows if re.match(r"\|\s*중요", l))
    return (f"사람 확인: {len(rows)}건(중요 {imp}) = 이어받음 {len(inh)}건({cells}칸) · D {len(d)} · X {len(x)}" + (f" · 그 밖 {etc}" if etc else "")
            + " (리뷰검사 중요·보통·확인 줄, 낮음 뺌)\n")

def inherited_line(folder):
    ""
    L = []
    try:
        for line in open(os.path.join(folder, "리뷰검사.md"), encoding="utf-8"):
            m = re.match(r"\|\s*보통\s*\|\s*X1\s*\|([^|]*)\|[^|]*이어받음[^|]*오류값 (\d+)칸: ([^|·]*)", line)
            if m:
                L.append(f"전기 조서 오류값 {m.group(2)}칸 — 사람 정리 필요({m.group(1).strip()}: {m.group(3).strip()[:300]})\n")
    except OSError:
        pass
    return "".join(L)

def spc_nk(x):
    ""
    x = re.sub(r"\(유\)|\(주\)|㈜|유한회사|주식회사|유동화전문|회사|\s", "", x)

    def f(m):
        n = cur = 0
        for c in m[1]:
            if c in "일이삼사오육칠팔구":
                cur = "일이삼사오육칠팔구".index(c) + 1
            else:
                n += (cur or 1) * {"십": 10, "백": 100, "천": 1000}[c]
                cur = 0
        return f"제{n + cur}차"
    return re.sub(r"제([일이삼사오육칠팔구십백천]+)차", f, x)

def rejudge(final, log):
    ""
    final = os.path.normpath(final)
    yy, spc = os.path.basename(final), os.path.basename(os.path.dirname(final))
    eng = os.path.join(RES, "_엔진", spc, yy)
    if not os.path.isdir(eng):
        nk = spc_nk
        same = [x for x in os.listdir(os.path.join(RES, "_엔진")) if nk(x) == nk(spc) and os.path.isdir(os.path.join(RES, "_엔진", x, yy))]
        if len(same) == 1:
            eng = os.path.join(RES, "_엔진", same[0], yy)
    import pickle
    if not os.path.exists(os.path.join(eng, "_엔진상태.pkl")):
        sp = os.path.join(final, "_상태.txt")
        old = open(sp, encoding="utf-8").read() if os.path.exists(sp) else ""
        body = "".join(l + "\n" for l in old.splitlines() if not l.startswith(("사람 확인:", "전기 조서 오류값")))
        open(sp, "w", encoding="utf-8").write(body + f"상태 줄 다시 씀: {now()} (엔진 상태 없음 - 리뷰는 다시 안 함)\n" + human_line(final) + inherited_line(final))
        log(f"- 재판정 {spc} {yy}: 엔진 상태 없음 → '사람 확인' 줄만 / {human_line(final).strip()}")
        return None, None, []
    cap = pickle.load(open(os.path.join(eng, "_엔진상태.pkl"), "rb"))
    if os.environ.get("SPC_PATHMAP") and cap.get("spc_dir"):
        a_, b_ = os.environ["SPC_PATHMAP"].split("=", 1)
        cap["spc_dir"] = cap["spc_dir"].replace(a_, os.path.expanduser(b_)).replace("\\", "/")
    dsd = next(iter(sorted(glob.glob(os.path.join(final, "*.dsd")))), None)
    xl = [x for x in glob.glob(os.path.join(final, "*.xlsx")) if "_B_이어쓰기" not in x and not os.path.basename(x).startswith("~$")]
    c_ = cap.get("cut")
    os.environ["SPC_HUMAN_B"] = human_b(cap, c_.strftime("%Y-%m-%d") if hasattr(c_, "strftime") else str(c_))
    rv = review(dsd, xl, os.path.join(final, "리뷰검사.md"), (cap.get("DSD") or {}).get("prior"), start_files(cap, eng))
    cost = float(jload(os.path.join(final, "_API비용.json"), {}).get("사용_원", 0))
    cut = cap["cut"]
    j = dict(spc=spc, cut=cut.strftime("%Y-%m-%d") if hasattr(cut, "strftime") else str(cut))
    info = {"A검증": (cap.get("R") or {}).get("A검증"), "확인수": len((cap.get("R") or {}).get("확인") or [])}
    rv = x8_line(final, j["cut"], rv, log)
    stops = write_mail(final, j, yy, cost, rv, info)
    v, r = verdict(final)
    old = open(os.path.join(final, "_상태.txt"), encoding="utf-8").read() if os.path.exists(os.path.join(final, "_상태.txt")) else ""
    keep = "".join(l + "\n" for l in old.splitlines() if l.startswith(("만든 때", "API 비용", "교체 기준", "사람 rvd", "B:", "확인")))
    open(os.path.join(final, "_상태.txt"), "w", encoding="utf-8").write(
        f"판정: {v}\n까닭: {r}\n재판정: {now()} (0원, 리뷰·메일만 다시)\n" + keep + human_line(final) + inherited_line(final))
    log(f"- 재판정 {spc} {yy}: 리뷰 {rv} / 판정 {v} ({r}) / " + ("멈춤 " + "; ".join(stops)[:200] if stops else "메일 초안 만듦"))
    return v, rv, stops

HUMAN_MARKS = ("추가자료", "[이행검토]", "[A]", ".bak")

def keep_reason(final, new):
    ""
    if os.path.exists(os.path.join(final, "_교체금지.txt")):
        return "교체 안 함: _교체금지.txt"
    if glob.glob(os.path.join(final, "*.보류")):
        return "교체 안 함: 메일 초안 .보류"
    if os.environ.get("SPC_REHEARSAL") == "1" or "--리허설" in sys.argv:
        return "교체 안 함: 리허설 실행"
    def marks(root):
        return {os.path.relpath(os.path.join(r, f), root) for r, ds, fs in os.walk(root) for f in fs + ds
                if any(m in f for m in HUMAN_MARKS)}
    lost = sorted(marks(final) - marks(new))
    if lost:
        return f"교체 안 함: 앞 판의 사람 손 흔적 {len(lost)}개가 새 판에 없음({', '.join(lost[:3])})"
    return ""

def promote(spc, yy, new, cost, log):
    ""
    final = os.path.join(RES, spc, yy)
    sn, so_ = _score(new), (_score(final) if os.path.isdir(final) else None)
    dn, do_ = _has_dsd(new), (_has_dsd(final) if os.path.isdir(final) else False)
    if do_ and not dn:
        better = False
    else:
        better = so_ is None or (dn and not do_) or (sn is not None and (sn[0], sn[1]) < (so_[0], so_[1]))
    why = ("기존 없음" if so_ is None else f"새 {sn} vs 기존 {so_} (중요 수, X6 차이 합)")
    block = keep_reason(final, new) if os.path.isdir(final) else ""
    if block:
        better, why = False, f"{block} · {why}"
    if not better:
        log(f"  기존 최선본 유지(결과\\{spc}\\{yy}) - {why}, 새 결과는 {os.path.relpath(new, RES)}")
        return final, False
    if os.path.isdir(final):
        keep = os.path.join(RES, "_시험보관", spc, yy, f"{yy}_이전{dt.datetime.now():%m%d%H%M%S}")
        os.makedirs(os.path.dirname(keep), exist_ok=True)
        shutil.move(final, keep)
        with open(os.path.join(RES, "_시험보관", "_옮김기록.md"), "a", encoding="utf-8") as fh:
            fh.write(f"- {now()} {spc} {yy}: 결과\\{spc}\\{yy} → {os.path.relpath(keep, RES)} (auto_api 교체, {why})\n")
    shutil.copytree(new, final)
    v, r = verdict(final)
    open(os.path.join(final, "_상태.txt"), "w", encoding="utf-8").write(
        f"판정: {v}\n까닭: {r}\n만든 때: {now()} (auto_api, 원본 실행 폴더 {os.path.relpath(new, RES)})\n"
        f"API 비용(같은 결산 누적): {cost:,.0f}원\n교체 기준: {why}\n사람 rvd 일치율: PC 채점 뒤 채움\n" + human_line(final) + inherited_line(final))
    log(f"  결과\\{spc}\\{yy} 교체 - {why} / 판정 {v}")
    return final, True

def exc_for(j):
    ""
    x = jload(os.path.join(HERE, "예외예산.json"), {}).get(f"{j['spc']}|{j['cut']}")
    if not x or not float(x.get("상한_원", 0) or 0):
        return None
    top = 20000.0 if x.get("승인_20000") else 15000.0
    return dict(x, 상한_원=min(float(x["상한_원"]), top))

def engine_only(j, C, log, eng, info, cap, yy):
    ""
    dest = stage_dir(j.get("res") or j["spc"], yy)
    for k, p in ((cap.get("R") or {}).get("파일") or {}).items():
        if p and os.path.isfile(p):
            shutil.copy2(p, os.path.join(dest, os.path.basename(p)))
    if os.path.exists(os.path.join(eng, "검토요약.md")):
        shutil.copy2(os.path.join(eng, "검토요약.md"), os.path.join(dest, "엔진_검토요약.md"))
    dsd = next(iter(sorted(glob.glob(os.path.join(dest, "*.dsd")))), None)
    rv = review(dsd, glob.glob(os.path.join(dest, "*.xlsx")), os.path.join(dest, "리뷰검사.md"), (cap.get("DSD") or {}).get("prior"), start_files(cap, eng))
    why = "워크페이퍼(리츠·펀드) 꼴" if (cap.get("R") or {}).get("A검증") == "생략(워크페이퍼)" else "자금판 생성 A 없이 작성자(기장) A로만 만든 결산"
    M = [f"# {j['spc']} {yy} - API 버전: 엔진 초안만 ({now()})", "",
         f"- 회계사 에이전트 안 돌림(유료 0원): {why} - 에이전트가 이어받을 분개 묶음이 없음",
         f"- 엔진 초안: A 검증 {info.get('A검증')}, 사람 확인 {info.get('확인수')}개",
         "- 리뷰검사: " + ("검사 못 함" if rv is None else (", ".join(f"{k} {v}" for k, v in rv.items()) or "지적 없음")),
         "- 보고서일은 비워 둠(사람이 입력).", ""]
    open(os.path.join(dest, "작업메모.md"), "w", encoding="utf-8").write("\n".join(M))
    log(f"  엔진만: {why} → 에이전트 생략")
    return promote(j.get("res") or j["spc"], yy, dest, 0.0, log)[0], 0.0, rv

def ihaeng(j, X, log, eng, cap, yy):
    ""
    sd = cap.get("spc_dir") or ""
    wp, doc = X.get("직전조서", ""), X.get("직전보고서", "")
    log(f"  [예외·이행검토] 누적 상한 {X['상한_원']:,.0f}원 · 단계 {float(X.get('단계상한_원', 4000)):,.0f}원")
    rc, so, se = sub([sys.executable, os.path.join(HERE, "ihaeng_run.py"), "--eng", eng, "--budget", str(X["상한_원"]), "--stage", str(X.get("단계상한_원", 4000)),
                      "--wp", wp, "--doc", doc, "--cut", j["cut"], "--todo", str(X.get("남은일", ""))], log, 120 * 60)
    ih = os.path.join(eng, "_이행검토")
    cost = float(jload(os.path.join(eng, "_회계사", "_API비용.json"), {}).get("사용_원", 0))
    if rc:
        raise RuntimeError(f"이행검토 실패(코드 {rc}, 비용 {cost:,.0f}원): {(se or so).strip()[-300:]}")
    dest = os.path.join(RES, j.get("res") or j["spc"], yy, f"[이행검토]{j['spc']}")
    for sub_ in ("보고서", "일반조서", "회사제시"):
        os.makedirs(os.path.join(dest, sub_), exist_ok=True)
    for f in os.listdir(ih):
        p = os.path.join(ih, f)
        if f.lower().endswith(".docx"):
            shutil.copy2(p, os.path.join(dest, "보고서", f))
        elif f.lower().endswith(".xlsx") and not f.startswith("~$"):
            shutil.copy2(p, os.path.join(dest, "일반조서", f))
        elif f in ("작업기록.md", "_실행로그.txt"):
            shutil.copy2(p, os.path.join(dest, f))
    src = os.path.join(sd, X.get("회사제시_폴더", "")) if X.get("회사제시_폴더") else ""
    if src and os.path.isdir(src):
        for f in os.listdir(src):
            if os.path.isfile(os.path.join(src, f)) and not f.startswith("~$"):
                shutil.copy2(os.path.join(src, f), os.path.join(dest, "회사제시", f))
    log(f"  이행검토 묶음 → {os.path.relpath(dest, HERE)} (누적 {cost:,.0f}원)")
    return dest, cost, {}

def wp_end(cap):
    ""
    if "A" in cap:
        return None
    f = ((cap.get("R") or {}).get("파일") or {}).get("A")
    if not f or not os.path.isfile(f):
        return None
    try:
        sys.path.insert(0, os.path.join(HERE, "engine", "표준화", "변환기"))
        import wp_adapt
        return wp_adapt.period_of_wp(f)[1]
    except Exception:
        return None

def wp_cut(cap, cut):
    ""
    e0 = wp_end(cap)
    try:
        c = dt.date.fromisoformat(str(cut)[:10])
    except Exception:
        return None
    if e0 and e0 < c and (c - e0).days <= 45 and os.environ.get("SPC_WP_CUT_NEAR", "1") != "0":
        return e0.isoformat()
    if not e0 or (e0.month, e0.day) == (c.month, c.day) or e0.month != c.month:
        return None
    try:
        n = dt.date(c.year, e0.month, e0.day)
    except ValueError:
        return None
    return n.isoformat() if n < c else None

def x8_line(dest, cut, rv, log):
    m = no_cash(dest, cut)
    if m:
        with open(os.path.join(dest, "리뷰검사.md"), "a", encoding="utf-8") as fo:
            fo.write(f"\n| 중요 | X8 | 거래내역 | {m} |\n")
        rv = dict(rv or {}, 중요=int((rv or {}).get("중요", 0)) + 1)
        log(f"  [멈춤] {m}")
    return rv

def no_cash(dest, cut):
    ""
    if os.environ.get("SPC_X8", "1") == "0":
        return ""
    try:
        import openpyxl
        a = [f for f in glob.glob(os.path.join(glob.escape(dest), "*_A_*.xlsx")) if not os.path.basename(f).startswith("~$")]
        if not a:
            return ""
        c = dt.datetime.fromisoformat(str(cut)[:10])
        wb = openpyxl.load_workbook(a[0], data_only=True, read_only=True)
        if "분개" not in wb.sheetnames:
            return ""
        now = old = adj = 0
        for r in wb["분개"].iter_rows(values_only=True):
            d = next((x for x in r[:3] if isinstance(x, dt.datetime)), None)
            if not d or d > c:
                continue
            days = (c - d).days
            if 111 in r[:9]:
                now += days < 92
                old += 92 <= days < 184
            elif days < 92:
                adj += 1
        if now == 0 and old >= 3 and adj:
            return f"결산 기간 석 달에 보통예금 거래 분개 0건(직전 석 달 {old}건) - 통장 거래내역 없이 만든 결산이라 쓰지 말 것, 거래내역이 오면 다시 만듦"
    except Exception:
        return ""
    return ""

def wp_guard(cap, cut, dest):
    ""
    e0 = wp_end(cap)
    if not e0 or e0.isoformat() == str(cut)[:10]:
        return ""
    try:
        n = sum(1 for l in open(os.path.join(dest, "작업기록.md"), encoding="utf-8") if l.startswith("- [조서]"))
    except OSError:
        n = 0
    return "" if n else f"조서 당기말 {e0} ≠ 결산일 {str(cut)[:10]}인데 조서 고침(wp_set) 0건 - 직전 기 조서 그대로라 쓰지 말 것(롤포워드 필요)"

def _dated(files, cut):
    ""
    c = dt.date.fromisoformat(str(cut)[:10])
    keys = [c.strftime("%Y%m%d"), c.strftime("%y%m%d"), c.strftime("%Y.%m.%d"), c.strftime("%Y-%m-%d"), c.strftime("%y.%m.%d"),
            c.strftime("%Y.%m"), c.strftime("%Y%m")]
    if c.month % 3 == 0:
        keys.append(f"{c:%y}.{c.month // 3}Q")
    for k in keys:
        hit = [f for f in files if k.lower() in os.path.basename(f).lower()]
        if hit:
            return sorted(hit, key=os.path.getmtime)[-1]
    for k in (c.strftime("%Y.%m"), c.strftime("%Y-%m"), c.strftime("%Y%m")):
        hit = [f for f in files if k == os.path.basename(os.path.dirname(f))]
        if hit:
            return sorted(hit, key=os.path.getmtime)[-1]
    return None

def wp_roll_step(cap, j, dest, log):
    ""
    e0 = wp_end(cap)
    if not e0 or e0.isoformat() == str(j["cut"])[:10]:
        return ""
    wp = ((cap.get("R") or {}).get("파일") or {}).get("A")
    try:
        import openpyxl
        sn = set(openpyxl.load_workbook(wp, read_only=True).sheetnames)
    except Exception:
        return ""
    if not {"정산표", "분개장", "일반사항"} <= sn:
        return ""
    pool = []
    for d in {j.get("ref"), j.get("box")} - {None, ""}:
        if os.path.isdir(d):
            pool += [os.path.join(r, f) for r, _, fs in os.walk(d) for f in fs
                     if f.lower().endswith((".xls", ".xlsx")) and not f.startswith("~$") and os.path.normcase(os.path.abspath(os.path.join(r, f))) != os.path.normcase(os.path.abspath(wp))]
    jf = _dated([f for f in pool if "분개장" in os.path.basename(f)], j["cut"])
    lf = _dated([f for f in pool if "기준가" in os.path.basename(f)], j["cut"])
    out_txt = os.path.join(dest, "조서롤포워드.txt")
    if not jf or not lf:
        msg = f"[확인] 조서 롤포워드 안 함 - 결산일 {str(j['cut'])[:10]} 이름의 {'분개장' if not jf else ''}{'·' if not jf and not lf else ''}{'기준가격대장' if not lf else ''} 파일 없음(직전 기 조서 당기말 {e0})"
        open(out_txt, "w", encoding="utf-8").write(msg + "\n")
        log(f"  {msg}")
        return msg
    tmp = os.path.join(dest, "_롤포워드자료")
    os.makedirs(tmp, exist_ok=True)

    def xl(p):
        if p.lower().endswith(".xlsx"):
            return p
        q = os.path.join(tmp, os.path.splitext(os.path.basename(p))[0] + ".xlsx")
        try:
            sys.path.insert(0, os.path.join(HERE, "engine", "표준화", "변환기"))
            import xlcalc
            shutil.copy2(xlcalc.to_xlsx(p), q)
        except Exception:
            so_ = shutil.which("soffice") or shutil.which("libreoffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
            subprocess.run([so_, "--headless", "--convert-to", "xlsx", "--outdir", tmp, p], capture_output=True, timeout=300, creationflags=NO_WINDOW)
        return q if os.path.isfile(q) else None
    jx, lx = xl(jf), xl(lf)
    if not jx or not lx:
        msg = "[확인] 조서 롤포워드 안 함 - .xls → .xlsx 바꾸기 실패"
        open(out_txt, "w", encoding="utf-8").write(msg + "\n")
        log(f"  {msg}")
        return msg
    c = dt.date.fromisoformat(str(j["cut"])[:10])
    os.makedirs(os.path.join(dest, "일반조서"), exist_ok=True)
    out = os.path.join(dest, "일반조서", f"{os.path.splitext(os.path.basename(wp))[0]}_롤포워드{c:%y%m%d}.xlsx")
    args = [sys.executable, os.path.join(HERE, "tools", "wp_roll.py"), wp, jx, lx, c.isoformat(), out]
    rc, so, se = sub(args, log, 600)
    head = [f"# 조서 롤포워드(wp_roll, 0원) {now()}", f"- 직전 조서: {os.path.basename(wp)} (당기말 {e0})",
            f"- 분개장: {os.path.basename(jf)} · 기준가격대장: {os.path.basename(lf)}", f"- 결과: {os.path.relpath(out, dest) if rc == 0 else '없음(실패)'}", ""]
    open(out_txt, "w", encoding="utf-8").write("\n".join(head + (so.strip().splitlines() if rc == 0 else [f"[확인] 실패(코드 {rc}): {(se or so).strip()[-300:]}"])) + "\n")
    n = sum(1 for l in so.splitlines() if l.startswith("[확인]"))
    log(f"  [조서] 롤포워드 {'됨' if rc == 0 else '실패'} → {os.path.relpath(out, dest) if rc == 0 else out_txt} · [확인] {n}줄")
    return "" if rc == 0 else "실패"

PAID_LOCK = os.path.join(HERE, "_유료실행.lock")
C_LO_TMO = 900

def ledger(spc, yy, rec):
    ""
    d = os.path.join(RES, "_시험보관", spc, yy)
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, "_실행장부.jsonl"), "a", encoding="utf-8") as fo:
        fo.write(json.dumps(dict({"시각": now()}, **rec), ensure_ascii=False) + "\n")

def _turns(dest):
    try:
        m = re.search(r"(\d+)턴", open(os.path.join(dest, "작업기록.md"), encoding="utf-8").read(2000))
        return int(m.group(1)) if m else None
    except OSError:
        return None

def paid_lock(on):
    ""
    if not on:
        try:
            os.remove(PAID_LOCK)
        except OSError:
            pass
        return
    try:
        if time.time() - os.path.getmtime(PAID_LOCK) > 3 * 3600:
            os.remove(PAID_LOCK)
    except OSError:
        pass
    try:
        fd = os.open(PAID_LOCK, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"{os.getpid()} {now()}".encode()); os.close(fd)
    except FileExistsError:
        raise RuntimeError(f"[0원 멈춤] 다른 유료 실행 중({open(PAID_LOCK, encoding='utf-8', errors='replace').read()[:40]}) - 동시 유료 실행 금지, 끝난 뒤 다시") from None

def roll_input(cap, j, eng, log):
    ""
    a = ((cap.get("R") or {}).get("파일") or {}).get("A")
    if not a or not os.path.isfile(a) or not os.path.normcase(os.path.abspath(a)).startswith(os.path.normcase(os.path.abspath(os.path.join(RES, "_엔진")))):
        log("  [확인] 롤포워드 입력 안 함 - 조서 사본이 결과\\_엔진 안에 없음(원본은 안 바꿈)")
        return ""
    pre = os.path.join(eng, "_롤포워드입력")
    os.makedirs(pre, exist_ok=True)
    msg = wp_roll_step(cap, j, pre, log)
    got = sorted(glob.glob(os.path.join(pre, "일반조서", "*_롤포워드*.xlsx")), key=os.path.getmtime)
    if not got:
        log(f"  [확인] 롤포워드 입력 안 함 - 사본 못 만듦 {msg[:120]}")
        return ""
    bk = a + ".롤포워드전"
    if not os.path.exists(bk):
        shutil.copy2(a, bk)
    shutil.copy2(got[-1], a)
    try:
        sys.path.insert(0, os.path.join(HERE, "engine", "표준화", "변환기"))
        import xlcalc
        old_t = os.environ.get("SPC_XL_TIMEOUT")
        if xlcalc.backend() == "libre":
            os.environ["SPC_XL_TIMEOUT"] = str(C_LO_TMO)
        try:
            xlcalc.recalc_inplace(a)
        finally:
            if old_t is None:
                os.environ.pop("SPC_XL_TIMEOUT", None)
            else:
                os.environ["SPC_XL_TIMEOUT"] = old_t
    except Exception as e:
        shutil.copy2(bk, a)
        raise RuntimeError(f"[0원 멈춤] 롤포워드 입력 사본 재계산 실패({e!r:.120}) - 직전 기 조서로 유료 실행하지 않음(앞 사본으로 되돌림)") from None
    log(f"  [롤포워드 입력] 회계사 조서 = {os.path.basename(got[-1])} (당기말 {wp_end(cap)}), 앞 사본 {os.path.basename(bk)}")
    return a

def human_final(ref, cut):
    ""
    import zipfile as _zf
    want = cut[:4] + cut[5:7]
    try:
        for r, _ds, fs in os.walk(ref):
            for f in fs:
                if not f.lower().endswith(".dsd"):
                    continue
                q = os.path.join(r, f)
                if not ("[A]" in q or re.search(r"_v\d+|최종|날인", f)):
                    continue
                try:
                    m = re.search(r'AUNIT="PERIODTO" AUNITVALUE="(\d{6})', _zf.ZipFile(q).read("contents.xml").decode("utf-8", "ignore"))
                except Exception:
                    continue
                if m and m.group(1) == want:
                    return q
    except Exception:
        pass
    return None

def one(j, C, log):
    yy = j["cut"][2:4] + "." + j["cut"][5:7]
    eng_root = os.path.join(RES, "_엔진")
    os.makedirs(eng_root, exist_ok=True)
    args = [sys.executable, os.path.join(HERE, "시험", "run_engine.py"), j["ref"], j["cut"], eng_root]
    if j.get("box") and os.path.isdir(j["box"]) and os.path.normpath(j["box"]) != os.path.normpath(j["ref"]):
        args += ["--inbox", j["box"]]
    if j.get("결산월"):
        os.environ["SPC_MONTHS_HINT"] = json.dumps({j["spc"]: j["결산월"]}, ensure_ascii=False)
    rc, so, se = sub(args, log, int(C.get("자동_엔진시간_분", 40)) * 60)
    info = None
    for line in reversed(so.strip().splitlines()):
        if line.startswith("{"):
            try:
                info = json.loads(line)
                break
            except Exception:
                pass
    if rc or not info or not info.get("폴더"):
        raise RuntimeError(f"엔진 실패(코드 {rc}): {(se or so).strip()[-300:]}")
    eng = info["폴더"]
    if not os.path.exists(os.path.join(eng, "_엔진상태.pkl")):
        raise RuntimeError("엔진 상태 파일 없음")
    log(f"  엔진: A검증 {info.get('A검증')}, 확인 {info.get('확인수')}개, DSD {'있음' if (info.get('파일') or {}).get('DSD') else '없음 ' + str(info.get('DSD없음') or '')}")
    import pickle
    cap = pickle.load(open(os.path.join(eng, "_엔진상태.pkl"), "rb"))
    nc = None if j.get("_결산일고침") else wp_cut(cap, j["cut"])
    if nc:
        log(f"  [결산일] 조서 당기말 {wp_end(cap)} → 결산일 {nc}로 다시(받은 기준일 {j['cut']}는 월말)")
        return one(dict(j, cut=nc, _결산일고침=True), C, log)
    F_ = (cap.get("R") or {}).get("파일") or {}
    if not F_.get("DSD") and not (cap.get("R") or {}).get("직전조서넘김") and not (F_.get("A") and os.path.isfile(F_["A"])):
        return engine_only(j, C, log, eng, info, cap, yy)

    hf_ = human_final(j["ref"], j["cut"]) if os.environ.get("SPC_HUMAN_FINAL_SKIP", "1") != "0" else None
    if hf_:
        log(f"  [사람 결과 있음] 이 결산 최종 DSD가 SPC 폴더에 있음({os.path.basename(hf_)[-20:]}) - 유료 회계사 안 부름(0원), 엔진 결과만")
        return engine_only(j, C, log, eng, info, cap, yy)
    nc_ = no_cash(eng, j["cut"])
    if nc_:
        raise RuntimeError("[0원 멈춤] " + nc_)
    cost0 = float(jload(os.path.join(eng, "_회계사", "_API비용.json"), {}).get("사용_원", 0))
    X = exc_for(j)
    if X and X.get("모드") == "이행검토":
        return ihaeng(j, X, log, eng, cap, yy)
    if X:
        log(f"  [예외] 이 결산 상한 {X['상한_원']:,.0f}원(누적) · 전부 직접 모드 - 예외예산.json")
    yy_key = j.get("res") or j["spc"]
    cap_won = float(X["상한_원"] if X else C.get("예산_원", 2000))
    left0 = (cap_won if X else max(cap_won, float(C.get("예산_연장_원", 0) or 0))) - cost0
    if cap_won > 1 and left0 < float(C.get("최소남은돈_원", 400)):
        msg = f"[0원 멈춤] 같은 결산 누적 {cost0:,.0f}원 / 상한 {cap_won:,.0f}원 → 남은 {left0:,.0f}원 < 최소 {float(C.get('최소남은돈_원', 400)):,.0f}원 - 회계사 안 돌림(예외예산.json 상한 승인 필요)"
        ledger(yy_key, yy, {"폴더": None, "이번_원": 0, "누적_원": cost0, "턴": 0, "쓰임": False, "까닭": msg})
        raise RuntimeError(msg)
    if cost0 > 0:
        fx, hm = triage(os.path.join(RES, yy_key, yy))
        if fx is not None and hm and not fx and not (X and X.get("롤포워드입력")):
            msg = f"[0원 멈춤] 지금 결과의 리뷰 중요 {len(hm)}건이 모두 API로 못 고치는 것(사람 몫) - 유료 재실행 안 함: " + " / ".join(hm)[:300]
            ledger(yy_key, yy, {"폴더": None, "이번_원": 0, "누적_원": cost0, "턴": 0, "쓰임": False, "까닭": msg})
            raise RuntimeError(msg)
        if fx is not None:
            log(f"  [분류] 지금 결과 중요: API로 고칠 것 {len(fx)} · 사람 몫 {len(hm)}")
    if X and X.get("롤포워드입력"):
        roll_input(cap, j, eng, log)
    mode = (X or {}).get("모드")
    if not X and wp_end(cap) is not None and cost0 > 0 and os.path.isfile(os.path.join(eng, "_회계사", "작업기록.md")):
        mode = "보완"
        X_ = {"단계상한_원": min(2500.0, left0), "남은일": ""}
        log(f"  [이어서] 같은 결산 누적 {cost0:,.0f}원 있음 → --resume(단계 {X_['단계상한_원']:,.0f}원)")
    else:
        X_ = X or {}
    paid_lock(True)
    try:
        rc, so, se = sub([sys.executable, os.path.join(HERE, "agent_run.py"), "--eng", eng, "--budget", str(cap_won)] + (["--full"] if X else [])
                         + (["--resume", "--stage", str(min(float(X_.get("단계상한_원", 2500)), left0)), "--todo", str(X_.get("남은일", ""))] if mode == "보완" else []),
                         log, int(C.get("자동_에이전트시간_분", 150)) * 60)
    finally:
        paid_lock(False)
    ag = os.path.join(eng, "_회계사")
    cost = float(jload(os.path.join(ag, "_API비용.json"), {}).get("사용_원", 0))
    if rc:
        ledger(yy_key, yy, {"폴더": None, "이번_원": round(cost - cost0, 2), "누적_원": cost, "턴": None, "쓰임": False, "까닭": f"에이전트 실패(코드 {rc})"})
        raise RuntimeError(f"에이전트 실패(코드 {rc}, 비용 {cost:,.0f}원): {(se or so).strip()[-300:]}") from None
    dest = stage_dir(j.get("res") or j["spc"], yy)
    for f in os.listdir(ag):
        p = os.path.join(ag, f)
        if os.path.isfile(p) and (f.lower().endswith((".dsd", ".xlsx")) or f in ("작업기록.md", "_API비용.json")) \
                and not f.startswith(("_채점", "~$")):
            shutil.copy2(p, os.path.join(dest, f))
    if os.path.exists(os.path.join(eng, "검토요약.md")):
        shutil.copy2(os.path.join(eng, "검토요약.md"), os.path.join(dest, "엔진_검토요약.md"))
    dsd = next(iter(sorted(glob.glob(os.path.join(dest, "*_회계사*.dsd")))), None)
    xl = [x for x in glob.glob(os.path.join(dest, "*.xlsx")) if "_B_이어쓰기" not in x]
    try:
        import pickle
        prior = ((pickle.load(open(os.path.join(eng, "_엔진상태.pkl"), "rb")).get("DSD") or {}).get("prior"))
    except Exception:
        prior = None
    if dsd_period_meta(dsd):
        log("  [기간] DSD 문서정보 기간을 표지 날짜에 맞춤")
    os.environ["SPC_HUMAN_B"] = human_b(cap, j.get("cut"))
    rv = review(dsd, xl, os.path.join(dest, "리뷰검사.md"), prior, start_files(cap, eng), cut=j.get("cut"))
    a9_ = a9_period_check(next(iter(sorted(glob.glob(os.path.join(eng, "*_자동*.dsd")))), None), dsd)
    if a9_ and rv is not None:
        rv["중요"] = rv.get("중요", 0) + 1
        with open(os.path.join(dest, "리뷰검사.md"), "a", encoding="utf-8") as fo:
            fo.write(f"\n| 중요 | A9 | {a9_} |\n")
        log(f"  [A9] {a9_}")
    fix = []
    try:
        for line in open(os.path.join(ag, "_실행로그.txt"), encoding="utf-8").read().split("== ")[-1].splitlines():
            if "마무리:" in line:
                fix.append(line.split("마무리:", 1)[1].strip())
    except Exception:
        pass
    M = [f"# {j['spc']} {yy} - API 버전 자동 생성 ({now()})", "",
         f"- 기준일 {j['cut']} / 수집 자료 {j['n']}건 받은 뒤 자동결산(토큰 없음) 완료 → 회계사 에이전트",
         f"- API 비용: {cost:,.0f}원 (상한 {float(X['상한_원'] if X else C.get('예산_원', 2000)):,.0f}원{' - 예외(전부 직접 모드)' if X else ''}, 못 끝내면 한 번 {float(C.get('예산_연장_원', 0) or 0):,.0f}원까지 연장, 같은 결산 누적)",
         f"- 엔진 초안: A 검증 {info.get('A검증')}, 사람 확인 {info.get('확인수')}개",
         f"- 리뷰검사(리뷰어 지적 기준): " + ("검사 못 함(리뷰\\review.py 없음 또는 DSD 없음)" if rv is None else
                                         (", ".join(f"{k} {v}" for k, v in rv.items()) or "지적 없음")),
         "- 보고서일은 비워 둠(사람이 입력). 문구는 직전 보고서 그대로를 기준으로 함.",
         "", "## 코드 마무리", ""] + [f"- {x}" for x in fix or ["(없음)"]] + \
        ["", "## 사람이 볼 것", "", "1. 리뷰검사.md의 '중요'·'확인' 항목", "2. 작업기록.md '고친 것(근거)' - 에이전트가 바꾼 분개·DSD 칸과 근거",
         "3. 엔진_검토요약.md '사람이 확인할 것'", "4. 보고서일 입력 후 DSD 상신", ""]
    open(os.path.join(dest, "작업메모.md"), "w", encoding="utf-8").write("\n".join(M))
    try:
        wp_roll_step(cap, j, dest, log)
    except Exception as e:
        log(f"  [확인] 조서 롤포워드 오류: {e}")
    wg = wp_guard(cap, j["cut"], dest)
    if wg:
        with open(os.path.join(dest, "리뷰검사.md"), "a", encoding="utf-8") as fo:
            fo.write(f"\n| 중요 | X7 | 조서 기간 | {wg} |\n")
        rv = dict(rv or {}, 중요=int((rv or {}).get("중요", 0)) + 1)
        log(f"  [멈춤] {wg}")
    rv = x8_line(dest, j["cut"], rv, log)
    write_mail(dest, j, yy, cost, rv, info)
    base = {"폴더": os.path.basename(dest), "이번_원": round(cost - cost0, 2), "누적_원": cost, "턴": _turns(dest)}
    if cost <= cost0 + 0.5:
        log(f"  회계사 0턴(이번 0원) - 엔진 초안만이라 결과\\{j.get('res') or j['spc']}\\{yy} 교체 안 함, 새 결과는 {os.path.relpath(dest, RES)}")
        ledger(yy_key, yy, dict(base, 쓰임=False, 까닭="회계사 0턴 - 엔진 초안만"))
        return dest, cost, rv
    fin, rep = promote(j.get("res") or j["spc"], yy, dest, cost, log)[:2]
    ledger(yy_key, yy, dict(base, 쓰임=bool(rep), 까닭=("교체됨" if rep else "기존 결과보다 낫지 않아 교체 안 함") + (f" · X7 멈춤" if wg else "")))
    return fin, cost, rv

def triage(final):
    ""
    rp = os.path.join(final, "리뷰검사.md")
    if not os.path.isfile(rp):
        return None, None
    fix, human = [], []
    for line in open(rp, encoding="utf-8"):
        m = re.match(r"\|\s*중요\s*\|\s*(\w+)\s*\|([^|]*)\|([^|]*)\|([^|]*)\|", line)
        if not m:
            continue
        code, body, act = m.group(1), m.group(3), m.group(4)
        tag = f"{code} {body.strip()[:80]}"
        if code == "X6" and x6_explained(final, body)[0]:
            human.append(tag + " (설명된 차이)")
        elif code == "X1" and re.search(r"전기 조서|출발 조서|사람 정리", body + act):
            human.append(tag + " (전기 조서 오류값)")
        elif re.search(r"사람|판단", act):
            human.append(tag + " (사람 판단)")
        else:
            fix.append(tag)
    return fix, human

def x6_explained(dest, text):
    ""
    amts = [a.replace(",", "") for a in re.findall(r"차이\s*[-△+]?\s*([\d,]+)", text)]
    if not amts:
        return False, []
    notes = []
    for fn, pat in (("엔진_검토요약.md", r"\[확인\]"), ("_상태.txt", r"^확인")):
        try:
            notes += [l for l in open(os.path.join(dest, fn), encoding="utf-8") if re.search(pat, l)]
        except OSError:
            pass
    blob = " ".join(re.sub(r"(?<=\d),(?=\d{3})", "", l) for l in notes)
    left = [a for a in amts if int(a) > 10 and not re.search(rf"(?<!\d){a}(?!\d)", blob)]
    return not left, left

def write_mail(dest, j, yy, cost, rv, info):
    ""
    stops, explained = [], []
    try:
        for line in open(os.path.join(dest, "리뷰검사.md"), encoding="utf-8"):
            m = re.match(r"\|\s*중요\s*\|\s*(X5|X6|X7|X8|D28)\s*\|([^|]*)\|([^|]*)\|", line)
            if m and m.group(1) == "X6" and x6_explained(dest, m.group(3))[0]:
                explained.append(m.group(3).strip()[:160])
            elif m:
                left = x6_explained(dest, m.group(3))[1] if m.group(1) == "X6" else []
                stops.append(f"{m.group(1)} {m.group(3).strip()[:160]}" + (f" (설명 안 된 차이: {', '.join(f'{int(x):,}' for x in left)})" if left else ""))
            m = re.match(r"\|\s*중요\s*\|\s*X1\s*\|([^|]*)\|([^|]*)\|", line)
            if m and (k := re.search(r"계정 이름 있는 줄 (\d+)칸", m.group(2))) and int(k.group(1)) > 0:
                stops.append(f"X1 {m.group(2).strip()[:160]}")
    except OSError:
        pass
    mp = os.path.join(dest, "검토요청_메일초안.txt")
    if stops:
        if os.path.exists(mp):
            os.replace(mp, mp + ".멈춤전")
        open(os.path.join(dest, "검토요청_멈춤.txt"), "w", encoding="utf-8").write(
            "\n".join([f"[멈춤] 사람 확인 - {j['spc']} {yy}: 리뷰 '중요' X5·X6(또는 계정 줄 X1)이 있어 검토요청 메일 초안을 만들지 않음", ""]
                      + [f"- {x}" for x in stops] + ["", "리뷰검사.md에서 위 항목을 고친 뒤 auto_api를 다시 돌리면 초안이 생김."]))
        return stops
    imp = (rv or {}).get("중요", 0)
    L = [f"제목: [검토요청] {j['spc']} {yy} 결산(API 버전 자동 생성)", ""] + ([f"[확인] {len(explained)}건 - B 결산보정 ≠ A 차이가 검토요약 [확인] 줄로 설명됨(금액·까닭 먼저 확인해 주세요):"] + [f"  - {x}" for x in explained] + [""] if explained else []) + (["[서식 초안: 다른 SPC 보고서 바탕] 주석 문장·명세(차주·사채 회차·주주)·날짜를 먼저 확인해 주세요.", ""] if _sibling(dest) else []) + ["안녕하세요.", "",
         f"{j['spc']} {j['cut'][:4]}년 {j['cut'][5:7]}월 결산 A·B·D·DSD를 회계사 에이전트(API)로 만들었습니다.",
         f"엔진 초안 A 검증 {info.get('A검증')}, 엔진 확인 항목 {info.get('확인수')}개, 리뷰검사 "
         + ("못 함" if rv is None else (", ".join(f"{k} {v}" for k, v in rv.items()) or "지적 없음")) + ".",
         ("리뷰검사 '중요'가 있으니 리뷰검사.md를 먼저 봐 주세요." if imp else "작업메모.md의 '사람이 볼 것' 순서로 확인 부탁드립니다."),
         "보고서일은 비워 두었습니다(입력 필요).", "", f"폴더: {dest}", "", "(자동 작성 초안 - 보내기 전 확인. 자동 발송하지 않음)"]
    open(os.path.join(dest, "검토요청_메일초안.txt"), "w", encoding="utf-8").write("\n".join(L))
    sp = os.path.join(dest, "검토요청_멈춤.txt")
    if os.path.exists(sp):
        os.replace(sp, sp + ".지난")
    return []

def main():
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a else None
    dry = "--dry" in a
    cfg = jload(opt("--config"), {}) if opt("--config") else {}
    C = jload(os.path.join(HERE, "설정.json"), {})
    if opt("--budget"):
        C["예산_원"] = min(float(opt("--budget")), float(C.get("예산_원", 2000)))
    os.makedirs(RES, exist_ok=True)
    logf = open(LOG, "a", encoding="utf-8")

    def log(s):
        print(s, flush=True)
        logf.write(s + "\n"); logf.flush()
    if opt("--rejudge"):
        for f in a[a.index("--rejudge") + 1:]:
            if f.startswith("--"):
                break
            try:
                rejudge(f, log)
            except Exception as e:
                log(f"- 재판정 실패 {f}: {e!r}"[:300])
        return 0
    if not C.get("자동_사용", True) and not opt("--only"):
        log(f"\n## {now()} API 자동 생성 꺼짐(설정.json 자동_사용=false)")
        return 0
    if os.path.exists(LOCK) and dt.datetime.now().timestamp() - os.path.getmtime(LOCK) < 6 * 3600:
        log(f"\n## {now()} 이전 API 자동 생성이 진행 중 - 건너뜀")
        return 0
    from api import llm
    if not llm.api_key():
        log(f"\n## {now()} API 키 없음(.env) - 건너뜀")
        return 0
    st = jload(STATE, {})
    if opt("--spc-dir") and opt("--cut"):
        ref = opt("--spc-dir"); spc = os.path.basename(os.path.normpath(ref))
        jobs = [dict(key=f"{spc}|{opt('--cut')}", spc=spc, cut=opt("--cut"), ref=ref, box=opt("--inbox"), n=0, qk=None)]
    else:
        jobs = pick(cfg, C, st, opt("--only"))
    ym = dt.date.today().strftime("%Y-%m")
    cap_m = float(C.get("자동_월상한_원", 150000))
    used_m = month_used(st, ym)
    mx = int(opt("--max") or C.get("자동_한번최대", 6))
    for j in jobs:
        j["res"] = res_name(j["spc"], cfg) if cfg.get("dest_root") else j["spc"]
    log(f"\n## {now()} API 자동 생성 {len(jobs)}건 대기 (이번 달 {used_m:,.0f}원 / 월 상한 {cap_m:,.0f}원)" + (" [확인만]" if dry else ""))
    for j in jobs:
        log(f"- {j['spc']} {j['cut']} (자료 {j['n']}건)")
    if dry or not jobs:
        return 0
    ok_, gl = engine_guard(cfg) if cfg.get("dest_root") else (True, "엔진 확인: 설정 없음(건너뜀)")
    log("  " + gl)
    if not ok_ and float(C.get("예산_원", 2000)) <= 1:
        log("  [경고] 엔진 다름 - 예산 1원 이하(0원 실행)라 막지 않음")
    elif not ok_ and os.environ.get("SPC_ENGINE_GUARD", "1") != "0":
        log("  [멈춤] API 사본 엔진이 개발 HEAD와 달라 유료 실행 안 함(관리자) - 사본 맞춘 뒤 다시")
        return 0
    open(LOCK, "w").write(now())
    try:
        for j in jobs[:mx]:
            used_m = month_used(jload(STATE, st), ym)
            if used_m + max(float(C.get("예산_원", 2000)), float(C.get("예산_연장_원", 0) or 0), float((exc_for(j) or {}).get("상한_원", 0))) > cap_m:
                log(f"- {j['spc']} {j['cut']}: 월 상한에 닿을 수 있어 다음 달로 미룸")
                break
            t0 = dt.datetime.now()
            log(f"### {j['spc']} {j['cut']} 시작 {t0:%H:%M}" + (f" (결과 폴더 이름: {j['res']})" if j.get("res") and j["res"] != j["spc"] else ""))
            rec = dict(st.get(j["key"], {}), 받은수=max(j["n"], int(st.get(j["key"], {}).get("받은수", 0) or 0)), 기준일=j["cut"], 시각=now())
            try:
                to_copy(j, cfg, log)
                dest, cost, rv = one(j, C, log)
                rec.update(상태="완료", 비용_원=round(cost, 1), 폴더=dest, 리뷰=rv, 시도=0)
                log(f"  완료 {cost:,.0f}원, {(dt.datetime.now() - t0).seconds // 60}분 → {os.path.relpath(dest, HERE)} / 리뷰 {rv}")
                if os.path.exists(os.path.join(dest, "검토요청_멈춤.txt")):
                    log("  [멈춤] 사람 확인 - 리뷰 중요 X5·X6(또는 계정 줄 X1) 있음, 메일 초안 안 만듦(검토요청_멈춤.txt)")
            except NeedCopy as e:
                rec.update(상태="사본확인대기", 오류=str(e)[:300])
                log(f"  멈춤: {e}")
                st = save_rec(j["key"], rec)
                continue
            except Exception as e:
                cost = 0.0
                for p in glob.glob(os.path.join(RES, "_엔진", "*", j["cut"][2:4] + "." + j["cut"][5:7], "_회계사", "_API비용.json")):
                    if os.path.basename(os.path.dirname(os.path.dirname(os.path.dirname(p)))) == j["spc"]:
                        cost = float(jload(p, {}).get("사용_원", 0))
                rec.update(상태="오류", 오류=str(e)[:400], 시도=int(rec.get("시도", 0)) + 1, 비용_원=cost)
                log(f"  오류 {str(e)[:300]}")
                if "--debug" in a:
                    log(traceback.format_exc())
            st = save_rec(j["key"], rec)
            used_m = month_used(st, ym)
    finally:
        try:
            os.remove(LOCK)
        except OSError:
            pass
    return 0

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
