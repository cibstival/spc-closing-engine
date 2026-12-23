
""
import os, re, sys, json, glob, shutil, subprocess, datetime as dt, traceback
os.environ.setdefault("SPC_NO_EXCEL", "1")

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
REQ = os.path.join(HERE, "_요청")
OUT = os.path.join(ROOT, "수집함", "_요청결과")
NO_WINDOW = 0x08000000 if os.name == "nt" else 0

def hidden_console():
    ""
    if os.name != "nt":
        return {}
    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 0
    return {"creationflags": subprocess.CREATE_NEW_CONSOLE, "startupinfo": si}
PKGS = ["pywin32", "xlrd", "openpyxl", "pyzipper", "pymupdf"]

def py_cmd():
    uv = shutil.which("uv")
    if uv:
        return [uv, "run"] + sum((["--with", p] for p in PKGS), []) + ["python"]
    exe = sys.executable
    if exe.lower().endswith("pythonw.exe") and os.path.exists(exe[:-11] + "python.exe"):
        exe = exe[:-11] + "python.exe"
    return [exe]

API_DIR = os.path.join(os.path.dirname(ROOT), "SPC자동화_API")

def api_py(out=None):
    ""
    uv = shutil.which("uv")
    if uv:
        return [uv, "run"] + sum((["--with", p] for p in PKGS + ["anthropic"]), []) + ["python"]
    py = py_cmd()
    try:
        import importlib.util as iu
        if not iu.find_spec("anthropic"):
            subprocess.run(py + ["-m", "pip", "install", "-q", "--disable-pip-version-check", "anthropic"],
                           stdout=out, stderr=subprocess.STDOUT, timeout=900, **hidden_console())
    except Exception:
        pass
    return py

def run(args, out, cwd, timeout=1800, extra_env=None):
    out.write(f"\n$ {' '.join(os.path.basename(a) if os.path.isabs(a) else a for a in args)}\n")
    out.flush()
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8", **(extra_env or {}))
    if extra_env:
        out.write(f"환경: {extra_env}\n")
    try:
        r = subprocess.run(args, cwd=cwd, stdout=out, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                           env=env, timeout=timeout, **hidden_console())
        out.write(f"[종료 코드 {r.returncode}]\n")
        return r.returncode
    except Exception as e:
        out.write(f"[실행 실패 {type(e).__name__}: {e}]\n")
        return -1
    finally:
        out.flush()

def selftest(out):
    py = py_cmd()
    out.write(f"python: {sys.version.split()[0]} {sys.executable}\nuv: {shutil.which('uv')}\n")
    run(py + ["-c", "import win32com.client as w; o=w.Dispatch('Outlook.Application'); "
              "print('Outlook 연결 OK', o.Session.Stores.Count, '개 사서함')"], out, HERE, 120)
    fails = 0
    tests = sorted(glob.glob(os.path.join(ROOT, "수집", "test_*.py")) +
                   glob.glob(os.path.join(ROOT, "표준화", "**", "test_*.py"), recursive=True))
    for t in tests:
        fails += run(py + [t], out, os.path.dirname(t), 900) != 0
    out.write(f"\n시험 실패 {fails}건\n")

def keep_awake():
    ""
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x00000001)
    except Exception:
        pass

def spawn(p):
    ""
    run_p = p[:-5] + ".run"
    try:
        os.replace(p, run_p)
    except OSError:
        return
    args = [sys.executable, os.path.abspath(__file__), "--do", run_p]
    base = (NO_WINDOW | 0x00000008 | 0x00000200) if os.name == "nt" else 0
    for fl in ((base | 0x01000000, base) if os.name == "nt" else (0,)):
        try:
            subprocess.Popen(args, cwd=HERE, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL, creationflags=fl, close_fds=True)
            return
        except OSError:
            continue
    os.replace(run_p, p)

OFFICE_SRC = os.path.join(HERE, "_사무실")
OFFICE_DST = r"G:\내 드라이브\SPC사무실_실시간"

STALL_MIN = 60

def measure_stall(tag, started, now):
    ""
    base = os.path.join(API_DIR, "결과", "_측정")
    ds = [d for d in glob.glob(os.path.join(base, f"*_{tag}" if tag else "*")) if os.path.isdir(d) and os.path.getmtime(d) >= started - 120]
    if not ds:
        return None
    d = max(ds, key=os.path.getmtime)
    pj = os.path.join(d, "_진행.json")
    ref = os.path.getmtime(pj) if os.path.exists(pj) else os.path.getmtime(d)
    for x in glob.glob(os.path.join(d, "SPC-*")):
        ref = max(ref, os.path.getctime(x) if os.name == "nt" else os.path.getmtime(x))
    mins = int((now - ref) // 60)
    if mins < STALL_MIN:
        return None
    spcs = sorted(glob.glob(os.path.join(d, "SPC-*")), key=os.path.getmtime)
    return (os.path.basename(spcs[-1]) if spcs else "-", mins, dt.datetime.fromtimestamp(ref).strftime("%H:%M"))

def stall_log(what, spc, mins, since):
    ""
    p = os.path.join(ROOT, "수집함", "_사무실감시로그.md")
    key = f"{what} {spc} {since}~"
    try:
        if os.path.exists(p) and key in open(p, encoding="utf-8").read():
            return
        with open(p, "a", encoding="utf-8") as fh:
            fh.write(f"- {dt.datetime.now():%Y-%m-%d %H:%M} ⚠ {key} {mins}분 넘게 진행 파일 안 바뀜(정체)\n")
    except OSError:
        pass

def _excel_note(msg):
    ""
    try:
        os.makedirs(OFFICE_SRC, exist_ok=True)
        with open(os.path.join(OFFICE_SRC, "_excel_check.txt"), "w", encoding="utf-8") as fh:
            fh.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {msg}\n")
    except OSError:
        pass

def excel_info():
    ""
    if os.name != "nt":
        return None
    root = os.environ.get("SystemRoot", r"C:\Windows")
    ps = os.path.join(root, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
    err = ""
    try:
        r = subprocess.run([ps if os.path.exists(ps) else "powershell", "-NoProfile", "-NonInteractive", "-Command",
                            "Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { try { $_.StartTime.ToString('MM-dd HH:mm') } catch { '??' } }"],
                           capture_output=True, timeout=60, creationflags=NO_WINDOW, stdin=subprocess.DEVNULL)
        out = (r.stdout or b"").decode("utf-8", "replace") if isinstance(r.stdout, bytes) else (r.stdout or "")
        ts = sorted(x.strip() for x in out.splitlines() if x.strip())
        if r.returncode == 0:
            known = [t for t in ts if t != "??"]
            _excel_note(f"powershell 성공 {len(ts)}개")
            return f"EXCEL {len(ts)}개" + (f"(가장 오래된 {known[0]}~)" if known else "")
        err = f"powershell 코드 {r.returncode} {(r.stderr or b'')[:120]!r}"
    except Exception as e:
        err = f"powershell {type(e).__name__}: {e}"[:200]
    try:
        r = subprocess.run([os.path.join(root, "System32", "tasklist.exe"), "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
                           capture_output=True, timeout=60, creationflags=NO_WINDOW, stdin=subprocess.DEVNULL)
        n = sum(1 for x in (r.stdout or b"").decode("cp949", "replace").splitlines() if x.lower().startswith('"excel.exe"'))
        _excel_note(f"{err} → tasklist {n}개")
        return f"EXCEL {n}개(시작 시각 못 읽음)"
    except Exception as e:
        _excel_note(f"{err} / tasklist {type(e).__name__}: {e}"[:300])
        return None

def _load(path):
    try:
        return json.load(open(path, encoding="utf-8"))
    except Exception:
        return {}

def running_jobs():
    ""
    now = dt.datetime.now().timestamp()
    jobs = []
    for r in sorted(glob.glob(os.path.join(REQ, "*.run"))):
        if now - os.path.getmtime(r) > 41 * 3600:
            continue
        try:
            req = json.load(open(r, encoding="utf-8"))
        except Exception:
            continue
        job = str(req.get("작업") or "")
        rid = os.path.splitext(os.path.basename(r))[0]
        t0 = ""
        try:
            m = re.search(r"시작 \d{4}-\d{2}-\d{2} (\d{2}:\d{2})", open(os.path.join(OUT, rid + ".txt"), encoding="utf-8").readline())
            t0 = m.group(1) if m else ""
        except OSError:
            pass
        tag = re.sub(r"[^\w\-]", "", str(req.get("이름") or ""))[:20]
        name = {"API측정": "측정", "전수시험": "전수시험"}.get(job, job)
        desc = f"{name}{' ' + tag if tag else ''} 실행 중{'(' + t0 + '~)' if t0 else ''}"
        if job == "API측정":
            st = measure_stall(re.sub(r"[^\w]", "", str(req.get("이름") or ""))[:20], os.path.getmtime(r), now)
            if st:
                desc = f"⚠ {name} {tag} {st[0]} {st[1]}분 정체 · " + desc
                stall_log(f"{name} {tag}", st[0], st[1], st[2])
        jobs.append((job, desc))
    lock = os.path.join(ROOT, "수집함", "_실행중.lock")
    if os.path.exists(lock) and now - os.path.getmtime(lock) < 4 * 3600:
        jobs.append(("자동실행", f"예약 실행 중({dt.datetime.fromtimestamp(os.path.getmtime(lock)):%H:%M}~)"))
    return jobs

def office_sync(dst=None):
    ""
    dst = dst or OFFICE_DST
    if not os.path.isdir(dst):
        return
    jobs = running_jobs()
    xl = excel_info()
    ids = {os.path.basename(f)[5:-5] for f in glob.glob(os.path.join(OFFICE_SRC, "live_*.json"))} | {"pc", "api"}
    for i in sorted(ids):
        if not re.fullmatch(r"[a-z]{2,10}", i):
            continue
        try:
            d = json.load(open(os.path.join(OFFICE_SRC, f"live_{i}.json"), encoding="utf-8-sig"))
        except Exception:
            d = {"who": i}
        if not isinstance(d, dict):
            d = {"who": i}
        mine = [t for j, t in jobs if i == "pc" or (i == "api" and j == "API측정")]
        d.pop("job", None)
        if mine:
            d["job"] = " · ".join(mine)
        if i == "pc":
            d.pop("excel", None)
            if xl:
                d["excel"] = xl
        txt = json.dumps(d, ensure_ascii=False, separators=(",", ":")) + "\n"
        t = os.path.join(dst, f"live_{i}.json")
        try:
            if os.path.exists(t) and open(t, encoding="utf-8").read() == txt:
                continue
        except Exception:
            pass
        with open(t, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(txt)

def main():
    keep_awake()
    if not os.path.isdir(REQ):
        return
    os.makedirs(OUT, exist_ok=True)
    if "--do" in sys.argv:
        handle(sys.argv[sys.argv.index("--do") + 1])
        return
    try:
        office_sync()
    except Exception:
        pass
    lock = os.path.join(ROOT, "수집함", "_실행중.lock")
    busy = os.path.exists(lock) and dt.datetime.now().timestamp() - os.path.getmtime(lock) < 4 * 3600
    paused = os.path.exists(os.path.join(REQ, "_정지"))
    allow = []
    if paused:
        try:
            allow = [l.split(":", 1)[1].strip() for l in open(os.path.join(REQ, "_정지"), encoding="utf-8") if l.startswith("허용:")]
        except OSError:
            pass
    spawned_heavy = False
    for p in sorted(glob.glob(os.path.join(REQ, "*.json"))):
        try:
            job = json.load(open(p, encoding="utf-8")).get("작업")
        except Exception:
            job = None
        if paused and job not in ("Excel전부종료", "Excel정리", "자동Excel종료", "LibreOffice설치"):
            try:
                sd = str(json.load(open(p, encoding="utf-8")).get("SPC폴더") or "")
            except Exception:
                sd = ""
            rid_ = os.path.splitext(os.path.basename(p))[0]
            if not ((job == "API결산" and sd and any(x and x in sd for x in allow)) or ("요청:" + rid_) in allow):
                continue
        if busy and job in ("전수시험", "시험", "자동실행", "API결산", "API측정"):
            continue
        forced = paused and ("요청:" + os.path.splitext(os.path.basename(p))[0]) in allow
        if job in HEAVY and not forced:
            if spawned_heavy or heavy_running():
                continue
            spawn(p)
            spawned_heavy = True
            continue
        spawn(p)
    if os.environ.get("SPC_METRICS", "1") != "0":
        try:
            import metrics
            metrics.build()
        except Exception:
            try:
                open(os.path.join(ROOT, "수집함", "_지표_오류.txt"), "w", encoding="utf-8").write(traceback.format_exc())
            except OSError:
                pass

HEAVY = ("전수시험", "자동실행", "API결산", "API측정", "Excel시험", "spc_master", "LO대조", "엔진재생성")

def heavy_running():
    ""
    for r in glob.glob(os.path.join(REQ, "*.run")):
        if dt.datetime.now().timestamp() - os.path.getmtime(r) > 7 * 3600:
            continue
        try:
            if json.load(open(r, encoding="utf-8-sig")).get("작업") in HEAVY:
                return True
        except Exception:
            return True
    return False

def full_running():
    for r in glob.glob(os.path.join(REQ, "*.run")):
        if dt.datetime.now().timestamp() - os.path.getmtime(r) > 7 * 3600:
            continue
        try:
            if json.load(open(r, encoding="utf-8")).get("작업") == "전수시험":
                return True
        except Exception:
            continue
    return False

def handle(p):
    if True:
        rid = os.path.splitext(os.path.basename(p))[0]
        try:
            req = json.load(open(p, encoding="utf-8"))
            job = req.get("작업")
        except Exception:
            req, job = {}, None
        if not os.path.exists(p):
            return
        with open(os.path.join(OUT, rid + ".txt"), "w", encoding="utf-8") as out:
            out.write(f"요청 {rid} 작업={job} 시작 {dt.datetime.now():%Y-%m-%d %H:%M:%S}\n")
            try:
                if job == "자동실행":
                    run([sys.executable, os.path.join(HERE, "auto_run.py")], out, HERE, 6 * 3600)
                elif job == "시험":
                    selftest(out)
                elif job == "중복정리":
                    run([sys.executable, os.path.join(HERE, "dedupe_inbox.py"), "--dest", os.path.join(ROOT, "수집함"), "--apply"], out, HERE, 3600)
                elif job == "전수시험":
                    only, tag = req.get("대상"), req.get("이름")
                    env = {k: str(v) for k, v in (req.get("환경") or {}).items() if re.fullmatch(r"(SPC|CMP)_[A-Z_]+", k)}
                    run([sys.executable, os.path.join(HERE, "full_test.py")] + (["--only", only] if only else [])
                        + (["--cut", str(req["결산일"])] if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(req.get("결산일") or "")) else [])
                        + (["--tag", re.sub(r"[^\w\-]", "", tag)[:30]] if tag else [])
                        + (["--noans"] if req.get("정답없음") else []), out, HERE, 6 * 3600, env)
                elif job == "재분류":
                    run([sys.executable, os.path.join(HERE, "ingest_spc.py"), "--config", os.path.join(HERE, "spc_mail_config.json"), "--reroute"]
                        + (["--dry-run"] if req.get("확인만") else []), out, HERE, 3600)
                elif job == "API확인":
                    run(api_py(out) + [os.path.join(API_DIR, "api_check.py")] + (["--no-call"] if req.get("호출안함") else []), out, API_DIR, 1200)
                elif job == "API결산":
                    run(api_py(out) + [os.path.join(API_DIR, "auto_api.py"), "--config", os.path.join(HERE, "spc_mail_config.json")]
                        + (["--dry"] if req.get("확인만") else []) + (["--only", str(req["대상"])] if req.get("대상") else [])
                        + (["--spc-dir", req["SPC폴더"], "--cut", req["기준일"]] if req.get("SPC폴더") and req.get("기준일") else [])
                        + (["--inbox", req["수집함"]] if req.get("수집함") else [])
                        + (["--budget", str(float(req["예산"]))] if req.get("예산") else []), out, API_DIR, 6 * 3600,
                        dict({k: str(v) for k, v in (req.get("환경") or {}).items() if re.fullmatch(r"(SPC|CMP)_[A-Z_]+", k)},
                             **({"SPC_REHEARSAL": "1"} if req.get("리허설") else {})) or None)
                elif job == "API측정":
                    tot = float(req.get("총상한") or 51000)
                    if tot > 60000:
                        raise ValueError(f"총상한 {tot:,.0f}원 > 60,000원 - 요청 한 건 상한(관리자 측정 B ≤ US$65 기준)")
                    run(api_py(out) + [os.path.join(API_DIR, "시험", "measure_api.py"), "--config", os.path.join(HERE, "spc_mail_config.json"), "--total", str(tot)]
                        + (["--only", re.sub(r"[^\w\-,]", "", str(req["대상"]))] if req.get("대상") else [])
                        + (["--per", str(float(req["상한"]))] if req.get("상한") else [])
                        + (["--prev", str(int(req["직전"]))] if str(req.get("직전") or "").isdigit() else [])
                        + (["--engine-only"] if req.get("엔진만") else [])
                        + (["--tag", re.sub(r"[^\w]", "", str(req["이름"]))[:20]] if req.get("이름") else []), out, API_DIR, 40 * 3600)
                elif job == "Excel시험":
                    xs = [x for x in (req.get("대사") or []) if isinstance(x, str)]
                    run(api_py(out) + [os.path.join(API_DIR, "시험", "excel_check.py")]
                        + (["--insert", str(req["파일"])] if req.get("파일") else [])
                        + (["--sheet", str(req["시트"])] if req.get("시트") else [])
                        + (["--row", str(int(req["행"]))] if str(req.get("행") or "").isdigit() else [])
                        + (["--carry", str(req["이어쓰기"])] if req.get("이어쓰기") else [])
                        + (["--cut", str(req["기준일"])] if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(req.get("기준일") or "")) else [])
                        + (["--relink"] + xs if xs else []), out, API_DIR, 1800)
                elif job == "spc_master":
                    conv = os.path.join(ROOT, "표준화", "변환기")
                    cfg = json.load(open(os.path.join(HERE, "spc_mail_config.json"), encoding="utf-8"))
                    kb = os.path.join(API_DIR, "검토", "기준정보")
                    os.makedirs(kb, exist_ok=True)
                    works = [w for w in (os.path.join(ROOT, "자동결산", "_전수시험"), os.path.join(API_DIR, "결과")) if os.path.isdir(w)]
                    alias = os.path.join(kb, "alias.json")
                    run([sys.executable, os.path.join(conv, "spc_master.py")] + sum((["--work", w] for w in works), [])
                        + ([] if req.get("약정서없음") or not cfg.get("place_root") else ["--spc-root", cfg["place_root"]])
                        + (["--alias", alias] if os.path.exists(alias) else [])
                        + ["--out", str(req.get("출력") or os.path.join(kb, "SPC_마스터.xlsx"))], out, conv, 8 * 3600)
                elif job == "드라이브동기화":
                    if os.environ.get("SPC_DRIVE_COPY", "0") != "1" and not req.get("확인만"):
                        out.write("드라이브 복사: 끔(now.md P10·규칙 4 - 고객 자료 PC 밖 금지). 켜려면 SPC_DRIVE_COPY=1\n")
                    else:
                        run([sys.executable, os.path.join(HERE, "sync_drive.py")] + (["--dry"] if req.get("확인만") else []), out, HERE, 6 * 3600)
                elif job == "드라이브목록":
                    try:
                        cfg_ = json.load(open(os.path.join(HERE, "spc_mail_config.json"), encoding="utf-8"))
                    except Exception:
                        cfg_ = {}
                    dst_ = cfg_.get("drive_mirror") or r"G:\내 드라이브\SPC사본_동기화"
                    if not os.path.isdir(dst_):
                        out.write(f"드라이브 사본 폴더 없음: {dst_}\n")
                    else:
                        tot_n, tot_b = 0, 0
                        for top in sorted(os.listdir(dst_)):
                            n_, b_ = 0, 0
                            for cur, _, fs in os.walk(os.path.join(dst_, top)):
                                for f in fs:
                                    try:
                                        b_ += os.path.getsize(os.path.join(cur, f)); n_ += 1
                                    except OSError:
                                        pass
                            tot_n += n_; tot_b += b_
                            out.write(f"{top}\t파일 {n_}\t{b_ / 1e6:,.1f}MB\n")
                        out.write(f"합계\t파일 {tot_n}\t{tot_b / 1e6:,.1f}MB (지우지 않음)\n")
                elif job == "LibreOffice설치":
                    import urllib.request, hashlib, tempfile as _tf
                    base = "https://download.documentfoundation.org/libreoffice/stable/"
                    tgt = os.path.join(os.path.expanduser("~"), "LibreOfficePortable")
                    get = lambda u: urllib.request.urlopen(urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"}), timeout=120)
                    idx = get(base).read().decode("utf-8", "replace")
                    vs = sorted({tuple(int(x) for x in m.split(".")) for m in re.findall(r'href="(\d+\.\d+\.\d+)/"', idx)})
                    v = ".".join(map(str, vs[-1])); out.write(f"버전 {v}\n")
                    fn = f"LibreOffice_{v}_Win_x86-64.msi"; u = f"{base}{v}/win/x86_64/{fn}"
                    want = (re.search(r"[0-9a-fA-F]{64}", get(u + ".sha256").read().decode("ascii", "replace")) or [None])[0]
                    dst = os.path.join(_tf.gettempdir(), fn); h = hashlib.sha256()
                    with get(u) as r_, open(dst, "wb") as fh:
                        while True:
                            b_ = r_.read(1 << 20)
                            if not b_:
                                break
                            fh.write(b_); h.update(b_)
                    got = h.hexdigest()
                    out.write(f"받음 {os.path.getsize(dst):,} 바이트\n공식 SHA256 {want}\n받은 파일 {got}\n")
                    if not want or want.lower() != got:
                        out.write("해시 불일치 - 설치 안 함\n")
                    else:
                        os.makedirs(tgt, exist_ok=True)
                        r2 = subprocess.run(["msiexec.exe", "/a", dst, "/qn", f"TARGETDIR={tgt}"], creationflags=NO_WINDOW, timeout=1800)
                        out.write(f"msiexec 코드 {r2.returncode}\n")
                        so = next(iter(glob.glob(os.path.join(tgt, "**", "program", "soffice.exe"), recursive=True)), None)
                        out.write(f"경로 {so}\n")
                        if so:
                            r3 = subprocess.run([so.replace("soffice.exe", "soffice.com"), "--version"], capture_output=True, text=True, errors="replace", creationflags=NO_WINDOW, timeout=120)
                            out.write(f"판 {(r3.stdout or r3.stderr).strip()[:200]}\n")
                    try:
                        os.remove(dst)
                    except OSError:
                        pass
                elif job == "자동Excel종료":
                    root_ = os.environ.get("SystemRoot", r"C:\Windows")
                    ps_ = os.path.join(root_, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
                    stop_ft = "1" if req.get("전수시험중지") else "0"
                    cmd_ = ("$all = @(Get-CimInstance Win32_Process); "
                            "$x = @($all | Where-Object { $_.Name -ieq 'EXCEL.EXE' }); '[전] EXCEL ' + $x.Count + '개'; "
                            "foreach ($e in $x) { $c = [string]$e.CommandLine; $auto = $c -match '/automation|-Embedding'; "
                            "  $p = Get-Process -Id $e.ProcessId -ErrorAction SilentlyContinue; $t = ''; try { $t = $p.MainWindowTitle } catch {}; "
                            "  'PID ' + $e.ProcessId + ' 자동=' + $auto + ' 창=' + $t + ' 명령줄=' + $c.Substring(0,[Math]::Min(120,$c.Length)); "
                            "  if ($auto) { Stop-Process -Id $e.ProcessId -Force -ErrorAction SilentlyContinue; '  → 끝냄' } }; "
                            "if ('" + stop_ft + "' -eq '1') { foreach ($q in @($all | Where-Object { $_.Name -match '^pythonw?\\.exe$' -and [string]$_.CommandLine -match 'full_test' })) "
                            "  { 'full_test 끝냄 PID ' + $q.ProcessId; Stop-Process -Id $q.ProcessId -Force -ErrorAction SilentlyContinue } }; "
                            "Start-Sleep -Seconds 5; $n = @(Get-CimInstance Win32_Process | Where-Object { $_.Name -ieq 'EXCEL.EXE' }); "
                            "'[뒤] EXCEL ' + $n.Count + '개 (자동 ' + @($n | Where-Object { [string]$_.CommandLine -match '/automation|-Embedding' }).Count + '개)'")
                    run([ps_ if os.path.exists(ps_) else "powershell", "-NoProfile", "-NonInteractive", "-Command", cmd_], out, HERE, 300)
                    if req.get("전수시험중지"):
                        for r in glob.glob(os.path.join(REQ, "*.run")):
                            if _load(r).get("작업") == "전수시험":
                                os.replace(r, r + "_중지"); out.write(f"전수시험 요청 중지 표시: {os.path.basename(r)}\n")
                elif job == "Excel전부종료":
                    open(os.path.join(REQ, "_정지"), "w", encoding="utf-8").write(f"{dt.datetime.now():%Y-%m-%d %H:%M} 책임자 허락 전까지 새 작업 안 띄움(지우면 재개)\n")
                    for q in glob.glob(os.path.join(REQ, "*.json")):
                        if os.path.abspath(q) != os.path.abspath(p):
                            os.replace(q, q + "_보류"); out.write(f"대기열 보류: {os.path.basename(q)}\n")
                    root_ = os.environ.get("SystemRoot", r"C:\Windows")
                    ps_ = os.path.join(root_, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
                    me_ = os.getpid()
                    cmd_ = ("$all = @(Get-CimInstance Win32_Process); "
                            "function Par($id) { $q = $all | Where-Object { $_.ProcessId -eq $id }; if ($q) { $q.Name + ' ' + ($q.CommandLine -replace '\\s+',' ') } else { '(없음)' } }; "
                            "$x = @($all | Where-Object { $_.Name -ieq 'EXCEL.EXE' }); '[전] EXCEL ' + $x.Count + '개'; "
                            "foreach ($e in $x) { $p = Get-Process -Id $e.ProcessId -ErrorAction SilentlyContinue; "
                            "  try { $t = $p.StartTime.ToString('MM-dd HH:mm:ss') } catch { $t = '??' }; "
                            "  $w = if ($p -and $p.MainWindowHandle -ne 0) { '창있음' } else { '창없음' }; "
                            "  $pp = Par $e.ParentProcessId; $gp = ($all | Where-Object { $_.ProcessId -eq $e.ParentProcessId }); "
                            "  $g = if ($gp) { Par $gp.ParentProcessId } else { '' }; "
                            "  'PID ' + $e.ProcessId + ' 시작 ' + $t + ' ' + $w + ' | 부모 ' + $e.ParentProcessId + ' ' + $pp.Substring(0,[Math]::Min(220,$pp.Length)) + ' | 조부모 ' + $g.Substring(0,[Math]::Min(160,$g.Length)) }; "
                            "$py = @($all | Where-Object { $_.Name -match '^pythonw?\\.exe$' -and $_.ProcessId -ne " + str(me_) + " -and $_.CommandLine -match 'full_test|auto_api|자동결산|measure_api|auto_run|agent_run|run_api|ihaeng_run|excel_check' }); "
                            "'[돌던 작업] ' + $py.Count + '개'; foreach ($q in $py) { $s = ($q.CommandLine -replace '\\s+',' '); 'PID ' + $q.ProcessId + ' ' + $s.Substring(0,[Math]::Min(220,$s.Length)); Stop-Process -Id $q.ProcessId -Force -ErrorAction SilentlyContinue }; "
                            "foreach ($e in $x) { Stop-Process -Id $e.ProcessId -Force -ErrorAction SilentlyContinue }; "
                            "Start-Sleep -Seconds 60; $n = @(Get-Process EXCEL -ErrorAction SilentlyContinue); '[1분 뒤] EXCEL ' + $n.Count + '개'; "
                            "$all = @(Get-CimInstance Win32_Process); foreach ($e in $n) { 'PID ' + $e.Id + ' (새로 뜸) 부모 ' + (Par (Get-CimInstance Win32_Process -Filter ('ProcessId=' + $e.Id)).ParentProcessId) }")
                    run([ps_ if os.path.exists(ps_) else "powershell", "-NoProfile", "-NonInteractive", "-Command", cmd_], out, HERE, 300)
                    for r in glob.glob(os.path.join(REQ, "*.run")):
                        if os.path.abspath(r) != os.path.abspath(p):
                            os.replace(r, r + "_보류"); out.write(f"돌던 요청 보류: {os.path.basename(r)}\n")
                elif job == "Excel정리":
                    busy_ = [os.path.basename(r) for r in glob.glob(os.path.join(REQ, "*.run")) if os.path.abspath(r) != os.path.abspath(p)
                             and (lambda j: j.get("작업") in ("API측정", "전수시험", "자동실행", "API결산"))(_load(r))]
                    if busy_:
                        out.write(f"안 함: 실행 중 작업 {busy_}\n")
                    else:
                        root_ = os.environ.get("SystemRoot", r"C:\Windows")
                        ps_ = os.path.join(root_, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
                        cmd_ = ("$a = @(Get-Process EXCEL -ErrorAction SilentlyContinue); "
                                "$h = @($a | Where-Object { $_.MainWindowHandle -eq 0 -and [string]::IsNullOrEmpty($_.MainWindowTitle) }); "
                                "'전체 ' + $a.Count + '개 / 창 없음 ' + $h.Count + '개 / 창 있음 ' + ($a.Count - $h.Count) + '개'; "
                                "foreach ($x in $h) { try { $t = $x.StartTime.ToString('MM-dd HH:mm') } catch { $t = '??' }; "
                                "'끝냄 PID ' + $x.Id + ' 시작 ' + $t + ' 메모리 ' + [int]($x.WorkingSet64/1MB) + 'MB'; "
                                + ("" if req.get("확인만") else "Stop-Process -Id $x.Id -Force -ErrorAction SilentlyContinue; ") + "}; "
                                "Start-Sleep -Seconds 3; '남은 EXCEL ' + @(Get-Process EXCEL -ErrorAction SilentlyContinue).Count + '개'")
                        if req.get("확인만"):
                            out.write("확인만(끝내지 않음)\n")
                        run([ps_ if os.path.exists(ps_) else "powershell", "-NoProfile", "-NonInteractive", "-Command", cmd_], out, HERE, 300)
                elif job == "예약확인":
                    root_ = os.environ.get("SystemRoot", r"C:\Windows")
                    ps_ = os.path.join(root_, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
                    cmd_ = ("Get-ScheduledTask | Where-Object { ($_.Actions | ForEach-Object { $_.Execute + ' ' + $_.Arguments }) -match 'SPC|auto_run|pc_agent|수집' } | ForEach-Object { "
                            "$i = $_ | Get-ScheduledTaskInfo; '[' + $_.TaskName + '] 상태 ' + $_.State + ' | 마지막 ' + $i.LastRunTime + ' 결과 ' + $i.LastTaskResult + ' | 다음 ' + $i.NextRunTime; "
                            "foreach ($t in $_.Triggers) { '  예약: ' + $t.CimClass.CimClassName + ' 시작 ' + $t.StartBoundary + ' 요일 ' + $t.DaysOfWeek + ' 간격일 ' + $t.DaysInterval + ' 사용 ' + $t.Enabled }; "
                            "foreach ($a in $_.Actions) { '  실행: ' + $a.Execute + ' ' + $a.Arguments } }")
                    run([ps_ if os.path.exists(ps_) else "powershell", "-NoProfile", "-NonInteractive", "-Command", cmd_], out, HERE, 120)
                elif job == "엔진재생성":

                    ref_, cut_, res_ = req.get("SPC폴더"), req.get("기준일"), req.get("결과폴더")
                    if not (ref_ and cut_ and res_ and os.path.isdir(ref_)):
                        out.write(f"[멈춤] SPC폴더·기준일·결과폴더 필요(SPC폴더 있음: {bool(ref_ and os.path.isdir(ref_))})\n")
                    else:
                        try:
                            head_ = subprocess.run(["git", "-C", ROOT, "rev-parse", "--short", "HEAD"], capture_output=True, text=True,
                                                   creationflags=0x08000000).stdout.strip()
                        except Exception:
                            head_ = ""
                        rc_ = run(api_py(out) + [os.path.join(API_DIR, "시험", "run_engine.py"), ref_, cut_, os.path.join(API_DIR, "결과", "_엔진")],
                                  out, API_DIR, 2 * 3600, {"SPC_NO_EXCEL": "1"})
                        if rc_ == 0 and req.get("교체", "B") == "B":
                            yy_ = f"{cut_[2:4]}.{cut_[5:7]}"
                            fin_ = os.path.join(API_DIR, "결과", res_, yy_)

                            def score_():
                                try:
                                    t_ = open(os.path.join(fin_, "_상태.txt"), encoding="utf-8").read()
                                except OSError:
                                    return None
                                m1 = re.search(r"리뷰 중요 (\d+)", t_)
                                m2 = re.search(r"차이 합 ([\d,]+)원", t_)
                                return (int(m1.group(1)) if m1 else 0, int(m2.group(1).replace(",", "")) if m2 else 0)
                            before_ = score_()
                            run(api_py(out) + [os.path.join(API_DIR, "tools", "b_swap_rejudge.py"), res_, yy_, head_], out, API_DIR, 1800)
                            after_ = score_()
                            out.write(f"판정 전 {before_} → 뒤 {after_} (리뷰 중요, B≠A 차이 합)\n")
                            if before_ and after_ and after_ > before_:
                                keep_ = sorted(glob.glob(os.path.join(API_DIR, "결과", "_시험보관", res_, yy_, "B교체전_*")))
                                olds_ = glob.glob(os.path.join(keep_[-1], "*_B_*.xlsx")) if keep_ else []
                                if olds_:
                                    cur_ = os.path.join(fin_, os.path.basename(olds_[0]))
                                    bad_ = os.path.join(keep_[-1], "엔진B_나빠짐_" + os.path.basename(olds_[0]))
                                    if os.path.exists(cur_):
                                        os.replace(cur_, bad_)
                                    shutil.copy2(olds_[0], cur_)
                                    out.write(f"나빠져서 옛 B로 되돌림(새 B는 {os.path.relpath(bad_, API_DIR)})\n")
                                    run(api_py(out) + [os.path.join(API_DIR, "auto_api.py"), "--rejudge", fin_], out, API_DIR, 1800)
                        out.write(f"엔진 HEAD {head_}\n")
                elif job == "LO대조":
                    run([sys.executable, os.path.join(HERE, "lo_compare.py")] + (["--per", str(req["결산"])] if req.get("결산") else [])
                        + (["--max", str(req["최대"])] if req.get("최대") else []), out, HERE, 4 * 3600,
                        {k: str(v) for k, v in (req.get("환경") or {}).items() if re.fullmatch(r"(SPC|CMP)_[A-Z_]+", k)} or None)
                elif job == "지표":
                    run([sys.executable, os.path.join(HERE, "metrics.py")], out, HERE, 300)
                elif job == "리뷰수집":
                    run([sys.executable, os.path.join(HERE, "review_mail.py")], out, HERE, 3 * 3600)
                else:
                    out.write("허용되지 않은 작업 - 무시\n")
            except Exception:
                out.write(traceback.format_exc())
            out.write(f"\n끝 {dt.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        try:
            rp = os.path.join(OUT, rid + ".txt")
            t_ = open(rp, encoding="utf-8", errors="replace").read()
            codes = re.findall(r"\[종료 코드 (-?\d+)\]", t_)
            why = ""
            if "Traceback" in t_:
                why = (re.findall(r"^\w*(?:Error|Exception)[^\n]*", t_, re.M) or ["파이썬 예외"])[-1][:200]
            elif "허용되지 않은 작업" in t_:
                why = f"허용되지 않은 작업 '{job}'"
            elif any(c != "0" for c in codes):
                bad = next(c for c in codes if c != "0")
                tail = [ln for ln in t_.splitlines() if ln.strip() and not ln.startswith(("[종료 코드", "끝 "))][-1:]
                why = f"종료 코드 {bad}" + (f" - {tail[0][:160]}" if tail else "")
            elif re.search(r"\[멈춤\]|건너뜀", t_):
                why = ""
            with open(rp, "a", encoding="utf-8") as f_:
                f_.write(f"결과: {'실패 - ' + why if why else '완료'}" + (" (멈춤 있음 - 위 [멈춤] 줄)" if not why and "[멈춤]" in t_ else "") + "\n")
        except OSError:
            pass
        try:
            os.remove(p)
        except OSError:
            pass

if __name__ == "__main__":
    main()
