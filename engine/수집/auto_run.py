
""
import os, sys, shutil, subprocess, datetime as dt, traceback
os.environ.setdefault("SPC_NO_EXCEL", "1")

HERE = os.path.dirname(os.path.abspath(__file__))
BOX = os.path.normpath(os.path.join(HERE, "..", "수집함"))
LOG = os.path.join(BOX, "_자동실행로그.txt")
LOCK = os.path.join(BOX, "_실행중.lock")
AUTO = os.path.normpath(os.path.join(HERE, "..", "표준화", "변환기", "자동결산.py"))
CFG = os.path.join(HERE, "spc_mail_config.json")
PKGS = ["pywin32", "xlrd", "openpyxl", "pyzipper", "pymupdf"]
NO_WINDOW = 0x08000000 if os.name == "nt" else 0

def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def python_cmd():
    ""
    exe = sys.executable
    if exe.lower().endswith("pythonw.exe"):
        cand = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(cand):
            exe = cand
    return exe

AGENT_TASK = "SPC_request_watch"

def ensure_agent_task(log):
    ""
    if os.name != "nt":
        return
    q = subprocess.run(["schtasks", "/Query", "/TN", AGENT_TASK], capture_output=True, creationflags=NO_WINDOW)
    if q.returncode == 0:
        return
    pyw = sys.executable
    if pyw.lower().endswith("python.exe") and os.path.exists(pyw[:-10] + "pythonw.exe"):
        pyw = pyw[:-10] + "pythonw.exe"
    tr = f'"{pyw}" "{os.path.join(HERE, "pc_agent.py")}"'
    r = subprocess.run(["schtasks", "/Create", "/TN", AGENT_TASK, "/SC", "MINUTE", "/MO", "5", "/TR", tr, "/F"],
                       capture_output=True, creationflags=NO_WINDOW)
    log.write(f"요청 감시 작업 등록: {'성공' if r.returncode == 0 else '실패 ' + r.stderr.decode('cp949', 'replace').strip()}\n")

def main():
    os.makedirs(BOX, exist_ok=True)
    if os.path.exists(LOCK):
        age = dt.datetime.now().timestamp() - os.path.getmtime(LOCK)
        if age < 4 * 3600:
            with open(LOG, "a", encoding="utf-8") as f:
                f.write(f"===== {now()} 이전 실행이 아직 진행 중 - 건너뜀 =====\n")
            return
    with open(LOCK, "w", encoding="utf-8") as f:
        f.write(now())
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    try:
        with open(LOG, "a", encoding="utf-8") as log:
            log.write(f"\n===== {now()} (창 없이 실행) =====\n")
            try:
                ensure_agent_task(log)
            except Exception as e:
                log.write(f"요청 감시 작업 등록 오류: {e}\n")
            log.flush()

            def run(args, label=None, timeout=4 * 3600):
                if label:
                    log.write(f"----- {label} -----\n")
                log.flush()
                try:
                    r = subprocess.run(args, cwd=HERE, stdout=log, stderr=subprocess.STDOUT, env=env,
                                       stdin=subprocess.DEVNULL, creationflags=NO_WINDOW, timeout=timeout)
                    return r.returncode
                except subprocess.TimeoutExpired:
                    log.write(f"시간 초과({timeout // 60}분) - 끊고 다음 단계로\n")
                    return -2
                except Exception as e:
                    log.write(f"실행 실패: {type(e).__name__}: {e}\n")
                    return -1
                finally:
                    log.flush()

            uv = shutil.which("uv")
            if uv:
                py = [uv, "run"] + sum((["--with", p] for p in PKGS), []) + ["python"]
            else:
                py = [python_cmd()]
                run(py + ["-m", "pip", "install", "-q", "--disable-pip-version-check"] + PKGS)
            run(py + ["sync_spc.py"], "원본 SPC → 자동화용 사본 동기화(원본은 읽기만)", timeout=3600)
            run(py + ["ingest_spc.py", "--days", "14"])
            f200 = os.path.join(HERE, "_과거수집_200.flag")
            if os.path.exists(f200):
                run(py + ["ingest_spc.py", "--days", "200", "--no-queue"], "과거 200일 메일 가져오기")
                os.remove(f200)
            fsc = os.path.join(HERE, "_범위재확인_400.flag")
            if os.path.exists(fsc):
                if run(py + ["ingest_spc.py", "--days", "400", "--recheck-scope"], "업무배정표 범위 다시 확인(400일)") == 0:
                    os.remove(fsc)
            run(py + ["review_mail.py", "--days", "14"], "리뷰어 메일 모으기(새 리뷰 → _새리뷰_대기.md)", timeout=3600)
            if os.path.exists(os.path.join(HERE, "_요청", "_정지")):
                log.write(f"{now()} 자동 결산 건너뜀 - 수집\\_요청\\_정지 있음(책임자 허락 전 Excel 쓰는 작업 멈춤)\n")
            else:
                run(py + [AUTO, "--config", CFG], "자동 결산", timeout=int(3.5 * 3600))
            if os.environ.get("SPC_DRIVE_COPY", "0") == "1":
                run(py + ["sync_drive.py"], "SPC 사본 → 구글드라이브 한 방향 복사(맥북 읽기용)", timeout=3 * 3600)
            else:
                log.write("----- 드라이브 복사: 끔(SPC_DRIVE_COPY=1이면 켬, now.md P10) -----\n")
            try:
                api_dir = os.path.normpath(os.path.join(HERE, "..", "..", "SPC자동화_API"))
                if os.path.exists(os.path.join(HERE, "_요청", "_정지")):
                    log.write("----- API 버전 자동 생성: 건너뜀(_정지) -----\n")
                elif os.path.exists(os.path.join(api_dir, "auto_api.py")):
                    apy = ([uv, "run"] + sum((["--with", p] for p in PKGS + ["anthropic"]), []) + ["python"]) if uv else py
                    if not uv:
                        run(py + ["-m", "pip", "install", "-q", "--disable-pip-version-check", "anthropic"])
                    alog = open(os.path.join(api_dir, "결과", "_API자동_출력.txt"), "a", encoding="utf-8")
                    alog.write(f"\n===== {now()} =====\n"); alog.flush()
                    fl = (NO_WINDOW | 0x00000008 | 0x00000200) if os.name == "nt" else 0
                    for f_ in ((fl | 0x01000000, fl) if os.name == "nt" else (0,)):
                        try:
                            subprocess.Popen(apy + [os.path.join(api_dir, "auto_api.py"), "--config", CFG], cwd=api_dir, env=env,
                                             stdin=subprocess.DEVNULL, stdout=alog, stderr=subprocess.STDOUT, creationflags=f_)
                            break
                        except OSError:
                            continue
                    log.write("----- API 버전 자동 생성: 따로 시작함(기록 SPC자동화_API\\결과\\_API자동로그.md) -----\n")
            except Exception as e:
                log.write(f"API 버전 자동 생성 시작 실패: {type(e).__name__}: {e}\n")
            f400 = os.path.join(HERE, "_과거수집_400.flag")
            if os.path.exists(f400) and dt.datetime.now().hour >= 12:
                if run(py + ["ingest_spc.py", "--days", "400", "--no-queue"], "과거 400일 메일 가져오기") == 0:
                    os.remove(f400)
            log.write(f"===== {now()} 끝 =====\n")
    except Exception:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(f"자동 실행 오류 {now()}\n{traceback.format_exc()}\n")
    finally:
        try:
            os.remove(LOCK)
        except OSError:
            pass

if __name__ == "__main__":
    main()
