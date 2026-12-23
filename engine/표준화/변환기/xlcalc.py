
""
import os, re, sys, shutil, tempfile, time, subprocess, atexit

_LO = {"proc": None, "desktop": None, "profile": None}

def backend():
    ""
    no_xl = os.environ.get("SPC_NO_EXCEL", "1") != "0"
    b = os.environ.get("SPC_RECALC")
    if b == "libre" or no_xl:
        return "libre"
    if b == "excel":
        return "excel"
    try:
        _soffice()
        return "libre"
    except RuntimeError:
        pass
    if os.name == "nt":
        try:
            import win32com.client
            return "excel"
        except ImportError:
            pass
    return "libre"

_XL_LOCK = os.path.join(__import__("tempfile").gettempdir(), "spc_excel_one.lock")

def _xl_lock_get():
    ""
    import time
    tmo = float(os.environ.get("SPC_XL_TIMEOUT", "180") or 300)
    t0 = time.time()
    while True:
        try:
            fd = os.open(_XL_LOCK, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, str(os.getpid()).encode()); os.close(fd)
            return
        except FileExistsError:
            try:
                if time.time() - os.path.getmtime(_XL_LOCK) > tmo + 60:
                    os.remove(_XL_LOCK)
                    continue
            except OSError:
                continue
            if time.time() - t0 > float(os.environ.get("SPC_XL_WAIT", "900") or 900):
                raise RuntimeError("다른 Excel 작업이 끝나지 않아 기다림 시간 넘음(Excel 1개 규칙)")
            time.sleep(2)

def _xl_left():
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"], capture_output=True, text=True, errors="replace", timeout=30).stdout or ""
        return out.upper().count("EXCEL.EXE")
    except Exception:
        return -1

def _excel_pids():
    ""
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"], capture_output=True, text=True, errors="replace", timeout=30).stdout or ""
        return {int(m.group(1)) for m in re.finditer(r'"EXCEL\.EXE","(\d+)"', out, re.I)}
    except Exception:
        return set()

def safe_save(wb, path):
    ""
    import tempfile, shutil, time
    path = os.path.abspath(path)
    tdir = tempfile.mkdtemp(prefix="spc_xl_")
    tmp = os.path.join(tdir, os.path.basename(path))
    wb.SaveAs(tmp, FileFormat=51, ConflictResolution=2)
    last = None
    for _ in range(10):
        try:
            shutil.copyfile(tmp, path + ".새로")
            os.replace(path + ".새로", path)
            return
        except OSError as e:
            last = e
            time.sleep(3)
    raise RuntimeError(f"Excel 저장 실패 - 원래 파일이 잠겨 있음({os.path.basename(path)}): {last}")

def excel_done(xl):
    ""
    try:
        xl.Quit()
    except Exception:
        pass
    try:
        if open(_XL_LOCK).read().strip() == str(os.getpid()):
            os.remove(_XL_LOCK)
    except OSError:
        pass
    sys.stderr.write(f"[Excel] 끝냄 · 남은 EXCEL.EXE {_xl_left()}개(사람이 연 창 포함)\n")

def excel_app():
    if os.environ.get("SPC_NO_EXCEL", "1") != "0":
        raise RuntimeError("Excel 자동화 차단(SPC_NO_EXCEL=1) - LibreOffice headless만 씀. Excel이 꼭 필요하면 이 호출 위치를 보고")
    """자기만 쓰는 새 Excel(DispatchEx) + 경고·이벤트·매크로 끄기 + 시간 제한 감시(SPC_XL_TIMEOUT초, 기본 300).
    시간이 넘으면 **이 Excel 프로세스만** 끝냄 → 붙잡힌 COM 호출이 오류로 풀려 다음 SPC로 넘어감
    (API 11-06 20:55: 측정 A·B가 SPC-10 재계산·저장 중 멈춤). 다른 Excel(사람이 연 창·다른 작업)은 건드리지 않음."""
    import threading
    import win32com.client as win32
    _xl_lock_get()
    before = _excel_pids()
    xl = win32.DispatchEx("Excel.Application")
    for k, v in (("Visible", False), ("DisplayAlerts", False), ("AskToUpdateLinks", False), ("EnableEvents", False), ("ScreenUpdating", False)):
        try:
            setattr(xl, k, v)
        except Exception:
            pass
    try:
        xl.AutomationSecurity = 3
    except Exception:
        pass
    pid = None
    try:
        import win32process
        pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    except Exception:
        pass
    if not pid:
        new = _excel_pids() - before
        pid = max(new) if len(new) == 1 else None
    tmo = float(os.environ.get("SPC_XL_TIMEOUT", "180") or 0)
    if pid and tmo > 0:
        def _kill():
            try:
                out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/FO", "CSV", "/NH"], capture_output=True, text=True, errors="replace", timeout=30).stdout or ""
                if "EXCEL.EXE" in out.upper():
                    subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True, timeout=30)
                    sys.stderr.write(f"[확인] Excel 재계산·저장이 {tmo:.0f}초를 넘어 그 Excel(PID {pid})만 끝냄\n")
            except Exception:
                pass
        t = threading.Timer(tmo, _kill)
        t.daemon = True
        t.start()
    return xl

def _excel_recalc(path):
    import pythoncom
    pythoncom.CoInitialize()
    xl = excel_app()
    try:
        wb = xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0)
        xl.CalculateFullRebuild()
        safe_save(wb, path)
        wb.Close(False)
    finally:
        excel_done(xl)
        pythoncom.CoUninitialize()

def _excel_to_xlsx(path, dst):
    import pythoncom
    pythoncom.CoInitialize()
    xl = excel_app()
    try:
        wb = xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True)
        wb.SaveAs(dst, FileFormat=51)
        wb.Close(False)
    finally:
        excel_done(xl)
        pythoncom.CoUninitialize()

def _soffice():
    import glob as _g
    env_ = os.environ.get("SPC_SOFFICE")
    if env_ and os.path.exists(env_):
        return env_
    home_ = os.path.expanduser("~")
    for p in sorted(_g.glob(os.path.join(home_, "LibreOfficePortable", "**", "program", "soffice.exe"), recursive=True)):
        return p
    for c in ("soffice", "libreoffice", "/usr/bin/soffice",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe"):
        p = shutil.which(c) or (c if os.path.exists(c) else None)
        if p:
            return p
    raise RuntimeError("LibreOffice(soffice)가 없습니다 - 설치하거나 SPC_RECALC=excel로 Excel을 쓰세요.")

def _lo_desktop():
    if _LO["desktop"] is not None:
        return _LO["desktop"]
    import uno
    pipe = f"spc_recalc_{os.getpid()}"
    prof = tempfile.mkdtemp(prefix="lo_prof_")
    _LO["profile"] = prof
    _LO["proc"] = subprocess.Popen(
        [_soffice(), "--headless", "--invisible", "--nologo", "--norestore", "--nodefault",
         f"-env:UserInstallation={uno.systemPathToFileUrl(prof)}", f"--accept=pipe,name={pipe};urp;"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=0x08000000 if os.name == "nt" else 0)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    last = None
    restarted = False
    for _ in range(360):
        if _LO["proc"].poll() is not None and not restarted:
            restarted = True
            _LO["proc"] = subprocess.Popen(
                [_soffice(), "--headless", "--invisible", "--nologo", "--norestore", "--nodefault",
                 f"-env:UserInstallation={uno.systemPathToFileUrl(prof)}", f"--accept=pipe,name={pipe};urp;"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=0x08000000 if os.name == "nt" else 0)
        try:
            ctx = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            _LO["desktop"] = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            atexit.register(_lo_close)
            return _LO["desktop"]
        except Exception as e:
            last = e
            time.sleep(0.5)
    raise RuntimeError(f"LibreOffice 연결 실패: {last}")

def _lo_close():
    try:
        if _LO["desktop"] is not None:
            _LO["desktop"].terminate()
    except Exception:
        pass
    if _LO["proc"] is not None:
        try:
            _LO["proc"].wait(timeout=10)
        except Exception:
            _LO["proc"].kill()
    if _LO["profile"]:
        shutil.rmtree(_LO["profile"], ignore_errors=True)
    _LO.update(proc=None, desktop=None, profile=None)

def _pv(name, value):
    import uno
    p = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    p.Name, p.Value = name, value
    return p

def _url(path):
    import uno
    return uno.systemPathToFileUrl(os.path.abspath(path))

def _lo_open(path):
    d = _lo_desktop()
    doc = d.loadComponentFromURL(_url(path), "_blank", 0,
                                 (_pv("Hidden", True), _pv("ReadOnly", False), _pv("UpdateDocMode", 0)))
    if doc is None:
        raise RuntimeError(f"LibreOffice가 열지 못함: {path}")
    return doc

def _has_uno():
    try:
        import uno
        return True
    except ImportError:
        return False

def _lo_recalc_via_lo_python(path, dst):
    ""
    so = _soffice()
    lpy = next((c for c in (os.path.join(os.path.dirname(so), "python.exe"), os.path.join(os.path.dirname(so), "python")) if os.path.exists(c)), None)
    if not lpy:
        raise RuntimeError("LibreOffice 파이썬(program\\python.exe)이 없어 재계산 못 함")
    tmo = float(os.environ.get("SPC_XL_TIMEOUT", "180") or 180)
    try:
        import zipfile as _zf
        if any(n.startswith("xl/externalLinks/") for n in _zf.ZipFile(path).namelist()):
            tmo = max(tmo, float(os.environ.get("SPC_XL_TIMEOUT_EXT", "900") or 900))
    except Exception:
        pass
    fl = 0x08000000 if os.name == "nt" else 0
    env = dict(os.environ, SPC_SOFFICE=so, PYTHONIOENCODING="utf-8")
    for k in ("PYTHONHOME", "PYTHONPATH"):
        env.pop(k, None)
    for k_try in range(2):
        try:
            r = subprocess.run([lpy, os.path.abspath(__file__), "--lo-recalc", os.path.abspath(path), os.path.abspath(dst)],
                               capture_output=True, text=True, errors="replace", timeout=tmo * 2, creationflags=fl, env=env)
        except subprocess.TimeoutExpired:
            if k_try == 0:
                continue
            raise RuntimeError(f"LibreOffice 재계산이 {tmo * 2:.0f}초를 넘어 끝냄: {os.path.basename(path)}")
        if r.returncode == 0 and os.path.exists(dst):
            return
        if k_try == 1:
            raise RuntimeError(f"LibreOffice 재계산 실패({os.path.basename(path)}): {(r.stderr or r.stdout).strip()[-300:]}")

def _lo_recalc(path, dst=None):
    ""
    if not _has_uno():
        target = dst or path
        tmp_out = target + ".lo새로.xlsx"
        _lo_recalc_via_lo_python(path, tmp_out)
        os.replace(tmp_out, target)
        return
    work = tempfile.mkdtemp(prefix="lo_work_")
    src = os.path.join(work, "in" + os.path.splitext(path)[1].lower())
    out = os.path.join(work, "out.xlsx")
    shutil.copyfile(path, src)
    try:
        doc = _lo_open(src)
        try:
            doc.calculateAll()
            doc.storeToURL(_url(out), (_pv("FilterName", "Calc MS Excel 2007 XML"), _pv("Overwrite", True)))
        finally:
            doc.close(True)
        shutil.copyfile(out, dst or path)
    finally:
        shutil.rmtree(work, ignore_errors=True)

def recalc_inplace(path):
    ""
    if backend() == "excel":
        _excel_recalc(path)
    else:
        _lo_recalc(path)
    return path

def recalc_copy(path, dst=None):
    ""
    dst = dst or os.path.join(tempfile.mkdtemp(prefix="recalc_"), os.path.basename(path))
    if backend() == "excel":
        shutil.copy2(path, dst)
        _excel_recalc(dst)
    else:
        _lo_recalc(path, dst)
    return dst

def to_xlsx(path):
    ""
    if not path.lower().endswith(".xls"):
        return path
    dst = os.path.join(tempfile.mkdtemp(), os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    if backend() == "excel":
        _excel_to_xlsx(path, dst)
    else:
        _lo_recalc(path, dst)
    return dst

if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] == "--lo-recalc":
        try:
            _lo_recalc(sys.argv[2], sys.argv[3])
        finally:
            _lo_close()
        sys.exit(0)
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    for p in sys.argv[1:]:
        print(backend(), recalc_copy(p))
