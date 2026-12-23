
""
import os, re, sys, json, glob, importlib, datetime as dt

REGISTRY = [
    ("은행출력형", "rd_bank_woori", "우리은행"),
    ("우리수탁출력", "rd_woori_export", "우리은행(자금판 없이 통장·어음발행내역 출력)"),
    ("NH_CF모델", "read_model", "NH투자증권(ABSTB 롤오버)"),
    ("ABS비용표", "read_abs", "NH투자증권·메리츠증권(공모 ABS 사채)"),
    ("스케줄분리형", "rd_suhyup", "수협은행"),
    ("일자별자금판", "rd_daily", "신한은행·농협은행"),
    ("신보사후관리", "rd_sinbo", "SBAID(신보 P-CBO)"),
    ("사후관리보고서", "rd_kb_postmgmt", "국민은행"),
    ("전자원장", "rd_ledger", "산업은행·SBAID"),
    ("하나CF", "rd_hana", "하나은행·하나증권"),
    ("유동화CF", "rd_misc_cf", "교보증권·sk증권"),
]
SKIP_NAME = re.compile(r"조서|정산표|결산보정|기말조정|리드|세무조정|합계잔액|감사보고|재무제표|합계검증|공시용|WTB|^~\$")

def _fdate(path, base=None):
    ""
    import inputs

    return inputs.written_of(path) or inputs.period_of(os.path.abspath(path),
                                                       base or os.path.splitdrive(os.path.abspath(path))[0] + os.sep)[0]

def _pick(hit, cutoff, base=None):
    ""
    import inputs
    best, ok, _ = inputs.pick_cash(hit, cutoff, base)
    return best, ok

_CACHE_F = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SPC표준화", "detect_cache.json")
_cache = None

def _detect(m, fam, f):
    ""
    global _cache
    if _cache is None:
        try:
            _cache = json.load(open(_CACHE_F, encoding="utf-8"))
        except Exception:
            _cache = {}
    try:
        st = os.stat(f)
        key = f"{fam}|{os.path.abspath(f)}|{int(st.st_mtime)}|{st.st_size}"
    except OSError:
        return False
    if key not in _cache:
        try:
            _cache[key] = bool(m.detect(f))
        except Exception:
            _cache[key] = False
    return _cache[key]

def _save_cache():
    if _cache is None:
        return
    try:
        os.makedirs(os.path.dirname(_CACHE_F), exist_ok=True)
        json.dump(_cache, open(_CACHE_F, "w", encoding="utf-8"))
    except Exception:
        pass

def _in_window(f, cutoff, base=None):
    ""
    d = _fdate(f, base)
    if not d:
        return True
    c = dt.date(cutoff.year, cutoff.month, cutoff.day)
    return c - dt.timedelta(days=730) <= d <= c + dt.timedelta(days=62)

def _mod(name):
    try:
        return importlib.import_module(name)
    except ImportError:
        return None

def candidates(folder):
    return [f for f in glob.glob(os.path.join(glob.escape(folder), "**", "*.xls*"), recursive=True)
            if not SKIP_NAME.search(os.path.basename(f)) and not os.path.basename(f).startswith("~$")
            and "표준화버전" not in f and "자동화버전" not in f and "정답지" not in f]

def detect_all(folder):
    ""
    out = {}
    files = candidates(folder)
    for fam, modname, _ in REGISTRY:
        m = _mod(modname)
        if not m or not hasattr(m, "detect"):
            continue
        hit = []
        for f in files:
            try:
                if m.detect(f):
                    hit.append(f)
            except Exception:
                pass
        if hit:
            out[fam] = hit
    return out

def read_best(folder, cutoff, prefer=None):
    ""
    allf = [f for f in candidates(folder) if _size_ok(f)]
    near = [f for f in allf if _in_window(f, cutoff, folder)]
    for files in (near, [f for f in allf if f not in near]):
        if not files:
            continue
        got = _read_best(files, cutoff, prefer, folder)
        if got[0]:
            return got
    return None, [], None

def _read_best(files, cutoff, prefer=None, base=None):
    want = dt.date(cutoff.year, cutoff.month, 1)
    order = [r for r in REGISTRY if r[0] in (prefer or [])] + [r for r in REGISTRY if r[0] not in (prefer or [])]
    if prefer:
        order = [r for r in REGISTRY if r[0] in prefer]
    for fam, modname, _ in order:
        m = _mod(modname)
        if not m or not hasattr(m, "detect"):
            continue
        hit = []
        for f in files:
            try:
                if _detect(m, fam, f):
                    hit.append(f)
            except Exception:
                pass
        _save_cache()
        if not hit:
            continue
        try:
            if hasattr(m, "read_folder"):
                res, used = m.read_folder(hit, cutoff), hit
            else:
                pick, ok = _pick(hit, cutoff, base)
                res, used = m.read(pick, cutoff), [pick]
                if not ok:
                    res.setdefault("memo", []).append(f"기준일 이전 자금판 없음 → 이후 파일 사용: {os.path.basename(pick)}")
        except Exception:
            continue
        if res and res.get("rows"):
            res.setdefault("ic", []); res.setdefault("tranches", []); res.setdefault("memo", [])
            return fam, used, res
    return None, [], None

def _size_ok(f):
    try:
        return __import__("inputs").fsize(f, 0) <= 15_000_000
    except OSError:
        return False
