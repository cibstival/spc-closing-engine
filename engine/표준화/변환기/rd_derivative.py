
""
import os, re, sys, glob, subprocess, tempfile, datetime as dt

AMT = re.compile(r"-?\d{1,3}(?:,\d{3}){2,}")

def _text(pdf):
    t = ""
    try:
        t = subprocess.run(["pdftotext", "-layout", pdf, "-"], capture_output=True, text=True, errors="replace", timeout=60).stdout
    except Exception:
        try:
            import fitz
            t = "\n".join(p.get_text() for p in fitz.open(pdf))
        except Exception:
            t = ""
    if len(re.findall(r"[가-힣]", t)) >= 20:
        return t, "text"
    with tempfile.TemporaryDirectory() as d:
        try:
            pngs = []
            try:
                import fitz
                for i, p in enumerate(fitz.open(pdf)):
                    f = os.path.join(d, f"p{i:03d}.png")
                    p.get_pixmap(dpi=300).save(f)
                    pngs.append(f)
            except ImportError:
                subprocess.run(["pdftoppm", "-r", "300", "-png", pdf, os.path.join(d, "p")], check=True, timeout=120)
                pngs = sorted(glob.glob(os.path.join(d, "p*.png")))
            if os.name == "nt" and os.environ.get("SPC_OCR") != "tesseract":
                ps = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ocr.ps1")
                out = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
                                      f"& '{ps}' -Paths ('{','.join(pngs)}'.Split(','))"],
                                     capture_output=True, timeout=60 * len(pngs) + 60)
                return out.stdout.decode("utf-8", "ignore"), "ocr"
            out = []
            for png in pngs:
                out.append(subprocess.run(["tesseract", png, "-", "-l", "kor+eng", "--psm", "6"],
                                          capture_output=True, text=True, errors="replace", timeout=180).stdout)
            return "\n".join(out), "ocr"
        except Exception as e:
            return t, f"실패 {e!r}"[:60]

def parse(t):
    ""
    m = re.search(r"기준일\s*[:：]?\s*(\d{4})[.\-](\d{2})[.\-](\d{2})(?:\s*~\s*(\d{4})[.\-](\d{2})[.\-](\d{2}))?", t)
    base = None
    if m:
        g = m.groups()
        y, mo, d = (g[3], g[4], g[5]) if g[3] else (g[0], g[1], g[2])
        base = dt.date(int(y), int(mo), int(d))
    deals = []
    for line in t.splitlines():
        if re.search(r"스왑|선도|옵션|IRS|CRS", line) and AMT.search(line):
            nums = AMT.findall(line)
            ids = re.findall(r"[A-Z]{2,}\d{6,}", line)

            cand = [n for n in nums if n.lstrip("-") not in [x.lstrip("-") for x in nums[:2]]] or nums[-1:]
            deals.append((ids[0] if ids else None, int(cand[-1].replace(",", ""))))
    total = None
    for line in t.splitlines():
        if re.search(r"계\s*$|\s계\s", line) and AMT.search(line) and not re.search(r"계약|계좌", line):
            nums = AMT.findall(line)
            if len(nums) >= 2:
                total = int(nums[-1].replace(",", ""))
    if total is None and deals:
        total = sum(v for _, v in deals)
    return base, total, deals

def _base_date(t):
    ""
    for pat in (r"평가\s*기준\s*일\D{0,12}(20\d\d)[.\-/년\s]*(\d{1,2})[.\-/월\s]*(\d{1,2})", r"기준\s*일\D{0,12}(20\d\d)[.\-/년\s]*(\d{1,2})[.\-/월\s]*(\d{1,2})",
                r"(?i)valuation\s*date\D{0,12}(20\d\d)[.\-/\s]*(\d{1,2})[.\-/\s]*(\d{1,2})", r"(20\d\d)\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*(?:자\s*)?(?:현재|기준)"):
        m = re.search(pat, t)
        if m:
            try:
                return dt.date(*(int(x) for x in m.groups()))
            except ValueError:
                pass
    return None

def _name_date(f):
    ""
    for y, mo, d in re.findall(r"(?<!\d)((?:20)?2\d)(\d\d)(\d\d)(?!\d)", os.path.basename(f)):
        try:
            return dt.date(int(y) + (2000 if len(y) == 2 else 0), int(mo), int(d))
        except ValueError:
            pass
    return None

def _img(p):
    ""
    try:
        if os.name == "nt" and os.environ.get("SPC_OCR") != "tesseract":
            ps = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ocr.ps1")
            q = lambda x: x.replace("'", "''")
            out = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", f"& '{q(ps)}' -Paths @('{q(p)}')"], capture_output=True, timeout=120)
            return out.stdout.decode("utf-8", "ignore")
        return subprocess.run(["tesseract", p, "-", "-l", "kor+eng", "--psm", "6"], capture_output=True, text=True, errors="replace", timeout=180).stdout
    except Exception:
        return ""

def _img_amounts(t):
    ""
    out = []
    for line in t.splitlines():
        q = re.search(r"20\d{6}\s+20\d{6}\s+[A-Z][A-Z ]{1,4}\s*(.*)$", line)
        if not q:
            continue
        tail = q.group(1)
        neg = bool(re.search(r"[-~−–(]\s*\d", tail))
        d = re.sub(r"[^\d.,]", "", tail).strip(".,")
        d = re.sub(r"[.,]\d{2}$", "", d)
        d = re.sub(r"\D", "", d)
        if len(d) >= 4:
            out.append(-int(d) if neg else int(d))
    return out

def _xlsx(p):
    ""
    try:
        import openpyxl, warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            rows = [list(r) for r in openpyxl.load_workbook(p, data_only=True).worksheets[0].iter_rows(values_only=True)]
    except Exception:
        return None, None
    nz = lambda v: re.sub(r"\s", "", str(v or ""))
    for k, r in enumerate(rows[:10]):
        H = [nz(x) for x in r]
        cb = next((i for i, h in enumerate(H) if h == "기준일"), None)
        cv = [i for i, h in enumerate(H) if re.search(r"평가(금액|손익|액)|MTM|시가", h)]
        if cb is None or not cv:
            continue
        cv = next((i for i in cv if "원화" in H[i] or "KRW" in H[i]), cv[0])
        base, tot, n = None, 0, 0
        for q in rows[k + 1:]:
            b, v = q[cb] if cb < len(q) else None, q[cv] if cv < len(q) else None
            b = b.date() if isinstance(b, dt.datetime) else b
            if isinstance(b, str):
                m = re.search(r"(20\d\d)\D?(\d\d)\D?(\d\d)", b)
                b = dt.date(*(int(x) for x in m.groups())) if m else None
            if isinstance(v, str):
                try:
                    v = float(v.replace(",", ""))
                except ValueError:
                    v = None
            if isinstance(b, dt.date) and isinstance(v, (int, float)):
                base, tot, n = b, tot + v, n + 1
        if n:
            return base, round(tot)
    return None, None

def _msg(p):
    ""
    t = ""
    try:
        import olefile
        o = olefile.OleFileIO(p)
        b = [e for e in o.listdir() if e[0].startswith("__substg1.0_1000")]
        t = o.openstream(b[0]).read().decode("utf-16-le", "ignore") if b else ""
    except Exception:
        try:
            t = open(p, "rb").read().decode("utf-16-le", "ignore")
        except OSError:
            return None, None
    i = next((q.start() for q in re.finditer("평가기준일", t) if re.match(r"평가기준일\D{0,40}20\d\d", t[q.start():q.start() + 60])), -1)
    if i < 0:
        return None, None
    t = t[i:i + 4000]
    m = re.search(r"(20\d\d)[.\-/]?(\d\d)[.\-/]?(\d\d)", t)
    base = dt.date(*(int(x) for x in m.groups())) if m else None
    k = t.find("시가평가")
    am = []
    for q in re.finditer(r"20\d\d[.\-/]?\d\d[.\-/]?\d\d\s+20\d\d[.\-/]?\d\d[.\-/]?\d\d\s+(?:KRW|USD|EUR|JPY)\s+([-△(]?\s*[\d,]+(?:\.\d+)?)", t[k:] if k > 0 else t):
        x = q.group(1)
        v = float(re.sub(r"[^\d.]", "", x) or 0)
        am.append(-v if re.match(r"[-△(]", x) else v)
    return base, (round(sum(am)) if am else None)

def find(spc_dir, cutoff):
    ""
    cut = cutoff.date() if isinstance(cutoff, dt.datetime) else cutoff
    wide = os.environ.get("SPC_DERIV_WIDE", "1") != "0"
    pat = r"파생|스왑|IRS|swap|MTM_" if wide else r"파생|스왑|IRS|swap"
    exts = (".pdf", ".png", ".jpg", ".jpeg", ".xlsx", ".msg") if wide else (".pdf",)
    fs = []
    for r_, ds_, ns in os.walk(spc_dir):
        for n in ns:
            if n.lower().endswith(exts) and re.search(pat, n, re.I) and not n.startswith("~$") and not re.match(r"[A-D]\.", n) \
                    and not re.search(r"계약서|확인서|텀싯|\bTS\b|날인", n):
                fs.append(os.path.join(r_, n))
    ok = lambda b: b is not None and b.year == cut.year and b.month == cut.month and 0 <= (cut - b).days <= (4 if wide else 0)
    tags = (cut.strftime("%Y.%m"), cut.strftime("%y.%m"), cut.strftime("%y%m"), cut.strftime("%Y%m"))
    near = [f for f in fs if any(g in f for g in tags)]
    tried, best = [], None
    for f in sorted(near, key=len) + sorted((f for f in fs if f not in near), key=len):
        if f not in near and len(tried) >= 40:
            break
        e = os.path.splitext(f)[1].lower()
        if e == ".xlsx":
            base, total = _xlsx(f)
            how = "엑셀"
        elif e == ".msg":
            base, total = _msg(f)
            how = "메일 본문"
        elif e == ".pdf":
            t, how = _text(f)
            base, total, deals = parse(t)
            base = base or (_base_date(t) if wide else None) or (_name_date(f) if wide else None)
            if wide and total is None and how == "ocr":
                am = _img_amounts(t)
                total = sum(am) if am else None
                if total is not None and base is None and f in near and re.search(rf"(?<!\d)0?{cut.month}\s*월", os.path.basename(f)):
                    base, how = cut, "ocr, 기준일은 파일 이름·폴더로"
        else:
            t, how = _img(f), "그림 OCR"
            am = _img_amounts(t)
            base, total = _base_date(t) or _name_date(f), (sum(am) if am else None)
        tried.append((os.path.basename(f), base, total))
        if ok(base) and total is not None:
            if base == cut:
                return total, f, how
            if best is None or base > best[0]:
                best = (base, total, f, how)
    if best:
        return best[1], best[2], best[3] + f", 기준일 {best[0]}"
    return None, f"결산일 {cut} 평가 내역서를 못 찾음(파생 자료 {len(fs)}개: {tried[:4]})", None

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    d, c = sys.argv[1], dt.date.fromisoformat(sys.argv[2])
    print(find(d, c))
