
""
import os, re, shutil, subprocess, tempfile

from . import llm

TEXT_LIMIT = 15000

def _soffice():
    return shutil.which("soffice") or shutil.which("libreoffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"

def xlsx_text(path, limit=TEXT_LIMIT):
    import openpyxl
    src = path
    tmp = None
    if path.lower().endswith(".xls"):
        tmp = tempfile.mkdtemp()
        try:
            try:
                import xlcalc
                shutil.copy2(xlcalc.to_xlsx(path), os.path.join(tmp, os.path.splitext(os.path.basename(path))[0] + ".xlsx"))
            except Exception:
                subprocess.run([_soffice(), "--headless", "--convert-to", "xlsx", "--outdir", tmp, path],
                               capture_output=True, timeout=180)
            cand = [f for f in os.listdir(tmp) if f.endswith(".xlsx")]
            if not cand:
                return f"(xls 변환 실패: {os.path.basename(path)})"
            src = os.path.join(tmp, cand[0])
        except Exception as e:
            return f"(xls 변환 실패: {e})"
    try:
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        out = []
        for ws in wb.worksheets:
            out.append(f"### 시트 {ws.title}")
            for r, row in enumerate(ws.iter_rows(values_only=True), 1):
                vals = ["" if v is None else (f"{v:,.0f}" if isinstance(v, float) and v == int(v) else str(v)) for v in row]
                while vals and vals[-1] == "":
                    vals.pop()
                if any(vals):
                    out.append(f"r{r}\t" + "\t".join(vals))
                if sum(len(x) for x in out) > limit:
                    out.append("... (뒤 생략)")
                    return "\n".join(out)
        return "\n".join(out)
    finally:
        if tmp:
            shutil.rmtree(tmp, ignore_errors=True)

def pdf_text(path):
    ""
    if shutil.which("pdftotext"):
        try:
            r = subprocess.run(["pdftotext", "-layout", path, "-"], capture_output=True, timeout=120)
            return r.stdout.decode("utf-8", "replace")
        except Exception:
            pass
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        with fitz.open(path) as d:
            return "\n".join(pg.get_text() for pg in d)
    except Exception:
        return ""

def pdf_pages_png(path, first=1, last=6, dpi=110):
    if not shutil.which("pdftoppm"):
        try:
            try:
                import pymupdf as fitz
            except ImportError:
                import fitz
            with fitz.open(path) as d:
                return [d[i].get_pixmap(dpi=dpi).tobytes("png") for i in range(max(0, first - 1), min(last, d.page_count))]
        except Exception:
            return []
    tmp = tempfile.mkdtemp()
    try:
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-f", str(first), "-l", str(last), path, os.path.join(tmp, "p")],
                       capture_output=True, timeout=300)
        return [open(os.path.join(tmp, f), "rb").read() for f in sorted(os.listdir(tmp)) if f.endswith(".png")]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

def shrink_png(path, max_side=1568):
    try:
        from PIL import Image
        import io
        im = Image.open(path)
        if max(im.size) <= max_side and path.lower().endswith(".png"):
            return open(path, "rb").read()
        im.thumbnail((max_side, max_side))
        b = io.BytesIO()
        im.convert("RGB").save(b, "PNG")
        return b.getvalue()
    except Exception:
        return open(path, "rb").read()

def blocks_for(path, label, max_pdf_pages=6):
    ""
    ext = os.path.splitext(path)[1].lower()
    head = llm.text_block(f"## 증빙 {label}: {os.path.basename(path)}")
    if ext in (".xlsx", ".xlsm", ".xls"):
        t = xlsx_text(path)
        return [head, llm.text_block(t)], t
    if ext == ".pdf":
        t = pdf_text(path)
        if len(re.sub(r"\s", "", t)) > 200:
            t = t[:TEXT_LIMIT * 2]
            return [head, llm.text_block(t)], t
        pages = pdf_pages_png(path, 1, max_pdf_pages)
        return [head] + [llm.image_block(p) for p in pages], None
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".webp"):
        return [head, llm.image_block(shrink_png(path))], None
    if ext in (".txt", ".csv", ".md"):
        t = open(path, encoding="utf-8", errors="replace").read()[:TEXT_LIMIT]
        return [head, llm.text_block(t)], t
    return [head, llm.text_block("(읽을 수 없는 형식)")], ""

def digits(s):
    return re.sub(r"[^\d]", "", str(s or ""))

def quote_found(quote, text):
    ""
    if text is None or not quote:
        return None
    q = re.sub(r"[\s,]", "", str(quote))
    t = re.sub(r"[\s,]", "", text)
    if q and q in t:
        return True
    dq = digits(quote)
    if not dq or len(dq) < 4:
        return False
    nums = {digits(m) for m in re.findall(r"\d[\d,]*", text)}
    return dq in nums
