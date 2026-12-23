
""
import os, re, glob, datetime as dt
from collections import OrderedDict

DOCS = re.compile(r"설립|사업자등록|등기|정관|법인")
ITEMS = ("법인명", "대표자", "개업연월일", "설립일", "사업자등록번호", "법인등록번호", "사업장소재지", "사업의종류",
         "부가가치세", "회계연도", "발행주식·자본금")
DATE = r"(20\d\d)\s*[년.\-]\s*(\d{1,2})\s*[월.\-]\s*(\d{1,2})\s*일?"

def _clean(s):
    return re.sub(r"\s+", " ", s).strip(" :-")

OCR_DIGIT = str.maketrans({"이": "0", "O": "0", "o": "0", "I": "1", "l": "1"})

def near_in(key, text):
    ""
    if key in text:
        return True
    n = len(key)
    return any(sum(a != b for a, b in zip(key, text[i:i + n])) <= 1 for i in range(len(text) - n + 1))

def loose_date(text, anchors):
    ""
    for a in anchors:
        for m in re.finditer(a, text):
            win = text[max(0, m.start() - 120):m.end() + 120]
            for y in re.finditer(r"(20\d\d)\s*[년너녀늬]?", win):
                nums = [int(n) for n in re.findall(r"\d{1,2}", win[y.end():y.end() + 40])]
                mo = next((i for i, n in enumerate(nums) if 1 <= n <= 12), None)
                if mo is None:
                    continue
                day = next((n for n in nums[mo + 1:] if 1 <= n <= 31), None)
                if day:
                    try:
                        return dt.date(int(y.group(1)), nums[mo], day).isoformat()
                    except ValueError:
                        continue
    return None

def from_docs(folder, spc=""):
    ""
    import contract_ocr
    key = re.sub(r"\s|주식회사|유한회사|㈜|\(주\)|\(유\)|유동화전문", "", spc)[:5]
    out = {}
    for f in sorted(glob.glob(os.path.join(folder, "**", "*.pdf"), recursive=True)):
        if not DOCS.search(os.path.basename(f)) or re.search(r"계약|약정", os.path.basename(f)):
            continue
        try:
            pages = contract_ocr.ocr_pdf(f).split("\f")
        except Exception:
            continue
        doc = os.path.basename(f)
        if key and not near_in(key, re.sub(r"\s", "", "".join(pages))):
            continue
        for p in pages:
            flat = re.sub(r"[ \t]+", " ", p)
            one = re.sub(r"\s*\n\s*", " ", p)
            m = re.search(r"자본의\s*총액은\s*금\s*([\d,]+)\s*원.{0,10}?출자좌수는\s*([\d,]+)\s*좌.{0,30}?1\s*좌의\s*금액\s*은?\s*금\s*([\d,]+)\s*원", one)
            if m:
                out.setdefault("발행주식·자본금", (f"출자 {m.group(2)}좌 (1좌 {m.group(3)}원), 자본금 {m.group(1)}원",
                                               f"정관({doc})"))
            ns = re.sub(r"\s", "", flat)
            if "사업자등록증" in ns or ("단체명" in ns and "개업" in ns):
                src = f"사업자등록증({doc})"
                m = re.search(r"\d{3}\s*-\s*\d{2}\s*-\s*[\d이OoIl]{5}", flat)
                if m: out.setdefault("사업자등록번호", (re.sub(r"\s", "", m.group(0)).translate(OCR_DIGIT), src))
                m = re.search(DATE, flat)
                if m: out.setdefault("개업연월일", (f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}", src))
                m = re.search(r"\(\s*(면세[^)]*|일반과세[^)]*|간이과세[^)]*)\)", flat)
                if m: out.setdefault("부가가치세", (_clean(m.group(1)), src))
                m = re.search(r"업태\s*([가-힣]+)", flat)
                k = re.search(r"(기타금융업?|[가-힣]*금융업)", flat.split("업태")[-1]) if "업태" in flat else None
                if m: out.setdefault("사업의종류", (f"(업태) {m.group(1)} (종목) {k.group(1) if k else ''}".strip(), src))
            if re.search(r"등기사항|등기번호", re.sub(r"\s", "", flat)):
                src = f"법인등기({doc})"
                m = re.search(r"상\s*호\s*[-:]?\s*([가-힣A-Za-z0-9]+\s*(?:주식회사|유한회사))", one)
                if m: out.setdefault("법인명", (_clean(m.group(1)), src))
                m = re.search(r"\d{6}-\d{7}", flat)
                if m: out.setdefault("법인등록번호", (m.group(0), src))
                m = re.search(r"본\s*점\s*([가-힣]+(?:특별시|광역시|특별자치시|특별자치도|도)\s[^\n]+)", flat)
                if m: out.setdefault("사업장소재지", (_clean(m.group(1)), src))
                m = re.search(r"(?:사내이사|대표이사)\s+([가-힣]{2,4})", flat) or \
                    re.search(r"(?<![가-힣])이사\s+([가-힣]{2,4})(?=\s+\d{6})", flat)
                if m: out.setdefault("대표자", (m.group(1), src))
                m = re.search(r"설립\s*" + DATE, one)
                if m: out.setdefault("설립일", (f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}", src))
                d_ = loose_date(one, ("개설", "설립"))
                if d_: out.setdefault("설립일", (d_, src + " - 날짜 칸 OCR 보정"))
                n = re.search(r"발행할\s*주식의\s*총수\s*([\d,]+)\s*주", one)
                a = re.search(r"1\s*주의\s*금액\s*([\d,]+)\s*원", one)
                c = re.search(r"자본금의\s*액\s*([\d,]+)", one)
                if n and a:
                    cap = c.group(1) if c else f"{int(n.group(1).replace(',', '')) * int(a.group(1).replace(',', '')):,}"
                    out.setdefault("발행주식·자본금", (f"{n.group(1)}주 (1주 {a.group(1)}원), 자본금 {cap}원", src))

            m = re.search(r"\(\s*(?:영업|사업|회계)\s*(?:년|연)\s*도\s*\)\s*(.{10,300}?)"
                          r"(?=\(\s*[가-힣 ]{2,12}\)|제\s*\d+\s*[장조]|$)", one)
            if m:
                txt = re.sub(r"[㉠-㉯①-⑳]|OH|^\(\S\s|\s기\s(?=제\s*\d)", " ", m.group(1))
                out.setdefault("회계연도", (_clean(txt)[:200], f"정관({doc})"))

            n = re.search(r"설립\s*시에\s*발행하는\s*주식의\s*총수는\s*([\d,]+)\s*주", one)
            a = re.search(r"1\s*주의\s*금액은\s*([\d,]+)\s*원", one)
            if n and a:
                cap = int(n.group(1).replace(",", "")) * int(a.group(1).replace(",", ""))
                out.setdefault("발행주식·자본금", (f"{n.group(1)}주 (1주 {a.group(1)}원), 자본금 {cap:,}원", f"정관({doc})"))
    return out

def from_author(path):
    ""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = next((wb[s] for s in wb.sheetnames if "일반사항" in s), None)
    if ws is None:
        return {}
    keys = {"법인명": "법인명", "대표자": "대표자", "개업": "개업연월일", "사업자등록번호": "사업자등록번호",
            "법인등록번호": "법인등록번호", "소재지": "사업장소재지", "사업의종류": "사업의종류", "부가가치세": "부가가치세",
            "면세": "부가가치세", "과세": "부가가치세", "회계연도": "회계연도", "출자": "발행주식·자본금", "주식수": "발행주식·자본금"}
    out = {}
    for row in ws.iter_rows(min_row=1, max_row=40, max_col=3, values_only=True):
        v = row[0]
        if not isinstance(v, str):
            continue
        t = re.sub(r"^\s*[가-힣]\.\s*", "", v.strip())
        lab, _, val = t.partition(":")
        k = next((kk for kk in keys if kk in re.sub(r"\s", "", lab)), None)
        if k and keys[k] not in out:
            out[keys[k]] = _clean(val) if val else _clean(lab)
    return out

def corp_info(folder, author_b=None, spc=""):
    docs = from_docs(folder, spc) if folder and os.path.isdir(folder) else {}
    auth = {}
    if author_b:
        try:
            auth = from_author(author_b)
        except Exception:
            auth = {}
    res = OrderedDict()
    for k in ITEMS:
        if k == "회계연도" and k in docs and len(auth.get(k) or "") >= 20:
            res[k] = (auth[k], f"기존 조서 문구 - {docs[k][1]} 영업년도 조항과 대조")
        elif k in docs:
            v, src = docs[k]
            a = auth.get(k)
            norm = lambda s: re.sub(r"[\s.\-()주식회사㈜]", "", str(s or ""))
            if a and norm(a) not in norm(v) and norm(v) not in norm(a):
                src += f" / 기존 조서: {a}"
            res[k] = (v, src)
        elif k in auth:
            res[k] = (auth[k], f"기존 조서({os.path.basename(author_b)})")
        else:
            res[k] = (None, "자료 없음 - 확인 필요")
    return res
