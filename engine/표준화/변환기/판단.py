
""
import os, re, json, zipfile, datetime as dt

CACHE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "셋팅", "_판단캐시4.json")
_mem = None

def _cache():
    global _mem
    if _mem is None:
        try:
            _mem = json.load(open(CACHE, encoding="utf-8"))
        except Exception:
            _mem = {}
        if not isinstance(_mem, dict):
            _mem = {}
    return _mem

def _save():
    try:
        os.makedirs(os.path.dirname(CACHE), exist_ok=True)
        if isinstance(_mem, dict):
            tmp = f"{CACHE}.{os.getpid()}.tmp"
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(_mem, fh, ensure_ascii=False)
            os.replace(tmp, CACHE)
    except Exception:
        pass

def sheets(path):
    ""
    try:
        with zipfile.ZipFile(path) as z:
            w = z.read("xl/workbook.xml").decode("utf8", "ignore")
        return [re.sub(r"&gt;", ">", x) for x in re.findall(r'<sheet [^>]*name="([^"]+)"', w)]
    except Exception:
        pass
    try:
        import xlrd
        return xlrd.open_workbook(path, on_demand=True).sheet_names()
    except Exception:
        return []

def _norm(x):
    return re.sub(r"\s", "", str(x or ""))

def zip_rows(path, sheet, max_row=40, max_col=20):
    ""
    import html
    from xml.etree import ElementTree as ET
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rid = next((e.get(rns + "id") for e in wb.iter(ns + "sheet") if _norm(html.unescape(e.get("name") or "")) == _norm(sheet)), None)
        if rid is None:
            return None
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        tgt = next((e.get("Target") for e in rels if e.get("Id") == rid), None)
        if not tgt:
            return None
        tgt = tgt.lstrip("/")
        tgt = tgt if tgt.startswith("xl/") else "xl/" + tgt
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            for _, e in ET.iterparse(z.open("xl/sharedStrings.xml")):
                if e.tag == ns + "si":
                    ss.append("".join(t.text or "" for t in e.iter(ns + "t")))
                    e.clear()
        out = []
        colnum = lambda ref: sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(re.match(r"[A-Z]+", ref).group())))
        for _, e in ET.iterparse(z.open(tgt)):
            if e.tag != ns + "row":
                continue
            r = int(e.get("r") or len(out) + 1)
            if r > max_row:
                break
            vals = [None] * max_col
            for c in e.iter(ns + "c"):
                ci = colnum(c.get("r") or "A1") - 1
                if ci >= max_col:
                    continue
                t, v = c.get("t"), c.find(ns + "v")
                if t == "s" and v is not None:
                    vals[ci] = ss[int(v.text)] if int(v.text) < len(ss) else None
                elif t == "inlineStr":
                    vals[ci] = "".join(x.text or "" for x in c.iter(ns + "t"))
                elif t == "str" and v is not None:
                    vals[ci] = v.text
                elif v is not None and v.text is not None:
                    try:
                        f = float(v.text)
                        vals[ci] = int(f) if f.is_integer() else f
                    except ValueError:
                        vals[ci] = v.text
            while len(out) < r - 1:
                out.append([None] * max_col)
            out.append(vals)
            e.clear()
        return out

def kind_by_content(sh):
    ""
    S = {_norm(x) for x in sh}
    has = lambda *ks: all(any(k in s for s in S) for k in ks)
    if {"BS_공시용", "PL_공시용"} & S or (has("정산표") and has("재무상태표") and not has("계정코드") and has("분석적검토")):
        return "WP", "시트: 공시용 재무제표·정산표(워크페이퍼 꼴)"
    if has("정산표") and (has("분개") or has("계정코드")) and (has("일반사항") or has("BS") or has("재무상태표")):
        return "A", "시트: 정산표·분개·일반사항(정산표 조서)"
    if has("결산보정") or (has("일반사항점검표") and has("분석적")) or (has("발행구조") and has("분석적검토")):
        return "B", "시트: 결산보정·일반사항점검표·분석적검토(결산보정 조서)"
    return None, ""

_DATE = re.compile(r"(20[1-4]\d)\s*[년.\-/]\s*(\d{1,2})\s*[월.\-/]\s*(\d{1,2})\s*일?\s*(현재|까지)?")

def period_by_content(path):
    ""
    if os.environ.get("SPC_ZIP_READ", "1") != "0" and str(path).lower().endswith((".xlsx", ".xlsm")):
        try:
            nm_ = sheets(path)
            if "일반사항" in nm_:
                for row in zip_rows(path, "일반사항", 40, 6) or []:
                    if _norm(row[0]) == "당기말" and all(isinstance(v, (int, float)) for v in row[1:4]):
                        return dt.date(int(row[1]), int(row[2]), 1), "일반사항 당기말", []
            for name in [x for x in nm_ if _norm(x) in ("정산표", "BS", "재무상태표", "BS_공시용")]:
                found = []
                for row in zip_rows(path, name, 8, 12) or []:
                    for v in row:
                        if isinstance(v, str):
                            for m in _DATE.finditer(v):
                                try:
                                    found.append((bool(m.group(4)), dt.date(int(m.group(1)), int(m.group(2)), 1)))
                                except ValueError:
                                    pass
                        elif isinstance(v, (int, float)) and 36526 <= v <= 54789 and float(v).is_integer():
                            d_ = dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
                            found.append((False, dt.date(d_.year, d_.month, 1)))
                if found:
                    tagged = [d for t, d in found if t]
                    best = (tagged or [d for t, d in found])[0]
                    return best, f"{name} 머리 날짜", sorted({d.isoformat() for t, d in found})
            if nm_:
                return None, "", []
        except Exception:
            pass
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None, "", []
    try:
        if "일반사항" in wb.sheetnames:
            ws = wb["일반사항"]
            for row in ws.iter_rows(min_row=1, max_row=40, max_col=6, values_only=True):
                if _norm(row[0]) == "당기말" and all(isinstance(v, (int, float)) for v in row[1:4]):
                    y, m = int(row[1]), int(row[2])
                    return dt.date(y, m, 1), "일반사항 당기말", []
        for name in [s for s in wb.sheetnames if _norm(s) in ("정산표", "BS", "재무상태표", "BS_공시용")]:
            ws = wb[name]
            found = []
            for row in ws.iter_rows(min_row=1, max_row=8, max_col=12, values_only=True):
                for v in row:
                    if isinstance(v, str):
                        for m in _DATE.finditer(v):
                            try:
                                found.append((bool(m.group(4)), dt.date(int(m.group(1)), int(m.group(2)), 1)))
                            except ValueError:
                                pass
                    elif isinstance(v, dt.datetime):
                        found.append((False, dt.date(v.year, v.month, 1)))
            if found:
                tagged = [d for t, d in found if t]
                best = (tagged or [d for t, d in found])[0]
                return best, f"{name} 머리 날짜", sorted({d.isoformat() for t, d in found})
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return None, "", []

def ledger_ok(path):
    ""
    try:
        import zipfile, html
        with zipfile.ZipFile(path) as z:
            names = [html.unescape(n) for n in re.findall(r'<(?:\w+:)?sheet\b[^>]*\bname="([^"]*)"', z.read("xl/workbook.xml").decode("utf-8", "replace"))]
        if not any(_norm(n) == "정산표" for n in names):
            return True
    except Exception:
        pass
    if os.environ.get("SPC_ZIP_READ", "1") != "0" and str(path).lower().endswith((".xlsx", ".xlsm")):
        try:
            nm_ = next((x for x in sheets(path) if _norm(x) == "정산표"), None)
            rows_ = zip_rows(path, nm_, 30, 20) if nm_ else None
            if rows_ is not None:
                for row in rows_:
                    vs = [_norm(v) for v in row if isinstance(v, str)]
                    if any(re.fullmatch(r"(계정)?코드(번호)?", v) for v in vs) and any("기말" in v or v == "잔액" for v in vs):
                        return True
                return False
        except Exception:
            pass
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        name = next((s for s in wb.sheetnames if _norm(s) == "정산표"), None)
        if not name:
            return True
        for row in wb[name].iter_rows(min_row=1, max_row=30, max_col=20, values_only=True):
            vs = [_norm(v) for v in row if isinstance(v, str)]
            if any(re.fullmatch(r"(계정)?코드(번호)?", v) for v in vs) and any("기말" in v or v == "잔액" for v in vs):
                return True
        return False
    except Exception:
        return True
    finally:
        try:
            wb.close()
        except Exception:
            pass

def judge(path, need_period=True):
    ""
    try:
        import inputs as _in
        path = _in.lp(path)
        key = f"{os.path.abspath(path)}|{os.path.getmtime(path):.0f}|{int(need_period)}"
    except OSError:
        return {"종류": None, "종류근거": "", "기간": None, "기간근거": ""}
    C = _cache()
    if key in C:
        return C[key]
    k, why = kind_by_content(sheets(path))
    if k == "A" and not ledger_ok(path):
        S_ = {_norm(x) for x in sheets(path)}
        fs_ = lambda *ks: any(any(k_ in s_ for k_ in ks) for s_ in S_)
        if os.environ.get("SPC_JUDGE_WP_FS", "1") != "0" and fs_("BS", "재무상태표") and fs_("IS", "PL", "손익") and \
                fs_("CE", "자변", "자본변동") and fs_("CF", "현금흐름"):

            k, why = "WP", "정산표에 코드 머리글은 없으나 재무제표 4표 시트(BS·IS·자본변동·현금흐름) - 워크페이퍼 꼴"
        else:
            k, why = "아님", "정산표 시트에 코드·기말 머리글 없음(이름만 정산표)"
    per, pwhy, alld = (period_by_content(path) if k and need_period else (None, "", []))
    r = {"종류": k, "종류근거": why, "기간": per.isoformat() if per else None, "기간근거": pwhy, "날짜들": alld}
    C[key] = r
    _save()
    return r
