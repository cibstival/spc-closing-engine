
""
import os, sys, re, openpyxl
import convert_A as ca
def adapt(src,dst):
    wb=openpyxl.load_workbook(ca.strip_pivots(src),data_only=True)
    if "현금흐름표" in wb.sheetnames and "CF(간접법)" not in wb.sheetnames:
        if "CF" in wb.sheetnames:
            del wb["CF"]
        wb["현금흐름표"].title = "CF"
    for a,b in (("CE","자변"),("CF(간접법)","CF"),("자본변동표","자변"),("BS_공시용","BS"),("PL_공시용","IS"),("PL","IS")):
        if a in wb.sheetnames and b not in wb.sheetnames: wb[a].title=b
    if os.environ.get("SPC_WP_FS_NAMES", "1") != "0":
        for pats, b in (((r"^재무상태표$", r"^대차대조표$"), "BS"), ((r"^(포괄)?손익계산서$",), "IS"),
                        ((r"^자본변동표$", r"^CE$"), "자변"), ((r"^현금흐름표$",), "CF")):
            if b in wb.sheetnames:
                continue
            hit = [n for n in wb.sheetnames if any(re.match(p_, re.sub(r"\s", "", n)) for p_ in pats)]
            if len(hit) == 1:
                wb[hit[0]].title = b
    if "일반사항" not in wb.sheetnames:
        make_general(wb)
    norm_general(wb)
    g=wb["일반사항"]; cur=prev=None
    for row in g.iter_rows(max_row=30):
        for c in row:
            if isinstance(c.value, str) and re.fullmatch(r"\s*\d{1,4}\s*", c.value):
                c.value = int(c.value)
    for row in g.iter_rows(max_row=20,values_only=True):
        for i,v in enumerate(row):
            if v in ("당기 기수","전기 기수"):
                n=next((x for x in row[i+1:] if isinstance(x,(int,float))),None)
                if v=="당기 기수": cur=n
                else: prev=n
    for n in ("IS", "BS", "CF"):
        if n not in wb.sheetnames:
            continue
        ws = wb[n]
        if not any(isinstance(c.value, str) and re.fullmatch(r"\s*3\s*개\s*월\s*", c.value) for row in ws.iter_rows(max_row=15) for c in row):
            continue
        for mr in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(mr))
        for row in ws.iter_rows(max_row=15):
            m3 = [c for c in row if isinstance(c.value, str) and re.fullmatch(r"\s*3\s*개\s*월\s*", c.value)]
            if not m3:
                continue
            amt = [c for c in row if isinstance(c.value, str) and re.fullmatch(r"\s*금\s*액\s*", c.value)]
            for c3 in m3:
                tgt = next((c for c in amt if c.column > c3.column), None)
                if tgt is None:
                    continue
                hr = c3.row - 1
                h = ws.cell(hr, c3.column).value
                if isinstance(h, str) and re.search(r"제\s*\d+", h):
                    ws.cell(hr, tgt.column).value, ws.cell(hr, c3.column).value = h, None
                for col in range(c3.column, tgt.column):
                    for r in range(c3.row, ws.max_row + 1):
                        ws.cell(r, col).value = None
            break
    for n in ("BS", "IS", "CF", "자변"):
        if n not in wb.sheetnames:
            continue
        for row in wb[n].iter_rows(max_row=min(wb[n].max_row, 400)):
            for c in row:
                if isinstance(c.value, str) and re.fullmatch(r"\s*\d+(\s*,\s*\d+)*\s*", c.value):
                    c.value = None
                elif c.column == 1 and isinstance(c.value, (int, float)):
                    c.value = None
    for n in ("BS","IS","CF","자변","RE","주석"):
        if n not in wb.sheetnames: continue
        ws=wb[n]
        for row in ws.iter_rows(max_row=min(ws.max_row,4000)):
            for c in row:
                v=c.value
                if isinstance(v,str):
                    m=re.fullmatch(r"\s*제\s*(\d+)\s*기\s*",v)
                    if m:
                        k=int(m.group(1)); c.value=f"제 {k}({'당' if k==cur else '전' if k==prev else ''}) 기"
                    elif v.strip() in ("당기","당 기"): pass
    if "_WP" not in wb.sheetnames:
        wb.create_sheet("_WP")
    wb.save(dst)
if __name__=="__main__": adapt(sys.argv[1],sys.argv[2])

def norm_general(wb):
    ""
    ws = wb["일반사항"]
    keys = ("전기 기수", "당기 기수", "전기초", "전기말", "당기초", "당기말", "전기처분일", "당기처분일")
    got, name = {}, None
    for row in ws.iter_rows(max_row=40, values_only=True):
        for i, v in enumerate(row):
            if isinstance(v, str) and v.strip() in keys and v.strip() not in got:
                got[v.strip()] = [x for x in row[i + 1:i + 4]]
            if isinstance(v, str) and v.strip() == "회사명" and i + 1 < len(row):
                pass
        if name is None:
            name = next((x for x in row if isinstance(x, str) and re.search(r"㈜|주식회사|투자신탁|투자회사|\(유\)|유한회사", x)), None)
    if name is None and os.environ.get("SPC_WP_NAME_FS", "1") != "0":
        for sn in ("BS", "재무상태표", "IS", "PL", "손익계산서", "CE", "자변", "CF"):
            if sn not in wb.sheetnames:
                continue
            for row in wb[sn].iter_rows(max_row=8, values_only=True):
                name = next((re.sub(r"^\s*(회사명|법인명)\s*[:：]\s*", "", x).strip() for x in row if isinstance(x, str)
                             and re.search(r"㈜|주식회사|투자신탁|투자회사|\(유\)|유한회사|투자합자회사", x) and len(x) < 80), None)
                if name:
                    break
            if name:
                break
    del wb["일반사항"]
    ns = wb.create_sheet("일반사항", 0)
    ns.cell(2, 5, name)
    ns.cell(3, 5, name)
    r = 4
    for k in keys:
        if k in got:
            ns.cell(r, 1, k)
            for j, x in enumerate(got[k][:3]):
                if isinstance(x, str) and re.fullmatch(r"\s*\d{1,4}\s*", x):
                    x = int(x)
                ns.cell(r, 2 + j, x)
            r += 1

_WP_CACHE = {}

def is_wp(name):
    ""
    b = os.path.basename(name or "")
    if re.match(r"^WP[-_]", b) or re.match(r"^\d*\.?\s*감사조서-", b):
        return True
    if not (re.search(r"정산표|리드시트", b) or re.match(r"^A[\s.\-_]", b)) or not b.lower().endswith((".xlsx", ".xlsm")):
        return False
    if name in _WP_CACHE:
        return _WP_CACHE[name]
    try:
        import zipfile
        with zipfile.ZipFile(name) as z:
            wbx = z.read("xl/workbook.xml").decode("utf8")
        sh = set(re.findall(r'<sheet [^>]*name="([^"]+)"', wbx))
        sh2 = {re.sub(r"\s", "", x) for x in sh}
        fs4 = (bool({"BS", "재무상태표", "대차대조표"} & sh2) and bool({"IS", "PL", "손익계산서", "포괄손익계산서"} & sh2) and
               bool({"CE", "자변", "자본변동표"} & sh2) and bool({"CF", "현금흐름표", "CF(간접법)"} & sh2))
        ok = bool({"BS_공시용", "PL_공시용"} & sh) or ({"자본변동표", "현금흐름표", "BS", "IS"} <= sh and "분개" not in sh) or \
            (os.environ.get("SPC_WP_FS_NAMES", "1") != "0" and fs4 and "분개" not in sh and "계정코드" not in sh2) or \
            (os.environ.get("SPC_WP_PL", "1") != "0" and {"BS", "PL", "CF"} <= sh and "분개" not in sh)
    except Exception:
        ok = False
    _WP_CACHE[name] = ok
    return ok

def make_general(wb):
    ""
    import datetime as dt
    tit = []
    for n in ("IS", "BS"):
        if n in wb.sheetnames:
            for row in wb[n].iter_rows(max_row=6, values_only=True):
                tit += [str(v) for v in row if isinstance(v, str) and re.search(r"제\s*\d+\s*기", v)]
    per = {}
    for t in tit:
        m = re.search(r"제\s*(\d+)\s*기\s*(\d{4})년\s*(\d+)월\s*(\d+)일부터\s*(\d{4})년\s*(\d+)월\s*(\d+)일", t)
        if m:
            k = int(m.group(1))
            per[k] = (dt.date(*map(int, m.group(2, 3, 4))), dt.date(*map(int, m.group(5, 6, 7))))
    ws = wb.create_sheet("일반사항", 0)
    if len(per) < 2:
        return
    cur, prev = max(per), min(per)
    rows = [("구분", "입력"), ("전기 기수", prev), ("당기 기수", cur), ("구분", "연도", "월", "일")]
    for lab, d in (("전기초", per[prev][0]), ("전기말", per[prev][1]), ("당기초", per[cur][0]), ("당기말", per[cur][1])):
        rows.append((lab, d.year, d.month, d.day))
    for r in rows:
        ws.append(list(r))

def period_of_wp(path):
    ""
    import datetime as dt
    if os.environ.get("SPC_ZIP_READ", "1") != "0":
        try:
            import 판단
            rows_ = 판단.zip_rows(path, "일반사항", 20, 12)
            if rows_:
                out = {}
                for row in rows_:
                    for i, v in enumerate(row or ()):
                        if v in ("당기초", "당기말"):
                            try:
                                out[v] = dt.date(int(row[i + 1]), int(row[i + 2]), int(row[i + 3]))
                            except (TypeError, ValueError, IndexError):
                                pass
                if out.get("당기초") and out.get("당기말"):
                    return out["당기초"], out["당기말"]
        except Exception:
            pass
    wb = openpyxl.load_workbook(ca.strip_pivots(path), data_only=True)
    if "일반사항" not in wb.sheetnames:
        make_general(wb)
    out = {}
    for row in wb["일반사항"].iter_rows(max_row=20, values_only=True):
        for i, v in enumerate(row or ()):
            if v in ("당기초", "당기말"):
                try:
                    out[v] = dt.date(int(row[i + 1]), int(row[i + 2]), int(row[i + 3]))
                except (TypeError, ValueError, IndexError):
                    pass
    return out.get("당기초"), out.get("당기말")

def fiscal_months(spc_dir, audit_periods):
    ""
    import inputs, calendar, datetime as dt
    if audit_periods and os.environ.get("SPC_FM_RECENT", "1") != "0":
        last_ = max(audit_periods)
        audit_periods = [p for p in audit_periods if (last_.year - p.year) * 12 + last_.month - p.month <= 24]
    for p in sorted(audit_periods, reverse=True):
        f = inputs.pick("A", spc_dir, dt.datetime(p.year, p.month, calendar.monthrange(p.year, p.month)[1]))[0]
        if not f or not is_wp(f):
            continue
        s, e = period_of_wp(f)
        if s and e:
            if os.environ.get("SPC_FM_FIRST", "1") != "0" and s.day != 1:
                continue
            n = (e.year - s.year) * 12 + e.month - s.month + 1
            if n in (1, 2, 3, 4, 6, 12):
                return sorted({(e.month - 1 + k * n) % 12 + 1 for k in range(12 // n)})
    return sorted({p.month for p in audit_periods})
